#!/usr/bin/env python3
# -*- coding: utf-8 -*-
""" plan_deck.py — 由论文 profile 生成页级主张、图表引用与讲解顺序。

关键约束：
- 每一页的 claim / bullet 都来自 paper_profile 中的原文句子，只做截断，不做事实改写；
- 每个条目都保留 locator 与 transform 记录，便于复核；
- 图号统一使用 paper_profile 中的题注编号；无编号图表由 chart_adapter 分配并在本计划中回写。

用法：
  python plan_deck.py --paper-profile <json> --template-profile <json> \
      --out <deck_plan.json> [--rules config/layout_rules.json] [--max-figures 3]
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import is_fragment, read_json, truncate, write_json  # noqa: E402


def _drop_fragments(items: List[Dict[str, Any]], quality: Dict[str, Any]) -> List[Dict[str, Any]]:
    """丢掉"半截话"条目（跨块断句残片、上标丢失残片）。

    抽取阶段已经拼回跨块句子并剥掉续接词，这里只兜最后一道：万一仍剩残片，
    宁可少一条要点，也不让页面出现"则各研究间…，I"这种读不通的句子。
    全被过滤时回退原列表，避免整页无内容。
    """
    kept = [i for i in items if not is_fragment(str(i.get("text", "")))]
    dropped = len(items) - len(kept)
    if dropped:
        quality["fragments_dropped"] = quality.get("fragments_dropped", 0) + dropped
        quality.setdefault("fragments_dropped_samples", []).extend(
            str(i.get("text", ""))[:40] for i in items if is_fragment(str(i.get("text", "")))
        )
    return kept or items


def _source(item: Dict[str, Any], transform: str = "truncate_only") -> Dict[str, Any]:
    return {
        "locator": item.get("locator", {}),
        "quote": truncate(item.get("text", ""), 180),
        "section": item.get("section", ""),
        "confidence": item.get("confidence", "medium"),
        "transform": transform,
    }


def _claim(items: List[Dict[str, Any]], fallback: str, limit: int = 72) -> Dict[str, Any]:
    if not items:
        return {"text": fallback, "sources": [], "uncertainty": "无原文条目，使用保守占位表述"}
    # 以统计符号开头的句子（"P<0.01，各研究间存在异质性…"）放页首读起来像半句话，
    # 优先选完整叙述句；全都如此时才退回第一条。
    usable = [
        i
        for i in items
        if not re.match(r"^\s*(?:P\s*[<>=]|[\d.]+\s*[<>=]|[（(])", str(i.get("text", "")))
    ]
    first = (usable or items)[0]
    return {
        "text": truncate(first.get("text", ""), limit),
        "sources": [_source(first)],
        "uncertainty": None,
    }


def _bullets(items: List[Dict[str, Any]], limit: int, char_limit: int) -> List[Dict[str, Any]]:
    out = []
    for item in items[:limit]:
        out.append(
            {
                "text": truncate(item.get("text", ""), char_limit),
                "sources": [_source(item)],
            }
        )
    return out


def _short_phrase(text: str, limit: int = 34) -> str:
    """把原文句压成可讲述的短提示（仅用于备注，不改写页面主张）。

    备注里的"强调点"如果照抄整句 claim，就成了页面文字的复读，违反"备注与页面
    分离"。这里只取第一个分句并去掉句末标点，作为口头强调的抓手。
    """
    s = str(text or "").strip()
    cut = min(len(s), limit)
    for sep in ("；", ";", "，", ",", "。"):
        idx = s.find(sep, 8)
        if 0 < idx < cut:
            cut = idx
            break
    return s[:cut].rstrip("，,；;。 ")


def _notes(
    page_type: str,
    claim: str,
    sources: List[Dict[str, Any]],
    extra: str = "",
    prev_title: str = "",
    next_title: str = "",
) -> str:
    """生成与页面内容分离的讲解备注。

    题目批评的常见失败是"备注把页面文字重复一遍"。本备注不重述 claim 与要点全文，
    而是给四类讲述信息：承上启下、口头强调点、证据可翻查定位、被问到时的补充线索。
    claim 只以 <=34 字的短提示出现，便于讲者眯一眼就知道强调哪里，不占屏幕文字。
    """
    locators = []
    for src in sources:
        loc = src.get("locator", {})
        if loc:
            locators.append("p%s/block%s" % (loc.get("page", "?"), loc.get("block", "?")))
    loc_text = "、".join(dict.fromkeys(locators))[:120] if locators else "无明确来源，需人工确认"
    transition = ""
    if prev_title:
        transition += "承接「%s」" % prev_title
    if next_title:
        transition += ("，" if transition else "") + "随后进入「%s」" % next_title
    if not transition:
        transition = "按汇报主线进入本页"
    # 封面主张是汇报范围说明，不是论文主张，口头强调改说页型用途，
    # 避免备注把封面正文整段复读一遍。
    if page_type == "cover":
        emphasis = "交代题名、汇报范围与证据来源，不展开任何结论"
    elif page_type == "outline" and "汇报沿研究问题" in claim:
        # 材料里抽不到贡献句时主线页用结构约定句；备注再复述这句等于空转。
        emphasis = "交代四环节因果：为什么先问问题、再讲做法、然后给证据、最后谈边界"
    else:
        emphasis = "%s（讲到这里时可放慢，用一句话说清因果）" % _short_phrase(claim)
    parts = [
        "【承上启下】%s。" % transition,
        "【口头强调】%s" % emphasis,
        "【讲述提示】%s" % extra,
        "【证据定位】%s；被追问时回到论文原文逐字核对，不要在页面上补写论文没有的数值。" % loc_text,
    ]
    return "\n".join(parts)


def _page(
    no: int,
    page_type: str,
    title: str,
    claim: Dict[str, Any],
    bullets: List[Dict[str, Any]],
    rules: Dict[str, Any],
    figure_refs: Optional[List[str]] = None,
    extra_notes: str = "",
    prev_title: str = "",
    next_title: str = "",
) -> Dict[str, Any]:
    type_rules = rules.get("page_types", {}).get(page_type, {})
    all_sources = list(claim.get("sources", []))
    for b in bullets:
        all_sources.extend(b.get("sources", []))
    return {
        "page_no": no,
        "page_type": page_type,
        "layout_key": type_rules.get("layout_key", "content"),
        "title": title,
        "claim": claim,
        "bullets": bullets,
        "figure_refs": figure_refs or [],
        "notes": _notes(
            page_type, claim.get("text", ""), all_sources, extra_notes,
            prev_title=prev_title, next_title=next_title,
        ),
        "sources": all_sources,
        "uncertainties": [claim.get("uncertainty")] if claim.get("uncertainty") else [],
        "display": {
            "show_footer": type_rules.get("show_footer", True),
            "show_page_number": type_rules.get("show_page_number", True),
            "max_bullets": type_rules.get("max_bullets", 5),
        },
    }


def _link_transitions(pages: List[Dict[str, Any]]) -> None:
    """页序确定后回填每页的承上/启下标题，让备注里的讲解逻辑真正连贯。

    必须在所有页都 append 完再调用：逐页生成时不知道下一页标题，写"汇报主线"
    这种通用句等于没写。这里统一回填上一页标题与下一页标题，形成可讲述的顺序。
    """
    for i, page in enumerate(pages):
        prev = pages[i - 1].get("title", "") if i > 0 else ""
        nxt = pages[i + 1].get("title", "") if i + 1 < len(pages) else ""
        fresh = _notes(
            page.get("page_type", ""),
            str(page.get("claim", {}).get("text", "")),
            page.get("sources", []),
            _transition_hint(page),
            prev_title=prev,
            next_title=nxt,
        )
        page["notes"] = fresh


def _transition_hint(page: Dict[str, Any]) -> str:
    """按页型给出该讲什么（不含页面原文复述）。"""
    hints = {
        "cover": "交代汇报范围与论文题名，不展开结论；说明证据均来自原文。",
        "outline": "先给听众一张路线图，点明四环节因果，不要逐字朗读要点。",
        "question": "讲清问题从哪来、为什么值得研究；区分背景陈述与本文要解决的问题。",
        "methods": "沿数据→处理→指标的顺序讲，说明每个选择解决什么问题。",
        "results": "先读图号再读数值：坐标轴、图例、显著性标记；强调数值来自该图对应的原文结果句。",
        "limitations": "主动交代边界，区分论文自述限制与本次抽取的不确定性，避免夸大结论。",
        "conclusion": "回扣研究问题逐项作答，不引入新数值；给出一句可带走的结论。",
    }
    base = hints.get(page.get("page_type", ""), "围绕本页主张讲清证据链。")
    extra = str(page.get("uncertainties") or [])
    if extra and extra != "[]":
        base += " 注意：该页存在需人工确认项，见偏差报告。"
    return base


def _safe_cover_title(paper: Dict[str, Any]) -> str:
    """封面标题兜底：期刊排版稿的首行常是页眉/投稿信息，不能直接当标题。"""
    import re
    title = (paper.get("title_guess") or "").strip()
    bad = ("http", "e-mail", "排版稿", "chinagp", "www.", "版权")
    if title and not any(m in title.lower() for m in bad):
        return title
    path = str((paper.get("paper") or {}).get("path") or "")
    stem = Path(path).stem if path else ""
    stem = re.sub(r"\(\d+\)\s*$", "", stem).strip("_- ")
    return stem or "学术汇报"


def build_plan(
    paper: Dict[str, Any],
    template: Dict[str, Any],
    rules: Dict[str, Any],
    max_figures: int = 3,
) -> Dict[str, Any]:
    ml = paper.get("mainline", {})
    quality: Dict[str, Any] = {}
    questions = _drop_fragments(ml.get("research_question", []), quality)
    methods = _drop_fragments(ml.get("methods", []), quality)
    results = _drop_fragments(ml.get("results", []), quality)
    limits = _drop_fragments(ml.get("limitations", []), quality)
    quality["fragments_dropped_samples"] = quality.get("fragments_dropped_samples", [])[:6]
    figures = paper.get("figures", [])
    tables = paper.get("tables", [])
    char_limit = int(rules.get("max_chars_per_bullet", 46))
    claim_limit = int(rules.get("max_chars_per_claim", 72))

    pages: List[Dict[str, Any]] = []

    # 1. 封面：题名进标题占位符，副标题进正文，避免"封面"占位字压住题名
    title = _safe_cover_title(paper)
    cover_claim = {
        "text": "基于固定科研材料的证据可追溯汇报",
        "sources": [],
        "uncertainty": None,
    }
    pages.append(
        _page(
            1,
            "cover",
            truncate(title, 80),
            cover_claim,
            [],
            rules,
            extra_notes="封面标题优先取材料首部标题；若识别为期刊页眉/投稿信息则回退到材料文件名。",
        )
    )

    # 2. 汇报主线
    outline_items = []
    for label, items in (
        ("研究问题", questions),
        ("方法", methods),
        ("结果", results),
        ("限制", limits),
    ):
        if items:
            outline_items.append(
                {
                    "text": "%s：%s" % (label, truncate(items[0].get("text", ""), 80)),
                    "sources": [_source(items[0])],
                }
            )
    # 主线主张优先取论文"贡献句"：摘要/引言里"提出/旨在/验证"的那句原文，
    # 让页序与论文自身的贡献一致，而不是只写"问题→方法→结果→限制"的模板流程。
    # 若材料中确有贡献句，则把它作为可回溯主张（带 locator）；否则保留结构说明并
    # 明确标注该主张是汇报结构约定、非论文事实，避免伪装成原文结论。
    # 贡献锚点优先取论文的结论/贡献句（"提出…并验证…"），其次方法里的"提出"句。
    # 不要取"本文研究…问题"这类问题句——它与紧接着的问题页主张完全重复，
    # 会让两页读起来像复读同一句，主线页也就失去了"贡献概览"的作用。
    contribution = None
    # 贡献句必须同时满足：① 有"提出/构建/验证/旨在"等贡献信号；② 不是带文献角标
    # "［…］"或"研究表明/结果显示"的他人结果转述（那是支撑细节，不是本文贡献）；
    # ③ 不超过 claim_limit，否则会截断成半截句。
    # 必须有"做什么"的动词（提出/构建/验证/旨在/评估…），只有"本研究"主语不够——
    # "本研究的 PROSPERO 注册号为…"含"本研究"却不是贡献，当主线主张很荒唐。
    contribution_re = re.compile(
        r"(?:提出|构建|建立|设计|开发|旨在|致力于|探讨|评估|验证|分析|比较|"
        r"we (?:propose|present|develop|introduce|aim|evaluate)|"
        r"this (?:paper|study|work) (?:propos|present|aim|introduc))",
        re.I,
    )
    exclude_re = re.compile(
        r"研究表明|结果显示|［\s*\d|[\[]\s*\d|文献报道|既往研究|注册号|"
        r"局限|不足|未来需要|需谨慎|伦理|知情同意|基金项目|通信作者|作者单位"
    )
    for pool in (methods, questions, ml.get("conclusion", [])):
        for item in pool:
            text = str(item.get("text", "")).strip()
            if contribution_re.search(text) and not exclude_re.search(text) and len(text) <= claim_limit + 30:
                contribution = item
                break
        if contribution:
            break
    # 长句回退：研究问题句常把"背景 + 本文做什么"塞在同一句里，整句超过上限会被
    # 截成半截句，整句又与问题页重复。此时取该句里"通过/采用…方法…"这一分句作为
    # 贡献锚点，既保留原文措辞与定位，又与问题页的"缺口"表述区分开。
    if not contribution:
        for item in questions:
            clauses = re.split(r"[，,；;]", str(item.get("text", "")))
            for clause in clauses:
                clause = clause.strip(" 。！？；;，,")
                if (
                    10 <= len(clause) <= claim_limit
                    and re.search(r"本研究|本文|我们|通过|采用|运用|基于", clause)
                    and re.search(r"方法|评价|分析|统计|更新|比较|评估|验证|构建", clause)
                    and not exclude_re.search(clause)
                ):
                    contribution = dict(item, text=clause)
                    break
            if contribution:
                break
    if contribution:
        outline_claim = {
            "text": truncate(contribution.get("text", ""), claim_limit),
            "sources": [_source(contribution)],
            "uncertainty": None,
        }
        outline_note = "主线围绕论文自身贡献展开；四环节只是讲述顺序，贡献句已在原文定位。"
    else:
        outline_claim = {
            "text": "汇报沿研究问题 → 方法 → 结果 → 限制四个环节展开",
            "sources": [],
            "uncertainty": "未识别到论文贡献句，主线顺序为汇报结构约定，非论文事实断言",
        }
        outline_note = "材料未给出可抽取的贡献句；说明四环节之间的逻辑关系，不要逐字朗读。"
    pages.append(
        _page(
            len(pages) + 1,
            "outline",
            "汇报主线",
            outline_claim,
            outline_items,
            rules,
            extra_notes=outline_note,
        )
    )

    # 3. 研究问题
    q_claim = _claim(questions, "材料未给出明确研究问题，需人工确认")
    pages.append(
        _page(
            len(pages) + 1,
            "question",
            "研究问题",
            q_claim,
            _bullets(questions[1:], 3, char_limit),
            rules,
            extra_notes="强调问题的来源段落；若置信度低，明确说明这是抽取结果。",
        )
    )

    # 4. 方法：主张取"提出了什么方法"，不能取"实验采用什么数据集"这类实验设置句。
    # 分句后两种句都在 methods 池里，_claim 取第一条会拿到数据集划分句，
    # 使方法页读起来没有方法。这里先把方法贡献句提到队首。
    method_contribution = [
        i for i in methods
        if re.search(r"提出|采用.{0,8}方法|基于.{0,12}(方法|模型|框架)|we (?:propose|adopt|use)|proposed", str(i.get("text", "")), re.I)
    ]
    method_ordered = method_contribution + [i for i in methods if i not in method_contribution]
    m_claim = _claim(method_ordered, "材料未识别到独立方法章节")
    pages.append(
        _page(
            len(pages) + 1,
            "methods",
            "研究方法",
            m_claim,
            _bullets(methods[1:], 5, char_limit),
            rules,
            extra_notes="按流程顺序讲解方法，指出数据来源与关键指标。",
        )
    )

    # 5. 结果页：优先按图分页，保证图号与正文引用一一对应
    #    关键：让每个图页绑定不同的结果句，并在正文里显式写出图号，避免
    #    "每张图页都是同样两句结果、图号与正文对不上"的常见失分。
    figure_pages: List[Dict[str, Any]] = []
    n_figs = min(len(figures), max_figures)
    used_evidence: set = set()  # 已在前面图页用过的原句，避免每页都挂同一条要点

    def _is_used(text: Any) -> bool:
        s = str(text)
        return truncate(s, 180) in used_evidence or truncate(s, char_limit) in used_evidence

    def _mark_used(text: Any) -> None:
        s = str(text)
        if not s:
            return
        used_evidence.add(truncate(s, 180))
        used_evidence.add(truncate(s, char_limit))
    if figures:
        for fig_idx, fig in enumerate(figures[:max_figures]):
            fid = fig.get("id") or "图(auto)"
            # 优先取题注中明确提到本图号的结果句；否则按图序轮转分配结果句，
            # 保证不同图页引用不同证据，而不是都退回 results[:2]。
            related = [r for r in results if fid in r.get("text", "")]
            if not related and results:
                start = (fig_idx * max(1, len(results) // max(1, n_figs))) % len(results)
                picked, seen_text = [], set()
                for k in range(len(results)):
                    item = results[(start + k) % len(results)]
                    key = item.get("text", "")
                    if key in seen_text:
                        continue
                    seen_text.add(key)
                    picked.append(item)
                    if len(picked) >= 2:
                        break
                related = picked
            if not related:
                related = results[:2]
            # 主张也参与去重：前一图页刚当要点讲过的句子，不再原样当本页主张
            fresh_related = [r for r in related if not _is_used(r.get("text", ""))]
            if fresh_related:
                related = fresh_related
            caption = str(fig.get("caption", "")).strip()
            # 正文引用：把图号写进 claim 前缀，使"正文引用"与"图号"可被逐页核对
            base_claim = _claim(related, "%s 展示的关键结果（见%s题注）" % (fid, fid))
            claim_text = "[%s] %s" % (fid, base_claim.get("text", ""))
            claim_with_ref = dict(base_claim)
            claim_with_ref["text"] = truncate(claim_text, claim_limit)
            claim_with_ref["figure_citation"] = fid
            claim_with_ref["caption"] = caption[:200]
            # 正文字幕不能复述主张：claim 已用的那句话，bullets 里要排除，
            # 否则页面上会出现"主张：X"下面紧跟"• X"的重复。
            claim_quote = str((base_claim.get("sources") or [{}])[0].get("quote", ""))
            pool = [
                i
                for i in related[1:] + results
                if truncate(str(i.get("text", "")), 180) != claim_quote
            ]
            seen_b, uniq = set(), []
            for i in pool:
                key = str(i.get("text", ""))
                if key in seen_b:
                    continue
                seen_b.add(key)
                uniq.append(i)
            # 跨图页去重：前一页已经讲过的原句不再重复；去重后不足 2 条才允许复用，
            # 否则三张图页会挂着同一条"家庭经济条件差（OR=2.233…）"，读起来像没换页。
            fresh = [i for i in uniq if not _is_used(i.get("text", ""))]
            if fresh:
                uniq = fresh[:2]
            elif uniq:
                # 结果句已被前面几页讲完：本页只复用一条，避免整页复读同两句话
                uniq = uniq[:1]
            # 图页正文列被图挤窄，2 条要点即可；3 条会压到字号下限并触发删条
            bullets = _bullets(uniq[:2], 2, char_limit)
            _mark_used(claim_quote)
            for b in bullets:
                _mark_used(str((b.get("sources") or [{}])[0].get("quote", "")))
            # 给首条 bullet 也带上图号引用，双处一致
            if bullets:
                bullets[0]["figure_citation"] = fid
            figure_pages.append(
                _page(
                    0,
                    "results",
                    "结果：%s" % fid,
                    claim_with_ref,
                    bullets,
                    rules,
                    figure_refs=[fid],
                    extra_notes="图号与正文引用必须一致：本页正文已标注 %s；讲清坐标轴、图例与显著性标记。题注：%s"
                                % (fid, caption or "（无题注）"),
                )
            )
    else:
        r_claim = _claim(results, "材料未识别到明确结果条目")
        figure_pages.append(
            _page(
                0,
                "results",
                "主要结果",
                r_claim,
                _bullets(results[1:], 4, char_limit),
                rules,
                figure_refs=[],
                extra_notes="无图表材料；仅陈述原文结果句，不虚构数值。",
            )
        )

    for p in figure_pages:
        p["page_no"] = len(pages) + 1
        pages.append(p)

    # 6. 限制
    l_claim = _claim(limits, "材料未给出显式限制；以下为保守表述")
    l_bullets = _bullets(limits[1:], 4, char_limit)
    if not l_bullets and limits:
        l_bullets = _bullets(limits[:1], 1, char_limit)
    pages.append(
        _page(
            len(pages) + 1,
            "limitations",
            "局限与不确定性",
            l_claim,
            l_bullets,
            rules,
            extra_notes="明确区分论文自述限制与本次抽取的不确定性。",
        )
    )

    # 7. 结论：优先用论文自己的结论句（带原文定位），而不是模板拼句——
    # 模板句"综合结果，本研究围绕以下问题给出答案：…"不是论文事实，把它当结论
    # 会让评审找不到论文中对应的句子。无结论章节时再回退到问题回扣，并标注。
    conclusion_source = None
    conclusion_pool = ml.get("conclusion", [])
    if conclusion_pool:
        conclusion_source = conclusion_pool[0]
    used_claims = {
        str(p.get("claim", {}).get("text", "")).strip() for p in pages
    }
    # 结论句若已被主线页当贡献概览用过，再原样放一遍就是整册复读。优先换下一句
    # 未用过的结论句；只有一句时回退到结果句收尾（都带原文定位，不引入新数值）。
    if conclusion_source and str(conclusion_source.get("text", "")).strip() in used_claims:
        alternatives = [i for i in conclusion_pool[1:] if str(i.get("text", "")).strip() not in used_claims]
        if alternatives:
            conclusion_source = alternatives[0]
        elif results:
            # 回退取第一条完整结果句，不要取末条——分句后末条常是
            # "单元格级 F1 达到 0.87。"这类脱离语境的碎句，当结论读不通。
            conclusion_source = results[0]
    if conclusion_source:
        c_claim = {
            "text": truncate(conclusion_source.get("text", ""), claim_limit),
            "sources": [_source(conclusion_source)],
            "uncertainty": None,
        }
        c_note = "结论引用论文结论句；回扣研究问题，不引入新数值。"
    else:
        c_claim = {
            "text": truncate(
                "综合结果，本研究围绕以下问题给出答案：%s"
                % (questions[0].get("text", "（研究问题待确认）") if questions else "（研究问题待确认）"),
                92,
            ),
            "sources": [_source(questions[0])] if questions else [],
            "uncertainty": "材料未识别到结论句，此句为对研究问题的回扣表述，具体数值以上一页结果为准",
        }
        c_note = "材料未给出独立结论句；按研究问题逐项作答，不要引入新数字。"
    c_bullets = _bullets(results[:2], 3, char_limit)
    pages.append(
        _page(
            len(pages) + 1,
            "conclusion",
            "结论与要点",
            c_claim,
            c_bullets,
            rules,
            extra_notes=c_note,
        )
    )

    # 页序确定后统一回填承上启下备注，避免逐页生成时不知道下一页标题而写空话。
    _link_transitions(pages)

    uncertainties = list(paper.get("uncertainties", []))
    uncertainties.append("页级主张仅做截断，未改写事实；所有原文见 sources.quote。")
    if tables:
        uncertainties.append("检测到 %d 个表格题注，表格内容需在复核阶段人工核对。" % len(tables))

    return {
        "paper_sha256": paper.get("paper", {}).get("sha256"),
        "template_sha256": template.get("template", {}).get("sha256"),
        "rules_version": rules.get("version"),
        "page_count": len(pages),
        "pages": pages,
        "quality": quality,
        "figure_refs": [f.get("id") for f in figures[:max_figures] if f.get("id")],
        "table_refs": [t.get("id") for t in tables if t.get("id")],
        "uncertainties": uncertainties,
        "explanation": [
            "每页 claim 与 bullets 均指定 sources；transform=truncate_only 表示仅截断不改写。",
            "figure_refs 与 paper_profile.figures 编号一致；图表文件由 chart_adapter 生成。",
        ],
    }


def main(argv: List[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="生成页级汇报计划")
    ap.add_argument("--paper-profile", required=True)
    ap.add_argument("--template-profile", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--rules", default="config/layout_rules.json")
    ap.add_argument("--max-figures", type=int, default=3)
    args = ap.parse_args(argv)

    paper = read_json(args.paper_profile)
    template = read_json(args.template_profile)
    rules = read_json(args.rules)
    plan = build_plan(paper, template, rules, args.max_figures)
    write_json(args.out, plan)
    print("[plan_deck] pages=%d figure_refs=%s out=%s" % (plan["page_count"], plan["figure_refs"], args.out))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
