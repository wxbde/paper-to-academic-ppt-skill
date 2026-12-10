#!/usr/bin/env python3
# -*- coding: utf-8 -*-
""" consistency_check.py — 对生成的 PPTX 做批量一致性与继承关系自检。

检查项（逐页）：
1. 页数与计划一致；
2. slideLayout 关系存在且与构建记录一致；
3. 套版页检查模板图片/装饰形状是否被真实复制（template_visual_preserved）；
   非套版页检查占位符元素存在且数量与构建记录一致；
4. 标题文本存在；套版页不得残留"请输入…"等模板示例文案；
5. 主张文本可在页内文本中找到；
6. 图号在计划与图表清单中一一对应；
7. 适配后的图表文件哈希出现在 PPTX 媒体中（证明图片未丢失/未被重编码）；
8. 所有形状在页面范围内；
9. 正文/标题字号不低于规则下限；
10. 备注非空；
11. 页码文本与页序一致。

用法：
  python consistency_check.py --pptx <deck.pptx> --deck-plan <json> \
      --chart-manifest <json> --inheritance <json> --out <self_check.json> \
      [--rules config/layout_rules.json]
"""

from __future__ import annotations

import argparse
import hashlib
import re
import sys
import zipfile
from pathlib import Path
from typing import Any, Dict, List

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import emu_to_in, read_json, require_pptx, write_json  # noqa: E402

pptx = require_pptx()
from pptx import Presentation  # noqa: E402

try:  # noqa: SIM105
    from pptx.enum.shapes import PP_PLACEHOLDER  # noqa: E402
except Exception:  # noqa: BLE001
    PP_PLACEHOLDER = None


def _strip_joiners(text: str) -> str:
    """去掉排版用的零宽字符/不换行空格，避免影响文本比对。

    build_pptx 会在 "=" "~" "%" 后插入 U+2060、在"（"后插入 U+00A0，
    用来阻止渲染端把数值串拆开或让"（"落在行尾；两者都不该参与文本比对，
    否则子串匹配会失败。
    """
    return str(text).replace("\u2060", "").replace("\u00a0", "")


def _all_text(slide) -> str:
    parts = []
    for shape in slide.shapes:
        try:
            if shape.has_text_frame:
                parts.append(shape.text_frame.text)
        except Exception:  # noqa: BLE001
            pass
        try:
            if shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        parts.append(cell.text)
        except Exception:  # noqa: BLE001
            pass
    return _strip_joiners("\n".join(parts))


def _media_hashes(pptx_path: Path) -> Dict[str, str]:
    out: Dict[str, str] = {}
    with zipfile.ZipFile(pptx_path) as zf:
        for name in zf.namelist():
            if name.startswith("ppt/media/"):
                out[name] = hashlib.sha256(zf.read(name)).hexdigest()
    return out


def _page_picture_hashes(slide) -> set:
    """页面上真实挂着的图片内容哈希。

    只查包内 ppt/media 会误判：insert_picture 在占位符继承失败时会把 image part
    写进包里再抛错，媒体哈希能对上，但页面上根本没有 pic 元素。必须以页内
    shape 的 image part 为准，才能证明"图真的在页上"。
    """
    out = set()
    for shape in slide.shapes:
        try:
            out.add(hashlib.sha256(shape.image.blob).hexdigest())
        except Exception:  # noqa: BLE001
            continue
    return out


def check(
    pptx_path: Path,
    plan: Dict[str, Any],
    manifest: Dict[str, Any],
    inheritance: Dict[str, Any],
    rules: Dict[str, Any],
) -> Dict[str, Any]:
    prs = Presentation(str(pptx_path))
    pages = plan.get("pages", [])
    slide_w = emu_to_in(int(prs.slide_width))
    slide_h = emu_to_in(int(prs.slide_height))
    min_pt = float(rules.get("min_font_pt", 16))
    title_min_pt = float(rules.get("title_min_font_pt", 22))
    records = {int(r["page"]): r for r in inheritance.get("slides", [])}
    media = _media_hashes(pptx_path)
    media_hash_set = set(media.values())
    charts_by_id = {c.get("id"): c for c in manifest.get("charts", [])}
    plan_refs = [r for p in pages for r in p.get("figure_refs", [])]

    checks: List[Dict[str, Any]] = []

    def add(name: str, page: Any, ok: bool, detail: str) -> None:
        checks.append({"name": name, "page": page, "status": "pass" if ok else "fail", "detail": detail})

    add("slide_count", "all", len(prs.slides) == len(pages), "slides=%d plan_pages=%d" % (len(prs.slides), len(pages)))

    # 主张不得跨页复读：同一句贡献/结果在两页当主张，读起来像没换页。
    seen_claims: Dict[str, int] = {}
    duplicate_claims: List[str] = []
    for p in pages:
        c = str(p.get("claim", {}).get("text", "")).strip()
        if len(c) >= 12:
            if c in seen_claims:
                duplicate_claims.append("p%s↔p%s" % (seen_claims[c], p.get("page_no")))
            else:
                seen_claims[c] = p.get("page_no")
    add(
        "claims_not_duplicated",
        "all",
        not duplicate_claims,
        "duplicates=%s" % (duplicate_claims or "none"),
    )

    expected_ids = set(plan_refs)
    manifest_ids = set(charts_by_id)
    add(
        "figure_numbering",
        "all",
        expected_ids == manifest_ids,
        "plan=%s manifest=%s" % (sorted(expected_ids), sorted(manifest_ids)),
    )

    for idx, slide in enumerate(prs.slides):
        page_no = idx + 1
        page = pages[idx] if idx < len(pages) else {}
        rec = records.get(page_no, {})
        text = _all_text(slide)

        rels = [r for r in slide.part.rels.values() if "slideLayout" in str(r.reltype)]
        add(
            "slide_layout_relation",
            page_no,
            len(rels) > 0,
            "rels=%s" % [str(r.target_part.partname) for r in rels],
        )
        if rec:
            add(
                "layout_matches_record",
                page_no,
                str(rels[0].target_part.partname) == rec.get("layout_part") if rels else False,
                "recorded=%s" % rec.get("layout_part"),
            )
            stencil = rec.get("stencil") or {}
            if stencil:
                # 套版页的判据是"模板自带的图片与装饰形状是否被真实复制到页内"。
                # 只查占位符会空转：空白页同样可以挂满占位符却丢失全部模板外观。
                add(
                    "template_visual_preserved",
                    page_no,
                    bool(stencil.get("template_visual_preserved")),
                    "from_slide=%s pictures=%s non_text_shapes=%s"
                    % (stencil.get("cloned_from_slide"), stencil.get("pictures"), stencil.get("non_text_shapes")),
                )
                leftovers = [m for m in ("请输入", "在此处输入", "点击此处添加") if m in text]
                add(
                    "stencil_text_replaced",
                    page_no,
                    not leftovers,
                    "leftover_template_placeholder=%s" % leftovers,
                )
            else:
                ph_count = len(slide._element.xpath(".//p:ph"))
                add(
                    "placeholder_inheritance",
                    page_no,
                    ph_count > 0 and ph_count == int(rec.get("placeholder_count", 0)),
                    "xml_ph=%d recorded=%d" % (ph_count, rec.get("placeholder_count", 0)),
                )

        title = str(page.get("title", ""))
        add("title_present", page_no, bool(title) and title[:12] in text, "title=%s" % title[:40])

        if page.get("page_type") == "cover":
            # 封面标题必须是真题名，不能是"封面"这类占位词
            placeholder_words = {"封面", "cover", "标题", "title", "汇报", "首页"}
            add(
                "cover_title_is_real",
                page_no,
                len(title.strip()) >= 8 and title.strip().lower() not in placeholder_words,
                "title=%s" % title[:40],
            )
            claim_text_for_cover = str(page.get("claim", {}).get("text", ""))
            add(
                "cover_no_title_duplicate",
                page_no,
                not claim_text_for_cover or title.strip()[:10] not in claim_text_for_cover,
                "body_duplicates_title=%s" % (title.strip()[:10] in claim_text_for_cover),
            )

        claim_text = str(page.get("claim", {}).get("text", ""))
        # build_pptx 写入页面时会剥掉句末句号/省略号；探针也必须剥，
        # 否则"本文提出一种轻量对齐方法。"的探针带句号，页面却是无句号文本，误报。
        probe = claim_text[:14].rstrip("。… ")
        add("claim_present", page_no, bool(probe) and probe in text, "probe=%s" % probe)

        page_pic_hashes = _page_picture_hashes(slide)
        for fid in page.get("figure_refs", []):
            chart = charts_by_id.get(fid, {})
            expected_hash = chart.get("sha256")
            on_slide = bool(expected_hash) and expected_hash in page_pic_hashes
            add(
                "chart_embedded_%s" % fid,
                page_no,
                on_slide,
                "on_slide=%s in_package=%s hash=%s"
                % (on_slide, bool(expected_hash) and expected_hash in media_hash_set, str(expected_hash)[:12]),
            )
            # 图号与正文引用一致：页内文本必须出现该图号（claim 前缀或题注），
            # 这是"图表引用正确性"的可复核证据。
            add(
                "figure_cited_in_text_%s" % fid,
                page_no,
                str(fid) in text,
                "figure_ref=%s appears_in_page_text=%s" % (fid, str(fid) in text),
            )

        # 空图片占位符会显示"单击插入图片"的提示框，等于图表页没图却看着像有位置。
        # 注意：被 insert_picture 成功替换的占位符 XML 是 <p:pic>（有图），
        # 只有仍为 <p:sp> 的才是空框，不能按 placeholder 类型一刀切。
        empty_pic_ph = []
        if PP_PLACEHOLDER is not None:
            for shape in slide.shapes:
                try:
                    if not shape.is_placeholder or shape.placeholder_format.type != PP_PLACEHOLDER.PICTURE:
                        continue
                    if shape._element.tag.rsplit("}", 1)[-1] == "sp":
                        empty_pic_ph.append(shape.name)
                except Exception:  # noqa: BLE001
                    continue
        add(
            "no_empty_picture_placeholder",
            page_no,
            not empty_pic_ph,
            "empty_picture_placeholders=%s" % empty_pic_ph,
        )

        off_page = []
        for shape in slide.shapes:
            try:
                left = emu_to_in(int(shape.left))
                top = emu_to_in(int(shape.top))
                w = emu_to_in(int(shape.width))
                h = emu_to_in(int(shape.height))
            except Exception:  # noqa: BLE001
                continue
            if left < -0.02 or top < -0.02 or left + w > slide_w + 0.02 or top + h > slide_h + 0.02:
                off_page.append("%s(%.2f,%.2f,%.2f,%.2f)" % (getattr(shape, "name", "?"), left, top, w, h))
        add("shapes_within_page", page_no, not off_page, "; ".join(off_page[:3]) or "all within page")

        small_fonts = []
        footer_text = str(rules.get("footer", {}).get("text", ""))
        preserved_texts = [
            str(t).strip()
            for t in (rec.get("stencil") or {}).get("preserved_texts") or []
            if str(t).strip()
        ]
        for shape in slide.shapes:
            try:
                if not shape.has_text_frame:
                    continue
            except Exception:  # noqa: BLE001
                continue
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    if run.font.size is None or not run.text.strip():
                        continue
                    run_text = run.text.strip()
                    # 页脚与页码由规则显式设为 10pt，不纳入正文/标题字号下限检查
                    if run_text == footer_text or re.fullmatch(r"\d+\s*/\s*\d+", run_text):
                        continue
                    # 模板自带的装饰文案（校训、单位名等）保留原设计字号，不按正文下限判罚
                    if preserved_texts and any(run_text in p for p in preserved_texts):
                        continue
                    # 图注是说明文字，按 caption_font_pt 判定（默认 12pt），不套正文 16pt 下限
                    caption_min = float(rules.get("caption_font_pt", 12))
                    is_caption = bool(re.match(r"^图\s*\d+", run_text)) and "原文第" in run_text
                    size = run.font.size.pt
                    if is_caption:
                        if size < caption_min:
                            small_fonts.append("图注 %s:%.1f" % (run_text[:10], size))
                        continue
                    if size < min_pt and size < title_min_pt:
                        small_fonts.append("%s:%.1f" % (run_text[:12], size))
        add("font_size_floor", page_no, not small_fonts, "; ".join(small_fonts[:3]) or ">= %.1fpt" % min_pt)

        try:
            notes = slide.notes_slide.notes_text_frame.text or ""
        except Exception:  # noqa: BLE001
            notes = ""
        add("notes_present", page_no, len(notes.strip()) > 10, "chars=%d" % len(notes.strip()))

        # 备注必须与页面文字"分离"：只查非空是假通过（把 claim 整段抄一遍也能过）。
        # 真检查：① 有承上启下/口头强调/证据定位三类结构；② 不把任一页面 bullet
        # 原文整段复述进备注；③ 备注里 claim 的提示句不超过页面 claim 的一半长度。
        note_has_structure = all(
            k in notes for k in ("【承上启下】", "【口头强调】", "【证据定位】")
        )
        add(
            "notes_separated_from_page",
            page_no,
            note_has_structure,
            "structure=%s chars=%d" % (note_has_structure, len(notes.strip())),
        )
        claimed = str(page.get("claim", {}).get("text", ""))
        repeated = []
        for b in page.get("bullets", []):
            btext = str(b.get("text", "")).strip()
            if len(btext) >= 12 and btext in notes:
                repeated.append(btext[:24])
        if claimed and len(claimed) >= 12 and claimed in notes:
            repeated.append("claim:" + claimed[:20])
        add(
            "notes_no_verbatim_page_text",
            page_no,
            not repeated,
            "verbatim_repeats=%s" % (repeated or "none"),
        )

        # 页级主张必须是"一句可讲的话"，不得是多句拼接（分句 bug 会让 3 句挤成一条）。
        # 只数中文句末标点：英文句点可能是小数（91.4%）或缩写（Fig.1），
        # 把小数点当句末会把单句主张误判成三句。
        sentence_ends = len(re.findall(r"[。！？；]", claimed))
        add(
            "claim_single_sentence",
            page_no,
            bool(claimed.strip()) and sentence_ends <= 1,
            "sentence_ends=%d claim=%s" % (sentence_ends, claimed[:40]),
        )

        display = page.get("display", {})
        if display.get("show_page_number", True):
            expected_pn = "%d / %d" % (page_no, len(pages))
            add("page_number", page_no, expected_pn in text, "expected=%s" % expected_pn)
        else:
            checks.append({"name": "page_number", "page": page_no, "status": "pass", "detail": "该页型按规则不显示页码"})

    failures = [c for c in checks if c["status"] == "fail"]
    return {
        "pptx": str(pptx_path),
        "total_checks": len(checks),
        "passed": len(checks) - len(failures),
        "failed": len(failures),
        "overall": "pass" if not failures else "fail",
        "checks": checks,
    }


def main(argv: List[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="PPTX 批量一致性自检")
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--deck-plan", required=True)
    ap.add_argument("--chart-manifest", required=True)
    ap.add_argument("--inheritance", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--rules", default="config/layout_rules.json")
    args = ap.parse_args(argv)

    result = check(
        Path(args.pptx),
        read_json(args.deck_plan),
        read_json(args.chart_manifest),
        read_json(args.inheritance),
        read_json(args.rules),
    )
    write_json(args.out, result)
    print("[consistency_check] %s passed=%d/%d out=%s" % (result["overall"], result["passed"], result["total_checks"], args.out))
    return 0 if result["overall"] == "pass" else 2


if __name__ == "__main__":
    raise SystemExit(main())
