#!/usr/bin/env python3
# -*- coding: utf-8 -*-
""" build_pptx.py — 按 deck_plan 将论文内容写入指定模板，生成可编辑 PPTX。

核心原则：
- 通过 prs.slides.add_slide(layout) 创建页，优先写占位符，保证母版/版式/占位符继承真实发生；
- 字体与颜色默认继承模板主题，仅按规则显式设置字号；
- 标题过长或正文溢出时按字号阶梯下调，不低于 min_font_pt，并逐页记录决策；
- 缺失占位符时使用规则定位的文本框替代，并在偏差记录中标明；
- 讲稿写入 notes_slide。

用法：
  python build_pptx.py --template <template.pptx> --deck-plan <json> \
      --chart-manifest <json> --out <deck.pptx> --run-dir <run_dir> \
      [--rules config/layout_rules.json] [--font-config config/font_pairs.json]
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

sys.path.insert(0, str(Path(__file__).resolve().parent))
import stencil as stencil_mod  # noqa: E402
from common import (  # noqa: E402
    emu_to_in,
    in_to_emu,
    pt_to_emu,
    read_json,
    require_pptx,
    sha256_file,
    write_json,
)
from layout_engine import FontResolver, text_height_in, wrap_text  # noqa: E402

pptx = require_pptx()
from pptx import Presentation  # noqa: E402
from pptx.dml.color import RGBColor  # noqa: E402
from pptx.enum.text import PP_ALIGN  # noqa: E402
from pptx.oxml.ns import qn  # noqa: E402
from pptx.oxml.xmlchemy import OxmlElement  # noqa: E402
from pptx.util import Inches, Pt  # noqa: E402


def _set_east_asian_font(run, typeface: str) -> None:
    """为 run 设置东亚字体（a:ea），并把语言标成 zh-CN。

    只设 a:ea 不够：run 的 `lang` 仍是 en-US 时，PowerPoint 按拉丁规则断行，
    会出现以"（"结尾、"、"或"）"开头的行（中文避头尾规则不生效）。
    标注 lang="zh-CN" 后渲染端才会套用中文行首/行尾禁则。
    """
    try:
        rPr = run._r.get_or_add_rPr()
        rPr.set("lang", "zh-CN")
        rPr.set("altLang", "en-US")
        if not typeface:
            return
        ea = rPr.find(qn("a:ea"))
        if ea is None:
            ea = OxmlElement("a:ea")
            rPr.append(ea)
        ea.set("typeface", typeface)
    except Exception:  # noqa: BLE001
        pass


def _fit_block(
    paragraphs: List[Dict[str, Any]],
    box_w: float,
    box_h: float,
    resolver: FontResolver,
    rules: Dict[str, Any],
    font_key: str,
    is_title: bool = False,
    max_pt: Optional[float] = None,
) -> Dict[str, Any]:
    """在字号阶梯内为整块文本选择最大可行字号，返回可解释决策。

    max_pt 用于套版页：不得超过模板原设计字号，避免把模板的字号体系改大。
    """
    ladder = list(rules.get("font_ladder_pt", [30, 28, 26, 24, 22, 20, 18, 16]))
    if max_pt is not None:
        capped = [s for s in ladder if s <= float(max_pt)]
        ladder = capped or [float(max_pt)]
    min_pt = float(rules.get("title_min_font_pt", 22) if is_title else rules.get("min_font_pt", 16))
    spacing = float(rules.get("body_line_spacing", 1.18))
    gap_pt = float(rules.get("paragraph_gap_pt", 10))
    dpi = int(rules.get("measure_dpi", 144))
    attempts: List[Dict[str, Any]] = []

    for size in ladder:
        if size < min_pt:
            continue
        total = 0.0
        line_counts = []
        for para in paragraphs:
            lines, _ = wrap_text(para.get("text", ""), resolver, font_key, size, box_w, dpi)
            h = text_height_in(lines, size, spacing, dpi)
            total += h
            line_counts.append(len(lines))
        total += gap_pt * max(0, len(paragraphs) - 1) / 72.0
        attempts.append({"size_pt": size, "height_in": round(total, 4), "fits": total <= box_h, "line_counts": line_counts})
        if total <= box_h:
            return {
                "chosen_size_pt": size,
                "total_height_in": round(total, 4),
                "fits": True,
                "line_counts": line_counts,
                "attempts": attempts,
                "min_pt": min_pt,
            }

    size = min_pt
    total = 0.0
    line_counts = []
    for para in paragraphs:
        lines, _ = wrap_text(para.get("text", ""), resolver, font_key, size, box_w, dpi)
        total += text_height_in(lines, size, spacing, dpi)
        line_counts.append(len(lines))
    total += gap_pt * max(0, len(paragraphs) - 1) / 72.0
    return {
        "chosen_size_pt": size,
        "total_height_in": round(total, 4),
        "fits": total <= box_h,
        "line_counts": line_counts,
        "attempts": attempts,
        "min_pt": min_pt,
    }


def _footer_band_top(rules: Dict[str, Any], slide_h: float) -> float:
    """页脚区上边界。正文不得越过这条线，否则会压到页脚文字上。"""
    footer = rules.get("footer", {})
    pos = footer.get("position_in", {})
    height = float(pos.get("height", 0.3))
    top = float(pos.get("top", slide_h - 0.48))
    return min(top, slide_h - height - 0.05)


def _clamp_box_height(box: Dict[str, float], top_in: float, limit_in: float, min_h: float = 0.6) -> Dict[str, float]:
    """按页面可写区域收紧文本框高度，避免正文一路写到页脚甚至写出页面。

    只收紧测量用的高度，不改模板占位符本身的几何尺寸。
    """
    available = max(min_h, limit_in - float(top_in))
    return {"w": box["w"], "h": min(float(box["h"]), available)}


def _condense_bullets(paragraphs: List[Dict[str, Any]], max_chars: int) -> List[Dict[str, Any]]:
    """把过长的要点压到首个分句，保住条目数量与主干信息。

    溢出的第一反应不该是删条目——删掉的信息在页面上就没了。先压表述：
    每条超过 max_chars 就在分号/逗号处截断并加省略号，完整句子仍在备注里。
    """
    out: List[Dict[str, Any]] = []
    for para in paragraphs:
        text = str(para.get("text", ""))
        level = int(para.get("level", 0))
        if level == 0 or len(text) <= max_chars:
            out.append(para)
            continue
        cut = 0
        for sep in ("；", ";", "，", ",", "、"):
            idx = text.find(sep, 10)
            if 0 < idx <= max_chars:
                cut = idx
                break
        out.append({**para, "text": (text[:cut] if cut else text[:max_chars]).rstrip("，,、；; ") + "…"})
    return out


def _fit_or_trim(
    paragraphs: List[Dict[str, Any]],
    box_w: float,
    box_h: float,
    resolver: FontResolver,
    rules: Dict[str, Any],
    font_key: str,
    is_title: bool = False,
    max_pt: Optional[float] = None,
) -> Tuple[Dict[str, Any], List[Dict[str, Any]], List[Dict[str, Any]], int]:
    """先按字号阶梯求最大可行字号；仍放不下则压缩要点，最后才删减末尾条目。

    返回 (fit, 保留的段落, 被删掉的段落, 被压缩的条目数)。标题不压缩也不删。
    """
    fit = _fit_block(paragraphs, box_w, box_h, resolver, rules, font_key, is_title=is_title, max_pt=max_pt)
    if fit["fits"] or is_title or len(paragraphs) <= 1:
        return fit, paragraphs, [], 0

    # 第二档：压缩每条要点到首个分句——保条目不删，细节留在备注
    condensed = _condense_bullets(paragraphs, int(rules.get("bullet_condense_chars", 26)))
    condensed_count = sum(1 for a, b in zip(paragraphs, condensed) if a.get("text") != b.get("text"))
    if condensed_count:
        fit_condensed = _fit_block(condensed, box_w, box_h, resolver, rules, font_key, is_title=is_title, max_pt=max_pt)
        if fit_condensed["fits"]:
            return fit_condensed, condensed, [], condensed_count

    # 第三档：完整条目仍放不下，才从末尾删（尽量保留被压缩过的完整版信息）
    base = condensed if condensed_count else paragraphs
    kept = list(base)
    dropped: List[Dict[str, Any]] = []
    while len(kept) > 1:
        dropped.append(kept.pop())
        fit = _fit_block(kept, box_w, box_h, resolver, rules, font_key, is_title=is_title, max_pt=max_pt)
        if fit["fits"]:
            break
    return fit, kept, list(reversed(dropped)), condensed_count


_WORD_JOINER = "\u2060"


def protect_line_breaks(text: str) -> str:
    """在运算符/百分号后插入 WORD JOINER，阻止渲染端把数值串从中间拆开。

    "95%CI=5.1%~7.2%" 在窄栏里会被 PowerPoint 断成两行（"=" 后、"~" 后各断一次）。
    U+2060 不可见且不占宽度，插在运算符后可在支持该字符的渲染器（Word/WPS）
    里把整串粘住；PowerPoint 的排版引擎不认零宽断行控制，仍可能在此断行，
    所以真正的保障是"字号上限 + 文案长度"（见 body_max_font_pt / figure_page_max_font_pt）。
    中文避头尾（不能以"（"结尾、不能以"、"或"）"开头）由 run 的 lang="zh-CN"
    触发，见 _set_east_asian_font；文本比对前需剔除 U+2060（见 _strip_joiners）。
    """
    if not text:
        return text
    return re.sub(r"([=<>~%±])(?=[0-9A-Za-z(（])", r"\1" + _WORD_JOINER, str(text))


def _write_paragraphs(
    text_frame,
    paragraphs: List[Dict[str, Any]],
    size_pt: float,
    resolver: FontResolver,
    font_key: str,
    rules: Dict[str, Any],
) -> None:
    text_frame.clear()
    # 模板文本框可能设了"不自动换行"，此时文字会横向溢出文本框并与下方元素叠字；
    # 测量按容器宽度算，渲染也必须按容器宽度换行，两者才一致。
    try:
        text_frame.word_wrap = True
    except Exception:  # noqa: BLE001
        pass
    for i, para in enumerate(paragraphs):
        p = text_frame.paragraphs[0] if i == 0 else text_frame.add_paragraph()
        p.level = int(para.get("level", 0))
        try:
            p.space_after = Pt(float(rules.get("paragraph_gap_pt", 10)))
            p.line_spacing = float(rules.get("body_line_spacing", 1.18))
        except Exception:  # noqa: BLE001
            pass
        run = p.add_run()
        # 句末句号/省略号在页面上常被挤成单独一行（"…（P<0.05）" 换行后只剩 "。"，
        # "…患儿" 换行后只剩 "…"）。中文幻灯片标题/要点本就不加句末标点，
        # 统一去掉结尾的句号与省略号。
        run.text = protect_line_breaks(str(para.get("text", "")).rstrip("。…"))
        run.font.size = Pt(size_pt)
        if para.get("bold"):
            run.font.bold = True
        pair = resolver.pair(font_key)
        _set_east_asian_font(run, pair.get("east_asian"))


def _role_map_for_layout(template: Dict[str, Any], layout_index: int) -> Dict[int, str]:
    for layout in template.get("layouts", []):
        if layout.get("global_index") == layout_index:
            return {int(p["idx"]): p.get("role", "body") for p in layout.get("placeholders", []) if p.get("idx") is not None}
    return {}


def _layout_by_global_index(prs, global_index: int):
    """兼容多母版模板：按 template_profile 的全局索引定位版式。"""
    count = 0
    for master in prs.slide_masters:
        for layout in master.slide_layouts:
            if count == global_index:
                return layout
            count += 1
    return prs.slide_layouts[0] if len(prs.slide_layouts) else None


def _total_layouts(prs) -> int:
    return sum(len(m.slide_layouts) for m in prs.slide_masters) or len(prs.slide_layouts)


def _layout_index_for(template: Dict[str, Any], layout_key: str) -> Optional[int]:
    suggestion = template.get("page_type_suggestions", {}).get(layout_key)
    if suggestion and suggestion.get("layout_index") is not None:
        return int(suggestion["layout_index"])
    return None


def _placeholder_by_role(slide, role_map: Dict[int, str], role: str):
    for ph in slide.placeholders:
        if role_map.get(int(ph.placeholder_format.idx)) == role:
            return ph
    # 兜底：按占位符类型名推断
    for ph in slide.placeholders:
        ptype = getattr(ph.placeholder_format.type, "name", "")
        if role == "title" and "TITLE" in str(ptype):
            return ph
        if role == "subtitle" and "SUBTITLE" in str(ptype):
            return ph
        if role == "body" and str(ptype) in ("BODY", "OBJECT", "CONTENT", "TEXT"):
            return ph
        # role_map 没标注图片占位符时按类型兜底：页面上就摆着图片占位符却不用，
        # 会留下一个"单击插入图片"的空框（示例模板曾如此）。
        if role in ("picture", "chart") and "PICTURE" in str(ptype):
            return ph
    return None


def _remove_placeholder(slide, ph, idx=None, name=None) -> bool:
    """从页面上删除一个占位符，返回是否真的删掉了。

    不能直接对传入的 wrapper 调 remove：insert_picture 失败后该 wrapper 的元素
    可能已经脱离形状树（getparent() 为 None），删除会静默失败，页面上残留一个
    "单击插入图片"的空框。这里重新枚举页内形状，按 placeholder idx（调用方可在
    插入前先取好，取不到则退化为按名称）定位树中真实存在的那个元素再删。
    """
    if idx is None:
        try:
            idx = int(ph.placeholder_format.idx)
        except Exception:  # noqa: BLE001
            idx = None
    if name is None:
        name = getattr(ph, "name", None)

    target = None
    for shape in list(slide.shapes):
        try:
            if not shape.is_placeholder:
                continue
            if idx is not None and int(shape.placeholder_format.idx) == idx:
                target = shape
                break
            if idx is None and name and shape.name == name:
                target = shape
                break
        except Exception:  # noqa: BLE001
            continue
    if target is None:
        return False
    el = target._element
    parent = el.getparent()
    if parent is None:
        return False
    parent.remove(el)
    return True


def _narrow_body_for_figure(
    body_target, box: Dict[str, float], body_top: float, slide_w: float, slide_h: float, footer_top: float
) -> Dict[str, Any]:
    """图页：把正文框右侧划成图区，返回收窄后的正文宽与图区矩形。

    模板的正文框常是整页宽（实测 11.67in / 13.33in）。若直接在这块上压一张图，
    文字必然与图重叠。这里按"正文占左侧 44%、其余给图"切分，并改模板正文框的
    实际宽度——测量口径与渲染口径必须一致，否则测量说放得下、渲染却挤成一列。
    """
    if body_target is not None:
        try:
            left = emu_to_in(int(body_target.left))
            width = emu_to_in(int(body_target.width))
        except Exception:  # noqa: BLE001
            left, width = box_geo_default()
    else:
        left, width = box_geo_default()
    text_w = max(2.4, width * 0.44)
    fig_left = left + text_w + 0.28
    fig_right = min(left + width, slide_w - 0.35)
    fig_w = max(1.8, fig_right - fig_left)
    fig_h = max(1.6, min(box["h"], footer_top - body_top - 0.46))
    if body_target is not None:
        try:
            body_target.width = Inches(text_w)
        except Exception:  # noqa: BLE001
            pass
    return {
        "text_w": text_w,
        "figure": {"left": fig_left, "top": body_top, "width": fig_w, "height": fig_h},
    }


def box_geo_default() -> Tuple[float, float]:
    return 0.83, 11.67


def _figure_caption_text(chart: Dict[str, Any], fid: str) -> str:
    """图注：优先用论文原题注，并标明原图所在页，便于逐页复核。"""
    caption = str(chart.get("caption") or "").strip()
    if not caption:
        caption = str(fid)
    locator = chart.get("caption_locator") or {}
    src_page = locator.get("page")
    if src_page:
        return "%s（原文第 %s 页）" % (caption, src_page)
    return caption


def _add_figure_caption(
    slide,
    chart: Dict[str, Any],
    fid: str,
    area: Dict[str, float],
    rules: Dict[str, Any],
    resolver: FontResolver,
    slide_h: float,
    footer_top: float,
) -> Dict[str, Any]:
    """在图区下方补一行图注，让图有编号、题名和出处，而不是一张孤图。

    位置必须夹在"图区下方 ~ 页脚上边界"之间：模板正文框若本身贴近页底，
    直接按 area 底部加会写出页面（示例模板就出现过 top=7.53 / 页高 7.5）。
    """
    text = _figure_caption_text(chart, fid)
    size = float(rules.get("caption_font_pt", 12))
    height = 0.34
    top = area["top"] + area["height"] + 0.06
    top = min(top, footer_top - height - 0.02, slide_h - height - 0.08)
    top = max(top, area["top"] + 0.2)
    box = _add_textbox(slide, area["left"], top, area["width"], height, text, size, resolver, "caption")
    for para in box.text_frame.paragraphs:
        para.alignment = PP_ALIGN.CENTER
    return {"text": text, "top_in": round(top, 3), "font_pt": size}


def _add_textbox(slide, left: float, top: float, width: float, height: float, text: str, size_pt: float, resolver: FontResolver, font_key: str):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    run = tf.paragraphs[0].add_run()
    run.text = protect_line_breaks(text)
    run.font.size = Pt(size_pt)
    pair = resolver.pair(font_key)
    _set_east_asian_font(run, pair.get("east_asian"))
    return box


def _shape_font_pt(shape, default: float) -> float:
    """取文本框原有字号作为套版页的字号上限；取不到用默认值。"""
    try:
        for para in shape.text_frame.paragraphs:
            for run in para.runs:
                if run.font.size is not None:
                    return float(run.font.size.pt)
    except Exception:  # noqa: BLE001
        pass
    return float(default)


def _shape_box_in(shape, fallback_w: float, fallback_h: float) -> Dict[str, float]:
    try:
        w = emu_to_in(int(shape.width))
        h = emu_to_in(int(shape.height))
    except Exception:  # noqa: BLE001
        return {"w": fallback_w, "h": fallback_h}
    if w <= 0.2 or h <= 0.2:
        return {"w": fallback_w, "h": fallback_h}
    return {"w": w, "h": h}


def _shape_rect_in(shape, fallback: Dict[str, float]) -> Dict[str, float]:
    """取形状的 left/top/width/height（英寸）；继承值缺失时逐项回退。"""
    out = dict(fallback)
    if shape is None:
        return out
    for key in ("left", "top", "width", "height"):
        try:
            out[key] = emu_to_in(int(getattr(shape, key)))
        except Exception:  # noqa: BLE001
            continue
    if out.get("width", 0) <= 0.2 or out.get("height", 0) <= 0.2:
        out["width"] = fallback["width"]
        out["height"] = fallback["height"]
    return out


def _image_aspect_ratio(img_path) -> Optional[float]:
    """图片原始宽高比（w/h）。取不到返回 None，调用方就不做等比换算。"""
    try:
        from pptx.parts.image import Image as _PptxImage

        w, h = _PptxImage.from_file(str(img_path)).size
        return float(w) / float(h) if h else None
    except Exception:  # noqa: BLE001
        return None


def _inheritance_record(slide, stencil_info: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    layout = slide.slide_layout
    master = layout.slide_master
    ph_elements = slide._element.xpath(".//p:ph")
    idxs = []
    for el in ph_elements:
        idxs.append(el.get("idx"))
    rel_targets = []
    for rel in slide.part.rels.values():
        if "slideLayout" in str(rel.reltype):
            rel_targets.append(str(rel.target_part.partname))
    rec = {
        "layout_name": getattr(layout, "name", ""),
        "layout_part": str(layout.part.partname),
        "master_name": getattr(master, "name", ""),
        "master_part": str(master.part.partname),
        "slide_layout_rels": rel_targets,
        "placeholder_idx_in_slide_xml": idxs,
        "placeholder_count": len(idxs),
        "layout_inherited": len(rel_targets) > 0 and len(idxs) > 0,
    }
    if stencil_info is not None:
        rec["stencil"] = stencil_info
        # 套版页的判据是"模板图形是否被真实复制"，占位符不是必要条件。
        rec["layout_inherited"] = len(rel_targets) > 0 and (
            len(idxs) > 0 or bool(stencil_info.get("template_visual_preserved"))
        )
    return rec


# 只对封面页与正文页启用套版；图表页、目录页等仍按原逻辑处理。
# 判定用 layout_key（版式类别），因为 page_type 是语义标签（outline/question/…），
# 同一语义页型可能落在不同版式上。
STENCIL_BY_LAYOUT_KEY = {
    "cover": "cover",
    "content": "content",
    # 图表页用正文模具套版：模板的色块/装饰带要保留，图放正文框右侧划出的图区。
    "figure": "content",
}


def build(
    template_path: str,
    plan: Dict[str, Any],
    chart_manifest: Dict[str, Any],
    out_path: str,
    rules: Dict[str, Any],
    resolver: FontResolver,
) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    # 模板自带页可能是需要保留外观的"模具页"，不能先整包删掉再按版式新建：
    # 手工排版型模板的校徽/色块/装饰线都画在页面上，母版与版式是空骨架。
    # 因此先在同一个包里打开模板，套版完成后统一移除原始模板页。
    prs = Presentation(str(template_path))
    template_slide_ids = [int(s.slide_id) for s in prs.slides]
    stencil_index = stencil_mod.pick_stencils(list(prs.slides))
    stencil_slides = {kind: prs.slides[idx] for kind, idx in stencil_index.items()}
    template_slides_removed = 0
    slide_w = emu_to_in(int(prs.slide_width))
    slide_h = emu_to_in(int(prs.slide_height))
    margin = rules.get("safe_margin_in", {})
    safe = {
        "left": float(margin.get("left", 0.6)),
        "top": float(margin.get("top", 0.45)),
        "width": slide_w - float(margin.get("left", 0.6)) - float(margin.get("right", 0.6)),
        "height": slide_h - float(margin.get("top", 0.45)) - float(margin.get("bottom", 0.55)),
    }

    charts_by_id = {c.get("id"): c for c in chart_manifest.get("charts", [])}
    inheritance: List[Dict[str, Any]] = []
    decisions: List[Dict[str, Any]] = []
    fallbacks: List[Dict[str, Any]] = []

    total_pages = len(plan.get("pages", []))
    for page in plan.get("pages", []):
        page_no = int(page.get("page_no", 0))
        page_type = page.get("page_type", "content")
        type_rules = rules.get("page_types", {}).get(page_type, {})
        layout_key = page.get("layout_key", "content")
        # 模板 profile 的页型建议在调用方通过 rules._layout_suggestions 注入
        injected = rules.get("_layout_suggestions", {})
        suggestion = injected.get(layout_key)
        layout_index = int(suggestion["layout_index"]) if suggestion and suggestion.get("layout_index") is not None else None

        stencil_kind = STENCIL_BY_LAYOUT_KEY.get(layout_key)
        src_slide = stencil_slides.get(stencil_kind) if stencil_kind else None
        # 含图页同样套版：模板的色块/校徽/装饰带不该因为"这页有图"就整页丢掉。
        # 图的位置由正文框右侧划出的图区决定（见 _figure_area_from_body），
        # 正文框会先收窄让位，不会与图重叠。
        has_figure = bool(page.get("figure_refs"))
        use_stencil = src_slide is not None
        figure_area: Optional[Dict[str, float]] = None
        if stencil_kind and src_slide is None:
            fallbacks.append(
                {
                    "page": page_no,
                    "type": "stencil_unavailable",
                    "detail": "模板中没有可识别的 %s 模具页，回退到版式新建" % stencil_kind,
                }
            )

        stencil_info: Optional[Dict[str, Any]] = None
        roles: Dict[str, Any] = {}
        if use_stencil:
            layout = src_slide.slide_layout
            layout_index = stencil_mod.layout_global_index(prs, layout)
            cloned = stencil_mod.clone_slide(prs, src_slide, layout)
            slide = cloned["slide"]
            roles = stencil_mod.classify_text_shapes(slide)
            visuals = stencil_mod.count_visual_elements(slide)
            graphics = visuals["pictures"] + visuals["non_text_shapes"]
            stencil_info = {
                "kind": stencil_kind,
                "cloned_from_slide": int(stencil_index.get(stencil_kind, 0)) + 1,
                "shapes_copied": cloned["shapes_copied"],
                "rels_rebound": cloned["rels_rebound"],
                "pictures": visuals["pictures"],
                "non_text_shapes": visuals["non_text_shapes"],
                "template_visual_preserved": graphics > 0,
                "preserved_texts": stencil_mod.preserved_texts(slide),
            }
            if not stencil_info["template_visual_preserved"]:
                fallbacks.append(
                    {
                        "page": page_no,
                        "type": "stencil_graphics_missing",
                        "detail": "模具页未复制到图片或装饰形状，模板视觉可能未生效",
                    }
                )
            role_map = {}
        else:
            if layout_index is None or layout_index >= _total_layouts(prs):
                layout_index = 0
                fallbacks.append(
                    {
                        "page": page_no,
                        "type": "layout_missing",
                        "detail": "版式键 %s 无对应索引，回退到第一个版式" % layout_key,
                    }
                )
            layout = _layout_by_global_index(prs, layout_index)
            role_map = rules.get("_role_maps", {}).get(str(layout_index), {})
            slide = prs.slides.add_slide(layout)

        page_decisions: Dict[str, Any] = {
            "page": page_no,
            "page_type": page_type,
            "layout_index": layout_index,
            "layout_name": getattr(layout, "name", ""),
            "text_fits": [],
            "images": [],
        }
        if stencil_info is not None:
            page_decisions["stencil"] = {
                "kind": stencil_info["kind"],
                "cloned_from_slide": stencil_info["cloned_from_slide"],
            }

        # 标题
        title_paras = [{"text": page.get("title", ""), "bold": True, "level": 0}]
        title_target = roles.get("title") if use_stencil else _placeholder_by_role(slide, role_map, "title")
        if title_target is not None:
            box = _shape_box_in(title_target, safe["width"], 0.9)
            max_pt = _shape_font_pt(title_target, float(type_rules.get("title_font_pt", 30))) if use_stencil else None
            fit = _fit_block(title_paras, box["w"], box["h"], resolver, rules, "heading", is_title=True, max_pt=max_pt)
            _write_paragraphs(title_target.text_frame, title_paras, fit["chosen_size_pt"], resolver, "heading", rules)
            page_decisions["text_fits"].append({"role": "title", **fit, "box_in": box})
            if not fit["fits"]:
                fallbacks.append(
                    {
                        "page": page_no,
                        "type": "title_overflow",
                        "detail": "标题在最小字号 %.1fpt 下仍可能溢出，按原样保留供人工处理" % fit["min_pt"],
                    }
                )
        else:
            _add_textbox(
                slide,
                safe["left"],
                safe["top"],
                safe["width"],
                0.8,
                page.get("title", ""),
                float(type_rules.get("title_font_pt", 30)),
                resolver,
                "heading",
            )
            fallbacks.append({"page": page_no, "type": "title_placeholder_missing", "detail": "使用安全区文本框替代标题占位符"})

        # 正文（主张 + 要点）
        body_paras: List[Dict[str, Any]] = []
        claim = page.get("claim", {})
        is_cover = page_type == "cover"
        if claim.get("text"):
            # 封面正文是副标题，不加"主张："前缀，也不与题名重复
            if is_cover:
                body_paras.append({"text": claim["text"], "level": 0})
            else:
                body_paras.append({"text": "主张：%s" % claim["text"], "bold": True, "level": 0})
        for b in page.get("bullets", []):
            if b.get("text"):
                body_paras.append({"text": "• %s" % b["text"], "level": 1})
        if body_paras:
            body_target = roles.get("body") if use_stencil else _placeholder_by_role(slide, role_map, "body")
            if body_target is not None:
                box = _shape_box_in(body_target, safe["width"] * 0.56, safe["height"] * 0.78)
                try:
                    body_top = emu_to_in(int(body_target.top))
                except Exception:  # noqa: BLE001
                    body_top = safe["top"] + 0.9
            else:
                box = {"w": safe["width"] * 0.56, "h": safe["height"] * 0.78}
                body_top = safe["top"] + 0.9
            if has_figure and use_stencil:
                # 只有套版页才按模板正文框划图区；版式新建页由占位符决定位置，
                # 若在这里也套用模板默认几何，图注会被算到页面外。
                narrow = _narrow_body_for_figure(
                    body_target, box, body_top, slide_w, slide_h, _footer_band_top(rules, slide_h)
                )
                box = {"w": narrow["text_w"], "h": box["h"]}
                figure_area = narrow["figure"]
            # 正文不得写进页脚区：按页脚上边界收紧可用高度，避免文字压到页脚或跑出页面
            box = _clamp_box_height(box, body_top, _footer_band_top(rules, slide_h) - 0.08)
            cover_subtitle = use_stencil and page_type == "cover" and body_target is None
            if cover_subtitle:
                # 封面副标题是一行说明，不能沿用正文区的大高度（否则测量口径偏差）
                box["h"] = min(box["h"], 0.9)
            # 字号上限：模板原设计字号优先，其次全局上限——窄栏里若选到 28pt，
            # "95%CI=5.1%~7.2%" 这种长串会被 PowerPoint 拆成三行；图页再压一档。
            body_cap = float(rules.get("body_max_font_pt", 24))
            if use_stencil and body_target is not None:
                body_cap = min(body_cap, _shape_font_pt(body_target, float(type_rules.get("body_font_pt", 20))))
            if has_figure:
                body_cap = min(body_cap, float(rules.get("figure_page_max_font_pt", 20)))
            fit, kept_paras, dropped, condensed_count = _fit_or_trim(
                body_paras, box["w"], box["h"], resolver, rules, "body", max_pt=body_cap
            )
            if condensed_count:
                body_paras = kept_paras
                fallbacks.append(
                    {
                        "page": page_no,
                        "type": "body_items_condensed",
                        "detail": "正文超出容器，%d 条要点压缩到首个分句（完整表述仍在该页备注里）" % condensed_count,
                    }
                )
            if dropped:
                body_paras = kept_paras
                fallbacks.append(
                    {
                        "page": page_no,
                        "type": "body_items_dropped",
                        "detail": "正文在最小字号 %.1fpt 下仍超出容器，删减 %d 条次要条目以保可读：%s"
                        % (fit["min_pt"], len(dropped), " / ".join(str(d.get("text", ""))[:16] for d in dropped[:3])),
                    }
                )
            if body_target is not None:
                _write_paragraphs(body_target.text_frame, body_paras, fit["chosen_size_pt"], resolver, "body", rules)
            else:
                left = safe["left"]
                top = body_top
                width = box["w"]
                title_shape = roles.get("title") if use_stencil else None
                if title_shape is not None:
                    # 套版封面通常没有副标题框：把副标题放在题名正下方，避免与题名叠字。
                    try:
                        left = emu_to_in(int(title_shape.left))
                        width = emu_to_in(int(title_shape.width))
                        top = emu_to_in(int(title_shape.top)) + emu_to_in(int(title_shape.height)) + 0.12
                    except Exception:  # noqa: BLE001
                        pass
                    top = min(top, slide_h - box["h"] - 0.2)
                shape = _add_textbox(
                    slide,
                    left,
                    top,
                    width,
                    box["h"],
                    "",
                    fit["chosen_size_pt"],
                    resolver,
                    "body",
                )
                _write_paragraphs(shape.text_frame, body_paras, fit["chosen_size_pt"], resolver, "body", rules)
                fallbacks.append({"page": page_no, "type": "body_placeholder_missing", "detail": "使用规则定位文本框替代正文占位符"})
            page_decisions["text_fits"].append({"role": "body", **fit, "box_in": box})
            if not fit["fits"]:
                fallbacks.append(
                    {
                        "page": page_no,
                        "type": "body_overflow",
                        "detail": "正文在最小字号 %.1fpt 下仍超出容器；未压缩到不可读，待人工拆页" % fit["min_pt"],
                    }
                )

        # 套版封面：模板的署名行是示例文案，清空待填，不保留"请输入单位名称"
        if use_stencil and page_type == "cover":
            attr = roles.get("attribution")
            if attr is not None:
                try:
                    attr.text_frame.clear()
                    fallbacks.append(
                        {
                            "page": page_no,
                            "type": "stencil_attribution_cleared",
                            "detail": "模板署名行为示例文案（单位/科室/姓名），已清空待填",
                        }
                    )
                except Exception as exc:  # noqa: BLE001
                    fallbacks.append({"page": page_no, "type": "stencil_attribution_clear_failed", "detail": str(exc)})

        # 图表
        for fid in page.get("figure_refs", []):
            chart = charts_by_id.get(fid)
            if not chart:
                fallbacks.append({"page": page_no, "type": "chart_missing", "detail": "图号 %s 无对应适配文件" % fid})
                continue
            img_path = chart.get("adapted_path")
            if not img_path or not Path(img_path).exists():
                fallbacks.append({"page": page_no, "type": "chart_file_missing", "detail": str(img_path)})
                continue
            pic_ph = None
            if figure_area is None:
                pic_ph = _placeholder_by_role(slide, role_map, "picture") or _placeholder_by_role(slide, role_map, "chart")
            # 先记下 idx/名称：insert_picture 一旦失败，wrapper 会进入不可读状态，
            # 事后再取 idx 会抛 'NoneType' object has no attribute 'ph'，就定位不到占位符了。
            ph_idx = None
            ph_name = None
            if pic_ph is not None:
                try:
                    ph_idx = int(pic_ph.placeholder_format.idx)
                except Exception:  # noqa: BLE001
                    ph_idx = None
                ph_name = getattr(pic_ph, "name", None)
            placed = False
            if pic_ph is not None:
                try:
                    pic_ph.insert_picture(img_path)
                    page_decisions["images"].append({"id": fid, "mode": "picture_placeholder", "idx": ph_idx})
                    placed = True
                except Exception as exc:  # noqa: BLE001
                    # 版式侧缺同名 picture 占位符时，insert_picture 会先把 image part 写进 OOXML 包、
                    # 再在替换占位符时抛错。结果是"包里有图、页面上没图"，只记日志会让图表页静默变空白。
                    fallbacks.append(
                        {
                            "page": page_no,
                            "type": "picture_placeholder_fallback",
                            "detail": "insert_picture 失败，改按占位符几何位置直接插图：%s" % exc,
                        }
                    )
            if not placed:
                container = chart_manifest.get("container_in", {})
                fb_w = float(container.get("width", safe["width"] * 0.55))
                fb_h = float(container.get("height", safe["height"] * 0.7))
                if figure_area is not None:
                    rect = dict(figure_area)
                elif pic_ph is not None:
                    rect = _shape_rect_in(
                        pic_ph,
                        {"left": safe["left"] + safe["width"] - fb_w, "top": safe["top"] + 0.9, "width": fb_w, "height": fb_h},
                    )
                else:
                    rect = {
                        "left": max(safe["left"] + safe["width"] - fb_w, 0.2),
                        "top": safe["top"] + 0.9,
                        "width": min(fb_w, safe["width"]),
                        "height": min(fb_h, safe["height"] * 0.8),
                    }
                # 等比缩放：只按"能放下的那一维"定尺寸，绝不分别给宽高（那会拉伸变形）
                w, h = rect["width"], rect["height"]
                ratio = _image_aspect_ratio(img_path)
                if ratio:
                    if w / h > ratio:
                        w = h * ratio
                    else:
                        h = w / ratio
                left = rect["left"] + max(0.0, (rect["width"] - w) / 2.0)
                top = rect["top"] + max(0.0, (rect["height"] - h) / 2.0)
                left = max(0.2, min(left, slide_w - w - 0.2))
                top = max(0.2, min(top, _footer_band_top(rules, slide_h) - h - 0.06))
                top = max(top, 0.2)
                try:
                    slide.shapes.add_picture(img_path, Inches(left), Inches(top), width=Inches(w), height=Inches(h))
                    placed = True
                    page_decisions["images"].append(
                        {"id": fid, "mode": "shape_rect_picture" if pic_ph is not None else "safe_area_textbox_fallback",
                         "left_in": left, "top_in": top, "width_in": w, "height_in": h}
                    )
                except Exception as exc:  # noqa: BLE001
                    fallbacks.append({"page": page_no, "type": "picture_insert_failed", "detail": str(exc)})
                if placed and figure_area is not None:
                    # 图下补题注：编号 + 原题名 + 原文页码，图不再是"孤图"
                    cap = _add_figure_caption(
                        slide, chart, fid, figure_area, rules, resolver, slide_h, _footer_band_top(rules, slide_h)
                    )
                    if page_decisions["images"]:
                        page_decisions["images"][-1]["caption"] = cap
                if pic_ph is not None:
                    # 占位符已降级为真实图片：删掉空占位符，避免页面上留一个"单击插入图片"的空框。
                    # 不能只靠 wrapper 的 _element：insert_picture 失败后该元素可能已脱离树，
                    # getparent() 为 None，删除会静默失败，页面上仍留空框。
                    ok_remove = _remove_placeholder(slide, pic_ph, ph_idx, ph_name)
                    if ok_remove:
                        fallbacks.append(
                            {"page": page_no, "type": "picture_placeholder_replaced", "detail": "空图片占位符已移除，改由真实图片占据同一区域"}
                        )
                    else:
                        fallbacks.append(
                            {"page": page_no, "type": "picture_placeholder_remove_failed", "detail": "空图片占位符未能移除，页面上会残留空白图片框"}
                        )

        # 页脚与页码
        footer_rules = rules.get("footer", {})
        if type_rules.get("show_footer", True) and footer_rules.get("enabled", True):
            f_ph = _placeholder_by_role(slide, role_map, "footer")
            if f_ph is not None:
                f_ph.text_frame.text = str(footer_rules.get("text", ""))
                for p in f_ph.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.size = Pt(float(footer_rules.get("font_pt", 10)))
            else:
                pos = footer_rules.get("position_in", {})
                f_left = float(margin.get("left", 0.62))
                f_width = min(float(pos.get("width", 8)), slide_w - f_left - 0.2)
                f_height = float(pos.get("height", 0.3))
                f_top = min(float(pos.get("top", slide_h - 0.48)), slide_h - f_height - 0.05)
                _add_textbox(
                    slide,
                    f_left,
                    f_top,
                    f_width,
                    f_height,
                    str(footer_rules.get("text", "")),
                    float(footer_rules.get("font_pt", 10)),
                    resolver,
                    "caption",
                )
                fallbacks.append({"page": page_no, "type": "footer_placeholder_missing", "detail": "按规则位置添加页脚文本框"})

        pn_rules = rules.get("page_number", {})
        if type_rules.get("show_page_number", True) and pn_rules.get("enabled", True):
            text = str(pn_rules.get("format", "{n} / {total}")).format(n=page_no, total=total_pages)
            pn_ph = _placeholder_by_role(slide, role_map, "page_number")
            if pn_ph is not None:
                pn_ph.text_frame.text = text
                for p in pn_ph.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.size = Pt(float(pn_rules.get("font_pt", 10)))
            else:
                pos = pn_rules.get("position_in", {})
                pn_width = float(pos.get("width", 1.0))
                pn_left = min(float(pos.get("left", slide_w - 1.6)), slide_w - pn_width - 0.2)
                pn_height = float(pos.get("height", 0.3))
                pn_top = min(float(pos.get("top", slide_h - 0.48)), slide_h - pn_height - 0.05)
                _add_textbox(
                    slide,
                    pn_left,
                    pn_top,
                    pn_width,
                    pn_height,
                    text,
                    float(pn_rules.get("font_pt", 10)),
                    resolver,
                    "caption",
                )
                fallbacks.append({"page": page_no, "type": "page_number_placeholder_missing", "detail": "按规则位置添加页码文本框"})

        # 讲稿 / 备注
        try:
            slide.notes_slide.notes_text_frame.text = str(page.get("notes", ""))
        except Exception as exc:  # noqa: BLE001
            fallbacks.append({"page": page_no, "type": "notes_write_failed", "detail": str(exc)})

        inheritance.append({"page": page_no, **_inheritance_record(slide, stencil_info)})
        decisions.append(page_decisions)

    # 全部内容页生成完毕后再移除模板自带页：它们只作为模具，不应出现在成品里。
    template_slides_removed = stencil_mod.drop_slides(prs, template_slide_ids)

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))

    report = {
        "pptx": {"path": str(out), "sha256": sha256_file(out), "size_bytes": out.stat().st_size},
        "slides": inheritance,
        "decisions": decisions,
        "fallbacks": fallbacks,
        "slide_size_in": {"width": slide_w, "height": slide_h},
        "template_slides_removed": template_slides_removed,
        "theme_font_policy": "未显式指定的字体/颜色保持模板主题继承；仅字号按 layout_rules 设置。",
        "stencil_pages": [s["page"] for s in inheritance if s.get("stencil")],
        "notes": [
            "template_slides_removed 记录生成后移除的模板自带页数；移除发生在全部内容页生成之后。",
            "stencil 字段存在表示该页由模板自带页克隆而来（套版），template_visual_preserved 表示图片/装饰形状已被真实复制。",
            "inheritance.layout_inherited=true 表示该页存在 slideLayout 关系，且占位符或模板图形至少有一项成立。",
            "text_fits.attempts 记录字号阶梯逐档测量结果，可复算；套版页的字号上限取模板原字号。",
        ],
    }
    return report, {"inheritance": inheritance, "decisions": decisions, "fallbacks": fallbacks}


def main(argv: List[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="生成可编辑 PPTX")
    ap.add_argument("--template", required=True)
    ap.add_argument("--deck-plan", required=True)
    ap.add_argument("--chart-manifest", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--run-dir", required=True)
    ap.add_argument("--template-profile")
    ap.add_argument("--rules", default="config/layout_rules.json")
    ap.add_argument("--font-config", default="config/font_pairs.json")
    args = ap.parse_args(argv)

    rules = read_json(args.rules)
    if args.template_profile and Path(args.template_profile).exists():
        tpl = read_json(args.template_profile)
        rules["_layout_suggestions"] = tpl.get("page_type_suggestions", {})
        rules["_role_maps"] = {
            str(l.get("global_index")): {
                int(p["idx"]): p.get("role", "body")
                for p in l.get("placeholders", [])
                if p.get("idx") is not None
            }
            for l in tpl.get("layouts", [])
        }
    resolver = FontResolver(args.font_config)
    plan = read_json(args.deck_plan)
    manifest = read_json(args.chart_manifest)
    report, _ = build(args.template, plan, manifest, args.out, rules, resolver)
    write_json(Path(args.run_dir) / "inheritance_report.json", report)
    print("[build_pptx] slides=%d out=%s fallbacks=%d" % (len(report["slides"]), args.out, len(report["fallbacks"])))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
