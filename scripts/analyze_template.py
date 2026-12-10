#!/usr/bin/env python3
# -*- coding: utf-8 -*-
""" analyze_template.py — 解析指定 PPTX 模板的母版 / 版式 / 占位符结构。

目的：把「模板是否真的被套用」变成可复核事实。输出 template_profile.json，
记录 slide_size、主题字体与主题色、每个母版与版式的占位符清单（idx/type/
坐标/继承的字号与颜色），以及页型到版式索引的建议映射。

用法：
  python analyze_template.py --template <template.pptx> --out <template_profile.json>
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from typing import Any, Dict, List

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import (  # noqa: E402
    emu_to_in,
    require_pptx,
    sha256_file,
    write_json,
)

PP_ALIGN = None
MSO_SHAPE_TYPE = None
try:
    from pptx.enum.shapes import PP_PLACEHOLDER, MSO_SHAPE_TYPE  # noqa: E402

    PP_ALIGN = PP_PLACEHOLDER
except Exception:  # pragma: no cover - 兼容不同 python-pptx 版本
    PP_ALIGN = None


PLACEHOLDER_ROLE_HINTS = {
    "TITLE": "title",
    "CENTER_TITLE": "title",
    "SUBTITLE": "subtitle",
    "BODY": "body",
    "OBJECT": "body",
    "CONTENT": "body",
    "TEXT": "body",
    "PICTURE": "picture",
    "CHART": "chart",
    "TABLE": "table",
    "SLIDE_NUMBER": "page_number",
    "FOOTER": "footer",
    "DATE": "date",
}


def _placeholder_type(ph) -> str:
    try:
        pf = ph.placeholder_format
        val = pf.type
        return getattr(val, "name", str(val)) or str(val)
    except Exception:
        return "UNKNOWN"


def _infer_role(ph, ph_type: str) -> str:
    name = (getattr(ph, "name", "") or "").lower()
    for key in ("foot", "页脚"):
        if key in name:
            return "footer"
    for key in ("page", "页码", "number", "slide number"):
        if key in name:
            return "page_number"
    for key in ("date", "日期"):
        if key in name:
            return "date"
    for key in ("pic", "图片", "image", "图"):
        if key in name:
            return "picture"
    for key in ("chart", "图表"):
        if key in name:
            return "chart"
    for key in ("table", "表格"):
        if key in name:
            return "table"
    for key in ("subtitle", "副标题"):
        if key in name:
            return "subtitle"
    for key in ("title", "标题"):
        if key in name:
            return "title"
    return PLACEHOLDER_ROLE_HINTS.get(ph_type.upper(), "body")


def _shape_style(shape) -> Dict[str, Any]:
    """读取形状的首段字号/字体/颜色（读不到则返回 None，绝不猜测）。"""
    out: Dict[str, Any] = {
        "font_name": None,
        "font_size_pt": None,
        "font_color": None,
        "theme_color": None,
    }
    try:
        tf = shape.text_frame
        if tf is None:
            return out
        for para in tf.paragraphs:
            for run in para.runs:
                if run.font.size is not None:
                    out["font_size_pt"] = round(run.font.size.pt, 2)
                if run.font.name:
                    out["font_name"] = run.font.name
                try:
                    color = run.font.color
                    if color and color.type is not None:
                        out["theme_color"] = getattr(getattr(color, "theme_color", None), "name", None)
                        if color.rgb is not None:
                            out["font_color"] = str(color.rgb)
                except Exception:
                    pass
                if out["font_size_pt"] or out["font_name"]:
                    break
            if out["font_size_pt"] or out["font_name"]:
                break
    except Exception:
        pass
    return out


def _shape_info(shape) -> Dict[str, Any]:
    info: Dict[str, Any] = {
        "name": getattr(shape, "name", ""),
        "shape_type": getattr(getattr(shape, "shape_type", None), "name", str(getattr(shape, "shape_type", ""))),
        "left_in": emu_to_in(int(shape.left)) if shape.left is not None else None,
        "top_in": emu_to_in(int(shape.top)) if shape.top is not None else None,
        "width_in": emu_to_in(int(shape.width)) if shape.width is not None else None,
        "height_in": emu_to_in(int(shape.height)) if shape.height is not None else None,
    }
    is_ph = False
    try:
        is_ph = shape.is_placeholder
    except Exception:
        pass
    if is_ph:
        ph_type = _placeholder_type(shape)
        try:
            idx = shape.placeholder_format.idx
        except Exception:
            idx = None
        info.update(
            {
                "is_placeholder": True,
                "idx": idx,
                "ph_type": ph_type,
                "role": _infer_role(shape, ph_type),
            }
        )
    else:
        info["is_placeholder"] = False
    info.update(_shape_style(shape))
    return info


def _theme_info(prs) -> Dict[str, Any]:
    """从主题的 XML 中读取 fontScheme / clrScheme，缺则留空。"""
    result: Dict[str, Any] = {"theme_part": None, "major_font": None, "minor_font": None, "colors": {}}
    try:
        masters = list(prs.slide_masters)
        if not masters:
            return result
        master_part = masters[0].part
        theme_part = None
        for rel in master_part.rels.values():
            if "theme" in str(rel.reltype).lower():
                theme_part = rel.target_part
                break
        if theme_part is None:
            return result
        result["theme_part"] = str(theme_part.partname)
        root = theme_part._element
        ns = {
            "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        }
        major = root.find(".//a:fontScheme/a:majorFont/a:latin", ns)
        minor = root.find(".//a:fontScheme/a:minorFont/a:latin", ns)
        result["major_font"] = major.get("typeface") if major is not None else None
        result["minor_font"] = minor.get("typeface") if minor is not None else None
        ea = root.find(".//a:fontScheme/a:minorFont/a:ea", ns)
        result["minor_east_asian_font"] = ea.get("typeface") if ea is not None else None
        scheme = root.find(".//a:clrScheme", ns)
        if scheme is not None:
            for child in scheme:
                tag = child.tag.split("}")[-1]
                color_node = child[0] if len(child) else None
                if color_node is None:
                    continue
                val = color_node.get("val") or color_node.get("lastClr")
                if val:
                    result["colors"][tag] = val
    except Exception as exc:  # noqa: BLE001
        result["error"] = "theme parse failed: %s" % exc
    return result


def _suggest_layouts(layouts: List[Dict[str, Any]]) -> Dict[str, Any]:
    """按版式名称和占位符组合给出页型建议（可被 config 覆盖）。"""
    suggestions: Dict[str, Any] = {
        "cover": None,
        "section": None,
        "content": None,
        "two_column": None,
        "figure": None,
        "table": None,
        "blank": None,
    }
    scored: Dict[str, List[tuple]] = {k: [] for k in suggestions}

    for item in layouts:
        idx = item["index"]
        name = (item.get("name") or "").lower()
        roles = {p.get("role") for p in item.get("placeholders", [])}
        n = len(item.get("placeholders", []))

        def add(key: str, score: int, reason: str) -> None:
            scored[key].append((score, idx, reason))

        if "title" in roles and "subtitle" in roles:
            add("cover", 5, "title+subtitle placeholders")
        if any(k in name for k in ("title slide", "封面", "cover", "title page")):
            add("cover", 6, "layout name suggests cover")
        if any(k in name for k in ("section", "节标题", "章节")):
            add("section", 6, "layout name suggests section")
        if "title" in roles and "body" in roles:
            add("content", 5, "title+body placeholders")
        if sum(1 for p in item.get("placeholders", []) if p.get("role") == "body") >= 2:
            add("two_column", 5, "multiple body placeholders")
        if "picture" in roles or "chart" in roles:
            add("figure", 6, "picture/chart placeholder")
        if any(k in name for k in ("picture", "图", "image", "figure")):
            add("figure", 4, "layout name suggests figure")
        if "table" in roles or any(k in name for k in ("table", "表格")):
            add("table", 6, "table placeholder or name")
        if n == 0:
            add("blank", 5, "no placeholders")

    for key, candidates in scored.items():
        if not candidates:
            continue
        candidates.sort(key=lambda t: (-t[0], t[1]))
        score, idx, reason = candidates[0]
        suggestions[key] = {"layout_index": idx, "score": score, "reason": reason}
    return suggestions


def analyze(template_path: str) -> Dict[str, Any]:
    pptx = require_pptx()
    Presentation = pptx.Presentation
    path = Path(template_path).resolve()
    if not path.exists():
        raise FileNotFoundError("模板文件不存在：%s" % path)

    prs = Presentation(str(path))
    masters: List[Dict[str, Any]] = []
    flat_layouts: List[Dict[str, Any]] = []

    for mi, master in enumerate(prs.slide_masters):
        master_item: Dict[str, Any] = {
            "index": mi,
            "name": getattr(master, "name", ""),
            "layouts": [],
        }
        try:
            master_item["shapes"] = [_shape_info(s) for s in master.shapes]
        except Exception as exc:  # noqa: BLE001
            master_item["shapes_error"] = str(exc)
        for li, layout in enumerate(master.slide_layouts):
            item: Dict[str, Any] = {
                "index": li,
                "master_index": mi,
                "name": getattr(layout, "name", ""),
                "placeholders": [],
                "other_shapes": [],
            }
            for shape in layout.shapes:
                info = _shape_info(shape)
                if info.get("is_placeholder"):
                    item["placeholders"].append(info)
                else:
                    item["other_shapes"].append(info)
            master_item["layouts"].append(item)
            flat = dict(item)
            flat["global_index"] = len(flat_layouts)
            flat_layouts.append(flat)
        masters.append(master_item)

    # 兼容通过 prs.slide_layouts 直接枚举的情形（多数模板只有一个母版）
    if not flat_layouts:
        for li, layout in enumerate(prs.slide_layouts):
            item = {
                "index": li,
                "master_index": 0,
                "global_index": li,
                "name": getattr(layout, "name", ""),
                "placeholders": [],
                "other_shapes": [],
            }
            for shape in layout.shapes:
                info = _shape_info(shape)
                (item["placeholders"] if info.get("is_placeholder") else item["other_shapes"]).append(info)
            flat_layouts.append(item)
            if masters:
                masters[0]["layouts"].append(item)

    return {
        "template": {
            "path": str(path),
            "sha256": sha256_file(path),
            "size_bytes": path.stat().st_size,
        },
        "tool": {
            "python_pptx_version": getattr(pptx, "__version__", "unknown"),
        },
        "slide_size": {
            "width_emu": int(prs.slide_width),
            "height_emu": int(prs.slide_height),
            "width_in": emu_to_in(int(prs.slide_width)),
            "height_in": emu_to_in(int(prs.slide_height)),
        },
        "theme": _theme_info(prs),
        "masters": masters,
        "layouts": flat_layouts,
        "page_type_suggestions": _suggest_layouts(flat_layouts),
        "notes": [
            "page_type_suggestions 为启发式建议；实际映射以 config/layout_rules.json 与 deck_plan.json 为准。",
            "字体/颜色为模板中显式记录的值；未显式记录时留空，生成阶段继承主题而非硬编码。",
        ],
    }


def main(argv: List[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="分析 PPTX 模板结构并输出可复核的 profile")
    ap.add_argument("--template", required=True, help="模板 .pptx 路径")
    ap.add_argument("--out", required=True, help="输出 template_profile.json 路径")
    args = ap.parse_args(argv)

    profile = analyze(args.template)
    write_json(args.out, profile)
    print(
        "[analyze_template] masters=%d layouts=%d out=%s"
        % (len(profile["masters"]), len(profile["layouts"]), args.out)
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
