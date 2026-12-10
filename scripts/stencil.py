#!/usr/bin/env python3
# -*- coding: utf-8 -*-
""" stencil.py — 以模板自带页为模具克隆页面（套版），保留模板的真实图形与文字装饰。

为什么需要它：
    很多中文汇报模板（医院、学校、院所）的视觉设计并不在母版/版式里，
    而是直接画在几张示例页上——校徽、色块、装饰线、校训文字、底纹。
    这类模板的母版只有空占位符、版式里 0 张图片。若按"删掉模板页 + 用版式新建"
    的做法生成，继承关系检查能全过，但产出是一张白纸，视觉上完全没用到模板。

本模块的做法：
    1) 给模板自带页按页型分类（封面 / 目录 / 章节 / 正文 / 结尾）；
    2) 复制所选模具页的整个形状树（图片、组合、线条、文本框）到新页；
    3) 重新绑定 r:embed / r:id 关系，使图片 part 被新页正确引用；
    4) 只替换标题、正文等文本，其余装饰原样保留。

适用范围与边界：
    - 仅在模板确实存在可识别的模具页时启用；识别不到就回退到版式新建路径；
    - 不做任何图形重绘、重排或美化，避免伪造模板风格。
"""

from __future__ import annotations

import re
from copy import deepcopy
from typing import Any, Dict, List, Optional

from pptx.oxml.ns import qn

R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

SHAPE_TAGS = (
    qn("p:sp"),
    qn("p:pic"),
    qn("p:graphicFrame"),
    qn("p:cxnSp"),
    qn("p:grpSp"),
)

# 页型识别：标记越靠前优先级越高。匹配前会去掉空白并转小写。
KIND_MARKERS: List[tuple] = [
    ("ending", ("谢谢", "感谢聆听", "感谢垂听", "敬请指正", "thank you")),
    ("toc", ("目录", "contents", "汇报提纲")),
    ("section", ("章节名称", "章节标题", "第一部分", "part ")),
    ("cover", ("演示标题", "汇报题目", "汇报人", "单位名称", "姓名", "副标题", "presented by")),
    ("content", ("页面标题", "正文内容", "在此处输入", "点击此处添加", "请输入标题")),
]

# 文本框角色识别：先判署名行，再判正文，最后判标题。
ROLE_MARKERS: List[tuple] = [
    ("attribution", ("单位名称", "科室", "姓名", "汇报人", "作者", "院系", "指导老师")),
    ("body", ("正文内容", "正文", "在此处输入", "点击此处添加", "请输入内容")),
    ("title", ("演示标题", "页面标题", "标题", "题目")),
]

DECORATIVE_MARKERS = ("厚德", "校训", "院训", "愿景", "使命")


def _norm(text: str) -> str:
    return re.sub(r"\s+", "", (text or "")).lower()


def shape_text(shape: Any) -> str:
    try:
        if shape.has_text_frame:
            return shape.text_frame.text or ""
    except Exception:  # noqa: BLE001
        pass
    return ""


def slide_all_text(slide: Any) -> str:
    parts = []
    for shape in slide.shapes:
        t = shape_text(shape)
        if t:
            parts.append(t)
    return "\n".join(parts)


def classify_slide(slide: Any) -> str:
    """按页内文案判断该模板页的页型；识别不出返回 other。"""
    text = _norm(slide_all_text(slide))
    for kind, markers in KIND_MARKERS:
        for marker in markers:
            if _norm(marker) in text:
                return kind
    return "other"


def pick_stencils(slides: List[Any]) -> Dict[str, int]:
    """返回 {页型: 模板页序号}，每种页型取第一张命中的页。

    分类依据是页内文案标记。模板若以纯背景图或纯装饰页为主（没有"目录""结束"
    这类字样），可能一页都认不出来，整套就退化成白底页——而设计恰好画在那些页上。
    因此兜底：首页当封面、文字形状最多的一页当正文。
    """
    found: Dict[str, int] = {}
    for idx, slide in enumerate(slides):
        kind = classify_slide(slide)
        if kind != "other" and kind not in found:
            found[kind] = idx
    if not slides:
        return found
    if "cover" not in found:
        found["cover"] = 0
    if "content" not in found:
        best_idx = None
        best_n = 0
        for idx, slide in enumerate(slides):
            if found.get("cover") == idx:
                continue
            n = sum(
                1
                for sh in slide.shapes
                if getattr(sh, "has_text_frame", False) and shape_text(sh).strip()
            )
            if n > best_n:
                best_idx, best_n = idx, n
        found["content"] = best_idx if best_idx is not None else min(1, len(slides) - 1)
    return found


def classify_text_shapes(slide: Any) -> Dict[str, Any]:
    """为页内文本框分配角色，返回 {role: shape}；装饰性文字不进结果。"""
    roles: Dict[str, Any] = {}
    for shape in slide.shapes:
        text = shape_text(shape)
        if not text.strip():
            continue
        norm = _norm(text)
        if any(m in norm for m in DECORATIVE_MARKERS):
            continue
        for role, markers in ROLE_MARKERS:
            if role in roles:
                continue
            if any(_norm(m) in norm for m in markers):
                roles[role] = shape
                break
    return roles


def _rebind_relationships(element, src_slide: Any, dst_slide: Any) -> int:
    """把复制过来的元素里的 r:embed / r:id 重新指向新页自己的关系。"""
    src_part = src_slide.part
    mapping: Dict[str, str] = {}
    rebound = 0
    for node in element.iter():
        for attr, value in list(node.attrib.items()):
            if not attr.startswith("{%s}" % R_NS):
                continue
            if value in mapping:
                node.set(attr, mapping[value])
                continue
            try:
                rel = src_part.rels[value]
            except KeyError:
                continue
            try:
                if rel.is_external:
                    new_rid = dst_slide.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
                else:
                    new_rid = dst_slide.part.relate_to(rel.target_part, rel.reltype)
            except Exception:  # noqa: BLE001
                continue
            mapping[value] = new_rid
            node.set(attr, new_rid)
            rebound += 1
    return rebound


def clone_slide(prs: Any, src_slide: Any, dst_layout: Any) -> Dict[str, Any]:
    """以 src_slide 为模具，在 prs 末尾生成一张保留其全部图形的新页。"""
    dst = prs.slides.add_slide(dst_layout)
    sp_tree = dst.shapes._spTree
    for el in list(sp_tree):
        if el.tag in SHAPE_TAGS:
            sp_tree.remove(el)

    copied = 0
    rebound = 0
    for el in src_slide.shapes._spTree:
        if el.tag not in SHAPE_TAGS:
            continue
        new_el = deepcopy(el)
        rebound += _rebind_relationships(new_el, src_slide, dst)
        sp_tree.append(new_el)
        copied += 1

    return {"slide": dst, "shapes_copied": copied, "rels_rebound": rebound}


def count_visual_elements(slide: Any) -> Dict[str, int]:
    """统计页内视觉元素：图片数、非文本形状数、文本形状数。"""
    pictures = 0
    non_text = 0
    text_shapes = 0
    for shape in slide.shapes:
        try:
            is_pic = shape.shape_type is not None and int(shape.shape_type) == 13
        except Exception:  # noqa: BLE001
            is_pic = False
        if is_pic:
            pictures += 1
            continue
        if shape_text(shape).strip():
            text_shapes += 1
        else:
            non_text += 1
    return {"pictures": pictures, "non_text_shapes": non_text, "text_shapes": text_shapes}


def preserved_texts(slide: Any, exclude: Optional[List[str]] = None) -> List[str]:
    """收集页内未被替换的文案（装饰性文字），供自检跳过字号下限判定。"""
    skip = set(exclude or [])
    out: List[str] = []
    for shape in slide.shapes:
        text = shape_text(shape).strip()
        if text and text not in skip:
            out.append(text)
    return out


def drop_slides(prs: Any, slide_ids: List[int]) -> int:
    """移除模板自带的模具页，同时断开关系，避免留下悬空引用。"""
    sld_id_lst = prs.slides._sldIdLst
    drop = set(int(i) for i in slide_ids)
    removed = 0
    for sld_id in list(sld_id_lst):
        if int(sld_id.id) in drop:
            try:
                prs.part.drop_rel(sld_id.rId)
            except Exception:  # noqa: BLE001
                pass
            sld_id_lst.remove(sld_id)
            removed += 1
    return removed


def layout_global_index(prs: Any, layout: Any) -> int:
    """返回版式在全部母版中的全局序号，与 template_profile 的口径一致。"""
    count = 0
    for master in prs.slide_masters:
        for lay in master.slide_layouts:
            if lay.part.partname == layout.part.partname:
                return count
            count += 1
    return 0
