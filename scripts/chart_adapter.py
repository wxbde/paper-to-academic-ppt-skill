#!/usr/bin/env python3
# -*- coding: utf-8 -*-
""" chart_adapter.py — 图表源文件定位、编号统一与容器等比适配。

策略：
1. 优先从 --figures-dir 按图号匹配图片（支持 图1.png / fig1.png / figure_1.png 等）；
2. 其次从论文 PDF 中按题注所在页抽取内嵌位图；
3. 位图抽不到时，按题注位置把矢量图区域栅格化（需 PyMuPDF；缺失则跳过）；
4. 仍缺失时生成带明确标注的占位图，绝不静默丢图；
5. 统一图号，按容器 contain 缩放，记录缩放比、留白与文件哈希。

用法：
  python chart_adapter.py --paper-profile <json> --template-profile <json> \
      --deck-plan <json> --out-dir <run_dir> [--figures-dir <dir>] \
      [--font-config config/font_pairs.json] [--rules config/layout_rules.json]
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import (  # noqa: E402
    ensure_dir,
    get_pymupdf,
    numbered_id,
    optional_import,
    read_json,
    sha256_file,
    slugify,
    write_json,
)
from layout_engine import PIL, Image, ImageDraw, ImageFont, fit_image_contain  # noqa: E402


def _match_local_image(figures_dir: Path, fid: str) -> Optional[Path]:
    if not figures_dir.exists():
        return None
    digits = re.findall(r"\d+", fid)
    if not digits:
        return None
    num = digits[-1]
    patterns = [
        "%s.*" % fid,
        "fig%s.*" % num,
        "fig_%s.*" % num,
        "figure%s.*" % num,
        "figure_%s.*" % num,
        "图%s.*" % num,
    ]
    for pattern in patterns:
        matches = sorted(figures_dir.glob(pattern))
        for m in matches:
            if m.suffix.lower() in (".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff"):
                return m
    return None


class _PdfImageIndex:
    """按页索引 PDF 内嵌位图，并剔除跨页重复的水印/期刊 logo。

    只用 pypdf（Skill 的声明依赖）：即使环境里没有 PyMuPDF 也能抽到真实
    图表，避免"图表源文件缺失"占位框泛滥。跨页重复出现的同一张图
    （期刊页眉 logo）会被识别并跳过。
    """

    def __init__(self, pdf_path: Path, min_w: int = 320, min_h: int = 200, max_scan: int = 80) -> None:
        self.path = pdf_path
        self.min_w = min_w
        self.min_h = min_h
        self._cache: Dict[int, List[Dict[str, Any]]] = {}
        self.repeated: set = set()
        self.total = 0
        self.reader = None
        self.error = None
        pypdf, err = optional_import("pypdf")
        if pypdf is None:
            self.error = err
            return
        try:
            self.reader = pypdf.PdfReader(str(pdf_path))
            self.total = len(self.reader.pages)
            scan = min(self.total, max_scan)
            seen: Dict[Any, set] = {}
            for i in range(scan):
                for img in self._raw_images(i + 1):
                    seen.setdefault(img["sig"], set()).add(i + 1)
            threshold = max(3, int(0.5 * scan))
            self.repeated = {sig for sig, pages in seen.items() if len(pages) >= threshold}
        except Exception as exc:  # noqa: BLE001
            self.error = "%s: %s" % (type(exc).__name__, exc)

    def _raw_images(self, page_no: int) -> List[Dict[str, Any]]:
        if self.reader is None or not (1 <= page_no <= self.total):
            return []
        out = []
        try:
            page = self.reader.pages[page_no - 1]
            for img in page.images:
                try:
                    data = img.data
                    pil = img.image
                    w, h = pil.size
                except Exception:  # noqa: BLE001
                    continue
                name = getattr(img, "name", "img")
                ext = (Path(name).suffix or ".png").lstrip(".").lower()
                if ext not in ("png", "jpg", "jpeg", "bmp", "tif", "tiff", "gif"):
                    ext = "png"
                out.append(
                    {
                        "sig": (name, len(data), w, h),
                        "name": name,
                        "data": data,
                        "w": w,
                        "h": h,
                        "area": w * h,
                        "ext": ext,
                    }
                )
        except Exception:  # noqa: BLE001
            return []
        return out

    def images(self, page_no: int) -> List[Dict[str, Any]]:
        """该页可用位图（去掉 logo/水印、小图标），按面积降序。"""
        if page_no in self._cache:
            return self._cache[page_no]
        usable = []
        seen_sig = set()
        for img in self._raw_images(page_no):
            if img["sig"] in self.repeated or img["sig"] in seen_sig:
                continue
            if img["w"] < self.min_w or img["h"] < self.min_h:
                continue
            seen_sig.add(img["sig"])
            usable.append(img)
        usable.sort(key=lambda d: -d["area"])
        self._cache[page_no] = usable
        return usable


def _save_page_image(image: Dict[str, Any], out_dir: Path, fid: str) -> Path:
    out = out_dir / ("extracted_%s.%s" % (slugify(fid), image["ext"]))
    out.write_bytes(image["data"])
    return out


def _matrix_multiply(m: List[float], n: List[float]) -> List[float]:
    a, b, c, d, e, f = m
    A, B, C, D, E, F = n
    return [
        a * A + b * C,
        a * B + b * D,
        c * A + d * C,
        c * B + d * D,
        e * A + f * C + E,
        e * B + f * D + F,
    ]


def _page_image_placements(pdf_path: Path, page_no: int) -> Dict[str, Tuple[float, float, float, float]]:
    """解析内容流，返回 {XObject 名: (x0, y0, 宽, 高)}，用于按位置对应图与题注。"""
    pypdf, _ = optional_import("pypdf")
    if pypdf is None:
        return {}
    try:
        from pypdf.generic import ContentStream  # noqa: WPS433 (运行时按需导入)

        reader = pypdf.PdfReader(str(pdf_path))
        if not (1 <= page_no <= len(reader.pages)):
            return {}
        page = reader.pages[page_no - 1]
        stream = ContentStream(page.get_contents(), page.pdf)
        ctm = [1.0, 0.0, 0.0, 1.0, 0.0, 0.0]
        stack: List[List[float]] = []
        placements: Dict[str, Tuple[float, float, float, float]] = {}
        for operands, operator in stream.operations:
            if operator == b"q":
                stack.append(list(ctm))
            elif operator == b"Q":
                ctm = stack.pop() if stack else [1.0, 0.0, 0.0, 1.0, 0.0, 0.0]
            elif operator == b"cm":
                try:
                    ctm = _matrix_multiply([float(v) for v in operands[:6]], ctm)
                except Exception:  # noqa: BLE001
                    continue
            elif operator == b"Do" and operands:
                name = str(operands[0]).lstrip("/")
                placements[name] = (ctm[4], ctm[5], abs(ctm[0]), abs(ctm[3]))
        return placements
    except Exception:  # noqa: BLE001
        return {}


def _page_text_lines(pdf_path: Path, page_no: int) -> List[Dict[str, Any]]:
    """按纵坐标聚合成行，返回 [{y, x, text}]（y 从上到下递减）。"""
    pypdf, _ = optional_import("pypdf")
    if pypdf is None:
        return []
    try:
        reader = pypdf.PdfReader(str(pdf_path))
        if not (1 <= page_no <= len(reader.pages)):
            return []
        page = reader.pages[page_no - 1]
        frags: List[Tuple[float, float, str]] = []

        def visitor(text, cm, tm, font_dict, font_size):  # noqa: ANN001
            stripped = (text or "").strip()
            if stripped:
                frags.append((round(float(tm[5]), 1), float(tm[4]), stripped))

        page.extract_text(visitor_text=visitor)
        rows: Dict[float, List[Tuple[float, str]]] = {}
        for y, x, text in frags:
            rows.setdefault(y, []).append((x, text))
        return [
            # 片段之间补空格，避免 "图 2" 与后面的年份粘成 "图22010"
            {"y": y, "x": min(x for x, _ in items), "text": " ".join(t for _, t in sorted(items))}
            for y, items in sorted(rows.items(), reverse=True)
        ]
    except Exception:  # noqa: BLE001
        return []


CAPTION_NUM_RE = re.compile(r"^\s*图\s*(\d{1,2})(?!\d)")


def _positional_figure_map(
    pdf_path: Path, page_no: int, images: List[Dict[str, Any]]
) -> Dict[str, Dict[str, Any]]:
    """用"图在题注上方"的版式常识，把同页多图与题注按位置配对。

    中文期刊常见同页两图，其中一张是矢量图（无位图可抽）；若按顺序硬套，
    会把森林图错当流程图。这里用内容流坐标做配对，配不上就明确不配。
    """
    placements = _page_image_placements(pdf_path, page_no)
    if not placements:
        return {}
    captions = []
    for line in _page_text_lines(pdf_path, page_no):
        m = CAPTION_NUM_RE.match(line["text"])
        if m:
            captions.append({"num": m.group(1), "y": line["y"], "x": line["x"]})
    if len(captions) < 2:
        return {}
    mapping: Dict[str, Dict[str, Any]] = {}
    used = set()
    for cap in captions:
        best = None
        for img in images:
            if img["sig"] in used:
                continue
            box = placements.get(Path(img["name"]).stem)
            if not box:
                continue
            x0, y0, w, _h = box
            if y0 < cap["y"] - 2:  # 图必须在题注上方
                continue
            if x0 + w < cap["x"] - 20:  # 横向不重叠，不是这张图
                continue
            dist = y0 - cap["y"]
            if dist > 400:
                continue
            if best is None or dist < best[0]:
                best = (dist, img)
        if best is not None:
            used.add(best[1]["sig"])
            mapping[cap["num"]] = best[1]
    return mapping


WIDE_PARAGRAPH_RATIO = 0.33  # 宽度超过页宽该比例的文本块才视为正文段落（图内标签不算）
MIN_REGION_W_PT = 110.0
MIN_REGION_H_PT = 70.0
MIN_VECTOR_PATHS = 3  # 矢量图至少要有若干路径，否则可能是表格边线或装饰线
# 题注编号后通常紧跟全角空格；正文里的「图2显示…」没有这个分隔，用它区分
CAPTION_LINE_RE = re.compile(r"^\s*图\s*\d{1,2}(?!\d)[\u3000\s]")


def _caption_rect(page, fig_num: str) -> Optional[Tuple[float, float, float, float]]:
    """定位「图N」题注行，返回 (x0, y0, x1, y1)（PyMuPDF 坐标：原点左上）。

    按「行」而不是按「块」定位：中文期刊常把「注：…」与题注排进同一文本块，
    块首不是图号，按块会直接找不到题注。
    """
    target = str(int(fig_num)) if str(fig_num).isdigit() else str(fig_num)
    strict: List[Tuple[float, float, float, float]] = []
    loose: List[Tuple[float, float, float, float]] = []
    data = page.get_text("dict") or {}
    for block in data.get("blocks", []):
        for line in block.get("lines", []):
            text = "".join(span.get("text", "") for span in line.get("spans", [])).strip()
            if not text:
                continue
            m = CAPTION_NUM_RE.match(text)
            if not m or m.group(1) != target or len(text) > 120:
                continue
            bbox = line.get("bbox") or (0.0, 0.0, 0.0, 0.0)
            item = (float(bbox[0]), float(bbox[1]), float(bbox[2]), float(bbox[3]))
            (strict if CAPTION_LINE_RE.match(text) else loose).append(item)
    for pool in (strict, loose):
        if pool:
            return min(pool, key=lambda r: r[1])
    # 行级没命中时按词搜索；只有唯一命中才采信，避免正文引用「图2」被当成题注
    try:
        found = page.search_for("图%s" % target)
    except Exception:  # noqa: BLE001
        found = []
    if len(found) == 1:
        r = found[0]
        return (r.x0, r.y0, r.x1, r.y1)
    return None


def _figure_region(
    page, caption: Tuple[float, float, float, float]
) -> Optional[Tuple[Tuple[float, float, float, float], int, int]]:
    """从题注向上找出「图实际占用的区域」，用于栅格化矢量图。

    难点：流程图内部本身就有文字标签，不能拿「题注上方最近的文本块」当上边界，
    否则区域会被压成一条缝。这里只把「足够宽的多字文本块」当正文段落作上边界，
    再把窗口内与题注横向重叠的矢量路径 / 位图 bbox 取并集得到真实外框。
    """
    page_w = float(page.rect.width) or 1.0
    cx0, cy0, cx1, _cy1 = caption
    wide_w = max(120.0, page_w * WIDE_PARAGRAPH_RATIO)

    top_limit = float(page.rect.y0) + 18.0
    for b in page.get_text("blocks") or []:
        bx0, by0, bx1, by1, text = b[0], b[1], b[2], b[3], b[4]
        if by1 > cy0 - 8:
            # 与题注行重叠的块（典型是「注：a 包括…」脚注）不能当上边界，
            # 否则上边界会被推到题注下方，整张图被裁掉
            continue
        if min(bx1, cx1) - max(bx0, cx0) <= 0:  # 与题注不在同一列
            continue
        if (bx1 - bx0) >= wide_w and len((text or "").strip()) >= 25:
            top_limit = max(top_limit, float(by1) + 2)

    band_x0, band_x1 = cx0 - 12, cx1 + 12
    rects: List[Tuple[float, float, float, float]] = []
    image_count = 0
    try:
        drawings = page.get_drawings() or []
    except Exception:  # noqa: BLE001
        return None
    for item in drawings:
        r = item.get("rect")
        if r is None:
            continue
        if r.y1 > cy0 + 1 or r.y0 < top_limit - 1:
            continue
        if r.width * r.height <= 1.0:  # 零面积路径（裁剪框、锚点）不算图形
            continue
        if min(r.x1, band_x1) - max(r.x0, band_x0) <= 0:
            continue
        rects.append((float(r.x0), float(r.y0), float(r.x1), float(r.y1)))
    try:
        for info in page.get_image_info() or []:
            bbox = info.get("bbox")
            if not bbox:
                continue
            x0, y0, x1, y1 = (float(v) for v in bbox)
            if y1 > cy0 + 1 or y0 < top_limit - 1:
                continue
            if min(x1, band_x1) - max(x0, band_x0) <= 0:
                continue
            rects.append((x0, y0, x1, y1))
            image_count += 1
    except Exception:  # noqa: BLE001
        pass

    if not rects:
        return None
    x0 = max(min(r[0] for r in rects) - 6, page.rect.x0)
    y0 = max(min(r[1] for r in rects) - 6, page.rect.y0)
    x1 = min(max(r[2] for r in rects) + 6, page.rect.x1)
    y1 = min(max(r[3] for r in rects) + 6, cy0 - 1)
    if (x1 - x0) < MIN_REGION_W_PT or (y1 - y0) < MIN_REGION_H_PT:
        return None
    return (x0, y0, x1, y1), len(rects), image_count


def _has_ink(path: Path, ratio: float = 0.004) -> bool:
    """判断裁切图是否真有内容，防止交出大片空白。"""
    if not path.exists():
        return False
    if PIL is None:
        return path.stat().st_size > 0
    try:
        im = Image.open(path).convert("L")
        w, h = im.size
        if not w or not h:
            return False
        hist = im.histogram()  # 256 档灰度直方图，比逐像素遍历快且无弃用告警
        dark = sum(hist[:245])
        return dark / float(w * h) > ratio
    except Exception:  # noqa: BLE001
        return path.stat().st_size > 0


def _rasterize_figure_region(
    pdf_path: Path, page_no: int, fid: str, out_dir: Path, zoom: float = 3.0
) -> Tuple[Optional[Path], str]:
    """把题注上方的矢量图区域渲染成位图（流程图/森林图等非内嵌图片的情形）。

    PyMuPDF 缺失时直接返回原因，由调用方回退占位图；宁可不出图，也不错配图。
    """
    fitz, _err = get_pymupdf()
    if fitz is None:
        return None, "未安装 PyMuPDF，矢量图无法栅格化"
    digits = re.findall(r"\d+", str(fid))
    if not digits:
        return None, "图号无法解析"
    num = digits[-1]
    try:
        doc = fitz.open(str(pdf_path))
    except Exception as exc:  # noqa: BLE001
        return None, "PDF 打开失败（%s）" % exc
    try:
        if not 1 <= page_no <= len(doc):
            return None, "页码越界"
        page = doc[page_no - 1]
        caption = _caption_rect(page, num)
        if caption is None:
            return None, "第 %d 页未定位到「图%s」题注" % (page_no, num)
        region = _figure_region(page, caption)
        if region is None:
            return None, "第 %d 页「图%s」上方未检出成形的图形内容" % (page_no, num)
        (x0, y0, x1, y1), count, image_count = region
        if image_count == 0 and count < MIN_VECTOR_PATHS:
            # 只有零星路径、且区域内没有位图：多半是表格边线或装饰线，不足以判为图
            return None, "第 %d 页「图%s」上方图形元素过少（%d），未当作图处理" % (page_no, num, count)
        pix = page.get_pixmap(clip=fitz.Rect(x0, y0, x1, y1), matrix=fitz.Matrix(zoom, zoom), alpha=False)
        out = out_dir / ("raster_%s.png" % slugify(fid))
        pix.save(str(out))
        if not _has_ink(out):
            out.unlink(missing_ok=True)
            return None, "第 %d 页「图%s」裁切区域近乎空白" % (page_no, num)
        return out, ""
    except Exception as exc:  # noqa: BLE001
        return None, "栅格化失败（%s）" % exc
    finally:
        try:
            doc.close()
        except Exception:  # noqa: BLE001
            pass


def _figure_page_counts(paper: Dict[str, Any]) -> Dict[int, int]:
    counts: Dict[int, int] = {}
    for fig in paper.get("figures", []):
        page = int(fig.get("locator", {}).get("page", 0) or 0)
        if page:
            counts[page] = counts.get(page, 0) + 1
    return counts


def _cover_image(fid: str, source: Optional[Path], out_path: Path, font_config: Dict[str, Any], reason: str) -> Path:
    """生成占位图时把"为什么没有图"一并写在图上，便于人工复核。"""
    return _placeholder_image(reason or "图表源文件缺失（未改写事实）", out_path, font_config)


def _placeholder_image(text: str, out_path: Path, font_config: Dict[str, Any], reason: str = "") -> Path:
    if PIL is None:
        out_path.write_bytes(b"")
        return out_path
    canvas = Image.new("RGB", (1200, 720), "#F2F2F2")
    draw = ImageDraw.Draw(canvas)
    font = None
    files = font_config.get("font_files", {}).get("Microsoft YaHei", [])
    for candidate in files:
        if Path(candidate).exists():
            try:
                font = ImageFont.truetype(candidate, 40)
                break
            except Exception:  # noqa: BLE001
                pass
    if font is None:
        font = ImageFont.load_default()
    draw.text((70, 270), "图表源文件缺失（未改写事实）", fill="#900000", font=font)
    draw.text((70, 340), text[:80], fill="#333333", font=font)
    if reason:
        draw.text((70, 410), reason[:60], fill="#555555", font=font)
    draw.rectangle((10, 10, 1190, 710), outline="#900000", width=4)
    canvas.save(out_path, format="PNG")
    return out_path


def _figure_container(template: Dict[str, Any], rules: Dict[str, Any]) -> Tuple[float, float, str]:
    """从 figure 版式的图片占位符推导容器；无占位符时按安全区比例推导。"""
    layout_key = None
    suggestions = template.get("page_type_suggestions", {})
    fig_suggestion = suggestions.get("figure")
    if fig_suggestion:
        layout_key = fig_suggestion.get("layout_index")
    layouts = template.get("layouts", [])
    if layout_key is not None and 0 <= int(layout_key) < len(layouts):
        layout = layouts[int(layout_key)]
        for ph in layout.get("placeholders", []):
            if ph.get("role") in ("picture", "chart"):
                w, h = ph.get("width_in"), ph.get("height_in")
                if w and h:
                    return float(w), float(h), "picture_placeholder:%s" % ph.get("idx")
    slide_w = float(rules.get("slide_area_in", {}).get("width", 13.333))
    slide_h = float(rules.get("slide_area_in", {}).get("height", 7.5))
    margin = rules.get("safe_margin_in", {})
    usable_w = slide_w - float(margin.get("left", 0.6)) - float(margin.get("right", 0.6))
    max_h = slide_h * float(rules.get("chart", {}).get("max_height_ratio", 0.66))
    return round(usable_w * 0.72, 3), round(max_h, 3), "safe_area_ratio"


def adapt(
    paper: Dict[str, Any],
    template: Dict[str, Any],
    plan: Dict[str, Any],
    out_dir: Path,
    figures_dir: Optional[Path] = None,
    font_config_path: Optional[Path] = None,
    rules: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    rules = rules or {}
    font_config = read_json(font_config_path) if font_config_path else {}
    raw_dir = ensure_dir(out_dir / "chart_sources")
    adapted_dir = ensure_dir(out_dir / "charts")
    container_w, container_h, container_source = _figure_container(template, rules)
    pdf_path = Path(paper.get("paper", {}).get("path", ""))

    caption_by_id = {f.get("id"): f for f in paper.get("figures", []) if f.get("id")}
    ref_ids = [r for r in plan.get("figure_refs", []) if r]
    if not ref_ids:
        ref_ids = list(caption_by_id.keys())

    pdf_index: Optional[_PdfImageIndex] = None
    if pdf_path.suffix.lower() == ".pdf" and pdf_path.exists():
        pdf_index = _PdfImageIndex(pdf_path)
    page_caption_counts = _figure_page_counts(paper)
    ids_by_page: Dict[int, List[str]] = {}
    for fig in paper.get("figures", []):
        page = int(fig.get("locator", {}).get("page", 0) or 0)
        if page:
            ids_by_page.setdefault(page, []).append(fig.get("id"))

    charts: List[Dict[str, Any]] = []
    for idx, fid in enumerate(ref_ids, start=1):
        caption = caption_by_id.get(fid, {})
        page_no = int(caption.get("locator", {}).get("page", 0) or 0)
        source: Optional[Path] = None
        origin = "none"
        missing_reason = ""
        if figures_dir:
            source = _match_local_image(figures_dir, fid)
            if source:
                origin = "figures_dir"
        if source is None and pdf_index is not None and page_no:
            images = pdf_index.images(page_no)
            expected = page_caption_counts.get(page_no, 1)
            if images:
                picked = None
                if expected > 1:
                    # 同页多图：先按内容流坐标配对，配不上再按数量是否齐平决定
                    positioned = _positional_figure_map(pdf_path, page_no, images)
                    digits = re.findall(r"\d+", fid)
                    if digits and positioned.get(digits[-1]) is not None:
                        picked = positioned[digits[-1]]
                        origin = "pdf_page_%d_positioned" % page_no
                    elif len(images) >= expected:
                        siblings = ids_by_page.get(page_no, [])
                        order = siblings.index(fid) if fid in siblings else 0
                        picked = images[min(order, len(images) - 1)]
                        origin = "pdf_page_%d_image_%d" % (page_no, min(order, len(images) - 1) + 1)
                    else:
                        missing_reason = "该页有 %d 张图但只抽到 %d 张位图，无法可靠对应，未强行套用" % (
                            expected,
                            len(images),
                        )
                else:
                    picked = images[0]
                    origin = "pdf_page_%d" % page_no
                if picked is not None:
                    source = _save_page_image(picked, raw_dir, fid)
            else:
                missing_reason = "第 %d 页未找到可用位图（可能为矢量图或表格），可用 --figures-dir 提供导出图" % page_no
        if source is None and page_no and pdf_path.suffix.lower() == ".pdf" and pdf_path.exists():
            # 矢量图兜底：按题注位置把图区域栅格化（无 PyMuPDF 时返回原因并继续回退）
            raster, raster_err = _rasterize_figure_region(
                pdf_path,
                page_no,
                fid,
                raw_dir,
                zoom=float(((rules.get("chart") or {}).get("vector_raster_zoom")) or 3.0),
            )
            if raster is not None:
                source = raster
                origin = "pdf_page_%d_vector_raster" % page_no
                missing_reason = ""
            elif raster_err:
                # 已有原因时补一条矢量图兜底说明，便于定位是"没依赖"还是"没检出图形"
                missing_reason = (missing_reason + "；" if missing_reason else "") + (
                    "矢量图栅格化未成功（%s），可用 --figures-dir 提供导出图" % raster_err
                )
        if source is None:
            placeholder = raw_dir / ("placeholder_%s.png" % slugify(fid))
            source = _placeholder_image(
                caption.get("caption", fid), placeholder, font_config, missing_reason or "未提供图表源文件"
            )
            origin = "placeholder_generated"

        target = adapted_dir / ("chart_%02d_%s.png" % (idx, slugify(fid)))
        fit = fit_image_contain(
            source,
            container_w,
            container_h,
            target,
            dpi=int(rules.get("chart", {}).get("target_dpi", 200)),
            background=rules.get("chart", {}).get("letterbox_color", "#FFFFFF"),
        )
        charts.append(
            {
                "id": fid,
                "caption": caption.get("caption", ""),
                "caption_locator": caption.get("locator", {}),
                "source_path": str(source),
                "source_origin": origin,
                "adapted_path": str(target),
                "container_in": {"width": container_w, "height": container_h},
                "container_source": container_source,
                "fit": fit,
                "sha256": sha256_file(target) if target.exists() else None,
                "warnings": (
                    ["图表源文件缺失，已生成标注占位图；不得据此解读数值" + ("（%s）" % missing_reason if missing_reason else "")]
                    if origin == "placeholder_generated"
                    else (
                        ["图源为论文第 %s 页题注区域栅格化裁切（原图为矢量图），未改写图形内容" % page_no]
                        if origin.endswith("vector_raster")
                        else []
                    )
                ),
            }
        )

    return {
        "container_in": {"width": container_w, "height": container_h, "source": container_source},
        "charts": charts,
        "numbering_policy": "图号来自论文题注；正文引用由 deck_plan.figure_refs 统一生成",
        "pdf_image_scan": {
            "enabled": pdf_index is not None,
            "pages": pdf_index.total if pdf_index else 0,
            "watermark_images_skipped": len(pdf_index.repeated) if pdf_index else 0,
            "error": pdf_index.error if pdf_index else "not_pdf_or_missing",
        },
        "warnings": [w for c in charts for w in c["warnings"]],
    }


def main(argv: List[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="图表源文件定位与等比适配")
    ap.add_argument("--paper-profile", required=True)
    ap.add_argument("--template-profile", required=True)
    ap.add_argument("--deck-plan", required=True)
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--figures-dir")
    ap.add_argument("--font-config", default="config/font_pairs.json")
    ap.add_argument("--rules", default="config/layout_rules.json")
    args = ap.parse_args(argv)

    paper = read_json(args.paper_profile)
    template = read_json(args.template_profile)
    plan = read_json(args.deck_plan)
    rules = read_json(args.rules) if Path(args.rules).exists() else {}
    manifest = adapt(
        paper,
        template,
        plan,
        Path(args.out_dir),
        Path(args.figures_dir) if args.figures_dir else None,
        Path(args.font_config) if Path(args.font_config).exists() else None,
        rules,
    )
    out = write_json(Path(args.out_dir) / "chart_manifest.json", manifest)
    print("[chart_adapter] charts=%d out=%s" % (len(manifest["charts"]), out))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
