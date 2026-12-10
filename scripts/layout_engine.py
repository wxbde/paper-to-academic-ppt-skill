#!/usr/bin/env python3
# -*- coding: utf-8 -*-
""" layout_engine.py — 可解释的版式约束引擎。

职责：
1. 用 Pillow 实测文本在给定字体/字号/容器宽度下的行数与高度（可退化为字符数估算）；
2. 按 font_ladder 选择最大可读字号，处理溢出时给出可解释决策；
3. 按容器等比缩放图片（contain/cover），记录缩放比与留白，绝不拉伸变形。

所有决策以 dict 返回，由 build_pptx.py 写入 layout_decisions.json，供逐页复核。
"""

from __future__ import annotations

import math
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import ensure_dir, read_json  # noqa: E402

PIL, PIL_ERR = None, None
Image = ImageDraw = ImageFont = None
try:
    from PIL import Image, ImageDraw, ImageFont  # noqa: E402

    PIL = True
except Exception as exc:  # noqa: BLE001
    PIL_ERR = str(exc)

CJK_RE = re.compile(r"[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]")
TOKEN_RE = re.compile(r"[\u4e00-\u9fff]|[^\u4e00-\u9fff\s]+|\s+")


class FontResolver:
    """字体对与测量字体文件解析器。"""

    def __init__(self, config_path: str | Path):
        self.config = read_json(config_path)
        self.pairs = self.config.get("pairs", {})
        self.font_files = self.config.get("font_files", {})
        self._cache: Dict[Tuple[str, int], Any] = {}
        self.missing_files: List[str] = []

    def pair(self, key: str) -> Dict[str, str]:
        return self.pairs.get(key, self.pairs.get("default", {"latin": "Arial", "east_asian": "Microsoft YaHei"}))

    def _candidates(self, font_name: str) -> List[str]:
        return self.font_files.get(font_name, [])

    def measurement_font(self, font_name: str, size_px: int) -> Optional[Any]:
        key = (font_name, size_px)
        if key in self._cache:
            return self._cache[key]
        result = None
        if PIL:
            for candidate in self._candidates(font_name):
                if Path(candidate).exists():
                    try:
                        result = ImageFont.truetype(candidate, size_px)
                        break
                    except Exception:  # noqa: BLE001
                        continue
            if result is None:
                tag = "%s@%dpx" % (font_name, size_px)
                if tag not in self.missing_files:
                    self.missing_files.append(tag)
                try:
                    result = ImageFont.load_default()
                except Exception:  # noqa: BLE001
                    result = None
        self._cache[key] = result
        return result

    def choose_font_name(self, text: str, font_key: str) -> str:
        pair = self.pair(font_key)
        return pair.get("east_asian", "") if CJK_RE.search(text) else pair.get("latin", "")


def _tokens(text: str) -> List[str]:
    return TOKEN_RE.findall(text or "")


def wrap_text(
    text: str,
    font_resolver: FontResolver,
    font_key: str,
    size_pt: float,
    width_in: float,
    dpi: int = 144,
) -> Tuple[List[str], str]:
    """返回 (行列表, 使用的字体名)。测量失败时退化为按字符数估算。"""
    font_name = font_resolver.choose_font_name(text, font_key)
    size_px = max(1, int(round(size_pt * dpi / 72.0)))
    font = font_resolver.measurement_font(font_name, size_px)
    max_px = max(1.0, width_in * dpi)

    def token_width(tok: str) -> float:
        if font is not None and hasattr(font, "getlength"):
            try:
                return float(font.getlength(tok))
            except Exception:  # noqa: BLE001
                pass
        # 估算：CJK 按 1em，ASCII 按 0.55em
        return sum(size_px * (1.0 if CJK_RE.search(ch) else 0.55) for ch in tok)

    lines: List[str] = []
    current = ""
    current_w = 0.0
    for tok in _tokens(text):
        if tok.isspace():
            tok = " "
        tw = token_width(tok)
        if current and current_w + tw > max_px:
            lines.append(current.rstrip())
            current = ""
            current_w = 0.0
        if tw > max_px and tok.strip():
            # 超长 token 逐字符切分，避免溢出
            for ch in tok:
                cw = token_width(ch)
                if current and current_w + cw > max_px:
                    lines.append(current.rstrip())
                    current, current_w = "", 0.0
                current += ch
                current_w += cw
        else:
            current += tok
            current_w += tw
    if current.strip():
        lines.append(current.rstrip())
    if not lines:
        lines = [""]
    return lines, font_name


def text_height_in(lines: List[str], size_pt: float, line_spacing: float, dpi: int = 144) -> float:
    line_h_pt = size_pt * line_spacing
    return round(len(lines) * line_h_pt / 72.0, 4)


def fit_text(
    text: str,
    box_w_in: float,
    box_h_in: float,
    font_resolver: FontResolver,
    font_key: str,
    rules: Dict[str, Any],
) -> Dict[str, Any]:
    """在字号阶梯中选择能容纳文本的最大字号。返回决策记录。"""
    ladder = list(rules.get("font_ladder_pt", [30, 28, 26, 24, 22, 20, 18, 16]))
    min_pt = float(rules.get("min_font_pt", 16))
    spacing = float(rules.get("body_line_spacing", 1.18))
    dpi = int(rules.get("measure_dpi", 144))

    attempts = []
    chosen = None
    for size in ladder:
        if size < min_pt:
            continue
        lines, font_name = wrap_text(text, font_resolver, font_key, size, box_w_in, dpi)
        height = text_height_in(lines, size, spacing, dpi)
        attempts.append(
            {"size_pt": size, "lines": len(lines), "height_in": height, "fits": height <= box_h_in}
        )
        if height <= box_h_in:
            chosen = {"size_pt": size, "lines": lines, "height_in": height, "font_name": font_name}
            break

    if chosen is None:
        size = min_pt
        lines, font_name = wrap_text(text, font_resolver, font_key, size, box_w_in, dpi)
        chosen = {
            "size_pt": size,
            "lines": lines,
            "height_in": text_height_in(lines, size, spacing, dpi),
            "font_name": font_name,
        }

    return {
        "text": text,
        "box_in": {"width": round(box_w_in, 4), "height": round(box_h_in, 4)},
        "chosen_size_pt": chosen["size_pt"],
        "line_count": len(chosen["lines"]),
        "measured_height_in": chosen["height_in"],
        "font_name_used_for_measurement": chosen["font_name"],
        "fits": chosen["height_in"] <= box_h_in + 1e-6,
        "attempts": attempts,
        "policy": rules.get("overflow_policy", {}).get("order", []),
    }


def fit_image_contain(
    src: str | Path,
    box_w_in: float,
    box_h_in: float,
    out_path: str | Path,
    dpi: int = 200,
    background: str = "#FFFFFF",
) -> Dict[str, Any]:
    """按容器等比缩放图片（contain），输出新文件并记录缩放与留白。"""
    src_p = Path(src)
    out_p = Path(out_path)
    ensure_dir(out_p.parent)
    if not src_p.exists():
        return {"ok": False, "error": "source image missing: %s" % src_p}

    if PIL is None:
        return {"ok": False, "error": "Pillow unavailable: %s" % PIL_ERR}

    with Image.open(src_p) as im:
        im.load()
        native_w, native_h = im.size
        target_w = max(1, int(round(box_w_in * dpi)))
        target_h = max(1, int(round(box_h_in * dpi)))
        scale = min(target_w / native_w, target_h / native_h)
        new_w = max(1, int(round(native_w * scale)))
        new_h = max(1, int(round(native_h * scale)))
        try:
            resized = im.convert("RGBA").resize((new_w, new_h), Image.Resampling.LANCZOS)
        except AttributeError:  # noqa: BLE001
            resized = im.convert("RGBA").resize((new_w, new_h), Image.LANCZOS)
        canvas = Image.new("RGBA", (target_w, target_h), background)
        canvas.alpha_composite(resized, ((target_w - new_w) // 2, (target_h - new_h) // 2))
        canvas.convert("RGB").save(out_p, format="PNG", optimize=True)

    return {
        "ok": True,
        "source": str(src_p),
        "output": str(out_p),
        "native_px": [native_w, native_h],
        "target_px": [target_w, target_h],
        "rendered_px": [new_w, new_h],
        "scale": round(scale, 6),
        "letterbox_px": {
            "left": (target_w - new_w) // 2,
            "top": (target_h - new_h) // 2,
            "right": target_w - new_w - (target_w - new_w) // 2,
            "bottom": target_h - new_h - (target_h - new_h) // 2,
        },
        "aspect_ratio_preserved": True,
        "dpi": dpi,
    }


def contrast_ratio(fg_hex: str, bg_hex: str) -> Optional[float]:
    """计算 WCAG 对比度，用于字体颜色可读性检查。"""
    def lum(color: str) -> Optional[float]:
        c = color.strip().lstrip("#")
        if len(c) != 6:
            return None
        try:
            rgb = [int(c[i : i + 2], 16) / 255.0 for i in (0, 2, 4)]
        except ValueError:
            return None
        rgb = [v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4 for v in rgb]
        return 0.2126 * rgb[0] + 0.7152 * rgb[1] + 0.0722 * rgb[2]

    l1, l2 = lum(fg_hex), lum(bg_hex)
    if l1 is None or l2 is None:
        return None
    hi, lo = max(l1, l2), min(l1, l2)
    return round((hi + 0.05) / (lo + 0.05), 3)
