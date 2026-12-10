#!/usr/bin/env python3
# -*- coding: utf-8 -*-
""" academic-ppt-skill 公共工具：依赖检测、文件哈希、JSON 读写、单位换算、日志。

所有脚本共享本模块，保证版本记录、路径处理和错误格式一致。
本文件为纯文本源码，随提交包交付。
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import sys
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional

EMU_PER_INCH = 914400
PT_PER_INCH = 72.0


# ---------------------------------------------------------------------------
# 依赖检测
# ---------------------------------------------------------------------------
def require_pptx():
    """导入 python-pptx，缺失时给出可操作的安装提示。"""
    try:
        import pptx  # noqa: F401
        from pptx import Presentation  # noqa: F401
        return pptx
    except ImportError as exc:
        raise SystemExit(
            "缺少依赖 python-pptx。请先执行：\n"
            "  python -m pip install python-pptx Pillow\n"
            "然后重新运行本脚本。原始错误：%s" % exc
        )


def optional_import(module_name: str):
    """尝试导入可选依赖，返回 (module_or_None, error_message)。"""
    try:
        return __import__(module_name), None
    except Exception as exc:  # noqa: BLE001 - 可选依赖失败需降级
        return None, "%s: %s" % (module_name, exc)


def get_pymupdf():
    """兼容 PyMuPDF 新旧模块名，返回 (module_or_None, error_message)。

    先试 `pymupdf`（1.24+ 的正式名），再退回 `fitz`（旧别名，新版会发弃用告警）。
    """
    error = "未安装 PyMuPDF"
    for name in ("pymupdf", "fitz"):
        module, error = optional_import(name)
        if module is not None:
            return module, None
    return None, error


# ---------------------------------------------------------------------------
# 文件与哈希
# ---------------------------------------------------------------------------
def sha256_file(path: str | Path) -> str:
    p = Path(path)
    h = hashlib.sha256()
    with p.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def ensure_dir(path: str | Path) -> Path:
    p = Path(path)
    p.mkdir(parents=True, exist_ok=True)
    return p


def read_json(path: str | Path, default: Any = None) -> Any:
    p = Path(path)
    if not p.exists():
        if default is not None:
            return default
        raise FileNotFoundError("找不到 JSON 文件：%s" % p)
    with p.open("r", encoding="utf-8") as fh:
        return json.load(fh)


def write_json(path: str | Path, data: Any) -> Path:
    p = Path(path)
    ensure_dir(p.parent)
    with p.open("w", encoding="utf-8", newline="\n") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
        fh.write("\n")
    return p


def write_text(path: str | Path, text: str) -> Path:
    p = Path(path)
    ensure_dir(p.parent)
    with p.open("w", encoding="utf-8", newline="\n") as fh:
        fh.write(text)
    return p


def utc_now() -> str:
    return datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")


# ---------------------------------------------------------------------------
# 单位换算
# ---------------------------------------------------------------------------
def emu_to_in(value: int) -> float:
    return round(float(value) / EMU_PER_INCH, 4)


def in_to_emu(value: float) -> int:
    return int(round(float(value) * EMU_PER_INCH))


def pt_to_emu(value: float) -> int:
    return int(round(float(value) * EMU_PER_INCH / PT_PER_INCH))


# ---------------------------------------------------------------------------
# 日志
# ---------------------------------------------------------------------------
class RunLogger:
    """同时写入控制台与 run.log，记录阶段耗时与状态。"""

    def __init__(self, log_path: str | Path):
        self.path = Path(log_path)
        ensure_dir(self.path.parent)
        self._lines: List[str] = []
        self._stage_start: Optional[float] = None
        self.info("run logger initialized: %s" % self.path)

    def _emit(self, level: str, message: str) -> None:
        line = "[%s] %-5s %s" % (utc_now(), level, message)
        self._lines.append(line)
        try:
            print(line, flush=True)
        except UnicodeEncodeError:
            print(line.encode("ascii", "replace").decode("ascii"), flush=True)
        with self.path.open("a", encoding="utf-8", newline="\n") as fh:
            fh.write(line + "\n")

    def info(self, message: str) -> None:
        self._emit("INFO", message)

    def warn(self, message: str) -> None:
        self._emit("WARN", message)

    def error(self, message: str) -> None:
        self._emit("ERROR", message)

    def stage(self, name: str) -> None:
        if self._stage_start is not None:
            self.info("stage done in %.2fs" % (time.time() - self._stage_start))
        self.info("=== stage: %s ===" % name)
        self._stage_start = time.time()

    def finish(self) -> None:
        if self._stage_start is not None:
            self.info("stage done in %.2fs" % (time.time() - self._stage_start))
            self._stage_start = None


# ---------------------------------------------------------------------------
# 文本处理
# ---------------------------------------------------------------------------
def slugify(text: str, max_len: int = 40) -> str:
    """把任意文本转成安全文件名片段。"""
    s = re.sub(r"[^\w\u4e00-\u9fff]+", "_", str(text)).strip("_")
    return (s[:max_len] or "item")


def _close_brackets(text: str) -> str:
    """保证截断后的括号闭合。

    "家庭经济条件差（OR=2.233，95%CI=1.090~4.576…" 少了右括号，读起来像排版事故。
    括号里已经带省略号时，补一个右括号比删掉整段更能保住信息；只有左括号在句首
    （整句都是括号内容）才删。
    """
    out = text
    for left, right in (("（", "）"), ("(", ")"), ("《", "》"), ("【", "】")):
        for _ in range(4):
            if out.count(right) > out.count(left):
                # 多余的右括号：原文括号被切断时留下的 "…食物过敏等）（OR=2.305"
                pos = out.find(right)
                if pos < 0:
                    break
                out = out[:pos] + out[pos + 1:]
                continue
            if out.count(left) > out.count(right):
                pos = out.rfind(left)
                out = out[:pos].rstrip("，、 :：") if pos <= 2 else out + right
                continue
            pos_r, pos_l = out.find(right), out.find(left)
            if pos_r >= 0 and pos_l >= 0 and pos_r < pos_l:
                # 数量相等但顺序错乱（"）（"）：删掉跑到位次前面的右括号
                out = out[:pos_r] + out[pos_r + 1:]
                continue
            break
    return out


# 句尾残留的连接词/提示词：截断或 PDF 跨块断句后常留下"，注意""，其中"这类半截话
_DANGLING_TAIL_RE = re.compile(
    r"[，,；;、]?\s*(?:注意|其中|以及|并且|并|且|即|故|亦|仍|而|但|同时|此外|例如|比如|如上|下述)\s*$"
)
# 句尾"引子"：这类短语后面本该接内容，被截断后只剩"结果显示"读起来像没说完
_LEADIN_TAIL_RE = re.compile(
    r"^[^。；！？]{0,24}(?:显示|表明|提示|说明|如下|包括|见表|见图|见下表|见下图|如下所述|具体如下)$"
)
# 上标丢失后的残片：句末孤立 "I"（"…若P<0.10，I"）、句首 "2<50%" 已由表头规则处理
_BARE_LATIN_TAIL_RE = re.compile(r"[，,、；（(《]\s*(?:I|I2|I\s*2|[0-9]{1,2})\s*$")
_SUPERSCRIPT_REPAIRS = (
    (re.compile(r"I\s*2\s*(?=[<>=≥≤%])"), "I²"),
    (re.compile(r"χ\s*2\s*(?=[<>=≥≤])"), "χ²"),
    (re.compile(r"R\s*2\s*(?=[<>=≥≤])"), "R²"),
)


def repair_superscripts(text: str) -> str:
    """修复 PDF 文本层丢失上标后的残片："I2<50%" → "I²<50%"。

    中文期刊常用 I²、χ² 表示异质性/卡方；文本层常把上标拆成普通数字，
    拼回去比整句丢弃更能保住证据。不匹配统计符号的 "2" 一律不动。
    """
    out = str(text)
    for pattern, repl in _SUPERSCRIPT_REPAIRS:
        out = pattern.sub(repl, out)
    return out


def _cut_leadin_tail(text: str) -> str:
    """去掉句尾"Meta 分析结果显示"这类只剩引子的尾巴，回退到上一个句末标点。"""
    idx = max(text.rfind(ch) for ch in "。；！？")
    if idx > 0 and idx < len(text) - 1:
        tail = text[idx + 1:]
        if _LEADIN_TAIL_RE.match(tail):
            return text[: idx + 1]
        return text
    # 整句没有句末标点（多来自跨块截断）：退到最后一个逗号，看尾句是否只剩引子
    idx = text.rfind("，")
    if 0 < idx < len(text) - 1:
        tail = text[idx + 1:]
        if _LEADIN_TAIL_RE.match(tail):
            return text[:idx]
    return text


def trim_dangling(text: str) -> str:
    """清掉句尾残留的连接词、孤立上标与引子，避免成品出现半截话。"""
    out = str(text).rstrip()
    for _ in range(4):
        before = out
        out = _cut_leadin_tail(out)
        m = _DANGLING_TAIL_RE.search(out)
        if m and len(out[: m.start()]) >= 12:
            out = out[: m.start()]
        m = _BARE_LATIN_TAIL_RE.search(out)
        if m and len(out[: m.start()]) >= 12:
            out = out[: m.start()]
        out = out.rstrip("，,；;、：: ")
        if out == before:
            break
    return out


def truncate(text: str, limit: int = 90) -> str:
    """按字数截断；超出时优先在完整分句处收尾，并保证括号闭合、句尾不倒挂。

    硬切到第 N 个字会切在半句中间（"…总患病率为6.2%（95%CI=5.1%…"），
    读起来像被掐断。优先回退到最近的分句边界，实在没有边界才加省略号。
    截断后统一清掉句尾的连接词残片（"，注意""，其中"），否则页面上会出现
    "…，注意"这种明显没说完的句子。
    """
    text = re.sub(r"\s+", " ", str(text)).strip()
    if len(text) <= limit:
        return _close_brackets(trim_dangling(text))
    window = text[:limit]
    floor = max(8, int(limit * 0.55))
    for sep in ("。", "；", "！", "？", "，", "、", ";", " "):
        idx = window.rfind(sep)
        if idx >= floor:
            window = window[: idx + 1]
            break
    else:
        window = window + "…"
    out = _close_brackets(trim_dangling(window.rstrip("，、 ")))
    # 在词中间/字中间收尾时补省略号，明确"此处为节选"，避免"…进行Meta"这种断头句
    if out and not out.endswith("…") and re.match(r"[\u4e00-\u9fffA-Za-z]", out[-1]):
        out += "…"
    return out


# 句首续接词：PDF 跨栏/跨块断句后，句子常从"则/而"这类连接词开始，
# 单独成条读起来像半句话。剥掉后剩余主体仍是完整陈述。
# 单字"并/且/及"不在此列——"并发""并联""及时"都是词首，剥了就成残词。
_LEADING_PARTICLE_RE = re.compile(r"^(?:则|而|并且|故|亦|仍|以及|而且)\s*")
# 句首"工具/位置"短语："软件中，采用R 语言…"——前一句在上一块被切断后留下的残头
_LEADING_LOCATIVE_RE = re.compile(
    r"^(?:软件|系统|平台|工具|数据库|程序|流程|模型|量表)(?:中|内|下)\s*[，,]\s*"
)
# 判断"这条文本本身是不是残片"用（规划阶段兜底，抽取阶段没兜住时生效）
_FRAGMENT_HEAD_RE = re.compile(r"^(?:[，,；;、]|\d+(?:\.\d+)?\s*[<>=≥≤]\s*[\d.])")


def strip_leading_particles(text: str) -> str:
    """剥掉句首续接词与"软件中，"这类工具短语；剩余不足 12 字则原样返回。"""
    out = str(text).lstrip()
    for _ in range(2):
        for pattern in (_LEADING_PARTICLE_RE, _LEADING_LOCATIVE_RE):
            m = pattern.match(out)
            if m and len(out[m.end():].strip()) >= 12:
                out = out[m.end():].lstrip()
    return out


def is_fragment(text: str) -> bool:
    """判断一条文本是否是"半截话"（跨块断句残片或上标丢失残片）。

    只认高置信度信号，宁可漏判：句首标点/续接词/工具短语、句首"2<50%"、
    句末孤立的 "I"（I² 上标丢失）。判定为残片后规划阶段会丢弃并记录。
    """
    s = str(text).strip()
    if not s:
        return True
    if _FRAGMENT_HEAD_RE.match(s):
        return True
    # 只认不会与词首冲突的续接词（"并发""及时"这类词首不算残片）
    if re.match(r"^(?:则|并且|以及|故|亦|仍)", s):
        return True
    if _LEADING_LOCATIVE_RE.match(s) and len(s) < 40:
        return True
    if _BARE_LATIN_TAIL_RE.search(s):
        return True
    return False


def split_sentences(text: str) -> List[str]:
    """按中英文句末标点切句，保留标点。

    中文句末标点后**通常没有空格**（"…稳定性问题。我们提出…"），旧版只在标点后
    跟空白时才切，结果整段被当成一条，页级主张变成 3~4 句拼接——既不是"一页一个
    主张"，也让结果句、方法句混在同一条里，无法逐句挂来源。这里改为：
    - 中文标点（。！？；）后零宽切分，有无空格都切；
    - 英文标点（.!?;）后仍需空白，避免小数 0.87 / Fig.1 被切开。
    """
    normalized = re.sub(r"\s+", " ", text).strip()
    parts = re.split(r"(?<=[。！？；])|(?<=[!?;])\s+|(?<=\.)\s+", normalized)
    return [p.strip() for p in parts if p.strip()]


def numbered_id(text: str) -> Optional[str]:
    """从图/表题注中抽取规范编号，如 图3 / Figure 2 / Table 1。"""
    m = re.search(r"(?:图|Figure|Fig\.?|表|Table)\s*([0-9]+(?:[.-][0-9]+)?)", str(text), re.I)
    if not m:
        return None
    prefix = "表" if re.match(r"表|Table", m.group(0), re.I) else "图"
    return "%s%s" % (prefix, m.group(1))
