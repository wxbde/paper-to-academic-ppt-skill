#!/usr/bin/env python3
# -*- coding: utf-8 -*-
""" extract_paper.py — 从论文/研究材料抽取主线与证据定位。

抽取内容：研究问题、方法、结果、限制，以及图/表题注与编号。
每一条都带 locator（页码 + 块号 + 原文片段）与 confidence，便于逐页复核。
不做事实改写：原文句子原样保留在 quote 字段，摘要性文字放在 text 字段。

用法：
  python extract_paper.py --paper <pdf|docx|txt|md> --out <paper_profile.json>
"""

from __future__ import annotations

import argparse
import re
import subprocess
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import (  # noqa: E402
    get_pymupdf,
    numbered_id,
    optional_import,
    read_json,
    repair_superscripts,
    sha256_file,
    split_sentences,
    strip_leading_particles,
    trim_dangling,
    truncate,
    write_json,
)

SECTION_PATTERNS = [
    # 中英文摘要标记，兼容 "【摘要】" / "【Abstract】" 这类期刊排版
    ("abstract", r"^\s*【?\s*(?:abstract|摘要)\s*】?\s*[:：]?", re.I),
    ("introduction", r"^\s*(?:\d+(?:\.\d+)*[\s.、]*)?(?:introduction|引言|绪论|研究背景|背景|研究现状)(?![A-Za-z])", re.I),
    ("related_work", r"^\s*(?:\d+(?:\.\d+)*[\s.、]*)?(?:related work|相关工作|文献综述)(?![A-Za-z])", re.I),
    # 方法章节：覆盖真实论文常见写法（Experimental Setup / Approach / 数据与实验设置）
    ("methods", r"^\s*(?:\d+(?:\.\d+)*[\s.、]*)?(?:methods?|methodology|methodologies|approach|experimental setup|experiments? design|system design|implementation|实验方法|研究方法|方法|实验设置|数据与方[法]|材料与方法|对象与方法|资料与方法|materials? and methods?)(?![A-Za-z])", re.I),
    # 结果章节：Findings / Evaluation / Experiments 都归入结果
    ("results", r"^\s*(?:\d+(?:\.\d+)*[\s.、]*)?(?:results?|findings?|evaluation|experiments?|empirical|实验结果|结果与分析|研究结果|实验结果与分析|结果)(?![A-Za-z])", re.I),
    ("discussion", r"^\s*(?:\d+(?:\.\d+)*[\s.、]*)?(?:discussion|讨论|分析与讨论|分析)(?![A-Za-z])", re.I),
    ("limitations", r"^\s*(?:\d+(?:\.\d+)*[\s.、]*)?(?:limitations?|threats to validity|局限性|不足与展望|局限|研究不足)(?![A-Za-z])", re.I),
    ("conclusion", r"^\s*(?:\d+(?:\.\d+)*[\s.、]*)?(?:conclusions?|concluding remarks|结论|小结|总结与展望|结语|展望)(?![A-Za-z])", re.I),
    ("references", r"^\s*(?:references?|参考文献|bibliography)(?![A-Za-z])", re.I),
]

QUESTION_HINTS = [
    "?", "？", "研究问题", "本文研究", "本文提出", "本文探讨", "本研究", "本文",
    "目的", "旨在", "针对", "aim to", "objective", "we propose", "we investigate",
    "research question", "how to", "whether", "explore", "to evaluate", "to assess",
]
METHOD_HINTS = [
    "方法", "算法", "数据集", "实验", "模型", "框架", "流程", "采样", "指标", "method",
    "algorithm", "dataset", "model", "framework", "we use", "we adopt", "pipeline", "protocol",
]
RESULT_HINTS = [
    "%", "提升", "下降", "显著提高", "准确", "p <", "p<", "confidence", "significant",
    "achieve", "achieved", "improved", "outperform", "results show", "达到", "相比", "分别",
]
LIMIT_HINTS = [
    "局限", "不足", "未来工作", "future work", "limitation", "however", "cannot", "remains",
    "尚未", "仍待", "受限于", "有待", "not applicable",
]

# ---------------------------------------------------------------------------
# 期刊排版稿噪声识别
#
# 真实中文期刊 PDF（pypdf/pdftotext 单块抽取）会把页眉、投稿信息、作者单位、
# 图表题注、英文摘要一起塞进正文。这些内容一旦进入汇报页，就会出现
# "封面标题 = 期刊页眉""结果页把统计学方法当结论"这类硬伤。
# 这里只做**高置信度**剔除，宁可漏删不可错删，并由 extract() 做空集兜底。
# ---------------------------------------------------------------------------
NOISE_MARKERS = (
    "http://", "https://", "www.", "e-mail", "email:", "doi:", "doi：",
    "chinagp", "排版稿", "版权所有", "收稿日期", "修回日期", "基金项目",
    "通信作者", "作者单位", "引用本文", "中图分类号", "文献标识码", "开放科学",
)

CAPTION_RE = re.compile(r"^\s*(?:图|表|figure|fig\.?|table)\s*\d", re.I)
AFFILIATION_RE = re.compile(r"^\s*\d+\s*[.、]?\s*\d{6}")  # "1.100700 北京市，北京…医院"
AUTHOR_LINE_RE = re.compile(r"^[\u4e00-\u9fff]{2,4}(?:\s*\d)?(?:[，,、]\s*[\u4e00-\u9fff]{2,4}(?:\s*\d)?)*$")
# 编号小标题（2.4 统计学方法 / 3.1 文献筛选流程）不是结论句
METHOD_HEAD_RE = re.compile(
    r"^\s*\d+(?:\.\d+)*\s*(?:统计学方法|检索策略|检索式|资料与方法|纳入与排除标准|"
    r"文献筛选|质量评价|数据提取|研究设计|统计分析)\b"
)
SECTION_NUMBER_RE = re.compile(r"^\s*\d+(?:\.\d+)*\s+\S")
# 纯数字 + 比较符开头的表格/公式残片（"2=97.9%"、"1.5<2"）
TABLE_FRAGMENT_HEAD_RE = re.compile(r"^\s*\d+(?:\.\d+)?\s*[=<>]\s*[\d.]+")
# 参考文献角标开头的句子（"［4，10-29］，共有样本147 442 例"）：角标是引用标记，
# 不是句子成分，留在页首读起来像乱码
CITATION_HEAD_RE = re.compile(r"^[［\[]\s*\d+(?:\s*[，,、\-–—]\s*\d+)*\s*[］\]]")
# 强标题：即使与正文粘在同一行（"【摘要】 背景 …"）也要切出来
STRONG_HEADER_RE = re.compile(r"^\s*【?\s*(摘要|Abstract|参考文献|References)\s*】?\s*[:：]?\s*", re.I)
# 限制/展望的强信号：只有真的在讲局限时才进"限制"页
LIMIT_STRICT_RE = re.compile(
    r"局限|不足|受限于|尚待|尚未|有待|未来工作|后续研究|进一步研究|"
    r"future work|limitation|threats? to validity|cannot|remains? unclear",
    re.I,
)


def _is_noise_line(line: str) -> bool:
    """判断是否为页眉/页脚/作者单位/题注等非正文行。"""
    s = line.strip()
    if not s:
        return True
    low = s.lower()
    if any(m in low for m in NOISE_MARKERS):
        return True
    if re.fullmatch(r"[·•\-\s\d.]+", s):  # 页码 "·1·" / "1"
        return True
    if re.fullmatch(r"·[^·]{0,16}·", s):  # 期刊栏目名 "·医学循证·"
        return True
    if AFFILIATION_RE.match(s):
        return True
    if AUTHOR_LINE_RE.match(s):
        return True
    if CAPTION_RE.match(s):
        return True
    return False


def normalize_inline_spaces(text: str) -> str:
    """清理中文排版里的多余空格（括号内侧、标点前后）。

    PDF 双栏拼接常留下 "（ 95%CI" / "患病率 ，" 这类空格。空格是断行点，
    渲染时会把 "（" 甩到行尾、逗号甩到行首，读起来像断句错乱。
    """
    s = str(text)
    # PDF 双栏换行会把词拆开："合 并"、"结 果"。汉字之间的单空格应直接去掉；
    # 汉字与英文/数字之间的空格要保留（"Meta 分析" 不能粘成 "Meta分析"）。
    s = re.sub(r"(?<=[\u4e00-\u9fff])\s+(?=[\u4e00-\u9fff])", "", s)
    s = re.sub(r"([（(])\s+", r"\1", s)
    s = re.sub(r"\s+([）)])", r"\1", s)
    s = re.sub(r"\s+([，。；：、！？])", r"\1", s)
    s = re.sub(r"([，。；：、！？])\s+", r"\1", s)
    # 相邻括号之间的空格（"…频率高） （OR=1.621）"）会在页面上留出空洞
    s = re.sub(r"(?<=[）】》])\s+(?=[（【《])", "", s)
    s = re.sub(r"[ \t]{2,}", " ", s)
    return s.strip()


def strip_leading_fragments(text: str) -> str:
    """剥掉句子开头由表格/公式切出的残片，保留后面完整的主张。

    中文期刊里 "I²=97.9%" 的上标 ² 在文本层常丢失，抽出来成了 "2=97.9%，"，
    直接当汇报主张读起来像乱码。这里只剥"纯数字 + 比较符 + 逗号"开头的片段；
    "P<0.01" 这类完整统计表达不剥，避免把有效信息一起丢掉。
    剥完不足 12 字则保留原句，交给噪声判定处理。
    """
    out = str(text).lstrip()
    # 编号小标题链：排版稿常把 "2.3.3 患病率亚组分析和Meta 回归 亚组分析结果显示…"
    # 粘成一句，前面那段是目录标题，不是句子成分。贪婪匹配到最后一个空格，
    # 否则非贪婪会把 "回归" 留在句首（"回归亚组分析结果显示…"）。
    m_head = re.match(r"^\d+(?:\.\d+)+\s+[^，。；：]{2,40}\s+", out)
    if m_head and len(out[m_head.end():].lstrip()) >= 12:
        out = out[m_head.end():].lstrip()
    for _ in range(3):
        m = re.match(r"^\d+(?:\.\d+)?\s*[=<>]\s*[\d.]+\s*[%％]?\s*[，,；;]\s*", out)
        if not m:
            break
        rest = out[m.end():].lstrip()
        if len(rest) < 12:
            break
        out = rest
    # 跨块断句残头：句子从"则/而"或"软件中，"开始，主体仍是完整陈述，剥掉后更可读
    out = strip_leading_particles(out)
    return out


def _is_noise_sentence(sent: str, cjk_doc: bool) -> bool:
    """判断句子是否不适合作为汇报主张（题注、编号小标题、外文摘要碎片）。"""
    s = sent.strip()
    if len(s) < 12:
        return True
    if _is_noise_line(s):
        return True
    if CAPTION_RE.match(s) or METHOD_HEAD_RE.match(s):
        return True
    # 剥不掉的"纯数字+比较符"开头，仍是表格/公式残片，不能当主张
    if TABLE_FRAGMENT_HEAD_RE.match(s):
        return True
    # 参考文献角标开头（"［4，10-29］，共有样本…"）：引用标记不是句子成分
    if CITATION_HEAD_RE.match(s):
        return True
    # 表格表头（"文献数（篇）（95%CI）（%）" / "2 值（%） P 值 OR（95%CI）"）：
    # 多个括号单元串联且没有句读，是表头而不是句子
    if re.match(r"^[（(]", s):
        return True
    if len(re.findall(r"[（(][^）)]{0,12}[）)]", s)) >= 2 and not re.search(r"[，。；：]", s):
        return True
    # 表头行（"2 值（%） P 值 t 值 P 值"）：全是统计量名、没有句读，不是句子
    if cjk_doc and not re.search(r"[，。；：、]", s) and len(re.findall(r"(?:值|[Pp]值|OR|RR|95%CI)", s)) >= 2:
        return True
    if len(s) < 40 and re.search(r"\[Mesh\]|检索式|检索策略", s):
        return True
    # 检索式整行（［Mesh］/［TIAB］组合）无论多长都不是汇报主张
    if re.search(r"[\[［]\s*(?:Mesh|TIAB|Title/Abstract)\s*[\]］]", s, re.I):
        return True
    # 排版稿把小标题链粘进正文（"2.3 … Meta 分析 2.3.1 中国儿童…"），不是结论句
    if len(re.findall(r"\d+\.\d+(?:\.\d+)?\s", s)) >= 2:
        return True
    if cjk_doc:
        # 中文论文里成段英文基本是英文摘要/参考文献，不能当主张；
        # 英文论文（cjk_doc=False）不套用此规则，避免整篇被清空。
        cjk = len(re.findall(r"[\u4e00-\u9fff]", s))
        letters = len(re.findall(r"[A-Za-z]", s))
        if letters >= 20 and cjk / max(1, cjk + letters) < 0.15:
            return True
    return False


def _make_locator(page: int, block: int, quote: str) -> Dict[str, Any]:
    return {
        "page": page,
        "block": block,
        "quote": truncate(quote, 160),
    }


def _extract_pdf(path: Path) -> Tuple[List[Dict[str, Any]], str, List[str]]:
    warnings: List[str] = []
    fitz, fitz_err = get_pymupdf()
    if fitz is not None:
        try:
            doc = fitz.open(str(path))
            pages = []
            for i, page in enumerate(doc):
                blocks = []
                try:
                    raw = page.get_text("blocks")
                    for bi, b in enumerate(raw):
                        text = b[4] if len(b) > 4 else ""
                        if text and text.strip():
                            blocks.append({"index": bi, "text": text.strip()})
                except Exception as exc:  # noqa: BLE001
                    warnings.append("page %d block extraction failed: %s" % (i + 1, exc))
                    blocks = [{"index": 0, "text": page.get_text()}]
                pages.append({"page": i + 1, "blocks": blocks, "text": "\n".join(b["text"] for b in blocks)})
            doc.close()
            return pages, "pymupdf", warnings
        except Exception as exc:  # noqa: BLE001
            warnings.append("pymupdf failed: %s" % exc)

    pdfplumber, plumber_err = optional_import("pdfplumber")
    if pdfplumber is not None:
        try:
            pages = []
            with pdfplumber.open(str(path)) as pdf:
                for i, page in enumerate(pdf.pages):
                    text = page.extract_text() or ""
                    pages.append(
                        {
                            "page": i + 1,
                            "blocks": [{"index": 0, "text": text}] if text.strip() else [],
                            "text": text,
                        }
                    )
            return pages, "pdfplumber", warnings
        except Exception as exc:  # noqa: BLE001
            warnings.append("pdfplumber failed: %s" % exc)

    pypdf, pypdf_err = optional_import("pypdf")
    if pypdf is not None:
        try:
            reader = pypdf.PdfReader(str(path))
            pages = []
            for i, page in enumerate(reader.pages):
                text = page.extract_text() or ""
                pages.append(
                    {
                        "page": i + 1,
                        "blocks": [{"index": 0, "text": text}] if text.strip() else [],
                        "text": text,
                    }
                )
            if any(p["text"].strip() for p in pages):
                return pages, "pypdf", warnings
        except Exception as exc:  # noqa: BLE001
            warnings.append("pypdf failed: %s" % exc)

    try:
        proc = subprocess.run(
            ["pdftotext", "-layout", str(path), "-"],
            capture_output=True,
            text=True,
            timeout=120,
            check=False,
        )
        if proc.returncode == 0 and proc.stdout:
            pages = []
            for i, chunk in enumerate(proc.stdout.split("\f")):
                if not chunk.strip():
                    continue
                pages.append(
                    {
                        "page": i + 1,
                        "blocks": [{"index": 0, "text": chunk.strip()}],
                        "text": chunk,
                    }
                )
            return pages, "pdftotext", warnings
    except Exception as exc:  # noqa: BLE001
        warnings.append("pdftotext failed: %s" % exc)

    raise RuntimeError(
        "无法抽取 PDF 文本。可安装以下任一后端后重试："
        "python -m pip install pymupdf pdfplumber pypdf；或安装 poppler 的 pdftotext。"
        " 细节：%s | %s | %s" % (fitz_err, plumber_err, pypdf_err)
    )


def _extract_docx(path: Path) -> Tuple[List[Dict[str, Any]], str, List[str]]:
    docx, err = optional_import("docx")
    if docx is None:
        raise RuntimeError("无法读取 DOCX，请执行 python -m pip install python-docx。原始错误：%s" % err)
    doc = docx.Document(str(path))
    blocks = []
    for i, para in enumerate(doc.paragraphs):
        if para.text.strip():
            blocks.append({"index": i, "text": para.text.strip()})
    for ti, table in enumerate(doc.tables):
        rows = [" | ".join(c.text.strip() for c in row.cells) for row in table.rows if any(c.text.strip() for c in row.cells)]
        if rows:
            blocks.append({"index": 1000 + ti, "text": "\n".join(rows)})
    pages = [{"page": 1, "blocks": blocks, "text": "\n".join(b["text"] for b in blocks)}]
    return pages, "python-docx", []


def _extract_plain(path: Path) -> Tuple[List[Dict[str, Any]], str, List[str]]:
    text = path.read_text(encoding="utf-8", errors="replace")
    blocks = [{"index": i, "text": b.strip()} for i, b in enumerate(re.split(r"\n\s*\n", text)) if b.strip()]
    pages = [{"page": 1, "blocks": blocks, "text": text}]
    return pages, "plain-text", []


def extract_pages(path: Path) -> Tuple[List[Dict[str, Any]], str, List[str]]:
    suffix = path.suffix.lower()
    if suffix == ".pdf":
        return _extract_pdf(path)
    if suffix in (".docx", ".doc"):
        return _extract_docx(path)
    return _extract_plain(path)


def _match_section_header(line: str) -> Optional[str]:
    """判断一行是否为章节标题。

    单块抽取会把正文拼成一行，像"结果。若出现重复发表…"这种句子也以
    "结果"开头；若只看前缀会把正文切成假章节。这里要求：短、不含句读、
    且关键词覆盖该行大部分内容。
    """
    stripped = line.strip()
    if not stripped:
        return None
    # 摘要/参考文献常与正文粘成一行，先按强标题切
    strong = STRONG_HEADER_RE.match(stripped)
    if strong and strong.end() <= 14:
        return "references" if re.search(r"参考文献|references", strong.group(1), re.I) else "abstract"
    if len(stripped) > 48:
        return None
    if re.search(r"[。！？；，]", stripped):
        return None
    for key, pattern, flags in SECTION_PATTERNS:
        m = re.search(pattern, stripped, flags)
        if not m:
            continue
        if (m.end() - m.start()) < 0.55 * len(stripped):
            continue
        return key
    return None


_PARA_TERMINALS = "。！？；：!?;:）)》】…"
_SEARCH_SYNTAX_RE = re.compile(r"\bAND\b|\bOR\b|\bNOT\b|Mesh|#\d")


def _can_stitch(prev_text: str, text: str) -> bool:
    """判断两个块是否是"被 PDF 跨块切断的同一句"。

    只认两种高置信情形，避免把检索式表格/参考文献行粘连成一大段：
    1. 前块以汉字结尾、后块以汉字开头（"…，注意" + "力障碍型…"）；
    2. 前块以 I/χ/R 结尾、后块以 "2<" 开头（上标 ² 丢失的 I²、χ²）。
    含 AND/OR/Mesh/#n 的检索式行一律不拼。
    """
    if len(prev_text) + len(text) > 400:
        return False
    if _SEARCH_SYNTAX_RE.search(prev_text) or _SEARCH_SYNTAX_RE.search(text[:12]):
        return False
    head, tail = text[0], prev_text[-1]
    if re.match(r"[\u4e00-\u9fff]", head):
        return bool(re.match(r"[\u4e00-\u9fff）]", tail)) and len(prev_text) <= 300
    if re.match(r"\d", head):
        return bool(re.search(r"[IχR]\s*$", prev_text)) and bool(re.match(r"\d+\s*[<>=≥≤]", text))
    return False


def _append_paragraph(
    section: Dict[str, Any],
    page_no: int,
    block_index: int,
    text: str,
    stats: Optional[Dict[str, int]] = None,
) -> None:
    """追加段落；若上一段没有句末标点，说明是 PDF 跨块切断的同一句，直接拼回。

    真实期刊 PDF 的文本块会在栏/页边界把句子切断："…（95%CI=5.1%~7.2%），注意"
    与"力障碍型（ADHD-I）患病率为3.2%…"是两个块，不拼回去就会出现"力障碍型"
    这种半截词。拼回后长句仍可再按标点切句，信息不丢。
    """
    text = str(text).strip()
    if not text:
        return
    paras = section["paragraphs"]
    if paras:
        prev = paras[-1]
        prev_text = prev["text"].rstrip()
        can_join = (
            bool(prev_text)
            and prev_text[-1] not in _PARA_TERMINALS
            and not CAPTION_RE.match(text)
            and not _is_noise_line(text)
            and _can_stitch(prev_text, text)
        )
        if can_join:
            joiner = "" if re.match(r"[\u4e00-\u9fff（(《【\[]", text) else " "
            merged = prev_text + joiner + text
            prev["text"] = merged
            prev["locator"] = _make_locator(prev["locator"]["page"], prev["locator"]["block"], merged)
            if stats is not None:
                stats["paragraphs_stitched"] = stats.get("paragraphs_stitched", 0) + 1
            return
    paras.append({"text": text, "locator": _make_locator(page_no, block_index, text)})


def detect_sections(
    pages: List[Dict[str, Any]], stats: Optional[Dict[str, int]] = None
) -> List[Dict[str, Any]]:
    """按页/块/行顺序识别章节，保留每个段落的页码与块号。

    章节标题可能位于 PDF 抽取出的大块文本中间（尤其 pypdf/pdftotext 单块），
    因此逐行扫描，而不是只看块的第一行。页眉/页脚/作者单位等在拼段前剔除，
    避免它们与正文粘连后污染整段证据。
    """
    if stats is not None:
        stats.setdefault("noise_lines", 0)
    sections: List[Dict[str, Any]] = []

    def new_section(kind: str, header: str, page_no: int) -> Dict[str, Any]:
        sec = {
            "type": kind,
            "header": header[:120],
            "start_page": page_no,
            "paragraphs": [],
        }
        sections.append(sec)
        return sec

    current: Optional[Dict[str, Any]] = None
    for page in pages:
        for block in page.get("blocks", []):
            lines = [ln for ln in block.get("text", "").splitlines() if ln.strip()]
            if not lines:
                continue
            pending: List[str] = []
            for line in lines:
                header = _match_section_header(line)
                if header:
                    if pending and current is not None:
                        _append_paragraph(current, page["page"], block["index"], " ".join(pending), stats)
                        pending = []
                    current = new_section(header, line, page["page"])
                    continue
                if _is_noise_line(line):
                    if stats is not None:
                        stats["noise_lines"] += 1
                    continue
                if current is None:
                    current = new_section("front_matter", "(标题/作者/未分类开头)", page["page"])
                pending.append(line.strip())
            if pending and current is not None:
                _append_paragraph(current, page["page"], block["index"], " ".join(pending), stats)
    return sections


def _sentences_of(
    sections: List[Dict[str, Any]],
    types: List[str],
    cjk_doc: bool = True,
    include_noise: bool = False,
    stats: Optional[Dict[str, int]] = None,
) -> List[Dict[str, Any]]:
    """收集指定章节类型的句子。

    include_noise=False 时剔除高置信度噪声句；剔除后为空时，调用方会用
    include_noise=True 再取一次做兜底，保证"清洗"不会把材料掏空。
    """
    out = []
    for sec in sections:
        if sec["type"] not in types:
            continue
        for para in sec["paragraphs"]:
            for sent in split_sentences(para["text"]):
                # 先剥小标题链/表格残片（此时用于定位分句边界的空格还在），
                # 再清理多余空格——顺序反过来会把 "回归 亚组分析" 粘成一串，
                # 导致小标题剥不干净（句首残留 "回归"）。
                raw_sent = sent
                sent = strip_leading_fragments(sent)
                if sent != raw_sent and stats is not None:
                    stats["fragment_prefix_stripped"] = stats.get("fragment_prefix_stripped", 0) + 1
                sent = normalize_inline_spaces(sent)
                # 上标丢失修复："I2<50%" → "I²<50%"，否则会留下 "…，I" + "2<50%" 两句残片
                sent = repair_superscripts(sent)
                # 句尾残片（"，注意""，其中"）清掉，避免页面上出现没说完的话
                sent = trim_dangling(sent)
                if len(sent) < 12:
                    continue
                if not include_noise and _is_noise_sentence(sent, cjk_doc):
                    if stats is not None:
                        stats["noise_sentences"] = stats.get("noise_sentences", 0) + 1
                    continue
                out.append({"text": sent, "locator": para["locator"], "section": sec["type"]})
    return out


def _score_sentence(text: str, hints: List[str], pool_kind: str = "") -> int:
    low = text.lower()
    score = sum(1 for h in hints if h.lower() in low)
    # 含真实结果数值（百分比/OR/95%CI/P 值/样本量）的句子优先做**结果**主张，
    # 避免把"采用 R 语言 4.4.1 进行 Meta 分析"这类方法描述当成结论。
    # 关键：这个加成只能作用于结果池。若对问题池也加，摘要里"患病率6.2%"
    # 会盖过真正的"本文研究…问题"句，问题页就变成结果复读，主线错乱。
    has_stat = bool(re.search(r"\d+(?:\.\d+)?\s*%|OR\s*=|RR\s*=|95\s*%\s*CI|P\s*[<=>]", text, re.I))
    if pool_kind == "results" and has_stat:
        score += 2
    elif pool_kind in ("question", "methods", "conclusion") and has_stat:
        score -= 2
    # 数字过密（≥20 个数值）多为表格行铺开，读起来不是结论句
    if len(re.findall(r"\d+(?:\.\d+)?", text)) >= 20:
        score -= 2
    if "局限" in text:
        score += 1
    if re.search(r"统计学方法|检索策略|文献筛选流程|质量评价标准", text):
        score -= 3
    # 讨论段常出现"研究表明…［83］"转述**他人**结果；它带"表明"却不是本文结论，
    # 且引用角标让页面主张不可核验。结论池里明确降权，让"本研究…揭示/更新"胜出。
    if pool_kind == "conclusion" and re.search(
        r"研究表明|研究显示|文献报道|既往研究|既往文献|一项(?:.*)?研究|已有研究", text
    ):
        score -= 3
    if pool_kind == "conclusion" and re.search(r"[［\[]\s*\d", text):
        score -= 2
    return score


def _pick(
    items: List[Dict[str, Any]],
    hints: List[str],
    limit: int,
    confidence_base: str,
    pool_kind: str = "",
) -> List[Dict[str, Any]]:
    ranked = []
    for item in items:
        score = _score_sentence(item["text"], hints, pool_kind)
        if score > 0:
            ranked.append((score, item))
    ranked.sort(key=lambda pair: (-pair[0], pair[1]["locator"]["page"], pair[1]["locator"]["block"]))
    out = []
    for score, item in ranked[:limit]:
        confidence = "high" if score >= 2 else confidence_base
        out.append(
            {
                "text": item["text"],
                "locator": item["locator"],
                "section": item["section"],
                "confidence": confidence,
                "hint_hits": score,
            }
        )
    return out


def _pick_with_fallback(
    filtered: List[Dict[str, Any]],
    raw: List[Dict[str, Any]],
    hints: List[str],
    limit: int,
    base: str,
    pool_kind: str = "",
) -> Tuple[List[Dict[str, Any]], str]:
    """优先用清洗后的句子；清洗后为空则回退到原始句子并标记，避免掏空材料。"""
    picked = _pick(filtered, hints, limit, base, pool_kind)
    if picked:
        return picked, "clean"
    picked = _pick(raw, hints, limit, base, pool_kind)
    if picked:
        return picked, "noise_fallback"
    return [], "empty"


TITLE_END_RE = re.compile(
    r"(研究|分析|评价|综述|调查|试验|观察|报告|进展|Meta\s*分析|系统评价|meta-analysis|study|analysis|review)$",
    re.I,
)


def _join_title_parts(parts: List[str]) -> str:
    out = ""
    for part in parts:
        if not out:
            out = part
        elif re.search(r"[A-Za-z0-9]$", out) or re.match(r"^[A-Za-z0-9]", part):
            out += " " + part
        else:
            out += part
    return out.strip()


def _guess_title(pages: List[Dict[str, Any]]) -> str:
    """猜测论文标题：合并被排版拆行的标题，跳过页眉/作者/单位/摘要标记。

    期刊排版稿的标题常被拆成 2~3 行，且首页首行往往是页眉，
    只取"第一行长度 > 8"会把页眉或半截标题当标题。
    """
    if not pages:
        return ""
    lines: List[str] = []
    for block in pages[0].get("blocks", []):
        for line in block.get("text", "").splitlines():
            s = line.strip()
            if not s or _is_noise_line(s):
                continue
            lines.append(s)
    chunks: List[str] = []
    for s in lines:
        if chunks and len(s) < 8:
            break
        if re.search(r"[。！？；]$", s):
            break
        if re.search(r"(摘要|关键词|Abstract|Key\s*words)", s):
            break
        if re.match(r"^\s*(?:\d+(?:\.\d+)*\s*)?(?:引言|前言|中图分类号)", s):
            break
        chunks.append(s)
        if len(_join_title_parts(chunks)) >= 140 or len(chunks) >= 4:
            break
    for n in range(1, min(3, len(chunks)) + 1):
        cand = _join_title_parts(chunks[:n])
        if 10 <= len(cand) <= 200 and TITLE_END_RE.search(cand):
            return cand[:200]
    if chunks:
        cand = _join_title_parts(chunks[: min(2, len(chunks))])
        if 10 <= len(cand) <= 200:
            return cand[:200]
        return chunks[0][:200]
    return ""


def _cjk_document(pages: List[Dict[str, Any]]) -> bool:
    """判断整篇材料是否以中文为主，用于决定是否剔除成段英文。

    英文按字母计、中文按字计，字母数天然是汉字数的数倍，直接比较会
    把中文期刊（含大量英文摘要/参考文献）误判为英文文献。
    """
    text = "\n".join(p.get("text", "") for p in pages[:20])
    cjk = len(re.findall(r"[\u4e00-\u9fff]", text))
    latin = len(re.findall(r"[A-Za-z]", text))
    return cjk > latin / 3.0


def _extract_captions(pages: List[Dict[str, Any]]) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    """抽取图/表题注与编号，作为图表清单与正文引用的唯一来源。"""
    figures: List[Dict[str, Any]] = []
    tables: List[Dict[str, Any]] = []
    pattern = re.compile(
        r"^\s*(?:图|表|figure|fig\.?|table)\s*([0-9]+(?:[.-][0-9]+)?)\s*[:：.、\-—]?\s*(.{4,240})$",
        re.I,
    )
    for page in pages:
        for block in page.get("blocks", []):
            for line in block.get("text", "").splitlines():
                m = pattern.match(line.strip())
                if not m:
                    continue
                kind = "table" if re.match(r"表|table", line.strip(), re.I) else "figure"
                cid = numbered_id(line) or ("表" if kind == "table" else "图") + m.group(1)
                entry = {
                    "id": cid,
                    "caption": line.strip()[:300],
                    "locator": _make_locator(page["page"], block["index"], line),
                }
                (tables if kind == "table" else figures).append(entry)
    # 去重（同一编号可能跨块重复）
    for collection in (figures, tables):
        seen = set()
        unique = []
        for item in collection:
            if item["id"] in seen:
                continue
            seen.add(item["id"])
            unique.append(item)
        collection[:] = unique
    return figures, tables


def extract(paper_path: str) -> Dict[str, Any]:
    path = Path(paper_path).resolve()
    if not path.exists():
        raise FileNotFoundError("论文材料不存在：%s" % path)
    pages, backend, warnings = extract_pages(path)
    # 扫描版/图片版 PDF 几乎没有文本层。这类材料必须先 OCR，本 Skill 不含 OCR；
    # 与其静默产出一份空壳 PPT，不如在这里明确判定并给出可操作提示。
    total_chars = sum(len(str(p.get("text") or "")) for p in pages)
    chars_per_page = total_chars / max(1, len(pages))
    scanned_pdf_likely = chars_per_page < 60
    if scanned_pdf_likely:
        warnings.append(
            "文本层几乎为空（平均 %.0f 字/页），该 PDF 很可能是扫描版/图片版；"
            "请先用 OCR 转成可选中文本，或改用原始排版稿。继续执行只会得到空或残缺内容。" % chars_per_page
        )
    cjk_doc = _cjk_document(pages)
    stats: Dict[str, int] = {}
    sections = detect_sections(pages, stats)
    figures, tables = _extract_captions(pages)

    def pools(types: List[str]) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
        return (
            _sentences_of(sections, types, cjk_doc, False, stats),
            _sentences_of(sections, types, cjk_doc, True, stats),
        )

    intro_clean, intro_raw = pools(["front_matter", "abstract", "introduction"])
    method_clean, method_raw = pools(["methods"])
    result_clean, result_raw = pools(["results"])
    limit_clean, limit_raw = pools(["limitations", "discussion", "conclusion"])
    # 结论单独成池：结论页要引用论文自己的结论句，不能拿"问题回扣"模板句冒充原文。
    # 很多中文论文没有独立"结论"章，总结句在"讨论"末段；把 discussion 一并纳入，
    # 再由 CONCLUSION_HINTS 打分挑"表明/验证/综上"那类总结句。
    concl_clean, concl_raw = pools(["conclusion", "discussion"])

    research_question, rq_mode = _pick_with_fallback(intro_clean, intro_raw, QUESTION_HINTS, 3, "medium", "question")
    if method_clean or method_raw:
        method_items, method_mode = _pick_with_fallback(method_clean, method_raw, METHOD_HINTS, 5, "medium", "methods")
    else:  # 无独立方法章节时从引言/摘要取，置信度下降
        method_items, method_mode = _pick_with_fallback(intro_clean, intro_raw, METHOD_HINTS, 5, "low", "methods")
    result_items, result_mode = _pick_with_fallback(result_clean, result_raw, RESULT_HINTS, 6, "medium", "results")
    # 限制页只接受"真的在讲局限"的句子；弱信号（however 之类）不进，宁缺勿滥
    limit_strict = [i for i in limit_clean if LIMIT_STRICT_RE.search(i["text"])]
    if limit_strict:
        limit_items = _pick(limit_strict, LIMIT_HINTS, 4, "low") or [
            {
                "text": i["text"],
                "locator": i["locator"],
                "section": i["section"],
                "confidence": "low",
                "hint_hits": 0,
            }
            for i in limit_strict[:4]
        ]
        limit_mode = "strict_keyword"
    else:
        limit_items, limit_mode = [], "empty"

    # 结论句：优先取结论章节里带"表明/验证/综上/conclude/we show"等信号的话，
    # 没有信号就取该章节首句；抽取不到则留空，由 plan_deck 明确标注回退。
    CONCLUSION_HINTS = [
        "表明", "验证", "证实", "综上", "因此", "表明", "说明", "有效",
        "揭示", "系统整合", "更新", "综合", "总体来说",
        "conclude", "conclusion", "we show", "demonstrate", "suggest", "confirm",
    ]
    conclusion_items, conclusion_mode = _pick_with_fallback(
        concl_clean, concl_raw, CONCLUSION_HINTS, 2, "medium", "conclusion"
    )
    if not conclusion_items and concl_clean:
        conclusion_items = [
            {
                "text": i["text"],
                "locator": i["locator"],
                "section": i["section"],
                "confidence": "low",
                "hint_hits": 0,
            }
            for i in concl_clean[:2]
        ]
        conclusion_mode = "section_first_sentence"

    uncertainties: List[str] = []
    if not research_question:
        uncertainties.append("未从引言中识别到明确研究问题句；请人工确认后用 --overrides 补充。")
    if not (method_clean or method_raw):
        uncertainties.append("未识别到独立方法章节；方法条目从引言/摘要中抽取，置信度较低。")
    if not result_items:
        uncertainties.append("未识别到独立结果章节；结果条目可能为空。")
    if not limit_items:
        uncertainties.append("未识别到显式限制章节；限制页采用保守表述并标注不确定性。")
    if scanned_pdf_likely:
        uncertainties.append(
            "文本层几乎为空（%.0f 字/页），判定为扫描版 PDF：需先 OCR 才能抽取正文与图表。" % chars_per_page
        )
    fallback_fields = [
        name
        for name, mode in (
            ("research_question", rq_mode),
            ("methods", method_mode),
            ("results", result_mode),
            ("limitations", limit_mode),
        )
        if mode == "noise_fallback"
    ]
    if fallback_fields:
        uncertainties.append(
            "以下字段清洗后无可用句子，已回退到未清洗文本（可能含页眉/外文摘要）：%s" % "、".join(fallback_fields)
        )

    title = _guess_title(pages)

    return {
        "paper": {
            "path": str(path),
            "sha256": sha256_file(path),
            "size_bytes": path.stat().st_size,
            "extract_backend": backend,
            "warnings": warnings,
        },
        "preprocessing": {
            "cjk_dominant": cjk_doc,
            "noise_lines_dropped": stats.get("noise_lines", 0),
            "noise_sentences_dropped": stats.get("noise_sentences", 0),
            "fragment_prefix_stripped": stats.get("fragment_prefix_stripped", 0),
            "noise_fallback_fields": fallback_fields,
            "chars_per_page": round(chars_per_page, 1),
            "scanned_pdf_likely": scanned_pdf_likely,
        },
        "page_count": len(pages),
        "title_guess": title,
        "sections": [
            {
                "type": sec["type"],
                "header": sec["header"],
                "start_page": sec["start_page"],
                "paragraph_count": len(sec["paragraphs"]),
            }
            for sec in sections
        ],
        "mainline": {
            "research_question": research_question,
            "methods": method_items,
            "results": result_items,
            "limitations": limit_items,
            "conclusion": conclusion_items,
        },
        "figures": figures,
        "tables": tables,
        "uncertainties": uncertainties,
        "notes": [
            "text 与 quote 均为原文句子，未做改写；汇报页的凝练表述在 plan_deck.py 中生成并记录来源。",
            "confidence 为启发式打分结果，仅表示证据强度，不代表事实正确性。",
        ],
    }


def main(argv: List[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="抽取论文主线与证据定位")
    ap.add_argument("--paper", required=True, help="论文材料路径（pdf/docx/txt/md）")
    ap.add_argument("--out", required=True, help="输出 paper_profile.json 路径")
    ap.add_argument("--overrides", help="可选：人工补充 JSON，字段覆盖 mainline 中的条目")
    args = ap.parse_args(argv)

    profile = extract(args.paper)
    if args.overrides:
        overrides = read_json(args.overrides, {})
        for key, value in overrides.items():
            if key in profile["mainline"]:
                profile["mainline"][key] = value
                profile.setdefault("overrides_applied", []).append(key)
    write_json(args.out, profile)
    print(
        "[extract_paper] backend=%s pages=%d figures=%d tables=%d noise_lines=%d noise_sentences=%d out=%s"
        % (
            profile["paper"]["extract_backend"],
            profile["page_count"],
            len(profile["figures"]),
            len(profile["tables"]),
            profile.get("preprocessing", {}).get("noise_lines_dropped", 0),
            profile.get("preprocessing", {}).get("noise_sentences_dropped", 0),
            args.out,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
