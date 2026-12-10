#!/usr/bin/env python3
# -*- coding: utf-8 -*-
""" verify.py — 生成逐页证据映射与偏差报告，完成最终复核汇总。

输出：
- evidence_map.json：每页主张、来源定位、图号引用、讲稿、未追溯数值
- verification.json：证据完整性统计与最终状态
- deviation_report.md：人可读的逐页偏差/不确定性/失败项汇总

用法：
  python verify.py --deck-plan <json> --pptx <pptx> --self-check <json> \
      --export-report <json> --inheritance <json> --out-dir <run_dir>
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from typing import Any, Dict, List

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import read_json, require_pptx, sha256_file, write_json, write_text  # noqa: E402

pptx = require_pptx()
from pptx import Presentation  # noqa: E402

NUMBER_RE = re.compile(r"(?<![\dA-Za-z])(\d+(?:\.\d+)?)\s*(%|％)?(?![\dA-Za-z])")


def _has_notes(slide) -> bool:
    try:
        return bool((slide.notes_slide.notes_text_frame.text or "").strip())
    except Exception:  # noqa: BLE001
        return False


def _slide_text(slide) -> str:
    parts = []
    for shape in slide.shapes:
        try:
            if shape.has_text_frame:
                parts.append(shape.text_frame.text)
        except Exception:  # noqa: BLE001
            pass
    return "\n".join(parts)


def _generated_text(page: Dict[str, Any]) -> str:
    parts = [str(page.get("title", "")), str(page.get("claim", {}).get("text", ""))]
    parts.extend(str(b.get("text", "")) for b in page.get("bullets", []))
    return "\n".join(parts)


def _source_text(page: Dict[str, Any]) -> str:
    return "\n".join(str(s.get("quote", "")) for s in page.get("sources", []))


def _untraceable_numbers(page: Dict[str, Any]) -> List[str]:
    generated = _generated_text(page)
    source = _source_text(page)
    found: List[str] = []
    for m in NUMBER_RE.finditer(generated):
        token = m.group(0).strip()
        if token in source:
            continue
        if re.search(r"(?:图|表)\s*%s" % re.escape(m.group(1)), generated):
            continue
        found.append(token)
    return sorted(set(found))


def verify(
    plan: Dict[str, Any],
    pptx_path: Path,
    self_check: Dict[str, Any],
    export_report: Dict[str, Any],
    inheritance: Dict[str, Any],
    out_dir: Path,
) -> Dict[str, Any]:
    prs = Presentation(str(pptx_path))
    slides = list(prs.slides)
    pages = plan.get("pages", [])
    evidence_pages: List[Dict[str, Any]] = []
    missing_locators: List[str] = []
    untraceable_total: List[Dict[str, Any]] = []

    for idx, page in enumerate(pages):
        text = _slide_text(slides[idx]) if idx < len(slides) else ""
        # 封面标题中的年份（如论文题名里的 2010—2024）不是实验结果数值，
        # 不纳入"不可追溯数值"检查，避免误报。
        bad_nums = [] if page.get("page_type") == "cover" else _untraceable_numbers(page)
        if bad_nums:
            untraceable_total.append({"page": page.get("page_no"), "numbers": bad_nums})
        for s in page.get("sources", []):
            loc = s.get("locator") or {}
            if not loc.get("page") or loc.get("block") is None:
                missing_locators.append("p%s:%s" % (page.get("page_no"), s.get("quote", "")[:24]))
        evidence_pages.append(
            {
                "page_no": page.get("page_no"),
                "page_type": page.get("page_type"),
                "title": page.get("title"),
                "claim": page.get("claim", {}).get("text"),
                "bullets": [b.get("text") for b in page.get("bullets", [])],
                "sources": page.get("sources", []),
                "figure_refs": page.get("figure_refs", []),
                "notes": page.get("notes", ""),
                "untraceable_numbers": bad_nums,
                "pptx_text_probe": text[:160],
                "notes_written": _has_notes(slides[idx]) if idx < len(slides) else False,
            }
        )

    evidence = {
        "plan_sha256": sha256_file(out_dir / "deck_plan.json") if (out_dir / "deck_plan.json").exists() else None,
        "pptx_sha256": sha256_file(pptx_path),
        "pages": evidence_pages,
        "summary": {
            "page_count": len(pages),
            "source_count": sum(len(p.get("sources", [])) for p in pages),
            "missing_locators": missing_locators,
            "untraceable_number_pages": len(untraceable_total),
        },
    }
    write_json(out_dir / "evidence_map.json", evidence)

    failed_checks = [c for c in self_check.get("checks", []) if c.get("status") == "fail"]
    fallbacks = inheritance.get("fallbacks", [])
    uncertainties = list(plan.get("uncertainties", []))
    export_warnings = export_report.get("warnings", [])

    overall = "pass"
    if failed_checks or missing_locators or untraceable_total or (export_report.get("status") in ("failed", "page_count_mismatch")):
        overall = "needs_review"

    lines = [
        "# 逐页偏差与复核记录",
        "",
        "- 总体状态：**%s**" % overall,
        "- PPTX：`%s`" % pptx_path,
        "- 自检：%d/%d 项通过" % (self_check.get("passed", 0), self_check.get("total_checks", 0)),
        "- 导出：%s，导出器 %s" % (export_report.get("status"), export_report.get("exporter")),
        "",
        "## 逐页来源与偏差",
        "",
        "| 页 | 类型 | 主张 | 来源定位 | 图号 | 不可追溯数值 |",
        "|---|---|---|---|---|---|",
    ]
    for p in evidence_pages:
        locs = "、".join(
            "p%s/b%s" % (s.get("locator", {}).get("page", "?"), s.get("locator", {}).get("block", "?"))
            for s in p.get("sources", [])[:3]
        ) or "无"
        lines.append(
            "| %s | %s | %s | %s | %s | %s |"
            % (
                p["page_no"],
                p["page_type"],
                str(p["claim"])[:46].replace("|", "/"),
                locs,
                ",".join(p["figure_refs"]) or "-",
                ",".join(p["untraceable_numbers"]) or "-",
            )
        )

    lines.extend(["", "## 自检失败项", ""])
    if failed_checks:
        for c in failed_checks:
            lines.append("- p%s `%s`：%s" % (c.get("page"), c.get("name"), c.get("detail")))
    else:
        lines.append("- 无")

    lines.extend(["", "## 生成阶段回退与替代", ""])
    if fallbacks:
        for f in fallbacks:
            lines.append("- p%s `%s`：%s" % (f.get("page"), f.get("type"), f.get("detail")))
    else:
        lines.append("- 无")

    lines.extend(["", "## 抽取与汇报不确定性", ""])
    for u in uncertainties:
        lines.append("- %s" % u)

    lines.extend(["", "## 导出告警", ""])
    if export_warnings:
        for w in export_warnings:
            lines.append("- %s" % w)
    else:
        lines.append("- 无")

    lines.extend(
        [
            "",
            "## 复跑提示",
            "",
            "1. 按 README 的安装步骤准备 python-pptx / Pillow 与导出器。",
            "2. 使用 `run_pipeline.py` 以相同输入与配置重跑，比对 version_log.json 中的输入哈希。",
            "3. 打开 deck.pptx 检查母版/版式继承；打开 render/*.png 与 PDF 逐页比对。",
            "",
        ]
    )
    write_text(out_dir / "deviation_report.md", "\n".join(lines))

    result = {
        "overall": overall,
        "evidence_map": str(out_dir / "evidence_map.json"),
        "deviation_report": str(out_dir / "deviation_report.md"),
        "failed_check_count": len(failed_checks),
        "fallback_count": len(fallbacks),
        "untraceable_number_pages": untraceable_total,
        "missing_locators": missing_locators,
        "export_status": export_report.get("status"),
    }
    write_json(out_dir / "verification.json", result)
    return result


def main(argv: List[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="生成证据映射与偏差报告")
    ap.add_argument("--deck-plan", required=True)
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--self-check", required=True)
    ap.add_argument("--export-report", required=True)
    ap.add_argument("--inheritance", required=True)
    ap.add_argument("--out-dir", required=True)
    args = ap.parse_args(argv)

    out = Path(args.out_dir)
    result = verify(
        read_json(args.deck_plan),
        Path(args.pptx),
        read_json(args.self_check),
        read_json(args.export_report),
        read_json(args.inheritance),
        out,
    )
    print("[verify] overall=%s out=%s" % (result["overall"], out))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
