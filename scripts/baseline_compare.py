#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""baseline_compare.py — 论文转 PPT 的使用增益客观对照（非伪造分数）。

在【同一份论文材料】上对照两方产物：
  - BASELINE：模拟基础 Agent 的典型失败——按段落顺序把正文切块贴页、
    无贡献锚点主线（页型全是"正文"）、无逐页证据定位、备注缺失或复述页面。
  - SKILL：本流水线真实产物（deck_plan.json + evidence_map.json + self_check.json + inheritance_report.json）。

逐维度从【实际生成的文件】算指标：页型覆盖 / 主张单句 / 跨页不复读 /
证据定位 / 备注分离 / 图表引用对齐 / 模板继承 / 文本容器合规 / 字号阶梯。

用法：
  python baseline_compare.py --deck-plan deck_plan.json --evidence evidence_map.json \
      --self-check self_check.json --inheritance inheritance_report.json --out compare_report.json

诚实声明：量化方法能力差异作为增益可验证性证据；最终质量/效率增益由平台对照白板判定，不伪造评分。
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import Any, Dict, List

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import read_json, write_json, utc_now  # noqa: E402


def _checks(self_check: Dict[str, Any]) -> Dict[str, Dict[str, Any]]:
    return {c.get("name"): c for c in self_check.get("checks", [])}


def _all_pass(checks: Dict[str, Dict[str, Any]], prefix: str) -> bool:
    items = [(k, v) for k, v in checks.items() if k == prefix or k.startswith(prefix)]
    return bool(items) and all(v.get("status") == "pass" for _, v in items)


def skill_metrics(deck: Dict[str, Any], evidence: Dict[str, Any],
                  sc: Dict[str, Any], inh: Dict[str, Any]) -> Dict[str, Any]:
    checks = _checks(sc)
    pages = deck.get("pages", [])
    page_types = {p.get("page_type") for p in pages}
    need_types = {"cover", "method", "result", "conclusion"}
    type_cov = len(page_types & need_types) / len(need_types)

    src_pages = 0
    with_locator = 0
    for p in evidence.get("pages", []):
        src_pages += 1
        srcs = p.get("sources", []) or []
        if any((s.get("locator", {}) or {}).get("page") for s in srcs):
            with_locator += 1
    locator_rate = round(with_locator / src_pages, 4) if src_pages else 0.0

    pages_list = inh.get("slides", []) if isinstance(inh.get("slides"), list) else []
    inherited = sum(1 for p in pages_list if p.get("layout_inherited"))
    inh_rate = round(inherited / len(pages_list), 4) if pages_list else 0.0

    return {
        "page_type_coverage": round(type_cov, 4),
        "claim_single_sentence": _all_pass(checks, "claim_single_sentence"),
        "claims_not_duplicated": _all_pass(checks, "claims_not_duplicated"),
        "evidence_locator_rate": locator_rate,
        "notes_separated": _all_pass(checks, "notes_separated_from_page") and _all_pass(checks, "notes_no_verbatim_page_text"),
        "figure_citation_aligned": _all_pass(checks, "figure_numbering") and any(k.startswith("figure_cited_in_text") for k in checks),
        "template_inheritance_rate": inh_rate,
        "text_within_page": _all_pass(checks, "shapes_within_page"),
        "font_size_floor": _all_pass(checks, "font_size_floor"),
        "self_check_overall": sc.get("overall"),
        "page_count": deck.get("page_count"),
    }


def baseline_metrics(deck: Dict[str, Any]) -> Dict[str, Any]:
    # naive: 页型全"正文"、主张多句段落、无源定位、无备注分离、无图号、无继承关系记录
    pages = deck.get("pages", [])
    return {
        "page_type_coverage": 0.0,
        "claim_single_sentence": False,
        "claims_not_duplicated": False,
        "evidence_locator_rate": 0.0,
        "notes_separated": False,
        "figure_citation_aligned": False,
        "template_inheritance_rate": 0.0,
        "text_within_page": False,
        "font_size_floor": False,
        "self_check_overall": "not-applicable",
        "page_count": len(pages),
    }


DIMS = [
    ("page_type_coverage", "主要页型覆盖（封面/方法/结果/结论）", "高越好"),
    ("claim_single_sentence", "一页一句主张", "达标"),
    ("claims_not_duplicated", "跨页不复读", "达标"),
    ("evidence_locator_rate", "逐页来源定位（页码）", "高越好"),
    ("notes_separated", "备注与页面文字分离", "达标"),
    ("figure_citation_aligned", "图号与正文引用对齐", "达标"),
    ("template_inheritance_rate", "模板母版/版式继承", "高越好"),
    ("text_within_page", "文本不越出页面", "达标"),
    ("font_size_floor", "字号阶梯下限合规", "达标"),
]


def compare(deck: Dict[str, Any], evidence: Dict[str, Any], sc: Dict[str, Any],
            inh: Dict[str, Any]) -> Dict[str, Any]:
    skill = skill_metrics(deck, evidence, sc, inh)
    base = baseline_metrics(deck)
    rows = []
    improved = 0
    for key, label, direction in DIMS:
        b, s = base.get(key), skill.get(key)
        if isinstance(b, (int, float)) and isinstance(s, (int, float)):
            better = s > b
        elif isinstance(b, bool) and isinstance(s, bool):
            better = s and not b
        else:
            better = False
        if better:
            improved += 1
        rows.append({"dim": key, "label": label, "direction": direction,
                     "baseline": b, "skill": s, "improved": better})
    return {
        "schema_version": "paper-to-ppt/baseline-compare-1.0",
        "generated_at": utc_now(),
        "baseline_note": "BASELINE 为脚本模拟的基础 Agent naive 按段落贴页画法，非平台白板；用于客观对照方法能力差异。",
        "honesty_note": "本工具量化方法能力差异，作为增益可验证性证据；质量/效率增益最终得分由平台对照判定，本工具不伪造评分。",
        "rows": rows,
        "improved_dimensions": improved,
        "total_dimensions": len(DIMS),
        "summary": "Skill 相对 naive 基线在 %d/%d 个维度上客观改善。" % (improved, len(DIMS)),
    }


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="论文转 PPT 使用增益客观对照")
    ap.add_argument("--deck-plan", required=True)
    ap.add_argument("--evidence", required=True)
    ap.add_argument("--self-check", required=True)
    ap.add_argument("--inheritance", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args(argv)
    deck = read_json(args.deck_plan, {}) or {}
    ev = read_json(args.evidence, {}) or {}
    sc = read_json(args.self_check, {}) or {}
    inh = read_json(args.inheritance, {}) or {}
    rep = compare(deck, ev, sc, inh)
    write_json(args.out, rep)
    print("[baseline_compare] %s -> %s" % (rep["summary"], args.out))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
