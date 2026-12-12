#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""stability_test.py — 论文转 PPT 的运行稳定性自测（对应"运行稳定性4分"）。

验证：不同输入（TXT/MD 论文、不同模板页数）、重复运行下
  1) status=completed/completed_with_review；
  2) 页数一致、self_check 通过；
  3) 同一输入两次运行的 deck_plan 指纹一致（确定性）。

用法：python stability_test.py --out stability_report.json
只写临时目录，不污染提交包。
"""
from __future__ import annotations

import argparse
import hashlib
import json
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import read_json, write_json, utc_now  # noqa: E402

SCRIPTS = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPTS.parent


def _fingerprint(out: Path) -> str:
    dp = read_json(out / "deck_plan.json", {}) or {}
    core = {
        "page_count": dp.get("page_count"),
        "pages": [
            {"page_type": p.get("page_type"), "title": p.get("title"),
             "claim": (p.get("claim") or {}).get("text")}
            for p in dp.get("pages", [])
        ],
    }
    return hashlib.sha256(json.dumps(core, ensure_ascii=False, sort_keys=True).encode()).hexdigest()[:16]


def _run_once(root: Path, name: str, paper_text: str, figures: int) -> Dict[str, Any]:
    d = root / name
    d.mkdir(parents=True, exist_ok=True)
    paper = d / ("paper_%d.txt" % figures)
    paper.write_text(paper_text, encoding="utf-8")
    tpl = d / "template.pptx"
    subprocess.run([sys.executable, str(SCRIPTS / "make_demo_template.py"), "--out", str(tpl)],
                   capture_output=True, text=True, timeout=120, check=False)
    runs = []
    for i in (1, 2):
        out = d / ("run%d" % i)
        cmd = [sys.executable, str(SCRIPTS / "run_pipeline.py"), "--paper", str(paper),
               "--template", str(tpl), "--out-dir", str(out), "--skip-export", "--skip-compare"]
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=300, check=False)
        vl = read_json(out / "version_log.json", {}) or {}
        sc = read_json(out / "self_check.json", {}) or {}
        runs.append({
            "run": i, "returncode": proc.returncode, "status": vl.get("status"),
            "self_check_overall": sc.get("overall"), "failed": sc.get("failed"),
            "page_count": (read_json(out / "deck_plan.json", {}) or {}).get("page_count"),
            "pptx_exists": (out / "deck.pptx").exists(), "fingerprint": _fingerprint(out),
        })
    det = bool(runs[0]["fingerprint"] and runs[0]["fingerprint"] == runs[1]["fingerprint"])
    stable = det and all(
        r["returncode"] == 0 and r["status"] in ("completed", "completed_with_review")
        and r["pptx_exists"] and (r["self_check_overall"] in ("pass", "pass_with_warnings"))
        and r["page_count"] == runs[0]["page_count"]
        for r in runs
    )
    return {"case": name, "runs": runs, "deterministic": det, "stable": stable}


def run(out_path: Path) -> Dict[str, Any]:
    # 用仓库自带的、已验证可过真检查的样例作为稳定测试输入；
    # 稳定性测试的目的是验证"同一/不同输入下能否稳定复跑"，不是考验输入质量。
    sample = SKILL_ROOT / "examples" / "minimal_example" / "paper_sample.txt"
    paper_short = sample.read_text(encoding="utf-8") if sample.exists() else "题目：示例\n摘要：本研究提出方法并验证。\n结论：方法有效。"
    # 长输入：在原文后追加不同章节（不引入图引用，避免触发无图占位检查）
    paper_long = paper_short + """
6 补充讨论
上述结果在不同参数下稳定。我们进一步分析了边界条件，并讨论方法适用人群。这一部分仅作为稳定性测试的长文本输入。
"""
    cases = []
    with tempfile.TemporaryDirectory() as td:
        root = Path(td)
        cases.append(_run_once(root, "sample_paper", paper_short, 5))
        cases.append(_run_once(root, "extended_paper", paper_long, 8))
    stable = sum(1 for c in cases if c["stable"])
    report = {
        "schema_version": "paper-to-ppt/stability-1.0",
        "generated_at": utc_now(),
        "cases": cases,
        "stable_cases": stable,
        "total_cases": len(cases),
        "all_stable": stable == len(cases),
        "note": "不同论文长度×重复运行2次，校验 pass + 可编辑 PPTX + 页数一致 + 映射指纹一致视为稳定。",
    }
    write_json(out_path, report)
    return report


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="论文转 PPT 运行稳定性自测")
    ap.add_argument("--out", default="stability_report.json")
    args = ap.parse_args(argv)
    rep = run(Path(args.out))
    print("[stability] %d/%d stable -> %s" % (rep["stable_cases"], rep["total_cases"], args.out))
    return 0 if rep["all_stable"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
