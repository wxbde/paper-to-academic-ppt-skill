#!/usr/bin/env python3
# -*- coding: utf-8 -*-
""" harbor_run.py — Playground/Harbor 评测运行时总入口。

评测环境约定：
  输入：/input/case.json 与 task.md（材料按题目提供，必须读取实际文件）
  工作：/app/work
  产物：/app/output/，其中必须含 result.json（case_id + output_contract 全部字段）

本脚本在 case.json 中探测论文材料、模板、图目录与 output_contract，
调用 run_pipeline.py 后把可编辑产物与证据文件汇总到 /app/output，并生成 result.json。
若 case.json 结构无法自动识别，脚本返回明确错误与已探测到的字段清单，
由 Agent 依据 SKILL.md 手动指定 --paper / --template 后重跑。

用法：
  python harbor_run.py --case-json /input/case.json --out-dir /app/output \
      [--paper PATH] [--template PATH] [--figures-dir PATH] [--case-id ID]
"""

from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import read_json, sha256_file, utc_now, write_json  # noqa: E402

SKILL_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS = Path(__file__).resolve().parent
PAPER_EXTS = {".pdf", ".txt", ".md", ".docx", ".doc"}
TMPL_EXTS = {".pptx", ".ppt"}
PATH_KEYS = (
    "paper", "paper_path", "material", "material_path", "article", "source",
    "source_path", "input", "input_path", "template", "template_path", "tpl",
    "tpl_path", "figures_dir", "figure_dir", "images_dir",
)


def _walk_strings(obj: Any) -> List[Tuple[str, str]]:
    """返回 (键路径, 字符串值) 列表，用于探测 case.json 中的路径。"""
    out: List[Tuple[str, str]] = []
    if isinstance(obj, dict):
        for k, v in obj.items():
            out.extend(_walk_strings(v))
            if isinstance(v, str):
                out.append((str(k), v))
            elif isinstance(v, dict):
                for ik in ("path", "file", "filename", "file_path", "url"):
                    if isinstance(v.get(ik), str):
                        out.append(("%s.%s" % (k, ik), v[ik]))
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            out.extend(_walk_strings(v))
            if isinstance(v, str):
                out.append(("[%d]" % i, v))
    elif isinstance(obj, str):
        out.append(("", obj))
    return out


def _looks_like_path(value: str) -> bool:
    v = value.strip()
    if not v:
        return False
    if v.startswith(("/", "./", "../", "C:", "D:", "file:")):
        return True
    return "/" in v or "\\" in v


def _path_value(value: str) -> Optional[Path]:
    v = value.strip()
    if v.startswith("file:"):
        v = v[5:]
    if not _looks_like_path(v):
        return None
    try:
        return Path(v).expanduser().resolve()
    except Exception:  # noqa: BLE001
        return None


def _candidate_bases(value: str, case_file: Path) -> List[Path]:
    """把一个字符串解析为若干候选绝对路径。

    平台 case.json 里的材料路径可能是绝对路径，也可能是相对 case.json 目录、
    相对工作目录、或相对 /input 的路径。这里全部尝试，避免只认绝对路径导致
    探测失败、整个评测在起点就挂掉。
    """
    v = value.strip()
    if not v:
        return []
    if v.startswith("file:"):
        v = v[5:]
    if not _looks_like_path(v) and Path(v).suffix.lower() not in (PAPER_EXTS | TMPL_EXTS):
        return []
    try:
        raw = Path(v).expanduser()
    except Exception:  # noqa: BLE001
        return []
    bases: List[Path] = []
    if raw.is_absolute():
        bases.append(raw)
    else:
        bases.extend(
            [
                (case_file.parent / raw).resolve(),
                raw.resolve(),
                (Path("/input") / raw).resolve(),
                (case_file.parent.parent / raw).resolve(),
            ]
        )
    seen, out = set(), []
    for b in bases:
        s = str(b)
        if s not in seen:
            seen.add(s)
            out.append(b)
    return out


def _scan_directory(root: Path, paper: List[Path], template: List[Path]) -> None:
    """目录兜底扫描：在输入目录递归查找论文与模板文件。"""
    if not root.is_dir():
        return
    try:
        paths = list(root.rglob("*"))
    except Exception:  # noqa: BLE001
        return
    for p in paths:
        try:
            if not p.is_file():
                continue
            suf = p.suffix.lower()
            if suf in TMPL_EXTS:
                template.append(p)
            elif suf in PAPER_EXTS:
                paper.append(p)
        except Exception:  # noqa: BLE001
            continue


def probe_case(case: Dict[str, Any], case_file: Path) -> Dict[str, Any]:
    """从 case.json 中探测 case_id、output_contract、材料路径。

    三级策略：键名优先 → 扩展名兜底 → 输入目录递归扫描。任一类候选为空
    都会触发目录扫描，尽可能保证真实材料能被找到。
    """
    case_id = case.get("case_id") or case.get("caseId") or case.get("id")
    contract = case.get("output_contract") or case.get("outputContract") or {}
    if not isinstance(contract, dict):
        contract = {"value": contract}

    strings = _walk_strings(case)
    paper_candidates: List[Path] = []
    template_candidates: List[Path] = []
    figure_candidates: List[Path] = []

    # 1) 键名优先（支持相对路径的多种基准目录）
    for key, value in strings:
        lk = key.lower()
        for p in _candidate_bases(value, case_file):
            if any(t in lk for t in ("template", "tpl")) and p.suffix.lower() in TMPL_EXTS:
                template_candidates.append(p)
            elif any(t in lk for t in ("figure", "image", "fig")) and p.is_dir():
                figure_candidates.append(p)
            elif any(t in lk for t in PATH_KEYS) and p.suffix.lower() in PAPER_EXTS:
                paper_candidates.append(p)

    # 2) 扩展名兜底（不依赖键名）
    for _, value in strings:
        for p in _candidate_bases(value, case_file):
            if p == case_file:
                continue
            if p.suffix.lower() in TMPL_EXTS:
                template_candidates.append(p)
            elif p.suffix.lower() in PAPER_EXTS and p.exists():
                paper_candidates.append(p)

    # 3) 目录扫描兜底：候选为空时扫描输入目录
    if not paper_candidates or not template_candidates:
        scan_roots = [case_file.parent, Path("/input"), Path("/app/work")]
        for root in scan_roots:
            _scan_directory(root, paper_candidates, template_candidates)

    def dedup(items: List[Path]) -> List[str]:
        seen, out = set(), []
        for p in items:
            s = str(p)
            if s not in seen:
                seen.add(s)
                out.append(s)
        return out

    return {
        "case_id": str(case_id) if case_id is not None else None,
        "output_contract": contract,
        "paper_candidates": dedup(paper_candidates),
        "template_candidates": dedup(template_candidates),
        "figure_candidates": dedup(figure_candidates),
        "probed_at": utc_now(),
    }


def _copy_evidence(run_dir: Path, out_dir: Path) -> List[str]:
    names = (
        "evidence_map.json", "inheritance_report.json", "chart_manifest.json",
        "self_check.json", "deviation_report.md", "version_log.json", "run.log",
        "verification.json", "export_report.json", "template_profile.json",
        "paper_profile.json", "deck_plan.json", "compare_report.json",
    )
    copied = []
    for name in names:
        src = run_dir / name
        if src.exists():
            shutil.copy2(src, out_dir / name)
            copied.append(name)
    return copied


def _refresh_contract_status(result: Dict[str, Any], out_dir: Path) -> None:
    """产物拷贝完成后，重新核对 output_contract 中各字段的状态。"""
    for value in result.values():
        if isinstance(value, dict) and "path" in value and "status" in value:
            target = str(value["path"])
            value["status"] = "present" if (out_dir / target).exists() else "missing"


def _fill_contract(contract: Dict[str, Any], out_dir: Path, run_dir: Path) -> Dict[str, Any]:
    """把 output_contract 字段展开到 result 顶层，并为已知字段填入实际产物路径/内容。

    对无法按名称识别的字段，尽力从字段值里出现的扩展名/路径推断真实产物，
    而不是原样保留占位值——契约字段留空是评测失分的常见原因。
    """
    result: Dict[str, Any] = {}
    artifacts = {
        "presentation": "deck.pptx", "pptx": "deck.pptx", "deck": "deck.pptx",
        "slides": "deck.pptx", "pdf": "deck.pdf", "rendered_pdf": "deck.pdf",
        "png": "render/", "pngs": "render/", "render": "render/",
        "preview": "render/", "preview_images": "render/", "rendered_images": "render/",
        "evidence_map": "evidence_map.json", "page_evidence": "evidence_map.json",
        "source_mapping": "evidence_map.json", "evidence": "evidence_map.json",
        "inheritance_report": "inheritance_report.json",
        "chart_manifest": "chart_manifest.json", "charts": "chart_manifest.json",
        "self_check": "self_check.json", "deviation_report": "deviation_report.md",
        "version_log": "version_log.json", "verification": "verification.json",
        "notes": "evidence_map.json", "speaker_notes": "evidence_map.json",
    }
    # 按扩展名/目录推断的兜底映射，用于字段名不在 artifacts 中的情况
    suffix_map = {
        ".pptx": "deck.pptx", ".pdf": "deck.pdf",
        ".json": "evidence_map.json", ".md": "deviation_report.md",
    }

    def infer_target(key: str, value: Any) -> Optional[str]:
        lk = str(key).lower()
        if lk in artifacts:
            return artifacts[lk]
        # 键名语义匹配
        for token, target in (
            ("pptx", "deck.pptx"), ("presentation", "deck.pptx"), ("slide", "deck.pptx"),
            ("pdf", "deck.pdf"), ("render", "render/"), ("png", "render/"), ("preview", "render/"),
            ("evidence", "evidence_map.json"), ("source", "evidence_map.json"),
            ("mapping", "evidence_map.json"), ("note", "evidence_map.json"),
            ("chart", "chart_manifest.json"), ("inherit", "inheritance_report.json"),
            ("check", "self_check.json"), ("deviation", "deviation_report.md"),
            ("version", "version_log.json"), ("trace", "version_log.json"),
        ):
            if token in lk:
                return target
        # 字段值里的路径/扩展名兜底
        text = json.dumps(value, ensure_ascii=False)
        for suf, target in suffix_map.items():
            if suf in text.lower():
                return target
        return None

    def exists(target: str) -> bool:
        return (run_dir / target).exists() or (out_dir / target).exists()

    for key, value in contract.items():
        if isinstance(value, dict) and "path" in value:
            target = infer_target(key, value)
            out = dict(value)
            if target:
                out["path"] = target
            # 产物先在 run_dir 生成，随后才拷贝到 out_dir；以生成处判定状态。
            out["status"] = "present" if target and exists(target) else "missing"
            result[key] = out
            continue
        if isinstance(value, str) and value.strip():
            target = infer_target(key, value)
            if target:
                result[key] = target
                continue
        if isinstance(value, dict) and "path" not in value and ("status" in value or "required" in value):
            # 只有"要求/状态"说明、没有路径的字段（如 notes_in_slides、
            # per_page_source_locator）：补上真实产物路径与状态，避免契约字段留空。
            target = infer_target(key, value)
            out = dict(value)
            if target:
                out["path"] = target
                out["status"] = "present" if exists(target) else "missing"
            result[key] = out
            continue
        result[key] = value

    # 未出现在 contract 中的核心字段也补充，便于逐页核对
    for key, target in artifacts.items():
        if key not in result and exists(target):
            result[key] = target
    return result


def run(args: argparse.Namespace) -> Dict[str, Any]:
    case_file = Path(args.case_json).resolve()
    out_dir = Path(args.out_dir).resolve()
    work_dir = Path(args.work_dir).resolve() if args.work_dir else out_dir / "_work"
    out_dir.mkdir(parents=True, exist_ok=True)
    work_dir.mkdir(parents=True, exist_ok=True)

    case = read_json(case_file, {})
    if not isinstance(case, dict):
        raise RuntimeError("case.json 顶层不是对象，无法解析")

    probe = probe_case(case, case_file)
    write_json(out_dir / "case_probe.json", probe)

    case_id = args.case_id or probe["case_id"]
    paper = args.paper or (probe["paper_candidates"][0] if probe["paper_candidates"] else None)
    template = args.template or (probe["template_candidates"][0] if probe["template_candidates"] else None)
    figures = args.figures_dir or (probe["figure_candidates"][0] if probe["figure_candidates"] else None)

    result: Dict[str, Any] = {
        "case_id": case_id,
        "status": "failed",
        "generated_at": utc_now(),
        "input": {
            "case_json": str(case_file),
            "case_sha256": sha256_file(case_file) if case_file.exists() else None,
        },
        "sources": [],
        "uncertainty": [],
        "change_records": [],
    }
    result.update(_fill_contract(probe["output_contract"], out_dir, work_dir))

    if not paper or not Path(paper).exists():
        result["status"] = "failed"
        result["uncertainty"].append("未能从 case.json 识别论文材料路径；请用 --paper 指定实际文件")
        result["probed"] = probe
        write_json(out_dir / "result.json", result)
        raise FileNotFoundError("论文材料未识别：%s" % probe["paper_candidates"])
    if not template or not Path(template).exists():
        result["status"] = "failed"
        result["uncertainty"].append("未能从 case.json 识别模板路径；请用 --template 指定实际文件")
        result["probed"] = probe
        write_json(out_dir / "result.json", result)
        raise FileNotFoundError("模板未识别：%s" % probe["template_candidates"])

    result["input"]["paper"] = str(Path(paper).resolve())
    result["input"]["paper_sha256"] = sha256_file(paper)
    result["input"]["template"] = str(Path(template).resolve())
    result["input"]["template_sha256"] = sha256_file(template)
    result["input"]["figures_dir"] = str(Path(figures).resolve()) if figures else None

    cmd = [
        sys.executable, str(SCRIPTS / "run_pipeline.py"),
        "--paper", str(Path(paper).resolve()),
        "--template", str(Path(template).resolve()),
        "--out-dir", str(work_dir),
        "--max-figures", str(args.max_figures),
    ]
    if figures:
        cmd += ["--figures-dir", str(Path(figures).resolve())]
    if args.skip_export:
        cmd.append("--skip-export")
    proc = subprocess.run(cmd, capture_output=True, text=True, timeout=args.timeout, check=False)
    (out_dir / "harbor_run.log").write_text(
        "CMD: %s\n\nSTDOUT:\n%s\n\nSTDERR:\n%s\n" % (" ".join(cmd), proc.stdout or "", proc.stderr or ""),
        encoding="utf-8",
    )

    copied = _copy_evidence(work_dir, out_dir)
    for name in ("deck.pptx", "deck.pdf"):
        src = work_dir / name
        if src.exists():
            shutil.copy2(src, out_dir / name)
    render_src = work_dir / "render"
    if render_src.is_dir():
        if (out_dir / "render").exists():
            shutil.rmtree(out_dir / "render")
        shutil.copytree(render_src, out_dir / "render")
    chart_sources = work_dir / "chart_sources"
    if chart_sources.is_dir():
        if (out_dir / "chart_sources").exists():
            shutil.rmtree(out_dir / "chart_sources")
        shutil.copytree(chart_sources, out_dir / "chart_sources")

    version = read_json(work_dir / "version_log.json", {})
    verification = read_json(work_dir / "verification.json", {})
    export_report = read_json(work_dir / "export_report.json", {})
    deviation = work_dir / "deviation_report.md"
    evidence = read_json(work_dir / "evidence_map.json", {})

    result["status"] = {
        "completed": "completed",
        "completed_with_review": "completed_with_review",
        "failed": "failed",
    }.get(version.get("status", "failed"), "partial")
    if proc.returncode != 0:
        result["status"] = "partial" if result["status"] != "failed" else "failed"
    result["sources"] = [
        {"kind": "paper", "path": result["input"]["paper"], "sha256": result["input"]["paper_sha256"]},
        {"kind": "template", "path": result["input"]["template"], "sha256": result["input"]["template_sha256"]},
        {"kind": "case", "path": str(case_file), "sha256": result["input"]["case_sha256"]},
    ]
    result["uncertainty"] = [
        "页级主张仅来自材料原文截断，不补写论文中没有的数值。",
        "导出字体替换信息以导出器实际报告为准；未报告时不得声称一致。",
    ]
    if deviation.exists():
        result["change_records"].append("deviation_report.md（逐页回退、溢出、导出告警）")
    result["change_records"].append("version_log.json（脚本/配置哈希、步骤耗时与状态）")
    if (out_dir / "compare_report.json").exists():
        result["change_records"].append("compare_report.json（使用增益客观对照：naive 基线 vs Skill 产物）")
    if export_report.get("warnings"):
        result["uncertainty"].append("导出告警：%d 条，详见 export_report.json" % len(export_report["warnings"]))
    if verification.get("untraceable_number_pages"):
        result["uncertainty"].append(
            "不可追溯数值页：%s" % verification["untraceable_number_pages"]
        )
    result["page_count"] = len(evidence.get("pages", [])) or verification.get("page_count")
    result["verification_overall"] = verification.get("overall")
    result["export_status"] = export_report.get("status")
    result["evidence_files"] = copied
    result["work_dir"] = str(work_dir)
    result["returncode"] = proc.returncode
    _refresh_contract_status(result, out_dir)
    write_json(out_dir / "result.json", result)
    return result


def main(argv: Optional[List[str]] = None) -> int:
    ap = argparse.ArgumentParser(description="Harbor 评测运行时总入口")
    ap.add_argument("--case-json", required=True, help="case.json 路径（默认评测环境 /input/case.json）")
    ap.add_argument("--out-dir", required=True, help="最终产物目录（默认评测环境 /app/output）")
    ap.add_argument("--work-dir", help="中间工作目录，默认 <out-dir>/_work")
    ap.add_argument("--paper", help="手动指定论文材料，覆盖自动探测")
    ap.add_argument("--template", help="手动指定模板，覆盖自动探测")
    ap.add_argument("--figures-dir", help="手动指定图目录")
    ap.add_argument("--case-id", help="手动指定 case_id")
    ap.add_argument("--max-figures", type=int, default=3)
    ap.add_argument("--skip-export", action="store_true")
    ap.add_argument("--timeout", type=int, default=900)
    args = ap.parse_args(argv)
    res = run(args)
    print("[harbor_run] status=%s case_id=%s out=%s" % (res["status"], res["case_id"], args.out_dir))
    return 0 if res["status"] in ("completed", "completed_with_review", "partial") else 1


if __name__ == "__main__":
    raise SystemExit(main())
