#!/usr/bin/env python3
# -*- coding: utf-8 -*-
""" check_env.py — 运行前依赖体检，输出机器可读的 JSON 报告。

用法：python scripts/check_env.py [--out <env_report.json>]
退出码：0 表示满足最小运行条件；1 表示缺少 python-pptx/Pillow。
"""

from __future__ import annotations

import argparse
import json
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import get_pymupdf, optional_import, utc_now, write_json  # noqa: E402


def probe(name: str, loader):
    try:
        module, error = loader()
        return {"name": name, "available": module is not None, "detail": error or "ok"}
    except Exception as exc:  # noqa: BLE001
        return {"name": name, "available": False, "detail": str(exc)}


def main() -> int:
    ap = argparse.ArgumentParser(description="检查运行依赖")
    ap.add_argument("--out")
    args = ap.parse_args()

    checks = [
        probe("python-pptx", lambda: optional_import("pptx")),
        probe("Pillow", lambda: optional_import("PIL")),
        probe("PyMuPDF", get_pymupdf),
        probe("pdfplumber", lambda: optional_import("pdfplumber")),
        probe("pypdf", lambda: optional_import("pypdf")),
        {"name": "pdftotext", "available": shutil.which("pdftotext") is not None, "detail": shutil.which("pdftotext") or "not in PATH"},
        {"name": "LibreOffice", "available": shutil.which("soffice") is not None, "detail": shutil.which("soffice") or "not in PATH"},
    ]
    if sys.platform == "win32":
        try:
            from export_render import _powerpoint_available

            com_ok = _powerpoint_available()
        except Exception as exc:  # noqa: BLE001
            com_ok = False
            exc_detail = str(exc)
        else:
            exc_detail = "ok" if com_ok else "COM 探测未通过"
        checks.append({"name": "PowerPoint COM", "available": com_ok, "detail": exc_detail})

    pdf_backend = any(c["available"] for c in checks if c["name"] in ("PyMuPDF", "pdfplumber", "pypdf", "pdftotext"))
    exporter = any(c["available"] for c in checks if c["name"] in ("LibreOffice", "PowerPoint COM"))
    report = {
        "checked_at": utc_now(),
        "python": sys.version.split()[0],
        "checks": checks,
        "minimum_ok": checks[0]["available"] and checks[1]["available"],
        "pdf_text_backend": pdf_backend,
        "exporter": exporter,
        "hint": (
            "安装：python -m pip install python-pptx Pillow；PDF 后端任选 pymupdf/pdfplumber/pdftotext；"
            "导出器任选 LibreOffice 或 Windows PowerPoint COM；均缺失时可显式 --skip-export。"
        ),
    }
    if args.out:
        write_json(args.out, report)
    print(json.dumps({k: report[k] for k in ("minimum_ok", "pdf_text_backend", "exporter")}, ensure_ascii=False))
    return 0 if report["minimum_ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
