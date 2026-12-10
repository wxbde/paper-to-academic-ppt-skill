#!/usr/bin/env python3
# -*- coding: utf-8 -*-
""" export_render.py — PPTX 导出 PDF/PNG 并记录渲染一致性证据。

导出器探测顺序：
1. LibreOffice（soffice --headless，跨平台首选）
2. PowerPoint COM（Windows，若无 LibreOffice）
3. 均不可用 → 记录 skipped 与原因，不伪造导出件

渲染一致性记录：
- PDF 页数 vs PPTX 页数
- PNG 页数
- 使用的导出器与命令
- 字体替换/图片丢失等可见告警（能取到时记录，取不到时明确标注"导出器未报告"）
- 导出件哈希

用法：
  python export_render.py --pptx <deck.pptx> --out-dir <run_dir> [--skip-export]
"""

from __future__ import annotations

import argparse
import hashlib
import re
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import ensure_dir, get_pymupdf, optional_import, read_json, require_pptx, sha256_file, utc_now, write_json  # noqa: E402

pptx = require_pptx()
from pptx import Presentation  # noqa: E402


def _find_libreoffice() -> Optional[str]:
    # 覆盖常见命令名与容器化 renderer 别名；平台资源清单里的 office-renderer
    # 可能以 soffice 兼容命令暴露，也可能有独立 CLI，这里都尝试探测。
    for name in (
        "soffice", "libreoffice", "soffice.bin",
        "office-renderer", "office_renderer", "unoconv",
    ):
        found = shutil.which(name)
        if found:
            return found
    for candidate in (
        "C:/Program Files/LibreOffice/program/soffice.exe",
        "C:/Program Files (x86)/LibreOffice/program/soffice.exe",
        "/usr/bin/soffice",
        "/usr/lib/libreoffice/program/soffice",
        "/opt/libreoffice/program/soffice",
    ):
        if Path(candidate).exists():
            return candidate
    return None


def _powerpoint_available() -> bool:
    if sys.platform != "win32":
        return False
    cmd = (
        "powershell.exe -NoProfile -NonInteractive -Command "
        "\"try { $a = New-Object -ComObject PowerPoint.Application; $a.Quit(); 'OK' } catch { 'NO' }\""
    )
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=30, check=False)
        return "OK" in (proc.stdout or "")
    except Exception:  # noqa: BLE001
        return False


def _pdf_page_count(pdf_path: Path) -> Tuple[int, str]:
    fitz, _ = get_pymupdf()
    if fitz is not None:
        try:
            doc = fitz.open(str(pdf_path))
            n = len(doc)
            doc.close()
            return n, "pymupdf"
        except Exception:  # noqa: BLE001
            pass
    pypdf, _ = optional_import("pypdf")
    if pypdf is not None:
        try:
            reader = pypdf.PdfReader(str(pdf_path))
            return len(reader.pages), "pypdf"
        except Exception:  # noqa: BLE001
            pass
    data = pdf_path.read_bytes()
    matches = re.findall(rb"/Type\s*/Page\b(?!s)", data)
    return len(matches), "regex"


def _export_with_libreoffice(soffice: str, pptx_path: Path, out_dir: Path) -> Tuple[Optional[Path], str, List[str]]:
    cmd = [soffice, "--headless", "--norestore", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx_path)]
    warnings: List[str] = []
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=300, check=False)
        if proc.returncode != 0:
            warnings.append("soffice exit=%d stderr=%s" % (proc.returncode, (proc.stderr or "")[-500:]))
            return None, " ".join(cmd), warnings
        pdf = out_dir / (pptx_path.stem + ".pdf")
        if not pdf.exists():
            warnings.append("soffice 未在期望路径生成 PDF：%s" % pdf)
            return None, " ".join(cmd), warnings
        return pdf, " ".join(cmd), warnings
    except Exception as exc:  # noqa: BLE001
        warnings.append("soffice failed: %s" % exc)
        return None, " ".join(cmd), warnings


def _export_with_powerpoint(pptx_path: Path, out_dir: Path) -> Tuple[Optional[Path], str, List[str], List[Path]]:
    warnings: List[str] = []
    pdf_path = out_dir / (pptx_path.stem + ".pdf")
    png_dir = ensure_dir(out_dir / "render")
    pptx_win = str(pptx_path.resolve()).replace("'", "''")
    pdf_win = str(pdf_path.resolve()).replace("'", "''")
    png_win = str(png_dir.resolve()).replace("'", "''")
    ps = """
$OutputEncoding = [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject PowerPoint.Application
$prs = $app.Presentations.Open('%s', $true, $false, $false)
$prs.SaveAs('%s', 32)
$n = $prs.Slides.Count
for ($i = 1; $i -le $n; $i++) {
  $name = ('slide-{0:D2}.png' -f $i)
  $prs.Slides.Item($i).Export((Join-Path '%s' $name), 'PNG', 1280, 720)
}
$prs.Close()
$app.Quit()
""" % (pptx_win, pdf_win, png_win)
    cmd = "powershell.exe -NoProfile -NonInteractive -Command \"%s\"" % ps.replace("\n", "; ").replace('"', '\\"')
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=420, check=False)
        if proc.returncode != 0:
            warnings.append("PowerPoint COM exit=%d stderr=%s" % (proc.returncode, (proc.stderr or "")[-600:]))
        if not pdf_path.exists():
            warnings.append("PowerPoint COM 未生成 PDF")
            return None, cmd, warnings, []
    except Exception as exc:  # noqa: BLE001
        warnings.append("PowerPoint COM failed: %s" % exc)
        return None, cmd, warnings, []
    pngs = sorted(png_dir.glob("slide-*.png"))
    return (pdf_path if pdf_path.exists() else None), cmd, warnings, pngs


def _pdf_to_png(pdf_path: Path, png_dir: Path) -> Tuple[List[Path], str, List[str]]:
    png_dir = ensure_dir(png_dir)
    fitz, _ = get_pymupdf()
    if fitz is not None:
        try:
            doc = fitz.open(str(pdf_path))
            out = []
            for i, page in enumerate(doc):
                pix = page.get_pixmap(matrix=fitz.Matrix(1.6, 1.6), alpha=False)
                target = png_dir / ("slide-%02d.png" % (i + 1))
                pix.save(str(target))
                out.append(target)
            doc.close()
            return out, "pymupdf", []
        except Exception as exc:  # noqa: BLE001
            warnings = ["pymupdf render failed: %s" % exc]
    else:
        warnings = ["pymupdf unavailable"]
    if shutil.which("pdftoppm"):
        try:
            prefix = png_dir / "slide"
            subprocess.run(
                ["pdftoppm", "-png", "-r", "120", str(pdf_path), str(prefix)],
                capture_output=True,
                timeout=300,
                check=False,
            )
            out = sorted(png_dir.glob("slide-*.png"))
            if out:
                return out, "pdftoppm", warnings
            warnings.append("pdftoppm 未生成 PNG")
        except Exception as exc:  # noqa: BLE001
            warnings.append("pdftoppm failed: %s" % exc)
    return [], "none", warnings


def export(pptx_path: Path, out_dir: Path, skip: bool = False) -> Dict[str, Any]:
    prs = Presentation(str(pptx_path))
    slide_count = len(prs.slides)
    report: Dict[str, Any] = {
        "pptx": str(pptx_path),
        "pptx_sha256": sha256_file(pptx_path),
        "slide_count": slide_count,
        "exported_at": utc_now(),
        "status": "skipped",
        "exporter": None,
        "command": None,
        "warnings": [],
        "pdf": None,
        "png_count": 0,
        "render_method": None,
    }

    if skip:
        report["warnings"].append("调用方指定 --skip-export，未执行渲染；一致性结论不完整")
        return report

    soffice = _find_libreoffice()
    pdf_path: Optional[Path] = None
    pngs: List[Path] = []
    if soffice:
        report["exporter"] = "libreoffice"
        pdf_path, cmd, warnings = _export_with_libreoffice(soffice, pptx_path, out_dir)
        report["command"] = cmd
        report["warnings"].extend(warnings)
        if pdf_path:
            pngs, method, png_warnings = _pdf_to_png(pdf_path, out_dir / "render")
            report["render_method"] = method
            report["warnings"].extend(png_warnings)
    elif _powerpoint_available():
        report["exporter"] = "powerpoint_com"
        pdf_path, cmd, warnings, pngs = _export_with_powerpoint(pptx_path, out_dir)
        report["command"] = cmd
        report["warnings"].extend(warnings)
        report["render_method"] = "powerpoint_com_slide_export" if pngs else "none"
    else:
        report["warnings"].append("未检测到 LibreOffice 或 PowerPoint COM；请安装后重跑，或显式 --skip-export")

    if pdf_path and pdf_path.exists():
        n, method = _pdf_page_count(pdf_path)
        report["pdf"] = {
            "path": str(pdf_path),
            "sha256": sha256_file(pdf_path),
            "size_bytes": pdf_path.stat().st_size,
            "page_count": n,
            "page_count_method": method,
        }
        report["status"] = "ok" if n == slide_count else "page_count_mismatch"
        if n != slide_count:
            report["warnings"].append("PDF 页数 %d 与 PPTX 页数 %d 不一致" % (n, slide_count))
    else:
        report["status"] = "failed"

    report["png_count"] = len(pngs)
    report["png_files"] = [str(p) for p in pngs[:3]] + (["..."] if len(pngs) > 3 else [])
    report["font_substitution_check"] = (
        "导出器未提供字体替换报告；需人工比对 render/*.png 与 pptx 渲染"
        if not any("font" in w.lower() for w in report["warnings"])
        else "导出器报告了字体相关问题，见 warnings"
    )
    return report


def main(argv: List[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="导出 PPTX 为 PDF/PNG 并记录渲染证据")
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--skip-export", action="store_true")
    args = ap.parse_args(argv)

    report = export(Path(args.pptx), Path(args.out_dir), args.skip_export)
    write_json(Path(args.out_dir) / "export_report.json", report)
    print("[export_render] status=%s exporter=%s pdf_pages=%s out=%s" % (
        report["status"],
        report["exporter"],
        (report.get("pdf") or {}).get("page_count"),
        args.out_dir,
    ))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
