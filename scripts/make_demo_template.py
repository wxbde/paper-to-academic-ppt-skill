#!/usr/bin/env python3
# -*- coding: utf-8 -*-
""" make_demo_template.py — 生成一个最小演示模板，仅供最小示例复跑使用。

该脚本是文本源码；运行时才产出 .pptx。示例模板使用 python-pptx 内置
演示文稿的版式集合（Title Slide / Title and Content / Picture with Caption 等），
不含任何正式案例材料。

用法：python make_demo_template.py --out demo_template.pptx
"""

from __future__ import annotations

import argparse
from pathlib import Path

from pptx import Presentation


def main() -> int:
    ap = argparse.ArgumentParser(description="生成最小示例模板（非正式案例）")
    ap.add_argument("--out", required=True)
    args = ap.parse_args()

    prs = Presentation()
    # 使用内置版式：0 Title Slide, 1 Title and Content, 8 Picture with Caption, 6 Blank
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    print("[make_demo_template] layouts=%d out=%s" % (len(prs.slide_layouts), out))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
