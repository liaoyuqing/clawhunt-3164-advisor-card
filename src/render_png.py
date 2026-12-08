#!/usr/bin/env python3
"""把 PDF 打印稿渲染为 PNG 预览（评审看效果用，非交付必需）。

依赖 PyMuPDF（pip install pymupdf）。用法::

    python src/render_png.py --dpi 150
"""
from __future__ import annotations

import argparse
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT_PDF = os.path.join(ROOT, "dist", "招商顾问速查卡-A4双面.pdf")
DEFAULT_OUT = os.path.join(ROOT, "docs", "evidence")


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", default=DEFAULT_PDF)
    ap.add_argument("--out", default=DEFAULT_OUT)
    ap.add_argument("--dpi", type=int, default=150)
    args = ap.parse_args()
    try:
        import fitz
    except ImportError:
        print("ERROR: 需要 PyMuPDF（pip install pymupdf）", file=sys.stderr)
        return 3
    os.makedirs(args.out, exist_ok=True)
    doc = fitz.open(args.pdf)
    names = ["front.png", "back.png"]
    for i, page in enumerate(doc):
        name = names[i] if i < len(names) else "page-" + str(i + 1) + ".png"
        path = os.path.join(args.out, name)
        page.get_pixmap(dpi=args.dpi).save(path)
        print("rendered", name, str(os.path.getsize(path)) + " bytes")
    print("pages =", doc.page_count)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
