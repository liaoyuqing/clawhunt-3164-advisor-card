#!/usr/bin/env python3
"""把 PPTX 源文件导出为打印用 PDF（LibreOffice headless）。

用法::

    python src/export_pdf.py
    python src/export_pdf.py --pptx dist/x.pptx --out dist/x.pdf

LibreOffice 查找顺序：环境变量 SOFFICE_BIN → PATH 上的 soffice → 各平台常见安装目录。
找不到时脚本以退出码 3 结束，并打印需要的安装信息。
"""
from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT_PPTX = os.path.join(ROOT, "dist", "招商顾问速查卡-A4双面.pptx")
DEFAULT_PDF = os.path.join(ROOT, "dist", "招商顾问速查卡-A4双面.pdf")

CANDIDATES = [
    "/usr/bin/soffice",
    "/usr/lib/libreoffice/program/soffice",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
]


def find_soffice() -> str | None:
    env = os.environ.get("SOFFICE_BIN")
    if env and os.path.exists(env):
        return env
    for name in ("soffice", "soffice.exe", "libreoffice"):
        hit = shutil.which(name)
        if hit:
            return hit
    for path in CANDIDATES:
        if os.path.exists(path):
            return path
    return None


def convert(pptx: str, pdf: str) -> int:
    soffice = find_soffice()
    if not soffice:
        print("ERROR: 未找到 LibreOffice（soffice）。请安装 LibreOffice 24.x 并设置 SOFFICE_BIN 环境变量。",
              file=sys.stderr)
        return 3
    outdir = os.path.dirname(os.path.abspath(pdf))
    os.makedirs(outdir, exist_ok=True)
    with tempfile.TemporaryDirectory() as profile:
        profile_uri = "file:///" + profile.replace(os.sep, "/")
        cmd = [soffice,
               "-env:UserInstallation=" + profile_uri,
               "--headless", "--norestore", "--invisible",
               "--convert-to", "pdf:impress_pdf_Export",
               "--outdir", outdir, pptx]
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=300,
                             encoding="utf-8", errors="replace")
    if proc.returncode != 0:
        print(proc.stdout, proc.stderr, file=sys.stderr)
        return proc.returncode
    produced = os.path.join(outdir, os.path.splitext(os.path.basename(pptx))[0] + ".pdf")
    if os.path.abspath(produced) != os.path.abspath(pdf):
        shutil.move(produced, pdf)
    print(f"soffice = {soffice}")
    print(f"pdf     = {pdf}")
    print(f"bytes   = {os.path.getsize(pdf)}")
    return 0


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--pptx", default=DEFAULT_PPTX)
    ap.add_argument("--out", default=DEFAULT_PDF)
    args = ap.parse_args()
    if not os.path.exists(args.pptx):
        print(f"ERROR: 源文件不存在：{args.pptx}（先运行 python src/build_card.py）", file=sys.stderr)
        return 2
    return convert(args.pptx, args.out)


if __name__ == "__main__":
    raise SystemExit(main())
