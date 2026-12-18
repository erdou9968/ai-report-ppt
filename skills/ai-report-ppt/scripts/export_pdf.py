# -*- coding: utf-8 -*-
"""跨平台将 PPTX 导出为 PDF，替代旧版 topdf.ps1。

用法：
  python export_pdf.py 成品.pptx [输出.pdf] [--backend auto]

未提供输出路径时，默认在输入文件同目录生成同名 .pdf。
"""
from __future__ import annotations

import argparse
from pathlib import Path
import sys

from _converter import ConversionError, VALID_BACKENDS, configure_stdout, export_pdf


def main() -> int:
    configure_stdout()
    ap = argparse.ArgumentParser(
        description="跨平台将 PPTX 导出为 PDF（自动降级 PowerPoint / WPS / LibreOffice）。"
    )
    ap.add_argument("pptx_path", type=Path, help="输入 PPTX 文件路径")
    ap.add_argument(
        "pdf_path",
        nargs="?",
        default=None,
        type=Path,
        help="输出 PDF 路径（可选，默认同目录同名 .pdf）",
    )
    ap.add_argument(
        "--backend",
        choices=VALID_BACKENDS,
        default="auto",
        help="指定转换后端（默认 auto 自动降级）",
    )
    args = ap.parse_args()

    try:
        res = export_pdf(args.pptx_path, args.pdf_path, backend=args.backend)
    except (FileNotFoundError, ValueError, ConversionError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1

    pages_info = f", slides: {res['pages']}" if res.get("pages") is not None else ""
    print(f"exported PDF -> {res['pdf_path']} (backend: {res['backend']}{pages_info})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
