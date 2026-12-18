# -*- coding: utf-8 -*-
"""跨平台将 PPTX 逐页渲染为 PNG（s01.png、s02.png…），替代旧版 render.ps1。

用法：
  python render_slides.py 成品.pptx 输出文件夹 [--width 1600] [--backend auto]

后端降级顺序（--backend auto）：
  Windows: PowerPoint COM -> WPS COM（必要时 PDF+PyMuPDF 兜底）-> LibreOffice + PyMuPDF
  macOS / Linux: LibreOffice + PyMuPDF
"""
from __future__ import annotations

import argparse
from pathlib import Path
import sys

from _converter import ConversionError, VALID_BACKENDS, configure_stdout, render_slides


def main() -> int:
    configure_stdout()
    ap = argparse.ArgumentParser(
        description="跨平台将 PPTX 逐页渲染为 s01.png、s02.png…（自动降级 PowerPoint / WPS / LibreOffice）。"
    )
    ap.add_argument("pptx_path", type=Path, help="输入 PPTX 文件路径")
    ap.add_argument("out_dir", type=Path, help="输出 PNG 文件夹（会清理目录内旧 .png 文件）")
    ap.add_argument("--width", type=int, default=1600, help="输出图片像素宽度（默认 1600）")
    ap.add_argument(
        "--backend",
        choices=VALID_BACKENDS,
        default="auto",
        help="指定转换后端（默认 auto 自动降级）",
    )
    args = ap.parse_args()

    try:
        res = render_slides(args.pptx_path, args.out_dir, width=args.width, backend=args.backend)
    except (FileNotFoundError, ValueError, ConversionError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1

    print(f"exported {res['count']} slides -> {res['out_dir']} (backend: {res['backend']})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
