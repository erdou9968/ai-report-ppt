# -*- coding: utf-8 -*-
"""Downsample large images inside a pptx (keeps format and file names)."""
import argparse
import io
import os
from pathlib import Path
import sys
import tempfile
import zipfile

from PIL import Image


def _configure_stdout():
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8")
        except Exception:
            pass


def compress_pptx(src: Path, dst: Path, max_side: int = 1800) -> tuple[int, int]:
    src = src.resolve()
    dst = dst.resolve()
    if not src.is_file():
        raise FileNotFoundError(f"找不到输入文件: {src}")
    if src == dst:
        raise ValueError(f"输出路径不能与输入文件相同（防止覆盖原文件）: {src}")

    dst.parent.mkdir(parents=True, exist_ok=True)
    saved = 0
    fd, tmp_name = tempfile.mkstemp(prefix=".compress_", suffix=".pptx", dir=str(dst.parent))
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        with zipfile.ZipFile(src, 'r') as zin, zipfile.ZipFile(tmp_path, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                low = item.filename.lower()
                if low.startswith('ppt/media/') and low.endswith(('.jpg', '.jpeg', '.png')) and len(data) > 300_000:
                    try:
                        with Image.open(io.BytesIO(data)) as im:
                            fmt = 'PNG' if low.endswith('.png') else 'JPEG'
                            if max(im.size) > max_side:
                                im.thumbnail((max_side, max_side), Image.LANCZOS)
                            buf = io.BytesIO()
                            if fmt == 'JPEG':
                                im.convert('RGB').save(buf, 'JPEG', quality=85, optimize=True)
                            else:
                                im.save(buf, 'PNG', optimize=True)
                        if buf.tell() < len(data):
                            saved += len(data) - buf.tell()
                            data = buf.getvalue()
                    except Exception as e:
                        print('skip', item.filename, e)
                zout.writestr(item, data)
        os.replace(str(tmp_path), str(dst))
    except Exception:
        if tmp_path.exists():
            tmp_path.unlink()
        raise
    return saved, os.path.getsize(dst)


def main():
    _configure_stdout()
    ap = argparse.ArgumentParser(description="压缩 PPTX 内超过 300 KB 的大图（保留原格式与文件名，禁止原地覆盖）。")
    ap.add_argument("src", type=Path, help="输入 PPTX 文件路径")
    ap.add_argument("dst", type=Path, help="输出 PPTX 文件路径（必须与输入路径不同）")
    ap.add_argument("--max-side", type=int, default=1800, help="长边最大像素（默认 1800）")
    args = ap.parse_args()

    saved, new_size = compress_pptx(args.src, args.dst, max_side=args.max_side)
    print('saved MB', round(saved / 1e6, 1), 'new size MB', round(new_size / 1e6, 1))


if __name__ == '__main__':
    main()
