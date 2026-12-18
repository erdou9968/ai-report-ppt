# -*- coding: utf-8 -*-
"""把渲染图（文件夹里的 s01.png…）或一份 PDF 拼成总览图，方便一眼看全篇或发给用户。

用法：python make_sheet.py 渲染图文件夹或文件.pdf 输出.jpg [每行张数=4] [标题] [页码如 4,5,9]
提示：也可先用 render_slides.py 导出逐页 PNG，或用 export_pdf.py 导出 PDF 后传给本脚本。
"""
import argparse
import contextlib
import glob
import os
from pathlib import Path
import sys
import tempfile

from PIL import Image, ImageDraw, ImageFont


def _configure_stdout():
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8")
        except Exception:
            pass


def load_pages(src, stack):
    src_path = Path(src).resolve()
    if str(src_path).lower().endswith('.pdf'):
        import pymupdf
        tmp = stack.enter_context(tempfile.TemporaryDirectory(prefix="make_sheet_"))
        with pymupdf.open(str(src_path)) as doc:
            for i, p in enumerate(doc, 1):
                p.get_pixmap(dpi=60).save(os.path.join(tmp, 's%02d.png' % i))
        return sorted(glob.glob(os.path.join(tmp, '*.png')))
    return sorted(glob.glob(os.path.join(str(src_path), '*.png')))


def font(bold, size):
    for f in (['C:/Windows/Fonts/msyhbd.ttc'] if bold else []) + [
        'C:/Windows/Fonts/msyh.ttc',
        '/System/Library/Fonts/PingFang.ttc',
        '/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc',
    ]:
        if os.path.exists(f):
            return ImageFont.truetype(f, size)
    return ImageFont.load_default()


def main():
    _configure_stdout()
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("src", help="渲染图文件夹（含 *.png）或 PDF 文件路径")
    ap.add_argument("out", help="输出总览图路径（如 sheet.jpg）")
    ap.add_argument("cols", nargs="?", type=int, default=4, help="每行张数（默认 4）")
    ap.add_argument("title", nargs="?", default="", help="总览图顶部标题（可选）")
    ap.add_argument("pages", nargs="?", default="", help="指定页码，逗号分隔，如 4,5,9（可选，默认全部）")
    args = ap.parse_args()

    out_path = Path(args.out).resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    cols = args.cols
    title = args.title

    with contextlib.ExitStack() as stack:
        files = load_pages(args.src, stack)
        if not files:
            raise FileNotFoundError(f"未找到可用页面图片: {args.src}")
        nums = [int(x) for x in args.pages.split(',') if x.strip()] if args.pages else list(range(1, len(files) + 1))
        W = 640
        ims = []
        for k in nums:
            with Image.open(files[k - 1]) as raw:
                im = raw.convert('RGB')
                ims.append((k, im.resize((W, int(W * im.height / im.width)), Image.LANCZOS)))

    H = ims[0][1].height
    gap, top = 14, (60 if title else 14)
    rows = (len(ims) + cols - 1) // cols
    sheet = Image.new('RGB', (cols * W + (cols + 1) * gap, top + rows * (H + gap + 26)), 'white')
    d = ImageDraw.Draw(sheet)
    if title:
        d.text((gap, 12), title, fill='black', font=font(True, 30))
    for i, (k, im) in enumerate(ims):
        r, c = divmod(i, cols)
        x = gap + c * (W + gap)
        y = top + r * (H + gap + 26)
        sheet.paste(im, (x, y))
        d.rectangle([x - 1, y - 1, x + W, y + H], outline='#999999')
        d.text((x, y + H + 2), '第 %d 页' % k, fill='#444444', font=font(False, 18))
    sheet.save(str(out_path), quality=88)
    print(out_path, sheet.size)


if __name__ == '__main__':
    main()
