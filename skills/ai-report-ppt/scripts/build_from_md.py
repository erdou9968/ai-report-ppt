# -*- coding: utf-8 -*-
"""Build editable slides from one explicit ppt-layout YAML block in Markdown.

Extracted from the Team4 builder: template shell, rich text, and photo crop.
This is a structured layout reader, not a natural-language layout engine.
"""
from __future__ import annotations

import argparse
import copy
from pathlib import Path
import re
import sys

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt
import yaml

REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _configure_stdout() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8")
        except Exception:
            pass


def read_layout(path):
    blocks = re.findall(r"^```ppt-layout\s*\n(.*?)^```\s*$",
                        path.read_text(encoding="utf-8"), re.M | re.S)
    if len(blocks) != 1:
        raise ValueError("Markdown must contain exactly one fenced ppt-layout block")
    spec = yaml.safe_load(blocks[0])
    if not isinstance(spec, dict) or not isinstance(spec.get("slides"), list) or not spec["slides"]:
        raise ValueError("ppt-layout must contain a nonempty slides list")
    return spec


def walk_shapes(shapes):
    for shape in shapes:
        yield shape
        if hasattr(shape, "shapes"):
            yield from walk_shapes(shape.shapes)


def clone_shell_shape(source, target, shape):
    """Copy a selected shell object, remapping image and hyperlink relations."""
    element = copy.deepcopy(shape._element)
    for node in element.iter():
        for attr, old_id in list(node.attrib.items()):
            if attr.startswith("{" + REL_NS + "}"):
                rel = source.part.rels[old_id]
                kind = rel.reltype.rsplit("/", 1)[-1]
                if kind not in ("image", "hyperlink"):
                    raise ValueError(f"Unsupported relation in shell {shape.name}: {kind}")
                ref = rel.target_ref if rel.is_external else rel.target_part
                node.set(attr, target.part.relate_to(ref, rel.reltype, rel.is_external))
    target.shapes._spTree.insert_element_before(element, "p:extLst")
    # Group children also have object IDs. Reassign all copied IDs uniquely.
    ids = [int(n.get("id")) for n in target._element.iter()
           if n.tag.endswith("}cNvPr") and not any(n is x for x in element.iter())]
    next_id = max(ids, default=0) + 1
    for node in element.iter():
        if node.tag.endswith("}cNvPr"):
            node.set("id", str(next_id))
            next_id += 1


def set_font(run, size, font, color, bold=False):
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor.from_string(color.lstrip("#"))
    props = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:latin"):
        child = props.find("{http://schemas.openxmlformats.org/drawingml/2006/main}" + tag[2:])
        if child is None:
            child = OxmlElement(tag)
            props.append(child)
        child.set("typeface", font)


def box(item, prs):
    vals = [float(item[k]) for k in ("x", "y", "w", "h")]
    x, y, w, h = vals
    if x < 0 or y < 0 or w <= 0 or h <= 0:
        raise ValueError(f"Invalid box: {vals}")
    if Inches(x + w) > prs.slide_width + 2 or Inches(y + h) > prs.slide_height + 2:
        raise ValueError(f"Box outside slide: {vals}")
    return [Inches(v) for v in vals]


def add_text(slide, item, prs, defaults):
    shape = slide.shapes.add_textbox(*box(item, prs))
    shape.name = item.get("name", "Text")
    tf = shape.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0.03)
    paragraphs = item.get("paragraphs")
    if paragraphs is None:
        paragraphs = str(item["text"]).split("\n")
    for index, value in enumerate(paragraphs):
        p = tf.paragraphs[0] if index == 0 else tf.add_paragraph()
        p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER,
                       "right": PP_ALIGN.RIGHT}[item.get("align", "left")]
        runs = [{"text": value}] if isinstance(value, str) else value
        for data in runs:
            settings = {**defaults, **item, **data}
            run = p.add_run()
            run.text = str(data["text"])
            set_font(run, settings.get("size", 18), settings.get("font", "微软雅黑"),
                     settings.get("color", "222222"), settings.get("bold", False))
    return shape


def add_photo(slide, item, prs, md_parent):
    path = (md_parent / item["path"]).resolve()
    if not path.is_file():
        raise FileNotFoundError(f"Missing image: {path}")
    with Image.open(path) as im:
        iw, ih = im.size
    pic = slide.shapes.add_picture(str(path), *box(item, prs))
    pic.name = item.get("name", path.stem)
    target_ratio, image_ratio = float(item["w"]) / float(item["h"]), iw / ih
    bias = float(item.get("vertical_bias", 0.15))
    if not 0 <= bias <= 1:
        raise ValueError("vertical_bias must be between 0 and 1")
    if image_ratio > target_ratio:
        pic.crop_left = pic.crop_right = (1 - target_ratio / image_ratio) / 2
    else:
        excess = 1 - image_ratio / target_ratio
        pic.crop_top, pic.crop_bottom = excess * bias, excess * (1 - bias)
    return pic


def build(template, markdown, output, template_slide=1, keep=(), title_shape=None):
    if output.resolve() in (template.resolve(), markdown.resolve()):
        raise ValueError("Output must differ from template and Markdown")
    if output.exists():
        raise FileExistsError(f"Output already exists; choose a new version: {output}")
    spec = read_layout(markdown)
    prs = Presentation(str(template))
    original = list(prs.slides)
    if not 1 <= template_slide <= len(original):
        raise ValueError("template-slide is a 1-based page number")
    base = original[template_slide - 1]
    available = {s.name: s for s in base.shapes}
    if len(available) != len(base.shapes):
        raise ValueError("Template top-level shape names must be unique")
    for name in keep:
        if name not in available:
            raise ValueError(f"Unknown shell shape {name}; use --list-shapes")
    for page in spec["slides"]:
        slide = prs.slides.add_slide(base.slide_layout)
        for shape in list(slide.shapes):
            shape._element.getparent().remove(shape._element)
        bg = base._element.cSld.find("{http://schemas.openxmlformats.org/presentationml/2006/main}bg")
        if bg is not None:
            # Background images need separate relationship handling; use master backgrounds.
            if any(attr.startswith("{" + REL_NS + "}") for n in bg.iter() for attr in n.attrib):
                raise ValueError("Move the image background to the template master")
            slide._element.cSld.insert(0, copy.deepcopy(bg))
        for name in keep:
            clone_shell_shape(base, slide, available[name])
        if title_shape:
            titles = [s for s in walk_shapes(slide.shapes) if s.name == title_shape]
            if len(titles) != 1 or not titles[0].has_text_frame:
                raise ValueError("title-shape must identify exactly one retained text shape")
            tf = titles[0].text_frame
            p = tf.paragraphs[0]
            run = p.runs[0] if p.runs else p.add_run()
            run.text = page["title"]
            for extra in list(p.runs)[1:]:
                extra._r.getparent().remove(extra._r)
            for extra in list(tf.paragraphs)[1:]:
                extra._p.getparent().remove(extra._p)
        for item in page.get("elements", []):
            if item["type"] == "text":
                add_text(slide, item, prs, spec.get("defaults", {}))
            elif item["type"] == "image":
                add_photo(slide, item, prs, markdown.parent)
            else:
                raise ValueError(f"Unknown element type: {item['type']}")
    for sid in list(prs.slides._sldIdLst)[:len(original)]:
        prs.part.drop_rel(sid.rId)
        prs.slides._sldIdLst.remove(sid)
    output.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output))
    print(f"Saved {len(prs.slides)} editable slides: {output}")


def main():
    _configure_stdout()
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--template", type=Path, required=True)
    ap.add_argument("--md", type=Path)
    ap.add_argument("--out", type=Path)
    ap.add_argument("--template-slide", type=int, default=1)
    ap.add_argument("--keep-shape", action="append", default=[])
    ap.add_argument("--title-shape")
    ap.add_argument("--list-shapes", action="store_true")
    args = ap.parse_args()
    if args.list_shapes:
        prs = Presentation(str(args.template))
        if not 1 <= args.template_slide <= len(prs.slides):
            ap.error("template-slide is out of range")
        for shape in walk_shapes(prs.slides[args.template_slide - 1].shapes):
            print(shape.shape_id, shape.name, "text" if shape.has_text_frame else "")
        return
    if args.md is None or args.out is None:
        ap.error("--md and --out are required for building")
    build(args.template, args.md, args.out, args.template_slide, args.keep_shape, args.title_shape)


if __name__ == "__main__":
    main()
