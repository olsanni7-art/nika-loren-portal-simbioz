#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Рендерит PPTX в PDF (резервная версия для просмотра и показа)."""

import io
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.enum.dml import MSO_FILL
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn

ROOT = Path(__file__).resolve().parent
PPTX = ROOT / "Ника Лорен — Портал и Симбиоз.pptx"
PDF = ROOT / "Ника Лорен — Портал и Симбиоз.pdf"
OUT_DIR = ROOT / "pdf_pages"

SCALE = 192          # px на дюйм при рендере
PDF_SCALE = 144      # px на дюйм в итоговом PDF
EMU = 914400

FONTS = {
    ("Arial", False, False): "/System/Library/Fonts/Supplemental/Arial.ttf",
    ("Arial", True, False): "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
    ("Arial", False, True): "/System/Library/Fonts/Supplemental/Arial Italic.ttf",
    ("Georgia", False, False): "/System/Library/Fonts/Supplemental/Georgia.ttf",
    ("Georgia", True, False): "/System/Library/Fonts/Supplemental/Georgia Bold.ttf",
    ("Georgia", False, True): "/System/Library/Fonts/Supplemental/Georgia Italic.ttf",
}


def px(emu):
    return emu / EMU * SCALE


def rgb(color, default=(255, 255, 255)):
    if color is None:
        return default
    return tuple(color)


def load_font(name, bold, italic, pt):
    path = FONTS[(name, bold, italic)]
    return ImageFont.truetype(path, max(6, round(pt * SCALE / 72)))


def wrap(text, font, width, tracking_px=0.0):
    lines, cur = [], ""
    for word in text.split():
        trial = (cur + " " + word).strip()
        w = font.getlength(trial) + tracking_px * max(0, len(trial) - 1)
        if not cur or w <= width:
            cur = trial
        else:
            lines.append(cur)
            cur = word
    if cur:
        lines.append(cur)
    return lines or [""]


def draw_tracked(draw, xy, text, font, fill, tracking):
    x, y = xy
    for ch in text:
        draw.text((x, y), ch, font=font, fill=fill)
        x += font.getlength(ch) + tracking


def line_width(text, font, tracking, nchars=None):
    return font.getlength(text) + tracking * max(0, len(text) - 1)


def render_text(canvas, shape):
    draw = ImageDraw.Draw(canvas)
    tf = shape.text_frame
    x, y = px(shape.left), px(shape.top)
    w, h = px(shape.width), px(shape.height)
    lines = []  # (text, font, color, tracking, line_h, space_before, align)
    total_h = 0.0
    for par in tf.paragraphs:
        run = par.runs[0] if par.runs else None
        if run is None:
            continue
        f = run.font
        size = f.size.pt if f.size else 14
        font = load_font(f.name or "Arial", bool(f.bold), bool(f.italic), size)
        color = rgb(f.color.rgb if f.color and f.color.type is not None else None)
        spc = f._rPr.get("spc") if f._rPr is not None else None
        tracking = (int(spc) / 100 if spc else 0) * SCALE / 72
        ls = par.line_spacing if par.line_spacing else 1.0
        line_h = size * 1.2 * ls * SCALE / 72
        sb = (par.space_before.pt if par.space_before else 0) * SCALE / 72
        sa = (par.space_after.pt if par.space_after else 0) * SCALE / 72
        align = par.alignment or PP_ALIGN.LEFT
        total_h += sb
        for ln in wrap(run.text, font, w, tracking):
            lines.append((ln, font, color, tracking, line_h, sb, align))
            total_h += line_h
            sb = 0
        total_h += sa
    anchor = tf.vertical_anchor
    cy = y + (h - total_h) / 2 if anchor == MSO_ANCHOR.MIDDLE else y
    for text, font, color, tracking, line_h, sb, align in lines:
        cy += sb
        lw = line_width(text, font, tracking)
        if align == PP_ALIGN.RIGHT:
            cx = x + w - lw
        elif align == PP_ALIGN.CENTER:
            cx = x + (w - lw) / 2
        else:
            cx = x
        draw_tracked(draw, (cx, cy), text, font, color, tracking)
        cy += line_h


def render_slide(slide):
    W = round(px(prs.slide_width))
    H = round(px(prs.slide_height))
    canvas = Image.new("RGB", (W, H), (0, 0, 0))
    draw = ImageDraw.Draw(canvas)
    for shape in slide.shapes:
        st = shape.shape_type
        if st == MSO_SHAPE_TYPE.PICTURE:
            img = Image.open(io.BytesIO(shape.image.blob)).convert("RGB")
            x, y = round(px(shape.left)), round(px(shape.top))
            w, h = round(px(shape.width)), round(px(shape.height))
            img = img.resize((max(1, w), max(1, h)), Image.LANCZOS)
            prst = shape._element.spPr.find(qn("a:prstGeom"))
            if prst is not None and prst.get("prst") == "ellipse":
                mask = Image.new("L", img.size, 0)
                ImageDraw.Draw(mask).ellipse([0, 0, img.size[0] - 1, img.size[1] - 1], fill=255)
                canvas.paste(img, (x, y), mask)
            else:
                canvas.paste(img, (x, y))
        elif st == MSO_SHAPE_TYPE.AUTO_SHAPE:
            x, y = px(shape.left), px(shape.top)
            w, h = px(shape.width), px(shape.height)
            box = [x, y, x + w, y + h]
            oval = shape.auto_shape_type == MSO_SHAPE.OVAL
            if shape.fill.type == MSO_FILL.SOLID:
                color = rgb(shape.fill.fore_color.rgb)
                if oval:
                    draw.ellipse(box, fill=color)
                else:
                    draw.rectangle(box, fill=color)
            elif shape.line.color.type is not None:
                color = rgb(shape.line.color.rgb)
                lw = max(1, round((shape.line.width.pt if shape.line.width else 0.75) * SCALE / 72))
                if oval:
                    draw.ellipse(box, outline=color, width=lw)
                else:
                    draw.rectangle(box, outline=color, width=lw)
        elif shape.has_text_frame:
            render_text(canvas, shape)
    return canvas


prs = Presentation(str(PPTX))
OUT_DIR.mkdir(exist_ok=True)
pages = []
W = round(px(prs.slide_width) * PDF_SCALE / SCALE)
H = round(px(prs.slide_height) * PDF_SCALE / SCALE)
for i, slide in enumerate(prs.slides, 1):
    img = render_slide(slide)
    img.save(OUT_DIR / f"slide_{i:02d}.png")
    pages.append(img.resize((W, H), Image.LANCZOS))

pages[0].save(PDF, save_all=True, append_images=pages[1:], resolution=PDF_SCALE)
print(f"PDF: {PDF} ({len(pages)} страниц)")
