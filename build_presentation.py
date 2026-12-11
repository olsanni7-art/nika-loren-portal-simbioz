#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Собирает презентацию работ художницы Ники Лорен из Telegram-экспорта."""

import html as html_mod
import math
import re
from pathlib import Path

from PIL import Image, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

SRC = Path("/Users/admin/Downloads/лорен канал/ChatExport_Художник Nika Loren")
PHOTOS = SRC / "photos"
ROOT = Path(__file__).resolve().parent
ASSETS = ROOT / "presentation_assets"
ASSETS.mkdir(exist_ok=True)
OUT = ROOT / "Ника Лорен — Портал и Симбиоз.pptx"

BG_RGB = (21, 18, 15)
PANEL = RGBColor(0x33, 0x2C, 0x22)
INK = RGBColor(0xF4, 0xEF, 0xE6)
MUTED = RGBColor(0xB6, 0xAC, 0x9D)
DIM = RGBColor(0x84, 0x7A, 0x6B)
HAIR = RGBColor(0x3B, 0x34, 0x2A)
PORTAL = RGBColor(0xE2, 0x8C, 0x4E)
SYMB = RGBColor(0x93, 0xC2, 0xA3)

FONT_FILES = {
    ("Arial", False): "/System/Library/Fonts/Supplemental/Arial.ttf",
    ("Arial", True): "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
    ("Georgia", False): "/System/Library/Fonts/Supplemental/Georgia.ttf",
    ("Georgia", True): "/System/Library/Fonts/Supplemental/Georgia Bold.ttf",
}

SLIDE_W, SLIDE_H = 13.333, 7.5


# ---------------------------------------------------------------- данные работ

PORTAL_WORKS = [
    dict(
        img="photo_8_0.jpg",
        title=["«Пробуждение»"],
        meta=["40 × 40 см", "Акрил, масло, коллаж, масляная пастель, малярный скотч"],
        desc="Сияющие врата эмоциональной метаморфозы: тёплые, переливающиеся оттенки "
             "манят, как пороги к освобождению. В работе отражаются корни художницы "
             "в психотерапии — там, где люди преодолевают кризисы на пути к возрождению.",
    ),
    dict(
        img="photo_9_0.jpg",
        title=["«Первый порог»", "«Треск привычного»"],
        meta=["40 × 40 см · картон", "Акрил, коллаж, масляная пастель, малярный скотч"],
        desc="Плотная сетка слоёв зелёных, чёрных и неоновых акцентов раскрывается "
             "в мерцающий внутренний проход, где тёплые оранжевые и фиолетовые мазки "
             "пульсируют, словно закодированные сигналы. Миг колебания на пороге, когда "
             "привычное начинает трескаться, открывая новое эмоциональное пространство.",
    ),
    dict(
        img="photo_12_0.jpg",
        title=["«Лабиринты памяти»"],
        meta=["Картон", "Акрил, коллаж, масляная пастель, малярный скотч"],
        desc="Плотно наслаивающиеся фрагменты домов, башен и полосатых плоскостей "
             "образуют город, превращённый в яркий лабиринт. Город как психическое "
             "пространство, где каждый поворот может стать входом в новую зону памяти "
             "и переживаний.",
    ),
    dict(
        img="photo_14_0.jpg",
        title=["«Напряжённый поиск»", "«Развязывание узла»"],
        meta=["48 × 32,5 см · холст", "Акрил и смешанная техника"],
        desc="Переплетающийся чёрный узел в центре полотна пульсирует напряжением, "
             "окружённый ритмичными линиями и коллажным фоном в синих и зелёных тонах "
             "со вспышками красного и оранжевого. Кульминация поиска: хаос мыслей "
             "начинает распускаться, открывая портал к эмоциональному свету.",
    ),
    dict(
        img="photo_16_0.jpg",
        title=["«Проход в иной мир»"],
        meta=["Смешанная техника"],
        desc="Раскалённый оранжевый вихрь с искрами разрывает грань между мирами. "
             "Из него выходит пара: мужчина в красном плаще и чёрной шляпе нежно "
             "обнимает спутницу в зелёном, в его левой руке — гитара, арфа новых "
             "пространств. Синие и бирюзовые арки руин, парящий красный фонарь "
             "и обрывки прежней реальности сплетены в необычный узор. "
             "Шагнёшь ли в портал с ними?",
    ),
]

SYMBIOSIS_WORKS = [
    dict(
        img="photo_17_0.jpg",
        title=["«Симбиоз»"],
        meta=["62 × 42 см · картон", "Акрил"],
        desc="Извивающиеся стебли и листья символизируют хрупкую экосистему: зелёные "
             "и синие тона отражают жизненную силу природы, а яркие цветы — надежду "
             "на восстановление. Вторая тема работы — симбиоз влюблённых: листья "
             "обнимают друг друга, а бутоны пульсируют энергией близости. Картина "
             "шепчет о любви как о природном танце — хрупком, подобно растениям, "
             "что тянутся к свету вместе.",
    ),
    dict(img="photo_18_0.jpg", title=["«Симбиоз-2»"],
         meta=["62 × 42 см", "Абстракция · акрил"]),
    dict(img="photo_19_0.jpg", title=["«Симбиоз»", "«Хочется к небу»"],
         meta=["62 × 42 см · бумага", "Акрил, пастель, акриловый фломастер"]),
    dict(img="photo_23_0.jpg", title=["«Симбиоз-6»"],
         meta=["52 × 50 см · бумага, оргалит", "Смешанная техника"]),
    dict(img="photo_25_0.jpg", title=["«Симбиоз-8»"],
         meta=["32,5 × 37,5 см · картон", "Акрил, фломастер"]),
    dict(img="photo_26_0.jpg", title=["«Симбиоз-9»"],
         meta=["35 × 25 см · бумага", "Акрил, фломастер, оттиск"]),
    dict(img="photo_27_0.jpg", title=["«Симбиоз-10»"],
         meta=["32,5 × 37,5 см", "Акрил"]),
    dict(img="photo_28_0.jpg", title=["«Симбиоз-11»"],
         meta=["32,5 × 37,5 см", "Акрил"]),
]


# ------------------------------------------------------------------ утилиты

_QA = []


def measure(paras, width_in):
    """Приблизительная высота блока текста в дюймах."""
    total = 0.0
    for p in paras:
        path = FONT_FILES[(p.get("font", "Arial"), p.get("bold", False))]
        pt = p.get("size", 14)
        lines = wrap_lines(p["text"], path, pt, width_in * 72)
        total += len(lines) * pt * 1.2 * p.get("line", 1.0)
        total += p.get("space_before", 0) + p.get("space_after", 0)
    return total / 72


def _font(path, pt):
    return ImageFont.truetype(path, int(pt * 4))


def text_width(text, path, pt):
    return _font(path, pt).getlength(text) / 4


def wrap_lines(text, path, pt, width_pt):
    lines, cur = [], ""
    for word in text.split():
        trial = (cur + " " + word).strip()
        if not cur or text_width(trial, path, pt) <= width_pt:
            cur = trial
        else:
            lines.append(cur)
            cur = word
    if cur:
        lines.append(cur)
    return lines or [""]


def make_bg(name, accent, glow=(0.82, 0.10), strength=58):
    W, H = 2400, 1350
    base = Image.new("RGB", (W, H), BG_RGB)
    sw, sh = 360, 202
    mask = Image.new("L", (sw, sh), 0)
    px = mask.load()
    cx, cy = glow
    for y in range(sh):
        for x in range(sw):
            d = math.hypot(x / sw - cx, y / sh - cy)
            a = max(0.0, 1.0 - d / 0.62)
            px[x, y] = int((a ** 2.4) * strength)
    mask = mask.resize((W, H), Image.BICUBIC)
    base.paste(Image.new("RGB", (W, H), accent), (0, 0), mask)
    noise = Image.effect_noise((W, H), 26)
    grain = noise.point(lambda v: int(max(0, v - 96) * 0.10))
    base.paste(Image.new("RGB", (W, H), (0, 0, 0)), (0, 0), grain)
    path = ASSETS / f"{name}.jpg"
    base.save(path, quality=90)
    return path


def set_run_font(run, name, bold):
    f = run.font
    f.name = name
    f.bold = bold
    rPr = f._rPr
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {})
            rPr.append(el)
        el.set("typeface", name)


def add_text(slide, x, y, w, h, paras, anchor=MSO_ANCHOR.TOP, qa_name=""):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, p in enumerate(paras):
        par = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        par.alignment = p.get("align", PP_ALIGN.LEFT)
        if "space_before" in p:
            par.space_before = Pt(p["space_before"])
        if "space_after" in p:
            par.space_after = Pt(p["space_after"])
        if "line" in p:
            par.line_spacing = p["line"]
        run = par.add_run()
        run.text = p["text"]
        set_run_font(run, p.get("font", "Arial"), p.get("bold", False))
        f = run.font
        f.size = Pt(p.get("size", 14))
        f.italic = p.get("italic", False)
        f.color.rgb = p.get("color", INK)
        if p.get("spc"):
            f._rPr.set("spc", str(p["spc"]))
    need = measure(paras, w)
    if need > h + 0.01:
        _QA.append(f"  ! переполнение «{qa_name or paras[0]['text'][:30]}»: нужно {need:.2f}″, есть {h:.2f}″")
    return box


def accent_line(slide, x, y, w, color, h=0.03):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = color
    shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def new_slide(prs, bg):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.shapes.add_picture(str(bg), 0, 0, width=prs.slide_width, height=prs.slide_height)
    return s


def fit_image(img_path, bx, by, bw, bh):
    iw, ih = Image.open(img_path).size
    s = min(bw / iw, bh / ih)
    w, h = iw * s, ih * s
    return bx + (bw - w) / 2, by + (bh - h) / 2, w, h


def framed_picture(slide, img_path, x, y, w, h, pad=0.10):
    fr = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(x - pad), Inches(y - pad),
        Inches(w + 2 * pad), Inches(h + 2 * pad))
    fr.fill.background()
    fr.line.color.rgb = HAIR
    fr.line.width = Pt(0.75)
    fr.shadow.inherit = False
    slide.shapes.add_picture(str(img_path), Inches(x), Inches(y), Inches(w), Inches(h))


def footer(slide, x, y, color=DIM):
    add_text(slide, x, y, 2.5, 0.25,
             [dict(text="NIKA LOREN", size=8.5, color=color, bold=True, spc=220)])


# --------------------------------------------------------------- разбор экспорта

def parse_export():
    raw = (SRC / "messages.html").read_text(encoding="utf-8")
    chunks = re.split(r'<div class="message default clearfix', raw)
    entries = []
    for ch in chunks[1:]:
        m = re.search(r'href="photos/(photo_\d+_0\.jpg)"', ch)
        t = re.search(r'<div class="text">(.*?)</div>', ch, re.S)
        text = ""
        if t:
            text = re.sub(r'<br\s*/?>', "\n", t.group(1))
            text = re.sub(r'<[^>]+>', "", text)
            text = html_mod.unescape(text).strip()
        entries.append((m.group(1) if m else None, text))
    captions = {}
    for i, (photo, text) in enumerate(entries):
        if not photo:
            continue
        if not text:
            for j in range(i + 1, min(i + 3, len(entries))):
                if entries[j][0] is None and entries[j][1]:
                    text = entries[j][1]
                    break
        captions[photo] = text
    return captions


# -------------------------------------------------------------------- слайды

def title_slide(prs, bg):
    s = new_slide(prs, bg)
    add_text(s, 0.95, 1.05, 8.0, 0.3,
             [dict(text="ХУДОЖНИК · ПРЕЗЕНТАЦИЯ РАБОТ", size=10.5, color=MUTED,
                   bold=True, spc=240)])
    add_text(s, 0.9, 1.85, 9.0, 1.3,
             [dict(text="Ника Лорен", font="Georgia", size=64, color=INK)])
    accent_line(s, 0.95, 3.55, 1.5, PORTAL)
    add_text(s, 0.95, 3.85, 9.0, 1.4,
             [dict(text="Серии «Портал» и «Симбиоз»", font="Georgia", size=24, color=INK),
              dict(text="13 живописных работ · 2026", size=12.5, color=DIM, space_before=10)])
    # аватар художницы в круге
    av_x, av_y, av_d = 9.55, 1.6, 2.5
    ring = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(av_x - 0.2), Inches(av_y - 0.2),
                              Inches(av_d + 0.4), Inches(av_d + 0.4))
    ring.fill.background()
    ring.line.color.rgb = HAIR
    ring.line.width = Pt(0.75)
    ring.shadow.inherit = False
    pic = s.shapes.add_picture(str(PHOTOS / "avatar.jpg"), Inches(av_x), Inches(av_y),
                               Inches(av_d), Inches(av_d))
    pic._element.spPr.find(qn("a:prstGeom")).set("prst", "ellipse")
    add_text(s, 0.95, 6.75, 9.0, 0.3,
             [dict(text="По материалам Telegram-канала «Художник Nika Loren»",
                   size=9.5, color=DIM)])


def overview_slide(prs, bg):
    s = new_slide(prs, bg)
    add_text(s, 0.95, 1.0, 6.0, 0.3,
             [dict(text="О РАБОТАХ", size=10.5, color=PORTAL, bold=True, spc=240)])
    add_text(s, 0.9, 1.5, 7.4, 1.9,
             [dict(text="Живопись и смешанная техника", font="Georgia", size=40,
                   color=INK, line=1.08)])
    accent_line(s, 0.95, 3.3, 1.5, PORTAL)
    add_text(s, 0.95, 3.62, 7.2, 1.7,
             [dict(text="Две серии, опубликованные в Telegram-канале художницы в 2026 году. "
                        "«Портал» исследует эмоциональную метаморфозу и психологическое "
                        "пространство, «Симбиоз» обращается к языку природы, отношений "
                        "и хрупкого равновесия.", size=14.5, color=MUTED, line=1.35)])
    # цитата художницы
    accent_line(s, 8.75, 1.58, 0.025, PORTAL, h=1.75)
    add_text(s, 9.05, 1.55, 3.4, 1.9,
             [dict(text="«Сияющие врата эмоциональной метаморфозы: тёплые, "
                        "переливающиеся оттенки манят, как пороги к освобождению»",
                   font="Georgia", size=14, color=INK, italic=True, line=1.4)])
    add_text(s, 9.05, 3.5, 3.4, 0.5,
             [dict(text="НИКА ЛОРЕН · СЕРИЯ «ПОРТАЛ»", size=8.5, color=DIM,
                   bold=True, spc=160)])
    # нижняя строка фактов
    accent_line(s, 0.95, 6.28, 11.45, HAIR, h=0.012)
    add_text(s, 0.95, 6.45, 11.45, 0.4,
             [dict(text="13 работ   ·   2 серии   ·   акрил, масло, коллаж, уголь, пастель   ·   "
                        "холст, картон, бумага, оргалит", size=10.5, color=DIM, spc=40)])


def section_slide(prs, num, title, intro, count, color, bg):
    s = new_slide(prs, bg)
    add_text(s, 7.2, 0.35, 5.5, 6.8,
             [dict(text=f"{num:02d}", font="Georgia", size=340, color=PANEL,
                   align=PP_ALIGN.RIGHT)], anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, 0.95, 1.35, 7.5, 0.3,
             [dict(text=f"СЕРИЯ {num:02d}", size=10.5, color=color, bold=True, spc=240)])
    add_text(s, 0.9, 1.9, 8.5, 1.3,
             [dict(text=title, font="Georgia", size=60, color=INK)])
    accent_line(s, 0.95, 3.3, 1.5, color)
    add_text(s, 0.95, 3.6, 6.6, 1.8,
             [dict(text=intro, size=15.5, color=MUTED, line=1.3)])
    add_text(s, 0.95, 5.95, 6.0, 0.35,
             [dict(text=count, size=11, color=DIM, spc=160)])


def artwork_slide(prs, art, series_title, color, idx, total, bg):
    s = new_slide(prs, bg)
    has_desc = bool(art.get("desc"))
    if has_desc:
        ib, tx, tw = (0.72, 1.0, 6.6, 5.7), 7.8, 4.95
    else:
        ib, tx, tw = (0.72, 1.0, 8.0, 5.7), 9.05, 3.7

    img_path = PHOTOS / art["img"]
    x, y, w, h = fit_image(img_path, *ib)
    framed_picture(s, img_path, x, y, w, h)

    add_text(s, tx, 1.0, tw, 0.3,
             [dict(text=f"{series_title.upper()} · {idx:02d} / {total:02d}",
                   size=10, color=color, bold=True, spc=200)], qa_name="label")

    size = 27
    while size > 20:
        tparas = [dict(text=t, font="Georgia", size=size, color=INK, line=1.05,
                       space_after=2) for t in art["title"]]
        if measure(tparas, tw) <= 1.35:
            break
        size -= 1
    add_text(s, tx, 1.42, tw, 1.35, tparas, qa_name="title")

    accent_line(s, tx, 2.95, 1.2, color)

    mparas = [dict(text=art["meta"][0], size=12, color=MUTED)]
    if len(art["meta"]) > 1:
        mparas.append(dict(text=art["meta"][1], size=11, color=DIM, space_before=3))
    add_text(s, tx, 3.2, tw, 0.9, mparas, qa_name="meta")

    if has_desc:
        size = 13.5
        while size >= 11:
            dparas = [dict(text=art["desc"], size=size, color=MUTED, line=1.22)]
            if measure(dparas, tw) <= 2.35:
                break
            size -= 0.5
        add_text(s, tx, 4.25, tw, 2.35, dparas, qa_name="desc")

    footer(s, tx, 6.95)


def final_slide(prs, bg):
    s = new_slide(prs, bg)
    add_text(s, 1.0, 2.55, 11.33, 1.0,
             [dict(text="Спасибо за внимание", font="Georgia", size=52, color=INK,
                   align=PP_ALIGN.CENTER)], qa_name="final title")
    accent_line(s, 6.07, 3.95, 1.2, PORTAL)
    add_text(s, 1.0, 4.25, 11.33, 0.5,
             [dict(text="Ника Лорен · серии «Портал» и «Симбиоз»", size=14, color=MUTED,
                   align=PP_ALIGN.CENTER)])


def write_captions_file(captions):
    lines = ["# Ника Лорен — авторские тексты работ", ""]
    for series, works in (("Портал", PORTAL_WORKS), ("Симбиоз", SYMBIOSIS_WORKS)):
        lines += [f"## Серия «{series}»", ""]
        for i, art in enumerate(works, 1):
            lines.append(f"### {i:02d}. {' '.join(art['title'])}")
            meta = " · ".join(art["meta"])
            if meta:
                lines.append(f"*{meta}*")
            full = captions.get(art["img"], "").strip()
            lines.append("")
            lines.append(full if full else art.get("desc", ""))
            lines.append("")
    path = ROOT / "Ника Лорен — авторские тексты.md"
    path.write_text("\n".join(lines), encoding="utf-8")
    return path


# --------------------------------------------------------------------- сборка

def main():
    captions = parse_export()

    bg_title = make_bg("bg_title", (226, 140, 78), glow=(0.80, 0.12), strength=70)
    bg_over = make_bg("bg_overview", (226, 140, 78), glow=(0.88, 0.06), strength=46)
    bg_portal = make_bg("bg_portal", (226, 140, 78), glow=(0.16, 0.06), strength=44)
    bg_portal_sec = make_bg("bg_portal_section", (226, 140, 78), glow=(0.86, 0.20), strength=60)
    bg_symb = make_bg("bg_symbiosis", (147, 194, 163), glow=(0.16, 0.06), strength=40)
    bg_symb_sec = make_bg("bg_symbiosis_section", (147, 194, 163), glow=(0.86, 0.20), strength=52)
    bg_final = make_bg("bg_final", (226, 140, 78), glow=(0.50, 0.45), strength=54)

    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)

    title_slide(prs, bg_title)
    overview_slide(prs, bg_over)

    section_slide(prs, 1, "Портал",
                  "Серия о вратах эмоциональной метаморфозы: от треска привычного "
                  "и лабиринтов памяти к развязыванию узла и проходу в иной мир.",
                  "5 РАБОТ", PORTAL, bg_portal_sec)
    for i, art in enumerate(PORTAL_WORKS, 1):
        artwork_slide(prs, art, "Портал", PORTAL, i, len(PORTAL_WORKS),
                      bg_portal)

    section_slide(prs, 2, "Симбиоз",
                  "Серия-исследование природы и отношений: переплетение стеблей, "
                  "хрупкая экосистема, страсть и доверие в абстрактных слоях "
                  "акрила и пастели.",
                  "8 РАБОТ", SYMB, bg_symb_sec)
    for i, art in enumerate(SYMBIOSIS_WORKS, 1):
        artwork_slide(prs, art, "Симбиоз", SYMB, i, len(SYMBIOSIS_WORKS),
                      bg_symb)

    final_slide(prs, bg_final)

    cp = prs.core_properties
    cp.title = "Ника Лорен — Портал и Симбиоз"
    cp.author = "Ника Лорен"
    cp.subject = "Презентация работ художницы"
    cp.comments = "Собрано из Telegram-канала «Художник Nika Loren»"

    prs.save(OUT)
    texts = write_captions_file(captions)
    print(f"Слайдов: {len(prs.slides)}")
    print(f"Файл: {OUT}")
    print(f"Авторские тексты: {texts}")
    if _QA:
        print("Проверка вёрстки:")
        print("\n".join(_QA))
    else:
        print("Проверка вёрстки: переполнений текста нет")


if __name__ == "__main__":
    main()
