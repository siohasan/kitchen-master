"""Shared style helpers for the RFT deck family.

Import from the one-off slide generators so every add-on file matches the
main Q1 deck: dark-teal background, brick-red accents, Century Gothic,
Asian Paints logo top-right.
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

BG = RGBColor(0x1E, 0x3D, 0x38)
BG_SOFT = RGBColor(0x27, 0x4A, 0x44)
RED = RGBColor(0xBE, 0x3A, 0x26)
ROW_A = RGBColor(0xF2, 0xE8, 0xE4)
ROW_B = RGBColor(0xE6, 0xD5, 0xCE)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
DARK = RGBColor(0x26, 0x26, 0x26)
GOLD = RGBColor(0xE8, 0xB8, 0x4B)
MUTED = RGBColor(0xC9, 0xD6, 0xD2)

FONT = "Century Gothic"
LOGO = "/home/user/kitchen-master/ap_logo.png"
LOGO_AR = 616 / 700

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)


def new_presentation():
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    return prs


def new_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.shapes.add_shape(1, 0, 0, SLIDE_W, SLIDE_H)
    bg.fill.solid()
    bg.fill.fore_color.rgb = BG
    bg.line.fill.background()
    bg.shadow.inherit = False
    tag = slide.shapes.add_shape(1, Inches(0.45), 0, Inches(0.5), Inches(0.35))
    tag.fill.solid()
    tag.fill.fore_color.rgb = RED
    tag.line.fill.background()
    tag.shadow.inherit = False
    lw = Inches(0.85)
    slide.shapes.add_picture(LOGO, SLIDE_W - lw - Inches(0.3), Inches(0.18),
                             width=lw, height=Emu(int(lw * LOGO_AR)))
    return slide


def add_text(slide, x, y, w, h, runs, size=18, color=WHITE, bold=False,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.0):
    box = slide.shapes.add_textbox(x, y, w, h)
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    if isinstance(runs, str):
        runs = [(runs, {})]
    for i, (text, ov) in enumerate(runs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = text
        p.alignment = ov.get("align", align)
        p.line_spacing = ov.get("line_spacing", line_spacing)
        p.space_after = Pt(ov.get("space_after", 4))
        for r in p.runs:
            r.font.name = FONT
            r.font.size = Pt(ov.get("size", size))
            r.font.bold = ov.get("bold", bold)
            r.font.color.rgb = ov.get("color", color)
    return box


def add_title(slide, text, sub=None):
    add_text(slide, Inches(0.55), Inches(0.42), Inches(11.5), Inches(0.9),
             text, size=32, bold=True)
    if sub:
        add_text(slide, Inches(0.55), Inches(1.12), Inches(11.5), Inches(0.5),
                 sub, size=15, color=GOLD)


def style_cell(cell, text, size=13, bold=False, color=DARK, fill=None,
               align=PP_ALIGN.LEFT):
    cell.margin_left = Inches(0.08)
    cell.margin_right = Inches(0.08)
    cell.margin_top = Inches(0.03)
    cell.margin_bottom = Inches(0.03)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    if fill is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
    tf = cell.text_frame
    tf.word_wrap = True
    lines = text.split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line
        p.alignment = align
        for r in p.runs:
            r.font.name = FONT
            r.font.size = Pt(size)
            r.font.bold = bold
            r.font.color.rgb = color


def add_table(slide, data, x, y, w, h, col_widths=None, size=13):
    rows, cols = len(data), len(data[0])
    gfx = slide.shapes.add_table(rows, cols, x, y, w, h)
    table = gfx.table
    if col_widths:
        total = sum(col_widths)
        for i, cw in enumerate(col_widths):
            table.columns[i].width = Emu(int(w * cw / total))
    for r in range(rows):
        for c in range(cols):
            header = r == 0
            fill = RED if header else (ROW_A if r % 2 else ROW_B)
            style_cell(table.cell(r, c), str(data[r][c]),
                       size=size + (1 if header else 0),
                       bold=header,
                       color=WHITE if header else DARK,
                       fill=fill,
                       align=PP_ALIGN.LEFT)
    return table


def add_panel(slide, x, y, w, h, fill=BG_SOFT):
    p = slide.shapes.add_shape(1, x, y, w, h)
    p.fill.solid()
    p.fill.fore_color.rgb = fill
    p.line.fill.background()
    p.shadow.inherit = False
    return p
