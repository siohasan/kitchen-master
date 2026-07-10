#!/usr/bin/env python3
"""Generate the Q1 FY 2026-27 RFT (Right First Time) review presentation.

Data sources:
  - Monthly RFT summary tracker (Apr-26, May-26, Jun-26)
  - MCT / OCT revised specification (Jul-26)
  - Freeze-thaw / oven stability study results (5 products)
Style: dark teal background with brick-red accents, matching the
existing stability-study deck.
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

# ---------------------------------------------------------------- palette
BG = RGBColor(0x1E, 0x3D, 0x38)        # dark teal
BG_SOFT = RGBColor(0x27, 0x4A, 0x44)   # lighter teal for panels
RED = RGBColor(0xBE, 0x3A, 0x26)       # brick red accent
ROW_A = RGBColor(0xF2, 0xE8, 0xE4)     # light row
ROW_B = RGBColor(0xE6, 0xD5, 0xCE)     # alternate row
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
DARK = RGBColor(0x26, 0x26, 0x26)
GOLD = RGBColor(0xE8, 0xB8, 0x4B)
MUTED = RGBColor(0xC9, 0xD6, 0xD2)

FONT = "Century Gothic"
LOGO = "/home/user/kitchen-master/ap_logo.png"   # Asian Paints logo (transparent PNG)
LOGO_AR = 616 / 700                              # height / width of the PNG

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

prs = Presentation()
prs.slide_width = SLIDE_W
prs.slide_height = SLIDE_H
BLANK = prs.slide_layouts[6]


# ---------------------------------------------------------------- helpers
def new_slide():
    slide = prs.slides.add_slide(BLANK)
    bg = slide.shapes.add_shape(1, 0, 0, SLIDE_W, SLIDE_H)  # rectangle
    bg.fill.solid()
    bg.fill.fore_color.rgb = BG
    bg.line.fill.background()
    bg.shadow.inherit = False
    tag = slide.shapes.add_shape(1, Inches(0.45), 0, Inches(0.5), Inches(0.35))
    tag.fill.solid()
    tag.fill.fore_color.rgb = RED
    tag.line.fill.background()
    tag.shadow.inherit = False
    # company logo, top-right header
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
    add_text(slide, Inches(0.55), Inches(0.42), Inches(12.3), Inches(0.9),
             text, size=32, bold=True)
    if sub:
        add_text(slide, Inches(0.55), Inches(1.12), Inches(12.3), Inches(0.5),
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


def add_table(slide, data, x, y, w, h, col_widths=None, size=13,
              first_col_align=PP_ALIGN.LEFT):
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
            align = (first_col_align if c == 0 else PP_ALIGN.CENTER)
            style_cell(table.cell(r, c), str(data[r][c]),
                       size=size + (1 if header else 0),
                       bold=header,
                       color=WHITE if header else DARK,
                       fill=fill,
                       align=PP_ALIGN.LEFT if (header and c == 0) else align)
    return table


def add_panel(slide, x, y, w, h, fill=BG_SOFT):
    p = slide.shapes.add_shape(1, x, y, w, h)
    p.fill.solid()
    p.fill.fore_color.rgb = fill
    p.line.fill.background()
    p.shadow.inherit = False
    return p


# ================================================================ slide 1
s = new_slide()
bar = s.shapes.add_shape(1, 0, Inches(2.55), SLIDE_W, Inches(0.08))
bar.fill.solid(); bar.fill.fore_color.rgb = RED
bar.line.fill.background(); bar.shadow.inherit = False
add_text(s, Inches(0.9), Inches(2.85), Inches(11.5), Inches(1.4),
         "Q1 RFT Review", size=54, bold=True)
add_text(s, Inches(0.9), Inches(4.15), Inches(11.5), Inches(0.6),
         "Right First Time Performance  |  FY 2026-27  (Apr – Jun 2026)",
         size=22, color=GOLD)
add_text(s, Inches(0.9), Inches(6.4), Inches(11.5), Inches(0.5),
         "R&D / Quality  •  July 2026", size=15, color=MUTED)

# ================================================================ slide 2
s = new_slide()
add_title(s, "RFT Program — Scope & Approach",
          "What Right First Time measures and how it is governed")
add_panel(s, Inches(0.55), Inches(1.9), Inches(6.05), Inches(4.9))
add_text(s, Inches(0.75), Inches(2.1), Inches(5.65), Inches(0.5),
         "Scope", size=17, bold=True, color=GOLD)
add_text(s, Inches(0.75), Inches(2.7), Inches(5.65), Inches(3.9),
         [("• RFT tracks how formulations perform right-first-time in factory "
           "production batches.", {"space_after": 10}),
          ("• Coverage: top 200 fast-moving I-codes, selected from the "
           "production portfolio.", {"space_after": 10}),
          ("• Every released version of these I-codes is scored monthly; "
           "versions failing at 0% RFT go through RCA-CAPA.", {"space_after": 10}),
          ("• Q1 base: 246 → 260 I-code versions under RFT (incl. 60 PreLux).", {})],
         size=14)
add_panel(s, Inches(6.75), Inches(1.9), Inches(6.05), Inches(4.9))
add_text(s, Inches(6.95), Inches(2.1), Inches(5.65), Inches(0.5),
         "Governance in Q1", size=17, bold=True, color=GOLD)
add_text(s, Inches(6.95), Inches(2.7), Inches(5.65), Inches(3.9),
         [("• Three review meetings held with the central team during the "
           "quarter.", {"space_after": 10}),
          ("• MCT (Minimum Control Tests) and OCT (Other Control Tests) "
           "finalised for Value Super Emulsion — a fast-moving interior "
           "product — as the pilot.", {"space_after": 10}),
          ("• Monthly RFT scoring, failure analysis and RCA-CAPA closure "
           "reviewed with the central team.", {})],
         size=14)

# ================================================================ slide 3
s = new_slide()
add_title(s, "Q1 at a Glance", "Key RFT indicators — April to June 2026")
tiles = [
    ("260", "I-code versions under RFT (Jun-26)", "up from 246 in Apr-26"),
    ("15", "New versions released in Q1", "Apr: 2   May: 2   Jun: 11"),
    ("18", "Versions at 0% RFT score (Jun-26)", "13 → 16 → 18 over the quarter"),
    ("100%", "RCA-CAPA completed & implemented", "for all 0% RFT versions, every month"),
]
tw, th, gap = Inches(2.95), Inches(3.3), Inches(0.18)
x0, y0 = Inches(0.55), Inches(2.0)
for i, (big, label, foot) in enumerate(tiles):
    x = x0 + i * (tw + gap)
    add_panel(s, x, y0, tw, th)
    strip = s.shapes.add_shape(1, x, y0, tw, Inches(0.12))
    strip.fill.solid(); strip.fill.fore_color.rgb = RED
    strip.line.fill.background(); strip.shadow.inherit = False
    add_text(s, x + Inches(0.15), y0 + Inches(0.45), tw - Inches(0.3), Inches(1.1),
             big, size=48, bold=True, color=GOLD, align=PP_ALIGN.CENTER)
    add_text(s, x + Inches(0.15), y0 + Inches(1.6), tw - Inches(0.3), Inches(1.0),
             label, size=15, bold=True, align=PP_ALIGN.CENTER)
    add_text(s, x + Inches(0.15), y0 + Inches(2.6), tw - Inches(0.3), Inches(0.6),
             foot, size=12, color=MUTED, align=PP_ALIGN.CENTER)
add_text(s, Inches(0.55), Inches(5.75), Inches(12.3), Inches(1.2),
         [("Portfolio under RFT continues to grow while RCA-CAPA closure stays at 100%. "
           "MCT / OCT framework finalised with the central team; stability study on five "
           "products completed with results in this pack.", {})],
         size=14, color=MUTED)

# ================================================================ slide 4
s = new_slide()
add_title(s, "RFT Portfolio & Version Movement", "Month-wise YTD position")
data = [
    ["Metric", "Apr-26", "May-26", "Jun-26"],
    ["Total I-code versions under RFT", "246", "248", "260"],
    ["New versions released in the month", "2", "2", "11"],
    ["I-code versions with 0% RFT score", "13", "16", "18"],
    ["0% RFT as % of base", "5.3%", "6.5%", "6.9%"],
    ["PreLux I-code versions under RFT", "60", "60", "60"],
    ["PreLux versions with 0% RFT score", "3", "4", "4"],
]
add_table(s, data, Inches(0.8), Inches(1.95), Inches(11.7), Inches(3.9),
          col_widths=[4.5, 1.4, 1.4, 1.4], size=15)
add_text(s, Inches(0.8), Inches(6.15), Inches(11.7), Inches(0.9),
         "June saw the largest movement: 11 new versions released and the RFT base "
         "expanded by 12 codes. PreLux failures held steady at 4 of 60 (6.7%).",
         size=14, color=MUTED)

# ================================================================ slide 5
s = new_slide()
add_title(s, "Reasons for New Versions Released",
          "15 new versions in Q1 — drivers by month")
add_panel(s, Inches(0.55), Inches(1.95), Inches(3.85), Inches(4.9))
add_text(s, Inches(0.75), Inches(2.15), Inches(3.45), Inches(0.5),
         "Apr-26  (2 versions)", size=17, bold=True, color=GOLD)
add_text(s, Inches(0.75), Inches(2.75), Inches(3.45), Inches(1.6),
         "• Standardized formula of Flexidex White and Flexidex 295N (2)",
         size=14)
add_text(s, Inches(0.75), Inches(4.35), Inches(3.45), Inches(0.5),
         "May-26  (2 versions)", size=17, bold=True, color=GOLD)
add_text(s, Inches(0.75), Inches(4.95), Inches(3.45), Inches(1.6),
         "• Smartcare DB2K Pro standardization (2)", size=14)
add_panel(s, Inches(4.6), Inches(1.95), Inches(8.18), Inches(4.9))
add_text(s, Inches(4.8), Inches(2.15), Inches(7.8), Inches(0.5),
         "Jun-26  (11 versions)", size=17, bold=True, color=GOLD)
jun_reasons = [
    "• 3 – Tinting qty adjustment based on DCR",
    "• 2 – New BOM / new RM variance (calcium carbonate & defoamer) – stop gap",
    "• 2 – Emulsion change for better elongation",
    "• 1 – RM variance / non-availability – alternate RM (Wondergloss & TiO₂) – stop gap",
    "• 1 – Defoamer increased 0.1% (DCR + plant feedback)",
    "• 1 – TiO₂ qty adjustment – plant feedback & standardisation",
    "• 1 – FE formula",
]
add_text(s, Inches(4.8), Inches(2.75), Inches(7.8), Inches(4.0),
         [(t, {"space_after": 8}) for t in jun_reasons], size=14)

# ================================================================ slide 6
s = new_slide()
add_title(s, "0% RFT Failure Reasons", "Defect-wise split of 0% RFT versions, by month")
data = [
    ["Failure reason", "Apr-26", "May-26", "Jun-26"],
    ["Low viscosity", "3", "3", "3"],
    ["Gelling", "2", "2", "2"],
    ["Hard settling", "2", "2", "2"],
    ["Skinning", "1", "2", "2"],
    ["Floatation & compatibility issue", "1", "2", "2"],
    ["Viscosity pickup", "1", "2", "2"],
    ["Tin rusting on storage", "1", "1", "1"],
    ["Putrefaction", "1", "1", "1"],
    ["Crack issue", "1", "1", "1"],
    ["Total 0% RFT versions", "13", "16", "18"],
]
tbl = add_table(s, data, Inches(0.8), Inches(1.9), Inches(8.2), Inches(4.9),
                col_widths=[3.6, 1.0, 1.0, 1.0], size=13)
for c in range(4):
    cell = tbl.cell(10, c)
    cell.fill.solid(); cell.fill.fore_color.rgb = RGBColor(0x8F, 0x2B, 0x1C)
    for p in cell.text_frame.paragraphs:
        for r in p.runs:
            r.font.bold = True
            r.font.color.rgb = WHITE
add_panel(s, Inches(9.3), Inches(1.9), Inches(3.45), Inches(4.9))
add_text(s, Inches(9.5), Inches(2.1), Inches(3.05), Inches(0.6),
         "Read-out", size=17, bold=True, color=GOLD)
add_text(s, Inches(9.5), Inches(2.7), Inches(3.05), Inches(3.9),
         [("Viscosity-family defects (low viscosity, pickup, gelling) are the single "
           "largest bucket every month.", {"space_after": 10}),
          ("Skinning, floatation / compatibility and viscosity pickup each stepped up "
           "from May onward.", {"space_after": 10}),
          ("Storage-linked defects (tin rusting, putrefaction, crack) are stable at "
           "one case each.", {})],
         size=13)

# ================================================================ slide 7
s = new_slide()
add_title(s, "RCA-CAPA Status", "Root cause analysis & corrective action closure")
data = [
    ["Metric", "Apr-26", "May-26", "Jun-26"],
    ["0% RFT versions identified", "13", "16", "18"],
    ["RCA-CAPA completed for", "13", "16", "18"],
    ["RCA-CAPA implemented for", "13", "16", "18"],
    ["Closure", "100%", "100%", "100%"],
]
add_table(s, data, Inches(0.8), Inches(1.95), Inches(11.7), Inches(2.8),
          col_widths=[4.0, 1.4, 1.4, 1.4], size=15)
add_text(s, Inches(0.8), Inches(5.1), Inches(11.7), Inches(0.5),
         "Representative implementations", size=17, bold=True, color=GOLD)
add_text(s, Inches(0.8), Inches(5.65), Inches(11.7), Inches(1.4),
         [("•  Apr-26 — Value Spray Plaster Medium", {"space_after": 6}),
          ("•  May-26 — RIP Marmorino Smooth", {"space_after": 6}),
          ("•  Jun-26 — 18 actions spanning DCR updates, base standardization, "
           "stability improvements and new first versions (detail on next slide)", {})],
         size=14)

# ================================================================ slide 8
s = new_slide()
add_title(s, "June-26 Actions in Detail", "RCA-CAPA implementations & version changes")
left = [
    "• DCR – 4: Value Super Emulsion White; Select Egg Shell Silk White (benchmarking vs competitor for opacity & whiteness); Select TRC 2MM L9503K (tinter qty changed / removed); RIP Marmorino Smooth White (formulation change for viscosity pickup)",
    "• MFG instruction update – 2: AR Primer White; Value Super Emul (W0) Base",
    "• Base standardization – 2: Royale Smart Clean W0 Base; Apcolite Premium Emulsion W0 Base (Stroke-4 standardization, Stroke-5 flow)",
    "• Stability improvement – 2: biocide dosage increased; Value PVA Primer Sealer White (mfg instruction update + stability)",
]
right = [
    "• New / first version – 2: Value Spray Plaster Medium (×2, first version)",
    "• Defoamer increased – 1: Supreme Stucco White SPL",
    "• Extender consolidation + stability – 1: Value Spray Plaster Coarse",
    "• Base modified (white formulation) – 1: Value Super Emulsion White (W0)",
    "• Emulsion change for elongation – 1: Smartcare Dampblock 2K Liquid",
    "• FE formula – 1: Smartcare Dampblock 2K Liquid",
    "• Antifoam / low viscosity – 1: Value Stucco Extra Mix",
]
add_panel(s, Inches(0.55), Inches(1.85), Inches(6.05), Inches(5.2))
add_text(s, Inches(0.75), Inches(2.05), Inches(5.65), Inches(4.8),
         [(t, {"space_after": 10}) for t in left], size=13)
add_panel(s, Inches(6.75), Inches(1.85), Inches(6.05), Inches(5.2))
add_text(s, Inches(6.95), Inches(2.05), Inches(5.65), Inches(4.8),
         [(t, {"space_after": 10}) for t in right], size=13)

# ================================================================ slide 9
s = new_slide()
add_title(s, "MCT & OCT — Control Test Framework",
          "Finalised with the central team over three review meetings")
data = [
    ["", "MCT — Minimum Control Tests", "OCT — Other Control Tests"],
    ["When performed", "Every production batch", "Formulation change or benchmarking"],
    ["Checked by", "Quality Control team (production batches);\nTechnology team",
     "Technology team"],
    ["System", "To be implemented in SAP once finalised", "Checked offline by Technology"],
    ["Pilot product", "Value Super Emulsion (fast-moving interior)",
     "Value Super Emulsion (fast-moving interior)"],
]
add_table(s, data, Inches(0.7), Inches(1.95), Inches(11.9), Inches(3.6),
          col_widths=[2.4, 4.2, 4.2], size=13)
add_text(s, Inches(0.7), Inches(5.9), Inches(11.9), Inches(1.2),
         [("Once the pilot is finalised, the MCT set will be implemented in SAP and "
           "rolled out across products. OCT remains an event-driven check owned by the "
           "Technology team.", {})],
         size=14, color=MUTED)

# ================================================================ slide 10
s = new_slide()
add_title(s, "MCT / OCT Test Parameters",
          "Key parameters per revised specification (Jul-26)")
add_panel(s, Inches(0.55), Inches(1.9), Inches(6.05), Inches(4.9))
add_text(s, Inches(0.75), Inches(2.1), Inches(5.65), Inches(0.5),
         "MCT — wet-state & optical", size=16, bold=True, color=GOLD)
add_text(s, Inches(0.75), Inches(2.65), Inches(5.65), Inches(4.0),
         [("• Fineness of grind (ASTM D1210 / ISO 1524)", {"space_after": 6}),
          ("• pH value, viscosity at 30 °C (ASTM D562), specific gravity (D1475)", {"space_after": 6}),
          ("• Weight solids, opacity / hiding power (D2805 / ISO 2814)", {"space_after": 6}),
          ("• Whiteness & yellowness index (ASTM E313 / ISO 105)", {"space_after": 6}),
          ("• Gloss at 60° / 85° (ASTM D523 / ISO 2813)", {"space_after": 6}),
          ("• Colour, odour, application & film checks (sag, pinholes, uniformity, touch-up)", {})],
         size=13)
add_panel(s, Inches(6.75), Inches(1.9), Inches(6.05), Inches(4.9))
add_text(s, Inches(6.95), Inches(2.1), Inches(5.65), Inches(0.5),
         "OCT — stability & durability", size=16, bold=True, color=GOLD)
add_text(s, Inches(6.95), Inches(2.65), Inches(5.65), Inches(4.0),
         [("• Storage stability at 60 °C — initial vs 30 days (ASTM D3451 / D2243)", {"space_after": 6}),
          ("• Freeze–thaw stability, 5 cycles −5 °C to 40 °C (ASTM D2574)", {"space_after": 6}),
          ("• Microbiological test (MBT), in-container", {"space_after": 6}),
          ("• Viscosity after 24 hrs / 7 days; stability during hold (2–4 hrs)", {"space_after": 6}),
          ("• VOC content, DFT, settling / separation, skinning, adhesion (D3359)", {"space_after": 6}),
          ("• Shelf-life simulation, water / alkali / chalk resistance", {})],
         size=13)

# ================================================================ slide 11
s = new_slide()
add_title(s, "Stability Study — Coverage & Framework",
          "Five products covering solvent-based & water-based, interior & exterior")
data = [
    ["Test stage", "Purpose"],
    ["Initial", "Baseline product characterization"],
    ["15 days oven", "Short-term accelerated aging"],
    ["30 days oven", "Extended thermal aging"],
    ["Freeze–thaw (6-cycle)", "Cold cycle durability assessment"],
]
add_table(s, data, Inches(0.8), Inches(2.0), Inches(7.2), Inches(3.4),
          col_widths=[2.2, 4.0], size=15)
add_panel(s, Inches(8.4), Inches(2.0), Inches(4.35), Inches(3.4))
add_text(s, Inches(8.6), Inches(2.2), Inches(3.95), Inches(0.5),
         "Products covered", size=16, bold=True, color=GOLD)
add_text(s, Inches(8.6), Inches(2.75), Inches(3.95), Inches(2.6),
         [("• S/C Dampproof White (A1-681129/0426)", {"space_after": 5}),
          ("• Supreme Stucco White SPL (A1-681262/0426)", {"space_after": 5}),
          ("• Value PVA Primer Sealer White (A1-681017/0426)", {"space_after": 5}),
          ("• Royal Crystall Matt Brilliant White (A1-677391/0226)", {"space_after": 5}),
          ("• Value Super Emul White (A1-680796/0426)", {})],
         size=12)
add_text(s, Inches(0.8), Inches(5.8), Inches(11.9), Inches(1.2),
         "One-month accelerated stability program completed in Q1 — oven aging plus "
         "freeze–thaw cycling — across the solvent-based / water-based and interior / "
         "exterior mix.", size=14, color=MUTED)

# ================================================================ slide 12
s = new_slide()
add_title(s, "Stability Study — Viscosity Results",
          "Viscosity behavior across products (initial vs aged)")
data = [
    ["Product", "Initial", "15 days oven", "30 days oven", "Freeze–thaw"],
    ["S/C Dampproof White", "139 KU", "137 KU", "135 KU", "141+ KU"],
    ["Supreme Stucco White SPL", "275 DOP", "281 DOP", "287 DOP", "295 DOP"],
    ["Value PVA Primer Sealer White", "110 KU", "114 KU", "121 KU", "118 KU"],
    ["Royal Crystall Matt Brilliant White", "117 KU", "127 KU", "133 KU", "119 KU"],
    ["Value Super Emul White", "300 DOP", "297 DOP", "295 DOP", "297 DOP"],
]
add_table(s, data, Inches(0.8), Inches(2.0), Inches(11.7), Inches(3.6),
          col_widths=[3.6, 1.3, 1.3, 1.3, 1.3], size=14)
add_text(s, Inches(0.8), Inches(6.0), Inches(11.7), Inches(1.1),
         "Viscosity influences application smoothness, sag resistance, leveling and "
         "overall handling behavior. All five products stayed within workable ranges "
         "through oven aging and freeze–thaw cycling.",
         size=14, color=MUTED)

# ================================================================ slide 12b
s = new_slide()
add_title(s, "Stability Study — WPL (Density) Results",
          "Weight per litre across aging conditions")
data = [
    ["Product", "Initial", "15 days oven", "30 days oven", "Freeze–thaw"],
    ["S/C Dampproof White", "1.20", "1.21", "1.20", "1.22"],
    ["Supreme Stucco White SPL", "1.75", "1.75", "1.75", "1.74"],
    ["Value PVA Primer Sealer White", "1.445", "1.44", "1.45", "1.44"],
    ["Royal Crystall Matt Brilliant White", "1.599", "1.61", "1.61", "1.60"],
    ["Value Super Emul White", "1.64", "1.64", "1.64", "1.64"],
]
add_table(s, data, Inches(0.8), Inches(2.0), Inches(11.7), Inches(3.6),
          col_widths=[3.6, 1.3, 1.3, 1.3, 1.3], size=14)
add_text(s, Inches(0.8), Inches(6.0), Inches(11.7), Inches(1.1),
         "WPL held with minimal variation (≤ ±0.02) across oven aging and freeze–thaw "
         "for all five products — no densification or loss indicating instability.",
         size=14, color=MUTED)

# ================================================================ slide 12c
s = new_slide()
add_title(s, "Stability Study — Observations & Conclusion",
          "Physical stability indicators and interpretation of findings")
data = [
    ["Stability aspect", "Observation", "Outcome"],
    ["Viscosity", "Within workable range at all stages",
     "Stable across all conditions"],
    ["WPL", "≤ ±0.02 movement vs initial", "Minimal variation"],
    ["Odour", "No abnormal odour in all samples", "No change"],
    ["Settling", "No settling observed in any sample", "None observed"],
    ["Separation", "Mostly none; minor (5%) observed in select aged samples",
     "Minor, only in rare cases"],
]
add_table(s, data, Inches(0.8), Inches(2.0), Inches(11.7), Inches(3.9),
          col_widths=[1.8, 4.2, 2.6], size=14)
add_text(s, Inches(0.8), Inches(6.3), Inches(11.7), Inches(0.9),
         "Freeze–thaw stability data reveals strong performance across all five tested "
         "coating products — each formulation maintained its essential characteristics "
         "through accelerated aging.",
         size=14, color=MUTED)

# ================================================================ slide 13
s = new_slide()
add_title(s, "Way Forward")
add_text(s, Inches(0.8), Inches(1.9), Inches(11.7), Inches(5.0),
         [("1.  Complete comprehensive test analysis of all 200 fast-moving I-code "
           "products as per the HO guideline — this is the key drive for the coming "
           "quarters.", {"space_after": 14}),
          ("2.  Finalise the MCT / OCT pilot on Value Super Emulsion, then implement "
           "the full MCT set in SAP and extend to the remaining products.", {"space_after": 14}),
          ("3.  Embed the operating model: QC team runs MCT on all production batches; "
           "Technology team owns OCT at every formulation change or benchmarking.", {"space_after": 14}),
          ("4.  Target the viscosity defect family (low viscosity, pickup, gelling) — "
           "the largest recurring 0% RFT bucket — through rheology / thickener review.", {"space_after": 14}),
          ("5.  Convert June's stop-gap RM substitutions (calcium carbonate, defoamer, "
           "Wondergloss & TiO₂ alternates) into permanent BOM resolutions.", {"space_after": 14}),
          ("6.  Extend the stability program learnings from the five-product study to "
           "the wider portfolio.", {})],
         size=16)

prs.save("/home/user/kitchen-master/Q1_RFT_Review_FY2026-27.pptx")
print("saved", len(prs.slides.__iter__.__self__._sldIdLst), "slides")
