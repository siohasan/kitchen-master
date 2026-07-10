#!/usr/bin/env python3
"""Add-on slides: Qatar market benchmarking — scope and product-wise direction.

Standalone 2-slide file, styled to match the main Q1 RFT deck.
"""

from pptx.util import Inches
from pptx.enum.text import PP_ALIGN
from ppt_style import (new_presentation, new_slide, add_text, add_title,
                       add_table, add_panel, GOLD, MUTED)

prs = new_presentation()

# ================================================= slide 1 — scope
s = new_slide(prs)
add_title(s, "Qatar Market Benchmarking — Scope",
          "Focus interior & exterior range vs nearest competitors")
add_panel(s, Inches(0.55), Inches(1.9), Inches(6.05), Inches(4.95))
add_text(s, Inches(0.75), Inches(2.1), Inches(5.65), Inches(0.5),
         "Benchmark set", size=16, bold=True, color=GOLD)
add_text(s, Inches(0.75), Inches(2.65), Inches(5.65), Inches(4.1),
         [("• Comprehensive benchmarking of the focus interior & exterior "
           "product range for the Qatar market, against the nearest "
           "competitors for each Asian Paints portfolio segment:", {"space_after": 8}),
          ("   –  Oryx — interior economy segment", {"space_after": 4}),
          ("   –  Hempel & Jotun — VFM and Premium segments", {"space_after": 12}),
          ("• Products covered: Value Super Emulsion, Decora Advanced "
           "Emulsion, Value Matt Emulsion, Apcolite Premium Emulsion, "
           "Royale Luxury Matt & Silk Emulsion, Royale Smart Clean Matt "
           "Emulsion, Tuff Matt & Silk Emulsion, Select Fine Texture", {"space_after": 8}),
          ("• Detailed reports and observations attached for reference", {})],
         size=13)
add_panel(s, Inches(6.75), Inches(1.9), Inches(6.05), Inches(4.95))
add_text(s, Inches(6.95), Inches(2.1), Inches(5.65), Inches(0.5),
         "Joint review & decision", size=16, bold=True, color=GOLD)
add_text(s, Inches(6.95), Inches(2.65), Inches(5.65), Inches(4.1),
         [("• Findings jointly discussed between UAE Marketing & Technology "
           "(Akthar, Poomalai) and Qatar Sales & Marketing (Mr. Dominic, "
           "Vipin Vasudevan, Abdul Shah)", {"space_after": 12}),
          ("• Agreed to prioritize improvement of five products currently "
           "falling short on visual, technical and application parameters "
           "versus competition", {"space_after": 12}),
          ("• Improvement to be initiated in coordination with the Technology "
           "team — DCRs to be shared to commence development; Technology to "
           "confirm timelines for prototype readiness for Qatar market "
           "validation", {})],
         size=13)

# ================================================= slide 2 — direction
s = new_slide(prs)
add_title(s, "Key Outcomes & Product-wise Direction",
          "Five priority products — benchmark position and agreed action")
data = [
    ["Product", "Benchmark position", "Agreed direction"],
    ["Value Super Emulsion",
     "At par with Oryx on opacity & whiteness; falls short vs Hempel. "
     "Washability 60 cycles — superior vs Oryx (40) and Hempel (5–10)",
     "Improve opacity & whiteness; align washability to ~40–50 cycles while "
     "retaining coverage differentiation"],
    ["Decora Advanced Emulsion (repainting focus)",
     "Outperforms Oryx on opacity, whiteness, finish & coverage; slightly "
     "behind Hempel on opacity / whiteness but significantly better in "
     "washability (80 vs 5–10 cycles)",
     "Enhance opacity & whiteness; maintain washability at ~60 cycles; "
     "align coverage with Hempel"],
    ["Value Matt Emulsion",
     "Key issues: opacity and visible patchiness during touch-up; higher "
     "gloss vs competition (Jotun / Hempel)",
     "Complete reformulation — opacity, whiteness (avoid dull tone), flow & "
     "levelling, gloss control, washability, touch-up consistency; match "
     "Durosan Interior Matt & Hempel Maestro Decor benchmarks"],
    ["Select Fine Texture",
     "At par technically; lack of tinting availability causing loss of "
     "business",
     "Introduce range on tinting platform (at least light shades) — improve "
     "service speed, reduce lost sales, optimize inventory"],
    ["Royale Luxury Matt & Silk Emulsion",
     "Earlier Oman-supplied material had the applicator-preferred “Beauty "
     "Elegance” fragrance; current UAE supply lacks this attribute",
     "Reintroduce “Beauty Elegance” fragrance"],
]
add_table(s, data, Inches(0.55), Inches(1.8), Inches(12.25), Inches(4.55),
          col_widths=[2.2, 4.0, 4.0], size=10)
add_text(s, Inches(0.55), Inches(6.55), Inches(12.25), Inches(0.8),
         "Proposed sequence of development:  Value Super Emulsion  →  Decora "
         "Advanced Emulsion  →  Value Matt Emulsion  →  Royale Luxury Emulsion  →  "
         "Select Fine Texture",
         size=14, bold=True, color=GOLD)

prs.save("/home/user/kitchen-master/AddOn_Qatar_Benchmarking.pptx")
print("saved", len(prs.slides._sldIdLst), "slides")
