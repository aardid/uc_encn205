"""
Build a 6-slide pitch presentation for ENCN205 to present to colleagues.
Clean, white background, professional layout.
"""
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

BLUE = RGBColor(0x0B, 0x3D, 0x66)
CYAN = RGBColor(0x00, 0xB4, 0xD8)
DARK = RGBColor(0x1A, 0x1A, 0x2E)
GREY = RGBColor(0x55, 0x66, 0x77)
LIGHT_BG = RGBColor(0xF0, 0xF4, 0xF8)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
ORANGE = RGBColor(0xFF, 0x6B, 0x35)

W = Inches(13.333)
H = Inches(7.5)

prs = Presentation()
prs.slide_width = W
prs.slide_height = H


def blank():
    return prs.slides.add_slide(prs.slide_layouts[6])


def rect(sld, x, y, w, h, color):
    sh = sld.shapes.add_shape(1, x, y, w, h)
    sh.fill.solid()
    sh.fill.fore_color.rgb = color
    sh.line.fill.background()
    return sh


def textbox(sld, x, y, w, h, text, size=18, color=DARK, bold=False,
            align=PP_ALIGN.LEFT, italic=False, anchor=MSO_ANCHOR.TOP):
    tb = sld.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.font.bold = bold
    run.font.italic = italic
    return tf


def add_bullets(tf, items, size=16, color=DARK, indent_size=14, indent_color=GREY):
    for level, text in items:
        p = tf.add_paragraph()
        p.space_before = Pt(4 if level == 0 else 2)
        p.level = level
        run = p.add_run()
        run.text = text
        run.font.size = Pt(size if level == 0 else indent_size)
        run.font.color.rgb = color if level == 0 else indent_color
        run.font.bold = (level == 0)


def footer(sld, text="ENCN205 — Geospatial Data Analysis for Civil & Natural Resources Engineering"):
    rect(sld, 0, Inches(7.05), W, Inches(0.45), BLUE)
    textbox(sld, Inches(0.5), Inches(7.05), Inches(12.3), Inches(0.45),
            text, 9, WHITE, False, PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


# ══════════════════════════════════════════════════════════════════════════
#  SLIDE 1 — Title
# ══════════════════════════════════════════════════════════════════════════
sld = blank()
rect(sld, 0, 0, W, Inches(0.1), BLUE)
rect(sld, 0, Inches(0.1), W, Inches(0.04), CYAN)

textbox(sld, Inches(0.8), Inches(1.5), Inches(11.5), Inches(1.2),
        "ENCN205", 48, BLUE, bold=True, align=PP_ALIGN.LEFT)
textbox(sld, Inches(0.8), Inches(2.8), Inches(11.5), Inches(1.0),
        "Geospatial Data Analysis\nfor Civil & Natural Resources Engineering",
        28, DARK, bold=False)
rect(sld, Inches(0.8), Inches(4.2), Inches(4.0), Inches(0.05), CYAN)
textbox(sld, Inches(0.8), Inches(4.5), Inches(11.5), Inches(0.8),
        "A new course for 2026", 20, GREY, italic=True)
textbox(sld, Inches(0.8), Inches(5.5), Inches(11.5), Inches(0.8),
        "David Dempsey  |  University of Canterbury", 16, GREY)
footer(sld)


# ══════════════════════════════════════════════════════════════════════════
#  SLIDE 2 — Course Focus & Philosophy
# ══════════════════════════════════════════════════════════════════════════
sld = blank()
rect(sld, 0, 0, W, Inches(0.1), BLUE)
rect(sld, 0, Inches(0.1), W, Inches(0.04), CYAN)

textbox(sld, Inches(0.8), Inches(0.4), Inches(11.5), Inches(0.8),
        "Course Focus", 32, BLUE, bold=True)
rect(sld, Inches(0.8), Inches(1.1), Inches(5.0), Inches(0.04), CYAN)

tf = textbox(sld, Inches(0.8), Inches(1.4), Inches(11.5), Inches(5.3),
             "", 16, DARK)
add_bullets(tf, [
    (0, "Teach GIS as a practical engineering tool, not a geography elective"),
    (1, "Every dataset, example, and assessment is grounded in NZ civil engineering practice"),
    (1, "Canterbury earthquake rebuild, flood risk, slope stability, infrastructure management"),
    (0, "Emphasis on professional competence and critical thinking"),
    (1, "Data quality awareness, ethical obligations, defensible map production"),
    (1, "Students learn to question data before they analyse it"),
    (0, "Coding-first approach with Python (GeoPandas, Rasterio, Shapely)"),
    (1, "Labs in Jupyter Notebooks — reproducible, version-controllable workflows"),
    (1, "QGIS for cartographic output and map production (Lab 4)"),
    (0, "Designed for students with no prior GIS experience"),
    (1, "Scaffolded progression from concepts to spatial analysis to map output"),
])
footer(sld)


# ══════════════════════════════════════════════════════════════════════════
#  SLIDE 3 — Course Structure
# ══════════════════════════════════════════════════════════════════════════
sld = blank()
rect(sld, 0, 0, W, Inches(0.1), BLUE)
rect(sld, 0, Inches(0.1), W, Inches(0.04), CYAN)

textbox(sld, Inches(0.8), Inches(0.4), Inches(11.5), Inches(0.8),
        "Course Structure", 32, BLUE, bold=True)
rect(sld, Inches(0.8), Inches(1.1), Inches(5.0), Inches(0.04), CYAN)

col_w = Inches(3.6)
col_gap = Inches(0.4)
col_x = [Inches(0.8), Inches(0.8) + col_w + col_gap, Inches(0.8) + 2*(col_w + col_gap)]
col_y = Inches(1.5)
box_h = Inches(5.2)

# Column 1 - Lectures
rect(sld, col_x[0], col_y, col_w, Inches(0.55), BLUE)
textbox(sld, col_x[0], col_y, col_w, Inches(0.55),
        "12 Lectures", 16, WHITE, bold=True, align=PP_ALIGN.CENTER,
        anchor=MSO_ANCHOR.MIDDLE)
tf = textbox(sld, col_x[0] + Inches(0.15), col_y + Inches(0.7),
             col_w - Inches(0.3), box_h - Inches(0.7),
             "", 11, DARK)
for text in [
    "2x weekly, 50 min each",
    "5-min warm-up activities",
    "10 interactive HTML demos",
    "",
    "Progresses through:",
    "  Foundations (Wk 1-2)",
    "  Spatial data & CRS (Wk 2-3)",
    "  Vector analysis (Wk 3-4)",
    "  Cartography (Wk 4)",
    "  Raster & hydrology (Wk 5)",
    "  Risk & integration (Wk 5-6)",
    "  Surveying & future (Wk 6)",
]:
    p = tf.add_paragraph()
    p.space_before = Pt(2)
    run = p.add_run()
    run.text = text
    run.font.size = Pt(12)
    run.font.color.rgb = DARK if not text.startswith("  ") else GREY
    run.font.bold = (text in ["Progresses through:"])

# Column 2 - Labs/Tutorials
rect(sld, col_x[1], col_y, col_w, Inches(0.55), CYAN)
textbox(sld, col_x[1], col_y, col_w, Inches(0.55),
        "5 Labs / Tutorials", 16, WHITE, bold=True, align=PP_ALIGN.CENTER,
        anchor=MSO_ANCHOR.MIDDLE)
tf = textbox(sld, col_x[1] + Inches(0.15), col_y + Inches(0.7),
             col_w - Inches(0.3), box_h - Inches(0.7),
             "", 11, DARK)
for text in [
    "Lab 1: Spatial Data & CRS",
    "  Load, inspect & reproject data",
    "  Python: GeoPandas, PyProj",
    "",
    "Lab 2: Vector Analysis",
    "  Buffers, overlays, spatial joins",
    "  Python: Shapely, GeoPandas",
    "",
    "Lab 3: Raster Analysis",
    "  DEMs, slope, hillshade, zonal stats",
    "  Python: Rasterio, NumPy",
    "",
    "Lab 4: QGIS Map Production",
    "  Professional cartographic output",
    "",
    "Lab 5: Surveying to GIS",
    "  Field data -> digital workflow",
]:
    p = tf.add_paragraph()
    p.space_before = Pt(2)
    run = p.add_run()
    run.text = text
    run.font.size = Pt(12)
    run.font.color.rgb = DARK if not text.startswith("  ") else GREY
    run.font.bold = text.startswith("Lab ")

# Column 3 - Assessment
rect(sld, col_x[2], col_y, col_w, Inches(0.55), ORANGE)
textbox(sld, col_x[2], col_y, col_w, Inches(0.55),
        "Assessment", 16, WHITE, bold=True, align=PP_ALIGN.CENTER,
        anchor=MSO_ANCHOR.MIDDLE)
tf = textbox(sld, col_x[2] + Inches(0.15), col_y + Inches(0.7),
             col_w - Inches(0.3), box_h - Inches(0.7),
             "", 11, DARK)
for text in [
    "Formative quizzes",
    "  Week 3: 10 MCQ (L1-L4)",
    "  Week 6: 25 MCQ (all lectures)",
    "  Self-marking HTML format",
    "",
    "Question bank",
    "  200+ questions in CSV",
    "  Tagged by lecture & difficulty",
    "",
    "Lab submissions",
    "  Jupyter notebook submissions",
    "  Rubric-based marking",
    "",
    "Final assessment",
    "  Comprehensive exam covering",
    "  all lectures and lab skills",
]:
    p = tf.add_paragraph()
    p.space_before = Pt(2)
    run = p.add_run()
    run.text = text
    run.font.size = Pt(12)
    run.font.color.rgb = DARK if not text.startswith("  ") else GREY
    run.font.bold = text in ["Formative quizzes", "Question bank", "Lab submissions", "Final assessment"]

footer(sld)


# ══════════════════════════════════════════════════════════════════════════
#  SLIDE 4 — Lecture Content Overview
# ══════════════════════════════════════════════════════════════════════════
sld = blank()
rect(sld, 0, 0, W, Inches(0.1), BLUE)
rect(sld, 0, Inches(0.1), W, Inches(0.04), CYAN)

textbox(sld, Inches(0.8), Inches(0.4), Inches(11.5), Inches(0.8),
        "Lecture Topics", 32, BLUE, bold=True)
rect(sld, Inches(0.8), Inches(1.1), Inches(5.0), Inches(0.04), CYAN)

lectures = [
    ("L1", "Why Location Matters", "Tobler's law, spatial thinking, GIS in NZ engineering"),
    ("L2", "Data Quality, Ethics & Professional Practice", "Five quality dimensions, MAUP, Te Mana Raraunga"),
    ("L3", "Spatial Data Models", "Vector vs. raster, features, attributes, geometry types"),
    ("L4", "CRS & Projections", "Datums, NZGD2000, NZTM2000, coordinate transformations"),
    ("L5", "Spatial Relationships", "Topological predicates, DE-9IM, spatial queries"),
    ("L6", "Vector Analysis", "Buffers, overlay, dissolve, spatial joins, proximity"),
    ("L7", "Cartography Essentials", "Visual variables, classification, ColorBrewer, map design"),
    ("L8", "Raster Analysis", "DEM processing, slope, aspect, hillshade, reclassify"),
    ("L9", "Hydrological Analysis", "Flow direction, accumulation, watershed delineation"),
    ("L10", "Risk Assessment", "Multi-criteria evaluation, weighted overlay, suitability"),
    ("L11", "Surveying to GIS", "Field data capture, total station to digital workflow"),
    ("L12", "Future GIS & Stats Bridge", "Spatial statistics, machine learning, industry trends"),
]

left_x = Inches(0.8)
right_x = Inches(6.8)
start_y = Inches(1.4)
row_h = Inches(0.42)

for i, (num, title, desc) in enumerate(lectures):
    col = 0 if i < 6 else 1
    row = i if i < 6 else i - 6
    x = left_x if col == 0 else right_x
    y = start_y + row * (row_h + Inches(0.12))

    badge_w = Inches(0.55)
    rect(sld, x, y, badge_w, row_h, BLUE)
    tb = sld.shapes.add_textbox(x, y, badge_w, row_h)
    tf = tb.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = num
    run.font.size = Pt(11)
    run.font.color.rgb = WHITE
    run.font.bold = True

    tb2 = sld.shapes.add_textbox(x + badge_w + Inches(0.1), y,
                                  Inches(5.0), Inches(0.22))
    tf2 = tb2.text_frame
    tf2.word_wrap = True
    p2 = tf2.paragraphs[0]
    run2 = p2.add_run()
    run2.text = title
    run2.font.size = Pt(13)
    run2.font.color.rgb = DARK
    run2.font.bold = True

    tb3 = sld.shapes.add_textbox(x + badge_w + Inches(0.1), y + Inches(0.2),
                                  Inches(5.0), Inches(0.22))
    tf3 = tb3.text_frame
    tf3.word_wrap = True
    p3 = tf3.paragraphs[0]
    run3 = p3.add_run()
    run3.text = desc
    run3.font.size = Pt(10)
    run3.font.color.rgb = GREY
    run3.font.italic = True

footer(sld)


# ══════════════════════════════════════════════════════════════════════════
#  SLIDE 5 — Tutorial / Lab Detail
# ══════════════════════════════════════════════════════════════════════════
sld = blank()
rect(sld, 0, 0, W, Inches(0.1), BLUE)
rect(sld, 0, Inches(0.1), W, Inches(0.04), CYAN)

textbox(sld, Inches(0.8), Inches(0.4), Inches(11.5), Inches(0.8),
        "Tutorials & Interactive Resources", 32, BLUE, bold=True)
rect(sld, Inches(0.8), Inches(1.1), Inches(5.0), Inches(0.04), CYAN)

textbox(sld, Inches(0.8), Inches(1.4), Inches(5.5), Inches(0.5),
        "Hands-on Labs (Jupyter Notebooks)", 18, BLUE, bold=True)
tf = textbox(sld, Inches(0.8), Inches(1.9), Inches(5.5), Inches(4.8),
             "", 14, DARK)
add_bullets(tf, [
    (0, "Lab 1 — Spatial Data & CRS"),
    (1, "Load shapefiles/GeoJSON, inspect geometry, reproject between NZGD2000 and NZTM2000"),
    (0, "Lab 2 — Vector Analysis"),
    (1, "Buffer zones around infrastructure, overlay analysis, spatial joins for hazard assessment"),
    (0, "Lab 3 — Raster Analysis"),
    (1, "DEM-derived slope/aspect, hillshade visualisation, zonal statistics for catchments"),
    (0, "Lab 4 — QGIS Map Production"),
    (1, "Professional map layout: legend, scale bar, inset map, classification, export to PDF"),
    (0, "Lab 5 — Surveying to GIS"),
    (1, "Import total station data, coordinate conversion, create survey-grade GIS layers"),
], size=14, indent_size=12)

textbox(sld, Inches(7.0), Inches(1.4), Inches(5.5), Inches(0.5),
        "Interactive Demos (browser-based)", 18, BLUE, bold=True)
tf = textbox(sld, Inches(7.0), Inches(1.9), Inches(5.5), Inches(4.8),
             "", 14, DARK)
add_bullets(tf, [
    (0, "10 self-contained HTML demos"),
    (1, "No installation required — open in any browser"),
    (1, "Built with Plotly.js for interactive visualisation"),
    (0, "One demo per lecture, including:"),
    (1, "Positional error simulation"),
    (1, "CRS projection distortion explorer"),
    (1, "Spatial predicate visualiser (DE-9IM)"),
    (1, "Buffer analysis tool"),
    (1, "Classification method comparison"),
    (1, "Hillshade angle explorer"),
    (1, "Flow accumulation simulation"),
    (1, "Multi-criteria weight explorer"),
], size=14, indent_size=12)

footer(sld)


# ══════════════════════════════════════════════════════════════════════════
#  SLIDE 6 — Summary
# ══════════════════════════════════════════════════════════════════════════
sld = blank()
rect(sld, 0, 0, W, Inches(0.1), BLUE)
rect(sld, 0, Inches(0.1), W, Inches(0.04), CYAN)

textbox(sld, Inches(0.8), Inches(0.4), Inches(11.5), Inches(0.8),
        "Summary", 32, BLUE, bold=True)
rect(sld, Inches(0.8), Inches(1.1), Inches(5.0), Inches(0.04), CYAN)

box_y = Inches(1.4)
items = [
    ("Engineering-first", "Every example, dataset, and assessment is rooted in NZ civil engineering — not generic geography"),
    ("Professional skills", "Data quality, ethical practice, Te Mana Raraunga, and defensible map production woven throughout"),
    ("Coding + software", "Python (GeoPandas, Rasterio, Shapely) for analysis, QGIS for cartographic output"),
    ("Scaffolded progression", "12 lectures build from spatial thinking to multi-criteria risk assessment over 6 weeks"),
    ("Rich resources", "10 interactive demos, 5 hands-on labs, 200+ question bank, formative quizzes, instructor guide"),
]

for i, (heading, desc) in enumerate(items):
    y = box_y + i * Inches(0.95)
    rect(sld, Inches(0.8), y, Inches(11.5), Inches(0.82), LIGHT_BG)
    rect(sld, Inches(0.8), y, Inches(0.08), Inches(0.82), CYAN)

    textbox(sld, Inches(1.1), y + Inches(0.06), Inches(11.0), Inches(0.32),
            heading, 15, BLUE, bold=True)
    textbox(sld, Inches(1.1), y + Inches(0.38), Inches(11.0), Inches(0.40),
            desc, 13, GREY)

textbox(sld, Inches(0.8), Inches(6.4), Inches(11.5), Inches(0.5),
        "Questions / Discussion?", 20, DARK, bold=True, align=PP_ALIGN.CENTER)

footer(sld)


# ── Save ───────────────────────────────────────────────────────────────────
OUT = "ENCN205_Course_Pitch.pptx"
prs.save(OUT)
print(f"Saved: {OUT} ({len(prs.slides)} slides)")
