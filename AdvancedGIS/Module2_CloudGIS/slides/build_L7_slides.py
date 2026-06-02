"""
Build Lecture 7: Spatial Databases & PostGIS
Advanced GIS Module — Cloud GIS & Spatial Pipelines (400/600-level)

Generates:
  - Figures as PNG in slides/figures/L7_*.png
  - PowerPoint: slides/L7_Spatial_Databases_PostGIS.pptx (~20 slides)

Prerequisites: Module 1 complete, Lectures 5-6 (Cloud GIS, GEE).
"""

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch, Polygon as MplPoly
import numpy as np
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
import os

# ════════════════════════════════════════════════════════════════════════════
# STYLE CONSTANTS
# ════════════════════════════════════════════════════════════════════════════

BLUE = "#0f3460"
RED = "#dc3545"
TEAL = "#00b4d8"
LIGHT = "#e8f0fe"
DARK = "#1a1a2e"
WHITE = "#ffffff"
GREY = "#f5f7fa"

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
FIG_DIR = os.path.join(SCRIPT_DIR, "figures")
os.makedirs(FIG_DIR, exist_ok=True)


# ════════════════════════════════════════════════════════════════════════════
# PART 1: GENERATE FIGURES
# ════════════════════════════════════════════════════════════════════════════

def fig_file_vs_db():
    """Comparison diagram: file-based GIS vs spatial database."""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12, 6))

    # --- Left panel: File-based workflow ---
    ax1.set_xlim(0, 10)
    ax1.set_ylim(0, 10)
    ax1.axis("off")
    ax1.set_title("File-Based GIS", fontsize=14, fontweight="bold", color=RED, pad=10)

    file_items = [
        (5, 8.5, "roads.shp\n+ .shx + .dbf + .prj", "#ffcccc"),
        (5, 6.5, "buildings.geojson\n(400 MB)", "#ffcccc"),
        (5, 4.5, "parcels.gpkg\n(1.2 GB)", "#ffcccc"),
        (5, 2.5, "flood_zones.shp\n+ .shx + .dbf + .prj", "#ffcccc"),
    ]
    for x, y, text, color in file_items:
        box = FancyBboxPatch((1.0, y - 0.6), 8.0, 1.2, boxstyle="round,pad=0.1",
                             facecolor=color, edgecolor="#ff9999", linewidth=1.5)
        ax1.add_patch(box)
        ax1.text(x, y, text, ha="center", va="center", fontsize=10, color="#666666",
                 fontfamily="monospace")

    problems = [
        "No concurrent access",
        "No spatial indexing (slow queries)",
        "Duplicated data across projects",
        "No query language",
    ]
    for i, p in enumerate(problems):
        ax1.text(5, 0.8 - i * 0.3, f"  {p}", ha="center", fontsize=8,
                 color=RED, fontstyle="italic")

    # --- Right panel: Spatial database ---
    ax2.set_xlim(0, 10)
    ax2.set_ylim(0, 10)
    ax2.axis("off")
    ax2.set_title("Spatial Database (PostGIS)", fontsize=14, fontweight="bold",
                  color="#28a745", pad=10)

    # Database cylinder
    from matplotlib.patches import Ellipse
    db_body = FancyBboxPatch((2.0, 2.0), 6.0, 5.5, boxstyle="round,pad=0.2",
                             facecolor="#e8f8e8", edgecolor="#66cc66", linewidth=2)
    ax2.add_patch(db_body)
    db_top = Ellipse((5, 7.5), 6.0, 1.2, facecolor="#cceecc", edgecolor="#66cc66",
                     linewidth=2)
    ax2.add_patch(db_top)
    ax2.text(5, 7.5, "PostgreSQL + PostGIS", ha="center", va="center",
             fontsize=12, fontweight="bold", color="#2d5016")

    tables = ["roads", "buildings", "parcels", "flood_zones"]
    for i, t in enumerate(tables):
        y = 6.2 - i * 1.0
        ax2.text(5, y, f"  {t}", ha="center", fontsize=11, color="#333333",
                 fontfamily="monospace")

    benefits = [
        "Concurrent multi-user access",
        "Spatial indexes (GiST) = fast queries",
        "Single source of truth",
        "Full SQL query language",
    ]
    for i, b in enumerate(benefits):
        ax2.text(5, 0.8 - i * 0.3, f"  {b}", ha="center", fontsize=8,
                 color="#28a745", fontstyle="italic")

    # VS divider
    fig.text(0.5, 0.5, "vs", ha="center", va="center", fontsize=28, fontweight="bold",
             color="#cccccc", transform=fig.transFigure)

    fig.suptitle("File-Based GIS vs Spatial Database", fontsize=16,
                 fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L7_file_vs_db.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_postgis_architecture():
    """PostgreSQL + PostGIS architecture stack diagram."""
    fig, ax = plt.subplots(figsize=(10, 7))
    ax.set_xlim(0, 12)
    ax.set_ylim(0, 9)
    ax.axis("off")

    # Stack layers (bottom to top)
    layers = [
        (1.0, 0.5, 10.0, 1.2, "Operating System (Linux / Windows / macOS)",
         "#dddddd", "#999999", 11),
        (1.0, 2.0, 10.0, 1.2, "PostgreSQL (Relational Database Engine)",
         "#336791", "#ffffff", 12),
        (1.0, 3.5, 4.5, 1.2, "PostGIS Extension\n(Spatial Types + Functions)",
         "#00b4d8", "#ffffff", 11),
        (6.5, 3.5, 4.5, 1.2, "Other Extensions\n(pg_trgm, hstore, ...)",
         "#aaaaaa", "#ffffff", 10),
        (1.0, 5.0, 10.0, 1.2, "Spatial SQL Interface\n(ST_Contains, ST_Buffer, ST_Intersects, ...)",
         "#0f3460", "#ffffff", 11),
        (1.0, 6.5, 4.5, 1.2, "Python / SQLAlchemy\ngeopandas.read_postgis()",
         "#f0c040", "#333333", 10),
        (6.5, 6.5, 4.5, 1.2, "QGIS / pgAdmin\n(Desktop clients)",
         "#93b023", "#ffffff", 10),
    ]

    for x, y, w, h, text, facecolor, textcolor, fsize in layers:
        box = FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.1",
                             facecolor=facecolor, edgecolor="white", linewidth=2)
        ax.add_patch(box)
        ax.text(x + w / 2, y + h / 2, text, ha="center", va="center",
                fontsize=fsize, fontweight="bold", color=textcolor)

    # Arrows connecting layers
    arrow_style = dict(arrowstyle="-|>", color="#cccccc", lw=1.5)
    for y_from, y_to in [(1.7, 2.0), (3.2, 3.5), (4.7, 5.0), (6.2, 6.5)]:
        ax.annotate("", xy=(6, y_to), xytext=(6, y_from),
                    arrowprops=arrow_style)

    # Labels
    ax.text(0.3, 7.1, "CLIENTS", fontsize=8, color="#999999", fontstyle="italic",
            rotation=90, va="center")
    ax.text(0.3, 5.6, "SQL", fontsize=8, color="#999999", fontstyle="italic",
            rotation=90, va="center")
    ax.text(0.3, 3.2, "EXTENSIONS", fontsize=8, color="#999999", fontstyle="italic",
            rotation=90, va="center")
    ax.text(0.3, 2.6, "ENGINE", fontsize=8, color="#999999", fontstyle="italic",
            rotation=90, va="center")

    ax.set_title("PostgreSQL + PostGIS Architecture", fontsize=16,
                 fontweight="bold", color=BLUE, pad=15)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L7_postgis_architecture.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_spatial_sql():
    """Visual examples of ST_Contains, ST_Intersects, ST_Buffer."""
    fig, axes = plt.subplots(1, 3, figsize=(14, 5))

    # --- ST_Contains ---
    ax = axes[0]
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.set_aspect("equal")
    ax.set_title("ST_Contains(A, B)", fontsize=13, fontweight="bold", color=BLUE)

    # Polygon A
    poly_a = MplPoly([(1, 1), (9, 1), (9, 9), (1, 9)], closed=True,
                     facecolor="#e8f0fe", edgecolor=BLUE, linewidth=2, alpha=0.6)
    ax.add_patch(poly_a)
    ax.text(2, 8.2, "A (polygon)", fontsize=10, color=BLUE, fontweight="bold")

    # Point B inside
    ax.scatter([5], [5], c="#28a745", s=120, zorder=5, edgecolors="black", linewidths=1)
    ax.text(5.5, 5, "B (point)", fontsize=10, color="#28a745", fontweight="bold")

    # Result
    ax.text(5, 0.3, "Returns TRUE", fontsize=11, ha="center",
            color="#28a745", fontweight="bold")
    ax.axis("off")

    # --- ST_Intersects ---
    ax = axes[1]
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.set_aspect("equal")
    ax.set_title("ST_Intersects(A, B)", fontsize=13, fontweight="bold", color=BLUE)

    poly1 = MplPoly([(1, 2), (6, 2), (6, 8), (1, 8)], closed=True,
                    facecolor="#e8f0fe", edgecolor=BLUE, linewidth=2, alpha=0.6)
    poly2 = MplPoly([(4, 3), (9, 3), (9, 9), (4, 9)], closed=True,
                    facecolor="#ffe8e8", edgecolor=RED, linewidth=2, alpha=0.5)
    ax.add_patch(poly1)
    ax.add_patch(poly2)

    # Highlight intersection
    inter = MplPoly([(4, 3), (6, 3), (6, 8), (4, 8)], closed=True,
                    facecolor="#ff0", edgecolor="orange", linewidth=2, alpha=0.4)
    ax.add_patch(inter)

    ax.text(2, 8.5, "A", fontsize=11, color=BLUE, fontweight="bold")
    ax.text(8, 9.3, "B", fontsize=11, color=RED, fontweight="bold")
    ax.text(5, 5.5, "overlap", fontsize=9, ha="center", color="orange", fontweight="bold")
    ax.text(5, 0.3, "Returns TRUE", fontsize=11, ha="center",
            color="#28a745", fontweight="bold")
    ax.axis("off")

    # --- ST_Buffer ---
    ax = axes[2]
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.set_aspect("equal")
    ax.set_title("ST_Buffer(geom, distance)", fontsize=13, fontweight="bold", color=BLUE)

    # Original point
    ax.scatter([5], [5], c=TEAL, s=100, zorder=5, edgecolors="black", linewidths=1)

    # Buffer circle
    circle = plt.Circle((5, 5), 3, facecolor="#e8f0fe", edgecolor=TEAL,
                        linewidth=2, alpha=0.4, linestyle="--")
    ax.add_patch(circle)

    # Distance annotation
    ax.annotate("", xy=(8, 5), xytext=(5, 5),
                arrowprops=dict(arrowstyle="<->", color=RED, lw=1.5))
    ax.text(6.5, 5.4, "distance", fontsize=10, color=RED, fontweight="bold")
    ax.text(5, 4.2, "original", fontsize=9, ha="center", color=DARK)
    ax.text(5, 0.3, "Returns polygon", fontsize=11, ha="center",
            color=TEAL, fontweight="bold")
    ax.axis("off")

    fig.suptitle("Common Spatial SQL Functions (Visual)", fontsize=16,
                 fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L7_spatial_sql.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_spatial_index():
    """GiST R-tree bounding box diagram."""
    fig, ax = plt.subplots(figsize=(10, 7))
    ax.set_xlim(0, 12)
    ax.set_ylim(0, 9)
    ax.set_aspect("equal")
    ax.axis("off")

    # Draw some irregular polygons (geometries)
    np.random.seed(42)
    polys = [
        [(1, 1), (3, 1.5), (2.5, 3), (1.2, 2.8)],
        [(4, 0.5), (6, 0.8), (5.8, 2.5), (4.2, 2.2)],
        [(7, 1), (9, 0.5), (9.5, 2.5), (7.5, 3)],
        [(1.5, 4), (3.5, 3.5), (4, 5.5), (2, 6)],
        [(5, 3.5), (7.5, 4), (7, 6), (5.5, 5.5)],
        [(8, 4), (10.5, 3.5), (11, 5.5), (8.5, 6)],
    ]

    colors = ["#00b4d8", "#0f3460", "#dc3545", "#28a745", "#f0c040", "#6c757d"]

    for i, (poly, color) in enumerate(zip(polys, colors)):
        p = MplPoly(poly, closed=True, facecolor=color, alpha=0.4,
                    edgecolor=color, linewidth=2)
        ax.add_patch(p)

        # Draw bounding box
        xs = [pt[0] for pt in poly]
        ys = [pt[1] for pt in poly]
        bbox = MplPoly([
            (min(xs), min(ys)), (max(xs), min(ys)),
            (max(xs), max(ys)), (min(xs), max(ys))
        ], closed=True, facecolor="none", edgecolor=color,
           linewidth=1.5, linestyle="--", alpha=0.8)
        ax.add_patch(bbox)

    # Annotations
    ax.text(6, 8.2, "GiST Spatial Index: R-Tree Bounding Boxes", fontsize=14,
            ha="center", fontweight="bold", color=BLUE)
    ax.text(6, 7.5,
            "Each geometry is wrapped in an axis-aligned bounding box (dashed).\n"
            "The index searches bounding boxes first (fast), then checks exact geometry (slow).",
            fontsize=10, ha="center", color="#555555")

    # Step labels
    ax.text(6, 6.7, "Step 1: Index filters by bounding box overlap (milliseconds)",
            fontsize=10, ha="center", color=TEAL, fontweight="bold")
    ax.text(6, 6.2, "Step 2: Exact geometry test on candidates only",
            fontsize=10, ha="center", color=RED, fontweight="bold")

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L7_spatial_index.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


# Generate all figures
print("Generating figures...")
fig_file_vs_db()
print("  L7_file_vs_db.png")
fig_postgis_architecture()
print("  L7_postgis_architecture.png")
fig_spatial_sql()
print("  L7_spatial_sql.png")
fig_spatial_index()
print("  L7_spatial_index.png")
print("All figures generated.\n")


# ════════════════════════════════════════════════════════════════════════════
# PART 2: BUILD POWERPOINT
# ════════════════════════════════════════════════════════════════════════════

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

SLIDE_W = prs.slide_width
SLIDE_H = prs.slide_height


# -- Helper functions (same pattern as L1-L4) ─────────────────────────────

def add_slide(layout_idx=6):
    """Add a blank slide."""
    return prs.slides.add_slide(prs.slide_layouts[layout_idx])


def add_bg(slide, color_hex):
    """Set solid background color."""
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor.from_string(color_hex.lstrip("#"))


def add_textbox(slide, left, top, width, height, text, font_size=18,
                bold=False, color="#1a1a2e", alignment=PP_ALIGN.LEFT, font_name="Calibri"):
    """Add a text box."""
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = RGBColor.from_string(color.lstrip("#"))
    p.font.name = font_name
    p.alignment = alignment
    return tf


def add_rich_textbox(slide, left, top, width, height):
    """Add empty textbox, return text_frame for manual paragraph building."""
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = txBox.text_frame
    tf.word_wrap = True
    return tf


def add_para(tf, text, font_size=18, bold=False, color="#1a1a2e", bullet=False,
             space_after=6, font_name="Calibri"):
    """Add paragraph to existing text_frame."""
    if tf.paragraphs[0].text == "" and len(tf.paragraphs) == 1:
        p = tf.paragraphs[0]
    else:
        p = tf.add_paragraph()
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = RGBColor.from_string(color.lstrip("#"))
    p.font.name = font_name
    p.space_after = Pt(space_after)
    if bullet:
        p.level = 0
    return p


def add_code_textbox(slide, left, top, width, height, code_text, font_size=13):
    """Add a code block with monospace font and light grey background."""
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = txBox.text_frame
    tf.word_wrap = True

    fill = txBox.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor.from_string(GREY.lstrip("#"))

    lines = code_text.strip().split("\n")
    for i, line in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = line
        p.font.size = Pt(font_size)
        p.font.bold = False
        p.font.color.rgb = RGBColor.from_string(DARK.lstrip("#"))
        p.font.name = "Consolas"
        p.space_after = Pt(2)

    return tf


def add_image(slide, img_path, left, top, width=None, height=None):
    """Add image to slide."""
    kwargs = {}
    if width:
        kwargs["width"] = Inches(width)
    if height:
        kwargs["height"] = Inches(height)
    slide.shapes.add_picture(img_path, Inches(left), Inches(top), **kwargs)


def add_notes(slide, text):
    """Add speaker notes to a slide."""
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = text


def add_title_bar(slide, title_text, subtitle_text=None):
    """Add a dark blue title bar at the top of a content slide."""
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE.RECTANGLE
        Inches(0), Inches(0), SLIDE_W, Inches(1.1)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(BLUE.lstrip("#"))
    shape.line.fill.background()

    add_textbox(slide, 0.8, 0.15, 11.5, 0.7, title_text,
                font_size=28, bold=True, color=WHITE)
    if subtitle_text:
        add_textbox(slide, 0.8, 0.7, 11.5, 0.4, subtitle_text,
                    font_size=14, color="#aabbc8")


# ════════════════════════════════════════════════════════════════════════════
# SLIDES
# ════════════════════════════════════════════════════════════════════════════

# -- Slide 1: Title ──────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 0.8, 11.5, 0.8, "ADVANCED GIS MODULE", font_size=20, bold=True,
            color="#aabbc8", alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 1.6, 11.5, 1.2, "Cloud GIS & Spatial Pipelines", font_size=44, bold=True,
            color=WHITE, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 3.2, 11.5, 1.0, "L7 — Spatial Databases & PostGIS",
            font_size=28, color=TEAL, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 5.0, 11.5, 0.5,
            "University of Canterbury  |  Te Whare Wānanga o Waitaha",
            font_size=14, color="#667788")
add_textbox(sl, 0.8, 5.6, 11.5, 0.5,
            "400/600-level  |  Prerequisites: Module 1, Lectures 5-6",
            font_size=14, color="#667788")
add_notes(sl,
    "Welcome to Lecture 7 on Spatial Databases.\n"
    "- We have covered cloud GIS platforms and Google Earth Engine.\n"
    "- Now we turn to the data layer: how do you store, query, and manage\n"
    "  large spatial datasets efficiently?\n"
    "- The answer: spatial databases, specifically PostgreSQL + PostGIS.\n"
    "- Today: why databases beat files at scale, PostGIS architecture,\n"
    "  spatial SQL, indexing, and connecting from Python.")


# -- Slide 2: Learning Objectives ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Learning Objectives")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.0)
add_para(tf, "By the end of this lecture, you will be able to:", font_size=20, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1.  Evaluate the advantages of spatial databases over file-based GIS for large-scale "
             "spatial data management (concurrent access, indexing, querying)",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2.  Describe the PostgreSQL/PostGIS architecture and distinguish between geometry "
             "and geography data types",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3.  Write spatial SQL queries using PostGIS functions (ST_Contains, ST_Intersects, "
             "ST_Buffer, ST_Distance, ST_Area, ST_Within) to answer spatial questions",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "4.  Connect to a spatial database from Python using SQLAlchemy and geopandas "
             "to run spatial queries and retrieve GeoDataFrames",
         font_size=18, color="#555555")
add_notes(sl,
    "Four objectives aligned with Bloom's taxonomy:\n"
    "1. Evaluate (L5) — why databases over files.\n"
    "2. Describe (L2) — architecture and data types.\n"
    "3. Write/Apply (L3) — spatial SQL queries.\n"
    "4. Connect/Apply (L3) — Python integration.\n"
    "The lab uses SpatiaLite as a lightweight PostGIS substitute.")


# -- Slide 3: Why databases? (with figure) ───────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Why Databases Instead of Files?")
add_image(sl, os.path.join(FIG_DIR, "L7_file_vs_db.png"), 0.8, 1.3, width=11.5)
add_notes(sl,
    "The core argument: files do not scale.\n"
    "- Shapefiles: 2 GB limit, no concurrent access, 4+ files per dataset.\n"
    "- GeoPackage: better, but still file-locked during writes.\n"
    "- A database gives you: multi-user access, spatial indexing, SQL queries,\n"
    "  data integrity constraints, backups, replication.\n"
    "- Real-world example: LINZ manages 50+ million parcels in PostGIS,\n"
    "  not in a folder full of shapefiles.\n"
    "- Ask students: 'What happens when two colleagues edit the same shapefile?'")


# -- Slide 4: When to use a database ─────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "When Do You Need a Spatial Database?")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Use files when:", font_size=20, bold=True, color="#28a745")
add_para(tf, "", font_size=6)
add_para(tf, "Small data (< 100 MB)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Single user / single project", font_size=16, color="#555555", bullet=True)
add_para(tf, "Simple read-once workflows", font_size=16, color="#555555", bullet=True)
add_para(tf, "Sharing with non-technical users", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "GeoPackage is the best file format.", font_size=14, color="#888888")

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "Use a database when:", font_size=20, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_para(tf2, "Large data (> 1 GB, millions of features)", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Multiple users / applications", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Complex spatial queries", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Data must persist and be updated", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Integration with web services", font_size=16, color="#555555", bullet=True)
add_para(tf2, "", font_size=10)
add_para(tf2, "PostGIS is the gold standard.", font_size=14, color="#888888")

add_notes(sl,
    "This slide helps students judge when to reach for a database.\n"
    "- Most student projects: files are fine.\n"
    "- Professional/research at scale: database.\n"
    "- The threshold is not just data size — it is also about access patterns.\n"
    "- If you need to answer ad-hoc spatial questions ('which buildings are in flood zones?'),\n"
    "  a database with spatial SQL is vastly faster than loading everything into Python.")


# -- Slide 5: PostgreSQL/PostGIS architecture (with figure) ──────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "PostgreSQL + PostGIS Architecture")
add_image(sl, os.path.join(FIG_DIR, "L7_postgis_architecture.png"), 1.0, 1.3, width=10.5)
add_notes(sl,
    "Walk through the stack:\n"
    "- PostgreSQL: the relational database engine. ACID-compliant, mature, free.\n"
    "- PostGIS: an EXTENSION that adds spatial data types and functions.\n"
    "  It is not a separate product — it plugs into PostgreSQL.\n"
    "- CREATE EXTENSION postgis; — one command enables it.\n"
    "- Spatial SQL: ST_* functions are the query interface.\n"
    "- Clients: Python (sqlalchemy/psycopg2), QGIS, pgAdmin.\n"
    "- Key point: PostGIS uses the same SQL you already know from ENCN205,\n"
    "  but with spatial functions added.")


# -- Slide 6: Spatial data types ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Spatial Data Types: Geometry vs Geography")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "GEOMETRY", font_size=22, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Flat Cartesian plane (projected CRS)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Distances in CRS units (metres, feet)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Faster computation", font_size=16, color="#555555", bullet=True)
add_para(tf, "All PostGIS functions supported", font_size=16, color="#555555", bullet=True)
add_para(tf, "Best for: local/regional analysis (NZ)", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "SRID 2193 (NZTM) — metres", font_size=14, color="#888888",
         font_name="Consolas")

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "GEOGRAPHY", font_size=22, bold=True, color=TEAL)
add_para(tf2, "", font_size=6)
add_para(tf2, "Spherical coordinates (lon/lat)", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Distances in metres (geodesic)", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Slower but globally accurate", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Fewer functions supported", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Best for: global datasets, routing", font_size=16, color="#555555", bullet=True)
add_para(tf2, "", font_size=8)
add_para(tf2, "SRID 4326 (WGS84) — degrees", font_size=14, color="#888888",
         font_name="Consolas")

code = (
    '-- Create table with geometry column\n'
    'CREATE TABLE buildings (\n'
    '    id SERIAL PRIMARY KEY,\n'
    '    name TEXT,\n'
    '    geom GEOMETRY(Polygon, 2193)\n'
    ');\n'
    '\n'
    '-- Or with geography column\n'
    'CREATE TABLE airports (\n'
    '    code CHAR(3) PRIMARY KEY,\n'
    '    name TEXT,\n'
    '    geog GEOGRAPHY(Point, 4326)\n'
    ');'
)
add_code_textbox(sl, 0.8, 5.3, 11.5, 2.0, code, font_size=11)
add_notes(sl,
    "Two key data types in PostGIS:\n"
    "- GEOMETRY: flat plane maths. Fast, full function support, but you must choose a projection.\n"
    "  For NZ work, SRID 2193 (NZTM) is standard.\n"
    "- GEOGRAPHY: spherical maths. Automatically handles curvature, distances in metres.\n"
    "  Fewer functions, slower, but globally correct.\n"
    "- Rule of thumb: use GEOMETRY for regional analysis (Canterbury), GEOGRAPHY for global.\n"
    "- The CREATE TABLE syntax shows how to specify the type, geometry kind, and SRID.")


# -- Slide 7: Core spatial SQL functions ─────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Core Spatial SQL Functions")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.8, 5.5)
add_para(tf, "Relationship Tests (return boolean)", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "ST_Contains(A, B) — is B entirely inside A?", font_size=15, color="#555555", bullet=True)
add_para(tf, "ST_Within(A, B) — is A entirely inside B?", font_size=15, color="#555555", bullet=True)
add_para(tf, "ST_Intersects(A, B) — do A and B share any space?", font_size=15, color="#555555", bullet=True)
add_para(tf, "ST_Crosses(A, B) — does A cross B? (line/polygon)", font_size=15, color="#555555", bullet=True)
add_para(tf, "ST_Touches(A, B) — do boundaries touch?", font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Measurements (return number)", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "ST_Distance(A, B) — minimum distance between A and B", font_size=15, color="#555555", bullet=True)
add_para(tf, "ST_Area(geom) — polygon area", font_size=15, color="#555555", bullet=True)
add_para(tf, "ST_Length(geom) — line length", font_size=15, color="#555555", bullet=True)
add_para(tf, "ST_Perimeter(geom) — polygon perimeter", font_size=15, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "Constructors (return geometry)", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=4)
add_para(tf2, "ST_Buffer(geom, dist) — expand/shrink geometry", font_size=15, color="#555555", bullet=True)
add_para(tf2, "ST_Intersection(A, B) — geometry of overlap", font_size=15, color="#555555", bullet=True)
add_para(tf2, "ST_Union(A, B) — merge geometries", font_size=15, color="#555555", bullet=True)
add_para(tf2, "ST_Centroid(geom) — centre point", font_size=15, color="#555555", bullet=True)
add_para(tf2, "ST_Envelope(geom) — bounding box", font_size=15, color="#555555", bullet=True)
add_para(tf2, "", font_size=8)
add_para(tf2, "All follow the pattern:", font_size=16, bold=True, color=DARK)
add_para(tf2, "ST_FunctionName(geometry, ...)", font_size=15, color=TEAL, font_name="Consolas")
add_para(tf2, "", font_size=6)
add_para(tf2, "ST = Spatial Type (OGC standard naming)", font_size=13, color="#888888")

add_notes(sl,
    "This is the reference slide — students should bookmark it.\n"
    "- Three categories: tests (boolean), measurements (numbers), constructors (new geometry).\n"
    "- All functions start with ST_ (Spatial Type) — OGC naming convention.\n"
    "- ST_Contains vs ST_Within: they are inverses. ST_Contains(A,B) = ST_Within(B,A).\n"
    "- ST_Intersects is the most commonly used — returns TRUE if geometries share any space.\n"
    "- ST_Buffer is the most commonly used constructor — 'find everything within X metres'.\n"
    "- All measurements use CRS units. If SRID=2193, distance is in metres.")


# -- Slide 8: Spatial SQL visual examples (with figure) ──────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Spatial SQL: Visual Examples")
add_image(sl, os.path.join(FIG_DIR, "L7_spatial_sql.png"), 0.8, 1.3, width=11.5)
add_notes(sl,
    "Walk through each panel:\n"
    "- ST_Contains: the polygon contains the point. Returns TRUE.\n"
    "  Use case: 'Which district contains this earthquake epicentre?'\n"
    "- ST_Intersects: two polygons overlap. Returns TRUE.\n"
    "  Use case: 'Which parcels intersect the flood zone?'\n"
    "- ST_Buffer: creates a circle (or polygon envelope) around a geometry.\n"
    "  Use case: 'Find all buildings within 500m of a river.'")


# -- Slide 9: Spatial SQL examples — real queries ────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Spatial SQL in Action: Canterbury Queries")

code1 = (
    '-- Buildings within a flood zone\n'
    'SELECT b.id, b.address, b.geom\n'
    'FROM buildings b\n'
    'JOIN flood_zones f\n'
    '  ON ST_Contains(f.geom, b.geom)\n'
    'WHERE f.zone_name = \'Canterbury Avon\';'
)
add_code_textbox(sl, 0.8, 1.4, 5.5, 2.5, code1, font_size=12)

code2 = (
    '-- All buildings within 500m of a river\n'
    'SELECT b.id, b.address,\n'
    '       ST_Distance(b.geom, r.geom) AS dist_m\n'
    'FROM buildings b, rivers r\n'
    'WHERE r.name = \'Avon River\'\n'
    '  AND ST_DWithin(b.geom, r.geom, 500);'
)
add_code_textbox(sl, 7.0, 1.4, 5.5, 2.5, code2, font_size=12)

code3 = (
    '-- Area of each district in square kilometres\n'
    'SELECT name,\n'
    '       ST_Area(geom) / 1e6 AS area_km2\n'
    'FROM districts\n'
    'ORDER BY area_km2 DESC;'
)
add_code_textbox(sl, 0.8, 4.4, 5.5, 2.2, code3, font_size=12)

code4 = (
    '-- Buffer rivers by 100m, find intersecting parcels\n'
    'SELECT p.parcel_id, p.owner\n'
    'FROM parcels p\n'
    'JOIN rivers r\n'
    '  ON ST_Intersects(\n'
    '       p.geom, ST_Buffer(r.geom, 100)\n'
    '  );'
)
add_code_textbox(sl, 7.0, 4.4, 5.5, 2.5, code4, font_size=12)

add_notes(sl,
    "Four real-world query patterns:\n"
    "1. Containment join: find buildings inside flood zones.\n"
    "   Uses ST_Contains in a JOIN — the spatial equivalent of a foreign key join.\n"
    "2. Proximity search: buildings within 500m of a river.\n"
    "   ST_DWithin is optimised for distance queries (uses the spatial index).\n"
    "3. Measurement: compute district areas in km^2.\n"
    "   ST_Area returns CRS units (m^2 for NZTM), so divide by 1e6.\n"
    "4. Buffer + intersect pattern: combine constructors with tests.\n"
    "   'Buffer the river by 100m, then find all parcels that touch it.'")


# -- Slide 10: Spatial joins in SQL ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Spatial Joins: The Power of Spatial SQL")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 2.5)
add_para(tf, "A spatial join is just a regular SQL JOIN where the", font_size=17, color=DARK)
add_para(tf, "ON condition uses a spatial function instead of =", font_size=17, color=DARK)

code = (
    '-- Regular (attribute) join\n'
    'SELECT * FROM orders o\n'
    'JOIN customers c ON o.customer_id = c.id;\n'
    '\n'
    '-- Spatial join: "which district is each\n'
    '-- building in?"\n'
    'SELECT b.id, b.address, d.district_name\n'
    'FROM buildings b\n'
    'JOIN districts d\n'
    '  ON ST_Contains(d.geom, b.geom);'
)
add_code_textbox(sl, 0.8, 4.0, 5.5, 3.2, code, font_size=12)

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "Spatial join patterns:", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_para(tf2, "ST_Contains — point-in-polygon assignment", font_size=15, color="#555555", bullet=True)
add_para(tf2, "ST_Intersects — overlap detection", font_size=15, color="#555555", bullet=True)
add_para(tf2, "ST_DWithin — proximity matching", font_size=15, color="#555555", bullet=True)
add_para(tf2, "ST_Nearest (lateral) — closest feature", font_size=15, color="#555555", bullet=True)
add_para(tf2, "", font_size=8)
add_para(tf2, "Comparison with geopandas:", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=4)
add_para(tf2, "gpd.sjoin(buildings, districts, predicate='within')", font_size=13,
         color=DARK, font_name="Consolas")
add_para(tf2, "", font_size=4)
add_para(tf2, "Same concept, different syntax. SQL scales to millions of rows; "
             "geopandas loads everything into RAM.",
         font_size=14, color="#888888")

add_notes(sl,
    "Key insight: spatial joins use geometry instead of keys.\n"
    "- The ON clause compares geometries instead of IDs.\n"
    "- This is exactly what geopandas.sjoin() does, but in SQL.\n"
    "- SQL advantage: the database handles memory management and uses indexes.\n"
    "  For 10 million buildings against 100 districts, SQL is orders of magnitude faster\n"
    "  than loading into a GeoDataFrame.\n"
    "- geopandas advantage: simpler syntax for small datasets, immediate visualisation.")


# -- Slide 11: Spatial indexing (with figure) ────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Spatial Indexing: GiST R-Trees")
add_image(sl, os.path.join(FIG_DIR, "L7_spatial_index.png"), 1.0, 1.3, width=10.5)

code = (
    '-- Create a spatial index\n'
    'CREATE INDEX idx_buildings_geom\n'
    '  ON buildings USING GIST (geom);'
)
add_code_textbox(sl, 0.8, 5.8, 5.5, 1.2, code, font_size=13)

tf = add_rich_textbox(sl, 7.0, 5.8, 5.5, 1.5)
add_para(tf, "Without index: O(n) — check every row", font_size=14, color=RED)
add_para(tf, "With GiST index: O(log n) — check bounding boxes first",
         font_size=14, color="#28a745")
add_para(tf, "10M rows: 10 sec → 0.01 sec", font_size=14, bold=True, color=BLUE)

add_notes(sl,
    "Spatial indexing is what makes databases fast.\n"
    "- GiST = Generalized Search Tree. PostGIS uses R-tree variant.\n"
    "- How it works: each geometry gets an axis-aligned bounding box.\n"
    "  The index organises bounding boxes hierarchically.\n"
    "  Step 1: search bounding boxes (extremely fast).\n"
    "  Step 2: exact geometry test only on candidates that pass step 1.\n"
    "- Without an index: every query scans every row. O(n).\n"
    "- With an index: logarithmic. 10 million rows queried in milliseconds.\n"
    "- One line of SQL to create it. Always create indexes on geometry columns.")


# -- Slide 12: Connecting from Python ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Connecting from Python: SQLAlchemy + GeoPandas")

code = (
    'from sqlalchemy import create_engine\n'
    'import geopandas as gpd\n'
    '\n'
    '# Connect to PostGIS database\n'
    'engine = create_engine(\n'
    '    "postgresql://user:pass@localhost/gisdb"\n'
    ')\n'
    '\n'
    '# Read spatial query result as GeoDataFrame\n'
    'sql = """\n'
    '    SELECT id, name, population,\n'
    '           geom\n'
    '    FROM districts\n'
    '    WHERE population > 10000\n'
    '"""\n'
    'gdf = gpd.read_postgis(\n'
    '    sql, engine, geom_col="geom"\n'
    ')\n'
    '\n'
    '# Now use geopandas as normal\n'
    'gdf.plot(column="population", cmap="YlOrRd")'
)
add_code_textbox(sl, 0.8, 1.4, 5.5, 5.8, code, font_size=12)

tf = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf, "The workflow:", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "1. Create an engine (connection string)", font_size=16, color="#555555")
add_para(tf, "2. Write SQL query (can include spatial functions)", font_size=16, color="#555555")
add_para(tf, "3. gpd.read_postgis() executes the query and returns a GeoDataFrame",
         font_size=16, color="#555555")
add_para(tf, "4. Plot, analyse, export — same as file-based workflow", font_size=16, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Key advantage:", font_size=18, bold=True, color=BLUE)
add_para(tf, "The heavy lifting (filtering, joining, buffering) happens in the database. "
             "Only the result comes to Python.", font_size=15, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Writing data back:", font_size=18, bold=True, color=BLUE)
add_para(tf, "gdf.to_postgis('table', engine, if_exists='replace')",
         font_size=13, color=DARK, font_name="Consolas")

add_notes(sl,
    "This is how students will interact with spatial databases in practice.\n"
    "- sqlalchemy create_engine: the connection string holds host, user, password, database.\n"
    "- gpd.read_postgis(): like gpd.read_file() but reads from a database query.\n"
    "  The sql parameter can be ANY valid SQL, including complex spatial joins.\n"
    "- The result is a normal GeoDataFrame — all geopandas operations work.\n"
    "- Key advantage: push computation to the database server.\n"
    "  'Give me only buildings in the flood zone' instead of 'load all buildings, then filter'.\n"
    "- gdf.to_postgis(): write results back to the database.")


# -- Slide 13: SpatiaLite — lightweight alternative ──────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "SpatiaLite: PostGIS in Your Pocket")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "SpatiaLite = SQLite + Spatial", font_size=20, bold=True, color=TEAL)
add_para(tf, "", font_size=6)
add_para(tf, "Single .db file — no server installation needed", font_size=16,
         color="#555555", bullet=True)
add_para(tf, "Same spatial SQL functions (ST_Contains, etc.)", font_size=16,
         color="#555555", bullet=True)
add_para(tf, "Perfect for learning and small projects", font_size=16,
         color="#555555", bullet=True)
add_para(tf, "Built into geopandas and QGIS", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "What is different from PostGIS?", font_size=18, bold=True, color=RED)
add_para(tf, "", font_size=4)
add_para(tf, "No concurrent users (single-file)", font_size=14, color="#555555", bullet=True)
add_para(tf, "No network access (local only)", font_size=14, color="#555555", bullet=True)
add_para(tf, "Slower on very large datasets", font_size=14, color="#555555", bullet=True)
add_para(tf, "Fewer advanced functions", font_size=14, color="#555555", bullet=True)

code = (
    'import sqlite3\n'
    '\n'
    '# Create/connect to SpatiaLite database\n'
    'conn = sqlite3.connect("canterbury.db")\n'
    'conn.enable_load_extension(True)\n'
    'conn.load_extension("mod_spatialite")\n'
    '\n'
    '# Or use geopandas directly\n'
    'gdf = gpd.read_file("canterbury.db",\n'
    '                     layer="buildings")\n'
    '\n'
    '# Write to SpatiaLite\n'
    'gdf.to_file("output.db", driver="SQLite",\n'
    '            spatialite=True, layer="results")'
)
add_code_textbox(sl, 7.0, 1.4, 5.5, 5.0, code, font_size=12)

add_notes(sl,
    "SpatiaLite is what we use in the lab.\n"
    "- Students cannot install PostGIS on lab machines, but SpatiaLite works everywhere.\n"
    "- Same SQL syntax: SELECT * FROM buildings WHERE ST_Contains(...)\n"
    "- geopandas reads/writes SpatiaLite natively via the SQLite driver.\n"
    "- For the lab: we load data into SpatiaLite, run spatial queries, compare with geopandas.\n"
    "- Key message: learn the SQL concepts here, apply them to PostGIS in the real world.")


# -- Slide 14: Case study setup ──────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Case Study: LINZ Buildings in Canterbury Flood Zones")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.5)
add_para(tf, "The question:", font_size=22, bold=True, color=BLUE)
add_para(tf, "How many LINZ building outlines fall within Canterbury flood hazard zones?",
         font_size=20, color=DARK)
add_para(tf, "", font_size=10)
add_para(tf, "Data sources:", font_size=18, bold=True, color=BLUE)
add_para(tf, "LINZ NZ Building Outlines (2.1 million polygons, ~2 GB)",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Environment Canterbury flood hazard zones (200 polygons, ~50 MB)",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "Approach comparison:", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)

add_para(tf, "File-based (geopandas): load both files into RAM (~4 GB), run sjoin. "
             "Fails on 8 GB laptop.",
         font_size=15, color=RED, bullet=True)
add_para(tf, "Database (PostGIS): load once, index, query in 0.3 seconds. "
             "Works on any machine.",
         font_size=15, color="#28a745", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "The database processes the join on disk using the spatial index. "
             "Python only receives the result.",
         font_size=16, bold=True, color=DARK)

add_notes(sl,
    "This case study motivates the entire lecture.\n"
    "- 2.1 million building outlines: too large for many laptops to hold in RAM.\n"
    "- The spatial join (buildings in flood zones) is simple conceptually\n"
    "  but computationally expensive without an index.\n"
    "- geopandas.sjoin(): loads everything, builds an in-memory R-tree, performs the join.\n"
    "  Memory: ~4 GB. Time: minutes.\n"
    "- PostGIS: data is already indexed on disk. The query is sub-second.\n"
    "- Key message: databases are not just for 'enterprise' — they solve real research problems.")


# -- Slide 15: Case study SQL ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Case Study: The Query")

code = (
    '-- Step 1: Create spatial index (one time)\n'
    'CREATE INDEX idx_buildings_geom\n'
    '  ON nz_building_outlines USING GIST (geom);\n'
    'CREATE INDEX idx_flood_geom\n'
    '  ON flood_zones USING GIST (geom);\n'
    '\n'
    '-- Step 2: Count buildings in flood zones\n'
    'SELECT f.zone_name,\n'
    '       COUNT(*) AS building_count,\n'
    '       SUM(ST_Area(b.geom)) / 1e6 AS total_area_km2\n'
    'FROM nz_building_outlines b\n'
    'JOIN flood_zones f\n'
    '  ON ST_Intersects(b.geom, f.geom)\n'
    'WHERE f.region = \'Canterbury\'\n'
    'GROUP BY f.zone_name\n'
    'ORDER BY building_count DESC;'
)
add_code_textbox(sl, 0.8, 1.4, 7.0, 5.5, code, font_size=13)

tf = add_rich_textbox(sl, 8.5, 1.5, 4.0, 5.5)
add_para(tf, "What this does:", font_size=16, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "1. Indexes both tables (once)", font_size=14, color="#555555")
add_para(tf, "2. Joins buildings to flood zones using ST_Intersects",
         font_size=14, color="#555555")
add_para(tf, "3. Filters to Canterbury only", font_size=14, color="#555555")
add_para(tf, "4. Groups by flood zone name", font_size=14, color="#555555")
add_para(tf, "5. Counts buildings and sums area per zone", font_size=14, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Result: a table with one row per flood zone, showing how many buildings "
             "are at risk.",
         font_size=14, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Execution time:", font_size=14, bold=True, color="#28a745")
add_para(tf, "~0.3 seconds on indexed data", font_size=14, color="#28a745")

add_notes(sl,
    "This is the complete query for the case study.\n"
    "- Step 1 is done once. It takes a few minutes for 2M rows but pays off immediately.\n"
    "- The query itself is readable SQL with one spatial function: ST_Intersects.\n"
    "- GROUP BY and COUNT/SUM are standard SQL aggregation — students already know these.\n"
    "- The result is a summary table that can be exported to CSV or loaded into geopandas.\n"
    "- In the lab, students will run a similar query on a smaller dataset using SpatiaLite.")


# -- Slide 16: From SQL to Python ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "From SQL to Python: The Complete Workflow")

code = (
    'from sqlalchemy import create_engine\n'
    'import geopandas as gpd\n'
    'import matplotlib.pyplot as plt\n'
    '\n'
    '# Connect\n'
    'engine = create_engine(\n'
    '    "postgresql://user:pass@localhost/gisdb"\n'
    ')\n'
    '\n'
    '# Query: buildings in flood zones\n'
    'sql = """\n'
    '    SELECT b.id, b.geom, f.zone_name\n'
    '    FROM buildings b\n'
    '    JOIN flood_zones f\n'
    '      ON ST_Intersects(b.geom, f.geom)\n'
    '    WHERE f.region = \'Canterbury\'\n'
    '"""\n'
    '\n'
    '# Execute and get GeoDataFrame\n'
    'at_risk = gpd.read_postgis(sql, engine,\n'
    '                           geom_col="geom")\n'
    '\n'
    '# Visualise\n'
    'fig, ax = plt.subplots(figsize=(10, 8))\n'
    'at_risk.plot(ax=ax, column="zone_name",\n'
    '             cmap="YlOrRd", legend=True)\n'
    'ax.set_title("Buildings at Flood Risk")\n'
    'plt.savefig("flood_risk_map.png", dpi=300)'
)
add_code_textbox(sl, 0.8, 1.4, 6.5, 6.0, code, font_size=11)

tf = add_rich_textbox(sl, 8.0, 1.5, 4.5, 5.5)
add_para(tf, "The pattern:", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "1. Connect (create_engine)", font_size=15, color="#555555")
add_para(tf, "2. Query (SQL with ST_* functions)", font_size=15, color="#555555")
add_para(tf, "3. Retrieve (read_postgis → GeoDataFrame)", font_size=15, color="#555555")
add_para(tf, "4. Visualise (matplotlib / folium)", font_size=15, color="#555555")
add_para(tf, "5. Export (savefig / to_file)", font_size=15, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "This is the bridge between Lectures 5-6 (cloud data) and "
             "Lecture 8 (pipelines).",
         font_size=14, color="#888888")
add_para(tf, "", font_size=6)
add_para(tf, "Database does the heavy lifting.", font_size=16, bold=True, color=TEAL)
add_para(tf, "Python does the visualisation.", font_size=16, bold=True, color=TEAL)

add_notes(sl,
    "This slide connects the database concepts to the Python workflow students already know.\n"
    "- The code is straightforward: connect, query, get GeoDataFrame, plot.\n"
    "- The key insight: the database does all the spatial computation.\n"
    "  Python just receives the already-filtered result.\n"
    "- This is much more efficient than loading all buildings into RAM.\n"
    "- The same pattern works with any database (PostGIS, SpatiaLite, SQL Server Spatial).")


# -- Slide 17: SQL vs geopandas comparison ───────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "SQL vs GeoPandas: When to Use Each")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Spatial SQL (PostGIS / SpatiaLite)", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Best for large datasets (millions of features)", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "Server-side processing (no RAM limit)", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "Multi-user concurrent access", font_size=15, color="#555555", bullet=True)
add_para(tf, "Complex joins and aggregations", font_size=15, color="#555555", bullet=True)
add_para(tf, "Persistent storage with indexing", font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "Think: 'I need to ask a question of a large dataset'",
         font_size=14, color=BLUE)

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "GeoPandas (Python)", font_size=18, bold=True, color=TEAL)
add_para(tf2, "", font_size=4)
add_para(tf2, "Best for small-medium datasets (< 1M features)", font_size=15,
         color="#555555", bullet=True)
add_para(tf2, "In-memory analysis and visualisation", font_size=15,
         color="#555555", bullet=True)
add_para(tf2, "Rapid prototyping and exploration", font_size=15, color="#555555", bullet=True)
add_para(tf2, "Integration with matplotlib/folium/plotly", font_size=15,
         color="#555555", bullet=True)
add_para(tf2, "Notebook-friendly interactive workflow", font_size=15,
         color="#555555", bullet=True)
add_para(tf2, "", font_size=6)
add_para(tf2, "Think: 'I need to explore and visualise data interactively'",
         font_size=14, color=TEAL)

add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "In practice, use both: SQL to filter big data, geopandas to visualise the results.",
            font_size=16, bold=True, color=DARK, alignment=PP_ALIGN.CENTER)

add_notes(sl,
    "This is not a competition — they are complementary tools.\n"
    "- SQL: best for large data, complex queries, persistent storage.\n"
    "- geopandas: best for exploration, visualisation, prototyping.\n"
    "- The ideal workflow: use SQL to extract the subset you need,\n"
    "  then geopandas to explore and visualise it.\n"
    "- Example: 'SELECT buildings in flood zones' (SQL),\n"
    "  then gdf.plot(column='zone_name') (geopandas).\n"
    "- Students should be comfortable with both and know when to reach for each.")


# -- Slide 18: Common mistakes ───────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Common Mistakes with Spatial SQL")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.8, 5.5)
add_para(tf, "SRID Mismatch", font_size=18, bold=True, color=RED)
add_para(tf, "Joining geometry(2193) with geometry(4326) gives wrong results. "
             "Always check: SELECT ST_SRID(geom) FROM table LIMIT 1;",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Missing Spatial Index", font_size=18, bold=True, color=RED)
add_para(tf, "Query runs for 10 minutes instead of 0.1 seconds. "
             "Always CREATE INDEX ... USING GIST (geom);",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Using ST_Contains When You Mean ST_Intersects", font_size=18, bold=True, color=RED)
add_para(tf, "ST_Contains requires B to be entirely inside A. "
             "ST_Intersects just requires any shared space. Usually you want ST_Intersects.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Forgetting Units", font_size=18, bold=True, color=RED)
add_para(tf, "ST_Buffer(geom, 500) — is that 500 metres or 500 degrees? "
             "Depends on the SRID. Always use a projected CRS for distance operations.",
         font_size=14, color="#555555")

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "Debugging Checklist", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_para(tf2, "1. Check SRID: ST_SRID(geom)", font_size=15, color="#555555")
add_para(tf2, "2. Check geometry type: GeometryType(geom)", font_size=15, color="#555555")
add_para(tf2, "3. Check row count: SELECT COUNT(*)", font_size=15, color="#555555")
add_para(tf2, "4. Check index exists: \\di (psql)", font_size=15, color="#555555")
add_para(tf2, "5. Visualise in QGIS to verify results", font_size=15, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Transform if needed:", font_size=16, bold=True, color=TEAL)
add_para(tf2, "ST_Transform(geom, 2193)", font_size=14, color=DARK, font_name="Consolas")
add_para(tf2, "Equivalent to gdf.to_crs(epsg=2193)", font_size=13, color="#888888")

add_notes(sl,
    "Common mistakes — students will hit all of these.\n"
    "- SRID mismatch: the #1 bug. Two tables with different SRIDs will join incorrectly.\n"
    "  PostGIS may not even warn you. Always check with ST_SRID().\n"
    "- Missing index: the query works but takes forever. The fix is one line.\n"
    "- ST_Contains vs ST_Intersects: a subtle but important distinction.\n"
    "  A building that straddles the flood zone boundary is NOT contained,\n"
    "  but it DOES intersect. Usually you want ST_Intersects.\n"
    "- Units: ST_Buffer(geom, 500) in SRID 4326 buffers by 500 degrees (!) not metres.")


# -- Slide 19: Summary ──────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "KEY CONCEPTS", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Today's Takeaways", font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 3.5)
add_para(tf, "1.  Spatial databases (PostGIS) outperform files for large datasets, "
             "concurrent access, and complex queries",
         font_size=20, color=DARK)
add_para(tf, "2.  PostGIS extends PostgreSQL with geometry/geography types and ST_* functions",
         font_size=20, color=DARK)
add_para(tf, "3.  Spatial SQL uses the same SELECT/JOIN/WHERE you know, but with spatial predicates",
         font_size=20, color=DARK)
add_para(tf, "4.  GiST spatial indexes make queries on millions of features sub-second",
         font_size=20, color=DARK)
add_para(tf, "5.  Python connects via sqlalchemy + gpd.read_postgis() — database does the work, "
             "Python visualises the result",
         font_size=20, color=DARK)

tf2 = add_rich_textbox(sl, 0.8, 6.0, 11.5, 1.2)
add_para(tf2, "Next lecture: Reproducible Spatial Pipelines — modular functions, config files, "
              "logging, CLI tools, and automating your spatial workflows.",
         font_size=16, color="#555555")

add_notes(sl,
    "Five takeaways:\n"
    "1. Files vs databases — know when to reach for each.\n"
    "2. PostGIS architecture — it is an extension, not a separate product.\n"
    "3. Spatial SQL — same syntax, spatial predicates.\n"
    "4. Indexes — the key to performance.\n"
    "5. Python integration — the bridge between database and visualisation.\n\n"
    "Next lecture: reproducible pipelines. We will bring everything together:\n"
    "GEE data + database queries + modular Python scripts + automation.")


# -- Slide 20: Lab preview ──────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.0, 11.5, 0.6, "LAB 7 PREVIEW", font_size=20, bold=True,
            color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0,
            "Spatial Databases with SpatiaLite",
            font_size=32, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)

tf = add_rich_textbox(sl, 2.0, 3.5, 9.0, 3.5)
add_para(tf, "Create a SpatiaLite database and load Canterbury spatial data",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Write spatial SQL queries: containment, proximity, area calculations",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Perform spatial joins between buildings and flood zones",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Compare SQL and geopandas approaches side-by-side",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Exercise: find all buildings within 500m of rivers",
         font_size=18, color=TEAL, bullet=True)

add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "Open the Jupyter notebook: Lab7_Spatial_Databases.ipynb",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Lab preview:\n"
    "- We use SpatiaLite instead of PostGIS — same concepts, no server needed.\n"
    "- Students will create a database, load data, write queries, and compare with geopandas.\n"
    "- The main exercise: 'find all buildings within 500m of rivers' — a classic proximity query.\n"
    "- Remind students to open the notebook and read the instructions first.")


# -- Save the presentation ──────────────────────────────────────────────
pptx_path = os.path.join(SCRIPT_DIR, "L7_Spatial_Databases_PostGIS.pptx")
prs.save(pptx_path)
print(f"Saved: {pptx_path} ({len(prs.slides)} slides)")
print("Done.")
