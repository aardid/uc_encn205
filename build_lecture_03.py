"""
Build Lecture 03: Spatial Data Models

Generates:
  - Figures as PNG in Lectures/figures/L03_*.png
  - PowerPoint: Lectures/Lecture03_SpatialDataModels.pptx (20 slides)
  - Lecture notes: Lectures/notes/Lecture03_Notes.docx

Target: 20 slides, ~30 min lecture + 15 min demo + 5 min discussion
"""

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch
from matplotlib.patches import Polygon as MplPoly
import numpy as np
from scipy.ndimage import gaussian_filter
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from docx import Document
from docx.shared import Pt as DocPt, Cm, RGBColor as DocRGB
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os

BLUE = "#0f3460"
RED = "#dc3545"
TEAL = "#00b4d8"
LIGHT = "#e8f0fe"
DARK = "#1a1a2e"
WHITE = "#ffffff"
GREY = "#f5f7fa"

FIG_DIR = os.path.join("Lectures", "figures")
os.makedirs(FIG_DIR, exist_ok=True)
os.makedirs(os.path.join("Lectures", "notes"), exist_ok=True)


# ════════════════════════════════════════════════════════════════════════════
# PART 1: GENERATE FIGURES
# ════════════════════════════════════════════════════════════════════════════

def fig_geometry_types():
    """Detailed geometry types: Point, MultiPoint, LineString, MultiLineString, Polygon, MultiPolygon."""
    fig, axes = plt.subplots(2, 3, figsize=(12, 7))

    np.random.seed(42)

    # 1. Point
    ax = axes[0, 0]
    ax.scatter([5], [5], c=RED, s=200, zorder=5, edgecolors="k", linewidths=1.5)
    ax.set_title("Point", fontsize=13, fontweight="bold", color=BLUE)
    ax.text(5, 1.0, "Single (x, y) coordinate\ne.g. sensor, borehole", ha="center",
            fontsize=9, color="#555555")

    # 2. MultiPoint
    ax = axes[0, 1]
    mx = [2, 4, 7, 8, 3]
    my = [3, 7, 5, 2, 5]
    ax.scatter(mx, my, c=RED, s=150, zorder=5, edgecolors="k", linewidths=1.2)
    # Draw a light bounding dashed box to show they're one feature
    ax.plot([1.5, 8.5, 8.5, 1.5, 1.5], [1.5, 1.5, 7.5, 7.5, 1.5],
            '--', color="#aaaaaa", linewidth=1)
    ax.set_title("MultiPoint", fontsize=13, fontweight="bold", color=BLUE)
    ax.text(5, 1.0, "Multiple points = one feature\ne.g. all boreholes at one site",
            ha="center", fontsize=9, color="#555555")

    # 3. LineString
    ax = axes[0, 2]
    lx = [1, 3, 5, 6, 8, 9]
    ly = [2, 5, 4, 7, 6, 8]
    ax.plot(lx, ly, color=TEAL, linewidth=3, solid_capstyle="round")
    ax.scatter(lx, ly, c=TEAL, s=40, zorder=5, edgecolors="k", linewidths=0.8)
    ax.set_title("LineString", fontsize=13, fontweight="bold", color=BLUE)
    ax.text(5, 1.0, "Ordered sequence of vertices\ne.g. road, pipe, river",
            ha="center", fontsize=9, color="#555555")

    # 4. MultiLineString
    ax = axes[1, 0]
    lines = [
        ([1, 3, 5], [3, 6, 4]),
        ([4, 6, 9], [7, 5, 8]),
        ([2, 5, 8], [2, 2, 3]),
    ]
    for lx_seg, ly_seg in lines:
        ax.plot(lx_seg, ly_seg, color=TEAL, linewidth=3, solid_capstyle="round")
        ax.scatter(lx_seg, ly_seg, c=TEAL, s=30, zorder=5, edgecolors="k", linewidths=0.6)
    ax.set_title("MultiLineString", fontsize=13, fontweight="bold", color=BLUE)
    ax.text(5, 1.0, "Multiple lines = one feature\ne.g. discontinuous river",
            ha="center", fontsize=9, color="#555555")

    # 5. Polygon
    ax = axes[1, 1]
    poly_coords = [(2, 2), (8, 2), (9, 5), (7, 8), (3, 8), (1, 5)]
    poly = MplPoly(poly_coords, alpha=0.4, facecolor="#28a745", edgecolor="#155724", linewidth=2.5)
    ax.add_patch(poly)
    px, py = zip(*poly_coords)
    ax.scatter(list(px), list(py), c="#155724", s=40, zorder=5)
    # Show interior ring (hole)
    hole = [(4, 4), (6, 4), (6, 6), (4, 6)]
    hole_poly = MplPoly(hole, alpha=0.8, facecolor="white", edgecolor="#888888",
                        linewidth=1.5, linestyle="--")
    ax.add_patch(hole_poly)
    ax.text(5, 5, "hole", ha="center", va="center", fontsize=8, color="#888888")
    ax.set_title("Polygon", fontsize=13, fontweight="bold", color=BLUE)
    ax.text(5, 1.0, "Closed ring (can have holes)\ne.g. building, lake",
            ha="center", fontsize=9, color="#555555")

    # 6. MultiPolygon
    ax = axes[1, 2]
    poly1 = MplPoly([(1, 2), (4, 2), (4, 5), (1, 5)], alpha=0.4,
                    facecolor="#ffc107", edgecolor="#856404", linewidth=2)
    poly2 = MplPoly([(5.5, 4), (9, 4), (9, 8), (5.5, 8)], alpha=0.4,
                    facecolor="#ffc107", edgecolor="#856404", linewidth=2)
    poly3 = MplPoly([(2, 6), (4.5, 6), (4.5, 8.5), (2, 8.5)], alpha=0.4,
                    facecolor="#ffc107", edgecolor="#856404", linewidth=2)
    ax.add_patch(poly1)
    ax.add_patch(poly2)
    ax.add_patch(poly3)
    ax.set_title("MultiPolygon", fontsize=13, fontweight="bold", color=BLUE)
    ax.text(5, 1.0, "Multiple polygons = one feature\ne.g. island group, split parcel",
            ha="center", fontsize=9, color="#555555")

    for ax_row in axes:
        for ax in ax_row:
            ax.set_xlim(0, 10)
            ax.set_ylim(0, 10)
            ax.set_aspect("equal")
            ax.set_xticks([])
            ax.set_yticks([])
            for spine in ax.spines.values():
                spine.set_color("#cccccc")

    fig.suptitle("Geometry Types in the Vector Data Model", fontsize=15,
                 fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L03_geometry_types.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_geodataframe():
    """Visual representation of a GeoDataFrame table with geometry column highlighted."""
    fig, ax = plt.subplots(figsize=(10, 5))
    ax.set_xlim(0, 12)
    ax.set_ylim(0, 8)
    ax.axis("off")

    # Table dimensions
    col_widths = [1.5, 2.5, 2.0, 1.8, 3.2]
    headers = ["id", "name", "material", "length_m", "geometry"]
    col_colors = ["#e8f0fe", "#e8f0fe", "#e8f0fe", "#e8f0fe", "#d4edda"]
    header_colors = [BLUE, BLUE, BLUE, BLUE, "#28a745"]

    rows = [
        ["1", "Queen St", "Concrete", "245.3", "LINESTRING(...)"],
        ["2", "Park Ave", "PVC", "182.7", "LINESTRING(...)"],
        ["3", "Main Rd", "Steel", "310.1", "LINESTRING(...)"],
        ["4", "Elm St", "Concrete", "98.5", "LINESTRING(...)"],
    ]

    x_start = 0.8
    y_start = 7.0
    row_h = 0.7
    y = y_start

    # Draw headers
    x = x_start
    for i, (hdr, w) in enumerate(zip(headers, col_widths)):
        rect = FancyBboxPatch((x, y - row_h), w, row_h, boxstyle="square,pad=0",
                              facecolor=header_colors[i], edgecolor="white", linewidth=2)
        ax.add_patch(rect)
        ax.text(x + w / 2, y - row_h / 2, hdr, ha="center", va="center",
                fontsize=11, fontweight="bold", color="white")
        x += w

    # Draw data rows
    for row_idx, row in enumerate(rows):
        y -= row_h
        x = x_start
        for i, (val, w) in enumerate(zip(row, col_widths)):
            bg = col_colors[i] if row_idx % 2 == 0 else "#ffffff"
            if i == 4:  # geometry column
                bg = "#d4edda" if row_idx % 2 == 0 else "#e8f5e9"
            rect = FancyBboxPatch((x, y - row_h), w, row_h, boxstyle="square,pad=0",
                                  facecolor=bg, edgecolor="#dddddd", linewidth=1)
            ax.add_patch(rect)
            ax.text(x + w / 2, y - row_h / 2, val, ha="center", va="center",
                    fontsize=10, color="#333333")
            x += w

    # Annotations
    total_w = sum(col_widths)
    # Bracket for attribute columns
    ax.annotate("", xy=(x_start, y_start - 5.5 * row_h - 0.1),
                xytext=(x_start + sum(col_widths[:4]), y_start - 5.5 * row_h - 0.1),
                arrowprops=dict(arrowstyle="-", color=BLUE, lw=2))
    ax.text(x_start + sum(col_widths[:4]) / 2, y_start - 5.5 * row_h - 0.4,
            "Attribute Columns (pandas)", ha="center", fontsize=10,
            fontweight="bold", color=BLUE)

    # Bracket for geometry column
    geom_x = x_start + sum(col_widths[:4])
    ax.annotate("", xy=(geom_x, y_start - 5.5 * row_h - 0.1),
                xytext=(geom_x + col_widths[4], y_start - 5.5 * row_h - 0.1),
                arrowprops=dict(arrowstyle="-", color="#28a745", lw=2))
    ax.text(geom_x + col_widths[4] / 2, y_start - 5.5 * row_h - 0.4,
            "Geometry Column\n(Shapely)", ha="center", fontsize=10,
            fontweight="bold", color="#28a745")

    # Big label
    ax.text(x_start + total_w / 2, y_start - 5.5 * row_h - 1.2,
            "GeoDataFrame = pandas DataFrame + geometry column",
            ha="center", fontsize=13, fontweight="bold", color=BLUE,
            bbox=dict(boxstyle="round,pad=0.3", facecolor="#e8f0fe", edgecolor=BLUE, linewidth=1.5))

    # Small note about geometry types
    ax.text(x_start + total_w + 0.3, y_start - 1.0,
            "Each row is\none feature\n(one pipe)",
            fontsize=9, color="#888888", va="top")

    ax.set_title("The GeoDataFrame — Core Data Structure in GeoPandas",
                 fontsize=14, fontweight="bold", color=BLUE, pad=10)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L03_geodataframe.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_resolution_comparison():
    """Same area at 5m, 25m, 100m raster resolution showing detail loss."""
    fig, axes = plt.subplots(1, 3, figsize=(12, 4))

    np.random.seed(55)
    # Generate a detailed terrain-like surface
    fine = np.random.rand(100, 100) * 100
    fine = gaussian_filter(fine, sigma=5)
    # Add a river-like feature
    for i in range(100):
        river_j = int(30 + 15 * np.sin(i * 0.08))
        river_j = max(0, min(99, river_j))
        fine[i, max(0, river_j - 2):min(100, river_j + 3)] -= 20

    resolutions = [
        ("5 m Resolution (100×100)", fine, ""),
        ("25 m Resolution (20×20)", fine[::5, ::5], "Some detail lost"),
        ("100 m Resolution (5×5)", fine[::20, ::20], "Significant detail lost"),
    ]

    for ax, (title, data, note) in zip(axes, resolutions):
        im = ax.imshow(data, cmap="terrain", aspect="equal", interpolation="nearest",
                       vmin=fine.min(), vmax=fine.max())
        ax.set_title(title, fontsize=12, fontweight="bold", color=BLUE)
        ax.set_xticks([])
        ax.set_yticks([])
        if note:
            ax.text(0.5, -0.08, note, transform=ax.transAxes, ha="center",
                    fontsize=10, color=RED, fontweight="bold")

    # Colorbar
    fig.subplots_adjust(right=0.92)
    cbar_ax = fig.add_axes([0.94, 0.15, 0.02, 0.7])
    cb = fig.colorbar(im, cax=cbar_ax)
    cb.set_label("Elevation (m)", fontsize=10)

    fig.suptitle("Resolution Trade-Off — Same Area, Different Cell Sizes",
                 fontsize=15, fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout(rect=[0, 0, 0.92, 0.95])
    plt.savefig(os.path.join(FIG_DIR, "L03_resolution_comparison.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_format_comparison():
    """Horizontal bar chart comparing spatial data format features."""
    fig, ax = plt.subplots(figsize=(10, 5.5))

    formats = ["GeoPackage\n(.gpkg)", "Shapefile\n(.shp/.dbf/...)", "GeoJSON\n(.geojson)", "GeoTIFF\n(.tif)"]
    categories = ["Multi-layer", "Large files", "Web-friendly", "Raster support",
                  "Attribute types", "Open standard"]

    # Scores (0-10 scale for visual)
    scores = {
        "GeoPackage\n(.gpkg)":        [10, 9, 5, 3, 10, 10],
        "Shapefile\n(.shp/.dbf/...)":  [2, 7, 3, 0, 4, 5],
        "GeoJSON\n(.geojson)":         [2, 2, 10, 0, 8, 10],
        "GeoTIFF\n(.tif)":             [3, 10, 2, 10, 2, 8],
    }

    colors_list = [BLUE, RED, TEAL, "#ffc107"]
    n_formats = len(formats)
    n_cats = len(categories)
    bar_h = 0.18
    y_positions = np.arange(n_cats)

    for i, (fmt, color) in enumerate(zip(formats, colors_list)):
        offset = (i - n_formats / 2 + 0.5) * bar_h
        vals = scores[fmt]
        bars = ax.barh(y_positions + offset, vals, height=bar_h, color=color,
                       alpha=0.85, edgecolor="white", linewidth=0.8, label=fmt)

    ax.set_yticks(y_positions)
    ax.set_yticklabels(categories, fontsize=11)
    ax.set_xlabel("Capability Score", fontsize=11)
    ax.set_xlim(0, 11)
    ax.legend(loc="lower right", fontsize=9, framealpha=0.9)
    ax.invert_yaxis()

    # Remove top and right spines
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    ax.set_title("Spatial Data Format Comparison", fontsize=15,
                 fontweight="bold", color=BLUE, pad=10)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L03_format_comparison.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


print("Generating figures...")
fig_geometry_types()
print("  L03_geometry_types.png")
fig_geodataframe()
print("  L03_geodataframe.png")
fig_resolution_comparison()
print("  L03_resolution_comparison.png")
fig_format_comparison()
print("  L03_format_comparison.png")


# ════════════════════════════════════════════════════════════════════════════
# PART 2: BUILD POWERPOINT
# ════════════════════════════════════════════════════════════════════════════

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

SLIDE_W = prs.slide_width
SLIDE_H = prs.slide_height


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


def add_para(tf, text, font_size=18, bold=False, color="#1a1a2e", bullet=False, space_after=6):
    """Add paragraph to existing text_frame."""
    if tf.paragraphs[0].text == "" and len(tf.paragraphs) == 1:
        p = tf.paragraphs[0]
    else:
        p = tf.add_paragraph()
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = RGBColor.from_string(color.lstrip("#"))
    p.font.name = "Calibri"
    p.space_after = Pt(space_after)
    if bullet:
        p.level = 0
    return p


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


# ── Slide 1: Title ──────────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.0, 11.5, 1.2, "ENCN205", font_size=48, bold=True, color=WHITE,
            alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 2.0, 11.5, 0.8, "Applied Data Analysis for Civil and Natural Systems",
            font_size=22, color="#aabbc8", alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 3.5, 11.5, 1.0, "LECTURE 3", font_size=36, bold=True, color=WHITE)
add_textbox(sl, 0.8, 4.5, 11.5, 0.8, "Spatial Data Models",
            font_size=24, color=TEAL)
add_textbox(sl, 0.8, 6.2, 11.5, 0.5, "University of Canterbury  |  Te Whare Wānanga o Waitaha",
            font_size=14, color="#667788")
add_notes(sl,
    "Welcome to Week 2. This is Lecture 3 — Spatial Data Models.\n"
    "- We introduced vector and raster briefly in Lecture 1; now we go deeper.\n"
    "- Today: geometry types, GeoDataFrame structure, raster internals, data formats.\n"
    "- By the end, students should understand HOW spatial data is structured, not just WHAT it is.")


# ── Slide 2: Opening ────────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Think About It", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.2, 11.5, 1.5,
            "\"How do we represent the real world digitally?\"",
            font_size=32, bold=True, color=BLUE, alignment=PP_ALIGN.LEFT)
tf = add_rich_textbox(sl, 0.8, 3.2, 11.5, 3.5)
add_para(tf, "The real world is infinitely complex. Digital models are simplifications.", font_size=20, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "A river is continuous — but we store it as a line of coordinates", font_size=18, color="#555555", bullet=True)
add_para(tf, "Elevation varies everywhere — but we store it as a grid of cells", font_size=18, color="#555555", bullet=True)
add_para(tf, "A building has infinite detail — but we store it as a polygon outline", font_size=18, color="#555555", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "Today: the two fundamental models (vector & raster) and how they're structured in Python.",
         font_size=18, bold=True, color=BLUE)
add_notes(sl,
    "The representation problem is the core theme of this lecture.\n"
    "- Every spatial dataset is a simplification of reality.\n"
    "- The choice of model (vector vs raster) determines what questions you can answer.\n"
    "- ASK: 'What information is lost when you draw a building as a polygon outline?'\n"
    "  (Height, internal layout, material, 3D shape...)")


# ── Slide 3: Vector Data Model — Deeper ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Vector Data Model — Geometry + Attributes",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Recap from Lecture 1: vector = discrete features (points, lines, polygons)", font_size=18, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Now we go deeper:", font_size=18, bold=True, color=TEAL)
add_para(tf, "", font_size=4)
add_para(tf, "Each feature has two parts:", font_size=17, color="#555555")
add_para(tf, "Geometry — the shape and location (coordinates)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Attributes — the descriptive data (name, material, length, date...)", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Geometry types go beyond simple Point/Line/Polygon:", font_size=17, color="#555555")
add_para(tf, "Multi-geometries: a single feature can have multiple parts (e.g. NZ = MultiPolygon)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Polygons can have holes (e.g. a lake with an island)", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "In Python: all geometry is handled by the Shapely library, wrapped by GeoPandas.",
         font_size=17, bold=True, color=BLUE)
add_notes(sl,
    "Bridge from Lecture 1 to today's deeper content.\n"
    "- Students know vector = points/lines/polygons. Now: what does that actually look like in code?\n"
    "- Geometry + attributes is the key concept: every feature is a shape + a row of data.\n"
    "- Multi-geometries will be new to most students — NZ as MultiPolygon is a good example.\n"
    "- Shapely handles geometry; GeoPandas wraps it into DataFrames.")


# ── Slide 4: Geometry Types in Detail (figure) ────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Geometry Types in Detail",
            font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L03_geometry_types.png"), 0.8, 0.9, width=11.5)
add_textbox(sl, 0.8, 6.6, 11.5, 0.5,
            "Every vector feature is one of these six types — your code must handle the right one.",
            font_size=14, color="#666666")
add_notes(sl,
    "Walk through all six panels.\n"
    "- Point and MultiPoint: stress that a MultiPoint is ONE feature with multiple locations.\n"
    "- LineString: ordered vertices — direction matters for some analyses (e.g. flow direction).\n"
    "- MultiLineString: a discontinuous feature — common for rivers that go underground.\n"
    "- Polygon: closed ring; can have holes (lake with island, building with courtyard).\n"
    "- MultiPolygon: NZ, Indonesia, Philippines are all MultiPolygon countries.")


# ── Slide 5: The GeoDataFrame (figure) ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "The GeoDataFrame",
            font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L03_geodataframe.png"), 1.0, 0.9, width=11)
tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.5)
add_para(tf, "Key idea: a GeoDataFrame IS a pandas DataFrame with a special geometry column.",
         font_size=16, bold=True, color=BLUE)
add_para(tf, "Everything you know from ENCN204 pandas still works — filtering, grouping, merging.",
         font_size=15, color="#555555")
add_notes(sl,
    "This is the most important data structure in the course.\n"
    "- If students understand DataFrames from ENCN204, they already understand 80% of GeoDataFrames.\n"
    "- The geometry column is the only new concept — it holds Shapely geometry objects.\n"
    "- All pandas operations work: df[df['material']=='Concrete'], df.groupby(), etc.\n"
    "- The geometry column enables spatial operations: buffer, intersection, distance.")


# ── Slide 6: Scale Dependence ─────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Scale Dependence — Representation Changes with Scale",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "The same real-world feature can be represented differently depending on scale:", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "A river at 1:100,000 — a single LineString (centreline)", font_size=17, color="#555555", bullet=True)
add_para(tf, "A river at 1:5,000 — a Polygon (showing width, banks, islands)", font_size=17, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "A building at 1:50,000 — a Point (centroid)", font_size=17, color="#555555", bullet=True)
add_para(tf, "A building at 1:1,000 — a Polygon (footprint with exact shape)", font_size=17, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "A road at 1:250,000 — a single generalised LineString", font_size=17, color="#555555", bullet=True)
add_para(tf, "A road at 1:2,000 — a Polygon showing lanes, medians, footpaths", font_size=17, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "The geometry type you use must match the scale and purpose of your analysis.",
         font_size=18, bold=True, color=BLUE)
add_notes(sl,
    "This slide connects to fitness-for-purpose from Lecture 2.\n"
    "- The same river is a line or a polygon depending on scale.\n"
    "- Students will encounter this: LINZ rivers at 1:50k are lines; at 1:2k they're polygons.\n"
    "- ASK: 'If you're modelling flood flow, do you want the river as a line or a polygon?' (Depends!)\n"
    "- Key concept for the exam: geometry type choice depends on analysis scale.")


# ── Slide 7: Scale Screenshots Placeholder ────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Same Feature, Different Scales",
            font_size=28, bold=True, color=BLUE)
add_textbox(sl, 0.8, 1.4, 11.5, 5.0,
            "[AUTHOR: add a screenshot showing the same feature at different scales\n"
            "in QGIS or a web map.\n\n"
            "Suggestion: the Avon River / Ōtākaro in Christchurch\n"
            "  - Left panel: zoomed out (1:50,000) — river as a line\n"
            "  - Right panel: zoomed in (1:2,000) — river as a polygon with banks\n\n"
            "Alternative: compare LINZ Topo50 vs Topo250 for the same area.]",
            font_size=16, color="#999999", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "This is a placeholder for a screenshot that shows scale dependence visually.\n"
    "- Best option: the Avon River in Christchurch at two different zoom levels.\n"
    "- At 1:50k it's a line; at 1:2k it's a polygon with banks and islands.\n"
    "- This makes the abstract concept tangible.\n"
    "- If no screenshot, use verbal description and move on.")


# ── Slide 8: Raster Model in Depth ───────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Raster Model in Depth",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 5.8, 5.5)
add_para(tf, "A raster is a grid of cells (pixels), each storing a value.", font_size=18, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Key components:", font_size=18, bold=True, color=TEAL)
add_para(tf, "Cell size (resolution): 1 m, 5 m, 25 m, 90 m...", font_size=16, color="#555555", bullet=True)
add_para(tf, "Extent: the geographic area covered", font_size=16, color="#555555", bullet=True)
add_para(tf, "Bands: one value per band per cell (DEM = 1 band, satellite = 3+ bands)", font_size=16, color="#555555", bullet=True)
add_para(tf, "NoData value: marks cells with no valid data (often -9999)", font_size=16, color="#555555", bullet=True)
add_para(tf, "CRS: the coordinate reference system", font_size=16, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.8, 5.5)
add_para(tf2, "Affine Transform", font_size=18, bold=True, color=RED)
add_para(tf2, "Maps pixel (row, col) to geographic coordinates:", font_size=16, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "x = origin_x + col × pixel_width", font_size=15, color="#555555")
add_para(tf2, "y = origin_y + row × pixel_height", font_size=15, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "This is how the computer knows WHERE each cell is on Earth.", font_size=16, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "In Python: rioxarray.open_rasterio() reads rasters into xarray DataArrays with CRS and transform built in.",
         font_size=15, bold=True, color=BLUE)
add_notes(sl,
    "Going deeper than Lecture 1's overview.\n"
    "- Cell size determines detail vs file size trade-off.\n"
    "- Bands: DEM has 1 band (elevation), satellite RGB has 3, multispectral has 4+.\n"
    "- NoData: critical — -9999 in a DEM means 'no measurement', not '-9999 m elevation'.\n"
    "- Affine transform: the mathematical mapping from pixel to coordinate space.\n"
    "- Students don't need to memorise the affine formula, but should understand the concept.")


# ── Slide 9: Resolution Matters (figure) ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Resolution Matters — Same Area, Different Cell Sizes",
            font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L03_resolution_comparison.png"), 0.8, 1.0, width=11.5)
tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.2)
add_para(tf, "Finer resolution = more detail but larger files and slower processing.",
         font_size=16, bold=True, color=RED)
add_para(tf, "The resolution you need depends on the analysis — fitness-for-purpose applies to rasters too.",
         font_size=15, color="#555555")
add_notes(sl,
    "The figure shows dramatic detail loss as resolution decreases.\n"
    "- At 5 m: you can see the river channel and small terrain features.\n"
    "- At 25 m: major features visible but detail is smoothed.\n"
    "- At 100 m: the landscape is a blur — fine for national overview, useless for site design.\n"
    "- Real data: LINZ 1 m LiDAR vs SRTM 30 m vs national 25 m DEM.\n"
    "- File size: a 1 m DEM of Christchurch is ~4 GB; at 25 m it's ~6 MB.")


# ── Slide 10: Multi-band Rasters ──────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Multi-Band Rasters — More Than One Value Per Cell",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 5.8, 5.5)
add_para(tf, "Single-band rasters:", font_size=20, bold=True, color=TEAL)
add_para(tf, "DEM — one elevation value per cell", font_size=16, color="#555555", bullet=True)
add_para(tf, "Land use classification — one class code per cell", font_size=16, color="#555555", bullet=True)
add_para(tf, "Slope, aspect, curvature — derived from DEM", font_size=16, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.8, 5.5)
add_para(tf2, "Multi-band rasters:", font_size=20, bold=True, color=RED)
add_para(tf2, "Satellite imagery (RGB) — 3 bands: Red, Green, Blue", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Multispectral — 4+ bands (adds near-infrared, SWIR)", font_size=16, color="#555555", bullet=True)
add_para(tf2, "LiDAR returns — first return, last return, intensity", font_size=16, color="#555555", bullet=True)
add_para(tf2, "", font_size=8)
add_para(tf2, "In Python:", font_size=17, bold=True, color=DARK)
add_para(tf2, "Band 1: data.sel(band=1)", font_size=15, color="#555555")
add_para(tf2, "All bands: data.values has shape (bands, rows, cols)", font_size=15, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "In this course: mostly single-band rasters (DEMs).\nMulti-band for awareness only.",
         font_size=15, color="#888888")
add_notes(sl,
    "Expand students' understanding beyond single-band DEMs.\n"
    "- Satellite imagery: each pixel has 3+ values (one per spectral band).\n"
    "- LiDAR: first return = canopy top, last return = ground surface.\n"
    "- In rioxarray: data.sel(band=1) gives you the first band.\n"
    "- For this course: they'll mostly use single-band DEMs, but should know multi-band exists.\n"
    "- Exam: 'What is the difference between a single-band and multi-band raster?'")


# ── Slide 11: DEMO ─────────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0, "LIVE DEMO", font_size=44, bold=True, color=WHITE,
            alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 3.5, 11.5, 0.8, "L03_VectorRaster.html",
            font_size=24, color=TEAL, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 4.8, 11.5, 1.2,
            "Compare vector features (buildings, roads, rivers) with raster layers (DEM, satellite)\n"
            "on the same map. See how the same landscape is represented in both models.",
            font_size=18, color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "DEMO TIME — open L03_VectorRaster.html in the browser.\n"
    "- Toggle between vector and raster layers for the same area.\n"
    "- Show: vector buildings have exact outlines; raster shows them as coloured pixels.\n"
    "- Show: DEM raster has smooth continuous elevation; vector contours are discrete lines.\n"
    "- Key moment: 'Zoom in close — which model looks better? Now zoom out — which is faster?'\n"
    "- Let students explore on their laptops if time allows.")


# ── Slide 12: Spatial Data Formats (figure) ───────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Spatial Data Formats",
            font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L03_format_comparison.png"), 0.8, 0.9, width=11.5)
tf = add_rich_textbox(sl, 0.8, 6.0, 11.5, 1.0)
add_para(tf, "For this course: GeoPackage for vector data, GeoTIFF for raster data.",
         font_size=16, bold=True, color=BLUE)
add_notes(sl,
    "Walk through the format comparison chart.\n"
    "- GeoPackage: best all-round vector format. Single file, multi-layer, full attribute types.\n"
    "- Shapefile: legacy format — still everywhere but limited (no multi-layer, 10-char field names).\n"
    "- GeoJSON: web-friendly, human-readable, but slow for large files.\n"
    "- GeoTIFF: standard for rasters, supports CRS and NoData.\n"
    "- Key message: GeoPackage + GeoTIFF is the modern recommended combo.")


# ── Slide 13: GeoPackage Deep Dive ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "GeoPackage — The Recommended Format",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 5.8, 5.5)
add_para(tf, "Why GeoPackage?", font_size=20, bold=True, color=TEAL)
add_para(tf, "Single file (.gpkg) — no more .shp + .dbf + .shx + .prj chaos", font_size=16, color="#555555", bullet=True)
add_para(tf, "Multiple layers in one file", font_size=16, color="#555555", bullet=True)
add_para(tf, "Full attribute types (date, boolean, long text)", font_size=16, color="#555555", bullet=True)
add_para(tf, "No file size limits (Shapefile = 2 GB max)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Open standard (OGC) — not proprietary", font_size=16, color="#555555", bullet=True)
add_para(tf, "SQLite database under the hood — fast queries", font_size=16, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.8, 5.5)
add_para(tf2, "Shapefile limitations:", font_size=20, bold=True, color=RED)
add_para(tf2, "Multiple files required (.shp, .dbf, .shx, .prj, .cpg...)", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Field names limited to 10 characters", font_size=16, color="#555555", bullet=True)
add_para(tf2, "No null values — uses workarounds", font_size=16, color="#555555", bullet=True)
add_para(tf2, "2 GB file size limit", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Single geometry type per file", font_size=16, color="#555555", bullet=True)
add_para(tf2, "", font_size=8)
add_para(tf2, "Shapefile is everywhere because it's old, not because it's good.",
         font_size=16, bold=True, color=RED)
add_notes(sl,
    "Make the case for GeoPackage — students should use it by default.\n"
    "- The Shapefile 'multiple files' problem is real: email a .shp without the .dbf and it's useless.\n"
    "- 10-character field names: 'pipe_material_type' becomes 'pipe_mater'.\n"
    "- GeoPackage is a single file, fully featured, and open standard.\n"
    "- In Lab 1, students will load GeoPackages; in Lab 2, they'll save outputs as GeoPackage.")


# ── Slide 14: Reading Spatial Data in Python ──────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Reading Spatial Data in Python",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Vector data — GeoPandas", font_size=22, bold=True, color=TEAL)
add_para(tf, "import geopandas as gpd", font_size=16, color="#555555")
add_para(tf, "gdf = gpd.read_file(\"pipes.gpkg\")", font_size=16, color="#555555")
add_para(tf, "gdf = gpd.read_file(\"buildings.shp\")", font_size=16, color="#555555")
add_para(tf, "gdf = gpd.read_file(\"zones.geojson\")", font_size=16, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "One function reads all vector formats — GeoPandas auto-detects the driver.", font_size=15, color="#888888")
add_para(tf, "", font_size=10)
add_para(tf, "Raster data — rioxarray", font_size=22, bold=True, color=RED)
add_para(tf, "import rioxarray", font_size=16, color="#555555")
add_para(tf, "dem = rioxarray.open_rasterio(\"elevation.tif\")", font_size=16, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Returns an xarray DataArray with CRS, transform, and NoData built in.", font_size=15, color="#888888")
add_para(tf, "", font_size=8)
add_para(tf, "These two lines are the starting point of every lab.", font_size=18, bold=True, color=BLUE)
add_notes(sl,
    "Practical slide — students will use these exact commands in labs.\n"
    "- gpd.read_file() is the one function for all vector formats. No need to specify 'driver'.\n"
    "- rioxarray.open_rasterio() for all raster formats.\n"
    "- Both automatically read CRS, extent, and metadata.\n"
    "- Tip: gdf.crs tells you the CRS; dem.rio.crs for rasters.\n"
    "- This connects directly to Lab 1 where they'll use these commands.")


# ── Slide 15: Creating Geometry from Coordinates ──────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Creating Geometry from Coordinates",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "What if your data is just a CSV with lat/lon columns?", font_size=20, bold=True, color=TEAL)
add_para(tf, "", font_size=6)
add_para(tf, "import pandas as pd", font_size=16, color="#555555")
add_para(tf, "import geopandas as gpd", font_size=16, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "df = pd.read_csv(\"sensors.csv\")", font_size=16, color="#555555")
add_para(tf, "gdf = gpd.GeoDataFrame(", font_size=16, color="#555555")
add_para(tf, "    df,", font_size=16, color="#555555")
add_para(tf, "    geometry=gpd.points_from_xy(df.longitude, df.latitude),", font_size=16, color="#555555")
add_para(tf, "    crs=\"EPSG:4326\"", font_size=16, color="#555555")
add_para(tf, ")", font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "gpd.points_from_xy() converts x/y columns to Point geometries.", font_size=16, color="#555555")
add_para(tf, "You MUST set the CRS — otherwise GeoPandas doesn't know where the points are.", font_size=16, bold=True, color=RED)
add_notes(sl,
    "Very practical — students will need this in labs.\n"
    "- Many datasets come as CSV with lat/lon columns.\n"
    "- gpd.points_from_xy() creates Point geometry from numeric columns.\n"
    "- CRITICAL: you must set CRS. 'EPSG:4326' = WGS84 (lat/lon from GPS).\n"
    "- Common mistake: forgetting to set CRS, then spatial operations silently fail.\n"
    "- Connects to Lecture 4: CRS in depth.")


# ── Slide 16: Engineering Decision — Vector vs Raster ─────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Engineering Decision: Choosing Vector vs Raster",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Scenario: Flood assessment for a new housing development", font_size=20, bold=True, color=TEAL)
add_para(tf, "", font_size=8)
add_para(tf, "You need:", font_size=18, color=DARK)
add_para(tf, "Terrain — raster DEM (continuous surface, flow modelling)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Rainfall — raster (spatially varying precipitation)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Buildings — vector (exact footprints for exposure analysis)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Flood zone — vector polygon (regulatory boundary)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Pipes — vector lines (stormwater network)", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Most real projects use BOTH models together.", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "The analysis pipeline: raster terrain → raster flow model → vector flood polygon → vector building intersection",
         font_size=15, color="#555555")
add_para(tf, "Converting between models (rasterize / vectorize) is a key GIS skill.", font_size=15, color="#555555")
add_notes(sl,
    "Bring it together: in practice, you use BOTH models.\n"
    "- Walk through the flood assessment pipeline step by step.\n"
    "- Raster for continuous fields (terrain, rainfall) and flow modelling.\n"
    "- Vector for discrete features (buildings, pipes, zone boundaries).\n"
    "- The handoff: raster flood depth → vectorise flood extent → intersect with buildings.\n"
    "- This is exactly what Lab 3 (flood modelling) does.")


# ── Slide 17: Data Quality Revisited ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Data Quality Revisited — Format and Model Matter",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "How format and model choices affect data quality:", font_size=18, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Resolution: a 100 m DEM can't resolve a 10 m-wide channel", font_size=17, color="#555555", bullet=True)
add_para(tf, "Generalisation: simplifying a polygon loses area accuracy", font_size=17, color="#555555", bullet=True)
add_para(tf, "Conversion: rasterising a vector polygon introduces staircase edges", font_size=17, color="#555555", bullet=True)
add_para(tf, "Format limits: Shapefile's 10-char field names can truncate metadata", font_size=17, color="#555555", bullet=True)
add_para(tf, "NoData handling: if you ignore -9999 values in a DEM, your average elevation is wrong", font_size=17, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Every modelling choice is a quality trade-off.", font_size=18, bold=True, color=RED)
add_para(tf, "Document your choices: resolution, format, generalisation, conversion method.", font_size=16, color="#555555")
add_notes(sl,
    "Connect back to Lecture 2: data quality is affected by modelling decisions.\n"
    "- Resolution choice: using a coarse DEM for detailed site design = fitness-for-purpose failure.\n"
    "- Rasterising a vector: the staircase effect — round buildings become square.\n"
    "- NoData: a common bug. Students will encounter this in Lab 3.\n"
    "- Format: saving to Shapefile can silently truncate field names and lose data.\n"
    "- Exam connection: 'How does resolution choice affect the accuracy of a flood model?'")


# ── Slide 18: Key Concepts ──────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "KEY CONCEPTS", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Today's Takeaways", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 4.5)
add_para(tf, "1.  Vector: 6 geometry types (Point, MultiPoint, LineString, MultiLineString, Polygon, MultiPolygon)", font_size=18, color=DARK)
add_para(tf, "2.  GeoDataFrame = pandas DataFrame + geometry column — your core data structure", font_size=18, color=DARK)
add_para(tf, "3.  Raster: grid of cells with resolution, bands, NoData, and an affine transform", font_size=18, color=DARK)
add_para(tf, "4.  GeoPackage (vector) and GeoTIFF (raster) are the recommended formats", font_size=18, color=DARK)
add_para(tf, "5.  Most real projects combine both models — the choice depends on the analysis", font_size=18, color=DARK)
add_notes(sl,
    "Recap five takeaways — these map to exam Q3 (Week 2 content).\n"
    "- #1: students should be able to list and describe all six geometry types.\n"
    "- #2: the GeoDataFrame concept is foundational for every lab.\n"
    "- #3: raster internals — resolution, bands, NoData, affine transform.\n"
    "- #4: format choice matters — GeoPackage > Shapefile for vector.\n"
    "- #5: integration — most engineering projects use both vector and raster.")


# ── Slide 19: Discussion ────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Discussion", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.5, 11.5, 1.5,
            "\"A client gives you a Shapefile of pipe assets\n"
            "last updated in 2015. What do you do?\"",
            font_size=24, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 4.0, 11.5, 3.0)
add_para(tf, "Consider:", font_size=18, color="#555555")
add_para(tf, "What data quality checks from Lecture 2 apply here?", font_size=16, color="#888888", bullet=True)
add_para(tf, "What are the Shapefile format limitations you should watch for?", font_size=16, color="#888888", bullet=True)
add_para(tf, "Would you convert to GeoPackage? Why or why not?", font_size=16, color="#888888", bullet=True)
add_para(tf, "How would you handle the 2015 timestamp — is it still usable?", font_size=16, color="#888888", bullet=True)
add_notes(sl,
    "2-3 minutes in pairs, then full-class discussion.\n"
    "- Good answers: apply the data quality checklist (source, date, accuracy, completeness, CRS).\n"
    "- Shapefile limitations: check for truncated field names, missing .prj file.\n"
    "- Convert to GeoPackage for better attribute handling.\n"
    "- 2015 timestamp: depends on how fast the network changes — some pipes are 50+ years old.\n"
    "- This integrates Lectures 2 and 3: quality + format + temporal currency.")


# ── Slide 20: Next Up ──────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.5, 11.5, 1.0, "Next Up", font_size=20, color="#aabbc8",
            alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 2.5, 11.5, 1.0, "Lecture 4: Coordinate Reference Systems",
            font_size=28, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 4.0, 11.5, 1.0,
            "Lab 2: Vector Analysis — Spatial Joins & Overlays",
            font_size=20, color=TEAL, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 5.5, 11.5, 0.5,
            "Quiz 1 closes this week — Quiz 2 opens after Lab 2",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Preview: Lecture 4 covers CRS — the system that locates your data on Earth.\n"
    "- CRS mismatches are the #1 source of GIS errors (foreshadowed in Lecture 2).\n"
    "- Lab 2 is vector analysis — spatial joins and overlays using GeoPandas.\n"
    "- Quiz 1 closes this week — remind students to complete it.\n"
    "- Quiz 2 opens after Lab 2 — covers Lectures 3, 4, and Lab 2.")


# Save
pptx_path = os.path.join("Lectures", "Lecture03_SpatialDataModels.pptx")
prs.save(pptx_path)
print(f"\nSaved: {pptx_path} ({len(prs.slides)} slides)")


# ════════════════════════════════════════════════════════════════════════════
# PART 3: LECTURE NOTES (Word)
# ════════════════════════════════════════════════════════════════════════════

doc = Document()
for section in doc.sections:
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(2.5)

style = doc.styles["Normal"]
style.font.name = "Calibri"
style.font.size = DocPt(11)
style.paragraph_format.space_after = DocPt(4)
style.paragraph_format.line_spacing = 1.15

h = doc.add_heading("Lecture 3 — Spatial Data Models", level=1)
for run in h.runs:
    run.font.color.rgb = DocRGB(15, 52, 96)

p = doc.add_paragraph()
run = p.add_run("Instructor Notes")
run.bold = True
run.font.size = DocPt(14)
run.font.color.rgb = DocRGB(0, 180, 216)

doc.add_paragraph("")

meta = [
    ("Duration", "50 minutes (30 min lecture + 15 min demo + 5 min discussion)"),
    ("Slides", "20"),
    ("Demo", "L03_VectorRaster.html"),
    ("Week", "2 of 5 (first lecture this week)"),
    ("Prerequisite", "Lectures 1 & 2 — students should know vector vs raster basics and data quality dimensions."),
]
for label, value in meta:
    p = doc.add_paragraph()
    run = p.add_run(f"{label}: ")
    run.bold = True
    p.add_run(value)

doc.add_paragraph("")

notes = [
    ("Slide 1: Title",
     "Welcome to Week 2. This is Lecture 3 — Spatial Data Models. We introduced vector and raster "
     "briefly in Lecture 1; now we go deeper into how spatial data is actually structured. "
     "By the end, students should understand HOW data is structured, not just WHAT it is."),

    ("Slide 2: Opening — The Representation Problem",
     "The core theme: every spatial dataset is a simplification of reality. "
     "Ask: 'What information is lost when you draw a building as a polygon outline?' "
     "(Height, internal layout, materials, 3D shape.) The choice of data model determines "
     "what questions you can answer."),

    ("Slide 3: Vector Data Model — Deeper",
     "Bridge from Lecture 1. Students know vector = points/lines/polygons — now go deeper. "
     "Key concept: geometry + attributes. Every feature is a shape plus a row of data. "
     "Introduce Multi-geometries: NZ is a MultiPolygon. Polygons can have holes."),

    ("Slide 4: Geometry Types in Detail",
     "Walk through all six panels in the figure. Stress that MultiPoint is ONE feature with "
     "multiple locations. LineString vertices are ordered — direction matters. "
     "Polygon is a closed ring that can have holes. "
     "MultiPolygon: countries like NZ, Indonesia, Philippines."),

    ("Slide 5: The GeoDataFrame",
     "The most important data structure in the course. A GeoDataFrame IS a pandas DataFrame "
     "with a geometry column. Everything from ENCN204 pandas works: filtering, grouping, merging. "
     "The geometry column is the only new concept — it enables spatial operations."),

    ("Slide 6: Scale Dependence",
     "The same river is a line at 1:100k but a polygon at 1:5k. "
     "The geometry type must match the scale and purpose of analysis. "
     "Students will encounter this with LINZ data: Topo50 rivers are lines, "
     "Topo250 may be different. Connects to fitness-for-purpose from Lecture 2."),

    ("Slide 7: Scale Screenshots",
     "Placeholder slide for author to add screenshots showing the same feature at different scales. "
     "Best option: the Avon River in Christchurch at 1:50k (line) and 1:2k (polygon). "
     "If no screenshot is available, describe verbally and move on."),

    ("Slide 8: Raster Model in Depth",
     "Going deeper than Lecture 1. Key components: cell size, extent, bands, NoData, CRS, "
     "and the affine transform. NoData is critical: -9999 means 'no measurement', not a real value. "
     "Affine transform maps pixels to coordinates — students don't need to memorise the formula "
     "but should understand the concept."),

    ("Slide 9: Resolution Matters",
     "The figure shows dramatic detail loss as resolution decreases. "
     "At 5 m you see the channel; at 100 m it's a blur. "
     "Real data comparison: LINZ 1 m LiDAR vs SRTM 30 m. "
     "File size: 1 m DEM of Christchurch is ~4 GB; at 25 m it's ~6 MB. "
     "Fitness-for-purpose applies to raster resolution too."),

    ("Slide 10: Multi-Band Rasters",
     "Expand beyond single-band DEMs. Satellite imagery has 3+ bands. "
     "LiDAR has first return, last return, intensity. "
     "In rioxarray: data.sel(band=1). For this course mostly single-band DEMs; "
     "multi-band for awareness."),

    ("Slide 11: LIVE DEMO",
     "Open L03_VectorRaster.html. Toggle between vector and raster layers for the same area. "
     "Show: vector buildings have exact outlines vs raster pixels. "
     "Key moment: zoom in (vector looks better) vs zoom out (raster renders faster). "
     "Let students explore on their laptops."),

    ("Slide 12: Spatial Data Formats",
     "Walk through the format comparison chart. GeoPackage: best all-round vector format. "
     "Shapefile: legacy, limited. GeoJSON: web-friendly but slow for large files. "
     "GeoTIFF: standard for rasters. Key message: GeoPackage + GeoTIFF = modern recommended combo."),

    ("Slide 13: GeoPackage Deep Dive",
     "Make the case for GeoPackage over Shapefile. Single file vs multiple files. "
     "Full attribute types vs 10-character field names. No size limits. "
     "Shapefile is everywhere because it's old, not because it's good. "
     "Students will load GeoPackages in Lab 1 and save outputs as GeoPackage in Lab 2."),

    ("Slide 14: Reading Spatial Data in Python",
     "Practical commands for labs. gpd.read_file() for all vector formats. "
     "rioxarray.open_rasterio() for rasters. Both auto-detect format and read CRS. "
     "These two lines are the starting point of every lab."),

    ("Slide 15: Creating Geometry from Coordinates",
     "Common scenario: CSV with lat/lon columns. Use gpd.points_from_xy(). "
     "Critical: must set CRS — EPSG:4326 for WGS84 GPS coordinates. "
     "Common mistake: forgetting CRS, then spatial operations fail silently."),

    ("Slide 16: Engineering Decision — Flood Assessment",
     "Bring it together: flood assessment uses both vector and raster. "
     "Raster for terrain and rainfall, vector for buildings and zone boundaries. "
     "The pipeline: raster DEM -> raster flow model -> vector flood polygon -> vector building intersection. "
     "This is exactly what Lab 3 does."),

    ("Slide 17: Data Quality Revisited",
     "Connect to Lecture 2: modelling choices affect quality. "
     "Resolution, generalisation, raster-vector conversion, format limits, NoData handling. "
     "Every choice is a quality trade-off that should be documented."),

    ("Slide 18: Key Concepts",
     "Five takeaways mapping to exam Q3. Geometry types, GeoDataFrame, raster internals, "
     "format comparison, and the integration of both models."),

    ("Slide 19: Discussion",
     "Scenario: 'Client gives you a 2015 Shapefile of pipe assets.' "
     "Integrates Lectures 2 and 3: quality checks + format limitations + temporal currency. "
     "Good answers: apply checklist, watch for Shapefile limits, consider converting to GeoPackage, "
     "assess whether 2015 data is current enough."),

    ("Slide 20: Next Up",
     "Lecture 4: CRS — the system that locates your data on Earth. "
     "CRS mismatches are the #1 GIS error (foreshadowed in Lecture 2). "
     "Lab 2: vector analysis with spatial joins and overlays. "
     "Quiz 1 closes this week; Quiz 2 opens after Lab 2."),
]

for slide_title, note in notes:
    h = doc.add_heading(slide_title, level=2)
    for run in h.runs:
        run.font.color.rgb = DocRGB(15, 52, 96)
        run.font.size = DocPt(13)
    doc.add_paragraph(note)
    doc.add_paragraph("")

notes_path = os.path.join("Lectures", "notes", "Lecture03_Notes.docx")
doc.save(notes_path)
print(f"Saved: {notes_path}")
print("\nDone! Lecture 03 complete.")
