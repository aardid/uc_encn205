"""
Build Lecture 06: Vector Analysis

Generates:
  - Figures as PNG in Lectures/figures/L06_*.png
  - PowerPoint: Lectures/Lecture06_VectorAnalysis.pptx (20 slides)
  - Lecture notes: Lectures/notes/Lecture06_Notes.docx

Target: 20 slides, ~30 min lecture + 15 min demo + 5 min discussion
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
GISC_IMG = os.path.join("GISC101", "extracted_images")
os.makedirs(FIG_DIR, exist_ok=True)
os.makedirs(os.path.join("Lectures", "notes"), exist_ok=True)


# ════════════════════════════════════════════════════════════════════════════
# PART 1: GENERATE FIGURES
# ════════════════════════════════════════════════════════════════════════════

def fig_spatial_join():
    """Diagram showing points joined to polygons based on location."""
    fig, axes = plt.subplots(1, 3, figsize=(14, 5),
                             gridspec_kw={"width_ratios": [1, 0.15, 1.2]})

    # --- Left panel: Points + Polygons ---
    ax = axes[0]
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.set_aspect("equal")

    # Draw polygons (zones)
    zone_a = MplPoly([(0.5, 0.5), (5, 0.5), (5, 5), (0.5, 5)],
                     facecolor="#28a745", alpha=0.25, edgecolor="#155724", linewidth=2)
    zone_b = MplPoly([(5, 0.5), (9.5, 0.5), (9.5, 5), (5, 5)],
                     facecolor="#ffc107", alpha=0.25, edgecolor="#856404", linewidth=2)
    zone_c = MplPoly([(0.5, 5), (9.5, 5), (9.5, 9.5), (0.5, 9.5)],
                     facecolor="#00b4d8", alpha=0.25, edgecolor="#006d83", linewidth=2)
    ax.add_patch(zone_a)
    ax.add_patch(zone_b)
    ax.add_patch(zone_c)
    ax.text(2.75, 4.6, "Zone A", ha="center", fontsize=11, fontweight="bold", color="#155724")
    ax.text(7.25, 4.6, "Zone B", ha="center", fontsize=11, fontweight="bold", color="#856404")
    ax.text(5, 9.1, "Zone C", ha="center", fontsize=11, fontweight="bold", color="#006d83")

    # Draw points (buildings)
    np.random.seed(42)
    pts_x = [1.5, 3.5, 2.0, 6.5, 8.0, 7.5, 1.5, 5.5, 8.5, 3.0]
    pts_y = [2.0, 3.5, 1.5, 2.5, 4.0, 1.5, 7.0, 7.5, 8.0, 6.5]
    labels = ["P1", "P2", "P3", "P4", "P5", "P6", "P7", "P8", "P9", "P10"]
    ax.scatter(pts_x, pts_y, c=RED, s=100, zorder=5, edgecolors="k", linewidths=0.8)
    for x, y, lb in zip(pts_x, pts_y, labels):
        ax.text(x + 0.3, y + 0.25, lb, fontsize=8, color="#333333", fontweight="bold")

    ax.set_title("Points + Polygons", fontsize=13, fontweight="bold", color=BLUE)
    ax.set_xticks([])
    ax.set_yticks([])
    for spine in ax.spines.values():
        spine.set_color("#cccccc")

    # --- Middle panel: Arrow ---
    ax = axes[1]
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 10)
    ax.axis("off")
    ax.annotate("", xy=(0.8, 5), xytext=(0.2, 5),
                arrowprops=dict(arrowstyle="-|>", color=BLUE, lw=3))
    ax.text(0.5, 4.0, "gpd.sjoin()", ha="center", fontsize=10, fontweight="bold",
            color=BLUE, rotation=0)

    # --- Right panel: Merged table ---
    ax = axes[2]
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.axis("off")

    # Determine zones for each point
    zones = []
    for x, y in zip(pts_x, pts_y):
        if y >= 5:
            zones.append("Zone C")
        elif x < 5:
            zones.append("Zone A")
        else:
            zones.append("Zone B")

    # Draw table
    headers = ["point_id", "value", "zone"]
    col_x = [1.0, 4.0, 7.0]
    header_y = 9.2
    for cx, hdr in zip(col_x, headers):
        ax.text(cx, header_y, hdr, fontsize=10, fontweight="bold", color=WHITE,
                ha="center", va="center",
                bbox=dict(boxstyle="round,pad=0.3", facecolor=BLUE, edgecolor="none"))

    values = [12, 7, 19, 5, 23, 8, 15, 11, 3, 20]
    for i, (lb, val, zone) in enumerate(zip(labels, values, zones)):
        row_y = 8.3 - i * 0.8
        zone_color = {"Zone A": "#28a745", "Zone B": "#ffc107", "Zone C": "#00b4d8"}[zone]
        bg_color = "#f8f8f8" if i % 2 == 0 else "#ffffff"
        ax.text(col_x[0], row_y, lb, fontsize=9, ha="center", va="center", color="#333333")
        ax.text(col_x[1], row_y, str(val), fontsize=9, ha="center", va="center", color="#333333")
        ax.text(col_x[2], row_y, zone, fontsize=9, ha="center", va="center", color=zone_color,
                fontweight="bold")

    # Table lines
    ax.axhline(y=8.7, xmin=0.0, xmax=0.9, color="#cccccc", linewidth=1)

    ax.set_title("Result: Points with Zone Attribute", fontsize=13, fontweight="bold", color=BLUE)

    fig.suptitle("Spatial Join — gpd.sjoin(points, polygons, predicate='within')",
                 fontsize=15, fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L06_spatial_join.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_buffer_workflow():
    """3-step diagram: original features -> buffer zone -> features within buffer."""
    fig, axes = plt.subplots(1, 3, figsize=(14, 4.5))

    # --- Step 1: Original features ---
    ax = axes[0]
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.set_aspect("equal")

    # Road (line)
    road_x = [1, 3, 5, 7, 9]
    road_y = [5, 5.5, 5, 4.5, 5]
    ax.plot(road_x, road_y, color="#333333", linewidth=3, label="Road")

    # Buildings (points)
    bldg_x = [2, 3.5, 5, 6.5, 8, 1.5, 4, 7, 9, 2.5]
    bldg_y = [7, 3, 8, 2, 7, 2, 6.5, 8, 3, 8.5]
    ax.scatter(bldg_x, bldg_y, c=RED, s=80, zorder=5, edgecolors="k",
              linewidths=0.8, marker="s", label="Buildings")

    ax.set_title("Step 1: Original Features", fontsize=12, fontweight="bold", color=BLUE)
    ax.legend(loc="lower right", fontsize=8, framealpha=0.9)
    ax.set_xticks([])
    ax.set_yticks([])
    for spine in ax.spines.values():
        spine.set_color("#cccccc")

    # --- Step 2: Buffer zone ---
    ax = axes[1]
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.set_aspect("equal")

    ax.plot(road_x, road_y, color="#333333", linewidth=3)
    ax.scatter(bldg_x, bldg_y, c=RED, s=80, zorder=5, edgecolors="k",
              linewidths=0.8, marker="s")

    # Buffer zone (shaded area around road)
    buffer_upper_y = [y + 2 for y in road_y]
    buffer_lower_y = [y - 2 for y in road_y]
    ax.fill_between(road_x, buffer_lower_y, buffer_upper_y,
                    alpha=0.2, color=TEAL, edgecolor=TEAL, linewidth=2, linestyle="--",
                    label="200m buffer")

    ax.set_title("Step 2: Create Buffer Zone", fontsize=12, fontweight="bold", color=BLUE)
    ax.legend(loc="lower right", fontsize=8, framealpha=0.9)
    ax.set_xticks([])
    ax.set_yticks([])
    for spine in ax.spines.values():
        spine.set_color("#cccccc")

    # --- Step 3: Features within buffer ---
    ax = axes[2]
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.set_aspect("equal")

    ax.plot(road_x, road_y, color="#333333", linewidth=3)
    ax.fill_between(road_x, buffer_lower_y, buffer_upper_y,
                    alpha=0.1, color=TEAL, edgecolor=TEAL, linewidth=1.5, linestyle="--")

    # Determine which buildings are inside buffer
    for bx, by in zip(bldg_x, bldg_y):
        # Interpolate road y at this x
        road_y_at_x = np.interp(bx, road_x, road_y)
        inside = abs(by - road_y_at_x) <= 2.0
        if inside:
            ax.scatter(bx, by, c="#28a745", s=100, zorder=5, edgecolors="k",
                      linewidths=1.2, marker="s")
        else:
            ax.scatter(bx, by, c="#cccccc", s=60, zorder=4, edgecolors="#999999",
                      linewidths=0.8, marker="s")

    # Legend
    ax.scatter([], [], c="#28a745", s=80, marker="s", edgecolors="k", label="Within buffer")
    ax.scatter([], [], c="#cccccc", s=60, marker="s", edgecolors="#999999", label="Outside buffer")

    ax.set_title("Step 3: Identify Features", fontsize=12, fontweight="bold", color=BLUE)
    ax.legend(loc="lower right", fontsize=8, framealpha=0.9)
    ax.set_xticks([])
    ax.set_yticks([])
    for spine in ax.spines.values():
        spine.set_color("#cccccc")

    fig.suptitle("Buffer Analysis Workflow", fontsize=15, fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L06_buffer_workflow.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_overlay_operations():
    """3-panel: intersection, union, difference of two polygon layers."""
    fig, axes = plt.subplots(1, 3, figsize=(14, 4.5))

    # Define two overlapping polygons
    poly_a_coords = [(1, 1), (6, 1), (6, 7), (1, 7)]
    poly_b_coords = [(4, 3), (9, 3), (9, 9), (4, 9)]

    # Intersection region
    intersect_coords = [(4, 3), (6, 3), (6, 7), (4, 7)]

    titles = ["Intersection", "Union", "Difference (A - B)"]

    for idx, ax in enumerate(axes):
        ax.set_xlim(0, 10)
        ax.set_ylim(0, 10)
        ax.set_aspect("equal")

        if idx == 0:  # Intersection
            # Show both outlines, highlight overlap
            a = MplPoly(poly_a_coords, facecolor="none", edgecolor=BLUE, linewidth=2, linestyle="--")
            b = MplPoly(poly_b_coords, facecolor="none", edgecolor=RED, linewidth=2, linestyle="--")
            inter = MplPoly(intersect_coords, facecolor="#28a745", alpha=0.5, edgecolor="#155724", linewidth=2.5)
            ax.add_patch(a)
            ax.add_patch(b)
            ax.add_patch(inter)
            ax.text(3.5, 4.0, "A", fontsize=14, fontweight="bold", color=BLUE, ha="center")
            ax.text(7.5, 6.0, "B", fontsize=14, fontweight="bold", color=RED, ha="center")
            ax.text(5, 5, "A ∩ B", fontsize=11, fontweight="bold", color="#155724", ha="center",
                    bbox=dict(facecolor="white", alpha=0.7, edgecolor="none"))

        elif idx == 1:  # Union
            a = MplPoly(poly_a_coords, facecolor=BLUE, alpha=0.3, edgecolor=BLUE, linewidth=2)
            b = MplPoly(poly_b_coords, facecolor=RED, alpha=0.3, edgecolor=RED, linewidth=2)
            ax.add_patch(a)
            ax.add_patch(b)
            ax.text(3.0, 3.5, "A", fontsize=14, fontweight="bold", color=BLUE, ha="center")
            ax.text(7.5, 6.5, "B", fontsize=14, fontweight="bold", color=RED, ha="center")
            ax.text(5, 1.5, "A ∪ B (all geometry)", fontsize=10, fontweight="bold",
                    color="#333333", ha="center")

        elif idx == 2:  # Difference A - B
            # A minus intersection
            from matplotlib.path import Path
            # Draw A filled
            a = MplPoly(poly_a_coords, facecolor=BLUE, alpha=0.4, edgecolor=BLUE, linewidth=2)
            # Draw B outline
            b = MplPoly(poly_b_coords, facecolor="none", edgecolor=RED, linewidth=2, linestyle="--")
            # Draw intersection as white to "cut" it
            inter = MplPoly(intersect_coords, facecolor="white", alpha=0.9, edgecolor="#999999", linewidth=1.5)
            ax.add_patch(a)
            ax.add_patch(inter)
            ax.add_patch(b)
            ax.text(2.5, 4.0, "A - B", fontsize=12, fontweight="bold", color=BLUE, ha="center")
            ax.text(7.5, 6.0, "B", fontsize=14, fontweight="bold", color=RED, ha="center")

        ax.set_title(titles[idx], fontsize=13, fontweight="bold", color=BLUE)
        ax.set_xticks([])
        ax.set_yticks([])
        for spine in ax.spines.values():
            spine.set_color("#cccccc")

    # Legend
    leg_a = mpatches.Patch(facecolor=BLUE, alpha=0.3, edgecolor=BLUE, label="Layer A")
    leg_b = mpatches.Patch(facecolor=RED, alpha=0.3, edgecolor=RED, label="Layer B")
    fig.legend(handles=[leg_a, leg_b], loc="lower center", ncol=2, fontsize=10,
               frameon=False, bbox_to_anchor=(0.5, -0.02))

    fig.suptitle("Overlay Operations — gpd.overlay(A, B, how=...)",
                 fontsize=15, fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L06_overlay_operations.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_dissolve():
    """Before/after: many small polygons with categories -> dissolved by category."""
    fig, axes = plt.subplots(1, 2, figsize=(12, 5),
                             gridspec_kw={"width_ratios": [1, 1]})

    np.random.seed(7)

    # Colour map for categories
    cat_colors = {"Residential": "#28a745", "Commercial": "#ffc107",
                  "Industrial": "#dc3545", "Park": "#00b4d8"}
    categories = list(cat_colors.keys())

    # --- Left: Many small polygons ---
    ax = axes[0]
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.set_aspect("equal")

    # Create a grid of small polygons
    polys_data = []
    for row in range(5):
        for col in range(5):
            # Assign categories in spatial clusters
            if row < 2 and col < 3:
                cat = "Residential"
            elif row < 2 and col >= 3:
                cat = "Commercial"
            elif row >= 2 and row < 4 and col < 3:
                cat = "Park"
            elif row >= 2 and row < 4 and col >= 3:
                cat = "Industrial"
            else:
                cat = categories[np.random.randint(0, 4)]

            x0, y0 = col * 2, row * 2
            jitter = np.random.uniform(-0.05, 0.05, 8)
            coords = [(x0 + 0.1 + jitter[0], y0 + 0.1 + jitter[1]),
                      (x0 + 1.9 + jitter[2], y0 + 0.1 + jitter[3]),
                      (x0 + 1.9 + jitter[4], y0 + 1.9 + jitter[5]),
                      (x0 + 0.1 + jitter[6], y0 + 1.9 + jitter[7])]
            p = MplPoly(coords, facecolor=cat_colors[cat], alpha=0.5,
                       edgecolor="#333333", linewidth=1.2)
            ax.add_patch(p)
            polys_data.append((cat, coords))

    ax.set_title("Before: 25 Individual Polygons", fontsize=13, fontweight="bold", color=BLUE)
    ax.set_xticks([])
    ax.set_yticks([])
    for spine in ax.spines.values():
        spine.set_color("#cccccc")

    # --- Right: Dissolved polygons ---
    ax = axes[1]
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.set_aspect("equal")

    # Draw dissolved regions as larger merged polygons
    dissolved = {
        "Residential": [(0, 0), (6, 0), (6, 4), (0, 4)],
        "Commercial": [(6, 0), (10, 0), (10, 4), (6, 4)],
        "Park": [(0, 4), (6, 4), (6, 8), (0, 8)],
        "Industrial": [(6, 4), (10, 4), (10, 8), (6, 8)],
    }
    # Add a mixed row at the top
    mixed_top = [
        ("Residential", [(0, 8), (4, 8), (4, 10), (0, 10)]),
        ("Commercial", [(4, 8), (6, 8), (6, 10), (4, 10)]),
        ("Industrial", [(6, 8), (8, 8), (8, 10), (6, 10)]),
        ("Park", [(8, 8), (10, 8), (10, 10), (8, 10)]),
    ]

    for cat, coords in dissolved.items():
        p = MplPoly(coords, facecolor=cat_colors[cat], alpha=0.5,
                   edgecolor="#333333", linewidth=2.5)
        ax.add_patch(p)
        cx = np.mean([c[0] for c in coords])
        cy = np.mean([c[1] for c in coords])
        ax.text(cx, cy, cat, ha="center", va="center", fontsize=9,
                fontweight="bold", color="#333333",
                bbox=dict(facecolor="white", alpha=0.7, edgecolor="none", pad=1))

    for cat, coords in mixed_top:
        p = MplPoly(coords, facecolor=cat_colors[cat], alpha=0.5,
                   edgecolor="#333333", linewidth=2.5)
        ax.add_patch(p)

    ax.set_title("After: Dissolved by Category (4 groups)", fontsize=13, fontweight="bold", color=BLUE)
    ax.set_xticks([])
    ax.set_yticks([])
    for spine in ax.spines.values():
        spine.set_color("#cccccc")

    # Shared legend
    handles = [mpatches.Patch(facecolor=c, alpha=0.5, edgecolor="#333333", label=cat)
               for cat, c in cat_colors.items()]
    fig.legend(handles=handles, loc="lower center", ncol=4, fontsize=10,
               frameon=False, bbox_to_anchor=(0.5, -0.03))

    fig.suptitle("Dissolve — gdf.dissolve(by='land_use', aggfunc='sum')",
                 fontsize=15, fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L06_dissolve.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


print("Generating figures...")
fig_spatial_join()
print("  L06_spatial_join.png")
fig_buffer_workflow()
print("  L06_buffer_workflow.png")
fig_overlay_operations()
print("  L06_overlay_operations.png")
fig_dissolve()
print("  L06_dissolve.png")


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
add_textbox(sl, 0.8, 3.5, 11.5, 1.0, "LECTURE 6", font_size=36, bold=True, color=WHITE)
add_textbox(sl, 0.8, 4.5, 11.5, 0.8, "Vector Analysis",
            font_size=24, color=TEAL)
add_textbox(sl, 0.8, 6.2, 11.5, 0.5, "University of Canterbury  |  Te Whare Wānanga o Waitaha",
            font_size=14, color="#667788")
add_notes(sl,
    "Week 3, Lecture 6 — Vector Analysis.\n"
    "- Today we move from loading and exploring data to combining datasets.\n"
    "- Spatial analysis = answering questions by combining layers.\n"
    "- Everything today builds directly on what you learned in Lab 2.\n"
    "- Demo: buffer analysis for coastal exposure assessment.")


# ── Slide 2: Opening ────────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "The Big Idea", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.2, 11.5, 1.5,
            "Spatial analysis = answering questions by combining datasets.",
            font_size=32, bold=True, color=BLUE, alignment=PP_ALIGN.LEFT)
tf = add_rich_textbox(sl, 0.8, 3.5, 11.5, 3.5)
add_para(tf, "A single dataset tells you what exists.", font_size=20, color="#555555")
add_para(tf, "Combining datasets tells you what matters.", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=12)
add_para(tf, "Today's toolkit:", font_size=18, bold=True, color=DARK)
add_para(tf, "Attribute queries and table joins", font_size=17, color="#555555", bullet=True)
add_para(tf, "Spatial joins (gpd.sjoin)", font_size=17, color="#555555", bullet=True)
add_para(tf, "Overlay operations (gpd.overlay)", font_size=17, color="#555555", bullet=True)
add_para(tf, "Buffers, dissolve, clipping", font_size=17, color="#555555", bullet=True)
add_notes(sl,
    "Frame the whole lecture: we've been loading and looking at data — now we analyse it.\n"
    "- A building dataset tells you where buildings are. A flood zone tells you where flooding occurs.\n"
    "- COMBINING them tells you which buildings are at risk — that's spatial analysis.\n"
    "- Today covers the core vector analysis operations used in nearly every GIS project.\n"
    "- All of these operations are available in GeoPandas.")


# ── Slide 3: Attribute queries ───────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Attribute Queries", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Filter GeoDataFrames using standard pandas syntax:", font_size=20, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "gdf[gdf['material'] == 'AC']                   # exact match", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "gdf[gdf['diameter'] > 200]                     # numeric comparison", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "gdf[gdf['zone'].isin(['R1', 'R2'])]            # membership", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "gdf.query(\"age > 50 and material == 'AC'\")     # query string", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "Key point: filtering by attributes is NOT spatial analysis — it doesn't use geometry.",
         font_size=17, bold=True, color=BLUE)
add_para(tf, "But it's almost always the first step: reduce your data before spatial operations.",
         font_size=16, color="#555555")
add_notes(sl,
    "Quick review — students already know pandas filtering from ENCN204.\n"
    "- The syntax is identical because a GeoDataFrame IS a DataFrame.\n"
    "- Important workflow point: always filter FIRST, then do spatial operations.\n"
    "- Filtering 100k pipes down to 5k before a spatial join is much faster.\n"
    "- This is a non-spatial operation — it only looks at attributes, not geometry.")


# ── Slide 4: Table joins ────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Table Joins — .merge()", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 6.0, 5.5)
add_para(tf, "Links records by a shared column (key):", font_size=20, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "gdf.merge(df, on='pipe_id')      # shared key", font_size=15, color="#555555", bullet=True)
add_para(tf, "gdf.merge(df, left_on='zone_code',", font_size=15, color="#555555", bullet=True)
add_para(tf, "              right_on='code')    # different names", font_size=15, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Join types:", font_size=18, bold=True, color=DARK)
add_para(tf, "inner — only matching rows (default)", font_size=15, color="#555555", bullet=True)
add_para(tf, "left  — keep all rows from the GeoDataFrame", font_size=15, color="#555555", bullet=True)
add_para(tf, "outer — keep all rows from both", font_size=15, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "Common use case:", font_size=18, bold=True, color=TEAL)
add_para(tf2, "", font_size=6)
add_para(tf2, "You have a shapefile of pipes (geometry + pipe_id) and a CSV of "
         "condition ratings (pipe_id + rating + date).", font_size=16, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, ".merge() links the rating data to the spatial data so you can "
         "map pipe condition.", font_size=16, color="#555555")
add_para(tf2, "", font_size=10)
add_para(tf2, "No geometry involved — this is a standard relational join.", font_size=16,
         bold=True, color=BLUE)
add_notes(sl,
    "This is the pandas merge they already know, applied to GeoDataFrames.\n"
    "- Key example: pipes (spatial) + condition data (tabular) joined on pipe_id.\n"
    "- The result is a GeoDataFrame with geometry AND the new attributes.\n"
    "- Make the point: this is NOT spatial — it uses a shared column, not location.\n"
    "- Contrast with spatial join on the next slide.")


# ── Slide 5: Spatial joins (figure) ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Spatial Joins — gpd.sjoin()", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L06_spatial_join.png"), 0.5, 1.0, width=12)
tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.5)
add_para(tf, "Links records by geographic relationship, not by a shared column.",
         font_size=16, bold=True, color=BLUE)
add_para(tf, "Predicates: 'within', 'contains', 'intersects' — choose based on the question.",
         font_size=15, color="#555555")
add_notes(sl,
    "Walk through the figure: points on the left have no zone attribute.\n"
    "- gpd.sjoin checks which polygon each point falls inside.\n"
    "- The result (right) has all point attributes PLUS the zone attribute from the polygon.\n"
    "- No shared column needed — location IS the link.\n"
    "- Three predicates: 'within' (point in polygon), 'contains' (polygon has point), 'intersects' (any overlap).")


# ── Slide 6: Spatial join vs table join ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Spatial Join vs Table Join",
            font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.0)
add_para(tf, "Table Join (.merge)", font_size=22, bold=True, color=TEAL)
add_para(tf, "", font_size=6)
add_para(tf, "Links by shared column (key)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Both tables must have matching IDs", font_size=16, color="#555555", bullet=True)
add_para(tf, "No geometry needed", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Use when: data comes from the same system", font_size=16, bold=True, color="#555555")
add_para(tf, "Example: pipe shapefile + pipe condition CSV", font_size=15, color="#888888")

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.0)
add_para(tf2, "Spatial Join (gpd.sjoin)", font_size=22, bold=True, color=RED)
add_para(tf2, "", font_size=6)
add_para(tf2, "Links by geographic relationship", font_size=16, color="#555555", bullet=True)
add_para(tf2, "No shared column needed", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Both must be GeoDataFrames", font_size=16, color="#555555", bullet=True)
add_para(tf2, "", font_size=8)
add_para(tf2, "Use when: data comes from different sources", font_size=16, bold=True, color="#555555")
add_para(tf2, "Example: buildings + flood zones (different agencies)", font_size=15, color="#888888")

add_textbox(sl, 0.8, 6.5, 11.5, 0.6,
            "Rule of thumb: if the datasets share an ID column, use .merge(). If not, use gpd.sjoin().",
            font_size=16, bold=True, color=BLUE, alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "This is a decision students commonly get wrong.\n"
    "- Table join: same system, shared IDs. Example: pipe geometry + pipe condition table.\n"
    "- Spatial join: different systems, no shared IDs. Example: buildings + flood zones.\n"
    "- ASK the class: 'Pipes + soil type zones — table join or spatial join?' (Spatial — different sources.)\n"
    "- Common mistake: trying to spatial-join data that has a shared ID (wasteful and slower).")


# ── Slide 7: One-to-many problem ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "The One-to-Many Problem",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Warning: gpd.sjoin() can return MORE rows than your input!", font_size=20,
         bold=True, color=RED)
add_para(tf, "", font_size=10)
add_para(tf, "This happens when one feature matches multiple features in the other layer:",
         font_size=18, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "A building that sits on the boundary of two zones -> 2 rows", font_size=16,
         color="#555555", bullet=True)
add_para(tf, "A long pipe that crosses three soil polygons -> 3 rows", font_size=16,
         color="#555555", bullet=True)
add_para(tf, "Overlapping polygons (e.g. flood zones + hazard zones) -> multiple matches", font_size=16,
         color="#555555", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "Always check: len(result) vs len(input)", font_size=18, bold=True, color=TEAL)
add_para(tf, "If result is larger, you have duplicates — decide how to handle them:", font_size=17, color=DARK)
add_para(tf, "Keep all (if you want every relationship)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Drop duplicates (keep first match)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Dissolve/aggregate (sum, mean, count)", font_size=16, color="#555555", bullet=True)
add_notes(sl,
    "This is the #1 gotcha with spatial joins — students will hit this in Lab 3.\n"
    "- Start with 1000 buildings, spatial join with zones, end up with 1050 rows — why?\n"
    "- 50 buildings touched two zone boundaries.\n"
    "- Always check: print(len(result)) vs print(len(input)).\n"
    "- How to handle: depends on the question. Count? Sum? Keep first? Dissolve?")


# ── Slide 8: Overlay operations (figure) ─────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Overlay Operations", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L06_overlay_operations.png"), 0.5, 1.0, width=12)
tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.5)
add_para(tf, "gpd.overlay(gdf1, gdf2, how='intersection')   # also 'union', 'difference', 'symmetric_difference'",
         font_size=14, color="#555555")
add_para(tf, "Unlike sjoin, overlay creates NEW geometries by cutting polygons at boundaries.",
         font_size=16, bold=True, color=BLUE)
add_notes(sl,
    "Key distinction from spatial join: overlay CUTS geometry, sjoin only TAGS it.\n"
    "- Intersection: only the overlapping area — with attributes from BOTH layers.\n"
    "- Union: all geometry, split where layers overlap.\n"
    "- Difference: geometry from A that is NOT in B.\n"
    "- Example: intersection of pipe network and soil zones = pipe segments split by soil type.\n"
    "- This is computationally expensive — always filter first.")


# ── Slide 9: Buffer analysis (figure) ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Buffer Analysis", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L06_buffer_workflow.png"), 0.5, 1.0, width=12)
tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.5)
add_para(tf, "gdf['geometry'] = gdf.geometry.buffer(distance)   # distance in CRS units (metres for NZTM)",
         font_size=14, color="#555555")
add_para(tf, "Creates proximity zones — essential for 'within X metres of...' questions.",
         font_size=16, bold=True, color=BLUE)

# GISC101 image: hospital 10km buffer example
img_path = os.path.join(GISC_IMG, "L11_Analysing_Vector_Data", "L11_p16_img04.png")
if os.path.exists(img_path):
    add_image(sl, img_path, 0.8, 5.8, width=3.5)

# GISC101 image: clipping example
img_path = os.path.join(GISC_IMG, "L11_Analysing_Vector_Data", "L11_p19_img02.png")
if os.path.exists(img_path):
    add_image(sl, img_path, 9.0, 5.8, width=3.5)

add_notes(sl,
    "Walk through the 3-step workflow in the figure.\n"
    "- Step 1: original features (road + buildings).\n"
    "- Step 2: buffer the road by a distance (e.g. 200m for noise zone).\n"
    "- Step 3: identify which buildings fall within the buffer.\n"
    "- CRITICAL: buffer distance is in CRS units. If your CRS is NZTM = metres. If WGS84 = degrees (wrong!).\n"
    "- Always reproject to a projected CRS before buffering.\n"
    "- Real-world examples at bottom: hospital 10km buffer zone (left) and clipping operation (right).")


# ── Slide 10: Buffer + spatial join workflow ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Workflow: Buffer + Spatial Join",
            font_size=28, bold=True, color=BLUE)
add_textbox(sl, 0.8, 1.2, 11.5, 0.6,
            "\"Which buildings are within 100m of the coast?\"",
            font_size=22, bold=True, color=TEAL)
tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 5.0)
add_para(tf, "Step 1:  Load coastline and buildings (check CRS = NZTM)", font_size=18,
         color=DARK, bullet=True)
add_para(tf, "Step 2:  coast_buffer = coastline.buffer(100)     # 100m zone", font_size=18,
         color="#555555", bullet=True)
add_para(tf, "Step 3:  exposed = gpd.sjoin(buildings, coast_buffer, predicate='within')", font_size=18,
         color="#555555", bullet=True)
add_para(tf, "Step 4:  print(f'{len(exposed)} buildings within 100m of coast')", font_size=18,
         color="#555555", bullet=True)
add_para(tf, "", font_size=12)
add_para(tf, "This is the most common spatial analysis pattern in engineering:", font_size=18,
         bold=True, color=BLUE)
add_para(tf, "Buffer a feature of interest -> Spatial join to find what's nearby", font_size=17,
         color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Variations: within 50m of a fault line? Within 500m of a school? Within 1km of a landfill?",
         font_size=16, color="#888888")
add_notes(sl,
    "Walk through step by step — this exact workflow appears in the demo.\n"
    "- Step 1: always check CRS first. Buffer(100) means 100 metres only if CRS is projected.\n"
    "- Step 2: buffer creates a new polygon (the zone) around the coastline.\n"
    "- Step 3: sjoin finds buildings whose geometry is within the buffer polygon.\n"
    "- Step 4: count, map, export — whatever the question needs.\n"
    "- This pattern is the backbone of proximity analysis in engineering.")


# ── Slide 11: LIVE DEMO ─────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0, "LIVE DEMO", font_size=44, bold=True, color=WHITE,
            alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 3.5, 11.5, 0.8, "L06_BufferAnalysis.html",
            font_size=24, color=TEAL, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 4.8, 11.5, 1.2,
            "Buffer a coastline, spatial join buildings, calculate exposure.\n"
            "Interactive — adjust the buffer distance and see results update.",
            font_size=18, color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "DEMO TIME — open L06_BufferAnalysis.html in the browser.\n"
    "- Show the coastline, buildings, and buffer zone.\n"
    "- Adjust buffer distance: 50m, 100m, 200m — watch the count change.\n"
    "- Highlight: the same code pattern from Slide 10, but interactive.\n"
    "- Let students try on their laptops if time allows (~10 min).")


# ── Slide 12: Dissolve and spatial aggregation (figure) ──────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Dissolve and Spatial Aggregation",
            font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L06_dissolve.png"), 0.5, 1.0, width=12)
tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.5)
add_para(tf, "gdf.dissolve(by='land_use', aggfunc='sum')  — merges geometry + aggregates attributes",
         font_size=14, color="#555555")
add_para(tf, "Like SQL GROUP BY but for spatial data — combines geometry and computes statistics.",
         font_size=16, bold=True, color=BLUE)

# GISC101 image: WITHIN vs INTERSECTS comparison — aggregation depends on predicate choice
img_path = os.path.join(GISC_IMG, "L11_Analysing_Vector_Data", "L11_p11_img02.png")
if os.path.exists(img_path):
    add_image(sl, img_path, 8.5, 5.5, width=4.5)

add_notes(sl,
    "Walk through the figure: 25 small polygons on the left, 4 dissolved regions on the right.\n"
    "- dissolve() merges adjacent polygons that share an attribute value.\n"
    "- aggfunc controls what happens to other columns: sum, mean, count, first.\n"
    "- Example: dissolve parcels by zone_type to get total area per zone.\n"
    "- Example: dissolve pipes by material to count km of each type.\n"
    "- Think of it as the spatial version of groupby().agg().\n"
    "- Bottom-right image: WITHIN vs INTERSECTS — the predicate choice affects aggregation results.")


# ── Slide 13: Clipping ──────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Clipping — Extracting Features Within a Boundary",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "gpd.clip(gdf, boundary)   — cuts features to a study area", font_size=20, color=DARK)
add_para(tf, "", font_size=10)
add_para(tf, "What it does:", font_size=18, bold=True, color=DARK)
add_para(tf, "Points: keeps only those inside the boundary", font_size=16, color="#555555", bullet=True)
add_para(tf, "Lines: cuts lines at the boundary edge, keeps interior segments", font_size=16,
         color="#555555", bullet=True)
add_para(tf, "Polygons: cuts polygons at the boundary, keeps interior portions", font_size=16,
         color="#555555", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "Common scenario:", font_size=18, bold=True, color=TEAL)
add_para(tf, "You have national-scale pipe data but only need Christchurch.",
         font_size=16, color="#555555")
add_para(tf, "clipped = gpd.clip(pipes, chch_boundary)", font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Clipping MODIFIES geometry (cuts it). Spatial query only SELECTS features.",
         font_size=17, bold=True, color=BLUE)
add_notes(sl,
    "Clipping is like using a cookie cutter on your data.\n"
    "- Points: simple keep/discard. Lines and polygons: geometry gets cut.\n"
    "- Key distinction: clip modifies geometry, sjoin just tags.\n"
    "- Use case: restrict national dataset to a study area.\n"
    "- Performance tip: clip early in your workflow to reduce data volume.")


# ── Slide 14: Clip vs spatial query vs overlay ───────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Clip vs Spatial Query vs Overlay",
            font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 1.4, 3.8, 5.5)
add_para(tf, "gpd.clip()", font_size=20, bold=True, color=TEAL)
add_para(tf, "", font_size=4)
add_para(tf, "Cuts geometry at boundary", font_size=14, color="#555555", bullet=True)
add_para(tf, "Result fits exactly inside", font_size=14, color="#555555", bullet=True)
add_para(tf, "Use for: study area extraction", font_size=14, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 4.8, 1.4, 3.8, 5.5)
add_para(tf2, "gpd.sjoin()", font_size=20, bold=True, color=RED)
add_para(tf2, "", font_size=4)
add_para(tf2, "Selects features by location", font_size=14, color="#555555", bullet=True)
add_para(tf2, "Geometry unchanged", font_size=14, color="#555555", bullet=True)
add_para(tf2, "Use for: finding what's near/inside", font_size=14, color="#555555", bullet=True)

tf3 = add_rich_textbox(sl, 8.8, 1.4, 3.8, 5.5)
add_para(tf3, "gpd.overlay()", font_size=20, bold=True, color="#28a745")
add_para(tf3, "", font_size=4)
add_para(tf3, "Creates new cut geometry", font_size=14, color="#555555", bullet=True)
add_para(tf3, "Combines attributes from both", font_size=14, color="#555555", bullet=True)
add_para(tf3, "Use for: polygon-on-polygon analysis", font_size=14, color="#555555", bullet=True)

add_textbox(sl, 0.8, 5.5, 11.5, 1.5,
            "Choose based on the question: Do you need to CUT geometry? TAG features? Or COMBINE layers?\n"
            "Wrong tool = wrong result or wasted computation.",
            font_size=16, bold=True, color=BLUE, alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Decision framework — students often confuse these three.\n"
    "- clip: cookie cutter. Geometry changes, result fits inside boundary.\n"
    "- sjoin: tagging. Geometry doesn't change, just gets attributes from another layer.\n"
    "- overlay: Venn diagram operations. Both geometry and attributes combined.\n"
    "- ASK: 'I want to know the soil type under each pipe segment.' Which tool? (overlay — need to cut pipes at soil boundaries).\n"
    "- ASK: 'I want to count buildings in each zone.' Which? (sjoin — just tag buildings with zone, then groupby).")


# ── Slide 15: Complete workflow 1 ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Workflow 1: Coastal Exposure Assessment",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.3, 11.5, 5.5)
add_para(tf, "Question: How many buildings per suburb are within 200m of the coast?", font_size=20,
         bold=True, color=TEAL)
add_para(tf, "", font_size=10)
add_para(tf, "Step 1:  coast_buffer = coastline.buffer(200)", font_size=17, color=DARK, bullet=True)
add_para(tf, "         Create a 200m proximity zone around the coastline", font_size=14, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "Step 2:  exposed = gpd.sjoin(buildings, coast_buffer, predicate='within')", font_size=17,
         color=DARK, bullet=True)
add_para(tf, "         Tag each building that falls within the buffer zone", font_size=14, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "Step 3:  summary = exposed.dissolve(by='suburb', aggfunc='count')", font_size=17,
         color=DARK, bullet=True)
add_para(tf, "         Aggregate: count exposed buildings per suburb", font_size=14, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "Step 4:  summary.plot(column='building_id', legend=True)", font_size=17,
         color=DARK, bullet=True)
add_para(tf, "         Map the result — a choropleth of exposure by suburb", font_size=14, color="#888888")
add_para(tf, "", font_size=8)
add_para(tf, "3 operations: buffer -> sjoin -> dissolve. This pattern solves many engineering problems.",
         font_size=17, bold=True, color=BLUE)
add_notes(sl,
    "Walk through each step — this is exactly what the demo shows.\n"
    "- buffer: creates the zone. sjoin: finds exposed buildings. dissolve: aggregates by suburb.\n"
    "- The output is a map showing which suburbs have the most exposed buildings.\n"
    "- Ask students: what would you change for tsunami risk? (Larger buffer, elevation filter.)\n"
    "- This pattern (buffer -> sjoin -> dissolve) recurs constantly in engineering GIS.")


# ── Slide 16: Complete workflow 2 ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Workflow 2: Pipes in Poorly-Drained Soil",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.3, 11.5, 5.5)
add_para(tf, "Question: What length of AC pipe runs through poorly-drained soil?", font_size=20,
         bold=True, color=TEAL)
add_para(tf, "", font_size=10)
add_para(tf, "Step 1:  ac_pipes = pipes[pipes['material'] == 'AC']", font_size=17,
         color=DARK, bullet=True)
add_para(tf, "         Filter to asbestos cement pipes only (attribute query)", font_size=14,
         color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "Step 2:  pipe_soil = gpd.overlay(ac_pipes, soil_zones, how='intersection')", font_size=17,
         color=DARK, bullet=True)
add_para(tf, "         Split pipes at soil zone boundaries — each segment has a soil type", font_size=14,
         color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "Step 3:  poor = pipe_soil[pipe_soil['drainage'] == 'poor']", font_size=17,
         color=DARK, bullet=True)
add_para(tf, "         Filter to poorly-drained zones", font_size=14, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "Step 4:  total_km = poor.geometry.length.sum() / 1000", font_size=17,
         color=DARK, bullet=True)
add_para(tf, "         Calculate total pipe length in km", font_size=14, color="#888888")
add_para(tf, "", font_size=8)
add_para(tf, "Key: overlay (not sjoin) because we need to CUT pipe geometry at soil boundaries.",
         font_size=17, bold=True, color=BLUE)
add_notes(sl,
    "Different pattern: attribute filter -> overlay -> filter -> aggregate.\n"
    "- Why overlay not sjoin? Because we need the LENGTHS within each soil zone.\n"
    "- sjoin would tag entire pipes with a soil type, but a pipe can cross multiple zones.\n"
    "- overlay physically cuts the pipe at each boundary, so we can measure segment lengths.\n"
    "- ASK: why did we filter to AC pipes BEFORE the overlay? (Performance — overlay is expensive.)")


# ── Slide 17: Common pitfalls ────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Common Pitfalls", font_size=28, bold=True, color=RED)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "1. CRS mismatch", font_size=20, bold=True, color=DARK)
add_para(tf, "Both layers MUST share the same CRS. If not: gdf = gdf.to_crs(other.crs)",
         font_size=16, color="#555555")
add_para(tf, "Buffer in WGS84 (degrees) gives nonsensical results — always use NZTM (metres).",
         font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "2. One-to-many duplicates", font_size=20, bold=True, color=DARK)
add_para(tf, "sjoin can create more rows than input. Always check len(result) vs len(input).",
         font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "3. Forgetting to filter first", font_size=20, bold=True, color=DARK)
add_para(tf, "Spatial operations are slow on large datasets. Filter attributes first, then do spatial ops.",
         font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "4. Choosing the wrong operation", font_size=20, bold=True, color=DARK)
add_para(tf, "sjoin when you need overlay (or vice versa) gives wrong results, not just wrong speed.",
         font_size=16, color="#555555")
add_notes(sl,
    "These are the mistakes students will make in Lab 3 and the exam.\n"
    "- CRS mismatch: the #1 error. GeoPandas will throw an error if CRS don't match.\n"
    "- One-to-many: silent — no error, just unexpected row count.\n"
    "- Filter first: 10x speedup for free. Always filter attributes before spatial ops.\n"
    "- Wrong operation: sjoin tags, overlay cuts. Using sjoin when you need cut geometry gives wrong lengths/areas.")


# ── Slide 18: Key Concepts ──────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "KEY CONCEPTS", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Today's Takeaways", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 4.5)
add_para(tf, "1.  Table join (.merge) links by shared column; spatial join (sjoin) links by location",
         font_size=20, color=DARK)
add_para(tf, "2.  sjoin TAGS features; overlay CUTS geometry — choose based on the question",
         font_size=20, color=DARK)
add_para(tf, "3.  Buffer + sjoin is the core pattern for proximity analysis",
         font_size=20, color=DARK)
add_para(tf, "4.  Dissolve aggregates features spatially — like groupby for geometry",
         font_size=20, color=DARK)
add_para(tf, "5.  Always: check CRS match, check row counts after sjoin, filter before spatial ops",
         font_size=20, color=DARK)
add_notes(sl,
    "Recap the five takeaways — these are the exam-relevant concepts.\n"
    "- Point 1: the merge vs sjoin distinction is a classic exam question.\n"
    "- Point 2: sjoin vs overlay — 'would this analysis need sjoin or overlay?'\n"
    "- Point 3: buffer + sjoin — the most common spatial analysis pattern.\n"
    "- Point 4: dissolve — spatial aggregation.\n"
    "- Point 5: practical advice — CRS, row counts, filter first.")


# ── Slide 19: Discussion ─────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Discussion", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.5, 11.5, 1.5,
            "Design a workflow to find all schools within 1 km of a tsunami zone.",
            font_size=24, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 3.5, 11.5, 3.5)
add_para(tf, "Think about:", font_size=18, color="#555555")
add_para(tf, "What datasets do you need?", font_size=16, color="#888888", bullet=True)
add_para(tf, "What CRS should you use?", font_size=16, color="#888888", bullet=True)
add_para(tf, "What operations, in what order?", font_size=16, color="#888888", bullet=True)
add_para(tf, "How would you present the results to a council planner?", font_size=16,
         color="#888888", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "Hint: it's the same buffer -> sjoin pattern you just learned.",
         font_size=16, color="#888888")
add_notes(sl,
    "2-3 minutes in pairs, then share.\n"
    "- Datasets: school locations (points) + tsunami inundation zone (polygon).\n"
    "- CRS: NZTM (metres) for accurate buffer distance.\n"
    "- Workflow: buffer tsunami zone by 1km -> sjoin with schools -> count and map.\n"
    "- Bonus: dissolve by suburb to show which areas have most exposed schools.\n"
    "- For the council: a map with school names, distance to zone boundary, and suburb totals.")


# ── Slide 20: Next Up ───────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.5, 11.5, 1.0, "Next Up", font_size=20, color="#aabbc8",
            alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 2.5, 11.5, 1.0, "Lecture 7: Cartography Essentials",
            font_size=28, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 4.0, 11.5, 1.0,
            "Lab 4: Cartography — Making Professional Maps",
            font_size=20, color=TEAL, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 5.5, 11.5, 0.5,
            "Weekly Quiz 3 opens after Lab 3",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Preview: Lecture 7 is about making your analysis results look professional.\n"
    "- Cartography: map elements, colour schemes, classification methods.\n"
    "- 'A great analysis is worthless if the map communicates nothing.'\n"
    "- Lab 4 is cartography-focused — applying Lecture 7 principles.\n"
    "- Quiz 3 covers this week's lectures and Lab 3.")


# Save
pptx_path = os.path.join("Lectures", "Lecture06_VectorAnalysis.pptx")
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

h = doc.add_heading("Lecture 6 — Vector Analysis", level=1)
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
    ("Demo", "L06_BufferAnalysis.html"),
    ("Week", "3 of 5"),
    ("Prerequisite", "Lectures 1-5. Students should know CRS, GeoDataFrames, basic GeoPandas."),
]
for label, value in meta:
    p = doc.add_paragraph()
    run = p.add_run(f"{label}: ")
    run.bold = True
    p.add_run(value)

doc.add_paragraph("")

notes = [
    ("Slide 1: Title",
     "Week 3, Lecture 6. Today we move from loading and exploring data to combining datasets. "
     "Spatial analysis is about answering questions by combining layers. "
     "Everything today builds directly on Lab 2 concepts."),

    ("Slide 2: Opening",
     "Frame the lecture: a single dataset tells you what exists, but combining datasets tells you what matters. "
     "Example: buildings alone = a map. Buildings + flood zones = an exposure assessment. "
     "The toolkit today: attribute queries, table joins, spatial joins, overlays, buffers, dissolve, clipping."),

    ("Slide 3: Attribute queries",
     "Quick review of pandas filtering. GeoDataFrames support all the same syntax. "
     "Key workflow point: always filter by attributes FIRST, then do spatial operations. "
     "This is a non-spatial operation — it only looks at the attribute table, not geometry."),

    ("Slide 4: Table joins — .merge()",
     "Standard relational join applied to GeoDataFrames. Links by shared column (key). "
     "Example: pipe shapefile + condition CSV joined on pipe_id. "
     "No geometry involved — purely an attribute-based operation. Contrast with spatial join next."),

    ("Slide 5: Spatial joins — gpd.sjoin()",
     "Walk through the figure. Points on the left have no zone attribute. "
     "gpd.sjoin checks which polygon each point falls inside. Result has point attributes + zone from polygon. "
     "Three predicates: within, contains, intersects."),

    ("Slide 6: Spatial join vs table join",
     "Decision framework: if datasets share an ID, use .merge(). If not, use sjoin(). "
     "Table join = same system. Spatial join = different systems. "
     "Common exam question: 'Which would you use for X?'"),

    ("Slide 7: One-to-many problem",
     "The #1 gotcha with spatial joins. sjoin can return MORE rows than input. "
     "Always check len(result) vs len(input). Handle with: keep all, drop duplicates, or dissolve/aggregate. "
     "Students will encounter this in Lab 3."),

    ("Slide 8: Overlay operations",
     "Key distinction from sjoin: overlay CUTS geometry, sjoin only TAGS. "
     "Intersection, union, difference — like set operations on geometry. "
     "Example: overlay pipes with soil zones = pipe segments split by soil type."),

    ("Slide 9: Buffer analysis",
     "Walk through the 3-step workflow figure. "
     "Buffer distance is in CRS units — metres for NZTM, degrees for WGS84 (wrong!). "
     "Always reproject to a projected CRS before buffering."),

    ("Slide 10: Buffer + spatial join workflow",
     "The most common pattern in engineering GIS: buffer -> sjoin. "
     "'Which buildings are within 100m of the coast?' Walk through each step. "
     "This exact pattern appears in the demo."),

    ("Slide 11: LIVE DEMO",
     "Open L06_BufferAnalysis.html. Buffer a coastline, spatial join buildings. "
     "Adjust buffer distance interactively. ~10-15 minutes. "
     "Let students try on their laptops if time allows."),

    ("Slide 12: Dissolve and spatial aggregation",
     "dissolve() merges adjacent polygons sharing an attribute. "
     "Like SQL GROUP BY but spatial — combines geometry and computes statistics. "
     "aggfunc: sum, mean, count, first. Example: dissolve parcels by zone_type."),

    ("Slide 13: Clipping",
     "Cookie cutter — cuts features to a study area boundary. "
     "Key distinction: clip MODIFIES geometry, sjoin only SELECTS. "
     "Use case: restrict national dataset to a study area."),

    ("Slide 14: Clip vs spatial query vs overlay",
     "Decision framework for the three tools. "
     "clip: cut geometry to boundary. sjoin: tag features by location. overlay: combine layers. "
     "Choose based on: do you need to CUT, TAG, or COMBINE?"),

    ("Slide 15: Workflow 1 — Coastal exposure",
     "Buffer -> sjoin -> dissolve. Step-by-step walkthrough. "
     "The output is a choropleth of building exposure by suburb. "
     "Ask: what would you change for tsunami risk? (Larger buffer, elevation filter.)"),

    ("Slide 16: Workflow 2 — Pipes in poor soil",
     "Filter -> overlay -> filter -> aggregate. Different pattern. "
     "Why overlay not sjoin? Because we need LENGTHS within each soil zone. "
     "Performance tip: filter before overlay (10x speedup)."),

    ("Slide 17: Common pitfalls",
     "Four mistakes students will make: CRS mismatch, one-to-many duplicates, "
     "forgetting to filter first, choosing the wrong operation. "
     "Emphasise: CRS mismatch is the #1 error; one-to-many is silent."),

    ("Slide 18: Key Concepts",
     "Five takeaways. merge vs sjoin, sjoin vs overlay, buffer+sjoin pattern, "
     "dissolve, and practical checks. These map directly to exam questions."),

    ("Slide 19: Discussion",
     "Design a workflow: find schools within 1km of a tsunami zone. "
     "Buffer -> sjoin. Datasets: schools + tsunami zone. CRS: NZTM. "
     "Bonus: dissolve by suburb for summary statistics."),

    ("Slide 20: Next Up",
     "Preview Lecture 7: Cartography Essentials. Lab 4: making professional maps. "
     "'A great analysis is worthless if the map communicates nothing.' "
     "Quiz 3 covers this week."),
]

for slide_title, note in notes:
    h = doc.add_heading(slide_title, level=2)
    for run in h.runs:
        run.font.color.rgb = DocRGB(15, 52, 96)
        run.font.size = DocPt(13)
    doc.add_paragraph(note)
    doc.add_paragraph("")

notes_path = os.path.join("Lectures", "notes", "Lecture06_Notes.docx")
doc.save(notes_path)
print(f"Saved: {notes_path}")
print("\nDone! Lecture 06 complete.")
