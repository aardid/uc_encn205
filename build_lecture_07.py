"""
Build Lecture 07: Cartography Essentials

Generates:
  - Figures as PNG in Lectures/figures/L07_*.png
  - PowerPoint: Lectures/Lecture07_CartographyEssentials.pptx (20 slides)
  - Lecture notes: Lectures/notes/Lecture07_Notes.docx

Target: 20 slides, ~30 min lecture + 15 min demo + 5 min discussion
"""

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch, Polygon as MplPoly
from matplotlib.collections import PatchCollection
import matplotlib.colors as mcolors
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

def fig_visual_variables():
    """Bertin's 7 visual variables illustrated with small examples."""
    fig, axes = plt.subplots(2, 4, figsize=(14, 6))
    fig.delaxes(axes[1, 3])  # remove 8th subplot

    np.random.seed(42)

    # 1. Position
    ax = axes[0, 0]
    ax.scatter([2, 5, 8], [3, 7, 5], c=BLUE, s=100, zorder=5, edgecolors="k", linewidths=0.8)
    ax.set_title("Position", fontsize=12, fontweight="bold", color=BLUE)
    ax.text(5, 0.5, "x, y location", ha="center", fontsize=9, color="#555555")
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)

    # 2. Size
    ax = axes[0, 1]
    sizes = [50, 150, 350]
    ax.scatter([2.5, 5, 7.5], [5, 5, 5], c=TEAL, s=sizes, zorder=5, edgecolors="k", linewidths=0.8)
    ax.text(2.5, 2.5, "small", ha="center", fontsize=8, color="#555555")
    ax.text(5, 2.5, "medium", ha="center", fontsize=8, color="#555555")
    ax.text(7.5, 2.5, "large", ha="center", fontsize=8, color="#555555")
    ax.set_title("Size", fontsize=12, fontweight="bold", color=BLUE)
    ax.text(5, 0.5, "area or length", ha="center", fontsize=9, color="#555555")
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)

    # 3. Shape
    ax = axes[0, 2]
    ax.scatter([2.5], [5], c=RED, s=150, marker="o", zorder=5, edgecolors="k", linewidths=0.8)
    ax.scatter([5], [5], c=RED, s=150, marker="s", zorder=5, edgecolors="k", linewidths=0.8)
    ax.scatter([7.5], [5], c=RED, s=150, marker="^", zorder=5, edgecolors="k", linewidths=0.8)
    ax.set_title("Shape", fontsize=12, fontweight="bold", color=BLUE)
    ax.text(5, 0.5, "circle, square, triangle", ha="center", fontsize=9, color="#555555")
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)

    # 4. Value (lightness)
    ax = axes[0, 3]
    values = ["#d4e6f1", "#5dade2", "#1a5276"]
    for i, (x, c) in enumerate(zip([2.5, 5, 7.5], values)):
        rect = mpatches.FancyBboxPatch((x - 1, 3), 2, 4, boxstyle="round,pad=0.1",
                                        facecolor=c, edgecolor="#333333", linewidth=1)
        ax.add_patch(rect)
    ax.set_title("Value (lightness)", fontsize=12, fontweight="bold", color=BLUE)
    ax.text(5, 0.5, "light to dark", ha="center", fontsize=9, color="#555555")
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)

    # 5. Hue (colour)
    ax = axes[1, 0]
    hues = ["#dc3545", "#28a745", "#0f3460"]
    labels_h = ["red", "green", "blue"]
    for x, c, lb in zip([2.5, 5, 7.5], hues, labels_h):
        rect = mpatches.FancyBboxPatch((x - 1, 3), 2, 4, boxstyle="round,pad=0.1",
                                        facecolor=c, edgecolor="#333333", linewidth=1)
        ax.add_patch(rect)
        ax.text(x, 2.0, lb, ha="center", fontsize=8, color="#555555")
    ax.set_title("Hue (colour)", fontsize=12, fontweight="bold", color=BLUE)
    ax.text(5, 0.5, "different colours", ha="center", fontsize=9, color="#555555")
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)

    # 6. Orientation
    ax = axes[1, 1]
    for x, angle in zip([2.5, 5, 7.5], [0, 45, 90]):
        dx = 1.5 * np.cos(np.radians(angle))
        dy = 1.5 * np.sin(np.radians(angle))
        ax.plot([x - dx, x + dx], [5 - dy, 5 + dy], color=BLUE, linewidth=3)
    ax.set_title("Orientation", fontsize=12, fontweight="bold", color=BLUE)
    ax.text(5, 0.5, "angle of features", ha="center", fontsize=9, color="#555555")
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)

    # 7. Texture
    ax = axes[1, 2]
    # Sparse dots
    ax.scatter(np.random.uniform(0.5, 3, 6), np.random.uniform(3, 7, 6),
              c="#555555", s=15)
    # Medium dots
    ax.scatter(np.random.uniform(3.5, 6.5, 18), np.random.uniform(3, 7, 18),
              c="#555555", s=15)
    # Dense dots
    ax.scatter(np.random.uniform(7, 9.5, 40), np.random.uniform(3, 7, 40),
              c="#555555", s=15)
    # Boxes around each
    for x0 in [0.5, 3.5, 7.0]:
        rect = mpatches.Rectangle((x0, 3), 2.5, 4, facecolor="none",
                                   edgecolor="#cccccc", linewidth=1)
        ax.add_patch(rect)
    ax.text(1.75, 2.2, "sparse", ha="center", fontsize=8, color="#555555")
    ax.text(5, 2.2, "medium", ha="center", fontsize=8, color="#555555")
    ax.text(8.25, 2.2, "dense", ha="center", fontsize=8, color="#555555")
    ax.set_title("Texture", fontsize=12, fontweight="bold", color=BLUE)
    ax.text(5, 0.5, "pattern density", ha="center", fontsize=9, color="#555555")
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)

    for row in axes:
        for ax in row:
            ax.set_aspect("equal")
            ax.set_xticks([])
            ax.set_yticks([])
            for spine in ax.spines.values():
                spine.set_color("#dddddd")

    fig.suptitle("Bertin's Visual Variables — The Building Blocks of Map Design",
                 fontsize=15, fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L07_visual_variables.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_classification_comparison():
    """Same data classified 4 ways with histograms."""
    np.random.seed(42)

    # Synthetic data: bimodal distribution (like population density)
    data = np.concatenate([
        np.random.exponential(scale=15, size=60),
        np.random.normal(loc=70, scale=12, size=40),
    ])
    data = np.clip(data, 1, 100)

    # Create a 10x10 grid filled with our synthetic data
    grid_values = np.zeros(100)
    grid_values[:len(data)] = data
    np.random.shuffle(grid_values)
    grid = grid_values.reshape(10, 10)

    methods = {
        "Natural Breaks (Jenks)": [0, 12, 30, 55, 80, 100],
        "Equal Interval": [0, 20, 40, 60, 80, 100],
        "Quantile": list(np.percentile(data, [0, 20, 40, 60, 80, 100])),
        "Manual (Custom)": [0, 10, 25, 50, 75, 100],
    }

    fig, axes = plt.subplots(2, 4, figsize=(16, 8))

    cmap = plt.cm.YlOrRd

    for idx, (method_name, breaks) in enumerate(methods.items()):
        # Top row: map-like grid
        ax_map = axes[0, idx]
        norm = mcolors.BoundaryNorm(breaks, cmap.N)
        im = ax_map.imshow(grid, cmap=cmap, norm=norm, aspect="equal")
        ax_map.set_title(method_name, fontsize=11, fontweight="bold", color=BLUE)
        ax_map.set_xticks([])
        ax_map.set_yticks([])
        for spine in ax_map.spines.values():
            spine.set_color("#cccccc")

        # Bottom row: histogram with break lines
        ax_hist = axes[1, idx]
        ax_hist.hist(data, bins=25, color=TEAL, alpha=0.6, edgecolor="white", linewidth=0.5)
        for b in breaks[1:-1]:
            ax_hist.axvline(x=b, color=RED, linewidth=1.5, linestyle="--", alpha=0.8)
        ax_hist.set_xlabel("Value", fontsize=9)
        ax_hist.set_ylabel("Count", fontsize=9)
        ax_hist.set_xlim(0, 100)
        ax_hist.tick_params(labelsize=8)

        # Add break labels
        break_str = ", ".join([f"{b:.0f}" for b in breaks])
        ax_hist.text(50, ax_hist.get_ylim()[1] * 0.9, f"Breaks: {break_str}",
                    ha="center", fontsize=7, color="#555555",
                    bbox=dict(facecolor="white", alpha=0.8, edgecolor="#cccccc", pad=2))

    fig.suptitle("Same Data, Four Classification Methods — Very Different Maps",
                 fontsize=15, fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L07_classification_comparison.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_good_vs_bad_map():
    """Side by side: poorly designed map vs well-designed map using schematic patches."""
    fig, (ax_bad, ax_good) = plt.subplots(1, 2, figsize=(14, 6))

    np.random.seed(42)

    # Create synthetic "region" grid data
    grid = np.random.rand(8, 10) * 100
    from scipy.ndimage import gaussian_filter
    grid = gaussian_filter(grid, sigma=1.5)

    # --- BAD MAP ---
    ax = ax_bad
    # Rainbow colourmap (bad practice)
    im = ax.imshow(grid, cmap="jet", aspect="equal", interpolation="bilinear")
    ax.set_xticks([])
    ax.set_yticks([])
    # No legend, no scale bar, no north arrow, no title is the "bad" part
    # Add distracting grid lines
    ax.grid(True, color="black", linewidth=0.5, alpha=0.3)

    # Annotations for what's wrong
    problems = [
        (0.5, -0.08, "No title"),
        (0.5, 1.08, "Rainbow colourmap"),
        (-0.15, 0.5, "No\nlegend"),
        (1.12, 0.5, "No\nscale bar"),
        (1.12, 0.85, "No north\narrow"),
    ]
    for px, py, txt in problems:
        ax.annotate(txt, xy=(px, py), xycoords="axes fraction",
                   fontsize=9, color=RED, fontweight="bold", ha="center", va="center",
                   bbox=dict(facecolor="#fff3cd", edgecolor=RED, alpha=0.9, pad=2))

    ax.set_title("Poor Design", fontsize=14, fontweight="bold", color=RED, pad=15)
    for spine in ax.spines.values():
        spine.set_color(RED)
        spine.set_linewidth(2)

    # --- GOOD MAP ---
    ax = ax_good
    # Sequential colourmap (good practice)
    im2 = ax.imshow(grid, cmap="YlOrBr", aspect="equal", interpolation="bilinear")
    ax.set_xticks([])
    ax.set_yticks([])

    # Add map elements
    # Title
    ax.set_title("Soil Permeability — Christchurch District", fontsize=12,
                fontweight="bold", color=BLUE, pad=15)

    # Colourbar (legend)
    cbar = fig.colorbar(im2, ax=ax, fraction=0.035, pad=0.02, shrink=0.8)
    cbar.set_label("Permeability (mm/hr)", fontsize=9)
    cbar.ax.tick_params(labelsize=8)

    # North arrow (text-based)
    ax.annotate("N", xy=(0.93, 0.95), xycoords="axes fraction",
               fontsize=14, fontweight="bold", color=BLUE, ha="center")
    ax.annotate("", xy=(0.93, 0.93), xytext=(0.93, 0.82), xycoords="axes fraction",
               arrowprops=dict(arrowstyle="-|>", color=BLUE, lw=2))

    # Scale bar
    ax.plot([0.5, 2.5], [-0.8, -0.8], color=BLUE, linewidth=3, clip_on=False)
    ax.text(1.5, -1.3, "5 km", ha="center", fontsize=9, color=BLUE, fontweight="bold",
           clip_on=False)

    # Source text
    ax.text(0.5, 1.06, "Source: ECan  |  CRS: NZTM  |  2024", transform=ax.transAxes,
           fontsize=7, color="#888888", ha="center")

    # Annotations for what's right
    good_items = [
        (-0.08, 0.5, "Sequential\ncolour\nscheme"),
    ]
    for px, py, txt in good_items:
        ax.annotate(txt, xy=(px, py), xycoords="axes fraction",
                   fontsize=9, color="#28a745", fontweight="bold", ha="center", va="center",
                   bbox=dict(facecolor="#d4edda", edgecolor="#28a745", alpha=0.9, pad=2))

    for spine in ax.spines.values():
        spine.set_color("#28a745")
        spine.set_linewidth(2)

    fig.suptitle("Map Design Matters — The Same Data, Two Very Different Impressions",
                 fontsize=15, fontweight="bold", color=BLUE, y=1.03)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L07_good_vs_bad_map.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_colour_schemes():
    """3 colour scheme types: sequential, diverging, qualitative."""
    fig, axes = plt.subplots(3, 1, figsize=(10, 6))

    # Generate a gradient bar
    gradient = np.linspace(0, 1, 256).reshape(1, -1)

    # --- Sequential ---
    ax = axes[0]
    ax.imshow(gradient, aspect="auto", cmap="YlOrRd")
    ax.set_yticks([])
    ax.set_xticks([0, 64, 128, 192, 255])
    ax.set_xticklabels(["Low", "", "Medium", "", "High"], fontsize=10)
    ax.set_title("Sequential — for ordered data (light = low, dark = high)",
                fontsize=12, fontweight="bold", color=BLUE)
    ax.text(128, -0.8, "Examples: population density, elevation, rainfall, pipe age",
           ha="center", fontsize=9, color="#555555", transform=ax.transData)

    # Use case labels
    ax.text(-15, 0, "Low", ha="right", va="center", fontsize=10, fontweight="bold", color="#888888")
    ax.text(270, 0, "High", ha="left", va="center", fontsize=10, fontweight="bold", color="#888888")

    # --- Diverging ---
    ax = axes[1]
    ax.imshow(gradient, aspect="auto", cmap="RdBu_r")
    ax.set_yticks([])
    ax.set_xticks([0, 128, 255])
    ax.set_xticklabels(["Negative", "Zero", "Positive"], fontsize=10)
    ax.set_title("Diverging — for data with a meaningful midpoint (two directions from centre)",
                fontsize=12, fontweight="bold", color=BLUE)
    ax.text(-15, 0, "Below", ha="right", va="center", fontsize=10, fontweight="bold", color="#888888")
    ax.text(270, 0, "Above", ha="left", va="center", fontsize=10, fontweight="bold", color="#888888")

    # --- Qualitative ---
    ax = axes[2]
    n_cats = 6
    cat_colors = ["#e41a1c", "#377eb8", "#4daf4a", "#984ea3", "#ff7f00", "#a65628"]
    cat_labels = ["Zone A", "Zone B", "Zone C", "Zone D", "Zone E", "Zone F"]
    for i, (c, lb) in enumerate(zip(cat_colors, cat_labels)):
        ax.axvspan(i, i + 1, facecolor=c, alpha=0.8)
        ax.text(i + 0.5, 0.5, lb, ha="center", va="center", fontsize=10,
               fontweight="bold", color="white")
    ax.set_xlim(0, n_cats)
    ax.set_yticks([])
    ax.set_xticks([])
    ax.set_title("Qualitative — for categorical data (no inherent order, maximum distinction)",
                fontsize=12, fontweight="bold", color=BLUE)
    ax.text(3, -0.3, "Examples: land use type, geological unit, pipe material",
           ha="center", fontsize=9, color="#555555", clip_on=False)

    for ax in axes:
        for spine in ax.spines.values():
            spine.set_color("#dddddd")

    fig.suptitle("Three Colour Scheme Types — Choose Based on Your Data",
                 fontsize=15, fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout(h_pad=2.5)
    plt.savefig(os.path.join(FIG_DIR, "L07_colour_schemes.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


print("Generating figures...")
fig_visual_variables()
print("  L07_visual_variables.png")
fig_classification_comparison()
print("  L07_classification_comparison.png")
fig_good_vs_bad_map()
print("  L07_good_vs_bad_map.png")
fig_colour_schemes()
print("  L07_colour_schemes.png")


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
add_textbox(sl, 0.8, 3.5, 11.5, 1.0, "LECTURE 7", font_size=36, bold=True, color=WHITE)
add_textbox(sl, 0.8, 4.5, 11.5, 0.8, "Cartography Essentials",
            font_size=24, color=TEAL)
add_textbox(sl, 0.8, 6.2, 11.5, 0.5, "University of Canterbury  |  Te Whare Wānanga o Waitaha",
            font_size=14, color="#667788")
add_notes(sl,
    "Week 4, Lecture 7 — Cartography Essentials.\n"
    "- Today we move from analysis to communication.\n"
    "- A brilliant analysis is worthless if the map misleads or confuses.\n"
    "- This lecture covers the principles that make maps effective.\n"
    "- Lab 4 puts these principles into practice.")


# ── Slide 2: Opening ────────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Think About It", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.2, 11.5, 1.5,
            "\"A map is an argument, not a picture.\"",
            font_size=32, bold=True, color=BLUE, alignment=PP_ALIGN.LEFT)
tf = add_rich_textbox(sl, 0.8, 3.2, 11.5, 4.0)
add_para(tf, "Maps persuade. Maps simplify. Maps can mislead.", font_size=20, color=DARK)
add_para(tf, "", font_size=10)
add_para(tf, "Every design choice — colour, classification, what to include, what to omit —",
         font_size=18, color="#555555")
add_para(tf, "shapes how the reader interprets the data.", font_size=18, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "As engineers, your maps go to:", font_size=18, bold=True, color=DARK)
add_para(tf, "Council planners making zoning decisions", font_size=17, color="#555555", bullet=True)
add_para(tf, "Project managers allocating budgets", font_size=17, color="#555555", bullet=True)
add_para(tf, "Communities anxious about hazards", font_size=17, color="#555555", bullet=True)
add_para(tf, "Courts resolving resource consent disputes", font_size=17, color="#555555", bullet=True)
add_notes(sl,
    "Open with the provocative statement: maps are arguments, not pictures.\n"
    "- Every design choice carries weight — what you show, how you colour it, what you leave out.\n"
    "- Engineering maps are decision tools, not art. They go to councils, courts, communities.\n"
    "- A misleading map can cause real harm: wrong zoning, missed hazards, wasted budgets.\n"
    "- Today: the principles that make maps honest and effective.")


# ── Slide 3: Required map elements ──────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Required Map Elements", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Every professional map needs:", font_size=20, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Title — what the map shows (be specific)", font_size=17, color="#555555", bullet=True)
add_para(tf, "Legend — explains all symbols and colours", font_size=17, color="#555555", bullet=True)
add_para(tf, "Scale bar — indicates distances on the ground", font_size=17, color="#555555", bullet=True)
add_para(tf, "North arrow — orientation (even if obvious)", font_size=17, color="#555555", bullet=True)
add_para(tf, "Data source — provenance and credibility", font_size=17, color="#555555", bullet=True)
add_para(tf, "CRS / projection — what coordinate system", font_size=17, color="#555555", bullet=True)
add_para(tf, "Date — when the data was collected", font_size=17, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "Missing any of these = unprofessional.", font_size=18, bold=True, color=RED)
add_para(tf2, "", font_size=8)
add_para(tf2, "A map without a legend is like a graph without axis labels.", font_size=16, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "In the exam:", font_size=18, bold=True, color=TEAL)
add_para(tf2, "You will be asked to critique a map.", font_size=16, color="#555555")
add_para(tf2, "Missing elements = marks lost.", font_size=16, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "In practice:", font_size=18, bold=True, color=TEAL)
add_para(tf2, "Councils will reject submissions with incomplete maps.", font_size=16, color="#555555")
add_notes(sl,
    "These seven elements are non-negotiable for a professional map.\n"
    "- Walk through each one — students will need to include all in Lab 4.\n"
    "- Title: specific, not 'Map 1'. Example: 'Pipe Condition Ratings — Christchurch East, 2024'.\n"
    "- Legend: must explain ALL symbols. If it's on the map, it's in the legend.\n"
    "- Scale bar and north arrow: even if they seem obvious.\n"
    "- Source and CRS: professional credibility. Councils look for this.")


# ── Slide 4: Professional engineering map example ───────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Example: Professional Cartometric Map",
            font_size=28, bold=True, color=BLUE)
# NZ hydrographic chart — a professional cartometric map with all required elements
img_path = os.path.join(GISC_IMG, "L14_mapmaking", "L14_p32_img01.png")
if os.path.exists(img_path):
    add_image(sl, img_path, 1.0, 1.2, height=5.5)
tf = add_rich_textbox(sl, 6.5, 1.4, 6.0, 5.5)
add_para(tf, "NZ Hydrographic Chart", font_size=20, bold=True, color=DARK)
add_para(tf, "(LINZ nautical chart)", font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Spot the required elements:", font_size=18, bold=True, color=TEAL)
add_para(tf, "Title and chart number", font_size=16, color="#555555", bullet=True)
add_para(tf, "Legend (symbology for depths, features)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Scale bar and compass roses", font_size=16, color="#555555", bullet=True)
add_para(tf, "Coordinate grid (CRS indicated)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Data source and survey dates", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "This is professional standard. Your maps should aim for this level of completeness.",
         font_size=15, bold=True, color=BLUE)
add_notes(sl,
    "Walk through the NZ hydrographic chart as a professional example.\n"
    "- Point out each of the seven required map elements.\n"
    "- Compass roses serve as both orientation and navigation aid.\n"
    "- Coordinate grid with lat/long shows the CRS.\n"
    "- Ask: 'What makes this professional?' — students identify the elements.\n"
    "- This is the standard they should aspire to in their own work.")


# ── Slide 5: Visual variables (figure) ───────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Bertin's Visual Variables", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L07_visual_variables.png"), 0.5, 1.0, width=12)
tf = add_rich_textbox(sl, 0.8, 6.0, 11.5, 1.2)
add_para(tf, "These are the building blocks of every map symbol. Each variable encodes a different kind of information.",
         font_size=15, bold=True, color=BLUE)
add_notes(sl,
    "Walk through each of Bertin's 7 visual variables.\n"
    "- Position: the most powerful — x,y on the map.\n"
    "- Size: proportional symbols, graduated circles.\n"
    "- Shape: different point symbols for different categories.\n"
    "- Value: lightness — light to dark for ordered data.\n"
    "- Hue: different colours for different categories.\n"
    "- Orientation: angle — rarely used but powerful for wind/flow.\n"
    "- Texture: pattern density — useful when printing in black and white.")


# ── Slide 6: Matching variables to data types ────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Matching Visual Variables to Data Types",
            font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 1.4, 5.8, 5.5)
add_para(tf, "Categorical (nominal) data:", font_size=20, bold=True, color=TEAL)
add_para(tf, "Different types, no order", font_size=16, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Use: hue, shape", font_size=17, bold=True, color=DARK, bullet=True)
add_para(tf, "Land use type (residential, commercial, industrial)", font_size=15, color="#888888")
add_para(tf, "Pipe material (AC, PVC, PE)", font_size=15, color="#888888")
add_para(tf, "", font_size=10)
add_para(tf, "DO NOT use: size or value for categories", font_size=16, bold=True, color=RED)
add_para(tf, "(implies order that doesn't exist)", font_size=14, color="#888888")

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.8, 5.5)
add_para(tf2, "Quantitative (ordered) data:", font_size=20, bold=True, color=RED)
add_para(tf2, "Values with magnitude and order", font_size=16, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "Use: value (lightness), size", font_size=17, bold=True, color=DARK, bullet=True)
add_para(tf2, "Population density (light = low, dark = high)", font_size=15, color="#888888")
add_para(tf2, "Pipe diameter (small circle = small pipe)", font_size=15, color="#888888")
add_para(tf2, "", font_size=10)
add_para(tf2, "DO NOT use: hue for quantities", font_size=16, bold=True, color=RED)
add_para(tf2, "(rainbow = no perceptual order)", font_size=14, color="#888888")
add_notes(sl,
    "This is the core design rule: match variable to data type.\n"
    "- Hue for categories (land use = green, blue, yellow). Size for quantities (bigger = more).\n"
    "- The classic mistake: rainbow colourmap for quantitative data. Rainbow has no perceptual order.\n"
    "- ASK: 'Pipe condition rating (1-5) — hue or value?' (Value — it's ordered.)\n"
    "- ASK: 'Geological unit (basalt, greywacke, alluvium) — hue or value?' (Hue — categories.)")


# ── Slide 7: Colour schemes (figure) ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Colour Schemes", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L07_colour_schemes.png"), 0.5, 1.0, width=12)
tf = add_rich_textbox(sl, 0.8, 6.0, 11.5, 1.2)
add_para(tf, "Choose the scheme that matches your data structure. ColorBrewer (colorbrewer2.org) is your best friend.",
         font_size=15, bold=True, color=BLUE)
add_notes(sl,
    "Three scheme types — the most important design decision.\n"
    "- Sequential: one direction. Light = low, dark = high. For: density, elevation, rainfall.\n"
    "- Diverging: two directions from a midpoint. For: change (increase/decrease), temperature anomaly.\n"
    "- Qualitative: distinct hues, no order. For: land use type, geological unit, pipe material.\n"
    "- ColorBrewer: the gold standard for colour selection. All schemes are colourblind-safe.\n"
    "- In matplotlib: cmap='YlOrRd' (sequential), 'RdBu' (diverging), 'Set2' (qualitative).")


# ── Slide 8: Colour vision deficiency ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Colour Vision Deficiency",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "~8% of males and ~0.5% of females have some form of colour vision deficiency.",
         font_size=20, bold=True, color=RED)
add_para(tf, "", font_size=10)
add_para(tf, "In a class of 100 engineers, ~4 people cannot distinguish red from green.",
         font_size=18, color=DARK)
add_para(tf, "", font_size=10)
add_para(tf, "Design rules:", font_size=20, bold=True, color=TEAL)
add_para(tf, "Never rely on red-green distinction alone", font_size=17, color="#555555", bullet=True)
add_para(tf, "Use ColorBrewer schemes (all have colourblind-safe options)", font_size=17,
         color="#555555", bullet=True)
add_para(tf, "Add redundant encoding: colour + pattern, or colour + labels", font_size=17,
         color="#555555", bullet=True)
add_para(tf, "Test your maps with a CVD simulator (e.g. coblis.myndex.com)", font_size=17,
         color="#555555", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "Accessible design is not optional — it's professional practice.",
         font_size=18, bold=True, color=BLUE)
add_para(tf, "In NZ, the Public Service Act and Building Code require accessible information.",
         font_size=15, color="#888888")
add_notes(sl,
    "This is surprisingly important — and often ignored.\n"
    "- 8% of males = about 1 in 12. In a meeting of 12 engineers, one may struggle with your map.\n"
    "- Most common type: deuteranopia (red-green confusion).\n"
    "- Solution: use ColorBrewer colourblind-safe palettes + redundant encoding.\n"
    "- Redundant encoding: if you use colour, also use pattern or label. Two channels = robust.\n"
    "- In NZ, accessibility is increasingly mandated — students should learn it now.")


# ── Slide 9: Classification methods (figure) ─────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Data Classification Methods", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L07_classification_comparison.png"), 0.3, 0.9, width=8.5)
# 3-classification comparison: Equal Interval, Natural Breaks, Quantile on US poverty data
img_path = os.path.join(GISC_IMG, "L7_p45_img01.png")
if os.path.exists(img_path):
    add_image(sl, img_path, 9.0, 1.0, width=4.0)
add_textbox(sl, 9.0, 5.3, 4.0, 1.0,
            "Same US poverty data,\n3 classification methods",
            font_size=12, color="#555555", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Walk through the figure: same data, four classifications, four different maps.\n"
    "- Natural Breaks (Jenks): minimises within-class variance. Best for 'natural' clusters.\n"
    "- Equal Interval: same range per class. Good when values are evenly distributed.\n"
    "- Quantile: same number of features per class. Forces visual 'evenness'.\n"
    "- Manual: you set the breaks. Use when engineering thresholds matter (e.g. 50mm/hr permeability).\n"
    "- The histograms below show WHERE the breaks fall relative to the data distribution.\n"
    "- The GISC101 image on the right shows the same effect on real US poverty data.")


# ── Slide 10: Classification choice matters ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Classification Choice Matters",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 5.8, 5.5)
add_para(tf, "Same data, very different stories:", font_size=20, bold=True, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "Natural Breaks: emphasises clusters in the data",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Equal Interval: emphasises the range",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Quantile: forces visual equality",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Manual: enforces engineering thresholds",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Std Dev, K-means, Pretty: statistical variants",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Recommendation:", font_size=18, bold=True, color=TEAL)
add_para(tf, "Start with Natural Breaks for exploration.", font_size=16, color="#555555")
add_para(tf, "Use Manual when standards define breaks.", font_size=16, color="#555555")
add_para(tf, "Always state the method in your legend.",
         font_size=16, bold=True, color=BLUE)
# 6-classification comparison: Manual, Quantile, Jenks, Pretty, Std Dev, K-means, Equal
img_path = os.path.join(GISC_IMG, "L14_mapmaking", "L14_p59_img01.png")
if os.path.exists(img_path):
    add_image(sl, img_path, 6.8, 1.2, width=6.2)
add_textbox(sl, 6.8, 6.0, 6.2, 0.5,
            "Seven classification methods applied to the same dataset",
            font_size=11, color="#888888", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "This is a key exam topic: 'Why does classification method matter?'\n"
    "- Same data can look alarming or reassuring depending on classification.\n"
    "- The image on the right shows 7 methods applied to one dataset — dramatic differences.\n"
    "- Equal interval with skewed data: most areas in one class, map looks uniform.\n"
    "- Quantile with skewed data: forces variation where there may not be much.\n"
    "- Natural Breaks: usually the best default — respects data structure.\n"
    "- Manual: essential when regulations define thresholds (building code, resource consent).")


# ── Slide 11: LIVE DEMO ─────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0, "LIVE DEMO", font_size=44, bold=True, color=WHITE,
            alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 3.5, 11.5, 0.8, "L07_ClassificationMethods.html",
            font_size=24, color=TEAL, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 4.8, 11.5, 1.2,
            "Switch classification methods on the same dataset.\n"
            "See how the map changes — same data, different visual message.",
            font_size=18, color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "DEMO TIME — open L07_ClassificationMethods.html.\n"
    "- Toggle between Natural Breaks, Equal Interval, Quantile, Manual.\n"
    "- Watch the map colours change dramatically — same data!\n"
    "- Ask students: 'Which classification makes this area look most at-risk?'\n"
    "- Point out: this is why you must ALWAYS report your classification method.\n"
    "- ~10-15 minutes including student interaction.")


# ── Slide 12: Good vs bad map (figure) ───────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Critique: Good vs Bad Map Design",
            font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L07_good_vs_bad_map.png"), 0.5, 0.9, width=12)
tf = add_rich_textbox(sl, 0.8, 6.0, 11.5, 1.2)
add_para(tf, "The left map has the same data as the right — but communicates almost nothing useful.",
         font_size=15, bold=True, color=BLUE)
add_notes(sl,
    "Walk through the two maps side by side.\n"
    "- BAD: rainbow colourmap (no perceptual order), no legend, no scale bar, no north arrow, no source.\n"
    "- GOOD: sequential colour scheme (YlOrBr), full legend with units, scale bar, north arrow, source+CRS.\n"
    "- ASK students: 'What else could be improved on the right map?'\n"
    "- This exact comparison could appear on the exam — 'identify 5 problems with this map'.")


# ── Slide 13: The choropleth trap ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "The Choropleth Trap — Normalise Your Data!",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 6.0, 5.5)
add_para(tf, "Raw counts in a choropleth = a population density map in disguise.", font_size=18,
         bold=True, color=RED)
add_para(tf, "", font_size=8)
add_para(tf, "Example: 'Number of pipe failures by suburb'", font_size=17, color=DARK)
add_para(tf, "Large suburbs have more pipes -> more failures. The map just shows suburb SIZE.",
         font_size=15, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Solution: normalise.", font_size=18, bold=True, color=TEAL)
add_para(tf, "Failures per km of pipe (rate)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Failures per 1000 connections (density)", font_size=16, color="#555555", bullet=True)
add_para(tf, "% of pipes in poor condition (proportion)", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "gdf['rate'] = gdf['failures'] / gdf['pipe_km']", font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Rule: different-sized polygons = MUST normalise.",
         font_size=16, bold=True, color=BLUE)
# Poverty standardization image: percentage vs raw count — same data, different stories
img_path = os.path.join(GISC_IMG, "L7_p44_img01.png")
if os.path.exists(img_path):
    add_image(sl, img_path, 7.0, 1.2, width=5.8)
add_textbox(sl, 7.0, 6.0, 5.8, 0.5,
            "US poverty: percentage (top) vs raw count (bottom) — same data!",
            font_size=11, color="#888888", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "The choropleth trap is the #1 mapping error in practice.\n"
    "- The image on the right shows the same US poverty data mapped two ways.\n"
    "- Top: percentage (normalised) — shows where poverty RATES are high.\n"
    "- Bottom: raw count — just shows where MANY PEOPLE live (big cities).\n"
    "- Same data, completely different stories.\n"
    "- For engineering: pipe failures per km, not total failures per suburb.\n"
    "- Exam question: 'Why is mapping raw counts by suburb misleading? How would you fix it?'")


# ── Slide 14: How maps deceive ───────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "How Maps Deceive", font_size=28, bold=True, color=RED)
tf = add_rich_textbox(sl, 0.8, 1.4, 6.5, 5.5)
add_para(tf, "1. Cherry-picking classification breaks", font_size=18, bold=True, color=DARK)
add_para(tf, "Choose breaks that make your story more dramatic (or less).", font_size=15,
         color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2. Misleading colour schemes", font_size=18, bold=True, color=DARK)
add_para(tf, "Red for low values makes everywhere look 'alarming'.",
         font_size=15, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3. Truncated legends", font_size=18, bold=True, color=DARK)
add_para(tf, "Legend range 50-100 when data is 0-100 — hides the low end.", font_size=15,
         color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "4. Omitting inconvenient data", font_size=18, bold=True, color=DARK)
add_para(tf, "Excluding outlier regions that don't fit the narrative.", font_size=15,
         color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Ethical obligation: represent data honestly.",
         font_size=16, bold=True, color=BLUE)
# US 2012 election ecological fallacy image: county-level vs blended representation
img_path = os.path.join(GISC_IMG, "L7_p47_img01.png")
if os.path.exists(img_path):
    add_image(sl, img_path, 7.5, 1.0, width=5.3)
add_textbox(sl, 7.5, 6.0, 5.3, 0.8,
            "US 2012 election: county-level (top) vs\nblended representation (bottom)",
            font_size=11, color="#888888", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "This is about professional ethics as much as cartography.\n"
    "- The election map on the right: county-level binary red/blue (top) vs blended purple (bottom).\n"
    "- The top map suggests a 'red country' — but most votes are in small blue urban counties.\n"
    "- This is the ecological fallacy: area does not equal population.\n"
    "- Cherry-picking: two break schemes can make the same suburb look 'safe' or 'at risk'.\n"
    "- Misleading colours: red = danger in most cultures. Using red for low values is manipulative.\n"
    "- Engineers have professional obligations (IPENZ Code of Ethics) — maps are part of that.")


# ── Slide 15: Map design for engineering reports ──────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Map Design for Engineering Reports",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "What clients and councils expect:", font_size=20, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "All seven map elements present", font_size=16, color="#555555", bullet=True)
add_para(tf, "Professional colour scheme (no rainbow)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Clear, readable legend with units", font_size=16, color="#555555", bullet=True)
add_para(tf, "Appropriate classification with method stated", font_size=16, color="#555555", bullet=True)
add_para(tf, "Company/agency branding where required", font_size=16, color="#555555", bullet=True)
add_para(tf, "Print-friendly (readable at A3 or A4)", font_size=16, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "Practical tips:", font_size=20, bold=True, color=TEAL)
add_para(tf2, "", font_size=6)
add_para(tf2, "White or light grey background", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Max 5-7 classes for choropleths", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Consistent symbology across a report", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Include a locator/inset map if needed", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Label key features (roads, landmarks)", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Export at 300 dpi for print, 150 for screen", font_size=16, color="#555555", bullet=True)
add_notes(sl,
    "Practical advice for the real world — what students will need in industry.\n"
    "- Council submissions: maps must meet council standards or they'll be rejected.\n"
    "- Consultant reports: branding, consistency, readability matter.\n"
    "- 5-7 classes: more than 7 is hard to distinguish. Fewer than 5 may oversimplify.\n"
    "- Print vs screen: always check how your map looks printed. Screens are brighter.\n"
    "- This slide is a checklist students can use for Lab 4 and future work.")


# ── Slide 16: Practical tips — ColorBrewer and matplotlib ─────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Practical Tools for Colour Selection",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "ColorBrewer (colorbrewer2.org)", font_size=20, bold=True, color=TEAL)
add_para(tf, "", font_size=6)
add_para(tf, "Interactive web tool for choosing map colours", font_size=16, color="#555555", bullet=True)
add_para(tf, "Filter by: colourblind-safe, print-friendly", font_size=16, color="#555555", bullet=True)
add_para(tf, "Export hex codes for any software", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "Top recommendations:", font_size=18, bold=True, color=DARK)
add_para(tf, "Sequential: 'YlOrRd', 'Blues', 'Greens'", font_size=15, color="#555555", bullet=True)
add_para(tf, "Diverging: 'RdBu', 'BrBG', 'PiYG'", font_size=15, color="#555555", bullet=True)
add_para(tf, "Qualitative: 'Set2', 'Paired', 'Dark2'", font_size=15, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "In matplotlib / GeoPandas:", font_size=20, bold=True, color=RED)
add_para(tf2, "", font_size=6)
add_para(tf2, "gdf.plot(column='value',", font_size=14, color="#555555")
add_para(tf2, "         cmap='YlOrRd',", font_size=14, color="#555555")
add_para(tf2, "         scheme='NaturalBreaks',", font_size=14, color="#555555")
add_para(tf2, "         k=5,", font_size=14, color="#555555")
add_para(tf2, "         legend=True)", font_size=14, color="#555555")
add_para(tf2, "", font_size=10)
add_para(tf2, "scheme options:", font_size=16, bold=True, color=DARK)
add_para(tf2, "'NaturalBreaks', 'EqualInterval',", font_size=14, color="#555555")
add_para(tf2, "'Quantiles', 'UserDefined'", font_size=14, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "Requires: pip install mapclassify", font_size=14, color="#888888")
add_notes(sl,
    "Practical tools — students will use these in Lab 4.\n"
    "- ColorBrewer: the gold standard. All schemes are designed by a cartographer (Cynthia Brewer).\n"
    "- matplotlib integration: cmap= parameter accepts any ColorBrewer name.\n"
    "- scheme= parameter in GeoPandas .plot() requires the mapclassify library.\n"
    "- Demonstrate: colorbrewer2.org in the browser if time allows.\n"
    "- Key message: don't pick colours by guessing. Use a designed palette.")


# ── Slide 17: Unusual map example — organic agriculture cartogram ────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Example: When Maps Distort Reality",
            font_size=28, bold=True, color=RED)
# Organic agriculture cartogram — world cartogram with deformed geometry
img_path = os.path.join(GISC_IMG, "L14_mapmaking", "L14_p46_img01.png")
if os.path.exists(img_path):
    add_image(sl, img_path, 0.8, 1.2, width=7.5)
tf = add_rich_textbox(sl, 8.8, 1.2, 4.2, 5.5)
add_para(tf, "Cartogram: Organic Agriculture", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Country area = hectares of organic farmland", font_size=15, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "What's happening:", font_size=16, bold=True, color=TEAL)
add_para(tf, "Geography is distorted to encode data", font_size=14, color="#555555", bullet=True)
add_para(tf, "Australia dominates (huge organic area)", font_size=14, color="#555555", bullet=True)
add_para(tf, "Some countries nearly disappear", font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "Discussion:", font_size=16, bold=True, color=TEAL)
add_para(tf, "Is this misleading or informative?", font_size=14, color="#555555", bullet=True)
add_para(tf, "What context is missing?", font_size=14, color="#555555", bullet=True)
add_para(tf, "What would a choropleth show?", font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "Cartograms sacrifice familiar geography for data impact.",
         font_size=14, bold=True, color=BLUE)
add_notes(sl,
    "This cartogram is a great discussion starter.\n"
    "- A cartogram resizes countries by a data variable — here, organic agriculture (hectares).\n"
    "- Australia is enormous because it has vast organic rangeland.\n"
    "- Many small countries nearly disappear — is that misleading?\n"
    "- Discussion: is this a 'bad' map? It's unusual, and it DOES distort geography.\n"
    "- But it makes a point that a standard choropleth cannot: the sheer scale difference.\n"
    "- Key lesson: every map type has trade-offs. Know what you're sacrificing.")


# ── Slide 18: Key Concepts ──────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "KEY CONCEPTS", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Today's Takeaways", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 4.5)
add_para(tf, "1.  Every professional map needs: title, legend, scale bar, north arrow, source, CRS, date",
         font_size=20, color=DARK)
add_para(tf, "2.  Match visual variables to data type: hue for categories, value/size for quantities",
         font_size=20, color=DARK)
add_para(tf, "3.  Classification method changes the story — always state which method you used",
         font_size=20, color=DARK)
add_para(tf, "4.  Normalise data before mapping in choropleths (rates, not raw counts)",
         font_size=20, color=DARK)
add_para(tf, "5.  Design for accessibility: colourblind-safe palettes, redundant encoding",
         font_size=20, color=DARK)
add_notes(sl,
    "Five exam-relevant takeaways.\n"
    "- Point 1: the 'list the map elements' question — almost guaranteed on the exam.\n"
    "- Point 2: visual variables and data type matching — a classic short-answer question.\n"
    "- Point 3: classification — 'explain why Natural Breaks is preferred for this dataset'.\n"
    "- Point 4: normalisation — 'why is mapping raw pipe failures per suburb misleading?'\n"
    "- Point 5: accessibility — increasingly important and examinable.")


# ── Slide 19: Discussion ─────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Discussion", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.5, 11.5, 1.5,
            "You're mapping pipe condition ratings (1-5) for a council report.\n"
            "What colour scheme and classification would you use?",
            font_size=24, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 3.8, 11.5, 3.5)
add_para(tf, "Think about:", font_size=18, color="#555555")
add_para(tf, "Is this data categorical or quantitative? (It's ordered: 1=good, 5=critical)",
         font_size=16, color="#888888", bullet=True)
add_para(tf, "Sequential or diverging scheme?", font_size=16, color="#888888", bullet=True)
add_para(tf, "What classification? (Hint: the ratings ARE the classes)",
         font_size=16, color="#888888", bullet=True)
add_para(tf, "Should you normalise? (Per suburb? Per km of pipe?)",
         font_size=16, color="#888888", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Bonus: how would you handle a suburb with only 2 pipes vs one with 200?",
         font_size=16, color="#888888")
add_notes(sl,
    "2-3 minutes in pairs.\n"
    "- Colour scheme: sequential (green=1/good to red=5/critical) or diverging if 3=acceptable.\n"
    "- Classification: Manual — the ratings are already classes. 5 classes = 5 colours.\n"
    "- Normalisation: depends. If mapping individual pipes = no normalisation needed (each pipe has a rating).\n"
    "  If mapping by suburb = must normalise (mean rating, or % in poor condition).\n"
    "- Bonus: small sample size problem. 2 pipes in poor condition in a small suburb vs 20 in a large one.")


# ── Slide 20: Next Up ───────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.5, 11.5, 1.0, "Next Up", font_size=20, color="#aabbc8",
            alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 2.5, 11.5, 1.0, "Lecture 8: Raster Analysis",
            font_size=28, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 4.0, 11.5, 1.0,
            "Raster data models, DEMs, terrain analysis, map algebra",
            font_size=20, color=TEAL, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 5.5, 11.5, 0.5,
            "Weekly Quiz 4 opens after Lab 4",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Preview: Lecture 8 moves to raster analysis — the other half of GIS.\n"
    "- DEMs, terrain analysis, map algebra — the foundation for flood modelling.\n"
    "- Lab 4 is your chance to apply today's cartography principles.\n"
    "- Quiz 4 covers this week's lectures and Lab 4.\n"
    "- Encourage: practice with the study tool — cartography questions are common.")


# Save
pptx_path = os.path.join("Lectures", "Lecture07_CartographyEssentials.pptx")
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

h = doc.add_heading("Lecture 7 — Cartography Essentials", level=1)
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
    ("Demo", "L07_ClassificationMethods.html"),
    ("Week", "4 of 5"),
    ("Prerequisite", "Lectures 1-6. Students should know vector analysis, spatial joins, overlays."),
]
for label, value in meta:
    p = doc.add_paragraph()
    run = p.add_run(f"{label}: ")
    run.bold = True
    p.add_run(value)

doc.add_paragraph("")

notes = [
    ("Slide 1: Title",
     "Week 4, Lecture 7. Today we shift from analysis to communication. "
     "A brilliant analysis is worthless if the map misleads or confuses. "
     "Lab 4 puts these principles into practice."),

    ("Slide 2: Opening — A map is an argument",
     "Start provocative: maps are arguments, not pictures. Every design choice shapes interpretation. "
     "Engineering maps go to councils, courts, communities. "
     "A misleading map can cause real harm: wrong zoning, missed hazards."),

    ("Slide 3: Required map elements",
     "Seven non-negotiable elements: title, legend, scale bar, north arrow, source, CRS, date. "
     "Missing any = unprofessional. Councils will reject submissions with incomplete maps. "
     "In the exam, students will be asked to critique a map — missing elements = marks lost."),

    ("Slide 4: Professional engineering map example",
     "AUTHOR NOTE: Add a real NZ engineering map before delivering. "
     "Walk through it pointing out all seven required elements. "
     "This shows students what professional standard looks like."),

    ("Slide 5: Bertin's visual variables",
     "Seven building blocks: position, size, shape, value, hue, orientation, texture. "
     "Walk through each with the figure. Position is the most powerful. "
     "These are how every map symbol encodes information."),

    ("Slide 6: Matching variables to data types",
     "Core design rule: hue for categories, value/size for quantities. "
     "Rainbow colourmap for quantitative data is the classic mistake. "
     "Ask students: pipe condition (1-5) — hue or value? (Value.) Geological unit? (Hue.)"),

    ("Slide 7: Colour schemes",
     "Three types: sequential (one direction), diverging (two directions from midpoint), qualitative (categories). "
     "Choose based on data structure. ColorBrewer is the gold standard. "
     "In matplotlib: cmap parameter accepts any ColorBrewer name."),

    ("Slide 8: Colour vision deficiency",
     "8% of males affected. In a meeting of 12 engineers, one may struggle with your map. "
     "Design rules: avoid red-green alone, use ColorBrewer safe palettes, add redundant encoding. "
     "Accessible design is professional practice, not optional."),

    ("Slide 9: Classification methods",
     "Walk through the figure: same data, four classifications, four different maps. "
     "Natural Breaks, Equal Interval, Quantile, Manual. "
     "The histograms show where breaks fall relative to the data distribution."),

    ("Slide 10: Classification choice matters",
     "Same data, very different stories depending on classification. "
     "Natural Breaks: best default. Manual: when engineering standards define thresholds. "
     "Always state the method in your legend."),

    ("Slide 11: LIVE DEMO",
     "Open L07_ClassificationMethods.html. Toggle between classification methods. "
     "Watch the map change dramatically. Ask: which makes the area look most at-risk? "
     "This is why you must always report your classification method."),

    ("Slide 12: Good vs bad map",
     "Side by side comparison. BAD: rainbow, no legend, no scale bar, no source. "
     "GOOD: sequential scheme, all elements present. "
     "Same data, very different impressions. This could appear on the exam."),

    ("Slide 13: The choropleth trap",
     "The #1 mapping error: raw counts in unequal polygons. "
     "Solution: normalise by denominator (per km, per capita, per 1000 connections). "
     "Rule: if polygons are different sizes, you MUST normalise."),

    ("Slide 14: How maps deceive",
     "Four methods: cherry-picking breaks, misleading colours, truncated legends, omitting data. "
     "Professional ethics: engineers must represent data honestly. "
     "A misleading map in a resource consent can cause real harm."),

    ("Slide 15: Map design for engineering reports",
     "What councils and clients expect: all elements, professional colours, clear legend, "
     "classification stated, print-friendly. Practical tips: 5-7 classes, white background, "
     "300 dpi for print, consistent symbology."),

    ("Slide 16: Practical tools — ColorBrewer and matplotlib",
     "ColorBrewer: interactive web tool, colourblind-safe options, hex code export. "
     "matplotlib: cmap parameter, scheme parameter with mapclassify. "
     "Key message: use designed palettes, don't guess at colours."),

    ("Slide 17: Misleading map from media",
     "AUTHOR NOTE: Add a real bad map from news media before delivering. "
     "COVID case maps by country (raw counts), election maps (land area bias), "
     "or any NZ media map with problems. Makes the 'maps deceive' point concrete."),

    ("Slide 18: Key Concepts",
     "Five takeaways: map elements, visual variables, classification, normalisation, accessibility. "
     "All are examinable. The 'list map elements' question is almost guaranteed."),

    ("Slide 19: Discussion",
     "Pipe condition ratings (1-5) for a council report. What colour scheme and classification? "
     "Sequential (green-to-red), Manual (ratings are already classes). "
     "Normalisation depends on whether mapping individual pipes or by suburb."),

    ("Slide 20: Next Up",
     "Lecture 8: Raster Analysis — DEMs, terrain, map algebra. "
     "Lab 4: applying today's cartography principles. "
     "Quiz 4 covers this week."),
]

for slide_title, note in notes:
    h = doc.add_heading(slide_title, level=2)
    for run in h.runs:
        run.font.color.rgb = DocRGB(15, 52, 96)
        run.font.size = DocPt(13)
    doc.add_paragraph(note)
    doc.add_paragraph("")

notes_path = os.path.join("Lectures", "notes", "Lecture07_Notes.docx")
doc.save(notes_path)
print(f"Saved: {notes_path}")
print("\nDone! Lecture 07 complete.")
