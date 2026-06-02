#!/usr/bin/env python3
"""
Build script for Lecture 6 slides: Google Earth Engine Python API
Course: Advanced GIS for Civil & Environmental Systems (400/600-level)
University of Canterbury

Generates PowerPoint slides and accompanying figures using python-pptx
and matplotlib.

Usage:
    python build_L6_slides.py

Outputs:
    slides/L6_Google_Earth_Engine.pptx
    slides/figures/L6_gee_architecture.png
    slides/figures/L6_image_collection.png
    slides/figures/L6_ndvi_workflow.png
    slides/figures/L6_compositing.png
"""

import os
import textwrap
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch
import matplotlib.patheffects as pe
import numpy as np

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# ---------------------------------------------------------------------------
# Style constants
# ---------------------------------------------------------------------------
BLUE = "#0f3460"
RED = "#dc3545"
TEAL = "#00b4d8"
LIGHT = "#e8f0fe"
DARK = "#1a1a2e"
WHITE = "#ffffff"
GREY = "#f5f7fa"

SLIDE_WIDTH = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)

TITLE_FONT = "Calibri"
BODY_FONT = "Calibri"
CODE_FONT = "Consolas"

# Directories
SCRIPT_DIR = Path(__file__).resolve().parent
FIGURES_DIR = SCRIPT_DIR / "figures"
OUTPUT_PPTX = SCRIPT_DIR / "L6_Google_Earth_Engine.pptx"


def hex_to_rgb(h: str) -> RGBColor:
    """Convert hex colour string to pptx RGBColor."""
    h = h.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def hex_to_mpl(h: str):
    """Convert hex colour to matplotlib-compatible tuple."""
    h = h.lstrip("#")
    return (int(h[0:2], 16) / 255, int(h[2:4], 16) / 255, int(h[4:6], 16) / 255)


# ===================================================================
# FIGURE GENERATION
# ===================================================================

def make_figure_gee_architecture():
    """L6_gee_architecture.png -- client/server diagram for GEE."""
    fig, ax = plt.subplots(figsize=(14, 6))
    fig.patch.set_facecolor(hex_to_mpl(GREY))
    ax.set_xlim(0, 14)
    ax.set_ylim(0, 7)
    ax.axis("off")
    ax.set_title("Google Earth Engine: Client-Server Architecture",
                 fontsize=18, fontweight="bold", color=hex_to_mpl(BLUE), pad=15)

    # --- Client side ---
    client_bg = FancyBboxPatch((0.5, 0.5), 4.5, 5.5, boxstyle="round,pad=0.3",
                                facecolor="#e0f7fa", edgecolor=hex_to_mpl(TEAL),
                                linewidth=2.5)
    ax.add_patch(client_bg)
    ax.text(2.75, 5.7, "CLIENT SIDE", fontsize=14, ha="center", va="center",
            fontweight="bold", color=hex_to_mpl(TEAL))
    ax.text(2.75, 5.2, "(Your computer)", fontsize=10, ha="center",
            va="center", color=hex_to_mpl(DARK), style="italic")

    client_items = [
        ("Python / Jupyter", 4.3, BLUE),
        ("ee.Image, ee.Filter, ...", 3.5, DARK),
        ("Builds computation\ngraph (lazy)", 2.5, DARK),
        ("Sends instructions\nto server", 1.5, DARK),
    ]
    for label, y, color in client_items:
        box = FancyBboxPatch((1.0, y - 0.3), 3.5, 0.65, boxstyle="round,pad=0.1",
                              facecolor=hex_to_mpl(WHITE), edgecolor=hex_to_mpl(color),
                              linewidth=1.5)
        ax.add_patch(box)
        ax.text(2.75, y + 0.02, label, fontsize=9, ha="center", va="center",
                color=hex_to_mpl(color), fontweight="bold" if color == BLUE else "normal")

    # --- Arrow between client and server ---
    ax.annotate("", xy=(8.8, 3.5), xytext=(5.2, 3.5),
                 arrowprops=dict(arrowstyle="->", color=hex_to_mpl(RED),
                                 lw=3, connectionstyle="arc3,rad=0"))
    ax.text(7.0, 4.0, "API request\n(computation graph)", fontsize=9,
            ha="center", va="center", color=hex_to_mpl(RED), fontweight="bold")

    ax.annotate("", xy=(5.2, 2.5), xytext=(8.8, 2.5),
                 arrowprops=dict(arrowstyle="->", color=hex_to_mpl(TEAL),
                                 lw=3, connectionstyle="arc3,rad=0"))
    ax.text(7.0, 2.0, "Results\n(numbers, thumbnails, tiles)", fontsize=9,
            ha="center", va="center", color=hex_to_mpl(TEAL), fontweight="bold")

    # --- Server side ---
    server_bg = FancyBboxPatch((9.0, 0.5), 4.5, 5.5, boxstyle="round,pad=0.3",
                                facecolor=hex_to_mpl(LIGHT), edgecolor=hex_to_mpl(BLUE),
                                linewidth=2.5)
    ax.add_patch(server_bg)
    ax.text(11.25, 5.7, "SERVER SIDE", fontsize=14, ha="center", va="center",
            fontweight="bold", color=hex_to_mpl(BLUE))
    ax.text(11.25, 5.2, "(Google Cloud)", fontsize=10, ha="center",
            va="center", color=hex_to_mpl(DARK), style="italic")

    server_items = [
        ("Data Catalog\n(petabytes)", 4.3, BLUE),
        ("Distributed\ncomputation", 3.3, DARK),
        ("Results cache", 2.3, DARK),
        ("Tile rendering", 1.5, DARK),
    ]
    for label, y, color in server_items:
        box = FancyBboxPatch((9.5, y - 0.3), 3.5, 0.65, boxstyle="round,pad=0.1",
                              facecolor=hex_to_mpl(WHITE), edgecolor=hex_to_mpl(color),
                              linewidth=1.5)
        ax.add_patch(box)
        ax.text(11.25, y + 0.02, label, fontsize=9, ha="center", va="center",
                color=hex_to_mpl(color), fontweight="bold" if color == BLUE else "normal")

    # Key insight box
    ax.text(7.0, 0.6, "Key: Your code describes WHAT to compute. "
            "Google's servers decide HOW to compute it.",
            fontsize=10, ha="center", va="center", fontweight="bold",
            color=hex_to_mpl(DARK),
            bbox=dict(boxstyle="round,pad=0.4", facecolor=hex_to_mpl(WHITE),
                      edgecolor=hex_to_mpl(RED), linewidth=2, alpha=0.9))

    plt.tight_layout()
    out = FIGURES_DIR / "L6_gee_architecture.png"
    fig.savefig(out, dpi=200, bbox_inches="tight", facecolor=fig.get_facecolor())
    plt.close(fig)
    print(f"  Saved {out}")


def make_figure_image_collection():
    """L6_image_collection.png -- filtering pipeline diagram."""
    fig, ax = plt.subplots(figsize=(14, 5))
    fig.patch.set_facecolor(hex_to_mpl(GREY))
    ax.set_xlim(0, 16)
    ax.set_ylim(0, 6)
    ax.axis("off")
    ax.set_title("ImageCollection Filtering Pipeline", fontsize=18,
                 fontweight="bold", color=hex_to_mpl(BLUE), pad=15)

    # Pipeline stages
    stages = [
        {"x": 1.0, "label": "Full Catalog\n~50M images", "color": DARK,
         "count": "All Sentinel-2\nimages globally"},
        {"x": 4.5, "label": "filterBounds()\nCanterbury AOI", "color": BLUE,
         "count": "~5,000 images"},
        {"x": 8.0, "label": "filterDate()\n2024-01-01 to\n2024-03-01", "color": TEAL,
         "count": "~30 images"},
        {"x": 11.5, "label": "filter()\ncloud < 20%", "color": RED,
         "count": "~8 images"},
    ]

    for stage in stages:
        # Stage box
        box = FancyBboxPatch((stage["x"] - 0.8, 2.5), 2.8, 2.2,
                              boxstyle="round,pad=0.2",
                              facecolor=hex_to_mpl(stage["color"]),
                              edgecolor=hex_to_mpl(stage["color"]),
                              linewidth=2)
        ax.add_patch(box)
        ax.text(stage["x"] + 0.6, 3.6, stage["label"], fontsize=10,
                ha="center", va="center", fontweight="bold",
                color=hex_to_mpl(WHITE))

        # Count label below
        ax.text(stage["x"] + 0.6, 1.8, stage["count"], fontsize=9,
                ha="center", va="center", color=hex_to_mpl(DARK),
                bbox=dict(boxstyle="round,pad=0.2", facecolor=hex_to_mpl(WHITE),
                          edgecolor=hex_to_mpl(stage["color"]), alpha=0.8))

    # Arrows between stages
    for x_start, x_end in [(2.8, 3.7), (6.3, 7.2), (9.8, 10.7)]:
        ax.annotate("", xy=(x_end, 3.6), xytext=(x_start, 3.6),
                     arrowprops=dict(arrowstyle="->", color=hex_to_mpl(DARK),
                                     lw=2.5))

    # Result box
    result = FancyBboxPatch((13.5, 2.8), 2.2, 1.5, boxstyle="round,pad=0.2",
                             facecolor="#d4edda", edgecolor="#2a7f3f", linewidth=2)
    ax.add_patch(result)
    ax.text(14.6, 3.55, "Ready to\nanalyse!", fontsize=11, ha="center",
            va="center", fontweight="bold", color="#2a7f3f")

    ax.annotate("", xy=(13.5, 3.6), xytext=(12.9, 3.6),
                 arrowprops=dict(arrowstyle="->", color="#2a7f3f", lw=2.5))

    # Code annotation at bottom
    ax.text(8, 0.8, ('s2 = ee.ImageCollection("COPERNICUS/S2_SR_HARMONIZED")'
                     '.filterBounds(aoi).filterDate("2024-01-01","2024-03-01")'
                     '.filter(ee.Filter.lt("CLOUDY_PIXEL_PERCENTAGE", 20))'),
            fontsize=8, ha="center", va="center", family="monospace",
            color=hex_to_mpl(DARK),
            bbox=dict(boxstyle="round,pad=0.3", facecolor=hex_to_mpl(WHITE),
                      edgecolor=hex_to_mpl(BLUE), alpha=0.8))

    plt.tight_layout()
    out = FIGURES_DIR / "L6_image_collection.png"
    fig.savefig(out, dpi=200, bbox_inches="tight", facecolor=fig.get_facecolor())
    plt.close(fig)
    print(f"  Saved {out}")


def make_figure_ndvi_workflow():
    """L6_ndvi_workflow.png -- band math -> index -> map."""
    fig, axes = plt.subplots(1, 4, figsize=(16, 4.5))
    fig.patch.set_facecolor(hex_to_mpl(GREY))
    fig.suptitle("NDVI Computation Workflow", fontsize=18, fontweight="bold",
                 color=hex_to_mpl(BLUE), y=1.02)

    # Panel 1: Sentinel-2 bands
    ax = axes[0]
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.axis("off")
    ax.set_title("1. Sentinel-2 Bands", fontsize=13, fontweight="bold",
                 color=hex_to_mpl(BLUE), pad=8)

    bands = [
        ("B2 (Blue)", "#0066cc", 8.5),
        ("B3 (Green)", "#00cc66", 7.3),
        ("B4 (Red)", "#cc0000", 6.1),
        ("B8 (NIR)", "#990099", 4.9),
        ("B11 (SWIR1)", "#cc6600", 3.7),
        ("B12 (SWIR2)", "#996633", 2.5),
    ]
    for name, color, y in bands:
        rect = FancyBboxPatch((1, y - 0.4), 8, 0.8, boxstyle="round,pad=0.1",
                               facecolor=color, edgecolor=hex_to_mpl(DARK),
                               linewidth=1, alpha=0.7)
        ax.add_patch(rect)
        ax.text(5, y, name, fontsize=9, ha="center", va="center",
                color=hex_to_mpl(WHITE), fontweight="bold")

    ax.text(5, 1.3, "13 spectral bands\n10-60 m resolution",
            fontsize=8, ha="center", va="center", color=hex_to_mpl(DARK))

    # Panel 2: Band selection
    ax = axes[1]
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.axis("off")
    ax.set_title("2. Select RED & NIR", fontsize=13, fontweight="bold",
                 color=hex_to_mpl(BLUE), pad=8)

    # RED band
    rect_red = FancyBboxPatch((1, 6.5), 8, 1.2, boxstyle="round,pad=0.15",
                               facecolor="#cc0000", edgecolor=hex_to_mpl(DARK),
                               linewidth=2)
    ax.add_patch(rect_red)
    ax.text(5, 7.1, "B4 (Red): 665 nm", fontsize=11, ha="center", va="center",
            color=hex_to_mpl(WHITE), fontweight="bold")

    # NIR band
    rect_nir = FancyBboxPatch((1, 3.5), 8, 1.2, boxstyle="round,pad=0.15",
                               facecolor="#990099", edgecolor=hex_to_mpl(DARK),
                               linewidth=2)
    ax.add_patch(rect_nir)
    ax.text(5, 4.1, "B8 (NIR): 842 nm", fontsize=11, ha="center", va="center",
            color=hex_to_mpl(WHITE), fontweight="bold")

    ax.text(5, 1.5, '.select(["B8", "B4"])', fontsize=9, ha="center",
            va="center", family="monospace", color=hex_to_mpl(DARK),
            bbox=dict(boxstyle="round,pad=0.3", facecolor=hex_to_mpl(WHITE),
                      edgecolor=hex_to_mpl(BLUE), alpha=0.8))

    # Panel 3: NDVI formula
    ax = axes[2]
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.axis("off")
    ax.set_title("3. Compute NDVI", fontsize=13, fontweight="bold",
                 color=hex_to_mpl(BLUE), pad=8)

    # Formula box
    formula_bg = FancyBboxPatch((0.5, 5.0), 9, 2.5, boxstyle="round,pad=0.3",
                                 facecolor=hex_to_mpl(WHITE),
                                 edgecolor=hex_to_mpl(TEAL), linewidth=2)
    ax.add_patch(formula_bg)
    ax.text(5, 6.8, "NDVI =", fontsize=16, ha="center", va="center",
            fontweight="bold", color=hex_to_mpl(DARK))
    ax.text(5, 5.8, "NIR - Red", fontsize=14, ha="center", va="center",
            color=hex_to_mpl(DARK))
    ax.plot([3.5, 6.5], [5.5, 5.5], '-', color=hex_to_mpl(DARK), lw=2)
    ax.text(5, 5.2, "NIR + Red", fontsize=14, ha="center", va="center",
            color=hex_to_mpl(DARK))

    # Value range
    ax.text(5, 3.5, "Range: -1 to +1", fontsize=11, ha="center", va="center",
            fontweight="bold", color=hex_to_mpl(DARK))
    ax.text(5, 2.7, "< 0.1: bare soil / water", fontsize=9, ha="center",
            va="center", color="#8b4513")
    ax.text(5, 2.1, "0.2-0.5: sparse vegetation", fontsize=9, ha="center",
            va="center", color="#9acd32")
    ax.text(5, 1.5, "> 0.6: dense vegetation", fontsize=9, ha="center",
            va="center", color="#006400")

    # Panel 4: NDVI map (simulated)
    ax = axes[3]
    ax.set_title("4. Visualise NDVI Map", fontsize=13, fontweight="bold",
                 color=hex_to_mpl(BLUE), pad=8)

    # Generate synthetic NDVI-like data
    np.random.seed(42)
    x = np.linspace(0, 5, 100)
    y = np.linspace(0, 5, 100)
    X, Y = np.meshgrid(x, y)
    ndvi = 0.3 + 0.25 * np.sin(X) * np.cos(Y) + 0.15 * np.random.randn(100, 100)
    ndvi = np.clip(ndvi, -0.1, 0.9)

    # Add some "water" (low NDVI)
    ndvi[70:85, 40:70] = -0.05 + 0.02 * np.random.randn(15, 30)

    im = ax.imshow(ndvi, cmap="RdYlGn", vmin=-0.1, vmax=0.9, aspect="equal",
                   extent=[171.5, 173.0, -44.0, -43.0])
    ax.set_xlabel("Longitude", fontsize=9)
    ax.set_ylabel("Latitude", fontsize=9)
    ax.tick_params(labelsize=7)
    cbar = plt.colorbar(im, ax=ax, shrink=0.7, label="NDVI")
    cbar.ax.tick_params(labelsize=7)

    plt.tight_layout()
    out = FIGURES_DIR / "L6_ndvi_workflow.png"
    fig.savefig(out, dpi=200, bbox_inches="tight", facecolor=fig.get_facecolor())
    plt.close(fig)
    print(f"  Saved {out}")


def make_figure_compositing():
    """L6_compositing.png -- temporal compositing methods."""
    fig, axes = plt.subplots(1, 3, figsize=(15, 5))
    fig.patch.set_facecolor(hex_to_mpl(GREY))
    fig.suptitle("Temporal Compositing Methods", fontsize=18, fontweight="bold",
                 color=hex_to_mpl(BLUE), y=1.02)

    np.random.seed(42)
    n_images = 8
    x = np.arange(n_images)

    # Simulated pixel values across time (one pixel, multiple images)
    values = [0.35, 0.42, 0.10, 0.55, 0.48, 0.08, 0.52, 0.45]  # some cloudy (low)
    is_cloudy = [False, False, True, False, False, True, False, False]
    colors = [hex_to_mpl(TEAL) if not c else hex_to_mpl(RED) for c in is_cloudy]

    # Panel 1: Median composite
    ax = axes[0]
    ax.set_title("Median Composite", fontsize=14, fontweight="bold",
                 color=hex_to_mpl(BLUE), pad=10)
    ax.bar(x, values, color=colors, edgecolor=hex_to_mpl(DARK), linewidth=0.5)
    median_val = np.median([v for v, c in zip(values, is_cloudy) if not c])
    ax.axhline(median_val, color=hex_to_mpl(BLUE), lw=2, ls="--",
               label=f"Median = {median_val:.2f}")
    ax.set_xlabel("Image index", fontsize=10)
    ax.set_ylabel("Pixel value", fontsize=10)
    ax.set_ylim(0, 0.7)
    ax.legend(fontsize=9)
    ax.set_facecolor(hex_to_mpl(WHITE))

    # Annotation
    ax.text(0.5, 0.95, ".median()\nRobust to outliers/clouds",
            transform=ax.transAxes, fontsize=8, ha="center", va="top",
            bbox=dict(boxstyle="round,pad=0.3", facecolor=hex_to_mpl(LIGHT),
                      edgecolor=hex_to_mpl(BLUE), alpha=0.9))

    # Panel 2: Mean composite
    ax = axes[1]
    ax.set_title("Mean Composite", fontsize=14, fontweight="bold",
                 color=hex_to_mpl(BLUE), pad=10)
    ax.bar(x, values, color=colors, edgecolor=hex_to_mpl(DARK), linewidth=0.5)
    mean_val = np.mean(values)
    mean_clean = np.mean([v for v, c in zip(values, is_cloudy) if not c])
    ax.axhline(mean_val, color=hex_to_mpl(RED), lw=2, ls="--",
               label=f"Mean (all) = {mean_val:.2f}")
    ax.axhline(mean_clean, color=hex_to_mpl(TEAL), lw=2, ls=":",
               label=f"Mean (clean) = {mean_clean:.2f}")
    ax.set_xlabel("Image index", fontsize=10)
    ax.set_ylim(0, 0.7)
    ax.legend(fontsize=8)
    ax.set_facecolor(hex_to_mpl(WHITE))

    ax.text(0.5, 0.95, ".mean()\nSensitive to cloudy pixels",
            transform=ax.transAxes, fontsize=8, ha="center", va="top",
            bbox=dict(boxstyle="round,pad=0.3", facecolor=hex_to_mpl(LIGHT),
                      edgecolor=hex_to_mpl(RED), alpha=0.9))

    # Panel 3: Max NDVI composite
    ax = axes[2]
    ax.set_title("Max-Value Composite", fontsize=14, fontweight="bold",
                 color=hex_to_mpl(BLUE), pad=10)
    ndvi_series = [0.35, 0.42, 0.10, 0.55, 0.48, 0.08, 0.52, 0.45]
    ax.bar(x, ndvi_series, color=colors, edgecolor=hex_to_mpl(DARK), linewidth=0.5)
    max_val = max(ndvi_series)
    ax.axhline(max_val, color="#2a7f3f", lw=2, ls="--",
               label=f"Max = {max_val:.2f}")
    ax.set_xlabel("Image index", fontsize=10)
    ax.set_ylim(0, 0.7)
    ax.legend(fontsize=9)
    ax.set_facecolor(hex_to_mpl(WHITE))

    ax.text(0.5, 0.95, ".max()\nPeak greenness composite",
            transform=ax.transAxes, fontsize=8, ha="center", va="top",
            bbox=dict(boxstyle="round,pad=0.3", facecolor=hex_to_mpl(LIGHT),
                      edgecolor="#2a7f3f", alpha=0.9))

    # Legend for bar colours
    red_patch = mpatches.Patch(color=hex_to_mpl(RED), label="Cloudy")
    teal_patch = mpatches.Patch(color=hex_to_mpl(TEAL), label="Clear")
    fig.legend(handles=[teal_patch, red_patch], loc="lower center", ncol=2,
               fontsize=10, frameon=True, fancybox=True)

    plt.tight_layout()
    fig.subplots_adjust(bottom=0.15)
    out = FIGURES_DIR / "L6_compositing.png"
    fig.savefig(out, dpi=200, bbox_inches="tight", facecolor=fig.get_facecolor())
    plt.close(fig)
    print(f"  Saved {out}")


# ===================================================================
# POWERPOINT HELPERS
# ===================================================================

def set_slide_bg(slide, hex_color):
    """Set the background fill of a slide."""
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = hex_to_rgb(hex_color)


def add_textbox(slide, left, top, width, height, text, font_size=18,
                font_color=DARK, bold=False, alignment=PP_ALIGN.LEFT,
                font_name=BODY_FONT):
    """Add a text box to a slide."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = hex_to_rgb(font_color)
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    return txBox


def add_multiline_textbox(slide, left, top, width, height, lines,
                          font_size=16, font_color=DARK, bold=False,
                          alignment=PP_ALIGN.LEFT, font_name=BODY_FONT,
                          line_spacing=1.3):
    """Add a text box with multiple lines/paragraphs."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True

    for i, line in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = line
        p.font.size = Pt(font_size)
        p.font.color.rgb = hex_to_rgb(font_color)
        p.font.bold = bold
        p.font.name = font_name
        p.alignment = alignment
        p.space_after = Pt(font_size * (line_spacing - 1) * 2)
    return txBox


def add_bullet_list(slide, left, top, width, height, items,
                    font_size=16, font_color=DARK, bullet_char="•",
                    font_name=BODY_FONT, line_spacing=1.4):
    """Add a bulleted list to a slide."""
    lines = [f"{bullet_char}  {item}" for item in items]
    return add_multiline_textbox(slide, left, top, width, height, lines,
                                 font_size=font_size, font_color=font_color,
                                 font_name=font_name, line_spacing=line_spacing)


def add_code_block(slide, left, top, width, height, code, font_size=12):
    """Add a styled code block to a slide."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True

    # Background shape behind code
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top,
                                    width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(DARK)
    shape.line.fill.background()
    sp = shape._element
    sp.getparent().remove(sp)
    slide.shapes._spTree.insert(2, sp)

    for i, line in enumerate(code.split("\n")):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = line
        p.font.size = Pt(font_size)
        p.font.color.rgb = hex_to_rgb("#a8e6cf")
        p.font.name = CODE_FONT
        p.space_after = Pt(2)
    return txBox


def add_title_bar(slide, text, subtitle=None):
    """Add a coloured title bar at the top of a content slide."""
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0),
                                    SLIDE_WIDTH, Inches(1.3))
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(BLUE)
    shape.line.fill.background()

    add_textbox(slide, Inches(0.6), Inches(0.15), Inches(12), Inches(0.7),
                text, font_size=30, font_color=WHITE, bold=True)

    if subtitle:
        add_textbox(slide, Inches(0.6), Inches(0.75), Inches(12), Inches(0.45),
                    subtitle, font_size=16, font_color=LIGHT)

    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(1.3),
                                    SLIDE_WIDTH, Inches(0.04))
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(TEAL)
    shape.line.fill.background()


def add_slide_number(slide, num, total):
    """Add slide number in bottom right."""
    add_textbox(slide, Inches(12.0), Inches(7.1), Inches(1.2), Inches(0.3),
                f"{num} / {total}", font_size=10, font_color=DARK,
                alignment=PP_ALIGN.RIGHT)


def add_image(slide, image_path, left, top, width=None, height=None):
    """Add an image to a slide if it exists."""
    if os.path.exists(image_path):
        kwargs = {"left": left, "top": top}
        if width:
            kwargs["width"] = width
        if height:
            kwargs["height"] = height
        slide.shapes.add_picture(str(image_path), **kwargs)
        return True
    return False


# ===================================================================
# SLIDE CONSTRUCTION
# ===================================================================

def build_slides():
    """Build the full slide deck."""
    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT
    blank_layout = prs.slide_layouts[6]

    total_slides = 20

    # ------------------------------------------------------------------
    # Slide 1: Title slide
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, DARK)

    add_textbox(slide, Inches(0.8), Inches(1.5), Inches(11.5), Inches(1.5),
                "L6 — Google Earth Engine Python API", font_size=44,
                font_color=WHITE, bold=True)

    add_textbox(slide, Inches(0.8), Inches(3.2), Inches(11.5), Inches(0.8),
                "Module 2: Cloud GIS & Spatial Pipelines", font_size=24,
                font_color=TEAL)

    add_multiline_textbox(slide, Inches(0.8), Inches(4.5), Inches(11), Inches(1.5),
                          ["Advanced GIS for Civil & Environmental Systems",
                           "University of Canterbury | 2026"],
                          font_size=18, font_color=LIGHT)

    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(3.0),
                                    Inches(5), Inches(0.06))
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(TEAL)
    shape.line.fill.background()

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Today we put cloud GIS into practice with Google Earth Engine. "
        "GEE provides free access to the world's largest public catalog of "
        "satellite imagery and geospatial data, with server-side processing "
        "that lets us analyse decades of data without downloading anything."
    )

    add_slide_number(slide, 1, total_slides)

    # ------------------------------------------------------------------
    # Slide 2: Learning objectives
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Learning Objectives")

    objectives = [
        "Explain the GEE client-server architecture and lazy evaluation model",
        "Authenticate and initialise the Earth Engine Python API",
        "Load, filter, and visualise Image and ImageCollection objects",
        "Compute spectral indices (NDVI) using band math",
        "Create temporal composites using reducers (median, mean, max)",
        "Extract time series data for a point or region of interest",
        "Use geemap for interactive visualisation in Jupyter",
    ]
    add_bullet_list(slide, Inches(0.8), Inches(1.7), Inches(11.5), Inches(5.0),
                    objectives, font_size=17, font_color=DARK)

    add_textbox(slide, Inches(0.8), Inches(6.8), Inches(11), Inches(0.4),
                "Addresses MLO5-6: Access cloud geospatial data and build "
                "automated spatial analysis pipelines",
                font_size=12, font_color=TEAL)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Seven objectives spanning Bloom's levels 2-4: Understand (explain), "
        "Apply (authenticate, load, filter, compute, create, extract), and "
        "Analyse (compare compositing methods). Students should be able to "
        "run a basic GEE analysis pipeline by the end of the lab."
    )

    add_slide_number(slide, 2, total_slides)

    # ------------------------------------------------------------------
    # Slide 3: What is Google Earth Engine?
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "What is Google Earth Engine?",
                  "A planetary-scale platform for earth science data and analysis")

    col1 = [
        "Multi-petabyte catalog of satellite and geospatial data",
        "40+ years of imagery: Landsat (1972-), Sentinel (2015-)",
        "Climate, terrain, land cover, population, and more",
        "Server-side computation on Google infrastructure",
        "Free for research, education, and non-commercial use",
        "Python API (earthengine-api) + JavaScript Code Editor",
    ]
    add_bullet_list(slide, Inches(0.8), Inches(1.7), Inches(6.0), Inches(4.5),
                    col1, font_size=15, font_color=DARK)

    # Stats box
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                    Inches(7.5), Inches(1.7), Inches(5.3), Inches(4.0))
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(LIGHT)
    shape.line.color.rgb = hex_to_rgb(TEAL)

    stats = [
        ("900+", "datasets in the catalog"),
        ("80+ PB", "of data (growing daily)"),
        ("1000s", "of parallel processors"),
        ("~1 TB/day", "new Sentinel-2 data"),
        ("Free", "for academic research"),
    ]
    y_start = Inches(1.9)
    for i, (num, desc) in enumerate(stats):
        add_textbox(slide, Inches(7.7), y_start + Inches(i * 0.7),
                    Inches(1.5), Inches(0.6),
                    num, font_size=20, font_color=TEAL, bold=True)
        add_textbox(slide, Inches(9.3), y_start + Inches(i * 0.7),
                    Inches(3.3), Inches(0.6),
                    desc, font_size=14, font_color=DARK)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Emphasise the scale. One of the key advantages is that Google maintains "
        "the data -- students do not need to download, store, or pre-process "
        "satellite imagery. Ask: how long would it take to download 80 PB?"
    )

    add_slide_number(slide, 3, total_slides)

    # ------------------------------------------------------------------
    # Slide 4: Client-server architecture
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Client-Server Architecture",
                  "The most important concept to understand")

    fig_path = FIGURES_DIR / "L6_gee_architecture.png"
    add_image(slide, fig_path, Inches(0.3), Inches(1.5), width=Inches(12.7))

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "This is the CRITICAL concept. Students must understand that ee objects "
        "are NOT local Python objects containing data. They are proxies that "
        "describe operations. Nothing runs until .getInfo(), .compute(), or "
        "Map.addLayer() is called. Common mistake: trying to print(ee_image) "
        "and expecting pixel values. Analogy: writing a recipe vs cooking."
    )

    add_slide_number(slide, 4, total_slides)

    # ------------------------------------------------------------------
    # Slide 5: Server-side vs client-side
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Server-Side vs Client-Side Objects",
                  "The source of most GEE beginner confusion")

    rows = [
        ("Concept", "Client-Side (Python)", "Server-Side (Earth Engine)"),
        ("Number", "x = 42", "x = ee.Number(42)"),
        ("String", 's = "hello"', 's = ee.String("hello")'),
        ("List", "l = [1, 2, 3]", "l = ee.List([1, 2, 3])"),
        ("Dictionary", 'd = {"a": 1}', 'd = ee.Dictionary({"a": 1})'),
        ("Image", "(no equivalent)", "img = ee.Image(...)"),
        ("Looping", "for x in list:", ".map(function)"),
        ("Conditional", "if x > 0:", "ee.Algorithms.If(...)"),
    ]

    y = Inches(1.6)
    for i, (concept, client, server) in enumerate(rows):
        is_header = (i == 0)
        bg_color = BLUE if is_header else (LIGHT if i % 2 == 0 else WHITE)
        text_color = WHITE if is_header else DARK
        fs = 13

        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                        Inches(0.5), y, Inches(12.3), Inches(0.55))
        shape.fill.solid()
        shape.fill.fore_color.rgb = hex_to_rgb(bg_color)
        shape.line.fill.background()

        fn = BODY_FONT if is_header else CODE_FONT
        add_textbox(slide, Inches(0.6), y, Inches(2.5), Inches(0.55),
                    concept, font_size=fs, font_color=text_color,
                    bold=is_header, font_name=BODY_FONT)
        add_textbox(slide, Inches(3.3), y, Inches(4.3), Inches(0.55),
                    client, font_size=fs, font_color=text_color,
                    font_name=fn)
        add_textbox(slide, Inches(7.8), y, Inches(5.0), Inches(0.55),
                    server, font_size=fs, font_color=text_color,
                    font_name=fn)
        y += Inches(0.55)

    # Rule box
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                    Inches(0.8), Inches(6.2), Inches(11.5), Inches(0.9))
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(LIGHT)
    shape.line.color.rgb = hex_to_rgb(RED)
    add_textbox(slide, Inches(1.0), Inches(6.3), Inches(11), Inches(0.7),
                "Rule: You cannot mix server-side and client-side operations. "
                "Use .getInfo() to bring server values to the client, but use it sparingly "
                "-- each call is a network round-trip.",
                font_size=14, font_color=RED, bold=True)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Walk through the table row by row. The key insight: for every Python "
        "concept, there is an ee equivalent. You must use the ee version when "
        "working with server-side data. Python for-loops become .map(). "
        "Python if-statements become ee.Algorithms.If(). This is the hardest "
        "conceptual hurdle for new GEE users."
    )

    add_slide_number(slide, 5, total_slides)

    # ------------------------------------------------------------------
    # Slide 6: Authentication and initialisation
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Authentication & Initialisation",
                  "One-time setup, then one line per session")

    code = textwrap.dedent("""\
        import ee

        # First time only: authenticate with Google
        ee.Authenticate()
        # Opens a browser window for OAuth consent
        # Stores credentials locally

        # Every session: initialise with your cloud project
        ee.Initialize(project='your-gee-project-id')

        # Verify it works
        print(ee.String("Hello from Earth Engine!").getInfo())""")
    add_code_block(slide, Inches(0.5), Inches(1.7), Inches(7.0), Inches(4.0),
                   code, font_size=13)

    items = [
        "ee.Authenticate(): one-time, stores OAuth token locally",
        "ee.Initialize(): required every session",
        "project: your GEE cloud project ID",
        "Free project: console.cloud.google.com",
        "Students: register at earthengine.google.com",
        "May take 1-2 days for approval",
    ]
    add_bullet_list(slide, Inches(7.8), Inches(1.7), Inches(5.2), Inches(4.0),
                    items, font_size=14, font_color=DARK)

    # Tip box
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                    Inches(0.8), Inches(6.0), Inches(11.5), Inches(1.0))
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(LIGHT)
    shape.line.color.rgb = hex_to_rgb(TEAL)
    add_textbox(slide, Inches(1.0), Inches(6.1), Inches(11), Inches(0.8),
                "If you cannot get GEE access in time, the lab notebook includes a fallback "
                "path using pre-saved sample data so you can still complete the exercises.",
                font_size=13, font_color=DARK, bold=True)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Authentication can be tricky. Walk through the process step by step. "
        "Some students may have trouble with institutional Google accounts vs "
        "personal accounts. Have a backup plan (shared project, or saved data). "
        "The project ID is from Google Cloud Console, not the GEE Code Editor."
    )

    add_slide_number(slide, 6, total_slides)

    # ------------------------------------------------------------------
    # Slide 7: ee.Image -- single images
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "ee.Image: Working with Single Images",
                  "The fundamental raster object in GEE")

    code = textwrap.dedent("""\
        # Load a single Sentinel-2 image by ID
        image = ee.Image(
            'COPERNICUS/S2_SR_HARMONIZED/20240115T222541_20240115T222538_T59GMP'
        )

        # Inspect bands
        print(image.bandNames().getInfo())
        # ['B1', 'B2', 'B3', 'B4', 'B5', ... 'B12', 'QA60', 'SCL']

        # Get image properties (metadata)
        props = image.getInfo()['properties']
        print(f"Date: {props['GENERATION_TIME']}")
        print(f"Cloud cover: {props['CLOUDY_PIXEL_PERCENTAGE']:.1f}%")

        # Select specific bands
        rgb = image.select(['B4', 'B3', 'B2'])

        # Compute a derived band
        ndvi = image.normalizedDifference(['B8', 'B4'])
        ndvi = ndvi.rename('NDVI')""")
    add_code_block(slide, Inches(0.5), Inches(1.6), Inches(7.5), Inches(5.2),
                   code, font_size=11)

    items = [
        "ee.Image: multi-band raster on the server",
        ".bandNames(): list all bands",
        ".select(): pick specific bands",
        ".normalizedDifference(): (B1-B2)/(B1+B2)",
        ".getInfo(): fetch metadata to Python",
        "Operations are lazy until triggered",
        "Each image has properties (metadata)",
    ]
    add_bullet_list(slide, Inches(8.3), Inches(1.7), Inches(4.7), Inches(4.0),
                    items, font_size=14, font_color=DARK)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Start with a single image before moving to collections. Show how to "
        "find image IDs from the GEE Data Catalog. Emphasise that .getInfo() "
        "triggers actual computation -- everything else is lazy. "
        "normalizedDifference is a convenience method for NDVI."
    )

    add_slide_number(slide, 7, total_slides)

    # ------------------------------------------------------------------
    # Slide 8: ee.ImageCollection -- filtering
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "ee.ImageCollection: Filtering Pipelines",
                  "From millions of images to exactly what you need")

    fig_path = FIGURES_DIR / "L6_image_collection.png"
    add_image(slide, fig_path, Inches(0.3), Inches(1.5), width=Inches(12.7))

    code = textwrap.dedent("""\
        aoi = ee.Geometry.Rectangle([171.5, -44.0, 173.5, -42.5])

        s2 = (ee.ImageCollection('COPERNICUS/S2_SR_HARMONIZED')
              .filterBounds(aoi)
              .filterDate('2024-01-01', '2024-03-01')
              .filter(ee.Filter.lt('CLOUDY_PIXEL_PERCENTAGE', 20))
              .select(['B2','B3','B4','B8']))

        print(f"Found {s2.size().getInfo()} images")""")
    add_code_block(slide, Inches(0.5), Inches(5.2), Inches(12.5), Inches(2.0),
                   code, font_size=11)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Walk through the filtering pipeline step by step. Each filter reduces "
        "the collection. The chain is lazy -- no images are loaded until you "
        "trigger a computation. This is what makes GEE fast: it only processes "
        "the data you actually need."
    )

    add_slide_number(slide, 8, total_slides)

    # ------------------------------------------------------------------
    # Slide 9: Common filters
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Common Filters and Operations",
                  "Building your filtering pipeline")

    rows = [
        ("Method", "Purpose", "Example"),
        (".filterBounds(geom)", "Spatial filter", "AOI polygon or point"),
        (".filterDate(start, end)", "Temporal filter", "'2024-01-01', '2024-12-31'"),
        (".filter(ee.Filter.lt(...))", "Property filter", "Cloud cover < 20%"),
        (".filter(ee.Filter.eq(...))", "Exact match", "Orbit number, tile ID"),
        (".select(bands)", "Band selection", "['B4', 'B3', 'B2']"),
        (".sort(property)", "Sort by property", "Sort by date or cloud cover"),
        (".limit(n)", "Take first n", "First 10 images"),
        (".first()", "Get first image", "Returns ee.Image"),
    ]

    y = Inches(1.6)
    for i, (method, purpose, example) in enumerate(rows):
        is_header = (i == 0)
        bg_color = BLUE if is_header else (LIGHT if i % 2 == 0 else WHITE)
        text_color = WHITE if is_header else DARK
        fs = 12

        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                        Inches(0.5), y, Inches(12.3), Inches(0.55))
        shape.fill.solid()
        shape.fill.fore_color.rgb = hex_to_rgb(bg_color)
        shape.line.fill.background()

        fn = CODE_FONT if not is_header else BODY_FONT
        add_textbox(slide, Inches(0.6), y, Inches(4.5), Inches(0.55),
                    method, font_size=fs, font_color=text_color,
                    bold=is_header, font_name=fn)
        add_textbox(slide, Inches(5.3), y, Inches(3.0), Inches(0.55),
                    purpose, font_size=fs, font_color=text_color)
        add_textbox(slide, Inches(8.5), y, Inches(4.3), Inches(0.55),
                    example, font_size=fs, font_color=text_color,
                    font_name=CODE_FONT if not is_header else BODY_FONT)
        y += Inches(0.55)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Reference slide for the most common filtering operations. Students "
        "will use these in the lab. Emphasise that filters are chainable and "
        "that the order generally does not matter (GEE optimises internally)."
    )

    add_slide_number(slide, 9, total_slides)

    # ------------------------------------------------------------------
    # Slide 10: Computing NDVI
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Computing NDVI",
                  "Normalised Difference Vegetation Index")

    fig_path = FIGURES_DIR / "L6_ndvi_workflow.png"
    add_image(slide, fig_path, Inches(0.3), Inches(1.5), width=Inches(12.7))

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "NDVI is the classic entry point to remote sensing. Walk through why "
        "NIR reflectance increases with vegetation (chlorophyll reflects NIR, "
        "absorbs red). The normalised difference makes the index comparable "
        "across illumination conditions. Ask students: what would water look "
        "like? (Low NIR, low red -> near zero or negative NDVI)."
    )

    add_slide_number(slide, 10, total_slides)

    # ------------------------------------------------------------------
    # Slide 11: NDVI code
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "NDVI in Earth Engine", "Code example")

    code = textwrap.dedent("""\
        # Method 1: normalizedDifference (convenience method)
        ndvi = image.normalizedDifference(['B8', 'B4']).rename('NDVI')

        # Method 2: Manual band math (more flexible)
        nir = image.select('B8')
        red = image.select('B4')
        ndvi_manual = nir.subtract(red).divide(nir.add(red)).rename('NDVI')

        # Apply NDVI to every image in a collection
        def add_ndvi(image):
            ndvi = image.normalizedDifference(['B8', 'B4']).rename('NDVI')
            return image.addBands(ndvi)

        s2_with_ndvi = s2.map(add_ndvi)

        # Visualise with geemap
        import geemap
        Map = geemap.Map(center=[-43.53, 172.63], zoom=10)
        Map.addLayer(
            ndvi, {'min': 0, 'max': 0.8, 'palette': ['brown', 'yellow', 'green']},
            'NDVI'
        )
        Map""")
    add_code_block(slide, Inches(0.5), Inches(1.6), Inches(7.5), Inches(5.5),
                   code, font_size=11)

    items = [
        "normalizedDifference: (B1-B2)/(B1+B2)",
        "Manual math gives more control",
        ".map(): apply function to every image",
        ".addBands(): append new band to image",
        "Visualise with geemap.Map.addLayer()",
        "palette: list of hex colours for display",
        "All computation happens on the server",
    ]
    add_bullet_list(slide, Inches(8.3), Inches(1.7), Inches(4.7), Inches(4.5),
                    items, font_size=14, font_color=DARK)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Two approaches: the convenience method and manual band math. Show both "
        "so students understand what normalizedDifference actually does. The "
        ".map() pattern is critical -- it replaces Python for-loops. "
        "Emphasise that the function passed to .map() runs on the server."
    )

    add_slide_number(slide, 11, total_slides)

    # ------------------------------------------------------------------
    # Slide 12: Reducers and compositing
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Reducers and Temporal Compositing",
                  "Combining multiple images into one")

    fig_path = FIGURES_DIR / "L6_compositing.png"
    add_image(slide, fig_path, Inches(0.3), Inches(1.5), width=Inches(12.7))

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Compositing is how we deal with clouds and temporal variation. "
        "Median is the default choice because it is robust to outliers "
        "(clouds). Mean can be pulled down by cloudy pixels. Max-value "
        "composite captures peak greenness (useful for vegetation studies). "
        "Ask: when would you use mean instead of median?"
    )

    add_slide_number(slide, 12, total_slides)

    # ------------------------------------------------------------------
    # Slide 13: Compositing code
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Creating Composites in GEE", "Code example")

    code = textwrap.dedent("""\
        # Median composite (most common -- robust to clouds)
        median_composite = s2_with_ndvi.median()

        # Mean composite
        mean_composite = s2_with_ndvi.mean()

        # Max-value composite (peak greenness)
        max_ndvi = s2_with_ndvi.select('NDVI').max()

        # Percentile composite (e.g., 75th percentile)
        p75 = s2_with_ndvi.reduce(ee.Reducer.percentile([75]))

        # Quality mosaic: select pixel with max NDVI from any image
        best_pixel = s2_with_ndvi.qualityMosaic('NDVI')

        # Seasonal composites using date ranges
        summer = s2_with_ndvi.filterDate('2024-01-01', '2024-03-01').median()
        winter = s2_with_ndvi.filterDate('2024-06-01', '2024-09-01').median()
        ndvi_change = summer.select('NDVI').subtract(winter.select('NDVI'))""")
    add_code_block(slide, Inches(0.5), Inches(1.6), Inches(7.5), Inches(5.5),
                   code, font_size=11)

    items = [
        ".median(): per-pixel median across time",
        ".mean(): per-pixel mean (sensitive to outliers)",
        ".max() / .min(): extreme values",
        ".reduce(): apply any ee.Reducer",
        ".qualityMosaic(): best-pixel composite",
        "Seasonal difference: summer - winter",
        "Output is a single ee.Image",
    ]
    add_bullet_list(slide, Inches(8.3), Inches(1.7), Inches(4.7), Inches(4.5),
                    items, font_size=14, font_color=DARK)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Show the range of compositing options. qualityMosaic is powerful -- "
        "it selects the pixel from the image with the best value for a given "
        "band (e.g., highest NDVI). The seasonal difference example "
        "demonstrates how composites enable change detection."
    )

    add_slide_number(slide, 13, total_slides)

    # ------------------------------------------------------------------
    # Slide 14: Visualisation with geemap
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Interactive Visualisation with geemap",
                  "Jupyter-native map display for Earth Engine")

    code = textwrap.dedent("""\
        import geemap

        # Create an interactive map
        Map = geemap.Map(center=[-43.53, 172.63], zoom=10)

        # Add a true-colour composite
        vis_rgb = {'bands': ['B4', 'B3', 'B2'],
                   'min': 0, 'max': 3000}
        Map.addLayer(median_composite, vis_rgb, 'True Colour')

        # Add NDVI layer with custom palette
        vis_ndvi = {'min': 0, 'max': 0.8,
                    'palette': ['#d73027', '#fee08b',
                                '#1a9850']}
        Map.addLayer(
            median_composite.select('NDVI'),
            vis_ndvi, 'NDVI'
        )

        # Add a legend
        Map.add_colorbar(vis_ndvi, label='NDVI')

        # Layer control is automatic
        Map""")
    add_code_block(slide, Inches(0.5), Inches(1.6), Inches(7.5), Inches(5.5),
                   code, font_size=11)

    items = [
        "geemap wraps ipyleaflet + EE",
        "Map.addLayer(): display ee objects",
        "vis params: bands, min, max, palette",
        "Supports layer control, legends, drawing",
        "Inspector tool: click for pixel values",
        "Export to HTML, GIF, or video",
        "pip install geemap",
    ]
    add_bullet_list(slide, Inches(8.3), Inches(1.7), Inches(4.7), Inches(4.5),
                    items, font_size=14, font_color=DARK)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "geemap by Qiusheng Wu is the standard tool for GEE in Jupyter. "
        "It provides an interactive map widget with layer control, legends, "
        "drawing tools, and an inspector. Show how addLayer takes vis params "
        "that control how the server renders tiles for display."
    )

    add_slide_number(slide, 14, total_slides)

    # ------------------------------------------------------------------
    # Slide 15: Extracting time series
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Extracting Time Series Data",
                  "NDVI over time for a point or region")

    code = textwrap.dedent("""\
        # Define a point of interest
        point = ee.Geometry.Point([172.63, -43.53])

        # Function to extract NDVI for each image
        def extract_ndvi(image):
            stats = image.select('NDVI').reduceRegion(
                reducer=ee.Reducer.mean(),
                geometry=point,
                scale=10
            )
            return image.set('mean_ndvi', stats.get('NDVI'))

        # Apply to collection and get results
        ts = s2_with_ndvi.map(extract_ndvi)

        # Fetch time series data to Python
        import pandas as pd
        data = ts.aggregate_array('mean_ndvi').getInfo()
        dates = ts.aggregate_array('system:time_start').getInfo()
        dates = pd.to_datetime(dates, unit='ms')

        # Plot with matplotlib
        plt.figure(figsize=(12, 4))
        plt.plot(dates, data, 'o-', color='green')
        plt.ylabel('NDVI')
        plt.title('NDVI Time Series -- Christchurch')
        plt.show()""")
    add_code_block(slide, Inches(0.5), Inches(1.6), Inches(7.5), Inches(5.5),
                   code, font_size=10)

    items = [
        "reduceRegion: summarise pixels within a geometry",
        "ee.Reducer.mean(): average pixel values",
        "scale: pixel size in metres (10m for S2)",
        ".set(): attach computed value as property",
        "aggregate_array: collect property values",
        ".getInfo(): bring results to Python",
        "Plot with matplotlib or plotly",
    ]
    add_bullet_list(slide, Inches(8.3), Inches(1.7), Inches(4.7), Inches(4.5),
                    items, font_size=14, font_color=DARK)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Time series extraction is a common GEE task. The pattern: map a function "
        "over the collection that reduces each image to a summary statistic, "
        "then aggregate_array to collect all results. The .getInfo() call is "
        "where data actually moves from server to client. For large collections, "
        "this can take a while."
    )

    add_slide_number(slide, 15, total_slides)

    # ------------------------------------------------------------------
    # Slide 16: Exporting data
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Exporting Results",
                  "From Earth Engine to Drive, Cloud Storage, or local")

    code = textwrap.dedent("""\
        # Export to Google Drive
        task = ee.batch.Export.image.toDrive(
            image=median_composite.select(['B4','B3','B2','NDVI']),
            description='canterbury_composite_2024',
            folder='GEE_exports',
            region=aoi,
            scale=10,
            crs='EPSG:2193',  # NZGD2000 / NZTM
            maxPixels=1e9,
        )
        task.start()
        print(f"Export started: {task.status()}")

        # Download directly to local (small areas)
        import geemap
        geemap.ee_to_geotiff(
            median_composite.select('NDVI'),
            filename='ndvi_chch.tif',
            region=small_aoi,
            scale=10
        )

        # Export as numpy array (for analysis)
        import numpy as np
        arr = geemap.ee_to_numpy(
            median_composite.select('NDVI'),
            region=small_aoi
        )""")
    add_code_block(slide, Inches(0.5), Inches(1.6), Inches(7.5), Inches(5.5),
                   code, font_size=10)

    items = [
        "ee.batch.Export: asynchronous export tasks",
        "toDrive: saves to Google Drive",
        "toCloudStorage: saves to GCS bucket",
        "scale: output resolution in metres",
        "crs: coordinate reference system",
        "maxPixels: safety limit (raise for large exports)",
        "geemap helpers for direct download",
        "Monitor tasks in GEE Code Editor",
    ]
    add_bullet_list(slide, Inches(8.3), Inches(1.7), Inches(4.7), Inches(5.0),
                    items, font_size=13, font_color=DARK)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Exporting is how you get results out of GEE. Export to Drive is the "
        "standard approach for large areas. For small areas, geemap's helper "
        "functions download directly. Show the EPSG:2193 code for NZTM -- "
        "students should export in the NZ projection for local analysis."
    )

    add_slide_number(slide, 16, total_slides)

    # ------------------------------------------------------------------
    # Slide 17: Common pitfalls
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Common Pitfalls and Best Practices",
                  "Avoid these mistakes")

    pitfalls = [
        ("Using Python loops on collections",
         "Use .map() instead -- it runs on the server"),
        ("Calling .getInfo() in a loop",
         "Each call is a network request. Batch with aggregate_array()"),
        ("Forgetting scale parameter",
         "Default scale is often wrong. Always specify explicitly"),
        ("Mixing client and server objects",
         "Cannot use Python if/for on ee objects. Use ee.Algorithms.If()"),
        ("Not filtering before computing",
         "Filter first, then compute. Reduces data processed"),
        ("Ignoring projection",
         "GEE reprojects on-the-fly. Set CRS in exports"),
    ]

    y = Inches(1.6)
    for i, (mistake, fix) in enumerate(pitfalls):
        bg = LIGHT if i % 2 == 0 else WHITE

        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                        Inches(0.5), y, Inches(12.3), Inches(0.75))
        shape.fill.solid()
        shape.fill.fore_color.rgb = hex_to_rgb(bg)
        shape.line.fill.background()

        add_textbox(slide, Inches(0.7), y + Inches(0.02), Inches(5.5), Inches(0.35),
                    f"  {mistake}", font_size=13, font_color=RED, bold=True)
        add_textbox(slide, Inches(0.7), y + Inches(0.37), Inches(12.0), Inches(0.35),
                    f"     {fix}", font_size=12, font_color=DARK)
        y += Inches(0.75)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "These are the mistakes every GEE beginner makes. Go through each one "
        "and explain why it is a problem and what the correct approach is. "
        "The client-server confusion is by far the most common issue."
    )

    add_slide_number(slide, 17, total_slides)

    # ------------------------------------------------------------------
    # Slide 18: Canterbury vegetation monitoring case study
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Case Study: Canterbury Vegetation Monitoring",
                  "From satellite to seasonal change map")

    items = [
        "Goal: Map seasonal vegetation change across Canterbury",
        "Data: Sentinel-2 (10 m resolution, 5-day revisit)",
        "Period: Summer 2024 vs Winter 2024",
        "Method: Median NDVI composite per season, then difference",
        "Output: Change map showing where vegetation increased/decreased",
    ]
    add_bullet_list(slide, Inches(0.8), Inches(1.7), Inches(5.5), Inches(3.0),
                    items, font_size=15, font_color=DARK)

    code = textwrap.dedent("""\
        # Complete pipeline in ~15 lines
        aoi = ee.Geometry.Rectangle([171.0, -44.5, 173.5, -42.0])

        s2 = (ee.ImageCollection('COPERNICUS/S2_SR_HARMONIZED')
              .filterBounds(aoi)
              .filter(ee.Filter.lt('CLOUDY_PIXEL_PERCENTAGE', 20)))

        def add_ndvi(img):
            return img.addBands(
                img.normalizedDifference(['B8','B4']).rename('NDVI'))

        summer = s2.filterDate('2024-01-01','2024-03-01').map(add_ndvi).median()
        winter = s2.filterDate('2024-06-01','2024-09-01').map(add_ndvi).median()
        change = summer.select('NDVI').subtract(winter.select('NDVI'))

        Map = geemap.Map(center=[-43.5, 172.5], zoom=9)
        Map.addLayer(change, {'min': -0.3, 'max': 0.3,
            'palette': ['blue','white','green']}, 'NDVI Change')
        Map""")
    add_code_block(slide, Inches(6.5), Inches(1.7), Inches(6.5), Inches(5.2),
                   code, font_size=10)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "This is the capstone example that ties everything together. ~15 lines "
        "of code to analyse vegetation change across an entire region using "
        "years of satellite data. Locally, this would require downloading "
        "hundreds of GB. In GEE, it runs in seconds. This is the lab exercise."
    )

    add_slide_number(slide, 18, total_slides)

    # ------------------------------------------------------------------
    # Slide 19: Summary
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Summary: Google Earth Engine Python API")

    summary = [
        "GEE provides free access to a petabyte-scale geospatial data catalog",
        "Client-server architecture: your code describes WHAT, GEE decides HOW",
        "ee.Image and ee.ImageCollection are the core objects",
        "Filter pipeline: bounds -> date -> properties -> select",
        "NDVI and other indices via normalizedDifference or band math",
        "Temporal composites: median (robust), mean, max, quality mosaic",
        "geemap for interactive Jupyter visualisation",
        "Export to Drive, Cloud Storage, or local files",
    ]
    add_bullet_list(slide, Inches(0.8), Inches(1.7), Inches(11.5), Inches(4.5),
                    summary, font_size=15, font_color=DARK)

    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                    Inches(0.8), Inches(6.2), Inches(11.5), Inches(0.9))
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(LIGHT)
    shape.line.color.rgb = hex_to_rgb(BLUE)
    add_textbox(slide, Inches(1.0), Inches(6.3), Inches(11), Inches(0.7),
                "Key takeaway: GEE lets you analyse decades of satellite data "
                "with a few lines of Python, without downloading a single file.",
                font_size=15, font_color=DARK, bold=True)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Recap key concepts. Remind students about the client-server mental "
        "model. Preview that the lab will walk through a complete pipeline "
        "from authentication to exporting a seasonal NDVI change map."
    )

    add_slide_number(slide, 19, total_slides)

    # ------------------------------------------------------------------
    # Slide 20: Lab preview
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, DARK)

    add_textbox(slide, Inches(0.8), Inches(0.8), Inches(11.5), Inches(1.0),
                "Lab 6: Google Earth Engine", font_size=36,
                font_color=WHITE, bold=True)

    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.7),
                                    Inches(5), Inches(0.05))
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(TEAL)
    shape.line.fill.background()

    tasks = [
        "Authenticate and initialise Google Earth Engine",
        "Load Sentinel-2 collection for Canterbury",
        "Filter by date, bounds, and cloud cover",
        "Visualise true-colour and false-colour composites",
        "Compute NDVI and display with a colour palette",
        "Create temporal composites (median, max NDVI)",
        "Extract NDVI time series for a point of interest",
        "Map seasonal vegetation change (summer vs winter)",
        "Final challenge: identify land cover change hotspots",
    ]
    add_bullet_list(slide, Inches(0.8), Inches(2.1), Inches(11.5), Inches(4.5),
                    tasks, font_size=16, font_color=LIGHT, bullet_char="▶")

    add_textbox(slide, Inches(0.8), Inches(6.5), Inches(11), Inches(0.8),
                "Notebook: Lab6_Google_Earth_Engine.ipynb\n"
                "Fallback data provided for students without GEE access",
                font_size=14, font_color=TEAL)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Preview the lab. Emphasise that students should have authenticated "
        "with GEE before the session (ee.Authenticate()). For those without "
        "access, the notebook includes a fallback path using saved sample data."
    )

    add_slide_number(slide, 20, total_slides)

    # ------------------------------------------------------------------
    # Save presentation
    # ------------------------------------------------------------------
    prs.save(str(OUTPUT_PPTX))
    print(f"\nSaved presentation: {OUTPUT_PPTX}")
    print(f"Total slides: {total_slides}")


# ===================================================================
# MAIN
# ===================================================================

def main():
    """Generate all figures and build the slide deck."""
    FIGURES_DIR.mkdir(parents=True, exist_ok=True)
    print("Generating figures...")

    make_figure_gee_architecture()
    make_figure_image_collection()
    make_figure_ndvi_workflow()
    make_figure_compositing()

    print("\nBuilding slide deck...")
    build_slides()
    print("\nDone!")


if __name__ == "__main__":
    main()
