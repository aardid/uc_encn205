#!/usr/bin/env python3
"""
Build script for Lecture 3 slides: Interactive and Web Maps
Course: Advanced GIS for Civil & Environmental Systems (400/600-level)
University of Canterbury

Generates PowerPoint slides and accompanying figures using python-pptx
and matplotlib.

Usage:
    python build_L3_slides.py

Outputs:
    slides/L3_Interactive_Web_Maps.pptx
    slides/figures/L3_static_vs_interactive.png
    slides/figures/L3_leaflet_architecture.png
    slides/figures/L3_folium_components.png
    slides/figures/L3_marker_types.png
    slides/figures/L3_plotly_example.png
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
OUTPUT_PPTX = SCRIPT_DIR / "L3_Interactive_Web_Maps.pptx"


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

def make_figure_static_vs_interactive():
    """L3_static_vs_interactive.png -- comparison diagram."""
    fig, axes = plt.subplots(1, 2, figsize=(12, 5))
    fig.patch.set_facecolor(hex_to_mpl(GREY))

    # --- Static map panel ---
    ax = axes[0]
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.set_aspect("equal")
    ax.axis("off")
    ax.set_title("Static Map", fontsize=18, fontweight="bold", color=hex_to_mpl(BLUE), pad=12)

    # Frame
    frame = FancyBboxPatch((0.5, 0.5), 9, 8.5, boxstyle="round,pad=0.2",
                            facecolor=hex_to_mpl(LIGHT), edgecolor=hex_to_mpl(BLUE), linewidth=2)
    ax.add_patch(frame)

    # Map rectangle (simulating a static image)
    map_rect = FancyBboxPatch((1.2, 1.5), 7.6, 5.5, boxstyle="round,pad=0.1",
                               facecolor="#c8dbbe", edgecolor=hex_to_mpl(DARK), linewidth=1.5)
    ax.add_patch(map_rect)

    # Some "features" on the map
    ax.plot([2, 4, 6, 7], [4, 5.5, 3.5, 5], 'o', color=hex_to_mpl(RED), markersize=8)
    ax.plot([2.5, 5, 7.5], [2.5, 3, 2.8], '-', color=hex_to_mpl(BLUE), linewidth=2)

    # Labels
    properties = ["Fixed view", "Print-ready", "Single scale", "No interaction", "PNG / PDF"]
    for i, prop in enumerate(properties):
        y = 8.5 - i * 0.55
        ax.text(5, y, f"  {prop}", fontsize=10, ha="center", va="center",
                color=hex_to_mpl(DARK),
                bbox=dict(boxstyle="round,pad=0.2", facecolor=hex_to_mpl(WHITE), edgecolor="none", alpha=0.7))

    # Checkmark icon
    ax.text(1.5, 1.0, "matplotlib / geopandas", fontsize=9, ha="left", va="center",
            style="italic", color=hex_to_mpl(DARK))

    # --- Interactive map panel ---
    ax = axes[1]
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.set_aspect("equal")
    ax.axis("off")
    ax.set_title("Interactive Map", fontsize=18, fontweight="bold", color=hex_to_mpl(TEAL), pad=12)

    frame = FancyBboxPatch((0.5, 0.5), 9, 8.5, boxstyle="round,pad=0.2",
                            facecolor="#e0f7fa", edgecolor=hex_to_mpl(TEAL), linewidth=2)
    ax.add_patch(frame)

    # Map rectangle
    map_rect = FancyBboxPatch((1.2, 1.5), 7.6, 5.5, boxstyle="round,pad=0.1",
                               facecolor="#c8dbbe", edgecolor=hex_to_mpl(DARK), linewidth=1.5)
    ax.add_patch(map_rect)

    # Features on map
    ax.plot([2, 4, 6, 7], [4, 5.5, 3.5, 5], 'o', color=hex_to_mpl(RED), markersize=8)
    ax.plot([2.5, 5, 7.5], [2.5, 3, 2.8], '-', color=hex_to_mpl(BLUE), linewidth=2)

    # Popup simulation
    popup = FancyBboxPatch((4.5, 4.8), 3.0, 1.5, boxstyle="round,pad=0.15",
                            facecolor=hex_to_mpl(WHITE), edgecolor=hex_to_mpl(DARK), linewidth=1, zorder=5)
    ax.add_patch(popup)
    ax.text(6.0, 5.8, "Popup info", fontsize=8, ha="center", va="center", color=hex_to_mpl(DARK), zorder=6)
    ax.text(6.0, 5.35, "Mag: 5.2, Depth: 10 km", fontsize=7, ha="center", va="center",
            color=hex_to_mpl(DARK), zorder=6)

    # Zoom controls simulation
    zoom_bg = FancyBboxPatch((1.5, 5.5), 0.8, 1.5, boxstyle="round,pad=0.05",
                              facecolor=hex_to_mpl(WHITE), edgecolor=hex_to_mpl(DARK), linewidth=1, zorder=5)
    ax.add_patch(zoom_bg)
    ax.text(1.9, 6.55, "+", fontsize=14, ha="center", va="center", fontweight="bold",
            color=hex_to_mpl(DARK), zorder=6)
    ax.text(1.9, 5.95, "–", fontsize=14, ha="center", va="center", fontweight="bold",
            color=hex_to_mpl(DARK), zorder=6)

    # Layer control simulation
    lc_bg = FancyBboxPatch((7.2, 5.8), 1.5, 1.2, boxstyle="round,pad=0.05",
                            facecolor=hex_to_mpl(WHITE), edgecolor=hex_to_mpl(DARK), linewidth=1, zorder=5)
    ax.add_patch(lc_bg)
    ax.text(7.95, 6.7, "Layers", fontsize=7, ha="center", va="center", fontweight="bold",
            color=hex_to_mpl(DARK), zorder=6)
    ax.text(7.95, 6.25, "☑ Quakes", fontsize=7, ha="center", va="center",
            color=hex_to_mpl(DARK), zorder=6)
    ax.text(7.95, 5.95, "☐ Floods", fontsize=7, ha="center", va="center",
            color=hex_to_mpl(DARK), zorder=6)

    # Properties
    properties = ["Zoom & pan", "Click for popups", "Toggle layers", "Dynamic tiles", "HTML output"]
    for i, prop in enumerate(properties):
        y = 8.5 - i * 0.55
        ax.text(5, y, f"  {prop}", fontsize=10, ha="center", va="center",
                color=hex_to_mpl(DARK),
                bbox=dict(boxstyle="round,pad=0.2", facecolor=hex_to_mpl(WHITE), edgecolor="none", alpha=0.7))

    ax.text(1.5, 1.0, "folium / plotly / leaflet.js", fontsize=9, ha="left", va="center",
            style="italic", color=hex_to_mpl(DARK))

    plt.tight_layout()
    out = FIGURES_DIR / "L3_static_vs_interactive.png"
    fig.savefig(out, dpi=200, bbox_inches="tight", facecolor=fig.get_facecolor())
    plt.close(fig)
    print(f"  Saved {out}")


def make_figure_leaflet_architecture():
    """L3_leaflet_architecture.png -- Python -> Folium -> HTML/JS -> Browser."""
    fig, ax = plt.subplots(figsize=(12, 4))
    fig.patch.set_facecolor(hex_to_mpl(GREY))
    ax.set_xlim(0, 16)
    ax.set_ylim(0, 5)
    ax.axis("off")

    boxes = [
        (1.5, 2.0, "Python\n(your code)", BLUE, WHITE),
        (5.0, 2.0, "Folium\n(Python library)", TEAL, WHITE),
        (8.5, 2.0, "HTML + JS\n(Leaflet.js)", RED, WHITE),
        (12.0, 2.0, "Web Browser\n(renders map)", DARK, WHITE),
    ]

    for x, y, label, bg, fg in boxes:
        box = FancyBboxPatch((x, y), 2.8, 1.8, boxstyle="round,pad=0.25",
                              facecolor=hex_to_mpl(bg), edgecolor=hex_to_mpl(bg), linewidth=2)
        ax.add_patch(box)
        ax.text(x + 1.4, y + 0.9, label, fontsize=12, ha="center", va="center",
                color=hex_to_mpl(fg), fontweight="bold")

    # Arrows
    arrow_style = "Simple,tail_width=8,head_width=20,head_length=10"
    for x_start, x_end, label in [(4.3, 5.0, "generates"), (7.8, 8.5, "embeds"), (11.3, 12.0, "loads")]:
        ax.annotate("", xy=(x_end, 2.9), xytext=(x_start, 2.9),
                     arrowprops=dict(arrowstyle="->", color=hex_to_mpl(DARK),
                                     lw=2.5, connectionstyle="arc3,rad=0"))
        ax.text((x_start + x_end) / 2, 3.45, label, fontsize=10, ha="center", va="center",
                color=hex_to_mpl(DARK), style="italic")

    # Bottom labels
    ax.text(2.9, 1.6, "import folium\nm = folium.Map(...)", fontsize=8, ha="center", va="top",
            family="monospace", color=hex_to_mpl(DARK),
            bbox=dict(boxstyle="round,pad=0.3", facecolor=hex_to_mpl(WHITE), edgecolor=hex_to_mpl(BLUE), alpha=0.5))
    ax.text(6.4, 1.6, "m.save('map.html')", fontsize=8, ha="center", va="top",
            family="monospace", color=hex_to_mpl(DARK),
            bbox=dict(boxstyle="round,pad=0.3", facecolor=hex_to_mpl(WHITE), edgecolor=hex_to_mpl(TEAL), alpha=0.5))
    ax.text(9.9, 1.6, "<script>\nL.map(...)\n</script>", fontsize=8, ha="center", va="top",
            family="monospace", color=hex_to_mpl(DARK),
            bbox=dict(boxstyle="round,pad=0.3", facecolor=hex_to_mpl(WHITE), edgecolor=hex_to_mpl(RED), alpha=0.5))
    ax.text(13.4, 1.6, "Zoom, pan,\nclick, hover", fontsize=8, ha="center", va="top",
            color=hex_to_mpl(DARK),
            bbox=dict(boxstyle="round,pad=0.3", facecolor=hex_to_mpl(WHITE), edgecolor=hex_to_mpl(DARK), alpha=0.5))

    ax.set_title("The Interactive Map Technology Stack", fontsize=16, fontweight="bold",
                 color=hex_to_mpl(BLUE), pad=15)

    plt.tight_layout()
    out = FIGURES_DIR / "L3_leaflet_architecture.png"
    fig.savefig(out, dpi=200, bbox_inches="tight", facecolor=fig.get_facecolor())
    plt.close(fig)
    print(f"  Saved {out}")


def make_figure_folium_components():
    """L3_folium_components.png -- annotated diagram of an interactive map."""
    fig, ax = plt.subplots(figsize=(11, 7))
    fig.patch.set_facecolor(hex_to_mpl(GREY))
    ax.set_xlim(0, 11)
    ax.set_ylim(0, 8)
    ax.axis("off")

    # Browser window frame
    browser = FancyBboxPatch((0.5, 0.5), 10, 7, boxstyle="round,pad=0.15",
                              facecolor=hex_to_mpl(WHITE), edgecolor=hex_to_mpl(DARK), linewidth=2)
    ax.add_patch(browser)

    # Title bar
    title_bar = FancyBboxPatch((0.5, 6.8), 10, 0.7, boxstyle="round,pad=0.1",
                                facecolor=hex_to_mpl(DARK), edgecolor=hex_to_mpl(DARK), linewidth=1)
    ax.add_patch(title_bar)
    ax.text(5.5, 7.15, "Canterbury Hazard Explorer -- localhost:8888", fontsize=9,
            ha="center", va="center", color=hex_to_mpl(WHITE))
    # Window buttons
    for i, c in enumerate(["#ff5f57", "#ffbd2e", "#28c840"]):
        circle = plt.Circle((1.0 + i * 0.4, 7.15), 0.1, color=c, zorder=5)
        ax.add_patch(circle)

    # Map area
    map_area = FancyBboxPatch((0.8, 0.8), 9.4, 5.9, boxstyle="round,pad=0.05",
                               facecolor="#d4edda", edgecolor=hex_to_mpl(DARK), linewidth=1)
    ax.add_patch(map_area)
    ax.text(5.5, 3.5, "Map Tile Layer\n(OpenStreetMap / CartoDB)", fontsize=11,
            ha="center", va="center", color=hex_to_mpl(DARK), alpha=0.4, style="italic")

    # --- Zoom controls ---
    zoom_bg = FancyBboxPatch((1.1, 5.3), 0.6, 1.2, boxstyle="round,pad=0.05",
                              facecolor=hex_to_mpl(WHITE), edgecolor=hex_to_mpl(DARK), linewidth=1.5, zorder=5)
    ax.add_patch(zoom_bg)
    ax.text(1.4, 6.15, "+", fontsize=14, ha="center", va="center", fontweight="bold",
            color=hex_to_mpl(DARK), zorder=6)
    ax.text(1.4, 5.65, "–", fontsize=14, ha="center", va="center", fontweight="bold",
            color=hex_to_mpl(DARK), zorder=6)

    # Annotation arrow for zoom
    ax.annotate("Zoom\nControls", xy=(1.4, 5.2), xytext=(0.3, 4.2),
                fontsize=9, fontweight="bold", color=hex_to_mpl(RED), ha="center",
                arrowprops=dict(arrowstyle="->", color=hex_to_mpl(RED), lw=1.5))

    # --- Markers ---
    # Default marker
    ax.plot(4.0, 4.5, marker="v", markersize=18, color=hex_to_mpl(BLUE), zorder=5)
    ax.annotate("Default\nMarker", xy=(4.0, 4.5), xytext=(2.5, 5.5),
                fontsize=9, fontweight="bold", color=hex_to_mpl(BLUE), ha="center",
                arrowprops=dict(arrowstyle="->", color=hex_to_mpl(BLUE), lw=1.5))

    # Circle marker
    circle_m = plt.Circle((6.5, 2.5), 0.25, color=hex_to_mpl(RED), alpha=0.7, zorder=5)
    ax.add_patch(circle_m)
    ax.annotate("Circle\nMarker", xy=(6.5, 2.5), xytext=(8.5, 1.5),
                fontsize=9, fontweight="bold", color=hex_to_mpl(RED), ha="center",
                arrowprops=dict(arrowstyle="->", color=hex_to_mpl(RED), lw=1.5))

    # --- Popup ---
    popup = FancyBboxPatch((3.8, 2.0), 2.8, 1.5, boxstyle="round,pad=0.15",
                            facecolor=hex_to_mpl(WHITE), edgecolor=hex_to_mpl(DARK), linewidth=1.5, zorder=6)
    ax.add_patch(popup)
    ax.text(5.2, 3.1, "Christchurch Cathedral", fontsize=8, ha="center", va="center",
            fontweight="bold", color=hex_to_mpl(DARK), zorder=7)
    ax.text(5.2, 2.7, "Lat: -43.53, Lon: 172.63", fontsize=7, ha="center", va="center",
            color=hex_to_mpl(DARK), zorder=7)
    ax.text(5.2, 2.35, "Status: Reconstruction", fontsize=7, ha="center", va="center",
            color=hex_to_mpl(DARK), zorder=7)
    ax.annotate("Popup\n(on click)", xy=(3.8, 3.0), xytext=(2.0, 2.0),
                fontsize=9, fontweight="bold", color=hex_to_mpl(TEAL), ha="center",
                arrowprops=dict(arrowstyle="->", color=hex_to_mpl(TEAL), lw=1.5))

    # --- Tooltip ---
    tooltip = FancyBboxPatch((7.0, 4.0), 1.6, 0.5, boxstyle="round,pad=0.1",
                              facecolor="#ffffcc", edgecolor=hex_to_mpl(DARK), linewidth=1, zorder=6)
    ax.add_patch(tooltip)
    ax.text(7.8, 4.25, "Akaroa", fontsize=8, ha="center", va="center",
            color=hex_to_mpl(DARK), zorder=7)
    ax.annotate("Tooltip\n(on hover)", xy=(8.6, 4.25), xytext=(9.8, 5.2),
                fontsize=9, fontweight="bold", color="#996600", ha="center",
                arrowprops=dict(arrowstyle="->", color="#996600", lw=1.5))

    # --- Layer control ---
    lc_bg = FancyBboxPatch((8.3, 5.3), 1.8, 1.3, boxstyle="round,pad=0.08",
                            facecolor=hex_to_mpl(WHITE), edgecolor=hex_to_mpl(DARK), linewidth=1.5, zorder=5)
    ax.add_patch(lc_bg)
    ax.text(9.2, 6.3, "Layer Control", fontsize=7, ha="center", va="center",
            fontweight="bold", color=hex_to_mpl(DARK), zorder=6)
    ax.text(9.2, 5.95, "☑ Earthquakes", fontsize=7, ha="center", va="center",
            color=hex_to_mpl(DARK), zorder=6)
    ax.text(9.2, 5.65, "☑ Districts", fontsize=7, ha="center", va="center",
            color=hex_to_mpl(DARK), zorder=6)
    ax.text(9.2, 5.40, "☐ Flood zones", fontsize=7, ha="center", va="center",
            color=hex_to_mpl(DARK), zorder=6)
    ax.annotate("Layer\nControl", xy=(8.3, 5.9), xytext=(7.0, 6.3),
                fontsize=9, fontweight="bold", color=hex_to_mpl(BLUE), ha="center",
                arrowprops=dict(arrowstyle="->", color=hex_to_mpl(BLUE), lw=1.5))

    ax.set_title("Anatomy of an Interactive Map (Folium / Leaflet)", fontsize=14,
                 fontweight="bold", color=hex_to_mpl(BLUE), pad=15)

    plt.tight_layout()
    out = FIGURES_DIR / "L3_folium_components.png"
    fig.savefig(out, dpi=200, bbox_inches="tight", facecolor=fig.get_facecolor())
    plt.close(fig)
    print(f"  Saved {out}")


def make_figure_marker_types():
    """L3_marker_types.png -- visual catalog of marker types with code."""
    fig, axes = plt.subplots(1, 3, figsize=(14, 5))
    fig.patch.set_facecolor(hex_to_mpl(GREY))

    marker_data = [
        {
            "title": "Default Marker",
            "marker_style": "v",
            "marker_size": 28,
            "marker_color": hex_to_mpl(BLUE),
            "code": 'folium.Marker(\n  [-43.53, 172.63],\n  popup="Christchurch"\n).add_to(m)',
        },
        {
            "title": "Circle Marker",
            "marker_style": "o",
            "marker_size": 28,
            "marker_color": hex_to_mpl(RED),
            "code": 'folium.CircleMarker(\n  [-43.53, 172.63],\n  radius=15,\n  color="red",\n  fill=True\n).add_to(m)',
        },
        {
            "title": "Custom Icon",
            "marker_style": "*",
            "marker_size": 32,
            "marker_color": hex_to_mpl(TEAL),
            "code": 'icon = folium.Icon(\n  icon="star",\n  color="green",\n  prefix="fa"\n)\nfolium.Marker(\n  [-43.53, 172.63],\n  icon=icon\n).add_to(m)',
        },
    ]

    for ax, data in zip(axes, marker_data):
        ax.set_xlim(0, 10)
        ax.set_ylim(0, 10)
        ax.axis("off")
        ax.set_title(data["title"], fontsize=14, fontweight="bold", color=hex_to_mpl(BLUE), pad=10)

        # Background card
        card = FancyBboxPatch((0.3, 0.3), 9.4, 9.2, boxstyle="round,pad=0.3",
                               facecolor=hex_to_mpl(WHITE), edgecolor=hex_to_mpl(BLUE), linewidth=1.5, alpha=0.8)
        ax.add_patch(card)

        # Map area
        map_bg = FancyBboxPatch((1.0, 5.0), 8.0, 4.0, boxstyle="round,pad=0.1",
                                 facecolor="#d4edda", edgecolor=hex_to_mpl(DARK), linewidth=1)
        ax.add_patch(map_bg)

        # Marker
        ax.plot(5.0, 7.0, marker=data["marker_style"], markersize=data["marker_size"],
                color=data["marker_color"], zorder=5)

        # Code box
        code_bg = FancyBboxPatch((0.8, 0.6), 8.4, 3.8, boxstyle="round,pad=0.2",
                                  facecolor=hex_to_mpl(DARK), edgecolor=hex_to_mpl(DARK), linewidth=1)
        ax.add_patch(code_bg)
        ax.text(5.0, 2.5, data["code"], fontsize=7.5, ha="center", va="center",
                family="monospace", color="#a8e6cf", zorder=5)

    plt.tight_layout()
    out = FIGURES_DIR / "L3_marker_types.png"
    fig.savefig(out, dpi=200, bbox_inches="tight", facecolor=fig.get_facecolor())
    plt.close(fig)
    print(f"  Saved {out}")


def make_figure_plotly_example():
    """L3_plotly_example.png -- simulated Plotly Express mapbox scatter plot."""
    fig, ax = plt.subplots(figsize=(10, 6))
    fig.patch.set_facecolor(hex_to_mpl(GREY))
    ax.set_facecolor("#e8e4d8")

    # Generate synthetic earthquake data
    np.random.seed(42)
    n = 80
    lats = -43.5 + np.random.randn(n) * 0.5
    lons = 172.0 + np.random.randn(n) * 0.8
    mags = np.random.uniform(2, 7, n)
    depths = np.random.uniform(0, 40, n)

    scatter = ax.scatter(lons, lats, s=mags ** 2.5 * 3, c=mags,
                         cmap="YlOrRd", alpha=0.7, edgecolors=hex_to_mpl(DARK),
                         linewidth=0.5, zorder=5)

    # Color bar
    cbar = plt.colorbar(scatter, ax=ax, shrink=0.7, label="Magnitude")
    cbar.ax.tick_params(labelsize=9)

    ax.set_xlabel("Longitude", fontsize=11)
    ax.set_ylabel("Latitude", fontsize=11)
    ax.set_title("px.scatter_mapbox() -- Canterbury Earthquakes\n(simulated Plotly Express output)",
                 fontsize=13, fontweight="bold", color=hex_to_mpl(BLUE), pad=10)

    # Grid
    ax.grid(True, alpha=0.3, linestyle="--")
    ax.tick_params(labelsize=9)

    # Annotation
    ax.text(0.02, 0.02, "Color = magnitude | Size = magnitude\nHover data: date, depth, location",
            transform=ax.transAxes, fontsize=9, va="bottom", ha="left",
            bbox=dict(boxstyle="round,pad=0.3", facecolor=hex_to_mpl(WHITE), edgecolor=hex_to_mpl(TEAL), alpha=0.8))

    plt.tight_layout()
    out = FIGURES_DIR / "L3_plotly_example.png"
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
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(DARK)
    shape.line.fill.background()
    # Move shape behind text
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
    # Title bar background
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0),
                                    SLIDE_WIDTH, Inches(1.3))
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(BLUE)
    shape.line.fill.background()

    # Title text
    add_textbox(slide, Inches(0.6), Inches(0.15), Inches(12), Inches(0.7),
                text, font_size=30, font_color=WHITE, bold=True)

    if subtitle:
        add_textbox(slide, Inches(0.6), Inches(0.75), Inches(12), Inches(0.45),
                    subtitle, font_size=16, font_color=LIGHT)

    # Accent line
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
    blank_layout = prs.slide_layouts[6]  # blank layout

    total_slides = 20

    # ------------------------------------------------------------------
    # Slide 1: Title slide
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, DARK)

    # Large title
    add_textbox(slide, Inches(0.8), Inches(1.5), Inches(11.5), Inches(1.5),
                "L3 — Interactive and Web Maps", font_size=44,
                font_color=WHITE, bold=True)

    # Subtitle
    add_textbox(slide, Inches(0.8), Inches(3.2), Inches(11.5), Inches(0.8),
                "Module 1: Programmatic Map Generation", font_size=24,
                font_color=TEAL)

    # Course info
    add_multiline_textbox(slide, Inches(0.8), Inches(4.5), Inches(11), Inches(1.5),
                          ["Advanced GIS for Civil & Environmental Systems",
                           "University of Canterbury | 2026"],
                          font_size=18, font_color=LIGHT)

    # Accent line
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(3.0),
                                    Inches(5), Inches(0.06))
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(TEAL)
    shape.line.fill.background()

    add_slide_number(slide, 1, total_slides)

    # ------------------------------------------------------------------
    # Slide 2: Learning objectives
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Learning Objectives")

    objectives = [
        "Explain why interactive maps are valuable for communicating spatial data",
        "Create interactive web maps using folium with markers, popups, and tooltips",
        "Build choropleth overlays from GeoJSON data with custom style functions",
        "Organise map layers using feature groups and layer controls",
        "Use Plotly Express for interactive spatial scatter and choropleth plots",
        "Export interactive maps as standalone HTML files for sharing",
    ]
    add_bullet_list(slide, Inches(0.8), Inches(1.7), Inches(11.5), Inches(5.5),
                    objectives, font_size=18, font_color=DARK)

    # MLO reference
    add_textbox(slide, Inches(0.8), Inches(6.8), Inches(11), Inches(0.4),
                "Addresses MLO3: Develop interactive web maps using folium and plotly",
                font_size=12, font_color=TEAL)

    add_slide_number(slide, 2, total_slides)

    # ------------------------------------------------------------------
    # Slide 3: Static vs interactive -- when to use each
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Static vs Interactive Maps", "When should you use each?")

    fig_path = FIGURES_DIR / "L3_static_vs_interactive.png"
    add_image(slide, fig_path, Inches(0.5), Inches(1.6), width=Inches(12.3))

    add_multiline_textbox(slide, Inches(0.8), Inches(6.5), Inches(11), Inches(0.8),
                          ["Static: publications, reports, print | Interactive: exploration, web dashboards, presentations"],
                          font_size=14, font_color=DARK)

    add_slide_number(slide, 3, total_slides)

    # ------------------------------------------------------------------
    # Slide 4: Technology stack
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "The Technology Stack",
                  "Python → Folium → Leaflet.js → Browser")

    fig_path = FIGURES_DIR / "L3_leaflet_architecture.png"
    add_image(slide, fig_path, Inches(0.5), Inches(1.6), width=Inches(12.3))

    items = [
        "Leaflet.js is the most popular open-source JavaScript library for interactive maps",
        "Folium is a Python wrapper -- you write Python, it generates HTML + JavaScript",
        "No JavaScript knowledge required! Folium handles the translation",
    ]
    add_bullet_list(slide, Inches(0.8), Inches(5.2), Inches(11.5), Inches(2.0),
                    items, font_size=15, font_color=DARK)

    add_slide_number(slide, 4, total_slides)

    # ------------------------------------------------------------------
    # Slide 5: Creating your first folium map
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Your First Folium Map")

    code = textwrap.dedent("""\
        import folium

        # Create a map centered on Christchurch
        m = folium.Map(
            location=[-43.53, 172.63],
            zoom_start=12,
            tiles="OpenStreetMap"
        )

        # Display in Jupyter notebook
        m""")
    add_code_block(slide, Inches(0.8), Inches(1.7), Inches(6.5), Inches(4.5),
                   code, font_size=14)

    items = [
        "location: [latitude, longitude] centre point",
        "zoom_start: initial zoom level (1=world, 18=building)",
        "tiles: base map style (default: OpenStreetMap)",
        "Map renders inline in Jupyter notebooks",
        "Can also save to HTML with m.save('map.html')",
    ]
    add_bullet_list(slide, Inches(7.8), Inches(1.7), Inches(5.2), Inches(4.5),
                    items, font_size=14, font_color=DARK)

    add_slide_number(slide, 5, total_slides)

    # ------------------------------------------------------------------
    # Slide 6: Tile providers
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Tile Providers", "Choose the right basemap for your data")

    tiles_info = [
        ('"OpenStreetMap"', "Default, detailed streets and features", "General purpose"),
        ('"CartoDB positron"', "Light, minimal -- great for choropleths", "Thematic overlays"),
        ('"CartoDB dark_matter"', "Dark background -- emphasises bright markers", "Night / glow effects"),
        ('"Stadia.StamenTerrain"', "Terrain with hillshading", "Physical geography"),
        ('"Stadia.StamenToner"', "High contrast black and white", "Print-ready, labels"),
    ]

    y = Inches(1.7)
    for tile_name, desc, use_case in tiles_info:
        add_textbox(slide, Inches(0.8), y, Inches(4.0), Inches(0.35),
                    tile_name, font_size=14, font_color=TEAL, bold=True,
                    font_name=CODE_FONT)
        add_textbox(slide, Inches(5.0), y, Inches(4.5), Inches(0.35),
                    desc, font_size=13, font_color=DARK)
        add_textbox(slide, Inches(10.0), y, Inches(3.0), Inches(0.35),
                    f"Best for: {use_case}", font_size=12, font_color=RED)
        y += Inches(0.75)

    code = textwrap.dedent("""\
        # Switch tile provider
        m = folium.Map(location=[-43.53, 172.63], zoom_start=12,
                       tiles="CartoDB positron")

        # Or add multiple tile layers
        folium.TileLayer("CartoDB dark_matter").add_to(m)
        folium.TileLayer("OpenStreetMap").add_to(m)
        folium.LayerControl().add_to(m)""")
    add_code_block(slide, Inches(0.8), Inches(5.5), Inches(11.5), Inches(1.7),
                   code, font_size=12)

    add_slide_number(slide, 6, total_slides)

    # ------------------------------------------------------------------
    # Slide 7: Markers
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Marker Types", "Points of interest on your map")

    fig_path = FIGURES_DIR / "L3_marker_types.png"
    add_image(slide, fig_path, Inches(0.3), Inches(1.5), width=Inches(12.7))

    add_slide_number(slide, 7, total_slides)

    # ------------------------------------------------------------------
    # Slide 8: Code -- adding markers with popups
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Adding Markers with Popups", "Code example")

    code = textwrap.dedent("""\
        import folium

        m = folium.Map(location=[-43.53, 172.63], zoom_start=9)

        # Simple marker with popup
        folium.Marker(
            location=[-43.53, 172.63],
            popup="Christchurch",
            tooltip="Hover to see name"
        ).add_to(m)

        # Circle marker with custom styling
        folium.CircleMarker(
            location=[-43.75, 172.97],
            radius=12,
            color="red",
            fill=True,
            fill_color="red",
            fill_opacity=0.6,
            popup="Akaroa -- Historic French settlement"
        ).add_to(m)

        # Marker with custom icon
        folium.Marker(
            location=[-42.40, 173.68],
            popup="Kaikoura",
            icon=folium.Icon(color="green", icon="info-sign")
        ).add_to(m)

        m""")
    add_code_block(slide, Inches(0.5), Inches(1.6), Inches(7.5), Inches(5.5),
                   code, font_size=11)

    items = [
        "Marker(): pin-style marker (draggable optional)",
        "CircleMarker(): circle with radius in pixels",
        "Circle(): circle with radius in metres (geographic)",
        "popup: text shown on click",
        "tooltip: text shown on hover",
        "Icon(): customise color, icon glyph, prefix",
    ]
    add_bullet_list(slide, Inches(8.3), Inches(1.7), Inches(4.7), Inches(4.0),
                    items, font_size=14, font_color=DARK)

    add_slide_number(slide, 8, total_slides)

    # ------------------------------------------------------------------
    # Slide 9: Popups and tooltips
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Popups and Tooltips", "HTML-rich content for information display")

    code = textwrap.dedent("""\
        # HTML-formatted popup
        popup_html = \"\"\"
        <div style="width:200px">
            <h4 style="color:#0f3460;">Christchurch</h4>
            <b>Population:</b> 389,300<br>
            <b>Region:</b> Canterbury<br>
            <img src="chch.jpg" width="180">
        </div>
        \"\"\"

        folium.Marker(
            location=[-43.53, 172.63],
            popup=folium.Popup(popup_html, max_width=250),
            tooltip="Click for details"
        ).add_to(m)""")
    add_code_block(slide, Inches(0.5), Inches(1.6), Inches(7.0), Inches(4.8),
                   code, font_size=12)

    items = [
        "Popups support full HTML: text, images, links, tables",
        "folium.Popup() allows max_width control",
        "Tooltips appear on hover -- keep them short",
        "Use folium.Tooltip() for styled tooltips",
        "Combine both: tooltip for preview, popup for detail",
        "HTML styling with inline CSS",
    ]
    add_bullet_list(slide, Inches(7.8), Inches(1.7), Inches(5.2), Inches(4.0),
                    items, font_size=14, font_color=DARK)

    # Tip box
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                    Inches(0.8), Inches(6.5), Inches(11.5), Inches(0.7))
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(LIGHT)
    shape.line.color.rgb = hex_to_rgb(TEAL)
    add_textbox(slide, Inches(1.0), Inches(6.55), Inches(11), Inches(0.6),
                "Tip: Use f-strings to dynamically build popup HTML from DataFrame columns",
                font_size=14, font_color=DARK, bold=True)

    add_slide_number(slide, 9, total_slides)

    # ------------------------------------------------------------------
    # Slide 10: Choropleth overlays
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Choropleth Overlays", "GeoJSON + style_function for thematic areas")

    items = [
        "folium.GeoJson() adds GeoJSON polygons to the map",
        "style_function: a Python function that returns CSS-like style dict",
        "Colour polygons by data values (population, density, hazard level)",
        "folium.Choropleth() provides a higher-level API with built-in legends",
        "Both approaches use GeoJSON as input format",
    ]
    add_bullet_list(slide, Inches(0.8), Inches(1.7), Inches(5.5), Inches(3.0),
                    items, font_size=15, font_color=DARK)

    code = textwrap.dedent("""\
        def style_function(feature):
            pop = feature["properties"]["population"]
            return {
                "fillColor": "green" if pop < 50000
                             else "orange" if pop < 100000
                             else "red",
                "color": "black",
                "weight": 1,
                "fillOpacity": 0.5
            }""")
    add_code_block(slide, Inches(6.8), Inches(1.7), Inches(6.0), Inches(3.2),
                   code, font_size=12)

    # Note
    add_textbox(slide, Inches(0.8), Inches(5.5), Inches(11.5), Inches(1.5),
                "style_function receives a GeoJSON feature dict and must return a style dict "
                "with keys like fillColor, color, weight, fillOpacity, dashArray.",
                font_size=14, font_color=DARK)

    add_slide_number(slide, 10, total_slides)

    # ------------------------------------------------------------------
    # Slide 11: Code -- interactive choropleth
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Interactive Choropleth", "Code example using folium.Choropleth()")

    code = textwrap.dedent("""\
        import json, pandas as pd

        # Load GeoJSON boundaries and data
        with open("canterbury_districts.geojson") as f:
            districts_geo = json.load(f)

        df = pd.read_csv("district_population.csv")

        # Create choropleth
        m = folium.Map(location=[-43.5, 172.0], zoom_start=8,
                       tiles="CartoDB positron")

        folium.Choropleth(
            geo_data=districts_geo,
            data=df,
            columns=["district_name", "population"],
            key_on="feature.properties.name",
            fill_color="YlOrRd",
            fill_opacity=0.7,
            line_opacity=0.3,
            legend_name="Population by District"
        ).add_to(m)

        m""")
    add_code_block(slide, Inches(0.5), Inches(1.6), Inches(7.5), Inches(5.5),
                   code, font_size=12)

    items = [
        "geo_data: GeoJSON file or dict",
        "data: DataFrame with values",
        "columns: [key_column, value_column]",
        "key_on: path in GeoJSON to match key_column",
        "fill_color: ColorBrewer palette name",
        "Auto-generates a legend!",
    ]
    add_bullet_list(slide, Inches(8.3), Inches(1.7), Inches(4.7), Inches(4.0),
                    items, font_size=14, font_color=DARK)

    add_slide_number(slide, 11, total_slides)

    # ------------------------------------------------------------------
    # Slide 12: Layer control
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Layer Control", "Toggle layers on and off")

    code = textwrap.dedent("""\
        m = folium.Map(location=[-43.5, 172.0], zoom_start=9)

        # Create feature groups for each layer
        eq_layer = folium.FeatureGroup(name="Earthquakes")
        district_layer = folium.FeatureGroup(name="Districts")

        # Add markers to earthquake layer
        for _, row in eq_df.iterrows():
            folium.CircleMarker(
                [row.lat, row.lon], radius=row.mag * 2,
                color="red", fill=True
            ).add_to(eq_layer)

        # Add GeoJSON to district layer
        folium.GeoJson(districts_geo,
                       style_function=style_fn
        ).add_to(district_layer)

        # Add layers to map, then add control
        eq_layer.add_to(m)
        district_layer.add_to(m)
        folium.LayerControl().add_to(m)

        m""")
    add_code_block(slide, Inches(0.5), Inches(1.6), Inches(7.5), Inches(5.5),
                   code, font_size=11)

    items = [
        "FeatureGroup: container for related map elements",
        "Name each group -- appears in layer control widget",
        "LayerControl() adds the toggle widget (top right)",
        "Base tile layers become radio buttons",
        "Overlay layers (FeatureGroups) become checkboxes",
        "Add LayerControl LAST, after all layers",
    ]
    add_bullet_list(slide, Inches(8.3), Inches(1.7), Inches(4.7), Inches(4.0),
                    items, font_size=14, font_color=DARK)

    add_slide_number(slide, 12, total_slides)

    # ------------------------------------------------------------------
    # Slide 13: Feature groups and marker clusters
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Feature Groups and Marker Clusters",
                  "Organise and manage large numbers of markers")

    code = textwrap.dedent("""\
        from folium.plugins import MarkerCluster

        m = folium.Map(location=[-43.5, 172.0], zoom_start=9)

        # MarkerCluster groups nearby markers
        cluster = MarkerCluster(name="Buildings").add_to(m)

        for _, row in buildings_df.iterrows():
            folium.Marker(
                [row.lat, row.lon],
                popup=row.name
            ).add_to(cluster)  # add to cluster, not map!

        folium.LayerControl().add_to(m)
        m""")
    add_code_block(slide, Inches(0.5), Inches(1.6), Inches(7.0), Inches(4.2),
                   code, font_size=12)

    items = [
        "MarkerCluster automatically groups nearby markers",
        "Shows count badge at zoomed-out levels",
        "Expands individual markers when zoomed in",
        "Essential for 100+ markers -- prevents visual clutter",
        "Import from folium.plugins",
        "Works with FeatureGroup and LayerControl",
    ]
    add_bullet_list(slide, Inches(7.8), Inches(1.7), Inches(5.2), Inches(3.5),
                    items, font_size=14, font_color=DARK)

    # Performance note
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                    Inches(0.8), Inches(6.2), Inches(11.5), Inches(0.9))
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(LIGHT)
    shape.line.color.rgb = hex_to_rgb(TEAL)
    add_textbox(slide, Inches(1.0), Inches(6.3), Inches(11), Inches(0.7),
                "Without clustering, 1000+ markers can freeze the browser. "
                "MarkerCluster keeps performance smooth.",
                font_size=13, font_color=DARK, bold=True)

    add_slide_number(slide, 13, total_slides)

    # ------------------------------------------------------------------
    # Slide 14: Introduction to Plotly Express
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Plotly Express for Maps",
                  "An alternative to folium for interactive spatial plots")

    fig_path = FIGURES_DIR / "L3_plotly_example.png"
    add_image(slide, fig_path, Inches(0.3), Inches(1.5), width=Inches(7.0))

    items = [
        "Plotly Express: high-level API for interactive charts",
        "px.scatter_mapbox(): scatter points on a map",
        "px.choropleth_mapbox(): filled polygons on a map",
        "Built-in hover tooltips -- no extra code",
        "Supports Mapbox, OpenStreetMap, CartoDB tiles",
        "Great for exploratory data analysis",
        "Integrates with Dash for web dashboards",
    ]
    add_bullet_list(slide, Inches(7.5), Inches(1.7), Inches(5.5), Inches(4.5),
                    items, font_size=14, font_color=DARK)

    add_slide_number(slide, 14, total_slides)

    # ------------------------------------------------------------------
    # Slide 15: Plotly scatter_mapbox code example
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Plotly scatter_mapbox", "Code example")

    code = textwrap.dedent("""\
        import plotly.express as px
        import pandas as pd

        # Load earthquake data
        df = pd.read_csv("canterbury_earthquakes.csv")

        fig = px.scatter_mapbox(
            df,
            lat="latitude",
            lon="longitude",
            color="magnitude",
            size="magnitude",
            color_continuous_scale="YlOrRd",
            size_max=15,
            zoom=8,
            center={"lat": -43.5, "lon": 172.0},
            mapbox_style="carto-positron",
            hover_data=["depth", "date", "location"],
            title="Canterbury Earthquakes"
        )

        fig.show()
        fig.write_html("earthquakes_plotly.html")""")
    add_code_block(slide, Inches(0.5), Inches(1.6), Inches(7.5), Inches(5.3),
                   code, font_size=12)

    items = [
        "lat / lon: column names for coordinates",
        "color / size: column to map to visual encoding",
        "mapbox_style: 'carto-positron', 'open-street-map', etc.",
        "hover_data: columns shown on hover",
        "No API key needed for open tile styles!",
        "fig.write_html() for standalone export",
    ]
    add_bullet_list(slide, Inches(8.3), Inches(1.7), Inches(4.7), Inches(4.0),
                    items, font_size=14, font_color=DARK)

    add_slide_number(slide, 15, total_slides)

    # ------------------------------------------------------------------
    # Slide 16: Exporting to HTML
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Exporting to HTML", "Sharing interactive maps without a server")

    code_folium = textwrap.dedent("""\
        # Folium: save to HTML
        m.save("my_map.html")

        # Open in default browser
        import webbrowser
        webbrowser.open("my_map.html")""")
    add_code_block(slide, Inches(0.5), Inches(1.8), Inches(5.8), Inches(2.2),
                   code_folium, font_size=13)

    code_plotly = textwrap.dedent("""\
        # Plotly: save to HTML
        fig.write_html("my_plot.html",
                       include_plotlyjs=True)""")
    add_code_block(slide, Inches(0.5), Inches(4.3), Inches(5.8), Inches(1.3),
                   code_plotly, font_size=13)

    items = [
        "HTML files are self-contained -- no server needed",
        "Include all JavaScript libraries inline",
        "Email or upload to share",
        "Can embed in websites or course pages",
        "File size: typically 1-5 MB (includes JS libraries)",
        "For large data: consider server-based (Dash, Flask)",
    ]
    add_bullet_list(slide, Inches(7.0), Inches(1.7), Inches(6.0), Inches(4.0),
                    items, font_size=15, font_color=DARK)

    # Comparison box
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                    Inches(0.8), Inches(6.0), Inches(11.5), Inches(1.0))
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(LIGHT)
    shape.line.color.rgb = hex_to_rgb(BLUE)
    add_textbox(slide, Inches(1.0), Inches(6.1), Inches(11), Inches(0.8),
                "Folium HTML: best for maps with many layers, GeoJSON, clusters  |  "
                "Plotly HTML: best for data-driven charts with built-in legends and hover",
                font_size=13, font_color=DARK)

    add_slide_number(slide, 16, total_slides)

    # ------------------------------------------------------------------
    # Slide 17: Canterbury hazard explorer
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Case Study: Canterbury Hazard Explorer",
                  "Bringing it all together")

    fig_path = FIGURES_DIR / "L3_folium_components.png"
    add_image(slide, fig_path, Inches(0.3), Inches(1.5), width=Inches(7.5))

    items = [
        "Base layer: CartoDB positron tiles",
        "Layer 1: District boundaries (choropleth by population)",
        "Layer 2: Earthquake markers (colour by depth, size by mag)",
        "Layer 3: Key infrastructure (hospitals, fire stations)",
        "Layer 4: Flood zone polygons",
        "Layer control for toggling all layers",
        "HTML popups with details for each feature",
        "MarkerCluster for infrastructure points",
    ]
    add_bullet_list(slide, Inches(7.8), Inches(1.5), Inches(5.2), Inches(5.0),
                    items, font_size=13, font_color=DARK)

    add_textbox(slide, Inches(0.8), Inches(6.8), Inches(11), Inches(0.5),
                "You will build this in the lab exercise!",
                font_size=16, font_color=RED, bold=True)

    add_slide_number(slide, 17, total_slides)

    # ------------------------------------------------------------------
    # Slide 18: Performance considerations
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Performance Considerations", "Working with large datasets")

    col1_items = [
        "Browser rendering limits:",
        "  - 1000+ markers: use MarkerCluster",
        "  - 10,000+ points: simplify geometry",
        "  - Complex GeoJSON: reduce precision",
        "",
        "Strategies for large data:",
        "  - Simplify with geopandas .simplify()",
        "  - Aggregate points to hexbins / grids",
        "  - Use vector tiles for very large layers",
    ]
    add_multiline_textbox(slide, Inches(0.8), Inches(1.7), Inches(5.5), Inches(4.5),
                          col1_items, font_size=15, font_color=DARK)

    col2_items = [
        "File size management:",
        "  - Reduce GeoJSON decimal places",
        "  - Remove unnecessary properties",
        "  - Compress with gzip for web serving",
        "",
        "Testing tips:",
        "  - Start with a subset of data",
        "  - Monitor browser memory usage",
        "  - Test on target devices (mobile!)",
    ]
    add_multiline_textbox(slide, Inches(7.0), Inches(1.7), Inches(5.5), Inches(4.5),
                          col2_items, font_size=15, font_color=DARK)

    code = textwrap.dedent("""\
        # Simplify geometry to reduce file size
        gdf["geometry"] = gdf.geometry.simplify(tolerance=0.001)

        # Round coordinates to reduce GeoJSON precision
        geojson_str = gdf.to_json()  # then use json.loads/dumps with round()""")
    add_code_block(slide, Inches(0.8), Inches(5.8), Inches(11.5), Inches(1.3),
                   code, font_size=12)

    add_slide_number(slide, 18, total_slides)

    # ------------------------------------------------------------------
    # Slide 19: Summary and design principles
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Summary: Design Principles for Interactive Maps")

    principles = [
        "Start simple: base map + one layer, then add complexity",
        "Choose tile provider to complement your data (light tiles for dark data)",
        "Keep popups concise: essential information only",
        "Use tooltips for preview, popups for detail",
        "Group related features with FeatureGroups and LayerControl",
        "Cluster dense markers to maintain performance",
        "Use colour and size encodings consistently across layers",
        "Test interactivity: does the map answer the user's questions?",
        "Consider your audience: domain experts vs. general public",
    ]
    add_bullet_list(slide, Inches(0.8), Inches(1.7), Inches(11.5), Inches(4.5),
                    principles, font_size=16, font_color=DARK)

    # Key takeaway
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                    Inches(0.8), Inches(6.2), Inches(11.5), Inches(0.9))
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(LIGHT)
    shape.line.color.rgb = hex_to_rgb(BLUE)
    add_textbox(slide, Inches(1.0), Inches(6.3), Inches(11), Inches(0.7),
                "An interactive map is only useful if it helps users explore and understand "
                "the data more effectively than a static map would.",
                font_size=15, font_color=DARK, bold=True)

    add_slide_number(slide, 19, total_slides)

    # ------------------------------------------------------------------
    # Slide 20: Lab exercise preview
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, DARK)

    add_textbox(slide, Inches(0.8), Inches(0.8), Inches(11.5), Inches(1.0),
                "Lab 3: Interactive Web Maps", font_size=36,
                font_color=WHITE, bold=True)

    # Accent line
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.7),
                                    Inches(5), Inches(0.05))
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(TEAL)
    shape.line.fill.background()

    tasks = [
        "Create a folium map of Canterbury with multiple tile layers",
        "Add markers for key locations with HTML popups",
        "Visualise earthquake data with circle markers (colour by depth, size by magnitude)",
        "Build a choropleth of Canterbury districts by population",
        "Implement layer control for toggling data layers",
        "Use MarkerCluster for dense point sets",
        "Create a Plotly Express scatter_mapbox plot",
        "Export your map as a standalone HTML file",
        "Final challenge: build the Canterbury Hazard Explorer",
    ]
    add_bullet_list(slide, Inches(0.8), Inches(2.1), Inches(11.5), Inches(4.5),
                    tasks, font_size=16, font_color=LIGHT, bullet_char="▶")

    add_textbox(slide, Inches(0.8), Inches(6.8), Inches(11), Inches(0.5),
                "Notebook: Lab3_Interactive_Web_Maps.ipynb",
                font_size=14, font_color=TEAL)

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

    make_figure_static_vs_interactive()
    make_figure_leaflet_architecture()
    make_figure_folium_components()
    make_figure_marker_types()
    make_figure_plotly_example()

    print("\nBuilding slide deck...")
    build_slides()
    print("\nDone!")


if __name__ == "__main__":
    main()
