#!/usr/bin/env python3
"""
Build script for Lecture 5 slides: Cloud GIS Fundamentals
Course: Advanced GIS for Civil & Environmental Systems (400/600-level)
University of Canterbury

Generates PowerPoint slides and accompanying figures using python-pptx
and matplotlib.

Usage:
    python build_L5_slides.py

Outputs:
    slides/L5_Cloud_GIS_Fundamentals.pptx
    slides/figures/L5_local_vs_cloud.png
    slides/figures/L5_platform_landscape.png
    slides/figures/L5_tile_services.png
    slides/figures/L5_data_governance.png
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
OUTPUT_PPTX = SCRIPT_DIR / "L5_Cloud_GIS_Fundamentals.pptx"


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

def make_figure_local_vs_cloud():
    """L5_local_vs_cloud.png -- architecture comparison of local vs cloud GIS."""
    fig, axes = plt.subplots(1, 2, figsize=(14, 6))
    fig.patch.set_facecolor(hex_to_mpl(GREY))

    # --- Local GIS panel ---
    ax = axes[0]
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.set_aspect("equal")
    ax.axis("off")
    ax.set_title("Local / Desktop GIS", fontsize=18, fontweight="bold",
                 color=hex_to_mpl(BLUE), pad=12)

    frame = FancyBboxPatch((0.3, 0.3), 9.4, 9.2, boxstyle="round,pad=0.2",
                            facecolor=hex_to_mpl(LIGHT), edgecolor=hex_to_mpl(BLUE),
                            linewidth=2)
    ax.add_patch(frame)

    # Desktop computer box
    desktop = FancyBboxPatch((2.5, 5.5), 5, 3, boxstyle="round,pad=0.25",
                              facecolor=hex_to_mpl(WHITE), edgecolor=hex_to_mpl(BLUE),
                              linewidth=2)
    ax.add_patch(desktop)
    ax.text(5, 7.8, "Your Computer", fontsize=12, ha="center", va="center",
            fontweight="bold", color=hex_to_mpl(BLUE))
    ax.text(5, 7.1, "CPU + RAM", fontsize=10, ha="center", va="center",
            color=hex_to_mpl(DARK))
    ax.text(5, 6.5, "Local storage", fontsize=10, ha="center", va="center",
            color=hex_to_mpl(DARK))
    ax.text(5, 5.9, "GIS software", fontsize=10, ha="center", va="center",
            color=hex_to_mpl(DARK))

    # Local files boxes
    for i, label in enumerate(["Shapefiles", "Rasters", "CSV data"]):
        bx = 1.5 + i * 2.8
        box = FancyBboxPatch((bx, 1.5), 2.2, 1.8, boxstyle="round,pad=0.15",
                              facecolor="#d4edda", edgecolor=hex_to_mpl(DARK),
                              linewidth=1)
        ax.add_patch(box)
        ax.text(bx + 1.1, 2.4, label, fontsize=9, ha="center", va="center",
                color=hex_to_mpl(DARK), fontweight="bold")

    # Arrows from files to desktop
    for bx in [2.6, 5.4, 8.2]:
        ax.annotate("", xy=(5, 5.5), xytext=(bx, 3.3),
                     arrowprops=dict(arrowstyle="->", color=hex_to_mpl(DARK),
                                     lw=1.5, connectionstyle="arc3,rad=0.1"))

    # Properties
    properties = ["All processing on your machine", "Data stored locally",
                  "Limited by your hardware", "No internet required",
                  "Full control, manual updates"]
    for i, prop in enumerate(properties):
        y = 9.2 - i * 0.45
        ax.text(5, y, prop, fontsize=8.5, ha="center", va="center",
                color=hex_to_mpl(DARK),
                bbox=dict(boxstyle="round,pad=0.15", facecolor=hex_to_mpl(WHITE),
                          edgecolor="none", alpha=0.7))

    # --- Cloud GIS panel ---
    ax = axes[1]
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.set_aspect("equal")
    ax.axis("off")
    ax.set_title("Cloud GIS", fontsize=18, fontweight="bold",
                 color=hex_to_mpl(TEAL), pad=12)

    frame = FancyBboxPatch((0.3, 0.3), 9.4, 9.2, boxstyle="round,pad=0.2",
                            facecolor="#e0f7fa", edgecolor=hex_to_mpl(TEAL),
                            linewidth=2)
    ax.add_patch(frame)

    # Cloud box (server side)
    cloud = FancyBboxPatch((1.5, 5.5), 7, 3, boxstyle="round,pad=0.25",
                            facecolor=hex_to_mpl(WHITE), edgecolor=hex_to_mpl(TEAL),
                            linewidth=2)
    ax.add_patch(cloud)
    ax.text(5, 7.8, "Cloud Platform", fontsize=12, ha="center", va="center",
            fontweight="bold", color=hex_to_mpl(TEAL))
    ax.text(5, 7.1, "Scalable compute", fontsize=10, ha="center", va="center",
            color=hex_to_mpl(DARK))
    ax.text(5, 6.5, "Petabyte storage", fontsize=10, ha="center", va="center",
            color=hex_to_mpl(DARK))
    ax.text(5, 5.9, "Managed services", fontsize=10, ha="center", va="center",
            color=hex_to_mpl(DARK))

    # Client box (your browser/notebook)
    client = FancyBboxPatch((2.5, 1.5), 5, 1.8, boxstyle="round,pad=0.15",
                             facecolor="#d4edda", edgecolor=hex_to_mpl(DARK),
                             linewidth=1)
    ax.add_patch(client)
    ax.text(5, 2.7, "Your Browser / Notebook", fontsize=10, ha="center",
            va="center", fontweight="bold", color=hex_to_mpl(DARK))
    ax.text(5, 2.1, "Thin client, API requests", fontsize=9, ha="center",
            va="center", color=hex_to_mpl(DARK))

    # Two-way arrow
    ax.annotate("", xy=(5, 5.5), xytext=(5, 3.3),
                 arrowprops=dict(arrowstyle="<->", color=hex_to_mpl(TEAL),
                                 lw=2.5))
    ax.text(6.2, 4.3, "API / HTTP", fontsize=9, ha="center", va="center",
            color=hex_to_mpl(TEAL), fontweight="bold",
            bbox=dict(boxstyle="round,pad=0.15", facecolor=hex_to_mpl(WHITE),
                      edgecolor=hex_to_mpl(TEAL), alpha=0.8))

    # Properties
    properties = ["Processing near the data", "Data always up-to-date",
                  "Scales to global datasets", "Internet required",
                  "Pay-per-use, managed updates"]
    for i, prop in enumerate(properties):
        y = 9.2 - i * 0.45
        ax.text(5, y, prop, fontsize=8.5, ha="center", va="center",
                color=hex_to_mpl(DARK),
                bbox=dict(boxstyle="round,pad=0.15", facecolor=hex_to_mpl(WHITE),
                          edgecolor="none", alpha=0.7))

    plt.tight_layout()
    out = FIGURES_DIR / "L5_local_vs_cloud.png"
    fig.savefig(out, dpi=200, bbox_inches="tight", facecolor=fig.get_facecolor())
    plt.close(fig)
    print(f"  Saved {out}")


def make_figure_platform_landscape():
    """L5_platform_landscape.png -- logos/features of major cloud GIS platforms."""
    fig, ax = plt.subplots(figsize=(14, 7))
    fig.patch.set_facecolor(hex_to_mpl(GREY))
    ax.set_xlim(0, 14)
    ax.set_ylim(0, 8)
    ax.axis("off")
    ax.set_title("Cloud GIS Platform Landscape", fontsize=18, fontweight="bold",
                 color=hex_to_mpl(BLUE), pad=15)

    platforms = [
        {
            "name": "Google Earth\nEngine",
            "x": 1.2, "y": 5.0, "color": "#4285f4",
            "features": ["Free for research", "40+ yr satellite archive",
                         "Server-side processing", "Python & JS API"],
            "category": "Satellite Analytics"
        },
        {
            "name": "ArcGIS\nOnline",
            "x": 4.7, "y": 5.0, "color": "#0079c1",
            "features": ["Enterprise platform", "Story Maps & dashboards",
                         "Feature services", "No-code tools"],
            "category": "Enterprise GIS"
        },
        {
            "name": "AWS\nGeospatial",
            "x": 8.2, "y": 5.0, "color": "#ff9900",
            "features": ["S3 + SageMaker Geo", "Open Data Registry",
                         "COG / STAC support", "Custom pipelines"],
            "category": "Cloud Infrastructure"
        },
        {
            "name": "Microsoft\nPlanetary\nComputer",
            "x": 11.7, "y": 5.0, "color": "#00a4ef",
            "features": ["Free STAC catalog", "Dask-based scaling",
                         "Environmental focus", "Jupyter Hub"],
            "category": "Environmental Data"
        },
    ]

    for p in platforms:
        # Platform card
        card = FancyBboxPatch((p["x"] - 0.8, p["y"] - 1.5), 2.8, 3.0,
                               boxstyle="round,pad=0.2",
                               facecolor=hex_to_mpl(WHITE),
                               edgecolor=p["color"], linewidth=2.5)
        ax.add_patch(card)

        # Platform name header
        header = FancyBboxPatch((p["x"] - 0.8, p["y"] + 0.8), 2.8, 0.7,
                                 boxstyle="round,pad=0.1",
                                 facecolor=p["color"], edgecolor=p["color"],
                                 linewidth=1)
        ax.add_patch(header)
        ax.text(p["x"] + 0.6, p["y"] + 1.15, p["name"], fontsize=9,
                ha="center", va="center", fontweight="bold",
                color=hex_to_mpl(WHITE))

        # Features list
        for i, feat in enumerate(p["features"]):
            ax.text(p["x"] + 0.6, p["y"] - 0.2 - i * 0.4, f"  {feat}",
                    fontsize=8, ha="center", va="center",
                    color=hex_to_mpl(DARK))

        # Category label
        ax.text(p["x"] + 0.6, p["y"] - 1.7, p["category"], fontsize=8,
                ha="center", va="center", style="italic",
                color=p["color"], fontweight="bold")

    # NZ-specific platforms row
    nz_platforms = [
        {"name": "LINZ Data\nService", "x": 2.5, "color": "#2a7f3f",
         "desc": "NZ topo, cadastral, LiDAR"},
        {"name": "Stats NZ\n(Tatauranga\nAotearoa)", "x": 6.0, "color": "#6b3fa0",
         "desc": "Census, boundaries, meshblocks"},
        {"name": "LRIS Portal\n(Manaaki\nWhenua)", "x": 9.5, "color": "#c45911",
         "desc": "Land, soil, environmental data"},
    ]

    for np_ in nz_platforms:
        card = FancyBboxPatch((np_["x"] - 0.8, 0.5), 2.8, 1.8,
                               boxstyle="round,pad=0.15",
                               facecolor=hex_to_mpl(WHITE),
                               edgecolor=np_["color"], linewidth=2)
        ax.add_patch(card)
        ax.text(np_["x"] + 0.6, 1.7, np_["name"], fontsize=9,
                ha="center", va="center", fontweight="bold",
                color=np_["color"])
        ax.text(np_["x"] + 0.6, 0.9, np_["desc"], fontsize=7.5,
                ha="center", va="center", color=hex_to_mpl(DARK))

    # Section labels
    ax.text(7, 7.6, "International Platforms", fontsize=12, ha="center",
            va="center", fontweight="bold", color=hex_to_mpl(BLUE))
    ax.text(6, 2.7, "Aotearoa New Zealand Data Sources", fontsize=12,
            ha="center", va="center", fontweight="bold", color=hex_to_mpl(BLUE))

    plt.tight_layout()
    out = FIGURES_DIR / "L5_platform_landscape.png"
    fig.savefig(out, dpi=200, bbox_inches="tight", facecolor=fig.get_facecolor())
    plt.close(fig)
    print(f"  Saved {out}")


def make_figure_tile_services():
    """L5_tile_services.png -- how tile pyramids and web map tiles work."""
    fig, axes = plt.subplots(1, 2, figsize=(14, 6))
    fig.patch.set_facecolor(hex_to_mpl(GREY))

    # --- Panel 1: Tile pyramid ---
    ax = axes[0]
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.axis("off")
    ax.set_title("Tile Pyramid (Zoom Levels)", fontsize=16, fontweight="bold",
                 color=hex_to_mpl(BLUE), pad=12)

    # Draw pyramid levels
    levels = [
        {"z": 0, "tiles": 1, "y": 8.5, "w": 1.5, "label": "z=0: 1 tile (whole world)"},
        {"z": 1, "tiles": 4, "y": 7.0, "w": 2.5, "label": "z=1: 4 tiles (2x2)"},
        {"z": 2, "tiles": 16, "y": 5.5, "w": 4.0, "label": "z=2: 16 tiles (4x4)"},
        {"z": 3, "tiles": 64, "y": 4.0, "w": 5.5, "label": "z=3: 64 tiles (8x8)"},
        {"z": "...", "tiles": "...", "y": 2.5, "w": 7.0, "label": "..."},
        {"z": 18, "tiles": "~69B", "y": 1.0, "w": 9.0, "label": "z=18: ~69 billion tiles"},
    ]

    for level in levels:
        x0 = 5 - level["w"] / 2
        rect = FancyBboxPatch((x0, level["y"] - 0.4), level["w"], 0.8,
                               boxstyle="round,pad=0.1",
                               facecolor=hex_to_mpl(TEAL) if isinstance(level["z"], int) else hex_to_mpl(LIGHT),
                               edgecolor=hex_to_mpl(DARK), linewidth=1,
                               alpha=0.7 if isinstance(level["z"], int) else 0.4)
        ax.add_patch(rect)
        ax.text(5, level["y"], level["label"], fontsize=9, ha="center",
                va="center", color=hex_to_mpl(WHITE) if isinstance(level["z"], int) else hex_to_mpl(DARK),
                fontweight="bold")

    # Connecting lines
    for i in range(len(levels) - 1):
        if levels[i]["label"] != "...":
            w_top = levels[i]["w"]
            w_bot = levels[i + 1]["w"]
            y_top = levels[i]["y"] - 0.4
            y_bot = levels[i + 1]["y"] + 0.4
            ax.plot([5 - w_top / 2, 5 - w_bot / 2], [y_top, y_bot],
                    color=hex_to_mpl(DARK), lw=0.8, alpha=0.4)
            ax.plot([5 + w_top / 2, 5 + w_bot / 2], [y_top, y_bot],
                    color=hex_to_mpl(DARK), lw=0.8, alpha=0.4)

    # Formula annotation
    ax.text(5, 0.2, "Each level: 4^z tiles  |  256 x 256 pixels each",
            fontsize=9, ha="center", va="center", color=hex_to_mpl(DARK),
            bbox=dict(boxstyle="round,pad=0.3", facecolor=hex_to_mpl(WHITE),
                      edgecolor=hex_to_mpl(BLUE), alpha=0.8))

    # --- Panel 2: Tile request flow ---
    ax = axes[1]
    ax.set_xlim(0, 12)
    ax.set_ylim(0, 10)
    ax.axis("off")
    ax.set_title("How Tile Requests Work", fontsize=16, fontweight="bold",
                 color=hex_to_mpl(BLUE), pad=12)

    # Protocol boxes
    protocols = [
        {"name": "XYZ Tiles", "y": 8.5, "color": TEAL,
         "url": "https://{s}.tile.osm.org/{z}/{x}/{y}.png",
         "desc": "Simple URL pattern, pre-rendered raster tiles"},
        {"name": "WMS / WMTS", "y": 6.0, "color": BLUE,
         "url": "GetMap?LAYERS=topo&BBOX=...",
         "desc": "OGC standard, server renders on-the-fly (WMS)\nor pre-cached (WMTS)"},
        {"name": "Vector Tiles", "y": 3.5, "color": RED,
         "url": ".pbf files with geometry + attributes",
         "desc": "Client-side rendering, style on the fly,\nsmaller files, interactive features"},
    ]

    for proto in protocols:
        # Protocol card
        card = FancyBboxPatch((0.5, proto["y"] - 0.8), 11, 2.0,
                               boxstyle="round,pad=0.2",
                               facecolor=hex_to_mpl(WHITE),
                               edgecolor=hex_to_mpl(proto["color"]),
                               linewidth=2)
        ax.add_patch(card)

        # Name badge
        badge = FancyBboxPatch((0.8, proto["y"] + 0.3), 2.5, 0.6,
                                boxstyle="round,pad=0.1",
                                facecolor=hex_to_mpl(proto["color"]),
                                edgecolor=hex_to_mpl(proto["color"]),
                                linewidth=1)
        ax.add_patch(badge)
        ax.text(2.05, proto["y"] + 0.6, proto["name"], fontsize=10,
                ha="center", va="center", fontweight="bold",
                color=hex_to_mpl(WHITE))

        # URL / pattern
        ax.text(4.0, proto["y"] + 0.4, proto["url"], fontsize=8,
                ha="left", va="center", family="monospace",
                color=hex_to_mpl(DARK))

        # Description
        ax.text(1.5, proto["y"] - 0.3, proto["desc"], fontsize=8.5,
                ha="left", va="center", color=hex_to_mpl(DARK))

    # Flow arrow at bottom
    ax.text(6, 1.2, "Browser requests tiles for current viewport",
            fontsize=10, ha="center", va="center", fontweight="bold",
            color=hex_to_mpl(DARK),
            bbox=dict(boxstyle="round,pad=0.3", facecolor=hex_to_mpl(LIGHT),
                      edgecolor=hex_to_mpl(BLUE), alpha=0.8))

    plt.tight_layout()
    out = FIGURES_DIR / "L5_tile_services.png"
    fig.savefig(out, dpi=200, bbox_inches="tight", facecolor=fig.get_facecolor())
    plt.close(fig)
    print(f"  Saved {out}")


def make_figure_data_governance():
    """L5_data_governance.png -- NZ open data ecosystem diagram."""
    fig, ax = plt.subplots(figsize=(13, 7))
    fig.patch.set_facecolor(hex_to_mpl(GREY))
    ax.set_xlim(0, 13)
    ax.set_ylim(0, 8)
    ax.axis("off")
    ax.set_title("Aotearoa New Zealand Open Data Ecosystem", fontsize=18,
                 fontweight="bold", color=hex_to_mpl(BLUE), pad=15)

    # --- Central policy box ---
    policy = FancyBboxPatch((4.5, 5.5), 4, 1.8, boxstyle="round,pad=0.2",
                             facecolor=hex_to_mpl(BLUE), edgecolor=hex_to_mpl(DARK),
                             linewidth=2)
    ax.add_patch(policy)
    ax.text(6.5, 6.8, "NZ Government", fontsize=13, ha="center", va="center",
            fontweight="bold", color=hex_to_mpl(WHITE))
    ax.text(6.5, 6.2, "Open Data Charter", fontsize=10, ha="center", va="center",
            color=hex_to_mpl(LIGHT))
    ax.text(6.5, 5.8, "NZGOAL / CC-BY 4.0", fontsize=9, ha="center", va="center",
            color=hex_to_mpl(LIGHT))

    # --- Data providers ---
    providers = [
        {"name": "LINZ", "desc": "Topo, cadastral,\nLiDAR, imagery",
         "x": 1.5, "y": 3.0, "color": "#2a7f3f"},
        {"name": "Stats NZ", "desc": "Census, boundaries\nmeshblocks",
         "x": 4.5, "y": 3.0, "color": "#6b3fa0"},
        {"name": "DOC / MfE", "desc": "Conservation,\nenvironment",
         "x": 7.5, "y": 3.0, "color": "#c45911"},
        {"name": "Regional\nCouncils", "desc": "ECan, GW,\nmonitoring data",
         "x": 10.5, "y": 3.0, "color": "#0079c1"},
    ]

    for prov in providers:
        card = FancyBboxPatch((prov["x"] - 1.0, prov["y"] - 0.8), 2.5, 2.0,
                               boxstyle="round,pad=0.15",
                               facecolor=hex_to_mpl(WHITE),
                               edgecolor=prov["color"], linewidth=2)
        ax.add_patch(card)
        ax.text(prov["x"] + 0.25, prov["y"] + 0.6, prov["name"], fontsize=11,
                ha="center", va="center", fontweight="bold", color=prov["color"])
        ax.text(prov["x"] + 0.25, prov["y"] - 0.2, prov["desc"], fontsize=8,
                ha="center", va="center", color=hex_to_mpl(DARK))

        # Arrow from policy to provider
        ax.annotate("", xy=(prov["x"] + 0.25, prov["y"] + 1.2),
                     xytext=(6.5, 5.5),
                     arrowprops=dict(arrowstyle="->", color=hex_to_mpl(DARK),
                                     lw=1.2, connectionstyle="arc3,rad=0.1"))

    # --- User/access layer ---
    access = FancyBboxPatch((2.0, 0.3), 9, 1.2, boxstyle="round,pad=0.15",
                             facecolor=hex_to_mpl(TEAL), edgecolor=hex_to_mpl(DARK),
                             linewidth=1.5)
    ax.add_patch(access)
    ax.text(6.5, 1.1, "Access Methods", fontsize=12, ha="center", va="center",
            fontweight="bold", color=hex_to_mpl(WHITE))
    ax.text(6.5, 0.65, "REST APIs  |  WFS/WMS  |  Bulk download  |  STAC  |  Python SDKs",
            fontsize=10, ha="center", va="center", color=hex_to_mpl(WHITE))

    # Arrows from providers to access layer
    for prov in providers:
        ax.annotate("", xy=(prov["x"] + 0.25, 1.5),
                     xytext=(prov["x"] + 0.25, prov["y"] - 0.8),
                     arrowprops=dict(arrowstyle="->", color=hex_to_mpl(DARK),
                                     lw=1, connectionstyle="arc3,rad=0"))

    # Key principles on right side
    principles = [
        "Open by default",
        "Machine-readable formats",
        "Free to re-use (CC-BY 4.0)",
        "Metadata standards (ISO 19115)",
        "Provenance & quality documented",
    ]
    for i, p in enumerate(principles):
        ax.text(12.5, 7.0 - i * 0.45, f"  {p}", fontsize=9, ha="right",
                va="center", color=hex_to_mpl(DARK),
                bbox=dict(boxstyle="round,pad=0.15", facecolor=hex_to_mpl(WHITE),
                          edgecolor=hex_to_mpl(BLUE), alpha=0.6))

    plt.tight_layout()
    out = FIGURES_DIR / "L5_data_governance.png"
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

    add_textbox(slide, Inches(0.8), Inches(1.5), Inches(11.5), Inches(1.5),
                "L5 — Cloud GIS Fundamentals", font_size=44,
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
        "Welcome to Module 2. We are shifting from local, file-based GIS to "
        "cloud-based spatial data infrastructure. This lecture establishes why "
        "cloud GIS matters for civil and environmental engineering and introduces "
        "the platforms and standards you will use throughout this module."
    )

    add_slide_number(slide, 1, total_slides)

    # ------------------------------------------------------------------
    # Slide 2: Learning objectives
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Learning Objectives")

    objectives = [
        "Explain the trade-offs between local and cloud-based GIS workflows",
        "Identify major cloud GIS platforms and their capabilities",
        "Describe NZ open data policies and key data sources (LINZ, Stats NZ)",
        "Differentiate between XYZ, WMS/WMTS, and vector tile services",
        "Access and visualise cloud-hosted spatial data using Python",
    ]
    add_bullet_list(slide, Inches(0.8), Inches(1.7), Inches(11.5), Inches(5.0),
                    objectives, font_size=18, font_color=DARK)

    add_textbox(slide, Inches(0.8), Inches(6.8), Inches(11), Inches(0.4),
                "Addresses MLO5: Evaluate cloud platforms for geospatial analysis "
                "and access data programmatically",
                font_size=12, font_color=TEAL)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "These objectives span Bloom's levels 2-5: Understand (explain, describe, "
        "differentiate), Apply (access and visualise), and Evaluate (trade-offs). "
        "By the end students should be comfortable choosing between local and cloud "
        "workflows for a given task."
    )

    add_slide_number(slide, 2, total_slides)

    # ------------------------------------------------------------------
    # Slide 3: Why cloud GIS?
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Why Cloud GIS?",
                  "The data are getting too big for your laptop")

    items = [
        "Global satellite imagery: Sentinel-2 adds ~1.6 TB/day",
        "LiDAR point clouds: Canterbury LiDAR = hundreds of GB",
        "Real-time sensor networks: IoT, weather, water quality",
        "Collaborative workflows: share data and analysis, not files",
        "Reproducibility: code + cloud data = anyone can re-run",
    ]
    add_bullet_list(slide, Inches(0.8), Inches(1.7), Inches(6.0), Inches(4.0),
                    items, font_size=16, font_color=DARK)

    # Motivating example box
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                    Inches(7.5), Inches(1.7), Inches(5.3), Inches(3.5))
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(LIGHT)
    shape.line.color.rgb = hex_to_rgb(TEAL)
    add_textbox(slide, Inches(7.7), Inches(1.8), Inches(5.0), Inches(0.5),
                "Motivating example", font_size=16, font_color=TEAL, bold=True)
    add_multiline_textbox(slide, Inches(7.7), Inches(2.4), Inches(5.0), Inches(2.5),
                          ["You want to analyse 5 years of NDVI",
                           "change across Canterbury.",
                           "",
                           "Local approach: download ~200 GB of",
                           "Sentinel-2 tiles, process on your laptop.",
                           "",
                           "Cloud approach: 3 lines of GEE code,",
                           "result in seconds."],
                          font_size=13, font_color=DARK)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Start with the pain point. Ask students: how many have tried to download "
        "a large raster dataset and run out of disk space or had processing take hours? "
        "This is the motivation for cloud GIS -- move the computation to where the data "
        "already lives."
    )

    add_slide_number(slide, 3, total_slides)

    # ------------------------------------------------------------------
    # Slide 4: Local vs Cloud architecture
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Local vs Cloud: Architecture Comparison")

    fig_path = FIGURES_DIR / "L5_local_vs_cloud.png"
    add_image(slide, fig_path, Inches(0.3), Inches(1.5), width=Inches(12.7))

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Walk through both architectures. Key insight: cloud GIS moves computation "
        "to the data, rather than moving data to the computation. This is the "
        "fundamental paradigm shift. Note trade-offs: local = full control but limited "
        "scale; cloud = scalable but dependent on internet and provider."
    )

    add_slide_number(slide, 4, total_slides)

    # ------------------------------------------------------------------
    # Slide 5: Trade-offs table
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Local vs Cloud: Trade-offs",
                  "Neither is always better -- choose based on your task")

    rows = [
        ("Criterion", "Local / Desktop", "Cloud-based"),
        ("Data size", "GB-scale (limited by disk)", "TB to PB-scale"),
        ("Processing", "Your CPU/RAM", "Elastic, parallelised"),
        ("Cost", "Hardware + software licences", "Often free (GEE) or pay-per-use"),
        ("Internet", "Not required", "Required (bandwidth matters)"),
        ("Reproducibility", "Manual environment setup", "Shared code + cloud data"),
        ("Privacy", "Full control", "Data leaves your machine"),
        ("Latency", "Instant file access", "Network round-trips"),
        ("Updates", "Manual downloads", "Always current"),
    ]

    y = Inches(1.6)
    for i, (criterion, local, cloud) in enumerate(rows):
        is_header = (i == 0)
        bg_color = BLUE if is_header else (LIGHT if i % 2 == 0 else WHITE)
        text_color = WHITE if is_header else DARK
        fs = 14 if is_header else 13

        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                        Inches(0.5), y, Inches(12.3), Inches(0.55))
        shape.fill.solid()
        shape.fill.fore_color.rgb = hex_to_rgb(bg_color)
        shape.line.fill.background()

        add_textbox(slide, Inches(0.6), y, Inches(2.8), Inches(0.55),
                    criterion, font_size=fs, font_color=text_color,
                    bold=is_header)
        add_textbox(slide, Inches(3.5), y, Inches(4.5), Inches(0.55),
                    local, font_size=fs, font_color=text_color)
        add_textbox(slide, Inches(8.2), y, Inches(4.5), Inches(0.55),
                    cloud, font_size=fs, font_color=text_color)
        y += Inches(0.55)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "This is a reference slide students will come back to. Emphasise that the "
        "choice depends on the task. Small, private datasets with no internet? "
        "Local is fine. Multi-year satellite time series for a public project? "
        "Cloud is the obvious choice."
    )

    add_slide_number(slide, 5, total_slides)

    # ------------------------------------------------------------------
    # Slide 6: Platform landscape
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Cloud GIS Platform Landscape",
                  "International platforms and NZ data sources")

    fig_path = FIGURES_DIR / "L5_platform_landscape.png"
    add_image(slide, fig_path, Inches(0.3), Inches(1.5), width=Inches(12.7))

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Overview of the major platforms. GEE is the focus of Lecture 6. "
        "ArcGIS Online is what many workplaces use. AWS/Azure for custom pipelines. "
        "NZ platforms (LINZ, Stats NZ, LRIS) are critical for local data. "
        "Students should know what each platform offers and when to use it."
    )

    add_slide_number(slide, 6, total_slides)

    # ------------------------------------------------------------------
    # Slide 7: Google Earth Engine overview
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Google Earth Engine (Preview)",
                  "We will dive deep in Lecture 6")

    items = [
        "Multi-petabyte catalog: Landsat, Sentinel, MODIS, DEM, climate, ...",
        "Free for research, education, and non-commercial use",
        "Server-side computation: your code sends instructions, GEE does the work",
        "Python API (ee) and JavaScript Code Editor",
        "geemap library for interactive Jupyter visualisation",
    ]
    add_bullet_list(slide, Inches(0.8), Inches(1.7), Inches(6.0), Inches(4.0),
                    items, font_size=16, font_color=DARK)

    code = textwrap.dedent("""\
        import ee
        ee.Authenticate()
        ee.Initialize(project='my-project')

        # Load Sentinel-2 for Canterbury -- ONE LINE
        s2 = ee.ImageCollection('COPERNICUS/S2_SR_HARMONIZED') \\
               .filterBounds(ee.Geometry.Point(172.63, -43.53)) \\
               .filterDate('2024-01-01', '2024-03-01') \\
               .filter(ee.Filter.lt('CLOUDY_PIXEL_PERCENTAGE', 20))

        print(f"Found {s2.size().getInfo()} images")""")
    add_code_block(slide, Inches(7.0), Inches(1.7), Inches(6.0), Inches(4.0),
                   code, font_size=11)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Brief preview of GEE to whet appetites. Point out how 5 lines of code "
        "access the entire Sentinel-2 archive. This would take hours of downloading "
        "locally. Full treatment in Lecture 6."
    )

    add_slide_number(slide, 7, total_slides)

    # ------------------------------------------------------------------
    # Slide 8: ArcGIS Online
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "ArcGIS Online / Portal",
                  "Enterprise cloud GIS for organisations")

    col1 = [
        "Web-based GIS platform by Esri",
        "Feature services: edit geometry in the browser",
        "Story Maps: narrative spatial communication",
        "Dashboards: real-time monitoring displays",
        "Python access via arcgis package",
        "UC has institutional access",
    ]
    add_bullet_list(slide, Inches(0.8), Inches(1.7), Inches(5.5), Inches(4.0),
                    col1, font_size=15, font_color=DARK)

    code = textwrap.dedent("""\
        from arcgis.gis import GIS

        # Connect to ArcGIS Online
        gis = GIS("https://www.arcgis.com",
                   username="uc_student",
                   password="***")

        # Search for Canterbury data
        results = gis.content.search(
            "Canterbury earthquake",
            item_type="Feature Layer"
        )
        for item in results[:5]:
            print(item.title)""")
    add_code_block(slide, Inches(6.8), Inches(1.7), Inches(6.0), Inches(4.0),
                   code, font_size=11)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "ArcGIS Online is widely used in NZ councils and government agencies. "
        "Students should know it exists and how to access it programmatically, "
        "even if our main focus is open-source tools. Mention that UC has "
        "institutional licences."
    )

    add_slide_number(slide, 8, total_slides)

    # ------------------------------------------------------------------
    # Slide 9: Data governance and NZ open data
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Data Governance & NZ Open Data",
                  "Policies that make cloud GIS possible")

    fig_path = FIGURES_DIR / "L5_data_governance.png"
    add_image(slide, fig_path, Inches(0.3), Inches(1.5), width=Inches(12.7))

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Emphasise that open data does not happen by accident -- it requires "
        "deliberate policy. NZ adopted the Open Government Data programme and "
        "NZGOAL framework. Most government spatial data is CC-BY 4.0. "
        "This is what makes programmatic access possible. Discuss: what data "
        "is NOT open and why (privacy, security, commercial sensitivity)."
    )

    add_slide_number(slide, 9, total_slides)

    # ------------------------------------------------------------------
    # Slide 10: LINZ Data Service
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "LINZ Data Service (LDS)",
                  "New Zealand's primary geospatial data portal")

    items = [
        "data.linz.govt.nz -- free registration, API key access",
        "Topographic maps (1:50k, 1:250k)",
        "Cadastral boundaries (property parcels)",
        "LiDAR point clouds and derived DEMs",
        "Aerial and satellite imagery",
        "Address and place name databases",
        "Access via WFS, WMTS, or direct download",
    ]
    add_bullet_list(slide, Inches(0.8), Inches(1.7), Inches(5.5), Inches(4.5),
                    items, font_size=15, font_color=DARK)

    code = textwrap.dedent("""\
        import requests

        # LINZ Data Service API
        API_KEY = "your-linz-api-key"
        BASE_URL = "https://data.linz.govt.nz/services"

        # WFS request for NZ building outlines
        params = {
            "service": "WFS",
            "version": "2.0.0",
            "request": "GetFeature",
            "typeNames": "layer-101290",
            "outputFormat": "application/json",
            "count": 100,
            "cql_filter": "INTERSECTS(shape, "
                          "POINT(172.63 -43.53))"
        }
        url = f"{BASE_URL}/query/v1/vector.json"
        headers = {"Authorization": f"key {API_KEY}"}
        r = requests.get(url, params=params,
                         headers=headers)
        data = r.json()
        print(f"Features: {len(data['features'])}")""")
    add_code_block(slide, Inches(6.8), Inches(1.7), Inches(6.0), Inches(5.0),
                   code, font_size=10)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Walk through the LINZ Data Service. Students need to register for a "
        "free API key before the lab. Show how WFS queries work and how the "
        "API key is used in the Authorization header. Emphasise that this is "
        "the same data they might download as shapefiles, but accessed "
        "programmatically."
    )

    add_slide_number(slide, 10, total_slides)

    # ------------------------------------------------------------------
    # Slide 11: Tile services overview
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Cloud Tile Services",
                  "How web maps serve data efficiently")

    fig_path = FIGURES_DIR / "L5_tile_services.png"
    add_image(slide, fig_path, Inches(0.3), Inches(1.5), width=Inches(12.7))

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Tile services are the backbone of web mapping. Explain how the browser "
        "only requests tiles for the current viewport and zoom level, making it "
        "efficient to serve global datasets. XYZ is the simplest (just a URL pattern), "
        "WMS/WMTS are OGC standards (more complex but more capable), and vector "
        "tiles are the modern approach (smaller, styleable client-side)."
    )

    add_slide_number(slide, 11, total_slides)

    # ------------------------------------------------------------------
    # Slide 12: XYZ tile URLs in Python
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Using XYZ Tiles in Python",
                  "Simple URL pattern for basemap tiles")

    code = textwrap.dedent("""\
        import folium

        # Standard OpenStreetMap tiles (XYZ)
        m = folium.Map(location=[-43.53, 172.63], zoom_start=12)

        # LINZ topographic basemap (WMTS via XYZ-style URL)
        linz_topo = folium.TileLayer(
            tiles="https://basemaps.linz.govt.nz/v1/tiles/"
                  "topographic/WebMercatorQuad/{z}/{x}/{y}.webp"
                  "?api=YOUR_API_KEY",
            attr="LINZ CC-BY 4.0",
            name="LINZ Topographic",
        )
        linz_topo.add_to(m)

        # LINZ aerial imagery
        linz_aerial = folium.TileLayer(
            tiles="https://basemaps.linz.govt.nz/v1/tiles/"
                  "aerial/WebMercatorQuad/{z}/{x}/{y}.webp"
                  "?api=YOUR_API_KEY",
            attr="LINZ CC-BY 4.0",
            name="LINZ Aerial",
        )
        linz_aerial.add_to(m)

        folium.LayerControl().add_to(m)
        m""")
    add_code_block(slide, Inches(0.5), Inches(1.6), Inches(7.5), Inches(5.5),
                   code, font_size=11)

    items = [
        "XYZ pattern: /{z}/{x}/{y}.png",
        "z = zoom level, x = column, y = row",
        "Browser requests ~20 tiles per viewport",
        "Tiles cached locally for performance",
        "LINZ basemaps are free with API key",
        "attr parameter: required attribution text",
    ]
    add_bullet_list(slide, Inches(8.3), Inches(1.7), Inches(4.7), Inches(4.0),
                    items, font_size=14, font_color=DARK)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Practical demonstration of using tile URLs. The LINZ basemaps are "
        "excellent and free. Show how the URL pattern works: the browser "
        "substitutes z, x, y values as the user pans and zooms. Students "
        "will use this in the lab."
    )

    add_slide_number(slide, 12, total_slides)

    # ------------------------------------------------------------------
    # Slide 13: WMS/WMTS
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "WMS and WMTS Services",
                  "OGC standards for serving map images")

    col1 = [
        "WMS (Web Map Service):",
        "  Server renders image for each request",
        "  Flexible: any CRS, any bbox, any size",
        "  Slower: no pre-caching",
        "  GetCapabilities, GetMap, GetFeatureInfo",
        "",
        "WMTS (Web Map Tile Service):",
        "  Pre-rendered tile cache",
        "  Faster: tiles are ready to serve",
        "  Fixed tile grid (like XYZ)",
        "  Industry standard for basemaps",
    ]
    add_multiline_textbox(slide, Inches(0.8), Inches(1.7), Inches(5.5), Inches(5.0),
                          col1, font_size=14, font_color=DARK)

    code = textwrap.dedent("""\
        import folium

        # Add a WMS layer to a folium map
        m = folium.Map([-43.53, 172.63], zoom_start=12)

        folium.WmsTileLayer(
            url="https://data.linz.govt.nz/services;"
                "key=YOUR_API_KEY/wms",
            layers="layer-50767",
            name="NZ Topo50",
            fmt="image/png",
            transparent=True,
            attr="LINZ CC-BY 4.0",
        ).add_to(m)

        folium.LayerControl().add_to(m)
        m""")
    add_code_block(slide, Inches(6.8), Inches(1.7), Inches(6.0), Inches(4.5),
                   code, font_size=11)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "WMS vs WMTS is an important distinction. WMS renders on-the-fly so it "
        "is flexible but slow. WMTS serves pre-cached tiles so it is fast but "
        "inflexible. In practice, WMTS is used for basemaps and WMS for "
        "thematic overlays that need to be re-rendered dynamically."
    )

    add_slide_number(slide, 13, total_slides)

    # ------------------------------------------------------------------
    # Slide 14: Vector tiles
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Vector Tiles: The Modern Approach",
                  "Geometry + attributes, styled client-side")

    items = [
        "Mapbox Vector Tiles (.mvt / .pbf format)",
        "Contain geometry and attributes, not rendered images",
        "Client (browser) applies styles at render time",
        "Advantages over raster tiles:",
        "  - Smaller file size (~80% less bandwidth)",
        "  - Resolution-independent (crisp at any zoom)",
        "  - Interactive: hover, click, filter client-side",
        "  - Re-styleable without re-fetching data",
        "Used by Mapbox GL JS, MapLibre, LINZ basemaps",
    ]
    add_bullet_list(slide, Inches(0.8), Inches(1.7), Inches(6.0), Inches(5.0),
                    items, font_size=14, font_color=DARK)

    code = textwrap.dedent("""\
        import folium

        # Vector tiles via MapLibre/Mapbox GL
        # (folium supports via plugins or custom JS)

        # PMTiles: single-file vector tile archives
        # Hosted on S3/cloud storage, no tile server needed
        # Example using ipyleaflet:
        from ipyleaflet import Map, VectorTileLayer

        m = Map(center=(-43.53, 172.63), zoom=12)
        vt = VectorTileLayer(
            url="https://tiles.example.com/{z}/{x}/{y}.pbf",
            vector_tile_layer_styles={...}
        )
        m.add_layer(vt)
        m""")
    add_code_block(slide, Inches(7.0), Inches(1.7), Inches(6.0), Inches(4.5),
                   code, font_size=11)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Vector tiles are the direction the industry is heading. They combine the "
        "efficiency of tiling with the flexibility of vector data. LINZ is moving "
        "their basemaps to vector tiles. PMTiles is a new format that stores all "
        "tiles in a single file on cloud storage, eliminating the need for a tile "
        "server. Students should be aware of this trend even if we primarily use "
        "raster tiles in our labs."
    )

    add_slide_number(slide, 14, total_slides)

    # ------------------------------------------------------------------
    # Slide 15: Case study -- Canterbury LiDAR/DEM
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Case Study: Canterbury LiDAR as Cloud Resources",
                  "Accessing elevation data without downloading entire datasets")

    items = [
        "Canterbury / Christchurch LiDAR: captured post-earthquakes",
        "Available via LINZ Data Service as point cloud + DEM",
        "Traditional approach: download 50+ GB of tiles",
        "Cloud approach: stream only the area you need",
        "Cloud-Optimised GeoTIFF (COG) format enables this",
    ]
    add_bullet_list(slide, Inches(0.8), Inches(1.7), Inches(6.0), Inches(3.5),
                    items, font_size=15, font_color=DARK)

    code = textwrap.dedent("""\
        import rasterio
        from rasterio.windows import from_bounds

        # Cloud-Optimised GeoTIFF: read just a window
        cog_url = ("https://data.linz.govt.nz/..."
                   "canterbury_dem_1m.tif")

        with rasterio.open(cog_url) as src:
            # Read only the Christchurch area
            window = from_bounds(
                172.5, -43.6, 172.7, -43.5,
                transform=src.transform
            )
            dem = src.read(1, window=window)
            print(f"Read {dem.shape} pixels")
            print(f"Elevation range: "
                  f"{dem.min():.1f} - {dem.max():.1f} m")""")
    add_code_block(slide, Inches(7.0), Inches(1.7), Inches(6.0), Inches(4.5),
                   code, font_size=11)

    # COG explanation box
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                    Inches(0.8), Inches(5.8), Inches(11.5), Inches(1.2))
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(LIGHT)
    shape.line.color.rgb = hex_to_rgb(TEAL)
    add_textbox(slide, Inches(1.0), Inches(5.9), Inches(11), Inches(1.0),
                "Cloud-Optimised GeoTIFF (COG): a standard GeoTIFF with internal tiling and "
                "overviews, enabling HTTP range requests. Read any spatial subset without "
                "downloading the whole file.",
                font_size=13, font_color=DARK, bold=True)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "This is the 'aha' moment. Show how rasterio can open a remote COG and "
        "read just the pixels you need via HTTP range requests. No download, no "
        "local storage. The DEM appears as if it were a local file. This is the "
        "power of cloud-native geospatial formats."
    )

    add_slide_number(slide, 15, total_slides)

    # ------------------------------------------------------------------
    # Slide 16: Cloud-native formats
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Cloud-Native Geospatial Formats",
                  "Designed for efficient remote access")

    rows = [
        ("Format", "Type", "Key Feature"),
        ("COG", "Raster", "Internal tiling + HTTP range requests"),
        ("Zarr / NetCDF-Zarr", "N-D Array", "Chunked, cloud-optimised, xarray-friendly"),
        ("GeoParquet", "Vector", "Columnar format, fast spatial filtering"),
        ("FlatGeobuf", "Vector", "Streamable, HTTP range request support"),
        ("PMTiles", "Tiles", "Single-file tile archive, no tile server"),
        ("STAC", "Metadata", "Spatio-temporal asset catalog standard"),
    ]

    y = Inches(1.6)
    for i, (fmt, typ, feature) in enumerate(rows):
        is_header = (i == 0)
        bg_color = BLUE if is_header else (LIGHT if i % 2 == 0 else WHITE)
        text_color = WHITE if is_header else DARK
        fs = 14 if is_header else 13

        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                        Inches(0.5), y, Inches(12.3), Inches(0.6))
        shape.fill.solid()
        shape.fill.fore_color.rgb = hex_to_rgb(bg_color)
        shape.line.fill.background()

        add_textbox(slide, Inches(0.6), y, Inches(2.5), Inches(0.6),
                    fmt, font_size=fs, font_color=text_color,
                    bold=is_header, font_name=CODE_FONT if not is_header else BODY_FONT)
        add_textbox(slide, Inches(3.3), y, Inches(2.0), Inches(0.6),
                    typ, font_size=fs, font_color=text_color)
        add_textbox(slide, Inches(5.5), y, Inches(7.0), Inches(0.6),
                    feature, font_size=fs, font_color=text_color)
        y += Inches(0.6)

    # Takeaway box
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                    Inches(0.8), Inches(6.0), Inches(11.5), Inches(0.9))
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(LIGHT)
    shape.line.color.rgb = hex_to_rgb(BLUE)
    add_textbox(slide, Inches(1.0), Inches(6.1), Inches(11), Inches(0.7),
                "Common theme: all these formats support partial reads via HTTP range "
                "requests, so you never need to download the entire file.",
                font_size=14, font_color=DARK, bold=True)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "This slide is a reference for the cloud-native geospatial ecosystem. "
        "The key insight: traditional formats (Shapefile, GeoTIFF, NetCDF) were "
        "designed for local filesystems. Cloud-native formats are designed for "
        "HTTP access. STAC is particularly important as it provides a standard "
        "way to discover and access cloud-hosted data."
    )

    add_slide_number(slide, 16, total_slides)

    # ------------------------------------------------------------------
    # Slide 17: STAC -- SpatioTemporal Asset Catalog
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "STAC: SpatioTemporal Asset Catalog",
                  "A standard way to discover cloud-hosted geospatial data")

    items = [
        "STAC provides a common language for geospatial metadata",
        "Catalog > Collection > Item > Asset",
        "Searchable by space, time, and properties",
        "Used by AWS, Microsoft Planetary Computer, Element 84",
        "Python client: pystac-client",
    ]
    add_bullet_list(slide, Inches(0.8), Inches(1.7), Inches(5.5), Inches(3.5),
                    items, font_size=15, font_color=DARK)

    code = textwrap.dedent("""\
        from pystac_client import Client

        # Search Microsoft Planetary Computer
        catalog = Client.open(
            "https://planetarycomputer.microsoft.com"
            "/api/stac/v1"
        )

        # Find Sentinel-2 imagery over Canterbury
        search = catalog.search(
            collections=["sentinel-2-l2a"],
            bbox=[171.5, -44.0, 173.5, -42.5],
            datetime="2024-01-01/2024-03-01",
            max_items=10,
        )

        items = list(search.items())
        print(f"Found {len(items)} Sentinel-2 scenes")
        for item in items[:3]:
            print(f"  {item.id}: {item.datetime}")""")
    add_code_block(slide, Inches(6.8), Inches(1.7), Inches(6.0), Inches(5.0),
                   code, font_size=11)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "STAC is becoming the standard way to find geospatial data in the cloud. "
        "Instead of browsing websites and clicking download links, you search "
        "programmatically by bounding box and date range. This is what makes "
        "reproducible cloud GIS workflows possible."
    )

    add_slide_number(slide, 17, total_slides)

    # ------------------------------------------------------------------
    # Slide 18: Security and API keys
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Security: API Keys and Authentication",
                  "Best practices for cloud access credentials")

    items = [
        "Most cloud services require an API key or OAuth token",
        "NEVER hard-code API keys in your scripts",
        "NEVER commit API keys to Git repositories",
        "Use environment variables or .env files",
        "Different auth methods: API key, OAuth 2.0, service accounts",
    ]
    add_bullet_list(slide, Inches(0.8), Inches(1.7), Inches(5.5), Inches(3.5),
                    items, font_size=15, font_color=DARK)

    code = textwrap.dedent("""\
        import os
        from dotenv import load_dotenv

        # Load API key from .env file
        load_dotenv()
        LINZ_API_KEY = os.getenv("LINZ_API_KEY")

        # .env file (NOT committed to git):
        # LINZ_API_KEY=abc123...
        # GEE_PROJECT=my-gee-project

        # .gitignore:
        # .env
        # *.key
        # credentials/""")
    add_code_block(slide, Inches(6.8), Inches(1.7), Inches(6.0), Inches(3.5),
                   code, font_size=12)

    # Warning box
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                    Inches(0.8), Inches(5.8), Inches(11.5), Inches(1.2))
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb("#fce4e4")
    shape.line.color.rgb = hex_to_rgb(RED)
    add_textbox(slide, Inches(1.0), Inches(5.9), Inches(11), Inches(1.0),
                "If you push an API key to a public GitHub repository, automated bots will "
                "find it within minutes. Leaked cloud credentials can result in thousands "
                "of dollars in charges. Always use .env files and .gitignore.",
                font_size=13, font_color=RED, bold=True)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "This is a critical professional skill. Tell the horror story of leaked "
        "AWS credentials being used for crypto mining. Show how to set up .env "
        "files and .gitignore properly. This applies to all cloud services, not "
        "just GIS."
    )

    add_slide_number(slide, 18, total_slides)

    # ------------------------------------------------------------------
    # Slide 19: Summary
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "Summary: Cloud GIS Fundamentals")

    summary = [
        "Cloud GIS moves computation to the data, not data to the computation",
        "Choose local vs cloud based on data size, collaboration needs, and privacy",
        "NZ has excellent open data through LINZ, Stats NZ, and LRIS",
        "Tile services (XYZ, WMS/WMTS, vector tiles) enable efficient web mapping",
        "Cloud-native formats (COG, GeoParquet, STAC) support partial reads",
        "Always protect API keys using environment variables and .gitignore",
        "Next lecture: deep dive into Google Earth Engine Python API",
    ]
    add_bullet_list(slide, Inches(0.8), Inches(1.7), Inches(11.5), Inches(4.5),
                    summary, font_size=16, font_color=DARK)

    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                    Inches(0.8), Inches(6.2), Inches(11.5), Inches(0.9))
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(LIGHT)
    shape.line.color.rgb = hex_to_rgb(BLUE)
    add_textbox(slide, Inches(1.0), Inches(6.3), Inches(11), Inches(0.7),
                "Key takeaway: the same data you have been downloading as files can be "
                "accessed programmatically from the cloud, often faster and always "
                "more reproducible.",
                font_size=15, font_color=DARK, bold=True)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Recap the key themes. Invite questions. Remind students to register for "
        "a LINZ API key and a Google Earth Engine account before next lecture. "
        "Both are free for educational use."
    )

    add_slide_number(slide, 19, total_slides)

    # ------------------------------------------------------------------
    # Slide 20: Lab preview
    # ------------------------------------------------------------------
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, DARK)

    add_textbox(slide, Inches(0.8), Inches(0.8), Inches(11.5), Inches(1.0),
                "Lab 5: Cloud GIS Fundamentals", font_size=36,
                font_color=WHITE, bold=True)

    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.7),
                                    Inches(5), Inches(0.05))
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(TEAL)
    shape.line.fill.background()

    tasks = [
        "Register for a LINZ Data Service API key",
        "Explore the LINZ Data Service catalog programmatically",
        "Load and visualise Canterbury DEM tiles from the cloud",
        "Compare local file loading vs cloud streaming performance",
        "Add LINZ basemap tiles to a folium map",
        "Query WFS services for building outlines and parcels",
        "Search STAC catalogs for satellite imagery",
        "Build a cloud-sourced Canterbury overview map",
    ]
    add_bullet_list(slide, Inches(0.8), Inches(2.1), Inches(11.5), Inches(4.5),
                    tasks, font_size=16, font_color=LIGHT, bullet_char="▶")

    add_textbox(slide, Inches(0.8), Inches(6.8), Inches(11), Inches(0.5),
                "Notebook: Lab5_Cloud_GIS_Fundamentals.ipynb",
                font_size=14, font_color=TEAL)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = (
        "Preview the lab tasks. Emphasise that students should have their LINZ "
        "API key ready before the lab session. The lab builds progressively from "
        "simple tile display to a full cloud-sourced map. Students who finish "
        "early can explore STAC catalogs."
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

    make_figure_local_vs_cloud()
    make_figure_platform_landscape()
    make_figure_tile_services()
    make_figure_data_governance()

    print("\nBuilding slide deck...")
    build_slides()
    print("\nDone!")


if __name__ == "__main__":
    main()
