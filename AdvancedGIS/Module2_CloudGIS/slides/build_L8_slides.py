"""
Build Lecture 8: Reproducible Spatial Pipelines
Advanced GIS Module — Cloud GIS & Spatial Pipelines (400/600-level)

Generates:
  - Figures as PNG in slides/figures/L8_*.png
  - PowerPoint: slides/L8_Reproducible_Pipelines.pptx (~20 slides)

Prerequisites: Module 1 complete, Lectures 5-7 (Cloud GIS, GEE, PostGIS).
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

def fig_pipeline_design():
    """Modular pipeline flowchart: ingest → process → analyse → output."""
    fig, ax = plt.subplots(figsize=(12, 5))
    ax.set_xlim(0, 14)
    ax.set_ylim(0, 6)
    ax.axis("off")

    # Pipeline stages
    stages = [
        (1.5, 3, "INGEST\n\nRead files\nAPI calls\nDB queries", "#336791"),
        (4.5, 3, "VALIDATE\n\nCheck CRS\nClean nulls\nType checks", "#dc3545"),
        (7.5, 3, "PROCESS\n\nBuffer\nJoin\nAggregate", "#00b4d8"),
        (10.5, 3, "OUTPUT\n\nMaps\nCSV / GeoJSON\nPDF report", "#28a745"),
    ]

    for x, y, text, color in stages:
        box = FancyBboxPatch((x - 1.2, y - 1.3), 2.4, 2.6,
                             boxstyle="round,pad=0.15", facecolor=color,
                             edgecolor="white", linewidth=2, alpha=0.85)
        ax.add_patch(box)
        ax.text(x, y, text, ha="center", va="center", fontsize=10,
                fontweight="bold", color="white")

    # Arrows between stages
    for x_from, x_to in [(2.7, 3.3), (5.7, 6.3), (8.7, 9.3)]:
        ax.annotate("", xy=(x_to, 3), xytext=(x_from, 3),
                    arrowprops=dict(arrowstyle="-|>", color="#555555", lw=2.5))

    # Config file feeding in from above
    config_box = FancyBboxPatch((5.3, 5.0), 3.4, 0.8, boxstyle="round,pad=0.1",
                                facecolor="#f0c040", edgecolor="#daa520", linewidth=1.5)
    ax.add_patch(config_box)
    ax.text(7.0, 5.4, "config.yaml", ha="center", va="center", fontsize=11,
            fontweight="bold", color="#333333", fontfamily="monospace")

    # Arrows from config to each stage
    for x_target in [1.5, 4.5, 7.5, 10.5]:
        ax.annotate("", xy=(x_target, 4.3), xytext=(7.0, 5.0),
                    arrowprops=dict(arrowstyle="-|>", color="#daa520", lw=1.2,
                                   connectionstyle="arc3,rad=0.1", linestyle="--"))

    # Logging bar at bottom
    log_box = FancyBboxPatch((0.5, 0.3), 13.0, 0.6, boxstyle="round,pad=0.1",
                             facecolor="#e8e8e8", edgecolor="#cccccc", linewidth=1)
    ax.add_patch(log_box)
    ax.text(7.0, 0.6, "logging  →  pipeline.log  (every step recorded)",
            ha="center", va="center", fontsize=10, color="#666666",
            fontfamily="monospace")

    ax.set_title("Modular Pipeline Architecture", fontsize=16,
                 fontweight="bold", color=BLUE, pad=15)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L8_pipeline_design.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_config_pattern():
    """Config file → functions → outputs pattern."""
    fig, ax = plt.subplots(figsize=(11, 6))
    ax.set_xlim(0, 12)
    ax.set_ylim(0, 8)
    ax.axis("off")

    # Config file (left)
    config_box = FancyBboxPatch((0.3, 1.5), 3.4, 5.0, boxstyle="round,pad=0.15",
                                facecolor="#fff8e0", edgecolor="#daa520", linewidth=2)
    ax.add_patch(config_box)
    ax.text(2.0, 6.1, "config.yaml", fontsize=12, fontweight="bold",
            ha="center", color="#8B6914", fontfamily="monospace")

    config_lines = [
        "input_dir: data/",
        "output_dir: outputs/",
        "crs: EPSG:2193",
        "buffer_m: 500",
        "min_magnitude: 3.0",
        "date_range:",
        "  start: 2020-01-01",
        "  end: 2024-12-31",
        "map_dpi: 300",
    ]
    for i, line in enumerate(config_lines):
        ax.text(0.6, 5.7 - i * 0.45, line, fontsize=8, fontfamily="monospace",
                color="#333333")

    # Functions (middle)
    functions = [
        (6, 6.5, "load_data(config)", "#336791"),
        (6, 5.0, "validate(gdf, config)", "#dc3545"),
        (6, 3.5, "process(gdf, config)", "#00b4d8"),
        (6, 2.0, "make_map(gdf, config)", "#28a745"),
    ]

    for x, y, text, color in functions:
        box = FancyBboxPatch((x - 1.5, y - 0.35), 3.0, 0.7,
                             boxstyle="round,pad=0.08", facecolor=color,
                             edgecolor="white", linewidth=1.5, alpha=0.85)
        ax.add_patch(box)
        ax.text(x, y, text, ha="center", va="center", fontsize=10,
                fontweight="bold", color="white", fontfamily="monospace")

    # Arrows: config → functions
    for _, y, _, _ in functions:
        ax.annotate("", xy=(4.5, y), xytext=(3.7, y),
                    arrowprops=dict(arrowstyle="-|>", color="#daa520", lw=1.5))

    # Arrows between functions
    for y_from, y_to in [(6.15, 5.35), (4.65, 3.85), (3.15, 2.35)]:
        ax.annotate("", xy=(6, y_to), xytext=(6, y_from),
                    arrowprops=dict(arrowstyle="-|>", color="#999999", lw=1.5))

    # Outputs (right)
    outputs = [
        (10, 5.5, "report.pdf", "#e8f0fe"),
        (10, 4.2, "summary.csv", "#e8f8e8"),
        (10, 2.9, "map.png", "#ffe8e8"),
        (10, 1.6, "results.gpkg", "#f0e8ff"),
    ]

    for x, y, text, color in outputs:
        box = FancyBboxPatch((x - 1.2, y - 0.3), 2.4, 0.6,
                             boxstyle="round,pad=0.08", facecolor=color,
                             edgecolor="#cccccc", linewidth=1.5)
        ax.add_patch(box)
        ax.text(x, y, text, ha="center", va="center", fontsize=10,
                fontfamily="monospace", color="#333333")

    # Arrow from last function to outputs
    for _, y, _, _ in outputs:
        ax.annotate("", xy=(8.8, y), xytext=(7.5, 2.0),
                    arrowprops=dict(arrowstyle="-|>", color="#cccccc", lw=1.2,
                                   connectionstyle="arc3,rad=0.05"))

    ax.set_title("Configuration-Driven Pipeline Pattern", fontsize=16,
                 fontweight="bold", color=BLUE, pad=15)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L8_config_pattern.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_automation():
    """GitHub Actions / cron workflow diagram."""
    fig, ax = plt.subplots(figsize=(12, 5.5))
    ax.set_xlim(0, 14)
    ax.set_ylim(0, 7)
    ax.axis("off")

    # Trigger
    trigger = FancyBboxPatch((0.3, 2.5), 2.4, 2.0, boxstyle="round,pad=0.15",
                             facecolor="#f0c040", edgecolor="#daa520", linewidth=2)
    ax.add_patch(trigger)
    ax.text(1.5, 3.8, "TRIGGER", fontsize=10, fontweight="bold",
            ha="center", color="#333333")
    ax.text(1.5, 3.2, "Schedule (cron)\nor\nNew data push", fontsize=8,
            ha="center", color="#666666")

    # CI/CD
    cicd = FancyBboxPatch((3.8, 2.0), 3.0, 3.0, boxstyle="round,pad=0.15",
                          facecolor="#333333", edgecolor="#555555", linewidth=2)
    ax.add_patch(cicd)
    ax.text(5.3, 4.5, "GitHub Actions", fontsize=11, fontweight="bold",
            ha="center", color="#ffffff")
    steps = ["1. Checkout code", "2. Install packages", "3. Run pipeline.py",
             "4. Commit outputs"]
    for i, s in enumerate(steps):
        ax.text(5.3, 3.8 - i * 0.45, s, fontsize=8, ha="center", color="#aaaaaa",
                fontfamily="monospace")

    # Pipeline
    pipeline = FancyBboxPatch((7.8, 2.5), 2.4, 2.0, boxstyle="round,pad=0.15",
                              facecolor=TEAL, edgecolor="white", linewidth=2, alpha=0.85)
    ax.add_patch(pipeline)
    ax.text(9.0, 3.8, "pipeline.py", fontsize=10, fontweight="bold",
            ha="center", color="white", fontfamily="monospace")
    ax.text(9.0, 3.2, "Ingest → Process\n→ Map → Export",
            fontsize=8, ha="center", color="#e0f7ff")

    # Outputs
    out_box = FancyBboxPatch((11.2, 2.5), 2.4, 2.0, boxstyle="round,pad=0.15",
                             facecolor="#28a745", edgecolor="white", linewidth=2, alpha=0.85)
    ax.add_patch(out_box)
    ax.text(12.4, 3.8, "OUTPUTS", fontsize=10, fontweight="bold",
            ha="center", color="white")
    ax.text(12.4, 3.2, "Updated maps\nCSV reports\nEmail alerts",
            fontsize=8, ha="center", color="#e0ffe0")

    # Arrows
    for x1, x2 in [(2.7, 3.8), (6.8, 7.8), (10.2, 11.2)]:
        ax.annotate("", xy=(x2, 3.5), xytext=(x1, 3.5),
                    arrowprops=dict(arrowstyle="-|>", color="#999999", lw=2.5))

    # Timeline at bottom
    ax.text(7, 1.0, "Runs automatically: every night at 2am  /  every time data is pushed  /  "
                    "on a cron schedule",
            ha="center", fontsize=10, color="#888888", fontstyle="italic")

    # Cron example
    ax.text(7, 0.4, "0 2 * * *   cd /app && python pipeline.py --config prod.yaml",
            ha="center", fontsize=9, color=DARK, fontfamily="monospace")

    ax.set_title("Automating Spatial Pipelines", fontsize=16,
                 fontweight="bold", color=BLUE, pad=15)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L8_automation.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_testing():
    """Test pyramid for spatial code."""
    fig, ax = plt.subplots(figsize=(10, 7))
    ax.set_xlim(0, 12)
    ax.set_ylim(0, 9)
    ax.axis("off")

    # Pyramid layers (bottom to top)
    # Bottom: unit tests (widest)
    bottom = MplPoly([(1, 0.5), (11, 0.5), (9.5, 3), (2.5, 3)],
                     closed=True, facecolor="#28a745", alpha=0.7,
                     edgecolor="white", linewidth=2)
    ax.add_patch(bottom)
    ax.text(6, 1.75, "Unit Tests", fontsize=16, fontweight="bold",
            ha="center", va="center", color="white")
    ax.text(6, 1.1, "Test individual functions: buffer, reproject, clean",
            fontsize=9, ha="center", color="#e0ffe0")

    # Middle: integration tests
    middle = MplPoly([(2.5, 3), (9.5, 3), (8.5, 5.5), (3.5, 5.5)],
                     closed=True, facecolor="#f0c040", alpha=0.8,
                     edgecolor="white", linewidth=2)
    ax.add_patch(middle)
    ax.text(6, 4.25, "Integration Tests", fontsize=14, fontweight="bold",
            ha="center", va="center", color="#333333")
    ax.text(6, 3.6, "Test connected components: load → process → save",
            fontsize=9, ha="center", color="#666666")

    # Top: end-to-end tests (narrowest)
    top = MplPoly([(3.5, 5.5), (8.5, 5.5), (7, 7.5), (5, 7.5)],
                  closed=True, facecolor="#dc3545", alpha=0.8,
                  edgecolor="white", linewidth=2)
    ax.add_patch(top)
    ax.text(6, 6.5, "End-to-End", fontsize=13, fontweight="bold",
            ha="center", va="center", color="white")
    ax.text(6, 6.0, "Full pipeline run", fontsize=9, ha="center", color="#ffe0e0")

    # Side annotations
    ax.text(0.5, 1.75, "MANY\nFast\nCheap", fontsize=10, ha="center", va="center",
            color="#28a745", fontweight="bold")
    ax.text(0.5, 6.5, "FEW\nSlow\nExpensive", fontsize=10, ha="center", va="center",
            color="#dc3545", fontweight="bold")

    # Arrow on side
    ax.annotate("", xy=(0.5, 5.8), xytext=(0.5, 2.5),
                arrowprops=dict(arrowstyle="-|>", color="#999999", lw=2))

    # Spatial-specific examples on right
    examples = [
        (11.5, 1.5, "assert buffer_river(geom, 100).area > 0"),
        (11.5, 2.2, "assert reproject(gdf, 2193).crs.to_epsg() == 2193"),
        (11.5, 4.0, "assert pipeline('test_data/') produces 3 files"),
        (11.5, 4.7, "assert output GeoJSON is valid"),
        (11.5, 6.3, "assert full report matches expected output"),
    ]
    for x, y, text in examples:
        ax.text(x, y, text, fontsize=7, color="#555555", fontfamily="monospace",
                ha="right")

    ax.set_title("The Test Pyramid for Spatial Code", fontsize=16,
                 fontweight="bold", color=BLUE, pad=15)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L8_testing.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


# Generate all figures
print("Generating figures...")
fig_pipeline_design()
print("  L8_pipeline_design.png")
fig_config_pattern()
print("  L8_config_pattern.png")
fig_automation()
print("  L8_automation.png")
fig_testing()
print("  L8_testing.png")
print("All figures generated.\n")


# ════════════════════════════════════════════════════════════════════════════
# PART 2: BUILD POWERPOINT
# ════════════════════════════════════════════════════════════════════════════

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

SLIDE_W = prs.slide_width
SLIDE_H = prs.slide_height


# -- Helper functions ─────────────────────────────────────────────────────

def add_slide(layout_idx=6):
    return prs.slides.add_slide(prs.slide_layouts[layout_idx])

def add_bg(slide, color_hex):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor.from_string(color_hex.lstrip("#"))

def add_textbox(slide, left, top, width, height, text, font_size=18,
                bold=False, color="#1a1a2e", alignment=PP_ALIGN.LEFT, font_name="Calibri"):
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
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = txBox.text_frame
    tf.word_wrap = True
    return tf

def add_para(tf, text, font_size=18, bold=False, color="#1a1a2e", bullet=False,
             space_after=6, font_name="Calibri"):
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
    kwargs = {}
    if width:
        kwargs["width"] = Inches(width)
    if height:
        kwargs["height"] = Inches(height)
    slide.shapes.add_picture(img_path, Inches(left), Inches(top), **kwargs)

def add_notes(slide, text):
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = text

def add_title_bar(slide, title_text, subtitle_text=None):
    shape = slide.shapes.add_shape(
        1, Inches(0), Inches(0), SLIDE_W, Inches(1.1)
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
add_textbox(sl, 0.8, 3.2, 11.5, 1.0, "L8 — Reproducible Spatial Pipelines",
            font_size=28, color=TEAL, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 5.0, 11.5, 0.5,
            "University of Canterbury  |  Te Whare Wānanga o Waitaha",
            font_size=14, color="#667788")
add_textbox(sl, 0.8, 5.6, 11.5, 0.5,
            "400/600-level  |  Prerequisites: Module 1, Lectures 5-7",
            font_size=14, color="#667788")
add_notes(sl,
    "Final lecture of Module 2: Reproducible Spatial Pipelines.\n"
    "- We have covered: cloud platforms, GEE, spatial databases.\n"
    "- Now we put it all together: how do you build a spatial workflow\n"
    "  that is modular, parameterised, logged, testable, and automated?\n"
    "- This is the 'engineering' lecture — taking analysis scripts and\n"
    "  turning them into reliable, reusable tools.")


# -- Slide 2: Learning Objectives ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Learning Objectives")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.0)
add_para(tf, "By the end of this lecture, you will be able to:", font_size=20, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1.  Design a modular spatial analysis pipeline with separate functions for "
             "ingestion, processing, analysis, and output",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2.  Parameterise workflows using configuration files and command-line "
             "arguments (argparse/click) so the same pipeline works on different inputs",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3.  Implement logging and metadata tracking to ensure data provenance "
             "and reproducibility",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "4.  Describe strategies for testing spatial code and automating pipeline "
             "execution (scheduling, CI/CD)",
         font_size=18, color="#555555")
add_notes(sl,
    "Four objectives:\n"
    "1. Design (L6) — modular pipeline architecture.\n"
    "2. Parameterise (L3) — config files and CLI.\n"
    "3. Implement (L3) — logging and metadata.\n"
    "4. Describe (L2) — testing and automation.\n"
    "The lab has students build a complete pipeline from scratch.")


# -- Slide 3: The problem — spaghetti scripts ───────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "The Problem: Spaghetti Analysis Scripts")

code_bad = (
    '# analysis.py (500 lines, one function, no comments)\n'
    'import geopandas as gpd\n'
    'gdf = gpd.read_file("data/buildings.gpkg")\n'
    'gdf = gdf[gdf.area > 100]\n'
    'gdf2 = gpd.read_file("data/floods.gpkg")\n'
    'result = gpd.sjoin(gdf, gdf2)\n'
    'result.to_file("output.gpkg")\n'
    '# ... 400 more lines of hardcoded paths,\n'
    '# magic numbers, and copy-pasted blocks ...'
)
add_code_textbox(sl, 0.8, 1.4, 5.5, 3.5, code_bad, font_size=12)

tf = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf, "What is wrong with this?", font_size=20, bold=True, color=RED)
add_para(tf, "", font_size=6)
add_para(tf, "Hardcoded file paths — breaks on any other machine", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "Magic numbers — what does 100 mean? Metres? Sq metres?", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "No functions — cannot reuse or test individual steps", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "No logging — when it fails, you do not know where or why", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "No error handling — crashes on missing data", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "No documentation — your future self will not understand it", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "This is every first draft. The goal of this lecture is to show you how to "
             "refactor it into a robust pipeline.",
         font_size=14, color="#888888")

add_notes(sl,
    "Start with the anti-pattern. Every student has written code like this.\n"
    "- Ask: 'Who has a script over 200 lines with no functions?'\n"
    "- The problems compound: hardcoded paths mean it only works on your laptop.\n"
    "  Magic numbers mean you cannot change parameters without editing code.\n"
    "  No functions means you cannot test individual steps.\n"
    "  No logging means debugging requires print statements everywhere.\n"
    "- This lecture transforms this into a professional pipeline.")


# -- Slide 4: Pipeline design principles (with figure) ──────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Pipeline Design: Modular Architecture")
add_image(sl, os.path.join(FIG_DIR, "L8_pipeline_design.png"), 0.8, 1.3, width=11.5)
add_notes(sl,
    "The modular pipeline has four stages:\n"
    "1. INGEST: read data from files, APIs, databases.\n"
    "2. VALIDATE: check CRS, clean nulls, verify schema.\n"
    "3. PROCESS: spatial operations (buffer, join, aggregate).\n"
    "4. OUTPUT: maps, CSV, GeoJSON, PDF reports.\n\n"
    "Each stage is a separate function (or module).\n"
    "A config file controls parameters for all stages.\n"
    "A log file records every step.\n\n"
    "Key principle: each function takes data in, returns data out.\n"
    "No side effects, no hidden state, no global variables.")


# -- Slide 5: Modular functions ──────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Step 1: Modular Functions")

code = (
    'def load_earthquake_data(filepath, min_mag=0.0):\n'
    '    """Load and filter earthquake catalogue.\n'
    '    \n'
    '    Parameters\n'
    '    ----------\n'
    '    filepath : str\n'
    '        Path to earthquake CSV.\n'
    '    min_mag : float\n'
    '        Minimum magnitude to include.\n'
    '    \n'
    '    Returns\n'
    '    -------\n'
    '    gpd.GeoDataFrame\n'
    '        Filtered earthquake GeoDataFrame.\n'
    '    """\n'
    '    df = pd.read_csv(filepath)\n'
    '    df = df[df["magnitude"] >= min_mag]\n'
    '    gdf = gpd.GeoDataFrame(\n'
    '        df,\n'
    '        geometry=gpd.points_from_xy(\n'
    '            df.longitude, df.latitude\n'
    '        ),\n'
    '        crs="EPSG:4326"\n'
    '    )\n'
    '    return gdf'
)
add_code_textbox(sl, 0.8, 1.4, 5.5, 5.8, code, font_size=11)

tf = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf, "Good function design:", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Single responsibility — one function, one job", font_size=16,
         color="#555555", bullet=True)
add_para(tf, "Docstring — what it does, parameters, return type", font_size=16,
         color="#555555", bullet=True)
add_para(tf, "Parameters — no hardcoded values inside", font_size=16,
         color="#555555", bullet=True)
add_para(tf, "Return value — data out, no side effects", font_size=16,
         color="#555555", bullet=True)
add_para(tf, "Type hints (optional) — helps editors and reviewers", font_size=16,
         color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "If a function is > 30 lines, consider splitting it.", font_size=15,
         bold=True, color=RED)
add_para(tf, "", font_size=6)
add_para(tf, "Testable: you can call this function with test data and verify the result.",
         font_size=14, color="#888888")

add_notes(sl,
    "The first refactoring step: wrap everything in functions.\n"
    "- Each function has a clear docstring: what, parameters, returns.\n"
    "- No hardcoded paths inside — the caller provides them.\n"
    "- Returns data, does not save to disk (that is the output function's job).\n"
    "- Testable: you can call load_earthquake_data('test.csv', min_mag=3.0)\n"
    "  and check the result.\n"
    "- 30-line guideline: if it is longer, it is probably doing two things.")


# -- Slide 6: Configuration files (with figure) ─────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Step 2: Configuration Files")
add_image(sl, os.path.join(FIG_DIR, "L8_config_pattern.png"), 0.8, 1.3, width=11.5)
add_notes(sl,
    "Configuration files separate WHAT from HOW.\n"
    "- The code says HOW to process data (functions, algorithms).\n"
    "- The config says WHAT to process (paths, parameters, thresholds).\n"
    "- Benefits: change inputs without touching code.\n"
    "  Run the same pipeline on different regions, time periods, or thresholds.\n"
    "- YAML is the most common format (human-readable, supports nesting).\n"
    "- JSON works too, but is less readable for humans.")


# -- Slide 7: Config file example ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Configuration Files: YAML + Python")

code_yaml = (
    '# config.yaml\n'
    'project:\n'
    '  name: Canterbury Earthquake Report\n'
    '  version: 1.2\n'
    '\n'
    'data:\n'
    '  earthquakes: data/geonet_quakes.csv\n'
    '  districts: data/canterbury.gpkg\n'
    '  output_dir: outputs/\n'
    '\n'
    'parameters:\n'
    '  min_magnitude: 3.0\n'
    '  buffer_m: 500\n'
    '  crs: EPSG:2193\n'
    '  date_range:\n'
    '    start: "2020-01-01"\n'
    '    end: "2024-12-31"\n'
    '\n'
    'output:\n'
    '  map_dpi: 300\n'
    '  format: [png, pdf]'
)
add_code_textbox(sl, 0.8, 1.4, 5.0, 5.8, code_yaml, font_size=11)

code_python = (
    'import yaml\n'
    '\n'
    '# Load config\n'
    'with open("config.yaml") as f:\n'
    '    config = yaml.safe_load(f)\n'
    '\n'
    '# Access values\n'
    'min_mag = config["parameters"]\\\n'
    '    ["min_magnitude"]       # 3.0\n'
    'eq_path = config["data"]\\\n'
    '    ["earthquakes"]         # data/...\n'
    '\n'
    '# Pass to functions\n'
    'gdf = load_earthquake_data(\n'
    '    filepath=eq_path,\n'
    '    min_mag=min_mag\n'
    ')\n'
    '\n'
    '# Different config = different analysis\n'
    '# python pipeline.py --config prod.yaml\n'
    '# python pipeline.py --config test.yaml'
)
add_code_textbox(sl, 6.2, 1.4, 6.3, 5.8, code_python, font_size=11)

add_notes(sl,
    "Left: a YAML config file. Right: how to load and use it in Python.\n"
    "- YAML is indentation-based (like Python). Keys and values, nested sections.\n"
    "- yaml.safe_load(): reads YAML into a Python dict.\n"
    "- The config dict is passed to functions instead of hardcoded values.\n"
    "- Multiple configs: run the same pipeline with different parameters.\n"
    "  prod.yaml for production, test.yaml for testing, wellington.yaml for a different region.\n"
    "- Install: pip install pyyaml")


# -- Slide 8: CLI arguments ─────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Step 3: Command-Line Arguments (argparse)")

code = (
    'import argparse\n'
    '\n'
    'def parse_args():\n'
    '    parser = argparse.ArgumentParser(\n'
    '        description="Canterbury Earthquake Pipeline"\n'
    '    )\n'
    '    parser.add_argument(\n'
    '        "--config", default="config.yaml",\n'
    '        help="Path to config file"\n'
    '    )\n'
    '    parser.add_argument(\n'
    '        "--min-mag", type=float, default=None,\n'
    '        help="Override min magnitude from config"\n'
    '    )\n'
    '    parser.add_argument(\n'
    '        "--output-dir", default=None,\n'
    '        help="Override output directory"\n'
    '    )\n'
    '    parser.add_argument(\n'
    '        "--verbose", action="store_true",\n'
    '        help="Enable debug logging"\n'
    '    )\n'
    '    return parser.parse_args()\n'
    '\n'
    '# Usage:\n'
    '# python pipeline.py --config prod.yaml\n'
    '# python pipeline.py --min-mag 4.0 --verbose'
)
add_code_textbox(sl, 0.8, 1.4, 6.5, 5.8, code, font_size=11)

tf = add_rich_textbox(sl, 8.0, 1.5, 4.5, 5.5)
add_para(tf, "Why CLI arguments?", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Run from terminal without editing code", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "Override config for one-off runs", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "Easy to script and schedule", font_size=15, color="#555555", bullet=True)
add_para(tf, "Automatic --help generation", font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Pattern:", font_size=16, bold=True, color=TEAL)
add_para(tf, "Config file = defaults", font_size=14, color="#555555")
add_para(tf, "CLI args = overrides", font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Alternative: click library (simpler syntax, decorator-based)",
         font_size=13, color="#888888")

add_notes(sl,
    "CLI arguments make your pipeline a proper tool.\n"
    "- argparse is in the standard library (no install needed).\n"
    "- Pattern: config file has defaults, CLI args override specific values.\n"
    "  This lets you run the same pipeline with tweaked parameters.\n"
    "- --verbose flag: useful for debugging without changing code.\n"
    "- Alternative: the 'click' library has a cleaner decorator-based syntax.\n"
    "  Both are fine. argparse is standard library, click needs pip install.")


# -- Slide 9: Logging ───────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Step 4: Logging (Not Print Statements)")

code = (
    'import logging\n'
    '\n'
    '# Configure logging\n'
    'logging.basicConfig(\n'
    '    level=logging.INFO,\n'
    '    format="%(asctime)s [%(levelname)s] "\n'
    '           "%(message)s",\n'
    '    handlers=[\n'
    '        logging.FileHandler("pipeline.log"),\n'
    '        logging.StreamHandler()  # also print\n'
    '    ]\n'
    ')\n'
    'logger = logging.getLogger(__name__)\n'
    '\n'
    '# Use in functions\n'
    'def load_data(path):\n'
    '    logger.info(f"Loading data from {path}")\n'
    '    gdf = gpd.read_file(path)\n'
    '    logger.info(f"Loaded {len(gdf)} features, "\n'
    '                f"CRS={gdf.crs}")\n'
    '    if gdf.empty:\n'
    '        logger.warning("Dataset is empty!")\n'
    '    return gdf'
)
add_code_textbox(sl, 0.8, 1.4, 6.0, 5.8, code, font_size=11)

tf = add_rich_textbox(sl, 7.5, 1.5, 5.0, 5.5)
add_para(tf, "Why logging > print?", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Levels: DEBUG, INFO, WARNING, ERROR", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "Timestamps — when did each step run?", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "File output — permanent record", font_size=15, color="#555555", bullet=True)
add_para(tf, "Configurable — show more/less detail", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Example log output:", font_size=14, bold=True, color=TEAL)
add_para(tf, "2024-03-15 14:22:01 [INFO] Loading data from data/eq.csv", font_size=10,
         color=DARK, font_name="Consolas")
add_para(tf, "2024-03-15 14:22:03 [INFO] Loaded 1542 features, CRS=EPSG:4326", font_size=10,
         color=DARK, font_name="Consolas")
add_para(tf, "2024-03-15 14:22:03 [INFO] Filtering: min_mag=3.0", font_size=10,
         color=DARK, font_name="Consolas")
add_para(tf, "2024-03-15 14:22:03 [INFO] After filter: 287 features", font_size=10,
         color=DARK, font_name="Consolas")
add_para(tf, "2024-03-15 14:22:05 [INFO] Map saved: outputs/eq_map.png", font_size=10,
         color=DARK, font_name="Consolas")

add_notes(sl,
    "Logging is the most underrated tool in data science.\n"
    "- print() is fine for debugging, but it disappears when the terminal closes.\n"
    "- logging writes to a file AND to the terminal.\n"
    "- Levels: DEBUG (very detailed), INFO (progress), WARNING (potential issues),\n"
    "  ERROR (something broke). Set the level to control verbosity.\n"
    "- Timestamps: essential for knowing when each step ran and how long it took.\n"
    "- In the lab, students will add logging to their pipeline.")


# -- Slide 10: Data provenance ──────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Data Provenance and Metadata Tracking")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Provenance = knowing where data came from", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "What data was used?", font_size=16, color="#555555", bullet=True)
add_para(tf, "What version / download date?", font_size=16, color="#555555", bullet=True)
add_para(tf, "What processing was applied?", font_size=16, color="#555555", bullet=True)
add_para(tf, "What parameters were used?", font_size=16, color="#555555", bullet=True)
add_para(tf, "Who ran the pipeline and when?", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Without provenance, results are not reproducible.",
         font_size=16, bold=True, color=RED)

code = (
    '# Save metadata alongside outputs\n'
    'import json, datetime\n'
    '\n'
    'metadata = {\n'
    '    "pipeline": "earthquake_report",\n'
    '    "version": "1.2",\n'
    '    "run_date": datetime.datetime.now()\\\n'
    '        .isoformat(),\n'
    '    "config_file": "config.yaml",\n'
    '    "input_files": [\n'
    '        "data/geonet_quakes.csv",\n'
    '        "data/canterbury.gpkg"\n'
    '    ],\n'
    '    "parameters": {\n'
    '        "min_magnitude": 3.0,\n'
    '        "buffer_m": 500\n'
    '    },\n'
    '    "outputs": [\n'
    '        "outputs/eq_map.png",\n'
    '        "outputs/summary.csv"\n'
    '    ]\n'
    '}\n'
    '\n'
    'with open("outputs/metadata.json", "w") as f:\n'
    '    json.dump(metadata, f, indent=2)'
)
add_code_textbox(sl, 7.0, 1.4, 5.5, 5.8, code, font_size=11)

add_notes(sl,
    "Data provenance answers: 'How was this result produced?'\n"
    "- In research: reviewers may ask you to reproduce a figure. Can you?\n"
    "- In consulting: a client asks 'What data was this map based on?'\n"
    "- The metadata JSON records everything: config, inputs, parameters, outputs, date.\n"
    "- Save it alongside your outputs. One JSON file per pipeline run.\n"
    "- For advanced provenance: git commit hash, environment (pip freeze), checksums.\n"
    "- This is not optional in professional work — it is how you demonstrate rigour.")


# -- Slide 11: Pipeline main function ───────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Putting It Together: The main() Function")

code = (
    'def main(config_path="config.yaml"):\n'
    '    """Run the full pipeline."""\n'
    '    # 1. Load config\n'
    '    config = load_config(config_path)\n'
    '    setup_logging(config)\n'
    '    logger.info(f"Starting pipeline v{config[\'version\']}")\n'
    '\n'
    '    # 2. Ingest\n'
    '    quakes = load_earthquake_data(\n'
    '        config["data"]["earthquakes"],\n'
    '        min_mag=config["parameters"]["min_magnitude"]\n'
    '    )\n'
    '    districts = load_districts(\n'
    '        config["data"]["districts"]\n'
    '    )\n'
    '\n'
    '    # 3. Process\n'
    '    quakes = reproject(quakes, config["parameters"]["crs"])\n'
    '    districts = reproject(districts, config["parameters"]["crs"])\n'
    '    summary = compute_statistics(quakes, districts)\n'
    '\n'
    '    # 4. Output\n'
    '    save_summary(summary, config["data"]["output_dir"])\n'
    '    generate_map(quakes, districts, config)\n'
    '    save_metadata(config)\n'
    '\n'
    '    logger.info("Pipeline complete.")\n'
    '\n'
    'if __name__ == "__main__":\n'
    '    args = parse_args()\n'
    '    main(args.config)'
)
add_code_textbox(sl, 0.8, 1.4, 7.0, 5.8, code, font_size=11)

tf = add_rich_textbox(sl, 8.5, 1.5, 4.0, 5.5)
add_para(tf, "Structure:", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "1. Config + logging", font_size=15, color="#555555")
add_para(tf, "2. Ingest (load data)", font_size=15, color="#555555")
add_para(tf, "3. Process (transform)", font_size=15, color="#555555")
add_para(tf, "4. Output (save results)", font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Each step is a function call.", font_size=15, bold=True, color=TEAL)
add_para(tf, "main() is the orchestrator.", font_size=15, bold=True, color=TEAL)
add_para(tf, "", font_size=8)
add_para(tf, "if __name__ == '__main__':", font_size=13, color=DARK, font_name="Consolas")
add_para(tf, "Runs only when executed directly, not when imported as a module.",
         font_size=12, color="#888888")

add_notes(sl,
    "The main() function orchestrates the pipeline.\n"
    "- It reads the config, sets up logging, and calls functions in order.\n"
    "- Each function is small and testable independently.\n"
    "- Error handling can be added around each step: try/except with logging.\n"
    "- if __name__ == '__main__': means this file can also be imported as a module.\n"
    "  Other scripts can call main() or individual functions.\n"
    "- This is the pattern students will implement in the lab.")


# -- Slide 12: Case study — earthquake report ──────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Case Study: Automated Canterbury Earthquake Report")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.5)
add_para(tf, "The scenario:", font_size=20, bold=True, color=BLUE)
add_para(tf, "GeoNet publishes new earthquake data daily. You need to generate a weekly report: "
             "a summary table, a map, and statistics for the Canterbury region.",
         font_size=17, color=DARK)
add_para(tf, "", font_size=10)
add_para(tf, "The pipeline:", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "1. INGEST: Download latest earthquake CSV from GeoNet API",
         font_size=16, color="#555555")
add_para(tf, "2. VALIDATE: Check for missing coordinates, filter to Canterbury bbox, verify CRS",
         font_size=16, color="#555555")
add_para(tf, "3. PROCESS: Filter by date range and magnitude, compute statistics per district, "
             "classify by depth",
         font_size=16, color="#555555")
add_para(tf, "4. OUTPUT: Generate map (matplotlib), summary table (CSV), report text, metadata JSON",
         font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Automated: runs every Monday at 6am via cron / GitHub Actions.",
         font_size=16, bold=True, color=TEAL)
add_para(tf, "Parameterised: change config to run for Wellington or Hawke's Bay.",
         font_size=16, bold=True, color=TEAL)

add_notes(sl,
    "This is the lab exercise in context.\n"
    "- Real scenario: GeoNet publishes earthquake data as a web API.\n"
    "- A weekly report is a common deliverable in hazard management.\n"
    "- Without a pipeline: open CSV, filter in Excel, make map in QGIS, write report in Word.\n"
    "  Every week. By hand.\n"
    "- With a pipeline: python pipeline.py --config canterbury_weekly.yaml.\n"
    "  Done in 5 seconds. Runs automatically on a schedule.\n"
    "- Parameterised: change the region, time range, or magnitude threshold in the config.")


# -- Slide 13: Testing spatial code (with figure) ──────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Testing Spatial Code")
add_image(sl, os.path.join(FIG_DIR, "L8_testing.png"), 1.0, 1.3, width=10.5)
add_notes(sl,
    "Testing is how you ensure your pipeline stays correct as you change it.\n"
    "- The test pyramid: many unit tests at the bottom, few end-to-end tests at the top.\n"
    "- Unit tests: test individual functions with known inputs and expected outputs.\n"
    "  Example: 'buffer this point by 100m, check the area is ~31415 m^2.'\n"
    "- Integration tests: test that functions work together.\n"
    "  Example: 'load test data, process it, check that 3 output files are created.'\n"
    "- End-to-end: run the full pipeline on test data and verify the final output.\n"
    "- Spatial-specific: test CRS, test geometry validity, test spatial relationships.")


# -- Slide 14: pytest for spatial code ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Testing with pytest: Spatial Examples")

code = (
    'import pytest\n'
    'import geopandas as gpd\n'
    'from shapely.geometry import Point\n'
    'from pipeline import load_data, reproject, buffer_features\n'
    '\n'
    '\n'
    'def test_load_data_returns_geodataframe():\n'
    '    gdf = load_data("test_data/small_quakes.csv")\n'
    '    assert isinstance(gdf, gpd.GeoDataFrame)\n'
    '    assert len(gdf) > 0\n'
    '    assert gdf.crs is not None\n'
    '\n'
    '\n'
    'def test_reproject_changes_crs():\n'
    '    gdf = gpd.GeoDataFrame(\n'
    '        {"id": [1]},\n'
    '        geometry=[Point(172.6, -43.5)],\n'
    '        crs="EPSG:4326"\n'
    '    )\n'
    '    result = reproject(gdf, "EPSG:2193")\n'
    '    assert result.crs.to_epsg() == 2193\n'
    '\n'
    '\n'
    'def test_buffer_area_is_correct():\n'
    '    """Buffer a point by 100m, check area."""\n'
    '    gdf = gpd.GeoDataFrame(\n'
    '        {"id": [1]},\n'
    '        geometry=[Point(1500000, 5200000)],\n'
    '        crs="EPSG:2193"\n'
    '    )\n'
    '    buffered = buffer_features(gdf, distance=100)\n'
    '    area = buffered.geometry.area.iloc[0]\n'
    '    # pi * r^2 = ~31416\n'
    '    assert abs(area - 31416) < 100'
)
add_code_textbox(sl, 0.8, 1.4, 7.5, 5.8, code, font_size=10)

tf = add_rich_textbox(sl, 9.0, 1.5, 3.5, 5.5)
add_para(tf, "Run tests:", font_size=16, bold=True, color=BLUE)
add_para(tf, "pytest tests/", font_size=14, color=DARK, font_name="Consolas")
add_para(tf, "", font_size=8)
add_para(tf, "What to test:", font_size=16, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Return types", font_size=13, color="#555555", bullet=True)
add_para(tf, "CRS correctness", font_size=13, color="#555555", bullet=True)
add_para(tf, "Row counts", font_size=13, color="#555555", bullet=True)
add_para(tf, "Geometry validity", font_size=13, color="#555555", bullet=True)
add_para(tf, "Area/distance values", font_size=13, color="#555555", bullet=True)
add_para(tf, "Edge cases (empty data)", font_size=13, color="#555555", bullet=True)

add_notes(sl,
    "Three concrete test examples:\n"
    "1. Load test: does the function return a GeoDataFrame with rows and a CRS?\n"
    "2. Reproject test: does the CRS actually change?\n"
    "3. Buffer test: is the area close to the expected value (pi * r^2)?\n\n"
    "- pytest is the standard Python testing framework. Install with pip install pytest.\n"
    "- Run with 'pytest tests/' — it finds and runs all test_*.py files.\n"
    "- Spatial tests often use approximate assertions (abs(area - expected) < tolerance)\n"
    "  because floating point arithmetic introduces small errors.\n"
    "- The lab asks students to write at least two tests for their pipeline.")


# -- Slide 15: Automation (with figure) ─────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Automating Pipelines")
add_image(sl, os.path.join(FIG_DIR, "L8_automation.png"), 0.8, 1.3, width=11.5)
add_notes(sl,
    "Two automation approaches:\n"
    "1. Cron (Linux/Mac): schedule a command to run at specific times.\n"
    "   '0 2 * * *' means 'at 2:00 AM every day'.\n"
    "   Windows equivalent: Task Scheduler.\n"
    "2. GitHub Actions: CI/CD platform that runs workflows on triggers.\n"
    "   Trigger: push, schedule, manual. Environment: cloud VM.\n"
    "   Free for public repos, 2000 minutes/month for private.\n\n"
    "The key insight: if your pipeline is parameterised and has CLI arguments,\n"
    "automation is just scheduling the command.")


# -- Slide 16: GitHub Actions example ───────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "GitHub Actions: Automating Your Pipeline")

code = (
    '# .github/workflows/earthquake_report.yml\n'
    'name: Weekly Earthquake Report\n'
    '\n'
    'on:\n'
    '  schedule:\n'
    '    - cron: "0 6 * * 1"  # Monday 6am UTC\n'
    '  workflow_dispatch:      # manual trigger\n'
    '\n'
    'jobs:\n'
    '  generate-report:\n'
    '    runs-on: ubuntu-latest\n'
    '    steps:\n'
    '      - uses: actions/checkout@v4\n'
    '\n'
    '      - name: Set up Python\n'
    '        uses: actions/setup-python@v5\n'
    '        with:\n'
    '          python-version: "3.11"\n'
    '\n'
    '      - name: Install dependencies\n'
    '        run: pip install -r requirements.txt\n'
    '\n'
    '      - name: Run pipeline\n'
    '        run: python pipeline.py --config prod.yaml\n'
    '\n'
    '      - name: Commit outputs\n'
    '        run: |\n'
    '          git add outputs/\n'
    '          git commit -m "Weekly report $(date)"\n'
    '          git push'
)
add_code_textbox(sl, 0.8, 1.4, 7.0, 5.8, code, font_size=10)

tf = add_rich_textbox(sl, 8.5, 1.5, 4.0, 5.5)
add_para(tf, "What this does:", font_size=16, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Every Monday at 6am:", font_size=14, color="#555555")
add_para(tf, "1. Spins up a cloud VM", font_size=14, color="#555555")
add_para(tf, "2. Installs Python + packages", font_size=14, color="#555555")
add_para(tf, "3. Runs your pipeline", font_size=14, color="#555555")
add_para(tf, "4. Commits the outputs", font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "You never touch it again.", font_size=15, bold=True, color=TEAL)
add_para(tf, "", font_size=8)
add_para(tf, "This is how professional spatial data teams work. "
             "The pipeline runs itself.",
         font_size=13, color="#888888")

add_notes(sl,
    "This is a complete GitHub Actions workflow.\n"
    "- The trigger: cron schedule (Monday 6am) or manual dispatch.\n"
    "- Steps: checkout code, install Python, install packages, run pipeline, commit outputs.\n"
    "- The outputs (maps, CSVs) are committed back to the repo.\n"
    "- Free for public repos. Students can set this up on their own GitHub accounts.\n"
    "- For the assignment: describe how you would automate your pipeline.\n"
    "  Actually implementing it is optional (bonus for 600-level).")


# -- Slide 17: Project structure ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Recommended Project Structure")

code = (
    'earthquake-pipeline/\n'
    '|\n'
    '|-- config/\n'
    '|   |-- config.yaml          # default config\n'
    '|   |-- prod.yaml            # production config\n'
    '|   |-- test.yaml            # test config\n'
    '|\n'
    '|-- data/\n'
    '|   |-- raw/                 # original downloads\n'
    '|   |-- processed/           # cleaned data\n'
    '|\n'
    '|-- src/\n'
    '|   |-- __init__.py\n'
    '|   |-- ingest.py            # data loading functions\n'
    '|   |-- process.py           # spatial processing\n'
    '|   |-- visualise.py         # map generation\n'
    '|   |-- utils.py             # helpers\n'
    '|\n'
    '|-- tests/\n'
    '|   |-- test_ingest.py\n'
    '|   |-- test_process.py\n'
    '|   |-- test_data/           # small test fixtures\n'
    '|\n'
    '|-- outputs/                 # generated maps, CSVs\n'
    '|-- pipeline.py              # main entry point\n'
    '|-- requirements.txt\n'
    '|-- README.md'
)
add_code_textbox(sl, 0.8, 1.4, 5.5, 5.8, code, font_size=10)

tf = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf, "Principles:", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Separate code, config, data, tests, outputs", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "Raw data never modified (read-only)", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "One entry point (pipeline.py)", font_size=15, color="#555555", bullet=True)
add_para(tf, "Functions grouped by purpose (ingest, process, visualise)",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Test data separate from real data", font_size=15, color="#555555", bullet=True)
add_para(tf, "requirements.txt for reproducible environment", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "git init + .gitignore:", font_size=16, bold=True, color=TEAL)
add_para(tf, "Track code and config. Ignore data/ and outputs/.",
         font_size=14, color="#555555")
add_para(tf, "Never commit large data files to git.",
         font_size=14, color=RED)

add_notes(sl,
    "This is a template students can copy for their assignment.\n"
    "- Separation of concerns: code, config, data, tests, outputs in different folders.\n"
    "- Raw data is read-only. Never modify the original downloads.\n"
    "- Processed data goes in a separate folder (or is regenerated by the pipeline).\n"
    "- requirements.txt: pip freeze > requirements.txt to capture all package versions.\n"
    "- .gitignore: exclude data/, outputs/, __pycache__, .env, *.pyc.\n"
    "- This structure is standard in data science and software engineering.")


# -- Slide 18: Error handling ───────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Error Handling in Pipelines")

code = (
    'def load_data(path, crs="EPSG:4326"):\n'
    '    """Load spatial data with error handling."""\n'
    '    try:\n'
    '        gdf = gpd.read_file(path)\n'
    '    except FileNotFoundError:\n'
    '        logger.error(f"File not found: {path}")\n'
    '        raise\n'
    '    except Exception as e:\n'
    '        logger.error(f"Failed to read {path}: {e}")\n'
    '        raise\n'
    '\n'
    '    if gdf.empty:\n'
    '        logger.warning(f"No features in {path}")\n'
    '        return gdf\n'
    '\n'
    '    if gdf.crs is None:\n'
    '        logger.warning(f"No CRS in {path}, "\n'
    '                       f"assuming {crs}")\n'
    '        gdf = gdf.set_crs(crs)\n'
    '\n'
    '    logger.info(f"Loaded {len(gdf)} features "\n'
    '                f"from {path}")\n'
    '    return gdf'
)
add_code_textbox(sl, 0.8, 1.4, 5.5, 5.5, code, font_size=11)

tf = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf, "Common spatial errors to handle:", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "FileNotFoundError — data file missing or wrong path", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "CRS is None — file has no CRS metadata", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "Empty GeoDataFrame — filter removed all rows", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "Invalid geometry — self-intersecting polygons", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "Network error — API/download failure", font_size=15,
         color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Pattern: log the error, then decide:", font_size=16, bold=True, color=TEAL)
add_para(tf, "Fatal? → raise (stop the pipeline)", font_size=14, color="#555555")
add_para(tf, "Recoverable? → warn and continue with defaults", font_size=14, color="#555555")

add_notes(sl,
    "Error handling is what separates a script from a pipeline.\n"
    "- Scripts crash and you debug from the traceback.\n"
    "- Pipelines handle expected errors gracefully.\n"
    "- The pattern: try/except, log the error, decide whether to continue or stop.\n"
    "- Missing CRS: common with CSVs. Assume a default and warn.\n"
    "- Empty data: might be fine (no earthquakes this week) or a bug (wrong filter).\n"
    "  Log a warning so the user can decide.\n"
    "- The lab has students add error handling to their load function.")


# -- Slide 19: Summary ─────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "KEY CONCEPTS", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Today's Takeaways", font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 3.5)
add_para(tf, "1.  Modular functions: each function does one thing, takes parameters, returns data",
         font_size=20, color=DARK)
add_para(tf, "2.  Config files: separate WHAT (data, parameters) from HOW (code, algorithms)",
         font_size=20, color=DARK)
add_para(tf, "3.  CLI arguments: make your pipeline runnable from the terminal without editing code",
         font_size=20, color=DARK)
add_para(tf, "4.  Logging + provenance: record every step and track where results came from",
         font_size=20, color=DARK)
add_para(tf, "5.  Testing + automation: pytest for correctness, cron/GitHub Actions for scheduling",
         font_size=20, color=DARK)

tf2 = add_rich_textbox(sl, 0.8, 6.0, 11.5, 1.2)
add_para(tf2, "Module 2 complete. Next: Module 3 (Remote Sensing) — satellite image analysis, "
              "spectral indices, and classification.",
         font_size=16, color="#555555")

add_notes(sl,
    "Five takeaways:\n"
    "1. Modular functions — the building blocks.\n"
    "2. Config files — separate parameters from code.\n"
    "3. CLI arguments — make it a tool, not a script.\n"
    "4. Logging + provenance — know what happened and why.\n"
    "5. Testing + automation — confidence and convenience.\n\n"
    "This concludes Module 2. Students now have the tools to build\n"
    "professional spatial data pipelines. The assignment asks them to\n"
    "demonstrate these skills.")


# -- Slide 20: Lab preview ─────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.0, 11.5, 0.6, "LAB 8 PREVIEW", font_size=20, bold=True,
            color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0,
            "Building a Reproducible Spatial Pipeline",
            font_size=32, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)

tf = add_rich_textbox(sl, 2.0, 3.5, 9.0, 3.5)
add_para(tf, "Build a pipeline: ingest Canterbury earthquake data, filter, analyse, map",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Create a config dictionary to parameterise all settings",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Add logging to every pipeline step",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Generate a summary map + statistics, export as PDF report",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Exercise: extend the pipeline with command-line arguments",
         font_size=18, color=TEAL, bullet=True)

add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "Open the Jupyter notebook: Lab8_Reproducible_Pipelines.ipynb",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Lab preview:\n"
    "- Students build a complete pipeline from scratch in the notebook.\n"
    "- Synthetic earthquake data (same as Module 1, extended).\n"
    "- They create modular functions, a config dict, logging, and output generation.\n"
    "- The main exercise: add argparse CLI arguments.\n"
    "- This lab directly prepares them for Assignment 2 Part C.\n"
    "- Remind students: the assignment is due end of Week 5.")


# -- Save ───────────────────────────────────────────────────────────────
pptx_path = os.path.join(SCRIPT_DIR, "L8_Reproducible_Pipelines.pptx")
prs.save(pptx_path)
print(f"Saved: {pptx_path} ({len(prs.slides)} slides)")
print("Done.")
