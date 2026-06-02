"""
Build Lecture 09: Hydrological Analysis

Generates:
  - Figures as PNG in Lectures/figures/L09_*.png
  - PowerPoint: Lectures/Lecture09_HydrologicalAnalysis.pptx (20 slides)
  - Lecture notes: Lectures/notes/Lecture09_Notes.docx

Target: 20 slides, ~30 min lecture + 15 min demo + 5 min discussion
"""

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch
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
os.makedirs(FIG_DIR, exist_ok=True)
os.makedirs(os.path.join("Lectures", "notes"), exist_ok=True)


# ════════════════════════════════════════════════════════════════════════════
# PART 1: GENERATE FIGURES
# ════════════════════════════════════════════════════════════════════════════

def fig_sink_filling():
    """Before/after cross-section: DEM with sink vs filled DEM."""
    fig, axes = plt.subplots(1, 2, figsize=(12, 4.5))

    x = np.linspace(0, 10, 200)

    # Original profile with a sink
    profile_orig = (
        3.0 * np.sin(x * 0.6) +
        1.5 * np.cos(x * 1.2) +
        10 - 0.5 * x
    )
    # Create a sink between x=4 and x=6
    sink_mask = (x > 3.5) & (x < 5.5)
    profile_orig[sink_mask] -= 2.5 * np.exp(-((x[sink_mask] - 4.5)**2) / 0.3)

    # Filled profile — fill the sink to the pour point level
    profile_filled = profile_orig.copy()
    # Find the sink region and fill to the spill point
    sink_idx = np.where(sink_mask)[0]
    spill_level = max(profile_orig[sink_idx[0]], profile_orig[sink_idx[-1]])
    for idx in sink_idx:
        if profile_filled[idx] < spill_level:
            profile_filled[idx] = spill_level

    # --- Before (with sink) ---
    ax = axes[0]
    ax.fill_between(x, 0, profile_orig, alpha=0.3, color="#8B4513")
    ax.plot(x, profile_orig, color="#5C3317", linewidth=2.5)
    # Highlight sink
    ax.fill_between(x[sink_mask], profile_orig[sink_mask],
                    spill_level, alpha=0.4, color=TEAL, label="Trapped water")
    # Arrows showing flow blocked
    ax.annotate("", xy=(4.5, profile_orig[100] - 0.3), xytext=(3.0, profile_orig[60]),
                arrowprops=dict(arrowstyle="->", color=TEAL, lw=2.5))
    ax.annotate("", xy=(4.5, profile_orig[100] - 0.3), xytext=(6.0, profile_orig[120]),
                arrowprops=dict(arrowstyle="->", color=TEAL, lw=2.5))
    ax.annotate("SINK\n(trapped water)", xy=(4.5, profile_orig[100] - 0.5),
                xytext=(4.5, 2.5), fontsize=11, fontweight="bold", color=RED,
                ha="center", arrowprops=dict(arrowstyle="->", color=RED, lw=2))
    ax.set_title("Before: DEM with Sink", fontsize=14, fontweight="bold", color=BLUE)
    ax.set_xlabel("Distance (m)", fontsize=11)
    ax.set_ylabel("Elevation (m)", fontsize=11)
    ax.set_ylim(0, 14)
    ax.legend(loc="upper right", fontsize=9)

    # --- After (filled) ---
    ax = axes[1]
    ax.fill_between(x, 0, profile_filled, alpha=0.3, color="#8B4513")
    ax.plot(x, profile_filled, color="#5C3317", linewidth=2.5)
    # Show the filled area
    fill_mask = profile_filled > profile_orig
    ax.fill_between(x, profile_orig, profile_filled, where=fill_mask,
                    alpha=0.5, color="#ffc107", label="Fill material")
    # Arrow showing continuous flow
    flow_x = np.array([1.5, 3.0, 4.5, 6.0, 7.5, 9.0])
    flow_y = np.interp(flow_x, x, profile_filled) + 0.5
    ax.annotate("", xy=(9.0, flow_y[-1]), xytext=(1.5, flow_y[0]),
                arrowprops=dict(arrowstyle="-|>", color=TEAL, lw=3,
                                connectionstyle="arc3,rad=-0.1"))
    ax.text(5.5, 12.5, "Continuous\ndownhill flow", fontsize=11, fontweight="bold",
            color=TEAL, ha="center")
    ax.set_title("After: Filled DEM (Continuous Drainage)", fontsize=14, fontweight="bold", color=BLUE)
    ax.set_xlabel("Distance (m)", fontsize=11)
    ax.set_ylabel("Elevation (m)", fontsize=11)
    ax.set_ylim(0, 14)
    ax.legend(loc="upper right", fontsize=9)

    fig.suptitle("DEM Preprocessing — Sink Filling", fontsize=16, fontweight="bold",
                 color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L09_sink_filling.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_d8_directions():
    """D8 encoding grid with arrows showing 8 directions + example small grid."""
    fig, axes = plt.subplots(1, 2, figsize=(12, 5.5))

    # --- Panel 1: D8 encoding diagram ---
    ax = axes[0]
    d8_codes = [
        (0, 2, 32), (1, 2, 64), (2, 2, 128),
        (0, 1, 16), (1, 1, "C"),  (2, 1, 1),
        (0, 0, 8),  (1, 0, 4),   (2, 0, 2),
    ]
    # Direction arrows from center
    d8_arrows = {
        32:  (-1, 1),   64: (0, 1),   128: (1, 1),
        16:  (-1, 0),                  1:   (1, 0),
        8:   (-1, -1),  4:  (0, -1),  2:   (1, -1),
    }

    for col, row, code in d8_codes:
        color = "#e8f0fe" if code != "C" else TEAL
        rect = mpatches.Rectangle((col - 0.45, row - 0.45), 0.9, 0.9,
                                  facecolor=color, edgecolor="black", linewidth=1.5)
        ax.add_patch(rect)
        label = str(code) if code != "C" else "X"
        ax.text(col, row, label, ha="center", va="center", fontsize=14,
                fontweight="bold", color=DARK if code != "C" else WHITE)

    # Draw arrows from center
    for code, (dx, dy) in d8_arrows.items():
        ax.annotate("", xy=(1 + dx * 0.35, 1 + dy * 0.35),
                    xytext=(1, 1),
                    arrowprops=dict(arrowstyle="-|>", color=RED, lw=2))

    ax.set_xlim(-0.8, 3.2)
    ax.set_ylim(-0.8, 3.2)
    ax.set_aspect("equal")
    ax.axis("off")
    ax.set_title("D8 Direction Encoding", fontsize=14, fontweight="bold", color=BLUE, pad=10)
    ax.text(1, -0.7, "Each code = direction of steepest descent", fontsize=10,
            ha="center", color="#555555")

    # --- Panel 2: Example grid with flow directions ---
    ax = axes[1]
    elev = np.array([
        [78, 72, 69, 71, 58],
        [74, 67, 56, 49, 46],
        [69, 53, 44, 37, 38],
        [64, 58, 55, 22, 31],
        [68, 61, 47, 21, 16],
    ])
    # D8 flow directions (computed from steepest descent)
    flow = np.array([
        [2,   2,   2,   4,  4],
        [2,   2,   2,   4,  4],
        [2,   2,   2,   4,  8],
        [4,   4,   4,   4,  4],
        [2,   2,   2,   2,  0],  # 0 = outlet
    ])
    arrow_map = {
        1: (0.3, 0), 2: (0.3, -0.3), 4: (0, -0.3), 8: (-0.3, -0.3),
        16: (-0.3, 0), 32: (-0.3, 0.3), 64: (0, 0.3), 128: (0.3, 0.3),
    }

    for i in range(5):
        for j in range(5):
            val = elev[i, j]
            color = plt.cm.terrain(val / 100.0)
            rect = mpatches.Rectangle((j - 0.45, 4 - i - 0.45), 0.9, 0.9,
                                      facecolor=color, edgecolor="black", linewidth=1)
            ax.add_patch(rect)
            ax.text(j, 4 - i + 0.15, str(val), ha="center", va="center",
                    fontsize=10, fontweight="bold", color="black")
            # Draw flow arrow
            fdir = flow[i, j]
            if fdir in arrow_map:
                dx, dy = arrow_map[fdir]
                ax.annotate("", xy=(j + dx, 4 - i + dy - 0.15),
                            xytext=(j, 4 - i - 0.15),
                            arrowprops=dict(arrowstyle="-|>", color=RED, lw=1.8))

    # Mark outlet
    ax.add_patch(mpatches.Rectangle((4 - 0.45, 0 - 0.45), 0.9, 0.9,
                                    facecolor="none", edgecolor=TEAL, linewidth=3))
    ax.text(4, -0.7, "Outlet", ha="center", fontsize=10, fontweight="bold", color=TEAL)

    ax.set_xlim(-0.8, 5.2)
    ax.set_ylim(-1.0, 5.0)
    ax.set_aspect("equal")
    ax.axis("off")
    ax.set_title("Example: Elevation Grid + Flow Arrows", fontsize=14, fontweight="bold",
                 color=BLUE, pad=10)

    fig.suptitle("D8 Flow Direction Algorithm", fontsize=16, fontweight="bold",
                 color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L09_d8_directions.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_flow_accumulation():
    """Small grid showing how flow accumulates from ridges to valleys."""
    fig, axes = plt.subplots(1, 2, figsize=(12, 5.5))

    # Elevation grid (5x5)
    elev = np.array([
        [9, 8, 7, 8, 9],
        [8, 5, 4, 5, 8],
        [7, 4, 2, 4, 7],
        [8, 5, 3, 5, 8],
        [9, 7, 5, 7, 9],
    ])

    # Flow accumulation (manually computed for clarity)
    accum = np.array([
        [0, 0, 0, 0, 0],
        [1, 1, 2, 1, 1],
        [1, 3, 14, 3, 1],
        [0, 1, 4, 1, 0],
        [0, 0, 24, 0, 0],
    ])

    # --- Panel 1: Elevation with flow arrows ---
    ax = axes[0]
    for i in range(5):
        for j in range(5):
            val = elev[i, j]
            color = plt.cm.terrain(val / 12.0)
            rect = mpatches.Rectangle((j - 0.45, 4 - i - 0.45), 0.9, 0.9,
                                      facecolor=color, edgecolor="black", linewidth=1.2)
            ax.add_patch(rect)
            ax.text(j, 4 - i, str(val), ha="center", va="center",
                    fontsize=14, fontweight="bold")

    # Draw flow arrows toward center valley
    arrows_from = [
        (0, 0, 1, 1), (1, 0, 1, 1), (2, 0, 2, 1), (3, 0, 3, 1), (4, 0, 3, 1),
        (0, 1, 1, 1), (1, 1, 2, 1), (3, 1, 2, 1), (4, 1, 3, 1),
        (0, 2, 1, 2), (1, 2, 2, 2), (3, 2, 2, 2), (4, 2, 3, 2),
        (0, 3, 1, 3), (1, 3, 2, 3), (3, 3, 2, 3), (4, 3, 3, 3),
        (0, 4, 1, 3), (1, 4, 2, 4), (3, 4, 2, 4), (4, 4, 3, 3),
        (2, 1, 2, 2), (2, 3, 2, 4),
    ]
    for fx, fy, tx, ty in arrows_from:
        dx = (tx - fx) * 0.25
        dy = (ty - fy) * 0.25
        ax.annotate("", xy=(fx + dx, 4 - fy - dy),
                    xytext=(fx, 4 - fy),
                    arrowprops=dict(arrowstyle="-|>", color=TEAL, lw=1.2, alpha=0.6))

    ax.set_xlim(-0.8, 5.2)
    ax.set_ylim(-0.8, 5.2)
    ax.set_aspect("equal")
    ax.axis("off")
    ax.set_title("Elevation + Flow Directions", fontsize=14, fontweight="bold", color=BLUE, pad=8)

    # --- Panel 2: Flow accumulation values ---
    ax = axes[1]
    max_acc = 24
    for i in range(5):
        for j in range(5):
            val = accum[i, j]
            intensity = val / max_acc
            color = plt.cm.Blues(0.15 + intensity * 0.85)
            rect = mpatches.Rectangle((j - 0.45, 4 - i - 0.45), 0.9, 0.9,
                                      facecolor=color, edgecolor="black", linewidth=1.2)
            ax.add_patch(rect)
            text_color = "white" if intensity > 0.5 else "black"
            ax.text(j, 4 - i, str(val), ha="center", va="center",
                    fontsize=14, fontweight="bold", color=text_color)

    # Labels
    ax.annotate("Ridge\n(0 upstream)", xy=(0, 4), xytext=(-0.5, 5.3),
                fontsize=10, fontweight="bold", color="#888888", ha="center",
                arrowprops=dict(arrowstyle="->", color="#888888", lw=1.5))
    ax.annotate("Valley\n(24 upstream)", xy=(2, 0), xytext=(2, -1.0),
                fontsize=10, fontweight="bold", color=BLUE, ha="center",
                arrowprops=dict(arrowstyle="->", color=BLUE, lw=1.5))

    ax.set_xlim(-1.2, 5.2)
    ax.set_ylim(-1.5, 6.0)
    ax.set_aspect("equal")
    ax.axis("off")
    ax.set_title("Flow Accumulation Count", fontsize=14, fontweight="bold", color=BLUE, pad=8)

    fig.suptitle("Flow Accumulation — Counting Upstream Cells", fontsize=16,
                 fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L09_flow_accumulation.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_catchment_workflow():
    """Workflow diagram: DEM -> fill -> flow dir -> flow accum -> streams -> pour point -> catchment."""
    fig, ax = plt.subplots(figsize=(12, 3.5))
    ax.set_xlim(0, 14)
    ax.set_ylim(0, 3.5)
    ax.set_aspect("equal")
    ax.axis("off")

    steps = [
        (1.0,  "Raw\nDEM",           "#8B4513"),
        (3.0,  "Fill\nSinks",        "#ffc107"),
        (5.0,  "Flow\nDirection",    TEAL),
        (7.0,  "Flow\nAccumulation", BLUE),
        (9.0,  "Stream\nNetwork",    "#28a745"),
        (11.0, "Pour\nPoint",        RED),
        (13.0, "Catchment\nBoundary", "#6f42c1"),
    ]

    for x, label, color in steps:
        box = FancyBboxPatch((x - 0.8, 0.8), 1.6, 1.6, boxstyle="round,pad=0.12",
                             facecolor=color, edgecolor="white", linewidth=2, alpha=0.9)
        ax.add_patch(box)
        ax.text(x, 1.6, label, ha="center", va="center", fontsize=10,
                fontweight="bold", color="white")

    # Arrows between steps
    for i in range(len(steps) - 1):
        x_start = steps[i][0] + 0.85
        x_end = steps[i + 1][0] - 0.85
        ax.annotate("", xy=(x_end, 1.6), xytext=(x_start, 1.6),
                     arrowprops=dict(arrowstyle="->", color="#666666", lw=2.5))

    ax.text(7, 0.25, "The complete DEM-based hydrological workflow",
            ha="center", fontsize=11, color="#888888", style="italic")

    fig.suptitle("Catchment Delineation Workflow", fontsize=16, fontweight="bold",
                 color=BLUE, y=1.05)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L09_catchment_workflow.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


print("Generating figures...")
fig_sink_filling()
print("  L09_sink_filling.png")
fig_d8_directions()
print("  L09_d8_directions.png")
fig_flow_accumulation()
print("  L09_flow_accumulation.png")
fig_catchment_workflow()
print("  L09_catchment_workflow.png")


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
add_textbox(sl, 0.8, 3.5, 11.5, 1.0, "LECTURE 9", font_size=36, bold=True, color=WHITE)
add_textbox(sl, 0.8, 4.5, 11.5, 0.8, "Hydrological Analysis",
            font_size=24, color=TEAL)
add_textbox(sl, 0.8, 6.2, 11.5, 0.5, "University of Canterbury  |  Te Whare Wānanga o Waitaha",
            font_size=14, color="#667788")
add_notes(sl,
    "Welcome to Lecture 9 — Hydrological Analysis.\n"
    "- This is Week 5, the final week of new content.\n"
    "- We apply raster analysis to trace water flow across landscapes.\n"
    "- The D8 algorithm is the foundation of DEM-based hydrology.\n"
    "- By the end you can delineate catchments and extract stream networks.")


# ── Slide 2: Opening ────────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Think About It", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.2, 11.5, 1.5,
            "\"Water flows downhill — GIS can trace every drop.\"",
            font_size=32, bold=True, color=BLUE, alignment=PP_ALIGN.LEFT)
tf = add_rich_textbox(sl, 0.8, 3.5, 11.5, 3.5)
add_para(tf, "Where does rainwater go when it hits the ground?", font_size=20, color="#555555", bullet=True)
add_para(tf, "Which streams feed a reservoir? How large is the catchment?", font_size=20, color="#555555", bullet=True)
add_para(tf, "If we build on this hillslope, where does stormwater drain?", font_size=20, color="#555555", bullet=True)
add_para(tf, "How does urbanisation change the runoff pattern?", font_size=20, color="#555555", bullet=True)
add_para(tf, "", font_size=12)
add_para(tf, "A DEM + flow algorithms answer all of these questions.", font_size=18, bold=True, color=BLUE)
add_notes(sl,
    "Motivate DEM-based hydrology with real engineering questions.\n"
    "- ASK: if you pour a bucket of water on this hillside, where does it go?\n"
    "- The principle is simple (gravity), but doing it for millions of cells needs an algorithm.\n"
    "- Catchment delineation is fundamental to water resource engineering.\n"
    "- Today we learn the algorithm chain from raw DEM to catchment boundary.")


# ── Slide 3: Why DEM-based Hydrology ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Why DEM-Based Hydrology for Engineering?", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Water engineering starts with understanding the catchment:", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "Flood risk assessment — how much water can a catchment deliver?", font_size=17, color="#555555", bullet=True)
add_para(tf, "Stormwater design — sizing pipes and detention ponds", font_size=17, color="#555555", bullet=True)
add_para(tf, "Dam and reservoir planning — catchment area determines yield", font_size=17, color="#555555", bullet=True)
add_para(tf, "Erosion and sediment modelling — flow paths determine where soil moves", font_size=17, color="#555555", bullet=True)
add_para(tf, "Environmental flows — how much water reaches rivers and wetlands?", font_size=17, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Before GIS: manual catchment delineation on topo maps — hours of work per catchment.", font_size=16, color="#888888")
add_para(tf, "With GIS: automated, reproducible, scalable — thousands of catchments in minutes.", font_size=16, bold=True, color=BLUE)
add_notes(sl,
    "Connect hydrology to engineering practice.\n"
    "- Every water infrastructure project starts with: what is the catchment?\n"
    "- Manual delineation: draw contour-perpendicular lines on paper maps — slow, subjective.\n"
    "- DEM-based: algorithmic, reproducible, can process entire regions.\n"
    "- This is used daily at councils, consultancies, and research organisations.\n"
    "- Canterbury context: Waimakariri, Selwyn, Avon catchments all delineated with GIS.")


# ── Slide 4: Sink Filling (figure) ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "DEM Preprocessing — Sink Filling", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L09_sink_filling.png"), 1.0, 1.0, width=11)
tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.5)
add_para(tf, "Sinks trap water and break flow routing — they must be filled before analysis.", font_size=16, color=DARK)
add_para(tf, "Most sinks are DEM artefacts, not real depressions (but some are — e.g. volcanic craters).", font_size=14, color="#888888")
add_notes(sl,
    "Explain the sink problem with the cross-section figure.\n"
    "- Sinks = local minima where water would pool and stop flowing.\n"
    "- Most sinks are artefacts from DEM interpolation or measurement error.\n"
    "- Filling raises the sink floor to the spill point level.\n"
    "- After filling, water can flow continuously downhill to the outlet.\n"
    "- Some real depressions exist (volcanic craters, karst) — filling removes these too.")


# ── Slide 5: D8 Flow Direction (figure) ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "The D8 Flow Direction Algorithm", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L09_d8_directions.png"), 1.0, 1.0, width=11)
tf = add_rich_textbox(sl, 0.8, 6.0, 11.5, 1.3)
add_para(tf, "Each cell routes all its water to the single steepest downhill neighbour.", font_size=16, color=DARK)
add_para(tf, "8 possible directions encoded as powers of 2 (1, 2, 4, 8, 16, 32, 64, 128).", font_size=14, color="#888888")
add_notes(sl,
    "Walk through both panels of the figure.\n"
    "- Left: the D8 encoding scheme. Center cell X checks 8 neighbours.\n"
    "- Water flows to the steepest descent. Direction encoded as power of 2.\n"
    "- Right: real example with elevation values and flow arrows.\n"
    "- Key simplification: ALL water goes to ONE neighbour (not split).\n"
    "- Limitation: cannot represent divergent flow (ridges, flat areas). D-infinity is an alternative.")


# ── Slide 6: Flow Accumulation (figure) ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Flow Accumulation — Counting Upstream Cells", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L09_flow_accumulation.png"), 1.0, 1.0, width=11)
tf = add_rich_textbox(sl, 0.8, 6.0, 11.5, 1.3)
add_para(tf, "High accumulation = valleys, streams, rivers. Zero = ridges and hilltops.", font_size=16, color=DARK)
add_para(tf, "Stream extraction: apply a threshold (e.g. accumulation > 100 cells = stream).", font_size=14, color="#888888")
add_notes(sl,
    "Walk through the flow accumulation figure.\n"
    "- Left: elevation with flow arrows converging toward the valley.\n"
    "- Right: accumulation count — how many cells drain through each cell.\n"
    "- Ridge cells (corners) have 0 upstream cells.\n"
    "- Valley bottom has 24 — all the water converges there.\n"
    "- To extract streams: pick a threshold (e.g. acc > 100). Cells above = stream.\n"
    "- Threshold choice is subjective — higher = fewer, larger streams.")


# ── Slide 7: Stream Network Extraction ───────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Stream Network Extraction", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "From flow accumulation to stream network:", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1. Compute flow accumulation from flow direction grid", font_size=17, color="#555555", bullet=True)
add_para(tf, "2. Choose an accumulation threshold (e.g. 500, 1000, 5000 cells)", font_size=17, color="#555555", bullet=True)
add_para(tf, "3. Cells above threshold = stream network", font_size=17, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Threshold choice affects network density:", font_size=18, bold=True, color=TEAL)
add_para(tf, "Low threshold (100) = dense network with small tributaries", font_size=16, color="#555555", bullet=True)
add_para(tf, "High threshold (5000) = only major rivers", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "stream_mask = flow_accum > threshold", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "Validate against known river maps (LINZ river centrelines, NZ River Environment Classification).", font_size=15, bold=True, color=BLUE)
add_notes(sl,
    "Stream extraction is a thresholding operation.\n"
    "- The threshold converts continuous accumulation into a binary stream/no-stream.\n"
    "- Low threshold: many small streams (1st order). High threshold: only large rivers.\n"
    "- In practice: compare extracted network against known rivers and adjust.\n"
    "- NZ has the River Environment Classification — good validation data.\n"
    "- The code is simple: stream_mask = flow_accum > threshold.")


# ── Slide 8: LIVE DEMO ───────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0, "LIVE DEMO", font_size=44, bold=True, color=WHITE,
            alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 3.5, 11.5, 0.8, "L09_FlowAccumulation.html",
            font_size=24, color=TEAL, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 4.8, 11.5, 1.2,
            "Adjust the accumulation threshold interactively to see\n"
            "how it controls stream network density and catchment size.",
            font_size=18, color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "DEMO TIME — open L09_FlowAccumulation.html in the browser.\n"
    "- Show the DEM with flow accumulation overlay.\n"
    "- Adjust the threshold slider: low = dense network, high = sparse.\n"
    "- Point out: ridges have 0 accumulation, valleys have thousands.\n"
    "- Click on a pour point to delineate its catchment boundary.\n"
    "- Let students experiment — ~10 minutes if time allows.")


# ── Slide 9: Catchment Delineation ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Catchment Delineation", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Define a pour point (outlet) and trace all cells that drain to it:", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "Pour point: the location where you want to know the upstream area", font_size=17, color="#555555", bullet=True)
add_para(tf, "Examples: dam site, bridge, stream gauge, river confluence", font_size=17, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Algorithm:", font_size=18, bold=True, color=TEAL)
add_para(tf, "1. Place pour point on the stream network (snap to high accumulation cell)", font_size=16, color="#555555", bullet=True)
add_para(tf, "2. Trace upstream: follow flow direction arrows backwards", font_size=16, color="#555555", bullet=True)
add_para(tf, "3. All traced cells = the catchment (watershed)", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Critical step: snap pour point to the stream network.", font_size=16, bold=True, color=RED)
add_para(tf, "If the pour point is off the network by even one cell, you get the wrong catchment.", font_size=15, color="#888888")
add_notes(sl,
    "Catchment delineation is the most important output of DEM-based hydrology.\n"
    "- The pour point must be ON the extracted stream network — snap it!\n"
    "- Algorithm traces upstream: which cells flow TO this point?\n"
    "- Result: a polygon showing all land that drains to your point of interest.\n"
    "- Common error: pour point not snapped — you get a tiny or wrong catchment.\n"
    "- In practice: snap to the nearest high-accumulation cell.")


# ── Slide 10: Complete Workflow (figure) ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "The Complete Hydrological Workflow", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L09_catchment_workflow.png"), 0.5, 1.2, width=12.5)
tf = add_rich_textbox(sl, 0.8, 4.8, 11.5, 2.5)
add_para(tf, "Seven steps from raw DEM to catchment boundary:", font_size=16, color=DARK)
add_para(tf, "Each step depends on the previous — errors propagate forward.", font_size=16, color="#555555")
add_para(tf, "Most common error: skipping sink filling — leads to disconnected drainage.", font_size=16, bold=True, color=RED)
add_notes(sl,
    "Walk through the workflow diagram left to right.\n"
    "- Raw DEM: input data from LINZ or SRTM.\n"
    "- Fill sinks: remove artefacts that trap water.\n"
    "- Flow direction: D8 assigns direction to every cell.\n"
    "- Flow accumulation: count upstream cells.\n"
    "- Stream network: threshold the accumulation.\n"
    "- Pour point: choose your outlet location.\n"
    "- Catchment boundary: trace all upstream cells.\n"
    "- Emphasise: skip any step and downstream results are wrong.")


# ── Slide 11: [AUTHOR placeholder — Canterbury river photo] ───────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Canterbury River Catchments", font_size=28, bold=True, color=BLUE)
add_textbox(sl, 1.5, 1.5, 10.5, 5.0,
            "[AUTHOR: add photo of a Canterbury river catchment — e.g. Waimakariri River\n"
            "from the gorge bridge, or an aerial view of the braided river on the plains.\n\n"
            "Alternatively, a GIS-derived catchment boundary map of the Waimakariri,\n"
            "Selwyn, or Avon catchment showing the stream network derived from DEM.\n\n"
            "Key message: these catchments were delineated using the exact workflow\n"
            "taught in this lecture.]",
            font_size=16, color="#999999", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "This slide should show a real Canterbury catchment.\n"
    "- The Waimakariri is the most dramatic — braided river, Alpine source.\n"
    "- If using a GIS map: show the stream network overlaid on hillshade.\n"
    "- Connect to engineering: Waimakariri flood risk is managed using catchment models.\n"
    "- The same workflow students learned today was used to build these models.")


# ── Slide 12: Land Cover and Imperviousness ──────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Land Cover and Imperviousness", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "How development changes runoff:", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "Natural land (forest, pasture):", font_size=18, bold=True, color="#28a745")
add_para(tf, "Rain infiltrates into soil — slow, attenuated runoff", font_size=16, color="#555555", bullet=True)
add_para(tf, "Runoff coefficient ~0.1-0.3 (10-30% of rain becomes runoff)", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Developed land (roads, roofs, concrete):", font_size=18, bold=True, color=RED)
add_para(tf, "Rain runs off quickly — fast, intense peaks", font_size=16, color="#555555", bullet=True)
add_para(tf, "Runoff coefficient ~0.7-0.95 (70-95% of rain becomes runoff)", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "GIS overlay: land cover raster + catchment boundary = impervious fraction.", font_size=16, bold=True, color=BLUE)
add_para(tf, "This drives stormwater design, flood modelling, and consent requirements.", font_size=15, color="#888888")
add_notes(sl,
    "Connect land cover to hydrology.\n"
    "- Imperviousness is the key parameter linking land use to runoff.\n"
    "- Natural: rain soaks in, slow response, low peaks.\n"
    "- Urban: rain runs off immediately, fast response, high peaks.\n"
    "- GIS makes this quantifiable: overlay land cover with catchment to get % impervious.\n"
    "- Canterbury example: Christchurch stormwater design uses impervious fraction per subcatchment.")


# ── Slide 13: Combining Hydrology with Land Use ─────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Combining Hydrology with Land Use", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Overlay analysis — the integration step:", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "Catchment boundary (from DEM) + Land use (from satellite/council data)", font_size=17, color="#555555", bullet=True)
add_para(tf, "= Runoff characteristics for each subcatchment", font_size=17, bold=True, color=TEAL, bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Practical applications:", font_size=18, bold=True, color=TEAL)
add_para(tf, "Stormwater modelling: estimate peak flows from subcatchment properties", font_size=16, color="#555555", bullet=True)
add_para(tf, "Water quality: which land uses contribute pollutants to which streams?", font_size=16, color="#555555", bullet=True)
add_para(tf, "Development impact: how does rezoning change runoff in this catchment?", font_size=16, color="#555555", bullet=True)
add_para(tf, "Ecological assessment: how much native habitat remains in each catchment?", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "This is where vector analysis (land use polygons) meets raster analysis (DEM-based hydrology).", font_size=15, bold=True, color=BLUE)
add_notes(sl,
    "This slide connects hydrology back to the vector-raster integration theme.\n"
    "- Catchment = raster-derived (DEM workflow). Land use = vector (council zoning maps).\n"
    "- Overlay them to get: what land uses exist within each catchment?\n"
    "- This drives stormwater modelling, water quality assessment, development planning.\n"
    "- Canterbury example: ECan uses this approach for water consent decisions.")


# ── Slide 14: Stormwater and Flood Management ───────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Stormwater and Flood Management with GIS", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "GIS enables the complete stormwater/flood assessment pipeline:", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1. Delineate catchments from DEM", font_size=17, color="#555555", bullet=True)
add_para(tf, "2. Quantify land use and imperviousness per subcatchment", font_size=17, color="#555555", bullet=True)
add_para(tf, "3. Estimate peak flows using the Rational Method: Q = C × I × A", font_size=17, color="#555555", bullet=True)
add_para(tf, "     C = runoff coefficient (from land use)", font_size=15, color="#888888")
add_para(tf, "     I = rainfall intensity (from HIRDS/NIWA)", font_size=15, color="#888888")
add_para(tf, "     A = catchment area (from DEM)", font_size=15, color="#888888")
add_para(tf, "4. Map flood extents: where does water_level > ground_level?", font_size=17, color="#555555", bullet=True)
add_para(tf, "5. Assess exposure: overlay flood extent with buildings, roads, infrastructure", font_size=17, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Every parameter in Q = CIA comes from GIS analysis.", font_size=16, bold=True, color=BLUE)
add_notes(sl,
    "Connect DEM hydrology to the Rational Method — Q = CIA.\n"
    "- C from land use overlay (impervious fraction).\n"
    "- I from NIWA HIRDS (High Intensity Rainfall Design System).\n"
    "- A from catchment delineation.\n"
    "- All three parameters are derived or supported by GIS.\n"
    "- Flood mapping: compare water level to DEM — cells below water level = flooded.")


# ── Slide 15: Climate Change Adaptation ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Climate Change Adaptation", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Changing rainfall, changing catchment response:", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "More intense rainfall events — higher peak flows for the same catchment", font_size=17, color="#555555", bullet=True)
add_para(tf, "Changed seasonal patterns — drought vs flood extremes", font_size=17, color="#555555", bullet=True)
add_para(tf, "Sea level rise — coastal catchments face backwater effects", font_size=17, color="#555555", bullet=True)
add_para(tf, "Land use change — development increases imperviousness over time", font_size=17, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "GIS enables scenario modelling:", font_size=18, bold=True, color=TEAL)
add_para(tf, "Same catchment + different rainfall = future flood extent", font_size=16, color="#555555", bullet=True)
add_para(tf, "Same rainfall + different land use = impact of development", font_size=16, color="#555555", bullet=True)
add_para(tf, "Combine both = compound risk assessment", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Canterbury: MfE climate projections suggest 10-20% more intense design rainfall by 2090.", font_size=15, bold=True, color=RED)
add_notes(sl,
    "Connect DEM hydrology to climate adaptation.\n"
    "- The catchment doesn't change, but the rainfall inputs do.\n"
    "- GIS scenario modelling: re-run with updated rainfall intensities.\n"
    "- Also model land use change: what if this farm becomes a subdivision?\n"
    "- Canterbury: MfE projects 10-20% increase in design rainfall intensity.\n"
    "- This means existing infrastructure may be undersized for future conditions.")


# ── Slide 16: Elevation Transects ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Elevation Transects Along Flow Paths", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Extract elevation profiles along stream channels:", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1. Extract the stream network from flow accumulation", font_size=17, color="#555555", bullet=True)
add_para(tf, "2. Trace a flow path from source to outlet", font_size=17, color="#555555", bullet=True)
add_para(tf, "3. Sample DEM elevation along the path", font_size=17, color="#555555", bullet=True)
add_para(tf, "4. Plot: distance (x) vs elevation (y) = longitudinal profile", font_size=17, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Applications:", font_size=18, bold=True, color=TEAL)
add_para(tf, "Identify knickpoints (sudden drops) — waterfalls, erosion points", font_size=16, color="#555555", bullet=True)
add_para(tf, "Compute stream gradient for hydraulic design", font_size=16, color="#555555", bullet=True)
add_para(tf, "Compare natural vs modified channels", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "A longitudinal profile tells the story of how a river drops from mountains to sea.", font_size=15, bold=True, color=BLUE)
add_notes(sl,
    "Elevation transects extract a 1D profile from a 2D DEM.\n"
    "- Trace the flow path downstream from a source cell.\n"
    "- At each cell, record the distance-from-source and the DEM elevation.\n"
    "- Plot as a cross-section: distance vs elevation.\n"
    "- Knickpoints: sudden drops in the profile — often waterfalls or geological contacts.\n"
    "- Stream gradient: slope of the profile — needed for hydraulic calculations.")


# ── Slide 17: Common Errors ──────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Common Errors in DEM-Based Hydrology", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Unfilled sinks = impossible drainage patterns:", font_size=18, bold=True, color=RED)
add_para(tf, "Water pools in artefact depressions and never reaches the outlet", font_size=16, color="#555555", bullet=True)
add_para(tf, "Disconnected stream networks — 'streams' that start and stop randomly", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Pour point not snapped to network:", font_size=18, bold=True, color=RED)
add_para(tf, "Off by 1 cell = completely wrong catchment (or a tiny catchment)", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Wrong CRS or resolution mismatch:", font_size=18, bold=True, color=RED)
add_para(tf, "DEM in lat/lon (degrees) instead of metres — slope calculations are wrong", font_size=16, color="#555555", bullet=True)
add_para(tf, "Mixing 1m DEM with 30m DEM — misaligned flow paths", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Prevention: always fill sinks, always snap pour points, always check CRS.", font_size=16, bold=True, color=BLUE)
add_notes(sl,
    "Highlight the three most common errors — these appear in the exam.\n"
    "- Unfilled sinks: the most common and most impactful error. Always fill first.\n"
    "- Pour point snapping: must be on the stream network, not just 'near' it.\n"
    "- CRS issues: slope in degrees (lat/lon) is meaningless — must use projected CRS.\n"
    "- The discussion question will probe understanding of these errors.")


# ── Slide 18: Key Concepts ────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "KEY CONCEPTS", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Today's Takeaways", font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 4.5)
add_para(tf, "1.  DEMs must be preprocessed (sinks filled) before hydrological analysis", font_size=20, color=DARK)
add_para(tf, "2.  D8 routes each cell's water to the steepest downhill neighbour", font_size=20, color=DARK)
add_para(tf, "3.  Flow accumulation counts upstream cells — high values = streams", font_size=20, color=DARK)
add_para(tf, "4.  Catchment delineation traces all cells draining to a pour point", font_size=20, color=DARK)
add_para(tf, "5.  Land cover overlay converts catchment hydrology to runoff estimates", font_size=20, color=DARK)
add_notes(sl,
    "Recap the five key concepts.\n"
    "- These map to exam question 5 (Week 5 hydrology content).\n"
    "- Concept 1 (sink filling) is the prerequisite for everything else.\n"
    "- Concept 3 (flow accumulation + threshold) is the key algorithmic idea.\n"
    "- Concept 4 (catchment delineation) is the most practically important output.")


# ── Slide 19: Discussion ──────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Discussion", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.5, 11.5, 1.5,
            "\"A catchment boundary runs through a gully —\n"
            "what went wrong?\"",
            font_size=24, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 3.8, 11.5, 3.5)
add_para(tf, "Think about the workflow:", font_size=18, color="#555555")
add_para(tf, "Could there be unfilled sinks in the DEM?", font_size=16, color="#888888", bullet=True)
add_para(tf, "Was the pour point snapped to the stream network?", font_size=16, color="#888888", bullet=True)
add_para(tf, "Is the DEM resolution fine enough to resolve the gully?", font_size=16, color="#888888", bullet=True)
add_para(tf, "Could the CRS be wrong (lat/lon instead of metres)?", font_size=16, color="#888888", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "A catchment boundary should follow ridges, never gullies — if it crosses a valley,\n"
             "the flow routing is broken.", font_size=16, bold=True, color=RED)
add_notes(sl,
    "Diagnostic question — students must reason about what causes bad catchments.\n"
    "- A real catchment boundary follows ridges and divides — never gullies.\n"
    "- If it runs through a gully, the flow direction grid is wrong.\n"
    "- Most likely cause: unfilled sinks creating false drainage barriers.\n"
    "- Also possible: pour point not snapped, or DEM too coarse for the terrain.\n"
    "- This type of diagnostic reasoning appears on the exam.")


# ── Slide 20: Next Up ────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.5, 11.5, 1.0, "Next Up", font_size=20, color="#aabbc8",
            alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 2.5, 11.5, 1.0, "Lecture 10: Risk Assessment & Multi-Criteria Evaluation",
            font_size=28, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 4.0, 11.5, 1.0,
            "Hazard-Exposure-Vulnerability framework  |  MCE for site selection\n"
            "Weighted scoring  |  Sensitivity analysis  |  GeoAI futures",
            font_size=20, color=TEAL, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 5.5, 11.5, 0.5,
            "Lecture 10 + exam preparation in Week 5",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Preview: Lecture 10 is the final lecture — risk assessment and MCE.\n"
    "- Brings together everything: vector analysis, raster analysis, overlay.\n"
    "- Risk = Hazard x Exposure x Vulnerability — GIS integrates all three.\n"
    "- MCE: multi-criteria evaluation for site selection — weighted scoring.\n"
    "- After Lecture 10: exam preparation with study tool, practice questions.")


# Save
pptx_path = os.path.join("Lectures", "Lecture09_HydrologicalAnalysis.pptx")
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

h = doc.add_heading("Lecture 9 — Hydrological Analysis", level=1)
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
    ("Demo", "L09_FlowAccumulation.html"),
    ("Week", "5 of 5"),
    ("Prerequisite", "Lecture 8 (raster analysis, map algebra, terrain products). Students should be comfortable with raster concepts."),
]
for label, value in meta:
    p = doc.add_paragraph()
    run = p.add_run(f"{label}: ")
    run.bold = True
    p.add_run(value)

doc.add_paragraph("")

notes = [
    ("Slide 1: Title",
     "Welcome to Lecture 9 — Hydrological Analysis. This is Week 5, the final week of new content. "
     "We apply raster analysis techniques from Lecture 8 to trace water flow across landscapes. "
     "The D8 algorithm is the foundation of DEM-based hydrology, and by the end students can "
     "delineate catchments and extract stream networks."),

    ("Slide 2: Opening — water flows downhill",
     "Ask students: if you pour a bucket of water on this hillside, where does it go? The principle is "
     "simple (gravity), but tracing flow for millions of cells requires an algorithm. Catchment "
     "delineation is fundamental to water resource engineering."),

    ("Slide 3: Why DEM-based hydrology",
     "Connect to engineering practice. Every water infrastructure project starts with: what is the "
     "catchment? Manual delineation on topo maps takes hours per catchment. DEM-based: algorithmic, "
     "reproducible, scalable — thousands of catchments in minutes. Used daily at councils and consultancies."),

    ("Slide 4: Sink Filling",
     "Explain the sink problem using the cross-section figure. Sinks = local minima where water pools. "
     "Most are DEM artefacts. Filling raises the sink floor to the spill point level. After filling, "
     "water flows continuously downhill. Some real depressions (volcanic craters, karst) are also filled."),

    ("Slide 5: D8 Flow Direction",
     "Walk through both panels. Left: D8 encoding — 8 directions as powers of 2. Right: elevation grid "
     "with flow arrows. Key simplification: ALL water goes to ONE neighbour. Limitation: cannot represent "
     "divergent flow. D-infinity is an alternative but not covered in this course."),

    ("Slide 6: Flow Accumulation",
     "Walk through the figure. Ridge cells have 0 upstream cells. Valley bottom accumulates all flow. "
     "Stream extraction: threshold the accumulation (e.g. acc > 100 = stream). Higher threshold = "
     "fewer, larger streams. The threshold choice is subjective."),

    ("Slide 7: Stream Network Extraction",
     "The threshold converts continuous accumulation to binary stream/no-stream. Low threshold = many "
     "small tributaries. High threshold = only major rivers. Validate against known data (LINZ rivers, "
     "NZ River Environment Classification)."),

    ("Slide 8: LIVE DEMO — Flow Accumulation",
     "Open L09_FlowAccumulation.html. Show DEM with flow accumulation overlay. Adjust threshold slider: "
     "low = dense network, high = sparse. Click pour points to delineate catchments. Let students "
     "experiment for ~10 minutes."),

    ("Slide 9: Catchment Delineation",
     "The most important output. Pour point must be ON the stream network — snap it! Algorithm traces "
     "upstream: which cells flow to this point? Common error: pour point off network = wrong catchment."),

    ("Slide 10: Complete Workflow",
     "Walk through the 7-step workflow diagram. Each step depends on the previous. Most common error: "
     "skipping sink filling leads to disconnected drainage. Emphasise: errors propagate forward."),

    ("Slide 11: Canterbury River Catchments",
     "Author placeholder: add photo or GIS map of a Canterbury catchment. Waimakariri is the most "
     "dramatic. Connect to engineering: flood risk management uses catchment models built with this workflow."),

    ("Slide 12: Land Cover and Imperviousness",
     "Natural land: rain infiltrates, slow runoff (coefficient 0.1-0.3). Developed land: rain runs off "
     "quickly, intense peaks (coefficient 0.7-0.95). GIS overlay: land cover + catchment = impervious "
     "fraction. This drives stormwater design and consent requirements."),

    ("Slide 13: Combining Hydrology with Land Use",
     "Overlay analysis: catchment boundary (raster-derived) + land use (vector). Results: runoff "
     "characteristics per subcatchment. Applications: stormwater modelling, water quality, development "
     "impact assessment. This is where vector meets raster."),

    ("Slide 14: Stormwater and Flood Management",
     "Connect to Rational Method: Q = CIA. C from land use, I from NIWA HIRDS, A from catchment "
     "delineation. All three parameters come from or are supported by GIS. Flood mapping: compare "
     "water level to DEM."),

    ("Slide 15: Climate Change Adaptation",
     "Changing rainfall changes catchment response. GIS enables scenario modelling: same catchment "
     "with different rainfall = future flood extent. Canterbury: MfE projects 10-20% increase in "
     "design rainfall intensity by 2090."),

    ("Slide 16: Elevation Transects",
     "Extract longitudinal profiles along flow paths. Plot distance vs elevation. Identify knickpoints, "
     "compute stream gradient. Applications: hydraulic design, channel comparison."),

    ("Slide 17: Common Errors",
     "Three key errors: (1) unfilled sinks create disconnected drainage, (2) unsnapped pour points "
     "give wrong catchments, (3) wrong CRS makes calculations meaningless. Prevention: always fill, "
     "always snap, always check CRS."),

    ("Slide 18: Key Concepts",
     "Five takeaways: (1) sink filling is prerequisite, (2) D8 routes to steepest neighbour, "
     "(3) flow accumulation counts upstream cells, (4) catchment delineation traces to pour point, "
     "(5) land cover overlay estimates runoff. These map to exam question 5."),

    ("Slide 19: Discussion — Catchment through a gully",
     "Diagnostic question. A catchment boundary should follow ridges, not gullies. If it crosses a "
     "valley, flow routing is broken. Most likely: unfilled sinks. Also possible: unsnapped pour point "
     "or DEM too coarse. This type of reasoning appears on the exam."),

    ("Slide 20: Next Up — Lecture 10",
     "Preview: risk assessment and MCE — the final lecture. Brings together vector, raster, and overlay "
     "analysis. After Lecture 10: exam preparation with study tool and practice questions."),
]

for slide_title, note in notes:
    h = doc.add_heading(slide_title, level=2)
    for run in h.runs:
        run.font.color.rgb = DocRGB(15, 52, 96)
        run.font.size = DocPt(13)
    doc.add_paragraph(note)
    doc.add_paragraph("")

notes_path = os.path.join("Lectures", "notes", "Lecture09_Notes.docx")
doc.save(notes_path)
print(f"Saved: {notes_path}")
print("\nDone! Lecture 09 complete.")
