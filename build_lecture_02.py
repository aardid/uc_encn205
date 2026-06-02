"""
Build Lecture 02: Data Quality, Ethics & Professional Practice

Generates:
  - Figures as PNG in Lectures/figures/L02_*.png
  - PowerPoint: Lectures/Lecture02_DataQualityEthics.pptx (20 slides)
  - Lecture notes: Lectures/notes/Lecture02_Notes.docx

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
GISC_IMG = os.path.join("GISC101", "extracted_images")
os.makedirs(FIG_DIR, exist_ok=True)
os.makedirs(os.path.join("Lectures", "notes"), exist_ok=True)


# ════════════════════════════════════════════════════════════════════════════
# PART 1: GENERATE FIGURES
# ════════════════════════════════════════════════════════════════════════════

def fig_data_quality_dimensions():
    """Diagram showing 5 dimensions of spatial data quality."""
    fig, ax = plt.subplots(figsize=(10, 6))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 8)
    ax.axis("off")

    # Central hub
    hub_x, hub_y = 5, 4
    hub = FancyBboxPatch((hub_x - 1.2, hub_y - 0.5), 2.4, 1.0,
                         boxstyle="round,pad=0.15", facecolor=BLUE, edgecolor="white",
                         linewidth=2, alpha=0.95)
    ax.add_patch(hub)
    ax.text(hub_x, hub_y, "Data Quality", ha="center", va="center",
            fontsize=14, fontweight="bold", color="white")

    # Five dimensions around the hub
    dimensions = [
        (2.0, 6.5, "Positional\nAccuracy", TEAL,
         "How close are coordinates\nto the true location?"),
        (8.0, 6.5, "Attribute\nAccuracy", RED,
         "Are the non-spatial values\ncorrect? (e.g., pipe material)"),
        (0.8, 2.5, "Completeness", "#28a745",
         "Are all features and\nattributes present?"),
        (9.2, 2.5, "Temporal\nCurrency", "#ffc107",
         "When was the data\ncollected or updated?"),
        (5.0, 0.8, "Lineage", "#6f42c1",
         "Where did this data\ncome from? What processing?"),
    ]

    for dx, dy, label, color, desc in dimensions:
        box = FancyBboxPatch((dx - 1.1, dy - 0.45), 2.2, 0.9,
                             boxstyle="round,pad=0.1", facecolor=color, edgecolor="white",
                             linewidth=2, alpha=0.9)
        ax.add_patch(box)
        ax.text(dx, dy, label, ha="center", va="center", fontsize=10,
                fontweight="bold", color="white")
        ax.text(dx, dy - 0.85, desc, ha="center", va="top", fontsize=8,
                color="#555555", style="italic")

        # Arrow from hub to dimension
        ax.annotate("", xy=(dx, dy - 0.45), xytext=(hub_x, hub_y + 0.5),
                     arrowprops=dict(arrowstyle="->", color="#aaaaaa", lw=1.5,
                                     connectionstyle="arc3,rad=0.15"))

    ax.set_title("Five Dimensions of Spatial Data Quality", fontsize=15,
                 fontweight="bold", color=BLUE, pad=10)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L02_data_quality_dimensions.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_error_propagation():
    """Show how errors compound through overlay operations."""
    fig, axes = plt.subplots(1, 4, figsize=(12, 3.5))

    np.random.seed(42)

    # Layer A: slightly wrong polygon
    ax = axes[0]
    true_x = [2, 8, 8, 2, 2]
    true_y = [2, 2, 8, 8, 2]
    err_x = [2.3, 7.6, 8.2, 1.8, 2.3]
    err_y = [2.4, 1.7, 8.3, 7.8, 2.4]
    ax.fill(true_x, true_y, alpha=0.2, color=TEAL, label="True boundary")
    ax.plot(true_x, true_y, '--', color=TEAL, linewidth=1.5)
    ax.fill(err_x, err_y, alpha=0.4, color=TEAL, label="Recorded (with error)")
    ax.plot(err_x, err_y, color=TEAL, linewidth=2)
    ax.set_title("Layer A\n(Zone Boundary)", fontsize=11, fontweight="bold", color=BLUE)
    ax.legend(fontsize=7, loc="lower center")

    # Layer B: slightly wrong polygon
    ax = axes[1]
    true_x2 = [3, 9, 9, 3, 3]
    true_y2 = [1, 1, 7, 7, 1]
    err_x2 = [3.4, 8.7, 9.3, 2.8, 3.4]
    err_y2 = [0.7, 1.3, 7.2, 6.6, 0.7]
    ax.fill(true_x2, true_y2, alpha=0.2, color=RED, label="True boundary")
    ax.plot(true_x2, true_y2, '--', color=RED, linewidth=1.5)
    ax.fill(err_x2, err_y2, alpha=0.4, color=RED, label="Recorded (with error)")
    ax.plot(err_x2, err_y2, color=RED, linewidth=2)
    ax.set_title("Layer B\n(Flood Zone)", fontsize=11, fontweight="bold", color=BLUE)
    ax.legend(fontsize=7, loc="lower center")

    # True overlay
    ax = axes[2]
    from matplotlib.patches import Polygon as MplPoly
    true_overlap = MplPoly([(3, 2), (8, 2), (8, 7), (3, 7)], alpha=0.5,
                           facecolor="#28a745", edgecolor="#155724", linewidth=2)
    ax.add_patch(true_overlap)
    ax.set_title("True Overlap", fontsize=11, fontweight="bold", color="#28a745")
    ax.text(5.5, 4.5, "Area = 25.0", ha="center", va="center", fontsize=10,
            fontweight="bold", color="#155724")

    # Recorded overlay (with compounded error)
    ax = axes[3]
    err_overlap = MplPoly([(3.4, 2.4), (7.6, 1.7), (8.2, 7.2), (2.8, 6.6)], alpha=0.5,
                          facecolor="#ffc107", edgecolor="#856404", linewidth=2)
    ax.add_patch(err_overlap)
    ax.set_title("Recorded Overlap\n(Compounded Error)", fontsize=11, fontweight="bold", color="#856404")
    ax.text(5.5, 4.5, "Area = 22.8", ha="center", va="center", fontsize=10,
            fontweight="bold", color="#856404")
    ax.text(5.5, 3.2, "Error: -8.8%", ha="center", va="center", fontsize=9,
            color=RED, fontweight="bold")

    for ax in axes:
        ax.set_xlim(0, 10)
        ax.set_ylim(0, 10)
        ax.set_aspect("equal")
        ax.set_xticks([])
        ax.set_yticks([])
        for spine in ax.spines.values():
            spine.set_color("#cccccc")

    # Arrows between panels
    for i in range(3):
        fig.text(0.24 + i * 0.25, 0.5, "→", fontsize=24, ha="center", va="center",
                 color="#888888", fontweight="bold")

    fig.suptitle("Error Propagation Through Spatial Overlay", fontsize=14,
                 fontweight="bold", color=BLUE, y=1.05)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L02_error_propagation.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_maup():
    """Same data aggregated to different zone boundaries giving different patterns."""
    fig, axes = plt.subplots(1, 3, figsize=(12, 4))

    np.random.seed(123)
    # Raw point data — 200 random points with values
    n = 200
    px = np.random.uniform(0, 10, n)
    py = np.random.uniform(0, 10, n)
    values = np.random.normal(50, 15, n) + 20 * np.sin(px * 0.5) + 10 * np.cos(py * 0.7)

    # Panel 1: Raw points
    ax = axes[0]
    sc = ax.scatter(px, py, c=values, cmap="RdYlGn", s=20, alpha=0.7,
                    edgecolors="none", vmin=20, vmax=80)
    ax.set_title("Raw Point Data", fontsize=13, fontweight="bold", color=BLUE)
    ax.text(5, -0.8, "Individual observations\n(n=200)", ha="center", fontsize=9, color="#555555")

    # Panel 2: Small zones (5x5 grid)
    ax = axes[1]
    grid_n = 5
    zone_means_small = np.zeros((grid_n, grid_n))
    for i in range(grid_n):
        for j in range(grid_n):
            mask = ((px >= i * 2) & (px < (i + 1) * 2) &
                    (py >= j * 2) & (py < (j + 1) * 2))
            if mask.sum() > 0:
                zone_means_small[j, i] = values[mask].mean()
            else:
                zone_means_small[j, i] = 50
    im = ax.imshow(zone_means_small, cmap="RdYlGn", aspect="equal",
                   extent=[0, 10, 0, 10], origin="lower", vmin=20, vmax=80,
                   interpolation="nearest")
    # Grid lines for zones
    for k in range(1, grid_n):
        ax.axhline(y=k * 2, color="white", linewidth=1.5)
        ax.axvline(x=k * 2, color="white", linewidth=1.5)
    # Add mean values as text
    for i in range(grid_n):
        for j in range(grid_n):
            ax.text(i * 2 + 1, j * 2 + 1, f"{zone_means_small[j, i]:.0f}",
                    ha="center", va="center", fontsize=9, fontweight="bold", color="black")
    ax.set_title("Small Zones (5×5)", fontsize=13, fontweight="bold", color=BLUE)
    ax.text(5, -0.8, "Pattern: gradient visible\nacross the area", ha="center", fontsize=9, color="#555555")

    # Panel 3: Large zones (2x2 grid)
    ax = axes[2]
    grid_n2 = 2
    zone_means_large = np.zeros((grid_n2, grid_n2))
    for i in range(grid_n2):
        for j in range(grid_n2):
            mask = ((px >= i * 5) & (px < (i + 1) * 5) &
                    (py >= j * 5) & (py < (j + 1) * 5))
            if mask.sum() > 0:
                zone_means_large[j, i] = values[mask].mean()
            else:
                zone_means_large[j, i] = 50
    im2 = ax.imshow(zone_means_large, cmap="RdYlGn", aspect="equal",
                    extent=[0, 10, 0, 10], origin="lower", vmin=20, vmax=80,
                    interpolation="nearest")
    ax.axhline(y=5, color="white", linewidth=2)
    ax.axvline(x=5, color="white", linewidth=2)
    for i in range(grid_n2):
        for j in range(grid_n2):
            ax.text(i * 5 + 2.5, j * 5 + 2.5, f"{zone_means_large[j, i]:.0f}",
                    ha="center", va="center", fontsize=14, fontweight="bold", color="black")
    ax.set_title("Large Zones (2×2)", fontsize=13, fontweight="bold", color=BLUE)
    ax.text(5, -0.8, "Pattern: gradient hidden\nby large aggregation", ha="center", fontsize=9, color="#555555")

    for ax in axes:
        ax.set_xlim(0, 10)
        ax.set_ylim(0, 10)
        ax.set_aspect("equal")
        ax.set_xticks([])
        ax.set_yticks([])

    fig.suptitle("Modifiable Areal Unit Problem (MAUP)", fontsize=15,
                 fontweight="bold", color=BLUE, y=1.05)
    fig.text(0.5, -0.05, "Same data, different zone boundaries → different spatial patterns and conclusions",
             ha="center", fontsize=11, color=RED, fontweight="bold")
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L02_maup.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_ecological_fallacy():
    """Scatter plot showing individual variation hidden by area-level averages."""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11, 5))

    np.random.seed(77)
    n_areas = 5
    n_per_area = 30
    colors_list = [TEAL, RED, "#28a745", "#ffc107", "#6f42c1"]
    area_names = ["Area A", "Area B", "Area C", "Area D", "Area E"]

    all_x, all_y, all_c = [], [], []
    area_means_x, area_means_y = [], []

    for k in range(n_areas):
        base_x = 30 + k * 12 + np.random.uniform(-3, 3)
        base_y = 20 + k * 10 + np.random.uniform(-5, 5)
        # Individual data — weak or no positive correlation within areas
        ix = np.random.normal(base_x, 8, n_per_area)
        iy = base_y - 0.3 * (ix - base_x) + np.random.normal(0, 6, n_per_area)
        all_x.extend(ix)
        all_y.extend(iy)
        all_c.extend([colors_list[k]] * n_per_area)
        area_means_x.append(np.mean(ix))
        area_means_y.append(np.mean(iy))

    all_x = np.array(all_x)
    all_y = np.array(all_y)

    # Panel 1: Individual data
    ax1.scatter(all_x, all_y, c=all_c, s=30, alpha=0.5, edgecolors="none")
    # Add area means as big markers
    for k in range(n_areas):
        ax1.scatter(area_means_x[k], area_means_y[k], c=colors_list[k], s=200,
                    edgecolors="black", linewidths=2, marker="D", zorder=10,
                    label=area_names[k])
    ax1.set_xlabel("Income (individual)", fontsize=11)
    ax1.set_ylabel("Health Score (individual)", fontsize=11)
    ax1.set_title("Individual-Level Data", fontsize=13, fontweight="bold", color=BLUE)
    ax1.legend(fontsize=8, loc="upper left")
    ax1.text(0.5, -0.12, "Within each area: weak/negative relationship",
             transform=ax1.transAxes, ha="center", fontsize=10, color="#555555",
             style="italic")

    # Panel 2: Area-level averages only
    for k in range(n_areas):
        ax2.scatter(area_means_x[k], area_means_y[k], c=colors_list[k], s=300,
                    edgecolors="black", linewidths=2, marker="D", zorder=10,
                    label=area_names[k])
    # Fit and draw trend line through area means
    z = np.polyfit(area_means_x, area_means_y, 1)
    trend_x = np.linspace(min(area_means_x) - 5, max(area_means_x) + 5, 100)
    trend_y = np.polyval(z, trend_x)
    ax2.plot(trend_x, trend_y, '--', color=RED, linewidth=2.5, label="Trend (area means)")
    ax2.set_xlabel("Mean Income (area)", fontsize=11)
    ax2.set_ylabel("Mean Health Score (area)", fontsize=11)
    ax2.set_title("Area-Level Averages Only", fontsize=13, fontweight="bold", color=BLUE)
    ax2.legend(fontsize=8, loc="upper left")
    ax2.text(0.5, -0.12, "Between areas: strong positive relationship!",
             transform=ax2.transAxes, ha="center", fontsize=10, color=RED,
             fontweight="bold")

    fig.suptitle("Ecological Fallacy — Area Trends Can Mislead About Individuals",
                 fontsize=14, fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L02_ecological_fallacy.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


print("Generating figures...")
fig_data_quality_dimensions()
print("  L02_data_quality_dimensions.png")
fig_error_propagation()
print("  L02_error_propagation.png")
fig_maup()
print("  L02_maup.png")
fig_ecological_fallacy()
print("  L02_ecological_fallacy.png")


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
add_textbox(sl, 0.8, 3.5, 11.5, 1.0, "LECTURE 2", font_size=36, bold=True, color=WHITE)
add_textbox(sl, 0.8, 4.5, 11.5, 0.8, "Data Quality, Ethics & Professional Practice",
            font_size=24, color=TEAL)
add_textbox(sl, 0.8, 6.2, 11.5, 0.5, "University of Canterbury  |  Te Whare Wānanga o Waitaha",
            font_size=14, color="#667788")
add_notes(sl,
    "Welcome back. Lecture 2 follows directly from the GIS introduction.\n"
    "- Today's theme: the quality of your data determines the quality of your decisions.\n"
    "- We also cover ethics and professional practice — not optional extras.\n"
    "- This lecture has fewer figures and more discussion — engage the class.")


# ── Slide 2: Opening ────────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Think About It", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.2, 11.5, 1.5,
            "\"Engineers make decisions, not just maps.\"",
            font_size=32, bold=True, color=BLUE, alignment=PP_ALIGN.LEFT)
tf = add_rich_textbox(sl, 0.8, 3.2, 11.5, 3.5)
add_para(tf, "The quality of your decision depends entirely on the quality of your data.", font_size=20, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "What happens when the GPS coordinates are 5 metres off?", font_size=18, color="#555555", bullet=True)
add_para(tf, "What happens when a pipe is recorded as concrete but is actually asbestos?", font_size=18, color="#555555", bullet=True)
add_para(tf, "What happens when the flood zone boundary was mapped 15 years ago?", font_size=18, color="#555555", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "Today: how to assess, communicate, and work ethically with spatial data.", font_size=18, bold=True, color=BLUE)
add_notes(sl,
    "Open with this framing: data quality is an engineering problem, not a GIS problem.\n"
    "- ASK the class: 'Has anyone used data that turned out to be wrong?'\n"
    "- The three examples are all real NZ scenarios.\n"
    "- GPS errors in Christchurch post-earthquake surveys.\n"
    "- Asbestos pipe mis-classification is a real council headache.")


# ── Slide 3: The 5 Dimensions of Spatial Data Quality ──────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "The Five Dimensions of Spatial Data Quality",
            font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L02_data_quality_dimensions.png"), 1.5, 0.9, width=10)
add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "Every spatial dataset should be assessed across all five dimensions before use.",
            font_size=14, color="#666666")
add_notes(sl,
    "Walk through the five dimensions using the figure.\n"
    "- Positional accuracy: 'Are the coordinates where the feature really is?'\n"
    "- Attribute accuracy: 'Are the recorded values correct?'\n"
    "- Completeness: 'Is anything missing — features or attributes?'\n"
    "- Temporal currency: 'When was this data collected?'\n"
    "- Lineage: 'Who collected it, how, and what processing was applied?'")


# ── Slide 4: Positional Accuracy ───────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Positional Accuracy",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.0)
add_para(tf, "How close are recorded coordinates to the true location?", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "Consumer GPS: ±3–5 m typical", font_size=16, color="#555555", bullet=True)
add_para(tf, "Survey-grade GNSS: ±1–2 cm", font_size=16, color="#555555", bullet=True)
add_para(tf, "Digitised from aerial imagery: depends on resolution", font_size=16, color="#555555", bullet=True)
add_para(tf, "Historical maps: may be ±10–50 m", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "For pipe location: 5 m error could mean digging in the wrong place.",
         font_size=16, bold=True, color=RED)
add_para(tf, "For regional planning: 5 m error is negligible.",
         font_size=16, bold=True, color="#28a745")
# Placeholder for photo
add_textbox(sl, 7.0, 1.4, 5.5, 4.5,
            "[AUTHOR: add photo of GPS surveying equipment\n"
            "— e.g. surveyor using RTK GNSS in the field,\n"
            "or a comparison of consumer vs survey-grade GPS]",
            font_size=14, color="#999999", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Make the point that accuracy is RELATIVE to need.\n"
    "- Consumer GPS: fine for driving directions, not for pipe location.\n"
    "- Survey-grade GNSS: expensive but precise — used for cadastral surveys.\n"
    "- Historical maps can be very inaccurate when georeferenced.\n"
    "- Real example: Christchurch pipe networks have mixed positional quality.")


# ── Slide 5: Attribute Accuracy & Completeness ────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Attribute Accuracy & Completeness",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 5.8, 5.0)
add_para(tf, "Attribute Accuracy", font_size=20, bold=True, color=TEAL)
add_para(tf, "Are the non-spatial values correct?", font_size=16, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Pipe recorded as 'concrete' but is actually 'asbestos cement'", font_size=15, color="#555555", bullet=True)
add_para(tf, "Building height entered as 3.5 m instead of 35 m (decimal error)", font_size=15, color="#555555", bullet=True)
add_para(tf, "Land use class changed since mapping (pastoral → residential)", font_size=15, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.8, 5.0)
add_para(tf2, "Completeness", font_size=20, bold=True, color=RED)
add_para(tf2, "Are all features and attributes present?", font_size=16, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "Only 60% of pipes have material recorded", font_size=15, color="#555555", bullet=True)
add_para(tf2, "Rural buildings not digitised (urban bias)", font_size=15, color="#555555", bullet=True)
add_para(tf2, "Entire suburbs missing from older datasets", font_size=15, color="#555555", bullet=True)
add_para(tf2, "", font_size=8)
add_para(tf2, "Missing data ≠ 'no data exists' — it may mean 'never collected'.", font_size=15, bold=True, color=RED)
add_notes(sl,
    "These are the most common and dangerous data quality issues.\n"
    "- Attribute errors: hard to detect because you don't know the 'true' value.\n"
    "- Completeness: missing data can silently bias your analysis.\n"
    "- Real example: NZ pipe networks — many councils have incomplete material records.\n"
    "- The asbestos vs concrete example is a genuine safety issue.")


# ── Slide 6: Temporal Currency & Lineage ───────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Temporal Currency & Lineage",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 5.8, 5.0)
add_para(tf, "Temporal Currency", font_size=20, bold=True, color="#ffc107")
add_para(tf, "When was the data collected or last updated?", font_size=16, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "A flood model using 2008 terrain is missing post-earthquake ground changes", font_size=15, color="#555555", bullet=True)
add_para(tf, "A building footprint layer from 2015 misses new subdivisions", font_size=15, color="#555555", bullet=True)
add_para(tf, "Census data is collected every 5 years — what happened since?", font_size=15, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.8, 5.0)
add_para(tf2, "Lineage (Provenance)", font_size=20, bold=True, color="#6f42c1")
add_para(tf2, "Where did this data come from? What processing was done?", font_size=16, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "Who collected it? (LINZ, council, consultant, volunteer?)", font_size=15, color="#555555", bullet=True)
add_para(tf2, "What method? (survey, digitisation, modelling, crowd-source?)", font_size=15, color="#555555", bullet=True)
add_para(tf2, "What transformations? (reprojected, clipped, simplified?)", font_size=15, color="#555555", bullet=True)
add_para(tf2, "", font_size=8)
add_para(tf2, "Good metadata documents the lineage. No metadata = unknown quality.", font_size=15, bold=True, color="#6f42c1")
add_notes(sl,
    "Two often-overlooked dimensions.\n"
    "- Temporal: the world changes — data should be dated.\n"
    "- Post-earthquake Christchurch: old DEMs are dangerously wrong because ground levels changed.\n"
    "- Lineage: if you don't know how data was made, you can't assess its quality.\n"
    "- Metadata is the documentation that carries this information.")


# ── Slide 7: Error Propagation (figure) ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Error Propagation — Errors Compound Through Analysis",
            font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L02_error_propagation.png"), 0.8, 1.0, width=11.5)
tf = add_rich_textbox(sl, 0.8, 5.5, 11.5, 1.5)
add_para(tf, "Small errors in input layers combine to create larger errors in the result.",
         font_size=16, bold=True, color=RED)
add_para(tf, "This is why fitness-for-purpose assessment matters BEFORE analysis, not after.",
         font_size=16, color="#555555")
add_notes(sl,
    "Key concept: errors propagate and compound through spatial operations.\n"
    "- Overlay two slightly wrong layers: the intersection is more wrong than either input.\n"
    "- The 8.8% area error in this example could mean wrong cost estimates, wrong zoning.\n"
    "- This is not unique to GIS — same principle as measurement uncertainty in surveying.\n"
    "- Connects to the exam: 'Explain how error propagation affects a spatial overlay.'")


# ── Slide 8: Fitness-for-Purpose ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "The Fitness-for-Purpose Test",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.0)
add_para(tf, "\"Is this data good enough for THIS decision?\"", font_size=24, bold=True, color=TEAL)
add_para(tf, "", font_size=10)
add_para(tf, "There is no universal standard — quality is relative to the use case:", font_size=18, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Regional flood mapping: ±5 m positional accuracy is acceptable", font_size=17, color="#555555", bullet=True)
add_para(tf, "Pipe trenching: ±5 m means digging in the wrong spot", font_size=17, color="#555555", bullet=True)
add_para(tf, "Census data from 2018: fine for 2020 planning, risky for 2026", font_size=17, color="#555555", bullet=True)
add_para(tf, "Volunteer-mapped buildings: useful for overview, not for structural assessment", font_size=17, color="#555555", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "The professional engineer's job: assess fitness-for-purpose before using data.", font_size=18, bold=True, color=BLUE)
add_para(tf, "Document your assessment and communicate limitations clearly.", font_size=16, color="#555555")
add_notes(sl,
    "This is the most important concept in the lecture.\n"
    "- Quality is not absolute — it depends on what you're using the data for.\n"
    "- A dataset can be 'good enough' for one purpose but 'dangerously bad' for another.\n"
    "- Fitness-for-purpose assessment is a professional responsibility.\n"
    "- Exam question format: 'Given this scenario and this dataset, is it fit for purpose? Why/why not?'")


# ── Slide 9: MAUP (figure) ─────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "The Modifiable Areal Unit Problem (MAUP)",
            font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L02_maup.png"), 0.8, 1.0, width=11.5)
tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.2)
add_para(tf, "The zones you choose determine the patterns you see.", font_size=16, bold=True, color=RED)
add_para(tf, "Different zone boundaries applied to the same data can lead to opposite conclusions.", font_size=15, color="#555555")
add_notes(sl,
    "MAUP is a classic spatial analysis trap.\n"
    "- Same raw data, different aggregation zones, different spatial patterns.\n"
    "- Small zones: you see the spatial gradient clearly.\n"
    "- Large zones: the gradient is averaged away — you see uniform values.\n"
    "- Real example: NZ deprivation index values change if you use meshblocks vs SA2 areas.\n"
    "- The takeaway: always ask 'what zones were used?' when someone presents aggregated spatial data.")


# ── Slide 10: Ecological Fallacy (figure) ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "The Ecological Fallacy",
            font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L02_ecological_fallacy.png"), 0.3, 1.0, width=7.5)
# GISC101 image: US 2012 election maps showing ecological fallacy / aggregation effects
img_eco = os.path.join(GISC_IMG, "L7_p47_img01.png")
if os.path.exists(img_eco):
    add_image(sl, img_eco, 8.0, 1.0, width=5.0)
tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.2)
add_para(tf, "You cannot infer individual behaviour from area-level averages.", font_size=16, bold=True, color=RED)
add_para(tf, "The trend between areas does not mean the same trend exists within areas.", font_size=15, color="#555555")
add_notes(sl,
    "Closely related to MAUP but specifically about inference.\n"
    "- The area-level trend (rich areas are healthier) is real at the aggregate level.\n"
    "- But within each area, the relationship is weak or even negative.\n"
    "- You can't say 'rich people in Area A are healthier' from this data.\n"
    "- This matters in engineering: area-level soil data doesn't predict specific site conditions.\n"
    "- Right-side image: US 2012 election results at county level vs blended — a powerful\n"
    "  real-world example of how aggregation choices change the visual story.")


# ── Slide 11: DEMO ─────────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0, "LIVE DEMO", font_size=44, bold=True, color=WHITE,
            alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 3.5, 11.5, 0.8, "L02_PositionalError.html",
            font_size=24, color=TEAL, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 4.8, 11.5, 1.2,
            "Visualise how GPS positional error affects buffer and overlay results.\n"
            "Toggle error magnitude to see the impact on engineering decisions.",
            font_size=18, color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "DEMO TIME — open L02_PositionalError.html in the browser.\n"
    "- Show how a 5 m positional error on a pipe location changes whether it's 'inside' a hazard zone.\n"
    "- Toggle error magnitude: 1 m, 5 m, 10 m, 20 m.\n"
    "- Key moment: 'This pipe is classified as safe or at-risk depending on a 5 m shift.'\n"
    "- Let students play with the demo on their laptops if time allows.")


# ── Slide 12: Data Ethics ──────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Data Ethics — Location Data is Personal Data",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 7.0, 5.5)
add_para(tf, "NZ Privacy Act 2020", font_size=22, bold=True, color=TEAL)
add_para(tf, "Location data can identify individuals — even without names.", font_size=17, color="#555555")
add_para(tf, "A home address + time-stamped GPS trace = personal information.", font_size=17, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Key principles for engineers:", font_size=18, bold=True, color=DARK)
add_para(tf, "Collect only what you need (data minimisation)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Store securely and limit access", font_size=16, color="#555555", bullet=True)
add_para(tf, "Anonymise or aggregate before sharing", font_size=16, color="#555555", bullet=True)
add_para(tf, "Be transparent about what you collect and why", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Example: Publishing a map of 'flood-risk properties' without owner consent may violate the Privacy Act.",
         font_size=15, color=RED, bold=True)
# GISC101 image: US poverty — percentage vs raw count standardisation comparison
img_poverty = os.path.join(GISC_IMG, "L7_p44_img01.png")
if os.path.exists(img_poverty):
    add_image(sl, img_poverty, 8.0, 1.2, width=5.0)
add_notes(sl,
    "Ethics are not optional — they're legal requirements.\n"
    "- NZ Privacy Act 2020 applies to all personal information including location data.\n"
    "- GPS traces, home addresses, and drone imagery can all be personal data.\n"
    "- Engineers have a professional obligation to handle data responsibly.\n"
    "- This is examinable: students should know the four principles listed here.\n"
    "- Right-side image: US poverty mapped as percentage vs raw count — shows how the same\n"
    "  data tells different stories depending on standardisation choices. Connects to ethics\n"
    "  because presentation choices can mislead decision-makers.")


# ── Slide 13: Te Mana Raraunga ─────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Te Mana Raraunga — Māori Data Sovereignty",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 7.5, 5.5)
add_para(tf, "Data about Māori should be governed by Māori.", font_size=20, bold=True, color=TEAL)
add_para(tf, "", font_size=8)
add_para(tf, "Te Mana Raraunga (Māori Data Sovereignty Network) principles:", font_size=18, color=DARK)
add_para(tf, "Rangatiratanga — Māori have authority over Māori data", font_size=16, color="#555555", bullet=True)
add_para(tf, "Whakapapa — data has origins and connections, like people", font_size=16, color="#555555", bullet=True)
add_para(tf, "Whanaungatanga — data should serve relationships and communities", font_size=16, color="#555555", bullet=True)
add_para(tf, "Kaitiakitanga — responsible guardianship of data", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Relevance for engineers:", font_size=18, bold=True, color=DARK)
add_para(tf, "When working with spatial data about Māori land, resources, or communities, "
         "you must engage with iwi/hapū and respect data governance protocols.",
         font_size=16, color="#555555")
add_para(tf, "This includes environmental data on land of significance to Māori.",
         font_size=16, color="#555555")
# GISC101 image: Te Mana Raraunga visual
img_tmr = os.path.join(GISC_IMG, "L9_SpatialDataSources_Ethics", "L9_p33_img01.png")
if os.path.exists(img_tmr):
    add_image(sl, img_tmr, 8.5, 1.2, width=4.5)
add_notes(sl,
    "This is important NZ-specific content — not covered in international textbooks.\n"
    "- Te Mana Raraunga is a real organisation with real principles.\n"
    "- Engineers working on Treaty settlement land, water resource projects, or infrastructure\n"
    "  affecting Māori communities must engage with these principles.\n"
    "- Practical: before using data about Māori communities/land, ask 'who governs this data?'\n"
    "- This is examinable: students should know the four principles and when they apply.")


# ── Slide 14: Professional Relevance ───────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Professional Practice — What NZ Employers Expect",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Data quality is a professional competency, not a GIS technicality.", font_size=18, bold=True, color=TEAL)
add_para(tf, "", font_size=8)
add_para(tf, "NZ employers (councils, consultancies, Crown entities) expect engineers to:", font_size=18, color=DARK)
add_para(tf, "Assess data quality before using it — don't trust blindly", font_size=16, color="#555555", bullet=True)
add_para(tf, "Document data sources and limitations in reports", font_size=16, color="#555555", bullet=True)
add_para(tf, "Communicate uncertainty to clients and decision-makers", font_size=16, color="#555555", bullet=True)
add_para(tf, "Follow privacy and ethical requirements", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Engineering NZ Code of Ethical Conduct:", font_size=18, bold=True, color=DARK)
add_para(tf, "\"Take reasonable steps to safeguard health and safety\" — this includes data-driven decisions.",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "\"Be honest and objective\" — communicate data limitations, don't hide uncertainty.",
         font_size=16, color="#555555", bullet=True)
add_notes(sl,
    "Connect data quality to professional practice.\n"
    "- BECA, Tonkin+Taylor, AECOM all have data quality procedures.\n"
    "- Council engineers review consultant reports for data quality documentation.\n"
    "- Engineering NZ Code of Ethical Conduct requires honesty about limitations.\n"
    "- A report that says 'we used LINZ data' without quality assessment is inadequate.")


# ── Slide 15: Data Quality Checklist ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "The Data Quality Checklist",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.2, 11.5, 5.5)
add_para(tf, "Before ANY spatial analysis, check:", font_size=20, bold=True, color=TEAL)
add_para(tf, "", font_size=6)
add_para(tf, "1.  Source — Who created this data? Is the provider reputable?", font_size=17, color="#555555")
add_para(tf, "2.  Date — When was it collected/updated? Is it current enough?", font_size=17, color="#555555")
add_para(tf, "3.  Accuracy — What positional and attribute accuracy is documented?", font_size=17, color="#555555")
add_para(tf, "4.  Completeness — Are features or attributes missing? Where are the gaps?", font_size=17, color="#555555")
add_para(tf, "5.  CRS — What coordinate reference system? Is it consistent with other layers?", font_size=17, color="#555555")
add_para(tf, "6.  Metadata — Is there documentation? Can you trace the lineage?", font_size=17, color="#555555")
add_para(tf, "7.  Fitness — Is this data good enough for YOUR specific analysis?", font_size=17, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "If you can't answer these questions, you can't trust your results.", font_size=18, bold=True, color=RED)
add_notes(sl,
    "This is a practical tool students can use in every lab and in practice.\n"
    "- Walk through each item with a concrete example.\n"
    "- Students should apply this checklist in Lab 1 when they first load data.\n"
    "- Exam question: 'You receive a dataset — list the checks you would perform.'\n"
    "- Emphasise #7: fitness-for-purpose is the final and most important check.")


# ── Slide 16: Canterbury Case Study ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Canterbury Case Study — Earthquake Data Quality Challenges",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 5.8, 5.5)
add_para(tf, "The 2010-2011 earthquakes created massive data quality challenges:", font_size=17, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Ground moved — pre-earthquake coordinates were wrong", font_size=15, color="#555555", bullet=True)
add_para(tf, "Liquefaction changed ground levels — DEMs instantly outdated", font_size=15, color="#555555", bullet=True)
add_para(tf, "Buildings demolished — footprint layers no longer matched reality", font_size=15, color="#555555", bullet=True)
add_para(tf, "Pipe networks damaged — attribute data (condition, material) unreliable", font_size=15, color="#555555", bullet=True)
add_para(tf, "Rapid data collection under pressure — quality vs speed trade-off", font_size=15, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.8, 5.5)
add_para(tf2, "How Christchurch responded:", font_size=17, bold=True, color=TEAL)
add_para(tf2, "", font_size=6)
add_para(tf2, "New LiDAR survey to update DEMs", font_size=15, color="#555555", bullet=True)
add_para(tf2, "Resurveyed cadastral boundaries", font_size=15, color="#555555", bullet=True)
add_para(tf2, "Updated building footprints from new aerial imagery", font_size=15, color="#555555", bullet=True)
add_para(tf2, "CCTV inspection of pipes — ground truth for attribute data", font_size=15, color="#555555", bullet=True)
add_para(tf2, "", font_size=8)
add_para(tf2, "Lesson: data quality is not static — events can invalidate everything.", font_size=15, bold=True, color=RED)
add_notes(sl,
    "Powerful local example — many students will have personal connections.\n"
    "- The ground physically moved by up to 5 m horizontally and 1 m vertically.\n"
    "- All pre-earthquake spatial data was instantly degraded.\n"
    "- The response shows how quality is restored: resurvey, refly, reinspect.\n"
    "- Key lesson: data quality is not permanent — it can be destroyed by events.")


# ── Slide 17: Key Concepts ──────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "KEY CONCEPTS", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Today's Takeaways", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 4.5)
add_para(tf, "1.  Data quality has five dimensions: positional accuracy, attribute accuracy, completeness, temporal currency, lineage", font_size=18, color=DARK)
add_para(tf, "2.  Errors propagate and compound through spatial analysis — check BEFORE, not after", font_size=18, color=DARK)
add_para(tf, "3.  MAUP and ecological fallacy are traps: aggregation choices change conclusions", font_size=18, color=DARK)
add_para(tf, "4.  Fitness-for-purpose: quality is relative to the decision you're making", font_size=18, color=DARK)
add_para(tf, "5.  Ethics matter: NZ Privacy Act, Te Mana Raraunga, and the Engineering NZ Code apply to spatial data", font_size=18, color=DARK)
add_notes(sl,
    "Recap the five takeaways — these map directly to exam Q2.\n"
    "- Ask: 'Which of these five was most surprising to you?'\n"
    "- Emphasise #4: fitness-for-purpose is the integrating concept.\n"
    "- #5 is NZ-specific and will appear in the exam.")


# ── Slide 18: Common Mistakes ──────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Common Mistakes to Avoid",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Assuming all data is accurate because it comes from a 'reputable' source", font_size=17, color=RED, bullet=True)
add_para(tf, "Not checking the CRS — mixing NZTM with WGS84 causes silent errors", font_size=17, color=RED, bullet=True)
add_para(tf, "Ignoring temporal currency — using 10-year-old data for current decisions", font_size=17, color=RED, bullet=True)
add_para(tf, "Presenting results without documenting data limitations", font_size=17, color=RED, bullet=True)
add_para(tf, "Inferring individual behaviour from area-level data (ecological fallacy)", font_size=17, color=RED, bullet=True)
add_para(tf, "Choosing aggregation zones that support your hypothesis (MAUP bias)", font_size=17, color=RED, bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "The antidote: apply the data quality checklist before every analysis.", font_size=18, bold=True, color=BLUE)
add_notes(sl,
    "These are real mistakes that students and professionals make.\n"
    "- CRS mismatch is the #1 practical error in GIS.\n"
    "- 'Reputable source' is not a quality guarantee — LINZ data can still be outdated.\n"
    "- Not documenting limitations is a professional failure, not just a technical one.\n"
    "- The checklist from Slide 15 prevents most of these.")


# ── Slide 19: Discussion ────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Discussion", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.5, 11.5, 1.5,
            "\"You receive a dataset from a client with no metadata.\n"
            "How do you decide whether to use it?\"",
            font_size=24, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 4.0, 11.5, 3.0)
add_para(tf, "Consider:", font_size=18, color="#555555")
add_para(tf, "What questions would you ask the client?", font_size=16, color="#888888", bullet=True)
add_para(tf, "What checks can you run on the data itself?", font_size=16, color="#888888", bullet=True)
add_para(tf, "How would you document your quality assessment?", font_size=16, color="#888888", bullet=True)
add_para(tf, "At what point would you refuse to use it?", font_size=16, color="#888888", bullet=True)
add_notes(sl,
    "2-3 minutes in pairs, then full-class discussion.\n"
    "- Good answers: ask about source, date, accuracy; visual inspection; compare to known data.\n"
    "- Ask the client: 'Who collected this? When? What was it used for?'\n"
    "- Check the data: extent, CRS, attribute ranges, completeness.\n"
    "- Document: write a short data quality statement in your report.\n"
    "- Refuse: if the risk of wrong decisions outweighs the cost of getting better data.")


# ── Slide 20: Next Up ──────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.5, 11.5, 1.0, "Next Up", font_size=20, color="#aabbc8",
            alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 2.5, 11.5, 1.0, "Lecture 3: Spatial Data Models",
            font_size=28, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 4.0, 11.5, 1.0,
            "Lab 1: Spatial Data & Coordinate Reference Systems in Python",
            font_size=20, color=TEAL, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 5.5, 11.5, 0.5,
            "Weekly Quiz 1 opens after Lab 1",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Preview: Lecture 3 goes deeper into vector and raster data models.\n"
    "- Lab 1 is their first hands-on with GeoPandas — loading data, checking CRS.\n"
    "- Quiz 1 opens after Lab 1 — covers Lectures 1 and 2 plus the lab.\n"
    "- Encourage: apply the data quality checklist in Lab 1 when you first load the data.")


# Save
pptx_path = os.path.join("Lectures", "Lecture02_DataQualityEthics.pptx")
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

h = doc.add_heading("Lecture 2 — Data Quality, Ethics & Professional Practice", level=1)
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
    ("Demo", "L02_PositionalError.html"),
    ("Week", "1 of 5 (Lecture 2 of 2 this week)"),
    ("Prerequisite", "Lecture 1 — students should know what GIS is, vector vs raster."),
]
for label, value in meta:
    p = doc.add_paragraph()
    run = p.add_run(f"{label}: ")
    run.bold = True
    p.add_run(value)

doc.add_paragraph("")

notes = [
    ("Slide 1: Title",
     "Welcome back. This lecture follows directly from the GIS introduction. "
     "Today's theme: the quality of your data determines the quality of your decisions. "
     "We also cover ethics and professional practice — not optional extras."),

    ("Slide 2: Opening — Engineers make decisions, not just maps",
     "Open with the three scenarios: GPS error, pipe mis-classification, outdated flood zone. "
     "Ask: 'Has anyone used data that turned out to be wrong?' Collect examples. "
     "Frame the lecture: data quality is an engineering problem, not a GIS technicality."),

    ("Slide 3: The 5 Dimensions of Spatial Data Quality",
     "Walk through the figure. Each dimension should be explained with a concrete example: "
     "positional accuracy (GPS error), attribute accuracy (wrong pipe material), completeness (missing records), "
     "temporal currency (outdated DEM), lineage (who collected it and how). "
     "Emphasise that all five apply to every dataset they'll use."),

    ("Slide 4: Positional Accuracy",
     "Key message: accuracy is relative to purpose. Consumer GPS at 3-5 m is fine for regional planning "
     "but disastrous for pipe trenching. Survey-grade GNSS at 1-2 cm is expensive but necessary for cadastral work. "
     "Real example: Christchurch post-earthquake surveys had mixed GPS quality."),

    ("Slide 5: Attribute Accuracy & Completeness",
     "Attribute errors are the most dangerous because they're invisible — you can't see a wrong pipe material "
     "on a map. Completeness is equally insidious: 60% of NZ council pipe networks have incomplete material records. "
     "Missing data does not mean 'this doesn't exist' — it means 'nobody recorded it'."),

    ("Slide 6: Temporal Currency & Lineage",
     "Two often-overlooked dimensions. Post-earthquake Christchurch is the perfect example: "
     "pre-earthquake DEMs are dangerously wrong because ground levels changed by up to 1 m. "
     "Lineage: if you don't know how data was collected and processed, you can't assess its quality. "
     "Good metadata documents lineage; no metadata means unknown quality."),

    ("Slide 7: Error Propagation",
     "Key concept: errors compound through overlay operations. Two slightly wrong layers produce "
     "a result that's more wrong than either input. The 8.8% area error in the figure could mean "
     "wrong cost estimates or wrong zoning decisions. Same principle as measurement uncertainty in surveying."),

    ("Slide 8: Fitness-for-Purpose",
     "This is the most important concept in the lecture. Quality is not absolute — a dataset can be "
     "'good enough' for regional planning but 'dangerously bad' for pipe trenching. "
     "Professional engineers must assess fitness-for-purpose before using data and document their assessment."),

    ("Slide 9: MAUP",
     "Same raw data, different aggregation zones, different spatial patterns. "
     "Small zones reveal the gradient; large zones average it away. "
     "Real example: NZ Deprivation Index values change dramatically between meshblock and SA2 levels. "
     "Takeaway: always ask 'what zones were used?' when someone presents aggregated spatial data."),

    ("Slide 10: Ecological Fallacy",
     "Related to MAUP but specifically about inference. The area-level trend (rich areas are healthier) "
     "does not mean individual rich people are healthier within each area. "
     "Engineering example: area-level soil data doesn't predict specific site conditions."),

    ("Slide 11: LIVE DEMO",
     "Open L02_PositionalError.html. Show how a 5 m positional error on a pipe location changes "
     "whether it's classified as inside or outside a hazard zone. Toggle error magnitude: 1, 5, 10, 20 m. "
     "Key moment: 'This pipe is classified as safe or at-risk depending on a 5 m shift.' "
     "Let students experiment on their laptops if time allows."),

    ("Slide 12: Data Ethics — NZ Privacy Act",
     "Ethics are legal requirements, not optional. The NZ Privacy Act 2020 applies to location data. "
     "GPS traces, home addresses, and drone imagery are all potentially personal data. "
     "Four principles: data minimisation, secure storage, anonymisation, transparency. "
     "Example: publishing a map of flood-risk properties without consent may violate the Act."),

    ("Slide 13: Te Mana Raraunga",
     "NZ-specific content not in international textbooks. Te Mana Raraunga principles: "
     "Rangatiratanga, Whakapapa, Whanaungatanga, Kaitiakitanga. "
     "Practical: before using data about Māori communities or land, ask 'who governs this data?' "
     "Engineers working on Treaty settlement land or infrastructure affecting Māori communities "
     "must engage with these principles. Examinable."),

    ("Slide 14: Professional Practice",
     "Connect data quality to professional expectations. NZ employers (councils, consultancies) "
     "expect engineers to assess data quality, document limitations, and communicate uncertainty. "
     "Engineering NZ Code of Ethical Conduct: honesty and safety apply to data-driven decisions. "
     "A report that says 'we used LINZ data' without quality assessment is inadequate."),

    ("Slide 15: Data Quality Checklist",
     "Practical tool: 7 checks to apply before any analysis. Walk through each with a concrete example. "
     "Students should apply this in Lab 1 when they first load data. "
     "Exam format: 'You receive a dataset — list the checks you would perform.'"),

    ("Slide 16: Canterbury Case Study",
     "Powerful local example. The ground physically moved — all pre-earthquake spatial data was "
     "instantly degraded. The response: resurvey, refly, reinspect. "
     "Key lesson: data quality is not permanent — events can invalidate everything."),

    ("Slide 17: Key Concepts",
     "Recap the five takeaways. Ask: 'Which was most surprising?' "
     "These map directly to exam Q2. Emphasise fitness-for-purpose as the integrating concept. "
     "Ethics and Te Mana Raraunga are NZ-specific and will appear in the exam."),

    ("Slide 18: Common Mistakes",
     "Real mistakes made by students and professionals. CRS mismatch is the #1 practical error. "
     "'Reputable source' is not a quality guarantee. Not documenting limitations is a professional failure. "
     "The data quality checklist prevents most of these."),

    ("Slide 19: Discussion",
     "Scenario: 'You receive a dataset from a client with no metadata.' "
     "2-3 minutes in pairs, then full-class discussion. "
     "Good answers: ask about source, date, accuracy; run visual inspection; compare to known data; "
     "write a data quality statement; refuse if the risk outweighs the benefit."),

    ("Slide 20: Next Up",
     "Preview: Lecture 3 goes deeper into vector and raster data models. "
     "Lab 1 is hands-on with GeoPandas — loading data, checking CRS. "
     "Quiz 1 opens after Lab 1 — covers Lectures 1, 2, and the lab. "
     "Encourage students to apply the data quality checklist in Lab 1."),
]

for slide_title, note in notes:
    h = doc.add_heading(slide_title, level=2)
    for run in h.runs:
        run.font.color.rgb = DocRGB(15, 52, 96)
        run.font.size = DocPt(13)
    doc.add_paragraph(note)
    doc.add_paragraph("")

notes_path = os.path.join("Lectures", "notes", "Lecture02_Notes.docx")
doc.save(notes_path)
print(f"Saved: {notes_path}")
print("\nDone! Lecture 02 complete.")
