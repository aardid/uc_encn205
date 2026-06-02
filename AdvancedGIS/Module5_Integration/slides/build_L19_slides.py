"""
Build Lecture 19: Multi-Criteria Decision Analysis in Python
Advanced GIS Module — Integration & Sustainability (400/600-level)

Generates:
  - Figures as PNG in slides/figures/L19_*.png
  - PowerPoint: slides/L19_MCDA_Python.pptx (~20 slides)

Prerequisites: Students completed M1-M4, L17-L18 (sustainability GIS, social vulnerability).
Builds on MCE concepts from GISC101 L14 but now fully in Python.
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

def fig_mcda_workflow():
    """MCDA workflow: criteria layers -> normalise -> weight -> combine -> suitability map."""
    fig, ax = plt.subplots(figsize=(14, 5))
    ax.set_xlim(0, 14)
    ax.set_ylim(0, 5)
    ax.axis("off")

    # Stage boxes
    stages = [
        (1.2, 2.5, "Criteria\nLayers", BLUE, "Slope, aspect,\ndistance to grid,\nland use, flood risk"),
        (4.0, 2.5, "Normalise\n(0-1 scale)", TEAL, "Min-max scaling,\nlinear transform,\nreclassify"),
        (6.8, 2.5, "Assign\nWeights", "#e85d04", "AHP, expert\njudgment, equal\nweights"),
        (9.6, 2.5, "Weighted\nOverlay", RED, "S = w1*c1 +\nw2*c2 + ... +\nwn*cn"),
        (12.4, 2.5, "Suitability\nMap", "#2d6a4f", "Ranked sites,\ncandidate zones,\ndecision support"),
    ]

    for x, y, label, color, desc in stages:
        box = FancyBboxPatch((x - 1.0, y - 0.7), 2.0, 1.4,
                             boxstyle="round,pad=0.12", facecolor=color, alpha=0.9,
                             edgecolor="white", linewidth=2)
        ax.add_patch(box)
        ax.text(x, y + 0.1, label, ha="center", va="center", fontsize=11,
                fontweight="bold", color="white")
        ax.text(x, y - 1.3, desc, ha="center", va="top", fontsize=8, color="#555555")

    # Arrows between stages
    for i in range(len(stages) - 1):
        x1 = stages[i][0] + 1.0
        x2 = stages[i + 1][0] - 1.0
        ax.annotate("", xy=(x2, 2.5), xytext=(x1, 2.5),
                     arrowprops=dict(arrowstyle="-|>", color="#888888", lw=2.5))

    ax.set_title("MCDA Workflow: From Criteria to Suitability", fontsize=16,
                 fontweight="bold", color=BLUE, pad=15)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L19_mcda_workflow.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_ahp_matrix():
    """Pairwise comparison matrix with derived weights for AHP."""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13, 5), gridspec_kw={"width_ratios": [2, 1]})

    # Criteria
    criteria = ["Slope", "Solar\nRadiation", "Grid\nDistance", "Land Use", "Flood\nRisk"]
    n = len(criteria)

    # AHP pairwise comparison matrix (upper triangle defined, lower = reciprocal)
    matrix = np.array([
        [1,   3,   5,   2,   4],
        [1/3, 1,   3,   1/2, 2],
        [1/5, 1/3, 1,   1/4, 1/2],
        [1/2, 2,   4,   1,   3],
        [1/4, 1/2, 2,   1/3, 1],
    ])

    # Compute weights (geometric mean method)
    geo_means = np.prod(matrix, axis=1) ** (1.0 / n)
    weights = geo_means / geo_means.sum()

    # Draw matrix as table
    ax1.axis("off")
    cell_colors = []
    for i in range(n):
        row_colors = []
        for j in range(n):
            if i == j:
                row_colors.append("#e8f0fe")
            elif matrix[i, j] >= 1:
                row_colors.append("#d4edda")
            else:
                row_colors.append("#fff3cd")
        cell_colors.append(row_colors)

    cell_text = []
    for i in range(n):
        row = []
        for j in range(n):
            val = matrix[i, j]
            if val == int(val):
                row.append(f"{int(val)}")
            else:
                row.append(f"{val:.2f}")
        cell_text.append(row)

    table = ax1.table(cellText=cell_text, rowLabels=criteria, colLabels=criteria,
                      cellColours=cell_colors, cellLoc="center", loc="center")
    table.auto_set_font_size(False)
    table.set_fontsize(10)
    table.scale(1.0, 1.6)

    # Style header cells
    for j in range(n):
        table[0, j].set_text_props(fontweight="bold", color=BLUE)
    for i in range(n):
        table[i + 1, -1].set_text_props(fontweight="bold", color=BLUE)

    ax1.set_title("AHP Pairwise Comparison Matrix", fontsize=14,
                  fontweight="bold", color=BLUE, pad=20)

    # Bar chart of derived weights
    short_labels = ["Slope", "Solar", "Grid Dist", "Land Use", "Flood"]
    colors = [BLUE, TEAL, "#e85d04", "#2d6a4f", RED]
    bars = ax2.barh(short_labels[::-1], weights[::-1], color=colors[::-1], edgecolor="white", height=0.6)
    for bar, w in zip(bars, weights[::-1]):
        ax2.text(bar.get_width() + 0.01, bar.get_y() + bar.get_height() / 2,
                 f"{w:.3f}", va="center", fontsize=10, fontweight="bold", color=DARK)

    ax2.set_xlim(0, max(weights) * 1.4)
    ax2.set_xlabel("Weight", fontsize=11)
    ax2.set_title("Derived Weights", fontsize=14, fontweight="bold", color=BLUE, pad=10)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L19_ahp_matrix.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_sensitivity():
    """Line chart: suitability rank changes as weight of one criterion shifts from 0 to 1."""
    fig, ax = plt.subplots(figsize=(10, 6))

    weight_range = np.linspace(0, 0.7, 50)
    np.random.seed(42)

    # Simulated rank of top 5 sites as "slope weight" varies
    sites = ["Site A (flat plains)", "Site B (hillside)", "Site C (river terrace)",
             "Site D (urban fringe)", "Site E (coastal)"]
    colors_s = [BLUE, RED, TEAL, "#e85d04", "#2d6a4f"]

    # Create plausible rank trajectories
    base_scores = [0.72, 0.65, 0.70, 0.60, 0.55]
    slope_sensitivity = [-0.3, 0.5, -0.1, 0.2, -0.4]  # how much slope weight helps/hurts

    for i, (site, color) in enumerate(zip(sites, colors_s)):
        scores = base_scores[i] + slope_sensitivity[i] * (weight_range - 0.3)
        scores += np.random.normal(0, 0.01, len(weight_range))
        scores = np.clip(scores, 0.1, 0.95)
        ax.plot(weight_range, scores, color=color, linewidth=2.5, label=site)

    # Mark baseline weight
    ax.axvline(x=0.3, color="#888888", linestyle="--", linewidth=1.5, alpha=0.7)
    ax.text(0.31, 0.92, "Baseline\nweight", fontsize=9, color="#888888", va="top")

    ax.set_xlabel("Weight assigned to Slope criterion", fontsize=12)
    ax.set_ylabel("Suitability Score", fontsize=12)
    ax.set_title("Sensitivity Analysis: Effect of Slope Weight on Site Rankings",
                 fontsize=14, fontweight="bold", color=BLUE)
    ax.legend(fontsize=9, loc="lower left", framealpha=0.9)
    ax.set_ylim(0.1, 0.95)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="y", alpha=0.3)

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L19_sensitivity.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_scenario_comparison():
    """Side-by-side suitability maps for different weight scenarios."""
    np.random.seed(19)
    fig, axes = plt.subplots(1, 3, figsize=(14, 5))

    scenarios = [
        ("Green Energy\nPriority", {"slope": 0.15, "solar": 0.40, "grid": 0.15, "land": 0.15, "flood": 0.15}),
        ("Low Cost\nPriority", {"slope": 0.20, "solar": 0.15, "grid": 0.40, "land": 0.15, "flood": 0.10}),
        ("Low Risk\nPriority", {"slope": 0.10, "solar": 0.10, "grid": 0.10, "land": 0.20, "flood": 0.50}),
    ]

    # Create synthetic raster layers (50x50 grid for Canterbury-like area)
    size = 50
    x = np.linspace(0, 1, size)
    y = np.linspace(0, 1, size)
    X, Y = np.meshgrid(x, y)

    layers = {
        "slope": 1 - np.sqrt((X - 0.3) ** 2 + (Y - 0.7) ** 2) / 1.2,
        "solar": 0.3 + 0.7 * (1 - Y),  # more solar in north
        "grid": 1 - np.sqrt((X - 0.6) ** 2 + (Y - 0.4) ** 2) / 0.8,
        "land": np.clip(np.random.rand(size, size) * 0.6 + 0.2, 0, 1),
        "flood": 1 - np.exp(-2 * ((X - 0.5) ** 2 + (Y - 0.3) ** 2)),
    }
    # Normalise all to 0-1
    for k in layers:
        arr = layers[k]
        layers[k] = (arr - arr.min()) / (arr.max() - arr.min() + 1e-10)

    cmaps = ["YlGn", "YlOrRd", "RdYlGn"]
    for i, (title, weights) in enumerate(scenarios):
        suitability = sum(weights[k] * layers[k] for k in weights)
        suitability = (suitability - suitability.min()) / (suitability.max() - suitability.min())

        im = axes[i].imshow(suitability, cmap=cmaps[i], origin="lower", extent=[171, 173, -44.5, -43],
                            vmin=0, vmax=1)
        axes[i].set_title(title, fontsize=13, fontweight="bold", color=BLUE)
        axes[i].set_xlabel("Longitude")
        if i == 0:
            axes[i].set_ylabel("Latitude")

        # Add weight annotation
        wt_text = "\n".join([f"{k}: {v:.0%}" for k, v in weights.items()])
        axes[i].text(0.02, 0.98, wt_text, transform=axes[i].transAxes, fontsize=7,
                     va="top", ha="left", fontfamily="monospace",
                     bbox=dict(boxstyle="round,pad=0.3", facecolor="white", alpha=0.8))

        plt.colorbar(im, ax=axes[i], shrink=0.6, label="Suitability")

        # Mark "best" site with a star
        best_idx = np.unravel_index(np.argmax(suitability), suitability.shape)
        best_lon = 171 + (best_idx[1] / size) * 2
        best_lat = -44.5 + (best_idx[0] / size) * 1.5
        axes[i].plot(best_lon, best_lat, marker="*", markersize=15, color=RED,
                     markeredgecolor="white", markeredgewidth=1.5, zorder=5)

    fig.suptitle("Scenario Comparison: How Weight Choices Change Optimal Locations",
                 fontsize=14, fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L19_scenario_comparison.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_radar_chart():
    """Radar/spider chart comparing candidate sites across criteria."""
    fig, ax = plt.subplots(figsize=(8, 8), subplot_kw=dict(polar=True))

    criteria = ["Slope\nSuitability", "Solar\nRadiation", "Grid\nProximity",
                "Land Use\nSuitability", "Flood\nSafety", "Visual\nImpact"]
    N = len(criteria)
    angles = np.linspace(0, 2 * np.pi, N, endpoint=False).tolist()
    angles += angles[:1]  # close the polygon

    sites = {
        "Site A (Plains)":   [0.9, 0.7, 0.8, 0.6, 0.4, 0.8],
        "Site B (Hillside)": [0.4, 0.9, 0.5, 0.7, 0.8, 0.3],
        "Site C (Terrace)":  [0.7, 0.6, 0.6, 0.8, 0.7, 0.7],
    }
    colors_r = [BLUE, RED, TEAL]

    for (name, values), color in zip(sites.items(), colors_r):
        vals = values + values[:1]
        ax.plot(angles, vals, "o-", linewidth=2.5, label=name, color=color, markersize=6)
        ax.fill(angles, vals, alpha=0.1, color=color)

    ax.set_xticks(angles[:-1])
    ax.set_xticklabels(criteria, fontsize=10)
    ax.set_ylim(0, 1)
    ax.set_yticks([0.2, 0.4, 0.6, 0.8, 1.0])
    ax.set_yticklabels(["0.2", "0.4", "0.6", "0.8", "1.0"], fontsize=8, color="#888888")
    ax.set_title("Candidate Site Comparison\n(Radar Chart)", fontsize=14,
                 fontweight="bold", color=BLUE, pad=20)
    ax.legend(loc="upper right", bbox_to_anchor=(1.3, 1.1), fontsize=10, framealpha=0.9)

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L19_radar_chart.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


# Generate all figures
print("Generating L19 figures...")
fig_mcda_workflow()
print("  L19_mcda_workflow.png")
fig_ahp_matrix()
print("  L19_ahp_matrix.png")
fig_sensitivity()
print("  L19_sensitivity.png")
fig_scenario_comparison()
print("  L19_scenario_comparison.png")
fig_radar_chart()
print("  L19_radar_chart.png")
print("All L19 figures generated.\n")


# ════════════════════════════════════════════════════════════════════════════
# PART 2: BUILD POWERPOINT
# ════════════════════════════════════════════════════════════════════════════

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

SLIDE_W = prs.slide_width
SLIDE_H = prs.slide_height


# ── Helper functions ──────────────────────────────────────────────────────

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

# ── Slide 1: Title Slide ─────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 0.8, 11.5, 0.8, "MODULE 5 — INTEGRATION & SUSTAINABILITY", font_size=20,
            bold=True, color="#aabbc8", alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 1.6, 11.5, 1.2, "Multi-Criteria Decision Analysis\nin Python",
            font_size=44, bold=True, color=WHITE, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 3.4, 11.5, 1.0, "L19 — Weighted Overlay, AHP, Sensitivity & Scenarios",
            font_size=28, color=TEAL, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 5.0, 11.5, 0.5,
            "University of Canterbury  |  Te Whare Wananga o Waitaha",
            font_size=14, color="#667788")
add_textbox(sl, 0.8, 5.6, 11.5, 0.5,
            "400/600-level  |  Prerequisites: Modules 1-4, L17-L18",
            font_size=14, color="#667788")
add_notes(sl,
    "Welcome to Lecture 19 on Multi-Criteria Decision Analysis (MCDA) in Python.\n"
    "This builds directly on Multi-Criteria Evaluation (MCE) from GISC101 L14, but\n"
    "now we implement the entire workflow programmatically.\n"
    "Key progression: in GISC101 you used GUI-based weighted overlay in QGIS.\n"
    "Today you will implement it in Python with numpy, add AHP for systematic\n"
    "weight derivation, and run sensitivity analysis to test robustness.\n"
    "Case study: solar farm siting in Canterbury.")


# ── Slide 2: Learning Objectives ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Learning Objectives")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.0)
add_para(tf, "By the end of this lecture, you will be able to:", font_size=20, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1.  Implement a weighted overlay suitability analysis using numpy array operations",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2.  Construct an AHP pairwise comparison matrix and derive criterion weights "
             "with consistency checking",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3.  Conduct sensitivity analysis to evaluate how weight changes affect "
             "site rankings and suitability outcomes",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "4.  Design and compare alternative weight scenarios (e.g., environment-first "
             "vs cost-first) to support transparent decision-making",
         font_size=18, color="#555555")
add_notes(sl,
    "Four objectives spanning Bloom's levels:\n"
    "1. Implement (Apply L3) — weighted overlay in code.\n"
    "2. Construct (Create L6) — AHP matrix, compute weights.\n"
    "3. Conduct (Analyse L4) — sensitivity analysis.\n"
    "4. Design (Create L6) — scenario modelling.\n"
    "These align with Module 5 MLO2 (composite indices) and MLO3 (end-to-end pipeline).")


# ── Slide 3: What is MCDA? ───────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "What is Multi-Criteria Decision Analysis?")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "MCDA is a structured approach for making decisions involving "
             "multiple, often conflicting, criteria.", font_size=18, color=DARK)
add_para(tf, "", font_size=10)
add_para(tf, "In GIS, this means combining multiple spatial layers into a single "
             "suitability or priority map.", font_size=17, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Classic applications:", font_size=17, bold=True, color=DARK)
add_para(tf, "  - Infrastructure siting (wind farms, landfills, schools)",
         font_size=16, color="#555555")
add_para(tf, "  - Conservation priority mapping", font_size=16, color="#555555")
add_para(tf, "  - Hazard risk assessment", font_size=16, color="#555555")
add_para(tf, "  - Resource allocation and planning", font_size=16, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "You did this in GISC101 using the QGIS raster calculator. "
             "Today we do it in Python for full control and reproducibility.",
         font_size=17, bold=True, color=BLUE)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "Key question:", font_size=17, bold=True, color=RED)
add_para(tf2, '"Where is the best location for X, considering criteria A, B, C, ...?"',
         font_size=17, color="#555555")
add_para(tf2, "", font_size=10)
add_para(tf2, "The challenge:", font_size=17, bold=True, color=RED)
add_para(tf2, "- Criteria are measured in different units (slope in degrees, "
              "distance in metres, land use as categories)",
         font_size=16, color="#555555")
add_para(tf2, "- Criteria have different relative importance", font_size=16, color="#555555")
add_para(tf2, "- Stakeholders may disagree on priorities", font_size=16, color="#555555")
add_para(tf2, "", font_size=10)
add_para(tf2, "MCDA provides a transparent, systematic framework to handle all of this.",
         font_size=17, bold=True, color=BLUE)

add_notes(sl,
    "Start with the 'why' — students already know the basic concept from GISC101.\n"
    "The key progression here is:\n"
    "- GISC101: GUI-based raster calculator, manually entered weights.\n"
    "- This lecture: programmatic implementation, systematic weight derivation via AHP,\n"
    "  sensitivity analysis, scenario comparison.\n"
    "Ask students: 'In your GISC101 MCE, how did you decide the weights?' Most will say\n"
    "'we just guessed' or 'the lecturer told us.' AHP provides a defensible method.\n"
    "Also emphasise: MCDA makes value judgments explicit and transparent.")


# ── Slide 4: MCDA Workflow ───────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "The MCDA Workflow")
add_image(sl, os.path.join(FIG_DIR, "L19_mcda_workflow.png"), 0.5, 1.3, width=12.3)

tf = add_rich_textbox(sl, 0.8, 5.5, 11.5, 1.5)
add_para(tf, "Today's case study: Optimal site selection for a solar farm in Canterbury",
         font_size=18, bold=True, color=BLUE)
add_para(tf, "Criteria: slope, solar radiation (aspect-derived), distance to grid, "
             "land use suitability, flood risk, visual impact",
         font_size=16, color="#555555")

add_notes(sl,
    "Walk through each stage of the workflow:\n"
    "1. Criteria layers: identify all the factors that matter for the decision.\n"
    "2. Normalise: convert all layers to a common 0-1 scale so they can be compared.\n"
    "3. Weight: determine how important each criterion is relative to others.\n"
    "4. Weighted overlay: multiply each normalised layer by its weight and sum.\n"
    "5. Suitability map: the result shows where is most/least suitable.\n\n"
    "Case study context: Canterbury Regional Council wants to identify optimal\n"
    "locations for solar farm development. Students will work through this\n"
    "in the lab notebook.")


# ── Slide 5: Step 1 — Criteria Layers ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Step 1: Identifying Criteria Layers",
              "What factors matter for solar farm siting?")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.8, 5.5)
add_para(tf, "Physical criteria:", font_size=18, bold=True, color=DARK)
add_para(tf, "  Slope — flat land preferred for panel installation", font_size=16, color="#555555")
add_para(tf, "  Aspect (solar radiation) — north-facing for maximum insolation (Southern Hemisphere)",
         font_size=16, color="#555555")
add_para(tf, "  Flood risk — avoid floodplains", font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Proximity criteria:", font_size=18, bold=True, color=DARK)
add_para(tf, "  Distance to electricity grid — lower connection cost", font_size=16, color="#555555")
add_para(tf, "  Distance to roads — access for construction and maintenance", font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Planning criteria:", font_size=18, bold=True, color=DARK)
add_para(tf, "  Land use — avoid productive agricultural land, native bush",
         font_size=16, color="#555555")
add_para(tf, "  Visual impact — distance from settlements and viewpoints",
         font_size=16, color="#555555")

code = (
    "# Create criteria layers as numpy arrays\n"
    "import numpy as np\n"
    "from scipy.ndimage import gaussian_filter\n"
    "\n"
    "# Synthetic 100x100 grid for Canterbury\n"
    "rows, cols = 100, 100\n"
    "slope = np.random.rand(rows, cols) * 30      # degrees\n"
    "solar = gaussian_filter(np.random.rand(rows, cols), 5)\n"
    "dist_grid = distance_transform(grid_points)   # metres\n"
    "land_use = classify_land_use(lc_raster)        # categories\n"
    "flood_risk = load_flood_probability(hazard_map) # 0-1"
)
add_code_textbox(sl, 6.8, 1.4, 5.8, 4.5, code, font_size=12)

add_notes(sl,
    "Each criterion must be represented as a raster layer (numpy array) covering\n"
    "the same spatial extent and resolution.\n"
    "In the lab, students will create these synthetically. In practice, they would\n"
    "come from: DEM derivatives (slope, aspect), distance calculations, land cover\n"
    "classification, flood hazard models.\n"
    "Key concept: all layers must be co-registered — same extent, resolution, CRS.\n"
    "This is where rasterio.reproject and numpy array alignment matter.")


# ── Slide 6: Step 2 — Normalisation ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Step 2: Normalising Criteria to 0-1 Scale",
              "Making different units comparable")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 2.5)
add_para(tf, "Problem: criteria have different units and ranges", font_size=18, color=DARK)
add_para(tf, "  Slope: 0-30 degrees", font_size=16, color="#555555")
add_para(tf, "  Distance to grid: 0-50,000 metres", font_size=16, color="#555555")
add_para(tf, "  Flood risk: 0-1 probability", font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Solution: normalise all to [0, 1] where 1 = most suitable",
         font_size=18, bold=True, color=BLUE)

code1 = (
    "# Min-Max normalisation\n"
    "def normalise(arr, higher_is_better=True):\n"
    "    \"\"\"Normalise array to 0-1 scale.\"\"\"\n"
    "    norm = (arr - arr.min()) / (arr.max() - arr.min())\n"
    "    if not higher_is_better:\n"
    "        norm = 1 - norm  # invert: lower raw = higher suitability\n"
    "    return norm\n"
    "\n"
    "# Apply: slope (lower is better for solar panels)\n"
    "slope_norm = normalise(slope, higher_is_better=False)\n"
    "\n"
    "# Apply: solar radiation (higher is better)\n"
    "solar_norm = normalise(solar, higher_is_better=True)\n"
    "\n"
    "# Apply: distance to grid (closer is cheaper)\n"
    "grid_norm = normalise(dist_grid, higher_is_better=False)"
)
add_code_textbox(sl, 0.8, 4.0, 5.5, 3.2, code1, font_size=12)

tf2 = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf2, "Normalisation methods:", font_size=18, bold=True, color=DARK)
add_para(tf2, "", font_size=6)
add_para(tf2, "Min-Max:  x_norm = (x - min) / (max - min)", font_size=15,
         color="#555555", font_name="Consolas")
add_para(tf2, "  Simple, preserves distribution shape", font_size=14, color="#888888")
add_para(tf2, "", font_size=6)
add_para(tf2, "Linear rescale to target range:", font_size=15, color="#555555")
add_para(tf2, "  x_norm = a + (x - min)(b - a) / (max - min)", font_size=14,
         color="#555555", font_name="Consolas")
add_para(tf2, "", font_size=6)
add_para(tf2, "Fuzzy membership functions:", font_size=15, color="#555555")
add_para(tf2, "  Sigmoid, J-shaped, user-defined", font_size=14, color="#888888")
add_para(tf2, "", font_size=10)
add_para(tf2, "Direction matters!", font_size=17, bold=True, color=RED)
add_para(tf2, "  Slope: low values = high suitability (invert)", font_size=15, color="#555555")
add_para(tf2, "  Solar radiation: high values = high suitability (keep)", font_size=15, color="#555555")
add_para(tf2, "  Distance to grid: low values = high suitability (invert)", font_size=15, color="#555555")

add_notes(sl,
    "Normalisation is critical and error-prone.\n"
    "Common mistake: forgetting to invert criteria where lower is better.\n"
    "Emphasise that the direction depends on the decision context.\n"
    "For slope in solar farm siting, flat land is preferred, so low slope = high suitability.\n"
    "For solar radiation, more is better, so no inversion needed.\n"
    "Min-max is simplest and most common. Fuzzy membership functions allow more\n"
    "nuanced relationships (e.g., slope is fine up to 10 degrees, then drops off rapidly).\n"
    "In the lab, students implement normalise() and apply it to all criteria.")


# ── Slide 7: Step 3 — Assigning Weights ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Step 3: Assigning Weights",
              "How important is each criterion relative to others?")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Weight assignment methods:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1. Equal weights", font_size=17, color="#555555")
add_para(tf, "   Simple: w = 1/n for each of n criteria", font_size=15, color="#888888")
add_para(tf, "   When: no basis for differential weighting", font_size=15, color="#888888")
add_para(tf, "", font_size=6)
add_para(tf, "2. Direct assignment (expert judgment)", font_size=17, color="#555555")
add_para(tf, "   Expert assigns percentages that sum to 100%", font_size=15, color="#888888")
add_para(tf, "   Problem: subjective, hard to justify", font_size=15, color="#888888")
add_para(tf, "", font_size=6)
add_para(tf, "3. Ranking methods", font_size=17, color="#555555")
add_para(tf, "   Rank criteria by importance, convert to weights", font_size=15, color="#888888")
add_para(tf, "", font_size=6)
add_para(tf, "4. Analytical Hierarchy Process (AHP)", font_size=17, bold=True, color=BLUE)
add_para(tf, "   Systematic pairwise comparison", font_size=15, color="#888888")
add_para(tf, "   Mathematically derived weights", font_size=15, color="#888888")
add_para(tf, "   Built-in consistency check", font_size=15, color="#888888")

code2 = (
    "# Simple equal weights\n"
    "n_criteria = 5\n"
    "weights_equal = np.ones(n_criteria) / n_criteria\n"
    "# [0.2, 0.2, 0.2, 0.2, 0.2]\n"
    "\n"
    "# Direct assignment\n"
    "weights_expert = np.array([0.30, 0.25, 0.15, 0.15, 0.15])\n"
    "assert np.isclose(weights_expert.sum(), 1.0)\n"
    "\n"
    "# AHP: next slide..."
)
add_code_textbox(sl, 6.8, 1.4, 5.8, 3.5, code2, font_size=12)

add_notes(sl,
    "Transition slide to AHP — the main new content for this lecture.\n"
    "Students already used direct assignment in GISC101. The problem is: how do you\n"
    "justify 'slope is 30% important'? To a planner or resource consent hearing,\n"
    "you need a defensible method.\n"
    "AHP (Saaty, 1980) provides this: instead of assigning weights directly, you make\n"
    "pairwise comparisons ('is slope more important than flood risk for solar siting?').\n"
    "The mathematics then derive weights from your comparisons, and — crucially —\n"
    "check whether your comparisons are logically consistent.")


# ── Slide 8: AHP — Pairwise Comparison ───────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Analytical Hierarchy Process (AHP)",
              "Saaty (1980) — Systematic weight derivation via pairwise comparison")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "How AHP works:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "1. Compare every pair of criteria:", font_size=17, color="#555555")
add_para(tf, "   'How much more important is slope than flood risk?'", font_size=15,
         color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "2. Use Saaty's 1-9 scale:", font_size=17, color="#555555")
add_para(tf, "   1 = equally important", font_size=15, color="#888888")
add_para(tf, "   3 = moderately more important", font_size=15, color="#888888")
add_para(tf, "   5 = strongly more important", font_size=15, color="#888888")
add_para(tf, "   7 = very strongly more important", font_size=15, color="#888888")
add_para(tf, "   9 = extremely more important", font_size=15, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "3. Build comparison matrix (n x n)", font_size=17, color="#555555")
add_para(tf, "   Diagonal = 1, lower triangle = reciprocal of upper", font_size=15, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "4. Compute weights (eigenvector method or geometric mean)", font_size=17, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "5. Check consistency ratio (CR < 0.10)", font_size=17, bold=True, color=RED)

code3 = (
    "# Build AHP matrix\n"
    "A = np.array([\n"
    "    [1,   3,   5,   2,   4],  # Slope\n"
    "    [1/3, 1,   3,   1/2, 2],  # Solar\n"
    "    [1/5, 1/3, 1,   1/4, 1/2],# Grid Dist\n"
    "    [1/2, 2,   4,   1,   3],  # Land Use\n"
    "    [1/4, 1/2, 2,   1/3, 1],  # Flood\n"
    "])\n"
    "\n"
    "# Geometric mean method\n"
    "geo = np.prod(A, axis=1) ** (1/n)\n"
    "weights = geo / geo.sum()"
)
add_code_textbox(sl, 6.8, 1.4, 5.8, 4.0, code3, font_size=12)

add_notes(sl,
    "This is the core new technique in this lecture.\n"
    "Walk through the matrix construction carefully:\n"
    "- Row i, col j: 'How important is criterion i relative to criterion j?'\n"
    "- If i is 3x as important as j, put 3 in (i,j) and 1/3 in (j,i).\n"
    "- Diagonal is always 1 (criterion is equally important as itself).\n"
    "Two methods for deriving weights:\n"
    "1. Eigenvector method: find principal eigenvector of the matrix.\n"
    "2. Geometric mean method: row geometric mean, normalised. Simpler, nearly identical results.\n"
    "The consistency ratio checks if comparisons are logically coherent.\n"
    "If you say A > B > C but then C > A, that is inconsistent.")


# ── Slide 9: AHP Matrix Visualisation ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "AHP: Pairwise Comparison Matrix and Derived Weights")
add_image(sl, os.path.join(FIG_DIR, "L19_ahp_matrix.png"), 0.5, 1.3, width=12.3)

add_notes(sl,
    "Walk through the figure:\n"
    "- Left: the full pairwise comparison matrix. Green cells = criterion in row is\n"
    "  more important. Yellow cells = criterion in row is less important.\n"
    "  Blue diagonal = equal (self-comparison).\n"
    "- Right: the derived weights. Slope gets the highest weight because it was\n"
    "  rated more important than most other criteria.\n"
    "- Note how the weights sum to 1.0 (they are a probability distribution).\n"
    "Key question for students: 'Do these weights make sense for solar farm siting?'\n"
    "This is where domain knowledge meets the mathematics.")


# ── Slide 10: AHP Consistency Ratio ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "AHP: Consistency Ratio",
              "Are your pairwise comparisons logically coherent?")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Why check consistency?", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "If you say:", font_size=17, color="#555555")
add_para(tf, "  'Slope is 3x more important than solar'", font_size=16, color="#555555")
add_para(tf, "  'Solar is 3x more important than flood'", font_size=16, color="#555555")
add_para(tf, "  Then logically: slope should be ~9x more important than flood",
         font_size=16, color=BLUE)
add_para(tf, "", font_size=8)
add_para(tf, "If you instead said slope is only 2x more important than flood,",
         font_size=16, color="#555555")
add_para(tf, "your comparisons are inconsistent.", font_size=16, bold=True, color=RED)
add_para(tf, "", font_size=10)
add_para(tf, "Consistency Ratio (CR):", font_size=18, bold=True, color=DARK)
add_para(tf, "  CR < 0.10 : acceptable consistency", font_size=16, color="#2d6a4f")
add_para(tf, "  CR > 0.10 : revise your comparisons", font_size=16, color=RED)

code4 = (
    "# Consistency check\n"
    "def ahp_consistency(A, weights):\n"
    "    n = len(weights)\n"
    "    # Random index (Saaty)\n"
    "    RI = {1:0, 2:0, 3:0.58, 4:0.90,\n"
    "          5:1.12, 6:1.24, 7:1.32}\n"
    "    # Weighted sum vector\n"
    "    Aw = A @ weights\n"
    "    # Consistency vector\n"
    "    cv = Aw / weights\n"
    "    # Lambda max\n"
    "    lambda_max = cv.mean()\n"
    "    # Consistency index\n"
    "    CI = (lambda_max - n) / (n - 1)\n"
    "    # Consistency ratio\n"
    "    CR = CI / RI[n]\n"
    "    return CR\n"
    "\n"
    "cr = ahp_consistency(A, weights)\n"
    "print(f'CR = {cr:.3f}')\n"
    "# CR < 0.10 => acceptable"
)
add_code_textbox(sl, 6.8, 1.4, 5.8, 5.0, code4, font_size=12)

add_notes(sl,
    "The consistency ratio is what makes AHP scientifically defensible.\n"
    "Without it, AHP is just 'structured guessing.' With it, you can demonstrate\n"
    "that your judgments are logically coherent.\n"
    "Walk through the algorithm:\n"
    "1. Multiply the comparison matrix by the weight vector.\n"
    "2. Divide element-wise by weights to get consistency vector.\n"
    "3. Lambda_max = mean of consistency vector (should be close to n).\n"
    "4. CI = (lambda_max - n) / (n - 1).\n"
    "5. CR = CI / RI, where RI is from Saaty's random index table.\n"
    "If CR > 0.10, you must go back and revise your pairwise comparisons.")


# ── Slide 11: Step 4 — Weighted Overlay ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Step 4: Weighted Overlay — Combining Layers",
              "S = w1*c1 + w2*c2 + ... + wn*cn")

code5 = (
    "# Weighted overlay: the core of MCDA\n"
    "# All layers normalised to 0-1, all weights sum to 1\n"
    "\n"
    "criteria = np.array([\n"
    "    slope_norm,        # shape: (100, 100)\n"
    "    solar_norm,        # shape: (100, 100)\n"
    "    grid_dist_norm,    # shape: (100, 100)\n"
    "    land_use_norm,     # shape: (100, 100)\n"
    "    flood_risk_norm,   # shape: (100, 100)\n"
    "])  # shape: (5, 100, 100)\n"
    "\n"
    "weights = np.array([0.35, 0.20, 0.10, 0.22, 0.13])\n"
    "\n"
    "# Weighted sum: broadcast weights across spatial dimensions\n"
    "suitability = np.tensordot(weights, criteria, axes=(0, 0))\n"
    "# Equivalent to:\n"
    "#   suitability = sum(w * c for w, c in zip(weights, criteria))\n"
    "\n"
    "# Result: suitability map (100, 100) with values 0 to 1\n"
    "print(f'Suitability range: {suitability.min():.2f} - {suitability.max():.2f}')"
)
add_code_textbox(sl, 0.8, 1.4, 6.0, 5.5, code5, font_size=13)

tf = add_rich_textbox(sl, 7.2, 1.4, 5.5, 5.5)
add_para(tf, "What this does:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "For each pixel in the raster grid:", font_size=17, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "  suitability[i,j] =", font_size=15, color="#555555", font_name="Consolas")
add_para(tf, "    0.35 * slope_norm[i,j] +", font_size=15, color="#555555", font_name="Consolas")
add_para(tf, "    0.20 * solar_norm[i,j] +", font_size=15, color="#555555", font_name="Consolas")
add_para(tf, "    0.10 * grid_dist_norm[i,j] +", font_size=15, color="#555555", font_name="Consolas")
add_para(tf, "    0.22 * land_use_norm[i,j] +", font_size=15, color="#555555", font_name="Consolas")
add_para(tf, "    0.13 * flood_risk_norm[i,j]", font_size=15, color="#555555", font_name="Consolas")
add_para(tf, "", font_size=10)
add_para(tf, "Key properties:", font_size=17, bold=True, color=DARK)
add_para(tf, "  - Weights sum to 1.0", font_size=16, color="#555555")
add_para(tf, "  - All criteria on same 0-1 scale", font_size=16, color="#555555")
add_para(tf, "  - Result: composite suitability score per pixel", font_size=16, color="#555555")
add_para(tf, "  - Higher = more suitable", font_size=16, color="#555555")

add_notes(sl,
    "This is computationally simple but conceptually powerful.\n"
    "It is just a weighted average of normalised scores for each pixel.\n"
    "The numpy implementation is elegant: use tensordot or list comprehension.\n"
    "Emphasise that np.tensordot(weights, criteria, axes=(0,0)) is the efficient way —\n"
    "it broadcasts the weight multiplication across the entire spatial grid.\n"
    "Compare to GISC101 where students typed this into the raster calculator manually.\n"
    "Now: change weights, re-run one line of code. In QGIS: re-type the entire expression.")


# ── Slide 12: Sensitivity Analysis — Concept ─────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Sensitivity Analysis",
              "How robust are results to weight changes?")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "The critical question:", font_size=18, bold=True, color=RED)
add_para(tf, '"Does my best site change if I adjust the weights?"',
         font_size=17, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Why it matters:", font_size=18, bold=True, color=DARK)
add_para(tf, "  - Weights are subjective (even with AHP)", font_size=16, color="#555555")
add_para(tf, "  - Stakeholders may disagree", font_size=16, color="#555555")
add_para(tf, "  - Data has uncertainty", font_size=16, color="#555555")
add_para(tf, "  - A 'robust' result holds across weight variations", font_size=16, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "One-at-a-time (OAT) approach:", font_size=18, bold=True, color=DARK)
add_para(tf, "  1. Vary one weight from 0 to 1", font_size=16, color="#555555")
add_para(tf, "  2. Redistribute remaining weight proportionally", font_size=16, color="#555555")
add_para(tf, "  3. Plot how site rankings change", font_size=16, color="#555555")
add_para(tf, "  4. Repeat for each criterion", font_size=16, color="#555555")

code6 = (
    "# Sensitivity analysis: vary slope weight\n"
    "base_w = np.array([0.35, 0.20, 0.10, 0.22, 0.13])\n"
    "results = []\n"
    "\n"
    "for w_slope in np.linspace(0, 0.7, 50):\n"
    "    # Redistribute remaining weight\n"
    "    remaining = 1.0 - w_slope\n"
    "    other_w = base_w[1:] / base_w[1:].sum() * remaining\n"
    "    w = np.array([w_slope, *other_w])\n"
    "\n"
    "    suit = np.tensordot(w, criteria, axes=(0,0))\n"
    "    # Track score of each candidate site\n"
    "    site_scores = [suit[r, c] for r, c in sites]\n"
    "    results.append(site_scores)\n"
    "\n"
    "# Plot: x = slope weight, y = site scores"
)
add_code_textbox(sl, 6.8, 1.4, 5.8, 5.0, code6, font_size=12)

add_notes(sl,
    "Sensitivity analysis is what separates a student exercise from a professional analysis.\n"
    "Without it, your MCDA result is a single 'best guess.' With it, you show the\n"
    "decision-maker: 'This site is best across a wide range of plausible weights,\n"
    "OR this site is only best if slope has weight > 0.3.'\n"
    "The OAT approach is simplest: vary one weight, keep others proportional.\n"
    "More advanced: Monte Carlo simulation with random weight vectors.\n"
    "In the lab, students implement the OAT approach and create the sensitivity plot.")


# ── Slide 13: Sensitivity Plot ───────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Sensitivity Plot: How Rankings Change with Weights")
add_image(sl, os.path.join(FIG_DIR, "L19_sensitivity.png"), 0.5, 1.3, width=12.3)

tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.2)
add_para(tf, "Key insight: if lines cross, the 'best' site depends on how you weight that criterion. "
             "If no crossings occur, the result is robust to weight uncertainty.",
         font_size=16, bold=True, color=BLUE)

add_notes(sl,
    "Walk through the plot:\n"
    "- X-axis: weight assigned to slope criterion (0 to 0.7).\n"
    "- Y-axis: suitability score for each candidate site.\n"
    "- Dashed line: baseline weight from AHP.\n"
    "- Where lines cross: the ranking of sites changes.\n"
    "- Sites with steep slopes (Site E, Site B) are more sensitive to slope weight.\n"
    "Key message: if your top site is best across most of the weight range,\n"
    "you can be confident in the recommendation. If it is only best in a\n"
    "narrow range, caveat the result.")


# ── Slide 14: Scenario Modelling ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Scenario Modelling",
              "Comparing alternative weight sets for different stakeholder priorities")

tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 1.8)
add_para(tf, "Instead of one set of weights, define multiple scenarios representing "
             "different stakeholder values:", font_size=18, color=DARK)

code7 = (
    "scenarios = {\n"
    "    'Green Energy Priority': {\n"
    "        'slope': 0.15, 'solar': 0.40, 'grid': 0.15,\n"
    "        'land': 0.15, 'flood': 0.15\n"
    "    },\n"
    "    'Low Cost Priority': {\n"
    "        'slope': 0.20, 'solar': 0.15, 'grid': 0.40,\n"
    "        'land': 0.15, 'flood': 0.10\n"
    "    },\n"
    "    'Low Risk Priority': {\n"
    "        'slope': 0.10, 'solar': 0.10, 'grid': 0.10,\n"
    "        'land': 0.20, 'flood': 0.50\n"
    "    },\n"
    "}\n"
    "\n"
    "for name, weights in scenarios.items():\n"
    "    w = np.array(list(weights.values()))\n"
    "    suitability = np.tensordot(w, criteria, axes=(0,0))\n"
    "    plot_suitability_map(suitability, title=name)"
)
add_code_textbox(sl, 0.8, 3.4, 11.5, 3.8, code7, font_size=13)

add_notes(sl,
    "Scenario modelling is a powerful communication tool.\n"
    "Instead of arguing about which weights are 'correct,' present all scenarios\n"
    "and let decision-makers see the implications of each value system.\n"
    "Three scenarios here:\n"
    "- Green Energy: maximise solar output (high solar weight).\n"
    "- Low Cost: minimise infrastructure cost (high grid distance weight).\n"
    "- Low Risk: avoid hazards (high flood weight).\n"
    "Each produces a different suitability map, and potentially a different 'best' site.\n"
    "This is how professional planning consultants present MCDA results.")


# ── Slide 15: Scenario Comparison Figure ─────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Scenario Comparison Maps")
add_image(sl, os.path.join(FIG_DIR, "L19_scenario_comparison.png"), 0.3, 1.3, width=12.5)

tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.2)
add_para(tf, "Stars mark the optimal location under each scenario. Different values lead "
             "to different spatial recommendations — this is the power of transparent MCDA.",
         font_size=16, bold=True, color=BLUE)

add_notes(sl,
    "Three maps, three scenarios, three different optimal locations.\n"
    "Key discussion points:\n"
    "- Green Energy: the optimal site has maximum solar exposure.\n"
    "- Low Cost: the optimal site is closest to existing grid infrastructure.\n"
    "- Low Risk: the optimal site avoids flood zones entirely.\n"
    "The maps make the trade-offs visually obvious. This is much more powerful\n"
    "than a table of numbers.\n"
    "Class discussion: 'Which scenario would YOU prioritise, and why?'\n"
    "This links to L18's environmental justice themes — whose values dominate?")


# ── Slide 16: Radar Charts for Trade-off Visualisation ───────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Visualising Trade-Offs: Radar Charts",
              "Comparing candidate sites across all criteria simultaneously")
add_image(sl, os.path.join(FIG_DIR, "L19_radar_chart.png"), 3.0, 1.2, width=7.5)

add_notes(sl,
    "The radar (spider) chart shows each site's score across all criteria.\n"
    "Key reading:\n"
    "- Site A (plains): excellent slope and visual impact, but poor flood safety.\n"
    "- Site B (hillside): excellent solar radiation and flood safety, but poor slope.\n"
    "- Site C (terrace): balanced across all criteria — 'jack of all trades.'\n"
    "Discussion: is it better to have one outstanding criterion or balance across all?\n"
    "This depends on whether criteria have minimum thresholds (constraints)\n"
    "or are purely compensatory (trade-offs allowed).\n"
    "Students will create these in the lab using matplotlib's polar axes.")


# ── Slide 17: Constraints vs Factors ─────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Constraints vs Factors",
              "Boolean exclusion zones vs continuous suitability")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Factors (continuous):", font_size=18, bold=True, color=TEAL)
add_para(tf, "  Scored 0-1, contribute to suitability", font_size=16, color="#555555")
add_para(tf, "  Example: distance to grid (closer = better)", font_size=16, color="#555555")
add_para(tf, "  Allow trade-offs between criteria", font_size=16, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Constraints (boolean):", font_size=18, bold=True, color=RED)
add_para(tf, "  Binary: suitable (1) or excluded (0)", font_size=16, color="#555555")
add_para(tf, "  Example: cannot build on protected land", font_size=16, color="#555555")
add_para(tf, "  No trade-offs — hard boundaries", font_size=16, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Best practice: apply constraints first to mask out excluded areas, "
             "then apply weighted overlay to remaining pixels.",
         font_size=17, bold=True, color=BLUE)

code8 = (
    "# Apply constraints before MCDA\n"
    "# Boolean masks: 1 = allowed, 0 = excluded\n"
    "constraint_protected = (land_use != 'DOC_reserve')\n"
    "constraint_urban = (land_use != 'urban')\n"
    "constraint_slope = (slope_deg < 25)  # too steep\n"
    "constraint_water = (dist_water > 100)  # setback\n"
    "\n"
    "# Combine all constraints\n"
    "feasible = (constraint_protected &\n"
    "            constraint_urban &\n"
    "            constraint_slope &\n"
    "            constraint_water)\n"
    "\n"
    "# Apply to suitability map\n"
    "suitability_constrained = suitability * feasible\n"
    "# Excluded areas = 0"
)
add_code_textbox(sl, 6.8, 1.4, 5.8, 5.0, code8, font_size=12)

add_notes(sl,
    "Important distinction that students often miss:\n"
    "- Factors allow compensation: a poor score on one criterion can be offset by\n"
    "  a good score on another.\n"
    "- Constraints are absolute: no amount of 'goodness' elsewhere makes up for\n"
    "  being on DOC conservation land.\n"
    "In practice, most MCDA analyses use both:\n"
    "1. First, apply constraints to eliminate impossible locations.\n"
    "2. Then, apply weighted overlay to rank the remaining feasible sites.\n"
    "The code is simple: multiply the suitability map by a boolean mask.\n"
    "Excluded pixels become 0 regardless of their factor scores.")


# ── Slide 18: MCDA in Practice — NZ Context ─────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "MCDA in Practice: NZ Applications")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Real-world applications in NZ:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Environment Canterbury (ECAN):", font_size=17, bold=True, color=TEAL)
add_para(tf, "  Waste facility siting with community input", font_size=15, color="#555555")
add_para(tf, "  Water allocation zone prioritisation", font_size=15, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Waka Kotahi / NZTA:", font_size=17, bold=True, color=TEAL)
add_para(tf, "  Route corridor evaluation for new highways", font_size=15, color="#555555")
add_para(tf, "  Bridge replacement priority ranking", font_size=15, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Ministry for the Environment:", font_size=17, bold=True, color=TEAL)
add_para(tf, "  National Policy Statement on freshwater priorities", font_size=15, color="#555555")
add_para(tf, "  Climate adaptation investment targeting", font_size=15, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Department of Conservation:", font_size=17, bold=True, color=TEAL)
add_para(tf, "  Predator control area prioritisation", font_size=15, color="#555555")
add_para(tf, "  Habitat restoration site selection", font_size=15, color="#555555")

tf2 = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf2, "Cultural considerations:", font_size=18, bold=True, color=DARK)
add_para(tf2, "", font_size=6)
add_para(tf2, "MCDA must integrate Te Ao Maori perspectives:", font_size=17, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "  Kaitiakitanga — guardianship, not just 'environmental criteria'",
         font_size=15, color="#555555")
add_para(tf2, "  Wahi tapu — sacred sites as absolute constraints", font_size=15, color="#555555")
add_para(tf2, "  Mahinga kai — customary food gathering areas", font_size=15, color="#555555")
add_para(tf2, "  Matauranga Maori — traditional knowledge as valid criteria",
         font_size=15, color="#555555")
add_para(tf2, "", font_size=10)
add_para(tf2, "These are not just 'additional criteria' to be weighted —",
         font_size=17, bold=True, color=RED)
add_para(tf2, "they may represent fundamentally different value frameworks "
              "that the weighted-sum model cannot capture.",
         font_size=16, color="#555555")
add_para(tf2, "", font_size=10)
add_para(tf2, "Ethical responsibility: consult iwi early, co-design criteria, "
              "respect data sovereignty.",
         font_size=16, bold=True, color=BLUE)

add_notes(sl,
    "Ground the technical content in NZ reality.\n"
    "Key points:\n"
    "1. MCDA is widely used by NZ government agencies for spatial planning.\n"
    "2. But the standard weighted-sum approach has limitations when dealing with\n"
    "   values that are not commensurable (cannot be traded off).\n"
    "3. Wahi tapu is an absolute constraint, not a factor to be weighted against cost.\n"
    "4. Matauranga Maori may include knowledge not representable as a GIS layer.\n"
    "5. This links back to L18's environmental justice themes.\n"
    "The professional expectation in NZ: any spatial analysis for resource consent\n"
    "must demonstrate meaningful engagement with mana whenua.")


# ── Slide 19: Lab Preview ───────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Lab 19: MCDA in Python",
              "Hands-on implementation of the full MCDA workflow")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "What you will build:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "1. Create synthetic Canterbury criteria layers", font_size=16, color="#555555")
add_para(tf, "   (slope, solar radiation, grid distance, land use, flood risk)",
         font_size=14, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "2. Normalise all layers to 0-1 scale", font_size=16, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3. Build AHP pairwise comparison matrix", font_size=16, color="#555555")
add_para(tf, "   Compute weights and check consistency ratio", font_size=14, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "4. Weighted overlay to create suitability map", font_size=16, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "5. Sensitivity analysis: vary one weight and plot", font_size=16, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "6. Scenario comparison: 3 alternative weight sets", font_size=16, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "7. Radar chart comparing top candidate sites", font_size=16, color="#555555")

tf2 = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf2, "Exercises:", font_size=18, bold=True, color=DARK)
add_para(tf2, "", font_size=6)
add_para(tf2, "Exercise 1:", font_size=17, bold=True, color=RED)
add_para(tf2, "Add a new criterion (distance to road) and rerun the full analysis. "
              "How do the results change?",
         font_size=15, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Exercise 2:", font_size=17, bold=True, color=RED)
add_para(tf2, "Create a radar chart comparing the top 3 sites across all criteria. "
              "Which site provides the best balance?",
         font_size=15, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Extension (600-level):", font_size=17, bold=True, color=TEAL)
add_para(tf2, "Implement Monte Carlo sensitivity analysis: generate 1000 random weight "
              "vectors and plot the distribution of 'best site' results. What percentage "
              "of the time is each site ranked #1?",
         font_size=15, color="#555555")

add_notes(sl,
    "Preview the lab so students know what to expect.\n"
    "The lab uses synthetic data so no downloads are needed.\n"
    "Key progression:\n"
    "- Steps 1-4: implement what we covered in the lecture.\n"
    "- Steps 5-6: sensitivity analysis and scenarios — the 'professional' part.\n"
    "- Step 7: visualisation for communication.\n"
    "The exercises push students to extend the analysis independently.\n"
    "The 600-level extension introduces Monte Carlo methods — appropriate for\n"
    "graduate students who may use this in thesis work.")


# ── Slide 20: Summary and Next Lecture ───────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 0.5, 11.5, 0.8, "Summary: Key Takeaways", font_size=32,
            bold=True, color=WHITE)

tf = add_rich_textbox(sl, 0.8, 1.6, 11.5, 3.5)
add_para(tf, "1. MCDA combines multiple spatial criteria into a suitability map using "
             "weighted overlay (S = sum of wi * ci)",
         font_size=18, color=WHITE)
add_para(tf, "", font_size=6)
add_para(tf, "2. AHP provides a systematic, defensible method for deriving weights from "
             "pairwise comparisons, with a built-in consistency check",
         font_size=18, color=WHITE)
add_para(tf, "", font_size=6)
add_para(tf, "3. Sensitivity analysis tests robustness — does the 'best' answer change "
             "when weights shift? This is essential for credible analysis",
         font_size=18, color=WHITE)
add_para(tf, "", font_size=6)
add_para(tf, "4. Scenario modelling presents multiple value systems transparently, "
             "supporting democratic decision-making",
         font_size=18, color=WHITE)
add_para(tf, "", font_size=6)
add_para(tf, "5. In NZ practice, MCDA must integrate Te Ao Maori perspectives — "
             "some values cannot be reduced to weighted factors",
         font_size=18, color=WHITE)

tf2 = add_rich_textbox(sl, 0.8, 5.5, 11.5, 1.5)
add_para(tf2, "Next: L20 — Capstone Project Workshop", font_size=22, bold=True, color=TEAL)
add_para(tf2, "Bring your project ideas. We will design end-to-end spatial analytics pipelines "
              "and begin the capstone project.",
         font_size=16, color="#aabbc8")

add_notes(sl,
    "Recap the five key takeaways.\n"
    "1. Weighted overlay — the mechanical computation.\n"
    "2. AHP — the defensible weight derivation.\n"
    "3. Sensitivity — the robustness testing.\n"
    "4. Scenarios — the communication tool.\n"
    "5. Ethics — the responsibility.\n"
    "Preview L20: the final lecture is a workshop where students begin their\n"
    "capstone project. They should come with an idea for a spatial problem.\n"
    "The capstone integrates everything from the course: programmatic mapping (M1),\n"
    "cloud/remote sensing data (M2), spatial analysis (M3), ML (M4), and\n"
    "sustainability/decision analysis (M5).")


# ════════════════════════════════════════════════════════════════════════════
# SAVE
# ════════════════════════════════════════════════════════════════════════════

out_path = os.path.join(SCRIPT_DIR, "L19_MCDA_Python.pptx")
prs.save(out_path)
print(f"Saved: {out_path}")
print(f"Total slides: {len(prs.slides)}")
