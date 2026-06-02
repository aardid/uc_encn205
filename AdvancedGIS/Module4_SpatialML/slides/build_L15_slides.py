"""
Build Lecture 15: Susceptibility & Suitability Mapping
Advanced GIS Module — Machine Learning for Spatial Data (400/600-level)

Generates:
  - Figures as PNG in slides/figures/L15_*.png
  - PowerPoint: slides/L15_Susceptibility_Suitability_Mapping.pptx (~20 slides)

Prerequisites: Students have completed L13-L14 (spatial ML intro, feature engineering,
spatial CV, random forests, gradient boosting, classification).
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

def fig_susceptibility_workflow():
    """Workflow diagram: inventory + features -> train -> probability map."""
    fig, ax = plt.subplots(figsize=(12, 5))
    ax.set_xlim(0, 14)
    ax.set_ylim(0, 6)
    ax.axis("off")

    # Stage boxes
    stages = [
        (1.5, 3.0, "Landslide\nInventory", "#e74c3c", 2.2, 1.2),
        (1.5, 1.0, "Terrain &\nEnvironmental\nFeatures", TEAL, 2.2, 1.4),
        (5.5, 2.2, "Training\nDataset\n(+/- labels)", BLUE, 2.2, 1.6),
        (9.0, 2.2, "Random Forest\nClassifier", "#6c3483", 2.2, 1.6),
        (12.5, 2.2, "Susceptibility\nProbability\nMap", "#28a745", 2.2, 1.6),
    ]

    for x, y, text, color, w, h in stages:
        box = FancyBboxPatch((x - w/2, y - h/2), w, h,
                             boxstyle="round,pad=0.15", facecolor=color, alpha=0.85,
                             edgecolor="white", linewidth=2)
        ax.add_patch(box)
        ax.text(x, y, text, ha="center", va="center", fontsize=10,
                fontweight="bold", color="white")

    # Arrows
    arrow_kw = dict(arrowstyle="-|>", color="#555555", lw=2,
                    connectionstyle="arc3,rad=0.0")
    # Inventory -> Training
    ax.annotate("", xy=(4.4, 2.8), xytext=(2.6, 3.0),
                arrowprops=arrow_kw)
    # Features -> Training
    ax.annotate("", xy=(4.4, 2.2), xytext=(2.6, 1.5),
                arrowprops=arrow_kw)
    # Training -> RF
    ax.annotate("", xy=(7.9, 3.0), xytext=(6.6, 3.0),
                arrowprops=arrow_kw)
    # RF -> Map
    ax.annotate("", xy=(11.4, 3.0), xytext=(10.1, 3.0),
                arrowprops=arrow_kw)

    # Labels below boxes
    ax.text(1.5, 4.5, "DATA", ha="center", fontsize=9, color="#999999",
            fontstyle="italic", fontweight="bold")
    ax.text(5.5, 4.3, "PREPARE", ha="center", fontsize=9, color="#999999",
            fontstyle="italic", fontweight="bold")
    ax.text(9.0, 4.3, "MODEL", ha="center", fontsize=9, color="#999999",
            fontstyle="italic", fontweight="bold")
    ax.text(12.5, 4.3, "PREDICT", ha="center", fontsize=9, color="#999999",
            fontstyle="italic", fontweight="bold")

    # Feature examples
    features = ["Slope", "Aspect", "Curvature", "TWI", "Geology",
                "Rainfall", "Dist. to fault"]
    for i, f in enumerate(features):
        ax.text(0.2, 1.8 - i * 0.25, f"  {f}", fontsize=7, color="#555555",
                fontfamily="monospace")

    ax.set_title("Susceptibility Mapping Workflow", fontsize=16,
                 fontweight="bold", color=BLUE, pad=15)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L15_susceptibility_workflow.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_feature_selection():
    """Correlation matrix heatmap with multicollinearity highlighted."""
    np.random.seed(42)
    features = ["Slope", "Aspect", "Curvature", "TWI", "Rainfall",
                "Dist_Fault", "Elevation", "Slope_Len"]

    n = len(features)
    # Build a realistic correlation matrix
    corr = np.eye(n)
    # Set specific correlations
    pairs = {
        (0, 6): 0.85,   # Slope-Elevation (high)
        (0, 7): 0.92,   # Slope-Slope_Length (very high - multicollinear)
        (0, 2): 0.65,   # Slope-Curvature
        (0, 3): -0.55,  # Slope-TWI
        (2, 3): -0.48,  # Curvature-TWI
        (4, 3): 0.35,   # Rainfall-TWI
        (4, 6): 0.40,   # Rainfall-Elevation
        (5, 6): -0.20,  # Dist_Fault-Elevation
        (1, 2): 0.15,   # Aspect-Curvature
        (1, 4): 0.05,   # Aspect-Rainfall
        (6, 7): 0.78,   # Elevation-Slope_Length
        (3, 7): -0.50,  # TWI-Slope_Length
        (2, 7): 0.58,   # Curvature-Slope_Length
    }
    for (i, j), v in pairs.items():
        corr[i, j] = v
        corr[j, i] = v

    fig, ax = plt.subplots(figsize=(8, 7))
    im = ax.imshow(corr, cmap="RdBu_r", vmin=-1, vmax=1, aspect="equal")

    ax.set_xticks(range(n))
    ax.set_yticks(range(n))
    ax.set_xticklabels(features, rotation=45, ha="right", fontsize=9)
    ax.set_yticklabels(features, fontsize=9)

    # Annotate values
    for i in range(n):
        for j in range(n):
            val = corr[i, j]
            color = "white" if abs(val) > 0.6 else "black"
            weight = "bold" if abs(val) > 0.75 else "normal"
            ax.text(j, i, f"{val:.2f}", ha="center", va="center",
                    fontsize=8, color=color, fontweight=weight)

    # Highlight multicollinear pair
    rect = plt.Rectangle((6.5, -0.5), 1.1, 1.1, linewidth=3,
                          edgecolor=RED, facecolor="none", linestyle="--")
    ax.add_patch(rect)
    ax.annotate("VIF > 10\nRemove one!",
                xy=(7.5, 0.5), xytext=(8.5, 2.0),
                fontsize=10, fontweight="bold", color=RED,
                arrowprops=dict(arrowstyle="-|>", color=RED, lw=1.5))

    cbar = plt.colorbar(im, ax=ax, shrink=0.8, label="Pearson Correlation")
    ax.set_title("Feature Correlation Matrix\nIdentifying Multicollinearity",
                 fontsize=14, fontweight="bold", color=BLUE)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L15_feature_selection.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_partial_dependence():
    """PDP plots showing effect of slope and rainfall on susceptibility."""
    fig, axes = plt.subplots(1, 2, figsize=(12, 5))

    # Slope PDP
    slope = np.linspace(0, 60, 100)
    pdp_slope = 1 / (1 + np.exp(-0.15 * (slope - 25)))  # sigmoid
    axes[0].plot(slope, pdp_slope, color=BLUE, linewidth=3)
    axes[0].fill_between(slope, pdp_slope - 0.05, pdp_slope + 0.05,
                         alpha=0.2, color=BLUE)
    axes[0].set_xlabel("Slope (degrees)", fontsize=12)
    axes[0].set_ylabel("Partial Dependence\n(Susceptibility Probability)", fontsize=11)
    axes[0].set_title("Effect of Slope", fontsize=14, fontweight="bold", color=BLUE)
    axes[0].axhline(y=0.5, color="#cccccc", linestyle="--", linewidth=1)
    axes[0].set_ylim(-0.05, 1.05)
    axes[0].grid(True, alpha=0.3)

    # Annotate threshold
    axes[0].annotate("Threshold ~25 deg",
                     xy=(25, 0.5), xytext=(35, 0.3),
                     fontsize=10, color=RED, fontweight="bold",
                     arrowprops=dict(arrowstyle="-|>", color=RED, lw=1.5))

    # Rainfall PDP
    rainfall = np.linspace(400, 2000, 100)
    pdp_rain = 0.15 + 0.6 * (1 / (1 + np.exp(-0.005 * (rainfall - 1200))))
    axes[1].plot(rainfall, pdp_rain, color=TEAL, linewidth=3)
    axes[1].fill_between(rainfall, pdp_rain - 0.04, pdp_rain + 0.04,
                         alpha=0.2, color=TEAL)
    axes[1].set_xlabel("Mean Annual Rainfall (mm)", fontsize=12)
    axes[1].set_ylabel("Partial Dependence\n(Susceptibility Probability)", fontsize=11)
    axes[1].set_title("Effect of Rainfall", fontsize=14, fontweight="bold", color=TEAL)
    axes[1].axhline(y=0.5, color="#cccccc", linestyle="--", linewidth=1)
    axes[1].set_ylim(-0.05, 1.05)
    axes[1].grid(True, alpha=0.3)

    fig.suptitle("Partial Dependence Plots (PDP)", fontsize=16,
                 fontweight="bold", color=DARK, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L15_partial_dependence.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_shap():
    """SHAP beeswarm plot example (synthetic)."""
    np.random.seed(123)
    features = ["Slope", "Rainfall", "TWI", "Curvature", "Dist_Fault",
                "Elevation", "Geology", "Aspect"]
    n_samples = 150
    n_features = len(features)

    fig, ax = plt.subplots(figsize=(10, 6))

    for i, feat in enumerate(features):
        # Generate synthetic SHAP values with decreasing importance
        importance = max(0.5 - i * 0.06, 0.05)
        shap_vals = np.random.normal(0, importance, n_samples)
        # Feature values for coloring
        feat_vals = np.random.uniform(0, 1, n_samples)
        y_jitter = np.random.normal(i, 0.15, n_samples)

        scatter = ax.scatter(shap_vals, y_jitter, c=feat_vals, cmap="coolwarm",
                            s=12, alpha=0.6, edgecolors="none",
                            vmin=0, vmax=1)

    ax.set_yticks(range(n_features))
    ax.set_yticklabels(features, fontsize=11)
    ax.set_xlabel("SHAP Value (impact on model output)", fontsize=12)
    ax.axvline(x=0, color="#cccccc", linewidth=1, linestyle="-")
    ax.set_title("SHAP Feature Importance (Beeswarm Plot)", fontsize=14,
                 fontweight="bold", color=BLUE)
    ax.grid(True, axis="x", alpha=0.3)

    cbar = plt.colorbar(scatter, ax=ax, shrink=0.6, pad=0.02)
    cbar.set_label("Feature Value\n(Low to High)", fontsize=10)

    # Annotation
    ax.text(0.55, 0.3, "Positive SHAP = pushes\nprediction toward landslide",
            fontsize=9, color=RED, fontweight="bold",
            transform=ax.transAxes)
    ax.text(0.02, 0.3, "Negative SHAP = pushes\nprediction toward stable",
            fontsize=9, color=BLUE, fontweight="bold",
            transform=ax.transAxes)

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L15_shap.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_suitability():
    """Probability map x constraint mask = suitability map."""
    np.random.seed(42)
    from scipy.ndimage import gaussian_filter
    grid_size = 50

    # Susceptibility probability map
    prob = np.random.rand(grid_size, grid_size)
    prob = gaussian_filter(prob, sigma=5)
    prob = (prob - prob.min()) / (prob.max() - prob.min())

    # Constraint mask (water bodies + urban)
    mask = np.ones((grid_size, grid_size))
    # Water body (rectangle)
    mask[35:45, 5:15] = 0
    # Urban area (rectangle)
    mask[10:25, 30:45] = 0

    # Suitability = probability * mask
    suitability = prob * mask

    fig, axes = plt.subplots(1, 3, figsize=(15, 5))

    # Panel 1: Probability
    im1 = axes[0].imshow(prob, cmap="YlOrRd", vmin=0, vmax=1, aspect="equal")
    axes[0].set_title("Susceptibility\nProbability", fontsize=14,
                      fontweight="bold", color=BLUE)
    plt.colorbar(im1, ax=axes[0], shrink=0.7, label="P(landslide)")
    axes[0].set_xticks([])
    axes[0].set_yticks([])

    # Panel 2: Constraint mask
    cmap_mask = plt.cm.colors.ListedColormap(["#cccccc", "#28a745"])
    im2 = axes[1].imshow(mask, cmap=cmap_mask, vmin=0, vmax=1, aspect="equal")
    axes[1].set_title("Constraint Mask\n(1=valid, 0=excluded)", fontsize=14,
                      fontweight="bold", color=BLUE)
    axes[1].set_xticks([])
    axes[1].set_yticks([])
    # Labels
    axes[1].text(10, 40, "Water", ha="center", va="center", fontsize=10,
                 fontweight="bold", color="white",
                 bbox=dict(boxstyle="round", facecolor="#555555", alpha=0.8))
    axes[1].text(37, 17, "Urban", ha="center", va="center", fontsize=10,
                 fontweight="bold", color="white",
                 bbox=dict(boxstyle="round", facecolor="#555555", alpha=0.8))

    # Panel 3: Suitability
    im3 = axes[2].imshow(suitability, cmap="YlOrRd", vmin=0, vmax=1, aspect="equal")
    axes[2].set_title("Suitability Map\n(Prob x Constraints)", fontsize=14,
                      fontweight="bold", color=BLUE)
    plt.colorbar(im3, ax=axes[2], shrink=0.7, label="Suitability Score")
    axes[2].set_xticks([])
    axes[2].set_yticks([])

    # Operator symbols between panels
    fig.text(0.35, 0.5, r"$\times$", fontsize=36, fontweight="bold",
             ha="center", va="center", color="#888888")
    fig.text(0.65, 0.5, "=", fontsize=36, fontweight="bold",
             ha="center", va="center", color="#888888")

    fig.suptitle("From Susceptibility to Suitability", fontsize=16,
                 fontweight="bold", color=DARK, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L15_suitability.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


# Generate all figures
print("Generating L15 figures...")
fig_susceptibility_workflow()
print("  L15_susceptibility_workflow.png")
fig_feature_selection()
print("  L15_feature_selection.png")
fig_partial_dependence()
print("  L15_partial_dependence.png")
fig_shap()
print("  L15_shap.png")
fig_suitability()
print("  L15_suitability.png")
print("All L15 figures generated.\n")


# ════════════════════════════════════════════════════════════════════════════
# PART 2: BUILD POWERPOINT
# ════════════════════════════════════════════════════════════════════════════

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

SLIDE_W = prs.slide_width
SLIDE_H = prs.slide_height


# -- Helper functions ──────────────────────────────────────────────────────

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

# -- Slide 1: Title slide ─────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 0.8, 11.5, 0.8, "MACHINE LEARNING FOR SPATIAL DATA", font_size=20,
            bold=True, color="#aabbc8", alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 1.6, 11.5, 1.2, "Susceptibility & Suitability Mapping",
            font_size=44, bold=True, color=WHITE, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 3.2, 11.5, 1.0,
            "L15 --- Hazard Mapping with Machine Learning",
            font_size=28, color=TEAL, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 5.0, 11.5, 0.5,
            "University of Canterbury  |  Te Whare Wananga o Waitaha",
            font_size=14, color="#667788")
add_textbox(sl, 0.8, 5.6, 11.5, 0.5,
            "400/600-level  |  Module 4: Spatial ML  |  Prerequisites: L13-L14",
            font_size=14, color="#667788")
add_notes(sl,
    "Welcome to Lecture 15 on Susceptibility and Suitability Mapping.\n"
    "- This lecture builds on the ML foundations from L13-L14.\n"
    "- We move from general classification/regression to hazard-specific applications.\n"
    "- Key themes: feature selection, model interpretation, and combining predictions with constraints.\n"
    "- Case study: Canterbury slope failure susceptibility using terrain, geology, and rainfall.")

# -- Slide 2: Learning Objectives ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Learning Objectives")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.0)
add_para(tf, "By the end of this lecture, you will be able to:", font_size=20, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1.  Design a hazard susceptibility mapping workflow from inventory data to "
             "probability maps using supervised classification",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2.  Apply feature selection techniques (correlation analysis, VIF) to identify "
             "and remove multicollinear predictors",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3.  Interpret model predictions using partial dependence plots and SHAP values "
             "to explain what drives susceptibility",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "4.  Combine ML probability outputs with hard constraints to produce suitability maps",
         font_size=18, color="#555555")
add_notes(sl,
    "Four objectives aligned to MLO2 (Build) and MLO3 (Evaluate) from the module.\n"
    "1. Design (Create) - full workflow from data to map.\n"
    "2. Apply (Apply) - feature selection is a critical but often neglected step.\n"
    "3. Interpret (Analyse) - moving beyond accuracy to understanding.\n"
    "4. Combine (Create) - suitability modelling integrates ML with domain knowledge.")

# -- Slide 3: What is Susceptibility Mapping? ────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "What is Susceptibility Mapping?")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.8, 5.5)
add_para(tf, "Susceptibility = spatial likelihood of a hazard occurring, "
             "given the terrain and environmental conditions.",
         font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "Applications in NZ civil engineering:", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Landslide susceptibility for highway corridors",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Liquefaction susceptibility for foundation design",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Flood susceptibility for stormwater planning",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Erosion susceptibility for catchment management",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Key distinction:", font_size=16, bold=True, color=RED)
add_para(tf, "Susceptibility = WHERE might it happen (spatial probability)",
         font_size=14, color="#555555")
add_para(tf, "Hazard = WHERE + WHEN + HOW BIG (adds temporal & magnitude)",
         font_size=14, color="#555555")
add_para(tf, "Risk = Hazard x Exposure x Vulnerability (adds consequences)",
         font_size=14, color="#555555")

tf2 = add_rich_textbox(sl, 7.2, 1.5, 5.5, 5.5)
add_para(tf2, "The ML approach:", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_para(tf2, "1. Collect an inventory of past events (positive samples)",
         font_size=15, color="#555555")
add_para(tf2, "2. Sample locations where the hazard has NOT occurred (negative samples)",
         font_size=15, color="#555555")
add_para(tf2, "3. Extract environmental features at each location",
         font_size=15, color="#555555")
add_para(tf2, "4. Train a binary classifier (e.g., random forest)",
         font_size=15, color="#555555")
add_para(tf2, "5. Predict probability across the entire study area",
         font_size=15, color="#555555")
add_para(tf2, "6. Map the results as a continuous probability surface",
         font_size=15, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "This is binary classification with a spatial twist.",
         font_size=16, bold=True, color=TEAL)

add_notes(sl,
    "Frame susceptibility mapping as a specific application of binary classification.\n"
    "- Students already know random forests from L14 - now we apply them to hazards.\n"
    "- Susceptibility vs hazard vs risk is a critical conceptual distinction.\n"
    "  Susceptibility is the spatial component only - no temporal probability.\n"
    "- NZ examples are very relevant: Canterbury has all four hazard types.\n"
    "- The negative sampling strategy is important and often poorly done.\n"
    "  Common approaches: random sampling, buffer-based exclusion zones.")

# -- Slide 4: Susceptibility Workflow (with figure) ──────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Susceptibility Mapping Workflow")
add_image(sl, os.path.join(FIG_DIR, "L15_susceptibility_workflow.png"), 0.8, 1.3, width=11.5)
add_textbox(sl, 0.8, 6.3, 11.5, 0.5,
            "The workflow mirrors a standard ML pipeline, but with spatial data at every step.",
            font_size=14, color="#666666")
add_notes(sl,
    "Walk through the workflow from left to right.\n"
    "- DATA: landslide inventory (points or polygons) + terrain features (raster-derived).\n"
    "- PREPARE: combine positive (landslide) and negative (stable) samples with feature values.\n"
    "  This is where spatial sampling strategy matters.\n"
    "- MODEL: train a classifier. Random forest is the most common choice in the literature.\n"
    "- PREDICT: apply the model to every pixel/cell in the study area.\n"
    "  The output is P(landslide) at each location: a continuous probability surface.\n"
    "- Students will implement this entire workflow in the lab.")

# -- Slide 5: Binary Classification for Susceptibility ───────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Binary Classification: Presence vs Absence")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Positive samples (label = 1):", font_size=18, bold=True, color=RED)
add_para(tf, "Known landslide locations from inventory databases", font_size=15, color="#555555")
add_para(tf, "GNS Science QMap, local council records, field mapping", font_size=14, color="#888888")
add_para(tf, "", font_size=8)
add_para(tf, "Negative samples (label = 0):", font_size=18, bold=True, color="#28a745")
add_para(tf, "Locations where no landslide has been recorded", font_size=15, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Sampling strategies:", font_size=16, bold=True, color=BLUE)
add_para(tf, "Random: sample anywhere outside a buffer around positives",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "Ratio: typically 1:1 to 1:3 (positive:negative)",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "Stratified: ensure negatives span the full feature space",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Caution: absence of evidence is not evidence of absence!",
         font_size=16, bold=True, color=RED)

code = (
    "# Positive samples: landslide points\n"
    "positives = gpd.read_file(\"landslides.gpkg\")\n"
    "positives[\"label\"] = 1\n"
    "\n"
    "# Negative samples: random within study area\n"
    "# Exclude 100m buffer around landslides\n"
    "buffer = positives.buffer(100).unary_union\n"
    "negatives = generate_random_points(\n"
    "    study_area.difference(buffer),\n"
    "    n=len(positives) * 2  # 1:2 ratio\n"
    ")\n"
    "negatives[\"label\"] = 0\n"
    "\n"
    "# Combine\n"
    "samples = pd.concat([positives, negatives])"
)
add_code_textbox(sl, 7.0, 1.5, 5.5, 5.0, code, font_size=11)

add_notes(sl,
    "Binary classification setup is critical - this is where many susceptibility studies go wrong.\n"
    "- Positive samples are straightforward: use existing inventories.\n"
    "- Negative samples are tricky. Random sampling from the study area is simplest, but\n"
    "  may include locations that simply have not failed YET.\n"
    "- Buffer exclusion: remove the immediate vicinity of known landslides.\n"
    "- Ratio matters: too few negatives -> the model learns to predict 'landslide' everywhere.\n"
    "  Too many negatives -> the model becomes conservative.\n"
    "- 1:1 to 1:3 ratio is standard in the geoscience literature.\n"
    "- The 'absence != evidence' warning is fundamental: we are modelling with incomplete data.")

# -- Slide 6: Feature Engineering for Susceptibility ─────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Feature Engineering for Susceptibility")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Terrain derivatives (from DEM):", font_size=18, bold=True, color=BLUE)
add_para(tf, "Slope angle (degrees) - primary driver", font_size=15, color="#555555", bullet=True)
add_para(tf, "Aspect (N/S/E/W facing) - affects weathering", font_size=15, color="#555555", bullet=True)
add_para(tf, "Curvature (convex/concave) - flow convergence", font_size=15, color="#555555", bullet=True)
add_para(tf, "TWI (Topographic Wetness Index) - moisture proxy", font_size=15, color="#555555", bullet=True)
add_para(tf, "Slope length - runout potential", font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "Geological/environmental:", font_size=18, bold=True, color=BLUE)
add_para(tf, "Geology class (lithology) - rock strength", font_size=15, color="#555555", bullet=True)
add_para(tf, "Distance to faults - structural weakness", font_size=15, color="#555555", bullet=True)
add_para(tf, "Mean annual rainfall - moisture loading", font_size=15, color="#555555", bullet=True)
add_para(tf, "Land cover / vegetation - root cohesion", font_size=15, color="#555555", bullet=True)

code = (
    "# Extract features at sample points\n"
    "import rasterio\n"
    "\n"
    "features = {\n"
    "    \"slope\": \"dem_slope.tif\",\n"
    "    \"aspect\": \"dem_aspect.tif\",\n"
    "    \"curvature\": \"dem_curv.tif\",\n"
    "    \"twi\": \"dem_twi.tif\",\n"
    "    \"rainfall\": \"rain_annual.tif\",\n"
    "}\n"
    "\n"
    "for name, path in features.items():\n"
    "    with rasterio.open(path) as src:\n"
    "        coords = [(p.x, p.y) for p in\n"
    "                  samples.geometry]\n"
    "        samples[name] = [\n"
    "            v[0] for v in\n"
    "            src.sample(coords)\n"
    "        ]"
)
add_code_textbox(sl, 7.0, 1.5, 5.5, 5.0, code, font_size=11)

add_notes(sl,
    "Feature engineering for susceptibility is dominated by terrain derivatives.\n"
    "- Slope is almost always the most important feature for landslides.\n"
    "- TWI = ln(contributing area / tan(slope)) - a proxy for soil moisture.\n"
    "- Curvature tells you whether water converges (concave) or diverges (convex).\n"
    "- Geological features add information about material strength.\n"
    "- Distance to faults: important in Canterbury due to active tectonics.\n"
    "- Rainfall: the primary trigger for many slope failures.\n"
    "- The code shows how to extract raster values at point locations using rasterio.")

# -- Slide 7: Feature Selection: Correlation Analysis ────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Feature Selection: Correlation Analysis")
add_image(sl, os.path.join(FIG_DIR, "L15_feature_selection.png"), 0.5, 1.3, width=7.0)

tf = add_rich_textbox(sl, 8.0, 1.5, 4.8, 5.5)
add_para(tf, "Why feature selection?", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Correlated features add redundant info and inflate feature importance",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "Multicollinearity makes interpretation unreliable",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "Fewer features = simpler, more interpretable model",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "Rules of thumb:", font_size=16, bold=True, color=RED)
add_para(tf, "|r| > 0.7: investigate the pair",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "|r| > 0.9: remove one feature",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "Use domain knowledge to decide WHICH to remove.",
         font_size=14, bold=True, color=TEAL)

add_notes(sl,
    "Feature selection through correlation analysis.\n"
    "- The heatmap shows pairwise Pearson correlations between all features.\n"
    "- Slope and Slope_Length are r=0.92 - highly collinear. Remove one.\n"
    "- Slope and Elevation are r=0.85 - also concerning.\n"
    "- Decision: keep Slope (more physically meaningful for landslides), drop Slope_Length.\n"
    "- Rules of thumb: |r|>0.7 warrants investigation, |r|>0.9 demands action.\n"
    "- This is the first step; VIF (next slide) gives a more rigorous assessment.")

# -- Slide 8: VIF for Multicollinearity ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Variance Inflation Factor (VIF)")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "VIF quantifies how much a feature is explained by the others.",
         font_size=18, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "VIF = 1 / (1 - R^2_j)", font_size=20, bold=True, color=BLUE,
         font_name="Consolas")
add_para(tf, "", font_size=4)
add_para(tf, "where R^2_j is from regressing feature j on all other features.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Interpretation:", font_size=18, bold=True, color=BLUE)
add_para(tf, "VIF = 1: no multicollinearity", font_size=15, color="#555555", bullet=True)
add_para(tf, "VIF = 5: moderate, acceptable", font_size=15, color="#555555", bullet=True)
add_para(tf, "VIF > 10: severe - remove or combine the feature",
         font_size=15, color=RED, bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "Iterative approach:", font_size=16, bold=True, color=TEAL)
add_para(tf, "1. Compute VIF for all features", font_size=14, color="#555555")
add_para(tf, "2. Remove the feature with the highest VIF (if > 10)", font_size=14, color="#555555")
add_para(tf, "3. Recompute VIF and repeat until all VIF < 10", font_size=14, color="#555555")

code = (
    "from statsmodels.stats.outliers_influence \\\n"
    "    import variance_inflation_factor\n"
    "\n"
    "X = samples[feature_columns].values\n"
    "\n"
    "vif_data = pd.DataFrame()\n"
    "vif_data[\"Feature\"] = feature_columns\n"
    "vif_data[\"VIF\"] = [\n"
    "    variance_inflation_factor(X, i)\n"
    "    for i in range(X.shape[1])\n"
    "]\n"
    "\n"
    "print(vif_data.sort_values(\"VIF\",\n"
    "      ascending=False))\n"
    "\n"
    "# Remove features with VIF > 10\n"
    "keep = vif_data[vif_data[\"VIF\"] < 10]\n"
    "print(f\"Keeping {len(keep)} features\")"
)
add_code_textbox(sl, 7.0, 1.5, 5.5, 5.3, code, font_size=11)

add_notes(sl,
    "VIF is a more rigorous measure of multicollinearity than pairwise correlation.\n"
    "- Pairwise correlation misses situations where a feature is linearly predicted\n"
    "  by a COMBINATION of other features.\n"
    "- VIF captures this by regressing each feature against all others.\n"
    "- The iterative approach is important: removing one feature changes the VIF of others.\n"
    "- In practice, students should use both correlation matrix AND VIF.\n"
    "- statsmodels provides variance_inflation_factor; it requires adding a constant\n"
    "  column if the model includes an intercept, but for RF this is not needed.\n"
    "- Threshold of 10 is standard; some practitioners use 5 for stricter control.")

# -- Slide 9: Training a Susceptibility Model ───────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Training the Susceptibility Model")

code = (
    "from sklearn.ensemble import RandomForestClassifier\n"
    "from sklearn.model_selection import (\n"
    "    cross_val_score, GroupKFold\n"
    ")\n"
    "\n"
    "# Features and target\n"
    "X = samples[feature_cols]\n"
    "y = samples[\"label\"]\n"
    "groups = samples[\"spatial_cluster\"]  # for CV\n"
    "\n"
    "# Random Forest with spatial CV\n"
    "rf = RandomForestClassifier(\n"
    "    n_estimators=200,\n"
    "    max_depth=15,\n"
    "    min_samples_leaf=10,\n"
    "    class_weight=\"balanced\",\n"
    "    random_state=42,\n"
    "    n_jobs=-1\n"
    ")\n"
    "\n"
    "# Spatial cross-validation (from L13)\n"
    "cv = GroupKFold(n_splits=5)\n"
    "scores = cross_val_score(\n"
    "    rf, X, y, groups=groups,\n"
    "    cv=cv, scoring=\"roc_auc\"\n"
    ")\n"
    "print(f\"AUC: {scores.mean():.3f} +/- \"\n"
    "      f\"{scores.std():.3f}\")\n"
    "\n"
    "# Fit on full training data\n"
    "rf.fit(X, y)"
)
add_code_textbox(sl, 0.8, 1.4, 5.8, 6.0, code, font_size=11)

tf = add_rich_textbox(sl, 7.2, 1.5, 5.5, 5.5)
add_para(tf, "Key decisions:", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "class_weight='balanced': handles imbalanced positive/negative samples",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "Spatial CV with GroupKFold: prevents spatial leakage (recall L13)",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "Scoring='roc_auc': appropriate for probability outputs",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "n_estimators=200: more trees -> more stable predictions",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Why Random Forest for susceptibility?", font_size=16, bold=True, color=TEAL)
add_para(tf, "Handles mixed feature types (continuous + categorical)",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "Robust to outliers and non-linear relationships",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "Provides feature importance and probability estimates",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "Ensemble variance gives uncertainty estimates (L16)",
         font_size=14, color="#555555", bullet=True)

add_notes(sl,
    "This is the modelling step - applying the RF skills from L14 to susceptibility.\n"
    "- class_weight='balanced' is crucial when positives are rare (as they often are).\n"
    "  It upweights the minority class so the model does not just predict 'stable' everywhere.\n"
    "- Spatial CV: we covered GroupKFold in L13. Here the groups are spatial clusters.\n"
    "  Without spatial CV, accuracy is inflated due to spatial autocorrelation.\n"
    "- AUC is the standard metric for susceptibility models (discussed more in L16).\n"
    "- AUC > 0.8 is generally considered good for susceptibility mapping.\n"
    "- RF is the workhorse of susceptibility mapping in the geoscience literature.")

# -- Slide 10: Feature Importance Revisited ──────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Feature Importance: Beyond Impurity-Based Ranking")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.8, 5.5)
add_para(tf, "Three levels of model interpretation:", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "1. Feature importance (global): WHICH features matter most?",
         font_size=16, color=DARK)
add_para(tf, "   - Impurity-based (MDI): fast, but biased toward high-cardinality features",
         font_size=13, color="#555555")
add_para(tf, "   - Permutation importance: unbiased, but slower",
         font_size=13, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2. Partial dependence (global): HOW does each feature affect predictions?",
         font_size=16, color=DARK)
add_para(tf, "   - Shows the average marginal effect of a feature",
         font_size=13, color="#555555")
add_para(tf, "   - Assumes features are independent (caution with correlations!)",
         font_size=13, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3. SHAP values (local + global): WHY did the model make THIS prediction?",
         font_size=16, color=DARK)
add_para(tf, "   - Explains individual predictions",
         font_size=13, color="#555555")
add_para(tf, "   - Based on game theory (Shapley values)",
         font_size=13, color="#555555")
add_para(tf, "   - Aggregated SHAP gives global importance",
         font_size=13, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "We will cover PDP and SHAP in the following slides.",
         font_size=15, bold=True, color=TEAL)

code = (
    "# Impurity-based (fast but biased)\n"
    "importances = rf.feature_importances_\n"
    "\n"
    "# Permutation-based (unbiased)\n"
    "from sklearn.inspection import \\\n"
    "    permutation_importance\n"
    "\n"
    "perm = permutation_importance(\n"
    "    rf, X_test, y_test,\n"
    "    n_repeats=10,\n"
    "    random_state=42\n"
    ")\n"
    "print(perm.importances_mean)"
)
add_code_textbox(sl, 7.2, 1.5, 5.5, 4.5, code, font_size=11)

add_notes(sl,
    "Three levels of interpretation, from simple to sophisticated.\n"
    "- Students already saw impurity-based importance in L14.\n"
    "  Its problem: biased toward features with many unique values (e.g., continuous vs binary).\n"
    "- Permutation importance: shuffle a feature and see how much accuracy drops.\n"
    "  Unbiased, but computationally expensive for large datasets.\n"
    "- PDP: the next slide. Shows the shape of the relationship.\n"
    "- SHAP: the gold standard for model interpretation. Explains individual predictions.\n"
    "  Particularly useful when you need to explain to a decision-maker WHY a particular\n"
    "  location is classified as high susceptibility.")

# -- Slide 11: Partial Dependence Plots (with figure) ────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Partial Dependence Plots (PDP)")
add_image(sl, os.path.join(FIG_DIR, "L15_partial_dependence.png"), 0.5, 1.3, width=8.0)

tf = add_rich_textbox(sl, 9.0, 1.5, 4.0, 5.5)
add_para(tf, "PDP shows the marginal effect of ONE feature on the prediction, "
             "averaging over all other features.",
         font_size=14, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Reading the plots:", font_size=16, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Slope: sigmoid shape, threshold around 25 deg",
         font_size=13, color="#555555", bullet=True)
add_para(tf, "Rainfall: gradual increase above ~1200mm",
         font_size=13, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "Shaded band shows variability across trees in the ensemble.",
         font_size=13, color="#888888")

code = (
    "from sklearn.inspection import \\\n"
    "    PartialDependenceDisplay\n"
    "\n"
    "fig, axes = plt.subplots(1, 2)\n"
    "PartialDependenceDisplay\\\n"
    "  .from_estimator(\n"
    "    rf, X, [\"slope\", \"rainfall\"],\n"
    "    ax=axes\n"
    ")"
)
add_code_textbox(sl, 9.0, 5.0, 4.0, 2.2, code, font_size=10)

add_notes(sl,
    "PDP is one of the most useful tools for understanding HOW features influence predictions.\n"
    "- Left plot: slope has a sigmoid relationship. Below ~15 degrees, susceptibility is low.\n"
    "  Above ~35 degrees, susceptibility plateaus at high values.\n"
    "  This matches physical intuition: steeper slopes are more prone to failure.\n"
    "- Right plot: rainfall shows a gradual increase. The threshold around 1200mm\n"
    "  corresponds to the transition from dry Canterbury plains to wetter hill country.\n"
    "- sklearn's PartialDependenceDisplay makes this a 3-line operation.\n"
    "- Caveat: PDP assumes feature independence. If slope and rainfall are correlated,\n"
    "  the PDP may show effects at physically impossible combinations.")

# -- Slide 12: SHAP Values (with figure) ─────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "SHAP Values: Explaining Individual Predictions")
add_image(sl, os.path.join(FIG_DIR, "L15_shap.png"), 0.3, 1.3, width=8.0)

tf = add_rich_textbox(sl, 8.8, 1.5, 4.2, 5.5)
add_para(tf, "SHAP = SHapley Additive exPlanations", font_size=15, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "From cooperative game theory: each feature's contribution to the prediction.",
         font_size=13, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Beeswarm plot:", font_size=15, bold=True, color=BLUE)
add_para(tf, "x-axis: SHAP value (+ pushes toward landslide, - pushes toward stable)",
         font_size=12, color="#555555", bullet=True)
add_para(tf, "y-axis: features (sorted by importance)", font_size=12, color="#555555", bullet=True)
add_para(tf, "color: feature value (red=high, blue=low)", font_size=12, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "Reading this plot:", font_size=15, bold=True, color=TEAL)
add_para(tf, "High slope -> positive SHAP -> more susceptible", font_size=12, color="#555555")
add_para(tf, "High rainfall -> positive SHAP -> more susceptible", font_size=12, color="#555555")
add_para(tf, "High TWI -> mixed effects (depends on other features)", font_size=12, color="#555555")

add_notes(sl,
    "SHAP is the gold standard for ML interpretability.\n"
    "- The beeswarm plot shows how each feature value pushes the prediction.\n"
    "- Slope: red dots (high slope) have positive SHAP -> pushes toward landslide class.\n"
    "  Blue dots (low slope) have negative SHAP -> pushes toward stable class.\n"
    "  This is exactly what we expect physically.\n"
    "- SHAP goes beyond PDP because it shows INDIVIDUAL predictions.\n"
    "  You can explain to a client: 'This site is high susceptibility because the slope\n"
    "  is 38 degrees (SHAP +0.35) and rainfall is 1400mm (SHAP +0.15).'\n"
    "- The shap library (pip install shap) works directly with sklearn models.\n"
    "- Computational cost: TreeExplainer is fast for tree-based models (exact computation).")

# -- Slide 13: SHAP Code ─────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "SHAP in Practice")

code_left = (
    "import shap\n"
    "\n"
    "# Create SHAP explainer for tree models\n"
    "explainer = shap.TreeExplainer(rf)\n"
    "\n"
    "# Compute SHAP values for test set\n"
    "shap_values = explainer.shap_values(X_test)\n"
    "\n"
    "# Beeswarm plot (global overview)\n"
    "shap.summary_plot(\n"
    "    shap_values[1],  # class 1 (landslide)\n"
    "    X_test,\n"
    "    feature_names=feature_cols\n"
    ")\n"
    "\n"
    "# Bar plot (mean |SHAP| per feature)\n"
    "shap.summary_plot(\n"
    "    shap_values[1], X_test,\n"
    "    plot_type=\"bar\"\n"
    ")"
)
add_code_textbox(sl, 0.8, 1.4, 5.5, 5.5, code_left, font_size=12)

code_right = (
    "# Explain a SINGLE prediction\n"
    "idx = 42  # a high-susceptibility point\n"
    "\n"
    "shap.force_plot(\n"
    "    explainer.expected_value[1],\n"
    "    shap_values[1][idx],\n"
    "    X_test.iloc[idx],\n"
    "    feature_names=feature_cols\n"
    ")\n"
    "\n"
    "# Waterfall plot for one prediction\n"
    "shap.plots.waterfall(\n"
    "    shap.Explanation(\n"
    "        values=shap_values[1][idx],\n"
    "        base_values=\n"
    "            explainer.expected_value[1],\n"
    "        data=X_test.iloc[idx].values,\n"
    "        feature_names=feature_cols\n"
    "    )\n"
    ")"
)
add_code_textbox(sl, 7.0, 1.4, 5.5, 5.5, code_right, font_size=12)

add_notes(sl,
    "Practical SHAP code for students to use in the lab.\n"
    "- TreeExplainer: exact SHAP for tree-based models (RF, GBM). Fast and accurate.\n"
    "- summary_plot: the beeswarm plot from the previous slide.\n"
    "- force_plot: shows how each feature pushes one prediction from the baseline.\n"
    "  Very useful for communicating to stakeholders: 'This site is classified as high\n"
    "  susceptibility because of these specific factors.'\n"
    "- waterfall plot: similar to force_plot but in a different visual format.\n"
    "- Students will implement all three plot types in the lab.\n"
    "- Note: shap_values[1] selects class 1 (landslide). [0] would be class 0 (stable).")

# -- Slide 14: From Probabilities to Maps ────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "From Probabilities to Susceptibility Maps")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 2.5)
add_para(tf, "The trained model predicts P(landslide) at every pixel.",
         font_size=18, color=DARK)
add_para(tf, "", font_size=4)
add_para(tf, "Steps to create the map:", font_size=16, bold=True, color=BLUE)
add_para(tf, "1. Extract features for every pixel in the study area", font_size=14, color="#555555")
add_para(tf, "2. Predict probabilities with model.predict_proba()", font_size=14, color="#555555")
add_para(tf, "3. Reshape the 1D predictions back into the raster grid", font_size=14, color="#555555")
add_para(tf, "4. Write to GeoTIFF with the correct CRS and transform", font_size=14, color="#555555")

code = (
    "# Predict probabilities for the study area\n"
    "# X_grid: features for every pixel\n"
    "probs = rf.predict_proba(X_grid)[:, 1]\n"
    "\n"
    "# Reshape to raster grid\n"
    "prob_map = probs.reshape(nrows, ncols)\n"
    "\n"
    "# Write to GeoTIFF\n"
    "import rasterio\n"
    "with rasterio.open(\n"
    "    \"susceptibility.tif\", \"w\",\n"
    "    driver=\"GTiff\", dtype=\"float32\",\n"
    "    width=ncols, height=nrows, count=1,\n"
    "    crs=study_crs, transform=study_transform\n"
    ") as dst:\n"
    "    dst.write(prob_map.astype(\"float32\"), 1)\n"
    "\n"
    "# Plot\n"
    "fig, ax = plt.subplots(figsize=(10, 8))\n"
    "im = ax.imshow(prob_map, cmap=\"YlOrRd\",\n"
    "               vmin=0, vmax=1)\n"
    "plt.colorbar(im, label=\"P(landslide)\")\n"
    "ax.set_title(\"Susceptibility Map\")"
)
add_code_textbox(sl, 0.8, 4.3, 5.5, 3.0, code, font_size=10)

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "Output is a continuous probability surface:", font_size=16, bold=True, color=BLUE)
add_para(tf2, "", font_size=4)
add_para(tf2, "P = 0.0: very low susceptibility", font_size=15, color="#28a745")
add_para(tf2, "P = 0.3: low-moderate", font_size=15, color="#ffc107")
add_para(tf2, "P = 0.6: moderate-high", font_size=15, color="#fd7e14")
add_para(tf2, "P = 0.9: very high susceptibility", font_size=15, color=RED)
add_para(tf2, "", font_size=8)
add_para(tf2, "Classification into categories:", font_size=16, bold=True, color=BLUE)
add_para(tf2, "Low:       P < 0.25", font_size=14, color="#555555", font_name="Consolas")
add_para(tf2, "Moderate:  0.25 <= P < 0.50", font_size=14, color="#555555", font_name="Consolas")
add_para(tf2, "High:      0.50 <= P < 0.75", font_size=14, color="#555555", font_name="Consolas")
add_para(tf2, "Very High: P >= 0.75", font_size=14, color="#555555", font_name="Consolas")
add_para(tf2, "", font_size=6)
add_para(tf2, "Threshold choice is a policy decision, not a statistical one!",
         font_size=14, bold=True, color=RED)

add_notes(sl,
    "Converting model output to a spatial map.\n"
    "- predict_proba gives P(class 1) for each sample - this is our susceptibility value.\n"
    "- The reshape step assumes features were extracted in raster order (row by row).\n"
    "- Writing to GeoTIFF preserves CRS and geotransform for use in any GIS.\n"
    "- Classification into categories is common for planning documents.\n"
    "  But warn students: the threshold choice (0.25, 0.5, 0.75) is arbitrary!\n"
    "  Different thresholds produce very different maps.\n"
    "- We will discuss threshold sensitivity more in L16 (uncertainty and validation).")

# -- Slide 15: Suitability Modelling ─────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Suitability Modelling: ML + Domain Constraints")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 2.5)
add_para(tf, "Susceptibility tells you WHERE hazards are likely. Suitability tells you WHERE "
             "development is appropriate --- combining ML predictions with hard constraints.",
         font_size=18, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Suitability = Susceptibility Probability  x  Constraint Mask",
         font_size=20, bold=True, color=BLUE, font_name="Consolas")

add_image(sl, os.path.join(FIG_DIR, "L15_suitability.png"), 0.5, 4.0, width=12.0)

add_notes(sl,
    "Suitability modelling is where ML meets planning.\n"
    "- The susceptibility map is the ML output (continuous probability).\n"
    "- The constraint mask is from domain knowledge and regulation.\n"
    "  Examples: exclude water bodies, existing urban areas, protected land,\n"
    "  buffer zones around faults or rivers.\n"
    "- Multiplication: any pixel with mask=0 becomes suitability=0 regardless of the model.\n"
    "- This is a key concept: ML should inform decisions, not make them.\n"
    "  Hard constraints represent non-negotiable rules that override the model.\n"
    "- In the lab, students will create constraint masks and combine them with susceptibility.")

# -- Slide 16: Building Constraint Masks ─────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Building Constraint Masks")

code = (
    "# Hard constraints: binary masks\n"
    "import geopandas as gpd\n"
    "import rasterio.features\n"
    "\n"
    "# Load constraint layers\n"
    "water = gpd.read_file(\"waterways.gpkg\")\n"
    "urban = gpd.read_file(\"urban_areas.gpkg\")\n"
    "protected = gpd.read_file(\"doc_land.gpkg\")\n"
    "\n"
    "# Buffer: 50m from waterways\n"
    "water_buf = water.buffer(50).unary_union\n"
    "\n"
    "# Rasterise constraints\n"
    "mask = np.ones((nrows, ncols), dtype=np.uint8)\n"
    "\n"
    "# Set excluded areas to 0\n"
    "water_mask = rasterio.features.rasterize(\n"
    "    [water_buf], out_shape=(nrows, ncols),\n"
    "    transform=transform, fill=0, default_value=1\n"
    ")\n"
    "mask *= (1 - water_mask)  # exclude water\n"
    "\n"
    "# Apply mask to susceptibility\n"
    "suitability = prob_map * mask"
)
add_code_textbox(sl, 0.8, 1.4, 5.8, 6.0, code, font_size=11)

tf = add_rich_textbox(sl, 7.2, 1.5, 5.5, 5.5)
add_para(tf, "Common constraint layers:", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Water bodies and waterway buffers", font_size=15, color="#555555", bullet=True)
add_para(tf, "Existing urban development", font_size=15, color="#555555", bullet=True)
add_para(tf, "DOC conservation land", font_size=15, color="#555555", bullet=True)
add_para(tf, "Active fault buffers (MfE guidelines)", font_size=15, color="#555555", bullet=True)
add_para(tf, "Flood hazard zones (council plans)", font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Soft constraints (optional):", font_size=16, bold=True, color=TEAL)
add_para(tf, "Distance-based decay functions", font_size=14, color="#555555", bullet=True)
add_para(tf, "Weighted overlay instead of binary mask", font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "Constraints encode policy and regulation that ML cannot learn from data.",
         font_size=14, bold=True, color=RED)

add_notes(sl,
    "Building constraint masks is a GIS operation, not an ML operation.\n"
    "- Hard constraints: binary (0 or 1). Excluded = 0, included = 1.\n"
    "- Buffering is important: do not allow development right up to the edge of a hazard zone.\n"
    "- rasterio.features.rasterize converts vector polygons to raster masks.\n"
    "- The multiplication step is simple but powerful: any excluded pixel becomes zero.\n"
    "- Soft constraints are more nuanced: a distance-decay function that gradually reduces\n"
    "  suitability near (but not in) a constraint area.\n"
    "- Key teaching point: ML provides the probability; policy provides the constraints.\n"
    "  Neither alone is sufficient for decision-making.")

# -- Slide 17: Case Study: Canterbury Slope Failure ──────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.3, 11.5, 0.6, "CASE STUDY", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 0.8, 11.5, 0.8, "Canterbury Slope Failure Susceptibility",
            font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 2.0, 5.8, 5.0)
add_para(tf, "Study area:", font_size=16, bold=True, color=BLUE)
add_para(tf, "Port Hills and Banks Peninsula, Christchurch", font_size=14, color="#555555")
add_para(tf, "Post-2010/2011 earthquake landslide inventory", font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Inventory: 3,600+ mapped landslides", font_size=16, bold=True, color=BLUE)
add_para(tf, "Source: GNS Science, Massey et al. (2014)", font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Features:", font_size=16, bold=True, color=BLUE)
add_para(tf, "Slope, aspect, curvature, TWI (from 8m DEM)", font_size=14, color="#555555", bullet=True)
add_para(tf, "Distance to mapped faults", font_size=14, color="#555555", bullet=True)
add_para(tf, "Mean annual rainfall (NIWA)", font_size=14, color="#555555", bullet=True)
add_para(tf, "Geology (QMap 1:250k)", font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "Model: Random Forest (200 trees)", font_size=16, bold=True, color=BLUE)
add_para(tf, "Validation: Spatial 5-fold CV, AUC = 0.87", font_size=14, color="#555555")

tf2 = add_rich_textbox(sl, 7.2, 2.0, 5.5, 5.0)
add_para(tf2, "Results:", font_size=16, bold=True, color=BLUE)
add_para(tf2, "", font_size=4)
add_para(tf2, "Top features: slope (38%), geology (22%), rainfall (15%)",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "PDP insights:", font_size=15, bold=True, color=TEAL)
add_para(tf2, "Slope: sharp increase above 25 degrees", font_size=13, color="#555555", bullet=True)
add_para(tf2, "Loess geology: highest susceptibility", font_size=13, color="#555555", bullet=True)
add_para(tf2, "Rainfall: threshold effect at ~1200 mm/yr", font_size=13, color="#555555", bullet=True)
add_para(tf2, "", font_size=6)
add_para(tf2, "Suitability constraints:", font_size=15, bold=True, color=TEAL)
add_para(tf2, "Excluded: existing red-zone properties", font_size=13, color="#555555", bullet=True)
add_para(tf2, "Excluded: 20m buffer from cliff edges", font_size=13, color="#555555", bullet=True)
add_para(tf2, "Excluded: rockfall source areas", font_size=13, color="#555555", bullet=True)
add_para(tf2, "", font_size=6)
add_para(tf2, "In the lab: you will build a simplified version of this analysis with "
              "synthetic data.",
         font_size=14, bold=True, color=RED)

add_notes(sl,
    "Canterbury slope failure case study.\n"
    "- The 2010-2011 Canterbury earthquake sequence triggered thousands of landslides.\n"
    "- Massey et al. (2014) mapped 3,600+ landslides across the Port Hills.\n"
    "- This is one of the best-documented landslide inventories in NZ.\n"
    "- The RF model with spatial CV achieves AUC=0.87, which is very good.\n"
    "- Slope and geology dominate, which matches our physical understanding.\n"
    "- Loess (wind-deposited silt) is particularly prone to failure when saturated.\n"
    "- The suitability analysis adds real-world constraints from the Christchurch\n"
    "  District Plan, including the residential red zone.\n"
    "- Students will work with a simplified synthetic version in the lab.")

# -- Slide 18: Common Pitfalls ───────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Common Pitfalls in Susceptibility Mapping")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.8, 5.5)
add_para(tf, "Sampling bias", font_size=18, bold=True, color=RED)
add_para(tf, "Inventory may be biased toward accessible areas. Roads, urban areas, and "
             "recently cleared land are overrepresented.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Spatial autocorrelation in training data", font_size=18, bold=True, color=RED)
add_para(tf, "Nearby points share similar features. Random train/test splits inflate accuracy. "
             "Always use spatial CV.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Feature leakage", font_size=18, bold=True, color=RED)
add_para(tf, "Including features that encode the target (e.g., 'damage_observed') will give "
             "perfect but meaningless accuracy.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Overfitting to the inventory", font_size=18, bold=True, color=RED)
add_para(tf, "If the model memorises specific landslide locations rather than learning "
             "general patterns, it will not generalise to new areas.",
         font_size=14, color="#555555")

tf2 = add_rich_textbox(sl, 7.2, 1.5, 5.5, 5.5)
add_para(tf2, "Ignoring class imbalance", font_size=18, bold=True, color=RED)
add_para(tf2, "Landslides are rare. Without balancing, the model predicts 'stable' everywhere "
              "and still gets 95% accuracy.",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "Over-interpreting probability values", font_size=18, bold=True, color=RED)
add_para(tf2, "P=0.73 does not mean a 73% chance of failure. The probabilities are relative "
              "rankings, not calibrated frequencies.",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "Ignoring the constraint step", font_size=18, bold=True, color=RED)
add_para(tf2, "A high-susceptibility zone in the middle of a lake is meaningless. "
              "Always apply domain constraints.",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Each pitfall is an opportunity for critical thinking in your assignment.",
         font_size=15, bold=True, color=TEAL)

add_notes(sl,
    "Six common pitfalls that students should be aware of.\n"
    "- Sampling bias: the biggest issue in practice. Inventories are compiled from aerial\n"
    "  photos, field visits, and road surveys - all biased toward accessible areas.\n"
    "- Spatial autocorrelation: covered in L13, but worth reiterating.\n"
    "- Feature leakage: a general ML problem, but especially insidious in spatial data\n"
    "  where many datasets are derived from each other.\n"
    "- Class imbalance: use class_weight='balanced' in RF, or oversample/undersample.\n"
    "- Probability calibration: the output of RF is not a true probability.\n"
    "  We will discuss calibration briefly in L16.\n"
    "- These pitfalls are excellent material for the Part C uncertainty report in Assignment 4.")

# -- Slide 19: Summary ──────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "KEY CONCEPTS", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Today's Takeaways", font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 3.5)
add_para(tf, "1.  Susceptibility mapping uses binary classification to predict spatial "
             "probability of hazard occurrence",
         font_size=20, color=DARK)
add_para(tf, "2.  Feature selection (correlation, VIF) removes redundant predictors and "
             "improves interpretability",
         font_size=20, color=DARK)
add_para(tf, "3.  Partial dependence plots reveal HOW each feature affects predictions",
         font_size=20, color=DARK)
add_para(tf, "4.  SHAP values explain WHY individual locations are classified as susceptible",
         font_size=20, color=DARK)
add_para(tf, "5.  Suitability maps combine ML probability with domain constraints",
         font_size=20, color=DARK)

tf2 = add_rich_textbox(sl, 0.8, 6.0, 11.5, 1.2)
add_para(tf2, "Next lecture (L16): Uncertainty and Validation --- how confident should we be "
              "in our predictions, and how do we communicate uncertainty to decision-makers?",
         font_size=16, color="#555555")

add_notes(sl,
    "Five takeaways mapping to the four learning objectives.\n"
    "1. Susceptibility = binary classification with spatial data.\n"
    "2. Feature selection is not optional - multicollinearity corrupts interpretation.\n"
    "3. PDP shows global relationships between features and predictions.\n"
    "4. SHAP provides local (per-prediction) explanations.\n"
    "5. Suitability = ML + constraints. ML informs; domain knowledge decides.\n\n"
    "Next lecture will address the critical question: how much should we trust these maps?")

# -- Slide 20: Lab Preview ──────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.0, 11.5, 0.6, "LAB 15 PREVIEW", font_size=20, bold=True,
            color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0,
            "Susceptibility Mapping with Random Forest",
            font_size=32, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)

tf = add_rich_textbox(sl, 2.0, 3.5, 9.0, 3.5)
add_para(tf, "Create synthetic Canterbury slope failure dataset (landslide + stable points)",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Feature selection with correlation matrix and VIF",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Train random forest classifier with spatial CV",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Partial dependence plots for top features",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "SHAP analysis: beeswarm, bar, and waterfall plots",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Generate susceptibility map and apply constraint masks",
         font_size=18, color=TEAL, bullet=True)

add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "Open the Jupyter notebook: Lab15_Susceptibility_Mapping.ipynb",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Preview the lab.\n"
    "- Synthetic data: no downloads needed. Students create their own Canterbury-like dataset.\n"
    "- Full pipeline: from data creation through feature selection, modelling, interpretation,\n"
    "  to suitability mapping.\n"
    "- Two exercises: (1) compare model with/without correlated features removed,\n"
    "  (2) create a suitability map by combining probability with buffer constraints.\n"
    "- Estimated time: 2-3 hours.\n"
    "- Remind students to have shap installed: pip install shap")


# -- Save the presentation ──────────────────────────────────────────────
pptx_path = os.path.join(SCRIPT_DIR, "L15_Susceptibility_Suitability_Mapping.pptx")
prs.save(pptx_path)
print(f"Saved: {pptx_path} ({len(prs.slides)} slides)")
print("Done.")
