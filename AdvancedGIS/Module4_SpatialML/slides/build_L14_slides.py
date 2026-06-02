"""
Build Lecture 14: Classification & Regression for Spatial Data
Advanced GIS Module — Machine Learning for Spatial Data (400/600-level)

Generates:
  - Figures as PNG in slides/figures/L14_*.png
  - PowerPoint: slides/L14_Classification_Regression.pptx (~20 slides)

Prerequisites: Lecture 13 (spatial ML intro, feature engineering, spatial CV).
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

def fig_decision_tree():
    """Simple decision tree diagram with spatial feature splits."""
    fig, ax = plt.subplots(figsize=(11, 7))
    ax.set_xlim(0, 12)
    ax.set_ylim(0, 9)
    ax.axis("off")

    # Node definitions: (x, y, text, color, width, height)
    nodes = [
        (6, 8.0, "Slope > 25 deg?", BLUE, 3.2, 0.8),
        (3, 6.0, "NDVI > 0.4?", TEAL, 2.8, 0.8),
        (9, 6.0, "TWI > 6?", TEAL, 2.8, 0.8),
        (1.5, 4.0, "Farmland\n(65%)", "#28a745", 2.0, 0.8),
        (4.5, 4.0, "Forest\n(72%)", "#2d5016", 2.0, 0.8),
        (7.5, 4.0, "Bare Ground\n(58%)", "#8B4513", 2.2, 0.8),
        (10.5, 4.0, "Dist to River\n< 200m?", TEAL, 2.6, 0.8),
        (9.3, 2.0, "Urban\n(61%)", "#6c757d", 2.0, 0.8),
        (11.7, 2.0, "Water\n(83%)", "#3498db", 2.0, 0.8),
    ]

    for x, y, label, color, w, h in nodes:
        box = FancyBboxPatch((x - w / 2, y - h / 2), w, h,
                             boxstyle="round,pad=0.1", facecolor=color,
                             edgecolor="white", linewidth=2, alpha=0.9)
        ax.add_patch(box)
        ax.text(x, y, label, ha="center", va="center", fontsize=10,
                fontweight="bold", color="white")

    # Edges with Yes/No labels
    edges = [
        (6, 7.6, 3, 6.4, "Yes"),
        (6, 7.6, 9, 6.4, "No"),
        (3, 5.6, 1.5, 4.4, "Yes"),
        (3, 5.6, 4.5, 4.4, "No"),
        (9, 5.6, 7.5, 4.4, "Yes"),
        (9, 5.6, 10.5, 4.4, "No"),
        (10.5, 3.6, 9.3, 2.4, "No"),
        (10.5, 3.6, 11.7, 2.4, "Yes"),
    ]

    for x1, y1, x2, y2, label in edges:
        ax.annotate("", xy=(x2, y2), xytext=(x1, y1),
                    arrowprops=dict(arrowstyle="-|>", color="#888888", lw=1.5))
        mid_x = (x1 + x2) / 2
        mid_y = (y1 + y2) / 2
        offset_x = 0.15 if x2 > x1 else -0.15
        ax.text(mid_x + offset_x, mid_y + 0.15, label, fontsize=9,
                color="#666666", fontweight="bold", ha="center")

    # Legend text
    ax.text(6, 1.0,
            "Decision tree splits on spatial features at each node.\n"
            "Leaf nodes give the predicted class and confidence.",
            ha="center", fontsize=11, color="#555555", fontstyle="italic")

    ax.set_title("Decision Tree for Land Cover Classification",
                 fontsize=16, fontweight="bold", color=BLUE, pad=15)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L14_decision_tree.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_random_forest():
    """Multiple trees -> majority vote diagram."""
    fig, ax = plt.subplots(figsize=(12, 6))
    ax.set_xlim(0, 14)
    ax.set_ylim(0, 8)
    ax.axis("off")

    # Data input
    data_box = FancyBboxPatch((0.3, 3.0), 2.2, 1.6,
                              boxstyle="round,pad=0.1", facecolor=BLUE,
                              edgecolor="white", linewidth=2, alpha=0.9)
    ax.add_patch(data_box)
    ax.text(1.4, 3.8, "Training\nData", ha="center", va="center",
            fontsize=12, fontweight="bold", color="white")

    # Bootstrap label
    ax.text(3.5, 5.5, "Bootstrap\nSampling", ha="center", va="center",
            fontsize=10, color="#888888", fontstyle="italic")

    # Individual trees
    tree_colors = [TEAL, "#28a745", "#e67e22", "#9b59b6", "#e74c3c"]
    tree_predictions = ["Forest", "Urban", "Forest", "Forest", "Farm"]
    for i in range(5):
        y_pos = 6.5 - i * 1.2
        # Bootstrap arrow
        ax.annotate("", xy=(4.0, y_pos), xytext=(2.5, 3.8),
                    arrowprops=dict(arrowstyle="-|>", color="#cccccc", lw=1,
                                   connectionstyle="arc3,rad=0.0"))

        # Tree box
        box = FancyBboxPatch((4.0, y_pos - 0.35), 2.5, 0.7,
                             boxstyle="round,pad=0.08", facecolor=tree_colors[i],
                             edgecolor="white", linewidth=1.5, alpha=0.85)
        ax.add_patch(box)
        ax.text(5.25, y_pos, f"Tree {i + 1}", ha="center", va="center",
                fontsize=10, fontweight="bold", color="white")

        # Prediction arrow and label
        ax.annotate("", xy=(8.0, y_pos), xytext=(6.5, y_pos),
                    arrowprops=dict(arrowstyle="-|>", color="#cccccc", lw=1))
        pred_color = "#2d5016" if tree_predictions[i] == "Forest" else (
            "#6c757d" if tree_predictions[i] == "Urban" else "#d4a556")
        pred_box = FancyBboxPatch((8.0, y_pos - 0.3), 1.8, 0.6,
                                  boxstyle="round,pad=0.05", facecolor=pred_color,
                                  edgecolor="white", linewidth=1, alpha=0.8)
        ax.add_patch(pred_box)
        ax.text(8.9, y_pos, tree_predictions[i], ha="center", va="center",
                fontsize=9, fontweight="bold", color="white")

    # Majority vote
    for i in range(5):
        y_pos = 6.5 - i * 1.2
        ax.annotate("", xy=(11.0, 3.8), xytext=(9.8, y_pos),
                    arrowprops=dict(arrowstyle="-|>", color="#cccccc", lw=1,
                                   connectionstyle="arc3,rad=0.0"))

    vote_box = FancyBboxPatch((10.8, 3.0), 2.8, 1.6,
                              boxstyle="round,pad=0.12", facecolor="#28a745",
                              edgecolor="white", linewidth=2.5)
    ax.add_patch(vote_box)
    ax.text(12.2, 4.0, "Majority Vote:", ha="center", va="center",
            fontsize=11, color="white")
    ax.text(12.2, 3.5, "FOREST (3/5)", ha="center", va="center",
            fontsize=13, fontweight="bold", color="white")

    # Labels
    ax.text(3.5, 7.5, "Random subsets of\ndata + features",
            ha="center", fontsize=10, color="#888888", fontstyle="italic")
    ax.text(12.2, 1.8, "Ensemble reduces\nvariance and overfitting",
            ha="center", fontsize=10, color="#888888", fontstyle="italic")

    ax.set_title("Random Forest: Bagging + Majority Vote",
                 fontsize=16, fontweight="bold", color=BLUE, pad=15)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L14_random_forest.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_gradient_boosting():
    """Sequential correction diagram for gradient boosting."""
    fig, ax = plt.subplots(figsize=(13, 5))
    ax.set_xlim(0, 15)
    ax.set_ylim(0, 6.5)
    ax.axis("off")

    # Stage boxes
    stages = [
        (1.5, 3.5, "Initial\nPrediction\n(mean)", "#6c757d"),
        (4.5, 3.5, "Tree 1:\nFit Residuals", TEAL),
        (7.5, 3.5, "Tree 2:\nFit Residuals\nof Tree 1", "#28a745"),
        (10.5, 3.5, "Tree N:\nFit Remaining\nResiduals", "#e67e22"),
        (13.5, 3.5, "Final\nPrediction\n(sum)", RED),
    ]

    for x, y, label, color in stages:
        box = FancyBboxPatch((x - 1.1, y - 0.8), 2.2, 1.6,
                             boxstyle="round,pad=0.1", facecolor=color,
                             edgecolor="white", linewidth=2, alpha=0.9)
        ax.add_patch(box)
        ax.text(x, y, label, ha="center", va="center", fontsize=10,
                fontweight="bold", color="white")

    # Plus signs and arrows
    for i in range(4):
        x1 = stages[i][0] + 1.1
        x2 = stages[i + 1][0] - 1.1
        mid = (x1 + x2) / 2
        ax.annotate("", xy=(x2, 3.5), xytext=(x1, 3.5),
                    arrowprops=dict(arrowstyle="-|>", color="#888888", lw=2))
        if i < 3:
            ax.text(mid, 3.5, "+", fontsize=20, fontweight="bold",
                    color="#888888", ha="center", va="center")

    # Dots for "..."
    ax.text(9.0, 3.5, "...", fontsize=24, color="#888888", ha="center", va="center")

    # Error reduction illustration (top)
    error_x = [1.5, 4.5, 7.5, 10.5, 13.5]
    error_y = [5.5, 4.8, 4.3, 4.05, 3.95]
    error_vals = [1.0, 0.65, 0.42, 0.28, 0.18]

    # Error bars
    for ex, ey, ev in zip(error_x, error_y, error_vals):
        bar_h = ev * 1.5
        bar = FancyBboxPatch((ex - 0.3, 5.0), 0.6, bar_h,
                             boxstyle="round,pad=0.02",
                             facecolor=RED, alpha=0.3 + 0.3 * (1 - ev),
                             edgecolor="none")
        ax.add_patch(bar)
        ax.text(ex, 5.0 + bar_h + 0.15, f"{ev:.2f}", ha="center",
                fontsize=9, color=RED, fontweight="bold")

    ax.text(7.5, 6.3, "Error Decreases with Each Iteration",
            ha="center", fontsize=12, fontweight="bold", color=RED)

    # Bottom labels
    ax.text(7.5, 1.5,
            "Each tree corrects the errors of the previous ensemble.\n"
            "Learning rate controls how much each tree contributes (prevents overfitting).",
            ha="center", fontsize=11, color="#555555", fontstyle="italic")

    ax.set_title("Gradient Boosting: Sequential Error Correction",
                 fontsize=16, fontweight="bold", color=BLUE, pad=15)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L14_gradient_boosting.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_feature_importance():
    """Horizontal bar chart of feature importances."""
    fig, ax = plt.subplots(figsize=(8, 5))

    features = ["Slope", "TWI", "NDVI", "Dist to River", "Aspect (sin)",
                "Curvature", "Aspect (cos)", "Elevation", "Focal Std(Slope)",
                "Dist to Road"]
    importances = [0.28, 0.18, 0.14, 0.11, 0.08, 0.06, 0.05, 0.04, 0.03, 0.03]

    # Sort for display
    sorted_idx = np.argsort(importances)
    features_sorted = [features[i] for i in sorted_idx]
    importances_sorted = [importances[i] for i in sorted_idx]

    colors = [TEAL if imp >= 0.10 else "#cccccc" for imp in importances_sorted]

    bars = ax.barh(range(len(features_sorted)), importances_sorted,
                   color=colors, edgecolor="white", linewidth=1.5, height=0.7)

    ax.set_yticks(range(len(features_sorted)))
    ax.set_yticklabels(features_sorted, fontsize=11)
    ax.set_xlabel("Importance Score", fontsize=12, fontweight="bold")
    ax.set_title("Feature Importance (Random Forest)\nCanterbury Landslide Model",
                 fontsize=14, fontweight="bold", color=BLUE)

    # Add value labels
    for i, (v, bar) in enumerate(zip(importances_sorted, bars)):
        ax.text(v + 0.005, i, f"{v:.2f}", va="center", fontsize=10,
                fontweight="bold", color=DARK)

    # Highlight top features
    ax.axvline(x=0.10, color=RED, linewidth=1.5, linestyle="--", alpha=0.5)
    ax.text(0.105, 9.5, "Top features\n(importance > 0.10)",
            fontsize=9, color=RED, fontstyle="italic")

    ax.set_xlim(0, 0.35)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L14_feature_importance.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_prediction_map():
    """Feature rasters -> model -> classified map."""
    fig, axes = plt.subplots(1, 6, figsize=(16, 3.5))

    np.random.seed(42)
    n = 60
    from scipy.ndimage import gaussian_filter

    # Synthetic feature rasters
    dem = gaussian_filter(np.random.randn(n, n), sigma=6) * 500 + 800
    slope = np.sqrt(np.gradient(dem, axis=0)**2 + np.gradient(dem, axis=1)**2)
    ndvi = gaussian_filter(np.random.rand(n, n), sigma=4)
    ndvi = (ndvi - ndvi.min()) / (ndvi.max() - ndvi.min())

    features_data = [
        (slope, "Slope", "YlOrBr"),
        (ndvi, "NDVI", "YlGn"),
        (dem, "Elevation", "terrain"),
    ]

    for i, (data, title, cmap) in enumerate(features_data):
        axes[i].imshow(data, cmap=cmap, aspect="equal")
        axes[i].set_title(title, fontsize=10, fontweight="bold", color=DARK)
        axes[i].set_xticks([])
        axes[i].set_yticks([])

    # Arrow
    axes[3].set_xlim(0, 10)
    axes[3].set_ylim(0, 10)
    axes[3].axis("off")
    arrow_box = FancyBboxPatch((1.5, 3.0), 7, 4,
                               boxstyle="round,pad=0.2", facecolor=BLUE,
                               edgecolor="white", linewidth=2, alpha=0.9)
    axes[3].add_patch(arrow_box)
    axes[3].text(5, 5.5, "Random\nForest", ha="center", va="center",
                 fontsize=11, fontweight="bold", color="white")
    axes[3].text(5, 4.0, "Model", ha="center", va="center",
                 fontsize=9, color="#aabbc8")

    # Classified map
    classes = np.zeros((n, n), dtype=int)
    classes[slope > np.percentile(slope, 70)] = 4  # bare ground
    classes[(ndvi > 0.6) & (slope < np.percentile(slope, 50))] = 1  # forest
    classes[(ndvi < 0.3) & (dem < np.percentile(dem, 30))] = 3  # water
    classes[(ndvi > 0.3) & (ndvi < 0.6) & (slope < np.percentile(slope, 40))] = 2  # farmland

    class_cmap = plt.cm.colors.ListedColormap(
        ["#6c757d", "#2d5016", "#d4a556", "#3498db", "#8B4513"])
    class_names = ["Urban", "Forest", "Farm", "Water", "Bare"]

    im = axes[4].imshow(classes, cmap=class_cmap, vmin=0, vmax=4, aspect="equal")
    axes[4].set_title("Classified\nMap", fontsize=10, fontweight="bold", color=DARK)
    axes[4].set_xticks([])
    axes[4].set_yticks([])

    # Probability map
    prob_map = gaussian_filter(np.random.rand(n, n), sigma=3)
    prob_map = (prob_map - prob_map.min()) / (prob_map.max() - prob_map.min())
    prob_map[slope > np.percentile(slope, 60)] += 0.3
    prob_map = np.clip(prob_map, 0, 1)
    axes[5].imshow(prob_map, cmap="RdYlGn_r", aspect="equal", vmin=0, vmax=1)
    axes[5].set_title("Probability\nMap", fontsize=10, fontweight="bold", color=DARK)
    axes[5].set_xticks([])
    axes[5].set_yticks([])

    fig.suptitle("From Feature Rasters to Prediction Maps",
                 fontsize=14, fontweight="bold", color=BLUE, y=1.05)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L14_prediction_map.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


# Generate all figures
print("Generating figures...")
fig_decision_tree()
print("  L14_decision_tree.png")
fig_random_forest()
print("  L14_random_forest.png")
fig_gradient_boosting()
print("  L14_gradient_boosting.png")
fig_feature_importance()
print("  L14_feature_importance.png")
fig_prediction_map()
print("  L14_prediction_map.png")
print("All figures generated.\n")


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

# ── Slide 1: Title ───────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 0.8, 11.5, 0.8, "MODULE 4: MACHINE LEARNING FOR SPATIAL DATA",
            font_size=20, bold=True, color="#aabbc8", alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 1.6, 11.5, 1.2, "Classification & Regression",
            font_size=44, bold=True, color=WHITE, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 3.2, 11.5, 1.0,
            "L14 — Decision Trees, Random Forests, and Gradient Boosting for Spatial Prediction",
            font_size=28, color=TEAL, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 5.0, 11.5, 0.5,
            "University of Canterbury  |  Te Whare Wananga o Waitaha",
            font_size=14, color="#667788")
add_textbox(sl, 0.8, 5.6, 11.5, 0.5,
            "400/600-level  |  Prerequisites: Lecture 13 (Spatial ML Intro)",
            font_size=14, color="#667788")
add_notes(sl,
    "Lecture 14: the algorithms.\n"
    "- Last lecture: WHY spatial ML, feature engineering, spatial CV.\n"
    "- Today: HOW — the models themselves. Decision trees, random forests, "
    "gradient boosting.\n"
    "- Both classification (land cover) and regression (soil moisture).\n"
    "- From model training to GeoTIFF prediction map.")


# ── Slide 2: Learning Objectives ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Learning Objectives")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.0)
add_para(tf, "By the end of this lecture, you will be able to:", font_size=20, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1.  Explain how decision trees make predictions using recursive "
             "feature splitting and apply this to spatial features",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2.  Describe how random forests (bagging) and gradient boosting (sequential "
             "correction) improve upon single decision trees",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3.  Train a classifier and regressor using scikit-learn, evaluate with "
             "confusion matrix and classification report",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "4.  Tune hyperparameters (n_estimators, max_depth) using GridSearchCV "
             "and interpret feature importance plots",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "5.  Generate a spatial prediction map from an sklearn model and save as GeoTIFF",
         font_size=18, color="#555555")
add_notes(sl,
    "Five objectives covering theory and practice.\n"
    "1. Trees: intuition before math.\n"
    "2. Ensembles: why one tree is not enough.\n"
    "3. Workflow: the sklearn API.\n"
    "4. Tuning: practical hyperparameter optimization.\n"
    "5. Deployment: from prediction array to a georeferenced map.")


# ── Slide 3: Decision Trees — Intuition ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Decision Trees: Intuition")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "A decision tree asks a series of yes/no questions about features.",
         font_size=18, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "How it works:", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "1. Pick the feature and threshold that best separates the classes",
         font_size=15, color="#555555")
add_para(tf, "2. Split the data into two groups at that threshold",
         font_size=15, color="#555555")
add_para(tf, "3. Repeat recursively on each group until stopping criterion",
         font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Splitting criteria:", font_size=16, bold=True, color=DARK)
add_para(tf, "Classification: Gini impurity or information gain (entropy)",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "Regression: mean squared error (MSE) reduction",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Strengths: interpretable, handles non-linear relationships, no scaling needed.",
         font_size=14, color="#28a745")
add_para(tf, "Weakness: overfits easily — memorises training data.",
         font_size=14, color=RED)

code = (
    'from sklearn.tree import \\\n'
    '    DecisionTreeClassifier\n'
    '\n'
    'tree = DecisionTreeClassifier(\n'
    '    max_depth=5,\n'
    '    min_samples_leaf=10\n'
    ')\n'
    'tree.fit(X_train, y_train)\n'
    '\n'
    '# Predict\n'
    'y_pred = tree.predict(X_test)\n'
    '\n'
    '# Accuracy\n'
    'from sklearn.metrics \\\n'
    '    import accuracy_score\n'
    'print(accuracy_score(y_test, y_pred))'
)
add_code_textbox(sl, 7.0, 1.4, 5.5, 5.5, code, font_size=12)

add_notes(sl,
    "Decision trees: the building block of all ensemble methods.\n"
    "- Intuition: a flowchart. At each node, the tree asks 'Is slope > 25 deg?' "
    "and sends the data left (yes) or right (no).\n"
    "- Gini impurity: measures how mixed the classes are at a node. The tree chooses "
    "the split that minimizes Gini after splitting.\n"
    "- max_depth controls tree complexity. max_depth=None = fully grown tree = overfitting.\n"
    "- min_samples_leaf prevents very small leaf nodes.\n"
    "- Trees are interpretable: you can visualize the full tree with sklearn.tree.plot_tree().\n"
    "- The fatal weakness: a single tree overfits. This motivates ensembles.")


# ── Slide 4: Decision Tree Figure ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Decision Tree: Spatial Feature Splits")
add_image(sl, os.path.join(FIG_DIR, "L14_decision_tree.png"), 0.8, 1.3, width=11.5)
add_notes(sl,
    "Walk through the tree.\n"
    "- Root node: 'Slope > 25 deg?' — the most informative single split.\n"
    "- Left branch (gentle slopes): next question is about NDVI. "
    "High NDVI = forest. Low NDVI = farmland.\n"
    "- Right branch (steep slopes): TWI question distinguishes bare ground "
    "from areas near water.\n"
    "- Leaf nodes show the predicted class and confidence (e.g., 'Forest, 72%').\n"
    "- Note how spatial features (slope, NDVI, TWI, distance to river) "
    "are used as splitting criteria.\n"
    "- This tree is small for illustration. Real trees have 50+ nodes.")


# ── Slide 5: Random Forests ─────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Random Forests: Ensemble of Trees")
add_image(sl, os.path.join(FIG_DIR, "L14_random_forest.png"), 0.5, 1.3, width=12)
add_textbox(sl, 0.8, 5.5, 11.5, 1.5,
            "Each tree is trained on a random bootstrap sample with a random subset of features. "
            "The ensemble averages out individual tree errors.",
            font_size=15, color="#666666")
add_notes(sl,
    "Random forest = many decision trees + averaging.\n"
    "- Bagging (Bootstrap AGGregation): each tree sees a random subset of training data.\n"
    "- Random feature subsets: at each split, the tree can only choose from sqrt(n_features) "
    "features. This decorrelates the trees.\n"
    "- Classification: majority vote. Regression: mean of predictions.\n"
    "- Result: much lower variance than a single tree. More stable predictions.\n"
    "- Out-of-bag (OOB) error: each tree was not trained on ~37% of the data. "
    "These 'out-of-bag' samples give a free validation estimate.\n"
    "- Random forests are the default algorithm for spatial ML — hard to beat, easy to use.")


# ── Slide 6: Random Forest in Code ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Random Forest Classification in Python")

code = (
    'from sklearn.ensemble \\\n'
    '    import RandomForestClassifier\n'
    'from sklearn.metrics import (\n'
    '    accuracy_score, classification_report,\n'
    '    confusion_matrix\n'
    ')\n'
    '\n'
    '# Train a random forest\n'
    'rf = RandomForestClassifier(\n'
    '    n_estimators=200,     # number of trees\n'
    '    max_depth=15,         # max tree depth\n'
    '    min_samples_leaf=5,   # min samples per leaf\n'
    '    random_state=42,\n'
    '    n_jobs=-1,            # use all CPU cores\n'
    '    oob_score=True        # out-of-bag estimate\n'
    ')\n'
    'rf.fit(X_train, y_train)\n'
    '\n'
    '# Evaluate\n'
    'y_pred = rf.predict(X_test)\n'
    'print(f"Accuracy: {accuracy_score(y_test, y_pred):.3f}")\n'
    'print(f"OOB score: {rf.oob_score_:.3f}")\n'
    'print(classification_report(y_test, y_pred))'
)
add_code_textbox(sl, 0.8, 1.4, 6.5, 5.8, code, font_size=12)

tf = add_rich_textbox(sl, 8.0, 1.5, 4.5, 5.5)
add_para(tf, "Key Parameters", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "n_estimators: more trees = better (but slower). 200-500 typical.",
         font_size=13, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "max_depth: limits tree depth. None = fully grown. 10-20 typical.",
         font_size=13, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "min_samples_leaf: minimum samples in a leaf node. Regularisation.",
         font_size=13, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "n_jobs=-1: parallelise across all CPU cores. Essential for large datasets.",
         font_size=13, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "oob_score=True: free validation using out-of-bag samples.",
         font_size=13, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "classification_report gives precision, recall, F1 per class — "
         "much more useful than accuracy alone.",
         font_size=13, bold=True, color=TEAL)

add_notes(sl,
    "The sklearn API is consistent across all models: .fit(), .predict(), .score().\n"
    "- n_estimators=200 is a good default. Accuracy plateaus around 100-300 trees.\n"
    "- max_depth: set to 10-20 to prevent overfitting. None is fine with enough data.\n"
    "- classification_report: precision (how many predicted positives are correct), "
    "recall (how many actual positives are found), F1 (harmonic mean).\n"
    "- confusion_matrix: shows which classes are confused with which.\n"
    "- OOB score: each tree predicts its OOB samples. Aggregate = validation accuracy "
    "without holding out data. Very useful for spatial data where you want to maximize training data.")


# ── Slide 7: Gradient Boosting ───────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Gradient Boosting: Sequential Error Correction")
add_image(sl, os.path.join(FIG_DIR, "L14_gradient_boosting.png"), 0.5, 1.3, width=12)
add_textbox(sl, 0.8, 5.2, 11.5, 2.0,
            "Unlike random forests (parallel trees), gradient boosting builds trees sequentially. "
            "Each tree focuses on the errors of the previous ensemble. "
            "Often achieves higher accuracy but is more sensitive to hyperparameters.",
            font_size=15, color="#666666")
add_notes(sl,
    "Gradient boosting: the other major ensemble method.\n"
    "- Key difference from random forests: trees are built SEQUENTIALLY, not independently.\n"
    "- Each new tree fits the residuals (errors) of the current model.\n"
    "- Learning rate (eta): controls how much each tree contributes. "
    "Smaller = more robust but needs more trees.\n"
    "- Often outperforms random forests, especially for regression.\n"
    "- But: more hyperparameters to tune, more prone to overfitting.\n"
    "- XGBoost, LightGBM, CatBoost are popular implementations. "
    "sklearn has GradientBoostingClassifier/Regressor.\n"
    "- For this course, we use sklearn's implementation to keep dependencies simple.")


# ── Slide 8: Gradient Boosting in Code ───────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Gradient Boosting in Python")

code = (
    'from sklearn.ensemble import \\\n'
    '    GradientBoostingClassifier\n'
    '\n'
    'gb = GradientBoostingClassifier(\n'
    '    n_estimators=200,\n'
    '    learning_rate=0.1,   # step size\n'
    '    max_depth=5,         # shallow trees\n'
    '    min_samples_leaf=10,\n'
    '    subsample=0.8,       # stochastic GB\n'
    '    random_state=42\n'
    ')\n'
    'gb.fit(X_train, y_train)\n'
    '\n'
    '# Evaluate\n'
    'y_pred = gb.predict(X_test)\n'
    'print(classification_report(y_test, y_pred))\n'
    '\n'
    '# Probability predictions\n'
    'y_prob = gb.predict_proba(X_test)\n'
    'print(f"Shape: {y_prob.shape}")  \n'
    '# (n_samples, n_classes)'
)
add_code_textbox(sl, 0.8, 1.4, 6.0, 5.8, code, font_size=12)

tf = add_rich_textbox(sl, 7.5, 1.5, 5.0, 5.5)
add_para(tf, "Key Differences from RF", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "learning_rate: how much each tree contributes. "
         "Lower = more robust but needs more trees.",
         font_size=13, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "max_depth: typically 3-8 (shallow trees). Deep trees overfit when boosted.",
         font_size=13, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "subsample < 1.0: stochastic gradient boosting. Adds randomness, reduces overfitting.",
         font_size=13, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "predict_proba(): gives class probabilities, not just hard labels. "
         "Essential for susceptibility maps.",
         font_size=13, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "RF vs GB trade-off:", font_size=16, bold=True, color=RED)
add_para(tf, "RF: faster to train, fewer hyperparameters, hard to overfit.",
         font_size=13, color="#555555")
add_para(tf, "GB: often more accurate, more tuning needed, overfits with bad settings.",
         font_size=13, color="#555555")

add_notes(sl,
    "Gradient boosting implementation in sklearn.\n"
    "- learning_rate * n_estimators interaction: reduce learning_rate, increase n_estimators.\n"
    "  A common combination: learning_rate=0.05, n_estimators=500.\n"
    "- max_depth is typically lower than RF: 3-8 for GB vs 10-20 for RF.\n"
    "- subsample=0.8: each tree sees 80% of the data. Reduces overfitting.\n"
    "- predict_proba: returns probability for each class. For a susceptibility map, "
    "we want P(landslide) not just 'landslide/no landslide'.\n"
    "- In the lab, students compare RF and GB on the same dataset. "
    "GB often wins by 2-5% accuracy but takes 3x longer to train.")


# ── Slide 9: Classification Workflow ─────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Classification Workflow: Training Data to Map")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.5)
add_para(tf, "Step-by-step: classifying Canterbury land cover", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=8)

steps = [
    ("1. Prepare training labels", "Known land cover polygons -> rasterise -> binary labels per class"),
    ("2. Build feature matrix", "Stack slope, aspect, NDVI, elevation, distance layers -> X (n_pixels x n_features)"),
    ("3. Remove NoData", "mask = ~np.isnan(X).any(axis=1); X = X[mask]; y = y[mask]"),
    ("4. Split train/test", "Spatial block CV (GroupKFold) — NOT random split"),
    ("5. Train model", "rf = RandomForestClassifier(n_estimators=200).fit(X_train, y_train)"),
    ("6. Evaluate", "confusion_matrix, classification_report, spatial CV accuracy"),
    ("7. Predict full study area", "y_map = rf.predict(X_all) — classify every pixel"),
    ("8. Reshape to raster", "prediction_raster = y_map.reshape(nrows, ncols)"),
    ("9. Save as GeoTIFF", "Write with rasterio, preserving original CRS and transform"),
]

for step, desc in steps:
    add_para(tf, f"{step}:  {desc}", font_size=14, color="#555555")
    add_para(tf, "", font_size=2)

add_notes(sl,
    "The complete classification workflow — students implement this in Lab 14.\n"
    "- Step 1: training labels come from a classified map, field survey, or digitised polygons.\n"
    "- Step 2: feature matrix from L13.\n"
    "- Step 3: critical — NaN values crash sklearn models.\n"
    "- Step 4: spatial CV from L13.\n"
    "- Step 5: one line of code with sklearn.\n"
    "- Step 6: confusion matrix is the key diagnostic.\n"
    "- Step 7: predict on ALL pixels (not just train/test) to make a wall-to-wall map.\n"
    "- Step 8: reshape back to 2D grid.\n"
    "- Step 9: save with rasterio using the original raster's CRS and affine transform.")


# ── Slide 10: Confusion Matrix ──────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Evaluating Classification: Confusion Matrix")

code = (
    'from sklearn.metrics import (\n'
    '    confusion_matrix,\n'
    '    ConfusionMatrixDisplay,\n'
    '    classification_report\n'
    ')\n'
    '\n'
    '# Confusion matrix\n'
    'cm = confusion_matrix(y_test, y_pred)\n'
    'print(cm)\n'
    '\n'
    '# Visual display\n'
    'disp = ConfusionMatrixDisplay(\n'
    '    cm, display_labels=class_names)\n'
    'disp.plot(cmap="Blues")\n'
    'plt.title("Confusion Matrix")\n'
    'plt.tight_layout()\n'
    'plt.show()\n'
    '\n'
    '# Per-class metrics\n'
    'print(classification_report(\n'
    '    y_test, y_pred,\n'
    '    target_names=class_names))'
)
add_code_textbox(sl, 0.8, 1.4, 5.5, 5.8, code, font_size=12)

tf = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf, "Reading the Confusion Matrix", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Rows = actual class", font_size=15, color="#555555", bullet=True)
add_para(tf, "Columns = predicted class", font_size=15, color="#555555", bullet=True)
add_para(tf, "Diagonal = correct predictions", font_size=15, color="#555555", bullet=True)
add_para(tf, "Off-diagonal = errors", font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Key Metrics", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=4)
add_para(tf, "Precision: of all predicted 'forest', how many are really forest?",
         font_size=14, color="#555555")
add_para(tf, "Recall: of all actual forest pixels, how many did we find?",
         font_size=14, color="#555555")
add_para(tf, "F1-score: harmonic mean of precision and recall",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Overall accuracy can be misleading with imbalanced classes. "
         "Always check per-class metrics.",
         font_size=14, bold=True, color=RED)

add_notes(sl,
    "The confusion matrix is the primary diagnostic for classification.\n"
    "- Students should be able to read it: row i, column j = number of class i "
    "samples predicted as class j.\n"
    "- ConfusionMatrixDisplay.plot() gives a nice heatmap.\n"
    "- classification_report gives precision, recall, F1 per class — essential.\n"
    "- Example: a model with 95% overall accuracy might have 0% recall for the 'water' class "
    "if water is only 2% of pixels. Overall accuracy hides this.\n"
    "- For landslide susceptibility: recall of the 'landslide' class is critical — "
    "we want to find ALL landslide-prone areas, even at the cost of some false positives.")


# ── Slide 11: Regression Workflow ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Regression: Predicting Continuous Values")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Same workflow, different target:", font_size=18, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Classification: y is categorical (land cover class 0-4)",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Regression: y is continuous (soil moisture in mm)",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Spatial regression examples:", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Soil moisture from terrain + spectral features",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Soil organic carbon estimation",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Air quality (PM2.5) from land use + traffic + meteorology",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Forest biomass from lidar + satellite features",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Evaluation metrics:", font_size=16, bold=True, color=DARK)
add_para(tf, "R-squared, RMSE, MAE (not accuracy/F1)",
         font_size=15, color="#555555")

code = (
    'from sklearn.ensemble \\\n'
    '    import RandomForestRegressor\n'
    'from sklearn.metrics \\\n'
    '    import mean_squared_error, r2_score\n'
    '\n'
    'rfr = RandomForestRegressor(\n'
    '    n_estimators=200,\n'
    '    max_depth=15,\n'
    '    random_state=42, n_jobs=-1\n'
    ')\n'
    'rfr.fit(X_train, y_train)\n'
    '\n'
    'y_pred = rfr.predict(X_test)\n'
    'rmse = mean_squared_error(\n'
    '    y_test, y_pred, squared=False)\n'
    'r2 = r2_score(y_test, y_pred)\n'
    'print(f"RMSE: {rmse:.2f}")\n'
    'print(f"R2:   {r2:.3f}")'
)
add_code_textbox(sl, 7.0, 1.4, 5.5, 5.5, code, font_size=11)

add_notes(sl,
    "Regression is the continuous-value counterpart to classification.\n"
    "- Same sklearn API: RandomForestRegressor instead of Classifier.\n"
    "- Same spatial CV rules apply.\n"
    "- Metrics: R-squared (proportion of variance explained), RMSE (root mean squared error, "
    "same units as y), MAE (mean absolute error, more robust to outliers).\n"
    "- In the lab, students train a regression model to predict synthetic soil moisture.\n"
    "- The output is a continuous raster map, not a classified map.")


# ── Slide 12: Hyperparameter Tuning ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Hyperparameter Tuning with GridSearchCV")

code = (
    'from sklearn.model_selection import GridSearchCV\n'
    'from sklearn.model_selection import GroupKFold\n'
    '\n'
    '# Define parameter grid\n'
    'param_grid = {\n'
    '    "n_estimators": [100, 200, 500],\n'
    '    "max_depth": [5, 10, 15, None],\n'
    '    "min_samples_leaf": [1, 5, 10],\n'
    '}\n'
    '\n'
    '# Spatial CV splitter\n'
    'spatial_cv = GroupKFold(n_splits=5)\n'
    '\n'
    '# Grid search with spatial CV\n'
    'grid = GridSearchCV(\n'
    '    RandomForestClassifier(random_state=42, n_jobs=-1),\n'
    '    param_grid,\n'
    '    cv=spatial_cv,    # spatial cross-validation!\n'
    '    scoring="f1_macro",\n'
    '    n_jobs=-1,\n'
    '    verbose=1\n'
    ')\n'
    'grid.fit(X, y, groups=block_labels)\n'
    '\n'
    'print(f"Best params: {grid.best_params_}")\n'
    'print(f"Best score:  {grid.best_score_:.3f}")\n'
    'best_model = grid.best_estimator_'
)
add_code_textbox(sl, 0.8, 1.4, 7.0, 5.8, code, font_size=12)

tf = add_rich_textbox(sl, 8.5, 1.5, 4.0, 5.5)
add_para(tf, "GridSearchCV", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Tries every combination of parameters",
         font_size=13, color="#555555", bullet=True)
add_para(tf, "Evaluates each with CV (use spatial CV!)",
         font_size=13, color="#555555", bullet=True)
add_para(tf, "Returns the best model",
         font_size=13, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Critical:", font_size=16, bold=True, color=RED)
add_para(tf, "Pass groups=block_labels to .fit() when using GroupKFold. "
         "Otherwise GridSearchCV uses random folds.",
         font_size=13, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "3 x 4 x 3 = 36 combinations x 5 folds = 180 model fits. "
         "Takes minutes, not hours.",
         font_size=12, color="#888888")

add_notes(sl,
    "Hyperparameter tuning with spatial CV.\n"
    "- GridSearchCV exhaustively searches all parameter combinations.\n"
    "- The key: pass cv=GroupKFold() and groups=block_labels to use spatial CV.\n"
    "  If you forget groups=, it falls back to random splits — spatial leakage in your tuning.\n"
    "- scoring='f1_macro': macro-averaged F1 gives equal weight to each class. "
    "Better than accuracy for imbalanced datasets.\n"
    "- best_estimator_ is the model with the best CV score, already retrained on all data.\n"
    "- Alternative: RandomizedSearchCV for larger search spaces — samples random combinations.\n"
    "- In the lab, students tune n_estimators and max_depth for their random forest.")


# ── Slide 13: Feature Importance ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Feature Importance: What Drives Predictions?")
add_image(sl, os.path.join(FIG_DIR, "L14_feature_importance.png"), 0.5, 1.3, width=6.5)

tf = add_rich_textbox(sl, 7.5, 1.5, 5.0, 5.5)
add_para(tf, "Two Types of Importance", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "1. Impurity-based (default)", font_size=16, bold=True, color=DARK)
add_para(tf, "How much each feature reduces Gini impurity across all splits in all trees.",
         font_size=13, color="#555555")
add_para(tf, "Fast, but biased toward high-cardinality features.",
         font_size=13, color=RED)
add_para(tf, "", font_size=6)
add_para(tf, "2. Permutation importance", font_size=16, bold=True, color=DARK)
add_para(tf, "Shuffle one feature's values and measure accuracy drop. "
         "If accuracy drops a lot, the feature matters.",
         font_size=13, color="#555555")
add_para(tf, "Slower but unbiased. Preferred for spatial ML.",
         font_size=13, color="#28a745")
add_para(tf, "", font_size=8)

code = (
    '# Impurity-based\n'
    'imp = rf.feature_importances_\n'
    '\n'
    '# Permutation-based\n'
    'from sklearn.inspection \\\n'
    '    import permutation_importance\n'
    'result = permutation_importance(\n'
    '    rf, X_test, y_test,\n'
    '    n_repeats=10, n_jobs=-1)\n'
    'perm_imp = result.importances_mean'
)
add_code_textbox(sl, 7.5, 5.0, 5.0, 2.3, code, font_size=11)

add_notes(sl,
    "Feature importance is one of the main advantages of tree-based models.\n"
    "- Impurity-based: rf.feature_importances_. Fast, built-in. But biased toward "
    "features with many unique values (e.g., continuous features dominate over binary).\n"
    "- Permutation importance: more reliable. Shuffle one feature, re-predict, "
    "measure accuracy drop. If shuffling slope causes a 15% accuracy drop, "
    "slope is very important.\n"
    "- In the figure: slope is the most important feature for landslide prediction. "
    "This validates geomorphic theory — steep slopes cause landslides.\n"
    "- Feature importance helps with feature selection: drop the least important features "
    "to reduce computation without losing accuracy.")


# ── Slide 14: From Prediction to GeoTIFF ────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "From sklearn Prediction to GeoTIFF Map")

code = (
    'import rasterio\n'
    'import numpy as np\n'
    '\n'
    '# Predict every pixel\n'
    'y_pred_all = rf.predict(X_all)\n'
    '\n'
    '# Reshape to original raster dimensions\n'
    'prediction_map = np.full(\n'
    '    (nrows, ncols), fill_value=-9999,\n'
    '    dtype=np.float32)\n'
    'prediction_map[valid_mask] = y_pred_all\n'
    '\n'
    '# Save as GeoTIFF using original metadata\n'
    'with rasterio.open("reference.tif") as src:\n'
    '    profile = src.profile.copy()\n'
    '\n'
    'profile.update(\n'
    '    dtype="float32",\n'
    '    count=1,\n'
    '    nodata=-9999\n'
    ')\n'
    '\n'
    'with rasterio.open(\n'
    '    "prediction.tif", "w", **profile\n'
    ') as dst:\n'
    '    dst.write(prediction_map, 1)\n'
    '\n'
    'print("Saved: prediction.tif")'
)
add_code_textbox(sl, 0.8, 1.4, 6.0, 5.8, code, font_size=12)

tf = add_rich_textbox(sl, 7.5, 1.5, 5.0, 5.5)
add_para(tf, "The Final Step", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "sklearn produces a 1D array of predictions.",
         font_size=14, color="#555555")
add_para(tf, "You need to:", font_size=14, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "1. Reshape back to 2D (nrows x ncols)",
         font_size=14, color="#555555")
add_para(tf, "2. Handle NoData pixels (fill_value = -9999)",
         font_size=14, color="#555555")
add_para(tf, "3. Copy CRS and transform from the original raster",
         font_size=14, color="#555555")
add_para(tf, "4. Write with rasterio",
         font_size=14, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "The result: a georeferenced prediction map you can open in QGIS.",
         font_size=15, bold=True, color=TEAL)
add_para(tf, "", font_size=8)
add_para(tf, "For probabilities:", font_size=14, bold=True, color=DARK)
add_para(tf, "y_prob = rf.predict_proba(X_all)", font_size=12, color="#555555", font_name="Consolas")
add_para(tf, "Save P(landslide) as a continuous raster for susceptibility mapping.",
         font_size=13, color="#555555")

add_notes(sl,
    "This is the deployment step: from model to map.\n"
    "- X_all includes ALL pixels in the study area, not just train/test.\n"
    "- valid_mask: a boolean array marking pixels with valid (non-NaN) features.\n"
    "- fill_value: NoData pixels get -9999 (standard GeoTIFF nodata).\n"
    "- rasterio profile: copies CRS (e.g., EPSG:2193), transform (pixel size, origin), "
    "dimensions, data type from the original raster.\n"
    "- The output GeoTIFF is ready to load in QGIS, ArcGIS, or any GIS tool.\n"
    "- predict_proba: for susceptibility maps, save the probability of class 1 (landslide). "
    "This gives a continuous 0-1 susceptibility map instead of binary yes/no.")


# ── Slide 15: Prediction Map Figure ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "From Features to Prediction Maps")
add_image(sl, os.path.join(FIG_DIR, "L14_prediction_map.png"), 0.3, 1.3, width=12.5)
add_textbox(sl, 0.8, 5.2, 11.5, 2.0,
            "Left: input feature rasters (slope, NDVI, elevation). Centre: the random forest model. "
            "Right: classified land cover map and landslide probability map. "
            "The model transforms multi-band inputs into spatial predictions.",
            font_size=15, color="#666666")
add_notes(sl,
    "Visual summary of the entire pipeline.\n"
    "- Three input feature rasters on the left.\n"
    "- The random forest model in the centre — a black box that takes feature vectors "
    "and outputs predictions.\n"
    "- Two output maps on the right: a classified map (discrete classes) and "
    "a probability map (continuous 0-1).\n"
    "- Students will produce both of these in the lab.")


# ── Slide 16: RF vs GB Comparison ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Random Forest vs Gradient Boosting: When to Use Which")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Random Forest", font_size=20, bold=True, color=TEAL)
add_para(tf, "", font_size=4)
add_para(tf, "Parallel trees (embarrassingly parallel)", font_size=14, color="#555555", bullet=True)
add_para(tf, "Robust to hyperparameters — hard to overfit", font_size=14, color="#555555", bullet=True)
add_para(tf, "Good default for most spatial problems", font_size=14, color="#555555", bullet=True)
add_para(tf, "OOB error = free validation", font_size=14, color="#555555", bullet=True)
add_para(tf, "Scales well with n_jobs=-1", font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "Best when:", font_size=16, bold=True, color=DARK)
add_para(tf, "You want a fast, reliable baseline", font_size=14, color="#555555", bullet=True)
add_para(tf, "You have limited time for tuning", font_size=14, color="#555555", bullet=True)
add_para(tf, "Interpretability matters (feature importance)", font_size=14, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "Gradient Boosting", font_size=20, bold=True, color="#e67e22")
add_para(tf2, "", font_size=4)
add_para(tf2, "Sequential trees (cannot parallelise tree building)", font_size=14, color="#555555", bullet=True)
add_para(tf2, "More sensitive to hyperparameters", font_size=14, color="#555555", bullet=True)
add_para(tf2, "Often achieves higher accuracy (1-5% better)", font_size=14, color="#555555", bullet=True)
add_para(tf2, "No built-in OOB error", font_size=14, color="#555555", bullet=True)
add_para(tf2, "Slower to train (sequential)", font_size=14, color="#555555", bullet=True)
add_para(tf2, "", font_size=6)
add_para(tf2, "Best when:", font_size=16, bold=True, color=DARK)
add_para(tf2, "You need maximum accuracy", font_size=14, color="#555555", bullet=True)
add_para(tf2, "You have time/compute for hyperparameter tuning", font_size=14, color="#555555", bullet=True)
add_para(tf2, "Regression problems (often outperforms RF)", font_size=14, color="#555555", bullet=True)

add_para(tf2, "", font_size=8)
add_para(tf2, "Rule of thumb: start with RF. Switch to GB if you need a few more "
         "percent accuracy.", font_size=14, bold=True, color=BLUE)

add_notes(sl,
    "Practical guidance for choosing between RF and GB.\n"
    "- Start with RF: it is the safe default. Rarely makes things worse.\n"
    "- GB shines when you have time to tune: learning_rate, max_depth, n_estimators, "
    "subsample. With default parameters, GB can underperform RF.\n"
    "- For spatial regression (soil moisture, biomass), GB is often better.\n"
    "- For spatial classification (land cover), RF and GB are usually close.\n"
    "- XGBoost (not in sklearn) is the fastest GB implementation. "
    "LightGBM is even faster for large datasets.\n"
    "- In the lab, students train both and compare — this builds intuition.")


# ── Slide 17: Case Study: Canterbury Land Cover ──────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Case Study: Canterbury Land Cover Classification")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "5-Class Problem", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "1. Urban (buildings, roads, impervious)", font_size=15, color="#6c757d", bullet=True)
add_para(tf, "2. Forest (native bush, plantation)", font_size=15, color="#2d5016", bullet=True)
add_para(tf, "3. Farmland (pasture, crops)", font_size=15, color="#d4a556", bullet=True)
add_para(tf, "4. Water (rivers, lakes, coast)", font_size=15, color="#3498db", bullet=True)
add_para(tf, "5. Bare ground (rock, gravel, tussock)", font_size=15, color="#8B4513", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Features Used", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=4)
add_para(tf, "Terrain: slope, aspect (sin/cos), elevation, TWI",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "Spectral: NDVI, NDWI, band ratios",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "Proximity: distance to roads, rivers",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "Texture: focal mean and std of NDVI",
         font_size=14, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "Expected Results (synthetic data)", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_para(tf2, "Random Forest (200 trees):", font_size=16, bold=True, color=DARK)
add_para(tf2, "  Random CV accuracy:  0.88", font_size=14, color=RED, font_name="Consolas")
add_para(tf2, "  Spatial CV accuracy: 0.76", font_size=14, color="#28a745", font_name="Consolas")
add_para(tf2, "", font_size=6)
add_para(tf2, "Gradient Boosting (200 trees, lr=0.1):", font_size=16, bold=True, color=DARK)
add_para(tf2, "  Random CV accuracy:  0.90", font_size=14, color=RED, font_name="Consolas")
add_para(tf2, "  Spatial CV accuracy: 0.78", font_size=14, color="#28a745", font_name="Consolas")
add_para(tf2, "", font_size=8)
add_para(tf2, "12% accuracy gap = spatial leakage when using random CV.",
         font_size=14, bold=True, color=RED)
add_para(tf2, "", font_size=6)
add_para(tf2, "Most important features: NDVI, slope, elevation.",
         font_size=14, bold=True, color=TEAL)

add_notes(sl,
    "The lab case study that ties everything together.\n"
    "- 5 land cover classes on synthetic Canterbury data.\n"
    "- Students build the full pipeline: features -> train -> evaluate -> predict -> map.\n"
    "- The spatial CV vs random CV comparison reinforces L13's key message.\n"
    "- Feature importance reveals that NDVI is the strongest feature (makes sense: "
    "vegetation is the primary discriminator between forest/farmland/bare).\n"
    "- Slope helps separate bare ground (steep) from farmland (flat).\n"
    "- The 2% improvement from GB over RF is typical for well-tuned models.")


# ── Slide 18: Summary ───────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "KEY CONCEPTS", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Today's Takeaways", font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 3.5)
add_para(tf, "1.  Decision trees split on spatial features (slope, NDVI, distance) — "
         "interpretable but overfit alone", font_size=19, color=DARK)
add_para(tf, "2.  Random forests (bagging) and gradient boosting (sequential correction) "
         "are the workhorses of spatial ML", font_size=19, color=DARK)
add_para(tf, "3.  Evaluate classification with confusion matrix and per-class metrics, "
         "not just overall accuracy", font_size=19, color=DARK)
add_para(tf, "4.  Tune hyperparameters with GridSearchCV using spatial CV (GroupKFold + groups)",
         font_size=19, color=DARK)
add_para(tf, "5.  Feature importance reveals which spatial variables drive predictions — "
         "validates domain knowledge", font_size=19, color=DARK)

tf2 = add_rich_textbox(sl, 0.8, 6.0, 11.5, 1.2)
add_para(tf2, "Next lecture (L15): Unsupervised learning for spatial data — "
         "k-means clustering, DBSCAN, and dimensionality reduction for land cover mapping.",
         font_size=16, color="#555555")

add_notes(sl,
    "Five takeaways:\n"
    "1. Trees are the building blocks — understand splits, Gini, overfitting.\n"
    "2. RF and GB are ensembles that fix overfitting. RF is the safe default.\n"
    "3. Confusion matrix > accuracy. Always check per-class metrics.\n"
    "4. GridSearchCV + spatial CV = honest hyperparameter optimization.\n"
    "5. Feature importance connects ML to domain science.\n\n"
    "Next lecture moves to unsupervised methods: what if you don't have labels?")


# ── Slide 19: Lab Preview ───────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.0, 11.5, 0.6, "LAB 14 PREVIEW", font_size=20, bold=True,
            color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0,
            "Classification & Regression for Spatial Data",
            font_size=32, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)

tf = add_rich_textbox(sl, 2.0, 3.5, 9.0, 3.5)
add_para(tf, "Create synthetic 5-class land cover dataset for Canterbury",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Train a random forest classifier with scikit-learn",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Evaluate with confusion matrix and classification report",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Tune hyperparameters with GridSearchCV (spatial CV)",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Compare random forest vs gradient boosting",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Generate a prediction map and plot feature importance",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Exercise: train a regression model for soil moisture",
         font_size=18, color=TEAL, bullet=True)

add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "Open the Jupyter notebook: Lab14_Classification_Regression.ipynb",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Lab 14 covers:\n"
    "- Synthetic Canterbury land cover with 5 classes.\n"
    "- Full classification pipeline: train, evaluate, tune, predict.\n"
    "- RF vs GB comparison — students see the accuracy difference.\n"
    "- Feature importance plot — validates that NDVI and slope are key.\n"
    "- Regression exercise: predict continuous soil moisture from terrain features.\n"
    "- Spatial CV comparison: random vs spatial accuracy gap.")


# ── Slide 20: Further Reading ───────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Further Reading and References")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.5)
add_para(tf, "Algorithms", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Breiman, L. (2001). Random forests. Machine Learning, 45(1), 5-32. "
         "[The original RF paper]",
         font_size=14, color="#555555")
add_para(tf, "Friedman, J.H. (2001). Greedy function approximation: a gradient boosting machine. "
         "Annals of Statistics, 29(5), 1189-1232.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Spatial ML Applications", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Maxwell, A.E., Warner, T.A., Fang, F. (2018). Implementation of machine-learning "
         "classification in remote sensing. Int. J. Remote Sensing, 39(9), 2784-2817.",
         font_size=14, color="#555555")
add_para(tf, "Goetz, J.N., Brenning, A., Petschko, H., Leopold, P. (2015). Evaluating machine learning "
         "and statistical prediction techniques for landslide susceptibility modeling. "
         "Computers & Geosciences, 81, 1-11.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "scikit-learn Documentation", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Ensemble methods: https://scikit-learn.org/stable/modules/ensemble.html",
         font_size=14, color="#555555")
add_para(tf, "Model evaluation: https://scikit-learn.org/stable/modules/model_evaluation.html",
         font_size=14, color="#555555")
add_para(tf, "GridSearchCV: https://scikit-learn.org/stable/modules/grid_search.html",
         font_size=14, color="#555555")

add_notes(sl,
    "References for deeper study.\n"
    "- Breiman (2001): the original random forests paper. Accessible and well-written.\n"
    "- Friedman (2001): gradient boosting. More mathematical but foundational.\n"
    "- Maxwell et al. (2018): excellent review of ML for remote sensing classification.\n"
    "- Goetz et al. (2015): directly relevant — ML for landslide susceptibility with "
    "spatial CV comparison.\n"
    "- sklearn docs: the best practical reference for implementation details.\n"
    "- 600-level students: read at least Breiman (2001) and one of the application papers.")


# ── Save ─────────────────────────────────────────────────────────────────
pptx_path = os.path.join(SCRIPT_DIR, "L14_Classification_Regression.pptx")
prs.save(pptx_path)
print(f"Saved: {pptx_path} ({len(prs.slides)} slides)")
print("Done.")
