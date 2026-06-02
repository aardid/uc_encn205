"""
Build Lecture 16: Uncertainty & Validation
Advanced GIS Module — Machine Learning for Spatial Data (400/600-level)

Generates:
  - Figures as PNG in slides/figures/L16_*.png
  - PowerPoint: slides/L16_Uncertainty_Validation.pptx (~20 slides)

Prerequisites: Students have completed L13-L15 (spatial ML intro, feature engineering,
spatial CV, random forests, gradient boosting, classification, susceptibility mapping).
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

def fig_ensemble_uncertainty():
    """Individual trees -> mean prediction +/- std."""
    np.random.seed(42)
    fig, axes = plt.subplots(1, 3, figsize=(15, 5))

    x = np.linspace(0, 10, 200)

    # Panel 1: Individual tree predictions
    n_trees = 8
    colors = plt.cm.tab10(np.linspace(0, 1, n_trees))
    tree_preds = []
    for i in range(n_trees):
        noise = np.random.normal(0, 0.15, len(x))
        base = 0.3 + 0.4 * np.sin(x * 0.8 + np.random.uniform(-0.5, 0.5)) + noise
        base = np.clip(base, 0, 1)
        tree_preds.append(base)
        axes[0].plot(x, base, color=colors[i], alpha=0.5, linewidth=1.2,
                     label=f"Tree {i+1}")
    axes[0].set_title("Individual Tree Predictions", fontsize=13,
                      fontweight="bold", color=BLUE)
    axes[0].set_xlabel("Spatial Position", fontsize=11)
    axes[0].set_ylabel("P(landslide)", fontsize=11)
    axes[0].set_ylim(-0.05, 1.05)
    axes[0].legend(fontsize=7, ncol=2, loc="upper right")
    axes[0].grid(True, alpha=0.3)

    # Panel 2: Mean prediction
    tree_preds = np.array(tree_preds)
    mean_pred = tree_preds.mean(axis=0)
    std_pred = tree_preds.std(axis=0)

    axes[1].plot(x, mean_pred, color=BLUE, linewidth=2.5, label="Mean")
    axes[1].fill_between(x, mean_pred - std_pred, mean_pred + std_pred,
                         alpha=0.3, color=TEAL, label="Mean +/- 1 std")
    axes[1].fill_between(x, mean_pred - 2*std_pred, mean_pred + 2*std_pred,
                         alpha=0.15, color=TEAL, label="Mean +/- 2 std")
    axes[1].set_title("Ensemble Mean +/- Std", fontsize=13,
                      fontweight="bold", color=BLUE)
    axes[1].set_xlabel("Spatial Position", fontsize=11)
    axes[1].set_ylabel("P(landslide)", fontsize=11)
    axes[1].set_ylim(-0.05, 1.05)
    axes[1].legend(fontsize=9)
    axes[1].grid(True, alpha=0.3)

    # Panel 3: Uncertainty map (2D)
    from scipy.ndimage import gaussian_filter
    uncertainty_2d = np.random.rand(30, 30)
    uncertainty_2d = gaussian_filter(uncertainty_2d, sigma=3) * 0.3
    im = axes[2].imshow(uncertainty_2d, cmap="YlOrRd", vmin=0, vmax=0.3)
    axes[2].set_title("Spatial Uncertainty Map\n(Std of Tree Predictions)", fontsize=13,
                      fontweight="bold", color=BLUE)
    axes[2].set_xticks([])
    axes[2].set_yticks([])
    plt.colorbar(im, ax=axes[2], shrink=0.7, label="Prediction Std")

    fig.suptitle("Uncertainty from Random Forest Ensemble", fontsize=16,
                 fontweight="bold", color=DARK, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L16_ensemble_uncertainty.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_roc_curve():
    """ROC curve with AUC annotation."""
    np.random.seed(42)
    from scipy.special import expit

    # Simulate scores
    n = 500
    y_true = np.random.binomial(1, 0.3, n)
    scores = y_true * np.random.normal(1.5, 1, n) + (1-y_true) * np.random.normal(-0.5, 1, n)
    y_score = expit(scores)

    # Compute ROC manually
    thresholds = np.linspace(0, 1, 200)
    tpr_list = []
    fpr_list = []
    for t in thresholds:
        y_pred = (y_score >= t).astype(int)
        tp = ((y_pred == 1) & (y_true == 1)).sum()
        fp = ((y_pred == 1) & (y_true == 0)).sum()
        fn = ((y_pred == 0) & (y_true == 1)).sum()
        tn = ((y_pred == 0) & (y_true == 0)).sum()
        tpr_list.append(tp / max(tp + fn, 1))
        fpr_list.append(fp / max(fp + tn, 1))

    # Sort by FPR
    sorted_pairs = sorted(zip(fpr_list, tpr_list))
    fpr_sorted = [p[0] for p in sorted_pairs]
    tpr_sorted = [p[1] for p in sorted_pairs]

    # AUC approximation
    auc = np.trapz(tpr_sorted, fpr_sorted)

    fig, ax = plt.subplots(figsize=(7, 7))
    ax.plot(fpr_sorted, tpr_sorted, color=BLUE, linewidth=3,
            label=f"Random Forest (AUC = {auc:.3f})")
    ax.plot([0, 1], [0, 1], color="#cccccc", linewidth=2, linestyle="--",
            label="Random Classifier (AUC = 0.500)")
    ax.fill_between(fpr_sorted, tpr_sorted, alpha=0.15, color=BLUE)

    ax.set_xlabel("False Positive Rate (1 - Specificity)", fontsize=13)
    ax.set_ylabel("True Positive Rate (Sensitivity / Recall)", fontsize=13)
    ax.set_title("Receiver Operating Characteristic (ROC) Curve", fontsize=15,
                 fontweight="bold", color=BLUE)
    ax.legend(fontsize=12, loc="lower right")
    ax.set_xlim(-0.02, 1.02)
    ax.set_ylim(-0.02, 1.02)
    ax.set_aspect("equal")
    ax.grid(True, alpha=0.3)

    # Annotate AUC region
    ax.text(0.55, 0.35, f"AUC = {auc:.3f}", fontsize=20, fontweight="bold",
            color=BLUE, ha="center")
    ax.text(0.55, 0.28, "Higher = better\nseparation", fontsize=11,
            color="#666666", ha="center")

    # Annotate optimal threshold region
    optimal_idx = np.argmax(np.array(tpr_sorted) - np.array(fpr_sorted))
    ax.scatter([fpr_sorted[optimal_idx]], [tpr_sorted[optimal_idx]],
               s=150, color=RED, zorder=5, edgecolors="black", linewidths=1.5)
    ax.annotate("Optimal\nthreshold",
                xy=(fpr_sorted[optimal_idx], tpr_sorted[optimal_idx]),
                xytext=(fpr_sorted[optimal_idx] + 0.15, tpr_sorted[optimal_idx] - 0.12),
                fontsize=11, fontweight="bold", color=RED,
                arrowprops=dict(arrowstyle="-|>", color=RED, lw=1.5))

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L16_roc_curve.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_confusion_matrix():
    """Annotated confusion matrix with derived metrics."""
    fig, axes = plt.subplots(1, 2, figsize=(14, 6))

    # Confusion matrix values
    cm = np.array([[310, 40],
                   [25, 125]])
    labels = ["Stable (0)", "Landslide (1)"]

    # Panel 1: The matrix
    im = axes[0].imshow(cm, cmap="Blues", aspect="equal")
    axes[0].set_xticks([0, 1])
    axes[0].set_yticks([0, 1])
    axes[0].set_xticklabels(labels, fontsize=11)
    axes[0].set_yticklabels(labels, fontsize=11)
    axes[0].set_xlabel("Predicted", fontsize=13, fontweight="bold")
    axes[0].set_ylabel("Actual", fontsize=13, fontweight="bold")
    axes[0].set_title("Confusion Matrix", fontsize=15, fontweight="bold", color=BLUE)

    # Annotate cells
    cell_labels = [["TN = 310", "FP = 40"],
                   ["FN = 25", "TP = 125"]]
    cell_colors = [["#333333", RED],
                   [RED, "#333333"]]
    for i in range(2):
        for j in range(2):
            axes[0].text(j, i, cell_labels[i][j], ha="center", va="center",
                        fontsize=16, fontweight="bold", color=cell_colors[i][j])

    # Panel 2: Derived metrics
    axes[1].axis("off")
    tn, fp, fn, tp = 310, 40, 25, 125
    accuracy = (tp + tn) / (tp + tn + fp + fn)
    precision = tp / (tp + fp)
    recall = tp / (tp + fn)
    f1 = 2 * precision * recall / (precision + recall)
    specificity = tn / (tn + fp)

    metrics = [
        ("Accuracy", f"{accuracy:.3f}", "(TP+TN) / Total", BLUE),
        ("Precision", f"{precision:.3f}", "TP / (TP+FP) -- Of predicted +, how many correct?", TEAL),
        ("Recall (Sensitivity)", f"{recall:.3f}", "TP / (TP+FN) -- Of actual +, how many found?", TEAL),
        ("Specificity", f"{specificity:.3f}", "TN / (TN+FP) -- Of actual -, how many correct?", "#6c757d"),
        ("F1 Score", f"{f1:.3f}", "Harmonic mean of precision and recall", RED),
    ]

    axes[1].set_title("Classification Metrics", fontsize=15, fontweight="bold", color=BLUE)
    y_start = 0.85
    for i, (name, value, desc, color) in enumerate(metrics):
        y = y_start - i * 0.17
        axes[1].text(0.05, y, name, fontsize=14, fontweight="bold", color=color,
                    transform=axes[1].transAxes, va="center")
        axes[1].text(0.55, y, value, fontsize=18, fontweight="bold", color=color,
                    transform=axes[1].transAxes, va="center", fontfamily="monospace")
        axes[1].text(0.05, y - 0.05, desc, fontsize=9, color="#888888",
                    transform=axes[1].transAxes, va="center")

    # Key message
    axes[1].text(0.05, 0.05, "For hazard mapping: recall matters most!\n"
                 "Missing a real landslide (FN) is worse than a false alarm (FP).",
                fontsize=11, fontweight="bold", color=RED,
                transform=axes[1].transAxes, va="center")

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L16_confusion_matrix.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_residual_map():
    """Spatial plot of prediction errors showing clustering."""
    np.random.seed(42)
    from scipy.ndimage import gaussian_filter

    fig, axes = plt.subplots(1, 2, figsize=(13, 6))

    grid_size = 40

    # Residual map with spatial structure
    base_residual = np.random.normal(0, 0.1, (grid_size, grid_size))
    # Add spatial structure (errors are not random!)
    structured = gaussian_filter(np.random.normal(0, 0.3, (grid_size, grid_size)), sigma=6)
    residuals = base_residual + structured
    residuals = np.clip(residuals, -0.5, 0.5)

    im1 = axes[0].imshow(residuals, cmap="RdBu_r", vmin=-0.5, vmax=0.5, aspect="equal")
    axes[0].set_title("Prediction Residuals\n(Actual - Predicted)", fontsize=14,
                      fontweight="bold", color=BLUE)
    plt.colorbar(im1, ax=axes[0], shrink=0.7, label="Residual")
    axes[0].set_xticks([])
    axes[0].set_yticks([])

    # Circle clusters of high residuals
    circle1 = plt.Circle((10, 12), 5, fill=False, edgecolor=RED, linewidth=2.5,
                          linestyle="--")
    circle2 = plt.Circle((30, 28), 6, fill=False, edgecolor=RED, linewidth=2.5,
                          linestyle="--")
    axes[0].add_patch(circle1)
    axes[0].add_patch(circle2)
    axes[0].text(10, 5, "Clustered\nerrors!", fontsize=10, fontweight="bold",
                color=RED, ha="center")
    axes[0].text(30, 20, "Spatial\npattern!", fontsize=10, fontweight="bold",
                color=RED, ha="center")

    # Ideal residual map (no spatial structure)
    ideal = np.random.normal(0, 0.12, (grid_size, grid_size))
    im2 = axes[1].imshow(ideal, cmap="RdBu_r", vmin=-0.5, vmax=0.5, aspect="equal")
    axes[1].set_title("Ideal: Spatially Random Residuals\n(No Structure)", fontsize=14,
                      fontweight="bold", color="#28a745")
    plt.colorbar(im2, ax=axes[1], shrink=0.7, label="Residual")
    axes[1].set_xticks([])
    axes[1].set_yticks([])

    fig.suptitle("Are Prediction Errors Spatially Random?", fontsize=16,
                 fontweight="bold", color=DARK, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L16_residual_map.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_probability_map():
    """Continuous probability map vs categorical risk map."""
    np.random.seed(42)
    from scipy.ndimage import gaussian_filter

    grid_size = 50
    prob = np.random.rand(grid_size, grid_size)
    prob = gaussian_filter(prob, sigma=5)
    prob = (prob - prob.min()) / (prob.max() - prob.min())

    fig, axes = plt.subplots(1, 2, figsize=(14, 6))

    # Panel 1: Continuous probability
    im1 = axes[0].imshow(prob, cmap="YlOrRd", vmin=0, vmax=1, aspect="equal")
    axes[0].set_title("Continuous Probability Map", fontsize=14,
                      fontweight="bold", color=BLUE)
    cbar1 = plt.colorbar(im1, ax=axes[0], shrink=0.7)
    cbar1.set_label("P(landslide)", fontsize=11)
    axes[0].set_xticks([])
    axes[0].set_yticks([])
    axes[0].text(0.5, -0.08, "Full information preserved\nBest for technical users",
                transform=axes[0].transAxes, ha="center", fontsize=10, color="#555555")

    # Panel 2: Categorical risk
    from matplotlib.colors import ListedColormap
    categories = np.zeros_like(prob, dtype=int)
    categories[prob >= 0.25] = 1
    categories[prob >= 0.50] = 2
    categories[prob >= 0.75] = 3

    risk_cmap = ListedColormap(["#28a745", "#ffc107", "#fd7e14", "#dc3545"])
    im2 = axes[1].imshow(categories, cmap=risk_cmap, vmin=0, vmax=3, aspect="equal")
    axes[1].set_title("Categorical Risk Map", fontsize=14,
                      fontweight="bold", color=BLUE)
    axes[1].set_xticks([])
    axes[1].set_yticks([])

    # Custom legend
    legend_elements = [
        mpatches.Patch(color="#28a745", label="Low (P < 0.25)"),
        mpatches.Patch(color="#ffc107", label="Moderate (0.25-0.50)"),
        mpatches.Patch(color="#fd7e14", label="High (0.50-0.75)"),
        mpatches.Patch(color="#dc3545", label="Very High (P > 0.75)"),
    ]
    axes[1].legend(handles=legend_elements, loc="lower right", fontsize=9,
                   title="Risk Category", title_fontsize=10, framealpha=0.9)
    axes[1].text(0.5, -0.08, "Information lost through classification\nBetter for public communication",
                transform=axes[1].transAxes, ha="center", fontsize=10, color="#555555")

    fig.suptitle("Communicating Susceptibility: Continuous vs Categorical", fontsize=16,
                 fontweight="bold", color=DARK, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L16_probability_map.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


# Generate all figures
print("Generating L16 figures...")
fig_ensemble_uncertainty()
print("  L16_ensemble_uncertainty.png")
fig_roc_curve()
print("  L16_roc_curve.png")
fig_confusion_matrix()
print("  L16_confusion_matrix.png")
fig_residual_map()
print("  L16_residual_map.png")
fig_probability_map()
print("  L16_probability_map.png")
print("All L16 figures generated.\n")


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

# -- Slide 1: Title slide ─────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 0.8, 11.5, 0.8, "MACHINE LEARNING FOR SPATIAL DATA", font_size=20,
            bold=True, color="#aabbc8", alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 1.6, 11.5, 1.2, "Uncertainty & Validation",
            font_size=44, bold=True, color=WHITE, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 3.2, 11.5, 1.0,
            "L16 --- How Much Should We Trust Our Predictions?",
            font_size=28, color=TEAL, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 5.0, 11.5, 0.5,
            "University of Canterbury  |  Te Whare Wananga o Waitaha",
            font_size=14, color="#667788")
add_textbox(sl, 0.8, 5.6, 11.5, 0.5,
            "400/600-level  |  Module 4: Spatial ML  |  Prerequisites: L13-L15",
            font_size=14, color="#667788")
add_notes(sl,
    "Welcome to Lecture 16 on Uncertainty and Validation.\n"
    "- This is the final lecture of Module 4.\n"
    "- We move from building models to critically evaluating them.\n"
    "- Key question: how much should a decision-maker trust a susceptibility map?\n"
    "- Topics: ensemble uncertainty, classification metrics, spatial residuals, communication.")

# -- Slide 2: Learning Objectives ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Learning Objectives")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.0)
add_para(tf, "By the end of this lecture, you will be able to:", font_size=20, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1.  Quantify prediction uncertainty from random forest ensembles using the "
             "standard deviation of tree predictions",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2.  Evaluate classification models using confusion matrix, precision, recall, "
             "F1 score, ROC curve, and AUC",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3.  Diagnose spatial patterns in model residuals that indicate missing "
             "features or model misspecification",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "4.  Communicate model uncertainty to non-technical stakeholders using probability "
             "maps and risk categories",
         font_size=18, color="#555555")
add_notes(sl,
    "Four objectives aligned to MLO3 (Evaluate) and MLO4 (Quantify and Communicate).\n"
    "1. Quantify - ensemble uncertainty is free with random forests.\n"
    "2. Evaluate - the full classification metrics toolkit.\n"
    "3. Diagnose - spatial residuals reveal model weaknesses.\n"
    "4. Communicate - the bridge between technical output and real-world use.")

# -- Slide 3: Why Uncertainty Matters ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Why Uncertainty Matters for Decision-Making")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.8, 5.5)
add_para(tf, "A prediction without uncertainty is incomplete.", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=8)
add_para(tf, "Scenario A:", font_size=16, bold=True, color=RED)
add_para(tf, "\"This site has 0.72 susceptibility.\"", font_size=15, color="#555555")
add_para(tf, "What does 0.72 mean? High confidence? Many nearby landslides?",
         font_size=13, color="#888888")
add_para(tf, "", font_size=6)
add_para(tf, "Scenario B:", font_size=16, bold=True, color="#28a745")
add_para(tf, "\"This site has 0.72 +/- 0.15 susceptibility. Trees disagree here; "
             "the model is uncertain because this geology type is underrepresented "
             "in the training data.\"",
         font_size=15, color="#555555")
add_para(tf, "Now the decision-maker knows where to investigate further.",
         font_size=13, color="#888888")
add_para(tf, "", font_size=8)
add_para(tf, "Uncertainty is not a weakness --- it is honesty.",
         font_size=18, bold=True, color=TEAL)

tf2 = add_rich_textbox(sl, 7.2, 1.5, 5.5, 5.5)
add_para(tf2, "Who needs uncertainty?", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=4)
add_para(tf2, "Engineers: design conservatively where uncertainty is high",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "Planners: prioritise field checks in uncertain areas",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "Emergency managers: trigger response based on confidence",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "Researchers: identify where models need improvement",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "", font_size=8)
add_para(tf2, "Sources of uncertainty:", font_size=16, bold=True, color=BLUE)
add_para(tf2, "Aleatoric: inherent randomness in the system",
         font_size=14, color="#555555", bullet=True)
add_para(tf2, "Epistemic: limited data or model knowledge",
         font_size=14, color="#555555", bullet=True)
add_para(tf2, "ML ensembles primarily capture epistemic uncertainty.",
         font_size=14, bold=True, color="#888888")

add_notes(sl,
    "Frame uncertainty as essential, not optional.\n"
    "- The contrast between Scenario A and B shows the practical value.\n"
    "- Without uncertainty, a decision-maker treats all 0.72 predictions equally.\n"
    "  With uncertainty, they know which 0.72 predictions are reliable and which are not.\n"
    "- Aleatoric vs epistemic: aleatoric cannot be reduced with more data;\n"
    "  epistemic can. RF ensemble variance primarily captures epistemic uncertainty.\n"
    "- For Part C of Assignment 4, students should discuss these concepts critically.")

# -- Slide 4: Ensemble Uncertainty (with figure) ────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Prediction Uncertainty from Random Forest Ensembles")
add_image(sl, os.path.join(FIG_DIR, "L16_ensemble_uncertainty.png"), 0.3, 1.3, width=12.5)
add_textbox(sl, 0.8, 6.3, 11.5, 0.5,
            "Each tree in the forest makes a slightly different prediction. "
            "The spread (std) across trees quantifies prediction uncertainty.",
            font_size=14, color="#666666")
add_notes(sl,
    "This is the simplest and most intuitive form of ML uncertainty.\n"
    "- Left panel: 8 individual trees each make slightly different predictions.\n"
    "  Where they agree (low spread), we are confident.\n"
    "  Where they disagree (high spread), we are uncertain.\n"
    "- Middle panel: the ensemble mean +/- 1 and 2 standard deviations.\n"
    "  This is analogous to confidence intervals.\n"
    "- Right panel: spatial map of the standard deviation.\n"
    "  High-uncertainty regions may correspond to rare feature combinations\n"
    "  or areas underrepresented in the training data.\n"
    "- Key message: this uncertainty quantification is FREE with random forests.\n"
    "  You already have it - you just need to extract it.")

# -- Slide 5: Extracting Uncertainty from RF ─────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Extracting Uncertainty from model.estimators_")

code = (
    "# Access individual tree predictions\n"
    "# rf is a fitted RandomForestClassifier\n"
    "\n"
    "# Get prediction from each tree\n"
    "tree_preds = np.array([\n"
    "    tree.predict_proba(X_grid)[:, 1]\n"
    "    for tree in rf.estimators_\n"
    "])\n"
    "# Shape: (n_trees, n_pixels)\n"
    "\n"
    "# Mean prediction = ensemble probability\n"
    "mean_pred = tree_preds.mean(axis=0)\n"
    "\n"
    "# Uncertainty = std across trees\n"
    "uncertainty = tree_preds.std(axis=0)\n"
    "\n"
    "# Reshape to map grids\n"
    "pred_map = mean_pred.reshape(nrows, ncols)\n"
    "unc_map = uncertainty.reshape(nrows, ncols)\n"
    "\n"
    "# Plot side by side\n"
    "fig, (ax1, ax2) = plt.subplots(1, 2)\n"
    "ax1.imshow(pred_map, cmap=\"YlOrRd\")\n"
    "ax1.set_title(\"Susceptibility\")\n"
    "ax2.imshow(unc_map, cmap=\"Purples\")\n"
    "ax2.set_title(\"Uncertainty (std)\")"
)
add_code_textbox(sl, 0.8, 1.4, 5.8, 5.8, code, font_size=12)

tf = add_rich_textbox(sl, 7.2, 1.5, 5.5, 5.5)
add_para(tf, "Key insight:", font_size=18, bold=True, color=BLUE)
add_para(tf, "model.estimators_ gives you access to every individual tree in the forest.",
         font_size=15, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Interpretation of uncertainty:", font_size=16, bold=True, color=TEAL)
add_para(tf, "Low std (~0.05): trees agree. Prediction is reliable.",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "High std (~0.3): trees disagree. Prediction is uncertain.",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "High uncertainty often occurs in:", font_size=16, bold=True, color=BLUE)
add_para(tf, "Areas with rare feature combinations", font_size=14, color="#555555", bullet=True)
add_para(tf, "Transition zones between classes", font_size=14, color="#555555", bullet=True)
add_para(tf, "Regions underrepresented in training data", font_size=14, color="#555555", bullet=True)
add_para(tf, "Areas with noisy or conflicting features", font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "Compute time: scales with n_trees x n_pixels.",
         font_size=13, color="#888888")

add_notes(sl,
    "Practical implementation of ensemble uncertainty.\n"
    "- model.estimators_ is a list of all fitted DecisionTreeClassifier objects.\n"
    "- Each tree's predict_proba gives its own probability estimate.\n"
    "- The standard deviation across trees is the uncertainty measure.\n"
    "- This is NOT the same as the probability value itself.\n"
    "  P=0.5 could be low uncertainty (all trees say 0.5) or high uncertainty\n"
    "  (half say 0.0, half say 1.0).\n"
    "- Computational note: this requires calling predict_proba on each tree individually.\n"
    "  For large grids, this can be slow. Consider batching.\n"
    "- Students will implement this in the lab.")

# -- Slide 6: Probability Calibration ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Probability Calibration: Are Our Probabilities Real?")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.8, 5.5)
add_para(tf, "When a model says P = 0.7, does the event really occur 70% of the time?",
         font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "Calibrated model:", font_size=16, bold=True, color="#28a745")
add_para(tf, "Among all pixels with P(landslide)=0.7, approximately 70% actually have landslides.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Uncalibrated model:", font_size=16, bold=True, color=RED)
add_para(tf, "Among all pixels with P(landslide)=0.7, perhaps only 40% have landslides. "
             "The model is overconfident.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Random forests tend to be underconfident:", font_size=16, bold=True, color=BLUE)
add_para(tf, "Probabilities are squeezed toward 0.5 because trees are averaged.",
         font_size=14, color="#555555")
add_para(tf, "Calibration can be improved with CalibratedClassifierCV.",
         font_size=14, color="#555555")

code = (
    "from sklearn.calibration import \\\n"
    "    calibration_curve\n"
    "\n"
    "# Check calibration\n"
    "prob_true, prob_pred = calibration_curve(\n"
    "    y_test, y_proba, n_bins=10\n"
    ")\n"
    "\n"
    "plt.plot(prob_pred, prob_true, \"s-\")\n"
    "plt.plot([0, 1], [0, 1], \"--\")  # perfect\n"
    "plt.xlabel(\"Mean predicted probability\")\n"
    "plt.ylabel(\"Fraction of positives\")\n"
    "plt.title(\"Calibration Curve\")"
)
add_code_textbox(sl, 7.2, 1.5, 5.5, 4.5, code, font_size=11)

add_notes(sl,
    "Probability calibration is often overlooked but important.\n"
    "- Random forests are well-known for producing poorly calibrated probabilities.\n"
    "  The averaging of trees pushes predictions toward 0.5.\n"
    "- A calibration curve shows predicted probability vs actual frequency.\n"
    "  A perfectly calibrated model follows the diagonal.\n"
    "- For susceptibility mapping, calibration matters when you are making decisions\n"
    "  based on specific probability thresholds.\n"
    "- CalibratedClassifierCV can improve calibration using isotonic regression or Platt scaling.\n"
    "- This is an advanced topic; students should be aware of it but it is not required\n"
    "  for the assignment.")

# -- Slide 7: Classification Metrics Overview ───────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Classification Metrics: The Full Toolkit")
add_image(sl, os.path.join(FIG_DIR, "L16_confusion_matrix.png"), 0.3, 1.3, width=12.5)
add_notes(sl,
    "Walk through the confusion matrix and derived metrics.\n"
    "- TN=310: correctly predicted as stable. FP=40: false alarms (predicted landslide, actually stable).\n"
    "- FN=25: missed landslides (predicted stable, actually landslide). TP=125: correctly predicted.\n"
    "- Accuracy = 87% sounds good, but misleading if classes are imbalanced.\n"
    "- Precision: of all predicted positives, how many are correct? 75.8%.\n"
    "  Low precision means many false alarms.\n"
    "- Recall: of all actual positives, how many did we find? 83.3%.\n"
    "  Low recall means we miss real landslides.\n"
    "- F1: harmonic mean of precision and recall. Balances both.\n"
    "- KEY MESSAGE: for hazard mapping, recall matters most.\n"
    "  Missing a real landslide (FN) can cost lives; a false alarm (FP) costs investigation time.")

# -- Slide 8: Precision vs Recall Trade-off ──────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Precision vs Recall: The Threshold Decision")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.8, 5.5)
add_para(tf, "The classification threshold controls the trade-off:", font_size=18, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Low threshold (e.g., P > 0.3):", font_size=16, bold=True, color=RED)
add_para(tf, "High recall (catch most landslides)", font_size=14, color="#555555", bullet=True)
add_para(tf, "Low precision (many false alarms)", font_size=14, color="#555555", bullet=True)
add_para(tf, "Conservative: err on the side of caution", font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "High threshold (e.g., P > 0.7):", font_size=16, bold=True, color="#28a745")
add_para(tf, "Low recall (miss some landslides)", font_size=14, color="#555555", bullet=True)
add_para(tf, "High precision (fewer false alarms)", font_size=14, color="#555555", bullet=True)
add_para(tf, "Liberal: only flag very confident predictions", font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Which threshold is right?", font_size=18, bold=True, color=BLUE)
add_para(tf, "It depends on the cost of errors.", font_size=16, color=TEAL, bold=True)
add_para(tf, "Life-safety applications: low threshold (high recall)", font_size=14, color="#555555")
add_para(tf, "Cost-sensitive applications: balance precision and recall", font_size=14, color="#555555")

code = (
    "from sklearn.metrics import (\n"
    "    precision_recall_curve,\n"
    "    classification_report\n"
    ")\n"
    "\n"
    "# Vary threshold and see effect\n"
    "for threshold in [0.3, 0.5, 0.7]:\n"
    "    y_pred = (y_proba >= threshold)\\\n"
    "        .astype(int)\n"
    "    print(f\"\\nThreshold: {threshold}\")\n"
    "    print(classification_report(\n"
    "        y_test, y_pred,\n"
    "        target_names=[\"Stable\",\n"
    "                      \"Landslide\"]\n"
    "    ))\n"
    "\n"
    "# Precision-recall curve\n"
    "prec, rec, thresholds = \\\n"
    "    precision_recall_curve(\n"
    "        y_test, y_proba\n"
    "    )"
)
add_code_textbox(sl, 7.2, 1.5, 5.5, 5.5, code, font_size=11)

add_notes(sl,
    "The precision-recall trade-off is THE key decision in susceptibility mapping.\n"
    "- There is no universally correct threshold.\n"
    "- For hazard mapping (life safety): use a LOW threshold.\n"
    "  It is better to have false alarms than to miss a real hazard.\n"
    "- For resource allocation (where to investigate): balance both.\n"
    "- classification_report prints precision, recall, F1, and support for each class.\n"
    "- The precision-recall curve shows the trade-off across all thresholds.\n"
    "- Students should try multiple thresholds in the lab and discuss the implications.")

# -- Slide 9: ROC Curve and AUC (with figure) ───────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "ROC Curve and AUC")
add_image(sl, os.path.join(FIG_DIR, "L16_roc_curve.png"), 0.5, 1.2, width=6.5)

tf = add_rich_textbox(sl, 7.5, 1.5, 5.2, 5.5)
add_para(tf, "ROC = Receiver Operating Characteristic", font_size=16, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Plots True Positive Rate vs False Positive Rate across all thresholds.",
         font_size=14, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "AUC Interpretation:", font_size=16, bold=True, color=BLUE)
add_para(tf, "0.5: random (diagonal line)", font_size=14, color="#555555", bullet=True)
add_para(tf, "0.7-0.8: acceptable", font_size=14, color="#555555", bullet=True)
add_para(tf, "0.8-0.9: good", font_size=14, color="#555555", bullet=True)
add_para(tf, "0.9-1.0: excellent", font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "AUC is threshold-independent: it summarises performance across all thresholds.",
         font_size=13, color="#888888")
add_para(tf, "", font_size=6)
add_para(tf, "Optimal threshold: the point on the ROC curve closest to the top-left corner "
             "(or where TPR - FPR is maximised).",
         font_size=13, color=RED, bold=True)

code = (
    "from sklearn.metrics import \\\n"
    "    roc_curve, roc_auc_score\n"
    "\n"
    "fpr, tpr, thresholds = roc_curve(\n"
    "    y_test, y_proba\n"
    ")\n"
    "auc = roc_auc_score(y_test, y_proba)\n"
    "print(f\"AUC = {auc:.3f}\")"
)
add_code_textbox(sl, 7.5, 5.5, 5.2, 1.8, code, font_size=10)

add_notes(sl,
    "ROC curve is the standard evaluation tool for susceptibility models.\n"
    "- The curve shows the trade-off between sensitivity (recall) and specificity.\n"
    "- AUC = area under the ROC curve. Higher is better.\n"
    "- AUC = 0.5 means the model is no better than random guessing.\n"
    "- AUC > 0.8 is generally considered good for susceptibility mapping.\n"
    "- The optimal threshold is where TPR - FPR is maximised (Youden's J statistic).\n"
    "- Important: AUC can be misleading with highly imbalanced classes.\n"
    "  In that case, the precision-recall curve is more informative.\n"
    "- Students will compute ROC and AUC in the lab.")

# -- Slide 10: Regression Metrics ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Regression Metrics (for Continuous Predictions)")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.8, 5.5)
add_para(tf, "When predicting a continuous variable (e.g., groundwater depth):",
         font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "RMSE (Root Mean Squared Error)", font_size=18, bold=True, color=BLUE)
add_para(tf, "sqrt( mean( (y - y_hat)^2 ) )", font_size=14, color="#555555", font_name="Consolas")
add_para(tf, "Same units as the target. Penalises large errors heavily.",
         font_size=13, color="#888888")
add_para(tf, "", font_size=6)
add_para(tf, "MAE (Mean Absolute Error)", font_size=18, bold=True, color=BLUE)
add_para(tf, "mean( |y - y_hat| )", font_size=14, color="#555555", font_name="Consolas")
add_para(tf, "Same units as the target. More robust to outliers than RMSE.",
         font_size=13, color="#888888")
add_para(tf, "", font_size=6)
add_para(tf, "R-squared (Coefficient of Determination)", font_size=18, bold=True, color=BLUE)
add_para(tf, "1 - SS_res / SS_total", font_size=14, color="#555555", font_name="Consolas")
add_para(tf, "Proportion of variance explained. R^2=1 is perfect, R^2=0 is baseline.",
         font_size=13, color="#888888")
add_para(tf, "", font_size=6)
add_para(tf, "Use RMSE AND MAE together: if RMSE >> MAE, the model has some large errors.",
         font_size=14, bold=True, color=RED)

code = (
    "from sklearn.metrics import (\n"
    "    mean_squared_error,\n"
    "    mean_absolute_error,\n"
    "    r2_score\n"
    ")\n"
    "\n"
    "rmse = np.sqrt(\n"
    "    mean_squared_error(y_test, y_pred)\n"
    ")\n"
    "mae = mean_absolute_error(y_test, y_pred)\n"
    "r2 = r2_score(y_test, y_pred)\n"
    "\n"
    "print(f\"RMSE: {rmse:.3f}\")\n"
    "print(f\"MAE:  {mae:.3f}\")\n"
    "print(f\"R2:   {r2:.3f}\")\n"
    "\n"
    "# Compare RMSE vs MAE\n"
    "print(f\"\\nRMSE/MAE ratio: \"\n"
    "      f\"{rmse/mae:.2f}\")\n"
    "print(\"(>1.5 suggests large \"\n"
    "      \"outlier errors)\")"
)
add_code_textbox(sl, 7.2, 1.5, 5.5, 5.5, code, font_size=11)

add_notes(sl,
    "Quick coverage of regression metrics. Students may use these in the assignment\n"
    "if they have continuous predictions.\n"
    "- RMSE is the most common. Same units as the target variable.\n"
    "- MAE is more robust to outliers. If RMSE >> MAE, you have some big errors.\n"
    "- R-squared: proportion of variance explained. Scale-free.\n"
    "  Negative R^2 is possible (model is worse than predicting the mean).\n"
    "- The RMSE/MAE ratio: if close to 1.0, errors are evenly distributed.\n"
    "  If much larger than 1.0, there are a few large errors dragging up RMSE.")

# -- Slide 11: Spatial Patterns in Residuals (with figure) ──────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Spatial Patterns in Residuals")
add_image(sl, os.path.join(FIG_DIR, "L16_residual_map.png"), 0.3, 1.3, width=12.5)
add_textbox(sl, 0.8, 6.3, 11.5, 0.7,
            "If residuals are spatially clustered, the model is missing a spatially-structured "
            "feature. Randomly scattered residuals indicate a well-specified model.",
            font_size=14, color="#666666")
add_notes(sl,
    "Spatial residual analysis is critical and unique to spatial ML.\n"
    "- Left: residuals show spatial clustering. Red clusters indicate areas where the model\n"
    "  systematically over-predicts; blue clusters where it under-predicts.\n"
    "  This is a sign that a spatially varying feature is MISSING from the model.\n"
    "  Example: geology varies spatially, and if it is not included, errors cluster by geology.\n"
    "- Right: ideal case. Residuals are spatially random - just noise.\n"
    "  This means the model has captured the main spatial patterns.\n"
    "- Moran's I: a formal statistical test for spatial autocorrelation in residuals.\n"
    "  I > 0: positive spatial autocorrelation (clustering).\n"
    "  I ~ 0: spatial randomness.\n"
    "  I < 0: spatial dispersion.\n"
    "- Students should MAP their residuals and visually check for patterns.")

# -- Slide 12: Moran's I for Residuals ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Testing for Spatial Autocorrelation in Residuals")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.8, 5.5)
add_para(tf, "Moran's I: a measure of spatial autocorrelation", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "I = (N / W) * (sum_ij w_ij (x_i - x_bar)(x_j - x_bar)) / (sum_i (x_i - x_bar)^2)",
         font_size=12, color="#555555", font_name="Consolas")
add_para(tf, "", font_size=6)
add_para(tf, "Interpretation:", font_size=16, bold=True, color=BLUE)
add_para(tf, "I > 0: positive autocorrelation (similar values cluster)", font_size=14, color="#555555")
add_para(tf, "I ~ 0: random spatial distribution", font_size=14, color="#555555")
add_para(tf, "I < 0: negative autocorrelation (dispersion)", font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "For model residuals:", font_size=16, bold=True, color=TEAL)
add_para(tf, "High Moran's I (p < 0.05): errors are spatially structured. "
             "The model is missing a spatial feature.",
         font_size=14, color="#555555")
add_para(tf, "Low Moran's I (p > 0.05): errors are spatially random. "
             "The model has captured the spatial patterns.",
         font_size=14, color="#555555")

code = (
    "# Moran's I with PySAL (optional)\n"
    "# from pysal.explore import esda\n"
    "# from pysal.lib import weights\n"
    "#\n"
    "# w = weights.KNN.from_dataframe(\n"
    "#     test_gdf, k=8\n"
    "# )\n"
    "# moran = esda.Moran(\n"
    "#     test_gdf['residual'], w\n"
    "# )\n"
    "# print(f\"I = {moran.I:.3f}\")\n"
    "# print(f\"p = {moran.p_sim:.4f}\")\n"
    "\n"
    "# Simpler: visual assessment\n"
    "fig, ax = plt.subplots(figsize=(8, 8))\n"
    "test_gdf.plot(\n"
    "    ax=ax, column=\"residual\",\n"
    "    cmap=\"RdBu_r\", legend=True,\n"
    "    markersize=20\n"
    ")\n"
    "ax.set_title(\"Residual Map\")"
)
add_code_textbox(sl, 7.2, 1.5, 5.5, 5.5, code, font_size=11)

add_notes(sl,
    "Moran's I is the standard test for spatial autocorrelation.\n"
    "- The formula looks complex, but conceptually it asks: are nearby values more similar\n"
    "  than distant values?\n"
    "- PySAL (Python Spatial Analysis Library) provides Moran's I.\n"
    "  It is not a required library for this course, so the code is commented out.\n"
    "- The simpler approach: MAP the residuals and visually look for clusters.\n"
    "  If you see red clusters or blue clusters, there is spatial structure.\n"
    "- For the assignment, visual assessment plus a brief discussion is sufficient.\n"
    "  Formal Moran's I is for 600-level students who want to go deeper.")

# -- Slide 13: What to Do When Residuals Show Structure ──────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "When Residuals Show Spatial Structure: Next Steps")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.8, 5.5)
add_para(tf, "If Moran's I is significant (spatial clustering in errors):", font_size=18, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "1. Check for missing features", font_size=16, bold=True, color=BLUE)
add_para(tf, "Does the error pattern correspond to a known spatial variable? "
             "(geology, land cover, soil type) Add it to the model.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2. Check for spatial bias in training data", font_size=16, bold=True, color=BLUE)
add_para(tf, "Are training samples clustered in one area? If so, the model may not "
             "generalise to undersampled regions.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3. Consider spatial features", font_size=16, bold=True, color=BLUE)
add_para(tf, "Add coordinates (x, y) as features, or use spatial lags of key variables.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "4. Accept model limitations", font_size=16, bold=True, color=BLUE)
add_para(tf, "Some spatial structure may reflect processes the model cannot capture. "
             "Document this as a limitation.",
         font_size=14, color="#555555")

tf2 = add_rich_textbox(sl, 7.2, 1.5, 5.5, 5.5)
add_para(tf2, "Diagnostic workflow:", font_size=18, bold=True, color=TEAL)
add_para(tf2, "", font_size=6)
add_para(tf2, "1. Map residuals spatially", font_size=15, color=DARK)
add_para(tf2, "2. Look for clusters (visual or Moran's I)", font_size=15, color=DARK)
add_para(tf2, "3. If clustered: overlay on geology, land cover, etc.", font_size=15, color=DARK)
add_para(tf2, "4. Identify missing feature", font_size=15, color=DARK)
add_para(tf2, "5. Add feature, retrain, re-check", font_size=15, color=DARK)
add_para(tf2, "", font_size=8)
add_para(tf2, "This iterative process is how real spatial ML models are improved.",
         font_size=15, bold=True, color=BLUE)
add_para(tf2, "", font_size=8)
add_para(tf2, "For the assignment: you are not required to fix spatial residuals, but you "
              "must DIAGNOSE and DISCUSS them.",
         font_size=14, bold=True, color=RED)

add_notes(sl,
    "Practical guidance for what to do when residuals have spatial structure.\n"
    "- The most common cause: a missing spatially-varying feature.\n"
    "  Example: geology is highly predictive of landslides, and if it is missing,\n"
    "  errors will cluster by geological unit.\n"
    "- Training bias: if all landslides are from one catchment, the model may not\n"
    "  work well in a different catchment with different characteristics.\n"
    "- Adding coordinates: controversial. It can help, but it makes the model\n"
    "  non-transferable to other study areas.\n"
    "- Accepting limitations: honest documentation is better than forcing a fix.\n"
    "  The assignment Part C specifically asks students to discuss limitations.")

# -- Slide 14: Communicating Uncertainty ─────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Communicating Uncertainty to Stakeholders")
add_image(sl, os.path.join(FIG_DIR, "L16_probability_map.png"), 0.3, 1.3, width=12.5)
add_textbox(sl, 0.8, 6.3, 11.5, 0.7,
            "Technical users prefer continuous probabilities. Decision-makers and the "
            "public prefer categorical risk maps. Both lose and gain information.",
            font_size=14, color="#666666")
add_notes(sl,
    "Two ways to present the same information.\n"
    "- Left: continuous probability map. Full information. Best for technical users.\n"
    "  An engineer can read the exact probability at any location.\n"
    "- Right: categorical risk map. Information is lost (many different probabilities\n"
    "  are lumped into the same category). But it is easier to understand and act on.\n"
    "- The threshold choices (0.25, 0.50, 0.75) are arbitrary.\n"
    "  Different thresholds produce different maps and different planning outcomes.\n"
    "- Best practice: present BOTH maps. The continuous map for technical reports,\n"
    "  the categorical map for public consultation.\n"
    "- Also consider presenting the uncertainty map alongside the prediction map.\n"
    "  This lets decision-makers know where to trust the results and where to investigate.")

# -- Slide 15: Confidence Categories for Communication ──────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Designing Risk Categories for Communication")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.8, 5.5)
add_para(tf, "Combining prediction and uncertainty:", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "High probability + low uncertainty = CONFIDENT HIGH RISK",
         font_size=15, color=RED, bullet=True)
add_para(tf, "High probability + high uncertainty = UNCERTAIN - INVESTIGATE",
         font_size=15, color="#fd7e14", bullet=True)
add_para(tf, "Low probability + low uncertainty = CONFIDENT LOW RISK",
         font_size=15, color="#28a745", bullet=True)
add_para(tf, "Low probability + high uncertainty = UNCERTAIN - INVESTIGATE",
         font_size=15, color="#fd7e14", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "The 2x2 matrix helps prioritise field investigation:",
         font_size=16, bold=True, color=TEAL)
add_para(tf, "INVESTIGATE zones are where the model is least reliable and where "
             "field verification adds the most value.",
         font_size=14, color="#555555")

code = (
    "# Create confidence categories\n"
    "pred_high = pred_map > 0.5\n"
    "unc_high = unc_map > 0.15\n"
    "\n"
    "categories = np.zeros_like(pred_map, int)\n"
    "# 0: Low risk, confident\n"
    "# 1: Low risk, uncertain\n"
    "# 2: High risk, uncertain\n"
    "# 3: High risk, confident\n"
    "categories[~pred_high & ~unc_high] = 0\n"
    "categories[~pred_high & unc_high] = 1\n"
    "categories[pred_high & unc_high] = 2\n"
    "categories[pred_high & ~unc_high] = 3\n"
    "\n"
    "# Plot with informative colormap\n"
    "cat_cmap = ListedColormap([\n"
    "    \"#28a745\",  # confident low\n"
    "    \"#ffc107\",  # uncertain low\n"
    "    \"#fd7e14\",  # uncertain high\n"
    "    \"#dc3545\",  # confident high\n"
    "])"
)
add_code_textbox(sl, 7.2, 1.5, 5.5, 5.5, code, font_size=11)

add_notes(sl,
    "This is a practical approach to communicating both prediction and uncertainty.\n"
    "- The 2x2 matrix (prediction x uncertainty) creates four actionable categories.\n"
    "- Confident High Risk: act immediately (design, mitigate, avoid).\n"
    "- Uncertain zones: schedule field investigation before making decisions.\n"
    "- Confident Low Risk: no immediate action needed.\n"
    "- The thresholds (0.5 for prediction, 0.15 for uncertainty) are adjustable.\n"
    "- This approach is used by several NZ regional councils for hazard management.\n"
    "- Students should consider this approach for their assignment.")

# -- Slide 16: Case Study: Christchurch Liquefaction ─────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.3, 11.5, 0.6, "CASE STUDY", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 0.8, 11.5, 0.8, "Uncertainty-Aware Liquefaction Susceptibility",
            font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 2.0, 5.8, 5.0)
add_para(tf, "Christchurch liquefaction mapping:", font_size=16, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "After the 2010-2011 earthquakes, liquefaction caused billions in damage.",
         font_size=14, color="#555555")
add_para(tf, "Canterbury Geotechnical Database: 22,000+ CPT/SPT logs.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "ML approach:", font_size=16, bold=True, color=BLUE)
add_para(tf, "Features: depth to water table, soil type, CPT tip resistance, "
             "distance to river, PGA estimate",
         font_size=14, color="#555555")
add_para(tf, "Target: observed liquefaction (binary)", font_size=14, color="#555555")
add_para(tf, "Model: RF with spatial CV, AUC = 0.89", font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Uncertainty analysis:", font_size=16, bold=True, color=BLUE)
add_para(tf, "Ensemble std mapped across the city", font_size=14, color="#555555")
add_para(tf, "High uncertainty near Avon River: transition zone between susceptible and "
             "non-susceptible soils",
         font_size=14, color="#555555")
add_para(tf, "Low uncertainty in eastern suburbs: consistently susceptible (high water table, "
             "sandy soils)",
         font_size=14, color="#555555")

tf2 = add_rich_textbox(sl, 7.2, 2.0, 5.5, 5.0)
add_para(tf2, "Decision impact:", font_size=16, bold=True, color=RED)
add_para(tf2, "", font_size=4)
add_para(tf2, "Insurance premiums based on susceptibility zones",
         font_size=14, color="#555555", bullet=True)
add_para(tf2, "Foundation design requirements (TC3 zones)",
         font_size=14, color="#555555", bullet=True)
add_para(tf2, "Red zone decisions informed by multiple hazards",
         font_size=14, color="#555555", bullet=True)
add_para(tf2, "", font_size=6)
add_para(tf2, "Lessons learned:", font_size=16, bold=True, color=TEAL)
add_para(tf2, "1. Uncertainty maps helped prioritise 5,000 additional CPT investigations",
         font_size=13, color="#555555")
add_para(tf2, "2. Residents wanted categorical maps, engineers wanted probabilities",
         font_size=13, color="#555555")
add_para(tf2, "3. Threshold choices directly affected property values and insurance",
         font_size=13, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "The model is a tool, not a decision. Uncertainty helps users understand "
              "its limitations.",
         font_size=14, bold=True, color=BLUE)

add_notes(sl,
    "Christchurch liquefaction case study.\n"
    "- The Canterbury Geotechnical Database is one of the densest geotech datasets in the world.\n"
    "- The ML model achieves AUC=0.89, which is very good for spatial prediction.\n"
    "- The uncertainty analysis revealed that transition zones (near the Avon River) had\n"
    "  high uncertainty - this is where additional CPT investigations were prioritised.\n"
    "- Real-world impact: the TC3 foundation design category was partly informed by\n"
    "  susceptibility mapping. Property values were directly affected.\n"
    "- The categorical vs continuous communication challenge was very real:\n"
    "  residents wanted simple red/green maps, engineers needed probability surfaces.\n"
    "- This case study connects directly to the assignment Part C on uncertainty communication.")

# -- Slide 17: Metrics Code Summary ─────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Quick Reference: sklearn Metrics Code")

code_left = (
    "# --- CLASSIFICATION ---\n"
    "from sklearn.metrics import (\n"
    "    confusion_matrix,\n"
    "    classification_report,\n"
    "    roc_auc_score,\n"
    "    roc_curve,\n"
    "    precision_recall_curve,\n"
    "    f1_score,\n"
    "    accuracy_score\n"
    ")\n"
    "\n"
    "# Confusion matrix\n"
    "cm = confusion_matrix(y_test, y_pred)\n"
    "\n"
    "# Full report\n"
    "print(classification_report(\n"
    "    y_test, y_pred,\n"
    "    target_names=[\"Stable\", \"Landslide\"]\n"
    "))\n"
    "\n"
    "# AUC (needs probabilities)\n"
    "auc = roc_auc_score(y_test, y_proba)\n"
    "\n"
    "# ROC curve data\n"
    "fpr, tpr, thresholds = roc_curve(\n"
    "    y_test, y_proba\n"
    ")"
)
add_code_textbox(sl, 0.8, 1.4, 5.8, 5.8, code_left, font_size=11)

code_right = (
    "# --- REGRESSION ---\n"
    "from sklearn.metrics import (\n"
    "    mean_squared_error,\n"
    "    mean_absolute_error,\n"
    "    r2_score\n"
    ")\n"
    "\n"
    "rmse = np.sqrt(\n"
    "    mean_squared_error(y_test, y_pred)\n"
    ")\n"
    "mae = mean_absolute_error(y_test, y_pred)\n"
    "r2 = r2_score(y_test, y_pred)\n"
    "\n"
    "# --- UNCERTAINTY ---\n"
    "tree_preds = np.array([\n"
    "    t.predict_proba(X)[:, 1]\n"
    "    for t in rf.estimators_\n"
    "])\n"
    "mean_p = tree_preds.mean(axis=0)\n"
    "std_p = tree_preds.std(axis=0)\n"
    "\n"
    "# --- CONFUSION MATRIX PLOT ---\n"
    "from sklearn.metrics import \\\n"
    "    ConfusionMatrixDisplay\n"
    "ConfusionMatrixDisplay.from_estimator(\n"
    "    rf, X_test, y_test\n"
    ")"
)
add_code_textbox(sl, 7.2, 1.4, 5.5, 5.8, code_right, font_size=11)

add_notes(sl,
    "Reference slide for students to bookmark.\n"
    "- Left: all classification metrics they will need for the assignment.\n"
    "- Right: regression metrics, uncertainty extraction, and confusion matrix display.\n"
    "- classification_report is the most useful single function: prints precision, recall,\n"
    "  F1, and support for each class.\n"
    "- ConfusionMatrixDisplay: one-line confusion matrix plot.\n"
    "- Students should use this slide as a cheat sheet during the lab and assignment.")

# -- Slide 18: Common Mistakes ───────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Common Mistakes in Model Validation")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.8, 5.5)
add_para(tf, "Using accuracy alone", font_size=18, bold=True, color=RED)
add_para(tf, "If 95% of pixels are 'stable', predicting 'stable' everywhere gives 95% accuracy. "
             "Always check recall and F1.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Using random CV instead of spatial CV", font_size=18, bold=True, color=RED)
add_para(tf, "Random splits leak spatial information. AUC will be 0.95 in random CV but 0.80 "
             "in spatial CV. Always use spatial folds.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Not checking residual maps", font_size=18, bold=True, color=RED)
add_para(tf, "Good overall AUC can mask poor performance in specific regions. "
             "Always map errors spatially.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Presenting only the best result", font_size=18, bold=True, color=RED)
add_para(tf, "If you tried 10 models and show only the best one, you are over-reporting. "
             "Show the range of performance across folds.",
         font_size=14, color="#555555")

tf2 = add_rich_textbox(sl, 7.2, 1.5, 5.5, 5.5)
add_para(tf2, "Ignoring the threshold", font_size=18, bold=True, color=RED)
add_para(tf2, "The default threshold (0.5) is rarely optimal for imbalanced data. "
              "Always evaluate at multiple thresholds.",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "Confusing uncertainty with error", font_size=18, bold=True, color=RED)
add_para(tf2, "High uncertainty does not mean high error. It means the model is less confident. "
              "A high-uncertainty prediction can still be correct.",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Best practices checklist:", font_size=16, bold=True, color=TEAL)
add_para(tf2, "Use spatial CV (GroupKFold)", font_size=14, color="#555555", bullet=True)
add_para(tf2, "Report AUC, precision, recall, F1 (not just accuracy)", font_size=14, color="#555555", bullet=True)
add_para(tf2, "Map residuals and check for spatial structure", font_size=14, color="#555555", bullet=True)
add_para(tf2, "Map uncertainty alongside predictions", font_size=14, color="#555555", bullet=True)
add_para(tf2, "Discuss threshold sensitivity", font_size=14, color="#555555", bullet=True)
add_para(tf2, "Document limitations honestly", font_size=14, color="#555555", bullet=True)

add_notes(sl,
    "Six common mistakes and a best-practices checklist.\n"
    "- Accuracy trap: the classic problem with imbalanced classes.\n"
    "- Random vs spatial CV: we covered this in L13, but it bears repeating.\n"
    "  The difference in AUC between random and spatial CV is a measure of spatial leakage.\n"
    "- Residual maps: the most important diagnostic tool that most students forget.\n"
    "- Threshold sensitivity: students often pick 0.5 and never question it.\n"
    "  The assignment rubric rewards students who explore multiple thresholds.\n"
    "- Uncertainty vs error distinction is subtle but important.\n"
    "- The checklist is what we expect to see in a high-quality assignment submission.")

# -- Slide 19: Summary ──────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "KEY CONCEPTS", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Today's Takeaways", font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 3.5)
add_para(tf, "1.  Random forest ensemble variance provides prediction uncertainty for free",
         font_size=20, color=DARK)
add_para(tf, "2.  Confusion matrix, precision, recall, F1, ROC-AUC: the full classification toolkit",
         font_size=20, color=DARK)
add_para(tf, "3.  Map residuals spatially --- clustered errors indicate missing features",
         font_size=20, color=DARK)
add_para(tf, "4.  Probability maps preserve information; categorical maps aid communication",
         font_size=20, color=DARK)
add_para(tf, "5.  Uncertainty is not a weakness --- it guides where to investigate further",
         font_size=20, color=DARK)

tf2 = add_rich_textbox(sl, 0.8, 6.0, 11.5, 1.2)
add_para(tf2, "Assignment 4 is due end of Week 9. Part C (500-word analysis) should draw on "
              "the concepts from this lecture: model limitations, spatial residuals, and "
              "communicating uncertainty.",
         font_size=16, color="#555555")

add_notes(sl,
    "Five takeaways for L16.\n"
    "1. Ensemble uncertainty: free and easy with model.estimators_.\n"
    "2. Classification metrics: go beyond accuracy.\n"
    "3. Spatial residuals: the unique contribution of spatial ML diagnostics.\n"
    "4. Communication: match the output format to the audience.\n"
    "5. Uncertainty as a positive: it enables better decisions, not worse ones.\n\n"
    "Remind students about the assignment. Part C is where these concepts are assessed.")

# -- Slide 20: Lab Preview ──────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.0, 11.5, 0.6, "LAB 16 PREVIEW", font_size=20, bold=True,
            color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0,
            "Uncertainty & Validation in Practice",
            font_size=32, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)

tf = add_rich_textbox(sl, 2.0, 3.5, 9.0, 3.5)
add_para(tf, "Extract per-pixel uncertainty from the L15 susceptibility model",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Generate ROC curve and compute AUC",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Create confusion matrix at different probability thresholds",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Map prediction residuals and assess spatial structure",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Create a 3-panel figure: prediction, uncertainty, residuals",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Classify probability into risk categories and discuss thresholds",
         font_size=18, color=TEAL, bullet=True)

add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "Open the Jupyter notebook: Lab16_Uncertainty_Validation.ipynb",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Preview the lab.\n"
    "- This lab builds directly on the L15 susceptibility model.\n"
    "- Students will add uncertainty quantification and validation on top of it.\n"
    "- Exercise 1: create a 3-panel figure (prediction, uncertainty, residuals).\n"
    "  This is a key deliverable format for the assignment.\n"
    "- Exercise 2: classify probability into risk categories and test threshold sensitivity.\n"
    "  Different thresholds produce very different maps.\n"
    "- Both exercises directly prepare students for the assignment.\n"
    "- Estimated time: 2-3 hours.")


# -- Save the presentation ──────────────────────────────────────────────
pptx_path = os.path.join(SCRIPT_DIR, "L16_Uncertainty_Validation.pptx")
prs.save(pptx_path)
print(f"Saved: {pptx_path} ({len(prs.slides)} slides)")
print("Done.")
