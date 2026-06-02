"""
Build Lecture 13: Introduction to Spatial Machine Learning
Advanced GIS Module — Machine Learning for Spatial Data (400/600-level)

Generates:
  - Figures as PNG in slides/figures/L13_*.png
  - PowerPoint: slides/L13_Intro_Spatial_ML.pptx (~20 slides)

Prerequisites: Students completed M1-M3 (programmatic mapping, cloud GIS,
remote sensing in Python) and have Python/numpy/pandas experience.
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

def fig_ml_workflow():
    """Flowchart: features -> train/test -> model -> prediction map."""
    fig, ax = plt.subplots(figsize=(12, 5))
    ax.set_xlim(0, 14)
    ax.set_ylim(0, 6)
    ax.axis("off")

    # Define boxes: (x, y, label, color, width)
    boxes = [
        (1.2, 3.0, "Raw\nSpatial Data", "#6c757d", 1.8),
        (3.8, 3.0, "Feature\nEngineering", TEAL, 1.8),
        (6.4, 4.2, "Training\nSet", "#28a745", 1.6),
        (6.4, 1.8, "Test\nSet", "#ffc107", 1.6),
        (9.0, 3.0, "ML\nModel", RED, 1.8),
        (11.8, 4.2, "Prediction\nMap", BLUE, 1.8),
        (11.8, 1.8, "Accuracy\nMetrics", "#6c757d", 1.8),
    ]

    for x, y, label, color, w in boxes:
        box = FancyBboxPatch((x - w / 2, y - 0.55), w, 1.1,
                             boxstyle="round,pad=0.12", facecolor=color,
                             edgecolor="white", linewidth=2, alpha=0.9)
        ax.add_patch(box)
        ax.text(x, y, label, ha="center", va="center", fontsize=11,
                fontweight="bold", color="white")

    # Arrows
    arrow_style = dict(arrowstyle="-|>", color="#555555", lw=2,
                       connectionstyle="arc3,rad=0.0")
    arrow_pairs = [
        (2.1, 3.0, 2.9, 3.0),   # Data -> Features
        (4.7, 3.3, 5.6, 4.0),   # Features -> Train
        (4.7, 2.7, 5.6, 2.0),   # Features -> Test
        (7.2, 4.0, 8.1, 3.3),   # Train -> Model
        (9.9, 3.3, 10.9, 4.0),  # Model -> Prediction
        (7.2, 2.0, 8.1, 2.7),   # Test -> Model
        (9.9, 2.7, 10.9, 2.0),  # Model -> Accuracy
    ]
    for x1, y1, x2, y2 in arrow_pairs:
        ax.annotate("", xy=(x2, y2), xytext=(x1, y1),
                    arrowprops=arrow_style)

    # Split label
    ax.text(5.1, 3.0, "Train/Test\nSplit", ha="center", va="center",
            fontsize=9, color="#888888", fontstyle="italic")

    ax.set_title("The Machine Learning Workflow for Spatial Data",
                 fontsize=16, fontweight="bold", color=BLUE, pad=15)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L13_ml_workflow.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_feature_engineering():
    """Spatial features stacking into a feature matrix."""
    fig, axes = plt.subplots(1, 5, figsize=(14, 3.5))

    np.random.seed(42)
    n = 50

    # Create synthetic raster layers
    from scipy.ndimage import gaussian_filter

    # DEM-derived slope
    dem = gaussian_filter(np.random.randn(n, n), sigma=5)
    slope = np.sqrt(np.gradient(dem, axis=0)**2 + np.gradient(dem, axis=1)**2)

    # Aspect
    dy, dx = np.gradient(dem)
    aspect = np.arctan2(-dy, dx) * 180 / np.pi

    # Distance to river (simulated)
    river_y = n // 2 + (5 * np.sin(np.linspace(0, 4 * np.pi, n))).astype(int)
    dist_river = np.zeros((n, n))
    for j in range(n):
        for i in range(n):
            dist_river[i, j] = abs(i - river_y[j])

    # NDVI
    ndvi = gaussian_filter(np.random.rand(n, n), sigma=3)
    ndvi = (ndvi - ndvi.min()) / (ndvi.max() - ndvi.min())

    layers = [
        (slope, "Slope", "YlOrBr"),
        (aspect, "Aspect", "twilight"),
        (dist_river, "Dist to River", "Blues_r"),
        (ndvi, "NDVI", "YlGn"),
    ]

    for ax_i, (data, title, cmap) in zip(axes[:4], layers):
        ax_i.imshow(data, cmap=cmap, aspect="equal")
        ax_i.set_title(title, fontsize=11, fontweight="bold", color=DARK)
        ax_i.set_xticks([])
        ax_i.set_yticks([])

    # Feature matrix representation
    ax5 = axes[4]
    ax5.set_xlim(0, 10)
    ax5.set_ylim(0, 10)
    ax5.axis("off")

    # Draw a table-like grid
    headers = ["Slope", "Aspect", "Dist", "NDVI"]
    colors = ["#d4a556", "#9b59b6", "#3498db", "#27ae60"]
    for j, (h, c) in enumerate(zip(headers, colors)):
        ax5.add_patch(FancyBboxPatch((j * 2.3 + 0.2, 8.5), 2.0, 1.0,
                                     boxstyle="round,pad=0.05",
                                     facecolor=c, alpha=0.8,
                                     edgecolor="white", linewidth=1))
        ax5.text(j * 2.3 + 1.2, 9.0, h, ha="center", va="center",
                 fontsize=7, fontweight="bold", color="white")

    for i in range(6):
        for j in range(4):
            val = f"{np.random.rand():.1f}"
            ax5.text(j * 2.3 + 1.2, 7.5 - i * 1.2, val,
                     ha="center", va="center", fontsize=7, color="#555555",
                     fontfamily="monospace")
            ax5.plot([j * 2.3 + 0.2, j * 2.3 + 2.2], [7.0 - i * 1.2, 7.0 - i * 1.2],
                     color="#dddddd", linewidth=0.5)

    ax5.text(5.0, 0.3, "Feature\nMatrix X", ha="center", fontsize=10,
             fontweight="bold", color=DARK)
    ax5.set_title("Stacked", fontsize=11, fontweight="bold", color=DARK)

    # Arrows between rasters and matrix
    fig.text(0.74, 0.5, ">>>", fontsize=20, color="#cccccc", fontweight="bold",
             ha="center", va="center", transform=fig.transFigure)

    fig.suptitle("Feature Engineering: Raster Layers to Feature Matrix",
                 fontsize=14, fontweight="bold", color=BLUE, y=1.05)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L13_feature_engineering.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_spatial_autocorrelation():
    """Random split vs spatial block split showing data leakage."""
    fig, axes = plt.subplots(1, 2, figsize=(12, 5.5))

    np.random.seed(42)
    n = 200
    x = np.random.uniform(0, 10, n)
    y = np.random.uniform(0, 10, n)

    # --- Left: Random split ---
    ax1 = axes[0]
    random_idx = np.random.choice([0, 1], size=n, p=[0.7, 0.3])
    train_mask = random_idx == 0
    test_mask = random_idx == 1

    ax1.scatter(x[train_mask], y[train_mask], c=BLUE, s=30, alpha=0.7,
                label="Train", edgecolors="white", linewidths=0.3)
    ax1.scatter(x[test_mask], y[test_mask], c=RED, s=30, alpha=0.7,
                label="Test", edgecolors="white", linewidths=0.3, marker="^")

    # Draw circles showing spatial proximity
    for i in range(0, n, 30):
        if test_mask[i]:
            circle = plt.Circle((x[i], y[i]), 0.8, fill=False,
                                edgecolor=RED, linewidth=1.5, linestyle="--", alpha=0.4)
            ax1.add_patch(circle)

    ax1.set_title("Random Split\n(Data Leakage!)", fontsize=14, fontweight="bold", color=RED)
    ax1.set_xlabel("Easting")
    ax1.set_ylabel("Northing")
    ax1.legend(fontsize=10, loc="upper right")
    ax1.set_xlim(-0.5, 10.5)
    ax1.set_ylim(-0.5, 10.5)
    ax1.set_aspect("equal")

    # Warning text
    ax1.text(5, -1.5, "Train and test points are spatially\nintermixed — nearby points leak info!",
             ha="center", fontsize=10, color=RED, fontstyle="italic", fontweight="bold")

    # --- Right: Spatial block split ---
    ax2 = axes[1]

    # Define spatial blocks
    block_size = 3.33
    block_labels = np.zeros(n, dtype=int)
    for i in range(n):
        bx = int(x[i] / block_size)
        by = int(y[i] / block_size)
        block_labels[i] = bx * 3 + by

    # Assign blocks to train/test
    unique_blocks = np.unique(block_labels)
    np.random.seed(7)
    test_blocks = np.random.choice(unique_blocks, size=3, replace=False)
    train_spatial = ~np.isin(block_labels, test_blocks)
    test_spatial = np.isin(block_labels, test_blocks)

    ax2.scatter(x[train_spatial], y[train_spatial], c=BLUE, s=30, alpha=0.7,
                label="Train", edgecolors="white", linewidths=0.3)
    ax2.scatter(x[test_spatial], y[test_spatial], c=RED, s=30, alpha=0.7,
                label="Test", edgecolors="white", linewidths=0.3, marker="^")

    # Draw block boundaries
    for i in range(4):
        ax2.axhline(y=i * block_size, color="#cccccc", linewidth=1, linestyle="--")
        ax2.axvline(x=i * block_size, color="#cccccc", linewidth=1, linestyle="--")

    # Shade test blocks
    for b in test_blocks:
        bx = b // 3
        by = b % 3
        rect = plt.Rectangle((bx * block_size, by * block_size),
                              block_size, block_size,
                              facecolor=RED, alpha=0.08, edgecolor=RED,
                              linewidth=2, linestyle="-")
        ax2.add_patch(rect)

    ax2.set_title("Spatial Block Split\n(No Leakage)", fontsize=14, fontweight="bold", color="#28a745")
    ax2.set_xlabel("Easting")
    ax2.set_ylabel("Northing")
    ax2.legend(fontsize=10, loc="upper right")
    ax2.set_xlim(-0.5, 10.5)
    ax2.set_ylim(-0.5, 10.5)
    ax2.set_aspect("equal")

    ax2.text(5, -1.5, "Train and test are spatially separated\n— no leakage between blocks.",
             ha="center", fontsize=10, color="#28a745", fontstyle="italic", fontweight="bold")

    fig.suptitle("Spatial Autocorrelation and Train/Test Splitting",
                 fontsize=16, fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L13_spatial_autocorrelation.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_spatial_cv():
    """Spatial cross-validation: blocks/regions as folds."""
    fig, axes = plt.subplots(1, 4, figsize=(14, 4))

    np.random.seed(42)
    n = 150
    x = np.random.uniform(0, 10, n)
    y = np.random.uniform(0, 10, n)

    # Assign to 4 spatial blocks
    block_assignments = np.zeros(n, dtype=int)
    for i in range(n):
        if x[i] < 5 and y[i] >= 5:
            block_assignments[i] = 0
        elif x[i] >= 5 and y[i] >= 5:
            block_assignments[i] = 1
        elif x[i] < 5 and y[i] < 5:
            block_assignments[i] = 2
        else:
            block_assignments[i] = 3

    fold_labels = ["Fold 1", "Fold 2", "Fold 3", "Fold 4"]
    fold_colors = [BLUE, TEAL, "#28a745", "#ffc107"]

    for fold_idx, ax in enumerate(axes):
        test_fold = fold_idx
        train_mask = block_assignments != test_fold
        test_mask = block_assignments == test_fold

        ax.scatter(x[train_mask], y[train_mask], c=BLUE, s=20, alpha=0.6,
                   label="Train", edgecolors="white", linewidths=0.3)
        ax.scatter(x[test_mask], y[test_mask], c=RED, s=25, alpha=0.8,
                   label="Test", edgecolors="white", linewidths=0.3, marker="^")

        # Block boundaries
        ax.axhline(y=5, color="#cccccc", linewidth=1.5, linestyle="--")
        ax.axvline(x=5, color="#cccccc", linewidth=1.5, linestyle="--")

        # Shade test block
        block_coords = [(0, 5), (5, 5), (0, 0), (5, 0)]
        bx, by = block_coords[test_fold]
        rect = plt.Rectangle((bx, by), 5, 5,
                              facecolor=RED, alpha=0.1, edgecolor=RED,
                              linewidth=2.5)
        ax.add_patch(rect)

        ax.set_title(f"Fold {fold_idx + 1}: Block {fold_idx + 1} = Test",
                     fontsize=10, fontweight="bold", color=DARK)
        ax.set_xlim(-0.5, 10.5)
        ax.set_ylim(-0.5, 10.5)
        ax.set_aspect("equal")
        ax.set_xticks([])
        ax.set_yticks([])
        if fold_idx == 0:
            ax.legend(fontsize=8, loc="lower right")

    fig.suptitle("Spatial Block Cross-Validation (4-Fold)",
                 fontsize=14, fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L13_spatial_cv.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_supervised_vs_unsupervised():
    """Comparison diagram: supervised vs unsupervised learning."""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13, 5.5))

    # --- Left: Supervised ---
    ax1.set_xlim(0, 10)
    ax1.set_ylim(0, 10)
    ax1.axis("off")
    ax1.set_title("Supervised Learning", fontsize=16, fontweight="bold", color=BLUE)

    # Input data with labels
    sup_boxes = [
        (2.5, 8.5, "Labelled Data\n(X, y)", BLUE, 3.5),
        (7.5, 8.5, "Known outcomes:\nlandslide / no landslide", "#888888", 3.5),
        (5.0, 6.0, "Train Model on\nLabelled Examples", TEAL, 4.0),
        (2.5, 3.5, "New unlabelled\ndata", "#6c757d", 3.5),
        (7.5, 3.5, "Predict:\nlandslide probability", "#28a745", 3.5),
        (5.0, 1.2, "Classification or Regression", BLUE, 4.0),
    ]

    for x, y, label, color, w in sup_boxes:
        box = FancyBboxPatch((x - w / 2, y - 0.55), w, 1.1,
                             boxstyle="round,pad=0.1", facecolor=color,
                             alpha=0.85, edgecolor="white", linewidth=1.5)
        ax1.add_patch(box)
        ax1.text(x, y, label, ha="center", va="center", fontsize=9,
                 fontweight="bold", color="white")

    arrows_sup = [
        (2.5, 7.95, 3.5, 6.6),
        (7.5, 7.95, 6.5, 6.6),
        (5.0, 5.4, 5.0, 4.2),
        (2.5, 2.95, 3.5, 4.0),
        (5.0, 2.9, 5.0, 1.8),
    ]
    for x1, y1, x2, y2 in arrows_sup:
        ax1.annotate("", xy=(x2, y2), xytext=(x1, y1),
                     arrowprops=dict(arrowstyle="-|>", color="#999999", lw=1.5))

    # Examples
    ax1.text(5.0, 0.2, "Examples: landslide susceptibility,\nland cover classification, soil moisture prediction",
             ha="center", fontsize=9, color="#666666", fontstyle="italic")

    # --- Right: Unsupervised ---
    ax2.set_xlim(0, 10)
    ax2.set_ylim(0, 10)
    ax2.axis("off")
    ax2.set_title("Unsupervised Learning", fontsize=16, fontweight="bold", color=RED)

    unsup_boxes = [
        (5.0, 8.5, "Unlabelled Data\n(X only — no y)", RED, 4.0),
        (5.0, 6.0, "Find Hidden\nPatterns / Groups", "#e67e22", 4.0),
        (2.5, 3.5, "Cluster 1\n(e.g., urban)", "#3498db", 3.5),
        (7.5, 3.5, "Cluster 2\n(e.g., forest)", "#27ae60", 3.5),
        (5.0, 1.2, "Clustering or\nDimensionality Reduction", RED, 4.0),
    ]

    for x, y, label, color, w in unsup_boxes:
        box = FancyBboxPatch((x - w / 2, y - 0.55), w, 1.1,
                             boxstyle="round,pad=0.1", facecolor=color,
                             alpha=0.85, edgecolor="white", linewidth=1.5)
        ax2.add_patch(box)
        ax2.text(x, y, label, ha="center", va="center", fontsize=9,
                 fontweight="bold", color="white")

    arrows_unsup = [
        (5.0, 7.95, 5.0, 6.6),
        (3.5, 5.4, 2.5, 4.1),
        (6.5, 5.4, 7.5, 4.1),
        (5.0, 2.9, 5.0, 1.8),
    ]
    for x1, y1, x2, y2 in arrows_unsup:
        ax2.annotate("", xy=(x2, y2), xytext=(x1, y1),
                     arrowprops=dict(arrowstyle="-|>", color="#999999", lw=1.5))

    ax2.text(5.0, 0.2, "Examples: land cover clustering,\nanomaly detection, terrain segmentation",
             ha="center", fontsize=9, color="#666666", fontstyle="italic")

    fig.suptitle("Supervised vs Unsupervised Learning for Spatial Data",
                 fontsize=16, fontweight="bold", color=DARK, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L13_supervised_vs_unsupervised.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


# Generate all figures
print("Generating figures...")
fig_ml_workflow()
print("  L13_ml_workflow.png")
fig_feature_engineering()
print("  L13_feature_engineering.png")
fig_spatial_autocorrelation()
print("  L13_spatial_autocorrelation.png")
fig_spatial_cv()
print("  L13_spatial_cv.png")
fig_supervised_vs_unsupervised()
print("  L13_supervised_vs_unsupervised.png")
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

# ── Slide 1: Title slide ──────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 0.8, 11.5, 0.8, "MODULE 4: MACHINE LEARNING FOR SPATIAL DATA",
            font_size=20, bold=True, color="#aabbc8", alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 1.6, 11.5, 1.2, "Introduction to Spatial Machine Learning",
            font_size=44, bold=True, color=WHITE, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 3.2, 11.5, 1.0,
            "L13 — Why ML for GIS, Feature Engineering, and Spatial Cross-Validation",
            font_size=28, color=TEAL, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 5.0, 11.5, 0.5,
            "University of Canterbury  |  Te Whare Wananga o Waitaha",
            font_size=14, color="#667788")
add_textbox(sl, 0.8, 5.6, 11.5, 0.5,
            "400/600-level  |  Prerequisites: Modules 1-3 (Python GIS, Cloud GIS, Remote Sensing)",
            font_size=14, color="#667788")
add_notes(sl,
    "Welcome to Module 4: Machine Learning for Spatial Data.\n"
    "- This module builds on everything from M1-M3: you can write Python, "
    "handle rasters, and query spatial data.\n"
    "- Now we add prediction: training models on spatial features to classify "
    "or predict across landscapes.\n"
    "- Today: the WHY, the workflow, feature engineering, and the spatial "
    "autocorrelation problem.\n"
    "- Lecture 14 will cover specific algorithms (random forests, gradient boosting).")


# ── Slide 2: Learning Objectives ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Learning Objectives")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.0)
add_para(tf, "By the end of this lecture, you will be able to:", font_size=20, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1.  Articulate why ML is valuable for spatial prediction problems "
             "that exceed the capacity of manual rule-based approaches",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2.  Describe the complete ML workflow from raw spatial data to a "
             "prediction map, including train/test splitting",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3.  Engineer spatial features from terrain (slope, aspect, TWI), "
             "proximity (distance to roads/rivers), and spectral data (NDVI)",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "4.  Explain why spatial autocorrelation violates the i.i.d. assumption "
             "and implement spatial block cross-validation",
         font_size=18, color="#555555")
add_notes(sl,
    "Four objectives, each assessable:\n"
    "1. WHY ML? (Bloom: evaluate) — students should be able to argue for ML vs manual rules.\n"
    "2. Workflow (Bloom: describe) — the pipeline from data to map.\n"
    "3. Feature engineering (Bloom: apply) — hands-on in the lab.\n"
    "4. Spatial CV (Bloom: explain + implement) — the most important concept today.")


# ── Slide 3: Why ML for GIS? ─────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Why Machine Learning for GIS?")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Traditional GIS analysis:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=4)
add_para(tf, "Manual thresholds: 'slope > 25 deg AND wet = landslide risk'",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Expert-defined rules: works for simple problems",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Breaks down with 10+ interacting variables",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "ML for spatial prediction:", font_size=18, bold=True, color=TEAL)
add_para(tf, "", font_size=4)
add_para(tf, "Learns complex, non-linear relationships from data",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Handles 100s of features simultaneously",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Produces calibrated probability maps, not binary yes/no",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Quantifies which features matter most (feature importance)",
         font_size=15, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "Applications in GIS:", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_para(tf2, "Landslide susceptibility mapping", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Land cover / land use classification", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Soil property prediction (moisture, carbon)", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Flood inundation modelling", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Species distribution modelling", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Urban growth prediction", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Air quality / pollution mapping", font_size=16, color="#555555", bullet=True)
add_para(tf2, "", font_size=8)
add_para(tf2, "Common thread: predict a spatial outcome from "
         "multiple spatial features.", font_size=15, bold=True, color=BLUE)

add_notes(sl,
    "Frame the motivation: manual rules work for simple problems, but real landscapes "
    "have complex, interacting drivers.\n"
    "- Landslide example: slope matters, but so does curvature, soil, rainfall, "
    "vegetation, distance to faults, geological unit...\n"
    "- No human can write optimal thresholds for 20 variables. ML can.\n"
    "- Key insight: ML does not replace domain knowledge — it augments it.\n"
    "  Feature engineering IS domain knowledge.")


# ── Slide 4: Supervised vs Unsupervised (with figure) ────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Supervised vs Unsupervised Learning: A Recap")
add_image(sl, os.path.join(FIG_DIR, "L13_supervised_vs_unsupervised.png"), 0.5, 1.3, width=12)
add_notes(sl,
    "Quick recap — most students have seen this in a stats or data science course.\n"
    "- Supervised: we have labelled examples (landslide/no landslide locations). "
    "We train a model to predict labels for new locations.\n"
    "- Unsupervised: no labels. We look for natural groupings (clusters) in the data.\n"
    "- In spatial ML, supervised learning dominates: we usually have some ground truth.\n"
    "- This module focuses on supervised methods. We will touch on clustering in L15-16.\n"
    "- Classification: predict categories (land cover class). "
    "Regression: predict continuous values (soil moisture).")


# ── Slide 5: The ML Workflow (with figure) ───────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "The Machine Learning Workflow for Spatial Data")
add_image(sl, os.path.join(FIG_DIR, "L13_ml_workflow.png"), 0.5, 1.3, width=12)
add_textbox(sl, 0.8, 5.5, 11.5, 1.5,
            "This workflow is universal for spatial prediction: landslides, land cover, "
            "soil properties, flood risk. The details change; the pipeline does not.",
            font_size=15, color="#666666")
add_notes(sl,
    "Walk through the flowchart step by step:\n"
    "1. Raw spatial data: DEM, satellite imagery, vector layers (roads, rivers, faults).\n"
    "2. Feature engineering: derive slope, aspect, NDVI, distances — the most important step.\n"
    "3. Train/test split: critically, NOT random for spatial data (we will explain why).\n"
    "4. ML model: random forest, gradient boosting, etc.\n"
    "5. Output: a prediction map (raster) and accuracy metrics.\n"
    "- Emphasise that feature engineering is where domain knowledge enters the pipeline.\n"
    "- Garbage features = garbage predictions, regardless of how fancy the model is.")


# ── Slide 6: Feature Engineering Overview ────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Feature Engineering for Spatial Data")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.5)
add_para(tf, "Features are the variables the model learns from. In spatial ML, "
         "features come from raster and vector layers.", font_size=18, color=DARK)
add_para(tf, "", font_size=10)
add_para(tf, "Feature engineering is the single most impactful step in spatial ML.",
         font_size=18, bold=True, color=RED)
add_para(tf, "", font_size=10)

# Table-like layout
add_para(tf, "Category                  Examples                                  Source",
         font_size=14, bold=True, color=BLUE, font_name="Consolas")
add_para(tf, "Terrain derivatives       Slope, aspect, curvature, TWI             DEM",
         font_size=14, color="#555555", font_name="Consolas")
add_para(tf, "Proximity features        Distance to roads, rivers, faults         Vector layers",
         font_size=14, color="#555555", font_name="Consolas")
add_para(tf, "Spectral features         NDVI, NDWI, band ratios                   Satellite imagery",
         font_size=14, color="#555555", font_name="Consolas")
add_para(tf, "Neighbourhood features    Focal mean, focal std, texture            Raster operations",
         font_size=14, color="#555555", font_name="Consolas")
add_para(tf, "Climatic features         Mean annual rainfall, temperature          Climate rasters",
         font_size=14, color="#555555", font_name="Consolas")
add_para(tf, "Geological features       Lithology code, soil type                  Thematic maps",
         font_size=14, color="#555555", font_name="Consolas")

add_notes(sl,
    "Feature engineering is where geoscience expertise matters most.\n"
    "- Terrain derivatives: computed from a DEM. Slope and aspect are first-order; "
    "curvature is second-order. TWI (Topographic Wetness Index) combines slope + flow accumulation.\n"
    "- Proximity features: Euclidean distance from each pixel to the nearest road/river/fault. "
    "Computed with rasterio + scipy.ndimage.distance_transform_edt.\n"
    "- Spectral features: NDVI = (NIR - Red) / (NIR + Red). Measures vegetation health.\n"
    "- Neighbourhood features: focal statistics — a 3x3 or 5x5 moving window computing "
    "mean, std, max. Captures local variability (texture).\n"
    "- The lab will implement all of these from scratch.")


# ── Slide 7: Feature Engineering Figure ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "From Raster Layers to Feature Matrix")
add_image(sl, os.path.join(FIG_DIR, "L13_feature_engineering.png"), 0.5, 1.3, width=12)
add_textbox(sl, 0.8, 5.5, 11.5, 1.5,
            "Each pixel becomes a row in the feature matrix X. Each raster layer becomes a column. "
            "For a 1000 x 1000 pixel study area with 10 features, X has 1 million rows and 10 columns.",
            font_size=15, color="#666666")
add_notes(sl,
    "This is the key conceptual bridge between GIS and ML.\n"
    "- Students think in rasters (2D grids). ML thinks in feature matrices (2D tables).\n"
    "- The transformation: flatten each raster layer into a column vector, stack side by side.\n"
    "- Each pixel = one sample (row). Each feature layer = one variable (column).\n"
    "- The label vector y comes from the target variable (e.g., landslide = 1, no landslide = 0).\n"
    "- In the lab, students will build this matrix step by step using numpy.")


# ── Slide 8: Terrain Derivatives ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Terrain Derivatives from a DEM")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Slope", font_size=20, bold=True, color=TEAL)
add_para(tf, "Rate of elevation change. Steeper slopes = higher landslide risk.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Aspect", font_size=20, bold=True, color=TEAL)
add_para(tf, "Direction a slope faces (0-360 deg). Affects solar radiation, moisture, vegetation.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Curvature", font_size=20, bold=True, color=TEAL)
add_para(tf, "Rate of change of slope. Concave hollows accumulate water; convex ridges shed it.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Topographic Wetness Index (TWI)", font_size=20, bold=True, color=TEAL)
add_para(tf, "TWI = ln(A / tan(b)). High TWI = flat areas receiving lots of upslope drainage.",
         font_size=14, color="#555555")

code = (
    '# Compute terrain derivatives\n'
    'from scipy.ndimage import sobel\n'
    'import numpy as np\n'
    '\n'
    '# Slope (degrees)\n'
    'dx = sobel(dem, axis=1) / (8 * cellsize)\n'
    'dy = sobel(dem, axis=0) / (8 * cellsize)\n'
    'slope = np.degrees(np.arctan(\n'
    '    np.sqrt(dx**2 + dy**2)))\n'
    '\n'
    '# Aspect (degrees from north)\n'
    'aspect = np.degrees(np.arctan2(-dy, dx))\n'
    'aspect = (90 - aspect) % 360\n'
    '\n'
    '# TWI (simplified)\n'
    'flow_acc = ...  # from flow routing\n'
    'twi = np.log(flow_acc / np.tan(\n'
    '    np.radians(slope) + 0.001))'
)
add_code_textbox(sl, 7.0, 1.4, 5.5, 5.5, code, font_size=11)

add_notes(sl,
    "These four terrain derivatives are the backbone of geomorphic ML.\n"
    "- Slope: most important single predictor for landslides. Computed from DEM gradients.\n"
    "- Aspect: often converted to sin(aspect) and cos(aspect) for the model — "
    "360 deg should be close to 0 deg, not far apart.\n"
    "- Curvature: plan curvature vs profile curvature. Concavity drives water convergence.\n"
    "- TWI: ln(upstream area / tan(slope)). Requires flow accumulation raster. "
    "Simplified version in the lab uses a proxy.\n"
    "- scipy.ndimage.sobel is a good approximation for slope; production code uses GDAL/richDEM.")


# ── Slide 9: Proximity and Spectral Features ────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Proximity and Spectral Features")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Proximity Features", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Distance to roads — development pressure, drainage alteration",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Distance to rivers — erosion, saturation",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Distance to faults — seismic shaking, rock fracturing",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=6)

code1 = (
    '# Distance to river (metres)\n'
    'from scipy.ndimage import \\\n'
    '    distance_transform_edt\n'
    '\n'
    '# river_mask: 1 = river, 0 = other\n'
    'dist_river = distance_transform_edt(\n'
    '    1 - river_mask) * cellsize'
)
add_code_textbox(sl, 0.8, 4.5, 5.5, 2.5, code1, font_size=12)

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 2.5)
add_para(tf2, "Spectral Features", font_size=20, bold=True, color=BLUE)
add_para(tf2, "", font_size=4)
add_para(tf2, "NDVI = (NIR - Red) / (NIR + Red) — vegetation health",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "NDWI = (Green - NIR) / (Green + NIR) — water detection",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "Band ratios — lithology, soil mineralogy",
         font_size=15, color="#555555", bullet=True)

code2 = (
    '# NDVI from satellite bands\n'
    'ndvi = (nir - red) / (nir + red)\n'
    '\n'
    '# Neighbourhood texture\n'
    'from scipy.ndimage import \\\n'
    '    uniform_filter, generic_filter\n'
    '\n'
    'focal_mean = uniform_filter(\n'
    '    ndvi, size=5)\n'
    'focal_std = generic_filter(\n'
    '    ndvi, np.std, size=5)'
)
add_code_textbox(sl, 7.0, 4.2, 5.5, 3.0, code2, font_size=12)

add_notes(sl,
    "Two more feature categories that are essential for spatial ML.\n"
    "- Proximity: distance_transform_edt from scipy.ndimage computes Euclidean distance "
    "from every pixel to the nearest feature. Fast and memory-efficient.\n"
    "- Spectral: NDVI is the workhorse. NDWI detects water. Band ratios distinguish "
    "rock types (iron oxide ratio, clay ratio).\n"
    "- Neighbourhood (focal/texture) features: a 5x5 window computing local stats. "
    "Captures spatial texture that single pixels miss.\n"
    "- In the lab, students will compute all of these on synthetic data.")


# ── Slide 10: Tobler's First Law and i.i.d. ──────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "The Spatial Autocorrelation Problem")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Tobler's First Law of Geography", font_size=20, bold=True, color=RED)
add_para(tf, "", font_size=4)
add_para(tf, '"Everything is related to everything else, but near things '
         'are more related than distant things."',
         font_size=16, color="#555555", font_name="Calibri")
add_para(tf, "  — Waldo Tobler, 1970", font_size=14, color="#888888")
add_para(tf, "", font_size=10)
add_para(tf, "ML Assumption: i.i.d.", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Standard ML assumes samples are Independent and Identically Distributed.",
         font_size=16, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "But spatial data violates this!", font_size=18, bold=True, color=RED)
add_para(tf, "Nearby pixels share similar slope, geology, climate, land cover. "
         "They are NOT independent.",
         font_size=15, color="#555555")

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "Why does this matter?", font_size=20, bold=True, color=DARK)
add_para(tf2, "", font_size=6)
add_para(tf2, "If you randomly split train/test:", font_size=16, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "Test points have train neighbours just metres away",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "The model 'memorises' local patterns, not generalisable rules",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "Accuracy is inflated — often by 10-30%",
         font_size=15, color=RED, bullet=True)
add_para(tf2, "Your model looks great in the lab but fails in the field",
         font_size=15, color=RED, bullet=True)
add_para(tf2, "", font_size=8)
add_para(tf2, "This is called data leakage through spatial proximity.",
         font_size=16, bold=True, color=RED)

add_notes(sl,
    "This is THE key concept of the lecture. Students must understand why standard "
    "ML evaluation fails for spatial data.\n"
    "- Tobler's law: nearby locations have similar features AND similar outcomes. "
    "If you train on pixel A and test on pixel B (10 metres away), the model "
    "doesn't need to learn anything — it just needs to remember A.\n"
    "- i.i.d. assumption: ML theory assumes each sample is independent. Spatial data "
    "violates this because nearby pixels are correlated.\n"
    "- Result: random CV gives optimistically biased accuracy estimates.\n"
    "- Published papers have been retracted for this exact error.\n"
    "- The solution: spatial cross-validation (next slides).")


# ── Slide 11: Random vs Spatial Split (with figure) ──────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Random Split vs Spatial Block Split")
add_image(sl, os.path.join(FIG_DIR, "L13_spatial_autocorrelation.png"), 0.5, 1.3, width=12)
add_notes(sl,
    "The figure shows the problem visually.\n"
    "- LEFT: random split. Red test points are surrounded by blue train points. "
    "The dashed circles show the 'spatial neighbourhood' — every test point has "
    "training data nearby. This is spatial data leakage.\n"
    "- RIGHT: spatial block split. The study area is divided into blocks. "
    "Entire blocks are held out for testing. Train and test data are spatially "
    "separated by the block boundary.\n"
    "- Key message: if your test data is spatially close to training data, "
    "your accuracy estimate is overly optimistic.\n"
    "- In the lab, students will quantify this: random CV gives ~85% accuracy, "
    "spatial CV gives ~70% on the same model. The 15% gap is the leakage.")


# ── Slide 12: Spatial Cross-Validation ───────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Spatial Cross-Validation")
add_image(sl, os.path.join(FIG_DIR, "L13_spatial_cv.png"), 0.5, 1.3, width=12)

tf = add_rich_textbox(sl, 0.8, 5.5, 11.5, 1.5)
add_para(tf, "Each fold uses a spatial block as the test set. The model never sees "
         "spatially nearby data during training — giving a realistic accuracy estimate.",
         font_size=15, color="#666666")
add_notes(sl,
    "Spatial block cross-validation in detail:\n"
    "1. Divide the study area into k spatial blocks (grid, Voronoi, or administrative regions).\n"
    "2. For each fold, hold out one block as the test set, train on the remaining k-1.\n"
    "3. Average the k accuracy scores.\n"
    "- Block size matters: too small = still leaking. Should be larger than the "
    "spatial autocorrelation range (variogram range).\n"
    "- Alternative: leave-one-region-out CV — use administrative or catchment boundaries.\n"
    "- scikit-learn does not have built-in spatial CV. We implement it manually "
    "or use the 'spacv' / 'sklearn.model_selection.GroupKFold' approach.")


# ── Slide 13: Implementing Spatial CV in Code ────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Implementing Spatial Block CV in Python")

code = (
    'from sklearn.model_selection import GroupKFold\n'
    'from sklearn.ensemble import RandomForestClassifier\n'
    'from sklearn.metrics import accuracy_score\n'
    'import numpy as np\n'
    '\n'
    '# Assign each sample to a spatial block\n'
    'block_size = 1000  # metres\n'
    'block_x = (X_coords // block_size).astype(int)\n'
    'block_y = (Y_coords // block_size).astype(int)\n'
    'groups = block_x * 1000 + block_y  # unique block ID\n'
    '\n'
    '# Spatial block CV\n'
    'gkf = GroupKFold(n_splits=5)\n'
    'scores = []\n'
    'for train_idx, test_idx in gkf.split(X, y, groups):\n'
    '    model = RandomForestClassifier(n_estimators=100)\n'
    '    model.fit(X[train_idx], y[train_idx])\n'
    '    pred = model.predict(X[test_idx])\n'
    '    scores.append(accuracy_score(y[test_idx], pred))\n'
    '\n'
    'print(f"Spatial CV accuracy: {np.mean(scores):.3f} "\n'
    '      f"+/- {np.std(scores):.3f}")'
)
add_code_textbox(sl, 0.8, 1.4, 6.5, 5.8, code, font_size=12)

tf = add_rich_textbox(sl, 8.0, 1.5, 4.5, 5.5)
add_para(tf, "Key Points", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "GroupKFold ensures no block appears in both train and test",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "Block size should exceed the spatial autocorrelation range",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "5-10 folds is typical for spatial CV",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Compare with random CV:", font_size=16, bold=True, color=RED)
add_para(tf, "", font_size=4)
add_para(tf, "Random CV accuracy: 0.87", font_size=14, color="#555555", font_name="Consolas")
add_para(tf, "Spatial CV accuracy: 0.72", font_size=14, color="#555555", font_name="Consolas")
add_para(tf, "", font_size=4)
add_para(tf, "The 15% gap is the spatial leakage you avoided.",
         font_size=14, bold=True, color=RED)

add_notes(sl,
    "Concrete implementation using sklearn's GroupKFold.\n"
    "- groups: each sample gets a block ID based on its x,y coordinates divided by block_size.\n"
    "- GroupKFold splits groups, not individual samples. No group (block) appears in "
    "both train and test within the same fold.\n"
    "- The accuracy gap between random CV and spatial CV is real and large.\n"
    "- Always report spatial CV in papers. Random CV is misleading for spatial data.\n"
    "- The lab will have students implement this and compare the two approaches.")


# ── Slide 14: Leave-One-Region-Out CV ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Leave-One-Region-Out Cross-Validation")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Alternative to arbitrary grid blocks:", font_size=18, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Use meaningful spatial boundaries as folds:",
         font_size=16, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Catchment boundaries — hydrologically meaningful",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Administrative regions — practically useful for deployment",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Geological units — geologically meaningful",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Ecological zones — ecologically meaningful",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Advantage: tests whether the model generalises to a "
         "completely new region — the real deployment scenario.",
         font_size=16, bold=True, color=TEAL)

code = (
    '# Leave-one-region-out CV\n'
    'from sklearn.model_selection \\\n'
    '    import LeaveOneGroupOut\n'
    '\n'
    '# groups = region labels\n'
    '# e.g., [0, 0, 1, 1, 2, 2, ...]\n'
    'logo = LeaveOneGroupOut()\n'
    '\n'
    'scores = []\n'
    'for train_idx, test_idx \\\n'
    '    in logo.split(X, y, groups=regions):\n'
    '    model.fit(X[train_idx], y[train_idx])\n'
    '    pred = model.predict(X[test_idx])\n'
    '    acc = accuracy_score(\n'
    '        y[test_idx], pred)\n'
    '    scores.append(acc)\n'
    '    print(f"Region {regions[test_idx[0]]}: "\n'
    '          f"{acc:.3f}")'
)
add_code_textbox(sl, 7.0, 1.4, 5.5, 5.5, code, font_size=11)

add_notes(sl,
    "Leave-one-region-out is the gold standard for spatial ML evaluation.\n"
    "- You train on all regions except one, test on the held-out region, repeat.\n"
    "- This directly answers: 'If I deploy this model in a new region, how well will it work?'\n"
    "- LeaveOneGroupOut in sklearn makes this trivial.\n"
    "- For Canterbury landslides: leave out Hurunui, train on the rest. "
    "Can we predict landslides in Hurunui? Repeat for each district.\n"
    "- This is more conservative than block CV, and the accuracy scores are "
    "typically lower — but they are honest.\n"
    "- Published papers should report LORO or spatial block CV, not random CV.")


# ── Slide 15: Building the Feature Matrix ────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Building the Feature Matrix: From Rasters to X")

code = (
    'import numpy as np\n'
    'import rasterio\n'
    '\n'
    '# Load raster layers\n'
    'with rasterio.open("slope.tif") as src:\n'
    '    slope = src.read(1)\n'
    'with rasterio.open("aspect.tif") as src:\n'
    '    aspect = src.read(1)\n'
    'with rasterio.open("ndvi.tif") as src:\n'
    '    ndvi = src.read(1)\n'
    'with rasterio.open("dist_river.tif") as src:\n'
    '    dist_river = src.read(1)\n'
    '\n'
    '# Stack into feature matrix\n'
    '# Each layer flattened to 1D, stacked as columns\n'
    'n_pixels = slope.size\n'
    'X = np.column_stack([\n'
    '    slope.ravel(),\n'
    '    aspect.ravel(),\n'
    '    ndvi.ravel(),\n'
    '    dist_river.ravel(),\n'
    '])\n'
    'print(f"Feature matrix: {X.shape}")  # (n_pixels, 4)\n'
    '\n'
    '# Label vector from landslide inventory\n'
    'with rasterio.open("landslide_mask.tif") as src:\n'
    '    y = src.read(1).ravel()  # 0 or 1'
)
add_code_textbox(sl, 0.8, 1.4, 6.5, 5.8, code, font_size=11)

tf = add_rich_textbox(sl, 8.0, 1.5, 4.5, 5.5)
add_para(tf, "Feature Matrix Structure", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "X shape: (n_pixels, n_features)", font_size=14, color="#555555", font_name="Consolas")
add_para(tf, "y shape: (n_pixels,)", font_size=14, color="#555555", font_name="Consolas")
add_para(tf, "", font_size=8)
add_para(tf, "Each row = one pixel location", font_size=15, color="#555555", bullet=True)
add_para(tf, "Each column = one feature", font_size=15, color="#555555", bullet=True)
add_para(tf, "y = the label (landslide or not)", font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Important:", font_size=16, bold=True, color=RED)
add_para(tf, "Remove NaN/nodata pixels before training.",
         font_size=14, color="#555555")
add_para(tf, "All rasters must have the same shape and CRS.",
         font_size=14, color="#555555")
add_para(tf, "Store pixel coordinates for spatial CV grouping.",
         font_size=14, color="#555555")

add_notes(sl,
    "Practical code for building the feature matrix.\n"
    "- rasterio reads each GeoTIFF. .read(1) gets band 1 as a 2D numpy array.\n"
    "- .ravel() flattens 2D to 1D. np.column_stack stacks columns side by side.\n"
    "- Result: X has one row per pixel, one column per feature.\n"
    "- y is the target: a binary mask (1 = landslide, 0 = no landslide) or "
    "a continuous value (soil moisture in mm).\n"
    "- Must handle NoData: mask = np.isnan(X).any(axis=1); X = X[~mask]; y = y[~mask].\n"
    "- Must store coordinates: coords = np.column_stack([row_indices, col_indices]) "
    "for spatial CV block assignment.")


# ── Slide 16: Case Study: Canterbury Landslide Susceptibility ────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Case Study: Canterbury Landslide Susceptibility")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "The Problem", font_size=20, bold=True, color=RED)
add_para(tf, "", font_size=4)
add_para(tf, "The 2016 Kaikoura earthquake (Mw 7.8) triggered >10,000 landslides "
         "across the Canterbury and Marlborough regions.",
         font_size=15, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Can we predict where future landslides are most likely?",
         font_size=16, bold=True, color=BLUE)
add_para(tf, "", font_size=8)
add_para(tf, "Available Data", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=4)
add_para(tf, "8m DEM from LINZ (slope, aspect, curvature, TWI)",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Landslide inventory from GNS Science (polygon outlines)",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "LINZ road and river centrelines (proximity features)",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Sentinel-2 imagery (NDVI, band ratios)",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "GNS geological map (lithology units, fault locations)",
         font_size=15, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "ML Approach", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_para(tf2, "1. Engineer 10-15 spatial features from these datasets",
         font_size=15, color="#555555")
add_para(tf2, "2. Build feature matrix (each pixel = one sample)",
         font_size=15, color="#555555")
add_para(tf2, "3. Train a random forest classifier", font_size=15, color="#555555")
add_para(tf2, "4. Evaluate with spatial block CV", font_size=15, color="#555555")
add_para(tf2, "5. Generate a susceptibility map", font_size=15, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "This is what you will build in Labs 13-14.",
         font_size=16, bold=True, color=TEAL)
add_para(tf2, "", font_size=6)
add_para(tf2, "(Using synthetic data that approximates real Canterbury terrain.)",
         font_size=14, color="#888888")
add_para(tf2, "", font_size=10)
add_para(tf2, "Module 4 Assessment:", font_size=16, bold=True, color=RED)
add_para(tf2, "Complete susceptibility mapping pipeline with spatial CV evaluation.",
         font_size=14, color="#555555")

add_notes(sl,
    "Canterbury context makes this real and meaningful.\n"
    "- The Kaikoura earthquake is well-studied. The GNS landslide inventory is public.\n"
    "- Students will work with synthetic data that mimics the real terrain statistics.\n"
    "- The ML pipeline they build is identical to what a consulting firm would use.\n"
    "- Key message: they are learning a transferable skill, not just an academic exercise.\n"
    "- The assessment requires them to implement the full pipeline with proper spatial CV.")


# ── Slide 17: Common Mistakes in Spatial ML ──────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Common Mistakes in Spatial Machine Learning")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.8, 5.5)
add_para(tf, "1. Using random CV on spatial data", font_size=16, bold=True, color=RED)
add_para(tf, "   Inflates accuracy by 10-30%. Always use spatial CV.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "2. Ignoring class imbalance", font_size=16, bold=True, color=RED)
add_para(tf, "   Landslides cover <1% of pixels. 99% accuracy by predicting 'no landslide' everywhere.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "3. Using raw coordinates as features", font_size=16, bold=True, color=RED)
add_para(tf, "   X and Y coordinates let the model memorise locations, not learn terrain relationships.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "4. Treating aspect as linear (0-360)", font_size=16, bold=True, color=RED)
add_para(tf, "   359 deg and 1 deg are adjacent, not 358 apart. Use sin(aspect) and cos(aspect).",
         font_size=14, color="#555555")

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "5. Not removing NoData pixels", font_size=16, bold=True, color=RED)
add_para(tf2, "   NaN values crash the model or produce garbage predictions.",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "6. Mismatched CRS between rasters", font_size=16, bold=True, color=RED)
add_para(tf2, "   All feature rasters must have identical shape, resolution, and CRS.",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "7. Overfitting with too many features", font_size=16, bold=True, color=RED)
add_para(tf2, "   More features is not always better. Use feature importance to prune.",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=10)
add_para(tf2, "Rule of thumb:", font_size=16, bold=True, color=BLUE)
add_para(tf2, "If your random CV accuracy is much higher than your spatial CV accuracy, "
         "you have a leakage problem.",
         font_size=14, color="#555555")

add_notes(sl,
    "These mistakes appear in published papers, MSc theses, and consulting reports.\n"
    "- #1 is the most important. Many published landslide susceptibility papers "
    "use random CV and report inflated accuracy.\n"
    "- #2 class imbalance: use balanced class weights or undersample the majority class.\n"
    "- #3 coordinates as features: the model learns 'landslides happen at (172.5, -43.3)' "
    "instead of 'landslides happen on steep slopes with high TWI'.\n"
    "- #4 aspect circularity: a known gotcha. sin/cos decomposition is the standard fix.\n"
    "- Students will encounter several of these in the lab and learn to fix them.")


# ── Slide 18: The ML Pipeline Summary ────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "KEY CONCEPTS", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Today's Takeaways", font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 3.5)
add_para(tf, "1.  ML enables spatial prediction beyond manual thresholds: landslides, land cover, "
         "soil properties", font_size=19, color=DARK)
add_para(tf, "2.  The workflow: raw data -> feature engineering -> train/test split -> "
         "model -> prediction map", font_size=19, color=DARK)
add_para(tf, "3.  Feature engineering (slope, NDVI, distances, focal stats) is where domain "
         "knowledge enters the pipeline", font_size=19, color=DARK)
add_para(tf, "4.  Spatial autocorrelation violates i.i.d.: random CV leaks information and "
         "inflates accuracy", font_size=19, color=DARK)
add_para(tf, "5.  Spatial block CV (GroupKFold) or leave-one-region-out gives honest accuracy "
         "estimates", font_size=19, color=DARK)

tf2 = add_rich_textbox(sl, 0.8, 6.0, 11.5, 1.2)
add_para(tf2, "Next lecture (L14): Decision trees, random forests, gradient boosting — "
         "the algorithms behind spatial classification and regression.",
         font_size=16, color="#555555")

add_notes(sl,
    "Five takeaways:\n"
    "1. ML is a tool for spatial prediction — it does not replace domain knowledge.\n"
    "2. The workflow is universal across applications.\n"
    "3. Feature engineering is the most important and most domain-specific step.\n"
    "4. Spatial autocorrelation is the #1 methodological trap.\n"
    "5. Spatial CV is the solution — always use it, always report it.\n\n"
    "Next lecture: we move from the pipeline framework to specific algorithms. "
    "Random forests and gradient boosting are the workhorses of spatial ML.")


# ── Slide 19: Lab Preview ───────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.0, 11.5, 0.6, "LAB 13 PREVIEW", font_size=20, bold=True,
            color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0,
            "Introduction to Spatial Machine Learning",
            font_size=32, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)

tf = add_rich_textbox(sl, 2.0, 3.5, 9.0, 3.5)
add_para(tf, "Create synthetic Canterbury terrain data (DEM, slope, aspect, TWI)",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Generate a synthetic landslide inventory (biased toward steep slopes, high TWI)",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Build the feature matrix from raster layers",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Demonstrate data leakage: random CV vs spatial block CV accuracy",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Exercise: implement spatial block CV using GroupKFold",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Exercise: engineer 2 additional features and assess their impact",
         font_size=18, color=TEAL, bullet=True)

add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "Open the Jupyter notebook: Lab13_Intro_Spatial_ML.ipynb",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Lab preview.\n"
    "- All synthetic data: no downloads or API keys needed.\n"
    "- Students will build the DEM using Gaussian processes (given code), "
    "then derive all terrain features themselves.\n"
    "- The leakage demonstration is the key learning moment: they will see "
    "the random CV vs spatial CV accuracy gap on their own data.\n"
    "- The exercises require implementing spatial CV from scratch and engineering "
    "new features (e.g., curvature, focal std of slope).")


# ── Slide 20: Reading and References ─────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Further Reading and References")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.5)
add_para(tf, "Spatial ML Methodology", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Roberts et al. (2017). Cross-validation strategies for data with temporal and spatial "
         "dependence. Ecography, 40(8), 913-929.",
         font_size=14, color="#555555")
add_para(tf, "Ploton et al. (2020). Spatial validation reveals poor predictive performance of "
         "large-scale ecological mapping models. Nature Communications, 11, 4540.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Landslide Susceptibility", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Reichenbach et al. (2018). A review of statistically-based landslide susceptibility "
         "models. Earth-Science Reviews, 180, 60-91.",
         font_size=14, color="#555555")
add_para(tf, "Massey et al. (2018). Landslides triggered by the Kaikoura earthquake. "
         "Bulletin of NZ Society for Earthquake Engineering, 51(4), 166-190.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Tools", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "scikit-learn: https://scikit-learn.org — ML library used in this module",
         font_size=14, color="#555555")
add_para(tf, "rasterio: https://rasterio.readthedocs.io — Python raster I/O",
         font_size=14, color="#555555")
add_para(tf, "scipy.ndimage: terrain derivatives and distance transforms",
         font_size=14, color="#555555")

add_notes(sl,
    "Key references for students who want to go deeper.\n"
    "- Roberts et al. (2017) is the definitive paper on spatial CV. Highly recommended.\n"
    "- Ploton et al. (2020) showed that many large-scale ecological models have inflated "
    "accuracy due to spatial autocorrelation. Published in Nature Comms — high impact.\n"
    "- Reichenbach et al. (2018) reviews landslide susceptibility methods — good for "
    "students doing 600-level projects.\n"
    "- Massey et al. (2018) is the NZ-specific Kaikoura landslide reference.\n"
    "- scikit-learn, rasterio, scipy.ndimage are the three tools for this module.")


# ── Save the presentation ────────────────────────────────────────────────
pptx_path = os.path.join(SCRIPT_DIR, "L13_Intro_Spatial_ML.pptx")
prs.save(pptx_path)
print(f"Saved: {pptx_path} ({len(prs.slides)} slides)")
print("Done.")
