"""
Build Lecture 11: Change Detection
Advanced GIS Module — Remote Sensing in Python (400/600-level)

Generates:
  - Figures as PNG in slides/figures/L11_*.png
  - PowerPoint: slides/L11_Change_Detection.pptx (~20 slides)

Prerequisites: Students completed L9-L10 (satellite imagery, spectral indices,
cloud masking, zonal stats).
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

def fig_change_workflow():
    """Pre-image -> post-image -> difference -> threshold -> change map workflow."""
    fig, ax = plt.subplots(figsize=(14, 4))
    ax.set_xlim(0, 16)
    ax.set_ylim(0, 4)
    ax.axis("off")

    boxes = [
        (1.5, 2.0, "Pre-Event\nImage", BLUE),
        (4.5, 2.0, "Post-Event\nImage", BLUE),
        (7.5, 2.0, "Difference\nImage", TEAL),
        (10.5, 2.0, "Threshold\nAnalysis", "#e67e22"),
        (13.5, 2.0, "Change\nMap", RED),
    ]

    for x, y, label, color in boxes:
        box = FancyBboxPatch((x - 1.1, y - 0.7), 2.2, 1.4,
                             boxstyle="round,pad=0.15", facecolor=color,
                             edgecolor="white", linewidth=2, alpha=0.9)
        ax.add_patch(box)
        ax.text(x, y, label, ha="center", va="center", fontsize=11,
                fontweight="bold", color="white")

    # Arrows between boxes
    for i in range(len(boxes) - 1):
        x1 = boxes[i][0] + 1.1
        x2 = boxes[i + 1][0] - 1.1
        ax.annotate("", xy=(x2, 2.0), xytext=(x1, 2.0),
                     arrowprops=dict(arrowstyle="-|>", color="#555555", lw=2))

    # Operation labels above arrows
    ops = ["subtract", "compare", "classify", "map"]
    for i, op in enumerate(ops):
        x_mid = (boxes[i][0] + boxes[i + 1][0]) / 2
        ax.text(x_mid, 2.8, op, ha="center", va="center", fontsize=9,
                color="#888888", fontstyle="italic")

    ax.set_title("Change Detection Workflow", fontsize=16,
                 fontweight="bold", color=BLUE, pad=10)

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L11_change_workflow.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_differencing():
    """Visual example of image subtraction: pre, post, and difference."""
    np.random.seed(42)
    rows, cols = 50, 50

    # Pre-event image: urban area with buildings (high reflectance blocks)
    pre = np.random.uniform(0.2, 0.4, (rows, cols))
    # Add "buildings" as brighter blocks
    for r, c in [(10, 10), (10, 25), (10, 38), (25, 10), (25, 25),
                 (25, 38), (38, 10), (38, 25), (38, 38)]:
        pre[r:r+6, c:c+6] = np.random.uniform(0.7, 0.9, (6, 6))

    # Post-event: some buildings collapsed (lower reflectance)
    post = pre.copy()
    # Damaged buildings
    for r, c in [(10, 25), (25, 10), (25, 25), (38, 38)]:
        post[r:r+6, c:c+6] = np.random.uniform(0.3, 0.5, (6, 6))
    # Liquefaction patches (new bright patches on ground)
    post[15:20, 30:35] = np.random.uniform(0.6, 0.75, (5, 5))

    diff = post - pre

    fig, axes = plt.subplots(1, 3, figsize=(14, 4.5))

    im1 = axes[0].imshow(pre, cmap="gray", vmin=0, vmax=1)
    axes[0].set_title("Pre-Event Image", fontsize=13, fontweight="bold", color=BLUE)
    axes[0].axis("off")

    im2 = axes[1].imshow(post, cmap="gray", vmin=0, vmax=1)
    axes[1].set_title("Post-Event Image", fontsize=13, fontweight="bold", color=BLUE)
    axes[1].axis("off")

    im3 = axes[2].imshow(diff, cmap="RdBu_r", vmin=-0.6, vmax=0.6)
    axes[2].set_title("Difference (Post - Pre)", fontsize=13, fontweight="bold", color=RED)
    axes[2].axis("off")
    plt.colorbar(im3, ax=axes[2], shrink=0.7, label="Change magnitude")

    fig.suptitle("Image Differencing: Detecting Urban Damage",
                 fontsize=15, fontweight="bold", color=DARK, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L11_differencing.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_threshold():
    """Histogram of difference values with threshold lines."""
    np.random.seed(42)

    # Simulate difference image values
    # Most pixels: no change (near zero)
    no_change = np.random.normal(0, 0.05, 8000)
    # Negative change (decrease in reflectance — building collapse)
    neg_change = np.random.normal(-0.35, 0.08, 400)
    # Positive change (increase — liquefaction bright patches)
    pos_change = np.random.normal(0.3, 0.06, 200)

    all_diff = np.concatenate([no_change, neg_change, pos_change])

    fig, ax = plt.subplots(figsize=(10, 5))

    ax.hist(all_diff, bins=100, color="#00b4d8", edgecolor="white",
            linewidth=0.5, alpha=0.8, density=True)

    # Threshold lines
    lower_thresh = -0.15
    upper_thresh = 0.15
    ax.axvline(lower_thresh, color=RED, linewidth=2.5, linestyle="--",
               label=f"Lower threshold ({lower_thresh})")
    ax.axvline(upper_thresh, color="#e67e22", linewidth=2.5, linestyle="--",
               label=f"Upper threshold ({upper_thresh})")

    # Shade change regions
    ax.axvspan(-0.8, lower_thresh, alpha=0.15, color=RED, label="Negative change")
    ax.axvspan(upper_thresh, 0.8, alpha=0.15, color="#e67e22", label="Positive change")

    ax.set_xlabel("Difference Value (Post - Pre)", fontsize=12)
    ax.set_ylabel("Density", fontsize=12)
    ax.set_title("Thresholding: Separating Change from No-Change",
                 fontsize=14, fontweight="bold", color=BLUE)
    ax.legend(fontsize=10, loc="upper right")
    ax.set_xlim(-0.7, 0.7)

    ax.text(lower_thresh - 0.15, ax.get_ylim()[1] * 0.7, "Decrease\n(damage)",
            ha="center", fontsize=10, color=RED, fontweight="bold")
    ax.text(0, ax.get_ylim()[1] * 0.7, "No change",
            ha="center", fontsize=10, color=TEAL, fontweight="bold")
    ax.text(upper_thresh + 0.15, ax.get_ylim()[1] * 0.7, "Increase\n(liquefaction)",
            ha="center", fontsize=10, color="#e67e22", fontweight="bold")

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L11_threshold.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_confusion_matrix():
    """Annotated confusion matrix with TP/FP/TN/FN."""
    fig, ax = plt.subplots(figsize=(7, 6))

    # Confusion matrix values
    cm = np.array([[320, 30],   # [TN, FP]
                    [25, 125]])   # [FN, TP]

    im = ax.imshow(cm, cmap="Blues", aspect="auto")

    # Add text annotations
    labels = [["TN\n320", "FP\n30"],
              ["FN\n25", "TP\n125"]]
    colors = [["#0f3460", "#dc3545"],
              ["#e67e22", "#28a745"]]

    for i in range(2):
        for j in range(2):
            text_color = "white" if cm[i, j] > 200 else colors[i][j]
            ax.text(j, i, labels[i][j], ha="center", va="center",
                    fontsize=16, fontweight="bold", color=text_color)

    ax.set_xticks([0, 1])
    ax.set_yticks([0, 1])
    ax.set_xticklabels(["No Change\n(Predicted)", "Change\n(Predicted)"], fontsize=12)
    ax.set_yticklabels(["No Change\n(Actual)", "Change\n(Actual)"], fontsize=12)

    ax.set_title("Confusion Matrix for Change Detection", fontsize=14,
                 fontweight="bold", color=BLUE, pad=15)

    # Add accuracy metrics below
    total = cm.sum()
    oa = (cm[0, 0] + cm[1, 1]) / total
    pa = cm[1, 1] / (cm[1, 0] + cm[1, 1])  # Producer's accuracy (change)
    ua = cm[1, 1] / (cm[0, 1] + cm[1, 1])  # User's accuracy (change)
    pe = ((cm[0, 0] + cm[0, 1]) * (cm[0, 0] + cm[1, 0]) +
          (cm[1, 0] + cm[1, 1]) * (cm[0, 1] + cm[1, 1])) / (total ** 2)
    kappa = (oa - pe) / (1 - pe)

    metrics_text = (f"Overall Accuracy = {oa:.1%}    |    "
                    f"Producer's Accuracy = {pa:.1%}    |    "
                    f"User's Accuracy = {ua:.1%}    |    "
                    f"Kappa = {kappa:.3f}")
    ax.text(0.5, -0.18, metrics_text, transform=ax.transAxes,
            ha="center", fontsize=10, color="#555555")

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L11_confusion_matrix.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_time_series():
    """NDVI time series showing seasonal pattern and anomaly."""
    np.random.seed(42)
    months = np.arange(1, 25)  # 24 months
    month_labels = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
                    "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"] * 2

    # Seasonal NDVI pattern (higher in summer, lower in winter)
    seasonal = 0.55 + 0.15 * np.sin(2 * np.pi * (months - 1) / 12)
    noise = np.random.normal(0, 0.02, len(months))
    ndvi = seasonal + noise

    # Add anomaly: earthquake damage drops NDVI in month 15 (March year 2)
    ndvi[14] = 0.25   # Sharp drop
    ndvi[15] = 0.30   # Partial recovery
    ndvi[16] = 0.35

    fig, ax = plt.subplots(figsize=(12, 5))

    # Plot the normal expected pattern
    ax.plot(months, seasonal, 'k--', linewidth=1.5, alpha=0.4, label="Expected seasonal pattern")
    ax.fill_between(months, seasonal - 0.05, seasonal + 0.05,
                    alpha=0.1, color=TEAL, label="Normal range (+/- 1 SD)")

    # Plot actual NDVI
    ax.plot(months, ndvi, 'o-', color=TEAL, linewidth=2, markersize=6, label="Observed NDVI")

    # Highlight anomaly
    anomaly_mask = np.abs(ndvi - seasonal) > 0.1
    ax.scatter(months[anomaly_mask], ndvi[anomaly_mask],
               color=RED, s=120, zorder=5, edgecolors="black",
               linewidths=1.5, label="Anomalous months")

    # Annotate the event
    ax.annotate("Earthquake\nevent",
                xy=(15, 0.25), xytext=(18, 0.20),
                fontsize=11, fontweight="bold", color=RED,
                arrowprops=dict(arrowstyle="-|>", color=RED, lw=2),
                ha="center")

    ax.set_xlabel("Month", fontsize=12)
    ax.set_ylabel("NDVI", fontsize=12)
    ax.set_title("NDVI Time Series: Seasonal Pattern and Anomaly Detection",
                 fontsize=14, fontweight="bold", color=BLUE)
    ax.set_xticks(months)
    ax.set_xticklabels(month_labels, fontsize=8, rotation=45)
    ax.legend(loc="upper right", fontsize=10)
    ax.set_ylim(0.1, 0.85)
    ax.grid(True, alpha=0.3)

    # Year divider
    ax.axvline(12.5, color="#cccccc", linewidth=1, linestyle=":")
    ax.text(6.5, 0.82, "Year 1", ha="center", fontsize=10, color="#888888")
    ax.text(18.5, 0.82, "Year 2", ha="center", fontsize=10, color="#888888")

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L11_time_series.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


# Generate all figures
print("Generating L11 figures...")
fig_change_workflow()
print("  L11_change_workflow.png")
fig_differencing()
print("  L11_differencing.png")
fig_threshold()
print("  L11_threshold.png")
fig_confusion_matrix()
print("  L11_confusion_matrix.png")
fig_time_series()
print("  L11_time_series.png")
print("All L11 figures generated.\n")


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
add_textbox(sl, 0.8, 0.8, 11.5, 0.8, "MODULE 3: REMOTE SENSING IN PYTHON", font_size=20,
            bold=True, color="#aabbc8", alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 1.6, 11.5, 1.2, "Change Detection", font_size=44, bold=True,
            color=WHITE, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 3.2, 11.5, 1.0,
            "L11 — Multi-Temporal Analysis & Accuracy Assessment",
            font_size=28, color=TEAL, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 5.0, 11.5, 0.5,
            "University of Canterbury  |  Te Whare Wānanga o Waitaha",
            font_size=14, color="#667788")
add_textbox(sl, 0.8, 5.6, 11.5, 0.5,
            "400/600-level  |  Prerequisites: L9–10 (Satellite Imagery, Spectral Indices)",
            font_size=14, color="#667788")
add_notes(sl,
    "Welcome to Lecture 11 on Change Detection.\n"
    "- Building on L9-10 where students learned to access satellite imagery, compute\n"
    "  spectral indices, apply cloud masks, and extract zonal statistics.\n"
    "- Today we move to multi-temporal analysis: comparing images from different dates\n"
    "  to detect and quantify land cover change.\n"
    "- Case study: Canterbury earthquake urban damage detection (2010-2011).")


# ── Slide 2: Learning Objectives ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Learning Objectives")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.0)
add_para(tf, "By the end of this lecture, you will be able to:", font_size=20, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1.  Explain the principles of multi-temporal change detection using "
             "image differencing and ratio methods",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2.  Apply thresholding techniques to separate meaningful change from noise "
             "in difference images",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3.  Construct and interpret a confusion matrix to assess change detection "
             "accuracy (overall accuracy, kappa, producer's/user's accuracy)",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "4.  Analyse NDVI time series to detect anomalous events and long-term trends",
         font_size=18, color="#555555")
add_notes(sl,
    "Four objectives aligned to Bloom's Analyse/Evaluate levels:\n"
    "1. Explain (Understand) - conceptual foundation of differencing.\n"
    "2. Apply - hands-on thresholding in Python.\n"
    "3. Construct and interpret (Analyse/Evaluate) - accuracy assessment.\n"
    "4. Analyse - time series anomaly detection.\n"
    "All four will be practised in the lab notebook.")


# ── Slide 3: What is Change Detection? ───────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "What Is Change Detection?")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.5)
add_para(tf, "Change detection identifies differences in the state of an object or "
             "phenomenon by observing it at different times.",
         font_size=20, color=DARK)
add_para(tf, "", font_size=10)
add_para(tf, "In remote sensing, we compare satellite images from two or more dates "
             "to find where the land surface has changed.",
         font_size=18, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Applications:", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Urban expansion — tracking city growth over decades",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Deforestation — monitoring forest loss in near-real-time",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Natural disaster damage — earthquakes, floods, landslides, wildfire burn scars",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Coastal erosion — shoreline retreat over years",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Agricultural monitoring — crop health, harvest timing, drought impact",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Key requirement: images must be comparable (same sensor, similar season, "
             "registered to same grid).",
         font_size=16, bold=True, color=RED)
add_notes(sl,
    "Set the conceptual frame for change detection.\n"
    "- The core idea is simple: compare images from different times.\n"
    "- But doing it well requires careful attention to image comparability.\n"
    "- Images should ideally come from the same sensor (same bands, resolution).\n"
    "- Seasonal effects: comparing summer vs winter shows phenological change, not land cover change.\n"
    "- Atmospheric conditions: clouds, haze affect pixel values.\n"
    "- Registration: images must align spatially (sub-pixel accuracy matters).\n"
    "- Canterbury example: Sentinel-2 or Landsat before and after the 2010-2011 earthquakes.")


# ── Slide 4: Change Detection Workflow (with figure) ─────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Change Detection Workflow")
add_image(sl, os.path.join(FIG_DIR, "L11_change_workflow.png"), 0.8, 1.5, width=11.5)

tf = add_rich_textbox(sl, 0.8, 4.5, 11.5, 2.5)
add_para(tf, "Steps:", font_size=18, bold=True, color=BLUE)
add_para(tf, "1. Acquire pre-event and post-event images (same sensor, registered)",
         font_size=15, color="#555555")
add_para(tf, "2. Compute difference image: post minus pre (or ratio: post / pre)",
         font_size=15, color="#555555")
add_para(tf, "3. Analyse the difference histogram to choose threshold(s)",
         font_size=15, color="#555555")
add_para(tf, "4. Classify pixels as changed or unchanged based on threshold",
         font_size=15, color="#555555")
add_para(tf, "5. Validate the change map against ground truth (accuracy assessment)",
         font_size=15, color="#555555")
add_notes(sl,
    "Walk through the five-step workflow.\n"
    "- Step 1: data acquisition is critical. Same sensor reduces artefacts.\n"
    "- Step 2: differencing is the simplest approach. Ratio is more robust to\n"
    "  illumination differences. Log-ratio is common for SAR data.\n"
    "- Step 3: thresholding is the most subjective step. We will discuss methods.\n"
    "- Step 4: classification produces a binary (or multi-class) change map.\n"
    "- Step 5: validation is essential but often overlooked. Without it, you have\n"
    "  a pretty picture, not a quantitative product.")


# ── Slide 5: Image Differencing ──────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Image Differencing: Post Minus Pre")

add_image(sl, os.path.join(FIG_DIR, "L11_differencing.png"), 0.8, 1.3, width=11.5)

tf = add_rich_textbox(sl, 0.8, 5.5, 11.5, 1.5)
add_para(tf, "Difference = Post - Pre", font_size=18, bold=True, color=BLUE,
         font_name="Consolas")
add_para(tf, "Positive values → reflectance increased  |  "
             "Negative values → reflectance decreased  |  "
             "Near zero → no change",
         font_size=14, color="#555555")
add_notes(sl,
    "The differencing figure shows a synthetic example of earthquake damage.\n"
    "- Pre-image: urban area with bright building blocks.\n"
    "- Post-image: some buildings have collapsed (become darker).\n"
    "  Liquefaction has appeared as bright patches on previously dark ground.\n"
    "- Difference image: blue = decrease (damage), red = increase (liquefaction).\n"
    "- This is the simplest change detection method: just subtract.\n"
    "- Can be done on any single band or on a spectral index (e.g., dNDVI).")


# ── Slide 6: Image Differencing Code ─────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Image Differencing in Python")

code = (
    'import rasterio\n'
    'import numpy as np\n'
    '\n'
    '# Load pre-event and post-event bands\n'
    'with rasterio.open("pre_event_B04.tif") as src:\n'
    '    pre = src.read(1).astype(float)\n'
    '    profile = src.profile\n'
    '\n'
    'with rasterio.open("post_event_B04.tif") as src:\n'
    '    post = src.read(1).astype(float)\n'
    '\n'
    '# Compute difference image\n'
    'diff = post - pre\n'
    '\n'
    '# Compute ratio image (alternative)\n'
    'ratio = np.where(pre != 0, post / pre, 1.0)\n'
    '\n'
    '# Save the difference image\n'
    'profile.update(dtype="float32")\n'
    'with rasterio.open("difference.tif", "w",\n'
    '                    **profile) as dst:\n'
    '    dst.write(diff.astype("float32"), 1)'
)
add_code_textbox(sl, 0.8, 1.4, 5.8, 5.5, code, font_size=12)

tf = add_rich_textbox(sl, 7.2, 1.5, 5.3, 5.5)
add_para(tf, "Two Methods", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Differencing: diff = post - pre", font_size=16, bold=True, color=DARK,
         font_name="Consolas")
add_para(tf, "Simple and intuitive. Values centred at zero.", font_size=14, color="#555555")
add_para(tf, "Best for: optical imagery, single bands.", font_size=14, color="#888888")
add_para(tf, "", font_size=8)
add_para(tf, "Ratio: ratio = post / pre", font_size=16, bold=True, color=DARK,
         font_name="Consolas")
add_para(tf, "Values centred at 1.0. More robust to illumination differences.",
         font_size=14, color="#555555")
add_para(tf, "Best for: SAR imagery, situations with variable lighting.",
         font_size=14, color="#888888")
add_para(tf, "", font_size=10)
add_para(tf, "Can also difference spectral indices:", font_size=16, bold=True, color=TEAL)
add_para(tf, "dNDVI = NDVI_post - NDVI_pre", font_size=15, color=DARK, font_name="Consolas")
add_para(tf, "dNBR = NBR_pre - NBR_post  (fire)", font_size=15, color=DARK, font_name="Consolas")
add_notes(sl,
    "Two fundamental approaches to bi-temporal change detection.\n"
    "- Differencing: subtract pixel values. Output centred at zero.\n"
    "  Positive = brighter in post. Negative = darker in post.\n"
    "- Ratio: divide pixel values. Output centred at 1.0.\n"
    "  >1 = brighter in post. <1 = darker in post.\n"
    "  More robust when overall scene brightness varies (different sun angles).\n"
    "- Differencing spectral indices is very common:\n"
    "  dNDVI for vegetation change, dNBR for burn severity.\n"
    "  Note the sign convention: for fire, we use pre-post so that\n"
    "  positive dNBR = burn severity.")


# ── Slide 7: NDVI-Based Change Detection ────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "NDVI-Based Change Detection")

code = (
    '# Compute NDVI for both dates\n'
    'def compute_ndvi(nir, red):\n'
    '    return (nir - red) / (nir + red + 1e-10)\n'
    '\n'
    'ndvi_pre = compute_ndvi(nir_pre, red_pre)\n'
    'ndvi_post = compute_ndvi(nir_post, red_post)\n'
    '\n'
    '# Difference NDVI\n'
    'dndvi = ndvi_post - ndvi_pre\n'
    '\n'
    '# Classify change\n'
    'vegetation_loss = dndvi < -0.2\n'
    'vegetation_gain = dndvi > 0.2\n'
    'no_change = ~vegetation_loss & ~vegetation_gain\n'
    '\n'
    '# Visualise\n'
    'import matplotlib.pyplot as plt\n'
    'fig, ax = plt.subplots(figsize=(10, 8))\n'
    'im = ax.imshow(dndvi, cmap="RdYlGn",\n'
    '               vmin=-0.5, vmax=0.5)\n'
    'plt.colorbar(im, label="dNDVI")\n'
    'ax.set_title("NDVI Change")\n'
    'plt.savefig("dndvi_map.png", dpi=300)'
)
add_code_textbox(sl, 0.8, 1.4, 6.0, 5.8, code, font_size=12)

tf = add_rich_textbox(sl, 7.4, 1.5, 5.2, 5.5)
add_para(tf, "Why NDVI Differencing?", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "NDVI normalises for illumination differences between dates",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Directly meaningful: vegetation health signal",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Widely used in literature, comparable across studies",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Interpretation of dNDVI:", font_size=18, bold=True, color=TEAL)
add_para(tf, "", font_size=4)
add_para(tf, "dNDVI < -0.2: vegetation loss (damage, clearing)",
         font_size=14, color=RED)
add_para(tf, "dNDVI ~ 0: no significant change",
         font_size=14, color="#555555")
add_para(tf, "dNDVI > 0.2: vegetation gain (regrowth, planting)",
         font_size=14, color="#28a745")
add_para(tf, "", font_size=8)
add_para(tf, "Threshold of 0.2 is a starting point — optimal value depends "
             "on scene and application.",
         font_size=13, color="#888888")
add_notes(sl,
    "NDVI differencing is the most common vegetation change detection method.\n"
    "- Advantages: normalised (0-1 range), physically meaningful, comparable.\n"
    "- The threshold of 0.2 is commonly used but not universal.\n"
    "  For subtle changes, 0.1 may be needed. For dramatic changes, 0.3+ is appropriate.\n"
    "- The cmap='RdYlGn' colormap maps red=loss, green=gain intuitively.\n"
    "- For the Canterbury earthquake: vegetation in liquefaction zones\n"
    "  showed dNDVI drops due to silt covering grass and gardens.\n"
    "- Students will implement this in the lab with synthetic data.")


# ── Slide 8: Thresholding Strategies (with figure) ──────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Thresholding: Separating Change from Noise")
add_image(sl, os.path.join(FIG_DIR, "L11_threshold.png"), 0.8, 1.3, width=11.5)

tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.2)
add_para(tf, "How do we choose the threshold?", font_size=16, bold=True, color=BLUE)
add_para(tf, "Manual inspection  |  "
             "Mean ± 2×SD (statistical)  |  "
             "Otsu's method (automatic)  |  "
             "Receiver Operating Characteristic (ROC) curve (if ground truth available)",
         font_size=13, color="#555555")
add_notes(sl,
    "The histogram shows the distribution of difference values.\n"
    "- The central peak (near zero) is 'no change' pixels.\n"
    "- The tails represent real change.\n"
    "- The threshold lines separate change from no-change.\n\n"
    "Four thresholding strategies:\n"
    "1. Manual: look at the histogram, pick values. Subjective but common.\n"
    "2. Statistical: mean +/- 2*SD. Assumes normal distribution of no-change pixels.\n"
    "3. Otsu's method: automatic, minimises intra-class variance. Works well for bimodal histograms.\n"
    "4. ROC curve: requires ground truth. Find threshold that maximises accuracy.\n"
    "   This is the gold standard but requires reference data.\n\n"
    "Key point: there is no universally correct threshold. It depends on the application\n"
    "and the acceptable trade-off between false positives and false negatives.")


# ── Slide 9: Thresholding Code ───────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Thresholding in Python")

code = (
    '# Method 1: Statistical threshold\n'
    'mean_diff = np.nanmean(diff)\n'
    'std_diff = np.nanstd(diff)\n'
    'lower = mean_diff - 2 * std_diff\n'
    'upper = mean_diff + 2 * std_diff\n'
    '\n'
    '# Classify\n'
    'change_map = np.zeros_like(diff, dtype=int)\n'
    'change_map[diff < lower] = 1  # decrease\n'
    'change_map[diff > upper] = 2  # increase\n'
    '# 0 = no change\n'
    '\n'
    '# Method 2: Otsu\'s method\n'
    'from skimage.filters import threshold_otsu\n'
    'thresh = threshold_otsu(np.abs(diff))\n'
    'binary_change = np.abs(diff) > thresh\n'
    '\n'
    '# Visualise the change map\n'
    'cmap = plt.cm.colors.ListedColormap(\n'
    '    ["#e8f0fe", "#dc3545", "#e67e22"])\n'
    'fig, ax = plt.subplots()\n'
    'ax.imshow(change_map, cmap=cmap)\n'
    'ax.set_title("Change Map")'
)
add_code_textbox(sl, 0.8, 1.4, 6.0, 5.8, code, font_size=12)

tf = add_rich_textbox(sl, 7.4, 1.5, 5.2, 5.5)
add_para(tf, "Threshold Selection", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Statistical (µ ± 2σ):", font_size=16, bold=True, color=TEAL)
add_para(tf, "Assumes no-change pixels are normally distributed. "
             "Change pixels fall in the tails. Simple and widely used.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Otsu’s Method:", font_size=16, bold=True, color=TEAL)
add_para(tf, "Automatic. Finds threshold minimising intra-class variance. "
             "Works best for bimodal histograms.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Multi-class output:", font_size=16, bold=True, color=TEAL)
add_para(tf, "0 = no change, 1 = decrease, 2 = increase. "
             "Use a custom colormap for clear visualisation.",
         font_size=14, color="#555555")
add_notes(sl,
    "Two code approaches for thresholding.\n"
    "- Statistical: simple, interpretable. The 2-sigma rule captures ~95% of no-change.\n"
    "  Anything outside 2-sigma is flagged as change.\n"
    "- Otsu's: from scikit-image. Fully automatic, no parameters to choose.\n"
    "  Works on the absolute value of the difference image.\n"
    "- The three-class output (no change, decrease, increase) is standard.\n"
    "- Custom colormaps make the map immediately interpretable.\n"
    "- Students will try both methods in the lab and compare results.")


# ── Slide 10: Time Series Analysis ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Time Series Analysis: Beyond Two Dates")
add_image(sl, os.path.join(FIG_DIR, "L11_time_series.png"), 0.8, 1.3, width=11.5)

tf = add_rich_textbox(sl, 0.8, 5.5, 11.5, 1.5)
add_para(tf, "Instead of comparing just two images, monitor a pixel over many dates to detect:",
         font_size=16, color=DARK)
add_para(tf, "Trends (gradual change)  |  Seasonality (recurring patterns)  |  "
             "Anomalies (abrupt events)",
         font_size=15, bold=True, color=TEAL)
add_notes(sl,
    "Time series analysis extends change detection beyond two dates.\n"
    "- The figure shows NDVI over 24 months with a clear seasonal cycle.\n"
    "- Year 2, month 3: earthquake causes a sharp NDVI drop (highlighted in red).\n"
    "- The dashed line shows the expected seasonal pattern.\n"
    "- The shaded band shows +/- 1 standard deviation of normal variability.\n"
    "- Points falling outside this band are anomalous.\n\n"
    "Advantages over bi-temporal:\n"
    "- Can distinguish seasonal changes from real events.\n"
    "- Can detect gradual trends (urbanisation, degradation).\n"
    "- Can track recovery after an event.\n"
    "- Requires denser time series (Sentinel-2: 5-day revisit).")


# ── Slide 11: Time Series Code ──────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Time Series Analysis in Python")

code = (
    '# Compute NDVI for each date in a stack\n'
    'import xarray as xr\n'
    '\n'
    'ds = xr.open_dataset("ndvi_timeseries.nc")\n'
    'ndvi_ts = ds["ndvi"]  # (time, y, x)\n'
    '\n'
    '# Extract time series for a pixel\n'
    'pixel_ts = ndvi_ts.sel(\n'
    '    x=172.6, y=-43.5, method="nearest"\n'
    ')\n'
    '\n'
    '# Compute rolling mean (seasonal baseline)\n'
    'baseline = pixel_ts.rolling(\n'
    '    time=12, center=True\n'
    ').mean()\n'
    '\n'
    '# Detect anomalies\n'
    'residuals = pixel_ts - baseline\n'
    'std_resid = residuals.std()\n'
    'anomalies = np.abs(residuals) > 2 * std_resid\n'
    '\n'
    '# Plot\n'
    'fig, ax = plt.subplots(figsize=(12, 4))\n'
    'pixel_ts.plot(ax=ax, label="NDVI")\n'
    'baseline.plot(ax=ax, label="Baseline")\n'
    'ax.legend()'
)
add_code_textbox(sl, 0.8, 1.4, 6.0, 5.8, code, font_size=11)

tf = add_rich_textbox(sl, 7.4, 1.5, 5.2, 5.5)
add_para(tf, "Time Series Concepts", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Baseline: expected seasonal pattern (rolling mean, harmonic fit, or climatology)",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=4)
add_para(tf, "Residuals: observed minus baseline. Should be near zero for normal conditions",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=4)
add_para(tf, "Anomaly: residual exceeding a threshold (e.g., 2 SD). Indicates unusual event",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=4)
add_para(tf, "Trend: long-term direction of the baseline (linear regression over years)",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "xarray makes time series analysis straightforward with .rolling(), "
             ".groupby(), and .resample() methods.",
         font_size=14, bold=True, color=TEAL)
add_notes(sl,
    "Time series code walkthrough.\n"
    "- xarray is ideal for multi-dimensional raster time series.\n"
    "- .sel() extracts a time series for a single pixel.\n"
    "- Rolling mean over 12 months approximates the seasonal baseline.\n"
    "- More sophisticated: harmonic regression (fit sine/cosine to capture seasonality).\n"
    "- Residuals are the key diagnostic: if abs(residual) > 2*SD, flag as anomaly.\n"
    "- In the lab, students will build a 12-month synthetic NDVI series and detect anomalies.\n"
    "- For real applications: Google Earth Engine, Digital Earth Australia, and\n"
    "  Open Data Cube all support time series analysis at scale.")


# ── Slide 12: Accuracy Assessment Introduction ──────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Accuracy Assessment: Why It Matters")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.5)
add_para(tf, "A change map without accuracy assessment is an unverified hypothesis.",
         font_size=22, bold=True, color=RED)
add_para(tf, "", font_size=10)
add_para(tf, "Every classification contains errors. We must quantify them.",
         font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "Ground truth (reference data) sources:", font_size=18, bold=True, color=BLUE)
add_para(tf, "Field survey — GPS points with observed land cover", font_size=16, color="#555555", bullet=True)
add_para(tf, "High-resolution imagery — aerial photos, Google Earth",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Existing databases — LCDB, building footprints, damage reports",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Sampling strategy:", font_size=18, bold=True, color=BLUE)
add_para(tf, "Random sampling — unbiased but may miss rare change class",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Stratified random — sample proportionally from each class (preferred)",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Minimum 50 samples per class for reliable statistics",
         font_size=16, color="#555555", bullet=True)
add_notes(sl,
    "This is the most important slide in the lecture from a scientific rigour perspective.\n"
    "- Without accuracy assessment, a change map is just a colourful picture.\n"
    "- Journals require accuracy metrics for any classification paper.\n"
    "- Ground truth collection is expensive but essential.\n"
    "  For the Canterbury earthquake, EQC damage assessments provide reference data.\n"
    "- Stratified random sampling ensures rare classes (e.g., 'collapsed building') are\n"
    "  adequately represented in the accuracy assessment.\n"
    "- 50 samples per class is a minimum. 100+ is better.\n"
    "- In the lab, students will use synthetic ground truth.")


# ── Slide 13: Confusion Matrix (with figure) ────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "The Confusion Matrix")
add_image(sl, os.path.join(FIG_DIR, "L11_confusion_matrix.png"), 1.5, 1.3, width=10.5)

tf = add_rich_textbox(sl, 0.8, 5.5, 11.5, 1.5)
add_para(tf, "The confusion matrix is the foundation of all accuracy metrics. "
             "It cross-tabulates predicted classes against actual (reference) classes.",
         font_size=15, color=DARK)
add_notes(sl,
    "Walk through the confusion matrix.\n"
    "- Rows = actual class, columns = predicted class.\n"
    "- TN (True Negative): correctly identified no-change. The largest group.\n"
    "- TP (True Positive): correctly identified change. Our target.\n"
    "- FP (False Positive, Type I error): predicted change but actually no-change.\n"
    "  'False alarm' or 'commission error'.\n"
    "- FN (False Negative, Type II error): predicted no-change but actually changed.\n"
    "  'Missed change' or 'omission error'.\n\n"
    "From these four numbers, we derive all accuracy metrics shown at the bottom.\n"
    "- Overall accuracy = (TN + TP) / total = 89%\n"
    "- Producer's accuracy (recall) = TP / (TP + FN) = 83% (of actual changes, how many did we detect?)\n"
    "- User's accuracy (precision) = TP / (TP + FP) = 81% (of predicted changes, how many are real?)\n"
    "- Kappa = 0.755 (accounts for chance agreement)")


# ── Slide 14: Accuracy Metrics ──────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Accuracy Metrics Explained")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Overall Accuracy (OA)", font_size=18, bold=True, color=BLUE)
add_para(tf, "OA = (TP + TN) / Total", font_size=15, color=DARK, font_name="Consolas")
add_para(tf, "Proportion of all pixels classified correctly. "
             "Can be misleading if classes are imbalanced.",
         font_size=13, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Producer’s Accuracy (Recall)", font_size=18, bold=True, color=BLUE)
add_para(tf, "PA = TP / (TP + FN)", font_size=15, color=DARK, font_name="Consolas")
add_para(tf, "Of all actual change pixels, what fraction did we detect? "
             "Measures omission error.",
         font_size=13, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "User’s Accuracy (Precision)", font_size=18, bold=True, color=BLUE)
add_para(tf, "UA = TP / (TP + FP)", font_size=15, color=DARK, font_name="Consolas")
add_para(tf, "Of all predicted change pixels, what fraction is real? "
             "Measures commission error.",
         font_size=13, color="#555555")

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "Kappa Statistic (κ)", font_size=18, bold=True, color=BLUE)
add_para(tf2, "κ = (OA - Pe) / (1 - Pe)", font_size=15, color=DARK, font_name="Consolas")
add_para(tf2, "Accounts for chance agreement. Pe = expected agreement by random.",
         font_size=13, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "κ < 0.2: poor", font_size=14, color=RED)
add_para(tf2, "κ 0.2–0.4: fair", font_size=14, color="#e67e22")
add_para(tf2, "κ 0.4–0.6: moderate", font_size=14, color="#e67e22")
add_para(tf2, "κ 0.6–0.8: substantial", font_size=14, color=TEAL)
add_para(tf2, "κ > 0.8: almost perfect", font_size=14, color="#28a745")
add_para(tf2, "", font_size=8)
add_para(tf2, "Trade-off:", font_size=18, bold=True, color=RED)
add_para(tf2, "Lower threshold → more detections (higher recall) but more false alarms (lower precision).",
         font_size=13, color="#555555")
add_para(tf2, "Higher threshold → fewer false alarms (higher precision) but more missed changes (lower recall).",
         font_size=13, color="#555555")
add_notes(sl,
    "Four key metrics that students must understand and be able to compute.\n"
    "- OA: the headline number, but can be misleading. If 95% of pixels are no-change,\n"
    "  a classifier that predicts 'no change' everywhere gets 95% OA.\n"
    "- Producer's accuracy (recall): the remote sensing community's term.\n"
    "  'How well did we detect real changes?' Low PA = many missed changes.\n"
    "- User's accuracy (precision): 'How trustworthy are our change predictions?'\n"
    "  Low UA = many false alarms.\n"
    "- Kappa: adjusts for chance agreement. A kappa of 0.0 means no better than random.\n"
    "  A kappa of 1.0 means perfect agreement.\n"
    "- The trade-off between PA and UA is fundamental. Different applications\n"
    "  prioritise differently: disaster response wants high recall (don't miss damage),\n"
    "  insurance assessment wants high precision (don't pay false claims).")


# ── Slide 15: Accuracy Assessment Code ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Accuracy Assessment in Python")

code = (
    'from sklearn.metrics import (\n'
    '    confusion_matrix, accuracy_score,\n'
    '    cohen_kappa_score,\n'
    '    classification_report\n'
    ')\n'
    '\n'
    '# Flatten arrays\n'
    'y_true = ground_truth.flatten()\n'
    'y_pred = change_map.flatten()\n'
    '\n'
    '# Confusion matrix\n'
    'cm = confusion_matrix(y_true, y_pred)\n'
    'print(cm)\n'
    '# [[TN, FP],\n'
    '#  [FN, TP]]\n'
    '\n'
    '# Metrics\n'
    'oa = accuracy_score(y_true, y_pred)\n'
    'kappa = cohen_kappa_score(y_true, y_pred)\n'
    'report = classification_report(\n'
    '    y_true, y_pred,\n'
    '    target_names=["No Change", "Change"]\n'
    ')\n'
    '\n'
    'print(f"Overall Accuracy: {oa:.1%}")\n'
    'print(f"Kappa: {kappa:.3f}")\n'
    'print(report)'
)
add_code_textbox(sl, 0.8, 1.4, 6.0, 5.8, code, font_size=12)

tf = add_rich_textbox(sl, 7.4, 1.5, 5.2, 5.5)
add_para(tf, "scikit-learn provides all metrics", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "confusion_matrix() — 2D array of counts", font_size=15, color="#555555", bullet=True)
add_para(tf, "accuracy_score() — overall accuracy", font_size=15, color="#555555", bullet=True)
add_para(tf, "cohen_kappa_score() — kappa statistic", font_size=15, color="#555555", bullet=True)
add_para(tf, "classification_report() — precision, recall, F1 per class",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "classification_report() output:", font_size=16, bold=True, color=TEAL)
add_para(tf, "", font_size=4)
add_para(tf, "Precision = User's Accuracy", font_size=14, color="#555555")
add_para(tf, "Recall = Producer's Accuracy", font_size=14, color="#555555")
add_para(tf, "F1 = harmonic mean of precision and recall", font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Tip: sklearn terminology (precision/recall) maps directly to RS terminology "
             "(user’s/producer’s accuracy).",
         font_size=13, bold=True, color="#888888")
add_notes(sl,
    "scikit-learn provides all the accuracy assessment tools.\n"
    "- confusion_matrix: note the ordering. sklearn puts TN in [0,0] and TP in [1,1].\n"
    "- classification_report is the most informative single function: gives precision,\n"
    "  recall, and F1 for each class.\n"
    "- The mapping between RS and ML terminology:\n"
    "  Precision = User's accuracy (commission)\n"
    "  Recall = Producer's accuracy (omission)\n"
    "  F1 = harmonic mean (balanced measure)\n"
    "- In the lab, students will compute all of these from their synthetic change detection.")


# ── Slide 16: Canterbury Case Study ─────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Case Study: Canterbury Earthquake Damage Detection",
              "2010-2011 Sequence: Darfield (M7.1) and Christchurch (M6.2)")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "The Challenge", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Rapid damage assessment after the February 2011 earthquake required "
             "mapping building collapse and liquefaction across hundreds of km².",
         font_size=15, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Remote Sensing Approach:", font_size=18, bold=True, color=TEAL)
add_para(tf, "Pre-event image: Sentinel-2 / Landsat from mid-2010",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Post-event image: Sentinel-2 / Landsat from March 2011",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Differencing: NIR band and NDVI change",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Thresholding: statistical method (µ ± 2σ)",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Validation: EQC damage inspection records",
         font_size=15, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "What Change Detection Reveals", font_size=20, bold=True, color=BLUE)
add_para(tf2, "", font_size=4)
add_para(tf2, "Collapsed buildings — spectral signature changes from 'built surface' "
              "to 'rubble' (NIR decrease, roughness change)",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "Liquefaction zones — silt ejection creates bright patches on dark surfaces "
              "(visible and NIR increase on roads/grass)",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "Vegetation damage — NDVI decrease in parks and gardens "
              "covered by liquefaction silt",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Limitations:", font_size=16, bold=True, color=RED)
add_para(tf2, "10–30 m resolution too coarse for individual buildings. "
              "Damage invisible from above (e.g., foundation failure). "
              "Cloud cover delays acquisition.",
         font_size=13, color="#888888")
add_notes(sl,
    "Canterbury earthquake case study — emotionally and scientifically relevant.\n"
    "- February 2011 earthquake caused widespread building collapse in the CBD\n"
    "  and liquefaction in eastern suburbs.\n"
    "- Remote sensing provided rapid wide-area damage assessment.\n"
    "- NIR band is particularly useful: built surfaces and vegetation have\n"
    "  different NIR responses. Rubble has intermediate values.\n"
    "- Liquefaction creates uniquely bright patches on otherwise dark surfaces.\n"
    "- Limitations are important to discuss honestly:\n"
    "  Resolution: 10-30m pixels mix damaged and undamaged buildings.\n"
    "  Viewing angle: rooftops may look intact from above even when walls have collapsed.\n"
    "  Timing: cloud cover can prevent acquisition for days after the event.\n"
    "- In the lab, students simulate this scenario with synthetic data.")


# ── Slide 17: Complete Workflow Code ─────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Putting It All Together: Full Change Detection Pipeline")

code = (
    '# Full change detection workflow\n'
    'import numpy as np\n'
    'import rasterio\n'
    'from sklearn.metrics import (\n'
    '    confusion_matrix, cohen_kappa_score\n'
    ')\n'
    '\n'
    '# 1. Load images\n'
    'pre = load_band("pre_nir.tif")\n'
    'post = load_band("post_nir.tif")\n'
    '\n'
    '# 2. Compute difference\n'
    'diff = post - pre\n'
    '\n'
    '# 3. Threshold (mean +/- 2*SD)\n'
    'mu, sigma = diff.mean(), diff.std()\n'
    'change_map = np.zeros_like(diff, int)\n'
    'change_map[diff < mu - 2*sigma] = 1\n'
    'change_map[diff > mu + 2*sigma] = 2\n'
    '\n'
    '# 4. Accuracy assessment\n'
    'truth = load_band("ground_truth.tif")\n'
    'cm = confusion_matrix(\n'
    '    truth.flat, change_map.flat)\n'
    'kappa = cohen_kappa_score(\n'
    '    truth.flat, change_map.flat)\n'
    'print(f"Kappa: {kappa:.3f}")\n'
    '\n'
    '# 5. Save change map\n'
    'save_raster("change_map.tif", change_map)'
)
add_code_textbox(sl, 0.8, 1.4, 6.0, 5.8, code, font_size=11)

tf = add_rich_textbox(sl, 7.4, 1.5, 5.2, 5.5)
add_para(tf, "Pipeline Summary", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "1. Load — pre and post images (same band/index)", font_size=16, color="#555555")
add_para(tf, "2. Difference — subtract or compute ratio", font_size=16, color="#555555")
add_para(tf, "3. Threshold — classify into change classes", font_size=16, color="#555555")
add_para(tf, "4. Validate — compare against ground truth", font_size=16, color="#555555")
add_para(tf, "5. Export — save as GeoTIFF for GIS use", font_size=16, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "~25 lines of Python for a complete, validated change detection.",
         font_size=16, bold=True, color=TEAL)
add_para(tf, "", font_size=8)
add_para(tf, "In the lab, you will implement this pipeline with synthetic "
             "Canterbury earthquake data.",
         font_size=15, bold=True, color=RED)
add_notes(sl,
    "The complete pipeline in 25 lines.\n"
    "- Emphasise that the conceptual workflow (5 steps) maps directly to code.\n"
    "- Each step is 3-5 lines of Python.\n"
    "- The load_band() and save_raster() are wrapper functions students write in the lab.\n"
    "- This is a template they can adapt for any change detection application.\n"
    "- In the lab, they will use synthetic data to avoid download/preprocessing complexities.")


# ── Slide 18: Common Pitfalls ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Common Pitfalls in Change Detection")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.8, 5.5)
add_para(tf, "Seasonal Confusion", font_size=18, bold=True, color=RED)
add_para(tf, "Comparing summer to winter: phenological change is not land cover change. "
             "Solution: use anniversary dates or same season.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Registration Errors", font_size=18, bold=True, color=RED)
add_para(tf, "Sub-pixel misalignment creates false edges in the difference image. "
             "Solution: use analysis-ready data (ARD) or co-register carefully.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Atmospheric Effects", font_size=18, bold=True, color=RED)
add_para(tf, "Haze, clouds, shadows change pixel values. "
             "Solution: use surface reflectance products, apply cloud masks.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Class Imbalance", font_size=18, bold=True, color=RED)
add_para(tf, "Change pixels often <5% of the image. Overall accuracy is misleading. "
             "Solution: report per-class metrics and kappa.",
         font_size=14, color="#555555")

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "Quality Checklist", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_para(tf2, "Same sensor and bands for both dates?", font_size=15, color="#555555")
add_para(tf2, "Same or similar season (within 2 months)?", font_size=15, color="#555555")
add_para(tf2, "Cloud-free and shadow-free in the analysis area?", font_size=15, color="#555555")
add_para(tf2, "Images co-registered (pixel-aligned)?", font_size=15, color="#555555")
add_para(tf2, "Surface reflectance (not TOA radiance)?", font_size=15, color="#555555")
add_para(tf2, "Accuracy assessed with independent reference data?", font_size=15, color="#555555")
add_para(tf2, "Per-class metrics reported (not just OA)?", font_size=15, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "If any answer is 'no', your results may be unreliable.",
         font_size=15, bold=True, color=RED)
add_notes(sl,
    "Critical pitfalls that students must avoid.\n"
    "- Seasonal confusion: the number one mistake in change detection.\n"
    "  Example: a student compares January (green grass) to July (brown grass)\n"
    "  and concludes 'vegetation loss'. It is just phenology.\n"
    "- Registration: Sentinel-2 and Landsat ARD products are usually well-registered.\n"
    "  But mixing sensors or using uncorrected data can cause false edges.\n"
    "- Atmospheric: surface reflectance products handle this, but students must\n"
    "  verify they are using the right product level.\n"
    "- Class imbalance: the most common statistical pitfall. With 95% no-change,\n"
    "  a 'no change everywhere' classifier gets 95% OA. Kappa and per-class metrics\n"
    "  are essential to report.")


# ── Slide 19: Summary ───────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "KEY CONCEPTS", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Today’s Takeaways", font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 3.5)
add_para(tf, "1.  Change detection compares images from different dates to identify "
             "where the land surface has changed",
         font_size=20, color=DARK)
add_para(tf, "2.  Image differencing (post – pre) and ratio (post / pre) are the two "
             "fundamental methods",
         font_size=20, color=DARK)
add_para(tf, "3.  Thresholding separates real change from noise — choice of threshold "
             "is critical and application-dependent",
         font_size=20, color=DARK)
add_para(tf, "4.  Accuracy assessment (confusion matrix, kappa, producer’s/user’s accuracy) "
             "is mandatory for any change map",
         font_size=20, color=DARK)
add_para(tf, "5.  Time series analysis extends change detection to detect trends and anomalies "
             "over many dates",
         font_size=20, color=DARK)

tf2 = add_rich_textbox(sl, 0.8, 6.0, 11.5, 1.2)
add_para(tf2, "Next lecture: Earth Observation Workflows — large-scale processing with tiling, "
              "dask, mosaicking, and building end-to-end EO pipelines.",
         font_size=16, color="#555555")
add_notes(sl,
    "Five takeaways matching the lecture content.\n"
    "1. The 'what' and 'why' of change detection.\n"
    "2. Two methods: differencing and ratio.\n"
    "3. Thresholding: the subjective step that needs careful thought.\n"
    "4. Accuracy assessment: non-negotiable for scientific work.\n"
    "5. Time series: the more advanced approach for dense image stacks.\n\n"
    "Preview L12: scaling up to process large areas with tiling, dask parallelism,\n"
    "mosaicking across tiles, and building complete EO pipelines.")


# ── Slide 20: Lab Preview ───────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.0, 11.5, 0.6, "LAB 11 PREVIEW", font_size=20, bold=True,
            color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0,
            "Change Detection",
            font_size=32, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)

tf = add_rich_textbox(sl, 2.0, 3.5, 9.0, 3.5)
add_para(tf, "Create synthetic pre/post earthquake raster data",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Compute difference image and visualise change",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Apply statistical and Otsu thresholding methods",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Generate classified change map (no change / decrease / increase)",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Build confusion matrix and compute accuracy metrics",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Analyse 12-month synthetic NDVI time series for anomalies",
         font_size=18, color=TEAL, bullet=True)

add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "Open the Jupyter notebook: Lab11_Change_Detection.ipynb",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Lab preview: everything from the lecture implemented hands-on.\n"
    "- Synthetic data means no downloads or network dependencies.\n"
    "- Students simulate an urban area before and after an earthquake.\n"
    "- They compute difference images, apply thresholds, and generate change maps.\n"
    "- They build confusion matrices against synthetic ground truth.\n"
    "- Final exercise: 12-month NDVI time series with an anomalous month.\n"
    "- Remind students to open the notebook and follow the instructions.")


# ── Save the presentation ────────────────────────────────────────────────
pptx_path = os.path.join(SCRIPT_DIR, "L11_Change_Detection.pptx")
prs.save(pptx_path)
print(f"Saved: {pptx_path} ({len(prs.slides)} slides)")
print("Done.")
