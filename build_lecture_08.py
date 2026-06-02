"""
Build Lecture 08: Raster Analysis

Generates:
  - Figures as PNG in Lectures/figures/L08_*.png
  - PowerPoint: Lectures/Lecture08_RasterAnalysis.pptx (20 slides)
  - Lecture notes: Lectures/notes/Lecture08_Notes.docx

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

def fig_map_algebra_types():
    """4-panel: local, focal, zonal, global map algebra operations."""
    fig, axes = plt.subplots(2, 2, figsize=(10, 9))

    np.random.seed(42)

    # --- Local operation (cell-by-cell) ---
    ax = axes[0, 0]
    grid_a = np.array([[2, 4, 1], [3, 5, 2], [1, 3, 4]])
    grid_b = np.array([[1, 2, 3], [2, 1, 2], [3, 2, 1]])
    grid_c = grid_a + grid_b

    for col_idx, (grid, label, x_off) in enumerate([
        (grid_a, "A", 0), (grid_b, "B", 3.8), (grid_c, "A + B", 7.6)
    ]):
        for i in range(3):
            for j in range(3):
                color = plt.cm.YlOrRd(grid[i, j] / 10.0)
                rect = mpatches.Rectangle((x_off + j, 2 - i), 1, 1, facecolor=color,
                                          edgecolor="black", linewidth=1)
                ax.add_patch(rect)
                ax.text(x_off + j + 0.5, 2.5 - i, str(grid[i, j]),
                        ha="center", va="center", fontsize=10, fontweight="bold")
        ax.text(x_off + 1.5, -0.3, label, ha="center", fontsize=11, fontweight="bold", color=BLUE)

    ax.text(3.4, 1.5, "+", ha="center", va="center", fontsize=20, fontweight="bold", color=RED)
    ax.text(7.2, 1.5, "=", ha="center", va="center", fontsize=20, fontweight="bold", color=RED)
    ax.set_xlim(-0.3, 11)
    ax.set_ylim(-0.8, 3.3)
    ax.set_aspect("equal")
    ax.axis("off")
    ax.set_title("Local: Cell-by-Cell Arithmetic", fontsize=13, fontweight="bold", color=BLUE, pad=8)

    # --- Focal operation (moving window) ---
    ax = axes[0, 1]
    grid_f = np.array([[4, 2, 7, 1, 3],
                       [5, 8, 3, 6, 2],
                       [1, 4, 9, 2, 5],
                       [3, 6, 1, 7, 4],
                       [2, 5, 3, 8, 1]])
    for i in range(5):
        for j in range(5):
            color = plt.cm.Blues(grid_f[i, j] / 10.0)
            rect = mpatches.Rectangle((j, 4 - i), 1, 1, facecolor=color,
                                      edgecolor="black", linewidth=0.8)
            ax.add_patch(rect)
            ax.text(j + 0.5, 4.5 - i, str(grid_f[i, j]),
                    ha="center", va="center", fontsize=9)
    # Highlight 3x3 window around center cell (2,2)
    window = mpatches.Rectangle((1, 2), 3, 3, facecolor="none",
                                edgecolor=RED, linewidth=3, linestyle="--")
    ax.add_patch(window)
    ax.annotate("3×3 window\nmean = 4.7", xy=(2.5, 3.5), xytext=(5.8, 4.0),
                fontsize=10, fontweight="bold", color=RED,
                arrowprops=dict(arrowstyle="->", color=RED, lw=2))
    ax.set_xlim(-0.3, 8)
    ax.set_ylim(-0.5, 5.5)
    ax.set_aspect("equal")
    ax.axis("off")
    ax.set_title("Focal: Moving Window (Neighbourhood)", fontsize=13, fontweight="bold", color=BLUE, pad=8)

    # --- Zonal operation (statistics by region) ---
    ax = axes[1, 0]
    zones = np.array([[1, 1, 1, 2, 2],
                      [1, 1, 2, 2, 2],
                      [1, 3, 3, 2, 2],
                      [3, 3, 3, 3, 2],
                      [3, 3, 3, 3, 3]])
    values = np.array([[10, 15, 12, 8, 6],
                       [14, 11, 9, 7, 5],
                       [13, 20, 18, 10, 8],
                       [22, 19, 17, 15, 9],
                       [25, 21, 16, 14, 11]])
    zone_colors = {1: "#66c2a5", 2: "#fc8d62", 3: "#8da0cb"}
    for i in range(5):
        for j in range(5):
            rect = mpatches.Rectangle((j, 4 - i), 1, 1, facecolor=zone_colors[zones[i, j]],
                                      edgecolor="black", linewidth=0.8, alpha=0.6)
            ax.add_patch(rect)
            ax.text(j + 0.5, 4.5 - i, str(values[i, j]),
                    ha="center", va="center", fontsize=9)
    # Legend
    for z, (clr, lbl) in enumerate([(zone_colors[1], "Zone 1: mean=12.5"),
                                     (zone_colors[2], "Zone 2: mean=7.8"),
                                     (zone_colors[3], "Zone 3: mean=17.8")], 1):
        ax.add_patch(mpatches.Rectangle((5.5, 4.5 - z * 0.8), 0.5, 0.5,
                                        facecolor=clr, edgecolor="black", linewidth=0.8, alpha=0.6))
        ax.text(6.2, 4.75 - z * 0.8, lbl, fontsize=9, va="center", color="#333333")
    ax.set_xlim(-0.3, 9.5)
    ax.set_ylim(-0.5, 5.5)
    ax.set_aspect("equal")
    ax.axis("off")
    ax.set_title("Zonal: Statistics by Region", fontsize=13, fontweight="bold", color=BLUE, pad=8)

    # --- Global operation (whole raster) ---
    ax = axes[1, 1]
    grid_g = np.array([[5, 5, 5, 5, 5],
                       [5, 5, 5, 5, 5],
                       [5, 5, 0, 5, 5],
                       [5, 5, 5, 5, 5],
                       [5, 5, 5, 5, 5]])
    # Distance from center (2,2)
    dist_grid = np.zeros((5, 5))
    for i in range(5):
        for j in range(5):
            dist_grid[i, j] = np.sqrt((i - 2)**2 + (j - 2)**2)

    for i in range(5):
        for j in range(5):
            color = plt.cm.RdYlGn_r(dist_grid[i, j] / 3.5)
            rect = mpatches.Rectangle((j, 4 - i), 1, 1, facecolor=color,
                                      edgecolor="black", linewidth=0.8)
            ax.add_patch(rect)
            ax.text(j + 0.5, 4.5 - i, f"{dist_grid[i, j]:.1f}",
                    ha="center", va="center", fontsize=9)
    # Mark source
    ax.add_patch(mpatches.Rectangle((2, 2), 1, 1, facecolor="none",
                                    edgecolor=TEAL, linewidth=3))
    ax.text(2.5, 2.5, "SRC", ha="center", va="center", fontsize=10,
            fontweight="bold", color=TEAL)
    ax.text(5.5, 4.0, "Distance from\nsource cell", fontsize=10, fontweight="bold",
            color="#555555")
    ax.set_xlim(-0.3, 8.5)
    ax.set_ylim(-0.5, 5.5)
    ax.set_aspect("equal")
    ax.axis("off")
    ax.set_title("Global: Whole-Raster Operation", fontsize=13, fontweight="bold", color=BLUE, pad=8)

    fig.suptitle("Map Algebra — Four Types of Raster Operations", fontsize=16,
                 fontweight="bold", color=BLUE, y=1.0)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L08_map_algebra_types.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_slope_aspect():
    """DEM -> slope -> aspect: 3-panel synthetic terrain products."""
    np.random.seed(21)
    x = np.linspace(0, 4 * np.pi, 100)
    y = np.linspace(0, 4 * np.pi, 100)
    X, Y = np.meshgrid(x, y)
    DEM = (np.sin(X * 0.5) * np.cos(Y * 0.4) * 30 +
           np.sin(X * 0.2 + Y * 0.3) * 20 + 100)
    # Add some gaussian bumps
    for cx, cy, h in [(40, 60, 50), (70, 30, 40), (20, 80, 35)]:
        DEM += h * np.exp(-((np.arange(100) - cx)[np.newaxis, :]**2 +
                            (np.arange(100) - cy)[:, np.newaxis]**2) / 400)

    # Compute slope and aspect
    dy, dx = np.gradient(DEM, 1.0)
    slope = np.degrees(np.arctan(np.sqrt(dx**2 + dy**2)))
    aspect = np.degrees(np.arctan2(-dx, dy))
    aspect[aspect < 0] += 360

    fig, axes = plt.subplots(1, 3, figsize=(12, 4))

    im0 = axes[0].imshow(DEM, cmap="terrain", aspect="equal")
    axes[0].set_title("Elevation (DEM)", fontsize=13, fontweight="bold", color=BLUE)
    plt.colorbar(im0, ax=axes[0], shrink=0.7, label="metres")

    im1 = axes[1].imshow(slope, cmap="Oranges", aspect="equal")
    axes[1].set_title("Slope (degrees)", fontsize=13, fontweight="bold", color=BLUE)
    plt.colorbar(im1, ax=axes[1], shrink=0.7, label="degrees")

    im2 = axes[2].imshow(aspect, cmap="hsv", aspect="equal", vmin=0, vmax=360)
    axes[2].set_title("Aspect (direction)", fontsize=13, fontweight="bold", color=BLUE)
    plt.colorbar(im2, ax=axes[2], shrink=0.7, label="degrees from N")

    for ax in axes:
        ax.set_xticks([])
        ax.set_yticks([])

    # Arrows between panels
    fig.text(0.355, 0.5, "→", fontsize=30, ha="center", va="center", fontweight="bold", color=RED)
    fig.text(0.645, 0.5, "→", fontsize=30, ha="center", va="center", fontweight="bold", color=RED)

    fig.suptitle("Terrain Products Derived from DEM", fontsize=15, fontweight="bold",
                 color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L08_slope_aspect.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_raster_vector():
    """Raster-vector interaction: crop, mask, extract values at points."""
    fig, axes = plt.subplots(1, 3, figsize=(12, 4))
    np.random.seed(15)

    # Create synthetic raster
    x = np.linspace(0, 10, 80)
    y = np.linspace(0, 10, 80)
    X, Y = np.meshgrid(x, y)
    raster = np.sin(X * 0.5) * np.cos(Y * 0.3) * 20 + 50

    # --- Panel 1: Crop ---
    ax = axes[0]
    ax.imshow(raster, extent=[0, 10, 0, 10], cmap="terrain", alpha=0.4, origin="lower")
    # Draw crop rectangle
    crop_rect = mpatches.Rectangle((2, 3), 5, 4, facecolor="none",
                                   edgecolor=RED, linewidth=3, linestyle="--")
    ax.add_patch(crop_rect)
    # Show cropped portion
    ax.imshow(raster[24:56, 16:56], extent=[2, 7, 3, 7], cmap="terrain", origin="lower")
    ax.set_title("Crop", fontsize=13, fontweight="bold", color=BLUE)
    ax.text(4.5, 1.5, "Clip raster to\nbounding box", ha="center", fontsize=10, color="#555555")
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.set_aspect("equal")
    ax.set_xticks([])
    ax.set_yticks([])

    # --- Panel 2: Mask ---
    ax = axes[1]
    ax.imshow(raster, extent=[0, 10, 0, 10], cmap="terrain", alpha=0.3, origin="lower")
    # Create polygon mask (irregular shape)
    from matplotlib.patches import Polygon as MplPoly
    poly_verts = [(2, 2), (5, 1), (8, 3), (7, 7), (4, 8), (1, 5)]
    poly = MplPoly(poly_verts, facecolor=TEAL, alpha=0.3, edgecolor=TEAL, linewidth=2.5)
    ax.add_patch(poly)
    # Simulate masked raster inside polygon
    from matplotlib.path import Path
    path = Path(poly_verts)
    mask = np.zeros_like(raster, dtype=bool)
    for i in range(80):
        for j in range(80):
            if path.contains_point((x[j], y[i])):
                mask[i, j] = True
    masked_raster = np.where(mask, raster, np.nan)
    ax.imshow(masked_raster, extent=[0, 10, 0, 10], cmap="terrain", origin="lower")
    ax.set_title("Mask", fontsize=13, fontweight="bold", color=BLUE)
    ax.text(5, -0.8, "Clip raster to\nirregular polygon", ha="center", fontsize=10, color="#555555")
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.set_aspect("equal")
    ax.set_xticks([])
    ax.set_yticks([])

    # --- Panel 3: Extract values at points ---
    ax = axes[2]
    ax.imshow(raster, extent=[0, 10, 0, 10], cmap="terrain", origin="lower")
    points_x = [2, 4.5, 7, 3, 8, 5.5]
    points_y = [3, 7, 5, 6, 2, 4]
    ax.scatter(points_x, points_y, c=RED, s=120, zorder=5, edgecolors="black", linewidths=1.5)
    # Label each point with its extracted value
    for px, py in zip(points_x, points_y):
        j = int(px / 10 * 79)
        i = int(py / 10 * 79)
        val = raster[i, j]
        ax.annotate(f"{val:.0f}", xy=(px, py), xytext=(px + 0.4, py + 0.5),
                    fontsize=9, fontweight="bold", color=WHITE,
                    bbox=dict(boxstyle="round,pad=0.2", facecolor=RED, alpha=0.8),
                    arrowprops=dict(arrowstyle="->", color=RED, lw=1.5))
    ax.set_title("Extract at Points", fontsize=13, fontweight="bold", color=BLUE)
    ax.text(5, -0.8, "Sample raster values\nat point locations", ha="center", fontsize=10, color="#555555")
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.set_aspect("equal")
    ax.set_xticks([])
    ax.set_yticks([])

    fig.suptitle("Raster-Vector Interaction", fontsize=15, fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L08_raster_vector.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_resampling():
    """2-panel: nearest neighbor vs bilinear resampling."""
    np.random.seed(8)
    # Original high-res raster
    x_hr = np.linspace(0, 4 * np.pi, 40)
    y_hr = np.linspace(0, 4 * np.pi, 40)
    X_hr, Y_hr = np.meshgrid(x_hr, y_hr)
    original = np.sin(X_hr) * np.cos(Y_hr) * 30 + 50

    # Downsample to low res
    low_res = original[::5, ::5]  # 8x8

    fig, axes = plt.subplots(1, 3, figsize=(12, 4))

    # Original
    axes[0].imshow(original, cmap="viridis", aspect="equal", interpolation="none")
    axes[0].set_title("Original (40 x 40)", fontsize=13, fontweight="bold", color=BLUE)
    axes[0].set_xticks([])
    axes[0].set_yticks([])

    # Nearest neighbour resampling back to 40x40
    from scipy.ndimage import zoom
    nn_resample = zoom(low_res, 5, order=0)  # order=0 = nearest
    axes[1].imshow(nn_resample, cmap="viridis", aspect="equal", interpolation="none")
    axes[1].set_title("Nearest Neighbour", fontsize=13, fontweight="bold", color=BLUE)
    axes[1].text(20, 43, "Blocky — preserves\noriginal values", ha="center", fontsize=10, color="#555555")
    axes[1].set_xticks([])
    axes[1].set_yticks([])

    # Bilinear resampling back to 40x40
    bl_resample = zoom(low_res, 5, order=1)  # order=1 = bilinear
    axes[2].imshow(bl_resample, cmap="viridis", aspect="equal", interpolation="none")
    axes[2].set_title("Bilinear Interpolation", fontsize=13, fontweight="bold", color=BLUE)
    axes[2].text(20, 43, "Smooth — creates\nnew interpolated values", ha="center", fontsize=10, color="#555555")
    axes[2].set_xticks([])
    axes[2].set_yticks([])

    fig.suptitle("Resampling Methods — Changing Raster Resolution", fontsize=15,
                 fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L08_resampling.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


print("Generating figures...")
fig_map_algebra_types()
print("  L08_map_algebra_types.png")
fig_slope_aspect()
print("  L08_slope_aspect.png")
fig_raster_vector()
print("  L08_raster_vector.png")
fig_resampling()
print("  L08_resampling.png")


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
add_textbox(sl, 0.8, 3.5, 11.5, 1.0, "LECTURE 8", font_size=36, bold=True, color=WHITE)
add_textbox(sl, 0.8, 4.5, 11.5, 0.8, "Raster Analysis",
            font_size=24, color=TEAL)
add_textbox(sl, 0.8, 6.2, 11.5, 0.5, "University of Canterbury  |  Te Whare Wānanga o Waitaha",
            font_size=14, color="#667788")
add_notes(sl,
    "Welcome to Lecture 8 — Raster Analysis.\n"
    "- This is Week 4; we shift focus from vector to raster data.\n"
    "- Rasters represent continuous phenomena: elevation, temperature, rainfall.\n"
    "- Today we learn to read, manipulate, and derive products from rasters.\n"
    "- Core toolkit: rioxarray, NumPy, and matplotlib.")


# ── Slide 2: Opening ────────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Think About It", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.2, 11.5, 1.5,
            "\"Rasters are the language of continuous phenomena.\"",
            font_size=32, bold=True, color=BLUE, alignment=PP_ALIGN.LEFT)
tf = add_rich_textbox(sl, 0.8, 3.5, 11.5, 3.5)
add_para(tf, "Elevation changes smoothly across the landscape", font_size=20, color="#555555", bullet=True)
add_para(tf, "Temperature varies continuously, not in sharp boundaries", font_size=20, color="#555555", bullet=True)
add_para(tf, "Rainfall does not stop at a property line", font_size=20, color="#555555", bullet=True)
add_para(tf, "Satellite imagery captures every square metre", font_size=20, color="#555555", bullet=True)
add_para(tf, "", font_size=12)
add_para(tf, "Raster grids let us model, measure, and analyse these fields computationally.", font_size=18, bold=True, color=BLUE)
add_notes(sl,
    "Motivate why rasters matter for engineering.\n"
    "- ASK: name something that varies continuously over a landscape.\n"
    "- Unlike vector features with hard boundaries, rasters capture smooth variation.\n"
    "- Every cell holds a value — elevation, temperature, spectral reflectance.\n"
    "- This is the mathematical foundation for terrain analysis and flood modelling.")


# ── Slide 3: Raster Properties ─────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Raster Properties", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Resolution — cell size (e.g. 1 m, 10 m, 30 m) determines detail", font_size=18, color="#555555", bullet=True)
add_para(tf, "Extent — geographic bounding box (xmin, ymin, xmax, ymax)", font_size=18, color="#555555", bullet=True)
add_para(tf, "CRS — coordinate reference system (must match other layers!)", font_size=18, color="#555555", bullet=True)
add_para(tf, "Bands — number of data layers (DEM = 1 band, RGB imagery = 3 bands)", font_size=18, color="#555555", bullet=True)
add_para(tf, "NoData — sentinel value for missing/invalid cells (e.g. -9999, NaN)", font_size=18, color="#555555", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "Data type — int8, int16, float32 — affects precision and file size", font_size=18, color="#555555", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "Always inspect these properties before analysis: raster.rio.crs, raster.rio.resolution()", font_size=16, bold=True, color=BLUE)
add_notes(sl,
    "Walk through each property systematically.\n"
    "- Resolution: smaller cell = more detail but bigger files. LINZ 1m DEM vs SRTM 30m.\n"
    "- Extent: the geographic footprint of the raster.\n"
    "- CRS: must match other data — common error source.\n"
    "- Bands: DEM has 1, satellite imagery has 3+ (R,G,B,NIR).\n"
    "- NoData: cells with no measurement. Must be handled or they corrupt analysis.")


# ── Slide 4: Reading rasters ───────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Reading Rasters in Python", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "import rioxarray", font_size=18, bold=True, color=DARK)
add_para(tf, "dem = rioxarray.open_rasterio('canterbury_dem.tif')", font_size=18, bold=False, color=DARK)
add_para(tf, "", font_size=10)
add_para(tf, "Key attributes:", font_size=18, bold=True, color=BLUE)
add_para(tf, "dem.shape          # (bands, rows, cols)", font_size=16, color="#555555", bullet=True)
add_para(tf, "dem.rio.crs        # coordinate reference system", font_size=16, color="#555555", bullet=True)
add_para(tf, "dem.rio.resolution()  # (x_res, y_res) in CRS units", font_size=16, color="#555555", bullet=True)
add_para(tf, "dem.rio.bounds()   # (left, bottom, right, top)", font_size=16, color="#555555", bullet=True)
add_para(tf, "dem.rio.nodata     # NoData sentinel value", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "Rioxarray wraps xarray + rasterio — gives you labelled arrays with CRS awareness.", font_size=16, bold=True, color=TEAL)
add_notes(sl,
    "Live-code this in the demo if time allows.\n"
    "- rioxarray.open_rasterio() returns an xarray DataArray.\n"
    "- The .rio accessor gives raster-specific methods.\n"
    "- Key: always check CRS and NoData before doing any analysis.\n"
    "- Shape: (bands, rows, cols) — DEM has 1 band, so shape is (1, nrow, ncol).")


# ── Slide 5: Map Algebra Framework (figure) ────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Map Algebra — Four Types of Operations", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L08_map_algebra_types.png"), 1.5, 1.0, width=10)
add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "Map algebra is the mathematical framework for raster computation — invented by Dana Tomlin (1983).",
            font_size=14, color="#666666")
add_notes(sl,
    "Walk through all four quadrants of the figure.\n"
    "- Local: each output cell depends only on the same cell in the input(s). Example: A + B.\n"
    "- Focal: each output cell depends on a neighbourhood (window). Example: slope, smoothing.\n"
    "- Zonal: output depends on groups of cells (zones). Example: mean elevation per catchment.\n"
    "- Global: output depends on the entire raster. Example: distance surface.\n"
    "- Dana Tomlin formalised this in 1983 — still the foundation of raster GIS.")


# ── Slide 6: Local Operations ──────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Local Operations — Cell-by-Cell", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Each output cell = function of input cell(s) at the same position", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "Arithmetic:", font_size=18, bold=True, color=TEAL)
add_para(tf, "ndvi = (nir - red) / (nir + red)    # vegetation index", font_size=16, color="#555555", bullet=True)
add_para(tf, "flood_depth = water_level - dem      # depth map", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Reclassify:", font_size=18, bold=True, color=TEAL)
add_para(tf, "slope_class = xr.where(slope > 15, 'steep', 'gentle')", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Mask:", font_size=18, bold=True, color=TEAL)
add_para(tf, "masked = dem.where(dem > 0)          # remove ocean cells", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "In NumPy/xarray, these are just array operations — fast and vectorised.", font_size=16, bold=True, color=BLUE)
add_notes(sl,
    "Local operations are the simplest and most common.\n"
    "- Arithmetic: add, subtract, multiply, divide rasters cell by cell.\n"
    "- Reclassify: convert continuous values to categories (e.g. slope classes).\n"
    "- Mask: set cells to NoData based on a condition.\n"
    "- In Python, these are just NumPy array operations — no special GIS functions needed.\n"
    "- NDVI example connects to remote sensing; flood_depth connects to Lab 3.")


# ── Slide 7: Focal Operations — Slope, Aspect, Hillshade (figure) ─────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Focal Operations — Terrain Products", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L08_slope_aspect.png"), 1.0, 1.0, width=11)
tf = add_rich_textbox(sl, 0.8, 5.5, 11.5, 1.8)
add_para(tf, "Slope and aspect use a 3x3 moving window on the DEM", font_size=16, color=DARK)
add_para(tf, "Hillshade combines slope + aspect + sun angle to simulate illumination", font_size=16, color="#555555")
add_notes(sl,
    "Focal operations use a moving window — typically 3x3.\n"
    "- Slope: rate of elevation change (steepness). Units: degrees or percent.\n"
    "- Aspect: direction the slope faces (0-360 degrees, clockwise from north).\n"
    "- Hillshade: simulated lighting — great for visualisation, uses slope + aspect + sun angle.\n"
    "- These are the most common DEM-derived products in civil engineering.\n"
    "- Demo will show hillshade rendering interactively.")


# ── Slide 8: Zonal Operations ──────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Zonal Operations — Statistics by Region", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Summarise raster values within defined zones (regions)", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "Common zonal statistics:", font_size=18, bold=True, color=TEAL)
add_para(tf, "Mean elevation per catchment", font_size=16, color="#555555", bullet=True)
add_para(tf, "Maximum slope per land parcel", font_size=16, color="#555555", bullet=True)
add_para(tf, "Total rainfall per district", font_size=16, color="#555555", bullet=True)
add_para(tf, "Area of each land cover class within a region", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Implementation:", font_size=18, bold=True, color=TEAL)
add_para(tf, "Zones can be another raster (land use classes) or vector polygons", font_size=16, color="#555555", bullet=True)
add_para(tf, "In Python: use rasterstats.zonal_stats() or manual masking + NumPy", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Zonal statistics bridge raster analysis and vector reporting.", font_size=16, bold=True, color=BLUE)
add_notes(sl,
    "Zonal operations aggregate raster values within zones.\n"
    "- Zones can come from a raster (land use classes) or vector polygons (catchments, parcels).\n"
    "- Most common: mean, min, max, sum, count, std within each zone.\n"
    "- Practical example: mean slope per building footprint for stability assessment.\n"
    "- rasterstats is the go-to Python package, but you can also mask + use NumPy.")


# ── Slide 9: Global Operations ─────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Global Operations — Whole-Raster Computation", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Every cell in the output depends on the entire input raster", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "Distance surfaces:", font_size=18, bold=True, color=TEAL)
add_para(tf, "Euclidean distance from rivers, roads, or hazard sources", font_size=16, color="#555555", bullet=True)
add_para(tf, "Cost-distance: weighted by terrain difficulty or land cover", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Viewshed:", font_size=18, bold=True, color=TEAL)
add_para(tf, "Which cells are visible from a given observation point?", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Flow accumulation (next lecture):", font_size=18, bold=True, color=TEAL)
add_para(tf, "How many upstream cells drain through each cell?", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Global operations are computationally expensive — they scan the entire raster.", font_size=16, bold=True, color=BLUE)
add_notes(sl,
    "Global operations consider the whole raster — most computationally intensive.\n"
    "- Distance surface: every cell gets its distance to the nearest source feature.\n"
    "- Cost-distance: like distance but weighted — harder terrain costs more.\n"
    "- Viewshed: line-of-sight analysis for planning, wind farms, telecommunications.\n"
    "- Flow accumulation is a global operation — preview for Lecture 9.\n"
    "- These are expensive: O(n) at minimum, sometimes O(n log n) or worse.")


# ── Slide 10: LIVE DEMO ───────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0, "LIVE DEMO", font_size=44, bold=True, color=WHITE,
            alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 3.5, 11.5, 0.8, "L08_Hillshade.html",
            font_size=24, color=TEAL, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 4.8, 11.5, 1.2,
            "Adjust sun azimuth and altitude interactively to see how\n"
            "hillshade reveals terrain structure invisible in raw elevation data.",
            font_size=18, color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "DEMO TIME — open L08_Hillshade.html in the browser.\n"
    "- Adjust sun azimuth (compass direction) and altitude (angle above horizon).\n"
    "- Show how different lighting angles reveal different terrain features.\n"
    "- Compare hillshade to raw DEM: hillshade shows structure human eyes understand.\n"
    "- Point out: hillshade is a focal operation using slope + aspect + sun parameters.")


# ── Slide 11: Terrain Analysis Workflow ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Terrain Analysis Workflow", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Step-by-step: from raw DEM to engineering product", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1. Load DEM and inspect properties (CRS, resolution, NoData)", font_size=17, color="#555555", bullet=True)
add_para(tf, "2. Compute slope from DEM (focal: 3x3 window)", font_size=17, color="#555555", bullet=True)
add_para(tf, "3. Classify slope into engineering categories:", font_size=17, color="#555555", bullet=True)
add_para(tf, "      0-5° = flat  |  5-15° = moderate  |  15-30° = steep  |  >30° = very steep", font_size=15, color="#888888")
add_para(tf, "4. Overlay with land use or infrastructure for risk assessment", font_size=17, color="#555555", bullet=True)
add_para(tf, "5. Generate hillshade for cartographic presentation", font_size=17, color="#555555", bullet=True)
add_para(tf, "6. Map: classified slope + hillshade background + vector overlays", font_size=17, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "This workflow is the template for terrain-based engineering assessments.", font_size=16, bold=True, color=BLUE)
add_notes(sl,
    "This is a practical workflow students will follow in labs.\n"
    "- Step 1: always inspect before analysing — check CRS, resolution, NoData.\n"
    "- Step 2-3: slope is the most common derived product in geotechnical engineering.\n"
    "- Step 4: overlay connects raster terrain to vector infrastructure.\n"
    "- Step 5-6: hillshade makes maps readable — always use it as a background layer.\n"
    "- Emphasise: this is not just an exercise — it is real engineering practice.")


# ── Slide 12: Raster-Vector Interaction (figure) ──────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Raster-Vector Interaction", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L08_raster_vector.png"), 0.5, 1.0, width=8)
# GISC101: rasterization/vectorization comparison diagram
gisc_raster_vector = os.path.join(GISC_IMG, "L13_analyzing_raster", "L13_p34_img01.png")
if os.path.exists(gisc_raster_vector):
    add_image(sl, gisc_raster_vector, 8.8, 1.0, width=4.2)
    add_textbox(sl, 8.8, 5.0, 4.2, 0.5, "Resolution comparison (GISC101)",
                font_size=11, color="#888888", alignment=PP_ALIGN.CENTER)
tf = add_rich_textbox(sl, 0.8, 5.5, 7.5, 1.8)
add_para(tf, "Crop = clip to bounding box  |  Mask = clip to polygon  |  Extract = sample at points", font_size=16, color=DARK)
add_para(tf, "These operations bridge the raster and vector worlds.", font_size=16, bold=True, color=BLUE)
add_notes(sl,
    "Three fundamental raster-vector operations.\n"
    "- Crop: rectangular clip to extent — fast, reduces data size.\n"
    "- Mask: clip to irregular polygon — e.g. extract DEM within a catchment.\n"
    "- Extract: sample raster values at point locations — e.g. elevation at borehole sites.\n"
    "- In rioxarray: .rio.clip_box() for crop, .rio.clip() for mask.\n"
    "- For point extraction: use raster.sel() or manual array indexing.")


# ── Slide 13: Resampling (figure) ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Resampling — Resolution Mismatch Solutions", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L08_resampling.png"), 1.0, 1.0, width=11)
tf = add_rich_textbox(sl, 0.8, 5.5, 11.5, 1.8)
add_para(tf, "Nearest neighbour: preserves original values (categorical data)", font_size=16, color=DARK)
add_para(tf, "Bilinear: smooths values (continuous data like elevation)", font_size=16, color="#555555")
add_notes(sl,
    "When rasters have different resolutions, you must resample to match.\n"
    "- Nearest neighbour: takes the value of the closest original cell. Use for classes/categories.\n"
    "- Bilinear: weighted average of 4 nearest cells. Use for continuous data like DEMs.\n"
    "- Cubic: smoother but slower — sometimes used for imagery.\n"
    "- Key rule: never use bilinear on categorical data (it creates meaningless in-between values).\n"
    "- In rioxarray: raster.rio.reproject(target_crs, resolution=10, resampling=Resampling.bilinear)")


# ── Slide 14: Raster Math in NumPy ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Raster Math in NumPy", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Rasters are just NumPy arrays — use standard array operations:", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "# Boolean mask: which cells are below 3m elevation?", font_size=16, color="#888888")
add_para(tf, "flood_mask = dem <= 3.0", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "# Depth map: how deep is the flood at each cell?", font_size=16, color="#888888")
add_para(tf, "depth = np.where(dem <= 3.0, 3.0 - dem, 0)", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "# Reclassify slope into categories", font_size=16, color="#888888")
add_para(tf, "slope_class = np.digitize(slope, bins=[5, 15, 30])", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "All vectorised — processes millions of cells in milliseconds.", font_size=16, bold=True, color=TEAL)
add_notes(sl,
    "This is where Python shines over desktop GIS.\n"
    "- NumPy array operations are vectorised — no loops needed.\n"
    "- flood_mask: Boolean array — True where elevation is below flood level.\n"
    "- np.where: conditional assignment — depth where flooded, 0 elsewhere.\n"
    "- np.digitize: bin continuous values into categories.\n"
    "- Students already know NumPy from ENCN204 — this is just applying it to rasters.")


# ── Slide 15: Computing Area from Raster ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Computing Area from a Raster", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Counting cells and converting to real-world area:", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "# Count inundated cells", font_size=16, color="#888888")
add_para(tf, "n_flood = int(flood_mask.sum())", font_size=17, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "# Cell area = resolution_x * resolution_y", font_size=16, color="#888888")
add_para(tf, "cell_area = 10 * 10   # 10m DEM -> 100 m² per cell", font_size=17, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "# Total flood area", font_size=16, color="#888888")
add_para(tf, "flood_area = n_flood * cell_area   # in m²", font_size=17, bold=True, color=DARK)
add_para(tf, "flood_area_ha = flood_area / 10_000  # convert to hectares", font_size=17, bold=True, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "This is how engineers estimate flood extents, landslide areas, and habitat loss.", font_size=16, bold=True, color=BLUE)
add_notes(sl,
    "Simple but powerful technique — used in every raster-based assessment.\n"
    "- Count cells that meet a condition.\n"
    "- Multiply by cell area to get real-world area.\n"
    "- Cell area depends on resolution: 10m DEM = 100 m2 per cell.\n"
    "- This is the basis of the discussion question later.\n"
    "- Emphasise: this only works in a projected CRS (metres), not lat/lon.")


# ── Slide 16: Canterbury DEM Workflow ─────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Canterbury Case Study: Slope Stability Assessment", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Scenario: assess slope stability risk across the Port Hills", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1. Load LINZ 1m DEM of Port Hills area", font_size=17, color="#555555", bullet=True)
add_para(tf, "2. Compute slope (degrees) — focal operation", font_size=17, color="#555555", bullet=True)
add_para(tf, "3. Classify: >30° = high risk, 15-30° = moderate, <15° = low", font_size=17, color="#555555", bullet=True)
add_para(tf, "4. Overlay building footprints — which structures are on steep slopes?", font_size=17, color="#555555", bullet=True)
add_para(tf, "5. Extract slope value at each building centroid (point extraction)", font_size=17, color="#555555", bullet=True)
add_para(tf, "6. Generate hillshade map for visualisation and reporting", font_size=17, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "This is exactly what was done after the 2011 earthquakes for rockfall risk.", font_size=16, bold=True, color=RED)
add_notes(sl,
    "Real Canterbury example — the Port Hills rockfall assessment.\n"
    "- After the 2011 earthquakes, GNS and CCC used DEM-based slope analysis.\n"
    "- Buildings on slopes >30 degrees were flagged for detailed geotechnical investigation.\n"
    "- This workflow combines local (classify), focal (slope), and raster-vector (overlay) operations.\n"
    "- Students can replicate a simplified version of this in Lab 3.")


# ── Slide 17: [AUTHOR placeholder] ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Banks Peninsula Hillshade", font_size=28, bold=True, color=BLUE)
add_textbox(sl, 0.5, 1.5, 6.5, 5.0,
            "[AUTHOR: add hillshade rendering of Banks Peninsula from LINZ DEM.\n\n"
            "Suggested source: LINZ Canterbury/Westland 1m DEM (LiDAR).\n"
            "Generate hillshade with sun azimuth=315, altitude=45.\n\n"
            "This image demonstrates the power of hillshade for revealing\n"
            "volcanic terrain structure — radial valleys, crater rim, lava flows.]",
            font_size=16, color="#999999", alignment=PP_ALIGN.CENTER)
# GISC101: raster visualization (satellite/raster image of Christchurch area)
gisc_raster_viz = os.path.join(GISC_IMG, "L13_analyzing_raster", "L13_p09_img03.png")
if os.path.exists(gisc_raster_viz):
    add_image(sl, gisc_raster_viz, 7.5, 1.5, width=5.3)
    add_textbox(sl, 7.5, 5.6, 5.3, 0.5, "Raster visualisation example (GISC101)",
                font_size=11, color="#888888", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "This slide should show a hillshade of Banks Peninsula.\n"
    "- Banks Peninsula is an ancient volcanic complex — perfect for hillshade.\n"
    "- Radial drainage pattern is invisible in raw DEM but dramatic in hillshade.\n"
    "- Use LINZ 1m DEM, sun azimuth 315 (NW), altitude 45 degrees.\n"
    "- Great opportunity to discuss how hillshade reveals geology.")


# ── Slide 18: Key Concepts ────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "KEY CONCEPTS", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Today's Takeaways", font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 4.5)
add_para(tf, "1.  Rasters have key properties: resolution, extent, CRS, bands, NoData", font_size=20, color=DARK)
add_para(tf, "2.  Map algebra has four levels: local, focal, zonal, global", font_size=20, color=DARK)
add_para(tf, "3.  Slope, aspect, and hillshade are focal operations on DEMs", font_size=20, color=DARK)
add_para(tf, "4.  Raster-vector interaction: crop, mask, extract connect the two data models", font_size=20, color=DARK)
add_para(tf, "5.  Raster area = count of qualifying cells × cell area", font_size=20, color=DARK)
add_notes(sl,
    "Recap the five key concepts.\n"
    "- These map directly to exam question 4 (Week 4 content).\n"
    "- Concept 2 (map algebra levels) is the most exam-relevant — students must classify operations.\n"
    "- Concept 5 (area calculation) appears frequently in exam part (b) questions.\n"
    "- Ask if any concepts need clarification before moving on.")


# ── Slide 19: Discussion ──────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Discussion", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.5, 11.5, 1.5,
            "A 10 m DEM shows 2,500 cells below a 3 m flood level.\n"
            "Calculate the flood area in hectares.",
            font_size=24, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 3.8, 11.5, 3.5)
add_para(tf, "Work through it:", font_size=18, color="#555555")
add_para(tf, "What is the area of one cell?", font_size=16, color="#888888", bullet=True)
add_para(tf, "What is the total flooded area in m²?", font_size=16, color="#888888", bullet=True)
add_para(tf, "Convert to hectares (1 ha = 10,000 m²)", font_size=16, color="#888888", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "Answer: 10 × 10 = 100 m²/cell. 2,500 × 100 = 250,000 m² = 25 ha.", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=8)
add_para(tf, "Follow-up: What if the DEM was 1m resolution instead? Would the answer change?", font_size=16, color=RED)
add_notes(sl,
    "Worked example — give students 1-2 minutes to calculate.\n"
    "- Cell area = 10m x 10m = 100 m2.\n"
    "- Total area = 2,500 cells x 100 m2 = 250,000 m2 = 25 hectares.\n"
    "- Follow-up: at 1m resolution you would have ~250,000 cells below 3m (more precise boundary).\n"
    "- The AREA would be similar but the BOUNDARY would be more precise.\n"
    "- This type of calculation appears on the exam — make sure they can do it.")


# ── Slide 20: Next Up ────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.5, 11.5, 1.0, "Next Up", font_size=20, color="#aabbc8",
            alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 2.5, 11.5, 1.0, "Lecture 9: Hydrological Analysis",
            font_size=28, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 4.0, 11.5, 1.0,
            "DEM preprocessing  |  D8 flow direction  |  Flow accumulation\n"
            "Stream extraction  |  Catchment delineation",
            font_size=20, color=TEAL, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 5.5, 11.5, 0.5,
            "Weekly Quiz 4 opens after Lab 4",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Preview: Lecture 9 takes raster analysis into hydrology.\n"
    "- We will trace water flow across a DEM from ridge to stream.\n"
    "- The D8 algorithm assigns flow direction to every cell.\n"
    "- Flow accumulation counts upstream cells — the basis of stream extraction.\n"
    "- This is the most powerful application of raster analysis in civil engineering.")


# Save
pptx_path = os.path.join("Lectures", "Lecture08_RasterAnalysis.pptx")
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

h = doc.add_heading("Lecture 8 — Raster Analysis", level=1)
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
    ("Demo", "L08_Hillshade.html"),
    ("Week", "4 of 5"),
    ("Prerequisite", "Lectures 1-7 (vector analysis, cartography). Students should understand CRS, layers, and basic Python geospatial tools."),
]
for label, value in meta:
    p = doc.add_paragraph()
    run = p.add_run(f"{label}: ")
    run.bold = True
    p.add_run(value)

doc.add_paragraph("")

notes = [
    ("Slide 1: Title",
     "Welcome to Lecture 8 — Raster Analysis. This is Week 4 and marks the shift from vector-focused "
     "work to raster-based continuous data. Rasters are the foundation for terrain analysis, flood "
     "modelling, and environmental assessment. Core toolkit: rioxarray, NumPy, matplotlib."),

    ("Slide 2: Opening — continuous phenomena",
     "Ask students to name something that varies continuously across a landscape. The point: unlike "
     "vector features with hard boundaries, raster grids capture smooth spatial variation. Every cell "
     "holds a numeric value — elevation, temperature, reflectance. This is the mathematical foundation "
     "for terrain analysis and the flood modelling they will do in Lab 3."),

    ("Slide 3: Raster Properties",
     "Walk through each property: resolution (cell size), extent (bounding box), CRS (must match!), "
     "bands (DEM=1, RGB=3), NoData (sentinel for missing cells), data type. Emphasise: always inspect "
     "these before analysis using raster.rio.crs, raster.rio.resolution(), etc."),

    ("Slide 4: Reading rasters in Python",
     "Show the code pattern: import rioxarray, then open_rasterio(). Key attributes: shape, CRS, "
     "resolution, bounds, nodata. Rioxarray wraps xarray with rasterio CRS awareness — labelled arrays "
     "with geographic metadata."),

    ("Slide 5: Map Algebra Framework",
     "Walk through all four quadrants of the figure. Local: cell-by-cell arithmetic (A + B). Focal: "
     "moving window operations (slope, smoothing). Zonal: statistics within defined zones (mean elevation "
     "per catchment). Global: operations that consider the whole raster (distance, flow accumulation). "
     "Attribute this framework to Dana Tomlin (1983)."),

    ("Slide 6: Local Operations",
     "The simplest and most common. Arithmetic (NDVI, flood depth), reclassify (slope classes), mask "
     "(remove ocean cells). In Python these are just NumPy array operations — no special GIS functions needed. "
     "Emphasise: vectorised = fast, no loops."),

    ("Slide 7: Focal Operations — Terrain Products",
     "Focal operations use a moving window, typically 3x3. Slope = rate of change (steepness). "
     "Aspect = direction the slope faces. Hillshade = simulated lighting combining slope, aspect, and "
     "sun angle. These are the most common DEM-derived products in civil engineering."),

    ("Slide 8: Zonal Operations",
     "Summarise raster values within defined zones. Zones come from another raster (land use classes) "
     "or vector polygons (catchments, parcels). Most common stats: mean, min, max, sum, count. "
     "Practical example: mean slope per building footprint. Use rasterstats or manual masking + NumPy."),

    ("Slide 9: Global Operations",
     "Every cell depends on the entire input raster. Distance surfaces (Euclidean and cost-distance), "
     "viewshed analysis, and flow accumulation. These are computationally expensive. Preview: flow "
     "accumulation is covered in detail in Lecture 9."),

    ("Slide 10: LIVE DEMO — Hillshade",
     "Open L08_Hillshade.html. Adjust sun azimuth (compass direction) and altitude (angle above horizon). "
     "Show how different lighting angles reveal different terrain features. Compare to raw DEM: hillshade "
     "reveals structure that human eyes understand. This is a focal operation using slope + aspect + sun parameters."),

    ("Slide 11: Terrain Analysis Workflow",
     "A practical 6-step workflow: load DEM, compute slope, classify, overlay infrastructure, extract values, "
     "generate hillshade. This is the template for terrain-based engineering assessments and follows real "
     "engineering practice."),

    ("Slide 12: Raster-Vector Interaction",
     "Three operations: crop (rectangular clip), mask (irregular polygon clip), extract (sample at points). "
     "In rioxarray: .rio.clip_box() for crop, .rio.clip() for mask. Point extraction uses raster.sel() or "
     "array indexing. These operations bridge the raster and vector data models."),

    ("Slide 13: Resampling",
     "When rasters have different resolutions, resample to match. Nearest neighbour preserves original values "
     "(use for categorical data). Bilinear creates smooth interpolated values (use for continuous data like DEMs). "
     "Key rule: NEVER use bilinear on categorical data — it creates meaningless in-between values."),

    ("Slide 14: Raster Math in NumPy",
     "The Python advantage: rasters are NumPy arrays. Boolean masking (flood_mask = dem <= 3.0), conditional "
     "assignment (np.where), reclassification (np.digitize). All vectorised — millions of cells in milliseconds. "
     "Students already know NumPy from ENCN204; this is applying it to spatial data."),

    ("Slide 15: Computing Area from Raster",
     "Count qualifying cells, multiply by cell area. Cell area = resolution_x * resolution_y. Only works in "
     "projected CRS (metres, not degrees). This is how engineers estimate flood extents, landslide areas, "
     "and habitat loss. Forms the basis of the discussion question."),

    ("Slide 16: Canterbury Slope Stability",
     "Real case study: Port Hills rockfall assessment after 2011 earthquakes. Load LINZ 1m DEM, compute slope, "
     "classify (>30 degrees = high risk), overlay building footprints, extract slope at centroids, generate "
     "hillshade for reporting. This combines local, focal, and raster-vector operations."),

    ("Slide 17: Banks Peninsula Hillshade",
     "Author placeholder: add hillshade rendering of Banks Peninsula from LINZ DEM. Banks Peninsula is an "
     "ancient volcanic complex — radial drainage pattern is invisible in raw DEM but dramatic in hillshade. "
     "Use sun azimuth 315, altitude 45."),

    ("Slide 18: Key Concepts",
     "Five takeaways: (1) raster properties, (2) four levels of map algebra, (3) slope/aspect/hillshade are "
     "focal operations, (4) raster-vector interaction, (5) area = cell count x cell area. These map to exam "
     "question 4 content."),

    ("Slide 19: Discussion — Flood Area Calculation",
     "Worked example: 10m DEM, 2,500 cells below 3m. Cell area = 100 m2. Total = 250,000 m2 = 25 hectares. "
     "Follow-up: at 1m resolution, you would have ~250,000 cells — same area but more precise boundary. "
     "This calculation type appears on the exam."),

    ("Slide 20: Next Up — Lecture 9",
     "Preview: hydrological analysis. D8 flow direction, flow accumulation, stream extraction, catchment "
     "delineation. This takes raster analysis into its most powerful civil engineering application. "
     "Quiz 4 opens after Lab 4."),
]

for slide_title, note in notes:
    h = doc.add_heading(slide_title, level=2)
    for run in h.runs:
        run.font.color.rgb = DocRGB(15, 52, 96)
        run.font.size = DocPt(13)
    doc.add_paragraph(note)
    doc.add_paragraph("")

notes_path = os.path.join("Lectures", "notes", "Lecture08_Notes.docx")
doc.save(notes_path)
print(f"Saved: {notes_path}")
print("\nDone! Lecture 08 complete.")
