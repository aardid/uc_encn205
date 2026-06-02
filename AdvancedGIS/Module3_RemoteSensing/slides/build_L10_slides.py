"""
Build Lecture 10: Spectral Indices & Image Processing
Advanced GIS Module — Remote Sensing in Python (400/600-level)

Generates:
  - Figures as PNG in slides/figures/L10_*.png
  - PowerPoint: slides/L10_Spectral_Indices_Image_Processing.pptx (~20 slides)

Prerequisites: L9 (satellite imagery fundamentals, rasterio, xarray).
"""

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch, Polygon as MplPoly
from matplotlib.colors import LinearSegmentedColormap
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

def fig_spectral_indices():
    """Spectral curve with bands annotated and index formulas."""
    fig, ax = plt.subplots(figsize=(13, 6))

    # Wavelength range (nm)
    wl = np.linspace(400, 2500, 500)

    # Approximate spectral reflectance curves
    def gaussian(x, mu, sigma, amp):
        return amp * np.exp(-0.5 * ((x - mu) / sigma) ** 2)

    # Vegetation curve
    veg = (gaussian(wl, 550, 40, 0.12) +        # green peak
           gaussian(wl, 700, 20, 0.03) +         # red edge start
           gaussian(wl, 800, 100, 0.45) +         # NIR plateau
           gaussian(wl, 1100, 200, 0.35) +        # NIR continued
           0.02)
    veg = np.clip(veg, 0, 0.55)

    # Water curve
    water = (gaussian(wl, 480, 60, 0.08) +
             gaussian(wl, 550, 80, 0.05) +
             0.02)
    water[wl > 900] *= np.exp(-(wl[wl > 900] - 900) / 200)
    water = np.clip(water, 0.005, 0.12)

    # Bare soil curve
    soil = 0.05 + 0.15 * (wl - 400) / 2100
    soil += gaussian(wl, 1400, 100, -0.04)
    soil += gaussian(wl, 1900, 100, -0.05)
    soil = np.clip(soil, 0.02, 0.35)

    ax.plot(wl, veg, color="#28a745", linewidth=2.5, label="Vegetation", zorder=3)
    ax.plot(wl, water, color="#0077b6", linewidth=2.5, label="Water", zorder=3)
    ax.plot(wl, soil, color="#8B4513", linewidth=2.5, label="Bare Soil", zorder=3)

    # Highlight bands used in indices
    band_regions = [
        (490, 560, "B3\nGreen", "#00cc00", 0.15),
        (636, 694, "B4\nRed",   "#ff0000", 0.15),
        (780, 900, "B8\nNIR",   "#993300", 0.15),
        (1540, 1680, "B11\nSWIR1", "#555555", 0.10),
        (2080, 2300, "B12\nSWIR2", "#333333", 0.10),
    ]

    for wl_min, wl_max, label, color, alpha in band_regions:
        ax.axvspan(wl_min, wl_max, alpha=alpha, color=color, zorder=1)
        ax.text((wl_min + wl_max) / 2, 0.57, label, ha="center", va="bottom",
                fontsize=8, fontweight="bold", color=color)

    # Add index formulas as annotations
    formulas = [
        ("NDVI = (NIR - Red) / (NIR + Red)", 1.0, 0.52, BLUE),
        ("NDWI = (Green - NIR) / (Green + NIR)", 1.0, 0.47, "#0077b6"),
        ("NBR = (NIR - SWIR2) / (NIR + SWIR2)", 1.0, 0.42, "#ff9800"),
        ("BSI = ((SWIR1+Red)-(NIR+Blue)) / ((SWIR1+Red)+(NIR+Blue))", 1.0, 0.37, "#8B4513"),
    ]

    for formula, x_frac, y_val, color in formulas:
        ax.text(2550, y_val * ax.get_ylim()[1] / 0.6 if y_val < 0.6 else y_val,
                formula, fontsize=10, fontweight="bold", color=color,
                ha="right", va="center",
                bbox=dict(boxstyle="round,pad=0.3", facecolor="white", alpha=0.9,
                          edgecolor=color, linewidth=1))

    ax.set_xlim(400, 2550)
    ax.set_ylim(0, 0.62)
    ax.set_xlabel("Wavelength (nm)", fontsize=12)
    ax.set_ylabel("Reflectance", fontsize=12)
    ax.set_title("Spectral Signatures and Index Bands", fontsize=16,
                 fontweight="bold", color=BLUE, pad=15)
    ax.legend(loc="upper left", fontsize=11, framealpha=0.9)
    ax.grid(True, alpha=0.3)

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L10_spectral_indices.png"), dpi=200,
                bbox_inches="tight", facecolor="white", transparent=False)
    plt.close()


def fig_ndvi_colormap():
    """NDVI values mapped to vegetation health categories."""
    fig, axes = plt.subplots(1, 2, figsize=(14, 5), gridspec_kw={"width_ratios": [2, 1]})

    # Create synthetic NDVI data
    np.random.seed(42)
    h, w = 200, 200
    ndvi = np.random.normal(0.3, 0.2, (h, w))

    # Add distinct regions
    # Water body (negative NDVI)
    ndvi[140:190, 20:100] = np.random.normal(-0.2, 0.05, (50, 80))
    # Dense vegetation
    for _ in range(6):
        cx, cy = np.random.randint(20, 180, 2)
        r = np.random.randint(15, 35)
        yy, xx = np.ogrid[-cx:h-cx, -cy:w-cy]
        mask = xx**2 + yy**2 <= r**2
        ndvi[mask] = np.random.normal(0.7, 0.05, mask.sum())
    # Urban (low NDVI)
    ndvi[70:110, 90:150] = np.random.normal(0.05, 0.03, (40, 60))
    # Bare soil
    ndvi[10:40, 130:180] = np.random.normal(0.1, 0.04, (30, 50))

    ndvi = np.clip(ndvi, -1, 1)

    # Custom NDVI colormap
    ndvi_colors = ["#0000ff", "#87ceeb", "#d4a373", "#ffff00", "#90ee90",
                   "#228b22", "#006400"]
    ndvi_cmap = LinearSegmentedColormap.from_list("ndvi", ndvi_colors, N=256)

    im = axes[0].imshow(ndvi, cmap=ndvi_cmap, vmin=-0.3, vmax=0.9)
    axes[0].set_title("NDVI Map (Synthetic Canterbury)", fontsize=14,
                      fontweight="bold", color=BLUE)
    axes[0].set_xlabel("Pixel X")
    axes[0].set_ylabel("Pixel Y")

    # Add colorbar
    cbar = plt.colorbar(im, ax=axes[0], shrink=0.8, label="NDVI")
    cbar.ax.tick_params(labelsize=9)

    # Category legend on right
    categories = [
        (-0.3, 0.0, "Water", "#0000ff"),
        (0.0, 0.1, "Bare Soil / Rock", "#d4a373"),
        (0.1, 0.2, "Sparse Vegetation", "#ffff00"),
        (0.2, 0.4, "Moderate Vegetation", "#90ee90"),
        (0.4, 0.6, "Dense Vegetation", "#228b22"),
        (0.6, 0.9, "Very Dense Vegetation", "#006400"),
    ]

    axes[1].set_xlim(0, 10)
    axes[1].set_ylim(-0.5, len(categories))
    axes[1].axis("off")
    axes[1].set_title("NDVI Categories", fontsize=14, fontweight="bold", color=BLUE)

    for i, (vmin, vmax, label, color) in enumerate(categories):
        y = len(categories) - 1 - i
        box = FancyBboxPatch((0.5, y - 0.3), 1.5, 0.6,
                             boxstyle="round,pad=0.05", facecolor=color, alpha=0.85,
                             edgecolor="white", linewidth=1)
        axes[1].add_patch(box)
        axes[1].text(2.5, y, f"{vmin:.1f} to {vmax:.1f}", fontsize=10, va="center",
                     fontweight="bold")
        axes[1].text(5.5, y, label, fontsize=10, va="center", color="#333333")

    fig.suptitle("NDVI: Mapping Vegetation Health", fontsize=16,
                 fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L10_ndvi_colormap.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_cloud_masking():
    """Before/after cloud mask application."""
    np.random.seed(42)
    h, w = 200, 200

    # Create base NDVI-like data
    base = np.random.normal(0.35, 0.15, (h, w))
    for _ in range(5):
        cx, cy = np.random.randint(20, 180, 2)
        r = np.random.randint(15, 35)
        yy, xx = np.ogrid[-cx:h-cx, -cy:w-cy]
        mask = xx**2 + yy**2 <= r**2
        base[mask] += 0.3
    base = np.clip(base, 0, 0.8)

    # Create cloud mask (irregular blobs)
    cloud_mask = np.zeros((h, w), dtype=bool)
    for _ in range(4):
        cx, cy = np.random.randint(30, 170, 2)
        r = np.random.randint(20, 45)
        yy, xx = np.ogrid[-cx:h-cx, -cy:w-cy]
        blob = (xx / (r * 1.3))**2 + (yy / r)**2 <= 1
        cloud_mask |= blob

    # Contaminated data (clouds make everything bright/washed out)
    contaminated = base.copy()
    contaminated[cloud_mask] = np.random.normal(0.85, 0.05, cloud_mask.sum())
    contaminated = np.clip(contaminated, 0, 1)

    # Masked data
    masked = base.copy()
    masked[cloud_mask] = np.nan

    fig, axes = plt.subplots(1, 3, figsize=(15, 5))

    ndvi_cmap = LinearSegmentedColormap.from_list("ndvi",
        ["#d4a373", "#ffff00", "#90ee90", "#228b22", "#006400"], N=256)

    # Before masking
    axes[0].imshow(contaminated, cmap=ndvi_cmap, vmin=0, vmax=0.8)
    axes[0].set_title("Before Cloud Masking\n(Contaminated)", fontsize=13,
                      fontweight="bold", color=RED)
    axes[0].set_xlabel("Pixel X")
    axes[0].set_ylabel("Pixel Y")

    # Cloud mask
    mask_display = np.zeros((*cloud_mask.shape, 3))
    mask_display[cloud_mask] = [1, 0.3, 0.3]  # red for clouds
    mask_display[~cloud_mask] = [0.8, 0.9, 0.8]  # light green for clear
    axes[1].imshow(mask_display)
    axes[1].set_title("Cloud Mask (SCL Band)\nRed = Cloud, Green = Clear", fontsize=13,
                      fontweight="bold", color=BLUE)
    axes[1].set_xlabel("Pixel X")

    # After masking
    im = axes[2].imshow(masked, cmap=ndvi_cmap, vmin=0, vmax=0.8)
    axes[2].set_title("After Cloud Masking\n(Clean Data)", fontsize=13,
                      fontweight="bold", color="#28a745")
    axes[2].set_xlabel("Pixel X")
    plt.colorbar(im, ax=axes[2], shrink=0.7, label="NDVI")

    fig.suptitle("Cloud Masking: Removing Contaminated Pixels", fontsize=16,
                 fontweight="bold", color=BLUE, y=1.03)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L10_cloud_masking.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_zonal_stats():
    """Raster values aggregated by polygon zones."""
    np.random.seed(42)

    fig, axes = plt.subplots(1, 2, figsize=(14, 6))

    # Create synthetic NDVI raster
    h, w = 200, 200
    ndvi = np.random.normal(0.35, 0.15, (h, w))
    for _ in range(8):
        cx, cy = np.random.randint(20, 180, 2)
        r = np.random.randint(10, 30)
        yy, xx = np.ogrid[-cx:h-cx, -cy:w-cy]
        mask = xx**2 + yy**2 <= r**2
        ndvi[mask] = np.random.normal(0.6, 0.08, mask.sum())
    ndvi = np.clip(ndvi, 0, 0.85)

    # Define zones (simplified district polygons)
    zones = [
        ("Zone A", [(10, 10), (90, 10), (90, 90), (10, 90)], "#0f3460"),
        ("Zone B", [(100, 10), (190, 10), (190, 90), (100, 90)], "#dc3545"),
        ("Zone C", [(10, 100), (90, 100), (90, 190), (10, 190)], "#00b4d8"),
        ("Zone D", [(100, 100), (190, 100), (190, 190), (100, 190)], "#28a745"),
    ]

    ndvi_cmap = LinearSegmentedColormap.from_list("ndvi",
        ["#d4a373", "#ffff00", "#90ee90", "#228b22", "#006400"], N=256)

    # Left: raster with zone outlines
    axes[0].imshow(ndvi, cmap=ndvi_cmap, vmin=0, vmax=0.8)
    for name, coords, color in zones:
        poly = MplPoly([(c[1], c[0]) for c in coords], closed=True,
                       facecolor="none", edgecolor=color, linewidth=3, linestyle="--")
        axes[0].add_patch(poly)
        cx = np.mean([c[1] for c in coords])
        cy = np.mean([c[0] for c in coords])
        axes[0].text(cx, cy, name, ha="center", va="center", fontsize=14,
                     fontweight="bold", color="white",
                     bbox=dict(boxstyle="round,pad=0.2", facecolor=color, alpha=0.8))

    axes[0].set_title("NDVI Raster with Zone Boundaries", fontsize=14,
                      fontweight="bold", color=BLUE)
    axes[0].set_xlabel("Pixel X")
    axes[0].set_ylabel("Pixel Y")

    # Right: bar chart of zonal statistics
    zone_names = []
    zone_means = []
    zone_stds = []
    zone_colors_bar = []

    for name, coords, color in zones:
        xs = [c[1] for c in coords]
        ys = [c[0] for c in coords]
        zone_data = ndvi[min(ys):max(ys), min(xs):max(xs)]
        zone_names.append(name)
        zone_means.append(np.mean(zone_data))
        zone_stds.append(np.std(zone_data))
        zone_colors_bar.append(color)

    bars = axes[1].bar(zone_names, zone_means, yerr=zone_stds, capsize=5,
                       color=zone_colors_bar, alpha=0.8, edgecolor="white", linewidth=2)
    axes[1].set_ylabel("Mean NDVI", fontsize=12)
    axes[1].set_title("Zonal Statistics: Mean NDVI by Zone", fontsize=14,
                      fontweight="bold", color=BLUE)
    axes[1].set_ylim(0, 0.8)
    axes[1].grid(True, alpha=0.3, axis="y")

    # Add value labels on bars
    for bar, mean, std in zip(bars, zone_means, zone_stds):
        axes[1].text(bar.get_x() + bar.get_width() / 2, bar.get_height() + std + 0.02,
                     f"{mean:.3f}", ha="center", fontsize=11, fontweight="bold")

    fig.suptitle("Zonal Statistics: Summarising Raster Data by Polygon Regions",
                 fontsize=16, fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L10_zonal_stats.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_compositing():
    """Multiple images combined into a median composite."""
    np.random.seed(42)
    h, w = 150, 150

    fig, axes = plt.subplots(1, 5, figsize=(16, 4))

    ndvi_cmap = LinearSegmentedColormap.from_list("ndvi",
        ["#d4a373", "#ffff00", "#90ee90", "#228b22", "#006400"], N=256)

    # Create 3 synthetic scenes with clouds
    scenes = []
    base_ndvi = np.random.normal(0.4, 0.12, (h, w))
    for _ in range(5):
        cx, cy = np.random.randint(20, 130, 2)
        r = np.random.randint(10, 25)
        yy, xx = np.ogrid[-cx:h-cx, -cy:w-cy]
        mask = xx**2 + yy**2 <= r**2
        base_ndvi[mask] += 0.25
    base_ndvi = np.clip(base_ndvi, 0, 0.8)

    for i in range(3):
        scene = base_ndvi + np.random.normal(0, 0.05, (h, w))

        # Add random clouds
        cloud_mask = np.zeros((h, w), dtype=bool)
        for _ in range(2):
            cx, cy = np.random.randint(20, 130, 2)
            r = np.random.randint(15, 35)
            yy, xx = np.ogrid[-cx:h-cx, -cy:w-cy]
            blob = xx**2 + yy**2 <= r**2
            cloud_mask |= blob
        scene[cloud_mask] = np.nan
        scenes.append(scene)

        axes[i].imshow(scene, cmap=ndvi_cmap, vmin=0, vmax=0.8)
        axes[i].set_title(f"Scene {i+1}\n(with gaps)", fontsize=11,
                          fontweight="bold", color="#555555")
        axes[i].set_xticks([])
        axes[i].set_yticks([])

    # Arrow
    axes[3].set_xlim(0, 10)
    axes[3].set_ylim(0, 10)
    axes[3].axis("off")
    axes[3].annotate("", xy=(8, 5), xytext=(2, 5),
                     arrowprops=dict(arrowstyle="-|>", color=BLUE, lw=3))
    axes[3].text(5, 7, "Median\nComposite", ha="center", va="center",
                 fontsize=12, fontweight="bold", color=BLUE)
    axes[3].text(5, 3, "np.nanmedian(\n  stack, axis=0)", ha="center", va="center",
                 fontsize=9, fontfamily="monospace", color="#555555")

    # Median composite
    stack = np.stack(scenes, axis=0)
    median_composite = np.nanmedian(stack, axis=0)

    im = axes[4].imshow(median_composite, cmap=ndvi_cmap, vmin=0, vmax=0.8)
    axes[4].set_title("Median Composite\n(cloud-free)", fontsize=11,
                      fontweight="bold", color="#28a745")
    axes[4].set_xticks([])
    axes[4].set_yticks([])

    fig.suptitle("Image Compositing: Combining Multiple Scenes",
                 fontsize=16, fontweight="bold", color=BLUE, y=1.05)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L10_compositing.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


# Generate all figures
print("Generating figures...")
fig_spectral_indices()
print("  L10_spectral_indices.png")
fig_ndvi_colormap()
print("  L10_ndvi_colormap.png")
fig_cloud_masking()
print("  L10_cloud_masking.png")
fig_zonal_stats()
print("  L10_zonal_stats.png")
fig_compositing()
print("  L10_compositing.png")
print("All figures generated.\n")


# ════════════════════════════════════════════════════════════════════════════
# PART 2: BUILD POWERPOINT
# ════════════════════════════════════════════════════════════════════════════

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

SLIDE_W = prs.slide_width
SLIDE_H = prs.slide_height


# -- Helper functions -------------------------------------------------------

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

# -- Slide 1: Title ---------------------------------------------------------
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 0.8, 11.5, 0.8, "MODULE 3: REMOTE SENSING IN PYTHON", font_size=20,
            bold=True, color="#aabbc8", alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 1.6, 11.5, 1.2, "Spectral Indices & Image Processing", font_size=44,
            bold=True, color=WHITE, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 3.2, 11.5, 1.0,
            "L10 -- From Band Math to Vegetation Health Maps",
            font_size=28, color=TEAL, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 5.0, 11.5, 0.5,
            "University of Canterbury  |  Te Whare Wananga o Waitaha",
            font_size=14, color="#667788")
add_textbox(sl, 0.8, 5.6, 11.5, 0.5,
            "400/600-level  |  Weeks 5-6  |  Prerequisites: L9 (Satellite Imagery Fundamentals)",
            font_size=14, color="#667788")
add_notes(sl,
    "Welcome to Lecture 10: Spectral Indices and Image Processing.\n"
    "- Last lecture: loading, inspecting, and visualising satellite imagery.\n"
    "- This lecture: extracting meaningful information from that imagery.\n"
    "- We move from visualisation (what does it look like?) to analysis (what does it mean?).\n"
    "- Core topics: spectral indices, cloud masking, compositing, zonal statistics.")


# -- Slide 2: Learning Objectives -------------------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Learning Objectives")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.0)
add_para(tf, "By the end of this lecture, you will be able to:", font_size=20, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1.  Compute spectral indices (NDVI, NDWI, NBR, BSI) using band math "
             "and explain what each index reveals about the landscape",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2.  Apply cloud masking using the Scene Classification (SCL) band and "
             "threshold-based methods to remove contaminated pixels",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3.  Create temporal composites (median, max-NDVI) from multiple scenes "
             "to produce cloud-free imagery",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "4.  Compute zonal statistics to summarise raster values by geographic "
             "regions (e.g., mean NDVI per Canterbury district)",
         font_size=18, color="#555555")
add_notes(sl,
    "Four objectives, progressing from simple math to spatial analysis:\n"
    "1. Compute/Explain (application + comprehension) -- index calculation and interpretation.\n"
    "2. Apply (application) -- cloud masking as a data quality step.\n"
    "3. Create (synthesis) -- compositing as a temporal analysis technique.\n"
    "4. Compute (application) -- zonal statistics bridge raster and vector worlds.")


# -- Slide 3: Band Math in Python ------------------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Band Math: Satellite Data is Just Arrays")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "The fundamental insight of remote sensing in Python:",
         font_size=18, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Satellite bands are numpy arrays.", font_size=20, bold=True, color=BLUE)
add_para(tf, "All numpy operations work on them directly.", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=8)
add_para(tf, "Addition, subtraction, division -- element-wise",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Boolean indexing -- masking",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "np.where -- conditional assignment",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "np.nanmean, np.nanstd -- statistics ignoring NaN",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "This is why Python is so powerful for RS: the entire numpy/scipy "
             "ecosystem is your analysis toolkit.",
         font_size=15, bold=True, color=TEAL)

code = (
    '# Band math is array math\n'
    'red = src.read(4) / 10000   # shape: (H, W)\n'
    'nir = src.read(8) / 10000   # shape: (H, W)\n'
    '\n'
    '# NDVI: element-wise operations\n'
    'ndvi = (nir - red) / (nir + red)\n'
    '\n'
    '# This works because:\n'
    '# - nir and red are 2D numpy arrays\n'
    '# - subtraction is element-wise\n'
    '# - division is element-wise\n'
    '# - result has same shape as inputs\n'
    '\n'
    'print(ndvi.shape)   # (10980, 10980)\n'
    'print(ndvi.dtype)   # float64'
)
add_code_textbox(sl, 7.0, 1.5, 5.5, 5.0, code, font_size=12)

add_notes(sl,
    "This is the bridge from L9 (loading) to L10 (analysis).\n"
    "- Once you have bands as numpy arrays, ALL array operations work.\n"
    "- No special RS library needed -- just numpy math.\n"
    "- NDVI is literally one line: (nir - red) / (nir + red).\n"
    "- Emphasise: this is the same numpy they learned in ENCN205.\n"
    "- The / 10000 scaling factor is critical -- S2 L2A stores reflectance * 10000.\n"
    "- Without scaling, you get integer division artifacts.")


# -- Slide 4: NDVI ----------------------------------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "NDVI: Normalised Difference Vegetation Index")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "NDVI = (NIR - Red) / (NIR + Red)", font_size=22, bold=True, color=BLUE,
         font_name="Consolas")
add_para(tf, "", font_size=6)
add_para(tf, "Range: -1 to +1", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=4)
add_para(tf, "< 0: Water (absorbs NIR)", font_size=16, color="#0077b6", bullet=True)
add_para(tf, "0 - 0.1: Bare soil, rock, snow", font_size=16, color="#8B4513", bullet=True)
add_para(tf, "0.1 - 0.3: Sparse vegetation / grassland", font_size=16, color="#ffcc00", bullet=True)
add_para(tf, "0.3 - 0.6: Moderate vegetation (crops, shrubs)", font_size=16, color="#28a745", bullet=True)
add_para(tf, "0.6 - 0.9: Dense healthy vegetation (forest)", font_size=16, color="#006400", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "Why it works: healthy vegetation strongly reflects NIR "
             "and absorbs Red (chlorophyll absorption).",
         font_size=15, color="#555555")

code = (
    '# Compute NDVI\n'
    'nir = da.sel(band=8).values / 10000\n'
    'red = da.sel(band=4).values / 10000\n'
    '\n'
    'ndvi = (nir - red) / (nir + red)\n'
    '\n'
    '# Visualise\n'
    'plt.figure(figsize=(10, 8))\n'
    'plt.imshow(ndvi, cmap="RdYlGn",\n'
    '           vmin=-0.2, vmax=0.8)\n'
    'plt.colorbar(label="NDVI")\n'
    'plt.title("NDVI - Canterbury")\n'
    'plt.show()'
)
add_code_textbox(sl, 7.0, 1.5, 5.5, 4.5, code, font_size=12)

add_notes(sl,
    "NDVI is the most important spectral index -- the first one every RS student learns.\n"
    "- Students know the concept from GISC101. Now they compute it in code.\n"
    "- The normalised difference formula cancels out illumination variations.\n"
    "- Interpretation: healthy vegetation = high NDVI because chlorophyll absorbs red\n"
    "  but mesophyll structure reflects NIR strongly.\n"
    "- Water has negative NDVI because it absorbs NIR.\n"
    "- vmin/vmax in the plot are important -- without them, the colormap stretches\n"
    "  to the data range and makes interpretation harder.")


# -- Slide 5: Spectral Indices Overview (with figure) -----------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Spectral Indices: Which Bands Reveal Which Features")
add_image(sl, os.path.join(FIG_DIR, "L10_spectral_indices.png"), 0.8, 1.3, width=11.5)
add_notes(sl,
    "Walk through the spectral curves and index formulas.\n"
    "- The three curves show how vegetation, water, and soil reflect differently.\n"
    "- NDVI uses the big difference between vegetation's NIR peak and Red trough.\n"
    "- NDWI uses the difference between Green (water reflects) and NIR (water absorbs).\n"
    "- NBR uses NIR vs SWIR2 -- fire-affected areas have low NIR and high SWIR.\n"
    "- BSI combines SWIR1+Red vs NIR+Blue -- bare soil is bright in SWIR and Red.\n"
    "- Key message: each index exploits a specific spectral contrast.\n"
    "  Choosing the right index depends on what you want to detect.")


# -- Slide 6: NDWI and NBR -------------------------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "More Indices: NDWI and NBR")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "NDWI (Water Index)", font_size=20, bold=True, color="#0077b6")
add_para(tf, "NDWI = (Green - NIR) / (Green + NIR)", font_size=16, color=DARK,
         font_name="Consolas")
add_para(tf, "", font_size=4)
add_para(tf, "Detects surface water bodies", font_size=15, color="#555555", bullet=True)
add_para(tf, "> 0: water,  < 0: non-water", font_size=15, color="#555555", bullet=True)
add_para(tf, "Applications: flood mapping, lake monitoring", font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "NBR (Normalised Burn Ratio)", font_size=20, bold=True, color="#ff9800")
add_para(tf, "NBR = (NIR - SWIR2) / (NIR + SWIR2)", font_size=16, color=DARK,
         font_name="Consolas")
add_para(tf, "", font_size=4)
add_para(tf, "Detects burned areas", font_size=15, color="#555555", bullet=True)
add_para(tf, "dNBR = NBR_pre - NBR_post for burn severity", font_size=15, color="#555555", bullet=True)
add_para(tf, "Applications: fire mapping, post-fire recovery", font_size=15, color="#555555", bullet=True)

code = (
    '# NDWI\n'
    'green = da.sel(band=3).values / 10000\n'
    'nir = da.sel(band=8).values / 10000\n'
    'ndwi = (green - nir) / (green + nir)\n'
    '\n'
    '# NBR\n'
    'swir2 = da.sel(band=12).values / 10000\n'
    'nbr = (nir - swir2) / (nir + swir2)\n'
    '\n'
    '# Change detection: dNBR\n'
    'nbr_pre = ...   # NBR before fire\n'
    'nbr_post = ...  # NBR after fire\n'
    'dnbr = nbr_pre - nbr_post\n'
    '# High dNBR = severe burn'
)
add_code_textbox(sl, 7.0, 1.5, 5.5, 4.8, code, font_size=12)

add_notes(sl,
    "Two more essential indices.\n"
    "- NDWI: conceptually similar to NDVI but for water. Green reflects off water,\n"
    "  NIR is absorbed. The normalised difference separates water from non-water.\n"
    "  Note: there are multiple NDWI formulas in the literature. We use McFeeters (1996).\n"
    "  MNDWI uses SWIR instead of NIR -- better for urban areas.\n"
    "- NBR: fire assessment. Burned areas lose NIR reflectance (vegetation destroyed)\n"
    "  and gain SWIR reflectance (exposed soil, charcoal).\n"
    "  dNBR (differenced NBR) quantifies burn severity by comparing pre-fire and post-fire.\n"
    "- All indices follow the same normalised difference pattern: (A-B)/(A+B).")


# -- Slide 7: BSI and Custom Indices ----------------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "BSI and Building Custom Indices")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "BSI (Bare Soil Index)", font_size=20, bold=True, color="#8B4513")
add_para(tf, "BSI = ((SWIR1+Red) - (NIR+Blue)) /", font_size=14, color=DARK,
         font_name="Consolas")
add_para(tf, "      ((SWIR1+Red) + (NIR+Blue))", font_size=14, color=DARK,
         font_name="Consolas")
add_para(tf, "", font_size=4)
add_para(tf, "High BSI = exposed soil, construction sites", font_size=15, color="#555555", bullet=True)
add_para(tf, "Low BSI = vegetation or water cover", font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Building Your Own Indices", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Normalised difference is not the only option:", font_size=16, color=DARK)
add_para(tf, "Ratio: NIR / Red (Simple Ratio, SR)", font_size=15, color="#555555", bullet=True)
add_para(tf, "Enhanced: EVI uses Blue for atmospheric correction",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Multi-band: can combine 3+ bands for specific applications",
         font_size=15, color="#555555", bullet=True)

code = (
    '# BSI\n'
    'blue = da.sel(band=2).values / 10000\n'
    'red = da.sel(band=4).values / 10000\n'
    'nir = da.sel(band=8).values / 10000\n'
    'swir1 = da.sel(band=11).values / 10000\n'
    '\n'
    'bsi = ((swir1 + red) - (nir + blue)) / \\\n'
    '      ((swir1 + red) + (nir + blue))\n'
    '\n'
    '# EVI (Enhanced Vegetation Index)\n'
    'evi = 2.5 * (nir - red) / \\\n'
    '      (nir + 6*red - 7.5*blue + 1)\n'
    '\n'
    '# Simple Ratio\n'
    'sr = nir / red'
)
add_code_textbox(sl, 7.0, 1.5, 5.5, 5.0, code, font_size=12)

add_notes(sl,
    "BSI and the concept of custom indices.\n"
    "- BSI is useful for mapping bare soil, construction sites, mining areas.\n"
    "  It uses 4 bands -- more complex than NDVI but still just array math.\n"
    "- EVI is a better vegetation index than NDVI in dense canopies (NDVI saturates\n"
    "  around 0.8-0.9 for very dense vegetation, EVI continues to differentiate).\n"
    "- The point: once you understand the normalised difference pattern,\n"
    "  you can create any index by choosing the right bands.\n"
    "- Professional RS analysts often design custom indices for their specific application.\n"
    "- The Awesome Spectral Indices library (spyndex) has 100+ published indices.")


# -- Slide 8: NDVI Colormap (with figure) -----------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "NDVI Mapped to Vegetation Health Categories")
add_image(sl, os.path.join(FIG_DIR, "L10_ndvi_colormap.png"), 0.8, 1.3, width=11.5)
add_notes(sl,
    "Walk through the NDVI map and category legend.\n"
    "- Left: synthetic NDVI scene showing distinct regions.\n"
    "  Water body (blue/negative), urban area (low positive), vegetation patches (green/high).\n"
    "- Right: the standard NDVI interpretation categories.\n"
    "  These thresholds are approximate -- they vary by region, season, and sensor.\n"
    "- Key teaching point: NDVI is a continuous variable. Classification into categories\n"
    "  involves choosing thresholds, which is a decision the analyst makes.\n"
    "- In the lab, students will classify their own NDVI into 5 categories.")


# -- Slide 9: Cloud Masking Concept -----------------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Cloud Masking: Why and How")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Why mask clouds?", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Clouds contaminate spectral measurements", font_size=16, color="#555555", bullet=True)
add_para(tf, "NDVI of a cloud is NOT vegetation!", font_size=16, color="#555555", bullet=True)
add_para(tf, "Cloud shadows also contaminate (dark = false water)", font_size=16, color="#555555", bullet=True)
add_para(tf, "New Zealand is especially cloudy!", font_size=16, color=RED, bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Two Approaches:", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "1. SCL Band (Sentinel-2 Scene Classification Layer)",
         font_size=16, bold=True, color=TEAL)
add_para(tf, "Pre-computed classification: cloud, shadow, vegetation, water, etc.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2. Threshold-Based (DIY)",
         font_size=16, bold=True, color="#ff9800")
add_para(tf, "Use high reflectance in Blue band or low NDVI to identify clouds.",
         font_size=14, color="#555555")

code = (
    '# Method 1: SCL band\n'
    '# SCL values:\n'
    '#   4 = vegetation, 5 = bare soil\n'
    '#   6 = water, 8 = cloud medium prob\n'
    '#   9 = cloud high prob, 3 = shadow\n'
    'scl = da.sel(band="SCL").values\n'
    'cloud_free = np.isin(scl, [4, 5, 6])\n'
    'ndvi_clean = np.where(cloud_free,\n'
    '                      ndvi, np.nan)\n'
    '\n'
    '# Method 2: threshold\n'
    'is_cloud = (blue > 0.25) | (ndvi < -0.1)\n'
    'ndvi_clean = np.where(~is_cloud,\n'
    '                      ndvi, np.nan)'
)
add_code_textbox(sl, 7.0, 1.5, 5.5, 5.0, code, font_size=11)

add_notes(sl,
    "Cloud masking is essential for any RS analysis in New Zealand.\n"
    "- NZ is one of the cloudiest places on Earth -- many S2 scenes are partly cloudy.\n"
    "- If you compute NDVI without cloud masking, cloud pixels give nonsense values.\n"
    "- SCL band: built-in classification from ESA's Sen2Cor processor.\n"
    "  Values 4 (vegetation), 5 (bare soil), 6 (water) are safe to use.\n"
    "  Values 8, 9 (cloud), 3 (shadow) should be masked.\n"
    "- Threshold method: simpler but less accurate. Clouds are bright in Blue.\n"
    "  Works when SCL is not available or when you want quick filtering.\n"
    "- np.where() is the key function: condition ? true_value : false_value.\n"
    "- Setting masked pixels to np.nan lets nanmean/nanmedian skip them.")


# -- Slide 10: Cloud Masking (with figure) ----------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Cloud Masking: Before and After")
add_image(sl, os.path.join(FIG_DIR, "L10_cloud_masking.png"), 0.8, 1.3, width=11.5)
add_textbox(sl, 0.8, 6.3, 11.5, 0.5,
            "Cloud-contaminated pixels replaced with NaN. Subsequent analysis ignores "
            "these pixels using np.nanmean, np.nanmedian, etc.",
            font_size=14, color="#666666")
add_notes(sl,
    "Visual demonstration of cloud masking.\n"
    "- Left: NDVI map with cloud contamination (bright blobs of nonsense values).\n"
    "- Centre: the cloud mask (red = clouds to remove, green = clear pixels to keep).\n"
    "  In practice, this comes from the SCL band or a threshold method.\n"
    "- Right: clean NDVI after masking. Cloud pixels are NaN (white gaps).\n"
    "- The gaps are a problem if you need wall-to-wall coverage.\n"
    "  Solution: compositing (next topic) fills gaps by combining multiple scenes.")


# -- Slide 11: Image Enhancement -------------------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Image Enhancement: Histogram Stretching")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Why enhance?", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Raw satellite reflectance values are typically 0-0.3",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Displayed on a 0-1 scale, images look very dark",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Enhancement improves visual contrast without changing values",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "Common Techniques:", font_size=18, bold=True, color=BLUE)
add_para(tf, "Percentile stretch (2-98%): simple, effective",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Min-max normalisation: stretch to full 0-1 range",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Histogram equalisation: uniform intensity distribution",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Gamma correction: adjust midtones",
         font_size=16, color="#555555", bullet=True)

code = (
    '# Percentile stretch (most common)\n'
    'def percentile_stretch(band, pmin=2, pmax=98):\n'
    '    p2 = np.nanpercentile(band, pmin)\n'
    '    p98 = np.nanpercentile(band, pmax)\n'
    '    return np.clip(\n'
    '        (band - p2) / (p98 - p2), 0, 1\n'
    '    )\n'
    '\n'
    '# Min-max normalisation\n'
    'def minmax(band):\n'
    '    return (band - np.nanmin(band)) / \\\n'
    '           (np.nanmax(band) - np.nanmin(band))\n'
    '\n'
    '# Gamma correction\n'
    'def gamma_correct(band, gamma=0.5):\n'
    '    return np.power(band, gamma)'
)
add_code_textbox(sl, 7.0, 1.5, 5.5, 5.0, code, font_size=11)

add_notes(sl,
    "Image enhancement is critical for visualisation.\n"
    "- Without enhancement, satellite images look nearly black.\n"
    "- Percentile stretch is the standard approach: map the 2nd-98th percentile range to 0-1.\n"
    "  This clips extreme outliers (very bright or very dark pixels).\n"
    "- Min-max is simpler but sensitive to outliers.\n"
    "- Histogram equalisation redistributes pixel intensities for maximum contrast.\n"
    "  Good for visualisation, bad for quantitative analysis.\n"
    "- Gamma correction brightens dark images (gamma < 1) or darkens bright ones (gamma > 1).\n"
    "- IMPORTANT: enhancement is for DISPLAY ONLY. Compute indices on the original values.")


# -- Slide 12: Compositing Concept -----------------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Temporal Compositing: Filling the Gaps")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.5)
add_para(tf, "Problem: no single cloud-free scene exists for NZ in most months.",
         font_size=18, color=RED)
add_para(tf, "Solution: combine multiple scenes into a single composite.",
         font_size=18, bold=True, color=TEAL)
add_para(tf, "", font_size=8)
add_para(tf, "Compositing Methods:", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Median Composite: pixel-wise median across all scenes in a time window. "
             "Robust to outliers (clouds, shadows). Most commonly used.",
         font_size=16, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Max-NDVI Composite: for each pixel, select the observation with the highest NDVI. "
             "Maximises vegetation signal. Good for growing season analysis.",
         font_size=16, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Mean Composite: pixel-wise mean. Sensitive to outliers. "
             "Use only after cloud masking.",
         font_size=16, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Mosaic: fill gaps from one scene with pixels from another. "
             "Preserves individual scene characteristics.",
         font_size=16, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Typical workflow: mask clouds in each scene (NaN), then take median across scenes.",
         font_size=16, bold=True, color=BLUE)

add_notes(sl,
    "Compositing is essential for NZ remote sensing.\n"
    "- In Canterbury, a typical month has 6 S2 observations but each is partly cloudy.\n"
    "- Compositing combines them into one cloud-free (or mostly cloud-free) image.\n"
    "- Median is preferred because it rejects outliers (cloud pixels not caught by masking).\n"
    "- Max-NDVI is biased toward vegetation but useful for specific applications.\n"
    "- The key: mask clouds FIRST (set to NaN), THEN composite with nanmedian.\n"
    "  If you composite without masking, cloud pixels contaminate the result.")


# -- Slide 13: Compositing Code and Figure ----------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Compositing in Code")

code = (
    '# Stack multiple cloud-masked scenes\n'
    'scenes = []  # list of 2D arrays\n'
    'for item in stac_items:\n'
    '    band = load_band(item, "B04")\n'
    '    scl = load_band(item, "SCL")\n'
    '    # Mask clouds\n'
    '    band[~np.isin(scl, [4,5,6])] = np.nan\n'
    '    scenes.append(band)\n'
    '\n'
    '# Stack into 3D array: (n_scenes, H, W)\n'
    'stack = np.stack(scenes, axis=0)\n'
    '\n'
    '# Median composite\n'
    'median = np.nanmedian(stack, axis=0)\n'
    '\n'
    '# Max-NDVI composite\n'
    'ndvi_stack = ...  # compute NDVI for each scene\n'
    'best_idx = np.nanargmax(ndvi_stack, axis=0)\n'
    '# Use best_idx to select pixels from band stack'
)
add_code_textbox(sl, 0.8, 1.4, 5.5, 5.5, code, font_size=11)

add_image(sl, os.path.join(FIG_DIR, "L10_compositing.png"), 6.8, 1.3, width=6.0)

add_notes(sl,
    "Code and visual for compositing.\n"
    "- The loop loads each scene, applies cloud masking, appends to a list.\n"
    "- np.stack() creates a 3D array: (n_scenes, height, width).\n"
    "- np.nanmedian(axis=0) computes per-pixel median, ignoring NaN (cloud pixels).\n"
    "- The figure shows 3 scenes with gaps -> median composite fills them.\n"
    "- Max-NDVI composite is more complex: compute NDVI for each scene,\n"
    "  find the index of the maximum NDVI, use that to select pixels from the band stack.\n"
    "- Memory consideration: stacking 6 full S2 scenes uses ~6 GB RAM.\n"
    "  Use Dask or process in tiles for large areas.")


# -- Slide 14: Zonal Statistics Concept -------------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Zonal Statistics: Raster Meets Vector")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Question: what is the average NDVI per Canterbury district?",
         font_size=18, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "This requires combining:", font_size=18, bold=True, color=BLUE)
add_para(tf, "Raster data (NDVI pixel grid)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Vector data (district polygon boundaries)", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "Zonal statistics summarise raster values within each polygon zone:",
         font_size=16, color=DARK)
add_para(tf, "Mean -- average value per zone", font_size=15, color="#555555", bullet=True)
add_para(tf, "Median -- robust central tendency", font_size=15, color="#555555", bullet=True)
add_para(tf, "Min / Max -- extremes", font_size=15, color="#555555", bullet=True)
add_para(tf, "Std -- variability within zone", font_size=15, color="#555555", bullet=True)
add_para(tf, "Count -- number of valid pixels", font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "Tool: rasterstats library (or manual masking with rasterio.mask).",
         font_size=15, bold=True, color=TEAL)

code = (
    'from rasterstats import zonal_stats\n'
    '\n'
    '# Compute zonal statistics\n'
    'stats = zonal_stats(\n'
    '    districts_gdf,        # vector zones\n'
    '    "ndvi.tif",           # raster data\n'
    '    stats=["mean", "std", "min", "max",\n'
    '           "median", "count"],\n'
    '    geojson_out=True\n'
    ')\n'
    '\n'
    '# Results: list of dicts\n'
    '# [{"mean": 0.45, "std": 0.12, ...},\n'
    '#  {"mean": 0.38, "std": 0.15, ...}]'
)
add_code_textbox(sl, 7.0, 1.5, 5.5, 4.5, code, font_size=12)

add_notes(sl,
    "Zonal statistics is the bridge between raster and vector analysis.\n"
    "- This is exactly what ArcGIS/QGIS 'Zonal Statistics' tools do, but in code.\n"
    "- rasterstats is the standard Python library for this.\n"
    "- Input: a vector layer (GeoDataFrame or file) and a raster (file path or array).\n"
    "- Output: a list of dictionaries, one per polygon, with the requested statistics.\n"
    "- Common application: average NDVI per farm paddock, per catchment, per district.\n"
    "- Can use with any raster: NDVI, elevation, temperature, rainfall.\n"
    "- Alternative: rasterio.mask.mask() to extract pixels within a polygon manually.")


# -- Slide 15: Zonal Statistics (with figure) -------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Zonal Statistics: NDVI by Zone")
add_image(sl, os.path.join(FIG_DIR, "L10_zonal_stats.png"), 0.8, 1.3, width=11.5)
add_notes(sl,
    "Visual example of zonal statistics.\n"
    "- Left: NDVI raster with 4 zone boundaries overlaid.\n"
    "- Right: bar chart showing mean NDVI per zone with error bars (std deviation).\n"
    "- This is a very common output in environmental reporting:\n"
    "  'District A has significantly higher vegetation cover than District B.'\n"
    "- In the lab, students will compute zonal statistics for Canterbury districts.\n"
    "- They will also plot the results as choropleth maps and bar charts.")


# -- Slide 16: Zonal Stats to GeoDataFrame ---------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "From Zonal Statistics to Choropleth Maps")

code = (
    'from rasterstats import zonal_stats\n'
    'import geopandas as gpd\n'
    '\n'
    '# Compute stats\n'
    'stats = zonal_stats(\n'
    '    districts, "ndvi.tif",\n'
    '    stats=["mean", "std"]\n'
    ')\n'
    '\n'
    '# Add results to GeoDataFrame\n'
    'districts["ndvi_mean"] = [s["mean"] for s in stats]\n'
    'districts["ndvi_std"] = [s["std"] for s in stats]\n'
    '\n'
    '# Map it!\n'
    'fig, ax = plt.subplots(figsize=(10, 8))\n'
    'districts.plot(\n'
    '    ax=ax,\n'
    '    column="ndvi_mean",\n'
    '    cmap="RdYlGn",\n'
    '    legend=True,\n'
    '    edgecolor="white",\n'
    '    linewidth=2,\n'
    '    legend_kwds={"label": "Mean NDVI"}\n'
    ')\n'
    'ax.set_title("Mean NDVI by District")\n'
    'plt.show()'
)
add_code_textbox(sl, 0.8, 1.4, 6.0, 5.8, code, font_size=12)

tf = add_rich_textbox(sl, 7.5, 1.5, 5.0, 5.5)
add_para(tf, "The Power of Integration", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "1. Satellite imagery (raster)", font_size=16, color="#555555")
add_para(tf, "2. Spectral index (band math)", font_size=16, color="#555555")
add_para(tf, "3. Zonal statistics (raster + vector)", font_size=16, color="#555555")
add_para(tf, "4. Choropleth map (vector visualisation)", font_size=16, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "One pipeline, from raw satellite data to publication-quality map.",
         font_size=16, bold=True, color=TEAL)
add_para(tf, "", font_size=6)
add_para(tf, "This is what makes Python RS so powerful: "
             "you can chain raster analysis, vector analysis, "
             "and cartography in a single script.",
         font_size=14, color="#555555")

add_notes(sl,
    "This slide shows the full integration pipeline.\n"
    "- Zonal statistics return a list of dicts. Extract values into new GDF columns.\n"
    "- Then use geopandas .plot(column='ndvi_mean') to create a choropleth.\n"
    "- This connects Module 3 (remote sensing) back to Module 1 (mapping).\n"
    "- The pipeline: satellite data -> spectral index -> zonal stats -> map.\n"
    "- All in one Python script. Reproducible, versionable, automated.\n"
    "- Students will build exactly this pipeline in the lab.")


# -- Slide 17: Case Study: Canterbury Vegetation Health ---------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Case Study: Mapping Vegetation Health Across Canterbury")

code = (
    '# Full pipeline: satellite to vegetation health map\n'
    '\n'
    '# 1. Load S2 scene (or synthetic data)\n'
    'red = load_band("B04") / 10000\n'
    'nir = load_band("B08") / 10000\n'
    'scl = load_band("SCL")\n'
    '\n'
    '# 2. Cloud masking\n'
    'cloud_free = np.isin(scl, [4, 5, 6])\n'
    'red = np.where(cloud_free, red, np.nan)\n'
    'nir = np.where(cloud_free, nir, np.nan)\n'
    '\n'
    '# 3. Compute NDVI\n'
    'ndvi = (nir - red) / (nir + red)\n'
    '\n'
    '# 4. Classify vegetation health\n'
    'health = np.full_like(ndvi, np.nan)\n'
    'health[ndvi < 0] = 0     # water\n'
    'health[(ndvi >= 0) & (ndvi < 0.2)] = 1  # bare\n'
    'health[(ndvi >= 0.2) & (ndvi < 0.4)] = 2  # sparse\n'
    'health[(ndvi >= 0.4) & (ndvi < 0.6)] = 3  # moderate\n'
    'health[ndvi >= 0.6] = 4  # dense\n'
    '\n'
    '# 5. Zonal stats by district\n'
    'stats = zonal_stats(districts, ndvi, stats=["mean"])\n'
    'districts["veg_health"] = [s["mean"] for s in stats]'
)
add_code_textbox(sl, 0.8, 1.4, 7.0, 5.8, code, font_size=11)

tf = add_rich_textbox(sl, 8.5, 1.5, 4.0, 5.5)
add_para(tf, "Pipeline Steps", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "1. Load bands", font_size=15, color="#555555")
add_para(tf, "2. Mask clouds", font_size=15, color="#555555")
add_para(tf, "3. Compute NDVI", font_size=15, color="#555555")
add_para(tf, "4. Classify health", font_size=15, color="#555555")
add_para(tf, "5. Zonal statistics", font_size=15, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "~25 lines of Python.", font_size=16, bold=True, color=TEAL)
add_para(tf, "", font_size=4)
add_para(tf, "Applications:", font_size=16, bold=True, color=BLUE)
add_para(tf, "Drought monitoring", font_size=14, color="#555555", bullet=True)
add_para(tf, "Crop yield estimation", font_size=14, color="#555555", bullet=True)
add_para(tf, "Forestry assessment", font_size=14, color="#555555", bullet=True)
add_para(tf, "Environmental reporting", font_size=14, color="#555555", bullet=True)

add_notes(sl,
    "The full case study pipeline in ~25 lines.\n"
    "- This is what students will build in the lab.\n"
    "- Steps 1-3 are from the previous lecture (loading and computing).\n"
    "- Step 4 (classification) is new: converting continuous NDVI to categories.\n"
    "  Uses boolean indexing -- a core numpy skill from ENCN205.\n"
    "- Step 5 (zonal stats) bridges raster and vector.\n"
    "- Canterbury applications: Canterbury is NZ's breadbasket.\n"
    "  Monitoring vegetation health matters for irrigation, drought policy, and\n"
    "  farm management.")


# -- Slide 18: Change Detection --------------------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Change Detection: Comparing Two Time Periods")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Concept: compute an index for two dates, then compare.",
         font_size=18, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "NDVI Change:", font_size=18, bold=True, color=BLUE)
add_para(tf, "delta_NDVI = NDVI_t2 - NDVI_t1", font_size=16, color=DARK, font_name="Consolas")
add_para(tf, "Positive = vegetation growth", font_size=15, color="#28a745", bullet=True)
add_para(tf, "Negative = vegetation loss", font_size=15, color=RED, bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "Burn Severity (dNBR):", font_size=18, bold=True, color="#ff9800")
add_para(tf, "dNBR = NBR_pre - NBR_post", font_size=16, color=DARK, font_name="Consolas")
add_para(tf, "< 0.1: unburned", font_size=15, color="#555555", bullet=True)
add_para(tf, "0.1 - 0.27: low severity", font_size=15, color="#555555", bullet=True)
add_para(tf, "0.27 - 0.66: moderate severity", font_size=15, color="#555555", bullet=True)
add_para(tf, "> 0.66: high severity", font_size=15, color="#555555", bullet=True)

code = (
    '# Load two dates\n'
    'ndvi_jan = compute_ndvi("2024-01-15")\n'
    'ndvi_jul = compute_ndvi("2024-07-15")\n'
    '\n'
    '# Change map\n'
    'delta = ndvi_jul - ndvi_jan\n'
    '\n'
    '# Visualise\n'
    'plt.imshow(delta, cmap="RdYlGn",\n'
    '           vmin=-0.3, vmax=0.3)\n'
    'plt.colorbar(label="NDVI Change")\n'
    'plt.title("NDVI Change: Jan to Jul 2024")\n'
    '\n'
    '# Classify change\n'
    'significant_loss = delta < -0.15\n'
    'significant_gain = delta > 0.15\n'
    'print(f"Loss: {significant_loss.sum()} px")\n'
    'print(f"Gain: {significant_gain.sum()} px")'
)
add_code_textbox(sl, 7.0, 1.5, 5.5, 5.0, code, font_size=11)

add_notes(sl,
    "Change detection is one of the most powerful applications of remote sensing.\n"
    "- Simple approach: subtract two dates. Positive = gain, negative = loss.\n"
    "- Works for any index: NDVI, NDWI, NBR.\n"
    "- dNBR is the standard method for burn severity mapping.\n"
    "  Used operationally by fire services worldwide.\n"
    "- Canterbury application: seasonal vegetation change (irrigation vs dryland),\n"
    "  earthquake-induced landslide mapping, flood damage assessment.\n"
    "- In the lab, students will compare two synthetic time periods.\n"
    "- Advanced: time series analysis with monthly NDVI over multiple years.")


# -- Slide 19: Summary and Key Takeaways -----------------------------------
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "KEY CONCEPTS", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Today's Takeaways", font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 3.5)
add_para(tf, "1.  Spectral indices (NDVI, NDWI, NBR, BSI) are simple band math that "
             "extract meaningful information from multispectral imagery",
         font_size=20, color=DARK)
add_para(tf, "2.  Cloud masking (SCL or threshold) is mandatory before any analysis "
             "-- especially in New Zealand",
         font_size=20, color=DARK)
add_para(tf, "3.  Temporal compositing (median) combines multiple cloudy scenes into "
             "cloud-free imagery",
         font_size=20, color=DARK)
add_para(tf, "4.  Zonal statistics bridge raster and vector: summarise pixel values "
             "by geographic zones for maps and reports",
         font_size=20, color=DARK)
add_para(tf, "5.  Change detection (delta NDVI, dNBR) quantifies landscape change "
             "between two time periods",
         font_size=20, color=DARK)

tf2 = add_rich_textbox(sl, 0.8, 6.0, 11.5, 1.2)
add_para(tf2, "Next lecture: Advanced Remote Sensing -- machine learning classification, "
              "time series analysis, and multi-sensor fusion.",
         font_size=16, color="#555555")

add_notes(sl,
    "Five takeaways aligned to the four learning objectives plus change detection.\n"
    "1. Indices: the core tool of remote sensing analysis. Array math.\n"
    "2. Cloud masking: data quality step. Non-negotiable in NZ.\n"
    "3. Compositing: solving the cloud coverage problem.\n"
    "4. Zonal statistics: connecting raster analysis to vector geography.\n"
    "5. Change detection: time-comparative analysis.\n\n"
    "The pipeline: load -> mask -> compute -> classify -> summarise -> map.")


# -- Slide 20: Lab Preview --------------------------------------------------
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.0, 11.5, 0.6, "LAB 10 PREVIEW", font_size=20, bold=True,
            color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0,
            "Spectral Indices & Image Processing",
            font_size=32, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)

tf = add_rich_textbox(sl, 2.0, 3.5, 9.0, 3.5)
add_para(tf, "Create synthetic satellite data with realistic spectral signatures",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Compute NDVI, NDWI, NBR from band arrays",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Apply cloud masking to synthetic cloudy image",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Compute zonal statistics for Canterbury districts",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Exercise: classify NDVI into 5 vegetation health classes",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Exercise: compare two time periods for change detection",
         font_size=18, color=TEAL, bullet=True)

add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "Open the Jupyter notebook: Lab10_Spectral_Indices.ipynb",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Preview the lab so students know what to expect.\n"
    "- All data is synthetic -- no internet required.\n"
    "- Synthetic data has realistic spectral signatures for vegetation, water, urban, bare soil.\n"
    "- Students compute indices, apply cloud masks, and do zonal statistics.\n"
    "- Two exercises: (1) classify NDVI into health categories, (2) change detection.\n"
    "- The change detection exercise uses two synthetic time periods.\n"
    "- Remind students to install rasterstats before the lab.")


# -- Save the presentation --------------------------------------------------
pptx_path = os.path.join(SCRIPT_DIR, "L10_Spectral_Indices_Image_Processing.pptx")
prs.save(pptx_path)
print(f"Saved: {pptx_path} ({len(prs.slides)} slides)")
print("Done.")
