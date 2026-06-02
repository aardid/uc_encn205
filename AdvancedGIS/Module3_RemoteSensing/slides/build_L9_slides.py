"""
Build Lecture 9: Satellite Imagery Fundamentals in Python
Advanced GIS Module — Remote Sensing in Python (400/600-level)

Generates:
  - Figures as PNG in slides/figures/L9_*.png
  - PowerPoint: slides/L9_Satellite_Imagery_Fundamentals.pptx (~20 slides)

Prerequisites: Students know GIS fundamentals, programmatic mapping (M1),
cloud GIS and GEE (M2), and remote sensing basics from GISC101 L16-L17
(spectral reflectance, bands, resolutions, NDVI concept).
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

def fig_sentinel2_bands():
    """Band table with wavelengths and spatial resolution for Sentinel-2."""
    fig, ax = plt.subplots(figsize=(12, 6))
    ax.axis("off")

    # Sentinel-2 band data
    bands = [
        ("B1",  "Coastal aerosol",  443,  60,  "#7b2d8e"),
        ("B2",  "Blue",             490,  10,  "#0000ff"),
        ("B3",  "Green",            560,  10,  "#00cc00"),
        ("B4",  "Red",              665,  10,  "#ff0000"),
        ("B5",  "Veg Red Edge 1",   705,  20,  "#cc3333"),
        ("B6",  "Veg Red Edge 2",   740,  20,  "#cc6633"),
        ("B7",  "Veg Red Edge 3",   783,  20,  "#cc9933"),
        ("B8",  "NIR",              842,  10,  "#993300"),
        ("B8A", "Narrow NIR",       865,  20,  "#996600"),
        ("B9",  "Water vapour",     945,  60,  "#888888"),
        ("B10", "SWIR - Cirrus",   1375,  60,  "#aaaaaa"),
        ("B11", "SWIR 1",         1610,  20,  "#555555"),
        ("B12", "SWIR 2",         2190,  20,  "#333333"),
    ]

    # Draw table header
    headers = ["Band", "Name", "Wavelength (nm)", "Resolution (m)", ""]
    header_x = [0.5, 2.5, 5.5, 7.5, 9.5]
    for hx, header in zip(header_x, headers):
        ax.text(hx, len(bands) + 0.5, header, ha="center", va="center",
                fontsize=11, fontweight="bold", color=WHITE)

    # Header background
    header_bg = FancyBboxPatch((-0.3, len(bands)), 10.6, 1.0,
                               boxstyle="round,pad=0.05", facecolor=BLUE, alpha=0.95)
    ax.add_patch(header_bg)

    # Draw rows
    for i, (band_id, name, wl, res, color) in enumerate(bands):
        y = len(bands) - 1 - i
        bg_color = "#f9f9f9" if i % 2 == 0 else "#ffffff"
        row_bg = FancyBboxPatch((-0.3, y - 0.4), 10.6, 0.8,
                                boxstyle="round,pad=0.02", facecolor=bg_color,
                                edgecolor="#eeeeee", linewidth=0.5)
        ax.add_patch(row_bg)

        ax.text(0.5, y, band_id, ha="center", va="center", fontsize=10, fontweight="bold")
        ax.text(2.5, y, name, ha="center", va="center", fontsize=9)
        ax.text(5.5, y, str(wl), ha="center", va="center", fontsize=10)

        # Resolution with color coding
        res_color = "#28a745" if res == 10 else ("#ff9800" if res == 20 else "#dc3545")
        ax.text(7.5, y, f"{res} m", ha="center", va="center", fontsize=10,
                fontweight="bold", color=res_color)

        # Spectral color swatch
        swatch = FancyBboxPatch((9.0, y - 0.25), 1.0, 0.5,
                                boxstyle="round,pad=0.05", facecolor=color, alpha=0.8)
        ax.add_patch(swatch)

    # Legend for resolutions
    ax.text(0.0, -1.2, "Resolution: ", fontsize=10, fontweight="bold", color="#333333")
    for label, col, xoff in [("10 m (4 bands)", "#28a745", 2.0),
                              ("20 m (6 bands)", "#ff9800", 5.0),
                              ("60 m (3 bands)", "#dc3545", 8.0)]:
        ax.plot(xoff, -1.2, "s", color=col, markersize=10)
        ax.text(xoff + 0.3, -1.2, label, fontsize=9, va="center", color="#555555")

    ax.set_xlim(-0.5, 10.8)
    ax.set_ylim(-2, len(bands) + 1.5)
    ax.set_title("Sentinel-2 MSI Band Configuration", fontsize=16,
                 fontweight="bold", color=BLUE, pad=15)

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L9_sentinel2_bands.png"), dpi=200,
                bbox_inches="tight", facecolor="white", transparent=False)
    plt.close()


def fig_stac_workflow():
    """Search -> Filter -> Load pipeline for STAC API access."""
    fig, ax = plt.subplots(figsize=(12, 5))
    ax.set_xlim(0, 14)
    ax.set_ylim(0, 6)
    ax.axis("off")

    # Pipeline stages
    stages = [
        (1.5, 3.0, "1. Define\nSearch", TEAL,
         "bbox, date range,\ncollection name"),
        (4.5, 3.0, "2. Search\nSTAC Catalog", BLUE,
         "pystac-client\n.search()"),
        (7.5, 3.0, "3. Filter\nResults", "#ff9800",
         "cloud cover < 10%\nsort by date"),
        (10.5, 3.0, "4. Load\nAssets", "#28a745",
         "rasterio / rioxarray\n.open() / .open_rasterio()"),
    ]

    for x, y, title, color, desc in stages:
        box = FancyBboxPatch((x - 1.2, y - 0.8), 2.4, 1.6,
                             boxstyle="round,pad=0.15", facecolor=color, alpha=0.9,
                             edgecolor="white", linewidth=2)
        ax.add_patch(box)
        ax.text(x, y + 0.15, title, ha="center", va="center", fontsize=12,
                fontweight="bold", color="white")
        ax.text(x, y - 1.3, desc, ha="center", va="top", fontsize=9, color="#555555")

    # Arrows between stages
    for x_start in [2.7, 5.7, 8.7]:
        ax.annotate("", xy=(x_start + 0.9, 3.0), xytext=(x_start + 0.1, 3.0),
                     arrowprops=dict(arrowstyle="-|>", color="#cccccc", lw=2.5))

    # Data source labels at top
    ax.text(1.5, 5.2, "Microsoft\nPlanetary Computer", ha="center", fontsize=10,
            fontweight="bold", color=BLUE,
            bbox=dict(boxstyle="round,pad=0.3", facecolor=LIGHT, edgecolor=BLUE, linewidth=1))
    ax.text(4.5, 5.2, "Element 84\nEarth Search", ha="center", fontsize=10,
            fontweight="bold", color=BLUE,
            bbox=dict(boxstyle="round,pad=0.3", facecolor=LIGHT, edgecolor=BLUE, linewidth=1))
    ax.text(7.5, 5.2, "Google Earth\nEngine (via STAC)", ha="center", fontsize=10,
            fontweight="bold", color=BLUE,
            bbox=dict(boxstyle="round,pad=0.3", facecolor=LIGHT, edgecolor=BLUE, linewidth=1))

    # Arrow from sources to step 2
    for sx in [1.5, 4.5, 7.5]:
        ax.annotate("", xy=(4.5, 4.0), xytext=(sx, 4.6),
                     arrowprops=dict(arrowstyle="-|>", color="#cccccc", lw=1.2,
                                     connectionstyle="arc3,rad=0.1"))

    ax.set_title("STAC API Workflow: Search, Filter, Load", fontsize=16,
                 fontweight="bold", color=BLUE, pad=15)

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L9_stac_workflow.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_rasterio_vs_xarray():
    """Side-by-side comparison of rasterio vs xarray/rioxarray approaches."""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13, 6))

    # --- Left panel: rasterio approach ---
    ax1.set_xlim(0, 10)
    ax1.set_ylim(0, 10)
    ax1.axis("off")
    ax1.set_title("rasterio (Low-Level)", fontsize=14, fontweight="bold",
                  color=BLUE, pad=10)

    rasterio_code = [
        'import rasterio',
        '',
        'with rasterio.open("B04.tif") as src:',
        '    red = src.read(1)   # numpy array',
        '    meta = src.meta',
        '    crs = src.crs',
        '    transform = src.transform',
        '',
        '# red.shape -> (10980, 10980)',
        '# red.dtype -> float32',
    ]

    code_box1 = FancyBboxPatch((0.2, 3.0), 9.6, 6.5, boxstyle="round,pad=0.15",
                                facecolor="#f0f4f0", edgecolor="#ccddcc", linewidth=1.5)
    ax1.add_patch(code_box1)

    for i, line in enumerate(rasterio_code):
        y = 8.8 - i * 0.6
        color = "#2d5016" if line.startswith("import") else "#333333"
        if line.startswith("#"):
            color = "#999999"
        ax1.text(0.6, y, line, ha="left", va="center", fontsize=9,
                 fontfamily="monospace", color=color)

    # Pros/cons
    pros1 = ["Fine-grained control", "Lower memory", "Band-by-band access"]
    cons1 = ["Manual metadata", "No label dims", "More boilerplate"]

    ax1.text(1.5, 2.3, "Strengths:", fontsize=10, fontweight="bold", color="#28a745")
    for i, p in enumerate(pros1):
        ax1.text(1.5, 1.8 - i * 0.45, f"+ {p}", fontsize=9, color="#28a745")

    ax1.text(6.5, 2.3, "Limitations:", fontsize=10, fontweight="bold", color=RED)
    for i, c in enumerate(cons1):
        ax1.text(6.5, 1.8 - i * 0.45, f"- {c}", fontsize=9, color=RED)

    # --- Right panel: xarray/rioxarray approach ---
    ax2.set_xlim(0, 10)
    ax2.set_ylim(0, 10)
    ax2.axis("off")
    ax2.set_title("xarray + rioxarray (High-Level)", fontsize=14, fontweight="bold",
                  color=TEAL, pad=10)

    xarray_code = [
        'import xarray as xr',
        'import rioxarray',
        '',
        'ds = xr.open_dataset("scene.nc")',
        '# or:',
        'da = rioxarray.open_rasterio("B04.tif")',
        '',
        '# da.dims -> (band, y, x)',
        '# da.coords -> lat, lon, band',
        '# da.rio.crs -> EPSG:32759',
    ]

    code_box2 = FancyBboxPatch((0.2, 3.0), 9.6, 6.5, boxstyle="round,pad=0.15",
                                facecolor="#f0f8ff", edgecolor="#ccddef", linewidth=1.5)
    ax2.add_patch(code_box2)

    for i, line in enumerate(xarray_code):
        y = 8.8 - i * 0.6
        color = "#2d5016" if line.startswith("import") else "#333333"
        if line.startswith("#"):
            color = "#999999"
        ax2.text(0.6, y, line, ha="left", va="center", fontsize=9,
                 fontfamily="monospace", color=color)

    pros2 = ["Labeled dimensions", "Lazy loading (Dask)", "CRS-aware (.rio)"]
    cons2 = ["Slightly more overhead", "Extra dependency", "Learning curve"]

    ax2.text(1.5, 2.3, "Strengths:", fontsize=10, fontweight="bold", color="#28a745")
    for i, p in enumerate(pros2):
        ax2.text(1.5, 1.8 - i * 0.45, f"+ {p}", fontsize=9, color="#28a745")

    ax2.text(6.5, 2.3, "Limitations:", fontsize=10, fontweight="bold", color=RED)
    for i, c in enumerate(cons2):
        ax2.text(6.5, 1.8 - i * 0.45, f"- {c}", fontsize=9, color=RED)

    fig.text(0.5, 0.5, "vs", ha="center", va="center", fontsize=28, fontweight="bold",
             color="#cccccc", transform=fig.transFigure)

    fig.suptitle("Two Approaches to Raster Data in Python", fontsize=16,
                 fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L9_rasterio_vs_xarray.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_true_false_colour():
    """RGB vs false colour composite side by side using synthetic data."""
    np.random.seed(42)
    h, w = 200, 200

    # Create synthetic band data simulating a landscape
    # Blue band
    blue = np.random.normal(0.12, 0.02, (h, w))
    # Green band
    green = np.random.normal(0.15, 0.03, (h, w))
    # Red band
    red = np.random.normal(0.10, 0.02, (h, w))
    # NIR band
    nir = np.random.normal(0.25, 0.05, (h, w))
    # SWIR band
    swir = np.random.normal(0.20, 0.04, (h, w))

    # Add vegetation patches (high NIR, low red)
    for _ in range(8):
        cx, cy = np.random.randint(20, 180, 2)
        r = np.random.randint(15, 40)
        yy, xx = np.ogrid[-cx:h-cx, -cy:w-cy]
        mask = xx**2 + yy**2 <= r**2
        nir[mask] += 0.35
        green[mask] += 0.10
        red[mask] -= 0.03
        swir[mask] -= 0.05

    # Add water body (low in all, very low NIR)
    water_y, water_x = np.ogrid[130:180, 30:120]
    water_mask = np.ones((50, 90), dtype=bool)
    blue[130:180, 30:120][water_mask] += 0.05
    green[130:180, 30:120][water_mask] -= 0.03
    red[130:180, 30:120][water_mask] -= 0.04
    nir[130:180, 30:120][water_mask] -= 0.20
    swir[130:180, 30:120][water_mask] -= 0.15

    # Add urban areas (bright in all bands)
    urban_mask = np.zeros((h, w), dtype=bool)
    urban_mask[80:110, 100:150] = True
    blue[urban_mask] += 0.12
    green[urban_mask] += 0.10
    red[urban_mask] += 0.15
    nir[urban_mask] += 0.05
    swir[urban_mask] += 0.15

    # Clip to valid range
    blue = np.clip(blue, 0, 1)
    green = np.clip(green, 0, 1)
    red = np.clip(red, 0, 1)
    nir = np.clip(nir, 0, 1)
    swir = np.clip(swir, 0, 1)

    # Normalize for display
    def normalize(arr):
        vmin, vmax = np.percentile(arr, [2, 98])
        return np.clip((arr - vmin) / (vmax - vmin + 1e-10), 0, 1)

    fig, axes = plt.subplots(1, 3, figsize=(15, 5))

    # True colour: R=Red, G=Green, B=Blue
    true_colour = np.stack([normalize(red), normalize(green), normalize(blue)], axis=-1)
    axes[0].imshow(true_colour)
    axes[0].set_title("True Colour\n(R=B4, G=B3, B=B2)", fontsize=13,
                      fontweight="bold", color=BLUE)
    axes[0].set_xlabel("Pixel X")
    axes[0].set_ylabel("Pixel Y")

    # False colour (vegetation): R=NIR, G=Red, B=Green
    false_colour = np.stack([normalize(nir), normalize(red), normalize(green)], axis=-1)
    axes[1].imshow(false_colour)
    axes[1].set_title("False Colour (Vegetation)\n(R=B8, G=B4, B=B3)", fontsize=13,
                      fontweight="bold", color=TEAL)
    axes[1].set_xlabel("Pixel X")

    # SWIR composite: R=SWIR, G=NIR, B=Red
    swir_colour = np.stack([normalize(swir), normalize(nir), normalize(red)], axis=-1)
    axes[2].imshow(swir_colour)
    axes[2].set_title("SWIR Composite\n(R=B12, G=B8, B=B4)", fontsize=13,
                      fontweight="bold", color="#ff9800")
    axes[2].set_xlabel("Pixel X")

    fig.suptitle("Band Composites: Different Bands Reveal Different Features",
                 fontsize=16, fontweight="bold", color=BLUE, y=1.03)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L9_true_false_colour.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


# Generate all figures
print("Generating figures...")
fig_sentinel2_bands()
print("  L9_sentinel2_bands.png")
fig_stac_workflow()
print("  L9_stac_workflow.png")
fig_rasterio_vs_xarray()
print("  L9_rasterio_vs_xarray.png")
fig_true_false_colour()
print("  L9_true_false_colour.png")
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

# -- Slide 1: Title slide ---------------------------------------------------
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 0.8, 11.5, 0.8, "MODULE 3: REMOTE SENSING IN PYTHON", font_size=20,
            bold=True, color="#aabbc8", alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 1.6, 11.5, 1.2, "Satellite Imagery Fundamentals", font_size=44,
            bold=True, color=WHITE, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 3.2, 11.5, 1.0,
            "L9 -- From Spectral Concepts to Python Code",
            font_size=28, color=TEAL, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 5.0, 11.5, 0.5,
            "University of Canterbury  |  Te Whare Wananga o Waitaha",
            font_size=14, color="#667788")
add_textbox(sl, 0.8, 5.6, 11.5, 0.5,
            "400/600-level  |  Weeks 5-6  |  Prerequisites: GISC101 L16-17, Modules 1-2",
            font_size=14, color="#667788")
add_notes(sl,
    "Welcome to Module 3: Remote Sensing in Python.\n"
    "- Students have covered remote sensing concepts in GISC101 L16-17.\n"
    "- They know about spectral reflectance, band combinations, resolutions, and NDVI.\n"
    "- In Module 2 they used Google Earth Engine to access satellite data in the cloud.\n"
    "- Now we bring it all into Python: loading, inspecting, and visualising imagery.\n"
    "- Today's lecture bridges conceptual RS knowledge with hands-on Python tools.")


# -- Slide 2: Learning Objectives -------------------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Learning Objectives")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.0)
add_para(tf, "By the end of this lecture, you will be able to:", font_size=20, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1.  Describe the key characteristics of Sentinel-2 and Landsat missions "
             "(bands, spatial resolution, revisit time) and select appropriate imagery "
             "for a given application",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2.  Use the STAC API (via pystac-client) to search, filter, and access "
             "satellite imagery from cloud repositories like Microsoft Planetary Computer",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3.  Load and inspect satellite imagery using rasterio and xarray/rioxarray, "
             "and construct true colour and false colour composite visualisations",
         font_size=18, color="#555555")
add_notes(sl,
    "Three objectives aligned to Bloom's taxonomy:\n"
    "1. Describe/Select (knowledge + application) -- mission characteristics.\n"
    "2. Use (application) -- STAC API for programmatic data access.\n"
    "3. Load/Construct (application + synthesis) -- raster I/O and band composites.\n"
    "The lab will focus heavily on objectives 2 and 3 with synthetic data.")


# -- Slide 3: Bridge from GISC101 -------------------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "What You Already Know (GISC101 L16-17)")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "From GISC101 you learned:", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Electromagnetic spectrum and spectral reflectance",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Spatial, spectral, temporal, radiometric resolution",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Band combinations and colour composites",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "NDVI concept: (NIR - Red) / (NIR + Red)",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Visual interpretation of satellite imagery",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "You did all of this by clicking in ArcGIS or QGIS.",
         font_size=16, bold=True, color=RED)

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "Now we do it in code:", font_size=20, bold=True, color=TEAL)
add_para(tf2, "", font_size=6)
add_para(tf2, "Search and download imagery programmatically",
         font_size=16, color="#555555", bullet=True)
add_para(tf2, "Load raster data as numpy arrays",
         font_size=16, color="#555555", bullet=True)
add_para(tf2, "Build band composites with array slicing",
         font_size=16, color="#555555", bullet=True)
add_para(tf2, "Compute indices with array math",
         font_size=16, color="#555555", bullet=True)
add_para(tf2, "Automate analysis across many scenes",
         font_size=16, color="#555555", bullet=True)
add_para(tf2, "", font_size=8)
add_para(tf2, "Same concepts. Vastly more power.",
         font_size=16, bold=True, color=TEAL)

add_notes(sl,
    "This is the bridge slide -- connect what students already know to what is new.\n"
    "- Left column: the conceptual foundation from GISC101.\n"
    "- Right column: the new capabilities from doing RS in Python.\n"
    "- Key message: the RS theory is the same, but now you have automation,\n"
    "  reproducibility, and the ability to process thousands of scenes.\n"
    "- Ask: 'How would you compute NDVI for 100 scenes in ArcGIS?'\n"
    "  Answer: 100 times clicking through the raster calculator. In Python: a for-loop.")


# -- Slide 4: Sentinel-2 Mission Overview -----------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Sentinel-2: The Workhorse of Open Earth Observation")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "ESA Copernicus Programme", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Twin satellites: S2A (2015) + S2B (2017)",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "5-day revisit time (combined)",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "13 spectral bands: VNIR + SWIR",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "10 m resolution (visible + NIR)",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "290 km swath width",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Free and open data policy",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "Processing Levels:", font_size=16, bold=True, color=BLUE)
add_para(tf, "L1C = Top-of-atmosphere reflectance",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "L2A = Bottom-of-atmosphere (atmospherically corrected)",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=4)
add_para(tf, "Use L2A for analysis (surface reflectance).",
         font_size=14, bold=True, color=RED)

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "Why Sentinel-2?", font_size=18, bold=True, color=TEAL)
add_para(tf2, "", font_size=4)
add_para(tf2, "Best free multispectral sensor for land applications",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "Red edge bands for vegetation studies",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "10 m resolution sufficient for field-level analysis",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "Excellent for NZ -- Canterbury visible every ~5 days",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "", font_size=6)
add_para(tf2, "Applications:", font_size=16, bold=True, color=BLUE)
add_para(tf2, "Crop monitoring, forestry, water quality, urban expansion, "
              "natural hazards, snow/ice mapping",
         font_size=14, color="#555555")

add_notes(sl,
    "Sentinel-2 is the go-to sensor for most land-based remote sensing.\n"
    "- Free data, high resolution, frequent revisit -- hard to beat.\n"
    "- The red edge bands (B5, B6, B7) are unique to S2 and excellent for vegetation.\n"
    "- L2A vs L1C: always use L2A for analysis unless you have a specific reason not to.\n"
    "  L2A is atmospherically corrected using Sen2Cor algorithm.\n"
    "- 5-day revisit means monthly composites have ~6 potential observations.\n"
    "- For NZ specifically: cloud cover is the main challenge, not revisit.")


# -- Slide 5: Sentinel-2 Bands (with figure) --------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Sentinel-2 Band Configuration")
add_image(sl, os.path.join(FIG_DIR, "L9_sentinel2_bands.png"), 0.8, 1.3, width=11.5)
add_notes(sl,
    "Walk through the band table.\n"
    "- 4 bands at 10 m (B2, B3, B4, B8): the ones you use for true colour and basic NDVI.\n"
    "- 6 bands at 20 m (B5-B7, B8A, B11, B12): red edge + SWIR, essential for\n"
    "  vegetation health, moisture, burn severity.\n"
    "- 3 bands at 60 m (B1, B9, B10): atmospheric correction, not for surface analysis.\n"
    "- Key for students: memorise B2=Blue, B3=Green, B4=Red, B8=NIR, B11/B12=SWIR.\n"
    "- The spectral colour swatches show approximate wavelength colours.\n"
    "- Compare to Landsat: S2 has MORE bands in the red-edge region.")


# -- Slide 6: Landsat Comparison -------------------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Landsat vs Sentinel-2: Which to Choose?")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.8, 5.5)
add_para(tf, "Landsat Programme (NASA/USGS)", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "50+ year archive (Landsat 1: 1972 -- present)",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Landsat 8 (2013) + Landsat 9 (2021) currently active",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "30 m resolution (visible, NIR, SWIR)",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "16-day revisit (8 days with both)",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "185 km swath width",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "Landsat Band Equivalents:", font_size=16, bold=True, color=BLUE)
add_para(tf, "B2=Blue, B3=Green, B4=Red, B5=NIR, B6=SWIR1, B7=SWIR2",
         font_size=14, color="#555555")
add_para(tf, "B10=Thermal (100 m)",
         font_size=14, color="#555555")

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "Decision Guide", font_size=18, bold=True, color=TEAL)
add_para(tf2, "", font_size=6)
add_para(tf2, "Choose Sentinel-2 when:", font_size=16, bold=True, color="#28a745")
add_para(tf2, "You need 10 m resolution", font_size=14, color="#555555", bullet=True)
add_para(tf2, "Frequent revisits matter", font_size=14, color="#555555", bullet=True)
add_para(tf2, "Red edge bands are useful", font_size=14, color="#555555", bullet=True)
add_para(tf2, "Study period is after 2015", font_size=14, color="#555555", bullet=True)
add_para(tf2, "", font_size=6)
add_para(tf2, "Choose Landsat when:", font_size=16, bold=True, color="#ff9800")
add_para(tf2, "You need a long time series (pre-2015)", font_size=14, color="#555555", bullet=True)
add_para(tf2, "Thermal band is needed", font_size=14, color="#555555", bullet=True)
add_para(tf2, "Continuity with existing Landsat studies", font_size=14, color="#555555", bullet=True)
add_para(tf2, "30 m resolution is sufficient", font_size=14, color="#555555", bullet=True)

add_notes(sl,
    "Practical decision guide for choosing between the two missions.\n"
    "- Landsat's killer advantage: 50+ years of consistent data. No other sensor matches this.\n"
    "- Sentinel-2's advantage: better spatial resolution and more frequent revisits.\n"
    "- For Canterbury applications: Sentinel-2 is usually preferred unless you need\n"
    "  historical data (e.g., tracking urban growth since the 1980s).\n"
    "- Band numbering is different between the two -- this trips people up.\n"
    "  S2 B4=Red, Landsat B4=Red (same!), but S2 B8=NIR while Landsat B5=NIR.\n"
    "- In Python, we can harmonize them using standard variable names (red, nir, etc.).")


# -- Slide 7: STAC API Concept ----------------------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Accessing Imagery: The STAC API")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.5)
add_para(tf, "SpatioTemporal Asset Catalog (STAC)", font_size=22, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "A standardised way to describe and search for geospatial data.",
         font_size=18, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Problem: satellite imagery is scattered across dozens of archives "
             "(ESA, USGS, AWS, Google, Microsoft). Each has different APIs, formats, "
             "and access patterns.",
         font_size=16, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Solution: STAC provides a common language for searching imagery. "
             "One API, many providers.",
         font_size=16, bold=True, color=TEAL)
add_para(tf, "", font_size=8)
add_para(tf, "Key STAC Concepts:", font_size=18, bold=True, color=BLUE)
add_para(tf, "Catalog -- a collection of collections (e.g., Planetary Computer)",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Collection -- a dataset type (e.g., 'sentinel-2-l2a')",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Item -- a single scene/granule with metadata",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Asset -- a file within an item (e.g., Band 4 GeoTIFF)",
         font_size=15, color="#555555", bullet=True)

add_notes(sl,
    "STAC is the game-changer for programmatic satellite data access.\n"
    "- Before STAC: each provider had a custom API. Changing providers meant rewriting code.\n"
    "- After STAC: one API works across Planetary Computer, Earth Search, etc.\n"
    "- Hierarchy: Catalog > Collection > Item > Asset.\n"
    "  Think of it like: Library > Shelf > Book > Chapter.\n"
    "- In practice, students will use pystac-client to search a STAC catalog,\n"
    "  then use rasterio/rioxarray to load the actual pixel data.\n"
    "- This two-step process is fundamental: search with STAC, load with rasterio.")


# -- Slide 8: STAC Workflow (with figure) -----------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "STAC Workflow: Search, Filter, Load")
add_image(sl, os.path.join(FIG_DIR, "L9_stac_workflow.png"), 0.8, 1.3, width=11.5)
add_textbox(sl, 0.8, 6.3, 11.5, 0.5,
            "pystac-client handles steps 1-3. rasterio/rioxarray handles step 4.",
            font_size=14, color="#666666")
add_notes(sl,
    "Walk through the pipeline diagram.\n"
    "- Step 1: Define your search -- what area (bbox), what dates, what collection.\n"
    "- Step 2: Send the search to a STAC catalog (Planetary Computer, etc.).\n"
    "- Step 3: Filter results -- typically by cloud cover percentage.\n"
    "- Step 4: Load the actual pixel data using rasterio or rioxarray.\n"
    "- The top row shows major STAC-compatible data providers.\n"
    "- Microsoft Planetary Computer is our primary source -- free, fast, has S2 and Landsat.\n"
    "- This pipeline is the same for ANY STAC-compatible provider.")


# -- Slide 9: pystac-client Code Example ------------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Searching with pystac-client")

code = (
    'from pystac_client import Client\n'
    '\n'
    '# Connect to Planetary Computer\n'
    'catalog = Client.open(\n'
    '    "https://planetarycomputer.microsoft.com"\n'
    '    "/api/stac/v1"\n'
    ')\n'
    '\n'
    '# Define search parameters\n'
    'search = catalog.search(\n'
    '    collections=["sentinel-2-l2a"],\n'
    '    bbox=[171.5, -44.0, 173.0, -43.0],\n'
    '    datetime="2024-01-01/2024-03-31",\n'
    '    query={"eo:cloud_cover": {"lt": 10}},\n'
    ')\n'
    '\n'
    '# Get matching items\n'
    'items = search.item_collection()\n'
    'print(f"Found {len(items)} scenes")'
)
add_code_textbox(sl, 0.8, 1.4, 6.0, 5.5, code, font_size=12)

tf = add_rich_textbox(sl, 7.5, 1.5, 5.0, 5.5)
add_para(tf, "Search Parameters", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "collections -- dataset name", font_size=15, color="#555555", bullet=True)
add_para(tf, "bbox -- [west, south, east, north]", font_size=15, color="#555555", bullet=True)
add_para(tf, "datetime -- ISO date range", font_size=15, color="#555555", bullet=True)
add_para(tf, "query -- filter by metadata", font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Common collection names:", font_size=16, bold=True, color=BLUE)
add_para(tf, "sentinel-2-l2a", font_size=14, color=DARK, font_name="Consolas")
add_para(tf, "landsat-c2-l2", font_size=14, color=DARK, font_name="Consolas")
add_para(tf, "cop-dem-glo-30", font_size=14, color=DARK, font_name="Consolas")
add_para(tf, "", font_size=6)
add_para(tf, "bbox for Canterbury:", font_size=14, bold=True, color=TEAL)
add_para(tf, "[170.5, -44.5, 173.5, -42.0]", font_size=13, color=DARK, font_name="Consolas")

add_notes(sl,
    "This is the core code pattern for searching satellite imagery.\n"
    "- Client.open() connects to the catalog -- no authentication needed for Planetary Computer.\n"
    "- collections: the dataset name. Get the full list from the provider's website.\n"
    "- bbox: bounding box in [west, south, east, north] order, WGS84 degrees.\n"
    "- datetime: ISO format. Can be a single date or a range with /.\n"
    "- query: metadata filters. eo:cloud_cover < 10 is the most common.\n"
    "- item_collection() returns all matching scenes as a list of STAC items.\n"
    "- Each item has metadata (date, cloud cover, etc.) and links to asset files.")


# -- Slide 10: Loading Data with rasterio ------------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Loading Raster Data: rasterio")

code = (
    'import rasterio\n'
    'import numpy as np\n'
    '\n'
    '# Open a single-band GeoTIFF\n'
    'with rasterio.open("B04_red.tif") as src:\n'
    '    red = src.read(1)      # band 1 -> 2D numpy array\n'
    '    print(src.crs)         # EPSG:32759\n'
    '    print(src.shape)       # (10980, 10980)\n'
    '    print(src.bounds)      # BoundingBox(...)\n'
    '    print(src.res)         # (10.0, 10.0)\n'
    '    print(src.transform)   # Affine transform\n'
    '    profile = src.profile  # full metadata dict\n'
    '\n'
    '# red is a numpy array -- all numpy ops work!\n'
    'print(red.dtype)           # float32\n'
    'print(red.min(), red.max())\n'
    'print(np.nanmean(red))     # mean reflectance'
)
add_code_textbox(sl, 0.8, 1.4, 6.0, 5.5, code, font_size=12)

tf = add_rich_textbox(sl, 7.5, 1.5, 5.0, 5.5)
add_para(tf, "rasterio Essentials", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "GDAL wrapper for Python -- reads any raster format",
         font_size=15, color="#555555", bullet=True)
add_para(tf, ".read(band_num) returns a numpy array",
         font_size=15, color="#555555", bullet=True)
add_para(tf, ".crs -- coordinate reference system",
         font_size=15, color="#555555", bullet=True)
add_para(tf, ".shape -- (height, width) in pixels",
         font_size=15, color="#555555", bullet=True)
add_para(tf, ".bounds -- geographic extent",
         font_size=15, color="#555555", bullet=True)
add_para(tf, ".res -- pixel size (x, y)",
         font_size=15, color="#555555", bullet=True)
add_para(tf, ".transform -- pixel-to-coordinate mapping",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Key insight: once loaded, satellite data is just numpy arrays. "
             "All your numpy/scipy skills apply directly.",
         font_size=14, bold=True, color=TEAL)

add_notes(sl,
    "rasterio is the foundational raster I/O library.\n"
    "- It wraps GDAL in a Pythonic API -- much nicer than calling GDAL directly.\n"
    "- .read(1) reads band 1 into a 2D numpy array. Bands are 1-indexed!\n"
    "- The context manager (with ... as src) ensures the file is closed properly.\n"
    "- Key metadata: CRS, shape, bounds, resolution, transform.\n"
    "- Profile contains all metadata needed to write a new raster with the same properties.\n"
    "- Once data is a numpy array, all array operations work: slicing, math, statistics.\n"
    "- This is the power of Python RS: satellite data becomes array computation.")


# -- Slide 11: xarray/rioxarray approach ------------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Modern Approach: xarray + rioxarray")

code = (
    'import rioxarray\n'
    'import xarray as xr\n'
    '\n'
    '# Load a multi-band raster\n'
    'da = rioxarray.open_rasterio("scene.tif")\n'
    '\n'
    '# Explore the DataArray\n'
    'print(da.dims)       # (band, y, x)\n'
    'print(da.shape)      # (13, 10980, 10980)\n'
    'print(da.rio.crs)    # EPSG:32759\n'
    'print(da.rio.bounds())  # geographic extent\n'
    '\n'
    '# Select bands by index\n'
    'red = da.sel(band=4)    # Band 4 (Red)\n'
    'nir = da.sel(band=8)    # Band 8 (NIR)\n'
    '\n'
    '# Lazy loading with Dask (large files)\n'
    'da = rioxarray.open_rasterio(\n'
    '    "scene.tif", chunks={"x": 1024, "y": 1024}\n'
    ')'
)
add_code_textbox(sl, 0.8, 1.4, 6.0, 5.8, code, font_size=12)

tf = add_rich_textbox(sl, 7.5, 1.5, 5.0, 5.5)
add_para(tf, "Why xarray?", font_size=18, bold=True, color=TEAL)
add_para(tf, "", font_size=6)
add_para(tf, "Labeled dimensions (band, y, x) instead of integer indices",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Coordinate-aware -- select by geographic location",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Dask integration for lazy/parallel computation",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "rioxarray adds CRS, reprojection, clipping",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Think of xarray as 'pandas for N-dimensional arrays'.",
         font_size=15, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "rasterio = low-level, fine control", font_size=14, color="#888888")
add_para(tf, "xarray = high-level, labelled, scalable", font_size=14, color="#888888")
add_para(tf, "Both use numpy arrays under the hood.", font_size=14, color="#888888")

add_notes(sl,
    "xarray/rioxarray is the modern approach for multi-band raster data.\n"
    "- Labeled dimensions mean you write da.sel(band=4) instead of data[3,:,:].\n"
    "- Coordinates let you select by geographic location: da.sel(x=172.5, y=-43.5, method='nearest').\n"
    "- Dask integration: load massive scenes without running out of memory.\n"
    "  Computation is deferred until .compute() or .values is called.\n"
    "- rioxarray extends xarray with .rio accessor for CRS, reprojection, clipping.\n"
    "- In the lab, students will use both approaches to compare.\n"
    "- Recommendation: use xarray/rioxarray for multi-band analysis,\n"
    "  rasterio for single-band or when you need full metadata control.")


# -- Slide 12: rasterio vs xarray comparison (with figure) -------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "rasterio vs xarray: Side-by-Side Comparison")
add_image(sl, os.path.join(FIG_DIR, "L9_rasterio_vs_xarray.png"), 0.8, 1.3, width=11.5)
add_notes(sl,
    "Visual comparison of the two approaches.\n"
    "- Left (rasterio): more manual, band-by-band, you manage metadata yourself.\n"
    "  Good for: single-band operations, writing custom rasters, fine-grained control.\n"
    "- Right (xarray/rioxarray): labeled, CRS-aware, lazy loading.\n"
    "  Good for: multi-band analysis, time series, large datasets.\n"
    "- Both produce numpy arrays at the core -- the difference is in the API.\n"
    "- In practice, many workflows use both: rasterio for I/O, xarray for analysis.")


# -- Slide 13: Inspecting a Scene ------------------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Inspecting a Satellite Scene: The Checklist")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Before any analysis, inspect your data:", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "1. CRS -- what coordinate system?", font_size=16, color="#555555")
add_para(tf, "2. Shape -- how many pixels (rows x cols)?", font_size=16, color="#555555")
add_para(tf, "3. Resolution -- pixel size in metres?", font_size=16, color="#555555")
add_para(tf, "4. Bounds -- geographic extent?", font_size=16, color="#555555")
add_para(tf, "5. dtype -- data type (uint16, float32)?", font_size=16, color="#555555")
add_para(tf, "6. nodata -- what value represents missing pixels?", font_size=16, color="#555555")
add_para(tf, "7. Statistics -- min, max, mean, histogram", font_size=16, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Same discipline as vector data in Module 1: inspect before you analyse.",
         font_size=14, bold=True, color=RED)

code = (
    '# Inspection checklist in code\n'
    'with rasterio.open("scene.tif") as src:\n'
    '    print(f"CRS:    {src.crs}")\n'
    '    print(f"Shape:  {src.shape}")\n'
    '    print(f"Res:    {src.res}")\n'
    '    print(f"Bounds: {src.bounds}")\n'
    '    print(f"dtype:  {src.dtypes}")\n'
    '    print(f"nodata: {src.nodata}")\n'
    '    data = src.read(1)\n'
    '    print(f"Min:    {np.nanmin(data)}")\n'
    '    print(f"Max:    {np.nanmax(data)}")\n'
    '    print(f"Mean:   {np.nanmean(data):.4f}")'
)
add_code_textbox(sl, 7.0, 1.5, 5.5, 5.0, code, font_size=11)

add_notes(sl,
    "Inspection is just as important for raster data as for vector.\n"
    "- CRS: S2 data is usually in UTM zones (e.g., EPSG:32759 for Canterbury).\n"
    "- Shape: S2 10 m bands are 10980 x 10980 pixels per tile (~120 million pixels).\n"
    "- Resolution: confirms you got the right bands (10 m vs 20 m vs 60 m).\n"
    "- Bounds: check that the scene covers your study area.\n"
    "- dtype: S2 L2A reflectance is usually uint16 (scaled by 10000).\n"
    "  Divide by 10000 to get 0-1 reflectance values.\n"
    "- nodata: typically 0 for S2. Mask these out before computing statistics.\n"
    "- Statistics: quick sanity check -- are values in the expected range?")


# -- Slide 14: Building Band Composites ------------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Visualising Imagery: Band Composites")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "A band composite maps 3 bands to RGB channels.", font_size=18, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "True Colour (natural look):", font_size=16, bold=True, color=BLUE)
add_para(tf, "R = Red (B4), G = Green (B3), B = Blue (B2)",
         font_size=15, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "False Colour (vegetation):", font_size=16, bold=True, color="#28a745")
add_para(tf, "R = NIR (B8), G = Red (B4), B = Green (B3)",
         font_size=15, color="#555555")
add_para(tf, "Vegetation appears bright red/pink", font_size=14, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "SWIR Composite (moisture/geology):", font_size=16, bold=True, color="#ff9800")
add_para(tf, "R = SWIR (B12), G = NIR (B8), B = Red (B4)",
         font_size=15, color="#555555")
add_para(tf, "Highlights moisture content and bare soil", font_size=14, color="#888888")

code = (
    '# Build a true colour composite\n'
    'red = src.read(4) / 10000   # scale to 0-1\n'
    'green = src.read(3) / 10000\n'
    'blue = src.read(2) / 10000\n'
    '\n'
    '# Stack into RGB array\n'
    'rgb = np.stack([red, green, blue], axis=-1)\n'
    '\n'
    '# Stretch for display (percentile clip)\n'
    'p2, p98 = np.percentile(rgb, [2, 98])\n'
    'rgb = np.clip((rgb - p2) / (p98 - p2), 0, 1)\n'
    '\n'
    '# Display\n'
    'plt.imshow(rgb)\n'
    'plt.title("True Colour Composite")\n'
    'plt.show()'
)
add_code_textbox(sl, 7.0, 1.5, 5.5, 5.0, code, font_size=11)

add_notes(sl,
    "Band composites are the bread and butter of satellite image visualisation.\n"
    "- True colour: what you see with your eyes. Good for context, but hides detail.\n"
    "- False colour (CIR): vegetation appears red/pink because NIR is mapped to red channel.\n"
    "  This is the classic remote sensing visualisation.\n"
    "- SWIR composite: useful for geology, moisture, burn scars.\n"
    "- The code shows the key steps: read bands, stack, stretch, display.\n"
    "- Percentile stretching (2nd to 98th percentile) is essential for good visualisation.\n"
    "  Without it, images look very dark because most reflectance values are low.\n"
    "- np.stack(axis=-1) creates a (H, W, 3) array that plt.imshow() can display as RGB.")


# -- Slide 15: True/False Colour (with figure) ------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Band Composites: True Colour vs False Colour vs SWIR")
add_image(sl, os.path.join(FIG_DIR, "L9_true_false_colour.png"), 0.8, 1.3, width=11.5)
add_textbox(sl, 0.8, 6.3, 11.5, 0.5,
            "Same synthetic scene, three different band composites. "
            "Each reveals different surface features.",
            font_size=14, color="#666666")
add_notes(sl,
    "Walk through the three composites of the synthetic scene.\n"
    "- True colour (left): looks natural. Vegetation=green, water=dark, urban=grey.\n"
    "  Limited ability to distinguish vegetation health.\n"
    "- False colour (centre): vegetation appears bright red/pink because NIR is in the red channel.\n"
    "  Healthy vegetation reflects strongly in NIR, so it appears bright.\n"
    "  Water appears very dark (low NIR reflectance).\n"
    "- SWIR composite (right): highlights moisture and geology.\n"
    "  Vegetation=green, bare soil=bright, water=dark.\n"
    "- Key message: different composites answer different questions.\n"
    "  Always choose the composite that highlights YOUR feature of interest.")


# -- Slide 16: Reprojection and Clipping ------------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Reprojection and Clipping in Python")

code_reproject = (
    '# Reproject with rioxarray\n'
    'da_nztm = da.rio.reproject("EPSG:2193")\n'
    'print(da_nztm.rio.crs)  # EPSG:2193\n'
    '\n'
    '# Reproject with rasterio\n'
    'from rasterio.warp import calculate_default_transform\n'
    'from rasterio.warp import reproject, Resampling\n'
    '# (more code required -- see lab notebook)\n'
    '\n'
    '# rioxarray is much simpler for reprojection!'
)
add_code_textbox(sl, 0.8, 1.4, 5.5, 3.5, code_reproject, font_size=12)

code_clip = (
    '# Clip to Canterbury extent\n'
    'from shapely.geometry import box\n'
    'import geopandas as gpd\n'
    '\n'
    'canterbury = box(170.5, -44.5, 173.5, -42.0)\n'
    'canterbury_gdf = gpd.GeoDataFrame(\n'
    '    geometry=[canterbury], crs="EPSG:4326"\n'
    ').to_crs(da.rio.crs)\n'
    '\n'
    'clipped = da.rio.clip(\n'
    '    canterbury_gdf.geometry,\n'
    '    from_disk=True  # efficient for large rasters\n'
    ')'
)
add_code_textbox(sl, 7.0, 1.4, 5.5, 4.5, code_clip, font_size=12)

tf = add_rich_textbox(sl, 0.8, 5.2, 11.5, 2.0)
add_para(tf, "Rule: always reproject to a common CRS before combining datasets. "
             "Always clip to your study area to save memory and computation time.",
         font_size=16, bold=True, color=BLUE)

add_notes(sl,
    "Two essential operations for any raster workflow.\n"
    "- Reprojection: S2 data comes in UTM zones. For Canterbury, that is EPSG:32759.\n"
    "  You may need to reproject to NZTM (EPSG:2193) for NZ-specific analysis.\n"
    "  rioxarray makes this a one-liner: .rio.reproject('EPSG:2193').\n"
    "  rasterio requires more code (calculate_default_transform, etc.).\n"
    "- Clipping: S2 tiles are 110 km x 110 km. You rarely need the whole tile.\n"
    "  Clip to your study area to reduce data volume.\n"
    "  from_disk=True tells rioxarray to read only the clipped portion from disk.\n"
    "- Both operations preserve the CRS and transform metadata automatically.")


# -- Slide 17: Case Study: Canterbury Scene ---------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Case Study: Acquiring a Sentinel-2 Scene of Canterbury")

code = (
    'from pystac_client import Client\n'
    'import planetary_computer as pc\n'
    'import rioxarray\n'
    '\n'
    '# 1. Connect and search\n'
    'catalog = Client.open(\n'
    '    "https://planetarycomputer.microsoft.com/api/stac/v1",\n'
    '    modifier=pc.sign_inplace\n'
    ')\n'
    'search = catalog.search(\n'
    '    collections=["sentinel-2-l2a"],\n'
    '    bbox=[171.5, -44.0, 173.0, -43.0],  # Canterbury\n'
    '    datetime="2024-02-01/2024-02-28",\n'
    '    query={"eo:cloud_cover": {"lt": 5}},\n'
    ')\n'
    'items = search.item_collection()\n'
    'best = sorted(items, key=lambda i: i.properties["eo:cloud_cover"])[0]\n'
    '\n'
    '# 2. Load specific bands\n'
    'red_url = best.assets["B04"].href\n'
    'nir_url = best.assets["B08"].href\n'
    'red = rioxarray.open_rasterio(red_url)\n'
    'nir = rioxarray.open_rasterio(nir_url)\n'
    '\n'
    '# 3. Compute NDVI\n'
    'ndvi = (nir - red) / (nir + red)\n'
    'ndvi.plot(cmap="RdYlGn", vmin=-1, vmax=1)\n'
    'plt.title("Canterbury NDVI")\n'
    'plt.show()'
)
add_code_textbox(sl, 0.8, 1.4, 7.5, 5.8, code, font_size=11)

tf = add_rich_textbox(sl, 8.8, 1.5, 4.0, 5.5)
add_para(tf, "Full Pipeline", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "1. Connect to Planetary Computer", font_size=14, color="#555555")
add_para(tf, "2. Search S2 L2A for Canterbury", font_size=14, color="#555555")
add_para(tf, "3. Filter by cloud cover < 5%", font_size=14, color="#555555")
add_para(tf, "4. Select best (least cloudy) scene", font_size=14, color="#555555")
add_para(tf, "5. Load Red and NIR bands", font_size=14, color="#555555")
add_para(tf, "6. Compute NDVI", font_size=14, color="#555555")
add_para(tf, "7. Visualise result", font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "~25 lines of Python to go from zero to NDVI map.",
         font_size=14, bold=True, color=TEAL)
add_para(tf, "", font_size=4)
add_para(tf, "In the lab, we use synthetic data so no internet is needed.",
         font_size=13, color="#888888")

add_notes(sl,
    "This is the culmination example -- the full pipeline in ~25 lines.\n"
    "- pc.sign_inplace is needed for Planetary Computer authentication (free, but required).\n"
    "- The search returns all matching scenes; we sort by cloud cover and take the best.\n"
    "- We load bands directly from URLs (cloud-optimised GeoTIFFs) -- no download needed.\n"
    "- NDVI is computed as a simple array operation: (nir - red) / (nir + red).\n"
    "- xarray's built-in .plot() method generates the figure automatically.\n"
    "- In the lab, students will replicate this workflow with synthetic data.\n"
    "- Advanced note: planetary_computer package handles SAS token signing for Azure Blob.")


# -- Slide 18: Common Pitfalls ---------------------------------------------
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Common Pitfalls with Satellite Imagery in Python")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.8, 5.5)
add_para(tf, "Scale Factor", font_size=18, bold=True, color=RED)
add_para(tf, "S2 L2A reflectance is stored as uint16, scaled by 10000. "
         "Divide by 10000 to get 0-1 values.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Resolution Mismatch", font_size=18, bold=True, color=RED)
add_para(tf, "B4 (10 m) and B11 (20 m) have different pixel sizes. "
         "Resample to a common resolution before band math.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Nodata Values", font_size=18, bold=True, color=RED)
add_para(tf, "Pixels outside the scene are 0, not NaN. "
         "Mask them: data = np.where(data == 0, np.nan, data)",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Memory", font_size=18, bold=True, color=RED)
add_para(tf, "A single S2 tile (all bands) is ~800 MB. "
         "Load only the bands and area you need.",
         font_size=14, color="#555555")

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "Dark/Washed-Out Images", font_size=18, bold=True, color=RED)
add_para(tf2, "Apply percentile stretching before display. "
              "Raw reflectance values are typically 0-0.3.",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "CRS Confusion", font_size=18, bold=True, color=RED)
add_para(tf2, "S2 tiles are in UTM zones, not WGS84. "
              "Canterbury is EPSG:32759 (UTM 59S). Check before combining.",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "Band Numbering", font_size=18, bold=True, color=RED)
add_para(tf2, "S2 B8=NIR, Landsat B5=NIR. "
              "Use variable names (red, nir, swir) not band numbers in your code.",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Best practice: assign bands to named variables immediately after loading.",
         font_size=14, bold=True, color=TEAL)

add_notes(sl,
    "Students will encounter every one of these in the lab.\n"
    "- Scale factor: the most common mistake. NDVI of a uint16 image gives nonsense.\n"
    "- Resolution mismatch: B4 is 10980x10980 at 10 m, B11 is 5490x5490 at 20 m.\n"
    "  Use rioxarray .rio.reproject_match() to align them.\n"
    "- Nodata: 0 is both 'no data' and potentially a valid (very dark) value. Always mask.\n"
    "- Memory: float32 S2 tile with 13 bands = ~6 GB in RAM. Use Dask or load selectively.\n"
    "- Dark images: raw reflectance is low (0-0.3 for most surfaces).\n"
    "  Without stretching, plt.imshow() maps 0-1 and the image looks almost black.\n"
    "- Band naming: always assign to descriptive variable names right after loading.")


# -- Slide 19: Summary and Key Takeaways -----------------------------------
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "KEY CONCEPTS", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Today's Takeaways", font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 3.5)
add_para(tf, "1.  Sentinel-2: 13 bands, 10-60 m resolution, 5-day revisit, free and open",
         font_size=20, color=DARK)
add_para(tf, "2.  STAC API (pystac-client) provides a standard way to search and access imagery "
             "from any provider",
         font_size=20, color=DARK)
add_para(tf, "3.  rasterio reads rasters as numpy arrays; xarray/rioxarray adds labelled "
             "dimensions and CRS awareness",
         font_size=20, color=DARK)
add_para(tf, "4.  Band composites (true colour, false colour, SWIR) reveal different surface "
             "features -- choose based on your question",
         font_size=20, color=DARK)
add_para(tf, "5.  Always inspect before analysing: CRS, shape, resolution, nodata, statistics",
         font_size=20, color=DARK)

tf2 = add_rich_textbox(sl, 0.8, 6.0, 11.5, 1.2)
add_para(tf2, "Next lecture: Spectral Indices and Image Processing -- computing NDVI, NDWI, NBR, "
              "cloud masking, compositing, and zonal statistics.",
         font_size=16, color="#555555")

add_notes(sl,
    "Five takeaways aligned to the learning objectives.\n"
    "1. Mission knowledge: Sentinel-2 characteristics and when to use it vs Landsat.\n"
    "2. Data access: STAC API is the modern way to find satellite data.\n"
    "3. Tools: rasterio for low-level, xarray/rioxarray for high-level raster I/O.\n"
    "4. Visualisation: band composites are not just pretty pictures -- they reveal features.\n"
    "5. Discipline: inspect your data before doing anything with it.\n\n"
    "Next lecture goes deeper into analysis: spectral indices, cloud masking, compositing.")


# -- Slide 20: Lab Preview --------------------------------------------------
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.0, 11.5, 0.6, "LAB 9 PREVIEW", font_size=20, bold=True,
            color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0,
            "Satellite Imagery Fundamentals in Python",
            font_size=32, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)

tf = add_rich_textbox(sl, 2.0, 3.5, 9.0, 3.5)
add_para(tf, "Create synthetic multi-band satellite data (numpy arrays)",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Inspect bands: shape, dtype, statistics, histograms",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Build true colour and false colour composites",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Reproject and clip to Canterbury extent",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Exercise: create a custom band composite",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Notes on adapting code for real Planetary Computer access",
         font_size=18, color=TEAL, bullet=True)

add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "Open the Jupyter notebook: Lab9_Satellite_Imagery_Python.ipynb",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Preview the lab so students know what to expect.\n"
    "- All data is synthetic -- no internet required.\n"
    "- They will create multi-band arrays that simulate real satellite data.\n"
    "- The workflow mirrors what they would do with real Planetary Computer data.\n"
    "- The custom composite exercise lets them experiment with band combinations.\n"
    "- Notes at the end show how to adapt the code for real data access.\n"
    "- Remind students to install rasterio and rioxarray before the lab.")


# -- Save the presentation --------------------------------------------------
pptx_path = os.path.join(SCRIPT_DIR, "L9_Satellite_Imagery_Fundamentals.pptx")
prs.save(pptx_path)
print(f"Saved: {pptx_path} ({len(prs.slides)} slides)")
print("Done.")
