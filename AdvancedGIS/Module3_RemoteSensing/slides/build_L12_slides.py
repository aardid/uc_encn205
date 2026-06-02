"""
Build Lecture 12: Earth Observation Workflows
Advanced GIS Module — Remote Sensing in Python (400/600-level)

Generates:
  - Figures as PNG in slides/figures/L12_*.png
  - PowerPoint: slides/L12_EO_Workflows.pptx (~20 slides)

Prerequisites: Students completed L9-L11 (satellite imagery, spectral indices,
cloud masking, zonal stats, change detection).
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

def fig_tiling():
    """Large raster split into processing tiles."""
    fig, axes = plt.subplots(1, 2, figsize=(14, 5.5))

    # Left: full raster
    np.random.seed(10)
    full = np.random.rand(40, 60)
    from scipy.ndimage import gaussian_filter
    full = gaussian_filter(full, sigma=5)

    axes[0].imshow(full, cmap="YlGn", aspect="auto")
    axes[0].set_title("Full Raster (too large for memory)", fontsize=13,
                      fontweight="bold", color=BLUE)
    axes[0].set_xlabel("Columns (e.g., 100,000 pixels)")
    axes[0].set_ylabel("Rows")

    # Right: tiled version with grid lines
    axes[1].imshow(full, cmap="YlGn", aspect="auto")
    # Draw tile boundaries
    for x in [0, 20, 40, 60]:
        axes[1].axvline(x - 0.5, color="white", linewidth=3)
    for y in [0, 20, 40]:
        axes[1].axhline(y - 0.5, color="white", linewidth=3)

    # Label tiles
    tile_labels = [
        (10, 10, "Tile 1"), (30, 10, "Tile 2"), (50, 10, "Tile 3"),
        (10, 30, "Tile 4"), (30, 30, "Tile 5"), (50, 30, "Tile 6"),
    ]
    for x, y, label in tile_labels:
        axes[1].text(x, y, label, ha="center", va="center", fontsize=11,
                     fontweight="bold", color="white",
                     bbox=dict(boxstyle="round,pad=0.3", facecolor=BLUE, alpha=0.8))

    axes[1].set_title("Tiled Processing (fits in memory)", fontsize=13,
                      fontweight="bold", color=BLUE)
    axes[1].set_xlabel("Each tile processed independently")

    fig.suptitle("Tiling Strategy for Large Rasters", fontsize=15,
                 fontweight="bold", color=DARK, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L12_tiling.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_mosaic():
    """Tiles reassembled into seamless mosaic."""
    fig, axes = plt.subplots(1, 3, figsize=(14, 4.5))
    np.random.seed(42)

    # Create 4 tiles with slightly different values at edges
    from scipy.ndimage import gaussian_filter
    tiles = []
    for i in range(4):
        t = np.random.rand(20, 20) + i * 0.1
        t = gaussian_filter(t, sigma=3)
        tiles.append(t)

    # Show individual tiles
    tile_colors = ["Blues", "Greens", "Oranges", "Purples"]
    for i, (t, cm) in enumerate(zip(tiles, tile_colors)):
        r, c = divmod(i, 2)
        axes[0].imshow(t, cmap=cm, extent=[c * 20, (c + 1) * 20, (1 - r) * 20, (2 - r) * 20],
                       alpha=0.8)
    axes[0].set_title("Individual Tiles", fontsize=13, fontweight="bold", color=BLUE)
    axes[0].grid(True, alpha=0.3)
    axes[0].set_xlim(0, 40)
    axes[0].set_ylim(0, 40)

    # Show mosaic with seams
    mosaic_seam = np.zeros((40, 40))
    mosaic_seam[:20, :20] = tiles[0]
    mosaic_seam[:20, 20:] = tiles[1]
    mosaic_seam[20:, :20] = tiles[2]
    mosaic_seam[20:, 20:] = tiles[3]
    axes[1].imshow(mosaic_seam, cmap="viridis")
    axes[1].axvline(19.5, color="red", linewidth=2, linestyle="--")
    axes[1].axhline(19.5, color="red", linewidth=2, linestyle="--")
    axes[1].set_title("Mosaic (with seam artefacts)", fontsize=13,
                      fontweight="bold", color=RED)

    # Show blended mosaic
    mosaic_blend = gaussian_filter(mosaic_seam, sigma=1.5)
    axes[2].imshow(mosaic_blend, cmap="viridis")
    axes[2].set_title("Seamless Mosaic (blended)", fontsize=13,
                      fontweight="bold", color="#28a745")

    fig.suptitle("Mosaicking: Assembling Tiles into a Continuous Image",
                 fontsize=15, fontweight="bold", color=DARK, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L12_mosaic.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_raster_vector():
    """Raster clipped by vector polygon."""
    fig, axes = plt.subplots(1, 3, figsize=(14, 4.5))
    np.random.seed(42)

    from scipy.ndimage import gaussian_filter

    # Create raster
    raster = np.random.rand(50, 50)
    raster = gaussian_filter(raster, sigma=4)

    # Create polygon mask (simplified Canterbury shape)
    y, x = np.ogrid[:50, :50]
    polygon_mask = ((x > 10) & (x < 40) & (y > 8) & (y < 42) &
                    ~((x > 30) & (y < 15)))

    # Original raster
    axes[0].imshow(raster, cmap="YlGn")
    axes[0].set_title("Full Raster", fontsize=13, fontweight="bold", color=BLUE)
    axes[0].axis("off")

    # Raster with polygon overlay
    axes[1].imshow(raster, cmap="YlGn")
    # Draw polygon boundary
    from matplotlib.patches import Polygon as MplPoly2
    verts = [(10, 15), (30, 8), (40, 8), (40, 42), (10, 42)]
    poly = MplPoly2(verts, closed=True, fill=False, edgecolor=RED,
                    linewidth=3, linestyle="-")
    axes[1].add_patch(poly)
    axes[1].set_title("Raster + Vector Boundary", fontsize=13,
                      fontweight="bold", color=BLUE)
    axes[1].axis("off")
    axes[1].text(25, 25, "Clip region", ha="center", va="center",
                 fontsize=11, color=RED, fontweight="bold")

    # Clipped raster
    clipped = np.where(polygon_mask, raster, np.nan)
    axes[2].imshow(clipped, cmap="YlGn")
    axes[2].set_title("Clipped Raster", fontsize=13, fontweight="bold", color="#28a745")
    axes[2].axis("off")

    fig.suptitle("Raster-Vector Integration: Clipping to a Region of Interest",
                 fontsize=15, fontweight="bold", color=DARK, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L12_raster_vector.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_eo_pipeline():
    """End-to-end EO pipeline flowchart."""
    fig, ax = plt.subplots(figsize=(14, 5))
    ax.set_xlim(0, 16)
    ax.set_ylim(0, 5)
    ax.axis("off")

    # Pipeline stages
    stages = [
        (1.3, 3.5, "ACQUIRE", BLUE, "STAC API\npystac-client"),
        (4.0, 3.5, "PREPROCESS", TEAL, "Cloud mask\nAtmospheric\ncorrection"),
        (6.7, 3.5, "ANALYSE", "#e67e22", "Spectral indices\nChange detection"),
        (9.4, 3.5, "MAP", "#28a745", "Classification\nVisualisation"),
        (12.1, 3.5, "EXPORT", RED, "Cloud-Optimised\nGeoTIFF"),
        (14.5, 3.5, "SHARE", "#6c757d", "Web map\nReport"),
    ]

    for x, y, label, color, detail in stages:
        # Main box
        box = FancyBboxPatch((x - 1.0, y - 0.5), 2.0, 1.0,
                             boxstyle="round,pad=0.12", facecolor=color,
                             edgecolor="white", linewidth=2, alpha=0.9)
        ax.add_patch(box)
        ax.text(x, y, label, ha="center", va="center", fontsize=12,
                fontweight="bold", color="white")
        # Detail below
        ax.text(x, y - 1.0, detail, ha="center", va="top", fontsize=9,
                color="#555555", linespacing=1.3)

    # Arrows
    for i in range(len(stages) - 1):
        x1 = stages[i][0] + 1.0
        x2 = stages[i + 1][0] - 1.0
        ax.annotate("", xy=(x2, 3.5), xytext=(x1, 3.5),
                     arrowprops=dict(arrowstyle="-|>", color="#555555", lw=2))

    # Feedback loop
    ax.annotate("", xy=(4.0, 4.3), xytext=(9.4, 4.3),
                 arrowprops=dict(arrowstyle="-|>", color="#cccccc", lw=1.5,
                                 connectionstyle="arc3,rad=-0.3"))
    ax.text(6.7, 4.8, "iterate / refine", ha="center", fontsize=9,
            color="#aaaaaa", fontstyle="italic")

    ax.set_title("End-to-End Earth Observation Pipeline", fontsize=16,
                 fontweight="bold", color=BLUE, pad=10)

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L12_eo_pipeline.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_cog():
    """Cloud-Optimised GeoTIFF structure diagram."""
    fig, ax = plt.subplots(figsize=(10, 6))
    ax.set_xlim(0, 12)
    ax.set_ylim(0, 8)
    ax.axis("off")

    # File structure
    ax.text(6, 7.5, "Cloud-Optimised GeoTIFF (COG)", ha="center", fontsize=16,
            fontweight="bold", color=BLUE)

    # Header section
    header = FancyBboxPatch((1, 5.8), 10, 1.2, boxstyle="round,pad=0.1",
                            facecolor=TEAL, edgecolor="white", linewidth=2, alpha=0.9)
    ax.add_patch(header)
    ax.text(6, 6.4, "HTTP Header (metadata, offsets, CRS)", ha="center",
            fontsize=13, fontweight="bold", color="white")

    # Overview levels
    for i, (y, label, w, color) in enumerate([
        (4.8, "Overview 1 (1/8 resolution)", 3, "#6c757d"),
        (3.8, "Overview 2 (1/4 resolution)", 5, "#888888"),
        (2.8, "Overview 3 (1/2 resolution)", 7, "#aaaaaa"),
        (1.8, "Full Resolution Tiles", 10, BLUE),
    ]):
        box = FancyBboxPatch((6 - w / 2, y), w, 0.8, boxstyle="round,pad=0.1",
                             facecolor=color, edgecolor="white", linewidth=1.5, alpha=0.85)
        ax.add_patch(box)
        ax.text(6, y + 0.4, label, ha="center", fontsize=11, color="white", fontweight="bold")

    # Internal tiling annotation
    # Draw small grid in the full resolution section
    for gx in np.linspace(1.5, 10.5, 10):
        ax.plot([gx, gx], [1.8, 2.6], color="white", linewidth=0.5, alpha=0.5)

    # Key properties
    props = [
        "Internal tiling (256x256 or 512x512 blocks)",
        "Overviews for fast zoom-out rendering",
        "HTTP range requests: read only the tiles you need",
        "No need to download the entire file",
    ]
    for i, prop in enumerate(props):
        ax.text(6, 0.8 - i * 0.3, prop, ha="center", fontsize=10, color="#555555")

    # Arrow showing "HTTP Range Request"
    ax.annotate("HTTP Range\nRequest",
                xy=(9, 2.2), xytext=(11.5, 3.5),
                fontsize=10, fontweight="bold", color=RED,
                arrowprops=dict(arrowstyle="-|>", color=RED, lw=2),
                ha="center")

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L12_cog.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


# Generate all figures
print("Generating L12 figures...")
fig_tiling()
print("  L12_tiling.png")
fig_mosaic()
print("  L12_mosaic.png")
fig_raster_vector()
print("  L12_raster_vector.png")
fig_eo_pipeline()
print("  L12_eo_pipeline.png")
fig_cog()
print("  L12_cog.png")
print("All L12 figures generated.\n")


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
add_textbox(sl, 0.8, 0.8, 11.5, 0.8, "MODULE 3: REMOTE SENSING IN PYTHON", font_size=20,
            bold=True, color="#aabbc8", alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 1.6, 11.5, 1.2, "Earth Observation Workflows", font_size=44, bold=True,
            color=WHITE, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 3.2, 11.5, 1.0,
            "L12 — Large-Scale Processing, Mosaicking & EO Pipelines",
            font_size=28, color=TEAL, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 5.0, 11.5, 0.5,
            "University of Canterbury  |  Te Whare Wānanga o Waitaha",
            font_size=14, color="#667788")
add_textbox(sl, 0.8, 5.6, 11.5, 0.5,
            "400/600-level  |  Prerequisites: L9–11 (Imagery, Indices, Change Detection)",
            font_size=14, color="#667788")
add_notes(sl,
    "Final lecture in the Remote Sensing module.\n"
    "- Building on everything from L9-11: now we scale up.\n"
    "- How to handle large datasets that don't fit in memory.\n"
    "- How to build reusable, end-to-end EO pipelines.\n"
    "- How to export analysis-ready products for others to use.")


# ── Slide 2: Learning Objectives ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Learning Objectives")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.0)
add_para(tf, "By the end of this lecture, you will be able to:", font_size=20, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1.  Implement tiling and chunked computation strategies for processing "
             "rasters that exceed available memory",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2.  Use dask for parallelised raster processing and mosaic tiles "
             "into seamless composite images",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3.  Integrate raster and vector data by clipping rasters to polygons, "
             "masking, and extracting vector-guided samples",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "4.  Build an end-to-end EO pipeline (acquire, preprocess, analyse, map, export) "
             "and export Cloud-Optimised GeoTIFFs",
         font_size=18, color="#555555")
add_notes(sl,
    "Four objectives:\n"
    "1. Apply (tiling/chunking) — practical memory management.\n"
    "2. Apply (dask/mosaicking) — parallel processing.\n"
    "3. Apply (raster-vector integration) — clipping, masking.\n"
    "4. Create (pipeline) — synthesis of all module skills.\n"
    "This lecture bridges the gap between single-scene exercises and real-world\n"
    "workflows that process hundreds of scenes.")


# ── Slide 3: The Scale Problem ──────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "The Scale Problem: Why Single-Scene Code Isn't Enough")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.5)
add_para(tf, "In L9-L11, we processed single scenes that fit in memory.", font_size=20, color=DARK)
add_para(tf, "Real-world EO tasks involve much larger datasets:", font_size=20, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "A single Sentinel-2 tile (10m, all bands): ~1 GB", font_size=17, color="#555555", bullet=True)
add_para(tf, "Canterbury region at 10m: 4–6 tiles per date", font_size=17, color="#555555", bullet=True)
add_para(tf, "Annual time series (72 dates): 300–400 GB", font_size=17, color="#555555", bullet=True)
add_para(tf, "National coverage (NZ): ~80 tiles per date, terabytes per year",
         font_size=17, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Challenges:", font_size=20, bold=True, color=BLUE)
add_para(tf, "Memory: can't load everything at once (8–16 GB laptop RAM vs terabytes of data)",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Speed: serial processing of 1000 scenes takes hours—need parallelism",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Tiles: satellite data comes in tiles that must be mosaicked",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Formats: output must be in formats others can use (COG, not raw numpy arrays)",
         font_size=16, color="#555555", bullet=True)
add_notes(sl,
    "Frame the motivation: why do we need this lecture?\n"
    "- Students have been working with single scenes in L9-11.\n"
    "- Now we scale up to real-world workflows.\n"
    "- A single Sentinel-2 tile is ~1 GB. Canterbury needs 4-6 tiles per date.\n"
    "- Annual time series: multiply by 72 revisits per year.\n"
    "- On a laptop with 16 GB RAM, you cannot load even one full year.\n"
    "- Solutions: tiling (process chunks), dask (parallel), COG (smart formats).")


# ── Slide 4: Tiling Strategies (with figure) ────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Tiling: Processing Large Rasters in Chunks")
add_image(sl, os.path.join(FIG_DIR, "L12_tiling.png"), 0.8, 1.3, width=11.5)

tf = add_rich_textbox(sl, 0.8, 5.5, 11.5, 1.5)
add_para(tf, "Split large rasters into tiles that fit in memory. Process each tile independently. "
             "Reassemble the results.",
         font_size=16, color=DARK)
add_para(tf, "Key decision: tile size. Larger = faster (fewer I/O ops). Smaller = less memory.",
         font_size=14, bold=True, color=TEAL)
add_notes(sl,
    "Tiling is the simplest strategy for large rasters.\n"
    "- Split the image into rectangular blocks (e.g., 1024x1024 pixels).\n"
    "- Process each block independently.\n"
    "- Write results block by block.\n"
    "- rasterio supports windowed reading/writing natively.\n"
    "- Tile size trade-off: larger tiles are faster (fewer reads) but use more memory.\n"
    "  Typical: 512x512 or 1024x1024 pixels.\n"
    "- Overlap: some operations (e.g., convolution) need overlapping tiles to avoid edge artefacts.")


# ── Slide 5: Tiling Code ────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Windowed Reading with rasterio")

code = (
    'import rasterio\n'
    'from rasterio.windows import Window\n'
    'import numpy as np\n'
    '\n'
    'with rasterio.open("large_raster.tif") as src:\n'
    '    profile = src.profile\n'
    '    height, width = src.height, src.width\n'
    '    tile_size = 1024\n'
    '\n'
    '    profile.update(dtype="float32")\n'
    '    with rasterio.open("output.tif", "w",\n'
    '                        **profile) as dst:\n'
    '        for row in range(0, height, tile_size):\n'
    '            for col in range(0, width, tile_size):\n'
    '                h = min(tile_size, height - row)\n'
    '                w = min(tile_size, width - col)\n'
    '                window = Window(col, row, w, h)\n'
    '\n'
    '                # Read tile\n'
    '                tile = src.read(1,\n'
    '                    window=window).astype(float)\n'
    '\n'
    '                # Process tile\n'
    '                result = compute_ndvi_tile(tile)\n'
    '\n'
    '                # Write tile\n'
    '                dst.write(result, 1,\n'
    '                          window=window)'
)
add_code_textbox(sl, 0.8, 1.4, 6.0, 5.8, code, font_size=11)

tf = add_rich_textbox(sl, 7.4, 1.5, 5.2, 5.5)
add_para(tf, "rasterio.windows.Window", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Window(col_off, row_off, width, height) defines a rectangular region "
             "within the full raster.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "src.read(band, window=w) reads only that region from disk.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "dst.write(data, band, window=w) writes only that region.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Key Advantage:", font_size=16, bold=True, color=TEAL)
add_para(tf, "Only one tile is in memory at a time. A 100 GB raster can be processed "
             "on a laptop with 4 GB of RAM.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Tip: rasterio also provides src.block_windows() to iterate over the "
             "file's internal block structure automatically.",
         font_size=13, color="#888888")
add_notes(sl,
    "rasterio windowed I/O is the fundamental technique for large raster processing.\n"
    "- Window(col_off, row_off, width, height) defines a rectangular sub-region.\n"
    "- src.read(band, window=w) reads only those pixels from disk.\n"
    "- This is a streaming approach: constant memory regardless of file size.\n"
    "- The nested for loop iterates over all tiles in row-major order.\n"
    "- Edge tiles may be smaller (handled by the min() calls).\n"
    "- src.block_windows() is an alternative that uses the file's own block layout,\n"
    "  which can be more efficient for some file formats.\n"
    "- In the lab, students will process a 4-tile synthetic Canterbury dataset.")


# ── Slide 6: Dask for Parallel Processing ───────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Dask: Parallel Raster Processing")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 2.5)
add_para(tf, "What is Dask?", font_size=20, bold=True, color=BLUE)
add_para(tf, "A Python library for parallel computing. Scales numpy/pandas "
             "operations across multiple cores (or machines).",
         font_size=15, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "For rasters: xarray + dask = lazy, chunked arrays that process in parallel.",
         font_size=15, bold=True, color=TEAL)

code = (
    'import xarray as xr\n'
    '\n'
    '# Open with dask chunking\n'
    'ds = xr.open_dataset(\n'
    '    "large_raster.nc",\n'
    '    chunks={"x": 1024, "y": 1024}\n'
    ')\n'
    '\n'
    '# Operations are lazy (not computed yet)\n'
    'ndvi = (ds.nir - ds.red) / (\n'
    '    ds.nir + ds.red + 1e-10\n'
    ')\n'
    '\n'
    '# Trigger computation (parallel)\n'
    'result = ndvi.compute()\n'
    '\n'
    '# Or save lazily (chunk by chunk)\n'
    'ndvi.to_netcdf("ndvi_output.nc")'
)
add_code_textbox(sl, 0.8, 4.2, 5.5, 3.2, code, font_size=12)

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "How Dask Works", font_size=20, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_para(tf2, "1. Chunking: the array is split into blocks (chunks)",
         font_size=15, color="#555555")
add_para(tf2, "2. Lazy evaluation: operations build a task graph, not computed immediately",
         font_size=15, color="#555555")
add_para(tf2, "3. Parallel execution: .compute() runs all tasks across CPU cores",
         font_size=15, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Advantages:", font_size=16, bold=True, color=TEAL)
add_para(tf2, "Same numpy/xarray syntax — minimal code changes",
         font_size=14, color="#555555", bullet=True)
add_para(tf2, "Automatic parallelism across cores", font_size=14, color="#555555", bullet=True)
add_para(tf2, "Memory-efficient: only one chunk in memory per core",
         font_size=14, color="#555555", bullet=True)
add_para(tf2, "Scales from laptop to cluster", font_size=14, color="#555555", bullet=True)
add_para(tf2, "", font_size=8)
add_para(tf2, "Gotcha: not all operations are chunk-safe. Whole-array reductions "
              "(e.g., percentile) may need special handling.",
         font_size=13, color=RED)
add_notes(sl,
    "Dask is the key to scaling Python EO workflows.\n"
    "- xarray + dask is the standard stack for large raster processing.\n"
    "- The code looks almost identical to regular xarray/numpy.\n"
    "- The magic: operations are lazy. ndvi = (nir - red) / (nir + red)\n"
    "  does not compute anything. It builds a task graph.\n"
    "- .compute() triggers execution across all available CPU cores.\n"
    "- .to_netcdf() saves chunk by chunk without loading the full result into memory.\n"
    "- Chunk size choice: 1024x1024 is a good default. Too small = overhead, too large = OOM.\n"
    "- Gotcha: operations that need the full array (percentile, sort) require careful handling.\n"
    "  Most element-wise operations (arithmetic, comparison) are fully chunk-safe.")


# ── Slide 7: Mosaicking (with figure) ───────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Mosaicking: Assembling Tiles into One Image")
add_image(sl, os.path.join(FIG_DIR, "L12_mosaic.png"), 0.8, 1.3, width=11.5)

tf = add_rich_textbox(sl, 0.8, 5.3, 11.5, 1.7)
add_para(tf, "Satellite images come in tiles. Mosaicking combines them into a seamless product.",
         font_size=16, color=DARK)
add_para(tf, "Handle overlaps: first, last, mean, max, or custom blending. "
             "Handle nodata: mask invalid pixels before combining.",
         font_size=14, bold=True, color=TEAL)
add_notes(sl,
    "Mosaicking is essential when your study area spans multiple satellite tiles.\n"
    "- Canterbury requires 4-6 Sentinel-2 tiles for complete coverage.\n"
    "- Overlap handling strategies:\n"
    "  'first': use the first tile encountered (fast but can show seams).\n"
    "  'last': use the last tile (same issue).\n"
    "  'mean': average overlapping pixels (smooth but can blur features).\n"
    "  'max': useful for NDVI composites (maximum greenness).\n"
    "- Nodata handling: tiles have nodata borders. Must mask before combining.\n"
    "- rasterio.merge.merge() handles all of this automatically.\n"
    "- The figure shows seam artefacts (middle) vs blended result (right).")


# ── Slide 8: Mosaicking Code ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Mosaicking in Python with rasterio")

code = (
    'from rasterio.merge import merge\n'
    'import rasterio\n'
    'import glob\n'
    '\n'
    '# List all tile files\n'
    'tile_files = glob.glob("tiles/*.tif")\n'
    '\n'
    '# Open all tiles\n'
    'datasets = [rasterio.open(f)\n'
    '            for f in tile_files]\n'
    '\n'
    '# Merge into mosaic\n'
    'mosaic, transform = merge(\n'
    '    datasets,\n'
    '    method="first",    # or "last","max"\n'
    '    nodata=0\n'
    ')\n'
    '\n'
    '# Save the mosaic\n'
    'profile = datasets[0].profile.copy()\n'
    'profile.update(\n'
    '    width=mosaic.shape[2],\n'
    '    height=mosaic.shape[1],\n'
    '    transform=transform\n'
    ')\n'
    'with rasterio.open("mosaic.tif", "w",\n'
    '                    **profile) as dst:\n'
    '    dst.write(mosaic)\n'
    '\n'
    '# Close tile datasets\n'
    'for ds in datasets:\n'
    '    ds.close()'
)
add_code_textbox(sl, 0.8, 1.4, 6.0, 5.8, code, font_size=11)

tf = add_rich_textbox(sl, 7.4, 1.5, 5.2, 5.5)
add_para(tf, "rasterio.merge.merge()", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Takes a list of open rasterio datasets and combines them into "
             "a single array + transform.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "method options:", font_size=16, bold=True, color=TEAL)
add_para(tf, "'first' — first valid pixel (fastest)", font_size=14, color="#555555")
add_para(tf, "'last' — last valid pixel", font_size=14, color="#555555")
add_para(tf, "'min' / 'max' — minimum or maximum value", font_size=14, color="#555555")
add_para(tf, "'sum' / 'count' — aggregate statistics", font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Custom method:", font_size=16, bold=True, color=TEAL)
add_para(tf, "Pass a callable for custom blending (e.g., weighted average based on distance "
             "from tile centre).",
         font_size=14, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Alternative: rioxarray.merge_arrays() for xarray datasets.",
         font_size=13, color="#888888")
add_notes(sl,
    "The rasterio merge API is straightforward.\n"
    "- glob.glob() finds all tile files. Sort them for reproducibility.\n"
    "- merge() returns a numpy array and an affine transform.\n"
    "- method='first' is fastest but may show seams if tiles have different acquisition dates.\n"
    "- method='max' is great for NDVI composites: keeps the greenest pixel.\n"
    "- Custom methods: you can pass a function that receives all overlapping values\n"
    "  and returns the output value.\n"
    "- rioxarray alternative: if working with xarray datasets, rioxarray.merge_arrays()\n"
    "  integrates more naturally with the xarray workflow.\n"
    "- In the lab, students will mosaic 4 synthetic tiles covering Canterbury.")


# ── Slide 9: Raster-Vector Integration (with figure) ────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Raster-Vector Integration: Clipping and Masking")
add_image(sl, os.path.join(FIG_DIR, "L12_raster_vector.png"), 0.8, 1.3, width=11.5)

tf = add_rich_textbox(sl, 0.8, 5.3, 11.5, 1.7)
add_para(tf, "Clip rasters to a polygon boundary to analyse only your region of interest. "
             "This reduces data volume and focuses analysis.",
         font_size=16, color=DARK)
add_para(tf, "Common operations: clip to boundary, mask by land use type, extract values at sample points.",
         font_size=14, bold=True, color=TEAL)
add_notes(sl,
    "Raster-vector integration is essential for spatial analysis.\n"
    "- Clipping: extract only the pixels within a polygon (e.g., Canterbury boundary).\n"
    "- Masking: set pixels outside the polygon to nodata.\n"
    "- Sampling: extract pixel values at GPS point locations.\n"
    "- Zonal statistics: compute mean/median/std for each polygon zone.\n"
    "  Students already did this in L10 with rasterstats.\n"
    "- The figure shows full raster, boundary overlay, and clipped result.")


# ── Slide 10: Clipping Code ─────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Clipping Rasters to Polygons in Python")

code = (
    'import rasterio\n'
    'from rasterio.mask import mask\n'
    'import geopandas as gpd\n'
    '\n'
    '# Load vector boundary\n'
    'boundary = gpd.read_file(\n'
    '    "canterbury.gpkg"\n'
    ')\n'
    '# Ensure same CRS as raster\n'
    'boundary = boundary.to_crs("EPSG:2193")\n'
    '\n'
    '# Get geometry shapes\n'
    'shapes = boundary.geometry.values\n'
    '\n'
    '# Clip raster to boundary\n'
    'with rasterio.open("mosaic.tif") as src:\n'
    '    clipped, transform = mask(\n'
    '        src,\n'
    '        shapes,\n'
    '        crop=True,       # trim extent\n'
    '        nodata=np.nan,   # fill outside\n'
    '        filled=True\n'
    '    )\n'
    '    profile = src.profile\n'
    '\n'
    '# Update profile and save\n'
    'profile.update(\n'
    '    width=clipped.shape[2],\n'
    '    height=clipped.shape[1],\n'
    '    transform=transform,\n'
    '    nodata=np.nan\n'
    ')\n'
    'with rasterio.open("clipped.tif", "w",\n'
    '                    **profile) as dst:\n'
    '    dst.write(clipped)'
)
add_code_textbox(sl, 0.8, 1.4, 6.0, 5.8, code, font_size=11)

tf = add_rich_textbox(sl, 7.4, 1.5, 5.2, 5.5)
add_para(tf, "rasterio.mask.mask()", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Clips raster to one or more polygons.", font_size=14, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "crop=True — also trims the raster extent to the polygon bounding box",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "crop=False — keeps original extent, sets outside pixels to nodata",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "nodata — value for pixels outside the polygon", font_size=14, color="#555555", bullet=True)
add_para(tf, "invert=True — mask inside the polygon instead", font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "CRS must match!", font_size=16, bold=True, color=RED)
add_para(tf, "The vector boundary must be in the same CRS as the raster. "
             "Use .to_crs() on the GeoDataFrame before clipping.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Alternative (xarray):", font_size=16, bold=True, color=TEAL)
add_para(tf, "rioxarray: ds.rio.clip(geometries)", font_size=14, color=DARK, font_name="Consolas")
add_notes(sl,
    "rasterio.mask.mask() is the standard clipping function.\n"
    "- Takes an open rasterio dataset and a list of geometry shapes.\n"
    "- Returns clipped array and updated transform.\n"
    "- crop=True is essential for reducing file size — trims to bounding box.\n"
    "- CRS matching is the most common error. Always to_crs() first.\n"
    "- rioxarray alternative: ds.rio.clip(geometries) for xarray datasets.\n"
    "  More natural in an xarray workflow.\n"
    "- In the lab, students clip their mosaic to a Canterbury boundary polygon.")


# ── Slide 11: Vector-Guided Sampling ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Vector-Guided Sampling and Zonal Statistics")

code = (
    '# Extract pixel values at point locations\n'
    'import rasterio\n'
    'import geopandas as gpd\n'
    '\n'
    'points = gpd.read_file("sample_points.gpkg")\n'
    'coords = [(p.x, p.y)\n'
    '          for p in points.geometry]\n'
    '\n'
    'with rasterio.open("ndvi.tif") as src:\n'
    '    values = [v[0] for v in\n'
    '              src.sample(coords)]\n'
    'points["ndvi"] = values\n'
    '\n'
    '# Zonal statistics by polygon\n'
    'from rasterstats import zonal_stats\n'
    '\n'
    'districts = gpd.read_file("districts.gpkg")\n'
    'stats = zonal_stats(\n'
    '    districts, "ndvi.tif",\n'
    '    stats=["mean", "std", "min", "max",\n'
    '           "median", "count"]\n'
    ')\n'
    'districts = districts.join(\n'
    '    pd.DataFrame(stats)\n'
    ')'
)
add_code_textbox(sl, 0.8, 1.4, 6.0, 5.8, code, font_size=12)

tf = add_rich_textbox(sl, 7.4, 1.5, 5.2, 5.5)
add_para(tf, "Two Integration Patterns", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "1. Point Sampling", font_size=18, bold=True, color=TEAL)
add_para(tf, "Extract raster values at point locations. "
             "Useful for training data, validation, and field comparisons.",
         font_size=14, color="#555555")
add_para(tf, "src.sample(coords) returns an iterator of values.",
         font_size=14, color=DARK, font_name="Consolas")
add_para(tf, "", font_size=6)
add_para(tf, "2. Zonal Statistics", font_size=18, bold=True, color=TEAL)
add_para(tf, "Compute statistics (mean, std, etc.) for each polygon zone. "
             "Useful for regional summaries, reporting.",
         font_size=14, color="#555555")
add_para(tf, "rasterstats.zonal_stats() handles everything.",
         font_size=14, color=DARK, font_name="Consolas")
add_para(tf, "", font_size=8)
add_para(tf, "Both patterns combine the spatial precision of rasters with the "
             "administrative boundaries of vectors.",
         font_size=14, bold=True, color="#555555")
add_notes(sl,
    "Two key raster-vector integration patterns.\n"
    "- Point sampling: extract the raster value at each point coordinate.\n"
    "  src.sample() is efficient for many points.\n"
    "  Use case: extract NDVI at field GPS points for ground-truthing.\n"
    "- Zonal statistics: compute summary stats for each polygon.\n"
    "  rasterstats handles the geometry-raster intersection internally.\n"
    "  Use case: mean NDVI per district, total burned area per region.\n"
    "- Students already used zonal_stats in L10. This slide reinforces it\n"
    "  in the context of a complete pipeline.")


# ── Slide 12: Cloud-Optimised GeoTIFF (with figure) ─────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Exporting: Cloud-Optimised GeoTIFF (COG)")
add_image(sl, os.path.join(FIG_DIR, "L12_cog.png"), 1.5, 1.3, width=10)

tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.2)
add_para(tf, "COG is the standard format for sharing analysis-ready raster products. "
             "Internal tiling + overviews enable efficient streaming over HTTP.",
         font_size=15, color=DARK)
add_notes(sl,
    "Cloud-Optimised GeoTIFF (COG) is the modern standard for sharing rasters.\n"
    "- Regular GeoTIFF: must download the entire file to read any part.\n"
    "- COG: internally tiled + overviews. Can read any tile via HTTP range request.\n"
    "- This enables: cloud-hosted rasters, web-based viewers, lazy loading.\n"
    "- Structure:\n"
    "  1. HTTP header with metadata and tile offsets.\n"
    "  2. Overview pyramid (reduced resolution copies for fast zoom-out).\n"
    "  3. Full resolution tiles (internal blocks, typically 256x256 or 512x512).\n"
    "- Creating a COG is simple with rasterio (shown in next slide).\n"
    "- All major cloud platforms (AWS, GCP, Azure) serve COGs.\n"
    "- STAC catalogues reference COGs as their primary asset format.")


# ── Slide 13: COG Export Code ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Creating a Cloud-Optimised GeoTIFF")

code = (
    'import rasterio\n'
    'from rasterio.transform import from_bounds\n'
    'import numpy as np\n'
    '\n'
    '# Write a COG with rasterio\n'
    'profile = {\n'
    '    "driver": "GTiff",\n'
    '    "dtype": "float32",\n'
    '    "width": data.shape[1],\n'
    '    "height": data.shape[0],\n'
    '    "count": 1,\n'
    '    "crs": "EPSG:2193",\n'
    '    "transform": transform,\n'
    '    # COG-specific options:\n'
    '    "tiled": True,\n'
    '    "blockxsize": 512,\n'
    '    "blockysize": 512,\n'
    '    "compress": "deflate",\n'
    '}\n'
    '\n'
    'with rasterio.open("output_cog.tif", "w",\n'
    '                    **profile) as dst:\n'
    '    dst.write(data.astype("float32"), 1)\n'
    '\n'
    '    # Add overviews\n'
    '    dst.build_overviews(\n'
    '        [2, 4, 8, 16],  # reduction factors\n'
    '        rasterio.enums.Resampling.average\n'
    '    )\n'
    '    dst.update_tags(ns="rio_overview",\n'
    '                    resampling="average")'
)
add_code_textbox(sl, 0.8, 1.4, 6.0, 5.8, code, font_size=11)

tf = add_rich_textbox(sl, 7.4, 1.5, 5.2, 5.5)
add_para(tf, "COG Recipe", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, '1. tiled=True — enable internal tiling', font_size=15, color="#555555")
add_para(tf, "2. blockxsize/blockysize — tile dimensions (512 is standard)",
         font_size=15, color="#555555")
add_para(tf, "3. compress='deflate' — lossless compression (or 'lzw')",
         font_size=15, color="#555555")
add_para(tf, "4. build_overviews() — add multi-resolution pyramid",
         font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Validation:", font_size=16, bold=True, color=TEAL)
add_para(tf, "rio cogeo validate output_cog.tif", font_size=14, color=DARK, font_name="Consolas")
add_para(tf, "", font_size=6)
add_para(tf, "Alternative: cogeo-mosaic, GDAL's COG driver, or rio-cogeo package.",
         font_size=13, color="#888888")
add_para(tf, "", font_size=8)
add_para(tf, "A well-formed COG can be served directly from S3, Azure Blob, "
             "or any HTTP server. No special software needed on the server.",
         font_size=13, bold=True, color="#555555")
add_notes(sl,
    "Creating a COG is straightforward with rasterio.\n"
    "- The key settings are tiled=True, blockxsize/blockysize, and compress.\n"
    "- build_overviews() adds the pyramid levels. [2, 4, 8, 16] means\n"
    "  1/2, 1/4, 1/8, and 1/16 resolution copies are embedded.\n"
    "- Compression: 'deflate' or 'lzw' for lossless. 'jpeg' for lossy (RGB only).\n"
    "- Validation: rio cogeo validate checks the file structure.\n"
    "- Alternative approach: write a regular GeoTIFF first, then convert:\n"
    "  rio cogeo create input.tif output_cog.tif\n"
    "- In production: AWS/Azure/GCP can serve COGs directly from object storage.\n"
    "  No tile server needed. Just a URL.")


# ── Slide 14: EO Pipeline (with figure) ─────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Building an End-to-End EO Pipeline")
add_image(sl, os.path.join(FIG_DIR, "L12_eo_pipeline.png"), 0.8, 1.3, width=11.5)

tf = add_rich_textbox(sl, 0.8, 5.0, 11.5, 2.0)
add_para(tf, "A pipeline encapsulates the full workflow as a reusable function or script. "
             "Input: parameters (dates, area, bands). Output: analysis-ready product.",
         font_size=16, color=DARK)
add_para(tf, "Good pipelines are: parameterised, reproducible, logged, and tested.",
         font_size=16, bold=True, color=TEAL)
add_notes(sl,
    "The EO pipeline diagram shows the six stages from acquisition to sharing.\n"
    "- Acquire: STAC API to find and download imagery.\n"
    "- Preprocess: cloud masking, atmospheric correction, registration.\n"
    "- Analyse: compute indices, run change detection, classify.\n"
    "- Map: create visualisations, produce classification maps.\n"
    "- Export: save as COG, netCDF, or GeoPackage.\n"
    "- Share: publish to web map, include in report, push to data portal.\n"
    "- The feedback arrow shows iteration: results may trigger reprocessing\n"
    "  with adjusted parameters.\n"
    "- In the lab, students build a complete pipeline function.")


# ── Slide 15: Pipeline Code ─────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "EO Pipeline as a Python Function")

code = (
    'def eo_pipeline(tiles, boundary, output_dir,\n'
    '                index="ndvi", n_classes=4):\n'
    '    """End-to-end EO processing pipeline.\n'
    '    \n'
    '    Parameters\n'
    '    ----------\n'
    '    tiles : list of str\n'
    '        Paths to input raster tiles.\n'
    '    boundary : GeoDataFrame\n'
    '        Region of interest polygon.\n'
    '    output_dir : str\n'
    '        Output directory.\n'
    '    index : str\n'
    '        Spectral index to compute.\n'
    '    n_classes : int\n'
    '        Number of land cover classes.\n'
    '    """\n'
    '    # 1. Mosaic tiles\n'
    '    mosaic = mosaic_tiles(tiles)\n'
    '\n'
    '    # 2. Clip to boundary\n'
    '    clipped = clip_to_boundary(mosaic,\n'
    '                               boundary)\n'
    '\n'
    '    # 3. Compute spectral index\n'
    '    index_map = compute_index(clipped,\n'
    '                              index)\n'
    '\n'
    '    # 4. Classify\n'
    '    classified = classify(index_map,\n'
    '                          n_classes)\n'
    '\n'
    '    # 5. Export as COG\n'
    '    save_cog(classified,\n'
    '             f"{output_dir}/landcover.tif")\n'
    '\n'
    '    return classified'
)
add_code_textbox(sl, 0.8, 1.4, 6.0, 5.8, code, font_size=11)

tf = add_rich_textbox(sl, 7.4, 1.5, 5.2, 5.5)
add_para(tf, "Pipeline Design Principles", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Parameterised: inputs, outputs, and options are function arguments. "
             "No hardcoded file paths.",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=4)
add_para(tf, "Modular: each step is a separate function. Easy to test, modify, or replace.",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=4)
add_para(tf, "Documented: docstring explains parameters, types, and purpose.",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=4)
add_para(tf, "Reproducible: given the same inputs, produces the same outputs.",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=4)
add_para(tf, "Logged: print or log progress at each step for debugging.",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "This pipeline pattern is the standard in professional EO teams "
             "(ESA, NASA, NIWA, GNS Science).",
         font_size=13, bold=True, color=TEAL)
add_notes(sl,
    "The pipeline function encapsulates the entire workflow.\n"
    "- Each step calls a helper function (mosaic_tiles, clip_to_boundary, etc.).\n"
    "- These helpers encapsulate the code from earlier slides.\n"
    "- The pipeline is parameterised: change the boundary, index, or n_classes\n"
    "  and get a different product without modifying the code.\n"
    "- This pattern scales from lab exercises to production systems.\n"
    "- In the lab, students will implement each helper function and assemble them.\n"
    "- The final exercise extends the pipeline to multiple time steps.")


# ── Slide 16: Case Study ────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Case Study: Annual Land Cover Composite for Canterbury")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "The Task", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Create a cloud-free, classified land cover map of the entire Canterbury "
             "region for 2024 using Sentinel-2 imagery.",
         font_size=15, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Pipeline Steps:", font_size=18, bold=True, color=TEAL)
add_para(tf, "1. Query STAC for all 2024 Sentinel-2 scenes over Canterbury (~6 tiles, ~72 dates each)",
         font_size=14, color="#555555")
add_para(tf, "2. Apply cloud mask (SCL band) to each scene", font_size=14, color="#555555")
add_para(tf, "3. Compute median composite per tile (cloud-free)", font_size=14, color="#555555")
add_para(tf, "4. Mosaic tiles into one Canterbury-wide image", font_size=14, color="#555555")
add_para(tf, "5. Clip to Canterbury boundary", font_size=14, color="#555555")
add_para(tf, "6. Compute NDVI, classify into 4 land cover types", font_size=14, color="#555555")
add_para(tf, "7. Export as COG with metadata", font_size=14, color="#555555")
add_para(tf, "8. Compute zonal statistics by district", font_size=14, color="#555555")

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "Land Cover Classes", font_size=20, bold=True, color=BLUE)
add_para(tf2, "", font_size=4)
add_para(tf2, "1. Water (NDVI < 0.0)", font_size=16, color="#0077b6")
add_para(tf2, "2. Bare / Urban (0.0 ≤ NDVI < 0.2)", font_size=16, color="#8B4513")
add_para(tf2, "3. Sparse Vegetation (0.2 ≤ NDVI < 0.5)", font_size=16, color="#e67e22")
add_para(tf2, "4. Dense Vegetation (NDVI ≥ 0.5)", font_size=16, color="#28a745")
add_para(tf2, "", font_size=8)
add_para(tf2, "Expected Results:", font_size=18, bold=True, color=TEAL)
add_para(tf2, "Canterbury plains: dense vegetation (pastoral farming)",
         font_size=14, color="#555555")
add_para(tf2, "Banks Peninsula: mix of sparse and dense vegetation",
         font_size=14, color="#555555")
add_para(tf2, "Southern Alps: bare rock / snow at high elevations",
         font_size=14, color="#555555")
add_para(tf2, "Rivers and coast: water class", font_size=14, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Processing time: ~30 min on a modern laptop with dask.",
         font_size=13, color="#888888")
add_notes(sl,
    "Canterbury land cover composite: a realistic end-to-end case study.\n"
    "- 6 tiles x 72 dates = 432 scenes to process.\n"
    "- Cloud masking + median compositing removes clouds.\n"
    "- Mosaicking + clipping produces a single Canterbury-wide image.\n"
    "- NDVI-based classification into 4 classes is simple but effective.\n"
    "- The land cover classes use standard NDVI thresholds:\n"
    "  Water < 0, Bare/Urban 0-0.2, Sparse Veg 0.2-0.5, Dense Veg > 0.5.\n"
    "- Expected patterns match Canterbury geography:\n"
    "  Canterbury Plains = dense agricultural vegetation.\n"
    "  Banks Peninsula = varied native and pastoral.\n"
    "  Southern Alps = rock, scree, snow.\n"
    "- In the lab, students simulate this with 4 synthetic tiles.")


# ── Slide 17: Compositing ───────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Temporal Compositing: Creating Cloud-Free Images")

code = (
    '# Median composite from multiple dates\n'
    'import xarray as xr\n'
    'import numpy as np\n'
    '\n'
    '# Load time series with cloud mask\n'
    'ds = xr.open_mfdataset(\n'
    '    "scenes/*.nc",\n'
    '    chunks={"x": 1024, "y": 1024}\n'
    ')\n'
    '\n'
    '# Apply cloud mask\n'
    'cloud_free = ds.where(\n'
    '    ds.scl.isin([4, 5, 6, 7])\n'
    '    # 4=veg, 5=bare, 6=water, 7=cloud-low\n'
    ')\n'
    '\n'
    '# Median composite (per pixel)\n'
    'composite = cloud_free.median(dim="time")\n'
    '\n'
    '# Maximum NDVI composite\n'
    'ndvi = (cloud_free.nir - cloud_free.red\n'
    '        ) / (cloud_free.nir + cloud_free.red)\n'
    'max_ndvi = ndvi.max(dim="time")\n'
    '\n'
    '# Save\n'
    'composite.compute().to_netcdf(\n'
    '    "composite_2024.nc")'
)
add_code_textbox(sl, 0.8, 1.4, 6.0, 5.8, code, font_size=11)

tf = add_rich_textbox(sl, 7.4, 1.5, 5.2, 5.5)
add_para(tf, "Compositing Methods", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Median composite:", font_size=16, bold=True, color=TEAL)
add_para(tf, "Pixel-wise median across all valid dates. Robust to outliers. "
             "Produces a 'typical' view.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Maximum NDVI composite:", font_size=16, bold=True, color=TEAL)
add_para(tf, "Keep the date with highest NDVI per pixel. Captures peak greenness. "
             "Used in phenology studies.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Mean composite:", font_size=16, bold=True, color=TEAL)
add_para(tf, "Pixel-wise mean. Sensitive to outliers (unmasked clouds). "
             "Use only after thorough cloud masking.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "SCL band classes for Sentinel-2:", font_size=16, bold=True, color=RED)
add_para(tf, "4=vegetation, 5=not-vegetated, 6=water, 7=unclassified. "
             "Exclude: 0=nodata, 1=saturated, 3=cloud shadow, 8-9=cloud.",
         font_size=13, color="#555555")
add_notes(sl,
    "Compositing creates cloud-free images from multiple cloudy acquisitions.\n"
    "- Median composite is the workhorse: robust to clouds that escape the mask.\n"
    "- Max NDVI composite captures peak greenness, useful for crop mapping.\n"
    "- Mean composite is simpler but less robust to outliers.\n"
    "- SCL (Scene Classification Layer) band values are the standard Sentinel-2 cloud mask.\n"
    "  Keep classes 4-7 (land surfaces). Reject 0 (nodata), 1 (saturated),\n"
    "  3 (cloud shadow), 8-9 (cloud medium/high probability).\n"
    "- dask makes this feasible: .median(dim='time') operates chunk by chunk.\n"
    "- In production, 72 dates * 6 tiles = 432 scenes. Without dask, this is impractical.")


# ── Slide 18: Putting It Together ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Module 3 Synthesis: What You Can Now Do")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "From L9–12, you have built:", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "L9: Access satellite imagery via STAC API, load and visualise with rasterio/xarray",
         font_size=15, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "L10: Compute spectral indices (NDVI, NDWI, NBR), apply cloud masks, extract zonal stats",
         font_size=15, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "L11: Detect and quantify change via differencing, thresholding, and accuracy assessment",
         font_size=15, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "L12: Scale up with tiling, dask parallelism, mosaicking, and end-to-end pipelines",
         font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Together: a complete remote sensing toolkit in Python.",
         font_size=18, bold=True, color=TEAL)

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "Real-World Applications", font_size=20, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_para(tf2, "Flood mapping: NDWI change detection + zonal stats by district",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "Fire assessment: dNBR from pre/post images + accuracy assessment",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "Urban growth: multi-year time series + classification pipeline",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "Agricultural monitoring: seasonal NDVI composites + zonal stats by farm",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "Coastal erosion: annual shoreline extraction from classified images",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "", font_size=8)
add_para(tf2, "These workflows are used by: NIWA, GNS Science, MfE, regional councils, "
              "engineering consultancies, and research labs worldwide.",
         font_size=13, bold=True, color="#555555")
add_notes(sl,
    "Synthesis slide: connect all four lectures into a coherent skill set.\n"
    "- L9: data access and loading.\n"
    "- L10: image processing and analysis.\n"
    "- L11: change detection and validation.\n"
    "- L12: scaling up and operationalisation.\n"
    "- Together: students can now build real EO applications.\n"
    "- The real-world applications are all feasible with the tools covered.\n"
    "- Professional organisations in NZ use exactly these Python tools.\n"
    "- Assignment 3 will ask students to apply these skills to Canterbury data.")


# ── Slide 19: Summary ───────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "KEY CONCEPTS", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Today's Takeaways", font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 3.5)
add_para(tf, "1.  Tiling and windowed I/O allow processing rasters larger than available memory",
         font_size=20, color=DARK)
add_para(tf, "2.  Dask + xarray provide lazy, parallel computation with familiar numpy syntax",
         font_size=20, color=DARK)
add_para(tf, "3.  Mosaicking combines satellite tiles into seamless regional products",
         font_size=20, color=DARK)
add_para(tf, "4.  Raster-vector integration (clipping, masking, zonal stats) connects imagery "
             "to administrative boundaries",
         font_size=20, color=DARK)
add_para(tf, "5.  Cloud-Optimised GeoTIFF (COG) is the standard export format for sharing "
             "analysis-ready products",
         font_size=20, color=DARK)

tf2 = add_rich_textbox(sl, 0.8, 6.0, 11.5, 1.2)
add_para(tf2, "Next: Assignment 3 — apply your remote sensing skills to a Canterbury scene. "
              "Compute spectral indices, perform change detection, and write an interpretation.",
         font_size=16, color="#555555")
add_notes(sl,
    "Five takeaways from L12.\n"
    "1. Tiling: the solution to the memory problem.\n"
    "2. Dask: the solution to the speed problem.\n"
    "3. Mosaicking: the solution to the tile boundary problem.\n"
    "4. Raster-vector: the bridge between imagery and administrative data.\n"
    "5. COG: the solution to the data sharing problem.\n\n"
    "Preview Assignment 3: students will apply all Module 3 skills.\n"
    "Part A: spectral indices. Part B: change detection. Part C: written interpretation.")


# ── Slide 20: Lab Preview ───────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.0, 11.5, 0.6, "LAB 12 PREVIEW", font_size=20, bold=True,
            color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0,
            "Earth Observation Workflows",
            font_size=32, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)

tf = add_rich_textbox(sl, 2.0, 3.5, 9.0, 3.5)
add_para(tf, "Create synthetic multi-tile raster dataset (4 tiles covering Canterbury)",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Mosaic tiles into a seamless composite using rasterio.merge",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Clip mosaic to Canterbury boundary polygon",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Compute NDVI and extract zonal statistics by district",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Build a complete pipeline function with parameterised inputs",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Exercise: extend pipeline to multiple time steps and create animation",
         font_size=18, color=TEAL, bullet=True)

add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "Open the Jupyter notebook: Lab12_EO_Workflows.ipynb",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Lab 12 preview: building a complete EO pipeline hands-on.\n"
    "- Synthetic data: 4 tiles with NIR and Red bands.\n"
    "- Students mosaic, clip, compute NDVI, and classify.\n"
    "- They build the pipeline as a reusable function.\n"
    "- Final exercise: process multiple time steps and create an animation.\n"
    "- This lab synthesises everything from Module 3.\n"
    "- Remind students about Assignment 3 deadlines.")


# ── Save ─────────────────────────────────────────────────────────────────
pptx_path = os.path.join(SCRIPT_DIR, "L12_EO_Workflows.pptx")
prs.save(pptx_path)
print(f"Saved: {pptx_path} ({len(prs.slides)} slides)")
print("Done.")
