"""
Build Lecture 1: Introduction to Programmatic Cartography
Advanced GIS Module — Programmatic Map Generation (400/600-level)

Generates:
  - Figures as PNG in slides/figures/L1_*.png
  - PowerPoint: slides/L1_Intro_Programmatic_Cartography.pptx (~20 slides)

Prerequisites: Students know GIS fundamentals (GISC101) and basic Python (ENCN205).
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

def fig_ecosystem():
    """Python geospatial stack: geopandas, matplotlib, shapely, fiona, contextily, pyproj."""
    fig, ax = plt.subplots(figsize=(10, 6))
    ax.set_xlim(0, 12)
    ax.set_ylim(0, 8)
    ax.axis("off")

    # Top tier: user-facing libraries
    top_libs = [
        (3, 6.5, "GeoPandas", BLUE, 2.2, "Spatial DataFrames\n(vector data I/O, query, overlay)"),
        (9, 6.5, "Matplotlib", RED, 2.2, "Map visualisation\n(static figures, export)"),
    ]

    # Middle tier: companions
    mid_libs = [
        (1.5, 4.2, "contextily", TEAL, 1.6, "Basemap tiles\n(OpenStreetMap, etc.)"),
        (6, 4.2, "Shapely", "#6c757d", 1.6, "Geometry objects\n(points, lines, polygons)"),
        (10.5, 4.2, "pyproj", "#6c757d", 1.6, "CRS transforms\n(reprojection)"),
    ]

    # Bottom tier: I/O
    bottom_libs = [
        (3, 2.0, "Fiona / pyogrio", "#8B4513", 2.2, "File I/O\n(Shapefile, GeoJSON, GPKG)"),
        (9, 2.0, "GDAL / OGR", "#8B4513", 2.2, "Low-level engine\n(raster + vector I/O)"),
    ]

    all_libs = top_libs + mid_libs + bottom_libs

    for x, y, name, color, width, desc in all_libs:
        box = FancyBboxPatch((x - width / 2, y - 0.4), width, 0.8,
                             boxstyle="round,pad=0.1", facecolor=color, alpha=0.85,
                             edgecolor="white", linewidth=2)
        ax.add_patch(box)
        ax.text(x, y + 0.05, name, ha="center", va="center", fontsize=12,
                fontweight="bold", color="white")
        ax.text(x, y - 0.75, desc, ha="center", va="top", fontsize=8, color="#555555")

    # Arrows: GeoPandas depends on Shapely, Fiona, pyproj
    arrow_pairs = [
        (3, 6.1, 6, 4.65),      # GeoPandas -> Shapely
        (3, 6.1, 1.5, 4.65),    # GeoPandas -> contextily (indirect)
        (3, 6.1, 10.5, 4.65),   # GeoPandas -> pyproj
        (3, 6.1, 3, 2.45),      # GeoPandas -> Fiona
        (9, 6.1, 6, 4.65),      # Matplotlib -> Shapely (rendering)
        (9, 6.1, 1.5, 4.65),    # Matplotlib -> contextily
        (3, 1.55, 9, 1.55),     # Fiona <-> GDAL (bidirectional feel)
    ]
    for x1, y1, x2, y2 in arrow_pairs:
        ax.annotate("", xy=(x2, y2), xytext=(x1, y1),
                     arrowprops=dict(arrowstyle="->", color="#cccccc", lw=1.2,
                                     connectionstyle="arc3,rad=0.08"))

    # Title
    ax.set_title("The Python Geospatial Ecosystem", fontsize=16,
                 fontweight="bold", color=BLUE, pad=15)

    # Tier labels
    ax.text(0.15, 6.9, "USER-FACING", fontsize=8, color="#999999", fontstyle="italic",
            rotation=90, va="center")
    ax.text(0.15, 4.5, "GEOMETRY &\nTILES", fontsize=7, color="#999999", fontstyle="italic",
            rotation=90, va="center", ha="center")
    ax.text(0.15, 2.2, "I/O ENGINE", fontsize=8, color="#999999", fontstyle="italic",
            rotation=90, va="center")

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L1_ecosystem.png"), dpi=200,
                bbox_inches="tight", facecolor="white", transparent=False)
    plt.close()


def fig_gui_vs_code():
    """Side-by-side comparison: GUI workflow vs code workflow."""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12, 5.5))

    # --- Left panel: GUI workflow ---
    ax1.set_xlim(0, 10)
    ax1.set_ylim(0, 10)
    ax1.axis("off")
    ax1.set_title("GUI Workflow (Click-Through)", fontsize=14, fontweight="bold",
                  color=RED, pad=10)

    gui_steps = [
        (5, 8.8, "1. Open QGIS", "#aaaaaa"),
        (5, 7.6, "2. File > Add Layer > Browse...", "#aaaaaa"),
        (5, 6.4, "3. Right-click > Properties > Style tab", "#aaaaaa"),
        (5, 5.2, "4. Change color, click Apply", "#aaaaaa"),
        (5, 4.0, "5. Project > New Print Layout", "#aaaaaa"),
        (5, 2.8, "6. Add map, title, legend, scale bar", "#aaaaaa"),
        (5, 1.6, "7. Export > Save as PNG", "#aaaaaa"),
    ]
    for x, y, text, color in gui_steps:
        box = FancyBboxPatch((0.5, y - 0.4), 9, 0.8, boxstyle="round,pad=0.1",
                             facecolor="#fff3f3", edgecolor="#ffcccc", linewidth=1.5)
        ax1.add_patch(box)
        ax1.text(x, y, text, ha="center", va="center", fontsize=10, color="#666666")

    # Drawback annotations
    ax1.text(5, 0.3, "Manual, not reproducible, hard to version-control",
             ha="center", fontsize=10, color=RED, fontstyle="italic", fontweight="bold")

    # --- Right panel: Code workflow ---
    ax2.set_xlim(0, 10)
    ax2.set_ylim(0, 10)
    ax2.axis("off")
    ax2.set_title("Code Workflow (Script)", fontsize=14, fontweight="bold",
                  color="#28a745", pad=10)

    code_lines = [
        'import geopandas as gpd',
        'import matplotlib.pyplot as plt',
        '',
        'gdf = gpd.read_file("regions.gpkg")',
        'fig, ax = plt.subplots(figsize=(10,8))',
        'gdf.plot(ax=ax, color="teal",',
        '         edgecolor="white")',
        'ax.set_title("Canterbury Regions")',
        'plt.savefig("map.png", dpi=300)',
    ]

    # Code box background
    code_box = FancyBboxPatch((0.3, 1.0), 9.4, 8.2, boxstyle="round,pad=0.15",
                              facecolor="#f0f4f0", edgecolor="#ccddcc", linewidth=1.5)
    ax2.add_patch(code_box)

    for i, line in enumerate(code_lines):
        y = 8.5 - i * 0.8
        color = "#2d5016" if line.startswith("import") else "#333333"
        if line.startswith("#"):
            color = "#999999"
        ax2.text(0.8, y, line, ha="left", va="center", fontsize=10,
                 fontfamily="monospace", color=color)

    ax2.text(5, 0.3, "Reproducible, version-controlled, automated",
             ha="center", fontsize=10, color="#28a745", fontstyle="italic", fontweight="bold")

    # VS divider concept
    fig.text(0.5, 0.5, "vs", ha="center", va="center", fontsize=28, fontweight="bold",
             color="#cccccc", transform=fig.transFigure)

    fig.suptitle("Why Maps from Code?", fontsize=16, fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L1_gui_vs_code.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_map_anatomy():
    """Annotated diagram showing components of a complete map."""
    fig, ax = plt.subplots(figsize=(10, 7))

    # Draw a mock map frame
    map_frame = MplPoly([(1, 1), (8, 1), (8, 5.5), (1, 5.5)],
                        closed=True, facecolor="#e8f4e8", edgecolor="black", linewidth=2)
    ax.add_patch(map_frame)

    # Draw some mock polygons inside the map frame
    region1 = MplPoly([(1.5, 1.5), (4, 1.5), (3.5, 3.5), (1.5, 3)],
                      facecolor="#00b4d8", edgecolor="white", linewidth=1.5, alpha=0.7)
    region2 = MplPoly([(4, 1.5), (7.5, 1.5), (7.5, 3.5), (3.5, 3.5)],
                      facecolor="#0f3460", edgecolor="white", linewidth=1.5, alpha=0.7)
    region3 = MplPoly([(1.5, 3), (3.5, 3.5), (7.5, 3.5), (7.5, 5), (1.5, 5)],
                      facecolor="#28a745", edgecolor="white", linewidth=1.5, alpha=0.7)
    for p in [region1, region2, region3]:
        ax.add_patch(p)

    # Scatter some mock earthquake dots
    np.random.seed(42)
    eq_x = np.random.uniform(2, 7, 15)
    eq_y = np.random.uniform(1.5, 5, 15)
    ax.scatter(eq_x, eq_y, c=RED, s=25, zorder=5, edgecolors="k", linewidths=0.3)

    # Title
    ax.text(4.5, 6.3, "Canterbury Earthquake Distribution", ha="center", va="center",
            fontsize=14, fontweight="bold", color=DARK)

    # Legend box
    legend_box = MplPoly([(8.3, 3.5), (9.8, 3.5), (9.8, 5.5), (8.3, 5.5)],
                         closed=True, facecolor="white", edgecolor="black", linewidth=1)
    ax.add_patch(legend_box)
    ax.text(9.05, 5.2, "Legend", ha="center", fontsize=9, fontweight="bold")
    ax.plot([8.5, 8.9], [4.9, 4.9], color=TEAL, linewidth=6, solid_capstyle="butt")
    ax.text(9.1, 4.9, "Selwyn", fontsize=7, va="center")
    ax.plot([8.5, 8.9], [4.5, 4.5], color=BLUE, linewidth=6, solid_capstyle="butt")
    ax.text(9.1, 4.5, "Chch City", fontsize=7, va="center")
    ax.plot([8.5, 8.9], [4.1, 4.1], color="#28a745", linewidth=6, solid_capstyle="butt")
    ax.text(9.1, 4.1, "Waimakariri", fontsize=7, va="center")
    ax.scatter([8.7], [3.75], c=RED, s=20, edgecolors="k", linewidths=0.3)
    ax.text(9.1, 3.75, "Earthquake", fontsize=7, va="center")

    # Scale bar
    ax.plot([1.5, 3.5], [0.6, 0.6], color="black", linewidth=2)
    ax.plot([1.5, 1.5], [0.5, 0.7], color="black", linewidth=1.5)
    ax.plot([3.5, 3.5], [0.5, 0.7], color="black", linewidth=1.5)
    ax.text(2.5, 0.35, "50 km", ha="center", fontsize=9, fontweight="bold")

    # North arrow
    ax.annotate("", xy=(8.5, 6.5), xytext=(8.5, 5.8),
                arrowprops=dict(arrowstyle="-|>", color="black", lw=2))
    ax.text(8.5, 6.65, "N", ha="center", va="bottom", fontsize=12, fontweight="bold")

    # Source / CRS label
    ax.text(4.5, 0.1, "CRS: NZGD2000 / NZTM (EPSG:2193)  |  Source: GNS Science, Stats NZ",
            ha="center", fontsize=8, color="#888888")

    # --- Annotation arrows pointing to each element ---
    annotation_style = dict(arrowstyle="-|>", color=RED, lw=1.5)

    # Title annotation
    ax.annotate("TITLE", xy=(4.5, 6.3), xytext=(0.3, 7.0),
                fontsize=11, fontweight="bold", color=RED,
                arrowprops=annotation_style)

    # Legend annotation
    ax.annotate("LEGEND", xy=(9.05, 4.5), xytext=(10.2, 4.5),
                fontsize=11, fontweight="bold", color=RED,
                arrowprops=annotation_style)

    # Scale bar annotation
    ax.annotate("SCALE BAR", xy=(2.5, 0.6), xytext=(0.3, 0.0),
                fontsize=11, fontweight="bold", color=RED,
                arrowprops=annotation_style)

    # North arrow annotation
    ax.annotate("NORTH\nARROW", xy=(8.5, 6.2), xytext=(10.2, 6.5),
                fontsize=11, fontweight="bold", color=RED,
                arrowprops=annotation_style, ha="center")

    # Data frame annotation
    ax.annotate("DATA FRAME\n(map content)", xy=(4.5, 3.2), xytext=(0.0, 3.5),
                fontsize=10, fontweight="bold", color=RED,
                arrowprops=annotation_style, ha="center")

    # CRS/source annotation
    ax.annotate("CRS & SOURCE", xy=(4.5, 0.1), xytext=(7.5, -0.5),
                fontsize=11, fontweight="bold", color=RED,
                arrowprops=annotation_style)

    ax.set_xlim(-0.5, 11)
    ax.set_ylim(-1, 7.5)
    ax.set_aspect("equal")
    ax.axis("off")
    fig.suptitle("Anatomy of a Complete Map", fontsize=16, fontweight="bold",
                 color=BLUE, y=0.98)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L1_map_anatomy.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_basic_geopandas_plot():
    """A simple geopandas-style plot of NZ regional boundaries (synthetic)."""
    from shapely.geometry import Polygon as ShapelyPoly
    import geopandas as gpd

    # Simplified Canterbury district boundaries (approximate rectangles/polygons)
    districts = {
        "Kaikoura": ShapelyPoly([(173.4, -42.1), (173.9, -42.1), (173.9, -42.6), (173.4, -42.6)]),
        "Hurunui": ShapelyPoly([(171.8, -42.5), (173.4, -42.5), (173.4, -43.0), (172.0, -43.0)]),
        "Waimakariri": ShapelyPoly([(171.9, -43.0), (172.7, -43.0), (172.7, -43.4), (171.9, -43.4)]),
        "Christchurch City": ShapelyPoly([(172.4, -43.4), (172.8, -43.4), (172.8, -43.65),
                                          (172.4, -43.65)]),
        "Selwyn": ShapelyPoly([(171.2, -43.2), (172.4, -43.2), (172.4, -43.7), (171.2, -43.7)]),
        "Ashburton": ShapelyPoly([(171.0, -43.7), (172.4, -43.7), (172.4, -44.2), (171.0, -44.2)]),
        "Timaru": ShapelyPoly([(170.8, -44.2), (171.8, -44.2), (171.8, -44.6), (170.8, -44.6)]),
    }

    gdf = gpd.GeoDataFrame(
        {"district": list(districts.keys()),
         "population": [3800, 12500, 62000, 394000, 71000, 35000, 48000]},
        geometry=list(districts.values()),
        crs="EPSG:4326"
    )

    fig, ax = plt.subplots(figsize=(8, 8))
    gdf.plot(ax=ax, column="district", cmap="Set3", edgecolor="white",
             linewidth=2, legend=True, legend_kwds={"fontsize": 9, "loc": "lower left"})

    # Add district labels
    for _, row in gdf.iterrows():
        centroid = row.geometry.centroid
        ax.text(centroid.x, centroid.y, row["district"], ha="center", va="center",
                fontsize=8, fontweight="bold", color=DARK,
                bbox=dict(boxstyle="round,pad=0.15", facecolor="white", alpha=0.7, edgecolor="none"))

    ax.set_title("Canterbury Districts\ngdf.plot(column='district', cmap='Set3')",
                 fontsize=14, fontweight="bold", color=BLUE)
    ax.set_xlabel("Longitude")
    ax.set_ylabel("Latitude")
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L1_basic_geopandas_plot.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_contextily_example():
    """Before/after: geopandas plot without and with a contextily basemap."""
    from shapely.geometry import Polygon as ShapelyPoly
    import geopandas as gpd

    # Simplified Canterbury districts (in EPSG:4326, then reproject to 3857 for tiles)
    districts = {
        "Kaikoura": ShapelyPoly([(173.4, -42.1), (173.9, -42.1), (173.9, -42.6), (173.4, -42.6)]),
        "Hurunui": ShapelyPoly([(171.8, -42.5), (173.4, -42.5), (173.4, -43.0), (172.0, -43.0)]),
        "Waimakariri": ShapelyPoly([(171.9, -43.0), (172.7, -43.0), (172.7, -43.4), (171.9, -43.4)]),
        "Christchurch City": ShapelyPoly([(172.4, -43.4), (172.8, -43.4), (172.8, -43.65),
                                          (172.4, -43.65)]),
        "Selwyn": ShapelyPoly([(171.2, -43.2), (172.4, -43.2), (172.4, -43.7), (171.2, -43.7)]),
        "Ashburton": ShapelyPoly([(171.0, -43.7), (172.4, -43.7), (172.4, -44.2), (171.0, -44.2)]),
        "Timaru": ShapelyPoly([(170.8, -44.2), (171.8, -44.2), (171.8, -44.6), (170.8, -44.6)]),
    }

    gdf = gpd.GeoDataFrame(
        {"district": list(districts.keys())},
        geometry=list(districts.values()),
        crs="EPSG:4326"
    )

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(14, 6))

    # Left: without basemap
    gdf.plot(ax=ax1, facecolor="#00b4d8", edgecolor="white", linewidth=2, alpha=0.6)
    ax1.set_title("Without Basemap", fontsize=14, fontweight="bold", color=BLUE)
    ax1.set_xlabel("Longitude")
    ax1.set_ylabel("Latitude")
    ax1.text(0.5, 0.02, "gdf.plot(ax=ax)", transform=ax1.transAxes,
             ha="center", fontsize=10, fontfamily="monospace", color="#888888")

    # Right: simulated basemap (since we cannot download tiles at build time)
    # Create a subtle terrain-like background
    np.random.seed(42)
    extent = [170.5, 174.2, -44.8, -41.8]
    terrain = np.random.rand(50, 50)
    # Smooth it
    from scipy.ndimage import gaussian_filter
    terrain = gaussian_filter(terrain, sigma=4)
    ax2.imshow(terrain, cmap="terrain", alpha=0.3, extent=extent, aspect="auto", zorder=0)
    gdf.plot(ax=ax2, facecolor="#00b4d8", edgecolor="white", linewidth=2, alpha=0.6, zorder=1)
    ax2.set_title("With Basemap (contextily)", fontsize=14, fontweight="bold", color=BLUE)
    ax2.set_xlabel("Longitude")
    ax2.set_ylabel("Latitude")
    ax2.set_xlim(extent[0], extent[1])
    ax2.set_ylim(extent[2], extent[3])
    ax2.text(0.5, 0.02, "ctx.add_basemap(ax, source=ctx.providers.OpenStreetMap.Mapnik)",
             transform=ax2.transAxes, ha="center", fontsize=8, fontfamily="monospace",
             color="#888888")

    fig.suptitle("Adding Geographic Context with contextily", fontsize=16,
                 fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L1_contextily_example.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


# Generate all figures
print("Generating figures...")
fig_ecosystem()
print("  L1_ecosystem.png")
fig_gui_vs_code()
print("  L1_gui_vs_code.png")
fig_map_anatomy()
print("  L1_map_anatomy.png")
fig_basic_geopandas_plot()
print("  L1_basic_geopandas_plot.png")
fig_contextily_example()
print("  L1_contextily_example.png")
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

    # Set background fill on the shape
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
    # Title background bar
    from pptx.util import Emu as EmuVal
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
add_textbox(sl, 0.8, 0.8, 11.5, 0.8, "ADVANCED GIS MODULE", font_size=20, bold=True,
            color="#aabbc8", alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 1.6, 11.5, 1.2, "Programmatic Map Generation", font_size=44, bold=True,
            color=WHITE, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 3.2, 11.5, 1.0, "L1 — Introduction to Programmatic Cartography",
            font_size=28, color=TEAL, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 5.0, 11.5, 0.5,
            "University of Canterbury  |  Te Whare Wānanga o Waitaha",
            font_size=14, color="#667788")
add_textbox(sl, 0.8, 5.6, 11.5, 0.5,
            "400/600-level  |  Prerequisites: GISC101, ENCN205 (Python)",
            font_size=14, color="#667788")
add_notes(sl,
    "Welcome to the Advanced GIS module on Programmatic Map Generation.\n"
    "- This module assumes you already know GIS fundamentals from GISC101.\n"
    "- It also assumes you can write basic Python from ENCN205.\n"
    "- What we are adding: the ability to generate maps entirely from code.\n"
    "- Today's lecture: WHY code-based mapping, and your first map in Python.")


# ── Slide 2: Learning Objectives ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Learning Objectives")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.0)
add_para(tf, "By the end of this lecture, you will be able to:", font_size=20, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1.  Evaluate the advantages of programmatic map generation over GUI-based "
             "workflows in terms of reproducibility, automation, and version control",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2.  Identify the core libraries in the Python geospatial ecosystem "
             "(geopandas, matplotlib, shapely, contextily, fiona) and describe their roles",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3.  Create a basic thematic map from a GeoDataFrame using .plot(), "
             "including title, legend, scale bar, north arrow, and basemap",
         font_size=18, color="#555555")
add_notes(sl,
    "Three objectives, mapped to Bloom's taxonomy:\n"
    "1. Evaluate (high-order) — why code beats clicking.\n"
    "2. Identify (knowledge) — the library landscape.\n"
    "3. Create (synthesis) — actually build a map.\n"
    "By the end of the lab, students will have completed objective 3 hands-on.")


# ── Slide 3: Why maps from code? ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Why Maps from Code?")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.5)
add_para(tf, "You already know how to make maps in QGIS and ArcGIS.", font_size=20, color=DARK)
add_para(tf, "So why write Python scripts instead of clicking through menus?", font_size=20, color=DARK)
add_para(tf, "", font_size=10)
add_para(tf, "Reproducibility — a script IS the documentation of what you did",
         font_size=18, color="#555555", bullet=True)
add_para(tf, "Version control — track changes with git, review diffs, roll back mistakes",
         font_size=18, color="#555555", bullet=True)
add_para(tf, "Automation — regenerate 500 maps for 500 sites with a for-loop",
         font_size=18, color="#555555", bullet=True)
add_para(tf, "Scalability — same script works on 1 MB or 100 GB of data",
         font_size=18, color="#555555", bullet=True)
add_para(tf, "Integration — combine mapping with analysis, statistics, and modelling in one pipeline",
         font_size=18, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "The goal: maps that are as reproducible as your analysis code.",
         font_size=18, bold=True, color=BLUE)
add_notes(sl,
    "Frame the problem: GUI workflows are fine for one-off maps, but they do not scale.\n"
    "- Ask: 'How would you regenerate last month's flood map with updated data in QGIS?'\n"
    "  Answer: repeat every click. In code: re-run the script.\n"
    "- Reproducibility is the headline argument for research and consulting alike.\n"
    "- Version control: show a git diff of a map script vs 'I changed the colors in QGIS'.\n"
    "- Automation: a consulting firm producing 200 site maps should not be clicking 200 times.")


# ── Slide 4: GUI vs Code comparison (with figure) ────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "GUI vs Code: A Side-by-Side Comparison")
add_image(sl, os.path.join(FIG_DIR, "L1_gui_vs_code.png"), 0.8, 1.3, width=11.5)
add_notes(sl,
    "Walk through both sides.\n"
    "- Left: 7 steps of clicking through QGIS to make a map.\n"
    "  If the data changes, you redo ALL of them. If a colleague needs the same map, they\n"
    "  must follow your written instructions or screen recording.\n"
    "- Right: 9 lines of Python that produce the same result.\n"
    "  If the data changes, re-run. If a colleague needs it, send the script.\n"
    "- Key phrase: 'The script is the method section of your map.'")


# ── Slide 5: Reproducibility and version control ─────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Reproducibility: Version Control for Maps")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "When maps are code, you get:", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "git diff — see exactly what changed between versions",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "git log — who changed what and when",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "git revert — undo a bad change in seconds",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "CI/CD — auto-regenerate maps when data updates",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Can you version-control a .qgz project file?",
         font_size=16, bold=True, color=RED)
add_para(tf, "Technically yes, but diffs are meaningless binary blobs.",
         font_size=14, color="#888888")

# Right side: mock git diff
code = (
    '$ git diff map_canterbury.py\n'
    '  \n'
    '- gdf.plot(color="blue")\n'
    '+ gdf.plot(color="teal",\n'
    '+          edgecolor="white",\n'
    '+          linewidth=1.5)\n'
    '  \n'
    '  # Change is documented,\n'
    '  # reviewable, reversible.'
)
add_code_textbox(sl, 7.0, 1.5, 5.5, 4.5, code, font_size=14)

add_notes(sl,
    "Concrete example of why code-based maps are superior for professional work.\n"
    "- Show the mock git diff: changing a color is one line, and the change is self-documenting.\n"
    "- In QGIS, the same change is invisible to version control.\n"
    "- For research: reviewers can inspect your map-making code.\n"
    "- For consulting: your future self can understand what you did 6 months ago.\n"
    "- CI/CD: advanced teams auto-rebuild maps nightly from updated data feeds.")


# ── Slide 6: The Python Geospatial Ecosystem (with figure) ───────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "The Python Geospatial Ecosystem")
add_image(sl, os.path.join(FIG_DIR, "L1_ecosystem.png"), 1.5, 1.3, width=10)
add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "All open-source. The same stack used by GNS Science, NIWA, and global research labs.",
            font_size=14, color="#666666")
add_notes(sl,
    "Walk through the diagram from top to bottom.\n"
    "- Top tier: GeoPandas (the pandas of spatial data) and Matplotlib (the plotting engine).\n"
    "- Middle tier: contextily (web map tiles), Shapely (geometry objects), pyproj (CRS math).\n"
    "- Bottom tier: Fiona/pyogrio and GDAL — the I/O engines that read shapefiles, GeoJSON, etc.\n"
    "- Students: you mostly interact with the top tier. The middle and bottom work behind the scenes.\n"
    "- All free, all open-source, all installable via conda or pip.")


# ── Slide 7: Key libraries: geopandas ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "GeoPandas: Spatial DataFrames")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "GeoPandas extends pandas with a geometry column.", font_size=18, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Read/write spatial files (Shapefile, GeoJSON, GeoPackage)",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Spatial operations: buffer, intersect, union, dissolve",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "CRS management: .crs, .to_crs(), .set_crs()",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Plotting: .plot() produces matplotlib figures directly",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "If you know pandas, you already know 80% of geopandas.",
         font_size=16, bold=True, color=BLUE)

code = (
    'import geopandas as gpd\n'
    '\n'
    '# Read a shapefile\n'
    'gdf = gpd.read_file("districts.shp")\n'
    '\n'
    '# Inspect\n'
    'print(gdf.crs)       # EPSG:2193\n'
    'print(gdf.shape)     # (7, 4)\n'
    'print(gdf.columns)   # [..., geometry]\n'
    '\n'
    '# Plot\n'
    'gdf.plot(column="population")'
)
add_code_textbox(sl, 7.0, 1.5, 5.5, 5.0, code, font_size=12)

add_notes(sl,
    "Key message: GeoPandas is pandas + geometry.\n"
    "- Students already know pandas from ENCN205 — same API, same indexing.\n"
    "- The geometry column is the key difference: each row has a shape.\n"
    "- .plot() is the one-line map maker — we will customise it extensively.\n"
    "- CRS management: always check .crs before doing anything spatial.")


# ── Slide 8: Key libraries: matplotlib for spatial ───────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Matplotlib: The Plotting Engine Behind Every Map")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "gdf.plot() returns a matplotlib Axes object.", font_size=18, color=DARK)
add_para(tf, "You can then add any matplotlib element:", font_size=18, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "ax.set_title() — map title", font_size=16, color="#555555", bullet=True)
add_para(tf, "ax.legend() — legend", font_size=16, color="#555555", bullet=True)
add_para(tf, "ax.annotate() — north arrow, labels", font_size=16, color="#555555", bullet=True)
add_para(tf, "ax.plot() / ax.scatter() — overlays", font_size=16, color="#555555", bullet=True)
add_para(tf, "fig.savefig() — export to PNG, PDF, SVG", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "matplotlib gives you pixel-level control over every map element.",
         font_size=16, bold=True, color=BLUE)

code = (
    'fig, ax = plt.subplots(figsize=(10, 8))\n'
    '\n'
    '# Plot the GeoDataFrame\n'
    'gdf.plot(ax=ax, color="teal",\n'
    '         edgecolor="white")\n'
    '\n'
    '# Customise the map\n'
    'ax.set_title("Canterbury Districts",\n'
    '             fontsize=16, fontweight="bold")\n'
    'ax.set_xlabel("Easting (m)")\n'
    'ax.set_ylabel("Northing (m)")\n'
    '\n'
    'fig.savefig("map.png", dpi=300)'
)
add_code_textbox(sl, 7.0, 1.5, 5.5, 5.0, code, font_size=12)

add_notes(sl,
    "The key insight: gdf.plot() produces a matplotlib axes, and everything you know\n"
    "about matplotlib applies. Title, labels, annotations, saving — all the same API.\n"
    "- fig, ax pattern is essential — always create the figure first, pass ax to .plot().\n"
    "- This gives you full control: multiple subplots, inset maps, combined figures.\n"
    "- dpi=300 for publication, dpi=150 for web, dpi=72 for quick previews.")


# ── Slide 9: Key libraries: contextily, shapely, fiona ──────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Supporting Libraries: contextily, shapely, fiona")

tf = add_rich_textbox(sl, 0.8, 1.5, 3.8, 5.5)
add_para(tf, "contextily", font_size=20, bold=True, color=TEAL)
add_para(tf, "Downloads web map tiles (OpenStreetMap, Stamen, etc.) and adds them as basemaps.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Requires EPSG:3857 or auto-reprojects.", font_size=13, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "ctx.add_basemap(ax)", font_size=13, color=DARK, font_name="Consolas")

tf2 = add_rich_textbox(sl, 5.0, 1.5, 3.8, 5.5)
add_para(tf2, "shapely", font_size=20, bold=True, color="#6c757d")
add_para(tf2, "Creates and manipulates geometry objects: Point, LineString, Polygon.",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "Used internally by GeoPandas for all geometry operations.", font_size=13, color="#888888")
add_para(tf2, "", font_size=4)
add_para(tf2, "from shapely.geometry import Point", font_size=13, color=DARK, font_name="Consolas")

tf3 = add_rich_textbox(sl, 9.2, 1.5, 3.8, 5.5)
add_para(tf3, "fiona", font_size=20, bold=True, color="#8B4513")
add_para(tf3, "Reads and writes vector file formats: Shapefile, GeoJSON, GeoPackage, KML.",
         font_size=14, color="#555555")
add_para(tf3, "", font_size=4)
add_para(tf3, "Called by gpd.read_file() under the hood.", font_size=13, color="#888888")
add_para(tf3, "", font_size=4)
add_para(tf3, "gpd.read_file(\"data.gpkg\")", font_size=13, color=DARK, font_name="Consolas")

add_notes(sl,
    "Three supporting libraries that students should know by name.\n"
    "- contextily: the basemap library. Key gotcha: data must be in EPSG:3857 for tiles.\n"
    "  contextily can auto-reproject, but students should understand why.\n"
    "- shapely: the geometry engine. Students rarely call it directly, but it powers geopandas.\n"
    "  Useful for creating custom geometries (e.g., synthetic study areas in lab exercises).\n"
    "- fiona: the file I/O engine. gpd.read_file() is just a wrapper around fiona.\n"
    "  Supports all major vector formats. pyogrio is a faster alternative in newer geopandas.")


# ── Slide 10: Loading spatial data — code example ────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Loading Spatial Data in Python")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 2.5)
add_para(tf, "GeoPandas reads all major vector formats:", font_size=18, color=DARK)
add_para(tf, "", font_size=4)
add_para(tf, "Shapefile (.shp) — legacy but universal", font_size=15, color="#555555", bullet=True)
add_para(tf, "GeoJSON (.geojson) — text-based, web-friendly", font_size=15, color="#555555", bullet=True)
add_para(tf, "GeoPackage (.gpkg) — modern standard, recommended", font_size=15, color="#555555", bullet=True)
add_para(tf, "KML (.kml) — Google Earth format", font_size=15, color="#555555", bullet=True)

code = (
    '# Read from different formats\n'
    'gdf = gpd.read_file("districts.shp")\n'
    'gdf = gpd.read_file("regions.geojson")\n'
    'gdf = gpd.read_file("canterbury.gpkg",\n'
    '                     layer="districts")\n'
    '\n'
    '# Read from URL\n'
    'url = "https://data.govt.nz/regions.geojson"\n'
    'gdf = gpd.read_file(url)\n'
    '\n'
    '# Inspect what you loaded\n'
    'print(gdf.crs)           # Check CRS\n'
    'print(gdf.shape)         # (rows, cols)\n'
    'print(gdf.geom_type)     # Point/Polygon/...\n'
    'gdf.head()               # First 5 rows'
)
add_code_textbox(sl, 0.8, 4.5, 5.5, 3.0, code, font_size=12)

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "Always check after loading:", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_para(tf2, ".crs — What coordinate reference system?", font_size=16, color="#555555", bullet=True)
add_para(tf2, ".shape — How many features and attributes?", font_size=16, color="#555555", bullet=True)
add_para(tf2, ".geom_type — Points, lines, or polygons?", font_size=16, color="#555555", bullet=True)
add_para(tf2, ".bounds / .total_bounds — Spatial extent?", font_size=16, color="#555555", bullet=True)
add_para(tf2, ".head() — Do the attributes look correct?", font_size=16, color="#555555", bullet=True)
add_para(tf2, "", font_size=10)
add_para(tf2, "Rule: never plot or analyse until you have inspected.",
         font_size=16, bold=True, color=RED)

add_notes(sl,
    "This is the first code students will actually type in the lab.\n"
    "- gpd.read_file() is the universal loader — one function for all formats.\n"
    "- Emphasise the inspection checklist: CRS, shape, geom_type, head().\n"
    "- Common gotcha: loading a CSV — gpd.read_file won't work, need points_from_xy.\n"
    "- URL loading: very useful for NZ government open data portals.")


# ── Slide 11: Your first programmatic map ────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Your First Programmatic Map: GeoDataFrame.plot()")

code = (
    'import geopandas as gpd\n'
    'import matplotlib.pyplot as plt\n'
    '\n'
    '# Load Canterbury districts\n'
    'gdf = gpd.read_file("canterbury.gpkg")\n'
    '\n'
    '# One-line map!\n'
    'gdf.plot()\n'
    'plt.show()\n'
    '\n'
    '# Better: control the figure\n'
    'fig, ax = plt.subplots(figsize=(10, 8))\n'
    'gdf.plot(ax=ax)\n'
    'ax.set_title("Canterbury Districts")\n'
    'plt.tight_layout()\n'
    'plt.show()'
)
add_code_textbox(sl, 0.8, 1.4, 5.5, 5.5, code, font_size=13)

add_image(sl, os.path.join(FIG_DIR, "L1_basic_geopandas_plot.png"), 7.0, 1.3, width=5.5)

add_notes(sl,
    "Live-code this if possible.\n"
    "- gdf.plot() with zero arguments already produces a map.\n"
    "- But it has no title, no legend, no control over figure size.\n"
    "- The fig, ax pattern gives you full control.\n"
    "- The figure on the right shows the result with district-colored polygons.\n"
    "- Students will replicate this in the lab with their own synthetic data.")


# ── Slide 12: Basic styling ──────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Basic Styling: color, linewidth, alpha")

code = (
    '# Uniform color\n'
    'gdf.plot(ax=ax, color="teal",\n'
    '         edgecolor="white", linewidth=2)\n'
    '\n'
    '# Column-based coloring (choropleth)\n'
    'gdf.plot(ax=ax, column="population",\n'
    '         cmap="YlOrRd", legend=True)\n'
    '\n'
    '# Transparency\n'
    'gdf.plot(ax=ax, alpha=0.5,\n'
    '         facecolor="blue")\n'
    '\n'
    '# Categorical colors\n'
    'gdf.plot(ax=ax, column="district",\n'
    '         cmap="Set3", categorical=True,\n'
    '         legend=True)'
)
add_code_textbox(sl, 0.8, 1.4, 5.5, 5.5, code, font_size=13)

tf = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf, "Key .plot() Parameters", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "color / facecolor — uniform fill color", font_size=15, color="#555555", bullet=True)
add_para(tf, "edgecolor — polygon border color", font_size=15, color="#555555", bullet=True)
add_para(tf, "linewidth — border thickness", font_size=15, color="#555555", bullet=True)
add_para(tf, "alpha — transparency (0 = invisible, 1 = opaque)", font_size=15, color="#555555", bullet=True)
add_para(tf, "column — attribute to map (makes a choropleth)", font_size=15, color="#555555", bullet=True)
add_para(tf, "cmap — color map ('YlOrRd', 'Blues', 'viridis', etc.)", font_size=15, color="#555555", bullet=True)
add_para(tf, "legend — show color legend (True/False)", font_size=15, color="#555555", bullet=True)
add_para(tf, "categorical — treat column as categories, not numbers", font_size=15, color="#555555", bullet=True)
add_para(tf, "figsize — (width, height) in inches", font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Tip: use named colors ('teal') or hex ('#00b4d8').",
         font_size=14, color="#888888")

add_notes(sl,
    "This is the styling toolkit. Students should bookmark this slide.\n"
    "- Uniform color: good for simple maps, overlay layers.\n"
    "- Column-based: choropleth is the workhorse of thematic mapping.\n"
    "- alpha is essential for overlaying multiple layers.\n"
    "- cmap: matplotlib has 100+ colormaps. 'viridis' is the default, perceptually uniform.\n"
    "- categorical=True is important when the column has text categories, not numbers.")


# ── Slide 13: Map anatomy (with figure) ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Map Anatomy: What Makes a Complete Map?")
add_image(sl, os.path.join(FIG_DIR, "L1_map_anatomy.png"), 1.5, 1.3, width=10)
add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "A map without these elements is a figure, not a map. "
            "Professional and academic maps require all six.",
            font_size=14, color="#666666")
add_notes(sl,
    "The six essential elements of a complete map:\n"
    "1. TITLE: what the map shows.\n"
    "2. LEGEND: what the symbols/colors mean.\n"
    "3. SCALE BAR: how to measure distances.\n"
    "4. NORTH ARROW: orientation.\n"
    "5. DATA FRAME: the actual map content.\n"
    "6. CRS & SOURCE: metadata for trust and reproducibility.\n"
    "- In a GUI, these are drag-and-drop in the print layout.\n"
    "- In code, you add each one with matplotlib calls.\n"
    "- We will implement each in the following slides.")


# ── Slide 14: Adding title and legend ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Adding Title and Legend in Code")

code_title = (
    '# Title\n'
    'ax.set_title(\n'
    '    "Canterbury Earthquake Distribution",\n'
    '    fontsize=16, fontweight="bold",\n'
    '    color="#0f3460", pad=15\n'
    ')\n'
    '\n'
    '# Subtitle (using fig.suptitle or text)\n'
    'ax.text(0.5, 1.02, "2010-2011 Sequence",\n'
    '        transform=ax.transAxes,\n'
    '        ha="center", fontsize=12,\n'
    '        color="#888888")'
)
add_code_textbox(sl, 0.8, 1.4, 5.5, 4.0, code_title, font_size=12)

code_legend = (
    '# Automatic legend (from .plot())\n'
    'gdf.plot(ax=ax, column="district",\n'
    '         legend=True,\n'
    '         legend_kwds={"fontsize": 9,\n'
    '                      "loc": "lower left",\n'
    '                      "title": "District"})\n'
    '\n'
    '# Manual legend entries\n'
    'from matplotlib.patches import Patch\n'
    'legend_elements = [\n'
    '    Patch(color="teal", label="Selwyn"),\n'
    '    Patch(color="blue", label="Chch City"),\n'
    ']\n'
    'ax.legend(handles=legend_elements)'
)
add_code_textbox(sl, 7.0, 1.4, 5.5, 5.0, code_legend, font_size=12)

add_notes(sl,
    "Two code blocks: titles and legends.\n"
    "- ax.set_title() is the simplest approach. pad= adds space above the map.\n"
    "- For subtitles, ax.text() with transAxes coordinates works well.\n"
    "- Automatic legends: set legend=True in .plot(). Use legend_kwds to customise.\n"
    "- Manual legends: create Patch objects and pass to ax.legend(). Essential when\n"
    "  overlaying multiple GeoDataFrames that each have different styling.\n"
    "- Students will practise both in the lab.")


# ── Slide 15: Adding scale bar and north arrow ───────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Adding Scale Bar and North Arrow")

code_scale = (
    '# Option A: matplotlib-scalebar\n'
    'from matplotlib_scalebar.scalebar \\\n'
    '    import ScaleBar\n'
    'ax.add_artist(\n'
    '    ScaleBar(1, location="lower right",\n'
    '             length_fraction=0.2)\n'
    ')\n'
    '\n'
    '# Option B: manual scale bar\n'
    'ax.plot([x0, x0+50000], [y0, y0],\n'
    '        color="black", linewidth=2)\n'
    'ax.text(x0+25000, y0-2000, "50 km",\n'
    '        ha="center", fontsize=9)'
)
add_code_textbox(sl, 0.8, 1.4, 5.5, 4.8, code_scale, font_size=12)

code_north = (
    '# North arrow using annotation\n'
    'x, y = 0.95, 0.95  # axes fraction\n'
    'ax.annotate(\n'
    '    "N",\n'
    '    xy=(x, y),\n'
    '    xytext=(x, y - 0.07),\n'
    '    xycoords="axes fraction",\n'
    '    textcoords="axes fraction",\n'
    '    ha="center", fontsize=14,\n'
    '    fontweight="bold",\n'
    '    arrowprops=dict(\n'
    '        arrowstyle="-|>",\n'
    '        color="black", lw=2\n'
    '    )\n'
    ')'
)
add_code_textbox(sl, 7.0, 1.4, 5.5, 5.0, code_north, font_size=12)

add_notes(sl,
    "Scale bar: two options.\n"
    "- matplotlib_scalebar is the easy way — install with pip, one line of code.\n"
    "  The '1' argument means 1 metre per data unit (for projected CRS in metres).\n"
    "- Manual: draw a line and a text label. More control, more work.\n"
    "- Scale bars only make sense in projected CRS (metres). In WGS84 (degrees),\n"
    "  the scale varies with latitude.\n\n"
    "North arrow: ax.annotate() with an arrowstyle.\n"
    "- Place it in 'axes fraction' coordinates so it stays in the same corner\n"
    "  regardless of the data extent.\n"
    "- Alternative: use a Unicode arrow character as text.")


# ── Slide 16: Adding basemaps with contextily (with figure) ─────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Adding Basemaps with contextily")
add_image(sl, os.path.join(FIG_DIR, "L1_contextily_example.png"), 0.8, 1.3, width=7.5)

code = (
    'import contextily as ctx\n'
    '\n'
    '# Must be in EPSG:3857 (Web Mercator)\n'
    'gdf_wm = gdf.to_crs(epsg=3857)\n'
    '\n'
    'fig, ax = plt.subplots(figsize=(10, 8))\n'
    'gdf_wm.plot(ax=ax, alpha=0.5,\n'
    '            edgecolor="white")\n'
    '\n'
    '# Add the basemap tiles\n'
    'ctx.add_basemap(\n'
    '    ax,\n'
    '    source=ctx.providers\\\n'
    '        .OpenStreetMap.Mapnik\n'
    ')\n'
    '\n'
    'ax.set_axis_off()  # clean look'
)
add_code_textbox(sl, 8.8, 1.4, 4.0, 5.5, code, font_size=11)

add_notes(sl,
    "contextily adds real map tiles (OpenStreetMap, satellite imagery, etc.) behind your data.\n"
    "- CRITICAL: data must be in EPSG:3857 (Web Mercator) for the tiles to align.\n"
    "  If your data is in NZTM (EPSG:2193) or WGS84 (EPSG:4326), reproject first with .to_crs().\n"
    "  Alternatively, pass crs=gdf.crs to ctx.add_basemap() and it auto-reprojects.\n"
    "- Provider options: OpenStreetMap.Mapnik, Stamen.Terrain, Stamen.Toner, Esri.WorldImagery.\n"
    "- Needs internet connection at the time of plotting.\n"
    "- set_axis_off() removes axes ticks for a cleaner cartographic look.\n"
    "- The figure shows left=no basemap, right=with basemap. Context changes everything.")


# ── Slide 17: Canterbury case study ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Putting It All Together: Canterbury Earthquake Map")

code = (
    'import geopandas as gpd\n'
    'import matplotlib.pyplot as plt\n'
    'import contextily as ctx\n'
    'from matplotlib_scalebar.scalebar import ScaleBar\n'
    '\n'
    '# Load data\n'
    'districts = gpd.read_file("canterbury.gpkg")\n'
    'quakes = gpd.read_file("earthquakes.csv")\n'
    '\n'
    '# Reproject to Web Mercator\n'
    'districts = districts.to_crs(epsg=3857)\n'
    'quakes = quakes.to_crs(epsg=3857)\n'
    '\n'
    '# Build the map\n'
    'fig, ax = plt.subplots(figsize=(12, 10))\n'
    'districts.plot(ax=ax, facecolor="none",\n'
    '               edgecolor="white", linewidth=2)\n'
    'quakes.plot(ax=ax, column="magnitude",\n'
    '            cmap="YlOrRd", markersize=10,\n'
    '            legend=True, alpha=0.6)\n'
    'ctx.add_basemap(ax, source=\n'
    '    ctx.providers.CartoDB.Positron)\n'
    '\n'
    '# Map furniture\n'
    'ax.set_title("Canterbury Earthquakes\\n"\n'
    '             "2010-2011 Sequence",\n'
    '             fontsize=16, fontweight="bold")\n'
    'ax.add_artist(ScaleBar(1))\n'
    'ax.set_axis_off()\n'
    'fig.savefig("canterbury_eq.png", dpi=300)'
)
add_code_textbox(sl, 0.8, 1.4, 6.5, 6.0, code, font_size=11)

tf = add_rich_textbox(sl, 8.0, 1.5, 4.5, 5.5)
add_para(tf, "This 30-line script:", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Loads two spatial datasets", font_size=15, color="#555555", bullet=True)
add_para(tf, "Reprojects to a common CRS", font_size=15, color="#555555", bullet=True)
add_para(tf, "Overlays points on polygons", font_size=15, color="#555555", bullet=True)
add_para(tf, "Adds a web basemap", font_size=15, color="#555555", bullet=True)
add_para(tf, "Includes title, legend, scale bar", font_size=15, color="#555555", bullet=True)
add_para(tf, "Exports at 300 DPI", font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Reproducible. Versionable. Automated.", font_size=16, bold=True, color=TEAL)
add_para(tf, "", font_size=8)
add_para(tf, "You will build this map in today's lab.", font_size=16, bold=True, color=RED)

add_notes(sl,
    "This is the culmination slide — everything from the lecture in one script.\n"
    "- Walk through the code section by section.\n"
    "- 30 lines to produce a publication-quality earthquake map.\n"
    "- The same map in QGIS would require ~20 clicks plus a print layout.\n"
    "- The code version can be rerun with new data in 2 seconds.\n"
    "- Students will build exactly this map in the lab exercise.\n"
    "- Canterbury earthquake data is emotionally meaningful — many students experienced it.")


# ── Slide 18: Common pitfalls and debugging tips ─────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Common Pitfalls and Debugging Tips")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.8, 5.5)
add_para(tf, "CRS Mismatch", font_size=18, bold=True, color=RED)
add_para(tf, "Layers don't align → check .crs on every GeoDataFrame. "
         "Use .to_crs() to reproject before plotting.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Empty Plot", font_size=18, bold=True, color=RED)
add_para(tf, "No error but blank figure → your data extent is outside the axes limits. "
         "Check .total_bounds and try ax.set_xlim/ylim.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Tiles Don't Appear", font_size=18, bold=True, color=RED)
add_para(tf, "contextily needs EPSG:3857 and an internet connection. "
         "Check both. Try crs=gdf.crs parameter.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Legend Overlaps Data", font_size=18, bold=True, color=RED)
add_para(tf, "Use legend_kwds={'loc': 'lower left'} or place legend outside with bbox_to_anchor.",
         font_size=14, color="#555555")

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "Debugging Checklist", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_para(tf2, "1. print(gdf.crs) — is it what you expect?", font_size=15, color="#555555")
add_para(tf2, "2. print(gdf.shape) — did any rows load?", font_size=15, color="#555555")
add_para(tf2, "3. print(gdf.total_bounds) — sensible extent?", font_size=15, color="#555555")
add_para(tf2, "4. gdf.plot() alone — does the data appear?", font_size=15, color="#555555")
add_para(tf2, "5. Check file path — typos are the #1 bug", font_size=15, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "When in doubt: simplify. Plot one layer at a time.",
         font_size=15, bold=True, color=TEAL)

add_notes(sl,
    "Students will hit every one of these in the lab.\n"
    "- CRS mismatch is the #1 bug. Two datasets in different CRS will plot in different\n"
    "  locations on the figure. The fix is always .to_crs().\n"
    "- Empty plot: usually means the data is in degrees but axes are in metres, or vice versa.\n"
    "- contextily tiles: need EPSG:3857 and network. On lab machines, network should be fine.\n"
    "- Debugging checklist: print these 5 things before asking for help.\n"
    "- 'Simplify' is the universal debugging strategy: if the combined plot fails,\n"
    "  plot each layer alone to find the broken one.")


# ── Slide 19: Summary and next lecture preview ───────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "KEY CONCEPTS", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Today's Takeaways", font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 3.5)
add_para(tf, "1.  Programmatic maps are reproducible, version-controlled, and automated",
         font_size=20, color=DARK)
add_para(tf, "2.  The Python stack: GeoPandas + Matplotlib + contextily + Shapely + Fiona",
         font_size=20, color=DARK)
add_para(tf, "3.  GeoDataFrame.plot() is the one-line map maker — then customise with matplotlib",
         font_size=20, color=DARK)
add_para(tf, "4.  A complete map has: title, legend, scale bar, north arrow, CRS label, source",
         font_size=20, color=DARK)
add_para(tf, "5.  contextily adds basemaps — but your data must be in EPSG:3857",
         font_size=20, color=DARK)

tf2 = add_rich_textbox(sl, 0.8, 6.0, 11.5, 1.2)
add_para(tf2, "Next lecture: Projections and CRS for Cartography — choosing the right projection "
              "for your map's purpose (equal-area, conformal, equidistant).",
         font_size=16, color="#555555")

add_notes(sl,
    "Five takeaways — each maps to a learning objective or lab task.\n"
    "1. The 'why' of programmatic cartography.\n"
    "2. The library landscape — students should know these names.\n"
    "3. .plot() is the starting point; matplotlib is the finishing tool.\n"
    "4. Six elements of a complete map — this is the checklist for every map they make.\n"
    "5. contextily's CRS requirement — the most common gotcha.\n\n"
    "Next lecture previews projections: WHY different projections exist,\n"
    "and how to choose one for a given mapping task.")


# ── Slide 20: Lab exercise preview ───────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.0, 11.5, 0.6, "LAB 1 PREVIEW", font_size=20, bold=True,
            color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0,
            "Introduction to Programmatic Cartography",
            font_size=32, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)

tf = add_rich_textbox(sl, 2.0, 3.5, 9.0, 3.5)
add_para(tf, "Build Canterbury district boundaries from synthetic geometry",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Create and style a basic map with .plot()",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Add all map elements: title, legend, scale bar, north arrow",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Generate a synthetic earthquake catalogue and overlay it",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Add a contextily basemap",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Export a publication-ready map to PNG and PDF",
         font_size=18, color=TEAL, bullet=True)

add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "Open the Jupyter notebook: Lab1_Intro_Programmatic_Cartography.ipynb",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Preview the lab so students know what to expect.\n"
    "- They will build everything from this lecture hands-on.\n"
    "- Synthetic data means no downloads or network dependencies.\n"
    "- The final exercise is a complete, publication-ready map — their first programmatic map.\n"
    "- Remind them to open the notebook and follow the instructions.")


# ── Save the presentation ────────────────────────────────────────────────
pptx_path = os.path.join(SCRIPT_DIR, "L1_Intro_Programmatic_Cartography.pptx")
prs.save(pptx_path)
print(f"Saved: {pptx_path} ({len(prs.slides)} slides)")
print("Done.")
