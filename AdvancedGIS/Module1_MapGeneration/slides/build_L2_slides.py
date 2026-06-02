"""
Build script for Lecture 2: Thematic Mapping in Python
Advanced GIS Module — ENCN404/ENCN604, University of Canterbury

Generates matplotlib figures and assembles a PowerPoint presentation
using python-pptx.

Requirements:
    pip install python-pptx matplotlib numpy geopandas mapclassify shapely

Usage:
    python build_L2_slides.py
"""

import os
import textwrap
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.cm as cm
import matplotlib.colors as mcolors
import matplotlib.patches as mpatches
import numpy as np
from shapely.geometry import Polygon, Point, box
import geopandas as gpd

try:
    import mapclassify
except ImportError:
    mapclassify = None
    print("WARNING: mapclassify not installed. Classification figure will use "
          "manual breaks.")

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor

# ---------------------------------------------------------------------------
# Style constants
# ---------------------------------------------------------------------------
BLUE = "#0f3460"
RED = "#dc3545"
TEAL = "#00b4d8"
LIGHT = "#e8f0fe"
DARK = "#1a1a2e"
WHITE = "#ffffff"
GREY = "#f5f7fa"

SLIDE_WIDTH = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)

TITLE_FONT = "Calibri"
BODY_FONT = "Calibri"
CODE_FONT = "Consolas"

FIG_DIR = Path(__file__).parent / "figures"
FIG_DIR.mkdir(parents=True, exist_ok=True)

OUTPUT_PPTX = Path(__file__).parent / "L2_Thematic_Mapping.pptx"

# ---------------------------------------------------------------------------
# Helper: synthetic Canterbury district data
# ---------------------------------------------------------------------------

def _canterbury_districts():
    """Return a GeoDataFrame of simplified Canterbury district polygons with
    population attributes.  Geometries are coarse rectangles arranged roughly
    in the shape of the Canterbury region (NZTM coordinates)."""

    districts = {
        "Kaikoura":       {"pop": 4120,  "area": 2048,  "income": 52000, "dwell": 1800,
                           "bounds": (1600000, 5280000, 1640000, 5330000)},
        "Hurunui":        {"pop": 13300, "area": 8640,  "income": 55000, "dwell": 5800,
                           "bounds": (1520000, 5230000, 1600000, 5280000)},
        "Waimakariri":    {"pop": 65000, "area": 2216,  "income": 68000, "dwell": 26000,
                           "bounds": (1540000, 5190000, 1590000, 5230000)},
        "Christchurch":   {"pop": 394000,"area": 1426,  "income": 62000, "dwell": 160000,
                           "bounds": (1550000, 5160000, 1590000, 5190000)},
        "Selwyn":         {"pop": 72000, "area": 6524,  "income": 74000, "dwell": 28000,
                           "bounds": (1480000, 5140000, 1550000, 5190000)},
        "Ashburton":      {"pop": 36200, "area": 6175,  "income": 58000, "dwell": 15000,
                           "bounds": (1460000, 5090000, 1540000, 5140000)},
        "Timaru":         {"pop": 48400, "area": 2736,  "income": 56000, "dwell": 20000,
                           "bounds": (1440000, 5040000, 1510000, 5090000)},
        "Mackenzie":      {"pop": 5140,  "area": 7440,  "income": 54000, "dwell": 2400,
                           "bounds": (1380000, 5060000, 1440000, 5120000)},
    }
    rows = []
    for name, d in districts.items():
        geom = box(*d["bounds"])
        rows.append({
            "district": name,
            "population": d["pop"],
            "area_km2": d["area"],
            "median_income": d["income"],
            "dwelling_count": d["dwell"],
            "geometry": geom,
        })
    gdf = gpd.GeoDataFrame(rows, crs="EPSG:2193")
    gdf["pop_density"] = gdf["population"] / gdf["area_km2"]
    return gdf


def _earthquake_points(n=150, seed=42):
    """Synthetic earthquake catalogue spread over Canterbury."""
    rng = np.random.default_rng(seed)
    xs = rng.uniform(1400000, 1620000, n)
    ys = rng.uniform(5040000, 5330000, n)
    mags = rng.exponential(1.0, n) + 2.0
    mags = np.clip(mags, 2.0, 7.0)
    depths = rng.uniform(5, 40, n)
    geom = [Point(x, y) for x, y in zip(xs, ys)]
    return gpd.GeoDataFrame(
        {"magnitude": mags, "depth_km": depths, "geometry": geom},
        crs="EPSG:2193",
    )

# ---------------------------------------------------------------------------
# Figure generators
# ---------------------------------------------------------------------------

def fig_classification_methods():
    """L2_classification_methods.png — 4-panel: EI, Quantile, NB, StdDev."""
    gdf = _canterbury_districts()
    col = "pop_density"

    methods = {}
    if mapclassify is not None:
        methods["Equal Interval"] = mapclassify.EqualInterval(gdf[col], k=5)
        methods["Quantile"] = mapclassify.Quantiles(gdf[col], k=5)
        methods["Natural Breaks"] = mapclassify.NaturalBreaks(gdf[col], k=5)
        methods["Std. Deviation"] = mapclassify.StdMean(gdf[col])
    else:
        # Fallback: use scheme keyword in geopandas plot
        methods = {
            "Equal Interval": "equal_interval",
            "Quantile": "quantile",
            "Natural Breaks": "naturalbreaks",
            "Std. Deviation": "equal_interval",  # placeholder
        }

    fig, axes = plt.subplots(2, 2, figsize=(12, 10))
    fig.suptitle("Classification Methods — Canterbury Population Density",
                 fontsize=15, fontweight="bold", color=DARK, y=0.98)

    for ax, (name, classifier) in zip(axes.flat, methods.items()):
        if mapclassify is not None:
            gdf["_class"] = classifier.yb.astype(str)
            gdf.plot(column="_class", cmap="YlOrRd", linewidth=0.6,
                     edgecolor="black", ax=ax, legend=True, categorical=True,
                     legend_kwds={"loc": "lower left", "fontsize": 7})
        else:
            gdf.plot(column=col, cmap="YlOrRd",
                     linewidth=0.6, edgecolor="black", ax=ax, legend=True,
                     legend_kwds={"shrink": 0.6})
        ax.set_title(name, fontsize=12, fontweight="bold", color=BLUE)
        ax.set_axis_off()

    plt.tight_layout(rect=[0, 0, 1, 0.95])
    path = FIG_DIR / "L2_classification_methods.png"
    fig.savefig(path, dpi=200, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return path


def fig_choropleth_example():
    """L2_choropleth_example.png — Canterbury districts by pop density."""
    gdf = _canterbury_districts()
    fig, ax = plt.subplots(1, 1, figsize=(8, 8))
    gdf.plot(column="pop_density", cmap="YlOrRd", linewidth=0.8,
             edgecolor="black", ax=ax, legend=True,
             legend_kwds={"label": "Population Density (people/km²)",
                          "shrink": 0.6})
    for _, row in gdf.iterrows():
        centroid = row.geometry.centroid
        ax.annotate(row["district"], xy=(centroid.x, centroid.y),
                    ha="center", va="center", fontsize=7, fontweight="bold",
                    color=DARK)
    ax.set_title("Canterbury Districts — Population Density",
                 fontsize=14, fontweight="bold", color=BLUE)
    ax.set_axis_off()
    plt.tight_layout()
    path = FIG_DIR / "L2_choropleth_example.png"
    fig.savefig(path, dpi=200, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return path


def fig_graduated_symbols():
    """L2_graduated_symbols.png — earthquake magnitudes as scaled circles."""
    gdf = _canterbury_districts()
    eq = _earthquake_points(150)

    fig, ax = plt.subplots(1, 1, figsize=(8, 8))
    gdf.plot(ax=ax, color=LIGHT, edgecolor="grey", linewidth=0.5)
    sc = ax.scatter(
        eq.geometry.x, eq.geometry.y,
        s=eq["magnitude"] ** 2 * 8,
        c=eq["magnitude"],
        cmap="YlOrRd",
        alpha=0.7,
        edgecolors="black",
        linewidths=0.3,
        zorder=5,
    )
    cbar = plt.colorbar(sc, ax=ax, shrink=0.6, label="Magnitude")
    # Legend for sizes
    for m in [3, 5, 7]:
        ax.scatter([], [], s=m ** 2 * 8, c="grey", alpha=0.7,
                   edgecolors="black", linewidths=0.3,
                   label=f"M {m}")
    ax.legend(title="Magnitude", loc="lower left", fontsize=8, framealpha=0.9)
    ax.set_title("Canterbury Earthquake Catalogue — Graduated Symbols",
                 fontsize=13, fontweight="bold", color=BLUE)
    ax.set_axis_off()
    plt.tight_layout()
    path = FIG_DIR / "L2_graduated_symbols.png"
    fig.savefig(path, dpi=200, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return path


def fig_color_palettes():
    """L2_color_palettes.png — sequential, diverging, qualitative palettes."""
    categories = {
        "Sequential": ["YlOrRd", "viridis", "plasma", "cividis", "Blues"],
        "Diverging": ["RdBu", "coolwarm", "BrBG", "PiYG", "seismic"],
        "Qualitative": ["Set2", "Paired", "tab10", "Pastel1", "Dark2"],
    }
    gradient = np.linspace(0, 1, 256).reshape(1, -1)

    fig, axes = plt.subplots(len(categories) * 5 + (len(categories) - 1),
                             1, figsize=(10, 10))
    # Flatten management
    row = 0
    for ci, (cat_name, cmaps) in enumerate(categories.items()):
        if ci > 0:
            axes[row].set_axis_off()
            row += 1
        for i, cname in enumerate(cmaps):
            ax = axes[row]
            ax.imshow(gradient, aspect="auto", cmap=plt.get_cmap(cname))
            ax.set_axis_off()
            label = f"{cat_name}: {cname}" if i == 0 else f"  {cname}"
            ax.set_title(label, fontsize=9, loc="left", color=DARK,
                         fontweight="bold" if i == 0 else "normal")
            row += 1

    fig.suptitle("Colour Palette Types for Cartography",
                 fontsize=14, fontweight="bold", color=BLUE, y=1.01)
    plt.tight_layout()
    path = FIG_DIR / "L2_color_palettes.png"
    fig.savefig(path, dpi=200, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return path


def _simulate_deuteranopia(rgb_array):
    """Rough simulation of deuteranopia (red-green colour blindness).
    Uses a simplified LMS daltonisation matrix."""
    # Simplified transformation matrix for deuteranopia
    mat = np.array([
        [0.625, 0.375, 0.0],
        [0.700, 0.300, 0.0],
        [0.0,   0.300, 0.700],
    ])
    shape = rgb_array.shape
    flat = rgb_array.reshape(-1, 3)
    transformed = flat @ mat.T
    transformed = np.clip(transformed, 0, 1)
    return transformed.reshape(shape)


def fig_colorblind_comparison():
    """L2_colorblind_comparison.png — normal vs deuteranopia simulation."""
    gdf = _canterbury_districts()

    fig, axes = plt.subplots(2, 2, figsize=(13, 10))
    fig.suptitle("Why Colourblind-Safe Palettes Matter",
                 fontsize=15, fontweight="bold", color=BLUE, y=0.98)

    # Row 0: jet (bad) — normal and simulated
    # Row 1: viridis (good) — normal and simulated
    palettes = [("jet", "jet (NOT colourblind-safe)"),
                ("viridis", "viridis (colourblind-safe)")]

    for row_idx, (cmap_name, label) in enumerate(palettes):
        # Normal vision
        ax = axes[row_idx, 0]
        gdf.plot(column="pop_density", cmap=cmap_name, linewidth=0.6,
                 edgecolor="black", ax=ax, legend=False)
        ax.set_title(f"{label} — Normal Vision", fontsize=10,
                     fontweight="bold", color=DARK)
        ax.set_axis_off()

        # Simulated deuteranopia
        ax_sim = axes[row_idx, 1]
        gdf.plot(column="pop_density", cmap=cmap_name, linewidth=0.6,
                 edgecolor="black", ax=ax_sim, legend=False)
        ax_sim.set_title(f"{label} — Deuteranopia Simulation", fontsize=10,
                         fontweight="bold", color=DARK)
        ax_sim.set_axis_off()

        # Apply colour-blind simulation to the rendered image
        fig.canvas.draw()
        # We approximate by modifying the colormap display in the right column
        # by rendering with a daltonised colormap
        n_colors = 256
        orig_cmap = plt.get_cmap(cmap_name)
        colors_rgb = orig_cmap(np.linspace(0, 1, n_colors))[:, :3]
        dalt_colors = _simulate_deuteranopia(colors_rgb)
        dalt_cmap = mcolors.ListedColormap(dalt_colors)
        ax_sim.clear()
        gdf.plot(column="pop_density", cmap=dalt_cmap, linewidth=0.6,
                 edgecolor="black", ax=ax_sim, legend=False)
        ax_sim.set_title(f"{label} — Deuteranopia Simulation", fontsize=10,
                         fontweight="bold", color=DARK)
        ax_sim.set_axis_off()

    plt.tight_layout(rect=[0, 0, 1, 0.95])
    path = FIG_DIR / "L2_colorblind_comparison.png"
    fig.savefig(path, dpi=200, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return path


def fig_multipanel_layout():
    """L2_multipanel_layout.png — 2x2 Canterbury maps, different variables."""
    gdf = _canterbury_districts()
    variables = [
        ("pop_density", "Population Density\n(people/km²)", "YlOrRd"),
        ("median_income", "Median Income ($)", "GnBu"),
        ("dwelling_count", "Dwelling Count", "PuBuGn"),
        ("population", "Total Population", "OrRd"),
    ]
    fig, axes = plt.subplots(2, 2, figsize=(13, 10))
    fig.suptitle("Canterbury Districts — Multi-Variable Comparison",
                 fontsize=15, fontweight="bold", color=BLUE, y=0.98)

    for ax, (col, title, cmap) in zip(axes.flat, variables):
        gdf.plot(column=col, cmap=cmap, linewidth=0.6,
                 edgecolor="black", ax=ax, legend=True,
                 legend_kwds={"shrink": 0.5, "label": title.split("\n")[0]})
        ax.set_title(title, fontsize=11, fontweight="bold", color=DARK)
        ax.set_axis_off()

    plt.tight_layout(rect=[0, 0, 1, 0.95])
    path = FIG_DIR / "L2_multipanel_layout.png"
    fig.savefig(path, dpi=200, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return path

# ---------------------------------------------------------------------------
# PowerPoint construction helpers
# ---------------------------------------------------------------------------

def _hex_to_rgb(hex_str):
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _add_bg(slide, hex_color):
    """Set a solid background colour on a slide."""
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = _hex_to_rgb(hex_color)


def _add_textbox(slide, left, top, width, height, text, *,
                 font_size=18, font_color=DARK, bold=False,
                 font_name=BODY_FONT, alignment=PP_ALIGN.LEFT,
                 fill_color=None, word_wrap=True):
    """Add a text box with common formatting."""
    txbox = slide.shapes.add_textbox(left, top, width, height)
    tf = txbox.text_frame
    tf.word_wrap = word_wrap
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = _hex_to_rgb(font_color)
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    if fill_color:
        txbox_fill = txbox.fill
        txbox_fill.solid()
        txbox_fill.fore_color.rgb = _hex_to_rgb(fill_color)
    return txbox


def _add_bullet_slide(slide, items, left, top, width, height, *,
                       font_size=16, font_color=DARK, spacing=Pt(6)):
    """Add a text box with bullet points."""
    txbox = slide.shapes.add_textbox(left, top, width, height)
    tf = txbox.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = item
        p.font.size = Pt(font_size)
        p.font.color.rgb = _hex_to_rgb(font_color)
        p.font.name = BODY_FONT
        p.space_after = spacing
        p.level = 0
    return txbox


def _add_code_box(slide, code, left, top, width, height, font_size=13):
    """Add a code block with monospace font and grey background."""
    txbox = slide.shapes.add_textbox(left, top, width, height)
    tf = txbox.text_frame
    tf.word_wrap = True
    # Set background
    fill = txbox.fill
    fill.solid()
    fill.fore_color.rgb = _hex_to_rgb(GREY)
    lines = code.strip().split("\n")
    for i, line in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = line
        p.font.size = Pt(font_size)
        p.font.color.rgb = _hex_to_rgb(DARK)
        p.font.name = CODE_FONT
        p.space_after = Pt(2)
    return txbox


def _add_image(slide, img_path, left, top, width=None, height=None):
    """Add an image to the slide."""
    kwargs = {"image_file": str(img_path), "left": left, "top": top}
    if width:
        kwargs["width"] = width
    if height:
        kwargs["height"] = height
    return slide.shapes.add_picture(**kwargs)


# ---------------------------------------------------------------------------
# Slide builders
# ---------------------------------------------------------------------------

def build_presentation(figure_paths):
    """Assemble the full slide deck and save to disk."""
    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT

    blank_layout = prs.slide_layouts[6]  # blank

    # ---- Slide 1: Title ----
    sl = prs.slides.add_slide(blank_layout)
    _add_bg(sl, DARK)
    _add_textbox(sl, Inches(1), Inches(2), Inches(11), Inches(1.5),
                 "L2 — Thematic Mapping in Python",
                 font_size=40, font_color=WHITE, bold=True,
                 alignment=PP_ALIGN.CENTER)
    _add_textbox(sl, Inches(1), Inches(3.8), Inches(11), Inches(0.8),
                 "Advanced GIS — Programmatic Map Generation",
                 font_size=22, font_color=TEAL, bold=False,
                 alignment=PP_ALIGN.CENTER)
    _add_textbox(sl, Inches(1), Inches(4.8), Inches(11), Inches(0.6),
                 "ENCN404 / ENCN604  |  University of Canterbury",
                 font_size=16, font_color=WHITE, bold=False,
                 alignment=PP_ALIGN.CENTER)

    # ---- Slide 2: Learning Objectives ----
    sl = prs.slides.add_slide(blank_layout)
    _add_bg(sl, WHITE)
    _add_textbox(sl, Inches(0.6), Inches(0.4), Inches(12), Inches(0.8),
                 "Learning Objectives", font_size=30, font_color=BLUE,
                 bold=True)
    objectives = [
        "Create choropleth maps programmatically using geopandas",
        "Apply and compare classification schemes (Equal Interval, Quantile, "
        "Natural Breaks, Fisher-Jenks, Std Deviation) via mapclassify",
        "Generate graduated and proportional symbol maps for point data",
        "Select appropriate colour palettes: sequential, diverging, qualitative",
        "Design colourblind-safe maps using perceptually uniform palettes",
        "Build multi-panel map layouts with matplotlib subplots",
    ]
    _add_bullet_slide(sl, objectives,
                      Inches(0.8), Inches(1.5), Inches(11), Inches(5.5),
                      font_size=18)

    # ---- Slide 3: Recap — what is thematic mapping? ----
    sl = prs.slides.add_slide(blank_layout)
    _add_bg(sl, WHITE)
    _add_textbox(sl, Inches(0.6), Inches(0.4), Inches(12), Inches(0.8),
                 "Recap: What is Thematic Mapping?",
                 font_size=30, font_color=BLUE, bold=True)
    _add_textbox(sl, Inches(0.8), Inches(1.5), Inches(5.5), Inches(1.2),
                 "From GISC101 L15 you know that thematic maps display "
                 "the spatial distribution of an attribute. Today we move "
                 "from making these in QGIS to building them "
                 "programmatically in Python.",
                 font_size=17, font_color=DARK)
    items = [
        "Choropleth — areas shaded by attribute value",
        "Graduated symbols — marker size scaled to value",
        "Proportional symbols — area directly proportional to value",
        "Dot density, isopleth, cartogram … (future lectures)",
    ]
    _add_bullet_slide(sl, items,
                      Inches(0.8), Inches(3.2), Inches(5.5), Inches(3.5),
                      font_size=16)
    # Bridge illustration — choropleth figure on right
    if "choropleth" in figure_paths:
        _add_image(sl, figure_paths["choropleth"],
                   Inches(7), Inches(1.3), width=Inches(5.8))

    # ---- Slide 4: Choropleth maps in code — basics ----
    sl = prs.slides.add_slide(blank_layout)
    _add_bg(sl, WHITE)
    _add_textbox(sl, Inches(0.6), Inches(0.4), Inches(12), Inches(0.8),
                 "Choropleth Maps in Code: The Basics",
                 font_size=30, font_color=BLUE, bold=True)
    items = [
        "A choropleth colours geographic regions by a data variable",
        "geopandas .plot(column=...) automatically creates one",
        "You control: column, colour map (cmap), classification, legend",
        "Key question: how do we divide continuous data into discrete classes?",
    ]
    _add_bullet_slide(sl, items,
                      Inches(0.8), Inches(1.5), Inches(11), Inches(3),
                      font_size=18)
    _add_textbox(sl, Inches(0.8), Inches(4.8), Inches(11), Inches(0.6),
                 "The classification scheme can dramatically change the "
                 "story your map tells.",
                 font_size=16, font_color=RED, bold=True)

    # ---- Slide 5: Code example — creating a choropleth ----
    sl = prs.slides.add_slide(blank_layout)
    _add_bg(sl, WHITE)
    _add_textbox(sl, Inches(0.6), Inches(0.4), Inches(12), Inches(0.8),
                 "Code Example: Creating a Choropleth",
                 font_size=30, font_color=BLUE, bold=True)
    code = textwrap.dedent("""\
        import geopandas as gpd
        import matplotlib.pyplot as plt

        gdf = gpd.read_file("canterbury_districts.gpkg")
        gdf["pop_density"] = gdf["population"] / gdf["area_km2"]

        fig, ax = plt.subplots(1, 1, figsize=(10, 8))
        gdf.plot(
            column="pop_density",
            cmap="YlOrRd",
            linewidth=0.8,
            edgecolor="black",
            legend=True,
            legend_kwds={"label": "Pop. Density (people/km2)"},
            ax=ax,
        )
        ax.set_title("Canterbury Population Density")
        ax.set_axis_off()
        plt.tight_layout()
        plt.savefig("choropleth.png", dpi=200)""")
    _add_code_box(sl, code, Inches(0.6), Inches(1.4), Inches(7), Inches(5.6),
                  font_size=13)
    if "choropleth" in figure_paths:
        _add_image(sl, figure_paths["choropleth"],
                   Inches(8), Inches(1.4), width=Inches(4.8))

    # ---- Slide 6: Data classification — why it matters ----
    sl = prs.slides.add_slide(blank_layout)
    _add_bg(sl, WHITE)
    _add_textbox(sl, Inches(0.6), Inches(0.4), Inches(12), Inches(0.8),
                 "Data Classification: Why It Matters",
                 font_size=30, font_color=BLUE, bold=True)
    items = [
        "Classification converts continuous data into discrete classes "
        "for visual display",
        "Different methods emphasise different patterns in the same data",
        "A poor classification can mislead — hiding or exaggerating "
        "spatial variation",
        "Always ask: what story does this classification tell?",
    ]
    _add_bullet_slide(sl, items,
                      Inches(0.8), Inches(1.6), Inches(11), Inches(4),
                      font_size=18)
    _add_textbox(sl, Inches(0.8), Inches(5.5), Inches(11), Inches(0.8),
                 "“Maps are arguments about the world.” "
                 "— Denis Wood",
                 font_size=16, font_color=TEAL, bold=True,
                 alignment=PP_ALIGN.CENTER)

    # ---- Slide 7: Classification methods overview ----
    sl = prs.slides.add_slide(blank_layout)
    _add_bg(sl, WHITE)
    _add_textbox(sl, Inches(0.6), Inches(0.4), Inches(12), Inches(0.8),
                 "Classification Methods Overview",
                 font_size=30, font_color=BLUE, bold=True)
    if "classification" in figure_paths:
        _add_image(sl, figure_paths["classification"],
                   Inches(0.5), Inches(1.3), width=Inches(12))

    # ---- Slide 8: Equal Interval vs Quantile ----
    sl = prs.slides.add_slide(blank_layout)
    _add_bg(sl, WHITE)
    _add_textbox(sl, Inches(0.6), Inches(0.4), Inches(12), Inches(0.8),
                 "Equal Interval vs Quantile",
                 font_size=30, font_color=BLUE, bold=True)
    # Left column
    _add_textbox(sl, Inches(0.6), Inches(1.5), Inches(5.5), Inches(0.5),
                 "Equal Interval", font_size=22, font_color=TEAL, bold=True)
    ei_items = [
        "Divides the data range into equal-width bins",
        "Easy to understand and interpret",
        "Best for uniformly distributed data",
        "Can produce empty classes with skewed data",
    ]
    _add_bullet_slide(sl, ei_items,
                      Inches(0.8), Inches(2.2), Inches(5.3), Inches(3.5),
                      font_size=16)
    # Right column
    _add_textbox(sl, Inches(6.8), Inches(1.5), Inches(5.5), Inches(0.5),
                 "Quantile", font_size=22, font_color=TEAL, bold=True)
    q_items = [
        "Equal number of observations in each class",
        "Guarantees visual balance across classes",
        "Can place dissimilar values in the same class",
        "Good default for many thematic maps",
    ]
    _add_bullet_slide(sl, q_items,
                      Inches(7), Inches(2.2), Inches(5.3), Inches(3.5),
                      font_size=16)

    # ---- Slide 9: Natural Breaks (Jenks) ----
    sl = prs.slides.add_slide(blank_layout)
    _add_bg(sl, WHITE)
    _add_textbox(sl, Inches(0.6), Inches(0.4), Inches(12), Inches(0.8),
                 "Natural Breaks (Jenks): The Default Choice",
                 font_size=30, font_color=BLUE, bold=True)
    items = [
        "Minimises within-class variance, maximises between-class variance",
        "Finds ‘natural’ groupings in the data distribution",
        "Also called Jenks optimisation or Fisher-Jenks",
        "mapclassify provides both NaturalBreaks and FisherJenks "
        "(exact algorithm)",
        "Good default for most thematic maps with non-uniform data",
        "Breaks are data-specific — not comparable across datasets",
    ]
    _add_bullet_slide(sl, items,
                      Inches(0.8), Inches(1.6), Inches(11), Inches(4.5),
                      font_size=18)

    # ---- Slide 10: Comparing classifications side-by-side ----
    sl = prs.slides.add_slide(blank_layout)
    _add_bg(sl, WHITE)
    _add_textbox(sl, Inches(0.6), Inches(0.4), Inches(12), Inches(0.8),
                 "Comparing Classifications Side-by-Side",
                 font_size=30, font_color=BLUE, bold=True)
    if "classification" in figure_paths:
        _add_image(sl, figure_paths["classification"],
                   Inches(0.5), Inches(1.3), width=Inches(12))

    # ---- Slide 11: Using mapclassify in Python ----
    sl = prs.slides.add_slide(blank_layout)
    _add_bg(sl, WHITE)
    _add_textbox(sl, Inches(0.6), Inches(0.4), Inches(12), Inches(0.8),
                 "Using mapclassify in Python",
                 font_size=30, font_color=BLUE, bold=True)
    code = textwrap.dedent("""\
        import mapclassify

        # Natural Breaks with 5 classes
        nb = mapclassify.NaturalBreaks(gdf["pop_density"], k=5)
        print(nb)           # shows class breaks and counts
        print(nb.bins)      # array of break values
        print(nb.yb)        # class label for each observation

        # Apply to a map via geopandas scheme= argument
        gdf.plot(
            column="pop_density",
            scheme="naturalbreaks",
            k=5,
            cmap="YlOrRd",
            legend=True,
            ax=ax,
        )

        # Or assign classes manually
        gdf["class"] = nb.yb
        gdf.plot(column="class", cmap="YlOrRd", ax=ax)""")
    _add_code_box(sl, code, Inches(0.6), Inches(1.4), Inches(8), Inches(5.6),
                  font_size=13)

    # ---- Slide 12: Graduated symbol maps — concept and code ----
    sl = prs.slides.add_slide(blank_layout)
    _add_bg(sl, WHITE)
    _add_textbox(sl, Inches(0.6), Inches(0.4), Inches(12), Inches(0.8),
                 "Graduated Symbol Maps: Concept and Code",
                 font_size=30, font_color=BLUE, bold=True)
    items = [
        "Symbol size is scaled by an attribute value",
        "Commonly used for point data (e.g. earthquake magnitudes, "
        "city populations)",
        "Use ax.scatter() with the s= parameter for size",
        "Scale as area, not radius: s = value ** 2 * scale_factor",
    ]
    _add_bullet_slide(sl, items,
                      Inches(0.8), Inches(1.5), Inches(6), Inches(3),
                      font_size=17)
    code = textwrap.dedent("""\
        ax.scatter(
            eq.geometry.x,
            eq.geometry.y,
            s=eq["magnitude"] ** 2 * 5,
            c=eq["magnitude"],
            cmap="YlOrRd",
            alpha=0.7,
            edgecolors="black",
        )""")
    _add_code_box(sl, code, Inches(0.8), Inches(4.5), Inches(5.5), Inches(2.5),
                  font_size=13)
    if "graduated" in figure_paths:
        _add_image(sl, figure_paths["graduated"],
                   Inches(7.2), Inches(1.3), width=Inches(5.5))

    # ---- Slide 13: Proportional symbol maps ----
    sl = prs.slides.add_slide(blank_layout)
    _add_bg(sl, WHITE)
    _add_textbox(sl, Inches(0.6), Inches(0.4), Inches(12), Inches(0.8),
                 "Proportional Symbol Maps",
                 font_size=30, font_color=BLUE, bold=True)
    items = [
        "Symbol area is directly proportional to the data value",
        "Distinguished from graduated symbols: proportional uses a "
        "continuous scale, graduated uses discrete size classes",
        "Matplotlib scatter s= is already in points², so for "
        "proportional mapping:",
        "  s = value / max_value * max_size",
        "Good for showing magnitude at point locations",
        "Avoid: over-plotting in dense areas, very small symbols for "
        "low values",
    ]
    _add_bullet_slide(sl, items,
                      Inches(0.8), Inches(1.6), Inches(6), Inches(5),
                      font_size=17)
    if "graduated" in figure_paths:
        _add_image(sl, figure_paths["graduated"],
                   Inches(7.2), Inches(1.3), width=Inches(5.5))

    # ---- Slide 14: Colour theory for cartography ----
    sl = prs.slides.add_slide(blank_layout)
    _add_bg(sl, WHITE)
    _add_textbox(sl, Inches(0.6), Inches(0.4), Inches(12), Inches(0.8),
                 "Colour Theory for Cartography",
                 font_size=30, font_color=BLUE, bold=True)
    items = [
        "Colour communicates meaning — the wrong palette misleads",
        "Three palette families for thematic maps:",
        "  • Sequential — low-to-high values (YlOrRd, viridis, Blues)",
        "  • Diverging — deviation from a midpoint (RdBu, coolwarm)",
        "  • Qualitative — categorical differences (Set2, tab10)",
        "Match palette type to data type:",
        "  Continuous → sequential or diverging",
        "  Categorical → qualitative",
        "Design for accessibility: ~8% of males have colour vision deficiency",
    ]
    _add_bullet_slide(sl, items,
                      Inches(0.8), Inches(1.6), Inches(11), Inches(5),
                      font_size=17)

    # ---- Slide 15: Sequential, diverging, qualitative palettes ----
    sl = prs.slides.add_slide(blank_layout)
    _add_bg(sl, WHITE)
    _add_textbox(sl, Inches(0.6), Inches(0.4), Inches(12), Inches(0.8),
                 "Sequential, Diverging, Qualitative Palettes",
                 font_size=30, font_color=BLUE, bold=True)
    if "palettes" in figure_paths:
        _add_image(sl, figure_paths["palettes"],
                   Inches(0.5), Inches(1.3), width=Inches(12))

    # ---- Slide 16: Colourblind-safe design ----
    sl = prs.slides.add_slide(blank_layout)
    _add_bg(sl, WHITE)
    _add_textbox(sl, Inches(0.6), Inches(0.4), Inches(12), Inches(0.8),
                 "Colourblind-Safe Design",
                 font_size=30, font_color=BLUE, bold=True)
    if "colorblind" in figure_paths:
        _add_image(sl, figure_paths["colorblind"],
                   Inches(0.3), Inches(1.3), width=Inches(12.5))

    # ---- Slide 17: Choosing the right palette ----
    sl = prs.slides.add_slide(blank_layout)
    _add_bg(sl, WHITE)
    _add_textbox(sl, Inches(0.6), Inches(0.4), Inches(12), Inches(0.8),
                 "Choosing the Right Palette: Decision Flowchart",
                 font_size=30, font_color=BLUE, bold=True)
    flow_items = [
        "1. Is your data categorical or numeric?",
        "   → Categorical → Qualitative palette (Set2, tab10)",
        "   → Numeric → go to 2",
        "2. Does the data have a meaningful centre/zero?",
        "   → Yes → Diverging palette (RdBu, coolwarm)",
        "   → No → Sequential palette (viridis, YlOrRd)",
        "3. Must it be colourblind-safe?",
        "   → Always prefer yes! Use viridis, cividis, plasma",
        "   → Avoid: jet, rainbow, red-green combinations",
        "4. How many classes?",
        "   → 3–7 classes: colours remain distinguishable",
        "   → >7 classes: consider continuous colour ramp",
    ]
    _add_bullet_slide(sl, flow_items,
                      Inches(0.8), Inches(1.6), Inches(11), Inches(5.5),
                      font_size=17)

    # ---- Slide 18: Multi-panel layouts with subplots ----
    sl = prs.slides.add_slide(blank_layout)
    _add_bg(sl, WHITE)
    _add_textbox(sl, Inches(0.6), Inches(0.4), Inches(12), Inches(0.8),
                 "Multi-Panel Layouts with Subplots",
                 font_size=30, font_color=BLUE, bold=True)
    _add_textbox(sl, Inches(0.8), Inches(1.5), Inches(5.5), Inches(1.2),
                 "Multi-panel maps let you compare variables, "
                 "classification methods, or time periods side-by-side. "
                 "Use matplotlib subplots to create grid layouts.",
                 font_size=17, font_color=DARK)
    if "multipanel" in figure_paths:
        _add_image(sl, figure_paths["multipanel"],
                   Inches(0.5), Inches(2.8), width=Inches(12))

    # ---- Slide 19: Code example — multi-panel comparison ----
    sl = prs.slides.add_slide(blank_layout)
    _add_bg(sl, WHITE)
    _add_textbox(sl, Inches(0.6), Inches(0.4), Inches(12), Inches(0.8),
                 "Code Example: Multi-Panel Comparison",
                 font_size=30, font_color=BLUE, bold=True)
    code = textwrap.dedent("""\
        fig, axes = plt.subplots(2, 2, figsize=(14, 10))
        fig.suptitle("Canterbury — Multi-Variable Comparison",
                     fontsize=16, fontweight="bold")

        variables = [
            ("pop_density",    "Pop. Density",   "YlOrRd"),
            ("median_income",  "Median Income",  "GnBu"),
            ("dwelling_count", "Dwellings",      "PuBuGn"),
            ("population",     "Population",     "OrRd"),
        ]

        for ax, (col, title, cmap) in zip(axes.flat, variables):
            gdf.plot(column=col, cmap=cmap, edgecolor="black",
                     linewidth=0.5, legend=True, ax=ax,
                     legend_kwds={"shrink": 0.5})
            ax.set_title(title)
            ax.set_axis_off()

        plt.tight_layout()
        plt.savefig("multipanel.png", dpi=200)""")
    _add_code_box(sl, code, Inches(0.6), Inches(1.4), Inches(12), Inches(5.5),
                  font_size=13)

    # ---- Slide 20: Summary and key design principles ----
    sl = prs.slides.add_slide(blank_layout)
    _add_bg(sl, WHITE)
    _add_textbox(sl, Inches(0.6), Inches(0.4), Inches(12), Inches(0.8),
                 "Summary & Key Design Principles",
                 font_size=30, font_color=BLUE, bold=True)
    items = [
        "Choropleth maps are the workhorse of thematic cartography — "
        "geopandas makes them easy",
        "Classification choice changes the story: always compare methods "
        "and justify your selection",
        "Use graduated/proportional symbols for point data with magnitude",
        "Match palette type to data type: sequential, diverging, qualitative",
        "Always design for colour accessibility (viridis, cividis, plasma)",
        "Multi-panel layouts are powerful for comparison — maintain "
        "consistent scales and extents",
        "Show your code, show your choices, show your reasoning",
    ]
    _add_bullet_slide(sl, items,
                      Inches(0.8), Inches(1.6), Inches(11), Inches(5.5),
                      font_size=18)

    # ---- Slide 21: Lab exercise preview ----
    sl = prs.slides.add_slide(blank_layout)
    _add_bg(sl, LIGHT)
    _add_textbox(sl, Inches(0.6), Inches(0.4), Inches(12), Inches(0.8),
                 "Lab 2 Preview: Thematic Mapping Exercises",
                 font_size=30, font_color=BLUE, bold=True)
    items = [
        "Build a Canterbury district GeoDataFrame with population, income, "
        "and dwelling data",
        "Create choropleth maps and compare 4 classification methods "
        "in a 2×2 layout",
        "Generate an earthquake graduated-symbol map with scaled markers",
        "Explore colourblind-safe palettes and compare with unsafe alternatives",
        "Create a multi-panel variable comparison figure",
        "Final challenge: publication-quality map combining choropleth + "
        "graduated symbols",
    ]
    _add_bullet_slide(sl, items,
                      Inches(0.8), Inches(1.6), Inches(11), Inches(5),
                      font_size=18)
    _add_textbox(sl, Inches(0.8), Inches(6.2), Inches(11), Inches(0.6),
                 "Open Lab2_Thematic_Mapping.ipynb and work through "
                 "the exercises.",
                 font_size=16, font_color=TEAL, bold=True,
                 alignment=PP_ALIGN.CENTER)

    # Save
    prs.save(str(OUTPUT_PPTX))
    print(f"Saved presentation: {OUTPUT_PPTX}")
    return OUTPUT_PPTX


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    print("Generating figures ...")
    figure_paths = {}

    print("  Classification methods ...")
    figure_paths["classification"] = fig_classification_methods()

    print("  Choropleth example ...")
    figure_paths["choropleth"] = fig_choropleth_example()

    print("  Graduated symbols ...")
    figure_paths["graduated"] = fig_graduated_symbols()

    print("  Colour palettes ...")
    figure_paths["palettes"] = fig_color_palettes()

    print("  Colourblind comparison ...")
    figure_paths["colorblind"] = fig_colorblind_comparison()

    print("  Multi-panel layout ...")
    figure_paths["multipanel"] = fig_multipanel_layout()

    print("Building slide deck ...")
    build_presentation(figure_paths)
    print("Done.")


if __name__ == "__main__":
    main()
