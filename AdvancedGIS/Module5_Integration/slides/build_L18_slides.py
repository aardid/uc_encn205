"""
Build Lecture 18: Social Vulnerability & Environmental Justice
Advanced GIS Module — Integration & Sustainability (400/600-level)

Generates:
  - Figures as PNG in slides/figures/L18_*.png
  - PowerPoint: slides/L18_Social_Vulnerability.pptx (~20 slides)

Prerequisites: Students have completed M1-M4 and L17 (GIS for Sustainability).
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

def fig_sovi_construction():
    """Flowchart: indicators -> normalise -> weight -> aggregate -> index."""
    fig, ax = plt.subplots(figsize=(12, 5))
    ax.set_xlim(0, 14)
    ax.set_ylim(0, 6)
    ax.axis("off")

    # Stage boxes
    stages = [
        (1.5, 3.0, "SELECT\nINDICATORS", "#264653", 2.2, 1.8,
         "Age, income,\nhousing, disability,\nethnicity"),
        (4.5, 3.0, "NORMALISE", "#2a9d8f", 2.0, 1.8,
         "Min-max scaling\nZ-score\nRank-based"),
        (7.3, 3.0, "WEIGHT", "#e9c46a", 2.0, 1.8,
         "Equal weight\nPCA-based\nExpert-derived"),
        (10.1, 3.0, "AGGREGATE", "#f4a261", 2.0, 1.8,
         "Weighted sum\nor product"),
        (12.7, 3.0, "VULNERABILITY\nINDEX", "#e76f51", 2.0, 1.8,
         "SoVI score\nper spatial unit"),
    ]

    for cx, cy, label, color, w, h, desc in stages:
        box = FancyBboxPatch((cx - w / 2, cy - h / 2), w, h,
                             boxstyle="round,pad=0.12", facecolor=color, alpha=0.9,
                             edgecolor="white", linewidth=2)
        ax.add_patch(box)
        ax.text(cx, cy + 0.25, label, ha="center", va="center", fontsize=11,
                fontweight="bold", color="white")
        ax.text(cx, cy - 0.55, desc, ha="center", va="center", fontsize=7.5,
                color="#e0e0e0", linespacing=1.3)

    # Arrows between stages
    arrow_x = [(2.6, 3.5), (5.5, 6.3), (8.3, 9.1), (11.1, 11.7)]
    for x1, x2 in arrow_x:
        ax.annotate("", xy=(x2, 3.0), xytext=(x1, 3.0),
                     arrowprops=dict(arrowstyle="-|>", color="#cccccc", lw=2.5))

    # Title
    ax.set_title("Social Vulnerability Index (SoVI) Construction Pipeline",
                 fontsize=16, fontweight="bold", color=BLUE, pad=15)

    # Bottom annotation
    ax.text(7.0, 0.5, "Each step involves choices that affect the final result. "
            "Document and justify every decision.",
            ha="center", fontsize=10, color="#888888", fontstyle="italic")

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L18_sovi_construction.png"), dpi=200,
                bbox_inches="tight", facecolor="white", transparent=False)
    plt.close()


def fig_vulnerability_map():
    """Choropleth of synthetic vulnerability index by meshblock."""
    fig, ax = plt.subplots(figsize=(10, 8))
    np.random.seed(42)

    # Create synthetic meshblock grid (Christchurch area)
    nx_blocks, ny_blocks = 15, 12
    lon_range = (172.4, 172.8)
    lat_range = (-43.65, -43.40)

    from matplotlib.collections import PatchCollection
    from matplotlib.patches import Rectangle

    dx = (lon_range[1] - lon_range[0]) / nx_blocks
    dy = (lat_range[1] - lat_range[0]) / ny_blocks

    patches_list = []
    values = []

    # Generate SoVI values with spatial autocorrelation (simplified)
    from scipy.ndimage import gaussian_filter
    raw_sovi = np.random.rand(ny_blocks, nx_blocks)
    sovi_grid = gaussian_filter(raw_sovi, sigma=2)
    sovi_grid = (sovi_grid - sovi_grid.min()) / (sovi_grid.max() - sovi_grid.min())

    # Add a high-vulnerability cluster in east Christchurch
    sovi_grid[4:8, 10:14] += 0.3
    sovi_grid = np.clip(sovi_grid, 0, 1)

    for i in range(ny_blocks):
        for j in range(nx_blocks):
            x = lon_range[0] + j * dx
            y = lat_range[0] + i * dy
            rect = Rectangle((x, y), dx * 0.95, dy * 0.95)
            patches_list.append(rect)
            values.append(sovi_grid[i, j])

    values = np.array(values)
    pc = PatchCollection(patches_list, cmap="RdYlGn_r", alpha=0.85)
    pc.set_array(values)
    pc.set_clim(0, 1)
    ax.add_collection(pc)

    cbar = plt.colorbar(pc, ax=ax, shrink=0.7, pad=0.02)
    cbar.set_label("Social Vulnerability Index (SoVI)", fontsize=11)

    # District boundary overlay
    ax.plot([172.4, 172.8, 172.8, 172.4, 172.4],
            [-43.65, -43.65, -43.40, -43.40, -43.65],
            color=BLUE, linewidth=2, linestyle="-")

    # Labels
    ax.text(172.73, -43.58, "Higher\nvulnerability", fontsize=9, color=RED,
            fontweight="bold", ha="center",
            bbox=dict(facecolor="white", alpha=0.8, edgecolor=RED, boxstyle="round"))
    ax.text(172.48, -43.44, "Lower\nvulnerability", fontsize=9, color="#2d6a4f",
            fontweight="bold", ha="center",
            bbox=dict(facecolor="white", alpha=0.8, edgecolor="#2d6a4f", boxstyle="round"))

    ax.set_xlim(lon_range[0] - 0.02, lon_range[1] + 0.02)
    ax.set_ylim(lat_range[0] - 0.02, lat_range[1] + 0.02)
    ax.set_xlabel("Longitude", fontsize=10)
    ax.set_ylabel("Latitude", fontsize=10)
    ax.set_title("Social Vulnerability Index: Greater Christchurch (Synthetic)",
                 fontsize=14, fontweight="bold", color=BLUE)
    ax.set_facecolor("#f8f8f8")

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L18_vulnerability_map.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_exposure_analysis():
    """Population layer overlaid with flood zone, quantifying exposed population."""
    fig, axes = plt.subplots(1, 2, figsize=(14, 6))
    np.random.seed(55)

    # Shared extent
    lon_range = (172.4, 172.8)
    lat_range = (-43.65, -43.40)

    from matplotlib.patches import Rectangle
    from matplotlib.collections import PatchCollection

    nx_b, ny_b = 12, 10
    dx = (lon_range[1] - lon_range[0]) / nx_b
    dy = (lat_range[1] - lat_range[0]) / ny_b

    # Population density grid
    from scipy.ndimage import gaussian_filter
    pop_raw = np.random.rand(ny_b, nx_b)
    pop_grid = gaussian_filter(pop_raw, sigma=2) * 5000
    # Higher density in city centre
    pop_grid[3:7, 4:9] += 3000

    # Left panel: population only
    patches_list = []
    pop_vals = []
    for i in range(ny_b):
        for j in range(nx_b):
            x = lon_range[0] + j * dx
            y = lat_range[0] + i * dy
            rect = Rectangle((x, y), dx * 0.95, dy * 0.95)
            patches_list.append(rect)
            pop_vals.append(pop_grid[i, j])

    pop_vals = np.array(pop_vals)
    pc1 = PatchCollection(patches_list, cmap="YlOrBr", alpha=0.8)
    pc1.set_array(pop_vals)
    axes[0].add_collection(pc1)
    plt.colorbar(pc1, ax=axes[0], shrink=0.6, label="Population per meshblock")

    axes[0].set_xlim(lon_range[0] - 0.02, lon_range[1] + 0.02)
    axes[0].set_ylim(lat_range[0] - 0.02, lat_range[1] + 0.02)
    axes[0].set_title("Population Density", fontsize=13, fontweight="bold", color=BLUE)
    axes[0].set_xlabel("Longitude", fontsize=9)
    axes[0].set_ylabel("Latitude", fontsize=9)

    # Right panel: population + flood zone
    patches_list2 = []
    for i in range(ny_b):
        for j in range(nx_b):
            x = lon_range[0] + j * dx
            y = lat_range[0] + i * dy
            rect = Rectangle((x, y), dx * 0.95, dy * 0.95)
            patches_list2.append(rect)

    pc2 = PatchCollection(patches_list2, cmap="YlOrBr", alpha=0.8)
    pc2.set_array(pop_vals)
    axes[1].add_collection(pc2)

    # Flood zone overlay (irregular polygon)
    flood_zone = MplPoly([
        (172.50, -43.65), (172.80, -43.65), (172.80, -43.52),
        (172.72, -43.48), (172.60, -43.50), (172.50, -43.55)
    ], closed=True, facecolor="#0077b6", alpha=0.3, edgecolor="#0077b6",
       linewidth=2.5, linestyle="--", zorder=5)
    axes[1].add_patch(flood_zone)

    # Label
    axes[1].text(172.66, -43.57, "1% AEP\nFlood Zone", fontsize=10, color="#023e8a",
                 fontweight="bold", ha="center",
                 bbox=dict(facecolor="white", alpha=0.8, edgecolor="#023e8a",
                           boxstyle="round"), zorder=6)

    # Exposed pop count
    exposed = 0
    for i in range(ny_b):
        for j in range(nx_b):
            y_mid = lat_range[0] + (i + 0.5) * dy
            x_mid = lon_range[0] + (j + 0.5) * dx
            if y_mid < -43.48 and x_mid > 172.50:
                exposed += pop_grid[i, j]

    axes[1].text(172.41, -43.41, f"Exposed pop:\n~{int(exposed):,}",
                 fontsize=11, color=RED, fontweight="bold",
                 bbox=dict(facecolor="#fff3f3", alpha=0.9, edgecolor=RED,
                           boxstyle="round"), zorder=6)

    axes[1].set_xlim(lon_range[0] - 0.02, lon_range[1] + 0.02)
    axes[1].set_ylim(lat_range[0] - 0.02, lat_range[1] + 0.02)
    axes[1].set_title("Population + Flood Zone Overlay", fontsize=13,
                      fontweight="bold", color=BLUE)
    axes[1].set_xlabel("Longitude", fontsize=9)
    axes[1].set_ylabel("Latitude", fontsize=9)

    fig.suptitle("Exposure Analysis: Who Lives in the Flood Zone?",
                 fontsize=15, fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L18_exposure_analysis.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_green_space_access():
    """Distance-to-park analysis showing equity gaps."""
    fig, ax = plt.subplots(figsize=(10, 7))
    np.random.seed(88)

    # Grid of meshblocks
    nx_b, ny_b = 20, 16
    x = np.linspace(0, 10, nx_b)
    y = np.linspace(0, 8, ny_b)
    xx, yy = np.meshgrid(x, y)

    # Park locations (unevenly distributed - more in affluent west)
    parks = np.array([
        [1.5, 6.5], [2.0, 4.0], [1.0, 2.0], [3.0, 5.5],
        [2.5, 1.5], [4.0, 7.0], [3.5, 3.0],
        # Very few parks in the east (deprived area)
        [8.5, 2.0],
    ])

    # Compute minimum distance to nearest park for each cell
    from scipy.spatial.distance import cdist
    grid_coords = np.column_stack([xx.ravel(), yy.ravel()])
    dists = cdist(grid_coords, parks)
    min_dist = dists.min(axis=1).reshape(ny_b, nx_b)

    # Plot distance heatmap
    im = ax.imshow(min_dist, cmap="RdYlGn_r", extent=[0, 10, 0, 8], aspect="auto",
                   origin="lower", vmin=0, vmax=6)
    cbar = plt.colorbar(im, ax=ax, shrink=0.7)
    cbar.set_label("Distance to Nearest Park (km)", fontsize=11)

    # Plot parks
    ax.scatter(parks[:, 0], parks[:, 1], s=200, marker="^", c="#2d6a4f",
               edgecolors="white", linewidths=2, zorder=5, label="Park")

    # Equity gap annotation
    ax.annotate("EQUITY GAP:\nlow-income area\nfar from parks",
                xy=(8.0, 5.5), xytext=(6.5, 7.0),
                fontsize=11, fontweight="bold", color=RED,
                arrowprops=dict(arrowstyle="-|>", color=RED, lw=2),
                bbox=dict(facecolor="#fff3f3", edgecolor=RED, boxstyle="round"))

    ax.annotate("Well-served:\naffluent area\nmany parks",
                xy=(2.5, 4.5), xytext=(5.0, 5.5),
                fontsize=10, fontweight="bold", color="#2d6a4f",
                arrowprops=dict(arrowstyle="-|>", color="#2d6a4f", lw=1.5),
                bbox=dict(facecolor="#e8f5e9", edgecolor="#2d6a4f", boxstyle="round"))

    # 400m walkability threshold line
    contour = ax.contour(xx, yy, min_dist, levels=[0.4], colors=[TEAL],
                          linewidths=2, linestyles="--")
    ax.text(4.0, 1.0, "400m walkability\nthreshold", fontsize=9, color=TEAL,
            fontweight="bold",
            bbox=dict(facecolor="white", alpha=0.8, edgecolor=TEAL, boxstyle="round"))

    ax.legend(loc="upper right", fontsize=10, framealpha=0.9)
    ax.set_xlabel("Easting (km)", fontsize=10)
    ax.set_ylabel("Northing (km)", fontsize=10)
    ax.set_title("Access to Green Space: Distance-to-Park Analysis",
                 fontsize=14, fontweight="bold", color=BLUE)

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L18_green_space_access.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_kaitiakitanga():
    """Diagram of Te Ao Maori decision-making framework integrated with GIS."""
    fig, ax = plt.subplots(figsize=(10, 7))
    ax.set_xlim(0, 12)
    ax.set_ylim(0, 9)
    ax.axis("off")

    # Central concept
    cx, cy = 6, 4.5
    hub = plt.Circle((cx, cy), 1.5, facecolor="#8B4513", edgecolor="white",
                      linewidth=3, zorder=5, alpha=0.9)
    ax.add_patch(hub)
    ax.text(cx, cy + 0.3, "Kaitiakitanga", ha="center", va="center", fontsize=15,
            fontweight="bold", color="white", zorder=6)
    ax.text(cx, cy - 0.3, "(Guardianship)", ha="center", va="center", fontsize=11,
            color="#f0d9b5", zorder=6)

    # Surrounding concepts
    concepts = [
        (2.0, 7.5, "Whakapapa", "(Genealogy / relationships)", "#5c4033",
         "Connection between\npeople and place"),
        (10.0, 7.5, "Mauri", "(Life force)", "#5c4033",
         "Health and vitality\nof waterways, land"),
        (2.0, 1.5, "Manaakitanga", "(Hospitality / care)", "#5c4033",
         "Caring for communities\nand environment"),
        (10.0, 1.5, "Rangatiratanga", "(Self-determination)", "#5c4033",
         "Māori authority over\nresources and data"),
    ]

    for px, py, label, sublabel, color, desc in concepts:
        box = FancyBboxPatch((px - 1.5, py - 0.8), 3.0, 1.6,
                             boxstyle="round,pad=0.12", facecolor=color, alpha=0.85,
                             edgecolor="white", linewidth=2)
        ax.add_patch(box)
        ax.text(px, py + 0.3, label, ha="center", va="center", fontsize=12,
                fontweight="bold", color="white")
        ax.text(px, py - 0.05, sublabel, ha="center", va="center", fontsize=8,
                color="#d4a574")
        ax.text(px, py - 0.45, desc, ha="center", va="center", fontsize=7.5,
                color="#e0d0c0", linespacing=1.3)

        # Arrow to centre
        angle_x = cx - px
        angle_y = cy - py
        length = np.sqrt(angle_x**2 + angle_y**2)
        start_x = px + angle_x / length * 1.6
        start_y = py + angle_y / length * 0.9
        end_x = cx - angle_x / length * 1.6
        end_y = cy - angle_y / length * 1.6

        ax.annotate("", xy=(end_x, end_y), xytext=(start_x, start_y),
                     arrowprops=dict(arrowstyle="<->", color="#d4a574", lw=1.5,
                                     connectionstyle="arc3,rad=0.15"))

    # GIS integration boxes on the right
    gis_integrations = [
        (6, 8.5, "GIS as a tool for kaitiakitanga: spatial data\n"
                  "supports guardianship, monitoring, and decision-making"),
        (6, 0.5, "Data sovereignty: Māori communities control\n"
                  "how their data is collected, stored, and used"),
    ]
    for gx, gy, text in gis_integrations:
        ax.text(gx, gy, text, ha="center", va="center", fontsize=9,
                color=TEAL, fontweight="bold",
                bbox=dict(boxstyle="round,pad=0.4", facecolor="#e8f8ff",
                          edgecolor=TEAL, alpha=0.9))

    ax.set_title("Te Ao Māori: Integrating Mātauranga Māori with GIS",
                 fontsize=16, fontweight="bold", color="#5c4033", pad=15)

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L18_kaitiakitanga.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


# Generate all figures
print("Generating figures...")
fig_sovi_construction()
print("  L18_sovi_construction.png")
fig_vulnerability_map()
print("  L18_vulnerability_map.png")
fig_exposure_analysis()
print("  L18_exposure_analysis.png")
fig_green_space_access()
print("  L18_green_space_access.png")
fig_kaitiakitanga()
print("  L18_kaitiakitanga.png")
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
add_textbox(sl, 0.8, 0.8, 11.5, 0.8, "ADVANCED GIS MODULE 5: INTEGRATION & SUSTAINABILITY",
            font_size=20, bold=True, color="#aabbc8", alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 1.6, 11.5, 1.2, "Social Vulnerability &\nEnvironmental Justice",
            font_size=44, bold=True, color=WHITE, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 3.6, 11.5, 1.0,
            "L18 — Who is most exposed? Who has least access?",
            font_size=28, color=TEAL, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 5.0, 11.5, 0.5,
            "University of Canterbury  |  Te Whare Wānanga o Waitaha",
            font_size=14, color="#667788")
add_textbox(sl, 0.8, 5.6, 11.5, 0.5,
            "400/600-level  |  Module 5: Integration & Sustainability (Week 9)",
            font_size=14, color="#667788")
add_notes(sl,
    "This lecture shifts focus from environmental sustainability (L17) to social dimensions.\n"
    "- Who is most vulnerable to environmental hazards?\n"
    "- Who has the least access to environmental benefits?\n"
    "- How do we measure and map social vulnerability?\n"
    "- How does Te Ao Maori perspective inform spatial decision-making?\n"
    "This is the equity pillar from L17's sustainability framework.")


# ── Slide 2: Learning Objectives ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Learning Objectives")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.0)
add_para(tf, "By the end of this lecture, you will be able to:", font_size=20, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1.  Construct a Social Vulnerability Index (SoVI) from demographic indicators "
             "using normalisation and weighting methods",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2.  Evaluate different normalisation and weighting approaches and their "
             "impact on the resulting vulnerability map",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3.  Perform exposure analysis by overlaying population data with hazard zones "
             "to quantify populations at risk",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "4.  Conduct environmental justice analysis including access to green space "
             "and proximity to pollution sources",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "5.  Articulate how Te Ao Māori perspectives (kaitiakitanga, data sovereignty) "
             "should inform spatial decision-making and GIS practice",
         font_size=18, color="#555555")
add_notes(sl,
    "Five objectives:\n"
    "1. Construct (application) - build a SoVI. This is the lab exercise.\n"
    "2. Evaluate (analysis) - critically compare methods. 600-level emphasis.\n"
    "3. Perform (application) - exposure analysis is overlay + aggregation.\n"
    "4. Conduct (application) - environmental justice mapping.\n"
    "5. Articulate (comprehension/evaluation) - Te Ao Maori perspectives.\n"
    "   This is not a 'bolt-on'; it is integral to ethical GIS practice in NZ.")


# ── Slide 3: What is Social Vulnerability? ───────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "What is Social Vulnerability?")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Social vulnerability is the susceptibility of social groups to the "
             "adverse impacts of hazards.", font_size=18, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "It is shaped by:", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Exposure — who is physically in the hazard zone?",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Sensitivity — who is most likely to be harmed (age, health, mobility)?",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Adaptive capacity — who has resources to prepare, respond, and recover?",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Key insight: a flood of the same depth causes different harm "
             "to different people. GIS helps us map this inequality.",
         font_size=16, bold=True, color=RED)

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "Risk = Hazard × Exposure × Vulnerability",
         font_size=18, bold=True, color=BLUE, font_name="Consolas")
add_para(tf2, "", font_size=8)
add_para(tf2, "Hazard: physical event (flood, earthquake, heatwave)",
         font_size=15, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "Exposure: spatial overlap of people and hazard",
         font_size=15, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "Vulnerability: social, economic, and institutional factors that "
              "determine impact severity",
         font_size=15, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Canterbury context:", font_size=18, bold=True, color=DARK)
add_para(tf2, "2010-2011 earthquakes showed stark vulnerability differences: "
              "eastern suburbs (lower income, older housing, liquefaction-prone land) "
              "suffered far more than western suburbs.",
         font_size=14, color="#555555")

add_notes(sl,
    "Frame the concept clearly. Social vulnerability is NOT the same as hazard.\n"
    "- A 1m flood hits everyone in the zone. But:\n"
    "  - A wealthy homeowner with insurance recovers in months.\n"
    "  - An elderly renter without savings may never recover.\n"
    "- The three components: exposure, sensitivity, adaptive capacity.\n"
    "- The risk equation: all three must be high for high risk.\n"
    "- Canterbury earthquakes: the most vivid local example.\n"
    "  - Eastern Christchurch: lower income, older housing, red-zoned land.\n"
    "  - Western Christchurch: newer housing, higher income, less liquefaction.\n"
    "  - Same earthquake, different outcomes. That is vulnerability.\n"
    "- GIS can map all three components and combine them spatially.")


# ── Slide 4: SoVI Construction Pipeline (figure) ────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Building a Social Vulnerability Index (SoVI)")
add_image(sl, os.path.join(FIG_DIR, "L18_sovi_construction.png"), 0.5, 1.3, width=12.3)
add_textbox(sl, 0.8, 6.0, 11.5, 1.0,
            "Five-step pipeline. Each step involves methodological choices that affect the result. "
            "Document and justify every decision for reproducibility.",
            font_size=14, color="#666666")
add_notes(sl,
    "Walk through the SoVI pipeline:\n"
    "1. SELECT INDICATORS: what demographic/socioeconomic variables capture vulnerability?\n"
    "   Common choices: age structure, income/deprivation, housing tenure,\n"
    "   disability prevalence, ethnicity, household composition.\n"
    "2. NORMALISE: put all indicators on a common scale.\n"
    "   Min-max (0-1), Z-score (mean=0, sd=1), or rank-based.\n"
    "3. WEIGHT: how important is each indicator?\n"
    "   Equal weights (simple, transparent), PCA (data-driven),\n"
    "   expert elicitation (domain knowledge).\n"
    "4. AGGREGATE: combine into a single index.\n"
    "   Weighted sum (additive), geometric mean (multiplicative).\n"
    "5. OUTPUT: SoVI score per spatial unit (meshblock, SA2, etc.).\n"
    "   Map as choropleth; classify into quintiles.\n\n"
    "Key message: every step is a choice. Different choices produce different maps.\n"
    "This is why sensitivity analysis is essential.")


# ── Slide 5: Indicator Selection ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Step 1: Selecting Vulnerability Indicators")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Common SoVI indicators:", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Age structure — % elderly (65+), % children (0-14)",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Income / deprivation — median income, NZDep index",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Housing tenure — % renters (less control over property)",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Housing quality — age of dwelling, insulation status",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Disability — % with mobility or health limitations",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Ethnicity — historical marginalisation effects access to resources",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Household composition — single-parent, living alone",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Language — % non-English speakers (access to warnings)",
         font_size=15, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "NZ data sources:", font_size=18, bold=True, color=DARK)
add_para(tf2, "", font_size=6)
add_para(tf2, "Census 2018/2023: age, income, ethnicity, housing, language "
              "at meshblock and SA2 level",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "NZDep2018: composite deprivation index (already a multi-indicator index)",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "Stats NZ IDI: integrated data infrastructure (restricted access)",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Spatial units:", font_size=18, bold=True, color=DARK)
add_para(tf2, "", font_size=4)
add_para(tf2, "Meshblock: ~100 people (finest resolution, most noise)",
         font_size=14, color="#555555")
add_para(tf2, "SA2: ~2000 people (good balance of resolution and stability)",
         font_size=14, color="#555555")
add_para(tf2, "Territorial Authority: district level (too coarse for vulnerability)",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "MAUP warning: results depend on spatial unit choice!",
         font_size=15, bold=True, color=RED)

add_notes(sl,
    "Indicator selection is the first critical choice.\n"
    "- Too few indicators: miss important dimensions of vulnerability.\n"
    "- Too many: introduce multicollinearity and noise.\n"
    "- Common starting set: age, income, housing, disability, ethnicity.\n"
    "- NZ has excellent census data. NZDep is a ready-made deprivation index.\n"
    "- Meshblock vs SA2: the Modifiable Areal Unit Problem (MAUP).\n"
    "  - Meshblocks are fine-grained but noisy (small populations).\n"
    "  - SA2 is more stable but hides within-area variation.\n"
    "- Ethnicity: handle with care. Including ethnicity as a vulnerability indicator\n"
    "  acknowledges systemic disadvantage, but must be done respectfully.\n"
    "  The indicator is not 'being Maori makes you vulnerable'; it is 'systemic\n"
    "  inequality means Maori communities have fewer resources on average'.\n"
    "- This connects to the Te Ao Maori discussion later in the lecture.")


# ── Slide 6: Normalisation Methods ───────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Step 2: Normalising Indicators")

code = (
    '# Min-max scaling (0-1)\n'
    'def min_max(series):\n'
    '    return (series - series.min()) / \\\n'
    '           (series.max() - series.min())\n'
    '\n'
    '# Z-score (mean=0, sd=1)\n'
    'def z_score(series):\n'
    '    return (series - series.mean()) / \\\n'
    '           series.std()\n'
    '\n'
    '# Rank-based (0-1)\n'
    'def rank_norm(series):\n'
    '    return series.rank(pct=True)\n'
    '\n'
    '# Apply to all indicators\n'
    'indicators = ["pct_elderly", "median_income",\n'
    '              "pct_renters", "pct_disabled"]\n'
    'for col in indicators:\n'
    '    gdf[f"{col}_norm"] = min_max(gdf[col])\n'
    '\n'
    '# INVERT if higher = less vulnerable\n'
    '# (e.g., higher income = lower vuln.)\n'
    'gdf["median_income_norm"] = \\\n'
    '    1 - gdf["median_income_norm"]'
)
add_code_textbox(sl, 0.8, 1.4, 5.5, 5.8, code, font_size=11)

tf = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf, "Method comparison:", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Min-max (0-1)", font_size=16, bold=True, color="#264653")
add_para(tf, "Simple, intuitive, bounded. Sensitive to outliers. Most common.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Z-score (standardised)", font_size=16, bold=True, color="#264653")
add_para(tf, "Preserves distribution shape. Unbounded. Better for PCA.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Rank-based (percentile)", font_size=16, bold=True, color="#264653")
add_para(tf, "Robust to outliers. Loses magnitude information. Good for ordinal data.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Critical: invert indicators where higher values mean LOWER vulnerability "
             "(e.g., income). Otherwise the index will be backwards!",
         font_size=15, bold=True, color=RED)

add_notes(sl,
    "Normalisation puts all indicators on a common scale so they can be combined.\n"
    "- Without normalisation, an indicator measured in dollars would dominate\n"
    "  one measured in percentages.\n"
    "- Min-max: most popular. Maps every indicator to [0, 1]. Simple to interpret.\n"
    "  Problem: one outlier distorts the entire scale.\n"
    "- Z-score: mean=0, sd=1. Good for PCA-based weighting.\n"
    "  Problem: values can be negative, which is confusing for index interpretation.\n"
    "- Rank-based: percentile rank. Very robust to outliers.\n"
    "  Problem: loses information about the magnitude of differences.\n\n"
    "CRITICAL: direction matters. For some indicators, high = more vulnerable (% elderly).\n"
    "For others, high = less vulnerable (income). You must invert the latter.\n"
    "Common mistake: students forget to invert income, producing a map where\n"
    "wealthy areas appear most vulnerable. Always check the direction.")


# ── Slide 7: Weighting Approaches ───────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Step 3: Weighting Indicators")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.8, 5.5)
add_para(tf, "Equal weights:", font_size=18, bold=True, color="#264653")
add_para(tf, "Every indicator contributes equally. Simple and transparent, "
             "but assumes all dimensions of vulnerability are equally important.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "PCA-based weights:", font_size=18, bold=True, color="#2a9d8f")
add_para(tf, "Principal Component Analysis identifies the variance structure. "
             "Indicators explaining more variance get higher weight. Data-driven "
             "but hard to interpret.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Expert-derived weights:", font_size=18, bold=True, color="#e9c46a")
add_para(tf, "Domain experts assign weights based on knowledge. Can use Analytic "
             "Hierarchy Process (AHP). Transparent reasoning but subjective.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Community-derived weights:", font_size=18, bold=True, color="#e76f51")
add_para(tf, "Affected communities define what matters most to them. Participatory "
             "GIS approach. Most equitable but most time-intensive.",
         font_size=14, color="#555555")

code = (
    '# Equal weights\n'
    'n = len(indicators)\n'
    'weights = {col: 1/n for col in indicators}\n'
    '\n'
    '# PCA-based weights\n'
    'from sklearn.decomposition import PCA\n'
    'pca = PCA(n_components=1)\n'
    'pca.fit(gdf[norm_cols])\n'
    'pca_weights = np.abs(pca.components_[0])\n'
    'pca_weights /= pca_weights.sum()\n'
    '\n'
    '# Weighted sum\n'
    'gdf["sovi"] = sum(\n'
    '    weights[col] * gdf[f"{col}_norm"]\n'
    '    for col in indicators\n'
    ')'
)
add_code_textbox(sl, 7.3, 1.5, 5.2, 5.2, code, font_size=11)

add_notes(sl,
    "Weighting is the most debated step in index construction.\n"
    "- Equal weights: the default. Defensible because no single dimension\n"
    "  is 'proven' more important. Transparent and reproducible.\n"
    "- PCA-based: lets the data decide. The first principal component captures\n"
    "  the most variance; its loadings become weights. Problem: variance does not\n"
    "  equal importance. A noisy variable has high variance but may not be important.\n"
    "- Expert-derived: good when domain knowledge is strong. AHP provides structure.\n"
    "  Problem: different experts give different weights.\n"
    "- Community-derived: most aligned with environmental justice principles.\n"
    "  Who better to say what matters than the people affected?\n"
    "  Problem: time-consuming, may not generalise.\n"
    "- In the lab, students will compare equal weights and PCA weights and see\n"
    "  how the resulting maps differ. This is the key learning moment.")


# ── Slide 8: Vulnerability Map (figure) ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "SoVI Map: Greater Christchurch (Synthetic Data)")
add_image(sl, os.path.join(FIG_DIR, "L18_vulnerability_map.png"), 0.8, 1.2, width=11.5)
add_notes(sl,
    "Synthetic vulnerability map for Greater Christchurch.\n"
    "- Each small rectangle represents a meshblock.\n"
    "- Red = high vulnerability; green = low vulnerability.\n"
    "- Note the cluster of high vulnerability in the east.\n"
    "  This mimics the real pattern: eastern Christchurch has higher\n"
    "  deprivation, older housing, more renters.\n"
    "- Caution: this is SYNTHETIC data for teaching. Do not present as real.\n"
    "- In the lab, students will create this from scratch:\n"
    "  1. Generate synthetic meshblock polygons.\n"
    "  2. Assign demographic attributes.\n"
    "  3. Normalise and weight.\n"
    "  4. Map the resulting SoVI.\n"
    "- Discussion: what does this map tell a council planner?\n"
    "  - Where to prioritise emergency preparedness resources.\n"
    "  - Where to invest in housing quality and social services.")


# ── Slide 9: Exposure Analysis ───────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Exposure Analysis: Who Lives in the Hazard Zone?")
add_image(sl, os.path.join(FIG_DIR, "L18_exposure_analysis.png"), 0.3, 1.3, width=12.5)
add_notes(sl,
    "Two-panel figure.\n"
    "- Left: population density by meshblock (darker = more people).\n"
    "- Right: same population map with a flood zone overlaid.\n"
    "  The 1% AEP (annual exceedance probability) zone is the 100-year flood.\n"
    "  The exposed population count tells us how many people are at risk.\n\n"
    "GIS operation: spatial intersection (overlay).\n"
    "- gpd.overlay(population_polygons, flood_zone, how='intersection')\n"
    "- Sum the population column in the intersection result.\n"
    "- Can also weight by area fraction (if a meshblock is partially in the zone).\n\n"
    "Combining with SoVI: which VULNERABLE people are in the flood zone?\n"
    "- Overlay SoVI + flood zone = priority areas for intervention.\n"
    "- High SoVI + high exposure = highest priority.\n"
    "- This is the full risk equation in spatial form.")


# ── Slide 10: Exposure Analysis Code ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Implementing Exposure Analysis")

code = (
    '# Load data\n'
    'meshblocks = gpd.read_file("meshblocks.gpkg")\n'
    'flood_zone = gpd.read_file("flood_100yr.gpkg")\n'
    '\n'
    '# Spatial overlay (intersection)\n'
    'exposed = gpd.overlay(\n'
    '    meshblocks, flood_zone,\n'
    '    how="intersection"\n'
    ')\n'
    '\n'
    '# Area-weighted population\n'
    'exposed["frac"] = (\n'
    '    exposed.geometry.area\n'
    '    / meshblocks.loc[\n'
    '        exposed.index, "geometry"\n'
    '    ].area\n'
    ')\n'
    'exposed["pop_exposed"] = (\n'
    '    exposed["population"] * exposed["frac"]\n'
    ')\n'
    '\n'
    '# Total exposed population\n'
    'total = exposed["pop_exposed"].sum()\n'
    'print(f"Exposed: {total:,.0f} people")\n'
    '\n'
    '# Combine with SoVI\n'
    'exposed = exposed.merge(\n'
    '    meshblocks[["mb_id", "sovi"]],\n'
    '    on="mb_id"\n'
    ')\n'
    'high_risk = exposed[\n'
    '    exposed["sovi"] > 0.7\n'
    ']["pop_exposed"].sum()\n'
    'print(f"High-vuln exposed: {high_risk:,.0f}")'
)
add_code_textbox(sl, 0.8, 1.4, 5.5, 5.8, code, font_size=11)

tf = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf, "Key GIS operations:", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "gpd.overlay() — spatial intersection of two polygon layers",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Area-weighting — accounts for partial overlap",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Merge — join vulnerability scores to exposure results",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Output metrics:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=4)
add_para(tf, "Total exposed population", font_size=15, color="#555555", bullet=True)
add_para(tf, "Exposed population by vulnerability class", font_size=15, color="#555555", bullet=True)
add_para(tf, "Spatial distribution of high-risk areas", font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "These numbers drive emergency management decisions: "
             "where to build evacuation centres, where to pre-position supplies.",
         font_size=14, bold=True, color=TEAL)

add_notes(sl,
    "Step through the code carefully.\n"
    "- gpd.overlay with how='intersection': produces polygons that are in BOTH layers.\n"
    "- Area-weighting: crucial! If only 30% of a meshblock is in the flood zone,\n"
    "  only 30% of its population should be counted as exposed.\n"
    "  Without this, you overcount.\n"
    "- Merge with SoVI: now we know not just how many people are exposed,\n"
    "  but how vulnerable those people are.\n"
    "- The final output: 'X people with high vulnerability live in the flood zone.'\n"
    "  This is the number that drives policy.\n"
    "- Canterbury example: after the 2010-2011 earthquakes, EQC and councils\n"
    "  used exactly this type of analysis for recovery planning.\n"
    "- Students will implement this in the lab with synthetic data.")


# ── Slide 11: Environmental Justice Introduction ────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Environmental Justice: Mapping Inequity")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Environmental justice asks:", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Are environmental burdens (pollution, hazards, noise) "
             "distributed equitably across communities?",
         font_size=16, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Are environmental benefits (parks, clean air, green space) "
             "accessible to all, regardless of income or ethnicity?",
         font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Three dimensions of EJ:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=4)
add_para(tf, "Distributive justice — fair distribution of benefits and burdens",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Procedural justice — fair participation in decision-making",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Recognition justice — respecting diverse values and knowledge",
         font_size=15, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "GIS analyses for EJ:", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_para(tf2, "Access to green space — distance to parks by neighbourhood income",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "Proximity to pollution — who lives near industrial sites, landfills?",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "Service equity — are public services (schools, hospitals) "
              "distributed fairly?",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "Transport equity — who has access to public transport?",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "", font_size=8)
add_para(tf2, "NZ examples:", font_size=18, bold=True, color=DARK)
add_para(tf2, "South Auckland: proximity to industrial pollution, fewer parks",
         font_size=14, color="#555555", bullet=True)
add_para(tf2, "Eastern Christchurch: flood risk, fewer services, lower income",
         font_size=14, color="#555555", bullet=True)
add_para(tf2, "Rural Northland: distance to healthcare, transport poverty",
         font_size=14, color="#555555", bullet=True)

add_notes(sl,
    "Environmental justice is where social vulnerability meets spatial analysis.\n"
    "- Distributive: the most GIS-amenable. We can map and measure distributions.\n"
    "- Procedural: harder to map, but we can analyse who participates in planning.\n"
    "- Recognition: acknowledges that different communities have different values.\n"
    "  This connects directly to Te Ao Maori perspectives.\n\n"
    "GIS tools for EJ are the same tools from M1-M4:\n"
    "- Distance analysis: how far is each neighbourhood from a park?\n"
    "- Buffer analysis: who lives within 1km of an industrial site?\n"
    "- Network analysis: travel time to hospitals by public transport.\n"
    "- Overlay: combine demographic data with environmental data.\n\n"
    "NZ examples are important for grounding the discussion.\n"
    "- South Auckland is the most cited NZ EJ case study.\n"
    "- Eastern Christchurch is directly relevant to Canterbury students.")


# ── Slide 12: Green Space Access (figure) ────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Access to Green Space: Mapping Equity Gaps")
add_image(sl, os.path.join(FIG_DIR, "L18_green_space_access.png"), 0.8, 1.2, width=11.5)
add_notes(sl,
    "Distance-to-park analysis showing equity gaps.\n"
    "- Green triangles: park locations.\n"
    "- Heatmap: distance to nearest park (red = far, green = close).\n"
    "- Parks are clustered in the west (affluent area).\n"
    "- The east (low-income area) has few parks and long travel distances.\n"
    "- Dashed teal line: 400m walkability threshold (5-minute walk).\n"
    "  Areas outside this line lack walkable green space.\n\n"
    "This is a classic environmental justice finding:\n"
    "- Wealthier areas tend to have more and better green space.\n"
    "- Lower-income areas, which would benefit most from green space\n"
    "  (health, wellbeing, cooling), have the least.\n"
    "- GIS makes this inequality visible and quantifiable.\n"
    "- Policy response: prioritise park development in underserved areas.\n"
    "- In the lab, students will create this analysis with synthetic data.")


# ── Slide 13: Green Space Access Code ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Implementing Distance-to-Park Analysis")

code = (
    '# Create parks and meshblocks\n'
    'parks = gpd.GeoDataFrame(\n'
    '    geometry=[Point(x,y) for x,y in\n'
    '             park_coords],\n'
    '    crs="EPSG:2193"\n'
    ')\n'
    '\n'
    '# Distance from each meshblock centroid\n'
    '# to nearest park\n'
    'from scipy.spatial.distance import cdist\n'
    '\n'
    'mb_coords = np.column_stack([\n'
    '    meshblocks.centroid.x,\n'
    '    meshblocks.centroid.y\n'
    '])\n'
    'park_xy = np.column_stack([\n'
    '    parks.geometry.x,\n'
    '    parks.geometry.y\n'
    '])\n'
    '\n'
    'dists = cdist(mb_coords, park_xy)\n'
    'meshblocks["dist_park"] = dists.min(axis=1)\n'
    '\n'
    '# 400m walkability threshold\n'
    'meshblocks["walkable"] = (\n'
    '    meshblocks["dist_park"] <= 400\n'
    ')\n'
    'pct = meshblocks["walkable"].mean() * 100\n'
    'print(f"{pct:.1f}% have walkable access")'
)
add_code_textbox(sl, 0.8, 1.4, 5.5, 5.8, code, font_size=11)

tf = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf, "Equity test:", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Compare walkable access rates across income groups:",
         font_size=16, color="#555555")
add_para(tf, "", font_size=4)

code2 = (
    '# Compare by income quartile\n'
    'meshblocks["income_q"] = pd.qcut(\n'
    '    meshblocks["median_income"],\n'
    '    q=4, labels=["Q1", "Q2", "Q3", "Q4"]\n'
    ')\n'
    '\n'
    'equity = meshblocks.groupby("income_q")[\n'
    '    "walkable"\n'
    '].mean() * 100\n'
    '\n'
    'print(equity)\n'
    '# Q1 (lowest income):  45%\n'
    '# Q2:                  62%\n'
    '# Q3:                  78%\n'
    '# Q4 (highest income): 91%\n'
    '# -> Clear equity gap!'
)
add_code_textbox(sl, 7.0, 3.5, 5.5, 3.5, code2, font_size=11)

add_notes(sl,
    "Two code blocks show the full analysis.\n"
    "- Left: compute distance from each meshblock centroid to nearest park.\n"
    "  scipy.spatial.distance.cdist computes all pairwise distances efficiently.\n"
    "  Then take the minimum distance per meshblock.\n"
    "- 400m threshold: the WHO standard for walkable green space access.\n"
    "  5-minute walk at 4.8 km/h.\n"
    "- Right: the equity test. Group meshblocks by income quartile.\n"
    "  Compare the percentage with walkable access.\n"
    "  If Q1 (poorest) has 45% access and Q4 (richest) has 91%,\n"
    "  that is a clear equity gap.\n"
    "- Students will reproduce this in the lab and create a grouped bar chart.\n"
    "- Extension: use network distance (road/path network) instead of Euclidean.\n"
    "  Network distance is more realistic but requires a network dataset.")


# ── Slide 14: Proximity to Pollution ─────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Proximity to Pollution Sources")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "The 'burden' side of environmental justice:", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Industrial sites — emissions, noise, visual impact",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Landfills — odour, groundwater contamination",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Major roads — air pollution (PM2.5, NO₂), noise",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Contaminated sites — historical industrial use",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "GIS approach:", font_size=18, bold=True, color=DARK)
add_para(tf, "1. Buffer pollution sources (e.g., 500m, 1km, 2km rings)",
         font_size=15, color="#555555")
add_para(tf, "2. Overlay buffers with demographic data",
         font_size=15, color="#555555")
add_para(tf, "3. Compare demographics inside vs outside buffers",
         font_size=15, color="#555555")
add_para(tf, "4. Test for statistical association with deprivation",
         font_size=15, color="#555555")

code = (
    '# Buffer analysis\n'
    'buffers = pollution_sites.buffer(1000)\n'
    'buffer_gdf = gpd.GeoDataFrame(\n'
    '    geometry=buffers, crs=pollution_sites.crs\n'
    ')\n'
    '\n'
    '# Who lives within 1km?\n'
    'near = gpd.sjoin(\n'
    '    meshblocks, buffer_gdf,\n'
    '    predicate="intersects"\n'
    ')\n'
    '\n'
    '# Compare deprivation\n'
    'dep_near = near["nzdep"].mean()\n'
    'dep_far = meshblocks[\n'
    '    ~meshblocks.index.isin(near.index)\n'
    ']["nzdep"].mean()\n'
    '\n'
    'print(f"Near pollution: {dep_near:.1f}")\n'
    'print(f"Far from polln: {dep_far:.1f}")'
)
add_code_textbox(sl, 7.0, 1.5, 5.5, 5.5, code, font_size=11)

add_notes(sl,
    "The flip side of green space access: who is burdened by pollution?\n"
    "- Buffer analysis is the standard approach: create zones around pollution sources.\n"
    "- Spatial join: identify which meshblocks are within the buffer.\n"
    "- Compare demographics: is the average deprivation higher near pollution?\n"
    "- NZ: the HAIL list (Hazardous Activities and Industries List) catalogues\n"
    "  contaminated and potentially contaminated sites.\n"
    "- Canterbury: Woolston (historical industrial area) and Bromley (landfill)\n"
    "  are classic examples of environmental justice concerns.\n"
    "- The statistical test: is the difference significant? Use t-test or Mann-Whitney.\n"
    "- Advanced: dose-response modelling. Distance is a proxy; actual exposure\n"
    "  depends on wind direction, emission rates, and atmospheric dispersion.\n"
    "- This connects to M4 (ML): predict exposure using land use, traffic, and weather.")


# ── Slide 15: Te Ao Maori ───────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Te Ao Māori Perspectives in Spatial Decision-Making")
add_image(sl, os.path.join(FIG_DIR, "L18_kaitiakitanga.png"), 0.8, 1.2, width=11.5)
add_notes(sl,
    "This is a critical slide for NZ-based GIS education.\n"
    "- Kaitiakitanga (guardianship): the responsibility to care for the environment.\n"
    "  GIS can be a tool for kaitiakitanga: monitoring environmental health,\n"
    "  mapping taonga (treasured) species, tracking water quality.\n"
    "- Whakapapa (genealogy/relationships): the deep connection between people and place.\n"
    "  Spatial data represents places that have whakapapa.\n"
    "- Mauri (life force): the health and vitality of ecosystems.\n"
    "  Mauri can be assessed and monitored using GIS-based indicators.\n"
    "- Manaakitanga (hospitality/care): extends to environmental care.\n"
    "- Rangatiratanga (self-determination): Maori authority over resources.\n"
    "  This leads directly to the data sovereignty discussion.\n\n"
    "Key message: these are not 'alternative' perspectives to be mentioned in passing.\n"
    "Under Te Tiriti o Waitangi, they are foundational to NZ resource management.\n"
    "GIS practitioners in NZ must understand and integrate them.")


# ── Slide 16: Data Sovereignty ───────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Māori Data Sovereignty and GIS Ethics")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Te Mana Raraunga — Māori Data Sovereignty Network",
         font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Māori data sovereignty recognises that Māori data should be subject to "
             "Māori governance.", font_size=15, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Principles:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=4)
add_para(tf, "Rangatiratanga: Māori have authority over Māori data",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Whakapapa: data has genealogical connections to people and place",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Whanaungatanga: data use should strengthen relationships",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Kaitiakitanga: data should be cared for responsibly",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Implications for GIS practitioners:", font_size=18, bold=True, color=DARK)
add_para(tf, "Consult before collecting spatial data on Māori land or communities",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "Co-design analysis with iwi/hapū, not just 'about' them",
         font_size=14, color="#555555", bullet=True)
add_para(tf, "Ensure data is accessible to the community it represents",
         font_size=14, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "FAIR vs CARE principles:", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_para(tf2, "FAIR (open science): Findable, Accessible, Interoperable, Reusable",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "CARE (indigenous data): Collective benefit, Authority to control, "
              "Responsibility, Ethics",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "FAIR and CARE are complementary, not competing:",
         font_size=16, bold=True, color=DARK)
add_para(tf2, "", font_size=4)
add_para(tf2, "Data can be FAIR (well-structured, documented) AND CARE "
              "(governed by communities with authority over it).",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Practical example:", font_size=16, bold=True, color=TEAL)
add_para(tf2, "", font_size=4)
add_para(tf2, "Te Reo O Te Taiao: DOC + mana whenua collaborative biodiversity mapping. "
              "Data co-governed by iwi and crown.",
         font_size=13, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "Canterbury Cultural Mapping: Ngāi Tahu spatial database of cultural "
              "sites. Access controlled by iwi.",
         font_size=13, color="#555555")

add_notes(sl,
    "Data sovereignty is an ethical imperative for NZ GIS practitioners.\n"
    "- Te Mana Raraunga: established in 2016 to advance Maori data sovereignty.\n"
    "- The core principle: data about Maori should be governed by Maori.\n"
    "- This includes spatial data: maps of whenua (land), awa (rivers),\n"
    "  taonga species, and cultural sites.\n\n"
    "FAIR vs CARE:\n"
    "- FAIR principles (from open science) emphasise sharing and reuse.\n"
    "- CARE principles (from indigenous communities) emphasise governance.\n"
    "- They complement each other: data can be well-structured AND community-governed.\n"
    "- Example: a GIS dataset of mahinga kai (food gathering sites) can be\n"
    "  well-documented (FAIR) but access-controlled by the iwi (CARE).\n\n"
    "For students: when you work with data about Maori communities,\n"
    "ask: 'Who has authority over this data? Have they consented to this use?'\n"
    "This is not optional; it is professional practice in NZ.")


# ── Slide 17: Matauranga Maori in GIS ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Mātauranga Māori and GIS: Integration Approaches")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Mātauranga Māori (Māori knowledge) enriches GIS:",
         font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Cultural Health Index (CHI): iwi-derived indicators for waterway health "
             "that complement western water quality metrics",
         font_size=14, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Mauri Model: a framework for assessing the life-force of a resource, "
             "integrating environmental, cultural, social, and economic dimensions",
         font_size=14, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Cultural landscape mapping: mapping mahinga kai, wahi tapu, "
             "and other cultural values alongside ecological data",
         font_size=14, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Traditional ecological knowledge (TEK): place-based environmental "
             "observations accumulated over generations",
         font_size=14, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "GIS as a tool, not the answer:", font_size=16, bold=True, color=RED)
add_para(tf, "Maps represent one way of knowing. They are powerful but partial. "
             "Matauranga Maori includes spatial knowledge that may not fit neatly "
             "into GIS layers (e.g., whakapapa of a river, spiritual significance).",
         font_size=14, color="#555555")

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "Participatory GIS (PGIS):", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_para(tf2, "Community-driven mapping that centres local knowledge:",
         font_size=15, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "1. Co-design: what should be mapped, and why?",
         font_size=14, color="#555555")
add_para(tf2, "2. Co-collect: community members gather spatial data",
         font_size=14, color="#555555")
add_para(tf2, "3. Co-analyse: community participates in interpretation",
         font_size=14, color="#555555")
add_para(tf2, "4. Co-own: outputs are governed by the community",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Example: Ngāi Tahu ki Murihiku Cultural Mapping Project",
         font_size=16, bold=True, color=DARK)
add_para(tf2, "", font_size=4)
add_para(tf2, "Mapped cultural values (wahi tapu, mahinga kai, ara tawhito) "
              "across Murihiku/Southland using PGIS methods. "
              "Data remains under iwi governance.",
         font_size=13, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "PGIS transforms GIS from 'expert tool' to 'community tool'.",
         font_size=15, bold=True, color=TEAL)

add_notes(sl,
    "This slide goes deeper into how matauranga Maori integrates with GIS.\n"
    "- CHI: developed by iwi researchers. Measures things western metrics miss:\n"
    "  cultural use value, spiritual health, tangata whenua connection.\n"
    "- Mauri Model: Kepa Morgan's framework. Multi-dimensional assessment\n"
    "  that can be spatialised using GIS.\n"
    "- Cultural landscape mapping: GIS layer for cultural values alongside\n"
    "  biophysical layers. Used in resource consent processes.\n"
    "- TEK: observations of environmental change over generations.\n"
    "  E.g., where eels used to be abundant, where specific plants grew.\n"
    "  This is spatial data with deep temporal depth.\n\n"
    "PGIS: the methodology for doing this respectfully.\n"
    "- Not 'GIS experts mapping Maori knowledge'.\n"
    "- Rather: 'Maori communities using GIS as one tool among many'.\n"
    "- The four 'co-' principles: design, collect, analyse, own.\n"
    "- This is the recognition justice dimension of environmental justice.")


# ── Slide 18: Case Study — Christchurch Flooding ──────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Case Study: Social Vulnerability to Flooding in Greater Christchurch")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.5)
add_para(tf, "The lab exercise brings together all concepts:", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "1. Create synthetic Christchurch meshblocks with population, age, income, housing attributes",
         font_size=16, color="#555555")
add_para(tf, "2. Normalise indicators using min-max scaling",
         font_size=16, color="#555555")
add_para(tf, "3. Construct SoVI with equal weights, then experiment with different weightings",
         font_size=16, color="#555555")
add_para(tf, "4. Map SoVI as a choropleth",
         font_size=16, color="#555555")
add_para(tf, "5. Create synthetic flood zone polygons (1% AEP)",
         font_size=16, color="#555555")
add_para(tf, "6. Overlay to identify exposed population",
         font_size=16, color="#555555")
add_para(tf, "7. Calculate distance to synthetic parks for green space access analysis",
         font_size=16, color="#555555")
add_para(tf, "8. Identify the 10 most vulnerable meshblocks in flood zones",
         font_size=16, color="#555555")
add_para(tf, "9. Create a multi-panel map showing SoVI, exposure, and green space access",
         font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "All data is synthetic. The patterns are inspired by real Christchurch geography "
             "but are NOT real data.",
         font_size=15, bold=True, color=RED)

add_notes(sl,
    "The case study integrates everything from this lecture.\n"
    "- Students work with synthetic data that mimics real Christchurch patterns.\n"
    "- The nine steps follow the lecture content sequentially.\n"
    "- Key learning moments:\n"
    "  - Step 3: comparing equal weights vs custom weights. How does the map change?\n"
    "  - Step 6: the 'aha' moment when overlay reveals who is exposed.\n"
    "  - Step 8: connecting vulnerability to exposure to identify priorities.\n"
    "  - Step 9: integration challenge. Can they combine everything in one figure?\n"
    "- The final output should look like a planning document that a council\n"
    "  could use for emergency management.\n"
    "- Emphasise: synthetic data. Real vulnerability mapping requires\n"
    "  census data, ethical review, and community engagement.")


# ── Slide 19: Summary ───────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "KEY CONCEPTS", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Today's Takeaways", font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 3.5)
add_para(tf, "1.  SoVI construction: select indicators, normalise, weight, aggregate — "
             "each step is a documented choice",
         font_size=20, color=DARK)
add_para(tf, "2.  Exposure analysis: overlay population with hazard zones to quantify who is at risk",
         font_size=20, color=DARK)
add_para(tf, "3.  Environmental justice: map distributions of benefits (parks) and burdens (pollution) "
             "across communities",
         font_size=20, color=DARK)
add_para(tf, "4.  Te Ao Māori perspectives: kaitiakitanga, data sovereignty, and mātauranga "
             "Māori are integral to ethical GIS practice in NZ",
         font_size=20, color=DARK)
add_para(tf, "5.  Combining vulnerability + exposure = spatial risk assessment for planning and "
             "emergency management",
         font_size=20, color=DARK)

tf2 = add_rich_textbox(sl, 0.8, 6.0, 11.5, 1.2)
add_para(tf2, "Next lecture (L19): Multi-Criteria Decision Analysis — formalising spatial "
              "decision-making with AHP, TOPSIS, and scenario analysis.",
         font_size=16, color="#555555")

add_notes(sl,
    "Five takeaways:\n"
    "1. SoVI is a pipeline with choices at every step. Sensitivity analysis is essential.\n"
    "2. Exposure analysis is overlay + aggregation. The same GIS skills from M1.\n"
    "3. Environmental justice mapping uses distance, buffer, and comparison analysis.\n"
    "4. Te Ao Maori is not optional in NZ. Data sovereignty is professional practice.\n"
    "5. The combination of vulnerability + exposure produces actionable risk maps.\n\n"
    "Next lecture: MCDA formalises the decision-making process. AHP for weighting,\n"
    "TOPSIS for ranking alternatives, scenario analysis for planning under uncertainty.")


# ── Slide 20: Lab Preview ───────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.0, 11.5, 0.6, "LAB 18 PREVIEW", font_size=20, bold=True,
            color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0,
            "Social Vulnerability & Environmental Justice",
            font_size=32, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)

tf = add_rich_textbox(sl, 2.0, 3.5, 9.0, 3.5)
add_para(tf, "Create synthetic Christchurch meshblocks with demographic data",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Construct a Social Vulnerability Index with normalisation and weighting",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Compare equal weights vs custom weights — how does the map change?",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Overlay population with flood zones for exposure analysis",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Map distance to green space and test for equity gaps",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Identify the 10 most vulnerable meshblocks in flood zones",
         font_size=18, color=TEAL, bullet=True)

add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "Open the Jupyter notebook: Lab18_Social_Vulnerability.ipynb",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Lab preview:\n"
    "- All data is synthetic: no census data downloads needed.\n"
    "- Six main tasks, matching the lecture content.\n"
    "- The weight comparison exercise is the key learning moment:\n"
    "  students will see how methodological choices change the result.\n"
    "- The final exercise (10 most vulnerable meshblocks in flood zones)\n"
    "  produces a table that could drive real planning decisions.\n"
    "- Remind students: treat synthetic data as real for the purpose of\n"
    "  learning the methods, but never present synthetic results as real.\n"
    "- Open the notebook and check your environment (geopandas, scipy).")


# ── Save the presentation ────────────────────────────────────────────────
pptx_path = os.path.join(SCRIPT_DIR, "L18_Social_Vulnerability.pptx")
prs.save(pptx_path)
print(f"Saved: {pptx_path} ({len(prs.slides)} slides)")
print("Done.")
