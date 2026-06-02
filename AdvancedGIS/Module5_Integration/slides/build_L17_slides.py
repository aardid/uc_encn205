"""
Build Lecture 17: GIS for Sustainability
Advanced GIS Module — Integration & Sustainability (400/600-level)

Generates:
  - Figures as PNG in slides/figures/L17_*.png
  - PowerPoint: slides/L17_GIS_Sustainability.pptx (~20 slides)

Prerequisites: Students have completed M1-M4 (programmatic mapping, cloud GIS,
remote sensing, machine learning).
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

def fig_sustainability_dimensions():
    """Diagram of spatial sustainability pillars: carbon, biodiversity, resilience, equity."""
    fig, ax = plt.subplots(figsize=(10, 7))
    ax.set_xlim(0, 12)
    ax.set_ylim(0, 9)
    ax.axis("off")

    # Central hub
    cx, cy = 6, 4.5
    hub = plt.Circle((cx, cy), 1.2, facecolor=BLUE, edgecolor="white", linewidth=3, zorder=5)
    ax.add_patch(hub)
    ax.text(cx, cy + 0.15, "Spatial", ha="center", va="center", fontsize=14,
            fontweight="bold", color="white", zorder=6)
    ax.text(cx, cy - 0.35, "Sustainability", ha="center", va="center", fontsize=12,
            fontweight="bold", color="white", zorder=6)

    # Four pillars
    pillars = [
        (2.5, 7.5, "CARBON", "#2d6a4f", "Emissions mapping\nCarbon footprinting\nLand-use change"),
        (9.5, 7.5, "BIODIVERSITY", "#40916c", "Habitat mapping\nSpecies distribution\nConnectivity"),
        (2.5, 1.5, "RESILIENCE", "#e76f51", "Hazard exposure\nInfrastructure risk\nAdaptation planning"),
        (9.5, 1.5, "EQUITY", "#264653", "Access to services\nEnvironmental justice\nVulnerability"),
    ]

    for px, py, label, color, desc in pillars:
        box = FancyBboxPatch((px - 1.8, py - 0.9), 3.6, 1.8,
                             boxstyle="round,pad=0.15", facecolor=color, alpha=0.9,
                             edgecolor="white", linewidth=2)
        ax.add_patch(box)
        ax.text(px, py + 0.35, label, ha="center", va="center", fontsize=13,
                fontweight="bold", color="white")
        ax.text(px, py - 0.35, desc, ha="center", va="center", fontsize=8,
                color="#e0e0e0", linespacing=1.4)

        # Arrow from pillar to hub
        angle_x = cx - px
        angle_y = cy - py
        length = np.sqrt(angle_x**2 + angle_y**2)
        start_x = px + angle_x / length * 1.9
        start_y = py + angle_y / length * 1.0
        end_x = cx - angle_x / length * 1.3
        end_y = cy - angle_y / length * 1.3

        ax.annotate("", xy=(end_x, end_y), xytext=(start_x, start_y),
                     arrowprops=dict(arrowstyle="->", color="#cccccc", lw=2,
                                     connectionstyle="arc3,rad=0.1"))

    # GIS tools ring
    tools = [
        (6, 8.2, "Remote Sensing"),
        (10.5, 4.5, "Machine Learning"),
        (6, 0.8, "Cloud GIS"),
        (1.5, 4.5, "Programmatic\nMapping"),
    ]
    for tx, ty, label in tools:
        ax.text(tx, ty, label, ha="center", va="center", fontsize=9,
                color=TEAL, fontweight="bold", fontstyle="italic",
                bbox=dict(boxstyle="round,pad=0.3", facecolor="#e8f8ff",
                          edgecolor=TEAL, alpha=0.8))

    ax.set_title("Spatial Dimensions of Sustainability", fontsize=16,
                 fontweight="bold", color=BLUE, pad=15)

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L17_sustainability_dimensions.png"), dpi=200,
                bbox_inches="tight", facecolor="white", transparent=False)
    plt.close()


def fig_carbon_footprint():
    """Road network colored by estimated CO2 emissions."""
    fig, ax = plt.subplots(figsize=(10, 7))
    np.random.seed(42)

    # Synthetic Canterbury road network
    # Main highways
    highways = [
        ([171.0, 171.5, 172.0, 172.5, 173.0], [-44.2, -44.0, -43.6, -43.5, -43.4]),  # SH1 approx
        ([171.5, 172.0, 172.5], [-43.8, -43.5, -43.5]),  # SH73 approx
        ([172.3, 172.6, 172.7], [-43.3, -43.5, -43.7]),  # Chch arterials
    ]

    # Secondary roads
    n_secondary = 25
    for i in range(n_secondary):
        cx = np.random.uniform(171.0, 173.0)
        cy = np.random.uniform(-44.3, -43.0)
        length = np.random.uniform(0.1, 0.4)
        angle = np.random.uniform(0, np.pi)
        x = [cx - length * np.cos(angle) / 2, cx + length * np.cos(angle) / 2]
        y = [cy - length * np.sin(angle) / 2, cy + length * np.sin(angle) / 2]
        emission = np.random.uniform(50, 500)
        color = plt.cm.YlOrRd(emission / 600)
        ax.plot(x, y, color=color, linewidth=1.5, alpha=0.7, zorder=1)

    # Plot highways with higher emissions
    for hx, hy in highways:
        emission = np.random.uniform(400, 800)
        color = plt.cm.YlOrRd(emission / 1000)
        ax.plot(hx, hy, color=color, linewidth=4, alpha=0.9, zorder=2)

    # District boundaries (light grey)
    districts_x = [
        [171.0, 173.5, 173.5, 171.0, 171.0],
        [171.0, 173.5, 173.5, 171.0, 171.0],
    ]
    districts_y = [
        [-43.0, -43.0, -43.5, -43.5, -43.0],
        [-43.5, -43.5, -44.0, -44.0, -43.5],
    ]
    for dx, dy in zip(districts_x, districts_y):
        ax.plot(dx, dy, color="#cccccc", linewidth=1, linestyle="--", alpha=0.5)

    # District labels
    ax.text(172.5, -43.45, "Christchurch", fontsize=9, ha="center", color="#666666",
            fontstyle="italic")
    ax.text(171.8, -43.8, "Ashburton", fontsize=9, ha="center", color="#666666",
            fontstyle="italic")
    ax.text(172.2, -43.15, "Waimakariri", fontsize=9, ha="center", color="#666666",
            fontstyle="italic")

    # Colorbar
    sm = plt.cm.ScalarMappable(cmap="YlOrRd", norm=plt.Normalize(0, 800))
    sm.set_array([])
    cbar = plt.colorbar(sm, ax=ax, shrink=0.6, pad=0.02)
    cbar.set_label("Estimated CO$_2$ (tonnes/yr per segment)", fontsize=10)

    ax.set_xlim(170.8, 173.5)
    ax.set_ylim(-44.4, -42.8)
    ax.set_xlabel("Longitude")
    ax.set_ylabel("Latitude")
    ax.set_title("Transport Carbon Footprint: Road Network Emissions",
                 fontsize=14, fontweight="bold", color=BLUE)
    ax.set_facecolor("#f8f8f8")

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L17_carbon_footprint.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_nbs_siting():
    """Overlay of suitability factors for nature-based solutions (tree planting)."""
    fig, axes = plt.subplots(1, 4, figsize=(14, 4))
    np.random.seed(123)

    extent = [171.0, 173.0, -44.0, -43.0]
    shape = (50, 50)

    # Factor 1: Slope (lower = better for planting)
    from scipy.ndimage import gaussian_filter
    slope = gaussian_filter(np.random.rand(*shape), sigma=5) * 35
    im1 = axes[0].imshow(slope, cmap="RdYlGn_r", extent=extent, aspect="auto",
                          vmin=0, vmax=35)
    axes[0].set_title("Slope (°)", fontsize=11, fontweight="bold")
    plt.colorbar(im1, ax=axes[0], shrink=0.7)

    # Factor 2: Distance to water (closer = better)
    water_dist = gaussian_filter(np.random.rand(*shape), sigma=6) * 5000
    im2 = axes[1].imshow(water_dist, cmap="Blues_r", extent=extent, aspect="auto",
                          vmin=0, vmax=5000)
    axes[1].set_title("Dist. to Water (m)", fontsize=11, fontweight="bold")
    plt.colorbar(im2, ax=axes[1], shrink=0.7)

    # Factor 3: Land cover suitability (1=suitable, 0=not)
    landcover = gaussian_filter(np.random.rand(*shape), sigma=4)
    landcover = (landcover > 0.45).astype(float)
    im3 = axes[2].imshow(landcover, cmap="YlGn", extent=extent, aspect="auto",
                          vmin=0, vmax=1)
    axes[2].set_title("Land Cover\nSuitability", fontsize=11, fontweight="bold")
    plt.colorbar(im3, ax=axes[2], shrink=0.7)

    # Factor 4: Combined suitability
    slope_norm = 1 - (slope / 35)
    water_norm = 1 - (water_dist / 5000)
    combined = (slope_norm * 0.3 + water_norm * 0.3 + landcover * 0.4)
    im4 = axes[3].imshow(combined, cmap="RdYlGn", extent=extent, aspect="auto",
                          vmin=0, vmax=1)
    axes[3].set_title("Combined\nSuitability", fontsize=11, fontweight="bold", color=BLUE)
    plt.colorbar(im4, ax=axes[3], shrink=0.7)

    for ax in axes:
        ax.set_xlabel("Lon", fontsize=8)
        ax.set_ylabel("Lat", fontsize=8)
        ax.tick_params(labelsize=7)

    fig.suptitle("Nature-Based Solutions Siting: Multi-Criteria Overlay",
                 fontsize=14, fontweight="bold", color=BLUE, y=1.04)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L17_nbs_siting.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_connectivity():
    """Habitat patches with connectivity corridors using graph-based approach."""
    fig, ax = plt.subplots(figsize=(10, 7))
    np.random.seed(99)

    # Generate habitat patches
    n_patches = 12
    patch_x = np.random.uniform(1, 11, n_patches)
    patch_y = np.random.uniform(1, 7, n_patches)
    patch_size = np.random.uniform(0.3, 0.8, n_patches)
    patch_quality = np.random.uniform(0.3, 1.0, n_patches)

    # Draw patches as circles
    for i in range(n_patches):
        circle = plt.Circle((patch_x[i], patch_y[i]), patch_size[i],
                             facecolor=plt.cm.Greens(patch_quality[i]),
                             edgecolor="#2d6a4f", linewidth=2, alpha=0.8, zorder=3)
        ax.add_patch(circle)
        ax.text(patch_x[i], patch_y[i], f"P{i+1}", ha="center", va="center",
                fontsize=8, fontweight="bold", color="white", zorder=4)

    # Compute nearest-neighbour connections (simple graph)
    from scipy.spatial.distance import cdist
    coords = np.column_stack([patch_x, patch_y])
    dists = cdist(coords, coords)
    np.fill_diagonal(dists, np.inf)

    # Draw connections for patches within threshold distance
    threshold = 3.5
    corridors_drawn = set()
    for i in range(n_patches):
        nearest = np.argsort(dists[i])
        for j in nearest[:3]:  # Connect to 3 nearest
            if dists[i, j] < threshold:
                edge_key = tuple(sorted([i, j]))
                if edge_key not in corridors_drawn:
                    corridors_drawn.add(edge_key)
                    dist_val = dists[i, j]
                    linewidth = max(0.5, 3 - dist_val * 0.8)
                    alpha_val = max(0.2, 1 - dist_val / threshold)

                    # Corridor as dashed line
                    ax.plot([patch_x[i], patch_x[j]], [patch_y[i], patch_y[j]],
                            color="#52b788", linewidth=linewidth, alpha=alpha_val,
                            linestyle="--", zorder=1)

                    # Distance label
                    mid_x = (patch_x[i] + patch_x[j]) / 2
                    mid_y = (patch_y[i] + patch_y[j]) / 2
                    ax.text(mid_x, mid_y, f"{dist_val:.1f}",
                            fontsize=6, ha="center", va="center",
                            color="#888888",
                            bbox=dict(facecolor="white", alpha=0.7, edgecolor="none",
                                      boxstyle="round,pad=0.1"))

    # Draw disconnected patches in red outline
    for i in range(n_patches):
        min_dist = np.min(dists[i])
        if min_dist > threshold:
            circle = plt.Circle((patch_x[i], patch_y[i]), patch_size[i] + 0.08,
                                 facecolor="none", edgecolor=RED, linewidth=2.5,
                                 linestyle=":", zorder=2)
            ax.add_patch(circle)

    # Legend
    legend_elements = [
        mpatches.Patch(facecolor="#2d6a4f", alpha=0.8, label="Habitat patch"),
        plt.Line2D([0], [0], color="#52b788", linewidth=2, linestyle="--",
                   label=f"Corridor (d < {threshold})"),
        plt.Line2D([0], [0], color=RED, linewidth=2, linestyle=":",
                   label="Isolated patch"),
    ]
    ax.legend(handles=legend_elements, loc="lower right", fontsize=9,
              framealpha=0.9, title="Connectivity", title_fontsize=10)

    ax.set_xlim(0, 12)
    ax.set_ylim(0, 8)
    ax.set_aspect("equal")
    ax.set_facecolor("#f5f9f5")
    ax.set_title("Habitat Connectivity Analysis: Graph-Based Corridors",
                 fontsize=14, fontweight="bold", color=BLUE)
    ax.set_xlabel("Easting (km)", fontsize=10)
    ax.set_ylabel("Northing (km)", fontsize=10)

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L17_connectivity.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_ecosystem_services():
    """Multi-layer diagram of ecosystem services: provisioning, regulating, cultural."""
    fig, ax = plt.subplots(figsize=(10, 7))
    ax.set_xlim(0, 12)
    ax.set_ylim(0, 9)
    ax.axis("off")

    # Three main ES categories as stacked panels
    categories = [
        (6, 7.2, "PROVISIONING SERVICES", "#1b4332",
         ["Food & fibre production", "Fresh water supply", "Timber & biomass",
          "Genetic resources"]),
        (6, 4.5, "REGULATING SERVICES", "#2d6a4f",
         ["Carbon sequestration", "Flood regulation", "Water purification",
          "Pollination", "Climate regulation"]),
        (6, 1.8, "CULTURAL SERVICES", "#40916c",
         ["Recreation & tourism", "Aesthetic values", "Spiritual significance",
          "Education & research", "Cultural identity"]),
    ]

    for cx, cy, title, color, items in categories:
        # Main box
        box = FancyBboxPatch((0.5, cy - 1.0), 11, 2.0,
                             boxstyle="round,pad=0.15", facecolor=color, alpha=0.15,
                             edgecolor=color, linewidth=2)
        ax.add_patch(box)

        # Title
        ax.text(0.9, cy + 0.6, title, fontsize=13, fontweight="bold", color=color,
                va="center")

        # Items as small badges
        n_items = len(items)
        start_x = 1.2
        for i, item in enumerate(items):
            ix = start_x + i * (10.0 / n_items)
            badge = FancyBboxPatch((ix, cy - 0.6), 10.0 / n_items - 0.3, 0.8,
                                   boxstyle="round,pad=0.1", facecolor=color,
                                   alpha=0.7, edgecolor="white", linewidth=1)
            ax.add_patch(badge)
            ax.text(ix + (10.0 / n_items - 0.3) / 2, cy - 0.2, item,
                    ha="center", va="center", fontsize=8, color="white",
                    fontweight="bold")

    # GIS integration arrows on the right
    gis_tools = [
        (11.5, 7.2, "NDVI / Land Cover\n(Remote Sensing)"),
        (11.5, 4.5, "Spatial Models\n(Machine Learning)"),
        (11.5, 1.8, "Access Analysis\n(Network GIS)"),
    ]
    for gx, gy, label in gis_tools:
        ax.annotate(label, xy=(11.0, gy), xytext=(gx - 1.5, gy + 0.9),
                    fontsize=7, color=TEAL, fontweight="bold", ha="center",
                    arrowprops=dict(arrowstyle="->", color=TEAL, lw=1.5))

    ax.set_title("Ecosystem Services: Mapping What Nature Provides",
                 fontsize=16, fontweight="bold", color=BLUE, pad=15)

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L17_ecosystem_services.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


# Generate all figures
print("Generating figures...")
fig_sustainability_dimensions()
print("  L17_sustainability_dimensions.png")
fig_carbon_footprint()
print("  L17_carbon_footprint.png")
fig_nbs_siting()
print("  L17_nbs_siting.png")
fig_connectivity()
print("  L17_connectivity.png")
fig_ecosystem_services()
print("  L17_ecosystem_services.png")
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
add_textbox(sl, 0.8, 0.8, 11.5, 0.8, "ADVANCED GIS MODULE 5: INTEGRATION & SUSTAINABILITY",
            font_size=20, bold=True, color="#aabbc8", alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 1.6, 11.5, 1.2, "GIS for Sustainability",
            font_size=44, bold=True, color=WHITE, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 3.2, 11.5, 1.0,
            "L17 — Carbon, Biodiversity, Resilience & Equity through Spatial Analysis",
            font_size=28, color=TEAL, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 5.0, 11.5, 0.5,
            "University of Canterbury  |  Te Whare Wānanga o Waitaha",
            font_size=14, color="#667788")
add_textbox(sl, 0.8, 5.6, 11.5, 0.5,
            "400/600-level  |  Module 5: Integration & Sustainability (Week 9)",
            font_size=14, color="#667788")
add_notes(sl,
    "Welcome to Module 5, where we integrate all skills from Modules 1-4.\n"
    "- M1: programmatic mapping. M2: cloud GIS. M3: remote sensing. M4: machine learning.\n"
    "- Now we apply these tools to real-world sustainability challenges.\n"
    "- Today: how GIS addresses carbon, biodiversity, resilience, and equity.\n"
    "- This is an integration lecture: we will reference tools and methods from every module.")


# ── Slide 2: Learning Objectives ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Learning Objectives")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.0)
add_para(tf, "By the end of this lecture, you will be able to:", font_size=20, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1.  Explain the four spatial dimensions of sustainability (carbon, "
             "biodiversity, resilience, equity) and how GIS addresses each",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2.  Estimate transport-related carbon emissions using road network data "
             "and emission factors in a spatial framework",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3.  Design a multi-criteria suitability analysis for nature-based solutions "
             "(NbS) siting using spatial overlay techniques",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "4.  Apply graph-based connectivity analysis to assess habitat fragmentation "
             "and identify ecological corridors",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "5.  Map ecosystem services and evaluate trade-offs between provisioning, "
             "regulating, and cultural services",
         font_size=18, color="#555555")
add_notes(sl,
    "Five objectives spanning Bloom's levels from explain to evaluate.\n"
    "1. Explain (comprehension) - the conceptual framework.\n"
    "2. Estimate (application) - carbon footprinting with spatial data.\n"
    "3. Design (synthesis) - multi-criteria overlay for NbS.\n"
    "4. Apply (application) - graph-based connectivity.\n"
    "5. Map and evaluate (analysis) - ecosystem services trade-offs.\n"
    "The lab will focus on objectives 2-4 with hands-on coding.")


# ── Slide 3: Why Sustainability Needs GIS ─────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Why Sustainability Needs GIS")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Sustainability challenges are inherently spatial:", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Where are emissions concentrated?", font_size=17, color="#555555", bullet=True)
add_para(tf, "Where should we restore ecosystems?", font_size=17, color="#555555", bullet=True)
add_para(tf, "Who is most exposed to climate hazards?", font_size=17, color="#555555", bullet=True)
add_para(tf, "How do benefits and burdens distribute spatially?", font_size=17, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "SDGs with strong spatial dimensions:", font_size=18, bold=True, color=DARK)
add_para(tf, "SDG 11: Sustainable Cities", font_size=15, color="#555555", bullet=True)
add_para(tf, "SDG 13: Climate Action", font_size=15, color="#555555", bullet=True)
add_para(tf, "SDG 15: Life on Land", font_size=15, color="#555555", bullet=True)
add_para(tf, "SDG 6: Clean Water", font_size=15, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "GIS enables:", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_para(tf2, "Spatial data integration — combine social, environmental, and economic layers",
         font_size=15, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "Scale-appropriate analysis — from local sites to global trends",
         font_size=15, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "Scenario modelling — what happens if we plant here vs. there?",
         font_size=15, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "Evidence-based communication — maps that drive decisions",
         font_size=15, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "Monitoring — satellite time series for tracking progress",
         font_size=15, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Every tool from M1-M4 has a role to play.",
         font_size=16, bold=True, color=TEAL)

add_notes(sl,
    "Frame the entire module: sustainability is spatial, and GIS is the tool.\n"
    "- Left side: the core spatial questions. These are not academic abstractions;\n"
    "  councils, government agencies, and consultancies ask these daily.\n"
    "- SDGs: the UN framework that increasingly drives policy and funding.\n"
    "  GIS is essential for reporting on spatial SDG indicators.\n"
    "- Right side: what GIS brings to the table. Note how each capability\n"
    "  maps to something students learned in M1-M4:\n"
    "  - Integration = geopandas overlay (M1)\n"
    "  - Scale = cloud GIS / GEE (M2)\n"
    "  - Scenario modelling = ML prediction (M4)\n"
    "  - Monitoring = remote sensing time series (M3)")


# ── Slide 4: Sustainability Dimensions (with figure) ──────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Four Spatial Dimensions of Sustainability")
add_image(sl, os.path.join(FIG_DIR, "L17_sustainability_dimensions.png"), 1.0, 1.2, width=11)
add_notes(sl,
    "The four pillars of spatial sustainability:\n"
    "1. CARBON: emissions mapping, carbon footprinting, land-use change carbon.\n"
    "2. BIODIVERSITY: habitat mapping, species distribution modelling, connectivity.\n"
    "3. RESILIENCE: hazard exposure, infrastructure vulnerability, adaptation.\n"
    "4. EQUITY: access to services, environmental justice, vulnerability.\n\n"
    "The outer ring shows the GIS tools (from M1-M4) that enable analysis.\n"
    "- Remote sensing for carbon and biodiversity monitoring.\n"
    "- Machine learning for prediction and classification.\n"
    "- Cloud GIS for large-scale processing.\n"
    "- Programmatic mapping for reproducible outputs.\n"
    "Today we focus on carbon and biodiversity; L18 covers resilience and equity.")


# ── Slide 5: Carbon Footprinting with Spatial Data ────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Carbon Footprinting with Spatial Data")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Spatial carbon accounting:", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Transport emissions — road network length × traffic volume × emission factor",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Land-use change — deforestation/afforestation carbon flux",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Building energy — floor area × energy intensity by building type",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Agricultural emissions — livestock density × methane factors",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Key formula (transport):", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=4)
add_para(tf, "CO₂ = L × AADT × EF × 365", font_size=16, bold=True,
         color=BLUE, font_name="Consolas")
add_para(tf, "L = road segment length (km)", font_size=13, color="#888888")
add_para(tf, "AADT = annual average daily traffic", font_size=13, color="#888888")
add_para(tf, "EF = emission factor (kg CO₂/veh-km)", font_size=13, color="#888888")

code = (
    '# Carbon estimation per road segment\n'
    'roads["length_km"] = (\n'
    '    roads.geometry.length / 1000\n'
    ')\n'
    'roads["co2_tonnes"] = (\n'
    '    roads["length_km"]\n'
    '    * roads["aadt"]\n'
    '    * roads["emission_factor"]\n'
    '    * 365 / 1e6  # kg -> tonnes\n'
    ')\n'
    '\n'
    '# Aggregate by district\n'
    'district_co2 = (\n'
    '    roads.dissolve(by="district",\n'
    '                   aggfunc="sum")\n'
    '    [["co2_tonnes"]]\n'
    ')'
)
add_code_textbox(sl, 7.0, 1.5, 5.5, 5.2, code, font_size=12)

add_notes(sl,
    "Transport carbon footprinting is a spatial problem because:\n"
    "- Road networks are spatial features with length, location, and attributes.\n"
    "- Traffic volumes vary by road type and location.\n"
    "- Emission factors vary by vehicle fleet composition.\n\n"
    "The formula: CO2 = Length * AADT * EF * 365\n"
    "- L: computed from geometry.length (in projected CRS, metres).\n"
    "- AADT: annual average daily traffic. Real data from NZTA; we use synthetic.\n"
    "- EF: emission factor. ~0.17 kg CO2/veh-km for average NZ fleet.\n"
    "- 365: convert daily to annual.\n"
    "- Divide by 1e6 to get tonnes from grams.\n\n"
    "The dissolve aggregation is key: group road segments by district polygon\n"
    "to get district-level totals. Students will implement this in the lab.")


# ── Slide 6: Carbon Footprint Map (with figure) ──────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Case Study: Canterbury Transport Emissions")
add_image(sl, os.path.join(FIG_DIR, "L17_carbon_footprint.png"), 0.8, 1.3, width=11.5)
add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "Synthetic data: road segments colored by estimated annual CO₂ emissions. "
            "Highways (high traffic) dominate the carbon budget.",
            font_size=14, color="#666666")
add_notes(sl,
    "The map shows a synthetic Canterbury road network colored by emissions.\n"
    "- Highways appear as thick, warm-colored lines (high AADT, high emissions).\n"
    "- Secondary roads are thinner, cooler colors (lower traffic).\n"
    "- Key insight: a small fraction of the network carries most of the emissions.\n"
    "- Policy implication: EV adoption on highways has the biggest carbon impact.\n"
    "- In the lab, students will build this from scratch with synthetic data,\n"
    "  then aggregate by district to create a choropleth of emissions per district.\n"
    "- Real-world equivalent: NZTA traffic count data + LINZ road centrelines.")


# ── Slide 7: Land-Use Change Emissions ───────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Land-Use Change Carbon Emissions")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Land-use change is the second-largest CO₂ source globally.",
         font_size=18, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Deforestation: release stored carbon", font_size=16, color="#555555", bullet=True)
add_para(tf, "Afforestation: sequester atmospheric carbon", font_size=16, color="#555555", bullet=True)
add_para(tf, "Wetland drainage: release methane + CO₂", font_size=16, color="#555555", bullet=True)
add_para(tf, "Urban expansion: seal soil carbon, increase transport emissions",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "GIS approach:", font_size=18, bold=True, color=BLUE)
add_para(tf, "1. Classify land cover at two time points (M3: remote sensing)",
         font_size=15, color="#555555")
add_para(tf, "2. Detect change polygons (overlay / difference)",
         font_size=15, color="#555555")
add_para(tf, "3. Apply carbon stock factors per land-cover class",
         font_size=15, color="#555555")
add_para(tf, "4. Sum flux = stock_after - stock_before",
         font_size=15, color="#555555")

code = (
    '# Land-use change carbon flux\n'
    'carbon_stocks = {\n'
    '    "forest": 200,    # tC/ha\n'
    '    "pasture": 50,\n'
    '    "urban": 10,\n'
    '    "wetland": 150,\n'
    '}\n'
    '\n'
    '# Change detection\n'
    'change = gpd.overlay(lc_2020, lc_2010,\n'
    '                     how="identity")\n'
    'change["flux_tC"] = (\n'
    '    change["class_2020"].map(carbon_stocks)\n'
    '  - change["class_2010"].map(carbon_stocks)\n'
    ') * change.geometry.area / 10000'
)
add_code_textbox(sl, 7.0, 1.5, 5.5, 5.2, code, font_size=12)

add_notes(sl,
    "Land-use change carbon accounting connects to Module 3 (remote sensing).\n"
    "- Students already know how to classify land cover from satellite imagery.\n"
    "- Here we close the loop: classification -> change detection -> carbon accounting.\n"
    "- Carbon stock factors come from IPCC guidelines or national inventories.\n"
    "- NZ-specific: MfE publishes carbon stock tables for NZ land cover classes.\n"
    "- The code shows a simplified approach: overlay two time periods, compute flux.\n"
    "- In practice: need uncertainty bounds, below-ground carbon, disturbance history.\n"
    "- Key message: remote sensing + GIS overlay = spatially explicit carbon budget.")


# ── Slide 8: Nature-Based Solutions Introduction ─────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Nature-Based Solutions (NbS): Where to Act?")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.5)
add_para(tf, "Nature-based Solutions use ecosystems to address societal challenges.",
         font_size=20, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Tree planting — carbon sequestration + biodiversity + erosion control",
         font_size=17, color="#555555", bullet=True)
add_para(tf, "Wetland restoration — flood attenuation + water quality + habitat",
         font_size=17, color="#555555", bullet=True)
add_para(tf, "Green corridors — urban cooling + recreation + ecological connectivity",
         font_size=17, color="#555555", bullet=True)
add_para(tf, "Riparian buffers — nutrient filtering + bank stability + shade",
         font_size=17, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "The spatial question: WHERE should we implement NbS for maximum benefit?",
         font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "This is a classic GIS multi-criteria analysis problem:",
         font_size=18, color=DARK)
add_para(tf, "1. Define suitability criteria (slope, proximity, land cover, soil type)",
         font_size=16, color="#555555")
add_para(tf, "2. Normalise each criterion to a common scale (0-1)",
         font_size=16, color="#555555")
add_para(tf, "3. Weight criteria by importance (equal weight, expert, AHP)",
         font_size=16, color="#555555")
add_para(tf, "4. Combine using weighted overlay to produce suitability map",
         font_size=16, color="#555555")
add_notes(sl,
    "Nature-based solutions are a hot topic in environmental policy and planning.\n"
    "- NbS co-deliver multiple benefits: climate, biodiversity, water, amenity.\n"
    "- The challenge is spatial prioritisation: limited budget, many potential sites.\n"
    "- GIS multi-criteria analysis (MCA) is the standard approach:\n"
    "  - Define criteria: physical (slope, soil), proximity (water, roads), ecological.\n"
    "  - Normalise: put all criteria on the same 0-1 scale.\n"
    "  - Weight: which criteria matter most? Equal weights are a baseline.\n"
    "  - Combine: weighted sum or weighted product.\n"
    "- Students have done overlay in M1; here we add normalisation and weighting.\n"
    "- NZ context: DOC, regional councils use exactly this for restoration planning.")


# ── Slide 9: NbS Siting Multi-Criteria (with figure) ────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Multi-Criteria Suitability Analysis for Tree Planting")
add_image(sl, os.path.join(FIG_DIR, "L17_nbs_siting.png"), 0.4, 1.3, width=12.5)
add_textbox(sl, 0.8, 6.0, 11.5, 1.0,
            "Left to right: individual suitability factors (slope, distance to water, land cover) "
            "are normalised and combined with weighted overlay to produce a final suitability map.",
            font_size=14, color="#666666")
add_notes(sl,
    "Four-panel figure showing the multi-criteria overlay process.\n"
    "1. Slope: lower slope = more suitable for planting. Normalised: 1 - slope/max.\n"
    "2. Distance to water: closer = better (for riparian planting). Normalised: 1 - dist/max.\n"
    "3. Land cover suitability: binary mask (pasture=suitable, urban/existing forest=not).\n"
    "4. Combined suitability: weighted sum of the three factors.\n"
    "   Weights here: 0.3 slope, 0.3 water, 0.4 land cover.\n\n"
    "In the lab, students will:\n"
    "- Create synthetic raster layers for each criterion.\n"
    "- Normalise using min-max scaling.\n"
    "- Experiment with different weight combinations.\n"
    "- Identify top 10% most suitable areas.\n"
    "- Discuss how changing weights changes the outcome (sensitivity analysis).")


# ── Slide 10: NbS Siting Code ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Implementing NbS Suitability Analysis in Python")

code = (
    '# Step 1: Normalise each criterion (0-1)\n'
    'slope_norm = 1 - (slope / slope.max())\n'
    'water_norm = 1 - (dist_water / dist_water.max())\n'
    'landcover_suit = (landcover == "pasture").astype(float)\n'
    '\n'
    '# Step 2: Define weights\n'
    'weights = {"slope": 0.3,\n'
    '           "water": 0.3,\n'
    '           "landcover": 0.4}\n'
    '\n'
    '# Step 3: Weighted overlay\n'
    'suitability = (\n'
    '    weights["slope"] * slope_norm\n'
    '  + weights["water"] * water_norm\n'
    '  + weights["landcover"] * landcover_suit\n'
    ')\n'
    '\n'
    '# Step 4: Identify best sites\n'
    'threshold = np.percentile(suitability, 90)\n'
    'best_sites = suitability >= threshold\n'
    'print(f"Top 10%: {best_sites.sum()} cells")'
)
add_code_textbox(sl, 0.8, 1.4, 5.5, 5.5, code, font_size=12)

tf = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf, "Design Choices", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Normalisation method: min-max is simple but sensitive to outliers. "
             "Z-score or rank-based are alternatives.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Weighting: equal weights assume all criteria are equally important. "
             "Analytic Hierarchy Process (AHP) uses pairwise comparisons.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Combination: additive (weighted sum) allows full compensation. "
             "Multiplicative punishes low scores more heavily.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Sensitivity analysis: how does the result change when weights change? "
             "Always test at least 3 weight scenarios.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Rule: the method is only as good as the criteria and weights.",
         font_size=15, bold=True, color=RED)

add_notes(sl,
    "This slide bridges theory and implementation.\n"
    "- The code is straightforward: normalise, weight, sum.\n"
    "- The challenge is in the design choices (right panel).\n"
    "- Normalisation: min-max maps to [0,1] but outliers can dominate.\n"
    "  Z-score normalisation preserves relative differences better.\n"
    "- Weighting: equal weights are the default but rarely justified.\n"
    "  AHP is a structured way to elicit expert weights.\n"
    "- Additive vs multiplicative: additive allows a good score on one criterion\n"
    "  to compensate for a poor score on another. Multiplicative does not.\n"
    "- Sensitivity analysis: if the result changes dramatically with small weight changes,\n"
    "  the analysis is not robust.\n"
    "- This connects to M4 (ML): feature importance in ML is analogous to weighting.")


# ── Slide 11: Habitat Connectivity ───────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Green Infrastructure Connectivity Analysis")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Why connectivity matters:", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Isolated habitat patches lose species faster (island biogeography)",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Corridors allow gene flow, migration, and recolonisation",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Climate change requires species to shift ranges",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Graph-based approach:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=4)
add_para(tf, "Nodes = habitat patches (centroids or polygons)",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Edges = potential corridors between patches",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Edge weight = distance or resistance between patches",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Metrics: degree, clustering coefficient, component size",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Threshold distance: maximum dispersal distance for the target species.",
         font_size=15, bold=True, color=TEAL)

code = (
    'import networkx as nx\n'
    'from scipy.spatial.distance import cdist\n'
    '\n'
    '# Build connectivity graph\n'
    'coords = np.column_stack([\n'
    '    patches.centroid.x,\n'
    '    patches.centroid.y\n'
    '])\n'
    'dists = cdist(coords, coords)\n'
    '\n'
    'G = nx.Graph()\n'
    'threshold = 5000  # 5 km dispersal\n'
    'for i in range(len(patches)):\n'
    '    G.add_node(i, area=patches.area[i])\n'
    '    for j in range(i+1, len(patches)):\n'
    '        if dists[i,j] < threshold:\n'
    '            G.add_edge(i, j,\n'
    '                       weight=dists[i,j])\n'
    '\n'
    '# Find isolated patches\n'
    'isolated = [n for n in G.nodes\n'
    '            if G.degree(n) == 0]'
)
add_code_textbox(sl, 7.0, 1.5, 5.5, 5.5, code, font_size=11)

add_notes(sl,
    "Habitat connectivity is a core concept in conservation biology.\n"
    "- Island biogeography: smaller, more isolated patches lose species faster.\n"
    "- Corridors: strips of habitat connecting patches allow movement.\n"
    "- Climate change: species need to shift ranges; corridors enable this.\n\n"
    "The graph-based approach is simple and powerful:\n"
    "- Patches become nodes in a graph.\n"
    "- If two patches are within dispersal distance, add an edge.\n"
    "- Isolated patches (degree 0) are conservation priorities for corridor creation.\n"
    "- networkx is the standard Python library for graph analysis.\n"
    "- The threshold distance is species-specific: 500m for frogs, 50km for birds.\n"
    "- More advanced: least-cost path through resistance surface (land cover classes\n"
    "  have different resistance to movement).")


# ── Slide 12: Connectivity Figure ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Habitat Patch Connectivity: Graph Visualisation")
add_image(sl, os.path.join(FIG_DIR, "L17_connectivity.png"), 0.8, 1.3, width=11.5)
add_notes(sl,
    "The figure shows a synthetic habitat connectivity analysis.\n"
    "- Green circles: habitat patches. Size reflects patch area.\n"
    "- Dashed green lines: potential corridors (distance < threshold).\n"
    "- Line thickness and opacity reflect distance (closer = stronger connection).\n"
    "- Numbers on lines: inter-patch distance.\n"
    "- Red dotted outline: isolated patches (no connections within threshold).\n"
    "  These are the highest priority for corridor restoration.\n\n"
    "In the lab, students will:\n"
    "1. Create synthetic patch polygons.\n"
    "2. Compute pairwise distances.\n"
    "3. Build a networkx graph.\n"
    "4. Identify isolated patches.\n"
    "5. Visualise the network on a map.\n"
    "6. Experiment with different threshold distances.")


# ── Slide 13: Ecosystem Services Mapping ─────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Ecosystem Services Mapping")
add_image(sl, os.path.join(FIG_DIR, "L17_ecosystem_services.png"), 0.8, 1.3, width=11.5)
add_notes(sl,
    "Ecosystem services (ES) are the benefits people obtain from ecosystems.\n"
    "Three categories (Millennium Ecosystem Assessment, 2005):\n"
    "1. Provisioning: food, water, timber, fibre.\n"
    "2. Regulating: carbon sequestration, flood control, pollination, water purification.\n"
    "3. Cultural: recreation, aesthetics, spiritual values, education.\n\n"
    "GIS enables spatial mapping of ES:\n"
    "- Provisioning: agricultural productivity maps (yield * area).\n"
    "- Regulating: carbon stock maps (from land cover), flood storage (from elevation).\n"
    "- Cultural: accessibility analysis (distance to parks, viewshed analysis).\n\n"
    "Key challenge: ES trade-offs. Maximising provisioning (intensive farming)\n"
    "often reduces regulating (carbon, water quality) and cultural (aesthetics).\n"
    "GIS helps visualise and quantify these trade-offs spatially.")


# ── Slide 14: ES Trade-offs ──────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Mapping Ecosystem Service Trade-offs")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Trade-off analysis with GIS:", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "1. Map multiple ES layers (carbon, water, recreation) over the same area",
         font_size=15, color="#555555")
add_para(tf, "2. Normalise each ES to a common scale (0-1)",
         font_size=15, color="#555555")
add_para(tf, "3. Identify hotspots where multiple ES are high (synergies)",
         font_size=15, color="#555555")
add_para(tf, "4. Identify areas where one ES is high but others are low (trade-offs)",
         font_size=15, color="#555555")
add_para(tf, "5. Use correlation analysis or radar charts to compare",
         font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Common trade-offs:", font_size=18, bold=True, color=DARK)
add_para(tf, "Food production ↔ carbon storage", font_size=15, color="#555555", bullet=True)
add_para(tf, "Timber harvest ↔ biodiversity", font_size=15, color="#555555", bullet=True)
add_para(tf, "Urban development ↔ flood regulation", font_size=15, color="#555555", bullet=True)
add_para(tf, "Intensive farming ↔ water quality", font_size=15, color="#555555", bullet=True)

code = (
    '# ES hotspot analysis\n'
    'es_layers = ["carbon", "water",\n'
    '             "biodiversity", "recreation"]\n'
    '\n'
    '# Normalise each ES layer\n'
    'for es in es_layers:\n'
    '    gdf[f"{es}_norm"] = (\n'
    '        gdf[es] - gdf[es].min()\n'
    '    ) / (gdf[es].max() - gdf[es].min())\n'
    '\n'
    '# Count ES above threshold\n'
    'threshold = 0.7\n'
    'norm_cols = [f"{es}_norm"\n'
    '             for es in es_layers]\n'
    'gdf["hotspot_count"] = (\n'
    '    (gdf[norm_cols] > threshold)\n'
    '    .sum(axis=1)\n'
    ')\n'
    '\n'
    '# Map hotspots\n'
    'gdf.plot(column="hotspot_count",\n'
    '         cmap="YlGn", legend=True)'
)
add_code_textbox(sl, 7.0, 1.5, 5.5, 5.5, code, font_size=11)

add_notes(sl,
    "Trade-off analysis is where sustainability gets real.\n"
    "- You cannot maximise everything everywhere. Choices must be made.\n"
    "- GIS helps by showing WHERE trade-offs occur and HOW LARGE they are.\n"
    "- The hotspot approach: normalise all ES, count how many are above a threshold.\n"
    "  Cells with high counts are synergy hotspots (protect these!).\n"
    "  Cells with only one high ES are potential trade-off zones.\n"
    "- The code is simple: normalise, threshold, count. But the interpretation requires\n"
    "  understanding of the ecological and social context.\n"
    "- Advanced: Pareto optimality, multi-objective optimisation, InVEST model suite.")


# ── Slide 15: Canterbury Case Study ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Case Study: Canterbury Transport CO₂ by District")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Step-by-step approach:", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "1. Create synthetic road network with road type and traffic volume",
         font_size=15, color="#555555")
add_para(tf, "2. Assign emission factors by road type:", font_size=15, color="#555555")
add_para(tf, "   Motorway: 0.20 kg/veh-km (higher speed, heavier vehicles)",
         font_size=13, color="#888888")
add_para(tf, "   State highway: 0.17 kg/veh-km (mixed fleet)",
         font_size=13, color="#888888")
add_para(tf, "   Local road: 0.15 kg/veh-km (lower speed, lighter vehicles)",
         font_size=13, color="#888888")
add_para(tf, "3. Calculate CO₂ per segment: L × AADT × EF × 365",
         font_size=15, color="#555555")
add_para(tf, "4. Spatial join: roads to district polygons",
         font_size=15, color="#555555")
add_para(tf, "5. Aggregate: sum emissions by district",
         font_size=15, color="#555555")
add_para(tf, "6. Map: choropleth of district-level emissions",
         font_size=15, color="#555555")

code = (
    '# Spatial join + aggregate\n'
    'roads_in_districts = gpd.sjoin(\n'
    '    roads, districts,\n'
    '    how="inner", predicate="within"\n'
    ')\n'
    '\n'
    'district_emissions = (\n'
    '    roads_in_districts\n'
    '    .groupby("district")\n'
    '    ["co2_tonnes"]\n'
    '    .sum()\n'
    '    .reset_index()\n'
    ')\n'
    '\n'
    '# Merge back to district polygons\n'
    'districts = districts.merge(\n'
    '    district_emissions,\n'
    '    on="district"\n'
    ')\n'
    'districts.plot(\n'
    '    column="co2_tonnes",\n'
    '    cmap="YlOrRd", legend=True\n'
    ')'
)
add_code_textbox(sl, 7.0, 1.5, 5.5, 5.5, code, font_size=11)

add_notes(sl,
    "This is the lab case study: the entire workflow from data to map.\n"
    "- Step 1: students create synthetic LineStrings for roads.\n"
    "- Step 2: emission factors by road type. Real values from MfE/MoT.\n"
    "- Step 3: the carbon formula applied to each segment.\n"
    "- Step 4: gpd.sjoin to assign each road segment to a district.\n"
    "- Step 5: groupby + sum to get district totals.\n"
    "- Step 6: merge back and plot as choropleth.\n"
    "- This integrates M1 skills (geopandas, overlay, choropleth mapping)\n"
    "  with the sustainability content from today's lecture.\n"
    "- Discussion: what are the limitations of this approach?\n"
    "  - Synthetic data != real traffic patterns.\n"
    "  - Emission factors are fleet-average, not vehicle-specific.\n"
    "  - Does not account for congestion, cold starts, gradient effects.")


# ── Slide 16: Advanced Connectivity Methods ──────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Advanced: Least-Cost Path Connectivity")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Beyond nearest-neighbour:", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "Euclidean distance ignores landscape barriers (roads, rivers, urban areas).",
         font_size=16, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Least-cost path uses a resistance surface:", font_size=16, color=DARK)
add_para(tf, "  Each land cover class has a resistance value:", font_size=14, color="#555555")
add_para(tf, "  Forest = 1 (easy), Pasture = 5, Road = 50, Urban = 100",
         font_size=14, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "Cost-distance: cumulative cost from each patch to all cells",
         font_size=16, color="#555555")
add_para(tf, "Corridor: sum of cost-distance from two patches; low values = best corridor",
         font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Tools: scikit-image (graph), rasterio (raster), GDAL proximity",
         font_size=14, color=TEAL)

code = (
    '# Resistance surface\n'
    'resistance = {\n'
    '    "forest": 1, "scrub": 3,\n'
    '    "pasture": 5, "crop": 8,\n'
    '    "road": 50, "urban": 100\n'
    '}\n'
    'resist_grid = np.vectorize(\n'
    '    resistance.get\n'
    ')(landcover_array)\n'
    '\n'
    '# Cost-distance (simplified)\n'
    'from skimage.graph import MCP_Geometric\n'
    'mcp = MCP_Geometric(resist_grid)\n'
    'cost, traceback = mcp.find_costs(\n'
    '    starts=patch_cells\n'
    ')\n'
    '\n'
    '# Best corridor between patches\n'
    'corridor = cost_from_A + cost_from_B\n'
    'best_corridor = corridor < threshold'
)
add_code_textbox(sl, 7.0, 1.5, 5.5, 5.5, code, font_size=11)

add_notes(sl,
    "This slide is for the 600-level students and advanced learners.\n"
    "- Euclidean distance is a poor proxy for ecological connectivity.\n"
    "  A 1km gap across a highway is much harder to cross than 1km through forest.\n"
    "- Least-cost path analysis accounts for landscape resistance.\n"
    "- The resistance surface is a raster where each cell has a cost of crossing.\n"
    "- Cost-distance: the accumulated cost from a source patch to every cell.\n"
    "- Corridor: where cost-distance from two patches overlaps at low values.\n"
    "- scikit-image MCP_Geometric is a Python-native solution (no ArcGIS needed).\n"
    "- Circuitscape is the gold standard for connectivity modelling (circuit theory).\n"
    "- This is a full research method used in conservation planning worldwide.")


# ── Slide 17: NZ Context — DOC & Regional Councils ────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "NZ Context: Sustainability GIS in Practice")

tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.5)
add_para(tf, "Department of Conservation (DOC)", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Predator Free 2050: spatial prioritisation of pest control",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "National Wetland Inventory: extent mapping + condition assessment",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Conservation Management Strategies: landscape connectivity",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Environment Canterbury (ECan)", font_size=20, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "Canterbury Water Management: nutrient budgets by catchment",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Biodiversity Strategy: significant natural areas mapping",
         font_size=15, color="#555555", bullet=True)
add_para(tf, "Climate change adaptation: coastal erosion hazard zones",
         font_size=15, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.5, 5.5, 5.5)
add_para(tf2, "Ministry for the Environment (MfE)", font_size=20, bold=True, color=BLUE)
add_para(tf2, "", font_size=4)
add_para(tf2, "NZ Emissions Trading Scheme: forest carbon mapping",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "National Environmental Standards: mapping compliance",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "Environmental reporting: SDG indicator tracking",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "", font_size=8)
add_para(tf2, "National Institute of Water & Atmospheric Research (NIWA)",
         font_size=20, bold=True, color=BLUE)
add_para(tf2, "", font_size=4)
add_para(tf2, "Flood modelling: RiskScape platform",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "Marine ecosystem mapping: benthic habitat classification",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "Climate projections: downscaled spatial scenarios",
         font_size=15, color="#555555", bullet=True)
add_para(tf2, "", font_size=8)
add_para(tf2, "Every one of these uses the skills from M1-M4.",
         font_size=16, bold=True, color=TEAL)

add_notes(sl,
    "Ground the lecture in NZ reality. These are potential employers.\n"
    "- DOC: conservation-focused GIS. Predator Free 2050 is a flagship programme.\n"
    "- ECan: regional council with huge GIS capacity. Water management is spatial.\n"
    "- MfE: national policy + reporting. ETS requires forest carbon mapping.\n"
    "- NIWA: research institute with strong spatial capabilities. RiskScape\n"
    "  is a NZ-built platform for multi-hazard risk assessment.\n"
    "- For students: these organisations hire GIS analysts and data scientists.\n"
    "  The skills you are learning in this module are directly applicable.\n"
    "- 600-level students: several of these offer summer scholarships and internships.")


# ── Slide 18: Integrating M1-M4 Skills ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Integration: How M1-M4 Skills Support Sustainability GIS")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.5)
add_para(tf, "Module 1: Programmatic Mapping", font_size=18, bold=True, color=BLUE)
add_para(tf, "   → Reproducible sustainability maps and dashboards. Choropleth of emissions by district.",
         font_size=15, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Module 2: Cloud GIS", font_size=18, bold=True, color=BLUE)
add_para(tf, "   → Large-scale processing. National-level carbon accounting from satellite data.",
         font_size=15, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Module 3: Remote Sensing", font_size=18, bold=True, color=BLUE)
add_para(tf, "   → Land cover classification for carbon stocks. NDVI for ecosystem health monitoring.",
         font_size=15, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Module 4: Machine Learning", font_size=18, bold=True, color=BLUE)
add_para(tf, "   → Predictive modelling for NbS siting. Species distribution models for biodiversity.",
         font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Module 5 is not a new set of tools — it is the APPLICATION of all tools to real problems.",
         font_size=18, bold=True, color=TEAL)

add_notes(sl,
    "This is the integration message. Module 5 does not introduce new libraries;\n"
    "it shows how to combine everything for sustainability applications.\n"
    "- M1: the mapping engine. Every sustainability analysis ends with a map.\n"
    "- M2: the scale engine. National carbon accounting requires GEE-scale processing.\n"
    "- M3: the observation engine. Satellites provide the raw data for change detection.\n"
    "- M4: the prediction engine. ML models predict where to plant, which areas are at risk.\n"
    "- M5: the integration. Bring all four together for decision support.\n"
    "- The assignment for Module 5 will require students to combine skills from at least\n"
    "  three modules in a sustainability context.")


# ── Slide 19: Summary ───────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "KEY CONCEPTS", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Today's Takeaways", font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 3.5)
add_para(tf, "1.  Sustainability has four spatial pillars: carbon, biodiversity, resilience, equity",
         font_size=20, color=DARK)
add_para(tf, "2.  Transport carbon footprinting: CO₂ = L × AADT × EF × 365, aggregated by spatial unit",
         font_size=20, color=DARK)
add_para(tf, "3.  NbS siting uses multi-criteria analysis: normalise, weight, overlay",
         font_size=20, color=DARK)
add_para(tf, "4.  Habitat connectivity: graph-based analysis identifies corridors and isolated patches",
         font_size=20, color=DARK)
add_para(tf, "5.  Ecosystem services mapping reveals spatial trade-offs between competing benefits",
         font_size=20, color=DARK)

tf2 = add_rich_textbox(sl, 0.8, 6.0, 11.5, 1.2)
add_para(tf2, "Next lecture (L18): Social Vulnerability & Environmental Justice — "
              "who is most exposed to hazards, and who has the least access to resources?",
         font_size=16, color="#555555")

add_notes(sl,
    "Five takeaways:\n"
    "1. The four pillars frame the entire module. Today focused on carbon + biodiversity.\n"
    "2. Carbon footprinting is a spatial accounting exercise. Students can now do this.\n"
    "3. NbS siting is multi-criteria analysis (MCA). Design choices matter.\n"
    "4. Connectivity is graph theory applied to ecology. Simple but powerful.\n"
    "5. ES trade-offs are the hard policy questions. GIS makes them visible.\n\n"
    "Next lecture: we shift to the human side of sustainability. Social vulnerability,\n"
    "environmental justice, and equity mapping. Who bears the burden? Who benefits?")


# ── Slide 20: Lab Preview ───────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.0, 11.5, 0.6, "LAB 17 PREVIEW", font_size=20, bold=True,
            color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0,
            "GIS for Sustainability: Carbon, Connectivity & Suitability",
            font_size=32, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)

tf = add_rich_textbox(sl, 2.0, 3.5, 9.0, 3.5)
add_para(tf, "Build a synthetic Canterbury road network with traffic data",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Estimate CO₂ emissions per road segment using emission factors",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Aggregate emissions by district and create a choropleth",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Create a NbS suitability map using multi-criteria overlay",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Analyse habitat connectivity with graph-based methods",
         font_size=18, color=TEAL, bullet=True)
add_para(tf, "Build a dashboard-style multi-panel sustainability map",
         font_size=18, color=TEAL, bullet=True)

add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "Open the Jupyter notebook: Lab17_GIS_Sustainability.ipynb",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Preview the lab:\n"
    "- All data is synthetic: no downloads needed.\n"
    "- Three main exercises: carbon, NbS siting, connectivity.\n"
    "- Final exercise: combine all three into a multi-panel dashboard map.\n"
    "- This is the integration challenge: can you combine M1 skills (mapping)\n"
    "  with the sustainability content from today?\n"
    "- Remind students to open the notebook and check their environment.")


# ── Save the presentation ────────────────────────────────────────────────
pptx_path = os.path.join(SCRIPT_DIR, "L17_GIS_Sustainability.pptx")
prs.save(pptx_path)
print(f"Saved: {pptx_path} ({len(prs.slides)} slides)")
print("Done.")
