"""
Build Lecture 04: Coordinate Reference Systems & Projections

Generates:
  - Figures as PNG in Lectures/figures/L04_*.png
  - PowerPoint: Lectures/Lecture04_CRS_Projections.pptx (20 slides)
  - Lecture notes: Lectures/notes/Lecture04_Notes.docx

Target: 20 slides, ~30 min lecture + 15 min demo + 5 min discussion
"""

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch, Arc, Ellipse, Polygon as MplPoly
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

def fig_geoid_ellipsoid():
    """Conceptual cross-section showing Earth's surface, geoid, and ellipsoid."""
    fig, ax = plt.subplots(figsize=(10, 5))
    ax.set_xlim(-5, 5)
    ax.set_ylim(-3.5, 3.5)
    ax.set_aspect("equal")
    ax.axis("off")

    # Ellipsoid (smooth mathematical surface)
    theta = np.linspace(0, 2 * np.pi, 200)
    a, b = 4.0, 2.5  # semi-major, semi-minor
    ex = a * np.cos(theta)
    ey = b * np.sin(theta)
    ax.plot(ex, ey, color=TEAL, linewidth=2.5, linestyle="--", label="Ellipsoid (mathematical)")

    # Geoid (irregular surface - slightly bumpy)
    np.random.seed(42)
    geoid_r = np.zeros_like(theta)
    for k in range(3, 12):
        geoid_r += np.random.uniform(-0.08, 0.08) * np.sin(k * theta + np.random.uniform(0, 2 * np.pi))
    gx = (a + 0.15 + geoid_r) * np.cos(theta)
    gy = (b + 0.15 + geoid_r) * np.sin(theta)
    ax.plot(gx, gy, color="#28a745", linewidth=2.5, linestyle="-.", label="Geoid (gravity surface)")

    # Earth's surface (more irregular)
    surf_r = np.zeros_like(theta)
    for k in range(2, 20):
        amp = np.random.uniform(-0.15, 0.15) * (1.0 / (k * 0.5))
        surf_r += amp * np.sin(k * theta + np.random.uniform(0, 2 * np.pi))
    # Add some mountain bumps
    mountain_mask = np.exp(-((theta - 1.2) ** 2) / 0.05) * 0.6
    mountain_mask += np.exp(-((theta - 3.5) ** 2) / 0.08) * 0.4
    mountain_mask += np.exp(-((theta - 5.0) ** 2) / 0.04) * 0.3
    surf_r += mountain_mask
    sx = (a + 0.3 + surf_r) * np.cos(theta)
    sy = (b + 0.3 + surf_r) * np.sin(theta)
    ax.fill(sx, sy, alpha=0.15, color="#8B4513")
    ax.plot(sx, sy, color="#8B4513", linewidth=2.0, label="Earth's actual surface")

    # Labels with arrows
    ax.annotate("Ellipsoid\n(smooth mathematical\napproximation)", xy=(3.8, 1.2), xytext=(4.5, 2.8),
                fontsize=9, fontweight="bold", color=TEAL, ha="center",
                arrowprops=dict(arrowstyle="->", color=TEAL, lw=1.5))
    ax.annotate("Geoid\n(mean sea level\ngravity surface)", xy=(-3.5, 1.8), xytext=(-4.5, 3.0),
                fontsize=9, fontweight="bold", color="#28a745", ha="center",
                arrowprops=dict(arrowstyle="->", color="#28a745", lw=1.5))
    ax.annotate("Physical\nEarth surface", xy=(0.8, 3.0), xytext=(2.0, 3.3),
                fontsize=9, fontweight="bold", color="#8B4513", ha="center",
                arrowprops=dict(arrowstyle="->", color="#8B4513", lw=1.5))

    # Show separation between surfaces
    angle_idx = 50
    px_e = a * np.cos(theta[angle_idx])
    py_e = b * np.sin(theta[angle_idx])
    px_g = gx[angle_idx]
    py_g = gy[angle_idx]
    px_s = sx[angle_idx]
    py_s = sy[angle_idx]
    ax.annotate("", xy=(px_s, py_s), xytext=(px_e, py_e),
                arrowprops=dict(arrowstyle="<->", color="#666666", lw=1.2))
    ax.text((px_s + px_e) / 2 + 0.3, (py_s + py_e) / 2, "Separation\nvaries",
            fontsize=7, color="#666666", ha="left")

    ax.legend(loc="lower center", fontsize=10, framealpha=0.9, ncol=3,
              bbox_to_anchor=(0.5, -0.12))
    ax.set_title("Earth's Three Surfaces", fontsize=14, fontweight="bold", color=BLUE, pad=10)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L04_geoid_ellipsoid.png"), dpi=200, bbox_inches="tight",
                facecolor="white", transparent=False)
    plt.close()


def fig_projection_families():
    """Three panels: cylindrical, conic, planar projection concepts."""
    fig, axes = plt.subplots(1, 3, figsize=(12, 4.5))

    for ax in axes:
        ax.set_xlim(-2.5, 2.5)
        ax.set_ylim(-2.5, 2.5)
        ax.set_aspect("equal")
        ax.axis("off")

    # --- Panel 1: Cylindrical ---
    ax = axes[0]
    # Draw globe
    circle = plt.Circle((0, 0), 1.2, fill=False, edgecolor=BLUE, linewidth=2)
    ax.add_patch(circle)
    # Draw equator and latitude lines
    for lat_y in [-0.6, 0, 0.6]:
        half_w = np.sqrt(max(0, 1.2**2 - lat_y**2))
        ax.plot([-half_w, half_w], [lat_y, lat_y], color=BLUE, linewidth=0.5, alpha=0.5)
    # Draw cylinder wrapping around
    ax.plot([-1.2, -1.2], [-2.0, 2.0], color=RED, linewidth=2.5)
    ax.plot([1.2, 1.2], [-2.0, 2.0], color=RED, linewidth=2.5)
    ax.plot([-1.2, 1.2], [2.0, 2.0], color=RED, linewidth=2.5)
    ax.plot([-1.2, 1.2], [-2.0, -2.0], color=RED, linewidth=2.5)
    # Projection rays from center
    for angle in np.linspace(-0.8, 0.8, 5):
        ray_x = 1.2 * np.cos(angle)
        ray_y = 1.2 * np.sin(angle)
        ax.plot([0, 1.2], [0, ray_y], color="#cccccc", linewidth=0.5, linestyle=":")
    ax.set_title("Cylindrical\n(e.g. Mercator, Transverse Mercator)", fontsize=10,
                 fontweight="bold", color=BLUE)
    ax.text(0, -2.3, "Wraps a cylinder\naround the globe", fontsize=8, ha="center",
            color="#555555", style="italic")

    # --- Panel 2: Conic ---
    ax = axes[1]
    circle = plt.Circle((0, 0), 1.2, fill=False, edgecolor=BLUE, linewidth=2)
    ax.add_patch(circle)
    for lat_y in [-0.6, 0, 0.6]:
        half_w = np.sqrt(max(0, 1.2**2 - lat_y**2))
        ax.plot([-half_w, half_w], [lat_y, lat_y], color=BLUE, linewidth=0.5, alpha=0.5)
    # Draw cone
    ax.plot([0, -1.8], [2.2, -0.3], color=RED, linewidth=2.5)
    ax.plot([0, 1.8], [2.2, -0.3], color=RED, linewidth=2.5)
    # Contact circle
    contact_y = 0.6
    contact_w = np.sqrt(max(0, 1.2**2 - contact_y**2))
    ax.plot([-contact_w - 0.1, contact_w + 0.1], [contact_y, contact_y],
            color=RED, linewidth=1.5, linestyle="--")
    ax.set_title("Conic\n(e.g. Lambert Conformal Conic)", fontsize=10,
                 fontweight="bold", color=BLUE)
    ax.text(0, -2.3, "Places a cone\nover the globe", fontsize=8, ha="center",
            color="#555555", style="italic")

    # --- Panel 3: Planar (Azimuthal) ---
    ax = axes[2]
    circle = plt.Circle((0, 0), 1.2, fill=False, edgecolor=BLUE, linewidth=2)
    ax.add_patch(circle)
    for lat_y in [-0.6, 0, 0.6]:
        half_w = np.sqrt(max(0, 1.2**2 - lat_y**2))
        ax.plot([-half_w, half_w], [lat_y, lat_y], color=BLUE, linewidth=0.5, alpha=0.5)
    # Draw tangent plane at top
    ax.plot([-2.0, 2.0], [1.2, 1.2], color=RED, linewidth=2.5)
    # Projection rays
    for angle in np.linspace(-0.6, 0.6, 5):
        px = 1.2 * np.sin(angle)
        py = 1.2 * np.cos(angle)
        ax.plot([0, px * 1.5], [0, 1.2], color="#cccccc", linewidth=0.5, linestyle=":")
    ax.set_title("Planar (Azimuthal)\n(e.g. Stereographic, Orthographic)", fontsize=10,
                 fontweight="bold", color=BLUE)
    ax.text(0, -2.3, "Touches a flat plane\nto the globe", fontsize=8, ha="center",
            color="#555555", style="italic")

    fig.suptitle("Projection Families — How to Flatten the Earth", fontsize=14,
                 fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L04_projection_families.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_nz_crs():
    """Diagram of NZ coordinate systems: WGS84/NZGD2000 → NZTM2000."""
    fig, ax = plt.subplots(figsize=(10, 5))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 6)
    ax.axis("off")

    # Geographic CRS box
    box1 = FancyBboxPatch((0.3, 3.5), 3.8, 2.0, boxstyle="round,pad=0.15",
                          facecolor=TEAL, edgecolor="white", linewidth=2, alpha=0.9)
    ax.add_patch(box1)
    ax.text(2.2, 5.0, "Geographic CRS", ha="center", va="center", fontsize=14,
            fontweight="bold", color="white")
    ax.text(2.2, 4.3, "NZGD2000 / WGS84", ha="center", va="center", fontsize=11,
            color="white")
    ax.text(2.2, 3.85, "EPSG:4326", ha="center", va="center", fontsize=10,
            color="#d0f0f8", fontweight="bold")

    # Projected CRS box
    box2 = FancyBboxPatch((5.9, 3.5), 3.8, 2.0, boxstyle="round,pad=0.15",
                          facecolor=BLUE, edgecolor="white", linewidth=2, alpha=0.9)
    ax.add_patch(box2)
    ax.text(7.8, 5.0, "Projected CRS", ha="center", va="center", fontsize=14,
            fontweight="bold", color="white")
    ax.text(7.8, 4.3, "NZTM2000", ha="center", va="center", fontsize=11,
            color="white")
    ax.text(7.8, 3.85, "EPSG:2193", ha="center", va="center", fontsize=10,
            color="#aabbc8", fontweight="bold")

    # Arrow between them
    ax.annotate("", xy=(5.8, 4.5), xytext=(4.2, 4.5),
                arrowprops=dict(arrowstyle="->, head_width=0.3", color=RED, lw=3))
    ax.text(5.0, 4.85, "to_crs()", ha="center", va="center", fontsize=11,
            fontweight="bold", color=RED)
    ax.text(5.0, 4.15, "Projection", ha="center", va="center", fontsize=9,
            color="#666666")

    # Details below - Geographic
    details_geo = [
        "Units: degrees (lat/lon)",
        "Datum: GRS80 ellipsoid",
        "Range: -180° to 180°, -90° to 90°",
        "Use: GPS, global data exchange",
    ]
    y_start = 2.8
    for i, txt in enumerate(details_geo):
        ax.text(2.2, y_start - i * 0.45, txt, ha="center", va="center",
                fontsize=9, color="#555555")

    # Details below - Projected
    details_proj = [
        "Units: metres (easting/northing)",
        "Origin: 173°E, 0°S (equator)",
        "Scale factor: 0.9996 at CM",
        "Use: NZ engineering & mapping",
    ]
    for i, txt in enumerate(details_proj):
        ax.text(7.8, y_start - i * 0.45, txt, ha="center", va="center",
                fontsize=9, color="#555555")

    # Meridional circuits note
    box3 = FancyBboxPatch((2.5, 0.2), 5.0, 0.8, boxstyle="round,pad=0.1",
                          facecolor=LIGHT, edgecolor="#cccccc", linewidth=1)
    ax.add_patch(box3)
    ax.text(5.0, 0.6, "NZ also has meridional circuits (local projections) — NZGD2000 / xxx Circuit",
            ha="center", va="center", fontsize=9, color=DARK, fontweight="bold")

    ax.set_title("New Zealand Coordinate Reference Systems", fontsize=14,
                 fontweight="bold", color=BLUE, pad=10)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L04_nz_crs.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_distortion():
    """Mercator vs equal-area comparison showing distortion at different latitudes."""
    fig, axes = plt.subplots(1, 2, figsize=(10, 5))

    # --- Mercator-like distortion ---
    ax = axes[0]
    ax.set_xlim(-180, 180)
    ax.set_ylim(-85, 85)
    ax.set_aspect("auto")
    ax.set_facecolor("#e8f4fd")

    # Draw simplified country rectangles at different latitudes to show distortion
    # In Mercator, areas near poles appear larger
    countries = [
        # (x_center, y_center, true_width_deg, true_height_deg, label, color)
        (20, 0, 55, 55, "Africa", "#28a745"),          # Equatorial - true size
        (-45, -15, 40, 40, "Brazil", "#ffc107"),        # Near equator
        (-100, 45, 50, 20, "Canada", "#dc3545"),        # Mid-latitude
        (-40, 65, 20, 15, "Greenland", "#17a2b8"),      # High latitude
        (100, 55, 60, 20, "Russia", "#6c757d"),         # High latitude
    ]

    for cx, cy, w, h, label, color in countries:
        # In Mercator, the apparent height is stretched by 1/cos(lat)
        merc_stretch = 1.0 / max(np.cos(np.radians(cy)), 0.15)
        apparent_h = h * min(merc_stretch, 4)
        rect = mpatches.Rectangle((cx - w / 2, cy - apparent_h / 2), w, apparent_h,
                                   facecolor=color, edgecolor="black", linewidth=1, alpha=0.7)
        ax.add_patch(rect)
        ax.text(cx, cy, label, ha="center", va="center", fontsize=8, fontweight="bold", color="white")

    # Grid lines
    for lat in range(-60, 80, 20):
        ax.axhline(lat, color="white", linewidth=0.3, alpha=0.6)
    for lon in range(-150, 180, 30):
        ax.axvline(lon, color="white", linewidth=0.3, alpha=0.6)

    ax.set_title("Mercator Projection", fontsize=12, fontweight="bold", color=BLUE)
    ax.set_xlabel("Preserves shape, distorts area", fontsize=9, color="#555555")
    ax.set_xticks([])
    ax.set_yticks([])

    # --- Equal-area representation ---
    ax = axes[1]
    ax.set_xlim(-180, 180)
    ax.set_ylim(-85, 85)
    ax.set_aspect("auto")
    ax.set_facecolor("#e8f4fd")

    for cx, cy, w, h, label, color in countries:
        # Equal area - show true proportional sizes
        rect = mpatches.Rectangle((cx - w / 2, cy - h / 2), w, h,
                                   facecolor=color, edgecolor="black", linewidth=1, alpha=0.7)
        ax.add_patch(rect)
        ax.text(cx, cy, label, ha="center", va="center", fontsize=8, fontweight="bold", color="white")

    for lat in range(-60, 80, 20):
        ax.axhline(lat, color="white", linewidth=0.3, alpha=0.6)
    for lon in range(-150, 180, 30):
        ax.axvline(lon, color="white", linewidth=0.3, alpha=0.6)

    ax.set_title("Equal-Area Projection", fontsize=12, fontweight="bold", color=BLUE)
    ax.set_xlabel("Preserves area, distorts shape", fontsize=9, color="#555555")
    ax.set_xticks([])
    ax.set_yticks([])

    # Key insight text
    fig.text(0.5, -0.02,
             "Greenland appears as large as Africa in Mercator — in reality Africa is 14× bigger!",
             ha="center", fontsize=10, fontweight="bold", color=RED, style="italic")

    fig.suptitle("Projection Distortion — No Projection Is Perfect", fontsize=14,
                 fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L04_distortion.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_set_vs_to_crs():
    """Two-panel diagram: set_crs just labels, to_crs transforms coordinates."""
    fig, axes = plt.subplots(1, 2, figsize=(11, 5))

    # --- Panel 1: set_crs() ---
    ax = axes[0]
    ax.set_xlim(-1, 11)
    ax.set_ylim(-1, 8)
    ax.axis("off")

    # Before box
    box_before = FancyBboxPatch((0, 5), 4.5, 2.2, boxstyle="round,pad=0.15",
                                facecolor="#fff3cd", edgecolor="#ffc107", linewidth=2)
    ax.add_patch(box_before)
    ax.text(2.25, 6.7, "Before", fontsize=11, fontweight="bold", color="#856404", ha="center")
    ax.text(2.25, 6.1, "CRS = None", fontsize=10, color="#856404", ha="center")
    ax.text(2.25, 5.5, "(172.6, -43.5)", fontsize=10, color="#856404", ha="center",
            fontfamily="monospace")

    # Arrow
    ax.annotate("", xy=(8.0, 6.1), xytext=(5.0, 6.1),
                arrowprops=dict(arrowstyle="->, head_width=0.2", color="#28a745", lw=2.5))
    ax.text(6.5, 6.65, "set_crs(4326)", fontsize=11, fontweight="bold", color="#28a745",
            ha="center", fontfamily="monospace")

    # After box
    box_after = FancyBboxPatch((6.5, 5), 4.5, 2.2, boxstyle="round,pad=0.15",
                               facecolor="#d4edda", edgecolor="#28a745", linewidth=2)
    ax.add_patch(box_after)
    ax.text(8.75, 6.7, "After", fontsize=11, fontweight="bold", color="#155724", ha="center")
    ax.text(8.75, 6.1, "CRS = EPSG:4326", fontsize=10, color="#155724", ha="center")
    ax.text(8.75, 5.5, "(172.6, -43.5)", fontsize=10, color="#155724", ha="center",
            fontfamily="monospace")

    # Key point
    ax.text(5.5, 4.2, "Coordinates DO NOT change!", fontsize=12, fontweight="bold",
            color=RED, ha="center")
    ax.text(5.5, 3.5, "set_crs() just LABELS the data — tells Python\nwhat the numbers already mean",
            fontsize=10, ha="center", color="#555555")

    # Analogy
    box_analogy = FancyBboxPatch((1.5, 0.5), 8.0, 2.0, boxstyle="round,pad=0.15",
                                 facecolor=LIGHT, edgecolor="#cccccc", linewidth=1)
    ax.add_patch(box_analogy)
    ax.text(5.5, 1.9, 'Like writing "kg" on a box that was', fontsize=9, color=DARK, ha="center")
    ax.text(5.5, 1.3, "already weighed in kilograms — the weight doesn't change", fontsize=9,
            color=DARK, ha="center")

    ax.set_title("set_crs() — Declare (Label)", fontsize=13, fontweight="bold", color=BLUE, pad=15)

    # --- Panel 2: to_crs() ---
    ax = axes[1]
    ax.set_xlim(-1, 11)
    ax.set_ylim(-1, 8)
    ax.axis("off")

    # Before box
    box_before2 = FancyBboxPatch((0, 5), 4.5, 2.2, boxstyle="round,pad=0.15",
                                 facecolor="#cce5ff", edgecolor=TEAL, linewidth=2)
    ax.add_patch(box_before2)
    ax.text(2.25, 6.7, "Before", fontsize=11, fontweight="bold", color=BLUE, ha="center")
    ax.text(2.25, 6.1, "CRS = EPSG:4326", fontsize=10, color=BLUE, ha="center")
    ax.text(2.25, 5.5, "(172.6, -43.5)", fontsize=10, color=BLUE, ha="center",
            fontfamily="monospace")

    # Arrow
    ax.annotate("", xy=(8.0, 6.1), xytext=(5.0, 6.1),
                arrowprops=dict(arrowstyle="->, head_width=0.2", color=RED, lw=2.5))
    ax.text(6.5, 6.65, "to_crs(2193)", fontsize=11, fontweight="bold", color=RED,
            ha="center", fontfamily="monospace")

    # After box
    box_after2 = FancyBboxPatch((6.5, 5), 4.5, 2.2, boxstyle="round,pad=0.15",
                                facecolor="#f8d7da", edgecolor=RED, linewidth=2)
    ax.add_patch(box_after2)
    ax.text(8.75, 6.7, "After", fontsize=11, fontweight="bold", color="#721c24", ha="center")
    ax.text(8.75, 6.1, "CRS = EPSG:2193", fontsize=10, color="#721c24", ha="center")
    ax.text(8.75, 5.5, "(1571747, 5180043)", fontsize=10, color="#721c24", ha="center",
            fontfamily="monospace")

    # Key point
    ax.text(5.5, 4.2, "Coordinates CHANGE!", fontsize=12, fontweight="bold",
            color=RED, ha="center")
    ax.text(5.5, 3.5, "to_crs() TRANSFORMS the coordinates — mathematically\nreprojects every point to the new system",
            fontsize=10, ha="center", color="#555555")

    # Analogy
    box_analogy2 = FancyBboxPatch((1.5, 0.5), 8.0, 2.0, boxstyle="round,pad=0.15",
                                  facecolor=LIGHT, edgecolor="#cccccc", linewidth=1)
    ax.add_patch(box_analogy2)
    ax.text(5.5, 1.9, 'Like converting 10 kg to 22.05 lbs —', fontsize=9, color=DARK, ha="center")
    ax.text(5.5, 1.3, "the quantity is the same, but the numbers change", fontsize=9,
            color=DARK, ha="center")

    ax.set_title("to_crs() — Transform (Reproject)", fontsize=13, fontweight="bold", color=BLUE, pad=15)

    fig.suptitle("set_crs() vs to_crs() — The Most Common Mistake in GIS", fontsize=14,
                 fontweight="bold", color=BLUE, y=1.05)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L04_set_vs_to_crs.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


print("Generating figures...")
fig_geoid_ellipsoid()
print("  L04_geoid_ellipsoid.png")
fig_projection_families()
print("  L04_projection_families.png")
fig_nz_crs()
print("  L04_nz_crs.png")
fig_distortion()
print("  L04_distortion.png")
fig_set_vs_to_crs()
print("  L04_set_vs_to_crs.png")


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
add_textbox(sl, 0.8, 3.5, 11.5, 1.0, "LECTURE 4", font_size=36, bold=True, color=WHITE)
add_textbox(sl, 0.8, 4.5, 11.5, 0.8, "Coordinate Reference Systems & Projections",
            font_size=24, color=TEAL)
add_textbox(sl, 0.8, 5.5, 11.5, 0.5, "Week 2  |  L4",
            font_size=16, color="#667788")
add_textbox(sl, 0.8, 6.2, 11.5, 0.5, "University of Canterbury  |  Te Whare Wānanga o Waitaha",
            font_size=14, color="#667788")
add_notes(sl,
    "Welcome to Lecture 4 — CRS & Projections.\n"
    "- This is the most foundational 'invisible' topic in GIS.\n"
    "- If you get CRS wrong, every measurement and every overlay is wrong.\n"
    "- By end of lecture: you'll know why EPSG:2193 is your best friend in NZ.")


# ── Slide 2: Opening — The Greenland problem ─────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "The Greenland Problem", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.2, 11.5, 1.5,
            "On a standard world map, Greenland looks as big as Africa.",
            font_size=30, bold=True, color=BLUE, alignment=PP_ALIGN.LEFT)
tf = add_rich_textbox(sl, 0.8, 3.2, 11.5, 3.5)
add_para(tf, "But Africa is 14 times larger than Greenland.", font_size=22, bold=True, color=RED)
add_para(tf, "", font_size=10)
add_para(tf, "Africa: 30.4 million km²", font_size=18, color="#555555", bullet=True)
add_para(tf, "Greenland: 2.2 million km²", font_size=18, color="#555555", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "This distortion is caused by the Mercator projection — a choice made in 1569 "
             "that still shapes how we see the world.", font_size=18, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Every map projection distorts something. The question is: what can you afford to distort?",
         font_size=18, bold=True, color=BLUE)
add_notes(sl,
    "Great opening hook — students are surprised by the 14× difference.\n"
    "- ASK: 'How many of you thought Greenland was about the same size as Africa?'\n"
    "- The Mercator projection preserves angles (good for navigation) but grossly distorts area at high latitudes.\n"
    "- Key point: projections are CHOICES, and every choice has trade-offs.\n"
    "- This matters for engineering: wrong projection = wrong area calculations.")


# ── Slide 3: Why engineers must care ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Why Engineers Must Care About CRS", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Wrong CRS = wrong distances, wrong areas, wrong decisions", font_size=22, bold=True, color=RED)
add_para(tf, "", font_size=10)
add_para(tf, "If you calculate a buffer distance in degrees instead of metres, your result is meaningless",
         font_size=18, color="#555555", bullet=True)
add_para(tf, "If two layers use different CRS and you overlay them, features appear in the wrong locations",
         font_size=18, color="#555555", bullet=True)
add_para(tf, "If you measure area using a projection that distorts area, your cost estimate is wrong",
         font_size=18, color="#555555", bullet=True)
add_para(tf, "If you mix up NZGD2000 and NZTM2000, your coordinates shift by thousands of units",
         font_size=18, color="#555555", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "CRS is invisible but critical — like units in physics. Get it wrong and nothing downstream is valid.",
         font_size=18, bold=True, color=BLUE)
add_notes(sl,
    "Make CRS feel urgent, not abstract.\n"
    "- Buffer in degrees: 1° longitude at the equator ≈ 111 km, but at 45°S ≈ 78 km. At NZ's latitude, degrees are not metres.\n"
    "- Overlay error: two datasets look shifted because one is in lat/lon and the other in metres.\n"
    "- Real-world consequence: a colleague at a council once calculated flood zone areas in degrees — off by 30%.\n"
    "- This is like forgetting to convert inches to cm in a structural calculation.")


# ── Slide 4: Shape of the Earth (figure) ─────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Shape of the Earth — Geoid, Ellipsoid, Datum",
            font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L04_geoid_ellipsoid.png"), 2.0, 1.0, width=9)
tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.5)
add_para(tf, "Datum = ellipsoid + its position relative to the Earth. Different datums = different coordinate values for the same point.",
         font_size=14, color="#666666")
add_notes(sl,
    "Three surfaces — walk through from outside in.\n"
    "- Physical surface: mountains, valleys — too complex for maths.\n"
    "- Geoid: the shape the ocean would take if it covered the whole Earth (gravity-defined). Bumpy but smoother than terrain.\n"
    "- Ellipsoid: a mathematical approximation — smooth, defined by two numbers (semi-major and semi-minor axes).\n"
    "- Datum: the ellipsoid positioned relative to the Earth. WGS84 and NZGD2000 use very similar ellipsoids but are technically different datums.")


# ── Slide 5: Geographic CRS ──────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Geographic CRS — Latitude & Longitude",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.0)
add_para(tf, "Angles on a curved surface", font_size=20, bold=True, color=TEAL)
add_para(tf, "", font_size=6)
add_para(tf, "Latitude: angle north/south of the equator (−90° to 90°)",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Longitude: angle east/west of the Prime Meridian (−180° to 180°)",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "WGS84 (EPSG:4326)", font_size=18, bold=True, color=BLUE)
add_para(tf, "Global standard — used by GPS", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "NZGD2000 (EPSG:4167)", font_size=18, bold=True, color=BLUE)
add_para(tf, "NZ realisation — practically identical to WGS84", font_size=16, color="#555555", bullet=True)
add_para(tf, "Differences are sub-metre (negligible for most work)", font_size=16, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.0)
add_para(tf2, "Christchurch example:", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_para(tf2, "Latitude:  −43.5321°", font_size=16, color="#555555")
add_para(tf2, "Longitude:  172.6362°", font_size=16, color="#555555")
add_para(tf2, "", font_size=10)
add_para(tf2, "These are ANGLES, not distances.", font_size=16, bold=True, color=RED)
add_para(tf2, "1° of latitude ≈ 111 km everywhere", font_size=15, color="#555555", bullet=True)
add_para(tf2, "1° of longitude ≈ 80 km at 44°S", font_size=15, color="#555555", bullet=True)
add_para(tf2, "(varies with latitude!)", font_size=14, color="#888888")
add_notes(sl,
    "Geographic CRS = lat/lon on the ellipsoid.\n"
    "- WGS84 is THE global standard — what GPS uses.\n"
    "- NZGD2000 is NZ's official geographic CRS — differences from WGS84 are < 1 m, growing ~4cm/year due to tectonic motion.\n"
    "- Key point: coordinates in degrees look like (172.6, -43.5) — these are ANGLES, not distances.\n"
    "- This means you can't directly measure distance or area in degrees — you need to project first.")


# ── Slide 6: The problem with degrees ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "The Problem with Degrees", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Degrees do not have a consistent physical meaning", font_size=22, bold=True, color=RED)
add_para(tf, "", font_size=10)
add_para(tf, "1° of longitude at the equator = 111.3 km", font_size=18, color="#555555", bullet=True)
add_para(tf, "1° of longitude at 45°S (Canterbury) = 78.8 km", font_size=18, color="#555555", bullet=True)
add_para(tf, "1° of longitude at 90° (pole) = 0 km", font_size=18, color="#555555", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "So what does a '500 m buffer' mean in degrees?", font_size=20, bold=True, color=BLUE)
add_para(tf, "It depends on where you are — which makes it useless for engineering.", font_size=18, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Solution: project to a CRS with metre-based coordinates.", font_size=18, bold=True, color=TEAL)
add_para(tf, "In NZ: use NZTM2000 (EPSG:2193) for all distance and area calculations.", font_size=18, color="#555555")
add_notes(sl,
    "This is the 'aha' moment — why we need projections.\n"
    "- 1° lat is always ~111 km, but 1° lon shrinks as you go toward the poles.\n"
    "- A 500m buffer in degrees would be an ellipse, not a circle, and would be wrong.\n"
    "- Practical rule: ALWAYS project to NZTM2000 before measuring distance or area.\n"
    "- GeoPandas will let you calculate in degrees without warning — it's YOUR job to check.")


# ── Slide 7: Projected CRS (figure) ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Projected CRS — Flattening the Earth",
            font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L04_projection_families.png"), 0.5, 1.0, width=8)
# Gedymin Profiles poster - comprehensive distortion visualization across projection types
img_path = os.path.join(GISC_IMG, "L8_p46_img01.png")
if os.path.exists(img_path):
    add_image(sl, img_path, 8.8, 1.0, width=4.0)
tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.5)
add_para(tf, "A projection transforms 3D coordinates (lat/lon on a sphere) into 2D coordinates (x, y on a flat surface).",
         font_size=15, color="#666666")
add_para(tf, "Each family has different distortion characteristics — choose based on your analysis needs.",
         font_size=15, color="#666666")
add_notes(sl,
    "Three projection families.\n"
    "- Cylindrical: good for equatorial regions, Mercator (navigation), Transverse Mercator (mapping strips like NZ).\n"
    "- Conic: good for mid-latitudes, Lambert Conformal Conic used in many countries.\n"
    "- Planar/Azimuthal: good for polar regions or centred on a point.\n"
    "- NZTM2000 is a Transverse Mercator — a cylinder turned sideways, tangent at 173°E.\n"
    "- The Gedymin Profiles poster (right) shows how different projections distort the same reference shapes.")


# ── Slide 8: Distortion trade-offs (figure) ──────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Distortion Trade-Offs",
            font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L04_distortion.png"), 0.3, 0.9, width=6.5)
# Tissot indicatrix on Mercator - orange circles showing distortion at high latitudes
img_path = os.path.join(GISC_IMG, "L7_p36_img01.png")
if os.path.exists(img_path):
    add_image(sl, img_path, 7.0, 0.9, height=3.2)
# 4-projection Tissot comparison (Plate Carree, Web Mercator, Equal Earth, Eckert IV)
img_path = os.path.join(GISC_IMG, "L8_p47_img01.png")
if os.path.exists(img_path):
    add_image(sl, img_path, 7.0, 4.2, width=6.0)
tf = add_rich_textbox(sl, 0.3, 6.0, 6.5, 1.2)
add_para(tf, "Every projection preserves some properties and distorts others: area, shape, distance, or direction.",
         font_size=14, color="#666666")
add_notes(sl,
    "Four properties that can be distorted: area, shape, distance, direction.\n"
    "- Conformal (shape-preserving): Mercator, NZTM — angles/shapes correct, areas distorted.\n"
    "- Equal-area: areas correct, shapes distorted.\n"
    "- Equidistant: distances from a point correct, other things distorted.\n"
    "- No projection preserves ALL four — this is a mathematical fact (Gauss's Theorema Egregium).\n"
    "- NZTM is conformal — good for engineering because local shapes/angles are preserved.\n"
    "- Tissot indicatrix (top right): circles placed on the globe appear distorted when projected — "
    "in Mercator, circles near the poles become hugely enlarged, showing the area distortion.\n"
    "- Bottom right: comparing Tissot circles across four projections reveals their different trade-offs.")


# ── Slide 9: NZ Coordinate Systems (figure) ──────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "New Zealand Coordinate Systems",
            font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L04_nz_crs.png"), 1.5, 1.0, width=10)
tf = add_rich_textbox(sl, 0.8, 6.0, 11.5, 1.2)
add_para(tf, "For this course: EPSG:4326 (geographic) and EPSG:2193 (projected NZTM). Know both codes by heart.",
         font_size=14, bold=True, color=BLUE)
add_notes(sl,
    "Two key EPSG codes for NZ work.\n"
    "- EPSG:4326 = WGS84 geographic (lat/lon in degrees). Used for GPS data and global datasets.\n"
    "- EPSG:2193 = NZTM2000 (easting/northing in metres). Used for all NZ engineering.\n"
    "- Meridional circuits: legacy local projections, still used in survey and some council data.\n"
    "- Rule of thumb: import data → check CRS → reproject to EPSG:2193 → then analyse.")


# ── Slide 10: NZTM2000 ───────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "NZTM2000 — The Standard for NZ Engineering",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "New Zealand Transverse Mercator 2000", font_size=18, bold=True, color=TEAL)
add_para(tf, "", font_size=6)
add_para(tf, "EPSG code: 2193", font_size=16, color="#555555", bullet=True)
add_para(tf, "Units: metres", font_size=16, color="#555555", bullet=True)
add_para(tf, "Central meridian: 173°E", font_size=16, color="#555555", bullet=True)
add_para(tf, "Origin latitude: equator (0°)", font_size=16, color="#555555", bullet=True)
add_para(tf, "False easting: 1,600,000 m", font_size=16, color="#555555", bullet=True)
add_para(tf, "False northing: 10,000,000 m", font_size=16, color="#555555", bullet=True)
add_para(tf, "Scale factor: 0.9996", font_size=16, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "Why NZTM is ideal for NZ:", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_para(tf2, "Conformal — preserves local angles and shapes", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Metre-based — direct distance/area measurement", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Centred on NZ — minimal distortion across the country", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Standard — used by LINZ, councils, and all major consultancies", font_size=16, color="#555555", bullet=True)
add_para(tf2, "", font_size=10)
add_para(tf2, "Christchurch in NZTM:", font_size=16, bold=True, color=BLUE)
add_para(tf2, "E: 1,571,747 m   N: 5,180,043 m", font_size=16, color="#555555")
add_notes(sl,
    "Deep dive into NZTM2000.\n"
    "- Transverse Mercator: cylinder turned sideways, tangent along the central meridian at 173°E.\n"
    "- False easting/northing: offsets to keep all coordinates positive across NZ.\n"
    "- Scale factor 0.9996: slight shrinkage at the central meridian, exact scale at ~180 km either side.\n"
    "- For Canterbury, distortion is < 1 part in 2500 — negligible for engineering.\n"
    "- When to NOT use NZTM: Pacific Islands (too far from 173°E), or high-precision local survey (use meridional circuits).")


# ── Slide 11: LIVE DEMO ──────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0, "LIVE DEMO", font_size=44, bold=True, color=WHITE,
            alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 3.5, 11.5, 0.8, "L04_CRS_Demo.html",
            font_size=24, color=TEAL, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 4.8, 11.5, 1.2,
            "See how the same geographic features look different\n"
            "under different coordinate reference systems and projections.",
            font_size=18, color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "DEMO TIME — open L04_CRS_Demo.html in the browser.\n"
    "- Show the same NZ dataset in EPSG:4326 (lat/lon) vs EPSG:2193 (NZTM).\n"
    "- Demonstrate: CRS mismatch — what happens when you overlay two layers with different CRS.\n"
    "- Show set_crs() vs to_crs() in action.\n"
    "- Let students predict: 'What will happen if I overlay these two layers without reprojecting?'")


# ── Slide 12: Vertical Datums ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Vertical Datums — The Third Dimension",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Horizontal CRS tells you WHERE (lat/lon or easting/northing)", font_size=18, color="#555555")
add_para(tf, "Vertical datum tells you HOW HIGH (elevation above what?)", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=10)
add_para(tf, "NZVD2016 — NZ Vertical Datum 2016", font_size=20, bold=True, color=TEAL)
add_para(tf, "National standard — heights relative to the geoid (NZGeoid2016)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Replaces 13 different local vertical datums", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Lyttelton Vertical Datum 1937 (LVD-37)", font_size=20, bold=True, color=TEAL)
add_para(tf, "Historical Canterbury datum — based on Lyttelton tide gauge", font_size=16, color="#555555", bullet=True)
add_para(tf, "Still used in some older datasets and plans", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Christchurch Drainage Datum (CDD)", font_size=20, bold=True, color=TEAL)
add_para(tf, "Local datum for stormwater and wastewater design — offset from LVD-37", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Mixing vertical datums = wrong elevations = pipes that flow the wrong way!", font_size=17, bold=True, color=RED)
add_notes(sl,
    "Vertical datums are often forgotten but critical for civil engineering.\n"
    "- NZVD2016 is the modern national standard — based on a gravimetric geoid model.\n"
    "- LVD-37: based on mean sea level at Lyttelton, used for decades in Canterbury.\n"
    "- CDD: a local offset used in Christchurch drainage design — if you mix it with LVD-37, your pipe gradients are wrong.\n"
    "- After the earthquakes, land levels changed by up to 0.5 m — old vertical datums became unreliable.\n"
    "- Takeaway: always ask 'elevation relative to WHAT?'")


# ── Slide 13: CRS in Python ──────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "CRS in Python — GeoPandas", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Checking CRS:", font_size=20, bold=True, color=TEAL)
add_para(tf, "gdf.crs                    # returns the CRS object", font_size=15, color="#555555")
add_para(tf, "gdf.crs.to_epsg()          # returns EPSG code (e.g. 2193)", font_size=15, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Setting CRS (declaring, no transformation):", font_size=20, bold=True, color=TEAL)
add_para(tf, "gdf = gdf.set_crs(epsg=4326)      # label as WGS84", font_size=15, color="#555555")
add_para(tf, "gdf = gdf.set_crs('EPSG:4326')     # same thing", font_size=15, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Reprojecting (transforms coordinates):", font_size=20, bold=True, color=TEAL)
add_para(tf, "gdf = gdf.to_crs(epsg=2193)        # reproject to NZTM", font_size=15, color="#555555")
add_para(tf, "gdf = gdf.to_crs('EPSG:2193')      # same thing", font_size=15, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Golden rule: check → set if missing → reproject to EPSG:2193 → then analyse",
         font_size=17, bold=True, color=BLUE)
add_notes(sl,
    "Practical Python — this is what they need for labs.\n"
    "- gdf.crs: always check first. If None, the file had no CRS metadata.\n"
    "- set_crs: only use when CRS is missing (None). Doesn't change coordinates.\n"
    "- to_crs: the workhorse — mathematically transforms every coordinate.\n"
    "- Common workflow: read data → check .crs → if None, set_crs → to_crs(2193) → analyse.\n"
    "- Warning: set_crs on data that already has a CRS will raise an error unless you pass allow_override=True.")


# ── Slide 14: set_crs vs to_crs (figure) ─────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "set_crs() vs to_crs() — The Critical Difference",
            font_size=26, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L04_set_vs_to_crs.png"), 1.0, 1.0, width=11)
tf = add_rich_textbox(sl, 0.8, 6.2, 11.5, 1.0)
add_para(tf, "Confusing these two is the #1 CRS mistake in GIS. If in doubt: to_crs() is the one that moves things.",
         font_size=14, bold=True, color=RED)
add_notes(sl,
    "This is the most important diagram in the lecture.\n"
    "- set_crs: 'I am telling Python what these numbers already mean.' No transformation.\n"
    "- to_crs: 'Please convert these coordinates to a different system.' Transformation happens.\n"
    "- Analogy: set_crs = writing 'kg' on a box. to_crs = actually converting kg to lbs.\n"
    "- Common mistake: using set_crs(2193) on lat/lon data — coordinates stay as degrees but Python thinks they're metres.\n"
    "- Result: your data appears near the origin (0,0) in the Indian Ocean.")


# ── Slide 15: Consequences of wrong CRS ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Consequences of Wrong CRS", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Overlay Errors", font_size=20, bold=True, color=RED)
add_para(tf, "Layers don't align — features appear in the ocean or shifted by hundreds of km",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Area Miscalculation", font_size=20, bold=True, color=RED)
add_para(tf, "gdf.area in degrees gives numbers like 0.0001 — meaningless for engineering",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Distance Errors", font_size=20, bold=True, color=RED)
add_para(tf, "Buffers in degrees are ellipses, not circles — wrong in both shape and size",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Silent Failures", font_size=20, bold=True, color=RED)
add_para(tf, "Python won't crash — it will happily give you wrong answers",
         font_size=16, color="#555555", bullet=True)

# Coastline photo — illustrates real-world features that become misaligned under CRS mismatch
img_path = os.path.join(GISC_IMG, "L7_p38_img01.png")
if os.path.exists(img_path):
    add_image(sl, img_path, 7.0, 1.4, width=5.5)
    add_textbox(sl, 7.0, 5.5, 5.5, 1.0,
                "Imagine this coastline shifted 100s of metres\nbecause of a CRS mismatch.",
                font_size=14, bold=True, color="#999999", alignment=PP_ALIGN.CENTER)
else:
    add_textbox(sl, 7.0, 1.4, 5.5, 5.0,
                "[AUTHOR: add screenshot of misaligned layers — e.g. NZ buildings appearing "
                "in the ocean because of CRS mismatch, or a map showing the offset between "
                "EPSG:4326 and EPSG:2193 layers]",
                font_size=14, color="#999999", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Make this feel dangerous — silent failures are the worst kind.\n"
    "- Python won't crash or warn you. It will calculate gdf.area in degrees and give you 0.0001.\n"
    "- Overlay errors: show the screenshot of misaligned layers. This happens when one layer is 4326 and the other is 2193.\n"
    "- Buffer in degrees: at NZ's latitude, a 0.005° buffer ≈ 557 m N-S but only 394 m E-W. Not a circle.\n"
    "- Best defence: ALWAYS check .crs on every dataset you load.")


# ── Slide 16: Canterbury case study ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Canterbury Case Study — Post-Earthquake Datum Shifts",
            font_size=26, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "The 2010–2011 earthquakes physically moved Canterbury.", font_size=20, bold=True, color=RED)
add_para(tf, "", font_size=8)
add_para(tf, "Horizontal shifts: up to 4–5 metres in some areas", font_size=18, color="#555555", bullet=True)
add_para(tf, "Vertical changes: up to 1.5 m subsidence in eastern suburbs, 0.5 m uplift elsewhere",
         font_size=18, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Impact on CRS:", font_size=20, bold=True, color=BLUE)
add_para(tf, "Pre-quake survey marks no longer matched their published coordinates",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "NZGD2000 coordinates were updated — 'deformation model' patches applied",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Old plans and datasets became inconsistent with post-quake reality",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Vertical datums shifted — drainage designs based on pre-quake levels failed",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Lesson: CRS is not static — it can change when the Earth moves. Always check the epoch/version.",
         font_size=17, bold=True, color=BLUE)
add_notes(sl,
    "Powerful local example that makes datums feel real.\n"
    "- The ground literally moved. LINZ had to update NZGD2000 with a deformation model.\n"
    "- Some pipes that were designed to flow downhill no longer did — the ground tilted.\n"
    "- Pre-quake LiDAR DEMs became unreliable — needed resurvey.\n"
    "- Engineering takeaway: always check when the data was collected and what datum epoch applies.\n"
    "- This is why LINZ uses a 'semi-dynamic' datum — it adjusts for known deformations.")


# ── Slide 17: CRS Best Practices ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "CRS Best Practices for NZ Engineering",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "1.  Always check CRS first — gdf.crs — before any analysis", font_size=18, color=DARK, bullet=True)
add_para(tf, "2.  Use set_crs() only when CRS is None (missing metadata)", font_size=18, color=DARK, bullet=True)
add_para(tf, "3.  Use to_crs() to reproject — this transforms coordinates", font_size=18, color=DARK, bullet=True)
add_para(tf, "4.  Reproject all layers to the same CRS before overlay or join", font_size=18, color=DARK, bullet=True)
add_para(tf, "5.  Use EPSG:2193 (NZTM) for distance, area, and buffer calculations in NZ", font_size=18, color=DARK, bullet=True)
add_para(tf, "6.  Keep original data untouched — reproject into a new variable", font_size=18, color=DARK, bullet=True)
add_para(tf, "7.  Document which CRS you used in your analysis", font_size=18, color=DARK, bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "If in doubt: EPSG:2193 is almost always the right choice for NZ work.",
         font_size=18, bold=True, color=TEAL)
add_notes(sl,
    "Seven best practices — these will appear on quizzes and the exam.\n"
    "- #1: Always check. Even 'known' datasets can have missing or wrong CRS.\n"
    "- #4: ALL layers must be in the same CRS before overlay. GeoPandas won't auto-reproject.\n"
    "- #5: NZTM for any measurement — this is the default for NZ engineering.\n"
    "- #6: gdf_nztm = gdf.to_crs(2193) — keep the original in case you need to go back.\n"
    "- Exam tip: if a question involves distance, area, or buffer — the answer involves EPSG:2193.")


# ── Slide 18: Key Concepts ───────────────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "KEY CONCEPTS", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Today's Takeaways", font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 4.5)
add_para(tf, "1.  The Earth has three surfaces: physical, geoid, ellipsoid — a datum positions the ellipsoid",
         font_size=20, color=DARK)
add_para(tf, "2.  Geographic CRS uses degrees (lat/lon) — not suitable for distance/area calculations",
         font_size=20, color=DARK)
add_para(tf, "3.  Projected CRS uses metres — every projection distorts something (area, shape, distance, direction)",
         font_size=20, color=DARK)
add_para(tf, "4.  In NZ: EPSG:4326 (geographic) and EPSG:2193 / NZTM2000 (projected) are the two you need",
         font_size=20, color=DARK)
add_para(tf, "5.  set_crs() labels, to_crs() transforms — confusing them is the #1 CRS mistake",
         font_size=20, color=DARK)
add_notes(sl,
    "Recap the five takeaways.\n"
    "- These five points map directly to exam Q2 sub-parts.\n"
    "- #5 is the most practical and most commonly tested.\n"
    "- Ask: 'Can anyone explain the difference between set_crs and to_crs in one sentence?'")


# ── Slide 19: Discussion ─────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Discussion", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.5, 11.5, 1.5,
            "A colleague sends you coordinates (172.6, −43.5).\n"
            "What CRS are they in? How do you verify?",
            font_size=24, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 3.8, 11.5, 3.0)
add_para(tf, "Think about:", font_size=18, color="#555555")
add_para(tf, "Are these degrees or metres? How can you tell from the numbers alone?",
         font_size=16, color="#888888", bullet=True)
add_para(tf, "If they're degrees, what CRS? WGS84 or NZGD2000?",
         font_size=16, color="#888888", bullet=True)
add_para(tf, "What would you need to do before using these in a distance calculation?",
         font_size=16, color="#888888", bullet=True)
add_para(tf, "What if the colleague sent (1571747, 5180043) instead?",
         font_size=16, color="#888888", bullet=True)
add_notes(sl,
    "2-3 minutes, pairs or small groups.\n"
    "- (172.6, -43.5): these are degrees — longitude, latitude. Likely WGS84 or NZGD2000.\n"
    "- How to tell: the range gives it away. Lon ~170-178, Lat ~-34 to -47 for NZ. Values < 200 = likely degrees.\n"
    "- (1571747, 5180043): these are metres — NZTM2000 (EPSG:2193). Easting ~1.5M, Northing ~5M.\n"
    "- Before distance calc: reproject degrees to NZTM2000 using to_crs(2193).\n"
    "- Key skill: recognising CRS from coordinate values. Degrees are small numbers, NZTM are large numbers.")


# ── Slide 20: Next Up ────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.5, 11.5, 1.0, "Next Up", font_size=20, color="#aabbc8",
            alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 2.5, 11.5, 1.0, "Lecture 5: Spatial Relationships",
            font_size=28, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 4.0, 11.5, 1.0,
            "Lab 2: Vector Analysis — Buffers, Spatial Joins & Overlays",
            font_size=20, color=TEAL, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 5.5, 11.5, 0.5,
            "Weekly Quiz 2 opens after Lab 2",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Preview: Lecture 5 moves from 'where is it?' to 'what is near what?'\n"
    "- Spatial relationships: proximity, adjacency, containment, connectivity.\n"
    "- Lab 2: your first real vector analysis — buffers, spatial joins, overlays.\n"
    "- Quiz 2 opens after Lab 2 — covers Lectures 3-4 and Lab 2.\n"
    "- Remind students: practice with the study tool before the quiz.")


# Save
pptx_path = os.path.join("Lectures", "Lecture04_CRS_Projections.pptx")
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

h = doc.add_heading("Lecture 4 — Coordinate Reference Systems & Projections", level=1)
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
    ("Demo", "L04_CRS_Demo.html"),
    ("Week", "2 of 5 (Lecture 4)"),
    ("Prerequisite", "Lectures 1-3. Students should understand vector/raster data models and data quality."),
]
for label, value in meta:
    p = doc.add_paragraph()
    run = p.add_run(f"{label}: ")
    run.bold = True
    p.add_run(value)

doc.add_paragraph("")

notes = [
    ("Slide 1: Title",
     "Welcome to Lecture 4 — CRS & Projections. This is foundational: every spatial operation depends on "
     "coordinates being in the right system. If CRS is wrong, every measurement and overlay is wrong. "
     "By the end, students should know EPSG:4326 and EPSG:2193 by heart."),

    ("Slide 2: The Greenland Problem",
     "Great opening hook. Ask: 'How many of you thought Greenland was about the same size as Africa?' "
     "Africa is 14x larger, but on a Mercator map they look similar. This is caused by the Mercator "
     "projection — a choice made in 1569 for navigation that still distorts our world view. "
     "Key point: projections are choices with trade-offs."),

    ("Slide 3: Why engineers must care",
     "Make CRS feel urgent. Wrong CRS = wrong distances, wrong areas, wrong decisions. "
     "A buffer in degrees is not a circle. Two layers in different CRS don't overlay correctly. "
     "Python won't warn you — it will happily give you wrong answers. "
     "Analogy: like forgetting to convert units in a structural calculation."),

    ("Slide 4: Shape of the Earth",
     "Three surfaces from outside in: physical surface (mountains, valleys), geoid (gravity surface, "
     "mean sea level), ellipsoid (mathematical approximation). A datum = ellipsoid + its position. "
     "WGS84 and NZGD2000 use similar ellipsoids but are technically different datums."),

    ("Slide 5: Geographic CRS",
     "Lat/lon on the ellipsoid. WGS84 is the global standard (GPS), NZGD2000 is NZ's official geographic CRS. "
     "Differences are sub-metre. Key point: coordinates are ANGLES, not distances. "
     "1 degree of longitude varies from 111 km at equator to 0 at the pole."),

    ("Slide 6: The problem with degrees",
     "This is the 'aha' moment. 1 degree of longitude at Canterbury ≈ 78.8 km, but at the equator ≈ 111.3 km. "
     "So a '500 m buffer' in degrees depends on where you are — useless for engineering. "
     "Solution: project to metre-based CRS. In NZ: NZTM2000 (EPSG:2193)."),

    ("Slide 7: Projected CRS",
     "Three projection families: cylindrical (Mercator, Transverse Mercator), conic (Lambert), "
     "planar/azimuthal (stereographic). Each wraps the globe differently. "
     "NZTM2000 is a Transverse Mercator — cylinder turned sideways, tangent at 173°E."),

    ("Slide 8: Distortion trade-offs",
     "Four properties: area, shape, distance, direction. No projection preserves all four. "
     "Conformal (Mercator, NZTM): preserves shape, distorts area. "
     "Equal-area: preserves area, distorts shape. NZTM is conformal — good for engineering."),

    ("Slide 9: NZ Coordinate Systems",
     "Two key EPSG codes: 4326 (geographic WGS84) and 2193 (projected NZTM). "
     "Also mention meridional circuits — legacy local projections still used in survey. "
     "Workflow: import → check CRS → reproject to 2193 → analyse."),

    ("Slide 10: NZTM2000",
     "Deep dive: central meridian 173°E, false easting 1.6M, false northing 10M, scale factor 0.9996. "
     "Conformal, metre-based, centred on NZ. Standard for LINZ, councils, consultancies. "
     "Christchurch: E 1,571,747 m, N 5,180,043 m."),

    ("Slide 11: LIVE DEMO",
     "Open L04_CRS_Demo.html. Show same data in 4326 vs 2193. Demonstrate CRS mismatch. "
     "Show set_crs() vs to_crs() in action. Let students predict what happens with mismatched CRS."),

    ("Slide 12: Vertical Datums",
     "NZVD2016 (national), LVD-37 (Canterbury), CDD (Christchurch drainage). "
     "Mixing vertical datums = pipes flowing the wrong way. "
     "After the earthquakes, land levels changed by up to 1.5 m. Always ask 'elevation relative to WHAT?'"),

    ("Slide 13: CRS in Python",
     "Practical Python: gdf.crs to check, set_crs() to label, to_crs() to transform. "
     "Golden rule: check → set if missing → reproject to 2193 → analyse. "
     "Warning: set_crs on existing CRS raises error unless allow_override=True."),

    ("Slide 14: set_crs vs to_crs",
     "Most important diagram. set_crs = labelling (no coordinate change). to_crs = transforming "
     "(coordinates change). Analogy: writing 'kg' on a box vs converting kg to lbs. "
     "Common mistake: set_crs(2193) on lat/lon data — data appears near (0,0) in the Indian Ocean."),

    ("Slide 15: Consequences of wrong CRS",
     "Overlay errors, area miscalculation, distance errors, silent failures. "
     "Python won't crash — it happily calculates wrong answers. "
     "A buffer in degrees is an ellipse, not a circle. gdf.area in degrees gives meaningless tiny numbers."),

    ("Slide 16: Canterbury case study",
     "The earthquakes physically moved Canterbury — up to 5 m horizontally, 1.5 m vertically. "
     "NZGD2000 was updated with a deformation model. Old plans became inconsistent. "
     "Lesson: CRS is not static. Always check the epoch/version of coordinates."),

    ("Slide 17: CRS Best Practices",
     "Seven best practices — examinable. Always check, set if missing, reproject to same CRS before overlay, "
     "use 2193 for measurements, keep originals, document CRS. "
     "If in doubt: EPSG:2193 is almost always right for NZ work."),

    ("Slide 18: Key Concepts",
     "Five takeaways: three surfaces + datum, geographic vs projected, distortion trade-offs, "
     "NZ codes (4326 and 2193), set_crs vs to_crs. These map to exam Q2 sub-parts."),

    ("Slide 19: Discussion",
     "Coordinates (172.6, -43.5) — degrees (lat/lon), likely WGS84/NZGD2000. "
     "(1571747, 5180043) — metres, NZTM2000. How to tell: small numbers = degrees, large = metres. "
     "Before distance calc: reproject to NZTM using to_crs(2193)."),

    ("Slide 20: Next Up",
     "Lecture 5: Spatial Relationships — proximity, adjacency, containment, connectivity. "
     "Lab 2: first real vector analysis. Quiz 2 opens after Lab 2. "
     "Remind students to use the study tool."),
]

for slide_title, note in notes:
    h = doc.add_heading(slide_title, level=2)
    for run in h.runs:
        run.font.color.rgb = DocRGB(15, 52, 96)
        run.font.size = DocPt(13)
    doc.add_paragraph(note)
    doc.add_paragraph("")

notes_path = os.path.join("Lectures", "notes", "Lecture04_Notes.docx")
doc.save(notes_path)
print(f"Saved: {notes_path}")
print("\nDone! Lecture 04 complete.")
