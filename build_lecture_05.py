"""
Build Lecture 05: Spatial Relationships

Generates:
  - Figures as PNG in Lectures/figures/L05_*.png
  - PowerPoint: Lectures/Lecture05_SpatialRelationships.pptx (20 slides)
  - Lecture notes: Lectures/notes/Lecture05_Notes.docx

Target: 20 slides, ~30 min lecture + 15 min demo + 5 min discussion
"""

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch, Polygon as MplPoly, Circle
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

def fig_toblers_law():
    """Scatter plot: distance vs similarity, showing spatial autocorrelation."""
    fig, ax = plt.subplots(figsize=(8, 5))

    np.random.seed(42)
    n = 120
    distance = np.random.exponential(scale=15, size=n)
    distance = np.clip(distance, 0.5, 80)

    # Similarity decreases with distance (exponential decay + noise)
    base_similarity = 0.95 * np.exp(-distance / 20) + 0.05
    noise = np.random.normal(0, 0.08, n)
    similarity = np.clip(base_similarity + noise, 0, 1.0)

    # Color by distance for visual clarity
    scatter = ax.scatter(distance, similarity, c=distance, cmap="RdYlBu_r",
                         s=50, alpha=0.7, edgecolors="white", linewidths=0.5)

    # Trend line
    x_fit = np.linspace(0.5, 80, 200)
    y_fit = 0.95 * np.exp(-x_fit / 20) + 0.05
    ax.plot(x_fit, y_fit, color=RED, linewidth=2.5, linestyle="--", label="Decay trend")

    # Annotations
    ax.annotate("Near things are\nmore related", xy=(5, 0.85), fontsize=11,
                fontweight="bold", color=TEAL,
                arrowprops=dict(arrowstyle="->", color=TEAL, lw=1.5),
                xytext=(20, 0.95))
    ax.annotate("Distant things are\nless related", xy=(60, 0.15), fontsize=11,
                fontweight="bold", color="#888888",
                arrowprops=dict(arrowstyle="->", color="#888888", lw=1.5),
                xytext=(45, 0.35))

    # Zone shading
    ax.axvspan(0, 15, alpha=0.08, color=TEAL, label="Strong spatial autocorrelation")
    ax.axvspan(15, 80, alpha=0.05, color="#888888", label="Weak spatial autocorrelation")

    ax.set_xlabel("Distance (km)", fontsize=12, fontweight="bold", color=DARK)
    ax.set_ylabel("Similarity", fontsize=12, fontweight="bold", color=DARK)
    ax.set_xlim(0, 85)
    ax.set_ylim(-0.05, 1.1)
    ax.legend(fontsize=9, loc="upper right", framealpha=0.9)
    ax.grid(True, alpha=0.3)

    ax.set_title("Tobler's First Law of Geography — Spatial Autocorrelation",
                 fontsize=14, fontweight="bold", color=BLUE, pad=10)

    # Quote at bottom
    fig.text(0.5, -0.02,
             '"Everything is related to everything else, but near things are more related than distant things." — Waldo Tobler, 1970',
             ha="center", fontsize=9, color="#888888", style="italic")

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L05_toblers_law.png"), dpi=200, bbox_inches="tight",
                facecolor="white", transparent=False)
    plt.close()


def fig_spatial_relationships():
    """4-panel: proximity, adjacency, containment, connectivity."""
    fig, axes = plt.subplots(1, 4, figsize=(14, 3.5))

    for ax in axes:
        ax.set_xlim(0, 10)
        ax.set_ylim(0, 10)
        ax.set_aspect("equal")
        ax.set_xticks([])
        ax.set_yticks([])
        for spine in ax.spines.values():
            spine.set_color("#dddddd")

    # --- Panel 1: Proximity ---
    ax = axes[0]
    ax.scatter([3], [5], c=TEAL, s=200, zorder=5, edgecolors="black", linewidths=1)
    ax.scatter([7], [6], c=RED, s=200, zorder=5, edgecolors="black", linewidths=1)
    # Distance line
    ax.plot([3, 7], [5, 6], color="#666666", linewidth=2, linestyle="--", zorder=3)
    ax.text(5, 5.1, "d = 4.1 km", ha="center", va="center", fontsize=10,
            fontweight="bold", color="#666666", rotation=14,
            bbox=dict(boxstyle="round,pad=0.2", facecolor="white", edgecolor="#cccccc"))
    ax.text(3, 4.2, "A", ha="center", fontsize=11, fontweight="bold", color=TEAL)
    ax.text(7, 5.2, "B", ha="center", fontsize=11, fontweight="bold", color=RED)
    ax.set_title("Proximity", fontsize=12, fontweight="bold", color=BLUE)
    ax.text(5, 0.5, '"How far apart?"', ha="center", fontsize=9, color="#555555", style="italic")

    # --- Panel 2: Adjacency ---
    ax = axes[1]
    poly1 = MplPoly([(1, 2), (5, 2), (5, 8), (1, 8)],
                     facecolor=TEAL, edgecolor="black", linewidth=1.5, alpha=0.5)
    poly2 = MplPoly([(5, 2), (9, 2), (9, 8), (5, 8)],
                     facecolor="#ffc107", edgecolor="black", linewidth=1.5, alpha=0.5)
    ax.add_patch(poly1)
    ax.add_patch(poly2)
    # Highlight shared boundary
    ax.plot([5, 5], [2, 8], color=RED, linewidth=3.5, zorder=5)
    ax.text(3, 5, "A", ha="center", va="center", fontsize=14, fontweight="bold", color="white")
    ax.text(7, 5, "B", ha="center", va="center", fontsize=14, fontweight="bold", color="#333333")
    ax.text(5, 1.2, "Shared\nboundary", ha="center", fontsize=8, fontweight="bold", color=RED)
    ax.set_title("Adjacency", fontsize=12, fontweight="bold", color=BLUE)
    ax.text(5, 0.2, '"Do they share a boundary?"', ha="center", fontsize=9, color="#555555", style="italic")

    # --- Panel 3: Containment ---
    ax = axes[2]
    outer = MplPoly([(1, 1), (9, 1), (9, 9), (1, 9)],
                     facecolor=TEAL, edgecolor="black", linewidth=1.5, alpha=0.3)
    ax.add_patch(outer)
    ax.scatter([4, 6, 5, 3.5, 7], [5, 3, 7, 3, 6], c=RED, s=120, zorder=5,
               edgecolors="black", linewidths=1)
    ax.text(5, 9.5, "Polygon", ha="center", fontsize=10, fontweight="bold", color=TEAL)
    ax.text(5, 0.2, '"Is this inside that?"', ha="center", fontsize=9, color="#555555", style="italic")

    # Point outside
    ax.scatter([10.5], [5], c="#888888", s=120, zorder=5,
               linewidths=1.5, marker="x")
    ax.set_title("Containment", fontsize=12, fontweight="bold", color=BLUE)

    # --- Panel 4: Connectivity ---
    ax = axes[3]
    # Network nodes
    nodes = [(2, 2), (5, 2), (8, 2), (2, 5), (5, 5), (8, 5), (5, 8)]
    for x, y in nodes:
        ax.scatter(x, y, c=TEAL, s=120, zorder=5, edgecolors="black", linewidths=1)

    # Network edges
    edges = [(0, 1), (1, 2), (0, 3), (1, 4), (2, 5), (3, 4), (4, 5), (4, 6)]
    for i, j in edges:
        ax.plot([nodes[i][0], nodes[j][0]], [nodes[i][1], nodes[j][1]],
                color="#666666", linewidth=2, zorder=3)

    # Highlight path
    path = [(2, 2), (5, 2), (5, 5), (5, 8)]
    for k in range(len(path) - 1):
        ax.plot([path[k][0], path[k + 1][0]], [path[k][1], path[k + 1][1]],
                color=RED, linewidth=3, zorder=4)

    ax.set_title("Connectivity", fontsize=12, fontweight="bold", color=BLUE)
    ax.text(5, 0.2, '"Is there a path between?"', ha="center", fontsize=9, color="#555555", style="italic")

    fig.suptitle("Four Fundamental Spatial Relationships", fontsize=14,
                 fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L05_spatial_relationships.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_de9im():
    """Visual DE-9IM matrix for two overlapping polygons."""
    fig = plt.figure(figsize=(10, 5))

    # Left panel: visual geometry
    ax1 = fig.add_subplot(121)
    ax1.set_xlim(-1, 11)
    ax1.set_ylim(-1, 11)
    ax1.set_aspect("equal")
    ax1.axis("off")

    # Polygon A
    polyA = MplPoly([(1, 2), (6, 2), (6, 8), (1, 8)],
                     facecolor=TEAL, edgecolor=TEAL, linewidth=2, alpha=0.3)
    ax1.add_patch(polyA)
    ax1.plot([1, 6, 6, 1, 1], [2, 2, 8, 8, 2], color=TEAL, linewidth=2.5)
    ax1.text(2, 9, "Geometry A", fontsize=11, fontweight="bold", color=TEAL)

    # Polygon B
    polyB = MplPoly([(4, 3), (9, 3), (9, 9), (4, 9)],
                     facecolor=RED, edgecolor=RED, linewidth=2, alpha=0.2)
    ax1.add_patch(polyB)
    ax1.plot([4, 9, 9, 4, 4], [3, 3, 9, 9, 3], color=RED, linewidth=2.5)
    ax1.text(7, 9.5, "Geometry B", fontsize=11, fontweight="bold", color=RED)

    # Overlap region
    overlap = MplPoly([(4, 3), (6, 3), (6, 8), (4, 8)],
                       facecolor="#666666", edgecolor="none", alpha=0.3)
    ax1.add_patch(overlap)
    ax1.text(5, 5.5, "Overlap\n(A∩B)", ha="center", va="center", fontsize=9,
             fontweight="bold", color="white",
             bbox=dict(boxstyle="round,pad=0.2", facecolor="#444444", alpha=0.8))

    # Labels for interior, boundary, exterior
    ax1.annotate("Interior(A)", xy=(2.5, 5), fontsize=8, color=TEAL,
                 fontweight="bold", ha="center")
    ax1.annotate("Interior(B)", xy=(7.5, 6), fontsize=8, color=RED,
                 fontweight="bold", ha="center")
    ax1.annotate("Exterior", xy=(0.5, 0.5), fontsize=8, color="#888888",
                 fontweight="bold")

    ax1.set_title("Overlapping Geometries", fontsize=12, fontweight="bold", color=BLUE, pad=10)

    # Right panel: DE-9IM matrix
    ax2 = fig.add_subplot(122)
    ax2.set_xlim(-0.5, 4)
    ax2.set_ylim(-0.5, 4)
    ax2.set_aspect("equal")
    ax2.axis("off")

    # Matrix values for intersects (overlapping polygons)
    # Interior, Boundary, Exterior for each
    matrix = [
        ["2", "1", "2"],  # A Interior vs B Interior, Boundary, Exterior
        ["1", "1", "1"],  # A Boundary vs B Interior, Boundary, Exterior
        ["2", "1", "2"],  # A Exterior vs B Interior, Boundary, Exterior
    ]

    row_labels = ["Interior(A)", "Boundary(A)", "Exterior(A)"]
    col_labels = ["Interior(B)", "Boundary(B)", "Exterior(B)"]

    # Draw grid
    for i in range(4):
        ax2.plot([0.5, 3.5], [i + 0.5, i + 0.5], color="#cccccc", linewidth=1)
        ax2.plot([i + 0.5, i + 0.5], [0.5, 3.5], color="#cccccc", linewidth=1)

    # Fill cells
    colors_matrix = {
        "2": "#d4edda",   # green for 2D intersection
        "1": "#fff3cd",   # yellow for 1D
        "0": "#cce5ff",   # blue for 0D
        "F": "#f8d7da",   # red for false/empty
    }
    for i in range(3):
        for j in range(3):
            val = matrix[i][j]
            cell_color = colors_matrix.get(val, "#ffffff")
            rect = mpatches.Rectangle((j + 0.5, 2.5 - i), 1, 1,
                                       facecolor=cell_color, edgecolor="#999999", linewidth=1.5)
            ax2.add_patch(rect)
            ax2.text(j + 1.0, 3.0 - i, val, ha="center", va="center",
                     fontsize=16, fontweight="bold", color=DARK)

    # Row labels
    for i, label in enumerate(row_labels):
        ax2.text(0.3, 3.0 - i, label, ha="right", va="center", fontsize=8,
                 fontweight="bold", color=BLUE)

    # Column labels
    for j, label in enumerate(col_labels):
        ax2.text(j + 1.0, 3.7, label, ha="center", va="center", fontsize=8,
                 fontweight="bold", color=RED, rotation=0)

    # Legend for dimension values
    ax2.text(2.0, -0.2, "2 = area  |  1 = line  |  0 = point  |  F = empty",
             ha="center", fontsize=8, color="#666666")

    ax2.set_title("DE-9IM Matrix", fontsize=12, fontweight="bold", color=BLUE, pad=10)

    fig.suptitle("DE-9IM — The Mathematical Basis for Spatial Predicates",
                 fontsize=14, fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L05_de9im.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_distance_types():
    """3-panel: Euclidean, Manhattan, network distance."""
    fig, axes = plt.subplots(1, 3, figsize=(12, 4))

    for ax in axes:
        ax.set_xlim(-0.5, 10.5)
        ax.set_ylim(-0.5, 10.5)
        ax.set_aspect("equal")
        ax.set_xticks([])
        ax.set_yticks([])
        for spine in ax.spines.values():
            spine.set_color("#dddddd")

    # Points A and B
    Ax, Ay = 2, 2
    Bx, By = 8, 7

    # --- Panel 1: Euclidean ---
    ax = axes[0]
    ax.set_facecolor("#f8f9fa")
    ax.scatter([Ax, Bx], [Ay, By], c=[TEAL, RED], s=180, zorder=5,
               edgecolors="black", linewidths=1.5)
    ax.text(Ax, Ay - 0.7, "A", ha="center", fontsize=12, fontweight="bold", color=TEAL)
    ax.text(Bx, By + 0.7, "B", ha="center", fontsize=12, fontweight="bold", color=RED)

    # Straight line
    ax.plot([Ax, Bx], [Ay, By], color=BLUE, linewidth=3, zorder=4)
    dist_euc = np.sqrt((Bx - Ax) ** 2 + (By - Ay) ** 2)
    mid_x, mid_y = (Ax + Bx) / 2, (Ay + By) / 2
    ax.text(mid_x + 0.3, mid_y - 0.3, f"d = {dist_euc:.1f}", fontsize=10,
            fontweight="bold", color=BLUE, rotation=39,
            bbox=dict(boxstyle="round,pad=0.2", facecolor="white", edgecolor=BLUE))

    ax.set_title("Euclidean\n(straight line)", fontsize=11, fontweight="bold", color=BLUE)
    ax.text(5, -0.3, '"As the crow flies"', ha="center", fontsize=9, color="#555555", style="italic")

    # --- Panel 2: Manhattan ---
    ax = axes[1]
    ax.set_facecolor("#f8f9fa")
    # Draw grid
    for i in range(11):
        ax.plot([i, i], [0, 10], color="#e0e0e0", linewidth=0.5)
        ax.plot([0, 10], [i, i], color="#e0e0e0", linewidth=0.5)

    ax.scatter([Ax, Bx], [Ay, By], c=[TEAL, RED], s=180, zorder=5,
               edgecolors="black", linewidths=1.5)
    ax.text(Ax, Ay - 0.7, "A", ha="center", fontsize=12, fontweight="bold", color=TEAL)
    ax.text(Bx, By + 0.7, "B", ha="center", fontsize=12, fontweight="bold", color=RED)

    # Manhattan path (right then up)
    ax.plot([Ax, Bx, Bx], [Ay, Ay, By], color="#ffc107", linewidth=3, zorder=4)
    dist_man = abs(Bx - Ax) + abs(By - Ay)
    ax.text(5, 1.3, f"d = {dist_man}", fontsize=10, fontweight="bold", color="#856404",
            bbox=dict(boxstyle="round,pad=0.2", facecolor="white", edgecolor="#ffc107"))

    ax.set_title("Manhattan\n(grid / city-block)", fontsize=11, fontweight="bold", color=BLUE)
    ax.text(5, -0.3, '"Along the grid"', ha="center", fontsize=9, color="#555555", style="italic")

    # --- Panel 3: Network ---
    ax = axes[2]
    ax.set_facecolor("#f8f9fa")

    # Draw road network
    road_nodes = [(2, 2), (5, 2), (8, 2), (2, 5), (5, 5), (8, 5),
                  (2, 7), (5, 7), (8, 7)]
    road_edges = [(0, 1), (1, 2), (0, 3), (1, 4), (2, 5),
                  (3, 4), (4, 5), (3, 6), (4, 7), (5, 8), (6, 7), (7, 8)]

    for i, j in road_edges:
        ax.plot([road_nodes[i][0], road_nodes[j][0]],
                [road_nodes[i][1], road_nodes[j][1]],
                color="#cccccc", linewidth=2, zorder=2)

    for x, y in road_nodes:
        ax.scatter(x, y, c="white", s=40, zorder=3, edgecolors="#999999", linewidths=1)

    # Highlight A and B
    ax.scatter([Ax], [Ay], c=TEAL, s=180, zorder=5, edgecolors="black", linewidths=1.5)
    ax.scatter([Bx], [By], c=RED, s=180, zorder=5, edgecolors="black", linewidths=1.5)
    ax.text(Ax, Ay - 0.7, "A", ha="center", fontsize=12, fontweight="bold", color=TEAL)
    ax.text(Bx, By + 0.7, "B", ha="center", fontsize=12, fontweight="bold", color=RED)

    # Network path (A→(5,2)→(5,5)→(5,7)→(8,7)=B)
    path = [(2, 2), (5, 2), (5, 5), (5, 7), (8, 7)]
    for k in range(len(path) - 1):
        ax.plot([path[k][0], path[k + 1][0]], [path[k][1], path[k + 1][1]],
                color=RED, linewidth=3, zorder=4)

    # Calculate network distance
    net_dist = sum(np.sqrt((path[k + 1][0] - path[k][0]) ** 2 + (path[k + 1][1] - path[k][1]) ** 2)
                   for k in range(len(path) - 1))
    ax.text(5, 0.5, f"d = {net_dist:.1f}", fontsize=10, fontweight="bold", color=RED,
            bbox=dict(boxstyle="round,pad=0.2", facecolor="white", edgecolor=RED))

    ax.set_title("Network\n(along roads/pipes)", fontsize=11, fontweight="bold", color=BLUE)
    ax.text(5, -0.3, '"Along the infrastructure"', ha="center", fontsize=9, color="#555555", style="italic")

    fig.suptitle("Three Types of Distance — Same Points, Different Answers",
                 fontsize=14, fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L05_distance_types.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


print("Generating figures...")
fig_toblers_law()
print("  L05_toblers_law.png")
fig_spatial_relationships()
print("  L05_spatial_relationships.png")
fig_de9im()
print("  L05_de9im.png")
fig_distance_types()
print("  L05_distance_types.png")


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
add_textbox(sl, 0.8, 3.5, 11.5, 1.0, "LECTURE 5", font_size=36, bold=True, color=WHITE)
add_textbox(sl, 0.8, 4.5, 11.5, 0.8, "Spatial Relationships",
            font_size=24, color=TEAL)
add_textbox(sl, 0.8, 5.5, 11.5, 0.5, "Week 3  |  L5",
            font_size=16, color="#667788")
add_textbox(sl, 0.8, 6.2, 11.5, 0.5, "University of Canterbury  |  Te Whare Wānanga o Waitaha",
            font_size=14, color="#667788")
add_notes(sl,
    "Welcome to Lecture 5 — Spatial Relationships.\n"
    "- We move from 'where is it?' (CRS, Lecture 4) to 'what is near what?'\n"
    "- This lecture introduces the fundamental concepts that underpin all spatial analysis.\n"
    "- By the end: students will know proximity, adjacency, containment, connectivity — and why they matter.")


# ── Slide 2: Tobler's First Law ──────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Tobler's First Law of Geography", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.2, 11.5, 1.8,
            "\"Everything is related to everything else,\nbut near things are more related than distant things.\"",
            font_size=28, bold=True, color=BLUE, alignment=PP_ALIGN.LEFT)
tf = add_rich_textbox(sl, 0.8, 3.5, 11.5, 3.5)
add_para(tf, "— Waldo Tobler, 1970", font_size=16, color="#888888")
add_para(tf, "", font_size=10)
add_para(tf, "This single principle underpins almost all spatial analysis:", font_size=18, color=DARK)
add_para(tf, "Nearby soil samples have similar properties", font_size=16, color="#555555", bullet=True)
add_para(tf, "Adjacent buildings share earthquake damage patterns", font_size=16, color="#555555", bullet=True)
add_para(tf, "Water quality at one point predicts quality nearby", font_size=16, color="#555555", bullet=True)
add_para(tf, "Traffic at one intersection affects nearby intersections", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "If this law didn't hold, spatial analysis would be pointless — we couldn't predict anything from location.",
         font_size=16, bold=True, color=BLUE)
add_notes(sl,
    "Open with the quote — this is the most important idea in spatial analysis.\n"
    "- Tobler stated this in 1970, but it formalises intuition that goes back centuries.\n"
    "- ASK: 'Can anyone think of an example where near things are MORE similar?' (Collect 2-3.)\n"
    "- Then ASK: 'Can anyone think of an EXCEPTION — where near things are NOT similar?' (foreshadows Slide 17).\n"
    "- This law is why interpolation, kriging, spatial autocorrelation analysis all work.")


# ── Slide 3: Spatial autocorrelation (figure) ────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Spatial Autocorrelation",
            font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L05_toblers_law.png"), 2.0, 1.0, width=9)
tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.5)
add_para(tf, "Positive autocorrelation: similar values cluster (most common). "
             "Negative: dissimilar values cluster. Zero: no spatial pattern.",
         font_size=14, color="#666666")
add_notes(sl,
    "Walk through the figure.\n"
    "- X-axis: distance between pairs of locations. Y-axis: how similar their values are.\n"
    "- Trend: similarity decreases with distance — this IS spatial autocorrelation.\n"
    "- Positive autocorrelation: similar values cluster (e.g. high house prices near other high prices).\n"
    "- Negative: rare, but can occur with competition (e.g. competing stores avoid each other).\n"
    "- Zero: random pattern, no spatial structure — unusual in geographic data.")


# ── Slide 4: Four spatial relationships (figure) ─────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Four Fundamental Spatial Relationships",
            font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L05_spatial_relationships.png"), 0.5, 1.0, width=12)
tf = add_rich_textbox(sl, 0.8, 5.5, 11.5, 1.8)
add_para(tf, "Every spatial analysis question boils down to one (or more) of these four relationships.",
         font_size=16, bold=True, color=BLUE)
add_para(tf, "The tools change (buffer, join, overlay) — but the concepts stay the same.",
         font_size=15, color="#555555")
add_notes(sl,
    "Four relationships — this is the organising framework for spatial analysis.\n"
    "- Proximity: how far apart? → buffer, nearest neighbour.\n"
    "- Adjacency: do they share a boundary? → topology, spatial weights.\n"
    "- Containment: is this inside that? → point-in-polygon, spatial join.\n"
    "- Connectivity: is there a path? → network analysis.\n"
    "- ASK: 'For a pipe network assessment, which relationships matter?' (All four!)")


# ── Slide 5: Proximity ───────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Proximity — \"How Far Apart?\"",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Distance is the foundation of spatial analysis", font_size=20, bold=True, color=TEAL)
add_para(tf, "", font_size=8)
add_para(tf, "Proximity questions in engineering:", font_size=18, color=DARK)
add_para(tf, "How far is each building from the nearest fire station?", font_size=16, color="#555555", bullet=True)
add_para(tf, "Which pipes are within 100m of a known contamination source?", font_size=16, color="#555555", bullet=True)
add_para(tf, "What is the average spacing between boreholes in this survey?", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Tools for proximity:", font_size=18, bold=True, color=BLUE)
add_para(tf, "Buffer — create a zone around features at a specified distance", font_size=16, color="#555555", bullet=True)
add_para(tf, "Nearest neighbour — find the closest feature", font_size=16, color="#555555", bullet=True)
add_para(tf, "Distance matrix — calculate all pairwise distances", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Remember: distance must be calculated in a projected CRS (metres), not degrees!",
         font_size=16, bold=True, color=RED)
add_notes(sl,
    "Proximity = the simplest spatial relationship, but the most used.\n"
    "- Buffer is the workhorse: gdf.buffer(500) creates a 500m zone around every feature.\n"
    "- Nearest neighbour: for each feature, find the closest one in another layer.\n"
    "- Distance matrix: all pairwise distances — useful for clustering and optimisation.\n"
    "- ALWAYS in projected CRS! Callback to Lecture 4: buffer in degrees = wrong answer.\n"
    "- Lab 2 preview: students will use buffer + spatial join to find buildings near a fault line.")


# ── Slide 6: Distance types (figure) ─────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Distance Types — Not All Distance Is Equal",
            font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L05_distance_types.png"), 1.0, 1.0, width=11)
tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.5)
add_para(tf, "The \"right\" distance depends on the question: straight line for air quality, "
             "network for emergency response.",
         font_size=14, color="#666666")
add_notes(sl,
    "Three distance types — same two points, different answers.\n"
    "- Euclidean: straight line. Good for: pollution plumes, noise, wireless signals.\n"
    "- Manhattan: grid-based. Good for: city blocks, gridded networks.\n"
    "- Network: along roads/pipes. Good for: emergency response, water flow, commute time.\n"
    "- ASK: 'If you need to evacuate a suburb, which distance matters?' (Network!)\n"
    "- In this course: we mostly use Euclidean (buffer). Network analysis is a specialist topic.")


# ── Slide 7: Adjacency and topology ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Adjacency & Topology — Shared Boundaries Matter",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Adjacency asks: do these features share a boundary?", font_size=18, bold=True, color=TEAL)
add_para(tf, "", font_size=8)
add_para(tf, "Engineering examples:", font_size=18, color=DARK)
add_para(tf, "Connected pipe segments — flow depends on connections", font_size=16, color="#555555", bullet=True)
add_para(tf, "Neighbouring land parcels — planning rules apply to neighbours", font_size=16, color="#555555", bullet=True)
add_para(tf, "Adjacent mesh elements — load transfer in FEM", font_size=16, color="#555555", bullet=True)
add_para(tf, "Shared catchment boundaries — water flows across them", font_size=16, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "Topology:", font_size=18, bold=True, color=BLUE)
add_para(tf2, "The study of spatial relationships that are preserved under deformation",
         font_size=16, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Properties that survive stretching:", font_size=16, color=DARK)
add_para(tf2, "Connectedness (is there a path?)", font_size=15, color="#555555", bullet=True)
add_para(tf2, "Adjacency (do they touch?)", font_size=15, color="#555555", bullet=True)
add_para(tf2, "Containment (is it inside?)", font_size=15, color="#555555", bullet=True)
add_para(tf2, "", font_size=8)
add_para(tf2, "Properties that DON'T survive:", font_size=16, color=DARK)
add_para(tf2, "Distance, angle, area — these need metric CRS", font_size=15, color="#888888", bullet=True)
add_notes(sl,
    "Adjacency and topology — often overlooked but critical.\n"
    "- Adjacency: 'touches' in GIS terms. Two polygons share a boundary edge.\n"
    "- Topology: which relationships survive if you stretch the map like rubber. Connectedness, adjacency, containment survive.\n"
    "- Distance, angle, area do NOT survive — that's why we need projected CRS for those.\n"
    "- Engineering link: pipe network connectivity is topological — it doesn't matter how long the pipes are, only how they're connected.\n"
    "- This is why GIS stores topology separately from geometry.")


# ── Slide 8: Containment ─────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Containment — \"Is This Inside That?\"",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Point-in-polygon is the classic containment query", font_size=20, bold=True, color=TEAL)
add_para(tf, "", font_size=8)
add_para(tf, "Engineering examples:", font_size=18, color=DARK)
add_para(tf, "Which buildings are inside the flood zone?", font_size=16, color="#555555", bullet=True)
add_para(tf, "Which boreholes are within the project boundary?", font_size=16, color="#555555", bullet=True)
add_para(tf, "Which pipes pass through unstable soil?", font_size=16, color="#555555", bullet=True)
add_para(tf, "Which road segments are within the earthquake exclusion zone?", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "In Python — Spatial Join:", font_size=18, bold=True, color=BLUE)
add_para(tf, "result = gpd.sjoin(buildings, flood_zone, predicate='within')", font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "This returns all buildings that are WITHIN the flood zone, with attributes from both layers.",
         font_size=16, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Spatial join = the most powerful single operation in GIS.", font_size=17, bold=True, color=BLUE)
add_notes(sl,
    "Containment is the basis of spatial join — the most powerful GIS operation.\n"
    "- Point-in-polygon: for each point, find which polygon contains it.\n"
    "- gpd.sjoin(points, polygons, predicate='within') — returns the joined table.\n"
    "- This is how you answer: 'For each building, which zone is it in?'\n"
    "- Lab 2: students use spatial join to determine which buildings are in each risk zone.\n"
    "- Note: 'within' means entirely inside. 'intersects' means any overlap. Choose carefully.")


# ── Slide 9: Connectivity ────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Connectivity — Network Relationships",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Can you get from A to B?", font_size=20, bold=True, color=TEAL)
add_para(tf, "", font_size=8)
add_para(tf, "Network analysis asks:", font_size=18, color=DARK)
add_para(tf, "Is the pipe network connected? (no isolated segments)", font_size=16, color="#555555", bullet=True)
add_para(tf, "What is the shortest path from A to B?", font_size=16, color="#555555", bullet=True)
add_para(tf, "If this road is blocked, is there an alternative route?", font_size=16, color="#555555", bullet=True)
add_para(tf, "How many people can be served from this water source?", font_size=16, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "Engineering networks:", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=8)
add_para(tf2, "Road networks — routing, accessibility", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Pipe networks — flow, capacity, redundancy", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Power grids — supply, failure cascades", font_size=16, color="#555555", bullet=True)
add_para(tf2, "River networks — drainage, catchments", font_size=16, color="#555555", bullet=True)
add_para(tf2, "", font_size=8)
add_para(tf2, "Connectivity is topological — it depends on how things are linked, "
              "not on exact positions or distances.",
         font_size=15, color="#555555", bold=True)
add_notes(sl,
    "Connectivity = the fourth spatial relationship.\n"
    "- Networks have nodes (junctions) and edges (links). Connectivity = can you traverse from A to B?\n"
    "- Key engineering question: 'If this pipe breaks, is there an alternative path for water?'\n"
    "- Redundancy analysis: how many edges can you remove before the network disconnects?\n"
    "- This is mostly beyond ENCN205 scope, but students should know the concept.\n"
    "- Mention: Python libraries like NetworkX and OSMnx for network analysis.")


# ── Slide 10: Topological predicates ─────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Topological Predicates — The Full Set",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Predicates (True/False tests):", font_size=20, bold=True, color=TEAL)
add_para(tf, "", font_size=6)
add_para(tf, "intersects — any shared space?", font_size=16, color="#555555", bullet=True)
add_para(tf, "within — entirely inside?", font_size=16, color="#555555", bullet=True)
add_para(tf, "contains — contains entirely?", font_size=16, color="#555555", bullet=True)
add_para(tf, "touches — shared boundary only, no interior overlap?", font_size=16, color="#555555", bullet=True)
add_para(tf, "crosses — passes through?", font_size=16, color="#555555", bullet=True)
add_para(tf, "overlaps — partial shared interior?", font_size=16, color="#555555", bullet=True)
add_para(tf, "disjoint — no shared space at all?", font_size=16, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "Most commonly used:", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_para(tf2, "intersects — the most permissive", font_size=16, color="#555555", bullet=True)
add_para(tf2, "(True if geometries share ANY space)", font_size=14, color="#888888")
add_para(tf2, "", font_size=6)
add_para(tf2, "within — the most restrictive", font_size=16, color="#555555", bullet=True)
add_para(tf2, "(True ONLY if entirely inside)", font_size=14, color="#888888")
add_para(tf2, "", font_size=10)
add_para(tf2, "In GeoPandas:", font_size=16, bold=True, color=BLUE)
add_para(tf2, "gdf1.intersects(gdf2)", font_size=15, color="#555555")
add_para(tf2, "gpd.sjoin(gdf1, gdf2, predicate='within')", font_size=15, color="#555555")

# GISC101 image: electoral divisions with patient points — spatial subsetting example
img_path = os.path.join(GISC_IMG, "L11_Analysing_Vector_Data", "L11_p06_img02.png")
if os.path.exists(img_path):
    add_image(sl, img_path, 7.2, 4.8, width=4.5)

add_notes(sl,
    "Seven predicates — students need to know intersects, within, contains, touches, disjoint.\n"
    "- intersects: the broadest — True if any part of the geometries share space.\n"
    "- within: A is entirely inside B. contains: B entirely contains A. They're inverses.\n"
    "- touches: shared boundary but interiors don't overlap (like neighbouring parcels).\n"
    "- disjoint: no shared space at all — the opposite of intersects.\n"
    "- Exam tip: 'which predicate would you use for X?' is a common question type.")


# ── Slide 11: LIVE DEMO ──────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0, "LIVE DEMO", font_size=44, bold=True, color=WHITE,
            alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 3.5, 11.5, 0.8, "L05_SpatialPredicates.html",
            font_size=24, color=TEAL, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 4.8, 11.5, 1.2,
            "Explore spatial predicates visually — drag geometries\n"
            "and see which predicates are True/False in real time.",
            font_size=18, color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "DEMO TIME — open L05_SpatialPredicates.html in the browser.\n"
    "- Interactive: drag two polygons. As they move, the predicate table updates.\n"
    "- Show: disjoint → touches → overlaps → within/contains.\n"
    "- ASK students: 'Before I move this, which predicates will be True?'\n"
    "- This demo makes abstract concepts concrete — spend ~10 minutes here.")


# ── Slide 12: DE-9IM (figure) ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "DE-9IM — The Mathematics Behind Predicates",
            font_size=26, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L05_de9im.png"), 1.5, 1.0, width=10)
tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.5)
add_para(tf, "DE-9IM (Dimensionally Extended 9-Intersection Model) defines ALL spatial predicates mathematically. "
             "You don't need to memorise it — just know it exists.",
         font_size=13, color="#666666")
add_notes(sl,
    "DE-9IM — the mathematical foundation.\n"
    "- Each geometry has three parts: Interior, Boundary, Exterior.\n"
    "- The 3×3 matrix records the dimension of the intersection between each pair.\n"
    "- 2 = area overlap, 1 = line overlap, 0 = point overlap, F = no overlap.\n"
    "- Each predicate (intersects, within, etc.) corresponds to a specific pattern in this matrix.\n"
    "- Students don't need to memorise DE-9IM — just understand it defines the predicates rigorously.")


# ── Slide 13: Spatial predicates in Python ────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Spatial Predicates in Python", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Boolean tests (True/False for each row):", font_size=20, bold=True, color=TEAL)
add_para(tf, "gdf1.intersects(gdf2)      # Series of True/False", font_size=15, color="#555555")
add_para(tf, "gdf1.within(gdf2)          # is each feature of gdf1 within gdf2?", font_size=15, color="#555555")
add_para(tf, "gdf1.contains(gdf2)        # does each feature of gdf1 contain gdf2?", font_size=15, color="#555555")
add_para(tf, "gdf1.touches(gdf2)         # do they share only a boundary?", font_size=15, color="#555555")
add_para(tf, "gdf1.disjoint(gdf2)        # no shared space at all?", font_size=15, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Spatial join (combine attributes based on location):", font_size=20, bold=True, color=TEAL)
add_para(tf, "result = gpd.sjoin(left_gdf, right_gdf, how='inner', predicate='intersects')", font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Filtering (select features that meet a spatial condition):", font_size=20, bold=True, color=TEAL)
add_para(tf, "flood_buildings = buildings[buildings.intersects(flood_zone.union_all())]", font_size=15, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "These three patterns cover 90% of spatial analysis tasks.", font_size=17, bold=True, color=BLUE)
add_notes(sl,
    "Practical Python — three patterns they need.\n"
    "- Boolean test: returns True/False for each row. Used for filtering.\n"
    "- Spatial join: the most powerful — combines attributes from two layers based on location.\n"
    "- Filtering: select only the features that meet a spatial condition.\n"
    "- Common mistake: forgetting to reproject to the same CRS before testing predicates.\n"
    "- Note: .intersects() is element-wise. sjoin handles the all-to-all matching internally.")


# ── Slide 14: From relationships to operations ───────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "From Relationships to Operations — Preview of Lecture 6",
            font_size=26, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Spatial relationships tell us WHAT to ask.", font_size=18, bold=True, color=TEAL)
add_para(tf, "Spatial operations tell us HOW to answer.", font_size=18, bold=True, color=RED)
add_para(tf, "", font_size=10)
add_para(tf, "Relationship → Operation:", font_size=18, color=DARK)
add_para(tf, "", font_size=4)
add_para(tf, "Proximity → Buffer, Nearest Neighbour", font_size=16, color="#555555", bullet=True)
add_para(tf, "Containment → Spatial Join, Clip", font_size=16, color="#555555", bullet=True)
add_para(tf, "Overlap → Overlay (union, intersection, difference)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Adjacency → Dissolve, Spatial Weights", font_size=16, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "Lecture 6 will cover:", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=8)
add_para(tf2, "Buffer — create proximity zones", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Clip — cut data to a boundary", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Spatial Join — combine by location", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Overlay — union, intersection, difference", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Dissolve — merge features by attribute", font_size=16, color="#555555", bullet=True)
add_para(tf2, "", font_size=10)
add_para(tf2, "Today: the concepts. Next lecture: the tools.", font_size=16, bold=True, color=BLUE)

# GISC101 image: WITHIN vs INTERSECTS comparison — different predicates yield different results
img_path = os.path.join(GISC_IMG, "L11_Analysing_Vector_Data", "L11_p11_img02.png")
if os.path.exists(img_path):
    add_image(sl, img_path, 4.0, 5.0, width=5.5)

add_notes(sl,
    "Bridge slide — connecting concepts (today) to operations (Lecture 6).\n"
    "- Today we learn to ASK the right question. Next lecture we learn to EXECUTE it.\n"
    "- Buffer: 'create a 500m zone around all fault lines' (proximity → operation).\n"
    "- Spatial join: 'for each building, which zone is it in?' (containment → operation).\n"
    "- Lab 2 will put all of these together in a real Canterbury analysis.")


# ── Slide 15: Engineering example ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Engineering Example: Buildings Near a Fault Line",
            font_size=26, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Question: Which buildings are within 500m of the Greendale Fault?", font_size=20, bold=True, color=RED)
add_para(tf, "", font_size=8)
add_para(tf, "Step 1: Load building footprints and fault line data", font_size=17, color="#555555")
add_para(tf, "Step 2: Reproject both to EPSG:2193 (NZTM — metres)", font_size=17, color="#555555")
add_para(tf, "Step 3: Buffer the fault line by 500m", font_size=17, color="#555555")
add_para(tf, "    fault_buffer = fault.buffer(500)", font_size=15, color="#888888")
add_para(tf, "Step 4: Spatial join — which buildings intersect the buffer?", font_size=17, color="#555555")
add_para(tf, "    at_risk = gpd.sjoin(buildings, fault_buffer, predicate='intersects')", font_size=15, color="#888888")
add_para(tf, "Step 5: Count and report — e.g. 342 buildings within 500m", font_size=17, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "This 5-step pattern (load → reproject → buffer → join → report) solves most proximity+containment questions.",
         font_size=16, bold=True, color=BLUE)
add_notes(sl,
    "Worked example tying everything together.\n"
    "- This is the kind of analysis students will do in Lab 2.\n"
    "- Walk through each step — emphasise the reproject step (Lecture 4 callback).\n"
    "- Buffer creates a polygon around the line. Spatial join finds buildings inside that polygon.\n"
    "- This combines proximity (buffer) and containment (sjoin) — two relationships, one workflow.\n"
    "- ASK: 'What would happen if we forgot Step 2?' (Buffer in degrees = wrong distance.)")


# ── Slide 16: Spatial dependence ──────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Spatial Dependence in Engineering",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Spatial dependence = observations at nearby locations are not independent",
         font_size=18, bold=True, color=TEAL)
add_para(tf, "", font_size=8)
add_para(tf, "Why this matters:", font_size=18, color=DARK)
add_para(tf, "Groundwater levels — wells 100m apart give similar readings (not independent samples)",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Earthquake damage — adjacent buildings share the same ground conditions",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Soil properties — closely spaced boreholes reveal similar soil types",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Air quality — neighbouring sensors measure similar pollution levels",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Implications:", font_size=18, bold=True, color=BLUE)
add_para(tf, "You can interpolate between measurements (kriging, IDW)", font_size=16, color="#555555", bullet=True)
add_para(tf, "But nearby samples add less information than distant ones", font_size=16, color="#555555", bullet=True)
add_para(tf, "Standard statistics assumes independence — spatial data violates this!", font_size=16, color=RED, bullet=True)
add_notes(sl,
    "Bridge to statistics — spatial dependence is why standard stats can fail with spatial data.\n"
    "- If nearby observations are correlated, your effective sample size is smaller than your actual sample size.\n"
    "- This is why spatial sampling design matters — evenly spaced samples are more informative than clustered ones.\n"
    "- Kriging explicitly models spatial dependence to interpolate — covered later in the stats component.\n"
    "- Key message: spatial data is special because observations are NOT independent.")


# ── Slide 17: When Tobler's law fails ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "When Tobler's Law Fails", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Tobler's law is a generality — not a universal truth", font_size=20, bold=True, color=RED)
add_para(tf, "", font_size=8)
add_para(tf, "Abrupt boundaries:", font_size=18, bold=True, color=TEAL)
add_para(tf, "Geological faults — properties change dramatically across a fault line",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Zoning boundaries — land value jumps at a zone boundary",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "River banks — flood risk is high on one side, low on the other",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Infrastructure networks:", font_size=18, bold=True, color=TEAL)
add_para(tf, "Two houses 50m apart but on different water supply networks",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "A building next to a road vs across a motorway — close but disconnected",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Long-range connections:", font_size=18, bold=True, color=TEAL)
add_para(tf, "Pollution from a distant factory carried by wind or water",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Earthquake waves affecting distant structures on the same soil type",
         font_size=16, color="#555555", bullet=True)
add_notes(sl,
    "Important nuance — Tobler's law has exceptions.\n"
    "- Abrupt boundaries: a fault line can make two adjacent sites completely different.\n"
    "- Networks: physical distance ≠ network distance. Two houses 50m apart might be on different pipe systems.\n"
    "- Long-range connections: wind carries pollution far from the source.\n"
    "- ASK: 'In Canterbury, where does Tobler's law break down?' (Fault zones, red/green zone boundaries.)\n"
    "- Message: Tobler's law is a useful default, but always check your assumptions.")


# ── Slide 18: Key Concepts ───────────────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "KEY CONCEPTS", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Today's Takeaways", font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 4.5)
add_para(tf, "1.  Tobler's First Law: near things are more related — the basis of all spatial analysis",
         font_size=20, color=DARK)
add_para(tf, "2.  Four spatial relationships: proximity, adjacency, containment, connectivity",
         font_size=20, color=DARK)
add_para(tf, "3.  Distance type matters: Euclidean vs Manhattan vs network — choose based on the question",
         font_size=20, color=DARK)
add_para(tf, "4.  Spatial predicates (intersects, within, touches, etc.) are Boolean tests for relationships",
         font_size=20, color=DARK)
add_para(tf, "5.  Spatial join is the most powerful GIS operation — combining data by location",
         font_size=20, color=DARK)
add_notes(sl,
    "Recap the five takeaways.\n"
    "- These map to exam Q3 content.\n"
    "- #2 is the organising framework — everything else fits under these four.\n"
    "- #5 is the most practical: spatial join will be used in every lab from now on.\n"
    "- Ask: 'Which of these five is most relevant to YOUR discipline?'")


# ── Slide 19: Discussion ─────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Discussion", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.5, 11.5, 1.5,
            "For a pipe network analysis, which spatial\n"
            "relationships matter most?",
            font_size=24, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 3.8, 11.5, 3.0)
add_para(tf, "Think about:", font_size=18, color="#555555")
add_para(tf, "Do you need proximity (how far from buildings), adjacency (connected segments)?",
         font_size=16, color="#888888", bullet=True)
add_para(tf, "Do you need containment (which pipes are in which soil zone)?",
         font_size=16, color="#888888", bullet=True)
add_para(tf, "Do you need connectivity (can water flow from source to tap)?",
         font_size=16, color="#888888", bullet=True)
add_para(tf, "Which type of distance matters — Euclidean or network?",
         font_size=16, color="#888888", bullet=True)
add_notes(sl,
    "2-3 minutes, pairs or small groups.\n"
    "- Answer: ALL FOUR matter for pipe network analysis!\n"
    "- Proximity: how far is each building from the nearest pipe? (service area)\n"
    "- Adjacency: which pipe segments are connected? (topology)\n"
    "- Containment: which pipes are in unstable soil? (risk assessment)\n"
    "- Connectivity: can water flow from the reservoir to every household? (network integrity)\n"
    "- Network distance matters more than Euclidean — water flows through pipes, not through the air.")


# ── Slide 20: Next Up ────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.5, 11.5, 1.0, "Next Up", font_size=20, color="#aabbc8",
            alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 2.5, 11.5, 1.0, "Lecture 6: Vector Analysis Operations",
            font_size=28, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 4.0, 11.5, 1.0,
            "Lab 3: Raster Analysis — Terrain, Flow, Flood Modelling",
            font_size=20, color=TEAL, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 5.5, 11.5, 0.5,
            "Weekly Quiz 3 opens after Lab 3",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Preview: Lecture 6 turns today's concepts into operations.\n"
    "- Buffer, clip, spatial join, overlay, dissolve — the toolbox for vector analysis.\n"
    "- Lab 3 moves to raster: terrain analysis, flow accumulation, flood modelling.\n"
    "- Quiz 3 opens after Lab 3 — covers Lectures 5-6 and Lab 3.\n"
    "- Encourage: use the study tool — it has practice questions on spatial relationships.")


# Save
pptx_path = os.path.join("Lectures", "Lecture05_SpatialRelationships.pptx")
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

h = doc.add_heading("Lecture 5 — Spatial Relationships", level=1)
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
    ("Demo", "L05_SpatialPredicates.html"),
    ("Week", "3 of 5 (Lecture 5)"),
    ("Prerequisite", "Lectures 1-4. Students should understand CRS, projection, and data models."),
]
for label, value in meta:
    p = doc.add_paragraph()
    run = p.add_run(f"{label}: ")
    run.bold = True
    p.add_run(value)

doc.add_paragraph("")

notes = [
    ("Slide 1: Title",
     "Welcome to Lecture 5. We move from 'where is it?' (CRS) to 'what is near what?' "
     "(spatial relationships). This lecture introduces the fundamental concepts that underpin all spatial analysis."),

    ("Slide 2: Tobler's First Law",
     "Open with the quote. This is the most important idea in spatial analysis. "
     "Ask students for examples of near things being more similar. Then ask for exceptions. "
     "If Tobler's law didn't hold, spatial analysis would be pointless."),

    ("Slide 3: Spatial autocorrelation",
     "Walk through the scatter plot. Distance on x-axis, similarity on y-axis. "
     "Positive autocorrelation: similar values cluster. Negative: dissimilar values cluster. "
     "Zero: no spatial pattern. Most geographic data shows positive autocorrelation."),

    ("Slide 4: Four spatial relationships",
     "The organising framework: proximity, adjacency, containment, connectivity. "
     "Every spatial analysis question boils down to one or more of these. "
     "Ask: for a pipe network assessment, which relationships matter? (All four!)"),

    ("Slide 5: Proximity",
     "Distance is the foundation. Tools: buffer, nearest neighbour, distance matrix. "
     "ALWAYS in projected CRS. Buffer in degrees = wrong. "
     "Lab 2 preview: buffer + spatial join to find buildings near a fault line."),

    ("Slide 6: Distance types",
     "Euclidean (straight line), Manhattan (grid), network (along roads/pipes). "
     "Same two points, different distances. Choose based on the question. "
     "Euclidean for pollution/noise, network for emergency response."),

    ("Slide 7: Adjacency and topology",
     "Adjacency: shared boundaries. Topology: relationships that survive stretching. "
     "Connectedness, adjacency, containment are topological. Distance, angle, area are not. "
     "Pipe network connectivity is topological."),

    ("Slide 8: Containment",
     "Point-in-polygon is the classic query. Spatial join is the operation: "
     "gpd.sjoin(buildings, flood_zone, predicate='within'). "
     "The most powerful single operation in GIS."),

    ("Slide 9: Connectivity",
     "Network relationships: is there a path from A to B? "
     "Road networks, pipe networks, power grids. "
     "Connectivity is topological — depends on links, not positions."),

    ("Slide 10: Topological predicates",
     "Seven predicates: intersects, within, contains, touches, crosses, overlaps, disjoint. "
     "intersects is the broadest, within is the most restrictive. "
     "Students need to know when to use each one."),

    ("Slide 11: LIVE DEMO",
     "Open L05_SpatialPredicates.html. Interactive demo: drag polygons, see predicates update. "
     "Show the progression: disjoint → touches → overlaps → within/contains. "
     "Ask students to predict before moving geometries."),

    ("Slide 12: DE-9IM",
     "The mathematical foundation. 3x3 matrix: Interior, Boundary, Exterior of each geometry. "
     "Each predicate corresponds to a specific matrix pattern. "
     "Students don't need to memorise — just understand it exists and defines predicates rigorously."),

    ("Slide 13: Spatial predicates in Python",
     "Three patterns: Boolean test (.intersects()), spatial join (gpd.sjoin()), filtering. "
     "These cover 90% of spatial analysis tasks. "
     "Common mistake: forgetting to reproject before testing predicates."),

    ("Slide 14: From relationships to operations",
     "Bridge to Lecture 6. Today: concepts. Next: tools. "
     "Proximity → buffer. Containment → spatial join. Overlap → overlay. "
     "Lab 2 puts these together in a Canterbury analysis."),

    ("Slide 15: Buildings near a fault line",
     "Worked example: load → reproject → buffer → sjoin → report. "
     "Combines proximity (buffer) and containment (sjoin). "
     "Ask: what happens if we forget the reproject step?"),

    ("Slide 16: Spatial dependence",
     "Nearby observations are not independent. This matters for statistics: "
     "effective sample size < actual sample size with spatial data. "
     "Kriging models spatial dependence for interpolation."),

    ("Slide 17: When Tobler's law fails",
     "Exceptions: abrupt boundaries (faults, zones), networks (close but disconnected), "
     "long-range connections (wind, water transport). "
     "Canterbury examples: fault zones, red/green zone boundaries."),

    ("Slide 18: Key Concepts",
     "Five takeaways: Tobler's law, four relationships, distance types, predicates, spatial join. "
     "These map to exam Q3 content."),

    ("Slide 19: Discussion",
     "Pipe network analysis — which relationships? All four! "
     "Proximity (service area), adjacency (topology), containment (soil zones), "
     "connectivity (flow from source to tap). Network distance > Euclidean."),

    ("Slide 20: Next Up",
     "Lecture 6: vector operations (buffer, clip, sjoin, overlay). "
     "Lab 3: raster analysis. Quiz 3 opens after Lab 3. "
     "Encourage study tool for practice."),
]

for slide_title, note in notes:
    h = doc.add_heading(slide_title, level=2)
    for run in h.runs:
        run.font.color.rgb = DocRGB(15, 52, 96)
        run.font.size = DocPt(13)
    doc.add_paragraph(note)
    doc.add_paragraph("")

notes_path = os.path.join("Lectures", "notes", "Lecture05_Notes.docx")
doc.save(notes_path)
print(f"Saved: {notes_path}")
print("\nDone! Lecture 05 complete.")
