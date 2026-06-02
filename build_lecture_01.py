"""
Build Lecture 01: Why Location Matters — Introduction to GIS

Generates:
  - Figures as PNG in Lectures/figures/L01_*.png
  - PowerPoint: Lectures/Lecture01_WhyLocationMatters.pptx (20 slides)
  - Lecture notes: Lectures/notes/Lecture01_Notes.docx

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

def fig_gis_layers():
    """Layered GIS concept — stacked transparent layers."""
    fig = plt.figure(figsize=(8, 6))
    ax = fig.add_subplot(111, projection="3d")

    layers = [
        ("Terrain (DEM)", "#8B4513", 0),
        ("Roads", "#333333", 1),
        ("Buildings", "#dc3545", 2),
        ("Flood Zone", "#00b4d8", 3),
    ]

    np.random.seed(42)
    for label, color, z in layers:
        if label == "Terrain (DEM)":
            x = np.linspace(0, 10, 30)
            y = np.linspace(0, 10, 30)
            X, Y = np.meshgrid(x, y)
            Z = np.sin(X * 0.5) * np.cos(Y * 0.3) * 2 + z * 3
            ax.plot_surface(X, Y, Z, alpha=0.4, color=color, edgecolor="none")
        elif label == "Roads":
            for _ in range(4):
                xs = np.sort(np.random.uniform(1, 9, 10))
                ys = np.cumsum(np.random.randn(10) * 0.3) + np.random.uniform(2, 8)
                ys = np.clip(ys, 0.5, 9.5)
                ax.plot(xs, ys, z * 3, color=color, linewidth=2.5, alpha=0.8)
        elif label == "Buildings":
            for _ in range(12):
                bx, by = np.random.uniform(1, 9), np.random.uniform(1, 9)
                ax.scatter(bx, by, z * 3, c=color, s=60, marker="s", alpha=0.8, edgecolors="k", linewidths=0.5)
        elif label == "Flood Zone":
            theta = np.linspace(0, 2 * np.pi, 50)
            r = 2.5 + 0.5 * np.sin(3 * theta)
            fx = 5 + r * np.cos(theta)
            fy = 5 + r * np.sin(theta)
            ax.plot(fx, fy, z * 3, color=color, linewidth=2, alpha=0.7)
            ax.plot_trisurf(fx, fy, [z * 3] * len(fx), alpha=0.15, color=color)

        ax.text(10.5, 5, z * 3, label, fontsize=9, fontweight="bold", color=color, ha="left")

    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.set_zlim(-1, 13)
    ax.set_axis_off()
    ax.view_init(elev=25, azim=-55)
    ax.set_title("GIS: Layers of Spatial Information", fontsize=14, fontweight="bold", color=BLUE, pad=0)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L01_gis_layers.png"), dpi=200, bbox_inches="tight",
                facecolor="white", transparent=False)
    plt.close()


def fig_vector_model():
    """Vector data model: points, lines, polygons."""
    fig, axes = plt.subplots(1, 3, figsize=(10, 3.5))

    # Points
    ax = axes[0]
    np.random.seed(10)
    x, y = np.random.uniform(1, 9, 15), np.random.uniform(1, 9, 15)
    ax.scatter(x, y, c=RED, s=80, zorder=5, edgecolors="k", linewidths=0.8)
    ax.set_title("Points", fontsize=13, fontweight="bold", color=BLUE)
    ax.text(5, -0.5, "e.g. Boreholes, sensors,\nbuilding centroids", ha="center", fontsize=9, color="#555555")

    # Lines
    ax = axes[1]
    for i in range(5):
        xs = np.sort(np.random.uniform(1, 9, 8))
        ys = np.cumsum(np.random.randn(8) * 0.6) + np.random.uniform(2, 8)
        ys = np.clip(ys, 0.5, 9.5)
        ax.plot(xs, ys, linewidth=2.5, color=TEAL, alpha=0.8)
    ax.set_title("Lines", fontsize=13, fontweight="bold", color=BLUE)
    ax.text(5, -0.5, "e.g. Roads, pipes,\nriver centrelines", ha="center", fontsize=9, color="#555555")

    # Polygons
    ax = axes[2]
    from matplotlib.patches import Polygon as MplPoly
    polys = [
        [(1, 1), (4, 1), (4, 4), (1, 4)],
        [(5, 2), (8, 1), (9, 4), (6, 5)],
        [(2, 5), (5, 5), (5, 9), (3, 9)],
        [(6, 6), (9, 6), (9, 9), (7, 9.5)],
    ]
    colors = ["#28a745", "#ffc107", "#17a2b8", "#dc3545"]
    for poly, c in zip(polys, colors):
        p = MplPoly(poly, alpha=0.5, facecolor=c, edgecolor="k", linewidth=1.5)
        ax.add_patch(p)
    ax.set_title("Polygons", fontsize=13, fontweight="bold", color=BLUE)
    ax.text(5, -0.5, "e.g. Parcels, buildings,\nflood zones", ha="center", fontsize=9, color="#555555")

    for ax in axes:
        ax.set_xlim(0, 10)
        ax.set_ylim(0, 10)
        ax.set_aspect("equal")
        ax.set_xticks([])
        ax.set_yticks([])
        for spine in ax.spines.values():
            spine.set_color("#ccc")

    fig.suptitle("Vector Data Model", fontsize=15, fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L01_vector_model.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_raster_model():
    """Raster data model: grid cells with values."""
    fig, axes = plt.subplots(1, 3, figsize=(10, 3.5))

    np.random.seed(7)

    # DEM-style
    ax = axes[0]
    dem = np.random.rand(10, 10) * 100
    from scipy.ndimage import gaussian_filter
    dem = gaussian_filter(dem, sigma=2)
    im = ax.imshow(dem, cmap="terrain", aspect="equal")
    ax.set_title("Elevation (DEM)", fontsize=12, fontweight="bold", color=BLUE)
    ax.set_xticks([])
    ax.set_yticks([])
    for i in range(10):
        for j in range(10):
            ax.text(j, i, f"{dem[i, j]:.0f}", ha="center", va="center", fontsize=6, color="k")

    # Classification
    ax = axes[1]
    landuse = np.random.choice([1, 2, 3, 4], size=(10, 10), p=[0.3, 0.3, 0.25, 0.15])
    cmap = plt.cm.colors.ListedColormap(["#28a745", "#ffc107", "#6c757d", "#00b4d8"])
    ax.imshow(landuse, cmap=cmap, aspect="equal", vmin=1, vmax=4)
    ax.set_title("Land Use Classes", fontsize=12, fontweight="bold", color=BLUE)
    ax.set_xticks([])
    ax.set_yticks([])
    labels = {1: "Veg", 2: "Urban", 3: "Bare", 4: "Water"}
    for i in range(10):
        for j in range(10):
            ax.text(j, i, labels[landuse[i, j]], ha="center", va="center", fontsize=5.5)

    # Resolution comparison
    ax = axes[2]
    fine = gaussian_filter(np.random.rand(20, 20) * 100, sigma=3)
    coarse = fine[::4, ::4]
    ax.imshow(coarse, cmap="terrain", aspect="equal", interpolation="nearest")
    ax.set_title("Low Resolution (5×5)", fontsize=12, fontweight="bold", color=BLUE)
    ax.set_xticks([])
    ax.set_yticks([])

    fig.suptitle("Raster Data Model — Grid of Cells with Values", fontsize=15, fontweight="bold",
                 color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L01_raster_model.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_vector_vs_raster():
    """Side-by-side comparison diagram."""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10, 4.5))

    # Vector side
    ax1.set_xlim(0, 10)
    ax1.set_ylim(0, 10)
    from matplotlib.patches import Polygon as MplPoly
    river_x = np.array([1, 2.5, 4, 5.5, 7, 8.5, 10])
    river_y = np.array([8, 6.5, 7, 5, 4.5, 3, 2])
    ax1.plot(river_x, river_y, color=TEAL, linewidth=3, label="River (line)")
    poly = MplPoly([(2, 1), (6, 1), (6, 4), (2, 4)], alpha=0.35, facecolor="#28a745",
                   edgecolor="#155724", linewidth=2, label="Park (polygon)")
    ax1.add_patch(poly)
    ax1.scatter([3, 7, 5, 8], [8, 7, 3, 2], c=RED, s=100, zorder=5,
                edgecolors="k", linewidths=0.8, label="Sensors (points)")
    ax1.set_title("Vector Representation", fontsize=13, fontweight="bold", color=BLUE)
    ax1.legend(loc="lower right", fontsize=8, framealpha=0.9)
    ax1.set_aspect("equal")
    ax1.set_xticks([])
    ax1.set_yticks([])

    # Raster side
    np.random.seed(3)
    grid = np.ones((10, 10)) * 0.2
    # River cells
    for rx, ry in [(0, 1), (1, 2), (2, 2), (3, 3), (4, 4), (5, 4), (6, 5), (7, 6), (8, 7), (9, 7)]:
        if rx < 10 and ry < 10:
            grid[ry, rx] = 0.7
    # Park cells
    for px in range(2, 6):
        for py in range(6, 9):
            grid[py, px] = 0.4
    # Sensor cells
    for sx, sy in [(3, 1), (7, 2), (5, 6), (8, 7)]:
        if sx < 10 and sy < 10:
            grid[sy, sx] = 0.9
    cmap = plt.cm.colors.ListedColormap(["#e8f0fe", "#28a745", "#00b4d8", "#dc3545"])
    bounds = [0, 0.3, 0.5, 0.8, 1.0]
    norm = plt.cm.colors.BoundaryNorm(bounds, cmap.N)
    ax2.imshow(grid, cmap=cmap, norm=norm, aspect="equal")
    ax2.set_title("Raster Representation", fontsize=13, fontweight="bold", color=BLUE)
    ax2.set_xticks(np.arange(-0.5, 10, 1))
    ax2.set_yticks(np.arange(-0.5, 10, 1))
    ax2.set_xticklabels([])
    ax2.set_yticklabels([])
    ax2.grid(color="white", linewidth=1.5)
    ax2.tick_params(length=0)

    # Comparison text below
    fig.text(0.25, -0.02, "Exact geometry\nSmall file size for sparse data\nBest for discrete features",
             ha="center", fontsize=9, color="#555555", style="italic")
    fig.text(0.75, -0.02, "Grid approximation\nFixed cell size = detail trade-off\nBest for continuous fields",
             ha="center", fontsize=9, color="#555555", style="italic")

    fig.suptitle("Same Landscape — Two Different Models", fontsize=15, fontweight="bold",
                 color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L01_vector_vs_raster.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_gis_workflow():
    """GIS workflow: Real World → Data → Analysis → Decision."""
    fig, ax = plt.subplots(figsize=(10, 2.5))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 2.5)
    ax.set_aspect("equal")
    ax.axis("off")

    steps = [
        (1.0, "Real World\nPhenomenon", "#8B4513"),
        (3.2, "Data\nCollection", TEAL),
        (5.4, "Spatial\nAnalysis", BLUE),
        (7.6, "Engineering\nDecision", RED),
    ]

    for x, label, color in steps:
        box = FancyBboxPatch((x - 0.7, 0.5), 1.8, 1.4, boxstyle="round,pad=0.15",
                             facecolor=color, edgecolor="white", linewidth=2, alpha=0.9)
        ax.add_patch(box)
        ax.text(x + 0.2, 1.2, label, ha="center", va="center", fontsize=11,
                fontweight="bold", color="white")

    for i in range(3):
        x_start = steps[i][0] + 1.15
        x_end = steps[i + 1][0] - 0.7
        ax.annotate("", xy=(x_end, 1.2), xytext=(x_start, 1.2),
                     arrowprops=dict(arrowstyle="->", color="#666666", lw=2.5))

    ax.text(5, 0.1, "Geographic Information System", ha="center", fontsize=10,
            color="#888888", style="italic")

    plt.savefig(os.path.join(FIG_DIR, "L01_gis_workflow.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_python_ecosystem():
    """Python geospatial ecosystem diagram."""
    fig, ax = plt.subplots(figsize=(9, 5))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 7)
    ax.axis("off")

    # Core libraries
    libs = [
        (5, 5.5, "GeoPandas", BLUE, 1.8, "Vector data\n(read, query, join, overlay)"),
        (2, 3.5, "Rioxarray", TEAL, 1.4, "Raster data\n(DEM, imagery)"),
        (5, 3.5, "Matplotlib", "#dc3545", 1.4, "Visualisation\n(maps, charts)"),
        (8, 3.5, "NumPy", "#28a745", 1.4, "Raster math\n(map algebra)"),
        (2, 1.5, "Shapely", "#6c757d", 1.2, "Geometry\noperations"),
        (5, 1.5, "Fiona /\npyogrio", "#6c757d", 1.2, "File I/O\n(read/write)"),
        (8, 1.5, "pyproj", "#6c757d", 1.2, "CRS\ntransforms"),
    ]

    for x, y, name, color, width, desc in libs:
        box = FancyBboxPatch((x - width / 2, y - 0.4), width, 0.8,
                             boxstyle="round,pad=0.1", facecolor=color, alpha=0.85,
                             edgecolor="white", linewidth=2)
        ax.add_patch(box)
        ax.text(x, y + 0.05, name, ha="center", va="center", fontsize=11,
                fontweight="bold", color="white")
        ax.text(x, y - 0.7, desc, ha="center", va="top", fontsize=8, color="#555555")

    # Arrows from core to sub-libraries
    for sx, sy in [(2, 1.5), (5, 1.5), (8, 1.5)]:
        ax.annotate("", xy=(5, 5.1), xytext=(sx, sy + 0.45),
                     arrowprops=dict(arrowstyle="->", color="#cccccc", lw=1, connectionstyle="arc3,rad=0.1"))

    ax.set_title("Python Geospatial Ecosystem for ENCN205", fontsize=14,
                 fontweight="bold", color=BLUE, pad=10)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L01_python_ecosystem.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_course_roadmap():
    """5-week course roadmap timeline."""
    fig, ax = plt.subplots(figsize=(10, 3.5))
    ax.set_xlim(-0.5, 5.5)
    ax.set_ylim(-1, 3)
    ax.axis("off")

    weeks = [
        ("Week 1", "GIS Foundations\n& Data Quality", "Lab 1:\nSpatial Data & CRS", BLUE),
        ("Week 2", "Data Models\n& Projections", "Lab 2:\nVector Analysis", TEAL),
        ("Week 3", "Spatial Relations\n& Vector Analysis", "Lab 3:\nRaster Analysis", "#28a745"),
        ("Week 4", "Cartography\n& Raster", "Lab 4:\nCartography", "#ffc107"),
        ("Week 5", "Hydrology\n& Risk/MCE", "Exam\nPreparation", RED),
    ]

    for i, (wk, topics, lab, color) in enumerate(weeks):
        box = FancyBboxPatch((i - 0.4, 0.6), 0.85, 1.8, boxstyle="round,pad=0.08",
                             facecolor=color, alpha=0.85, edgecolor="white", linewidth=2)
        ax.add_patch(box)
        ax.text(i + 0.03, 2.05, wk, ha="center", va="center", fontsize=10,
                fontweight="bold", color="white")
        ax.text(i + 0.03, 1.3, topics, ha="center", va="center", fontsize=7.5, color="white")
        ax.text(i + 0.03, -0.15, lab, ha="center", va="center", fontsize=8, color="#555555")
        if i < 4:
            ax.annotate("", xy=(i + 0.55, 1.5), xytext=(i + 0.5, 1.5),
                         arrowprops=dict(arrowstyle="->", color="#aaa", lw=2))

    ax.text(2.5, -0.85, "Weekly Sign-Off Quizzes (2.5% each = 10%)  |  Written Exam (40%)",
            ha="center", fontsize=9, color="#666666", fontweight="bold")

    ax.set_title("ENCN205 GIS Component — 5-Week Roadmap", fontsize=14,
                 fontweight="bold", color=BLUE, pad=10)
    plt.savefig(os.path.join(FIG_DIR, "L01_course_roadmap.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


print("Generating figures...")
fig_gis_layers()
print("  L01_gis_layers.png")
fig_vector_model()
print("  L01_vector_model.png")
fig_raster_model()
print("  L01_raster_model.png")
fig_vector_vs_raster()
print("  L01_vector_vs_raster.png")
fig_gis_workflow()
print("  L01_gis_workflow.png")
fig_python_ecosystem()
print("  L01_python_ecosystem.png")
fig_course_roadmap()
print("  L01_course_roadmap.png")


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
add_textbox(sl, 0.8, 3.5, 11.5, 1.0, "LECTURE 1", font_size=36, bold=True, color=WHITE)
add_textbox(sl, 0.8, 4.5, 11.5, 0.8, "Why Location Matters — Introduction to GIS",
            font_size=24, color=TEAL)
add_textbox(sl, 0.8, 6.2, 11.5, 0.5, "University of Canterbury  |  Te Whare Wānanga o Waitaha",
            font_size=14, color="#667788")
add_notes(sl,
    "Welcome to the GIS component of ENCN205.\n"
    "- 5 weeks of GIS, then we switch to statistics.\n"
    "- Practical, Python-based — builds on what you learned in ENCN204.\n"
    "- Everything is relevant to NZ civil engineering practice.")


# ── Slide 2: Opening question ───────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
# Add the transportation clusters visualization as a background image (right side)
_img_airports = os.path.join(GISC_IMG, "L4_p11_img01.png")
if os.path.exists(_img_airports):
    add_image(sl, _img_airports, 6.8, 0.8, width=6.0)
add_textbox(sl, 0.8, 0.4, 6.0, 0.6, "Think About It", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.2, 6.0, 1.5,
            "\"Where is it?\" is the most powerful question in engineering.",
            font_size=32, bold=True, color=BLUE, alignment=PP_ALIGN.LEFT)
tf = add_rich_textbox(sl, 0.8, 3.2, 6.0, 3.8)
add_para(tf, "Where should we build the new water intake?", font_size=18, color="#555555", bullet=True)
add_para(tf, "Which buildings will flood if the river rises 2 metres?", font_size=18, color="#555555", bullet=True)
add_para(tf, "Where are the weakest links in the pipe network?", font_size=18, color="#555555", bullet=True)
add_para(tf, "Which communities are most vulnerable to earthquake damage?", font_size=18, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "3,200 airports and 60,000 routes — spatial data reveals patterns invisible in spreadsheets.",
         font_size=16, bold=True, color=BLUE)
add_notes(sl,
    "ASK the class: what engineering decisions depend on WHERE something is?\n"
    "- Collect 3-4 examples before revealing the list.\n"
    "- Key point: location is implicit in almost every engineering problem.\n"
    "- These questions all need SPATIAL data — not just numbers in a spreadsheet.\n"
    "- The image on the right shows 3,200 airports and 60,000 flight routes visualised spatially.\n"
    "  Without a map, this is just a massive table of coordinates — with a map, clusters and\n"
    "  connectivity patterns become immediately obvious.")


# ── Slide 3: The First GIS Analysis ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "The First GIS Analysis", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.5, 5.5, 5.0)
add_para(tf, "London, 1854 — a cholera outbreak was killing hundreds.", font_size=18, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Dr John Snow plotted each death as a dot on a street map.", font_size=16, color="#555555", bullet=True)
add_para(tf, "The dots clustered around one location: the Broad Street pump.", font_size=16, color="#555555", bullet=True)
add_para(tf, "Snow convinced authorities to remove the pump handle.", font_size=16, color="#555555", bullet=True)
add_para(tf, "The epidemic subsided — spatial analysis saved lives.", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "A dot map solved a public health crisis 170 years ago — the same logic powers modern GIS.",
         font_size=17, bold=True, color=BLUE)
# John Snow cholera map image
_img_snow = os.path.join(GISC_IMG, "L4_p16_img01.png")
if os.path.exists(_img_snow):
    add_image(sl, _img_snow, 7.0, 1.2, width=5.5)
add_notes(sl,
    "John Snow's 1854 cholera map is widely considered the first GIS analysis.\n"
    "- He plotted cholera deaths as dots on a street map of Soho, London.\n"
    "- The spatial pattern pointed to the Broad Street water pump as the source.\n"
    "- He persuaded authorities to remove the pump handle; the outbreak subsided.\n"
    "- Key lesson: the data alone (a list of addresses) was not enough — the MAP revealed the pattern.\n"
    "- This is the fundamental idea of GIS: location reveals patterns invisible in tables.\n"
    "\n"
    "Canterbury connection (optional talking point):\n"
    "- After the 2010-2011 earthquakes, the same spatial logic was used at scale.\n"
    "- 100,000+ properties assessed for land damage using GIS.\n"
    "- Red/green zoning decisions affected entire suburbs.\n"
    "- GIS turned raw damage data into decisions for 400,000 people.")


# ── Slide 4: What is GIS? ──────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "What is GIS?", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 2.0)
add_para(tf, "A Geographic Information System (GIS) is a framework for:", font_size=20, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "Collecting spatial and attribute data", font_size=18, color="#555555", bullet=True)
add_para(tf, "Storing and managing geographic datasets", font_size=18, color="#555555", bullet=True)
add_para(tf, "Analysing spatial relationships and patterns", font_size=18, color="#555555", bullet=True)
add_para(tf, "Visualising results as maps and reports", font_size=18, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "It is both a tool (software) and a science (spatial thinking).", font_size=18, bold=True, color=BLUE)
add_notes(sl,
    "Keep definition practical — four verbs: collect, store, analyse, visualise.\n"
    "- GIS is a framework, not just software.\n"
    "- Tool = Python/QGIS/ArcGIS. Science = spatial reasoning.\n"
    "- We teach both: the tool (Python + GeoPandas) and the thinking.")


# ── Slide 5: GIS Layers (figure) ───────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.3, 11.5, 0.6, "GIS: Layers of Spatial Information", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L01_gis_layers.png"), 2.5, 1.0, width=8.5)
add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "Each layer represents a different aspect of the real world — GIS combines them to answer engineering questions.",
            font_size=14, color="#666666")
add_notes(sl,
    "Walk through the layers from bottom to top.\n"
    "- Terrain alone doesn't tell you about flood risk to buildings.\n"
    "- Buildings alone don't tell you which are near pipes.\n"
    "- The COMBINATION answers engineering questions.\n"
    "- This is the core idea: layers + spatial relationships = insight.")


# ── Slide 6: GIS Workflow (figure) ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.3, 11.5, 0.6, "The GIS Workflow", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L01_gis_workflow.png"), 1.5, 1.5, width=10)
tf = add_rich_textbox(sl, 0.8, 4.2, 11.5, 2.5)
add_para(tf, "Key principle: GIS connects real-world observations to engineering decisions.", font_size=18, bold=True, color=BLUE)
add_para(tf, "The quality of the decision depends on the quality of every step.", font_size=16, color="#555555")
add_para(tf, "This course teaches you to execute each step using Python.", font_size=16, color="#555555")
add_notes(sl,
    "This workflow is the structure of every lab and every exam question.\n"
    "- Real world → Data → Analysis → Decision.\n"
    "- The weakest link determines the quality of the final decision.\n"
    "- Foreshadows Lecture 2: data quality = decision quality.")


# ── Slide 7: Vector Data Model (figure) ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Vector Data Model", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L01_vector_model.png"), 1.5, 1.0, width=10)
tf = add_rich_textbox(sl, 0.8, 5.0, 11.5, 2.0)
add_para(tf, "Represents discrete features with exact geometry + attributes", font_size=16, color=DARK)
add_para(tf, "Each feature = a row in a table with a geometry column (GeoDataFrame)", font_size=16, color="#555555")
add_notes(sl,
    "Three geometry types: points, lines, polygons.\n"
    "- Each feature = geometry + attributes (like a spreadsheet row with a shape).\n"
    "- In Python: GeoDataFrame = pandas DataFrame + geometry column.\n"
    "- Students will use all three types: boreholes (points), pipes (lines), buildings (polygons).")


# ── Slide 8: Raster Data Model (figure) ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Raster Data Model", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L01_raster_model.png"), 1.5, 1.0, width=10)
tf = add_rich_textbox(sl, 0.8, 5.0, 11.5, 2.0)
add_para(tf, "Represents continuous fields as a grid of cells (pixels), each with a value", font_size=16, color=DARK)
add_para(tf, "Resolution = cell size — determines detail vs. file size trade-off", font_size=16, color="#555555")
add_notes(sl,
    "Grid of cells, each storing one numeric value.\n"
    "- DEMs are the classic example — students use them in Lab 3.\n"
    "- Resolution trade-off: finer grid = more detail but bigger files.\n"
    "- Point out the numbers in the DEM figure — each cell = one elevation value.\n"
    "- Land use raster: each cell is a category code, not a measurement.")


# ── Slide 9: Vector vs Raster (figure) ─────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Vector vs Raster — Same World, Two Models",
            font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L01_vector_vs_raster.png"), 1.2, 1.0, width=10.5)
tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.5)
add_para(tf, "Choosing the right model depends on: what you're mapping + what analysis you need", font_size=16, bold=True, color=BLUE)
add_notes(sl,
    "Same landscape, two representations — neither is 'better'.\n"
    "- ASK: 'To calculate exact area of a park — vector or raster?' (Vector)\n"
    "- ASK: 'To model rainfall flowing downhill?' (Raster)\n"
    "- Raster loses boundary precision but gains continuous coverage.\n"
    "- Vector is exact but can't represent continuous fields efficiently.")


# ── Slide 10: When to use which ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Choosing Vector or Raster", font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.0)
add_para(tf, "Use Vector when:", font_size=20, bold=True, color=TEAL)
add_para(tf, "Features have clear boundaries", font_size=16, color="#555555", bullet=True)
add_para(tf, "You need exact geometry (lengths, areas)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Data is sparse (not every location has a value)", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Examples: buildings, pipes, roads, parcels, zone boundaries", font_size=15, color="#888888")

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.0)
add_para(tf2, "Use Raster when:", font_size=20, bold=True, color=RED)
add_para(tf2, "The phenomenon varies continuously", font_size=16, color="#555555", bullet=True)
add_para(tf2, "You need cell-based maths (map algebra)", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Data comes from remote sensing or models", font_size=16, color="#555555", bullet=True)
add_para(tf2, "", font_size=8)
add_para(tf2, "Examples: elevation (DEM), temperature, rainfall, satellite imagery", font_size=15, color="#888888")
add_notes(sl,
    "Decision guide — in practice, most projects use BOTH.\n"
    "- Lab 2 (coastal exposure) is a vector project.\n"
    "- Lab 3 (flood modelling) is a raster project.\n"
    "- Real engineering combines them: raster terrain + vector buildings = exposure analysis.")


# ── Slide 11: DEMO slide ───────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0, "LIVE DEMO", font_size=44, bold=True, color=WHITE,
            alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 3.5, 11.5, 0.8, "L01_LayerToggle.html",
            font_size=24, color=TEAL, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 4.8, 11.5, 1.2,
            "Toggle spatial layers on/off to see how combining data reveals\n"
            "engineering insights that no single dataset can provide.",
            font_size=18, color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "DEMO TIME — open L01_LayerToggle.html in the browser.\n"
    "- Toggle each layer on/off, one at a time.\n"
    "- 'With only boreholes, you see points. Add the flood zone — now you see which are at risk.'\n"
    "- 'Add buildings — now you can count exposed structures. That's the power of layers.'\n"
    "- Let students try it on their laptops if time allows (~10 min).")


# ── Slide 12: NZ Data Sources ──────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Data Sources for NZ Engineering", font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "National datasets:", font_size=18, bold=True, color=BLUE)
add_para(tf, "LINZ Data Service — parcels, topo, imagery", font_size=15, color="#555555", bullet=True)
add_para(tf, "Stats NZ — census, deprivation index", font_size=15, color="#555555", bullet=True)
add_para(tf, "GNS Science — earthquake, landslide hazards", font_size=15, color="#555555", bullet=True)
add_para(tf, "NIWA — climate, hydrology, flood models", font_size=15, color="#555555", bullet=True)
add_para(tf, "OpenStreetMap — roads, buildings, amenities", font_size=15, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "Canterbury-specific:", font_size=18, bold=True, color=BLUE)
add_para(tf2, "Canterbury Maps — regional council portal", font_size=15, color="#555555", bullet=True)
add_para(tf2, "CCC Open Data — Christchurch city assets", font_size=15, color="#555555", bullet=True)
add_para(tf2, "ECan — groundwater, land use, consents", font_size=15, color="#555555", bullet=True)
add_para(tf2, "Canterbury Geotechnical Database", font_size=15, color="#555555", bullet=True)
add_para(tf2, "", font_size=10)
add_para(tf2, "All freely available — no licenses needed for this course.", font_size=15, bold=True, color=TEAL)
add_notes(sl,
    "Quick overview — students don't need to memorise these.\n"
    "- LINZ and Stats NZ are the most important for labs.\n"
    "- Canterbury Maps and CCC Open Data for local projects.\n"
    "- Lab data is pre-downloaded, but knowing the sources matters for future work.\n"
    "- All free and open — no license barriers for students or employers.")


# ── Slide 13: Python Ecosystem (figure) ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "The Python Geospatial Ecosystem", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L01_python_ecosystem.png"), 2.0, 1.0, width=9)
add_textbox(sl, 0.8, 6.3, 11.5, 0.5,
            "All open-source, all free — the same tools used by professional engineers and researchers.",
            font_size=14, color="#666666")
add_notes(sl,
    "Walk through the diagram top-down.\n"
    "- GeoPandas is the hub — wraps Shapely (geometry), Fiona (I/O), pyproj (CRS).\n"
    "- Rioxarray handles rasters (DEMs, imagery).\n"
    "- Matplotlib for all visualisation.\n"
    "- NumPy for raster math (map algebra).\n"
    "- Students won't install anything — lab machines are pre-configured.")


# ── Slide 14: Why Python ───────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Why Python for Geospatial Engineering?", font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.0)
add_para(tf, "Reproducible — scripts document every step, unlike clicking through GIS menus", font_size=18, color="#555555", bullet=True)
add_para(tf, "Scalable — process 1 file or 10,000 with the same code", font_size=18, color="#555555", bullet=True)
add_para(tf, "Integrates with statistics — same language for spatial + statistical analysis", font_size=18, color="#555555", bullet=True)
add_para(tf, "Industry standard — used at BECA, Tonkin + Taylor, AECOM, councils", font_size=18, color="#555555", bullet=True)
add_para(tf, "Free — no ArcGIS license fees", font_size=18, color="#555555", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "You already know Python from ENCN204 — now we add the spatial dimension.", font_size=18, bold=True, color=BLUE)
add_notes(sl,
    "Addresses the 'why not just use ArcGIS/QGIS?' question.\n"
    "- Key argument: reproducibility — a script IS documentation.\n"
    "- Industry: BECA, Tonkin+Taylor, AECOM all use Python alongside desktop GIS.\n"
    "- Students already know Python from ENCN204 — we're adding capability, not starting over.\n"
    "- No license fees — ArcGIS costs $5k+/year per seat.")


# ── Slide 15: Course Roadmap (figure) ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Course Roadmap", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L01_course_roadmap.png"), 1.5, 1.0, width=10)
tf = add_rich_textbox(sl, 0.8, 5.2, 11.5, 2.0)
add_para(tf, "5 weeks  •  10 lectures  •  4 labs  •  5 quizzes  •  1 written exam", font_size=18, bold=True, color=BLUE)
add_para(tf, "Each week: 2 lectures + 1 lab + sign-off quiz  |  Week 5: revision + exam", font_size=16, color="#555555")
add_notes(sl,
    "Orient students in the 5-week structure.\n"
    "- Each week builds on the previous one.\n"
    "- Week 5 has no new lab — it's exam prep with the study tool.\n"
    "- GIS = 50% of ENCN205, statistics = the other 50%.")


# ── Slide 16: Assessment ───────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Assessment", font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.0)
add_para(tf, "Weekly Sign-Off Quizzes — 10%", font_size=22, bold=True, color=TEAL)
add_para(tf, "10 MCQ per week, pass mark 8/10, unlimited retries", font_size=16, color="#555555", bullet=True)
add_para(tf, "Covers that week's lectures and lab", font_size=16, color="#555555", bullet=True)
add_para(tf, "Download a sign-off PNG and upload to Learn", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "Written Exam — 40%", font_size=22, bold=True, color=RED)
add_para(tf, "1.5 hours, 5 questions (one per week), pen and paper", font_size=16, color="#555555", bullet=True)
add_para(tf, "Each question: (a) 5 marks, (b) 3 marks, (c) 2 marks = 10 per question", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "Study tool available — 347 practice MCQs with instant feedback", font_size=16, bold=True, color=BLUE)
add_notes(sl,
    "Be clear about quiz format: unlimited retries — purpose is LEARNING, not gatekeeping.\n"
    "- Quizzes: 10 MCQ, pass 8/10, covers that week's lectures + lab.\n"
    "- Written exam: 5 questions, one per week, pen and paper.\n"
    "- Study tool: 347 MCQs with instant feedback — best exam prep available.\n"
    "- Emphasise: if you do the quizzes and study tool, the exam has no surprises.")


# ── Slide 17: What you will be able to do ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "By the End of This Course, You Will Be Able To:",
            font_size=26, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Load, transform, and query spatial data in Python", font_size=18, color="#555555", bullet=True)
add_para(tf, "Choose and apply appropriate CRS for NZ engineering", font_size=18, color="#555555", bullet=True)
add_para(tf, "Perform vector analysis: buffers, spatial joins, overlays", font_size=18, color="#555555", bullet=True)
add_para(tf, "Perform raster analysis: terrain, flood modelling, map algebra", font_size=18, color="#555555", bullet=True)
add_para(tf, "Design clear, professional maps following cartographic principles", font_size=18, color="#555555", bullet=True)
add_para(tf, "Delineate catchments and model hydrological processes", font_size=18, color="#555555", bullet=True)
add_para(tf, "Conduct multi-criteria site evaluation for engineering decisions", font_size=18, color="#555555", bullet=True)
add_notes(sl,
    "Read through quickly — this is the 'contract' of what they'll learn.\n"
    "- Students often photograph this slide.\n"
    "- Each outcome maps to a specific week and exam question.\n"
    "- Reassure: we build up to these step by step — nobody needs to know this now.")


# ── Slide 18: Key Concepts ────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "KEY CONCEPTS", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Today's Takeaways", font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 4.5)
add_para(tf, "1.  GIS is the framework that connects spatial data to engineering decisions", font_size=20, color=DARK)
add_para(tf, "2.  Vector = discrete features (points, lines, polygons) with attributes", font_size=20, color=DARK)
add_para(tf, "3.  Raster = continuous grids of cell values (elevation, rainfall, land use)", font_size=20, color=DARK)
add_para(tf, "4.  Choosing the right data model depends on what you're mapping", font_size=20, color=DARK)
add_para(tf, "5.  Python's geospatial ecosystem (GeoPandas + friends) gives you reproducible, scalable GIS", font_size=20, color=DARK)
add_notes(sl,
    "Recap the five takeaways. Ask if any are unclear.\n"
    "- These five points map directly to exam Q1 sub-parts.\n"
    "- 1 & 2 & 3 are the most important for this week.\n"
    "- Point 5 will become concrete in Lab 1.")


# ── Slide 19: Discussion ──────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Discussion", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.5, 11.5, 1.5,
            "Think of an engineering project you've seen or worked on.\n"
            "What spatial data would you need? Vector, raster, or both?",
            font_size=24, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 4.0, 11.5, 3.0)
add_para(tf, "Examples to consider:", font_size=18, color="#555555")
add_para(tf, "Designing a new subdivision — what layers do you need?", font_size=16, color="#888888", bullet=True)
add_para(tf, "Assessing flood risk for a bridge — vector, raster, or both?", font_size=16, color="#888888", bullet=True)
add_para(tf, "Planning a cycle path network across the city", font_size=16, color="#888888", bullet=True)
add_notes(sl,
    "2-3 minutes, pairs or small groups.\n"
    "- If time is short, ask one student for their example and discuss briefly.\n"
    "- Good answers: subdivision design needs parcels + terrain + hazard zones (both models).\n"
    "- Bridge flood risk: raster DEM for flow + vector for the bridge location.\n"
    "- Cycle paths: vector network + raster terrain for slope.")


# ── Slide 20: Next week ───────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.5, 11.5, 1.0, "Next Up", font_size=20, color="#aabbc8",
            alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 2.5, 11.5, 1.0, "Lecture 2: Data Quality, Ethics & Professional Practice",
            font_size=28, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 4.0, 11.5, 1.0,
            "Lab 1: Spatial Data & Coordinate Reference Systems in Python",
            font_size=20, color=TEAL, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 5.5, 11.5, 0.5,
            "Weekly Quiz 1 opens after Lab 1",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Preview: Lecture 2 covers data quality — 'garbage in, garbage out' for GIS.\n"
    "- Lab 1 is their first hands-on with GeoPandas — loading data, checking CRS.\n"
    "- Quiz 1 opens after Lab 1 — remind them it's unlimited retries.\n"
    "- Encourage: try the study tool before the quiz for extra practice.")


# Save
pptx_path = os.path.join("Lectures", "Lecture01_WhyLocationMatters.pptx")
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

h = doc.add_heading("Lecture 1 — Why Location Matters", level=1)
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
    ("Demo", "L01_LayerToggle.html"),
    ("Week", "1 of 5"),
    ("Prerequisite", "None — first GIS lecture. Students have Python from ENCN204."),
]
for label, value in meta:
    p = doc.add_paragraph()
    run = p.add_run(f"{label}: ")
    run.bold = True
    p.add_run(value)

doc.add_paragraph("")

notes = [
    ("Slide 1: Title",
     "Welcome students. This is the GIS component of ENCN205 — 5 weeks, then we switch to statistics. "
     "Set expectations: practical, Python-based, relevant to NZ civil engineering."),

    ("Slide 2: Opening question",
     "Start interactive. Ask: 'What engineering decisions depend on WHERE something is?' "
     "Collect 3-4 examples from the class. The point: location is implicit in almost every engineering problem, "
     "but we rarely think about it explicitly. The image on the right shows 3,200 airports and 60,000 flight "
     "routes visualised spatially — without a map, this is just a massive table of coordinates; with a map, "
     "clusters and connectivity patterns become immediately obvious."),

    ("Slide 3: The First GIS Analysis — John Snow",
     "John Snow's 1854 cholera map is widely considered the first GIS analysis. He plotted cholera deaths "
     "as dots on a street map of Soho, London, and the spatial pattern pointed to the Broad Street water pump. "
     "Key lesson: the data alone (a list of addresses) was not enough — the MAP revealed the pattern. "
     "Optional Canterbury connection: after the 2010-2011 earthquakes, the same spatial logic was used at scale — "
     "100,000+ properties assessed using GIS, red/green zoning decisions affecting entire suburbs."),

    ("Slide 4: What is GIS?",
     "Keep the definition practical: it's a framework, not just software. Emphasise the four verbs: "
     "collect, store, analyse, visualise. Make the 'tool vs science' distinction briefly — "
     "we teach both the tool (Python) and the thinking (spatial reasoning)."),

    ("Slide 5: GIS Layers",
     "Walk through the figure — each layer is a different dataset. The power is in combining them. "
     "Example: 'Terrain alone tells you nothing about flood risk to buildings — you need both.'"),

    ("Slide 6: GIS Workflow",
     "Emphasise this is the structure of every lab and every exam question. "
     "Real world → Data → Analysis → Decision. Mention: the weakest link determines the quality "
     "of the final decision (foreshadows Lecture 2 on data quality)."),

    ("Slide 7: Vector Data Model",
     "Points = locations, lines = connections, polygons = areas. "
     "Each feature has geometry + attributes (like a spreadsheet row with a shape). "
     "Use the building/pipe/parcel examples — these are what students will work with in Lab 2."),

    ("Slide 8: Raster Data Model",
     "Grid of cells, each with a numeric value. Show how resolution affects detail. "
     "Mention: DEMs are the classic raster — students will use them in Lab 3 (flood modelling). "
     "Note the number overlay on the DEM figure — each cell stores one value."),

    ("Slide 9: Vector vs Raster",
     "Key comparison slide. Same landscape, two models, different strengths. "
     "Ask class: 'If I want to calculate the exact area of a park, which model?' (Vector) "
     "'If I want to model how rainfall flows downhill?' (Raster)"),

    ("Slide 10: Choosing Vector or Raster",
     "Decision guide. In practice, most projects use BOTH — vector for infrastructure features, "
     "raster for terrain/environmental data. The coastal exposure lab (Lab 2) is a vector project; "
     "the flood modelling lab (Lab 3) is raster."),

    ("Slide 11: LIVE DEMO",
     "Open L01_LayerToggle.html in the browser. Toggle each layer on/off. "
     "Key teaching moment: 'With only boreholes, you see points. Add the flood zone, and suddenly "
     "you can see which boreholes are in the risk area. Add buildings, and you can count how many "
     "structures are exposed. That's the power of layers.' Let students play with it on their laptops if time allows."),

    ("Slide 12: NZ Data Sources",
     "Quick overview — students don't need to memorise these, but should know data is freely available. "
     "LINZ and Stats NZ are the most important for labs. Canterbury Maps and CCC Open Data "
     "for local projects. Mention: lab data is pre-downloaded, but knowing the sources matters "
     "for future work and the exam."),

    ("Slide 13: Python Ecosystem",
     "Walk through the diagram top-down. GeoPandas is the hub — it wraps Shapely (geometry), "
     "Fiona (file I/O), and pyproj (CRS). Rioxarray handles rasters. Matplotlib for visualisation. "
     "Students won't need to install anything — lab machines are pre-configured."),

    ("Slide 14: Why Python",
     "This slide addresses the 'why not just use ArcGIS/QGIS?' question. Key argument: reproducibility. "
     "A script is documentation. Also: they already know Python, so we're adding capability, "
     "not starting from scratch. Industry relevance: most consultancies now use Python alongside QGIS/ArcGIS."),

    ("Slide 15: Course Roadmap",
     "Orient students in the 5-week structure. Each week builds on the previous one. "
     "Week 5 has no lab — it's exam prep with the study tool. "
     "Point out: the course is 50% of ENCN205, the other 50% is statistics."),

    ("Slide 16: Assessment",
     "Be clear about the quiz format: unlimited retries, so the purpose is LEARNING not gatekeeping. "
     "Emphasise the study tool: 347 MCQs with instant feedback — the best exam prep. "
     "Written exam: 5 questions, one per week, so everything is relevant."),

    ("Slide 17: Learning outcomes",
     "Read through quickly — this is the 'contract' of what they'll be able to do. "
     "Students often photograph this slide."),

    ("Slide 18: Key Concepts",
     "Recap the five takeaways. Ask if any are unclear. "
     "These map to what could appear as exam question 1 sub-parts."),

    ("Slide 19: Discussion",
     "Open discussion: 2-3 minutes, pairs or small groups. "
     "If time is short, just ask one student for their example and briefly discuss as a class."),

    ("Slide 20: Next week",
     "Preview: Lecture 2 dives into data quality — 'garbage in, garbage out' for GIS. "
     "Lab 1 is their first hands-on with GeoPandas. "
     "Quiz 1 opens after Lab 1 — remind them it's unlimited retries."),
]

for slide_title, note in notes:
    h = doc.add_heading(slide_title, level=2)
    for run in h.runs:
        run.font.color.rgb = DocRGB(15, 52, 96)
        run.font.size = DocPt(13)
    doc.add_paragraph(note)
    doc.add_paragraph("")

notes_path = os.path.join("Lectures", "notes", "Lecture01_Notes.docx")
doc.save(notes_path)
print(f"Saved: {notes_path}")
print("\nDone! Lecture 01 complete.")
