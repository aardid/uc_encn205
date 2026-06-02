"""
Build Lecture 4: Automated Map Production

Generates:
  - Figures as PNG in slides/figures/L4_*.png
  - PowerPoint: slides/L4_Automated_Map_Production.pptx (20 slides)

Target: 20 slides, ~35 min lecture + 10 min discussion + 5 min assignment brief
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

def fig_template_concept():
    """Diagram showing a map template function that takes parameters and produces
    consistent output maps."""
    fig, ax = plt.subplots(figsize=(12, 5))
    ax.set_xlim(-1, 15)
    ax.set_ylim(-1, 7)
    ax.axis("off")

    # ── Central function box ──
    func_box = FancyBboxPatch((5, 2), 4.5, 3, boxstyle="round,pad=0.3",
                               facecolor=TEAL, edgecolor=BLUE, linewidth=2.5,
                               alpha=0.9)
    ax.add_patch(func_box)
    ax.text(7.25, 4.3, "make_map()", fontsize=16, fontweight="bold",
            color=WHITE, ha="center", fontfamily="monospace")
    ax.text(7.25, 3.3, "Template Function", fontsize=12, color=WHITE,
            ha="center", style="italic")

    # ── Input parameters (left side) ──
    params = [
        ("region", "#e8f0fe", 5.8),
        ("variable", "#d4edda", 4.5),
        ("colormap", "#f8d7da", 3.2),
        ("dpi", "#fff3cd", 1.9),
    ]
    for label, color, y_pos in params:
        param_box = FancyBboxPatch((0.5, y_pos - 0.4), 3.0, 0.8,
                                    boxstyle="round,pad=0.15",
                                    facecolor=color, edgecolor="#888888",
                                    linewidth=1.5)
        ax.add_patch(param_box)
        ax.text(2.0, y_pos, label, fontsize=12, fontweight="bold",
                color=DARK, ha="center", va="center", fontfamily="monospace")
        # Arrow from param to function
        ax.annotate("", xy=(5.0, 3.5), xytext=(3.5, y_pos),
                    arrowprops=dict(arrowstyle="->, head_width=0.15",
                                   color="#888888", lw=1.5,
                                   connectionstyle="arc3,rad=0.1"))

    ax.text(2.0, 6.3, "INPUT PARAMETERS", fontsize=11, fontweight="bold",
            color=BLUE, ha="center")

    # ── Output maps (right side) ──
    output_colors = ["#e74c3c", "#f39c12", "#27ae60"]
    output_labels = ["Kaikoura.png", "Selwyn.png", "Timaru.png"]
    for i, (color, label) in enumerate(zip(output_colors, output_labels)):
        y_base = 1.5 + i * 1.7
        # Small map rectangle
        map_rect = FancyBboxPatch((11.0, y_base), 2.5, 1.3,
                                   boxstyle="round,pad=0.1",
                                   facecolor=WHITE, edgecolor=BLUE,
                                   linewidth=1.5)
        ax.add_patch(map_rect)
        # Colored fill to simulate choropleth
        inner = FancyBboxPatch((11.15, y_base + 0.15), 2.2, 0.7,
                                boxstyle="round,pad=0.05",
                                facecolor=color, edgecolor="none", alpha=0.3)
        ax.add_patch(inner)
        ax.text(12.25, y_base + 1.0, label, fontsize=9, color=DARK,
                ha="center", fontfamily="monospace")

    ax.text(12.25, 6.3, "CONSISTENT OUTPUT", fontsize=11, fontweight="bold",
            color=BLUE, ha="center")

    # Arrows from function to outputs
    for i in range(3):
        y_target = 2.15 + i * 1.7
        ax.annotate("", xy=(11.0, y_target), xytext=(9.5, 3.5),
                    arrowprops=dict(arrowstyle="->, head_width=0.15",
                                   color=TEAL, lw=2,
                                   connectionstyle="arc3,rad=-0.1"))

    ax.text(7.25, 0.3, "Same styling, layout, and branding every time",
            fontsize=12, color="#555555", ha="center", style="italic")

    fig.suptitle("Map Template Concept — One Function, Many Maps",
                 fontsize=16, fontweight="bold", color=BLUE, y=0.98)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L4_template_concept.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_batch_workflow():
    """Flowchart: Data -> Filter by region -> Apply template -> Export ->
    repeat for all regions -> Combine into report."""
    fig, ax = plt.subplots(figsize=(14, 4.5))
    ax.set_xlim(-0.5, 16)
    ax.set_ylim(-0.5, 5)
    ax.axis("off")

    steps = [
        ("Load\nData", 0.5, BLUE, WHITE),
        ("List\nRegions", 3.0, BLUE, WHITE),
        ("Loop:\nFilter", 5.5, TEAL, WHITE),
        ("Apply\nTemplate", 8.0, TEAL, WHITE),
        ("Export\nPNG/PDF", 10.5, TEAL, WHITE),
        ("Combine\ninto Report", 13.5, RED, WHITE),
    ]

    for label, x, bg_color, text_color in steps:
        box = FancyBboxPatch((x, 1.5), 2.0, 2.0, boxstyle="round,pad=0.2",
                              facecolor=bg_color, edgecolor="#333333",
                              linewidth=1.5, alpha=0.9)
        ax.add_patch(box)
        ax.text(x + 1.0, 2.5, label, fontsize=12, fontweight="bold",
                color=text_color, ha="center", va="center")

    # Arrows between steps
    arrow_xs = [(2.5, 3.0), (5.0, 5.5), (7.5, 8.0), (10.0, 10.5), (12.5, 13.5)]
    for x_from, x_to in arrow_xs:
        ax.annotate("", xy=(x_to, 2.5), xytext=(x_from, 2.5),
                    arrowprops=dict(arrowstyle="->, head_width=0.2",
                                   color="#333333", lw=2))

    # Loop arrow (back from Export to Filter)
    ax.annotate("", xy=(5.5, 3.8), xytext=(12.5, 3.8),
                arrowprops=dict(arrowstyle="->, head_width=0.15",
                                color=RED, lw=2, linestyle="--",
                                connectionstyle="arc3,rad=-0.4"))
    ax.text(9.0, 4.6, "Repeat for each region", fontsize=11,
            fontweight="bold", color=RED, ha="center", style="italic")

    # Bottom annotation
    ax.text(8.0, 0.5, "for district in districts:  make_map(gdf, district, var)",
            fontsize=12, color="#555555", ha="center", fontfamily="monospace",
            bbox=dict(boxstyle="round,pad=0.3", facecolor=LIGHT,
                      edgecolor="#cccccc"))

    fig.suptitle("Batch Map Generation Workflow", fontsize=16,
                 fontweight="bold", color=BLUE, y=0.98)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L4_batch_workflow.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_atlas_grid():
    """3x3 grid showing 9 small maps of different Canterbury districts with
    consistent styling using synthetic coloured rectangles."""
    fig, axes = plt.subplots(3, 3, figsize=(10, 10))

    districts = [
        "Kaikoura", "Hurunui", "Waimakariri",
        "Christchurch City", "Selwyn", "Ashburton",
        "Timaru", "Waimate", "Mackenzie"
    ]

    np.random.seed(42)
    cmap = plt.cm.YlOrRd

    for idx, (ax, name) in enumerate(zip(axes.flat, districts)):
        ax.set_xlim(0, 10)
        ax.set_ylim(0, 10)
        ax.set_aspect("equal")

        # Create synthetic district shape (irregular polygon)
        n_pts = 8
        angles = np.sort(np.random.uniform(0, 2 * np.pi, n_pts))
        radii = np.random.uniform(2.5, 4.5, n_pts)
        xs = 5 + radii * np.cos(angles)
        ys = 5 + radii * np.sin(angles)
        # Close polygon
        xs = np.append(xs, xs[0])
        ys = np.append(ys, ys[0])

        # Grey background for neighbours
        bg_angles = np.sort(np.random.uniform(0, 2 * np.pi, 6))
        bg_r = np.random.uniform(1.5, 3.0, 6)
        for offset_x, offset_y in [(1, 8), (8, 8), (1, 2), (8, 2)]:
            bx = offset_x + bg_r * np.cos(bg_angles) * 0.5
            by = offset_y + bg_r * np.sin(bg_angles) * 0.5
            ax.fill(bx, by, color="#dddddd", edgecolor="#aaaaaa", linewidth=0.5)

        # Focus district with choropleth color
        color_val = np.random.uniform(0.2, 0.9)
        ax.fill(xs, ys, color=cmap(color_val), edgecolor=BLUE, linewidth=1.5)

        ax.set_title(name, fontsize=10, fontweight="bold", color=BLUE, pad=4)
        ax.set_xticks([])
        ax.set_yticks([])
        for spine in ax.spines.values():
            spine.set_edgecolor("#cccccc")
            spine.set_linewidth(0.5)

    fig.suptitle("Canterbury District Atlas — One Map per District",
                 fontsize=16, fontweight="bold", color=BLUE, y=1.01)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L4_atlas_grid.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_format_comparison():
    """Side-by-side comparison of PNG, SVG, and PDF with annotations."""
    fig, axes = plt.subplots(1, 3, figsize=(14, 5))

    formats_info = [
        ("PNG (Raster)", "#ff6b6b", "Pixels\n72-300 DPI\nLarger files\nWeb-friendly",
         "Best for: web, presentations"),
        ("SVG (Vector)", "#51cf66", "Scalable paths\nInfinite zoom\nSmall files\nEditable",
         "Best for: web, editing"),
        ("PDF (Vector)", "#339af0", "Print-ready\nFont embedding\nCMYK support\nMulti-page",
         "Best for: journals, reports"),
    ]

    for ax, (fmt_name, color, details, best_for) in zip(axes, formats_info):
        ax.set_xlim(0, 10)
        ax.set_ylim(0, 10)
        ax.axis("off")

        # Format card
        card = FancyBboxPatch((0.5, 0.5), 9, 9, boxstyle="round,pad=0.3",
                               facecolor=WHITE, edgecolor=color, linewidth=3)
        ax.add_patch(card)

        # Format name header
        header = FancyBboxPatch((1.0, 7.5), 8, 1.5, boxstyle="round,pad=0.2",
                                 facecolor=color, edgecolor="none", alpha=0.2)
        ax.add_patch(header)
        ax.text(5, 8.25, fmt_name, fontsize=14, fontweight="bold",
                color=DARK, ha="center", va="center")

        # Synthetic map preview
        np.random.seed(42)
        preview_box = FancyBboxPatch((2, 4.0), 6, 3.0, boxstyle="round,pad=0.1",
                                      facecolor="#f0f0f0", edgecolor="#999999",
                                      linewidth=1)
        ax.add_patch(preview_box)
        # Add some colored rectangles as "map content"
        for _ in range(5):
            rx = np.random.uniform(2.3, 6.5)
            ry = np.random.uniform(4.3, 6.2)
            rw = np.random.uniform(0.5, 1.5)
            rh = np.random.uniform(0.3, 0.8)
            rc = plt.cm.YlOrRd(np.random.uniform(0.2, 0.9))
            rect = plt.Rectangle((rx, ry), rw, rh, facecolor=rc,
                                  edgecolor="#666666", linewidth=0.5)
            ax.add_patch(rect)

        # Details text
        ax.text(5, 3.2, details, fontsize=10, color="#555555",
                ha="center", va="center", linespacing=1.5)

        # Best for
        ax.text(5, 1.3, best_for, fontsize=11, fontweight="bold",
                color=color, ha="center", va="center",
                bbox=dict(boxstyle="round,pad=0.3", facecolor=color,
                          edgecolor="none", alpha=0.1))

    fig.suptitle("Export Format Comparison", fontsize=16, fontweight="bold",
                 color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L4_format_comparison.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_dpi_comparison():
    """Same map at 72 DPI vs 150 DPI vs 300 DPI showing quality difference
    using synthetic blurred vs sharp rectangles."""
    fig, axes = plt.subplots(1, 3, figsize=(14, 5))

    dpis = [72, 150, 300]
    blur_levels = [3.0, 1.0, 0.0]  # More blur = lower DPI simulation

    for ax, dpi_val, blur in zip(axes, dpis, blur_levels):
        ax.set_xlim(0, 10)
        ax.set_ylim(0, 10)
        ax.set_aspect("equal")

        np.random.seed(42)

        # Simulate rasterisation quality with different edge sharpness
        # Create a grid of colored cells
        n_cells = 8
        for i in range(n_cells):
            for j in range(n_cells):
                val = np.random.uniform(0.1, 0.9)
                color = plt.cm.YlOrRd(val)

                if blur > 0:
                    # Add "noise" around edges to simulate low-DPI pixelation
                    offset = np.random.uniform(-blur * 0.05, blur * 0.05)
                    x0 = i * 1.2 + 0.2 + offset
                    y0 = j * 1.2 + 0.2 + offset
                    w = 1.1 + np.random.uniform(-blur * 0.03, blur * 0.03)
                    h = 1.1 + np.random.uniform(-blur * 0.03, blur * 0.03)
                    alpha_val = max(0.5, 1.0 - blur * 0.15)
                else:
                    x0 = i * 1.2 + 0.2
                    y0 = j * 1.2 + 0.2
                    w = 1.1
                    h = 1.1
                    alpha_val = 1.0

                rect = plt.Rectangle((x0, y0), w, h, facecolor=color,
                                      edgecolor="#666666",
                                      linewidth=max(0.3, 1.5 - blur * 0.4),
                                      alpha=alpha_val)
                ax.add_patch(rect)

        # Add text label that gets blurry
        label_alpha = max(0.4, 1.0 - blur * 0.2)
        ax.text(5, -0.5, f"{dpi_val} DPI", fontsize=16, fontweight="bold",
                color=BLUE, ha="center", alpha=label_alpha)

        # Quality indicator
        quality = {72: "Screen only", 150: "Presentations", 300: "Publication"}
        quality_color = {72: RED, 150: "#f39c12", 300: "#27ae60"}
        ax.text(5, -1.3, quality[dpi_val], fontsize=12, fontweight="bold",
                color=quality_color[dpi_val], ha="center")

        ax.set_xticks([])
        ax.set_yticks([])
        for spine in ax.spines.values():
            spine.set_visible(False)

    fig.suptitle("DPI Comparison — Resolution Matters for Print",
                 fontsize=16, fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L4_dpi_comparison.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


# ── Generate all figures ──
print("Generating figures...")
fig_template_concept()
print("  L4_template_concept.png")
fig_batch_workflow()
print("  L4_batch_workflow.png")
fig_atlas_grid()
print("  L4_atlas_grid.png")
fig_format_comparison()
print("  L4_format_comparison.png")
fig_dpi_comparison()
print("  L4_dpi_comparison.png")
print("All figures generated.\n")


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
                bold=False, color="#1a1a2e", alignment=PP_ALIGN.LEFT,
                font_name="Calibri"):
    """Add a text box."""
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top),
                                      Inches(width), Inches(height))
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
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top),
                                      Inches(width), Inches(height))
    tf = txBox.text_frame
    tf.word_wrap = True
    return tf


def add_para(tf, text, font_size=18, bold=False, color="#1a1a2e",
             bullet=False, space_after=6, font_name="Calibri",
             italic=False):
    """Add paragraph to existing text_frame."""
    if tf.paragraphs[0].text == "" and len(tf.paragraphs) == 1:
        p = tf.paragraphs[0]
    else:
        p = tf.add_paragraph()
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.italic = italic
    p.font.color.rgb = RGBColor.from_string(color.lstrip("#"))
    p.font.name = font_name
    p.space_after = Pt(space_after)
    if bullet:
        p.level = 0
    return p


def add_code_para(tf, text, font_size=14, color="#1a1a2e", space_after=2):
    """Add a monospaced code paragraph."""
    return add_para(tf, text, font_size=font_size, color=color,
                    space_after=space_after, font_name="Consolas")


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


# ── Slide 1: Title ─────────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.0, 11.5, 1.2, "Advanced GIS", font_size=48,
            bold=True, color=WHITE, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 2.0, 11.5, 0.8,
            "Programmatic Map Generation  |  Module 1",
            font_size=22, color="#aabbc8", alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 3.5, 11.5, 1.0, "LECTURE 4", font_size=36,
            bold=True, color=WHITE)
add_textbox(sl, 0.8, 4.5, 11.5, 0.8,
            "Automated Map Production", font_size=28, color=TEAL)
add_textbox(sl, 0.8, 5.8, 11.5, 0.5, "Module 1  |  L4",
            font_size=16, color="#667788")
add_textbox(sl, 0.8, 6.4, 11.5, 0.5,
            "University of Canterbury  |  Te Whare Wānanga o Waitaha",
            font_size=14, color="#667788")
add_notes(sl,
    "Welcome to Lecture 4 — the final lecture in Module 1.\n"
    "- We've learned to make individual maps (L1), style them thematically (L2), "
    "and make them interactive (L3).\n"
    "- Today: how to AUTOMATE map production — making 50 maps as easily as one.\n"
    "- This is where Python really shines over GUI tools like ArcGIS or QGIS.")


# ── Slide 2: Learning Objectives ──────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Learning Objectives",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "By the end of this lecture you will be able to:", font_size=20,
         bold=True, color=TEAL)
add_para(tf, "", font_size=8)
add_para(tf, "1.  Build reusable map template functions with parameterised inputs",
         font_size=18, color=DARK)
add_para(tf, "2.  Generate maps in batch by looping over regions, time periods, or scenarios",
         font_size=18, color=DARK)
add_para(tf, "3.  Design atlas-style workflows that produce one consistent page per district",
         font_size=18, color=DARK)
add_para(tf, "4.  Choose appropriate export formats (PNG, SVG, PDF) and DPI settings for different purposes",
         font_size=18, color=DARK)
add_para(tf, "5.  Integrate programmatic maps into automated reporting pipelines",
         font_size=18, color=DARK)
add_para(tf, "6.  Write reproducible map scripts that serve as documentation of your workflow",
         font_size=18, color=DARK)
add_para(tf, "", font_size=10)
add_para(tf, "MLO4: Design automated map production pipelines that batch-generate maps "
             "across regions or time periods for reporting workflows",
         font_size=14, color="#888888", italic=True)
add_notes(sl,
    "These objectives align with Module Learning Outcome 4.\n"
    "- Bloom's level: Create (L6) — students will design and build pipelines.\n"
    "- By end of today's lab, students will have a working atlas generator.\n"
    "- This is the most industry-relevant skill: councils, consultancies, and "
    "research groups all need batch map production.")


# ── Slide 3: The Problem — Making 50 Maps by Hand ─────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "The Problem",
            font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Your manager says:", font_size=18, color="#555555", italic=True)
add_para(tf, "", font_size=6)
add_para(tf, '"I need a population map for every district\n'
             'in Canterbury by Friday."', font_size=22, bold=True, color=RED)
add_para(tf, "", font_size=10)
add_para(tf, "That is 10 districts.", font_size=18, color=DARK)
add_para(tf, "Each map needs consistent styling.", font_size=18, color=DARK)
add_para(tf, "Each needs a title, legend, scale bar.", font_size=18, color=DARK)
add_para(tf, "Each must be saved as high-res PNG.", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "Now imagine 67 territorial authorities.", font_size=20,
         bold=True, color=RED)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "The GUI approach:", font_size=18, bold=True, color="#555555")
add_para(tf2, "Open QGIS, zoom to district, style, export...", font_size=16,
         color="#555555", bullet=True)
add_para(tf2, "Repeat 10 times (or 67 times)", font_size=16,
         color="#555555", bullet=True)
add_para(tf2, "Hope you remember the same colour scale", font_size=16,
         color="#555555", bullet=True)
add_para(tf2, "Hope you don't make a typo in a title", font_size=16,
         color="#555555", bullet=True)
add_para(tf2, "", font_size=10)
add_para(tf2, "The Python approach:", font_size=18, bold=True, color=TEAL)
add_para(tf2, "Write it once, run it for all districts", font_size=16,
         color=TEAL, bullet=True)
add_para(tf2, "Guaranteed consistency", font_size=16, color=TEAL, bullet=True)
add_para(tf2, "Change the style once, regenerate all", font_size=16,
         color=TEAL, bullet=True)
add_para(tf2, "Total time: seconds, not hours", font_size=16,
         color=TEAL, bullet=True)
add_notes(sl,
    "The motivating scenario — make it visceral.\n"
    "- ASK students: 'How long would 67 maps take you in QGIS?'\n"
    "- The real pain is not the first time — it's when the manager says "
    "'Actually, can you change the colour scheme and redo them all?'\n"
    "- Python: change one line, re-run the script, done in 30 seconds.\n"
    "- This is the automation dividend that justifies learning to code maps.")


# ── Slide 4: Map Templates — The Concept (with figure) ────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Map Templates — The Concept",
            font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L4_template_concept.png"),
          1.5, 1.0, width=10)
tf = add_rich_textbox(sl, 0.8, 5.5, 11.5, 1.8)
add_para(tf, "A map template is a function that encapsulates all styling decisions.",
         font_size=18, bold=True, color=DARK)
add_para(tf, "You pass in what changes (region, variable, colour map) and the function "
             "handles everything else (layout, fonts, legend position, export).",
         font_size=16, color="#555555")
add_notes(sl,
    "Key concept: separation of WHAT from HOW.\n"
    "- WHAT changes: the data, the region, the variable being mapped.\n"
    "- HOW stays the same: figure size, font choices, legend placement, branding.\n"
    "- This is exactly like a function in software engineering — DRY principle.\n"
    "- Students who have done ENCN205 know about functions; this is applying "
    "that concept to cartography.")


# ── Slide 5: Code Example — A Reusable Map Function ───────────────────────
sl = add_slide()
add_bg(sl, GREY)
add_textbox(sl, 0.8, 0.3, 11.5, 0.6, "Code: A Reusable Map Function",
            font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.5, 1.1, 12.0, 6.0)
code_lines = [
    "def make_district_map(gdf, district_name, variable,",
    "                      cmap='YlOrRd', dpi=150, output_dir='output'):",
    '    """Generate a styled map for one district."""',
    "    fig, ax = plt.subplots(figsize=(10, 8))",
    "",
    "    # Context: all districts in light grey",
    "    gdf.plot(ax=ax, color='#eeeeee', edgecolor='#cccccc')",
    "",
    "    # Focus district: choropleth fill",
    "    focus = gdf[gdf['district_name'] == district_name]",
    "    focus.plot(ax=ax, column=variable, cmap=cmap, legend=True,",
    "              edgecolor='black', linewidth=1.5)",
    "",
    "    # Consistent styling",
    "    ax.set_title(f'{district_name} — {variable}',",
    "                fontsize=16, fontweight='bold')",
    "    ax.axis('off')",
    "",
    "    os.makedirs(output_dir, exist_ok=True)",
    "    fname = f'{district_name}_{variable}.png'",
    "    fig.savefig(os.path.join(output_dir, fname),",
    "               dpi=dpi, bbox_inches='tight')",
    "    plt.close(fig)",
]
for line in code_lines:
    add_code_para(tf, line, font_size=13, color=DARK)

add_notes(sl,
    "Walk through this function line by line.\n"
    "- Parameters: what changes between maps.\n"
    "- Context layer: all districts in grey so the focus district has spatial context.\n"
    "- Focus district: filtered and plotted with choropleth colouring.\n"
    "- plt.close(fig): critical for batch mode — prevents memory leaks.\n"
    "- os.makedirs: creates output folder if it doesn't exist.\n"
    "- This is the TEMPLATE that we'll loop over in the next slides.")


# ── Slide 6: Parameterising Your Maps ─────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Parameterising Your Maps",
            font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "What should be a parameter?", font_size=20, bold=True, color=TEAL)
add_para(tf, "", font_size=6)
add_para(tf, "Region / district name", font_size=18, color=DARK, bullet=True)
add_para(tf, "Variable to map (population, income, ...)", font_size=18,
         color=DARK, bullet=True)
add_para(tf, "Colour map (sequential, diverging, ...)", font_size=18,
         color=DARK, bullet=True)
add_para(tf, "Classification method", font_size=18, color=DARK, bullet=True)
add_para(tf, "Output format and DPI", font_size=18, color=DARK, bullet=True)
add_para(tf, "Title prefix / suffix", font_size=18, color=DARK, bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "What should be hard-coded?", font_size=20, bold=True, color=RED)
add_para(tf, "", font_size=6)
add_para(tf, "Figure size and layout", font_size=18, color=DARK, bullet=True)
add_para(tf, "Font family and sizes", font_size=18, color=DARK, bullet=True)
add_para(tf, "Legend position", font_size=18, color=DARK, bullet=True)
add_para(tf, "Branding / logo placement", font_size=18, color=DARK, bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "Design principle:", font_size=20, bold=True, color=BLUE)
add_para(tf2, "", font_size=8)
add_para(tf2, "Parameterise what varies.", font_size=22, bold=True, color=TEAL)
add_para(tf2, "Hard-code what must be consistent.", font_size=22, bold=True,
         color=RED)
add_para(tf2, "", font_size=10)
add_para(tf2, "Think of it like a letter template:", font_size=18, color="#555555")
add_para(tf2, "The layout and branding stay the same.", font_size=16,
         color="#555555", bullet=True)
add_para(tf2, "The recipient and content change.", font_size=16,
         color="#555555", bullet=True)
add_para(tf2, "", font_size=10)
add_para(tf2, "Default parameter values let you call the function with minimal "
              "arguments for the common case, but override when needed.",
         font_size=15, color="#555555")
add_notes(sl,
    "This is function design thinking applied to maps.\n"
    "- Good defaults matter: cmap='YlOrRd' is a sensible default for most variables.\n"
    "- dpi=150 is a reasonable default (good for screen, acceptable for print).\n"
    "- Think about your audience: a function for internal reports has different "
    "defaults than one for journal submissions.\n"
    "- ASK: 'What would you add as a parameter vs hard-code?'")


# ── Slide 7: Batch Generation — The Loop Pattern (with figure) ────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6,
            "Batch Generation — The Loop Pattern",
            font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L4_batch_workflow.png"),
          1.0, 1.0, width=11)
tf = add_rich_textbox(sl, 0.8, 5.2, 11.5, 2.0)
add_para(tf, "The fundamental pattern: iterate over a list and call your template.",
         font_size=18, bold=True, color=DARK)
add_para(tf, "This works for regions, time periods, scenarios, variables — anything "
             "you can put in a list or DataFrame column.",
         font_size=16, color="#555555")
add_notes(sl,
    "This is the core automation pattern.\n"
    "- It is deliberately simple: a for-loop calling a function.\n"
    "- The power comes from the COMBINATION of a well-designed template + iteration.\n"
    "- Advanced version: use enumerate() to add page numbers, or tqdm for progress bars.\n"
    "- Mention: this is embarrassingly parallel — could use multiprocessing for speed.")


# ── Slide 8: Code Example — Generating Maps for All Districts ─────────────
sl = add_slide()
add_bg(sl, GREY)
add_textbox(sl, 0.8, 0.3, 11.5, 0.6,
            "Code: Batch Generation for All Districts",
            font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.5, 1.1, 12.0, 6.0)
batch_code = [
    "# Get list of all districts",
    "districts = gdf['district_name'].unique()",
    "print(f'Generating maps for {len(districts)} districts...')",
    "",
    "# Loop and generate",
    "for i, district in enumerate(districts, 1):",
    "    print(f'  [{i}/{len(districts)}] {district}')",
    "    make_district_map(",
    "        gdf, district,",
    "        variable='population_density',",
    "        cmap='YlOrRd',",
    "        dpi=300,",
    "        output_dir='output/district_maps'",
    "    )",
    "",
    "print(f'Done! {len(districts)} maps saved.')",
    "",
    "# Multi-variable batch",
    "variables = ['population_density', 'median_income', 'elevation_mean']",
    "for var in variables:",
    "    for district in districts:",
    "        make_district_map(gdf, district, var)",
]
for line in batch_code:
    add_code_para(tf, line, font_size=13, color=DARK)

add_notes(sl,
    "Two levels of batch generation here.\n"
    "- Simple loop: one variable, all districts.\n"
    "- Nested loop: multiple variables x multiple districts.\n"
    "- enumerate(districts, 1) gives us a counter for progress reporting.\n"
    "- For 10 districts x 3 variables = 30 maps in seconds.\n"
    "- Important: plt.close(fig) in the template function prevents memory issues.\n"
    "- Progress printing is essential for long batch runs.")


# ── Slide 9: Atlas Workflows (with figure) ────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6,
            "Atlas Workflows — One Page per Region",
            font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L4_atlas_grid.png"),
          3.0, 0.9, width=7)
tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.5)
add_para(tf, "An atlas presents the same analysis for every region in a collection, "
             "with consistent styling so readers can compare across pages.",
         font_size=16, color="#555555")
add_para(tf, "Common in: council reports, environmental monitoring, census publications.",
         font_size=16, bold=True, color=DARK)
add_notes(sl,
    "Atlas = systematic spatial coverage with consistent design.\n"
    "- Every page uses the same colour scale, classification, and layout.\n"
    "- This makes comparison across regions possible.\n"
    "- Examples: Stats NZ census atlas, regional council state of environment reports.\n"
    "- The 3x3 grid on this slide is a summary view; the actual atlas would be one "
    "full page per district for detail.")


# ── Slide 10: Code Example — Atlas Generation ─────────────────────────────
sl = add_slide()
add_bg(sl, GREY)
add_textbox(sl, 0.8, 0.3, 11.5, 0.6,
            "Code: Atlas — All Districts on One Page",
            font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.5, 1.1, 12.0, 6.0)
atlas_code = [
    "districts = sorted(gdf['district_name'].unique())",
    "ncols = 3",
    "nrows = int(np.ceil(len(districts) / ncols))",
    "",
    "fig, axes = plt.subplots(nrows, ncols, figsize=(18, nrows * 5))",
    "axes = axes.flatten()  # 2D array -> 1D for easy indexing",
    "",
    "# Shared colour scale across all panels",
    "vmin = gdf['population_density'].min()",
    "vmax = gdf['population_density'].max()",
    "",
    "for idx, district in enumerate(districts):",
    "    ax = axes[idx]",
    "    gdf.plot(ax=ax, color='#eeeeee', edgecolor='#cccccc')",
    "    focus = gdf[gdf['district_name'] == district]",
    "    focus.plot(ax=ax, column='population_density', cmap='YlOrRd',",
    "              vmin=vmin, vmax=vmax, edgecolor='black')",
    "    ax.set_title(district, fontsize=12, fontweight='bold')",
    "    ax.axis('off')",
    "",
    "# Hide unused subplots",
    "for idx in range(len(districts), len(axes)):",
    "    axes[idx].set_visible(False)",
    "",
    "fig.savefig('canterbury_atlas.png', dpi=200, bbox_inches='tight')",
]
for line in atlas_code:
    add_code_para(tf, line, font_size=12, color=DARK)

add_notes(sl,
    "Key techniques in this code:\n"
    "- np.ceil for calculating grid dimensions.\n"
    "- axes.flatten() to convert 2D subplot array to 1D for easy indexing.\n"
    "- SHARED vmin/vmax: critical for atlas consistency — all panels use the same colour scale.\n"
    "- Without shared vmin/vmax, each panel auto-scales and the colours are not comparable.\n"
    "- Hiding unused subplots: when 8 districts don't fill a 3x3 grid.\n"
    "- This is the summary view; the individual full-page maps from the batch loop give detail.")


# ── Slide 11: Export Formats (with figure) ─────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6,
            "Export Formats: PNG vs SVG vs PDF",
            font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L4_format_comparison.png"),
          1.0, 1.0, width=11)
tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.5)
add_para(tf, "Rule of thumb: PNG for web/screen, SVG for editable graphics, "
             "PDF for print/journals.",
         font_size=16, bold=True, color=DARK)
add_para(tf, "Many journals require vector formats (SVG or PDF) for figures "
             "to ensure print quality at any size.",
         font_size=14, color="#555555")
add_notes(sl,
    "Format choice matters for professional output.\n"
    "- PNG: raster, fixed resolution. Good for web, email, presentations. "
    "At low DPI, looks pixelated when zoomed.\n"
    "- SVG: vector, infinitely scalable. Editable in Illustrator/Inkscape. "
    "Great for web. Can have large file sizes with many features.\n"
    "- PDF: vector, the standard for print. Supports font embedding, CMYK colour. "
    "Required by most journals.\n"
    "- matplotlib supports all three: just change the file extension in savefig().")


# ── Slide 12: DPI and Resolution (with figure) ────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6,
            "DPI and Resolution for Publication",
            font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L4_dpi_comparison.png"),
          1.0, 1.0, width=11)
tf = add_rich_textbox(sl, 0.8, 5.5, 11.5, 1.8)
add_para(tf, "DPI = Dots Per Inch. Higher DPI = more detail but larger file size.",
         font_size=16, bold=True, color=DARK)
add_para(tf, "72 DPI: screen only  |  150 DPI: presentations  |  300 DPI: print/journals  |  "
             "600 DPI: detailed line art",
         font_size=14, color="#555555")
add_notes(sl,
    "DPI is often misunderstood.\n"
    "- 72 DPI: the old screen standard. Fine for quick previews, terrible for print.\n"
    "- 150 DPI: acceptable for presentations and screen reports.\n"
    "- 300 DPI: the standard for journal publication. Most journals require this minimum.\n"
    "- 600 DPI: for detailed line art or when the journal demands it.\n"
    "- File size scales with DPI squared: 300 DPI is ~4x the file size of 150 DPI.\n"
    "- Tip: use lower DPI during development, switch to 300+ for final output.\n"
    "- For SVG/PDF: DPI only affects rasterised elements (if any); vector content is resolution-independent.")


# ── Slide 13: Code — Export Settings ───────────────────────────────────────
sl = add_slide()
add_bg(sl, GREY)
add_textbox(sl, 0.8, 0.3, 11.5, 0.6,
            "Code: Export Settings for Different Purposes",
            font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.5, 1.1, 5.8, 5.5)
add_para(tf, "For web / presentations:", font_size=18, bold=True, color=TEAL)
add_code_para(tf, "fig.savefig('map.png', dpi=150,", font_size=13)
add_code_para(tf, "            bbox_inches='tight',", font_size=13)
add_code_para(tf, "            facecolor='white')", font_size=13)
add_para(tf, "", font_size=8)
add_para(tf, "For journal submission:", font_size=18, bold=True, color=RED)
add_code_para(tf, "fig.savefig('map.pdf', dpi=300,", font_size=13)
add_code_para(tf, "            bbox_inches='tight',", font_size=13)
add_code_para(tf, "            facecolor='white',", font_size=13)
add_code_para(tf, "            transparent=False)", font_size=13)
add_para(tf, "", font_size=8)
add_para(tf, "For editable vector graphics:", font_size=18, bold=True, color=BLUE)
add_code_para(tf, "fig.savefig('map.svg',", font_size=13)
add_code_para(tf, "            bbox_inches='tight')", font_size=13)

tf2 = add_rich_textbox(sl, 7.0, 1.1, 5.5, 5.5)
add_para(tf2, "Key savefig() parameters:", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_para(tf2, "dpi — resolution (72/150/300/600)", font_size=16,
         color=DARK, bullet=True)
add_para(tf2, "bbox_inches='tight' — crop whitespace", font_size=16,
         color=DARK, bullet=True)
add_para(tf2, "facecolor — background colour", font_size=16,
         color=DARK, bullet=True)
add_para(tf2, "transparent=True — for overlay use", font_size=16,
         color=DARK, bullet=True)
add_para(tf2, "pad_inches — padding around figure", font_size=16,
         color=DARK, bullet=True)
add_para(tf2, "", font_size=10)
add_para(tf2, "Always use bbox_inches='tight'!", font_size=18,
         bold=True, color=RED)
add_para(tf2, "Without it, matplotlib adds excessive whitespace around your map.",
         font_size=14, color="#555555")
add_notes(sl,
    "These are the settings you'll use most often.\n"
    "- bbox_inches='tight' is almost always what you want.\n"
    "- facecolor='white' prevents transparent backgrounds in PNG.\n"
    "- For PDF: transparent=False ensures the background is white, not see-through.\n"
    "- The format is inferred from the file extension — no separate parameter needed.\n"
    "- Tip: save both PNG (for quick viewing) and PDF (for submission) in one function.")


# ── Slide 14: Font Considerations ──────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6,
            "Font Considerations for Map Export",
            font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "The font problem:", font_size=20, bold=True, color=RED)
add_para(tf, "", font_size=6)
add_para(tf, "Your map looks perfect on your laptop.", font_size=18, color=DARK)
add_para(tf, "Your colleague opens the PDF and all the fonts are wrong.",
         font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "Why?", font_size=18, bold=True, color=BLUE)
add_para(tf, "PDF viewers substitute missing fonts with defaults.",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "Different OS = different available fonts.",
         font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Solutions:", font_size=20, bold=True, color=TEAL)
add_para(tf, "Embed fonts in PDF output", font_size=16, color=DARK, bullet=True)
add_para(tf, "Use widely available fonts (Arial, Helvetica)", font_size=16,
         color=DARK, bullet=True)
add_para(tf, "Use matplotlib's built-in fonts (DejaVu Sans)", font_size=16,
         color=DARK, bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "Font embedding in matplotlib:", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_code_para(tf2, "import matplotlib as mpl", font_size=13)
add_code_para(tf2, "", font_size=6)
add_code_para(tf2, "# Embed fonts in PDF", font_size=13)
add_code_para(tf2, "mpl.rcParams['pdf.fonttype'] = 42", font_size=13)
add_code_para(tf2, "mpl.rcParams['ps.fonttype'] = 42", font_size=13)
add_code_para(tf2, "", font_size=6)
add_code_para(tf2, "# Use a specific font", font_size=13)
add_code_para(tf2, "mpl.rcParams['font.family'] = \\", font_size=13)
add_code_para(tf2, "    'sans-serif'", font_size=13)
add_code_para(tf2, "mpl.rcParams['font.sans-serif'] = \\", font_size=13)
add_code_para(tf2, "    ['Arial', 'DejaVu Sans']", font_size=13)
add_para(tf2, "", font_size=10)
add_para(tf2, "fonttype = 42 embeds TrueType fonts instead of Type 3, "
              "which most journals and printers prefer.",
         font_size=14, color="#555555")
add_notes(sl,
    "Font issues are surprisingly common and frustrating.\n"
    "- Type 3 fonts (matplotlib default for PDF) are bitmap-based and look bad at some zoom levels.\n"
    "- fonttype=42 forces TrueType embedding, which is vector-based and universally supported.\n"
    "- Many journals explicitly require TrueType fonts in figures.\n"
    "- Safe approach: use DejaVu Sans (ships with matplotlib) or Arial (available on all OS).\n"
    "- Test your PDFs on a different computer before submitting!")


# ── Slide 15: Integrating Maps into Reports ────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6,
            "Integrating Maps into Automated Reports",
            font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Maps are rarely standalone — they go into reports.",
         font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "Manual approach:", font_size=18, bold=True, color=RED)
add_para(tf, "Export map, open Word, insert image, add caption, "
             "adjust layout, repeat...", font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Automated approach:", font_size=18, bold=True, color=TEAL)
add_para(tf, "Python generates both the maps and the document.",
         font_size=16, color=TEAL)
add_para(tf, "", font_size=8)
add_para(tf, "Tools for automated reporting:", font_size=18, bold=True, color=BLUE)
add_para(tf, "matplotlib PdfPages — multi-page PDF of figures",
         font_size=16, color=DARK, bullet=True)
add_para(tf, "python-docx — generate Word documents with embedded images",
         font_size=16, color=DARK, bullet=True)
add_para(tf, "Jinja2 + HTML — templated web reports",
         font_size=16, color=DARK, bullet=True)
add_para(tf, "Jupyter notebooks — code + maps + narrative",
         font_size=16, color=DARK, bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "PdfPages example:", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_code_para(tf2, "from matplotlib.backends.backend_pdf \\", font_size=12)
add_code_para(tf2, "    import PdfPages", font_size=12)
add_code_para(tf2, "", font_size=6)
add_code_para(tf2, "with PdfPages('atlas.pdf') as pdf:", font_size=12)
add_code_para(tf2, "    for district in districts:", font_size=12)
add_code_para(tf2, "        fig, ax = plt.subplots()", font_size=12)
add_code_para(tf2, "        # ... build the map ...", font_size=12)
add_code_para(tf2, "        pdf.savefig(fig,", font_size=12)
add_code_para(tf2, "                    bbox_inches='tight')", font_size=12)
add_code_para(tf2, "        plt.close(fig)", font_size=12)
add_para(tf2, "", font_size=8)
add_para(tf2, "Each iteration adds one page to the PDF.", font_size=16,
         bold=True, color=DARK)
add_para(tf2, "Result: a multi-page atlas in a single file.", font_size=16,
         color="#555555")
add_notes(sl,
    "PdfPages is the simplest approach for multi-page map reports.\n"
    "- The with statement handles opening and closing the PDF.\n"
    "- Each pdf.savefig() adds one page.\n"
    "- You can mix map pages with text/table pages.\n"
    "- For fancier reports: python-docx lets you create Word documents with "
    "text, tables, and embedded map images.\n"
    "- Jinja2 + HTML is great for web-based reporting dashboards.\n"
    "- The key insight: the SAME script generates the maps AND assembles the report.")


# ── Slide 16: Reproducibility — Scripts as Documentation ──────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6,
            "Reproducibility: Scripts as Documentation",
            font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "A Python script IS the documentation of how a map was made.",
         font_size=22, bold=True, color=TEAL)
add_para(tf, "", font_size=10)
add_para(tf, "Compare two approaches:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=6)

add_para(tf, "GUI workflow (QGIS/ArcGIS):", font_size=18, bold=True, color=RED)
add_para(tf, '"I styled it with Natural Breaks, 5 classes, YlOrRd, and added a legend... '
             'I think. It was 6 months ago."', font_size=16, color="#555555",
         italic=True)
add_para(tf, "", font_size=8)
add_para(tf, "Script workflow (Python):", font_size=18, bold=True, color=TEAL)
add_para(tf, "The script records every decision: data source, classification, colours, "
             "layout, export settings. Re-run it to reproduce the exact same output.",
         font_size=16, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Benefits of script-based reproducibility:", font_size=18,
         bold=True, color=BLUE)
add_para(tf, "Anyone can re-run your analysis and get the same maps",
         font_size=16, color=DARK, bullet=True)
add_para(tf, "When data updates, re-run the script — maps update automatically",
         font_size=16, color=DARK, bullet=True)
add_para(tf, "You can review and audit every cartographic decision",
         font_size=16, color=DARK, bullet=True)
add_para(tf, "Your future self will thank you",
         font_size=16, color=DARK, bullet=True)
add_notes(sl,
    "This connects to broader themes of reproducible research.\n"
    "- In research: reviewers and readers should be able to reproduce your figures.\n"
    "- In consulting: your client (or their auditor) should be able to verify your maps.\n"
    "- In government: official statistics and maps should be reproducible.\n"
    "- The script is more reliable than your memory.\n"
    "- Bonus: scripts are diff-able — you can see exactly what changed between versions.")


# ── Slide 17: Version Control for Map Workflows ───────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6,
            "Version Control for Map Workflows",
            font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "What to version control:", font_size=20, bold=True, color=TEAL)
add_para(tf, "", font_size=6)
add_para(tf, "Your Python scripts (map templates, batch generators)",
         font_size=16, color=DARK, bullet=True)
add_para(tf, "Configuration files (style constants, parameters)",
         font_size=16, color=DARK, bullet=True)
add_para(tf, "README describing the workflow", font_size=16,
         color=DARK, bullet=True)
add_para(tf, "Requirements.txt / environment.yml", font_size=16,
         color=DARK, bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "What NOT to version control:", font_size=20, bold=True, color=RED)
add_para(tf, "", font_size=6)
add_para(tf, "Generated map images (can be regenerated)", font_size=16,
         color=DARK, bullet=True)
add_para(tf, "Large datasets (use .gitignore)", font_size=16,
         color=DARK, bullet=True)
add_para(tf, "Temporary / intermediate files", font_size=16,
         color=DARK, bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "Project structure:", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_code_para(tf2, "canterbury_atlas/", font_size=13)
add_code_para(tf2, "  data/", font_size=13)
add_code_para(tf2, "    districts.gpkg", font_size=13)
add_code_para(tf2, "  scripts/", font_size=13)
add_code_para(tf2, "    make_atlas.py", font_size=13)
add_code_para(tf2, "    map_template.py", font_size=13)
add_code_para(tf2, "    config.py", font_size=13)
add_code_para(tf2, "  output/          # .gitignore", font_size=13)
add_code_para(tf2, "    district_maps/", font_size=13)
add_code_para(tf2, "    atlas.pdf", font_size=13)
add_code_para(tf2, "  README.md", font_size=13)
add_code_para(tf2, "  requirements.txt", font_size=13)
add_para(tf2, "", font_size=8)
add_para(tf2, "The output/ folder is regenerable — it is a product of the scripts, "
              "not a source file.", font_size=14, color="#555555")
add_notes(sl,
    "Good project structure makes reproducibility automatic.\n"
    "- Separate code, data, and output into different folders.\n"
    "- .gitignore the output folder — it can be regenerated.\n"
    "- requirements.txt: pin your library versions (geopandas==0.14.1).\n"
    "- README: describe how to run the script and what it produces.\n"
    "- This is the same structure you'd use for any data science project.\n"
    "- Mention: students should apply this structure to their assignment.")


# ── Slide 18: Assignment Briefing ──────────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6,
            "Assignment: Programmatic Map Portfolio",
            font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Part A (30%): Static Thematic Maps", font_size=18,
         bold=True, color=BLUE)
add_para(tf, "Create 3 publication-quality maps using appropriate "
             "classification and colour schemes.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Part B (30%): Interactive Map", font_size=18,
         bold=True, color=BLUE)
add_para(tf, "Build a folium-based interactive map with multiple layers, "
             "popups, and layer control.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Part C (40%): Automated Pipeline", font_size=18,
         bold=True, color=RED)
add_para(tf, "Write a Python script that batch-generates maps from a provided "
             "dataset, demonstrating templating and reproducibility.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Part C is today's focus — applying L4 concepts.",
         font_size=16, bold=True, color=RED)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "Part C marking criteria:", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_para(tf2, "Template function design (10%)", font_size=16,
         color=DARK, bullet=True)
add_para(tf2, "  Clear parameters, sensible defaults", font_size=14,
         color="#555555")
add_para(tf2, "Batch generation (10%)", font_size=16, color=DARK, bullet=True)
add_para(tf2, "  Loop over regions/variables", font_size=14, color="#555555")
add_para(tf2, "Output quality (10%)", font_size=16, color=DARK, bullet=True)
add_para(tf2, "  Appropriate DPI, format, consistent styling", font_size=14,
         color="#555555")
add_para(tf2, "Reproducibility (10%)", font_size=16, color=DARK, bullet=True)
add_para(tf2, "  Script runs end-to-end without manual steps", font_size=14,
         color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Due: end of Week 3", font_size=18, bold=True, color=RED)
add_notes(sl,
    "Assignment overview — focus on Part C since it's today's topic.\n"
    "- Part C is worth the most because it integrates skills from all 4 lectures.\n"
    "- The script must run end-to-end: no manual steps allowed.\n"
    "- Good template function design: not just working code, but well-parameterised, "
    "documented code.\n"
    "- Encourage students to start with today's lab notebook as a foundation.")


# ── Slide 19: Module 1 Summary ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6,
            "Module 1 Summary: Key Takeaways",
            font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "L1: Programmatic Cartography", font_size=18, bold=True, color=TEAL)
add_para(tf, "geopandas .plot(), basemaps, map anatomy in code",
         font_size=15, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "L2: Thematic Mapping", font_size=18, bold=True, color=TEAL)
add_para(tf, "Choropleth, classification schemes, colour theory, multi-panel layouts",
         font_size=15, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "L3: Interactive & Web Maps", font_size=18, bold=True, color=TEAL)
add_para(tf, "Folium, markers, popups, layer control, HTML export",
         font_size=15, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "L4: Automated Map Production", font_size=18, bold=True, color=RED)
add_para(tf, "Templates, batch loops, atlas workflows, export quality, reproducibility",
         font_size=15, color="#555555")

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "The big ideas:", font_size=20, bold=True, color=BLUE)
add_para(tf2, "", font_size=8)
add_para(tf2, "Code-based maps are reproducible, automated, and scalable.",
         font_size=17, bold=True, color=DARK)
add_para(tf2, "", font_size=6)
add_para(tf2, "Good cartographic design principles apply whether you use "
              "a GUI or Python.", font_size=17, bold=True, color=DARK)
add_para(tf2, "", font_size=6)
add_para(tf2, "Interactivity opens new communication channels for spatial data.",
         font_size=17, bold=True, color=DARK)
add_para(tf2, "", font_size=6)
add_para(tf2, "Automation turns a one-off task into a reusable asset.",
         font_size=17, bold=True, color=DARK)
add_para(tf2, "", font_size=10)
add_para(tf2, "These are professional skills that transfer to any domain where "
              "spatial data meets decision-making.",
         font_size=15, color="#555555", italic=True)
add_notes(sl,
    "Tie the module together.\n"
    "- L1-L4 is a progression from manual to automated.\n"
    "- The assignment tests all four levels.\n"
    "- These skills directly transfer to professional practice: councils, "
    "consultancies, research groups.\n"
    "- The combination of cartographic skill + programming is rare and valuable.")


# ── Slide 20: What's Next — Module 2 Preview ──────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.5, 11.5, 1.0,
            "What's Next?", font_size=36, bold=True, color=WHITE)
add_textbox(sl, 0.8, 3.0, 11.5, 0.8,
            "Module 2: Advanced Spatial Analysis",
            font_size=28, color=TEAL)

tf = add_rich_textbox(sl, 0.8, 4.2, 11.5, 2.5)
add_para(tf, "Spatial interpolation and geostatistics", font_size=18,
         color=WHITE, bullet=True)
add_para(tf, "Network analysis for infrastructure systems", font_size=18,
         color=WHITE, bullet=True)
add_para(tf, "Raster analysis and terrain modelling", font_size=18,
         color=WHITE, bullet=True)
add_para(tf, "Spatial machine learning", font_size=18,
         color=WHITE, bullet=True)

add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "But first: complete the Lab 4 notebook and start your assignment!",
            font_size=16, color="#aabbc8")
add_notes(sl,
    "Preview of Module 2 to build anticipation.\n"
    "- Module 2 builds on the programming and cartography skills from Module 1.\n"
    "- Spatial interpolation: predicting values at unsampled locations (kriging).\n"
    "- Network analysis: shortest paths, service areas — very relevant for civil engineering.\n"
    "- Raster analysis: terrain, slope, viewsheds — environmental engineering.\n"
    "- Spatial ML: clustering, classification — emerging area.\n"
    "- Immediate next step: complete Lab 4 and work on the assignment.")


# ── Save presentation ─────────────────────────────────────────────────────
output_path = os.path.join(SCRIPT_DIR, "L4_Automated_Map_Production.pptx")
prs.save(output_path)
print(f"Presentation saved: {output_path}")
print(f"Total slides: {len(prs.slides)}")
