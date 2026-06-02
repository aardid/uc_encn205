"""
Build Lecture 20: Capstone Project Workshop
Advanced GIS Module — Integration & Sustainability (400/600-level)

Generates:
  - Figures as PNG in slides/figures/L20_*.png
  - PowerPoint: slides/L20_Capstone_Workshop.pptx (~18 slides)

Prerequisites: Students completed M1-M4, L17-L19.
This is the final lecture — a workshop-style session where students begin
their capstone project.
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

def fig_pipeline_design():
    """End-to-end pipeline: data -> cloud -> analysis -> ML -> maps -> report."""
    fig, ax = plt.subplots(figsize=(14, 6))
    ax.set_xlim(0, 14)
    ax.set_ylim(0, 6)
    ax.axis("off")

    # Pipeline stages — two rows
    top_row = [
        (1.5, 4.5, "Data\nAcquisition", BLUE,
         "Local files, APIs,\ncloud catalogues\n(LINZ, Stats NZ)"),
        (4.5, 4.5, "Cloud\nProcessing", TEAL,
         "Google Earth Engine,\nplanetary computer,\nCOGs, STAC"),
        (7.5, 4.5, "Spatial\nAnalysis", "#e85d04",
         "Geoprocessing,\nbuffer, overlay,\nMCDA, indices"),
        (10.5, 4.5, "Machine\nLearning", "#6f42c1",
         "Classification,\nregression, random\nforest, validation"),
    ]

    bottom_row = [
        (3.0, 1.5, "Static\nMaps", "#2d6a4f",
         "Publication-quality\nmatplotlib/geopandas\ncartography"),
        (6.0, 1.5, "Interactive\nMaps", RED,
         "Folium, web maps,\ndashboards,\nstorytelling"),
        (9.0, 1.5, "Report &\nCommunication", "#555555",
         "Jupyter notebook,\nreproducible\nanalysis pipeline"),
        (12.0, 1.5, "Decision\nSupport", BLUE,
         "Stakeholder input,\nscenario analysis,\nrecommendations"),
    ]

    for row in [top_row, bottom_row]:
        for x, y, label, color, desc in row:
            box = FancyBboxPatch((x - 1.2, y - 0.7), 2.4, 1.4,
                                 boxstyle="round,pad=0.12", facecolor=color, alpha=0.9,
                                 edgecolor="white", linewidth=2)
            ax.add_patch(box)
            ax.text(x, y + 0.1, label, ha="center", va="center", fontsize=10,
                    fontweight="bold", color="white")
            ax.text(x, y - 1.1, desc, ha="center", va="top", fontsize=7, color="#666666")

    # Arrows: top row left-to-right
    for i in range(len(top_row) - 1):
        x1 = top_row[i][0] + 1.2
        x2 = top_row[i + 1][0] - 1.2
        ax.annotate("", xy=(x2, 4.5), xytext=(x1, 4.5),
                     arrowprops=dict(arrowstyle="-|>", color="#888888", lw=2.5))

    # Arrows: top row down to bottom row
    connections = [(2, 0), (2, 1), (3, 1), (3, 2)]  # (top_idx, bottom_idx)
    for ti, bi in connections:
        x1 = top_row[ti][0]
        x2 = bottom_row[bi][0]
        ax.annotate("", xy=(x2, 2.2), xytext=(x1, 3.8),
                     arrowprops=dict(arrowstyle="-|>", color="#cccccc", lw=1.5,
                                     connectionstyle="arc3,rad=0.15"))

    # Bottom row left-to-right arrows
    for i in range(len(bottom_row) - 1):
        x1 = bottom_row[i][0] + 1.2
        x2 = bottom_row[i + 1][0] - 1.2
        ax.annotate("", xy=(x2, 1.5), xytext=(x1, 1.5),
                     arrowprops=dict(arrowstyle="-|>", color="#888888", lw=2.0))

    # Module labels
    module_labels = [
        (1.5, 5.7, "M1", BLUE), (4.5, 5.7, "M2", TEAL),
        (7.5, 5.7, "M3-M5", "#e85d04"), (10.5, 5.7, "M4", "#6f42c1"),
    ]
    for x, y, label, color in module_labels:
        ax.text(x, y, label, ha="center", va="center", fontsize=9,
                fontweight="bold", color=color,
                bbox=dict(boxstyle="round,pad=0.2", facecolor="#f0f0f0",
                          edgecolor=color, linewidth=1.5))

    ax.set_title("End-to-End Spatial Analytics Pipeline", fontsize=16,
                 fontweight="bold", color=BLUE, pad=15)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L20_pipeline_design.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_course_techniques():
    """Matrix of modules vs capabilities."""
    fig, ax = plt.subplots(figsize=(12, 6))
    ax.axis("off")

    modules = [
        "M1: Map\nGeneration",
        "M2: Cloud &\nRemote Sensing",
        "M3: Spatial\nAnalysis",
        "M4: Machine\nLearning",
        "M5: Integration\n& Sustainability",
    ]
    capabilities = [
        "Programmatic\nmapping", "Data\naccess", "Geoprocessing",
        "Classification", "Visualisation", "MCDA &\ndecisions",
        "Interactive\nmaps", "Automation"
    ]

    # Competency matrix: 0=not covered, 1=introduced, 2=core skill
    matrix = np.array([
        [2, 1, 0, 0, 2, 0, 2, 2],  # M1
        [1, 2, 0, 1, 1, 0, 0, 1],  # M2
        [1, 1, 2, 0, 1, 1, 0, 1],  # M3
        [1, 1, 1, 2, 1, 0, 0, 1],  # M4
        [1, 1, 2, 1, 2, 2, 1, 1],  # M5
    ])

    colors_map = {0: "#f0f0f0", 1: "#d4edda", 2: TEAL}
    labels_map = {0: "", 1: "Introduced", 2: "Core Skill"}

    cell_colors = [[colors_map[v] for v in row] for row in matrix]
    cell_text = [[labels_map[v] for v in row] for row in matrix]

    table = ax.table(
        cellText=cell_text, rowLabels=modules, colLabels=capabilities,
        cellColours=cell_colors, cellLoc="center", loc="center",
    )
    table.auto_set_font_size(False)
    table.set_fontsize(8)
    table.scale(1.0, 2.0)

    # Style header cells
    for j in range(len(capabilities)):
        table[0, j].set_text_props(fontweight="bold", color=BLUE, fontsize=8)
    for i in range(len(modules)):
        table[i + 1, -1].set_text_props(fontweight="bold", color=BLUE, fontsize=8)

    # Legend
    legend_patches = [
        mpatches.Patch(facecolor="#f0f0f0", edgecolor="#ccc", label="Not covered"),
        mpatches.Patch(facecolor="#d4edda", edgecolor="#ccc", label="Introduced"),
        mpatches.Patch(facecolor=TEAL, edgecolor="#ccc", label="Core skill"),
    ]
    ax.legend(handles=legend_patches, loc="lower center", ncol=3, fontsize=9,
              framealpha=0.9, bbox_to_anchor=(0.5, -0.05))

    ax.set_title("Course Techniques Matrix: Which Module Covers What?", fontsize=14,
                 fontweight="bold", color=BLUE, pad=20)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L20_course_techniques.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_project_briefs():
    """Three example project brief cards."""
    fig, axes = plt.subplots(1, 3, figsize=(14, 6))

    briefs = [
        {
            "title": "Canterbury Flood\nRisk Dashboard",
            "color": BLUE,
            "icon": "~",  # wave-like
            "techniques": "Terrain analysis\nML susceptibility\nSocial vulnerability\nInteractive map",
            "data": "LiDAR DEM, Census,\nFlood models,\nInfrastructure",
            "output": "Interactive Folium\ndashboard with\nrisk scores per\nmeshblock",
        },
        {
            "title": "Agricultural Land\nMonitoring System",
            "color": "#2d6a4f",
            "icon": "#",
            "techniques": "Remote sensing\ntime series\nVegetation indices\nAutomated reporting",
            "data": "Sentinel-2 NDVI,\nLand cover,\nClimate records",
            "output": "Automated monthly\nvegetation health\nreport with change\ndetection",
        },
        {
            "title": "Infrastructure\nSiting Optimisation",
            "color": RED,
            "icon": "*",
            "techniques": "MCDA + AHP\nCarbon analysis\nSustainability\nScenario comparison",
            "data": "DEM, Land use,\nGrid network,\nHazard maps,\nCensus",
            "output": "Scenario maps\nwith sensitivity\nanalysis and\nstakeholder report",
        },
    ]

    for ax, brief in zip(axes, briefs):
        ax.set_xlim(0, 10)
        ax.set_ylim(0, 12)
        ax.axis("off")

        # Card background
        card = FancyBboxPatch((0.3, 0.3), 9.4, 11.4, boxstyle="round,pad=0.3",
                              facecolor=WHITE, edgecolor=brief["color"], linewidth=3)
        ax.add_patch(card)

        # Title bar
        title_bar = FancyBboxPatch((0.3, 9.5), 9.4, 2.2, boxstyle="round,pad=0.2",
                                   facecolor=brief["color"], edgecolor=brief["color"],
                                   linewidth=2)
        ax.add_patch(title_bar)
        ax.text(5, 10.6, brief["title"], ha="center", va="center", fontsize=13,
                fontweight="bold", color="white")

        # Sections
        sections = [
            ("Techniques", brief["techniques"], 7.5),
            ("Data Sources", brief["data"], 5.0),
            ("Output", brief["output"], 2.5),
        ]
        for label, content, y in sections:
            ax.text(1.0, y + 1.1, label, fontsize=10, fontweight="bold", color=brief["color"])
            ax.plot([1.0, 9.0], [y + 0.9, y + 0.9], color="#dddddd", linewidth=1)
            ax.text(1.0, y + 0.5, content, fontsize=9, color="#555555", va="top")

    fig.suptitle("Example Capstone Project Briefs", fontsize=16,
                 fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L20_project_briefs.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_ethics_checklist():
    """Decision tree for ethical spatial analysis."""
    fig, ax = plt.subplots(figsize=(12, 8))
    ax.set_xlim(0, 12)
    ax.set_ylim(0, 10)
    ax.axis("off")

    # Decision nodes
    nodes = [
        (6, 9.0, "Does your analysis\nuse personal or\nsensitive data?", BLUE, 2.2, 0.8),
        (3, 7.0, "Have you obtained\nappropriate consent\nand ethics approval?", RED, 2.0, 0.7),
        (9, 7.0, "Could results be used\nto disadvantage a\ncommunity or group?", "#e85d04", 2.0, 0.7),
        (1.5, 5.0, "Apply data\nsovereignty\nprinciples", "#2d6a4f", 1.8, 0.6),
        (4.5, 5.0, "Proceed with\nprivacy safeguards\n(aggregation, masking)", TEAL, 2.0, 0.6),
        (7.5, 5.0, "Conduct bias\nassessment of\ninput data & model", "#6f42c1", 2.0, 0.6),
        (10.5, 5.0, "Document\nlimitations and\nuncertainties", "#555555", 2.0, 0.6),
        (3, 3.0, "Is Maori data or\nland involved?", BLUE, 2.0, 0.7),
        (9, 3.0, "Have you engaged\nwith affected\ncommunities?", RED, 2.0, 0.7),
        (3, 1.0, "Apply kaitiakitanga\nprinciples, consult\nmana whenua", "#2d6a4f", 2.2, 0.6),
        (9, 1.0, "Include community\nperspectives in\nanalysis design", TEAL, 2.2, 0.6),
    ]

    for x, y, text, color, w, h in nodes:
        box = FancyBboxPatch((x - w / 2, y - h), w, 2 * h,
                             boxstyle="round,pad=0.1", facecolor=color, alpha=0.85,
                             edgecolor="white", linewidth=2)
        ax.add_patch(box)
        ax.text(x, y, text, ha="center", va="center", fontsize=8,
                fontweight="bold", color="white", linespacing=1.2)

    # Arrows with labels
    arrow_defs = [
        (6, 8.2, 3, 7.7, "Yes"),
        (6, 8.2, 9, 7.7, "Always\nask"),
        (3, 6.3, 1.5, 5.6, "No"),
        (3, 6.3, 4.5, 5.6, "Yes"),
        (9, 6.3, 7.5, 5.6, "Yes"),
        (9, 6.3, 10.5, 5.6, "Always"),
        (3, 4.4, 3, 3.7, ""),
        (9, 4.4, 9, 3.7, ""),
        (3, 2.3, 3, 1.6, "Yes"),
        (9, 2.3, 9, 1.6, "No"),
    ]

    for x1, y1, x2, y2, label in arrow_defs:
        ax.annotate("", xy=(x2, y2), xytext=(x1, y1),
                     arrowprops=dict(arrowstyle="-|>", color="#888888", lw=1.5))
        if label:
            mx, my = (x1 + x2) / 2 + 0.2, (y1 + y2) / 2
            ax.text(mx, my, label, fontsize=7, color="#888888", ha="left", va="center",
                    fontstyle="italic")

    ax.set_title("Ethics Checklist for Spatial Analysis", fontsize=16,
                 fontweight="bold", color=BLUE, pad=15)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L20_ethics_checklist.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


# Generate all figures
print("Generating L20 figures...")
fig_pipeline_design()
print("  L20_pipeline_design.png")
fig_course_techniques()
print("  L20_course_techniques.png")
fig_project_briefs()
print("  L20_project_briefs.png")
fig_ethics_checklist()
print("  L20_ethics_checklist.png")
print("All L20 figures generated.\n")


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

# ── Slide 1: Title Slide ─────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 0.8, 11.5, 0.8, "MODULE 5 — INTEGRATION & SUSTAINABILITY", font_size=20,
            bold=True, color="#aabbc8", alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 1.6, 11.5, 1.2, "Capstone Project Workshop",
            font_size=44, bold=True, color=WHITE, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 3.4, 11.5, 1.0,
            "L20 — Pipeline Design, Project Briefs, Ethics & Getting Started",
            font_size=28, color=TEAL, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 5.0, 11.5, 0.5,
            "University of Canterbury  |  Te Whare Wananga o Waitaha",
            font_size=14, color="#667788")
add_textbox(sl, 0.8, 5.6, 11.5, 0.5,
            "400/600-level  |  Final Lecture",
            font_size=14, color="#667788")
add_notes(sl,
    "This is the final lecture of the course. It is workshop-style rather than\n"
    "a traditional lecture. The goal is to get students started on their capstone project.\n"
    "Structure of today:\n"
    "1. Review of course techniques (what tools do you have?)\n"
    "2. End-to-end pipeline design (how to structure a project)\n"
    "3. Example project briefs (inspiration)\n"
    "4. Ethics checklist (responsibility)\n"
    "5. Worked mini-example (reference implementation)\n"
    "6. Workshop time (students begin their project with instructor support)")


# ── Slide 2: Learning Objectives ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Learning Objectives")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.0)
add_para(tf, "By the end of this session, you will be able to:", font_size=20, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1.  Design an end-to-end spatial analytics pipeline that integrates "
             "at least 3 techniques from the course",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2.  Select appropriate tools and methods for each stage of a spatial "
             "problem (data, analysis, output)",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3.  Apply an ethics checklist covering data sovereignty, privacy, "
             "bias, and kaitiakitanga to your project design",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "4.  Write a project proposal scoping document (Part A of the capstone)",
         font_size=18, color="#555555")

add_notes(sl,
    "These objectives directly map to the capstone assessment:\n"
    "1 -> Part B (implementation)\n"
    "2 -> Part B (tool selection)\n"
    "3 -> Part C (reflective report)\n"
    "4 -> Part A (proposal)\n"
    "Students leave today with a draft proposal and a started notebook.")


# ── Slide 3: Course Techniques Review ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Your Toolkit: 20 Lectures of Spatial Skills",
              "Which module/technique solves which type of problem?")
add_image(sl, os.path.join(FIG_DIR, "L20_course_techniques.png"), 0.5, 1.3, width=12.3)

add_notes(sl,
    "Spend 3-5 minutes reviewing the matrix with students.\n"
    "Key point: the capstone must integrate at least 3 techniques.\n"
    "Walk through examples:\n"
    "- Flood dashboard: M1 (maps), M2 (DEM/RS data), M4 (ML susceptibility), M5 (vulnerability)\n"
    "- Ag monitoring: M1 (automated maps), M2 (Sentinel time series), M4 (classification)\n"
    "- Infrastructure siting: M1 (maps), M3 (geoprocessing), M5 (MCDA + sustainability)\n"
    "Ask students: which techniques have you found most useful? Which do you want to\n"
    "use in your capstone?")


# ── Slide 4: Pipeline Design ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "End-to-End Pipeline Design",
              "Breaking a spatial problem into stages")
add_image(sl, os.path.join(FIG_DIR, "L20_pipeline_design.png"), 0.3, 1.3, width=12.7)

tf = add_rich_textbox(sl, 0.8, 5.5, 11.5, 1.5)
add_para(tf, "Your capstone should follow this pattern: data in -> processing -> analysis -> output",
         font_size=17, bold=True, color=BLUE)
add_para(tf, "Every stage should be reproducible — rerun the notebook and get the same results.",
         font_size=16, color="#555555")

add_notes(sl,
    "The pipeline diagram shows how the modules fit together in a real project.\n"
    "Key design principles:\n"
    "1. Data acquisition: where does your data come from? Can you automate the download?\n"
    "2. Processing: what cleaning, reprojection, resampling is needed?\n"
    "3. Analysis: what spatial operations, ML models, or indices will you compute?\n"
    "4. Output: static maps, interactive maps, tables, or all three?\n"
    "The notebook is the pipeline. Each cell is a stage. Markdown cells document why.\n"
    "Emphasise: 'If I can run your notebook from top to bottom and get the same\n"
    "results, your pipeline is reproducible.'")


# ── Slide 5: Scoping a Spatial Problem ───────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Scoping a Spatial Problem",
              "The 5 questions every project must answer")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "1. What is the spatial problem?", font_size=18, bold=True, color=BLUE)
add_para(tf, "   Define clearly: what decision needs spatial information?",
         font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "2. What data do you need?", font_size=18, bold=True, color=BLUE)
add_para(tf, "   Sources, formats, spatial extent, temporal range, access method",
         font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "3. What analysis methods will you use?", font_size=18, bold=True, color=BLUE)
add_para(tf, "   Match methods to problem type (classification, overlay, MCDA, ...)",
         font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "4. What are the expected outputs?", font_size=18, bold=True, color=BLUE)
add_para(tf, "   Maps, dashboards, tables, recommendations",
         font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "5. Who is the audience?", font_size=18, bold=True, color=BLUE)
add_para(tf, "   Council planner? Emergency manager? Community group?",
         font_size=15, color="#555555")

tf2 = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf2, "Project proposal template:", font_size=18, bold=True, color=DARK)
add_para(tf2, "", font_size=6)
add_para(tf2, "Title:", font_size=16, bold=True, color="#555555")
add_para(tf2, "  [Descriptive project name]", font_size=14, color="#888888")
add_para(tf2, "", font_size=4)
add_para(tf2, "Problem statement:", font_size=16, bold=True, color="#555555")
add_para(tf2, "  2-3 sentences defining the spatial problem", font_size=14, color="#888888")
add_para(tf2, "", font_size=4)
add_para(tf2, "Data sources:", font_size=16, bold=True, color="#555555")
add_para(tf2, "  List with access method for each", font_size=14, color="#888888")
add_para(tf2, "", font_size=4)
add_para(tf2, "Methods:", font_size=16, bold=True, color="#555555")
add_para(tf2, "  Which techniques from which modules?", font_size=14, color="#888888")
add_para(tf2, "", font_size=4)
add_para(tf2, "Expected outputs:", font_size=16, bold=True, color="#555555")
add_para(tf2, "  Maps, metrics, interactive elements", font_size=14, color="#888888")
add_para(tf2, "", font_size=4)
add_para(tf2, "Ethical considerations:", font_size=16, bold=True, color="#555555")
add_para(tf2, "  Data sovereignty, bias, privacy, kaitiakitanga", font_size=14, color="#888888")
add_para(tf2, "", font_size=10)
add_para(tf2, "This template IS Part A of Assignment 5 (20%)",
         font_size=17, bold=True, color=RED)

add_notes(sl,
    "Give students 5 minutes to sketch answers to the 5 questions for their project idea.\n"
    "Then pair up and peer-review each other's scoping.\n"
    "Key coaching points:\n"
    "- Problem must be specific enough to implement in 2 weeks.\n"
    "- Data must be accessible (public, synthetic, or provided).\n"
    "- Methods must integrate at least 3 course techniques.\n"
    "- Output must include at least one map.\n"
    "- Ethics section is not optional — it is 30% of the final grade.")


# ── Slide 6: Example Project Briefs ─────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Example Capstone Project Briefs",
              "Choose one of these or propose your own")
add_image(sl, os.path.join(FIG_DIR, "L20_project_briefs.png"), 0.3, 1.2, width=12.7)

add_notes(sl,
    "Present the three example briefs. Students can choose one of these or\n"
    "propose their own (subject to instructor approval).\n"
    "Brief 1 - Flood Risk Dashboard: combines terrain (M3), ML susceptibility (M4),\n"
    "  social vulnerability (L18), and interactive mapping (M1 L3).\n"
    "Brief 2 - Agricultural Monitoring: combines remote sensing (M2), time series,\n"
    "  vegetation classification (M4), and automated map production (M1 L4).\n"
    "Brief 3 - Infrastructure Siting: combines MCDA (L19), carbon analysis (L17),\n"
    "  sustainability constraints (M5), and scenario comparison.\n"
    "Encourage students who want to propose their own to discuss with the instructor today.")


# ── Slide 7: Brief 1 — Flood Risk Dashboard ─────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Brief 1: Canterbury Flood Risk Dashboard")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Problem:", font_size=18, bold=True, color=BLUE)
add_para(tf, "Greater Christchurch faces increasing flood risk from climate change. "
             "Emergency managers need a tool to identify areas with high physical "
             "exposure AND high social vulnerability.",
         font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Pipeline:", font_size=18, bold=True, color=BLUE)
add_para(tf, "1. Terrain analysis: slope, flow accumulation from DEM", font_size=15, color="#555555")
add_para(tf, "2. ML flood susceptibility: random forest classifier", font_size=15, color="#555555")
add_para(tf, "3. Social vulnerability index: census-based (L18 pattern)", font_size=15, color="#555555")
add_para(tf, "4. Composite risk = susceptibility x vulnerability", font_size=15, color="#555555")
add_para(tf, "5. Interactive Folium map with risk scores per meshblock", font_size=15, color="#555555")

tf2 = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf2, "Data sources:", font_size=17, bold=True, color=DARK)
add_para(tf2, "  - Canterbury LiDAR DEM (LINZ)", font_size=15, color="#555555")
add_para(tf2, "  - Census 2018 meshblock data (Stats NZ)", font_size=15, color="#555555")
add_para(tf2, "  - Historical flood extent polygons (ECAN)", font_size=15, color="#555555")
add_para(tf2, "  - Infrastructure locations (LINZ)", font_size=15, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Techniques used:", font_size=17, bold=True, color=DARK)
add_para(tf2, "  M1: programmatic mapping + interactive output", font_size=15, color=TEAL)
add_para(tf2, "  M3: terrain analysis, geoprocessing", font_size=15, color=TEAL)
add_para(tf2, "  M4: random forest classification", font_size=15, color=TEAL)
add_para(tf2, "  M5: social vulnerability, composite index", font_size=15, color=TEAL)
add_para(tf2, "", font_size=8)
add_para(tf2, "Ethics:", font_size=17, bold=True, color=RED)
add_para(tf2, "  - Census data aggregation to protect individual privacy",
         font_size=14, color="#555555")
add_para(tf2, "  - Communicating uncertainty in ML predictions", font_size=14, color="#555555")
add_para(tf2, "  - Equity implications of risk mapping", font_size=14, color="#555555")

add_notes(sl,
    "Walk through this brief in detail as a model for what a good proposal looks like.\n"
    "Note how each pipeline stage maps to a specific module technique.\n"
    "The ethical considerations are not an afterthought — they are integral.\n"
    "Students choosing this brief can use the Lab 20 worked example as a starting point.")


# ── Slide 8: Brief 2 — Agricultural Monitoring ──────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Brief 2: Agricultural Land Monitoring System")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Problem:", font_size=18, bold=True, color="#2d6a4f")
add_para(tf, "Canterbury farmers and regional council need automated monitoring of "
             "vegetation health across agricultural land to detect drought stress, "
             "land use change, and crop performance.",
         font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Pipeline:", font_size=18, bold=True, color="#2d6a4f")
add_para(tf, "1. Sentinel-2 NDVI time series (cloud-processed)", font_size=15, color="#555555")
add_para(tf, "2. Land cover classification (supervised ML)", font_size=15, color="#555555")
add_para(tf, "3. Change detection: NDVI anomaly from baseline", font_size=15, color="#555555")
add_para(tf, "4. Automated monthly report generation", font_size=15, color="#555555")
add_para(tf, "5. Static maps + summary statistics per district", font_size=15, color="#555555")

tf2 = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf2, "Techniques used:", font_size=17, bold=True, color=DARK)
add_para(tf2, "  M1: automated map production (L4 pattern)", font_size=15, color=TEAL)
add_para(tf2, "  M2: satellite imagery, cloud processing", font_size=15, color=TEAL)
add_para(tf2, "  M4: supervised classification", font_size=15, color=TEAL)
add_para(tf2, "", font_size=8)
add_para(tf2, "Extension opportunities:", font_size=17, bold=True, color=DARK)
add_para(tf2, "  - Link to climate data for drought correlation",
         font_size=15, color="#555555")
add_para(tf2, "  - Carbon sequestration estimates from vegetation change",
         font_size=15, color="#555555")
add_para(tf2, "  - Interactive time slider map", font_size=15, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Ethics:", font_size=17, bold=True, color=RED)
add_para(tf2, "  - Farm-level data privacy (aggregate to district)",
         font_size=14, color="#555555")
add_para(tf2, "  - Potential misuse for land valuation or compliance",
         font_size=14, color="#555555")
add_para(tf2, "  - Maori land trust considerations", font_size=14, color="#555555")

add_notes(sl,
    "This brief suits students with strong M2 (remote sensing) skills.\n"
    "The time series element is powerful — showing change over time.\n"
    "Synthetic version: students can create a synthetic NDVI time series for\n"
    "the Canterbury plains and simulate drought conditions.\n"
    "Real version: requires Sentinel-2 access via GEE or Planetary Computer.")


# ── Slide 9: Brief 3 — Infrastructure Siting ────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Brief 3: Infrastructure Siting Optimisation")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Problem:", font_size=18, bold=True, color=RED)
add_para(tf, "Regional council needs to identify optimal locations for new renewable "
             "energy infrastructure (solar or wind) considering environmental, economic, "
             "social, and cultural constraints.",
         font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Pipeline:", font_size=18, bold=True, color=RED)
add_para(tf, "1. Create criteria layers from DEM, land cover, networks", font_size=15, color="#555555")
add_para(tf, "2. Apply AHP weights with consistency checking (L19)", font_size=15, color="#555555")
add_para(tf, "3. Run MCDA weighted overlay", font_size=15, color="#555555")
add_para(tf, "4. Carbon analysis: lifecycle emissions by site (L17)", font_size=15, color="#555555")
add_para(tf, "5. Scenario comparison with stakeholder weight sets", font_size=15, color="#555555")
add_para(tf, "6. Sensitivity analysis and recommendation report", font_size=15, color="#555555")

tf2 = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf2, "Techniques used:", font_size=17, bold=True, color=DARK)
add_para(tf2, "  M1: static cartographic output", font_size=15, color=TEAL)
add_para(tf2, "  M3: geoprocessing, distance calculations", font_size=15, color=TEAL)
add_para(tf2, "  M5: MCDA, AHP, carbon analysis, sustainability", font_size=15, color=TEAL)
add_para(tf2, "", font_size=8)
add_para(tf2, "Extension opportunities:", font_size=17, bold=True, color=DARK)
add_para(tf2, "  - ML for terrain classification to supplement DEM",
         font_size=15, color="#555555")
add_para(tf2, "  - Interactive scenario explorer (Folium + widgets)",
         font_size=15, color="#555555")
add_para(tf2, "  - Monte Carlo sensitivity analysis", font_size=15, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Ethics:", font_size=17, bold=True, color=RED)
add_para(tf2, "  - Wahi tapu as absolute constraints (not weighted factors)",
         font_size=14, color="#555555")
add_para(tf2, "  - Visual impact on landscape values", font_size=14, color="#555555")
add_para(tf2, "  - Community engagement in weight setting", font_size=14, color="#555555")
add_para(tf2, "  - Data sovereignty for Maori land data", font_size=14, color="#555555")

add_notes(sl,
    "This brief builds directly on L19 MCDA content and L17 sustainability analysis.\n"
    "It is perhaps the most directly applicable to NZ planning practice.\n"
    "Students choosing this brief have a strong foundation from this week's lectures.\n"
    "The ethics section is particularly important here — infrastructure siting\n"
    "has real impacts on communities and must involve genuine consultation.")


# ── Slide 10: Ethics Checklist ───────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Ethics Checklist for Spatial Analysis",
              "Every project must address these considerations")
add_image(sl, os.path.join(FIG_DIR, "L20_ethics_checklist.png"), 1.5, 1.2, width=10.3)

add_notes(sl,
    "Walk through the ethics decision tree:\n"
    "1. Does your analysis use personal or sensitive data? -> consent, aggregation.\n"
    "2. Could results disadvantage a community? -> bias assessment, limitations.\n"
    "3. Is Maori data or land involved? -> kaitiakitanga, mana whenua consultation.\n"
    "4. Have you engaged with affected communities? -> participatory design.\n"
    "These are not hypothetical — every spatial analysis in NZ has these dimensions.\n"
    "Part C of the capstone (30%) requires an 800-word ethical analysis.\n"
    "Students who treat this superficially will lose significant marks.")


# ── Slide 11: Data Sovereignty ───────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Data Sovereignty and Kaitiakitanga",
              "Ethical obligations specific to NZ spatial analysis")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Te Mana Raraunga — Maori Data Sovereignty Network:",
         font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Maori data includes data about Maori people, resources, "
             "environments, and knowledge systems.",
         font_size=16, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Principles:", font_size=17, bold=True, color=BLUE)
add_para(tf, "  Rangatiratanga — right to make decisions about Maori data",
         font_size=15, color="#555555")
add_para(tf, "  Whakapapa — data has genealogical connections and obligations",
         font_size=15, color="#555555")
add_para(tf, "  Whanaungatanga — data exists within relationships",
         font_size=15, color="#555555")
add_para(tf, "  Kotahitanga — collective benefit, not just individual gain",
         font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "For your capstone:", font_size=17, bold=True, color=RED)
add_para(tf, "  - Acknowledge when your data intersects with Maori interests",
         font_size=15, color="#555555")
add_para(tf, "  - State what consultation would be needed in a real project",
         font_size=15, color="#555555")
add_para(tf, "  - Identify limitations of applying Western spatial frameworks",
         font_size=15, color="#555555")

tf2 = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf2, "Kaitiakitanga in spatial analysis:", font_size=18, bold=True, color=DARK)
add_para(tf2, "", font_size=6)
add_para(tf2, "Kaitiakitanga means guardianship and stewardship, not ownership.",
         font_size=16, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "Applied to GIS:", font_size=17, bold=True, color=BLUE)
add_para(tf2, "  - Spatial analysis should serve the health of the land and water",
         font_size=15, color="#555555")
add_para(tf2, "  - Environmental outcomes cannot be fully traded off against economic ones",
         font_size=15, color="#555555")
add_para(tf2, "  - Long-term impacts matter more than short-term optimisation",
         font_size=15, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "This challenges the MCDA framework:", font_size=17, bold=True, color=RED)
add_para(tf2, "  - Weighted overlay assumes commensurability", font_size=15, color="#555555")
add_para(tf2, "  - Some values are not reducible to a 0-1 scale", font_size=15, color="#555555")
add_para(tf2, "  - The 'optimal' solution may not be the 'right' one", font_size=15, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Professional expectation: acknowledge these tensions in your analysis. "
              "A thoughtful reflection is better than ignoring the issue.",
         font_size=15, bold=True, color=BLUE)

add_notes(sl,
    "This slide connects L18's environmental justice themes to the capstone project.\n"
    "Students do not need to solve these challenges — they need to acknowledge them.\n"
    "A strong Part C will:\n"
    "- Name the specific data sovereignty implications of the project.\n"
    "- Describe what consultation would be appropriate in a real-world version.\n"
    "- Identify where the MCDA/ML framework has limitations.\n"
    "- Propose how the analysis could be adapted to be more culturally appropriate.\n"
    "A weak Part C will: ignore these issues or treat them as a checkbox.")


# ── Slide 12: Worked Example Introduction ────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Worked Example: Flood Exposure Mini-Project",
              "A complete reference implementation you can use as a template")

tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "The Lab 20 notebook contains a complete worked mini-project that demonstrates "
             "how a capstone should be structured.", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "It combines:", font_size=18, bold=True, color=BLUE)
add_para(tf, "  1. Synthetic terrain data -> flood susceptibility probability (L15-16 ML pattern)",
         font_size=16, color="#555555")
add_para(tf, "  2. Census-based social vulnerability index (L18 pattern)", font_size=16, color="#555555")
add_para(tf, "  3. Composite flood exposure risk = susceptibility x vulnerability",
         font_size=16, color="#555555")
add_para(tf, "  4. Interactive Folium map output (L3 pattern)", font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Use this as a reference for:", font_size=18, bold=True, color=BLUE)
add_para(tf, "  - Notebook structure (problem -> data -> analysis -> output -> reflection)",
         font_size=16, color="#555555")
add_para(tf, "  - Code patterns for combining multiple analysis types", font_size=16, color="#555555")
add_para(tf, "  - Level of documentation expected in markdown cells", font_size=16, color="#555555")
add_para(tf, "  - How to integrate ethical reflection into a technical notebook", font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Important: do not just copy this example. Your capstone must demonstrate "
             "original problem-solving.",
         font_size=17, bold=True, color=RED)

add_notes(sl,
    "The worked example is in the Lab 20 notebook. Walk through it briefly to show\n"
    "the overall structure, then let students explore it on their own.\n"
    "Key pedagogical point: the example shows WHAT a capstone looks like,\n"
    "not WHAT their capstone should be about. They need to solve their own problem.\n"
    "The example is deliberately smaller than the full capstone (3 techniques\n"
    "rather than the minimum 3 from different modules, and synthetic data only).")


# ── Slide 13: Project Planning Activity ──────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_title_bar(sl, "Workshop Activity 1: Project Planning (15 min)")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Individual work (10 min):", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "1. Choose a project topic:", font_size=17, color="#555555")
add_para(tf, "   - One of the three example briefs, OR", font_size=15, color="#888888")
add_para(tf, "   - Your own proposal (check with instructor)", font_size=15, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "2. Draft answers to the 5 scoping questions:", font_size=17, color="#555555")
add_para(tf, "   - Problem statement", font_size=15, color="#888888")
add_para(tf, "   - Data sources", font_size=15, color="#888888")
add_para(tf, "   - Methods (which 3+ techniques?)", font_size=15, color="#888888")
add_para(tf, "   - Expected outputs", font_size=15, color="#888888")
add_para(tf, "   - Ethical considerations", font_size=15, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "3. Identify your biggest uncertainty", font_size=17, color="#555555")
add_para(tf, "   What are you least sure about? Data access? Method? Scope?",
         font_size=15, color="#888888")

tf2 = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf2, "Peer review (5 min):", font_size=18, bold=True, color=DARK)
add_para(tf2, "", font_size=6)
add_para(tf2, "Pair up and review each other's scoping.", font_size=17, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "Reviewer checklist:", font_size=17, bold=True, color=RED)
add_para(tf2, "  Is the problem specific enough to implement in 2 weeks?",
         font_size=15, color="#555555")
add_para(tf2, "  Are the data sources accessible?", font_size=15, color="#555555")
add_para(tf2, "  Does it integrate at least 3 course techniques?", font_size=15, color="#555555")
add_para(tf2, "  Is the scope realistic for 1 Jupyter notebook?", font_size=15, color="#555555")
add_para(tf2, "  Are ethical considerations addressed substantively?",
         font_size=15, color="#555555")
add_para(tf2, "", font_size=10)
add_para(tf2, "Common pitfall: scope too large", font_size=17, bold=True, color=RED)
add_para(tf2, "It is better to do a focused analysis well than a broad analysis poorly. "
              "Your notebook should run from top to bottom without errors.",
         font_size=15, color="#555555")

add_notes(sl,
    "Facilitate the activity:\n"
    "- 10 minutes individual work. Circulate and help students who are stuck.\n"
    "- 5 minutes peer review in pairs. Ask reviewers to be constructively critical.\n"
    "Common issues to watch for:\n"
    "- Scope too large ('analyse all of NZ'). Help them narrow to Canterbury/Christchurch.\n"
    "- Vague problem ('look at environmental data'). Push for specific decision.\n"
    "- Data not accessible. Help them identify synthetic alternatives.\n"
    "- Missing ethics. Remind them it is 30% of the grade.\n"
    "After the activity, ask 2-3 students to share their project idea briefly.")


# ── Slide 14: Capstone Assessment Structure ──────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Assignment 5: Capstone Integration Project",
              "Due: End of Week 12 (2 weeks after module ends)")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Part A — Project Proposal (20%)", font_size=20, bold=True, color=BLUE)
add_para(tf, "1-page scoping document", font_size=15, color="#555555")
add_para(tf, "Problem, data, methods, outputs, ethics", font_size=15, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Part B — Implementation (50%)", font_size=20, bold=True, color=BLUE)
add_para(tf, "Jupyter notebook with end-to-end pipeline", font_size=15, color="#555555")
add_para(tf, "Integrates at least 3 course techniques", font_size=15, color="#555555")
add_para(tf, "Must run from top to bottom without errors", font_size=15, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Part C — Reflective Report (30%)", font_size=20, bold=True, color=BLUE)
add_para(tf, "800-word ethical and analytical reflection", font_size=15, color="#555555")
add_para(tf, "What the analysis reveals, limitations, ethics", font_size=15, color="#555555")

tf2 = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf2, "Rubric highlights:", font_size=18, bold=True, color=DARK)
add_para(tf2, "", font_size=6)
add_para(tf2, "Excellent (A):", font_size=16, bold=True, color="#2d6a4f")
add_para(tf2, "  Elegant pipeline, strong integration, original insight,",
         font_size=14, color="#555555")
add_para(tf2, "  thoughtful ethics, professional communication", font_size=14, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "Good (B):", font_size=16, bold=True, color=TEAL)
add_para(tf2, "  Working pipeline, adequate integration, competent",
         font_size=14, color="#555555")
add_para(tf2, "  execution, ethics addressed", font_size=14, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "Adequate (C):", font_size=16, bold=True, color="#e85d04")
add_para(tf2, "  Pipeline runs but has gaps, minimal integration,",
         font_size=14, color="#555555")
add_para(tf2, "  superficial ethics", font_size=14, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "Inadequate (D/fail):", font_size=16, bold=True, color=RED)
add_para(tf2, "  Pipeline does not run, fewer than 3 techniques,",
         font_size=14, color="#555555")
add_para(tf2, "  no ethical analysis", font_size=14, color="#555555")
add_para(tf2, "", font_size=10)
add_para(tf2, "AI policy: same as M1 + oral demo (5 min) to verify understanding",
         font_size=15, bold=True, color=RED)

add_notes(sl,
    "Walk through the assessment structure clearly.\n"
    "Key messages:\n"
    "- Part A is due with the final submission but should be drafted TODAY.\n"
    "- Part B: the notebook must actually run. Students should test this.\n"
    "- Part C: 800 words is about 2 pages. Quality over quantity.\n"
    "- AI policy: students may use AI tools for code assistance but must be able to\n"
    "  explain their work in a 5-minute oral demo/presentation.\n"
    "- The oral component is to verify understanding, not to penalise AI use.\n"
    "Remind students: the rubric is in the assignment document on Learn.")


# ── Slide 15: Workshop Activity 2 ───────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_title_bar(sl, "Workshop Activity 2: Start Your Capstone (30 min)")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Open the Lab 20 notebook template.", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "The template has 5 sections:", font_size=17, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "1. Problem Statement", font_size=17, color=BLUE)
add_para(tf, "   Fill in your problem definition from Activity 1", font_size=14, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "2. Data Sources", font_size=17, color=BLUE)
add_para(tf, "   Write code to load or create your data", font_size=14, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "3. Analysis Pipeline", font_size=17, color=BLUE)
add_para(tf, "   Skeleton functions — fill in docstrings, start implementing",
         font_size=14, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "4. Results & Visualisation", font_size=17, color=BLUE)
add_para(tf, "   Placeholder for maps and outputs", font_size=14, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "5. Reflection", font_size=17, color=BLUE)
add_para(tf, "   Start your ethical analysis draft", font_size=14, color="#888888")

tf2 = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf2, "Today's goal:", font_size=18, bold=True, color=RED)
add_para(tf2, "", font_size=6)
add_para(tf2, "Leave today with:", font_size=17, color="#555555")
add_para(tf2, "  1. A filled-in problem statement", font_size=16, color="#555555")
add_para(tf2, "  2. At least one working data loading cell", font_size=16, color="#555555")
add_para(tf2, "  3. Function signatures for your analysis pipeline",
         font_size=16, color="#555555")
add_para(tf2, "  4. A list of ethical considerations to address",
         font_size=16, color="#555555")
add_para(tf2, "", font_size=10)
add_para(tf2, "Use the worked example as a reference.", font_size=17, bold=True, color=BLUE)
add_para(tf2, "", font_size=6)
add_para(tf2, "The instructor and tutors are available to help.", font_size=17, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Stuck? Try:", font_size=17, bold=True, color=DARK)
add_para(tf2, "  - Start with synthetic data (you can add real data later)",
         font_size=15, color="#555555")
add_para(tf2, "  - Copy a pattern from a previous lab and modify it",
         font_size=15, color="#555555")
add_para(tf2, "  - Ask a peer — explaining your problem often clarifies it",
         font_size=15, color="#555555")

add_notes(sl,
    "This is the main workshop time. Circulate actively.\n"
    "Priority coaching:\n"
    "1. Students who have not chosen a topic yet — help them pick one.\n"
    "2. Students stuck on data — help them create synthetic alternatives.\n"
    "3. Students with good ideas but unrealistic scope — help them narrow.\n"
    "4. Students who are already coding — let them go, check in briefly.\n"
    "The goal is that NO student leaves without a started notebook.")


# ── Slide 16: Tips for Success ───────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Tips for a Successful Capstone")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Technical tips:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Start with synthetic data, then optionally add real data later",
         font_size=16, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Use functions, not long procedural cells", font_size=16, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Test each stage independently before combining", font_size=16, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Restart kernel and run all cells before submitting", font_size=16, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Use markdown cells to document your reasoning", font_size=16, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Version control your notebook (git)", font_size=16, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Include error handling for robustness", font_size=16, color="#555555")

tf2 = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf2, "Communication tips:", font_size=18, bold=True, color=DARK)
add_para(tf2, "", font_size=6)
add_para(tf2, "Every map needs a title, legend, and source attribution",
         font_size=16, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "Write for your audience (council planner, not GIS expert)",
         font_size=16, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "Show limitations, not just results", font_size=16, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "Use consistent colour schemes across maps", font_size=16, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "Quantify uncertainty where possible", font_size=16, color="#555555")
add_para(tf2, "", font_size=10)
add_para(tf2, "For the oral demo:", font_size=18, bold=True, color=RED)
add_para(tf2, "", font_size=4)
add_para(tf2, "Be ready to explain WHY you made each design choice",
         font_size=16, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "Know your code — be able to modify it on the spot",
         font_size=16, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "Understand the limitations of your approach",
         font_size=16, color="#555555")

add_notes(sl,
    "Practical advice based on common mistakes from previous years.\n"
    "Emphasise:\n"
    "- 'Restart and run all' is the #1 thing to do before submission.\n"
    "- Synthetic data is FINE. The assessment is about pipeline design and integration,\n"
    "  not about having 'real' data. Using synthetic data shows you understand the methods.\n"
    "- The oral demo is 5 minutes. They should be able to walk through their notebook,\n"
    "  explain each stage, and answer basic questions about their methodology.\n"
    "- If they used AI to generate code, they must understand what it does.")


# ── Slide 17: Course Wrap-Up ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Course Wrap-Up: From L1 to L20")

tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Where you started:", font_size=20, bold=True, color="#888888")
add_para(tf, "  L1: your first programmatic map with geopandas and matplotlib",
         font_size=17, color="#888888")
add_para(tf, "", font_size=8)
add_para(tf, "Where you are now:", font_size=20, bold=True, color=BLUE)
add_para(tf, "  You can build an end-to-end spatial analytics pipeline that:",
         font_size=17, color=DARK)
add_para(tf, "", font_size=4)
add_para(tf, "    - Accesses data from cloud platforms and APIs (M2)",
         font_size=16, color="#555555")
add_para(tf, "    - Processes satellite imagery and terrain data (M2, M3)",
         font_size=16, color="#555555")
add_para(tf, "    - Applies machine learning for spatial prediction (M4)",
         font_size=16, color="#555555")
add_para(tf, "    - Conducts multi-criteria decision analysis (M5)",
         font_size=16, color="#555555")
add_para(tf, "    - Produces publication-quality maps and interactive dashboards (M1)",
         font_size=16, color="#555555")
add_para(tf, "    - Integrates sustainability and ethical analysis (M5)",
         font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "These are industry-ready skills. The spatial analytics pipeline you build "
             "for your capstone is the kind of work that consultancies, councils, and "
             "research groups do every day.",
         font_size=17, bold=True, color=BLUE)
add_para(tf, "", font_size=8)
add_para(tf, "Good luck with your capstone projects.",
         font_size=20, bold=True, color=DARK)

add_notes(sl,
    "End on a high note. Students have come a long way.\n"
    "Remind them of the journey:\n"
    "- L1: 'Hello world' of programmatic mapping.\n"
    "- L20: designing complete spatial analytics pipelines.\n"
    "- Along the way: cloud computing, remote sensing, ML, sustainability, ethics.\n"
    "These are genuinely valuable professional skills.\n"
    "Encourage them to put their capstone on GitHub as a portfolio piece.\n"
    "Final reminders:\n"
    "- Capstone due end of Week 12.\n"
    "- Oral demos will be scheduled in Week 12.\n"
    "- Office hours available for project help.\n"
    "Thank the students for their engagement throughout the course.")


# ── Slide 18: Final Slide ───────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.5, 11.5, 1.5, "Thank You", font_size=48,
            bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 3.5, 11.5, 1.0,
            "Advanced GIS — Integration & Sustainability",
            font_size=24, color=TEAL, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 4.8, 11.5, 0.5,
            "University of Canterbury  |  Te Whare Wananga o Waitaha",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 5.5, 11.5, 0.8,
            "Capstone due: End of Week 12  |  Oral demos: Week 12  |  Questions: office hours",
            font_size=16, color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Final slide. Leave this up while students continue working.\n"
    "Key reminders on screen: due date, oral demo timing, office hours.\n"
    "Be available for questions during the remaining workshop time.")


# ════════════════════════════════════════════════════════════════════════════
# SAVE
# ════════════════════════════════════════════════════════════════════════════

out_path = os.path.join(SCRIPT_DIR, "L20_Capstone_Workshop.pptx")
prs.save(out_path)
print(f"Saved: {out_path}")
print(f"Total slides: {len(prs.slides)}")
