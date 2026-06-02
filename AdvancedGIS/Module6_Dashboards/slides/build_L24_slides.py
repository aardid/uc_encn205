"""
Build Lecture 24: Project Showcase & Peer Review
Advanced GIS Module — Spatial Dashboards & Web Applications (400/600-level)

Generates:
  - Figures as PNG in slides/figures/L24_*.png
  - PowerPoint: slides/L24_Project_Showcase.pptx (~18 slides)

Prerequisites: Students completed M1-M6, L21-L23. This is the final lecture —
a showcase and synthesis session.
"""

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch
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

def fig_course_synthesis():
    """Flowchart connecting all 6 modules into a complete workflow."""
    fig, ax = plt.subplots(figsize=(16, 8))
    ax.set_xlim(0, 16)
    ax.set_ylim(0, 9)
    ax.axis("off")

    # Module boxes — arranged in two rows showing progression
    modules = [
        # Row 1: Foundation modules
        (2.0, 7.0, "Module 1\nMap Generation", BLUE,
         "Programmatic cartography\nInteractive web maps\nAutomated production"),
        (6.0, 7.0, "Module 2\nCloud GIS", TEAL,
         "Earth Engine\nSpatial databases\nReproducible pipelines"),
        (10.0, 7.0, "Module 3\nRemote Sensing", "#e85d04",
         "Satellite imagery\nSpectral indices\nChange detection"),
        # Row 2: Advanced modules
        (2.0, 4.0, "Module 4\nSpatial ML", "#6f42c1",
         "Classification\nRegression\nValidation"),
        (6.0, 4.0, "Module 5\nIntegration", "#2d6a4f",
         "Sustainability analysis\nMCDA & vulnerability\nCapstone workshop"),
        (10.0, 4.0, "Module 6\nDashboards", RED,
         "Streamlit apps\nReal-time data\nDeployment"),
    ]

    for x, y, label, color, desc in modules:
        box = FancyBboxPatch((x - 1.5, y - 0.8), 3.0, 1.6,
                             boxstyle="round,pad=0.15", facecolor=color, alpha=0.9,
                             edgecolor="white", linewidth=2)
        ax.add_patch(box)
        ax.text(x, y + 0.2, label, ha="center", va="center", fontsize=11,
                fontweight="bold", color="white")
        ax.text(x, y - 1.3, desc, ha="center", va="top", fontsize=7.5,
                color="#555555")

    # Horizontal arrows between row 1 modules
    for x1, x2 in [(3.5, 4.5), (7.5, 8.5)]:
        ax.annotate("", xy=(x2, 7.0), xytext=(x1, 7.0),
                     arrowprops=dict(arrowstyle="-|>", color="#aaaaaa", lw=2))

    # Horizontal arrows between row 2 modules
    for x1, x2 in [(3.5, 4.5), (7.5, 8.5)]:
        ax.annotate("", xy=(x2, 4.0), xytext=(x1, 4.0),
                     arrowprops=dict(arrowstyle="-|>", color="#aaaaaa", lw=2))

    # Vertical arrows from row 1 to row 2
    for x in [2.0, 6.0, 10.0]:
        ax.annotate("", xy=(x, 4.8), xytext=(x, 6.2),
                     arrowprops=dict(arrowstyle="-|>", color="#aaaaaa", lw=2))

    # Central synthesis output
    output_box = FancyBboxPatch((4.5, 1.0), 7.0, 1.6,
                                boxstyle="round,pad=0.15", facecolor=DARK, alpha=0.95,
                                edgecolor=TEAL, linewidth=3)
    ax.add_patch(output_box)
    ax.text(8.0, 1.8, "Complete Spatial Analytics Pipeline",
            ha="center", va="center", fontsize=14, fontweight="bold", color=WHITE)
    ax.text(8.0, 1.25, "Data acquisition  ->  Processing  ->  Analysis  ->  "
            "Visualisation  ->  Deployment  ->  Decision support",
            ha="center", va="center", fontsize=9, color=TEAL)

    # Arrows from row 2 to output
    for x in [2.0, 6.0, 10.0]:
        ax.annotate("", xy=(max(4.5, min(11.5, x)), 2.6), xytext=(x, 3.2),
                     arrowprops=dict(arrowstyle="-|>", color=TEAL, lw=2.5))

    ax.set_title("Course Synthesis: How 6 Modules Build a Complete Workflow",
                 fontsize=16, fontweight="bold", color=BLUE, pad=15)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L24_course_synthesis.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_demo_format():
    """Structured demo: problem -> data -> analysis -> dashboard -> insights."""
    fig, ax = plt.subplots(figsize=(14, 5))
    ax.set_xlim(0, 14)
    ax.set_ylim(0, 5.5)
    ax.axis("off")

    # Timeline bar
    ax.plot([1, 13], [4.0, 4.0], color="#cccccc", linewidth=4, solid_capstyle="round")

    # Time markers
    times = [
        (1.0, "0:00", "Start"),
        (3.5, "1:00", ""),
        (6.0, "2:00", ""),
        (8.5, "3:30", ""),
        (11.0, "4:30", ""),
        (13.0, "5:00", "End"),
    ]
    for x, t, label in times:
        ax.plot(x, 4.0, "o", markersize=10, color=BLUE, zorder=5)
        ax.text(x, 4.35, t, ha="center", fontsize=9, fontweight="bold", color=BLUE)

    # Sections
    sections = [
        (1.0, 3.5, "Problem\nStatement", BLUE,
         "What spatial problem?\nWhy does it matter?\nWho is the audience?"),
        (3.5, 6.0, "Data &\nMethods", TEAL,
         "What data sources?\nKey techniques used\nArchitecture overview"),
        (6.0, 8.5, "Live Demo\nof App", "#e85d04",
         "Show the dashboard\nDemonstrate interactivity\nHighlight key features"),
        (8.5, 11.0, "Key\nInsights", "#2d6a4f",
         "What did you find?\nSpatial patterns\nDecision implications"),
        (11.0, 13.0, "Q & A", RED,
         "Respond to questions\nDefend design choices\nAcknowledge limitations"),
    ]

    for x1, x2, label, color, desc in sections:
        mid = (x1 + x2) / 2
        width = x2 - x1 - 0.2
        box = FancyBboxPatch((x1 + 0.1, 2.0), width, 1.5,
                             boxstyle="round,pad=0.1", facecolor=color, alpha=0.9,
                             edgecolor="white", linewidth=2)
        ax.add_patch(box)
        ax.text(mid, 2.85, label, ha="center", va="center", fontsize=10,
                fontweight="bold", color="white")
        # Connector
        ax.plot([mid, mid], [3.5, 4.0], color=color, linewidth=2)
        # Description
        ax.text(mid, 1.5, desc, ha="center", va="top", fontsize=7.5, color="#555555")

    ax.set_title("5-Minute Demo Structure: How to Present Your Dashboard",
                 fontsize=16, fontweight="bold", color=BLUE, pad=15)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L24_demo_format.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_peer_review():
    """Peer review rubric categories."""
    fig, ax = plt.subplots(figsize=(12, 7))
    ax.set_xlim(0, 12)
    ax.set_ylim(0, 8)
    ax.axis("off")

    categories = [
        ("Design Quality", BLUE,
         ["Wireframe clarity", "User stories", "Architecture", "Layout logic"]),
        ("Technical Execution", TEAL,
         ["Code quality", "Error handling", "Caching strategy", "Performance"]),
        ("Spatial Visualisation", "#e85d04",
         ["Map quality", "Interactivity", "Appropriate projections", "Legend/labels"]),
        ("Communication", "#2d6a4f",
         ["Problem framing", "Demo flow", "Insight clarity", "Q&A handling"]),
        ("Innovation", RED,
         ["Creative features", "Novel data sources", "User experience", "Going beyond basics"]),
    ]

    for i, (cat, color, criteria) in enumerate(categories):
        y_base = 6.8 - i * 1.35
        # Category header
        header = FancyBboxPatch((0.5, y_base - 0.3), 3.0, 0.6,
                                boxstyle="round,pad=0.08", facecolor=color, alpha=0.9,
                                edgecolor="white", linewidth=2)
        ax.add_patch(header)
        ax.text(2.0, y_base, cat, ha="center", va="center", fontsize=11,
                fontweight="bold", color="white")

        # Criteria boxes
        for j, criterion in enumerate(criteria):
            x_pos = 4.2 + j * 2.0
            crit_box = FancyBboxPatch((x_pos - 0.8, y_base - 0.25), 1.6, 0.5,
                                      boxstyle="round,pad=0.05", facecolor=LIGHT,
                                      edgecolor=color, linewidth=1)
            ax.add_patch(crit_box)
            ax.text(x_pos, y_base, criterion, ha="center", va="center",
                    fontsize=8, color=DARK)

    # Rating scale
    ax.text(6.0, 0.5, "Rating Scale:    1 = Inadequate    2 = Satisfactory    "
            "3 = Good    4 = Excellent", ha="center", fontsize=11,
            fontweight="bold", color=BLUE,
            bbox=dict(boxstyle="round,pad=0.4", facecolor=LIGHT, edgecolor=BLUE))

    ax.set_title("Peer Review Assessment Categories",
                 fontsize=16, fontweight="bold", color=BLUE, pad=15)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L24_peer_review.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_career_paths():
    """Career pathway diagram: academic, consulting, government, tech."""
    fig, ax = plt.subplots(figsize=(14, 7))
    ax.set_xlim(0, 14)
    ax.set_ylim(0, 8)
    ax.axis("off")

    # Central skills hub
    hub = FancyBboxPatch((5.0, 3.5), 4.0, 1.5,
                         boxstyle="round,pad=0.15", facecolor=DARK, alpha=0.95,
                         edgecolor=TEAL, linewidth=3)
    ax.add_patch(hub)
    ax.text(7.0, 4.35, "Spatial Data Science Skills", ha="center", va="center",
            fontsize=13, fontweight="bold", color=WHITE)
    ax.text(7.0, 3.85, "Python + GIS + ML + Visualisation + Deployment",
            ha="center", va="center", fontsize=9, color=TEAL)

    # Career paths radiating outward
    careers = [
        (2.0, 7.0, "Research &\nAcademia", BLUE,
         "PhD / postdoc\nUniversity lecturer\nCRI researcher\n(GNS, NIWA, Manaaki Whenua)"),
        (7.0, 7.0, "Environmental\nConsulting", TEAL,
         "Tonkin + Taylor\nBeca / WSP / Jacobs\nEOS Ecology\nResource consent analysis"),
        (12.0, 7.0, "Government &\nPolicy", "#2d6a4f",
         "ECAN / regional councils\nMfE / DOC / LINZ\nWaka Kotahi / Stats NZ\nSpatial planning"),
        (2.0, 1.0, "Tech &\nStartups", "#e85d04",
         "GIS software companies\n(Esri, QGIS, Mapbox)\nGeospatial startups\nData engineering"),
        (7.0, 1.0, "Emergency\nManagement", RED,
         "NEMA / Civil Defence\nGNS Science\nInsurance (EQC)\nDisaster response"),
        (12.0, 1.0, "International\nDevelopment", "#6f42c1",
         "UN agencies (OCHA, WFP)\nWorld Bank / ADB\nRed Cross GIS\nHumanitarian mapping"),
    ]

    for x, y, label, color, desc in careers:
        box = FancyBboxPatch((x - 1.5, y - 0.7), 3.0, 1.4,
                             boxstyle="round,pad=0.12", facecolor=color, alpha=0.85,
                             edgecolor="white", linewidth=2)
        ax.add_patch(box)
        ax.text(x, y + 0.15, label, ha="center", va="center", fontsize=10,
                fontweight="bold", color="white")
        ax.text(x, y - 1.2, desc, ha="center", va="top", fontsize=7.5,
                color="#555555")

        # Arrow from hub to career
        if y > 5:
            ax.annotate("", xy=(x, y - 0.7), xytext=(max(5, min(9, x)), 5.0),
                         arrowprops=dict(arrowstyle="-|>", color=color, lw=2, alpha=0.6))
        else:
            ax.annotate("", xy=(x, y + 0.7), xytext=(max(5, min(9, x)), 3.5),
                         arrowprops=dict(arrowstyle="-|>", color=color, lw=2, alpha=0.6))

    ax.set_title("Career Pathways in Spatial Data Science (NZ & International)",
                 fontsize=16, fontweight="bold", color=BLUE, pad=15)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L24_career_paths.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_skills_portfolio():
    """Radar/spider chart of skills acquired across the 6 modules."""
    fig, ax = plt.subplots(figsize=(9, 9), subplot_kw=dict(polar=True))

    categories = [
        "Programmatic\nMapping",
        "Cloud GIS &\nRemote Sensing",
        "Spatial\nAnalysis",
        "Machine\nLearning",
        "Decision\nAnalysis",
        "Dashboard\nDeployment",
        "Data\nEthics",
        "Code\nQuality",
    ]
    N = len(categories)
    angles = np.linspace(0, 2 * np.pi, N, endpoint=False).tolist()
    angles += angles[:1]

    # Skill levels: start of course vs end of course
    start = [0.2, 0.1, 0.3, 0.1, 0.1, 0.0, 0.2, 0.3]
    end = [0.9, 0.8, 0.85, 0.75, 0.8, 0.9, 0.7, 0.85]

    start_vals = start + start[:1]
    end_vals = end + end[:1]

    ax.plot(angles, start_vals, "o-", linewidth=2, label="Start of Course",
            color="#cccccc", markersize=5)
    ax.fill(angles, start_vals, alpha=0.1, color="#cccccc")

    ax.plot(angles, end_vals, "o-", linewidth=2.5, label="End of Course",
            color=TEAL, markersize=6)
    ax.fill(angles, end_vals, alpha=0.15, color=TEAL)

    ax.set_xticks(angles[:-1])
    ax.set_xticklabels(categories, fontsize=10)
    ax.set_ylim(0, 1)
    ax.set_yticks([0.2, 0.4, 0.6, 0.8, 1.0])
    ax.set_yticklabels(["0.2", "0.4", "0.6", "0.8", "1.0"], fontsize=8, color="#888888")
    ax.set_title("Skills Portfolio: Growth Across the Course",
                 fontsize=14, fontweight="bold", color=BLUE, pad=20)
    ax.legend(loc="upper right", bbox_to_anchor=(1.3, 1.1), fontsize=10, framealpha=0.9)

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L24_skills_portfolio.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


# Generate all figures
print("Generating L24 figures...")
fig_course_synthesis()
print("  L24_course_synthesis.png")
fig_demo_format()
print("  L24_demo_format.png")
fig_peer_review()
print("  L24_peer_review.png")
fig_career_paths()
print("  L24_career_paths.png")
fig_skills_portfolio()
print("  L24_skills_portfolio.png")
print("All L24 figures generated.\n")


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

# ── Slide 1: Title ──────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 0.8, 11.5, 0.8, "MODULE 6 — SPATIAL DASHBOARDS & WEB APPLICATIONS",
            font_size=20, bold=True, color="#aabbc8", alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 1.6, 11.5, 1.2,
            "Project Showcase &\nPeer Review",
            font_size=44, bold=True, color=WHITE, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 3.4, 11.5, 1.0,
            "L24 — Course Synthesis, Demos, Feedback & Career Pathways",
            font_size=28, color=TEAL, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 5.0, 11.5, 0.5,
            "University of Canterbury  |  Te Whare Wananga o Waitaha",
            font_size=14, color="#667788")
add_textbox(sl, 0.8, 5.6, 11.5, 0.5,
            "400/600-level  |  Final Lecture",
            font_size=14, color="#667788")
add_notes(sl,
    "Welcome to the final lecture of Advanced GIS.\n"
    "Today is about synthesis, celebration, and looking forward.\n"
    "Three main activities:\n"
    "1. Course synthesis — connecting everything you have learned.\n"
    "2. Student demos — you present your dashboards.\n"
    "3. Peer review — structured feedback for each other.\n"
    "Plus: industry perspectives and career pathways.\n"
    "This is a celebration of what you have achieved. You started this course\n"
    "making static maps and end it deploying live web applications.")


# ── Slide 2: Today's Agenda ──────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Today's Agenda")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.5)
add_para(tf, "Part 1: Course Synthesis (15 min)", font_size=20, bold=True, color=BLUE)
add_para(tf, "  How all 6 modules connect into a complete spatial analytics workflow",
         font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Part 2: Student Dashboard Demos (60 min)", font_size=20, bold=True, color=TEAL)
add_para(tf, "  5-minute presentation + 2-minute Q&A per student",
         font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Part 3: Peer Review (10 min)", font_size=20, bold=True, color="#e85d04")
add_para(tf, "  Complete structured feedback forms for 2 other students' dashboards",
         font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Part 4: Industry Perspectives & Career Pathways (10 min)", font_size=20, bold=True, color="#2d6a4f")
add_para(tf, "  Where spatial data science is heading; career options in NZ and internationally",
         font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Part 5: Course Reflection (5 min)", font_size=20, bold=True, color=RED)
add_para(tf, "  What did you learn? What would you do differently?",
         font_size=16, color="#555555")

add_notes(sl,
    "Overview of the session structure.\n"
    "Time management is important — student demos are the core activity.\n"
    "With ~8 students and 7 minutes each (5 demo + 2 Q&A), that is 56 minutes.\n"
    "Keep the opening synthesis tight to maximise demo time.\n"
    "Peer review forms should be filled out during demos, not after.\n"
    "Give students the forms at the start so they can take notes during each demo.")


# ── Slide 3: Course Synthesis ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Course Synthesis: From Static Maps to Live Dashboards",
              "How 6 modules build a complete spatial data science workflow")
add_image(sl, os.path.join(FIG_DIR, "L24_course_synthesis.png"), 0.3, 1.2, width=12.7)

add_notes(sl,
    "Walk through the flowchart showing how all modules connect.\n"
    "Module 1: Foundation — programmatic mapping, the building block for everything.\n"
    "Module 2: Data access — cloud platforms, APIs, databases. Where does data come from?\n"
    "Module 3: Remote sensing — processing satellite imagery for spatial information.\n"
    "Module 4: Machine learning — extracting patterns from spatial data.\n"
    "Module 5: Integration — combining analyses for decision support.\n"
    "Module 6: Dashboards — deploying everything as accessible web applications.\n\n"
    "Key message: each module builds on the previous. Your final dashboard could\n"
    "potentially use techniques from ALL modules:\n"
    "- Map visualisation from M1\n"
    "- Cloud data from M2\n"
    "- Remote sensing indices from M3\n"
    "- ML predictions from M4\n"
    "- MCDA analysis from M5\n"
    "- Live deployment from M6")


# ── Slide 4: Skills Inventory ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Skills You Have Gained",
              "A comprehensive spatial data science toolkit")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Data Acquisition:", font_size=17, bold=True, color=BLUE)
add_para(tf, "  REST APIs (requests, JSON parsing)", font_size=14, color="#555555")
add_para(tf, "  Google Earth Engine (cloud processing)", font_size=14, color="#555555")
add_para(tf, "  Spatial databases (PostGIS, SQLAlchemy)", font_size=14, color="#555555")
add_para(tf, "  LINZ, GeoNet, ECAN open data", font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Processing & Analysis:", font_size=17, bold=True, color=TEAL)
add_para(tf, "  GeoPandas, rasterio, xarray, numpy", font_size=14, color="#555555")
add_para(tf, "  Spectral indices (NDVI, NDWI, etc.)", font_size=14, color="#555555")
add_para(tf, "  Change detection (pre/post, temporal)", font_size=14, color="#555555")
add_para(tf, "  Spatial ML (scikit-learn, RandomForest, XGBoost)", font_size=14, color="#555555")
add_para(tf, "  MCDA, AHP, weighted overlay", font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Visualisation:", font_size=17, bold=True, color="#e85d04")
add_para(tf, "  matplotlib, plotly (interactive charts)", font_size=14, color="#555555")
add_para(tf, "  folium (interactive web maps)", font_size=14, color="#555555")
add_para(tf, "  Publication-quality cartography", font_size=14, color="#555555")
add_para(tf, "  Dashboard layout (st.columns, tabs, sidebar)", font_size=14, color="#555555")

tf2 = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf2, "Deployment:", font_size=17, bold=True, color="#2d6a4f")
add_para(tf2, "  Streamlit (multi-page apps, caching, state)", font_size=14, color="#555555")
add_para(tf2, "  Real-time data (polling, auto-refresh)", font_size=14, color="#555555")
add_para(tf2, "  Alert systems (threshold-based notifications)", font_size=14, color="#555555")
add_para(tf2, "  Streamlit Cloud deployment", font_size=14, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "Professional Practice:", font_size=17, bold=True, color=RED)
add_para(tf2, "  Reproducible pipelines (notebooks, scripts)", font_size=14, color="#555555")
add_para(tf2, "  Error handling and resilience", font_size=14, color="#555555")
add_para(tf2, "  API etiquette (rate limits, User-Agent)", font_size=14, color="#555555")
add_para(tf2, "  Documentation and code quality", font_size=14, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "Ethics & Te Ao Maori:", font_size=17, bold=True, color=DARK)
add_para(tf2, "  Data sovereignty and Maori data governance", font_size=14, color="#555555")
add_para(tf2, "  Environmental justice and equity", font_size=14, color="#555555")
add_para(tf2, "  Kaitiakitanga in spatial decision-making", font_size=14, color="#555555")
add_para(tf2, "  Algorithmic bias and uncertainty communication", font_size=14, color="#555555")
add_para(tf2, "", font_size=10)
add_para(tf2, "This is a genuinely marketable skill set.", font_size=16,
         bold=True, color=BLUE)
add_para(tf2, "You are prepared for professional spatial data work.", font_size=15,
         color=BLUE)

add_notes(sl,
    "Take a moment to celebrate what students have learned.\n"
    "Many started this course knowing only basic QGIS.\n"
    "Now they can: access cloud data, process satellite imagery, train ML models,\n"
    "conduct multi-criteria analysis, and deploy live web dashboards.\n"
    "This is a genuinely rare and valuable combination of skills.\n"
    "In the NZ job market, spatial data science skills are in high demand.\n"
    "The ethics component is particularly important — it distinguishes UC graduates.")


# ── Slide 4b: Skills Portfolio Radar Chart ──────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Your Skills Portfolio: Growth Across the Course",
              "From basic GIS to spatial data science")
add_image(sl, os.path.join(FIG_DIR, "L24_skills_portfolio.png"), 3.0, 1.2, width=7.5)

tf = add_rich_textbox(sl, 0.8, 5.5, 11.5, 1.5)
add_para(tf, "The grey area is where you started. The teal area is where you are now. "
             "Every dimension has grown significantly — you are a spatial data scientist.",
         font_size=16, bold=True, color=BLUE)

add_notes(sl,
    "Show the radar chart comparing start-of-course skills to end-of-course skills.\n"
    "This is a visual celebration of growth.\n"
    "Grey polygon = what students knew at the start (mostly basic mapping).\n"
    "Teal polygon = what they know now (comprehensive spatial data science).\n"
    "Key message: the growth is real and substantial.\n"
    "Every student started with different backgrounds, but all have grown across\n"
    "all dimensions of the chart.\n"
    "This chart is also a template for their own portfolio: they could create\n"
    "a similar chart to visualise their skills for job applications.")


# ── Slide 5: Demo Format ────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Demo Format: 5 Minutes + 2 Minutes Q&A")
add_image(sl, os.path.join(FIG_DIR, "L24_demo_format.png"), 0.3, 1.2, width=12.7)

tf = add_rich_textbox(sl, 0.8, 5.5, 11.5, 1.5)
add_para(tf, "Pro tip: Rehearse your demo beforehand. Know exactly what to click and say. "
             "Have a backup plan if your deployed app goes down — screen recording or local server.",
         font_size=16, bold=True, color=BLUE)

add_notes(sl,
    "Walk through the demo structure:\n"
    "0:00 - 1:00: Problem statement. What is the spatial problem? Why a dashboard?\n"
    "1:00 - 2:00: Data and methods. What data sources? Which techniques?\n"
    "2:00 - 3:30: Live demo. Show the app. Click through key features.\n"
    "3:30 - 4:30: Insights. What did you discover? What would you recommend?\n"
    "4:30 - 5:00: Conclude. Summary, limitations, future work.\n"
    "5:00 - 7:00: Q&A. 2-3 questions from peers and instructor.\n\n"
    "Key advice:\n"
    "- Rehearse. Time yourself. 5 minutes is SHORT.\n"
    "- Have the app pre-loaded. Do not waste time deploying.\n"
    "- Have a backup: screen recording if Streamlit Cloud is slow.\n"
    "- Focus on the STORY, not just the code.\n"
    "- The Q&A tests understanding — be ready to explain your choices.")


# ── Slide 6: Demo Tips ──────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Demo Tips: What Makes a Great Presentation")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "DO:", font_size=20, bold=True, color="#2d6a4f")
add_para(tf, "", font_size=4)
add_para(tf, "  Start with the problem, not the code", font_size=16, color="#555555")
add_para(tf, "  Show the dashboard LIVE — click, filter, interact", font_size=16, color="#555555")
add_para(tf, "  Highlight spatial insights: 'Notice how...'", font_size=16, color="#555555")
add_para(tf, "  Mention a limitation or future improvement", font_size=16, color="#555555")
add_para(tf, "  Make eye contact with the audience, not the screen", font_size=16, color="#555555")
add_para(tf, "  Speak slowly and clearly", font_size=16, color="#555555")
add_para(tf, "  Have a backup plan (recording, screenshots)", font_size=16, color="#555555")

tf2 = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf2, "DO NOT:", font_size=20, bold=True, color=RED)
add_para(tf2, "", font_size=4)
add_para(tf2, "  Show code during the demo (unless asked)", font_size=16, color="#555555")
add_para(tf2, "  Read from slides or a script", font_size=16, color="#555555")
add_para(tf2, "  Say 'I did not have time to finish...'", font_size=16, color="#555555")
add_para(tf2, "  Run your code for the first time live", font_size=16, color="#555555")
add_para(tf2, "  Go over 5 minutes (you will be stopped)", font_size=16, color="#555555")
add_para(tf2, "  Apologise for your work — present with confidence", font_size=16, color="#555555")
add_para(tf2, "", font_size=10)
add_para(tf2, "Q&A strategy:", font_size=18, bold=True, color=DARK)
add_para(tf2, "", font_size=4)
add_para(tf2, "  'That is a great question' — buys you 2 seconds", font_size=15, color="#555555")
add_para(tf2, "  It is OK to say 'I did not explore that, but I would...'", font_size=15, color="#555555")
add_para(tf2, "  Relate questions back to design decisions", font_size=15, color="#555555")
add_para(tf2, "  If asked about code: explain the logic, not syntax", font_size=15, color="#555555")

add_notes(sl,
    "Practical advice for the demo presentations.\n"
    "The most common student mistake: showing code instead of the working app.\n"
    "Nobody wants to watch you scroll through a Python script.\n"
    "They want to see the dashboard working, see you click on things,\n"
    "and hear you explain what the spatial data reveals.\n\n"
    "Time management is critical. 5 minutes disappears quickly.\n"
    "Rehearse: if your rehearsal takes 6 minutes, cut something.\n"
    "Better to cover fewer features well than rush through everything.\n\n"
    "The backup plan is essential. Streamlit Cloud can be slow.\n"
    "Record a 30-second screen capture of your app working.\n"
    "If the live demo fails, switch to the recording immediately.")


# ── Slide 7: Peer Review Structure ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Peer Review: Structured Feedback")
add_image(sl, os.path.join(FIG_DIR, "L24_peer_review.png"), 0.3, 1.2, width=12.7)

add_notes(sl,
    "Each student reviews 2 other students' dashboards.\n"
    "Reviews should be completed during and immediately after the demos.\n"
    "Five categories:\n"
    "1. Design Quality: Is the wireframe/layout clear? Do user stories make sense?\n"
    "2. Technical Execution: Does the app work? Is caching used? Error handling?\n"
    "3. Spatial Visualisation: Are the maps good? Is interactivity effective?\n"
    "4. Communication: Was the demo clear? Good Q&A handling?\n"
    "5. Innovation: Did they go beyond the basics? Creative features?\n\n"
    "Rating scale: 1-4 (Inadequate, Satisfactory, Good, Excellent).\n"
    "Each rating must include a written justification.\n"
    "The purpose is formative: help each other improve.")


# ── Slide 8: Giving Good Feedback ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "How to Give Constructive Peer Feedback",
              "Feedback should be specific, actionable, and kind")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Structure: The Feedback Sandwich", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "1. Strength:", font_size=17, bold=True, color="#2d6a4f")
add_para(tf, "   What works well? Be specific.", font_size=15, color="#555555")
add_para(tf, '   "Your choropleth colour scheme effectively', font_size=14, color="#888888")
add_para(tf, '    highlights the spatial gradient in vulnerability."', font_size=14, color="#888888")
add_para(tf, "", font_size=6)
add_para(tf, "2. Improvement:", font_size=17, bold=True, color="#e85d04")
add_para(tf, "   What could be better? Be constructive.", font_size=15, color="#555555")
add_para(tf, '   "The sidebar has many controls — consider grouping', font_size=14, color="#888888")
add_para(tf, '    related filters under expanders for cleaner UX."', font_size=14, color="#888888")
add_para(tf, "", font_size=6)
add_para(tf, "3. Suggestion:", font_size=17, bold=True, color=TEAL)
add_para(tf, "   Offer a specific, actionable idea.", font_size=15, color="#555555")
add_para(tf, '   "Adding a download button for the filtered data', font_size=14, color="#888888")
add_para(tf, '    would make this more useful for analysts."', font_size=14, color="#888888")

tf2 = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf2, "Avoid:", font_size=18, bold=True, color=RED)
add_para(tf2, "", font_size=4)
add_para(tf2, '  "It looks good" (not specific)', font_size=15, color="#555555")
add_para(tf2, '  "The code is bad" (not constructive)', font_size=15, color="#555555")
add_para(tf2, '  "I would have done it differently" (not helpful)', font_size=15, color="#555555")
add_para(tf2, '  "You should have used X" (prescriptive)', font_size=15, color="#555555")
add_para(tf2, "", font_size=10)
add_para(tf2, "Good feedback is:", font_size=18, bold=True, color=DARK)
add_para(tf2, "", font_size=4)
add_para(tf2, "  Specific — refers to actual features or decisions", font_size=15, color="#555555")
add_para(tf2, "  Actionable — the student knows what to change", font_size=15, color="#555555")
add_para(tf2, "  Kind — respects the effort and learning process", font_size=15, color="#555555")
add_para(tf2, "  Honest — does not avoid genuine issues", font_size=15, color="#555555")
add_para(tf2, "", font_size=10)
add_para(tf2, "Peer review is a professional skill.", font_size=16, bold=True, color=BLUE)
add_para(tf2, "You will do this throughout your career — in code reviews,", font_size=14, color="#555555")
add_para(tf2, "proposal reviews, manuscript reviews, and design critiques.", font_size=14, color="#555555")

add_notes(sl,
    "Teaching peer review as a professional skill.\n"
    "Many students have never given structured feedback before.\n"
    "The sandwich model is simple and effective:\n"
    "1. Start with a genuine strength — builds trust.\n"
    "2. Identify one area for improvement — be specific.\n"
    "3. Offer a suggestion — make it actionable.\n\n"
    "Emphasise: they will do this professionally.\n"
    "Code reviews in software development use exactly these skills.\n"
    "Academic peer review uses these skills.\n"
    "Learning to give good feedback is as valuable as learning to code.")


# ── Slide 9: Demos Begin (Transition) ────────────────────────────────────
sl = add_slide()
add_bg(sl, DARK)
add_textbox(sl, 0.8, 2.5, 11.5, 1.5,
            "Student Dashboard\nDemonstrations",
            font_size=44, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 4.5, 11.5, 0.8,
            "5 minutes per student  |  2 minutes Q&A  |  Take notes for peer review",
            font_size=20, color=TEAL, alignment=PP_ALIGN.CENTER)

add_notes(sl,
    "Transition slide. Time to hand over to students.\n"
    "Before starting:\n"
    "- Confirm presentation order.\n"
    "- Remind students to have peer review forms ready.\n"
    "- Set a timer visible to all (phone timer on screen or wall clock).\n"
    "- First student: connect to projector, open their deployed app.\n"
    "Keep things moving. 7 minutes per student (5+2) is firm.")


# ── Slide 10: Demo Timer Template ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Demo in Progress")

tf = add_rich_textbox(sl, 2.0, 2.0, 9.5, 4.0)
add_para(tf, "Student: ___________________________", font_size=24, color=DARK)
add_para(tf, "", font_size=15)
add_para(tf, "Project: ___________________________", font_size=24, color=DARK)
add_para(tf, "", font_size=15)
add_para(tf, "Time remaining: ___ minutes", font_size=24, color=RED)
add_para(tf, "", font_size=15)
add_para(tf, "Audience: take notes on your peer review form", font_size=18, color=BLUE)

add_notes(sl,
    "Template slide to display during demos.\n"
    "Fill in the student name and project title before each demo.\n"
    "Use a timer app to count down 5 minutes.\n"
    "At 4:30, give a 30-second warning.\n"
    "At 5:00, stop the presentation and transition to Q&A.")


# ── Slide 11: Between Demos ─────────────────────────────────────────────
sl = add_slide()
add_bg(sl, GREY)
add_textbox(sl, 2.0, 2.5, 9.5, 1.5,
            "Next Demo",
            font_size=36, bold=True, color=DARK, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 2.0, 4.0, 9.5, 1.0,
            "Complete your peer review notes for the previous demo before we continue.",
            font_size=20, color="#555555", alignment=PP_ALIGN.CENTER)

add_notes(sl,
    "30-second transition between demos.\n"
    "Gives students time to finish their notes on the previous demo\n"
    "and the next presenter time to set up.")


# ── Slide 12: Industry Perspectives ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Industry Perspectives",
              "What spatial dashboards look like in professional practice")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Consulting (Tonkin + Taylor, Beca, WSP):", font_size=17, bold=True, color=BLUE)
add_para(tf, "  Client-facing dashboards for resource consent", font_size=14, color="#555555")
add_para(tf, "  Hazard assessment tools (liquefaction, flooding)", font_size=14, color="#555555")
add_para(tf, "  Interactive report supplements", font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Government (ECAN, LINZ, MfE):", font_size=17, bold=True, color=TEAL)
add_para(tf, "  Public-facing environmental monitoring", font_size=14, color="#555555")
add_para(tf, "  Internal policy analysis tools", font_size=14, color="#555555")
add_para(tf, "  Spatial data portals and viewers", font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Research (GNS, NIWA, Universities):", font_size=17, bold=True, color="#e85d04")
add_para(tf, "  Research data exploration tools", font_size=14, color="#555555")
add_para(tf, "  Citizen science interfaces", font_size=14, color="#555555")
add_para(tf, "  Reproducible analysis dashboards", font_size=14, color="#555555")

tf2 = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf2, "Common technology stacks:", font_size=17, bold=True, color=DARK)
add_para(tf2, "", font_size=6)
add_para(tf2, "Python-based (what you learned):", font_size=15, bold=True, color=TEAL)
add_para(tf2, "  Streamlit, Dash (Plotly), Panel, Voila", font_size=14, color="#555555")
add_para(tf2, "  Jupyter-based exploratory tools", font_size=14, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "JavaScript-based:", font_size=15, bold=True, color=TEAL)
add_para(tf2, "  Leaflet, Mapbox GL, deck.gl, Kepler.gl", font_size=14, color="#555555")
add_para(tf2, "  React + map libraries for production apps", font_size=14, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "Enterprise platforms:", font_size=15, bold=True, color=TEAL)
add_para(tf2, "  ArcGIS Online / Experience Builder", font_size=14, color="#555555")
add_para(tf2, "  CARTO, Mapbox, Google Maps Platform", font_size=14, color="#555555")
add_para(tf2, "  Power BI with ArcGIS integration", font_size=14, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Key insight: Streamlit is excellent for prototyping and internal tools. "
              "For public-facing production apps, teams often migrate to JavaScript frameworks.",
         font_size=14, bold=True, color=BLUE)

add_notes(sl,
    "Ground the course content in professional reality.\n"
    "NZ has a strong spatial data sector. Key employers:\n"
    "- Consulting: T+T, Beca, WSP, Jacobs, Aurecon.\n"
    "- Government: ECAN, LINZ, MfE, DOC, Stats NZ, Waka Kotahi.\n"
    "- Research: GNS Science, NIWA, Manaaki Whenua, universities.\n"
    "- Tech: Koordinates, Eagle Technology (Esri NZ), Orbica.\n\n"
    "Streamlit's role: rapid prototyping, internal dashboards, research tools.\n"
    "It is not typically used for public-facing production systems.\n"
    "But the SKILLS transfer: data pipeline design, spatial visualisation,\n"
    "user interaction patterns, deployment concepts.\n"
    "A student who can build a Streamlit dashboard can learn React/Leaflet.")


# ── Slide 13: GIS Trends ────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Where Spatial Data Science Is Heading",
              "Trends shaping the next 5-10 years")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "AI and Geospatial:", font_size=17, bold=True, color=BLUE)
add_para(tf, "  Foundation models for satellite imagery", font_size=14, color="#555555")
add_para(tf, "  Natural language interfaces to spatial data", font_size=14, color="#555555")
add_para(tf, "  AI-generated map styles and cartography", font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Real-time Everywhere:", font_size=17, bold=True, color=TEAL)
add_para(tf, "  IoT sensor networks (LoRaWAN, satellite IoT)", font_size=14, color="#555555")
add_para(tf, "  Digital twins of cities and infrastructure", font_size=14, color="#555555")
add_para(tf, "  Continuous environmental monitoring", font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Cloud-native Geospatial:", font_size=17, bold=True, color="#e85d04")
add_para(tf, "  Cloud-Optimised GeoTIFF (COG), Zarr, GeoParquet", font_size=14, color="#555555")
add_para(tf, "  STAC (SpatioTemporal Asset Catalogs)", font_size=14, color="#555555")
add_para(tf, "  Serverless spatial processing (AWS Lambda + GDAL)", font_size=14, color="#555555")

tf2 = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf2, "Open Science:", font_size=17, bold=True, color="#2d6a4f")
add_para(tf2, "  Open-source tools dominating (QGIS, Python, R)", font_size=14, color="#555555")
add_para(tf2, "  Reproducible spatial research workflows", font_size=14, color="#555555")
add_para(tf2, "  Community-driven data standards", font_size=14, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "Indigenous Data Sovereignty:", font_size=17, bold=True, color=RED)
add_para(tf2, "  CARE principles for geospatial data", font_size=14, color="#555555")
add_para(tf2, "  Te Mana Raraunga (Maori Data Sovereignty Network)", font_size=14, color="#555555")
add_para(tf2, "  Community-controlled mapping and monitoring", font_size=14, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "3D and Beyond:", font_size=17, bold=True, color=DARK)
add_para(tf2, "  3D city models and BIM-GIS integration", font_size=14, color="#555555")
add_para(tf2, "  Indoor mapping and navigation", font_size=14, color="#555555")
add_para(tf2, "  AR/VR for spatial data exploration", font_size=14, color="#555555")
add_para(tf2, "", font_size=10)
add_para(tf2, "Your Python + spatial skills position you well for all of these trends.",
         font_size=15, bold=True, color=BLUE)

add_notes(sl,
    "Forward-looking slide to inspire students about the field.\n"
    "Key message: the field is growing rapidly. Their skills are in demand.\n"
    "AI + Geospatial: this is the biggest trend. Foundation models like those\n"
    "from Google and Microsoft can classify satellite imagery with minimal training.\n"
    "Real-time: IoT is making sensor networks ubiquitous.\n"
    "Cloud-native: data formats like COG and GeoParquet are transforming how\n"
    "we store and access spatial data at scale.\n"
    "Indigenous Data Sovereignty: increasingly important in NZ context.\n"
    "The CARE principles (Collective benefit, Authority to control, Responsibility,\n"
    "Ethics) complement the FAIR principles.\n"
    "3D: building information modelling (BIM) is converging with GIS.\n"
    "Every one of these trends requires people who can code, understand spatial data,\n"
    "and build tools. That is what this course teaches.")


# ── Slide 14: Career Pathways ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Career Pathways in Spatial Data Science")
add_image(sl, os.path.join(FIG_DIR, "L24_career_paths.png"), 0.3, 1.2, width=12.7)

add_notes(sl,
    "Show the career pathways diagram.\n"
    "Six broad pathways:\n"
    "1. Research & Academia: PhD, postdoc, CRI researcher.\n"
    "   Strong in NZ: GNS Science, NIWA, Manaaki Whenua.\n"
    "2. Environmental Consulting: T+T, Beca, WSP.\n"
    "   Canterbury is a consulting hub due to earthquake rebuild.\n"
    "3. Government: Regional and central government.\n"
    "   Spatial planning is legally required under RMA/NBA.\n"
    "4. Tech & Startups: Esri, QGIS community, geospatial startups.\n"
    "   Koordinates (Wellington) is a great NZ example.\n"
    "5. Emergency Management: NEMA, EQC, GNS.\n"
    "   Canterbury experience is globally relevant.\n"
    "6. International Development: UN, World Bank, Red Cross.\n"
    "   NZ graduates are well-regarded internationally.\n\n"
    "All pathways need the combination of coding + spatial + domain knowledge.")


# ── Slide 15: Building Your Portfolio ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Building Your Professional Portfolio",
              "How to present your course work for job applications")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "What employers look for:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "1. Working code on GitHub", font_size=17, color="#555555")
add_para(tf, "   Push your lab notebooks and dashboard app to a public repo",
         font_size=14, color="#888888")
add_para(tf, "   Clean commit history, good README", font_size=14, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "2. Deployed applications", font_size=17, color="#555555")
add_para(tf, "   Keep your Streamlit app deployed on Streamlit Cloud",
         font_size=14, color="#888888")
add_para(tf, "   Link directly in your CV and LinkedIn", font_size=14, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "3. Case studies with spatial context", font_size=17, color="#555555")
add_para(tf, "   Frame each project as: problem -> method -> result",
         font_size=14, color="#888888")
add_para(tf, "   Include screenshots of maps and charts", font_size=14, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "4. Writing samples", font_size=17, color="#555555")
add_para(tf, "   Lab reflections demonstrate analytical thinking", font_size=14, color="#888888")
add_para(tf, "   Ethical discussions show professional maturity", font_size=14, color="#888888")

tf2 = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf2, "Portfolio structure:", font_size=18, bold=True, color=DARK)
add_para(tf2, "", font_size=6)
add_para(tf2, "GitHub README template:", font_size=16, bold=True, color=TEAL)
add_para(tf2, "", font_size=4)
add_para(tf2, "  # Project Name", font_size=13, color="#555555", font_name="Consolas")
add_para(tf2, "  ## Problem", font_size=13, color="#555555", font_name="Consolas")
add_para(tf2, "  [1-2 sentence description]", font_size=13, color="#555555", font_name="Consolas")
add_para(tf2, "  ## Data Sources", font_size=13, color="#555555", font_name="Consolas")
add_para(tf2, "  [List with links]", font_size=13, color="#555555", font_name="Consolas")
add_para(tf2, "  ## Methods", font_size=13, color="#555555", font_name="Consolas")
add_para(tf2, "  [Techniques used]", font_size=13, color="#555555", font_name="Consolas")
add_para(tf2, "  ## Results", font_size=13, color="#555555", font_name="Consolas")
add_para(tf2, "  [Screenshot + key findings]", font_size=13, color="#555555", font_name="Consolas")
add_para(tf2, "  ## Live App", font_size=13, color="#555555", font_name="Consolas")
add_para(tf2, "  [Streamlit Cloud link]", font_size=13, color="#555555", font_name="Consolas")
add_para(tf2, "", font_size=10)
add_para(tf2, "You already have 6+ portfolio pieces from this course!",
         font_size=16, bold=True, color=BLUE)

add_notes(sl,
    "Practical career advice.\n"
    "Many students do not realise that their course projects ARE portfolio pieces.\n"
    "Key actions:\n"
    "1. Create a GitHub account (if you have not already).\n"
    "2. Push your best lab notebooks to a public repo.\n"
    "3. Write a README for each project (problem -> method -> result).\n"
    "4. Keep your Streamlit app deployed (free on Streamlit Cloud).\n"
    "5. Include links in your CV and LinkedIn profile.\n\n"
    "Employers in NZ spatial sector tell us: 'We hire based on GitHub repos\n"
    "and working demos more than grades.' A deployed Streamlit app that\n"
    "you can show in an interview is worth more than a transcript.")


# ── Slide 16: Course Reflection ──────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Course Reflection",
              "Looking back on the semester")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Reflection prompts:", font_size=20, bold=True, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1. What was the most valuable technique", font_size=17, color="#555555")
add_para(tf, "   you learned in this course?", font_size=17, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "2. What was the most challenging concept", font_size=17, color="#555555")
add_para(tf, "   and how did you overcome it?", font_size=17, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "3. If you could redo one assignment,", font_size=17, color="#555555")
add_para(tf, "   what would you do differently?", font_size=17, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "4. How will you use these spatial data", font_size=17, color="#555555")
add_para(tf, "   science skills in your career?", font_size=17, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "5. What topic would you have liked", font_size=17, color="#555555")
add_para(tf, "   to explore further?", font_size=17, color="#555555")

tf2 = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf2, "Discuss with a neighbour (2 min)", font_size=18, bold=True, color=TEAL)
add_para(tf2, "then share with the class.", font_size=18, color=TEAL)
add_para(tf2, "", font_size=15)
add_para(tf2, "Your feedback helps improve this course", font_size=17, bold=True, color=DARK)
add_para(tf2, "for future students.", font_size=17, color=DARK)
add_para(tf2, "", font_size=10)
add_para(tf2, "Please also complete the official UC course", font_size=16, color="#555555")
add_para(tf2, "evaluation when it opens. Your input matters.", font_size=16, color="#555555")

add_notes(sl,
    "Metacognitive reflection is pedagogically valuable.\n"
    "Students who reflect on their learning retain more.\n"
    "Give 2 minutes for pair discussion, then invite volunteers to share.\n"
    "This also provides informal course evaluation data.\n"
    "Common responses to expect:\n"
    "- Most valuable: interactive mapping (M1), or ML (M4), or deployment (M6).\n"
    "- Most challenging: often cloud processing (M2) or ML validation (M4).\n"
    "- Redo: usually wish they spent more time on the dashboard.\n"
    "Mention the official UC evaluation — response rates matter for course development.")


# ── Slide 17: Resources for Continuing ───────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Keep Learning: Resources for Your Next Steps")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Documentation:", font_size=17, bold=True, color=DARK)
add_para(tf, "  Streamlit docs: docs.streamlit.io", font_size=14, color="#555555")
add_para(tf, "  GeoPandas: geopandas.org", font_size=14, color="#555555")
add_para(tf, "  Plotly: plotly.com/python", font_size=14, color="#555555")
add_para(tf, "  Folium: python-visualization.github.io/folium", font_size=14, color="#555555")
add_para(tf, "  scikit-learn: scikit-learn.org", font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Online courses:", font_size=17, bold=True, color=DARK)
add_para(tf, "  Spatial Data Science with Python (Coursera)", font_size=14, color="#555555")
add_para(tf, "  GeoAI (Esri MOOC)", font_size=14, color="#555555")
add_para(tf, "  Full Stack Geo (mapscaping.com)", font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Communities:", font_size=17, bold=True, color=DARK)
add_para(tf, "  FOSS4G (open-source geospatial conference)", font_size=14, color="#555555")
add_para(tf, "  NZ Geospatial Research Conference", font_size=14, color="#555555")
add_para(tf, "  GeoSpatial NZ (LinkedIn group)", font_size=14, color="#555555")
add_para(tf, "  Python NZ community (nzpug.org)", font_size=14, color="#555555")

tf2 = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf2, "Books:", font_size=17, bold=True, color=DARK)
add_para(tf2, "  Geographic Data Science with Python", font_size=14, color="#555555")
add_para(tf2, "    (Rey, Arribas-Bel, Wolf)", font_size=13, color="#888888")
add_para(tf2, "  Python for Geospatial Data Analysis", font_size=14, color="#555555")
add_para(tf2, "    (Dorman)", font_size=13, color="#888888")
add_para(tf2, "  Interactive Web Mapping", font_size=14, color="#555555")
add_para(tf2, "    (Dorman, Graser, Devlin)", font_size=13, color="#888888")
add_para(tf2, "", font_size=6)
add_para(tf2, "NZ data sources:", font_size=17, bold=True, color=DARK)
add_para(tf2, "  LINZ Data Service: data.linz.govt.nz", font_size=14, color="#555555")
add_para(tf2, "  Stats NZ: datafinder.stats.govt.nz", font_size=14, color="#555555")
add_para(tf2, "  GeoNet: api.geonet.org.nz", font_size=14, color="#555555")
add_para(tf2, "  ECAN Open Data: opendata.canterburymaps.govt.nz", font_size=14, color="#555555")
add_para(tf2, "  DOC: doc.govt.nz/map-and-science", font_size=14, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Your UC library subscription gives access to most resources.",
         font_size=14, bold=True, color=BLUE)
add_para(tf2, "Many NZ spatial datasets are freely available under CC-BY-4.0.",
         font_size=14, color=BLUE)

add_notes(sl,
    "Resource slide for students to reference after the course.\n"
    "Organised by type: documentation, courses, communities, books, data.\n"
    "Emphasise the NZ-specific resources — many students do not know about\n"
    "LINZ Data Service or ECAN Open Data.\n"
    "The communities section is important: FOSS4G and NZ Geospatial Research\n"
    "Conference are excellent networking opportunities.\n"
    "The Python NZ user group (nzpug.org) has regular meetups.\n"
    "Suggest students follow spatial data science accounts on LinkedIn/Twitter.")


# ── Slide 18: Final Slide ────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.5, 11.5, 1.5,
            "Congratulations!",
            font_size=48, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 3.2, 11.5, 1.0,
            "You have completed Advanced GIS.",
            font_size=28, color=TEAL, alignment=PP_ALIGN.CENTER)

tf = add_rich_textbox(sl, 1.5, 4.5, 10.5, 2.5)
add_para(tf, "You started with static maps. You end with live, deployed web applications.",
         font_size=18, color=WHITE)
add_para(tf, "", font_size=6)
add_para(tf, "You have the skills to acquire spatial data, process it with Python,",
         font_size=18, color=WHITE)
add_para(tf, "apply machine learning, and deploy interactive dashboards.",
         font_size=18, color=WHITE)
add_para(tf, "", font_size=6)
add_para(tf, "Go build something meaningful.",
         font_size=22, bold=True, color=TEAL)

add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "University of Canterbury  |  Te Whare Wananga o Waitaha  |  Ka whai tikanga",
            font_size=14, color="#667788", alignment=PP_ALIGN.CENTER)

add_notes(sl,
    "Final slide. End on a positive, forward-looking note.\n"
    "Acknowledge the effort students have put in.\n"
    "The key message: they have a genuinely valuable, marketable skill set.\n"
    "Go build something meaningful — the tools they have learned can address\n"
    "real problems in environmental management, urban planning, emergency response,\n"
    "and beyond.\n\n"
    "Reminders before they leave:\n"
    "1. Assignment 6 due end of Week 14.\n"
    "2. Complete peer review forms and submit.\n"
    "3. Keep your Streamlit apps deployed for your portfolio.\n"
    "4. Fill out the UC course evaluation.\n"
    "Thank them for their engagement throughout the course.")


# ════════════════════════════════════════════════════════════════════════════
# SAVE
# ════════════════════════════════════════════════════════════════════════════

out_path = os.path.join(SCRIPT_DIR, "L24_Project_Showcase.pptx")
prs.save(out_path)
print(f"Saved: {out_path}")
print(f"Total slides: {len(prs.slides)}")
