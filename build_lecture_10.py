"""
Build Lecture 10: Risk Assessment & Multi-Criteria Evaluation

Generates:
  - Figures as PNG in Lectures/figures/L10_*.png
  - PowerPoint: Lectures/Lecture10_RiskAssessmentMCE.pptx (20 slides)
  - Lecture notes: Lectures/notes/Lecture10_Notes.docx

Target: 20 slides, ~30 min lecture + 15 min demo + 5 min discussion
"""

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch, Circle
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

def fig_risk_framework():
    """Overlapping circles: Hazard, Exposure, Vulnerability = Risk."""
    fig, ax = plt.subplots(figsize=(8, 7))
    ax.set_xlim(-4, 4)
    ax.set_ylim(-3.5, 4.5)
    ax.set_aspect("equal")
    ax.axis("off")

    # Three overlapping circles
    circle_specs = [
        (-1.2, 0.7, "Hazard", "#dc3545"),       # top-left
        (1.2, 0.7, "Exposure", "#0f3460"),        # top-right
        (0.0, -0.8, "Vulnerability", "#00b4d8"),  # bottom-center
    ]

    for cx, cy, label, color in circle_specs:
        circle = plt.Circle((cx, cy), 2.0, facecolor=color, alpha=0.25,
                            edgecolor=color, linewidth=2.5)
        ax.add_patch(circle)
        # Position label outside the overlap
        if cx < 0:
            lx, ly = cx - 1.2, cy + 1.5
        elif cx > 0:
            lx, ly = cx + 1.2, cy + 1.5
        else:
            lx, ly = cx, cy - 2.0
        ax.text(lx, ly, label, ha="center", va="center", fontsize=16,
                fontweight="bold", color=color)

    # Risk label at the center intersection
    ax.text(0, 0.2, "RISK", ha="center", va="center", fontsize=22,
            fontweight="bold", color="#ffffff",
            bbox=dict(boxstyle="round,pad=0.4", facecolor="#333333", alpha=0.85))

    # Descriptors for each circle
    ax.text(-2.8, 2.8, "What can happen?\n(earthquake, flood,\nlandslide)", ha="center",
            fontsize=9, color="#555555", style="italic")
    ax.text(2.8, 2.8, "What is at risk?\n(people, buildings,\ninfrastructure)", ha="center",
            fontsize=9, color="#555555", style="italic")
    ax.text(0, -3.2, "How susceptible?\n(building fragility,\nsocial deprivation)", ha="center",
            fontsize=9, color="#555555", style="italic")

    ax.set_title("Risk = Hazard × Exposure × Vulnerability", fontsize=16,
                 fontweight="bold", color=BLUE, pad=15)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L10_risk_framework.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_vulnerability_curve():
    """Fragility/vulnerability curve: S-shaped sigmoid."""
    fig, ax = plt.subplots(figsize=(8, 5))

    # Sigmoid (logistic) curve
    x = np.linspace(0, 10, 200)
    # Parameters for different building types
    curves = [
        ("Unreinforced Masonry", 3.0, 1.5, RED),
        ("Timber Frame", 5.0, 1.2, "#ffc107"),
        ("Reinforced Concrete", 7.0, 1.0, "#28a745"),
    ]

    for label, x0, k, color in curves:
        y = 1.0 / (1.0 + np.exp(-k * (x - x0)))
        ax.plot(x, y, linewidth=3, color=color, label=label)
        # Mark 50% damage point
        ax.plot(x0, 0.5, "o", color=color, markersize=8, zorder=5)

    ax.axhline(0.5, color="#cccccc", linestyle="--", linewidth=1, alpha=0.7)
    ax.text(0.3, 0.52, "50% damage", fontsize=9, color="#999999")

    ax.set_xlabel("Hazard Intensity (e.g. PGA, flood depth, wind speed)", fontsize=12)
    ax.set_ylabel("Damage Ratio (0 = none, 1 = total loss)", fontsize=12)
    ax.set_xlim(0, 10)
    ax.set_ylim(-0.05, 1.05)
    ax.legend(loc="lower right", fontsize=11, framealpha=0.9)
    ax.grid(True, alpha=0.3)

    ax.set_title("Vulnerability (Fragility) Curves — Physical Damage vs Hazard Intensity",
                 fontsize=14, fontweight="bold", color=BLUE, pad=10)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L10_vulnerability_curve.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_mce_workflow():
    """MCE workflow: identify criteria -> standardize -> weight -> compute -> sensitivity."""
    fig, ax = plt.subplots(figsize=(12, 3.5))
    ax.set_xlim(0, 13)
    ax.set_ylim(0, 3.5)
    ax.set_aspect("equal")
    ax.axis("off")

    steps = [
        (1.3,  "Identify\nCriteria",        BLUE),
        (3.9,  "Standardise\nScores (0-1)",  TEAL),
        (6.5,  "Assign\nWeights",           "#ffc107"),
        (9.1,  "Compute\nComposite",        "#28a745"),
        (11.7, "Sensitivity\nAnalysis",      RED),
    ]

    for x, label, color in steps:
        box = FancyBboxPatch((x - 1.0, 0.7), 2.0, 1.8, boxstyle="round,pad=0.12",
                             facecolor=color, edgecolor="white", linewidth=2, alpha=0.9)
        ax.add_patch(box)
        ax.text(x, 1.6, label, ha="center", va="center", fontsize=11,
                fontweight="bold", color="white")

    # Arrows
    for i in range(len(steps) - 1):
        x_start = steps[i][0] + 1.05
        x_end = steps[i + 1][0] - 1.05
        ax.annotate("", xy=(x_end, 1.6), xytext=(x_start, 1.6),
                     arrowprops=dict(arrowstyle="->", color="#666666", lw=2.5))

    ax.text(6.5, 0.2, "Multi-Criteria Evaluation (MCE) — Systematic Decision Framework",
            ha="center", fontsize=11, color="#888888", style="italic")

    fig.suptitle("MCE Workflow", fontsize=16, fontweight="bold", color=BLUE, y=1.05)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L10_mce_workflow.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


def fig_cascading_failures():
    """Network diagram: power -> water pump -> hospital -> cascading consequences."""
    fig, ax = plt.subplots(figsize=(10, 7))
    ax.set_xlim(-1, 11)
    ax.set_ylim(-1, 8)
    ax.set_aspect("equal")
    ax.axis("off")

    # Node positions and labels
    nodes = {
        "Earthquake":          (5.0, 7.0, RED, 0.7),
        "Power\nGrid":         (2.0, 5.0, "#555555", 0.65),
        "Water\nPumps":        (5.0, 5.0, TEAL, 0.65),
        "Telecom\nNetwork":    (8.0, 5.0, "#6f42c1", 0.65),
        "Water\nSupply":       (2.0, 3.0, TEAL, 0.65),
        "Hospital\nBackup":    (5.0, 3.0, RED, 0.65),
        "Emergency\nResponse": (8.0, 3.0, "#ffc107", 0.65),
        "Public\nHealth":      (3.5, 1.0, RED, 0.65),
        "Economic\nLoss":      (6.5, 1.0, "#555555", 0.65),
    }

    # Draw nodes
    for label, (x, y, color, radius) in nodes.items():
        circle = plt.Circle((x, y), radius, facecolor=color, alpha=0.85,
                            edgecolor="white", linewidth=2)
        ax.add_patch(circle)
        ax.text(x, y, label, ha="center", va="center", fontsize=9,
                fontweight="bold", color="white")

    # Edges (from -> to)
    edges = [
        ("Earthquake", "Power\nGrid"),
        ("Earthquake", "Water\nPumps"),
        ("Earthquake", "Telecom\nNetwork"),
        ("Power\nGrid", "Water\nSupply"),
        ("Power\nGrid", "Hospital\nBackup"),
        ("Water\nPumps", "Water\nSupply"),
        ("Water\nPumps", "Hospital\nBackup"),
        ("Telecom\nNetwork", "Emergency\nResponse"),
        ("Water\nSupply", "Public\nHealth"),
        ("Hospital\nBackup", "Public\nHealth"),
        ("Hospital\nBackup", "Economic\nLoss"),
        ("Emergency\nResponse", "Economic\nLoss"),
    ]

    for src, dst in edges:
        sx, sy = nodes[src][0], nodes[src][1]
        dx, dy = nodes[dst][0], nodes[dst][1]
        sr = nodes[src][3]
        dr = nodes[dst][3]
        # Shorten arrow to not overlap circles
        angle = np.arctan2(dy - sy, dx - sx)
        ax.annotate("",
                    xy=(dx - dr * 0.9 * np.cos(angle), dy - dr * 0.9 * np.sin(angle)),
                    xytext=(sx + sr * 0.9 * np.cos(angle), sy + sr * 0.9 * np.sin(angle)),
                    arrowprops=dict(arrowstyle="-|>", color="#333333", lw=2, alpha=0.7))

    # Cascade label
    ax.text(10.0, 7.0, "Initial\nEvent", fontsize=10, color=RED, fontweight="bold",
            ha="center", style="italic")
    ax.text(10.0, 5.0, "Primary\nFailure", fontsize=10, color="#555555", fontweight="bold",
            ha="center", style="italic")
    ax.text(10.0, 3.0, "Secondary\nFailure", fontsize=10, color="#555555", fontweight="bold",
            ha="center", style="italic")
    ax.text(10.0, 1.0, "Consequences", fontsize=10, color="#555555", fontweight="bold",
            ha="center", style="italic")

    ax.set_title("Cascading Infrastructure Failures — Interdependency Network",
                 fontsize=15, fontweight="bold", color=BLUE, pad=10)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L10_cascading_failures.png"), dpi=200, bbox_inches="tight",
                facecolor="white")
    plt.close()


print("Generating figures...")
fig_risk_framework()
print("  L10_risk_framework.png")
fig_vulnerability_curve()
print("  L10_vulnerability_curve.png")
fig_mce_workflow()
print("  L10_mce_workflow.png")
fig_cascading_failures()
print("  L10_cascading_failures.png")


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
add_textbox(sl, 0.8, 3.5, 11.5, 1.0, "LECTURE 10", font_size=36, bold=True, color=WHITE)
add_textbox(sl, 0.8, 4.5, 11.5, 0.8, "Risk Assessment & Multi-Criteria Evaluation",
            font_size=24, color=TEAL)
add_textbox(sl, 0.8, 6.2, 11.5, 0.5, "University of Canterbury  |  Te Whare Wānanga o Waitaha",
            font_size=14, color="#667788")
add_notes(sl,
    "Welcome to Lecture 10 — the final lecture in the GIS component.\n"
    "- This lecture brings together everything: vector, raster, overlay, analysis.\n"
    "- Risk assessment: the ultimate application of GIS in civil engineering.\n"
    "- MCE: a systematic framework for spatial decision-making.\n"
    "- After today: exam preparation using the study tool.")


# ── Slide 2: Opening ────────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Think About It", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.2, 11.5, 1.5,
            "\"Risk = Hazard × Exposure × Vulnerability\"",
            font_size=32, bold=True, color=BLUE, alignment=PP_ALIGN.LEFT)
tf = add_rich_textbox(sl, 0.8, 3.5, 11.5, 3.5)
add_para(tf, "A magnitude 7 earthquake hits an uninhabited desert — high risk?", font_size=20, color="#555555", bullet=True)
add_para(tf, "A magnitude 5 earthquake hits a dense city of old buildings — high risk?", font_size=20, color="#555555", bullet=True)
add_para(tf, "A flood reaches a modern hospital with emergency generators — high risk?", font_size=20, color="#555555", bullet=True)
add_para(tf, "", font_size=12)
add_para(tf, "Risk depends on all three factors. GIS is the tool that overlays them.", font_size=18, bold=True, color=BLUE)
add_notes(sl,
    "Open with the risk equation and counterintuitive examples.\n"
    "- Desert earthquake: high hazard, zero exposure = zero risk.\n"
    "- City earthquake: moderate hazard, high exposure, high vulnerability = high risk.\n"
    "- Hospital flood: hazard present, exposure present, but low vulnerability (generators) = moderate risk.\n"
    "- The point: hazard alone is not risk. You need all three factors overlaid spatially.")


# ── Slide 3: Risk Framework (figure) ─────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "The Risk Framework", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L10_risk_framework.png"), 3.0, 0.8, width=7)
tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.5)
add_para(tf, "Risk exists only where all three circles overlap: hazard is present, something is exposed, and it is vulnerable.", font_size=16, color=DARK)
add_para(tf, "GIS overlays hazard maps + exposure data + vulnerability information to identify risk hotspots.", font_size=14, color="#888888")
add_notes(sl,
    "Walk through the Venn diagram.\n"
    "- Hazard: what can happen? (earthquake, flood, landslide, tsunami)\n"
    "- Exposure: what is at risk? (people, buildings, infrastructure, economy)\n"
    "- Vulnerability: how susceptible? (building fragility, social deprivation)\n"
    "- RISK exists only at the intersection of all three.\n"
    "- GIS is the natural platform: each factor is a spatial layer that can be overlaid.")


# ── Slide 4: Mapping Hazards ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Mapping Hazards", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Hazards are characterised by type, intensity, and return period:", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "Earthquakes — PGA maps, fault proximity, liquefaction susceptibility", font_size=17, color="#555555", bullet=True)
add_para(tf, "Flooding — depth maps, extent maps, return period (e.g. 1-in-100 year)", font_size=17, color="#555555", bullet=True)
add_para(tf, "Landslides — slope, geology, rainfall triggers", font_size=17, color="#555555", bullet=True)
add_para(tf, "Tsunami — inundation zones, wave height, arrival time", font_size=17, color="#555555", bullet=True)
add_para(tf, "Sea level rise — projected coastal inundation for +0.5m, +1m, +1.5m", font_size=17, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Return period: a 1-in-100 year flood has a 1% probability per year.", font_size=16, bold=True, color=TEAL)
add_para(tf, "In 50 years, the probability of at least one occurrence = 39%.", font_size=16, color="#888888")
add_para(tf, "", font_size=8)
add_para(tf, "NZ sources: GNS Active Faults, NIWA flood models, LINZ coastal data.", font_size=15, bold=True, color=BLUE)
add_notes(sl,
    "Walk through hazard types relevant to NZ.\n"
    "- Each hazard has a spatial footprint (map) and an intensity measure.\n"
    "- Return period is commonly misunderstood: 1-in-100 does NOT mean 'once per century'.\n"
    "- It means 1% chance per year. In 50 years: 1 - (0.99)^50 = 39% chance.\n"
    "- NZ has excellent hazard data: GNS for seismic, NIWA for flood, LINZ for coastal.\n"
    "- Hazard maps are raster layers — perfect for GIS overlay analysis.")


# ── Slide 5: Exposure ───────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Exposure — What Is at Risk?", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Quantifying what lies within the hazard zone:", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "People — population density (census meshblocks), time-of-day patterns", font_size=17, color="#555555", bullet=True)
add_para(tf, "Buildings — footprints, replacement value, occupancy type", font_size=17, color="#555555", bullet=True)
add_para(tf, "Infrastructure — roads, bridges, pipes, power lines", font_size=17, color="#555555", bullet=True)
add_para(tf, "Economic activity — business locations, agricultural land", font_size=17, color="#555555", bullet=True)
add_para(tf, "Environment — ecosystems, cultural heritage sites", font_size=17, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "GIS operation: spatial join / overlay of hazard layer with asset layers.", font_size=16, bold=True, color=TEAL)
add_para(tf, "", font_size=6)
add_para(tf, "Example: How many buildings are in the 1-in-100 year flood zone?", font_size=16, color=DARK)
add_para(tf, "  buildings_in_flood = gpd.sjoin(buildings, flood_zone_100yr)", font_size=15, bold=True, color="#555555")
add_notes(sl,
    "Exposure analysis is fundamentally a GIS overlay operation.\n"
    "- Hazard zone (polygon or raster) + asset layer (points or polygons).\n"
    "- Spatial join: which buildings intersect the flood zone?\n"
    "- Result: a count and list of exposed assets.\n"
    "- Can add economic value: sum replacement cost of exposed buildings.\n"
    "- Canterbury: 100,000+ properties assessed for earthquake exposure after 2010/2011.")


# ── Slide 6: Vulnerability — Physical Fragility Curves (figure) ──────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Vulnerability — Physical Fragility Curves", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L10_vulnerability_curve.png"), 2.0, 1.0, width=9.5)
tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.5)
add_para(tf, "Different building types sustain different damage at the same hazard intensity.", font_size=16, color=DARK)
add_para(tf, "Vulnerability curves convert hazard intensity to expected damage.", font_size=14, color="#888888")
add_notes(sl,
    "Walk through the vulnerability curve figure.\n"
    "- X-axis: hazard intensity (PGA, flood depth, wind speed).\n"
    "- Y-axis: damage ratio (0 = no damage, 1 = total loss).\n"
    "- S-shaped sigmoid: little damage at low intensity, rapid increase, then saturation.\n"
    "- Unreinforced masonry fails early (low threshold). Reinforced concrete much later.\n"
    "- These curves come from engineering research and post-event surveys.\n"
    "- In GIS: look up each building's type and apply the appropriate curve.")


# ── Slide 7: Social Vulnerability ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Social Vulnerability", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Physical vulnerability is not the whole picture:", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "NZ Deprivation Index (NZDep):", font_size=18, bold=True, color=TEAL)
add_para(tf, "Composite of 9 census variables: income, employment, education, housing, etc.", font_size=16, color="#555555", bullet=True)
add_para(tf, "Scale 1 (least deprived) to 10 (most deprived)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Available as meshblock-level spatial data", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Why it matters for risk:", font_size=18, bold=True, color=TEAL)
add_para(tf, "Deprived communities have less capacity to prepare, respond, and recover", font_size=16, color="#555555", bullet=True)
add_para(tf, "Same hazard, same building stock → worse outcomes in deprived areas", font_size=16, color="#555555", bullet=True)
add_para(tf, "Insurance rates lower, savings lower, recovery slower", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "GIS overlay: hazard + NZDep = identify communities at highest compound risk.", font_size=16, bold=True, color=BLUE)
add_notes(sl,
    "Social vulnerability adds a critical dimension beyond physical damage.\n"
    "- NZDep is the standard NZ measure — available as meshblock spatial data.\n"
    "- High deprivation areas have lower insurance, less savings, slower recovery.\n"
    "- After the Canterbury earthquakes: eastern suburbs (higher NZDep) recovered much slower.\n"
    "- GIS overlay: hazard zone + high NZDep meshblocks = priority areas for intervention.\n"
    "- This is increasingly required in council planning and resource consent decisions.")


# ── Slide 8: Consequence Assessment ─────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Consequence Assessment — Four Dimensions", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "1. Life Safety", font_size=20, bold=True, color=RED)
add_para(tf, "Fatalities, injuries, displaced people", font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "2. Economic", font_size=20, bold=True, color="#ffc107")
add_para(tf, "Direct damage costs, business interruption, repair", font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "3. Social", font_size=20, bold=True, color=TEAL)
add_para(tf, "Community disruption, cultural loss, wellbeing", font_size=15, color="#555555", bullet=True)
add_para(tf, "", font_size=6)
add_para(tf, "4. Environmental", font_size=20, bold=True, color="#28a745")
add_para(tf, "Ecosystem damage, contamination, biodiversity loss", font_size=15, color="#555555", bullet=True)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "GIS quantifies consequences spatially:", font_size=18, bold=True, color=BLUE)
add_para(tf2, "", font_size=8)
add_para(tf2, "Overlay hazard + exposure + vulnerability", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Sum damage across all exposed assets", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Map consequence intensity spatially", font_size=16, color="#555555", bullet=True)
add_para(tf2, "Aggregate by zone (suburb, district, region)", font_size=16, color="#555555", bullet=True)
add_para(tf2, "", font_size=8)
add_para(tf2, "Canterbury earthquakes:", font_size=16, bold=True, color=RED)
add_para(tf2, "185 fatalities", font_size=15, color="#555555", bullet=True)
add_para(tf2, "$40 billion economic loss", font_size=15, color="#555555", bullet=True)
add_para(tf2, "Massive social disruption", font_size=15, color="#555555", bullet=True)
add_para(tf2, "Avon River contamination", font_size=15, color="#555555", bullet=True)
add_notes(sl,
    "Four dimensions of consequence — all can be mapped with GIS.\n"
    "- Life safety: overlay population density with hazard intensity.\n"
    "- Economic: overlay building replacement value with damage ratio (from fragility curves).\n"
    "- Social: overlay NZDep with hazard zones.\n"
    "- Environmental: overlay sensitive ecosystems with hazard footprint.\n"
    "- Canterbury example: all four dimensions were devastating. GIS was essential for assessment.")


# ── Slide 9: Cascading Failures (figure) ────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Cascading Infrastructure Failures", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L10_cascading_failures.png"), 1.5, 0.8, width=10)
add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "Infrastructure systems are interdependent — failure in one can cascade through others.",
            font_size=14, color="#666666")
add_notes(sl,
    "Walk through the cascading failure diagram.\n"
    "- Earthquake damages the power grid.\n"
    "- No power → water pumps fail → no water supply.\n"
    "- No power → hospital switches to backup → eventually fails too.\n"
    "- No telecom → emergency response is compromised.\n"
    "- All paths lead to public health crisis and economic loss.\n"
    "- Canterbury 2011: all these cascades actually happened.\n"
    "- GIS maps the spatial extent of each failure layer.")


# ── Slide 10: [AUTHOR placeholder — Christchurch infrastructure] ─────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Christchurch Infrastructure Interdependencies", font_size=28, bold=True, color=BLUE)
# GISC101: DEM criterion map (MCE landfill example — shows terrain suitability)
gisc_dem_criterion = os.path.join(GISC_IMG, "L13_analyzing_raster", "L13_p44_img01.png")
# GISC101: final suitability map with 7 candidate sites
gisc_suitability = os.path.join(GISC_IMG, "L13_analyzing_raster", "L13_p55_img01.png")
if os.path.exists(gisc_dem_criterion) and os.path.exists(gisc_suitability):
    add_image(sl, gisc_dem_criterion, 0.8, 1.2, width=5.8, height=3.8)
    add_image(sl, gisc_suitability, 6.9, 1.2, width=5.8, height=3.8)
    add_textbox(sl, 0.8, 5.2, 5.8, 0.4, "DEM-based terrain criterion",
                font_size=12, color="#888888", alignment=PP_ALIGN.CENTER)
    add_textbox(sl, 6.9, 5.2, 5.8, 0.4, "Final suitability with candidate sites",
                font_size=12, color="#888888", alignment=PP_ALIGN.CENTER)
    tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.5)
    add_para(tf, "MCE maps multiple spatial criteria to identify optimal infrastructure siting.", font_size=16, color=DARK)
    add_para(tf, "The same approach applies to post-earthquake infrastructure prioritisation.", font_size=14, color="#888888")
else:
    add_textbox(sl, 1.5, 1.5, 10.5, 5.0,
                "[AUTHOR: add photo or diagram of Christchurch infrastructure\n"
                "interdependencies post-earthquake.\n\n"
                "Suggestions:\n"
                "- Map showing areas without water, power, and sewerage after Feb 2011\n"
                "- Photo of liquefaction damage to underground pipes\n"
                "- Diagram from Christchurch Lifelines Group showing infrastructure dependencies\n\n"
                "Key message: the spatial overlap of infrastructure failures\n"
                "determined which communities suffered the most.]",
                font_size=16, color="#999999", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "This slide should show real Christchurch post-earthquake infrastructure data.\n"
    "- The Lifelines Group documented infrastructure interdependencies in detail.\n"
    "- Eastern suburbs lost water, sewerage, AND road access simultaneously.\n"
    "- GIS maps of service outages showed the spatial pattern of compound failure.\n"
    "- This is the most powerful local example of cascading infrastructure risk.")


# ── Slide 11: LIVE DEMO ──────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0, "LIVE DEMO", font_size=44, bold=True, color=WHITE,
            alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 3.5, 11.5, 0.8, "L10_MCE_Weights.html",
            font_size=24, color=TEAL, alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 4.8, 11.5, 1.2,
            "Adjust criteria weights interactively and see how the\n"
            "optimal site changes — revealing the sensitivity of MCE to weight choices.",
            font_size=18, color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "DEMO TIME — open L10_MCE_Weights.html in the browser.\n"
    "- Show 3-4 candidate sites with multiple criteria scored.\n"
    "- Adjust weight sliders: slope, distance to road, flood risk, etc.\n"
    "- Show how the 'best' site changes when weights change.\n"
    "- Key insight: MCE results are only as good as the weight choices.\n"
    "- That is why sensitivity analysis is essential — slide 14 covers this.")


# ── Slide 12: MCE Workflow (figure) ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.2, 11.5, 0.6, "Multi-Criteria Evaluation (MCE) Workflow", font_size=28, bold=True, color=BLUE)
add_image(sl, os.path.join(FIG_DIR, "L10_mce_workflow.png"), 0.5, 1.0, width=8)
# GISC101: MCE workflow diagram (criteria -> normalise -> weight -> combine)
gisc_mce_workflow = os.path.join(GISC_IMG, "L13_analyzing_raster", "L13_p38_img01.png")
if os.path.exists(gisc_mce_workflow):
    add_image(sl, gisc_mce_workflow, 8.8, 0.9, width=4.2)
    add_textbox(sl, 8.8, 4.5, 4.2, 0.4, "MCE workflow detail (GISC101)",
                font_size=11, color="#888888", alignment=PP_ALIGN.CENTER)
tf = add_rich_textbox(sl, 0.8, 5.0, 11.5, 2.3)
add_para(tf, "MCE provides a systematic, transparent framework for spatial decisions.", font_size=16, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Identify criteria — what factors matter? (slope, access, flood risk, cost)", font_size=15, color="#555555", bullet=True)
add_para(tf, "Standardise — convert all criteria to a common 0-1 scale", font_size=15, color="#555555", bullet=True)
add_para(tf, "Weight — how important is each criterion relative to others?", font_size=15, color="#555555", bullet=True)
add_para(tf, "Compute — weighted sum: Score = w1×C1 + w2×C2 + ... + wn×Cn", font_size=15, color="#555555", bullet=True)
add_para(tf, "Sensitivity — vary weights to test robustness of the result", font_size=15, color="#555555", bullet=True)
add_notes(sl,
    "Walk through the 5-step MCE workflow.\n"
    "- Step 1: criteria selection — requires domain expertise and stakeholder input.\n"
    "- Step 2: standardisation — min-max scaling, rank scaling, or expert scoring.\n"
    "- Step 3: weighting — the most subjective step. Methods: equal weights, AHP, expert judgement.\n"
    "- Step 4: weighted sum — simple but powerful. Each location gets a composite score.\n"
    "- Step 5: sensitivity analysis — crucial! If the best site changes with small weight changes, the result is not robust.")


# ── Slide 13: Worked Example — Weighted Scores ──────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Worked Example: Site Selection", font_size=28, bold=True, color=BLUE)
# GISC101: DEM criterion and final suitability maps
gisc_dem_ex = os.path.join(GISC_IMG, "L13_analyzing_raster", "L13_p44_img01.png")
gisc_final_ex = os.path.join(GISC_IMG, "L13_analyzing_raster", "L13_p55_img01.png")
if os.path.exists(gisc_dem_ex):
    add_image(sl, gisc_dem_ex, 8.5, 0.4, width=2.3, height=1.5)
if os.path.exists(gisc_final_ex):
    add_image(sl, gisc_final_ex, 10.9, 0.4, width=2.3, height=1.5)
tf = add_rich_textbox(sl, 0.8, 1.2, 7.5, 6.0)
add_para(tf, "3 candidate sites, 4 criteria (standardised 0-1, higher = better):", font_size=17, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "                      Slope (0.3)    Road Access (0.25)    Flood Risk (0.25)    Cost (0.2)", font_size=15, bold=True, color=BLUE)
add_para(tf, "Site A:              0.8                 0.6                         0.9                       0.5", font_size=15, color="#555555")
add_para(tf, "Site B:              0.5                 0.9                         0.4                       0.8", font_size=15, color="#555555")
add_para(tf, "Site C:              0.7                 0.7                         0.7                       0.7", font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Weighted scores:", font_size=17, bold=True, color=TEAL)
add_para(tf, "Site A: 0.3(0.8) + 0.25(0.6) + 0.25(0.9) + 0.2(0.5) = 0.24 + 0.15 + 0.225 + 0.10 = 0.715", font_size=15, color="#555555")
add_para(tf, "Site B: 0.3(0.5) + 0.25(0.9) + 0.25(0.4) + 0.2(0.8) = 0.15 + 0.225 + 0.10 + 0.16 = 0.635", font_size=15, color="#555555")
add_para(tf, "Site C: 0.3(0.7) + 0.25(0.7) + 0.25(0.7) + 0.2(0.7) = 0.21 + 0.175 + 0.175 + 0.14 = 0.700", font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Result: Site A wins (0.715) — but how sensitive is this to weight choices?", font_size=17, bold=True, color=RED)
add_notes(sl,
    "Work through the calculation step by step.\n"
    "- Weights in parentheses — must sum to 1.0.\n"
    "- Each criterion is already standardised (0-1 scale).\n"
    "- Weighted sum: multiply each score by its weight and sum.\n"
    "- Site A wins narrowly over Site C. Site B is worst.\n"
    "- But: if we increase the road access weight, Site B (score 0.9) could win.\n"
    "- This is why sensitivity analysis matters — next slide.\n"
    "- This type of calculation will appear on the exam.")


# ── Slide 14: Sensitivity Analysis ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Sensitivity Analysis — Testing Weight Choices", font_size=28, bold=True, color=BLUE)
# GISC101: Phoenix air quality MCE example — demonstrates MCE transferability
gisc_phoenix = os.path.join(GISC_IMG, "L13_analyzing_raster", "L13_p57_img01.png")
if os.path.exists(gisc_phoenix):
    add_image(sl, gisc_phoenix, 8.5, 1.4, width=4.5)
    add_textbox(sl, 8.5, 5.4, 4.5, 0.5, "MCE applied to air quality\nmonitoring (Phoenix, AZ)",
                font_size=11, color="#888888", alignment=PP_ALIGN.CENTER)
tf = add_rich_textbox(sl, 0.8, 1.4, 7.5, 5.5)
add_para(tf, "What happens when weights change?", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "Approach 1 — One-at-a-time (OAT):", font_size=18, bold=True, color=TEAL)
add_para(tf, "Vary one weight from 0 to 1, redistribute rest proportionally", font_size=16, color="#555555", bullet=True)
add_para(tf, "Plot: score vs weight for each site — see where rankings swap", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Approach 2 — Equal weights baseline:", font_size=18, bold=True, color=TEAL)
add_para(tf, "Compare your weighted result to equal-weight result", font_size=16, color="#555555", bullet=True)
add_para(tf, "If the same site wins under both, the result is more robust", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Approach 3 — Rank reversal check:", font_size=18, bold=True, color=TEAL)
add_para(tf, "At what weight change does the 2nd-best site become 1st?", font_size=16, color="#555555", bullet=True)
add_para(tf, "If a tiny change flips the ranking, the decision is fragile", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "A robust MCE result survives reasonable weight variation.", font_size=16, bold=True, color=BLUE)
add_notes(sl,
    "Sensitivity analysis is the quality check for MCE.\n"
    "- OAT: simplest approach — vary one weight, keep ratio of others fixed.\n"
    "- Equal weights: a useful baseline — 'what if all criteria matter equally?'\n"
    "- Rank reversal: the critical test — how much change causes a different answer?\n"
    "- If the top site changes with a 5% weight shift, the result is not robust.\n"
    "- The demo (L10_MCE_Weights.html) lets students explore this interactively.")


# ── Slide 15: GIS as Integrating Platform ────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "GIS: The Integrating Platform for Risk", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Bringing it all together — GIS overlays the three risk components:", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "Layer 1 — Hazard maps (raster): PGA, flood depth, landslide susceptibility", font_size=17, color="#555555", bullet=True)
add_para(tf, "Layer 2 — Exposure data (vector): buildings, population, infrastructure", font_size=17, color="#555555", bullet=True)
add_para(tf, "Layer 3 — Vulnerability (vector + raster): fragility curves, NZDep, building age", font_size=17, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Overlay operations used:", font_size=18, bold=True, color=TEAL)
add_para(tf, "Spatial join — which assets are in the hazard zone?", font_size=16, color="#555555", bullet=True)
add_para(tf, "Raster extract — what is the hazard intensity at each asset?", font_size=16, color="#555555", bullet=True)
add_para(tf, "Zonal statistics — aggregate risk by suburb, district, region", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "Output: a risk map showing WHERE the highest risk is and WHO is most affected.", font_size=16, bold=True, color=BLUE)
add_notes(sl,
    "This slide synthesises the whole course.\n"
    "- Hazard maps are rasters (from Lecture 8: raster analysis).\n"
    "- Exposure data is vectors (from Lectures 3-6: vector analysis).\n"
    "- Overlay uses spatial joins and raster-vector interaction (Lecture 8).\n"
    "- Zonal stats aggregate results (Lecture 8: zonal operations).\n"
    "- The risk map is the ultimate GIS product for civil engineering.")


# ── Slide 16: Building a Risk Register ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Building a Risk Register with GIS", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "A risk register is a structured database of identified risks:", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "For each asset (building, bridge, pipe segment):", font_size=17, bold=True, color=TEAL)
add_para(tf, "Location (coordinates, district)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Hazard intensity at that location (from raster extraction)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Vulnerability class (building type, age, condition)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Expected damage (from fragility curve lookup)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Consequence (replacement cost × damage ratio)", font_size=16, color="#555555", bullet=True)
add_para(tf, "Risk score (likelihood × consequence)", font_size=16, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "GIS automates this for thousands of assets simultaneously.", font_size=16, bold=True, color=BLUE)
add_para(tf, "Output: a GeoDataFrame that IS the risk register — each row is an asset with its risk score.", font_size=15, color="#888888")
add_notes(sl,
    "A risk register is the practical output of risk assessment.\n"
    "- Each asset gets a row with hazard, vulnerability, damage, and risk score.\n"
    "- GIS automates the spatial lookups: hazard intensity at each location.\n"
    "- The fragility curve converts intensity to damage ratio.\n"
    "- Consequence = replacement cost x damage ratio.\n"
    "- Risk = likelihood (return period) x consequence.\n"
    "- In Python: this is a GeoDataFrame — each row is an asset, each column is a risk attribute.")


# ── Slide 17: Future — GeoAI and Machine Learning ───────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "The Future: GeoAI and Machine Learning", font_size=28, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "Where GIS is heading:", font_size=18, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "Automated feature extraction — ML identifies buildings from satellite imagery", font_size=17, color="#555555", bullet=True)
add_para(tf, "Predictive hazard mapping — neural networks learn from past events", font_size=17, color="#555555", bullet=True)
add_para(tf, "Real-time risk monitoring — IoT sensors + GIS dashboards", font_size=17, color="#555555", bullet=True)
add_para(tf, "Digital twins — virtual replicas of cities for scenario testing", font_size=17, color="#555555", bullet=True)
add_para(tf, "Explainable AI — models that tell you WHY a location is high risk", font_size=17, color="#555555", bullet=True)
add_para(tf, "", font_size=8)
add_para(tf, "The fundamentals do not change:", font_size=18, bold=True, color=TEAL)
add_para(tf, "You still need to understand data models, CRS, spatial relationships, and risk frameworks.", font_size=16, color="#555555")
add_para(tf, "AI enhances GIS — it does not replace spatial thinking.", font_size=16, bold=True, color=BLUE)
add_notes(sl,
    "Brief look forward — keep this aspirational but grounded.\n"
    "- GeoAI is growing fast: automated building detection, flood prediction, landslide susceptibility.\n"
    "- But the fundamentals of this course remain essential.\n"
    "- You cannot use GeoAI effectively without understanding CRS, data models, and spatial reasoning.\n"
    "- Digital twins of cities are being built by councils and consultancies now.\n"
    "- Students who understand both GIS fundamentals AND ML will be highly employable.")


# ── Slide 18: Key Concepts ────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "KEY CONCEPTS", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Today's Takeaways", font_size=28, bold=True, color=BLUE)

tf = add_rich_textbox(sl, 0.8, 2.2, 11.5, 4.5)
add_para(tf, "1.  Risk = Hazard × Exposure × Vulnerability — all three must overlap spatially", font_size=20, color=DARK)
add_para(tf, "2.  Vulnerability curves convert hazard intensity to expected damage", font_size=20, color=DARK)
add_para(tf, "3.  Infrastructure failures cascade — GIS maps the interdependencies", font_size=20, color=DARK)
add_para(tf, "4.  MCE: standardise criteria → weight → compute composite → test sensitivity", font_size=20, color=DARK)
add_para(tf, "5.  GIS integrates all risk components — the risk map is the ultimate output", font_size=20, color=DARK)
add_notes(sl,
    "Recap the five key concepts for this final lecture.\n"
    "- These map to exam question 5 (Week 5 risk/MCE content).\n"
    "- Concept 1 (risk equation) is the foundation — must be understood.\n"
    "- Concept 4 (MCE workflow) will likely have a calculation component on the exam.\n"
    "- Concept 5 ties the whole course together: GIS is the integration platform.")


# ── Slide 19: Discussion ──────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_textbox(sl, 0.8, 0.4, 11.5, 0.6, "Discussion", font_size=14, bold=True, color=TEAL)
add_textbox(sl, 0.8, 1.5, 11.5, 1.5,
            "\"Design an MCE for selecting a landfill site —\n"
            "what criteria and weights would you use?\"",
            font_size=24, bold=True, color=BLUE)
tf = add_rich_textbox(sl, 0.8, 3.8, 11.5, 3.5)
add_para(tf, "Consider:", font_size=18, color="#555555")
add_para(tf, "Distance from residential areas (buffer analysis)", font_size=16, color="#888888", bullet=True)
add_para(tf, "Groundwater depth and vulnerability", font_size=16, color="#888888", bullet=True)
add_para(tf, "Transport access (distance to major road)", font_size=16, color="#888888", bullet=True)
add_para(tf, "Slope and soil stability", font_size=16, color="#888888", bullet=True)
add_para(tf, "Distance from waterways and sensitive ecosystems", font_size=16, color="#888888", bullet=True)
add_para(tf, "Land cost and ownership", font_size=16, color="#888888", bullet=True)
add_para(tf, "", font_size=10)
add_para(tf, "How would you assign weights? What if the community prioritises\n"
             "groundwater protection over transport cost?", font_size=16, bold=True, color=RED)
add_notes(sl,
    "Open discussion — 3-5 minutes in small groups.\n"
    "- Landfill siting is a classic MCE problem with real NZ examples.\n"
    "- Good criteria: distance from houses, groundwater depth, slope, road access, waterways.\n"
    "- Weights reflect values: environmental groups prioritise water quality; council prioritises cost.\n"
    "- Key point: different stakeholders assign different weights → potentially different 'best' site.\n"
    "- This is why MCE must be transparent and include sensitivity analysis.\n"
    "- This exact question type could appear on the exam.")


# ── Slide 20: Course Wrap-Up ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 1.0, 11.5, 0.8, "Course Wrap-Up", font_size=20, color="#aabbc8",
            alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 2.0, 11.5, 1.0, "What You Have Learned",
            font_size=32, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)
tf = add_rich_textbox(sl, 2.0, 3.2, 9.5, 2.5)
add_para(tf, "GIS foundations, data quality, vector analysis, cartography", font_size=18, color=TEAL)
add_para(tf, "Raster analysis, terrain products, hydrological modelling", font_size=18, color=TEAL)
add_para(tf, "Risk assessment, MCE, spatial decision-making", font_size=18, color=TEAL)
add_para(tf, "All implemented in Python — reproducible, scalable, industry-ready", font_size=18, color=TEAL)
add_textbox(sl, 0.8, 5.5, 11.5, 0.8,
            "Exam Preparation: Study Tool (347 MCQs)  |  Practice Questions  |  Office Hours",
            font_size=18, color="#aabbc8", alignment=PP_ALIGN.CENTER)
add_textbox(sl, 0.8, 6.5, 11.5, 0.5,
            "Written Exam: 1.5 hours  |  5 questions  |  40% of GIS component",
            font_size=16, color="#667788", alignment=PP_ALIGN.CENTER)
add_notes(sl,
    "Final slide — wrap up the entire GIS component.\n"
    "- 10 lectures, 4 labs, 5 quizzes — now it is exam preparation time.\n"
    "- Study tool has 347 MCQs covering all topics with instant feedback.\n"
    "- Exam: 1.5 hours, 5 questions (one per week), pen and paper.\n"
    "- Encourage students: if you did the quizzes and study tool, no surprises.\n"
    "- Thank the class for their engagement. Wish them well for the exam.")


# Save
pptx_path = os.path.join("Lectures", "Lecture10_RiskAssessmentMCE.pptx")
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

h = doc.add_heading("Lecture 10 — Risk Assessment & Multi-Criteria Evaluation", level=1)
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
    ("Demo", "L10_MCE_Weights.html"),
    ("Week", "5 of 5"),
    ("Prerequisite", "All previous lectures. Students should understand vector/raster analysis, overlay operations, and terrain products."),
]
for label, value in meta:
    p = doc.add_paragraph()
    run = p.add_run(f"{label}: ")
    run.bold = True
    p.add_run(value)

doc.add_paragraph("")

notes = [
    ("Slide 1: Title",
     "Welcome to Lecture 10 — the final lecture in the GIS component. This lecture brings together "
     "everything: vector analysis, raster analysis, overlay operations, and spatial decision-making. "
     "Risk assessment is the ultimate application of GIS in civil engineering. MCE provides a "
     "systematic framework for spatial decisions. After today: exam preparation."),

    ("Slide 2: Opening — Risk equation",
     "Start with counterintuitive examples. Desert earthquake: high hazard, zero exposure = zero risk. "
     "City earthquake: moderate hazard, high exposure, high vulnerability = high risk. Hospital flood: "
     "hazard present, exposure present, low vulnerability (generators) = moderate risk. The point: "
     "hazard alone is not risk — you need all three overlaid spatially."),

    ("Slide 3: Risk Framework",
     "Walk through the Venn diagram. Hazard: what can happen. Exposure: what is at risk. Vulnerability: "
     "how susceptible. Risk exists only at the intersection. GIS is the natural platform because each "
     "factor is a spatial layer."),

    ("Slide 4: Mapping Hazards",
     "Walk through NZ-relevant hazard types. Each has a spatial footprint and intensity measure. "
     "Return period: 1-in-100 year = 1% per year, NOT once per century. In 50 years: 39% probability. "
     "NZ data sources: GNS for seismic, NIWA for flood, LINZ for coastal."),

    ("Slide 5: Exposure",
     "Exposure is fundamentally a GIS overlay operation. Hazard zone + asset layer = exposed assets. "
     "Spatial join in GeoPandas: gpd.sjoin(buildings, flood_zone). Add economic value by summing "
     "replacement costs. Canterbury: 100,000+ properties assessed post-earthquake."),

    ("Slide 6: Vulnerability — Fragility Curves",
     "Walk through the S-shaped vulnerability curves. Different building types sustain different damage "
     "at the same intensity. Unreinforced masonry fails early; reinforced concrete much later. These "
     "curves come from engineering research and post-event surveys."),

    ("Slide 7: Social Vulnerability",
     "NZDep: composite of 9 census variables, scale 1-10, meshblock level. Deprived communities have "
     "less capacity to prepare, respond, and recover. After Canterbury earthquakes: eastern suburbs "
     "(higher NZDep) recovered slower. GIS overlay: hazard + NZDep = priority areas."),

    ("Slide 8: Consequence Assessment",
     "Four dimensions: life safety, economic, social, environmental. All can be mapped with GIS. "
     "Canterbury: 185 fatalities, $40B economic loss, massive social disruption, river contamination."),

    ("Slide 9: Cascading Failures",
     "Walk through the network diagram. Earthquake damages power grid. No power leads to water pump "
     "failure, hospital backup failure, telecom failure. All paths lead to public health crisis and "
     "economic loss. This actually happened in Canterbury 2011."),

    ("Slide 10: Christchurch Infrastructure",
     "Author placeholder: add post-earthquake infrastructure map or photo. The Lifelines Group "
     "documented interdependencies. Eastern suburbs lost water, sewerage, and road access simultaneously."),

    ("Slide 11: LIVE DEMO — MCE Weights",
     "Open L10_MCE_Weights.html. Show candidate sites with criteria. Adjust weight sliders. Show how "
     "the 'best' site changes when weights change. Key insight: MCE is only as good as the weights."),

    ("Slide 12: MCE Workflow",
     "Five steps: identify criteria, standardise scores, assign weights, compute composite, test "
     "sensitivity. Step 3 (weighting) is the most subjective. Methods: equal weights, AHP, expert "
     "judgement. Step 5 (sensitivity) is the quality check."),

    ("Slide 13: Worked Example — Site Selection",
     "Work through the calculation: 3 sites, 4 criteria, weighted sum. Site A wins (0.715) over "
     "Site C (0.700) and Site B (0.635). But: changing weights could flip the ranking. This type "
     "of calculation will appear on the exam."),

    ("Slide 14: Sensitivity Analysis",
     "Three approaches: OAT (vary one weight at a time), equal weights baseline, rank reversal check. "
     "A robust result survives reasonable weight variation. If a 5% change flips the ranking, the "
     "decision is fragile."),

    ("Slide 15: GIS as Integrating Platform",
     "Synthesis slide. Hazard maps (rasters from Lecture 8) + exposure (vectors from Lectures 3-6) "
     "+ vulnerability (vector + raster) = risk map. Operations: spatial join, raster extract, zonal "
     "stats. The risk map is the ultimate GIS product."),

    ("Slide 16: Risk Register",
     "A risk register is a structured database. Each asset gets: location, hazard intensity, "
     "vulnerability class, expected damage, consequence, risk score. In Python: a GeoDataFrame "
     "where each row is an asset with risk attributes."),

    ("Slide 17: GeoAI and Future",
     "Brief forward look: automated feature extraction, predictive hazard mapping, real-time monitoring, "
     "digital twins, explainable AI. But fundamentals remain essential: CRS, data models, spatial "
     "reasoning. AI enhances GIS; it does not replace spatial thinking."),

    ("Slide 18: Key Concepts",
     "Five takeaways: (1) risk equation, (2) vulnerability curves, (3) cascading failures, "
     "(4) MCE workflow, (5) GIS integrates all components. These map to exam question 5."),

    ("Slide 19: Discussion — Landfill MCE",
     "Small group discussion: design an MCE for landfill siting. Good criteria: distance from houses, "
     "groundwater, slope, road access, waterways. Different stakeholders assign different weights. "
     "This illustrates why transparency and sensitivity analysis are essential."),

    ("Slide 20: Course Wrap-Up",
     "Final slide. 10 lectures, 4 labs, 5 quizzes complete. Study tool: 347 MCQs with instant feedback. "
     "Exam: 1.5 hours, 5 questions (one per week), pen and paper. Quizzes 10% (2.5% each), written "
     "exam 40%. Encourage students and wish them well."),
]

for slide_title, note in notes:
    h = doc.add_heading(slide_title, level=2)
    for run in h.runs:
        run.font.color.rgb = DocRGB(15, 52, 96)
        run.font.size = DocPt(13)
    doc.add_paragraph(note)
    doc.add_paragraph("")

notes_path = os.path.join("Lectures", "notes", "Lecture10_Notes.docx")
doc.save(notes_path)
print(f"Saved: {notes_path}")
print("\nDone! Lecture 10 complete.")
