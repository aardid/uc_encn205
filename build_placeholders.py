"""
Create placeholder files for Lecture 11 (Surveying -> GIS) and Lab 5.
These are structural placeholders only — content to be developed once
last year's field survey data is available.
"""
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
import json

DARK_BLUE = RGBColor(0x0F, 0x34, 0x60)
CYAN      = RGBColor(0x00, 0xB4, 0xD8)
FOOTER_BG = RGBColor(0x0D, 0x0D, 0x1A)
WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
DARK_T    = RGBColor(0x1A, 0x1A, 0x2E)
MID_G     = RGBColor(0x44, 0x55, 0x66)
AMBER     = RGBColor(0xFF, 0xBF, 0x00)
W = Inches(13.333)
FOOTER_Y  = Inches(6.7)
FOOTER_H  = Inches(0.45)
TEMPLATE  = "Lectures/Lecture01_WhyLocationMatters.pptx"


# ── Lecture 11 placeholder PPTX ─────────────────────────────────────────────
def build_L11():
    src = Presentation(TEMPLATE)
    prs = Presentation()
    prs.slide_width  = src.slide_width
    prs.slide_height = src.slide_height

    def blank():
        return prs.slides.add_slide(prs.slide_layouts[6])

    def rect(sld, x, y, w, h, color, text="", sz=11, tc=WHITE, bold=False, al=PP_ALIGN.LEFT):
        sh = sld.shapes.add_shape(1, x, y, w, h)
        sh.fill.solid(); sh.fill.fore_color.rgb = color; sh.line.fill.background()
        if text:
            tf = sh.text_frame; tf.word_wrap = True
            p = tf.paragraphs[0]; p.alignment = al
            r = p.add_run(); r.text = text
            r.font.size = Pt(sz); r.font.color.rgb = tc; r.font.bold = bold
        return sh

    def txb(sld, x, y, w, h, text, sz=18, color=DARK_T, bold=False, ital=False):
        tb = sld.shapes.add_textbox(x, y, w, h)
        tf = tb.text_frame; tf.word_wrap = True
        p = tf.paragraphs[0]
        r = p.add_run(); r.text = text
        r.font.size = Pt(sz); r.font.color.rgb = color
        r.font.bold = bold; r.font.italic = ital
        return tb

    def footer(sld, txt):
        rect(sld, 0, FOOTER_Y, W, FOOTER_H, FOOTER_BG, txt, 9, WHITE, False, PP_ALIGN.CENTER)

    # Title slide
    sld = blank()
    rect(sld, 0, 0, W, Inches(0.08), DARK_BLUE)
    rect(sld, Inches(0.55), Inches(0.2), Inches(2.2), Inches(0.55),
         CYAN, "LECTURE 11", 13, WHITE, True, PP_ALIGN.CENTER)
    txb(sld, Inches(0.55), Inches(1.1), Inches(11.8), Inches(1.5),
        "Surveying to GIS: From Total Station to GeoPackage", 32, DARK_BLUE, bold=True)
    rect(sld, Inches(0.55), Inches(2.8), Inches(11.8), Inches(1.0),
         AMBER, "PLACEHOLDER — Content to be developed using last year's field survey data.", 18, DARK_T, False)
    txb(sld, Inches(0.55), Inches(4.0), Inches(11.8), Inches(0.5),
        "Week 6  |  Integration of field measurement and GIS", 14, MID_G)
    footer(sld, "ENCN205  |  Applied Data Analysis for Civil and Natural Systems  |  University of Canterbury")

    # Placeholder structure slide
    sld2 = blank()
    rect(sld2, 0, 0, W, Inches(0.08), DARK_BLUE)
    rect(sld2, Inches(0.55), Inches(0.18), Inches(1.8), Inches(0.5),
         CYAN, "LECTURE 11", 12, WHITE, True, PP_ALIGN.CENTER)
    txb(sld2, Inches(0.55), Inches(0.82), Inches(11.8), Inches(0.65),
        "PLANNED LECTURE STRUCTURE", 22, DARK_BLUE, bold=True)
    rect(sld2, Inches(0.55), Inches(1.55), Inches(11.8), Inches(0.04), CYAN)
    content = [
        "1.   From field to file: the data collection to GIS pipeline",
        "2.   Total station survey data: point lists, traverse adjustments, coordinate output",
        "3.   GNSS survey data: RTK coordinates, accuracy assessment, OPUS processing",
        "4.   Importing survey coordinates into Python / geopandas",
        "5.   Assigning CRS: NZTM2000 for all NZ survey work",
        "6.   Creating a GeoPackage from survey data",
        "7.   Quality checking: comparing survey points to existing base data",
        "8.   Worked example: [TO BE DEVELOPED using last year's survey dataset]",
        "",
        "NOTE: This lecture will be developed once last year's field survey data",
        "is available from Dr Dave Bracken. Contact: dave.bracken@canterbury.ac.nz",
    ]
    tb = sld2.shapes.add_textbox(Inches(0.55), Inches(1.75), Inches(11.8), Inches(4.8))
    tf = tb.text_frame; tf.word_wrap = True
    for i, line in enumerate(content):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_before = Pt(6)
        r = p.add_run(); r.text = line
        r.font.size = Pt(16 if not line.startswith("NOTE") else 13)
        r.font.color.rgb = DARK_T if not line.startswith("NOTE") else AMBER
        r.font.italic = line.startswith("NOTE")
    footer(sld2, "ENCN205  |  Lecture 11: Surveying to GIS  |  PLACEHOLDER")

    prs.save("Lectures/Lecture11_SurveyingToGIS_PLACEHOLDER.pptx")
    print("Saved: Lectures/Lecture11_SurveyingToGIS_PLACEHOLDER.pptx")


# ── Lab 5 Jupyter Notebook placeholder ──────────────────────────────────────
def build_lab5_notebook():
    nb = {
        "nbformat": 4,
        "nbformat_minor": 5,
        "metadata": {
            "kernelspec": {"display_name": "Python 3 (encn205)", "language": "python", "name": "encn205"},
            "language_info": {"name": "python", "version": "3.10.0"}
        },
        "cells": [
            {
                "cell_type": "markdown",
                "metadata": {},
                "source": [
                    "# Lab 5 — Surveying to GIS: From Total Station to GeoPackage\n",
                    "\n",
                    "> **PLACEHOLDER** — This notebook will be developed using last year's field survey data  \n",
                    "> from the ENCN205 surveying component (Dr Dave Bracken).  \n",
                    "> Contact: dave.bracken@canterbury.ac.nz\n",
                    "\n",
                    "**Week 6 | ENCN205 Applied Data Analysis for Civil and Natural Systems**\n",
                    "\n",
                    "---\n",
                    "\n",
                    "## Learning Objectives\n",
                    "\n",
                    "By the end of this lab, students will be able to:\n",
                    "\n",
                    "1. Import total station or GNSS survey coordinates into Python as a GeoDataFrame\n",
                    "2. Assign the correct CRS (NZTM2000 / EPSG:2193) to field-collected data\n",
                    "3. Perform basic quality checks on survey data (precision, outlier detection)\n",
                    "4. Export survey data to GeoPackage format for use in QGIS or further analysis\n",
                    "5. Overlay survey data with existing spatial layers (LINZ, council data)\n",
                    "\n",
                    "---\n",
                    "\n",
                    "## Prerequisites\n",
                    "\n",
                    "- Completion of Labs 1–4\n",
                    "- Completion of field surveying component (Weeks 1–2)\n",
                    "- Last year's survey dataset (to be provided by course coordinator)\n",
                ]
            },
            {
                "cell_type": "markdown",
                "metadata": {},
                "source": [
                    "## Section 1 — Setup\n",
                    "\n",
                    "*[TO BE DEVELOPED]*\n"
                ]
            },
            {
                "cell_type": "code",
                "execution_count": None,
                "metadata": {},
                "outputs": [],
                "source": [
                    "# Standard imports — same environment as Labs 1-4\n",
                    "import geopandas as gpd\n",
                    "import pandas as pd\n",
                    "import numpy as np\n",
                    "import matplotlib.pyplot as plt\n",
                    "from shapely.geometry import Point\n",
                    "\n",
                    "# Survey data file — to be provided\n",
                    "# SURVEY_FILE = 'Data/survey_2025_PointList.csv'  # update path when data available\n",
                    "print('Setup complete. Awaiting survey data file.')\n"
                ]
            },
            {
                "cell_type": "markdown",
                "metadata": {},
                "source": [
                    "## Section 2 — Load Survey Coordinates\n",
                    "\n",
                    "*[TO BE DEVELOPED — will use last year's CSV point list from total station]*\n",
                    "\n",
                    "Expected columns: `Point_ID`, `Easting`, `Northing`, `Height`, `Code`, `Description`\n"
                ]
            },
            {
                "cell_type": "code",
                "execution_count": None,
                "metadata": {},
                "outputs": [],
                "source": [
                    "# Placeholder: load survey CSV\n",
                    "# df = pd.read_csv(SURVEY_FILE)\n",
                    "# gdf = gpd.GeoDataFrame(\n",
                    "#     df,\n",
                    "#     geometry=gpd.points_from_xy(df['Easting'], df['Northing']),\n",
                    "#     crs='EPSG:2193'  # NZTM2000\n",
                    "# )\n",
                    "# print(f'Loaded {len(gdf)} survey points')\n",
                    "# gdf.head()\n"
                ]
            },
            {
                "cell_type": "markdown",
                "metadata": {},
                "source": [
                    "## Section 3 — Quality Checks\n",
                    "\n",
                    "*[TO BE DEVELOPED]*\n",
                    "\n",
                    "- Check for duplicate point IDs\n",
                    "- Check coordinate range (should be within Canterbury region)\n",
                    "- Identify outliers using statistical methods\n",
                    "- Compare to known control points\n"
                ]
            },
            {
                "cell_type": "markdown",
                "metadata": {},
                "source": [
                    "## Section 4 — Overlay with Existing Data\n",
                    "\n",
                    "*[TO BE DEVELOPED]*\n",
                    "\n",
                    "- Load a base layer from LINZ (cadastral, topographic)\n",
                    "- Spatial join survey points to parcels or features\n",
                    "- Visualise survey points on an interactive map\n"
                ]
            },
            {
                "cell_type": "markdown",
                "metadata": {},
                "source": [
                    "## Section 5 — Export to GeoPackage\n",
                    "\n",
                    "*[TO BE DEVELOPED]*\n",
                    "\n",
                    "- Export processed survey GeoDataFrame to GeoPackage\n",
                    "- Verify file can be opened in QGIS\n",
                    "- Document metadata (date, instrument, operator, CRS, accuracy)\n"
                ]
            },
            {
                "cell_type": "markdown",
                "metadata": {},
                "source": [
                    "---\n",
                    "\n",
                    "## Assessment Sign-Off Criteria\n",
                    "\n",
                    "*[TO BE DEFINED once lab content is developed]*\n",
                    "\n",
                    "1. Successfully import survey coordinates and assign EPSG:2193\n",
                    "2. Identify and document any outlier or suspicious points\n",
                    "3. Produce a map showing survey points overlaid on a base layer\n",
                    "4. Export to GeoPackage and verify\n",
                    "5. Explain to the demonstrator: what is the difference between your survey CRS and WGS84?\n",
                    "\n",
                    "---\n",
                    "*ENCN205 | Applied Data Analysis for Civil and Natural Systems | University of Canterbury*\n"
                ]
            }
        ]
    }
    with open("Labs/Lab5_SurveyingToGIS_PLACEHOLDER.ipynb", "w", encoding="utf-8") as f:
        json.dump(nb, f, indent=1, ensure_ascii=False)
    print("Saved: Labs/Lab5_SurveyingToGIS_PLACEHOLDER.ipynb")


# ── Lab 5 Instructions PDF (write as HTML for now) ─────────────────────────
def build_lab5_instructions():
    html = """<!DOCTYPE html>
<html><head><meta charset="UTF-8">
<title>Lab 5 Instructions — Surveying to GIS</title>
<style>
body{font-family:Arial,sans-serif;max-width:800px;margin:40px auto;padding:0 20px;color:#222;}
h1{color:#0f3460;border-bottom:2px solid #00b4d8;padding-bottom:8px;}
h2{color:#0f3460;}
.placeholder{background:#fff8e1;border-left:4px solid #ffbf00;padding:12px 16px;margin:20px 0;}
.badge{background:#0f3460;color:white;padding:2px 10px;border-radius:12px;font-size:0.85em;}
table{border-collapse:collapse;width:100%;}
th,td{border:1px solid #ddd;padding:8px;text-align:left;}
th{background:#0f3460;color:white;}
</style></head><body>
<span class="badge">ENCN205</span>
<h1>Lab 5 — Surveying to GIS: From Total Station to GeoPackage</h1>
<p><strong>Week 6 | Applied Data Analysis for Civil and Natural Systems</strong></p>

<div class="placeholder">
<strong>&#9888; PLACEHOLDER</strong> — This lab will be developed using last year's field survey
data from the ENCN205 surveying component. Content will be finalised once data is available
from Dr Dave Bracken (dave.bracken@canterbury.ac.nz).
</div>

<h2>Learning Objectives</h2>
<p>By the end of this lab, students will be able to:</p>
<ol>
<li>Import total station or GNSS survey coordinates into Python as a GeoDataFrame</li>
<li>Assign the correct CRS (NZTM2000 / EPSG:2193) to field-collected data</li>
<li>Perform basic quality checks on survey data (precision, outlier detection)</li>
<li>Export survey data to GeoPackage format for QGIS or further analysis</li>
<li>Overlay survey data with existing spatial layers from LINZ</li>
</ol>

<h2>Prerequisites</h2>
<ul>
<li>Completion of Labs 1–4</li>
<li>Completion of field surveying component (Weeks 1–2)</li>
<li>Last year's survey dataset (provided by course coordinator)</li>
</ul>

<h2>Planned Lab Structure</h2>
<table>
<tr><th>Section</th><th>Topic</th><th>Status</th></tr>
<tr><td>1</td><td>Setup and data loading</td><td>PLACEHOLDER</td></tr>
<tr><td>2</td><td>Load survey coordinates, assign CRS</td><td>PLACEHOLDER</td></tr>
<tr><td>3</td><td>Quality checks and outlier detection</td><td>PLACEHOLDER</td></tr>
<tr><td>4</td><td>Overlay with LINZ base data</td><td>PLACEHOLDER</td></tr>
<tr><td>5</td><td>Export to GeoPackage</td><td>PLACEHOLDER</td></tr>
</table>

<h2>Assessment Sign-Off Criteria</h2>
<p><em>To be defined once lab content is developed. Expected criteria:</em></p>
<ol>
<li>Successfully import survey coordinates and assign EPSG:2193</li>
<li>Identify and document any outlier or suspicious points</li>
<li>Produce a map showing survey points overlaid on a base layer</li>
<li>Export to GeoPackage and verify</li>
<li>Explain: what is the difference between your survey CRS and WGS84?</li>
</ol>

<hr>
<p><em>ENCN205 | Applied Data Analysis for Civil and Natural Systems | University of Canterbury</em></p>
</body></html>"""
    with open("Labs/Lab5_Instructions_PLACEHOLDER.html", "w", encoding="utf-8") as f:
        f.write(html)
    print("Saved: Labs/Lab5_Instructions_PLACEHOLDER.html")


build_L11()
build_lab5_notebook()
build_lab5_instructions()
print("Placeholder files complete.")
