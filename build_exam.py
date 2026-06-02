"""
Build the ENCN205 GIS Component Written Exam — Word document.

6 questions: Q1-Q5 (one per week, 10 marks each) + Q6 (map critique with images, 10 marks).
Total: 60 marks.  Duration: 2 hours.  Worth 40% of GIS component.

Output: Assessment/ENCN205_GIS_Exam.docx
"""

from docx import Document
from docx.shared import Pt, Inches, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
import os

GISC_IMG = os.path.join("GISC101", "extracted_images")

os.makedirs("Assessment", exist_ok=True)

doc = Document()

# ── Page setup ────────────────────────────────────────────────────────────────
for section in doc.sections:
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(2.5)

style = doc.styles["Normal"]
style.font.name = "Calibri"
style.font.size = Pt(11)
style.paragraph_format.space_after = Pt(4)
style.paragraph_format.line_spacing = 1.15


# ── Helper functions ──────────────────────────────────────────────────────────
def add_heading_styled(text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.color.rgb = RGBColor(15, 52, 96)
    return h


def add_bold_text(paragraph, bold_text, normal_text=""):
    run = paragraph.add_run(bold_text)
    run.bold = True
    if normal_text:
        paragraph.add_run(normal_text)


def marks_tag(marks):
    return f"[{marks} mark{'s' if marks != 1 else ''}]"


def add_answer_lines(n=4):
    for _ in range(n):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run("_" * 95)
        run.font.color.rgb = RGBColor(200, 200, 200)
        run.font.size = Pt(9)


def add_answer_space(lines=6):
    for _ in range(lines):
        doc.add_paragraph("")


# ── Title page ────────────────────────────────────────────────────────────────
for _ in range(4):
    doc.add_paragraph("")

title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = title.add_run("ENCN205")
run.bold = True
run.font.size = Pt(28)
run.font.color.rgb = RGBColor(15, 52, 96)

subtitle = doc.add_paragraph()
subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = subtitle.add_run("Applied Data Analysis for Civil and Natural Systems")
run.font.size = Pt(16)
run.font.color.rgb = RGBColor(68, 85, 102)

doc.add_paragraph("")

exam_title = doc.add_paragraph()
exam_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = exam_title.add_run("GIS Component — Written Exam")
run.bold = True
run.font.size = Pt(20)
run.font.color.rgb = RGBColor(15, 52, 96)

doc.add_paragraph("")

# Exam details table
details = [
    ("Duration", "2 hours"),
    ("Total Marks", "60"),
    ("Weight", "40% of GIS component"),
    ("Questions", "6 (answer ALL questions)"),
    ("Materials", "Closed book — no notes or electronic devices"),
]

table = doc.add_table(rows=len(details), cols=2)
table.alignment = WD_TABLE_ALIGNMENT.CENTER
table.style = "Table Grid"
for i, (label, value) in enumerate(details):
    row = table.rows[i]
    cell_l = row.cells[0]
    cell_r = row.cells[1]
    cell_l.width = Cm(4)
    cell_r.width = Cm(8)
    p = cell_l.paragraphs[0]
    run = p.add_run(label)
    run.bold = True
    run.font.size = Pt(11)
    p = cell_r.paragraphs[0]
    run = p.add_run(value)
    run.font.size = Pt(11)
    # Shade label column
    shading = cell_l._element.get_or_add_tcPr()
    shading_elm = shading.makeelement(qn("w:shd"), {
        qn("w:fill"): "E8F0FE",
        qn("w:val"): "clear",
    })
    shading.append(shading_elm)

doc.add_paragraph("")

# Student info
info_table = doc.add_table(rows=2, cols=2)
info_table.alignment = WD_TABLE_ALIGNMENT.CENTER
info_table.style = "Table Grid"
labels = [("Full Name:", ""), ("University ID:", "")]
for i, (label, _) in enumerate(labels):
    row = info_table.rows[i]
    cell_l = row.cells[0]
    cell_r = row.cells[1]
    cell_l.width = Cm(4)
    cell_r.width = Cm(8)
    p = cell_l.paragraphs[0]
    run = p.add_run(label)
    run.bold = True
    run.font.size = Pt(11)
    # Set minimum height for writing space
    tr = row._tr
    trPr = tr.get_or_add_trPr()
    trHeight = trPr.makeelement(qn("w:trHeight"), {
        qn("w:val"): "500",
        qn("w:hRule"): "atLeast",
    })
    trPr.append(trHeight)

doc.add_paragraph("")

instructions = doc.add_paragraph()
instructions.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = instructions.add_run("Instructions")
run.bold = True
run.font.size = Pt(13)
run.font.color.rgb = RGBColor(15, 52, 96)

inst_items = [
    "Answer ALL six questions in the spaces provided.",
    "Each question is worth 10 marks (60 marks total).",
    "Questions 1–5 have three parts: (a) worth 5 marks, (b) worth 3 marks, and (c) worth 2 marks.",
    "Question 6 is a map critique question with images — parts are (a) 5 marks, (b) 3 marks, and (c) 2 marks.",
    "Show your working where calculations are required.",
    "Diagrams and sketches may be used to support your answers.",
    "Write clearly and concisely — marks are awarded for accuracy and understanding, not length.",
]
for item in inst_items:
    p = doc.add_paragraph(item, style="List Bullet")
    p.paragraph_format.space_after = Pt(2)

# Page break before questions
doc.add_page_break()


# ══════════════════════════════════════════════════════════════════════════════
# QUESTION 1 — Week 1: GIS Fundamentals & Data Quality
# L1: GIS Fundamentals, L2: Data Quality and Future GIS, Lab 1
# ══════════════════════════════════════════════════════════════════════════════
add_heading_styled("Question 1 — GIS Fundamentals and Data Quality", level=2)

p = doc.add_paragraph()
p.add_run("Topics: ").bold = True
p.add_run("L1 (GIS Fundamentals), L2 (Data Quality & Future GIS), Lab 1  |  ")
p.add_run("Total: 10 marks").bold = True

doc.add_paragraph("")

# Part (a)
p = doc.add_paragraph()
add_bold_text(p, "(a) ", f"{marks_tag(5)}")
doc.add_paragraph(
    "A regional council is building a GIS database for managing its three-waters "
    "infrastructure (drinking water, stormwater, and wastewater). The project involves "
    "combining data from multiple sources: field GPS surveys, council spreadsheets, "
    "scanned historical maps, and a national topographic dataset.")

doc.add_paragraph(
    "Explain what a Geographic Information System (GIS) is and describe its key components. "
    "For this three-waters project, discuss three specific data quality issues that could "
    "arise when integrating data from these different sources. For each issue, name the "
    "relevant data quality dimension (e.g., positional accuracy, attribute accuracy, "
    "completeness, logical consistency, lineage) and explain how it could affect engineering "
    "decisions."
)

add_answer_lines(16)
doc.add_paragraph("")

# Part (b)
p = doc.add_paragraph()
add_bold_text(p, "(b) ", f"{marks_tag(3)}")
doc.add_paragraph(
    "The council currently stores its pipe network data as Shapefiles. A consultant "
    "recommends migrating to GeoPackage format. Compare GeoPackage and Shapefile for "
    "this use case, giving at least three specific technical advantages of the recommended "
    "format. Why does format choice matter for long-term asset management?"
)

add_answer_lines(12)
doc.add_paragraph("")

# Part (c)
p = doc.add_paragraph()
add_bold_text(p, "(c) ", f"{marks_tag(2)}")
doc.add_paragraph(
    "A student loads a CSV file of borehole locations into Python using pandas. The CSV "
    "has 'easting' and 'northing' columns in NZTM2000 coordinates. Describe the steps "
    "to convert this DataFrame into a GeoPandas GeoDataFrame with the correct coordinate "
    "reference system assigned."
)

add_answer_lines(8)

doc.add_page_break()


# ══════════════════════════════════════════════════════════════════════════════
# QUESTION 2 — Week 2: Spatial Data Models & CRS
# L3: Spatial Data Models, L4: CRS and Projections, Lab 2
# ══════════════════════════════════════════════════════════════════════════════
add_heading_styled("Question 2 — Spatial Data Models and Coordinate Reference Systems", level=2)

p = doc.add_paragraph()
p.add_run("Topics: ").bold = True
p.add_run("L3 (Spatial Data Models), L4 (CRS & Projections), Lab 2  |  ")
p.add_run("Total: 10 marks").bold = True

doc.add_paragraph("")

# Part (a)
p = doc.add_paragraph()
add_bold_text(p, "(a) ", f"{marks_tag(5)}")
doc.add_paragraph(
    "An engineering consultant receives borehole location data as a CSV file with "
    "'longitude' and 'latitude' columns. They load it into GeoPandas and calculate "
    "the distance between two boreholes using the .distance() method. The result "
    "is 0.0042.")

doc.add_paragraph(
    "Their colleague points out that the GeoDataFrame's CRS is WGS84 (EPSG:4326).")

doc.add_paragraph(
    "Explain why this distance value is not meaningful for engineering purposes. "
    "Describe the complete steps the consultant should take to obtain a correct distance "
    "in metres, including which CRS they should use for New Zealand data and why. "
    "In your answer, explain the difference between a geographic and a projected "
    "coordinate system."
)

add_answer_lines(16)
doc.add_paragraph("")

# Part (b)
p = doc.add_paragraph()
add_bold_text(p, "(b) ", f"{marks_tag(3)}")
doc.add_paragraph(
    "GIS data can be represented using either the vector or the raster data model.")

doc.add_paragraph(
    "Compare the vector and raster data models. For each, describe the type of geometry "
    "or structure used to represent spatial features, give one example of data that is "
    "best suited to that model in a civil engineering context, and state one key limitation."
)

add_answer_lines(12)
doc.add_paragraph("")

# Part (c)
p = doc.add_paragraph()
add_bold_text(p, "(c) ", f"{marks_tag(2)}")
doc.add_paragraph(
    "Explain the difference between the set_crs() and to_crs() functions in GeoPandas. "
    "For each, give one situation where it would be the correct function to use."
)

add_answer_lines(8)

doc.add_page_break()


# ══════════════════════════════════════════════════════════════════════════════
# QUESTION 3 — Week 3: Spatial Relationships & Vector Analysis
# L5: Spatial Relationships, L6: Vector Analysis, Lab 3
# ══════════════════════════════════════════════════════════════════════════════
add_heading_styled("Question 3 — Spatial Relationships and Vector Analysis", level=2)

p = doc.add_paragraph()
p.add_run("Topics: ").bold = True
p.add_run("L5 (Spatial Relationships), L6 (Vector Analysis), Lab 3  |  ")
p.add_run("Total: 10 marks").bold = True

doc.add_paragraph("")

# Part (a)
p = doc.add_paragraph()
add_bold_text(p, "(a) ", f"{marks_tag(5)}")
doc.add_paragraph(
    "A city council wants to identify all residential buildings within 100 metres of the "
    "coast that are in high-deprivation areas (deprivation index 8, 9, or 10). "
    "They have three datasets, all in NZTM2000 (EPSG:2193):")

items_a = [
    "A building footprint layer (polygons) with a 'use' column (residential, commercial, industrial).",
    "A coastline layer (polyline).",
    "A statistical area layer (polygons) with a 'deprivation_index' column (1 = least deprived to 10 = most deprived).",
]
for item in items_a:
    p = doc.add_paragraph(item, style="List Bullet")
    p.paragraph_format.space_after = Pt(1)

doc.add_paragraph(
    "Describe, step by step, the GIS workflow you would use to answer this question. "
    "For each step, name the specific spatial operation (e.g., buffer, spatial join, clip, "
    "attribute filter, dissolve) and explain what it achieves."
)

add_answer_lines(16)
doc.add_paragraph("")

# Part (b)
p = doc.add_paragraph()
add_bold_text(p, "(b) ", f"{marks_tag(3)}")
doc.add_paragraph(
    "A spatial join of 500 building points to 80 census area polygons returns 573 rows "
    "instead of 500. Explain what caused the additional rows and describe two different "
    "approaches to resolve this so that each building appears only once in the output."
)

add_answer_lines(12)
doc.add_paragraph("")

# Part (c)
p = doc.add_paragraph()
add_bold_text(p, "(c) ", f"{marks_tag(2)}")
doc.add_paragraph(
    "Explain the difference between gpd.clip() and gpd.overlay() with how='intersection'. "
    "In what situation would you choose one over the other?"
)

add_answer_lines(8)

doc.add_page_break()


# ══════════════════════════════════════════════════════════════════════════════
# QUESTION 4 — Week 4: Cartography & Raster Analysis
# L7: Cartography, L8: Raster Analysis, Lab 4
# ══════════════════════════════════════════════════════════════════════════════
add_heading_styled("Question 4 — Cartography and Raster Analysis", level=2)

p = doc.add_paragraph()
p.add_run("Topics: ").bold = True
p.add_run("L7 (Cartography), L8 (Raster Analysis), Lab 4  |  ")
p.add_run("Total: 10 marks").bold = True

doc.add_paragraph("")

# Part (a)
p = doc.add_paragraph()
add_bold_text(p, "(a) ", f"{marks_tag(5)}")
doc.add_paragraph(
    "You have a 10-metre resolution DEM of a coastal town and need to assess flood risk "
    "from a projected sea-level rise of 3.0 metres. Describe the complete raster analysis "
    "workflow to:")

items_4a = [
    "Create a flood inundation map (Boolean mask of affected cells).",
    "Calculate the total flooded area in hectares.",
    "Compute the slope of the terrain in the flooded zone.",
]
for i, item in enumerate(items_4a):
    p = doc.add_paragraph(item, style="List Number")
    p.paragraph_format.space_after = Pt(1)

doc.add_paragraph(
    "For each step, state the map algebra expression or NumPy operation you would use "
    "and classify it as a local, focal, zonal, or global operation."
)

add_answer_lines(16)
doc.add_paragraph("")

# Part (b)
p = doc.add_paragraph()
add_bold_text(p, "(b) ", f"{marks_tag(3)}")
doc.add_paragraph(
    "A graduate engineer produces a choropleth map of earthquake damage costs per suburb "
    "for an insurance report. The map uses a rainbow colour scheme (red, orange, yellow, "
    "green, blue) with Equal Interval classification. However, 90% of suburbs have costs "
    "below $1M while two suburbs exceed $50M.")

doc.add_paragraph(
    "Identify two problems with this map design. For each, explain why it is poor "
    "cartographic practice and recommend a specific improvement. Reference Bertin's "
    "visual variables where appropriate."
)

add_answer_lines(12)
doc.add_paragraph("")

# Part (c)
p = doc.add_paragraph()
add_bold_text(p, "(c) ", f"{marks_tag(2)}")
doc.add_paragraph(
    "A DEM has a resolution of 25 metres. A flood mask identifies 1,840 cells as inundated. "
    "A slope analysis using np.gradient(dem, 25) returns a maximum gradient value of 0.34 "
    "in the flooded zone.")

doc.add_paragraph(
    "Calculate: (i) the total flooded area in hectares, and (ii) the maximum slope angle "
    "in degrees. Show your working."
)

add_answer_lines(8)

doc.add_page_break()


# ══════════════════════════════════════════════════════════════════════════════
# QUESTION 5 — Week 5: Hydrological Analysis & Risk Assessment
# L9: Hydrological Analysis, L10: Risk Assessment / MCE
# ══════════════════════════════════════════════════════════════════════════════
add_heading_styled("Question 5 — Hydrological Analysis and Risk Assessment", level=2)

p = doc.add_paragraph()
p.add_run("Topics: ").bold = True
p.add_run("L9 (Hydrological Analysis), L10 (Risk Assessment & MCE)  |  ")
p.add_run("Total: 10 marks").bold = True

doc.add_paragraph("")

# Part (a)
p = doc.add_paragraph()
add_bold_text(p, "(a) ", f"{marks_tag(5)}")
doc.add_paragraph(
    "Describe the complete GIS workflow to delineate a catchment boundary and extract "
    "the stream network from a DEM. Your answer should cover:")

items_5a = [
    "Why hydrological conditioning (sink filling) is necessary as a first step.",
    "How the D8 flow direction algorithm works.",
    "How flow accumulation is computed and used to define stream channels.",
    "How a pour point is used to delineate the catchment boundary.",
]
for item in items_5a:
    p = doc.add_paragraph(item, style="List Bullet")
    p.paragraph_format.space_after = Pt(1)

doc.add_paragraph("")
add_answer_lines(16)
doc.add_paragraph("")

# Part (b)
p = doc.add_paragraph()
add_bold_text(p, "(b) ", f"{marks_tag(3)}")
doc.add_paragraph(
    "A council is selecting a site for a new stormwater detention pond using Multi-Criteria "
    "Evaluation. Three candidate sites are scored on four criteria as shown in the table below. "
    "The weights are: Flood reduction (0.35), Cost (0.25), Environmental impact (0.20), "
    "Access (0.20).")

# MCE table
mce_table = doc.add_table(rows=4, cols=5)
mce_table.style = "Table Grid"
mce_table.alignment = WD_TABLE_ALIGNMENT.CENTER
headers = ["", "Flood Reduction", "Cost", "Environmental", "Access"]
data = [
    ["Site A", "0.9", "0.5", "0.7", "0.8"],
    ["Site B", "0.6", "0.8", "0.9", "0.7"],
    ["Site C", "0.7", "0.7", "0.6", "0.9"],
]
for j, h in enumerate(headers):
    cell = mce_table.rows[0].cells[j]
    p = cell.paragraphs[0]
    run = p.add_run(h)
    run.bold = True
    run.font.size = Pt(10)
    shading = cell._element.get_or_add_tcPr()
    shading_elm = shading.makeelement(qn("w:shd"), {
        qn("w:fill"): "E8F0FE",
        qn("w:val"): "clear",
    })
    shading.append(shading_elm)
for i, row_data in enumerate(data):
    for j, val in enumerate(row_data):
        cell = mce_table.rows[i + 1].cells[j]
        p = cell.paragraphs[0]
        run = p.add_run(val)
        run.font.size = Pt(10)
        if j == 0:
            run.bold = True

doc.add_paragraph("")
doc.add_paragraph(
    "Calculate the composite weighted score for each site and rank them. "
    "If the Flood Reduction weight is increased from 0.35 to 0.45 (with Cost reduced to 0.15), "
    "does the ranking change? What does this tell us about the robustness of the decision?"
)

add_answer_lines(12)
doc.add_paragraph("")

# Part (c)
p = doc.add_paragraph()
add_bold_text(p, "(c) ", f"{marks_tag(2)}")
doc.add_paragraph(
    "Explain what cascading infrastructure failures are and give a specific example "
    "relevant to Christchurch. How can GIS be used to identify infrastructure systems "
    "that are vulnerable to cascading failures?"
)

add_answer_lines(8)

doc.add_page_break()


# ══════════════════════════════════════════════════════════════════════════════
# QUESTION 6 — Map Critique (Cross-cutting: L2, L7, L8)
# Students analyse real map images and identify cartographic problems
# ══════════════════════════════════════════════════════════════════════════════
add_heading_styled("Question 6 — Map Critique", level=2)

p = doc.add_paragraph()
p.add_run("Topics: ").bold = True
p.add_run("L2 (Data Quality), L7 (Cartography), L8 (Raster Analysis)  |  ")
p.add_run("Total: 10 marks").bold = True

doc.add_paragraph("")

p = doc.add_paragraph()
p.add_run("The following maps all contain cartographic or analytical problems. "
          "For each part, study the map(s) provided and answer the question.").italic = True

doc.add_paragraph("")

# Part (a) — Poverty standardization: percentage vs raw count
p = doc.add_paragraph()
add_bold_text(p, "(a) ", f"{marks_tag(5)}")
doc.add_paragraph(
    "The two maps below show the same US poverty data. Map A (top) displays poverty as a "
    "percentage of the population per county. Map B (bottom) displays the raw count of "
    "people in poverty per county."
)

# Embed the poverty standardization image
img_path_a = os.path.join(GISC_IMG, "L7_p44_img01.png")
if os.path.exists(img_path_a):
    doc.add_picture(img_path_a, width=Inches(4.5))
    last_p = doc.paragraphs[-1]
    last_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap = doc.add_paragraph("Figure Q6.1 — US poverty data: percentage (top) vs raw count (bottom)")
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.runs[0].font.size = Pt(9)
    cap.runs[0].font.italic = True
    cap.runs[0].font.color.rgb = RGBColor(100, 100, 100)

doc.add_paragraph("")
doc.add_paragraph(
    "Identify and explain why one of these maps is misleading for a choropleth representation. "
    "In your answer:\n"
    "  (i) State which map is problematic and explain the specific cartographic error.\n"
    "  (ii) Explain what 'normalisation' means in this context and why it matters.\n"
    "  (iii) Give a civil engineering example where this same mistake could lead to "
    "a poor decision (e.g., hazard mapping, infrastructure planning)."
)

add_answer_lines(14)
doc.add_paragraph("")

# Part (b) — Classification comparison
p = doc.add_paragraph()
add_bold_text(p, "(b) ", f"{marks_tag(3)}")
doc.add_paragraph(
    "The three maps below show the same dataset classified using three different methods: "
    "Equal Interval, Natural Breaks (Jenks), and Quantile."
)

# Embed the classification comparison image
img_path_b = os.path.join(GISC_IMG, "L7_p45_img01.png")
if os.path.exists(img_path_b):
    doc.add_picture(img_path_b, width=Inches(4.5))
    last_p = doc.paragraphs[-1]
    last_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap = doc.add_paragraph("Figure Q6.2 — Same data with Equal Interval, Natural Breaks, and Quantile classification")
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.runs[0].font.size = Pt(9)
    cap.runs[0].font.italic = True
    cap.runs[0].font.color.rgb = RGBColor(100, 100, 100)

doc.add_paragraph("")
doc.add_paragraph(
    "The underlying data is highly right-skewed (most values are low, with a few extreme outliers).\n"
    "  (i) Which classification method is least appropriate for this data distribution, and why?\n"
    "  (ii) Which method would you recommend for an engineering report showing flood damage costs "
    "across suburbs, and justify your choice."
)

add_answer_lines(10)

doc.add_page_break()

# Part (c) — Ecological fallacy / aggregation
p = doc.add_paragraph()
add_bold_text(p, "(c) ", f"{marks_tag(2)}")
doc.add_paragraph(
    "The two maps below show the same US presidential election data. The top map displays "
    "results at the county level using winner-take-all colouring (red or blue). The bottom "
    "map blends colours based on the actual vote proportions."
)

# Embed the election ecological fallacy image
img_path_c = os.path.join(GISC_IMG, "L7_p47_img01.png")
if os.path.exists(img_path_c):
    doc.add_picture(img_path_c, width=Inches(4.0))
    last_p = doc.paragraphs[-1]
    last_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap = doc.add_paragraph("Figure Q6.3 — US 2012 election: county-level winner-take-all (top) vs blended (bottom)")
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.runs[0].font.size = Pt(9)
    cap.runs[0].font.italic = True
    cap.runs[0].font.color.rgb = RGBColor(100, 100, 100)

doc.add_paragraph("")
doc.add_paragraph(
    "Explain the 'ecological fallacy' and how it applies to the top map. "
    "Why might the top map give a misleading impression of the election outcome?"
)

add_answer_lines(8)


# ── End page ──────────────────────────────────────────────────────────────────
doc.add_page_break()

end = doc.add_paragraph()
end.alignment = WD_ALIGN_PARAGRAPH.CENTER
for _ in range(6):
    doc.add_paragraph("")

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("END OF EXAM")
run.bold = True
run.font.size = Pt(16)
run.font.color.rgb = RGBColor(15, 52, 96)

doc.add_paragraph("")

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("Total: 60 marks")
run.font.size = Pt(12)
run.font.color.rgb = RGBColor(100, 100, 100)


# ── Save ──────────────────────────────────────────────────────────────────────
out_path = os.path.join("Assessment", "ENCN205_GIS_Exam.docx")
doc.save(out_path)
print(f"Saved: {out_path}")
print("6 questions × 10 marks = 60 marks total")
print("Q1-Q5: (a) 5 marks, (b) 3 marks, (c) 2 marks each")
print("Q6: Map critique with images — (a) 5 marks, (b) 3 marks, (c) 2 marks")
