"""Generate ENCN205 course review PDF from the synthesis report."""
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.lib.enums import TA_LEFT
from reportlab.lib import colors
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, PageBreak,
    Table, TableStyle, ListFlowable, ListItem, KeepTogether
)

OUT = r"\\file\Usersa$\aar135\Home\Desktop\projects\00_courses\ENCN205_new\ENCN205_Course_Review_2026.pdf"

styles = getSampleStyleSheet()
body = ParagraphStyle('body', parent=styles['BodyText'], fontSize=10, leading=14, spaceAfter=6, alignment=TA_LEFT)
h1 = ParagraphStyle('h1', parent=styles['Heading1'], fontSize=18, leading=22, spaceBefore=12, spaceAfter=10, textColor=colors.HexColor('#0b3d66'))
h2 = ParagraphStyle('h2', parent=styles['Heading2'], fontSize=13, leading=17, spaceBefore=14, spaceAfter=6, textColor=colors.HexColor('#0b3d66'))
h3 = ParagraphStyle('h3', parent=styles['Heading3'], fontSize=11, leading=14, spaceBefore=8, spaceAfter=4, textColor=colors.HexColor('#333333'))
meta = ParagraphStyle('meta', parent=body, fontSize=9, textColor=colors.grey)
callout = ParagraphStyle('callout', parent=body, fontSize=10, leftIndent=10, rightIndent=10,
                         borderColor=colors.HexColor('#d94848'), borderWidth=0.8, borderPadding=6,
                         backColor=colors.HexColor('#fdecec'), spaceBefore=6, spaceAfter=8)
bullet = ParagraphStyle('bullet', parent=body, leftIndent=14, bulletIndent=4, spaceAfter=3)

def P(t): return Paragraph(t, body)
def B(t): return Paragraph(t, bullet, bulletText='•')

def bullets(items):
    return ListFlowable(
        [ListItem(Paragraph(x, body), leftIndent=14, value='circle') for x in items],
        bulletType='bullet', start='circle', leftIndent=14
    )

story = []

story.append(Paragraph("ENCN205 — 2026 Course Review", h1))
story.append(Paragraph("Deep per-artifact review: lectures, labs, demos, and assessment", meta))
story.append(Paragraph("Reviewer: Claude (automated review) &nbsp;·&nbsp; For: David Dempsey &nbsp;·&nbsp; Date: 15 April 2026", meta))
story.append(Spacer(1, 8))

story.append(Paragraph("Headline", h2))
story.append(P("<b>Strong foundation, B+ overall.</b> The course is pedagogically sound, NZ-contextualised, "
               "and technically current. But it is not yet ready to ship: there are hard blockers "
               "(Lecture 11, Lab 5, empty <font face='Courier'>Data/</font>, missing dates) and a consistent "
               "pattern of missing worked examples across otherwise strong lectures."))

story.append(Paragraph("Critical blockers (fix before term starts)", h2))
story.append(Paragraph(
    "<b>These five items are the highest priority.</b> Everything else can wait until these are resolved.",
    callout))
story.append(bullets([
    "<b>Lecture 11 is a 2-slide placeholder.</b> Title plus an 8-topic outline, no content. Contact Dr Bracken "
    "for the prior-year survey dataset; minimum viable is 5 slides (field data types → RTK accuracy → Python "
    "import → CRS assignment → QA checklist).",
    "<b>Lab 5 cannot run.</b> Notebook and HTML instructions are skeletons; no survey CSV exists. Schedule risk: "
    "if field data from Weeks 1–2 is not processed by Week 5, students lose 2–3 lab hours. Release a dummy CSV "
    "by end of Week 3 as a backup.",
    "<b>The <font face='Courier'>Data/</font> folder is empty.</b> All labs run (synthetic / built-in data), so it "
    "is hidden, but students never practice <font face='Courier'>.read_file()</font> on real multi-format data — "
    "the single most common workflow in industry. Populate with: sample GeoPackage (Lab 1/2), 1 km² NZDEM GeoTIFF "
    "tile (Lab 3), survey CSV (Lab 5), plus a README with LINZ attribution.",
    "<b>Course outline has 'To be announced' for mid-term and exam dates.</b> Unprofessional for a published "
    "outline; publish by Week 2.",
    "<b>The 40%-on-both gate-keeping rule is punitive</b> and probably unnecessary. Consider removing or softening.",
]))

story.append(PageBreak())
story.append(Paragraph("Lectures (L1–L12)", h2))
story.append(P("<b>Course-level arc is sound.</b> Motivation (L1–2) → models &amp; CRS (L3–5) → operations "
               "(L6, L8) → applications (L7, L9–10) → integration (L11–12). Dependencies are correct."))
story.append(P("<b>Systemic weakness: worked examples are scarce.</b> L2 (error propagation), L5 (network distance "
               "reversing Euclidean), L9 (runoff water balance), and L10 (H×E×V calculation) all introduce formulas "
               "without doing a numerical example. Add one worked slide per lecture."))

story.append(Paragraph("Per-lecture highlights", h3))
lecture_items = [
    ("L1 WhyLocationMatters (33 sl)", "Strong Canterbury framing. Add explicit learning-outcome slide; link Python "
     "libraries to specific labs."),
    ("L2 DataQuality / Ethics (23 sl)", "Excellent. 'What you don't know can get you fired' framing plus Te Mana "
     "Raraunga treatment is a standout. Missing: worked error-propagation example and a 'fit for purpose' decision tree."),
    ("L3 SpatialDataModels (59 sl)", "Dense. 'Representation Problem' section needs splitting. Add a visual of a "
     "GeoDataFrame (table + geometry column)."),
    ("L4 CRS / Projections (54 sl)", "Technically rigorous, NZ-specific (NZGD2000, NZTM2000, NZVD2016, Christchurch "
     "Drainage Datum). Add visual comparison of three projections and an explicit 'never compute distance in "
     "lat/long' rule."),
    ("L5 SpatialRelationships (54 sl)", "Tobler's Law well framed. DE-9IM is too formal for 2nd year — cut or defer. "
     "Add a network-vs-Euclidean worked example."),
    ("L6 VectorAnalysis (59 sl)", "Eight operations, heavy. Add a side-by-side truth-table visual of Intersect / "
     "Union / Identity and a full pipeline worked example."),
    ("L7 Cartography (22 sl)", "Only 22 slides for all of cartography is compressed — extend to ~30. Add a 'which "
     "map type?' decision tree (choropleth vs proportional symbol vs dot density)."),
    ("L8 RasterAnalysis (60 sl)", "Map-algebra taxonomy good. Add a 4-panel visual (DEM / hillshade / slope / aspect) "
     "and explicit link forward to L9."),
    ("L9 Hydrology (54 sl)", "D8 clear, but 'fill sinks' only appears in the warm-up — pull it into the main slides. "
     "Add a runoff balance worked example."),
    ("L10 RiskAssessment (55 sl)", "Lyttelton Port case study is excellent. Needs a numerical H×E×V walkthrough and "
     "an MCE sensitivity workflow."),
    ("L11 SurveyingToGIS", "<font color='#d94848'><b>PLACEHOLDER — see blocker #1.</b></font>"),
    ("L12 FutureGIS / StatsBridge (19 sl)", "Too compressed for a synthesis lecture. Add concrete passive-vs-active "
     "RS example (Sentinel-2 vs LiDAR) and one spatial-regression example to actually cross the stats bridge."),
]
story.append(bullets([f"<b>{t}.</b> {d}" for t, d in lecture_items]))

story.append(PageBreak())
story.append(Paragraph("Labs", h2))
lab_data = [
    ["Lab", "State", "Biggest issue"],
    ["L1 Spatial Data & CRS (35 cells)", "Excellent; PDF↔notebook aligned", "No real data files — only synthetic"],
    ["L2 Vector Analysis (32 cells)", "Excellent; capstone exposure task", "All-synthetic data; no CRS-mismatch debugging example"],
    ["L3 Raster Analysis (30 cells)", "Good, slightly less scaffolded", "No real GeoTIFF; students never touch rioxarray on real data"],
    ["L4 QGIS Map Production (12 pp PDF)", "Strong step-by-step", "No screenshots — GUI lab without visuals is hard for beginners"],
    ["L5 SurveyingToGIS", "PLACEHOLDER", "See blocker #2"],
]
tbl = Table(lab_data, colWidths=[5.0*cm, 5.0*cm, 7.0*cm])
tbl.setStyle(TableStyle([
    ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#0b3d66')),
    ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
    ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
    ('FONTSIZE', (0, 0), (-1, -1), 9),
    ('VALIGN', (0, 0), (-1, -1), 'TOP'),
    ('GRID', (0, 0), (-1, -1), 0.4, colors.grey),
    ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.HexColor('#f4f6f9')]),
    ('LEFTPADDING', (0, 0), (-1, -1), 4),
    ('RIGHTPADDING', (0, 0), (-1, -1), 4),
    ('TOPPADDING', (0, 0), (-1, -1), 4),
    ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
]))
story.append(tbl)
story.append(Spacer(1, 8))
story.append(P("<b>Ramp is appropriate.</b> The toolchain mix (Python Labs 1–3 + QGIS Lab 4) is justified but never "
               "explained to students — add a 'when to use Python vs QGIS' slide."))
story.append(P("<b>Assessment:</b> each lab has 5–6 observable sign-off criteria, but rubrics are binary "
               "(done/not done) with no weighting or partial-credit guidance."))

story.append(Paragraph("Interactive Demos (L01–L10)", h2))
story.append(P("<b>Look-and-feel is consistently excellent</b> — shared dark theme, Plotly-based, all self-contained. "
               "Feels like one author. Each demo is paired to its lecture and has explicit reflection prompts."))
story.append(P("<b>Best of the set:</b> L04 CRS (explicit 'MEANINGLESS for distance!' message), L05 SpatialPredicates "
               "(direct visual set logic), L07 Classification (side-by-side map + histogram), L10 MCE (weight "
               "normalisation is correct and the ranking flip is the 'aha')."))
story.append(Paragraph("Issues worth fixing", h3))
story.append(bullets([
    "<b>L03 Vector/Raster</b> — concept is right but the visualisation does not actually show vector's strength; "
    "students see 'polygons vs heatmap' rather than what each is good at. Reframe around a concrete question "
    "('which buildings are in the neighbourhood of high elevation?').",
    "<b>L08 Hillshade (3.1 MB)</b> and <b>L09 FlowAccumulation (200 KB)</b> embed full rasters and are slow. "
    "Pre-render tiles or use external data.",
    "<b>No accessibility</b>: no ARIA labels, no keyboard navigation, mouse-only sliders. WCAG 2.1 AA gap — "
    "matters for UC compliance.",
    "<b>CDN dependency on Plotly</b> — demos break offline. Low priority unless you plan to run without wifi.",
    "<b>No success criteria</b>: most demos say 'play and observe.' Add 2–3 guiding questions per demo.",
]))

story.append(PageBreak())
story.append(Paragraph("Assessment — Outline, Question Bank, Quizzes", h2))

story.append(Paragraph("Course Outline", h3))
story.append(bullets([
    "Learning outcomes are clear but <b>non-SMART</b>. Rewrite with Bloom verbs: 'execute spatial queries, joins, "
    "and overlays on vector/raster data using Python/QGIS and interpret within engineering constraints.'",
    "Workload accounting (142 hrs) is transparent and fits the 15-pt standard.",
    "Graduate attributes (Washington Accord WA5) referenced but acronyms not defined.",
    "<b>Under-emphasises data ethics / Te Mana Raraunga</b> despite it appearing in lectures and quizzes — worth "
    "elevating to an explicit learning outcome.",
]))

story.append(Paragraph("Question Bank (320 items)", h3))
story.append(bullets([
    "Distribution across L1–L10 is roughly even; difficulty 30% easy / 50% moderate / 20% hard.",
    "<b>Every item is MCQ</b> — zero short-answer or numerical. Add 10–15% constructed-response for higher Bloom levels.",
    "<b>Items to revise:</b> Q40 (conflates continuous soil properties with categorical soil types), Q51 "
    "(NZGD1949→2000 shift is spatially variable, not uniformly 200 m), Q75 (mark allocation mismatch), "
    "Q52 (meridional circuits — too niche, consider cutting).",
    "<b>Coverage gaps:</b> error/confusion matrices, temporal/change-detection, network routing, rioxarray syntax, "
    "indigenous data sovereignty.",
]))

story.append(Paragraph("Formative Quiz — Week 3 (10 MCQ, L1–L4)", h3))
story.append(P("Well-aligned, all keys verified correct, good inline feedback. UX gaps: no post-quiz review, no "
               "restart, no PDF export. Difficulty slightly hard for week 3 — rebalance to 40/50/10."))

story.append(Paragraph("Formative Quiz — Week 6 (25 MCQ, L1–L12)", h3))
story.append(P("Good section headers and per-section scoring. Two problems:"))
story.append(bullets([
    "<b>Assumes L11/L12 content is delivered</b>, which currently it is not. Either finish L11/L12 or flag the quiz scope.",
    "<b>Only 0–2 items on L9 (hydrology) and L10 (risk)</b> despite these being two full weeks. Redistribute items.",
]))

story.append(Paragraph("Prior review document", h3))
story.append(P("A <font face='Courier'>review_205.pdf</font> exists in the root folder; automated extraction was "
               "not possible in this pass. Worth opening manually and reconciling with the findings above."))

story.append(PageBreak())
story.append(Paragraph("Prioritised action list", h2))

story.append(Paragraph("This week", h3))
story.append(bullets([
    "Contact Dr Bracken; draft L11 skeleton (5 slides + sample CSV).",
    "Publish mid-term and final exam dates in the outline.",
    "Populate <font face='Courier'>Data/</font> with at least: 1 GeoPackage, 1 GeoTIFF, 1 survey CSV + README.",
]))

story.append(Paragraph("Before Week 1", h3))
story.append(bullets([
    "Add one worked example slide each to L2, L5, L9, L10.",
    "Add QGIS screenshots to Lab 4.",
    "Rewrite learning outcomes with Bloom verbs; add a data-ethics LO.",
    "Fix Q40, Q51, Q75; cut Q52.",
    "Reconcile this review with <font face='Courier'>review_205.pdf</font>.",
]))

story.append(Paragraph("Over the term", h3))
story.append(bullets([
    "Add 10–15% constructed-response items to question bank; fill coverage gaps.",
    "Rebalance Week 6 quiz (L9/L10 items); add post-quiz review UX.",
    "Refactor L08 / L09 demos off embedded rasters; add ARIA + keyboard navigation.",
    "L12 expansion: remote sensing examples + one concrete stats-bridge workflow.",
    "Lab rubrics with partial-credit weighting.",
]))

story.append(Spacer(1, 16))
story.append(Paragraph("— end of review —", meta))

doc = SimpleDocTemplate(
    OUT, pagesize=A4,
    leftMargin=2.0*cm, rightMargin=2.0*cm,
    topMargin=1.8*cm, bottomMargin=1.8*cm,
    title="ENCN205 Course Review 2026",
    author="Claude (automated review)"
)

def footer(canvas, doc):
    canvas.saveState()
    canvas.setFont('Helvetica', 8)
    canvas.setFillColor(colors.grey)
    canvas.drawString(2.0*cm, 1.0*cm, "ENCN205 Course Review — 2026")
    canvas.drawRightString(A4[0] - 2.0*cm, 1.0*cm, f"Page {doc.page}")
    canvas.restoreState()

doc.build(story, onFirstPage=footer, onLaterPages=footer)
print(f"Wrote {OUT}")
