import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

# ── colour palette ─────────────────────────────────────────────────────────
DARK_BLUE  = RGBColor(0x0F, 0x34, 0x60)
CYAN       = RGBColor(0x00, 0xB4, 0xD8)
FOOTER_BG  = RGBColor(0x0D, 0x0D, 0x1A)
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GREY = RGBColor(0xF0, 0xF4, 0xF8)
DARK_TEXT  = RGBColor(0x1A, 0x1A, 0x2E)
ORANGE     = RGBColor(0xFF, 0x6B, 0x35)
MID_GREY   = RGBColor(0x44, 0x55, 0x66)

W = Inches(13.333)
H = Inches(7.5)
FOOTER_Y = Inches(6.7)
FOOTER_H = Inches(0.45)
TEMPLATE = "Lectures/Lecture01_WhyLocationMatters.pptx"


def new_prs():
    src = Presentation(TEMPLATE)
    prs = Presentation()
    prs.slide_width  = src.slide_width
    prs.slide_height = src.slide_height
    return prs

def blank_slide(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])

def add_rect(slide, x, y, w, h, color, text="", txt_size=11,
             txt_color=WHITE, bold=False, align=PP_ALIGN.LEFT):
    shape = slide.shapes.add_shape(1, x, y, w, h)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    if text:
        tf = shape.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = text
        run.font.size = Pt(txt_size)
        run.font.color.rgb = txt_color
        run.font.bold = bold
    return shape

def add_textbox(slide, x, y, w, h, text, size=18, color=DARK_TEXT,
                bold=False, align=PP_ALIGN.LEFT, italic=False):
    txBox = slide.shapes.add_textbox(x, y, w, h)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.font.bold = bold
    run.font.italic = italic
    return txBox

def add_title_slide(prs, lec_num, lec_title, subtitle, week):
    sld = blank_slide(prs)
    add_rect(sld, 0, 0, W, Inches(0.08), DARK_BLUE)
    add_rect(sld, Inches(0.55), Inches(0.2), Inches(2.2), Inches(0.55),
             CYAN, f"LECTURE {lec_num}", 13, WHITE, True, PP_ALIGN.CENTER)
    add_textbox(sld, Inches(0.55), Inches(1.1), Inches(11.8), Inches(1.5),
                lec_title, 32, DARK_BLUE, bold=True)
    add_textbox(sld, Inches(0.55), Inches(2.7), Inches(11.8), Inches(0.6),
                subtitle, 18, MID_GREY)
    add_rect(sld, Inches(0.55), Inches(3.4), Inches(11.8), Inches(0.04), CYAN)
    add_textbox(sld, Inches(0.55), Inches(3.6), Inches(11.8), Inches(0.5),
                week, 14, RGBColor(0x66, 0x77, 0x88))
    add_rect(sld, 0, FOOTER_Y, W, FOOTER_H, FOOTER_BG,
             "ENCN205  |  Applied Data Analysis for Civil and Natural Systems  |  University of Canterbury",
             9, WHITE, False, PP_ALIGN.CENTER)

def add_warmup_slide(prs, lec_num, scenario, questions):
    sld = blank_slide(prs)
    add_rect(sld, 0, 0, W, Inches(0.08), DARK_BLUE)
    add_rect(sld, Inches(0.55), Inches(0.18), Inches(2.5), Inches(0.5),
             ORANGE, "5-MIN WARM-UP", 12, WHITE, True, PP_ALIGN.CENTER)
    add_textbox(sld, Inches(0.55), Inches(0.82), Inches(11.8), Inches(0.65),
                "Spatial Reasoning Warm-Up", 24, DARK_BLUE, bold=True)
    add_rect(sld, Inches(0.55), Inches(1.55), Inches(11.8), Inches(0.04), ORANGE)
    add_rect(sld, Inches(0.55), Inches(1.72), Inches(11.8), Inches(1.5),
             LIGHT_GREY, scenario, 14, DARK_TEXT)
    add_textbox(sld, Inches(0.55), Inches(3.35), Inches(11.8), Inches(0.45),
                "Discuss with your neighbour (2 min), then share with the class (2 min):",
                13, MID_GREY, italic=True)
    tx = sld.shapes.add_textbox(Inches(0.55), Inches(3.9), Inches(11.8), Inches(2.2))
    tf = tx.text_frame
    tf.word_wrap = True
    for i, q in enumerate(questions):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_before = Pt(6)
        run = p.add_run()
        run.text = f"->  {q}"
        run.font.size = Pt(16)
        run.font.color.rgb = DARK_TEXT
        run.font.bold = (i == 0)
    add_rect(sld, 0, FOOTER_Y, W, FOOTER_H, FOOTER_BG,
             f"ENCN205  |  Lecture {lec_num}  |  Warm-Up (5 minutes)",
             9, WHITE, False, PP_ALIGN.CENTER)

def add_outline_slide(prs, lec_num, lec_title, sections):
    sld = blank_slide(prs)
    add_rect(sld, 0, 0, W, Inches(0.08), DARK_BLUE)
    add_rect(sld, Inches(0.55), Inches(0.18), Inches(1.8), Inches(0.5),
             CYAN, f"LECTURE {lec_num}", 12, WHITE, True, PP_ALIGN.CENTER)
    add_textbox(sld, Inches(0.55), Inches(0.82), Inches(11.8), Inches(0.65),
                "LECTURE OUTLINE", 22, DARK_BLUE, bold=True)
    add_rect(sld, Inches(0.55), Inches(1.55), Inches(11.8), Inches(0.04), CYAN)
    tx = sld.shapes.add_textbox(Inches(0.55), Inches(1.75), Inches(11.8), Inches(4.8))
    tf = tx.text_frame
    tf.word_wrap = True
    for i, (num, title) in enumerate(sections):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_before = Pt(8)
        run = p.add_run()
        run.text = f"{num}.   {title}"
        run.font.size = Pt(18)
        run.font.color.rgb = DARK_TEXT
    add_rect(sld, 0, FOOTER_Y, W, FOOTER_H, FOOTER_BG,
             f"ENCN205  |  Applied Data Analysis  |  Lecture {lec_num}: {lec_title}",
             9, WHITE, False, PP_ALIGN.CENTER)

def add_section_divider(prs, lec_num, lec_title, section_num, section_title):
    sld = blank_slide(prs)
    add_rect(sld, 0, 0, W, Inches(0.08), DARK_BLUE)
    add_rect(sld, 0, Inches(2.5), W, Inches(2.5), DARK_BLUE)
    add_textbox(sld, Inches(1), Inches(2.7), Inches(11), Inches(0.6),
                f"SECTION {section_num}", 14, CYAN, bold=True)
    add_textbox(sld, Inches(1), Inches(3.35), Inches(11), Inches(1.0),
                section_title, 30, WHITE, bold=True)
    add_rect(sld, 0, FOOTER_Y, W, FOOTER_H, FOOTER_BG,
             f"ENCN205  |  Lecture {lec_num}: {lec_title}", 9, WHITE, False, PP_ALIGN.CENTER)

def add_bullet_slide(prs, lec_num, lec_title, section_title, bullets, key_concept=None):
    FT = f"ENCN205  |  Lecture {lec_num}: {lec_title}"
    sld = blank_slide(prs)
    add_rect(sld, 0, 0, W, Inches(0.08), DARK_BLUE)
    add_rect(sld, Inches(0.55), Inches(0.18), Inches(1.8), Inches(0.5),
             CYAN, f"LECTURE {lec_num}", 12, WHITE, True, PP_ALIGN.CENTER)
    add_textbox(sld, Inches(0.55), Inches(0.82), Inches(12), Inches(0.7),
                section_title, 22, DARK_BLUE, bold=True)
    add_rect(sld, Inches(0.55), Inches(1.55), Inches(11.8), Inches(0.04), CYAN)
    content_h = Inches(3.9) if key_concept else Inches(4.7)
    tx = sld.shapes.add_textbox(Inches(0.55), Inches(1.72), Inches(11.8), content_h)
    tf = tx.text_frame
    tf.word_wrap = True
    for i, (level, text) in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.level = level
        p.space_before = Pt(3 if level == 0 else 2)
        run = p.add_run()
        run.text = text
        run.font.size = Pt(15 if level == 0 else 13)
        run.font.color.rgb = DARK_TEXT if level == 0 else MID_GREY
        run.font.bold = (level == 0)
    if key_concept:
        kc_y = Inches(5.78)
        add_rect(sld, Inches(0.55), kc_y, Inches(11.8), Inches(0.78),
                 RGBColor(0xE8, 0xF7, 0xFD), "          " + key_concept, 13, DARK_TEXT)
        add_rect(sld, Inches(0.55), kc_y, Inches(1.7), Inches(0.78),
                 CYAN, "KEY CONCEPT", 11, WHITE, True, PP_ALIGN.CENTER)
    add_rect(sld, 0, FOOTER_Y, W, FOOTER_H, FOOTER_BG, FT, 9, WHITE, False, PP_ALIGN.CENTER)

def add_review_slide(prs, lec_num, lec_title, questions):
    sld = blank_slide(prs)
    add_rect(sld, 0, 0, W, Inches(0.08), DARK_BLUE)
    add_rect(sld, Inches(0.55), Inches(0.18), Inches(2.8), Inches(0.5),
             CYAN, "REVIEW QUESTIONS", 12, WHITE, True, PP_ALIGN.CENTER)
    add_textbox(sld, Inches(0.55), Inches(0.82), Inches(11.8), Inches(0.65),
                "Check Your Understanding", 24, DARK_BLUE, bold=True)
    add_rect(sld, Inches(0.55), Inches(1.55), Inches(11.8), Inches(0.04), CYAN)
    tx = sld.shapes.add_textbox(Inches(0.55), Inches(1.75), Inches(11.8), Inches(4.8))
    tf = tx.text_frame
    tf.word_wrap = True
    for i, q in enumerate(questions):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_before = Pt(7)
        run = p.add_run()
        run.text = f"{i+1}.  {q}"
        run.font.size = Pt(15)
        run.font.color.rgb = DARK_TEXT
    add_rect(sld, 0, FOOTER_Y, W, FOOTER_H, FOOTER_BG,
             f"ENCN205  |  Lecture {lec_num}: {lec_title}", 9, WHITE, False, PP_ALIGN.CENTER)


# ============================================================
#  LECTURE 02 — Data Quality, Ethics & Professional Practice
# ============================================================
def build_L02():
    prs = new_prs()
    LN, LT = 2, "Data Quality, Ethics & Professional Practice"

    add_title_slide(prs, LN, LT,
        "Why what you don't know about your data can get an engineer fired — or worse",
        "Week 1  |  Foundations of Geospatial Analysis")

    add_warmup_slide(prs, LN,
        "A flood risk map of Christchurch shows the highest-risk areas with neat rectangular "
        "boundaries that align perfectly with census zone edges — even though water does not "
        "flow along administrative lines.",
        ["What data quality problem does this suggest?",
         "Would you use this map to make a building consent decision?",
         "What additional information would you need before trusting it?"])

    add_outline_slide(prs, LN, LT, [
        ("1", "Why data quality is a professional obligation"),
        ("2", "The five dimensions of spatial data quality"),
        ("3", "Error propagation — how uncertainty multiplies"),
        ("4", "MAUP: when zone boundaries change the answer"),
        ("5", "The ecological fallacy"),
        ("6", "Data ethics, privacy, and Te Mana Raraunga"),
        ("7", "Professional relevance — what makes you employable"),
    ])

    add_section_divider(prs, LN, LT, 1, "Why Data Quality is a Professional Obligation")

    add_bullet_slide(prs, LN, LT, "Engineers make decisions, not just maps",
        [(0, "Every GIS output becomes an input to a decision"),
         (1, "Building consent, evacuation routing, pipeline design, insurance zoning"),
         (1, "A decision made from bad data is still a decision — with real consequences"),
         (0, "The Canterbury rebuild: data errors had direct cost consequences"),
         (1, "Benchmark shifts up to 1.5 m after the 2011 earthquake"),
         (1, "Floor-level surveys redone at significant cost due to datum confusion"),
         (0, "The professional obligation: know your data's limitations before you analyse it"),
         (1, "Not knowing is not an excuse — in engineering, it is negligence"),
        ],
        key_concept="A GIS output is only as reliable as the data that produced it. Understanding data quality is part of engineering competence, not an optional extra.")

    add_bullet_slide(prs, LN, LT, "The fitness-for-purpose test",
        [(0, "There is no universally 'good' or 'bad' spatial data"),
         (1, "A 30 m DEM is adequate for regional watershed delineation"),
         (1, "A 30 m DEM is useless for designing a stormwater pipe"),
         (0, "The right question: Is this data fit for the purpose I am using it for?"),
         (1, "Match data resolution and accuracy to the decision being made"),
         (1, "Document your fitness-for-purpose assessment in every technical report"),
         (0, "When in doubt: be conservative, document assumptions, seek better data"),
        ],
        key_concept="Fitness for purpose — not absolute quality — is the correct standard. Always ask: is this data accurate enough for the decision it will inform?")

    add_section_divider(prs, LN, LT, 2, "The Five Dimensions of Spatial Data Quality")

    add_bullet_slide(prs, LN, LT, "Positional accuracy",
        [(0, "How close are the recorded coordinates to the true location?"),
         (1, "Consumer GPS: +/-3-5 m  |  RTK GNSS survey: +/-0.02 m  |  Digitised: +/-5-20 m"),
         (1, "LINZ Topo50 maps: +/-10 m horizontal accuracy"),
         (0, "Matters most when: proximity analysis, buffer zones, spatial joins"),
         (0, "Canterbury example: liquefaction mapping from aerial photo vs. ground truth"),
         (1, "Photo-digitised building footprints can be off by 2-5 m"),
         (1, "A 3 m building setback analysis becomes meaningless with 5 m positional error"),
        ],
        key_concept="Positional accuracy defines the minimum meaningful buffer distance. Never run proximity analysis without knowing your data's positional accuracy.")

    add_bullet_slide(prs, LN, LT, "Attribute accuracy, completeness, temporal currency, and lineage",
        [(0, "Attribute accuracy: are the non-spatial values correct?"),
         (1, "Building age from council records vs. actual construction date"),
         (0, "Completeness: are all features present? Are any features missing?"),
         (1, "Missing features create silent errors — no warning message, wrong results"),
         (0, "Temporal currency: how old is the data?"),
         (1, "A land-use layer from 2015 does not reflect post-earthquake rezoning"),
         (1, "Always check dataset publication date and when it was last field-verified"),
         (0, "Lineage: what processing has the data undergone since it was collected?"),
         (1, "A 5 m LiDAR DEM resampled to 1 m does not have 1 m accuracy"),
         (1, "Always read the metadata before loading any dataset"),
        ],
        key_concept="Attribute errors, missing data, and stale datasets are harder to detect than positional errors but equally dangerous. Read the metadata before you load any dataset.")

    add_section_divider(prs, LN, LT, 3, "Error Propagation — How Uncertainty Multiplies")

    add_bullet_slide(prs, LN, LT, "Errors compound through spatial analysis",
        [(0, "Every overlay operation combines the uncertainties of both input layers"),
         (1, "Overlay two 90%-accurate layers -> output is approximately 81% reliable (0.9 x 0.9)"),
         (1, "Overlay three 90%-accurate layers -> approximately 73% reliable"),
         (1, "After five overlay steps at 90% each -> approximately 59% reliable"),
         (0, "Canterbury example: liquefaction risk = soil type x groundwater depth x shaking"),
         (1, "Each input layer has its own positional and attribute uncertainty"),
         (1, "The combined risk layer is less reliable than any single input"),
         (0, "What to do: quantify uncertainty, use conservative thresholds, communicate bounds"),
         (1, "Report confidence intervals or uncertainty ranges alongside any map product"),
        ],
        key_concept="Accuracy of a multi-step analysis = product of input accuracies. Five layers at 90% accuracy = 59% reliable output. Report uncertainty alongside every analytical result.")

    add_bullet_slide(prs, LN, LT, "Interpolation artefacts",
        [(0, "Interpolation estimates values between sample points — with visible artefacts"),
         (0, "Inverse Distance Weighting (IDW): creates 'bullseye' rings around sample points"),
         (1, "Worst when samples are sparse and irregularly spaced"),
         (0, "Kriging: can create ring artefacts when the variogram model is misspecified"),
         (0, "Thiessen / Voronoi polygons: hard boundaries where none exist in nature"),
         (0, "For engineers: be sceptical of any smooth surface derived from point samples"),
         (1, "Ask: what method was used? What was the sample density? Were results validated?"),
         (1, "Validate against independent check points if available"),
        ])

    add_section_divider(prs, LN, LT, 4, "MAUP: When Zone Boundaries Change the Answer")

    add_bullet_slide(prs, LN, LT, "The Modifiable Areal Unit Problem",
        [(0, "MAUP: statistical results change when data is aggregated into different zones"),
         (0, "Two effects:"),
         (1, "Scale effect: results change as zones become larger or smaller"),
         (1, "Zonation effect: results change as zone boundaries shift at the same scale"),
         (0, "Canterbury deprivation example"),
         (1, "At meshblock scale: Sumner shows high spatial variation in deprivation"),
         (1, "At area unit scale: variation averages out — pattern disappears"),
         (1, "At territorial authority scale: Canterbury appears uniformly mid-range"),
         (0, "Same data, same question — three completely different answers"),
        ],
        key_concept="MAUP means there is no single 'correct' way to aggregate spatial data. Always analyse at multiple scales and report sensitivity to zone choice.")

    add_section_divider(prs, LN, LT, 5, "The Ecological Fallacy")

    add_bullet_slide(prs, LN, LT, "Inferring individual behaviour from aggregate data",
        [(0, "Ecological fallacy: concluding that individuals share the characteristics of their zone"),
         (0, "GIS example: a high-deprivation meshblock does not mean every resident is deprived"),
         (1, "Wealthy households can exist in deprived areas and vice versa"),
         (0, "Engineering consequences:"),
         (1, "Targeting a flood-risk zone for rebuild assistance may miss displaced residents"),
         (1, "Using zone-average soil data may miss localised liquefiable lenses"),
         (1, "An average slope of 15 degrees does not mean every slope segment is passable"),
         (0, "Rule: zone-level patterns can only inform zone-level decisions"),
         (1, "To make individual-level claims, you need individual-level data"),
        ],
        key_concept="The ecological fallacy is one of the most common misinterpretations in GIS-based engineering studies. Always match the level of inference to the level of measurement.")

    add_section_divider(prs, LN, LT, 6, "Data Ethics, Privacy, and Te Mana Raraunga")

    add_bullet_slide(prs, LN, LT, "Location data is personal data",
        [(0, "Under the NZ Privacy Act 2020, georeferenced data that identifies individuals is personal information"),
         (1, "Home address, GPS track, property ownership record, building consent"),
         (1, "Even aggregated data can re-identify individuals if zones are small enough"),
         (0, "Engineering obligations: purpose limitation, data minimisation, security"),
         (1, "Collect only the data needed for the declared purpose"),
         (1, "Do not share spatial datasets containing individual identifiers without consent"),
         (0, "Practical implication: anonymise before sharing; document access controls"),
        ])

    add_bullet_slide(prs, LN, LT, "Te Mana Raraunga — Maori Data Sovereignty",
        [(0, "Te Mana Raraunga: the Maori Data Sovereignty Network (founded 2015)"),
         (0, "Five core principles:"),
         (1, "Rangatiratanga: Maori have the right to govern Maori data"),
         (1, "Whakapapa: data has relational context — understand connections before using"),
         (1, "Kotahitanga: collective benefit, not just individual or government benefit"),
         (1, "Manaakitanga: data use must respect and protect Maori dignity"),
         (1, "Kaitiakitanga: stewardship responsibilities last beyond the project"),
         (0, "Practical implications for engineers in Aotearoa:"),
         (1, "Consultation required when using data about Maori land, waterways, or communities"),
         (1, "Always ask: does this data use serve the community the data is about?"),
        ],
        key_concept="Maori data sovereignty is a legal and ethical obligation for engineers in Aotearoa. Te Mana Raraunga principles apply to any spatial data about Maori land, communities, or culture.")

    add_section_divider(prs, LN, LT, 7, "Professional Relevance — What Makes You Employable")

    add_bullet_slide(prs, LN, LT, "What NZ civil engineering employers expect",
        [(0, "The Canterbury rebuild (2011-2025) created ~NZD 40 billion of engineering work"),
         (1, "Spatial data skills were in short supply and high demand from day one"),
         (1, "Engineers who could query, map, and analyse spatial data commanded higher salaries"),
         (0, "What employers at NZ consultancies expect from graduates:"),
         (1, "Can work with LINZ data, Stats NZ meshblocks, and regional council GIS portals"),
         (1, "Can produce a defensible map for a client report in Python or QGIS"),
         (1, "Understands projection systems and will not mix NZTM2000 and WGS84 datasets"),
         (1, "Can explain data limitations honestly in a technical memo"),
         (0, "This is not just academic — every exercise in this course maps to a real work task"),
        ],
        key_concept="Spatial data literacy is a baseline expectation in NZ civil engineering practice. These skills appear in job descriptions at every major NZ consultancy.")

    add_bullet_slide(prs, LN, LT, "The data quality mindset: a professional checklist",
        [(0, "Professional engineers document uncertainty — they do not hide it"),
         (0, "For every spatial analysis you produce, ask:"),
         (1, "What is the positional accuracy of each input layer?"),
         (1, "When was each dataset last verified against ground truth?"),
         (1, "Have I used the correct CRS for distance and area calculations?"),
         (1, "Have I overlaid more than two imperfect layers? Quantify the propagated error."),
         (1, "Am I making individual-level claims from zone-level data?"),
         (1, "Does my map communicate uncertainty as well as results?"),
         (1, "Have I checked for MAUP effects at multiple scales?"),
        ])

    add_review_slide(prs, LN, LT, [
        "Name the five dimensions of spatial data quality and give one engineering example of each.",
        "You overlay a 90%-accurate hazard layer with an 85%-accurate building footprint layer. What is the approximate reliability of the result?",
        "Explain the MAUP scale effect with a Canterbury example.",
        "What is the ecological fallacy? Give one example relevant to flood risk assessment.",
        "What does Te Mana Raraunga require of an engineer using data about a Maori community?",
        "A colleague says 'this dataset is from LINZ so it must be accurate.' How would you respond?",
        "Why does IDW interpolation produce bullseye artefacts, and when does this matter most?",
    ])

    out = "Lectures/Lecture02_DataQuality_Ethics_Professional.pptx"
    prs.save(out)
    print(f"Saved: {out} ({len(prs.slides)} slides)")


# ============================================================
#  LECTURE 07 — Cartography Essentials
# ============================================================
def build_L07():
    prs = new_prs()
    LN, LT = 7, "Cartography Essentials"

    add_title_slide(prs, LN, LT,
        "Classification, colour, and visual variables — the theory behind effective engineering maps",
        "Week 4  |  Before you open QGIS, you need to know this")

    add_warmup_slide(prs, LN,
        "A choropleth map shows earthquake damage costs per suburb in Canterbury. "
        "The darkest shading falls on the two largest suburbs — not because they had the "
        "worst damage per building, but because they have the most buildings.",
        ["What cartographic mistake was made here?",
         "What should the map show instead to make a fair comparison?",
         "What classification method would you choose for damage costs — and why?"])

    add_outline_slide(prs, LN, LT, [
        ("1", "Why cartographic theory matters before you open QGIS"),
        ("2", "Required elements of every professional map"),
        ("3", "Bertin's seven visual variables"),
        ("4", "Data classification: Natural Breaks, Equal Interval, Quantile, Manual"),
        ("5", "Colour theory and ColorBrewer"),
        ("6", "Colour vision deficiency — designing accessible maps"),
        ("7", "Normalisation and the choropleth trap"),
        ("8", "How maps can deceive — and how to avoid it"),
    ])

    add_section_divider(prs, LN, LT, 1, "Why Cartographic Theory Matters Before You Open QGIS")

    add_bullet_slide(prs, LN, LT, "A map is an argument, not a picture",
        [(0, "Every design decision encodes an interpretation of the data"),
         (1, "Which classification method you choose changes what pattern is visible"),
         (1, "Which colour scheme you choose changes which areas look 'dangerous'"),
         (1, "Which projection you use changes the apparent size of areas"),
         (0, "Engineers have ethical obligations with maps"),
         (1, "A map submitted with a resource consent application is a legal document"),
         (1, "A risk map used to justify an evacuation zone boundary affects property values"),
         (0, "Lab 4 this week: QGIS map production"),
         (1, "Every choice you make in QGIS has a theoretical basis — this lecture gives you that"),
        ],
        key_concept="A map is a communication tool. Before you click anything in QGIS, have a theory of what your map is arguing and which choices will make that argument clearly and honestly.")

    add_section_divider(prs, LN, LT, 2, "Required Elements of Every Professional Map")

    add_bullet_slide(prs, LN, LT, "The non-negotiable map elements",
        [(0, "A map without these elements is incomplete for professional submission:"),
         (1, "Title: descriptive and specific — not 'Map of Canterbury'"),
         (1, "Legend: auto-generated from symbology, manually edited for clarity"),
         (1, "Scale bar: in map units (metres), not just a ratio (1:25,000)"),
         (1, "North arrow: required on all maps except world maps with latitude lines"),
         (1, "Attribution: data sources, CRS used, date of analysis, author, organisation"),
         (1, "Inset / locator map: NZ context for any regional or local map"),
         (0, "Additional elements for engineering reports:"),
         (1, "Coordinate grid or graticule with CRS label (e.g., NZTM2000 / EPSG:2193)"),
         (1, "Date of data collection and date of map production — these can differ"),
        ],
        key_concept="Missing map elements are a professional deficiency. In consulting practice, incomplete maps are returned for revision before client submission.")

    add_section_divider(prs, LN, LT, 3, "Bertin's Seven Visual Variables")

    add_bullet_slide(prs, LN, LT, "Jacques Bertin's visual variables (1967)",
        [(0, "Bertin identified the perceptual properties a cartographer can manipulate:"),
         (1, "Position: where the symbol is — the most powerful variable (maps exploit this)"),
         (1, "Size: how large the symbol is — perceived as quantity"),
         (1, "Shape: the form of the symbol — perceived as category"),
         (1, "Value (lightness): light to dark — perceived as magnitude or quantity"),
         (1, "Colour hue: red/green/blue — perceived as category or type"),
         (1, "Orientation: rotation of the symbol"),
         (1, "Texture: pattern fill"),
         (0, "The critical rule: match the visual variable to the data type"),
         (1, "HUE for nominal data (categories: soil type, pipe material, land use)"),
         (1, "VALUE (lightness) for ordinal or ratio data (magnitude: risk score, depth)"),
        ],
        key_concept="Use HUE to distinguish categories. Use VALUE (lightness) to show magnitude. Violating this rule makes maps harder to read and easier to misinterpret.")

    add_bullet_slide(prs, LN, LT, "Matching visual variables to engineering data types",
        [(0, "Nominal data — categories with no inherent order"),
         (1, "Soil type, land use, pipe material, building construction type"),
         (1, "Use: distinct hues (qualitative colour scheme)"),
         (0, "Ordinal data — categories with order, but unequal intervals"),
         (1, "Risk class (Low / Medium / High / Extreme), condition rating (1-5)"),
         (1, "Use: sequential lightness scheme (light to dark in one hue)"),
         (0, "Ratio data — continuous measurements with a meaningful zero"),
         (1, "Flood depth, slope angle, PGA, deprivation score"),
         (1, "Use: sequential (one direction) or diverging (two directions from neutral midpoint)"),
         (0, "Diverging: use when the midpoint is meaningful"),
         (1, "Soil moisture: dry <- mean -> saturated"),
         (1, "Ground deformation: subsidence <- zero -> uplift"),
        ])

    add_section_divider(prs, LN, LT, 4, "Data Classification Methods")

    add_bullet_slide(prs, LN, LT, "Same data, four different stories",
        [(0, "Classification assigns continuous values to a fixed number of classes for display"),
         (0, "Four main methods:"),
         (1, "Natural Breaks (Jenks): minimises within-class variance; follows data clusters"),
         (1, "Equal Interval: class width = (max - min) / n; best for uniformly distributed data"),
         (1, "Quantile: equal number of features per class; best for rank comparison"),
         (1, "Manual: analyst-defined breaks — use regulatory or engineering thresholds"),
         (0, "Changing the method can completely change what pattern the map shows"),
         (0, "Choose based on:"),
         (1, "The shape of your data distribution (skewed? uniform? bimodal?)"),
         (1, "The purpose of the map (show outliers? show rank? show threshold exceedance?)"),
         (1, "Whether engineering thresholds exist that should define class boundaries"),
        ],
        key_concept="Classification is an analytical choice, not a visual one. Changing from Equal Interval to Quantile can make the same dataset look completely different — and tell a different story.")

    add_bullet_slide(prs, LN, LT, "Engineering-specific classification guidance",
        [(0, "Use Manual classification when regulatory or engineering thresholds exist:"),
         (1, "Flood depth: 0-0.5 m (minor) | 0.5-1.0 m (moderate) | 1.0-2.0 m (significant) | >2.0 m (extreme)"),
         (1, "Slope stability: <10 deg (stable) | 10-20 deg (monitor) | 20-35 deg (caution) | >35 deg (unstable)"),
         (1, "Seismic PGA: <0.1g (light) | 0.1-0.3g (moderate) | 0.3-0.5g (strong) | >0.5g (severe)"),
         (0, "Use Natural Breaks when your data is right-skewed (most values low, few extreme)"),
         (1, "Typical for: damage costs, insurance claims, infrastructure age"),
         (0, "Use Quantile when relative rank matters more than absolute magnitude"),
         (1, "NZ Deprivation Index is designed to be read in quantiles (deciles 1-10)"),
         (0, "Avoid Equal Interval for highly skewed engineering datasets"),
         (1, "Most classes will be empty; one class will contain nearly all features"),
        ])

    add_section_divider(prs, LN, LT, 5, "Colour Theory and ColorBrewer")

    add_bullet_slide(prs, LN, LT, "Colour dimensions and scheme types",
        [(0, "Three independent dimensions of colour:"),
         (1, "Hue: the wavelength — 'redness', 'blueness', etc."),
         (1, "Value (lightness): how light or dark — encodes magnitude"),
         (1, "Saturation (chroma): how pure or grey — encodes emphasis"),
         (0, "Three ColorBrewer scheme types (Cynthia Brewer):"),
         (1, "Sequential: one hue, light to dark; for data with one direction (0 to high risk)"),
         (1, "Diverging: two hues from a neutral midpoint; for data with a meaningful centre"),
         (1, "Qualitative: distinct hues with similar lightness; for nominal categories"),
         (0, "ColorBrewer palettes (colorbrewer2.org) are evidence-based"),
         (1, "Tested for printability, screen display, and colour-blindness safety"),
         (1, "Available in Python: matplotlib ('Blues', 'RdYlBu'), geopandas, palettable"),
        ],
        key_concept="Use ColorBrewer palettes. They are scientifically designed for clarity, printability, and accessibility. Do not invent colour schemes from scratch.")

    add_section_divider(prs, LN, LT, 6, "Colour Vision Deficiency — Designing Accessible Maps")

    add_bullet_slide(prs, LN, LT, "Colour blindness is common — design for it",
        [(0, "Approximately 8% of males and 0.5% of females have colour vision deficiency (CVD)"),
         (1, "In a class of 100 engineering students, roughly 4-5 students have CVD"),
         (1, "Red-green colour blindness (deuteranopia/protanopia) is most common"),
         (0, "A red-to-green scheme looks like a single yellow-brown gradient to ~8% of viewers"),
         (0, "Why this matters for engineering:"),
         (1, "Risk maps (green = safe, red = dangerous) are unreadable for red-green blind readers"),
         (1, "Pipe condition maps (good = green, poor = red) have the same problem"),
         (0, "Solutions:"),
         (1, "Use ColorBrewer CVD-safe palettes (marked with eye icon on ColorBrewer site)"),
         (1, "Use blue-orange or purple-green diverging schemes instead of red-green"),
         (1, "Add texture or pattern to supplement colour for critical distinctions"),
         (1, "Test your map at Coblis colour blindness simulator (coblis.de)"),
        ],
        key_concept="Never use red-green colour schemes for engineering safety maps. ~8% of your audience cannot distinguish them. Use ColorBrewer CVD-safe palettes.")

    add_section_divider(prs, LN, LT, 7, "Normalisation and the Choropleth Trap")

    add_bullet_slide(prs, LN, LT, "Why choropleth maps require normalised data",
        [(0, "Choropleth: shaded polygon map where shade encodes a data value"),
         (0, "The trap: shading by raw count is almost always misleading"),
         (1, "Large zones have more people, buildings, and events — not necessarily higher rates"),
         (1, "Christchurch: Riccarton shows highest absolute earthquake damage because it has the most buildings"),
         (1, "Damage rate per building (or per 100 residents) gives a fair comparison"),
         (0, "The rule: choropleth maps must use rates, densities, or ratios — not raw counts"),
         (0, "Exceptions: when the absolute quantity is genuinely what matters"),
         (1, "Total volume of contaminated soil to remove (planning logistics, not comparison)"),
         (0, "Alternative: use proportional symbol maps for raw counts"),
         (1, "Symbol size proportional to count at a point location — avoids zone-area bias"),
        ],
        key_concept="Choropleth maps encode relative values (rates, densities, ratios). Using raw counts creates a map of zone size, not the phenomenon you are trying to show.")

    add_section_divider(prs, LN, LT, 8, "How Maps Can Deceive — and How to Avoid It")

    add_bullet_slide(prs, LN, LT, "Five common map manipulation techniques",
        [(0, "1. Cherry-picked extent: zoom in to make a local anomaly look like a regional pattern"),
         (0, "2. Misleading classification: choose breaks that exaggerate or hide spatial patterns"),
         (1, "Set one break just above the maximum value in an unfavourable district"),
         (0, "3. Inappropriate projection: use area-distorting projection for area comparisons"),
         (0, "4. Data selection: show only the time period that tells the preferred story"),
         (0, "5. Symbology bias: large intimidating symbols for one category, small for another"),
         (0, "These appear in council reports, media coverage, and marketing materials"),
         (0, "The engineering obligation: your maps must be defensible under cross-examination"),
         (1, "Document every design choice: projection, classification, colour — and why"),
        ],
        key_concept="Map manipulation is real and common. The defence is transparency: document every design choice and be prepared to explain why it is the most honest representation.")

    add_review_slide(prs, LN, LT, [
        "A colleague maps total insurance claims per suburb after a flood. What is wrong with this and how would you fix it?",
        "You are mapping pipe condition ratings (1=excellent, 5=failed). Which visual variable and colour scheme type would you use?",
        "Explain the difference between Natural Breaks and Quantile classification. When would you use each?",
        "Your risk map uses green for low risk and red for high risk. A client has deuteranopia. What do they see and how do you fix it?",
        "List the six required elements of a professional engineering map.",
        "What is the difference between hue and value as visual variables? Which encodes category and which encodes magnitude?",
        "A flood depth raster has a meaningful zero (0 m = no flooding). What colour scheme type is appropriate?",
    ])

    out = "Lectures/Lecture07_Cartography_Essentials.pptx"
    prs.save(out)
    print(f"Saved: {out} ({len(prs.slides)} slides)")


build_L02()
build_L07()
print("New lectures complete.")
