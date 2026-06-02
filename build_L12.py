import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

DARK_BLUE = RGBColor(0x0F, 0x34, 0x60)
CYAN      = RGBColor(0x00, 0xB4, 0xD8)
FOOTER_BG = RGBColor(0x0D, 0x0D, 0x1A)
WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_G   = RGBColor(0xF0, 0xF4, 0xF8)
DARK_T    = RGBColor(0x1A, 0x1A, 0x2E)
MID_G     = RGBColor(0x44, 0x55, 0x66)
ORANGE    = RGBColor(0xFF, 0x6B, 0x35)
GREEN     = RGBColor(0x2E, 0xCC, 0x71)
W = Inches(13.333)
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

def rect(sld, x, y, w, h, color, text="", sz=11, tc=WHITE, bold=False, al=PP_ALIGN.LEFT):
    sh = sld.shapes.add_shape(1, x, y, w, h)
    sh.fill.solid(); sh.fill.fore_color.rgb = color; sh.line.fill.background()
    if text:
        tf = sh.text_frame; tf.word_wrap = True
        p = tf.paragraphs[0]; p.alignment = al
        r = p.add_run(); r.text = text
        r.font.size = Pt(sz); r.font.color.rgb = tc; r.font.bold = bold
    return sh

def txb(sld, x, y, w, h, text, sz=16, color=DARK_T, bold=False, ital=False):
    tb = sld.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run(); r.text = text
    r.font.size = Pt(sz); r.font.color.rgb = color
    r.font.bold = bold; r.font.italic = ital
    return tb

def footer(sld, txt, lec=12):
    rect(sld, 0, FOOTER_Y, W, FOOTER_H, FOOTER_BG, txt, 9, WHITE, False, PP_ALIGN.CENTER)

def title_slide(prs):
    sld = blank_slide(prs)
    rect(sld, 0, 0, W, Inches(0.08), DARK_BLUE)
    rect(sld, Inches(0.55), Inches(0.2), Inches(2.2), Inches(0.55),
         CYAN, "LECTURE 12", 13, WHITE, True, PP_ALIGN.CENTER)
    txb(sld, Inches(0.55), Inches(1.1), Inches(11.8), Inches(1.5),
        "Future of GIS and the GIS-Statistics Bridge", 32, DARK_BLUE, bold=True)
    txb(sld, Inches(0.55), Inches(2.7), Inches(11.8), Inches(0.6),
        "From spatial analysis to spatial inference — connecting your two toolboxes", 18, MID_G)
    rect(sld, Inches(0.55), Inches(3.4), Inches(11.8), Inches(0.04), CYAN)
    txb(sld, Inches(0.55), Inches(3.6), Inches(11.8), Inches(0.5),
        "Week 6  |  Course Synthesis and Forward Look", 14, RGBColor(0x66, 0x77, 0x88))
    footer(sld, "ENCN205  |  Applied Data Analysis for Civil and Natural Systems  |  University of Canterbury")

def warmup_slide(prs):
    sld = blank_slide(prs)
    rect(sld, 0, 0, W, Inches(0.08), DARK_BLUE)
    rect(sld, Inches(0.55), Inches(0.18), Inches(2.5), Inches(0.5),
         ORANGE, "5-MIN WARM-UP", 12, WHITE, True, PP_ALIGN.CENTER)
    txb(sld, Inches(0.55), Inches(0.82), Inches(11.8), Inches(0.65),
        "Spatial Reasoning Warm-Up", 24, DARK_BLUE, bold=True)
    rect(sld, Inches(0.55), Inches(1.55), Inches(11.8), Inches(0.04), ORANGE)
    rect(sld, Inches(0.55), Inches(1.72), Inches(11.8), Inches(1.5),
         LIGHT_G,
         "A GeoAI model trained on satellite imagery confidently identifies all water bodies in "
         "a Canterbury map — but several results are shiny metal roofs on farm buildings, and "
         "one identified 'lake' is a sports field with irrigation stripes.", 14, DARK_T)
    txb(sld, Inches(0.55), Inches(3.35), Inches(11.8), Inches(0.45),
        "Discuss with your neighbour (2 min), then share with the class (2 min):",
        13, MID_G, ital=True)
    tb = sld.shapes.add_textbox(Inches(0.55), Inches(3.9), Inches(11.8), Inches(2.2))
    tf = tb.text_frame; tf.word_wrap = True
    qs = ["What data quality problem does this illustrate?",
          "Why would a human analyst not make this mistake — what additional knowledge do they use?",
          "What does this tell us about the appropriate role of GeoAI in engineering practice?"]
    for i, q in enumerate(qs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_before = Pt(6)
        r = p.add_run(); r.text = f"->  {q}"
        r.font.size = Pt(15); r.font.color.rgb = DARK_T; r.font.bold = (i == 0)
    footer(sld, "ENCN205  |  Lecture 12  |  Warm-Up (5 minutes)")

def outline_slide(prs):
    sld = blank_slide(prs)
    rect(sld, 0, 0, W, Inches(0.08), DARK_BLUE)
    rect(sld, Inches(0.55), Inches(0.18), Inches(1.8), Inches(0.5),
         CYAN, "LECTURE 12", 12, WHITE, True, PP_ALIGN.CENTER)
    txb(sld, Inches(0.55), Inches(0.82), Inches(11.8), Inches(0.65),
        "LECTURE OUTLINE", 22, DARK_BLUE, bold=True)
    rect(sld, Inches(0.55), Inches(1.55), Inches(11.8), Inches(0.04), CYAN)
    items = [
        ("1", "The Python-centric geospatial workflow — reproducibility and collaboration"),
        ("2", "Remote sensing: passive, active, and the four resolutions"),
        ("3", "GeoAI: promise, pitfalls, and engineering obligations"),
        ("4", "Emerging technologies: drones, digital twins, real-time sensors"),
        ("5", "GIS-Statistics bridge — spatial data as statistical input"),
        ("6", "Course synthesis: what you can now do and where it leads"),
    ]
    tb = sld.shapes.add_textbox(Inches(0.55), Inches(1.75), Inches(11.8), Inches(4.8))
    tf = tb.text_frame; tf.word_wrap = True
    for i, (n, t) in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_before = Pt(8)
        r = p.add_run(); r.text = f"{n}.   {t}"
        r.font.size = Pt(18); r.font.color.rgb = DARK_T
    footer(sld, "ENCN205  |  Applied Data Analysis  |  Lecture 12: Future of GIS + GIS-Statistics Bridge")

def section_div(prs, num, title):
    sld = blank_slide(prs)
    rect(sld, 0, 0, W, Inches(0.08), DARK_BLUE)
    rect(sld, 0, Inches(2.5), W, Inches(2.5), DARK_BLUE)
    txb(sld, Inches(1), Inches(2.7), Inches(11), Inches(0.6),
        f"SECTION {num}", 14, CYAN, bold=True)
    txb(sld, Inches(1), Inches(3.35), Inches(11), Inches(1.0), title, 30, WHITE, bold=True)
    footer(sld, "ENCN205  |  Lecture 12: Future of GIS + GIS-Statistics Bridge")

def bullet_slide(prs, slide_title, bullets, key_concept=None):
    sld = blank_slide(prs)
    rect(sld, 0, 0, W, Inches(0.08), DARK_BLUE)
    rect(sld, Inches(0.55), Inches(0.18), Inches(1.8), Inches(0.5),
         CYAN, "LECTURE 12", 12, WHITE, True, PP_ALIGN.CENTER)
    txb(sld, Inches(0.55), Inches(0.82), Inches(12), Inches(0.7),
        slide_title, 22, DARK_BLUE, bold=True)
    rect(sld, Inches(0.55), Inches(1.55), Inches(11.8), Inches(0.04), CYAN)
    ch = Inches(3.9) if key_concept else Inches(4.7)
    tb = sld.shapes.add_textbox(Inches(0.55), Inches(1.72), Inches(11.8), ch)
    tf = tb.text_frame; tf.word_wrap = True
    for i, (lv, text) in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.level = lv; p.space_before = Pt(3 if lv == 0 else 2)
        r = p.add_run(); r.text = text
        r.font.size = Pt(15 if lv == 0 else 13)
        r.font.color.rgb = DARK_T if lv == 0 else MID_G
        r.font.bold = (lv == 0)
    if key_concept:
        ky = Inches(5.78)
        rect(sld, Inches(0.55), ky, Inches(11.8), Inches(0.78),
             RGBColor(0xE8, 0xF7, 0xFD), "          " + key_concept, 13, DARK_T)
        rect(sld, Inches(0.55), ky, Inches(1.7), Inches(0.78),
             CYAN, "KEY CONCEPT", 11, WHITE, True, PP_ALIGN.CENTER)
    footer(sld, "ENCN205  |  Lecture 12: Future of GIS + GIS-Statistics Bridge")

def bridge_slide(prs, title, content_lines):
    """Highlighted GIS-Stats bridge slide."""
    sld = blank_slide(prs)
    rect(sld, 0, 0, W, Inches(0.08), GREEN)
    rect(sld, Inches(0.55), Inches(0.18), Inches(3.2), Inches(0.5),
         GREEN, "GIS-STATISTICS BRIDGE", 12, WHITE, True, PP_ALIGN.CENTER)
    txb(sld, Inches(0.55), Inches(0.82), Inches(12), Inches(0.7),
        title, 22, RGBColor(0x1A, 0x5C, 0x3A), bold=True)
    rect(sld, Inches(0.55), Inches(1.55), Inches(11.8), Inches(0.04), GREEN)
    tb = sld.shapes.add_textbox(Inches(0.55), Inches(1.72), Inches(11.8), Inches(4.8))
    tf = tb.text_frame; tf.word_wrap = True
    for i, (lv, text) in enumerate(content_lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.level = lv; p.space_before = Pt(3 if lv == 0 else 2)
        r = p.add_run(); r.text = text
        r.font.size = Pt(15 if lv == 0 else 13)
        r.font.color.rgb = DARK_T if lv == 0 else MID_G
        r.font.bold = (lv == 0)
    footer(sld, "ENCN205  |  Lecture 12: GIS-Statistics Bridge")

def review_slide(prs):
    sld = blank_slide(prs)
    rect(sld, 0, 0, W, Inches(0.08), DARK_BLUE)
    rect(sld, Inches(0.55), Inches(0.18), Inches(2.8), Inches(0.5),
         CYAN, "REVIEW QUESTIONS", 12, WHITE, True, PP_ALIGN.CENTER)
    txb(sld, Inches(0.55), Inches(0.82), Inches(11.8), Inches(0.65),
        "Check Your Understanding", 24, DARK_BLUE, bold=True)
    rect(sld, Inches(0.55), Inches(1.55), Inches(11.8), Inches(0.04), CYAN)
    qs = [
        "What are the four types of resolution in remote sensing? Give one engineering application of each.",
        "Why is GeoAI not a replacement for a human spatial analyst in engineering practice?",
        "You have GIS-derived mean elevation for 50 catchments and want to test whether north-facing catchments have significantly different mean elevation than south-facing ones. What statistical test would you use?",
        "What is the difference between Exploratory Data Analysis and hypothesis testing, and how does GIS support each?",
        "Name two spatial analysis outputs from Labs 1-3 that could be used as variables in a linear regression model.",
        "What does InSAR measure, and what Canterbury application is mentioned in this lecture?",
    ]
    tb = sld.shapes.add_textbox(Inches(0.55), Inches(1.75), Inches(11.8), Inches(4.8))
    tf = tb.text_frame; tf.word_wrap = True
    for i, q in enumerate(qs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_before = Pt(7)
        r = p.add_run(); r.text = f"{i+1}.  {q}"
        r.font.size = Pt(14); r.font.color.rgb = DARK_T
    footer(sld, "ENCN205  |  Lecture 12: Future of GIS + GIS-Statistics Bridge")


# ── Build the presentation ─────────────────────────────────────────────────
prs = new_prs()

title_slide(prs)
warmup_slide(prs)
outline_slide(prs)

# Section 1: Python-centric workflows
section_div(prs, 1, "The Python-Centric Geospatial Workflow")
bullet_slide(prs, "From desktop GIS to reproducible Python workflows",
    [(0, "The industry shift: ESRI/QGIS GUIs -> Python/Jupyter notebooks"),
     (1, "Reproducibility: every step is code — share it, review it, rerun it"),
     (1, "Version control: spatial analysis workflows on GitHub"),
     (1, "Cloud deployment: run analysis on GCS/AWS without local data storage"),
     (0, "The NZ professional landscape (2025)"),
     (1, "Most large consultancies (Beca, WSP, Tonkin & Taylor) have internal Python GIS teams"),
     (1, "LINZ, Stats NZ, and regional councils are publishing APIs for programmatic data access"),
     (0, "The open-source geospatial ecosystem is mature"),
     (1, "geopandas, rioxarray, shapely, pyproj, folium, contextily, xarray"),
     (1, "Entire workflows that required ArcGIS licenses in 2015 now run free in Python"),
    ],
    )

# Section 2: Remote sensing
section_div(prs, 2, "Remote Sensing: Passive, Active, and the Four Resolutions")
bullet_slide(prs, "Passive vs active remote sensing",
    [(0, "Passive sensors detect reflected sunlight or emitted thermal radiation"),
     (1, "Landsat (30 m, since 1972, free), Sentinel-2 (10 m, free), Planet (3 m, commercial)"),
     (1, "Limitation: clouds block the signal; night-time imaging not possible"),
     (0, "Active sensors emit their own energy and measure the return signal"),
     (1, "LiDAR: laser pulses -> high-precision point cloud; ground penetrates vegetation canopy"),
     (1, "InSAR: radar phase difference -> ground deformation to millimetre precision"),
     (1, "Canterbury application: InSAR mapped post-earthquake subsidence across Christchurch"),
     (0, "Four types of resolution:"),
     (1, "Spatial: pixel size (1 m / 10 m / 30 m / 90 m)"),
     (1, "Temporal: revisit interval (daily / weekly / 16-day)"),
     (1, "Spectral: number of wavelength bands (3 RGB / 8 / 200+)"),
     (1, "Radiometric: bit depth — how many brightness levels (8-bit = 256, 16-bit = 65,536)"),
    ])

# Section 3: GeoAI
section_div(prs, 3, "GeoAI — Promise, Pitfalls, and Engineering Obligations")
bullet_slide(prs, "Machine learning applied to spatial data",
    [(0, "GeoAI: applying ML and deep learning to spatially-referenced datasets"),
     (1, "Object detection in aerial imagery: building footprint extraction, road mapping, tree canopy"),
     (1, "Semantic segmentation: classify every pixel (land cover, flood extent, damage detection)"),
     (1, "Predictive risk modelling: train on historical damage, predict future loss"),
     (0, "Why GeoAI is not a replacement for spatial reasoning"),
     (1, "Models learn statistical patterns, not physical laws"),
     (1, "Training data bias: a model trained on Auckland may perform poorly in rural Canterbury"),
     (1, "No understanding of causality: correlations in training data, not mechanisms"),
     (0, "Engineering obligations when using GeoAI outputs:"),
     (1, "Validate against ground truth before using in a professional submission"),
     (1, "Document model uncertainty — prediction intervals, not just point estimates"),
     (1, "Ask: is the training data representative of the target area and time period?"),
    ],
    )

# Section 4: Emerging tech
section_div(prs, 4, "Emerging Technologies: Drones, Digital Twins, Real-Time Sensors")
bullet_slide(prs, "Drone photogrammetry and LiDAR",
    [(0, "Structure from Motion (SfM): overlapping drone photos -> point cloud + DEM"),
     (1, "Centimetre-level accuracy achievable with RTK GNSS-controlled ground targets"),
     (1, "A drone survey of 10 ha can be flown in <1 hour and processed in an afternoon"),
     (0, "Engineering applications:"),
     (1, "Post-earthquake damage assessment (rapid deployment, no road access required)"),
     (1, "Volumetric surveys for earthworks, coastal erosion monitoring, tailings management"),
     (1, "Canterbury example: repeated drone surveys of Port Hills erosion since 2016"),
     (0, "Digital twins: persistent 3D spatial models updated with real-time sensor data"),
     (1, "Christchurch city is developing a digital twin integrating building BIM + infrastructure GIS"),
     (1, "Real-time flood sensors feeding into a GIS-based operational dashboard"),
     (0, "IoT sensor networks as spatial data sources: air quality, noise, vibration, soil moisture"),
    ])

# Section 5: GIS-Stats bridge (highlighted in green)
section_div(prs, 5, "GIS-Statistics Bridge — Spatial Data as Statistical Input")
bridge_slide(prs, "The connection you have been building toward",
    [(0, "Everything you have done in the GIS component produced data"),
     (1, "Lab 1: borehole attributes as a GeoDataFrame (water_table_depth, soil_type)"),
     (1, "Lab 2: exposure assessment — buildings with flood_zone, dep_score attributes"),
     (1, "Lab 3: raster-derived slope, PGA, elevation values per catchment"),
     (0, "These are all variables. They can be tested, regressed, and simulated."),
     (0, "The statistics component (Weeks 7-12) gives you the tools to do this:"),
     (1, "Week 7 EDA: histogram and boxplot of slope distribution by land use type"),
     (1, "Week 8 t-test: is mean elevation significantly different in exposed vs unexposed zones?"),
     (1, "Week 9 regression: predict flood damage from GIS-derived variables (elevation, distance to coast)"),
     (1, "Week 10 Monte Carlo: simulate uncertainty in a multi-layer risk assessment"),
    ])

bridge_slide(prs, "Worked example: testing a spatial hypothesis with GIS data",
    [(0, "Question: Are buildings in the coastal exposure zone (0-5 m elevation) significantly more deprived than buildings outside the zone?"),
     (0, "Step 1 (GIS — Lab 2 output): extract dep_score for buildings inside and outside the hazard zone"),
     (1, "inside_zone = buildings[buildings['in_flood_zone'] == True]['dep_score']"),
     (1, "outside_zone = buildings[buildings['in_flood_zone'] == False]['dep_score']"),
     (0, "Step 2 (Statistics — Week 8): two-sample t-test"),
     (1, "H0: mean(inside) = mean(outside)"),
     (1, "H1: mean(inside) > mean(outside)  (one-sided, directional hypothesis)"),
     (1, "from scipy.stats import ttest_ind"),
     (1, "t_stat, p_value = ttest_ind(inside_zone, outside_zone, alternative='greater')"),
     (0, "Step 3: interpret in context"),
     (1, "If p < 0.05: more deprived populations are disproportionately located in flood-exposed areas"),
     (1, "This is both a statistical finding and a spatial justice finding"),
    ],
    )

bridge_slide(prs, "What spatial statistics adds to this picture",
    [(0, "The t-test above ignores the spatial structure of the data"),
     (1, "Buildings close together are likely to have similar dep_score (Tobler's First Law)"),
     (1, "Standard statistical tests assume observations are independent — spatial data rarely is"),
     (0, "Spatial statistics extends classical statistics to account for this:"),
     (1, "Moran's I: measures global spatial autocorrelation in an attribute"),
     (1, "Spatial regression (spatial lag, spatial error): correct for spatial dependence"),
     (1, "Kriging: optimal spatial interpolation that uses variogram structure"),
     (0, "This is the frontier of what this course points toward"),
     (1, "ENCN4xx courses will use these tools — you now have the GIS foundation for them"),
     (0, "For now: always ask — are my observations spatially independent?"),
     (1, "If not, classical tests may give misleading p-values"),
    ])

# Section 6: Course synthesis
section_div(prs, 6, "Course Synthesis — What You Can Now Do")
bullet_slide(prs, "Five weeks ago vs today",
    [(0, "Five weeks ago:"),
     (1, "You knew location was important — but GIS was a black box"),
     (1, "You had no framework for CRS, data quality, or spatial operations"),
     (0, "Today:"),
     (1, "You can load, inspect, reproject, and query spatial data in Python"),
     (1, "You understand why projections distort and how to choose the right CRS"),
     (1, "You can perform vector analysis (joins, buffers, overlay, dissolve, clip)"),
     (1, "You can extract terrain information from rasters (slope, aspect, hillshade)"),
     (1, "You can produce a professional map that communicates spatial information clearly"),
     (1, "You know the limitations of every analysis you produce"),
     (0, "The Canterbury earthquake data you have been analysing is not hypothetical"),
     (1, "These workflows were used by engineers, planners, and insurers after 2011"),
    ],
    )

bullet_slide(prs, "Where this leads in your degree",
    [(0, "Level 300 courses that build on ENCN205 GIS skills:"),
     (1, "ENCN301 / ENCN302: water resources — catchment modelling uses GIS-derived parameters"),
     (1, "ENCN303: geotechnical engineering — soil spatial data, liquefaction mapping"),
     (1, "ENCN340: environmental engineering — pollution plumes, receptor modelling"),
     (0, "Level 400 courses:"),
     (1, "Honours research projects: spatial analysis is expected, not introduced"),
     (1, "Infrastructure resilience, climate adaptation, disaster response — all GIS-intensive"),
     (0, "Industry certifications to consider:"),
     (1, "ESRI ArcGIS certification (recognised globally)"),
     (1, "QGIS certification (open source, free)"),
     (1, "Google Earth Engine Developer (cloud-scale remote sensing)"),
     (0, "The open-source Python geospatial stack: free, powerful, in-demand"),
    ])

review_slide(prs)

out = "Lectures/Lecture12_FutureGIS_StatsBridge.pptx"
prs.save(out)
print(f"Saved: {out} ({len(prs.slides)} slides)")
