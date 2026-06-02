"""
Build ENCN205 Instructor Reference Guide (.docx)
Comprehensive course content covering Lectures 1-12, appendices, and glossary.
Run: python build_reference_guide.py
"""

from docx import Document
from docx.shared import Pt, Cm, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                   "ENCN205_Instructor_Reference_Guide.docx")

BLUE = RGBColor(0x0b, 0x3d, 0x66)
DARK = RGBColor(0x22, 0x22, 0x22)
GREY = RGBColor(0x55, 0x55, 0x55)
CODE_BG = RGBColor(0xf4, 0xf4, 0xf4)

doc = Document()

# ── Styles ──────────────────────────────────────────────────────────────
style = doc.styles['Normal']
style.font.name = 'Calibri'
style.font.size = Pt(11)
style.font.color.rgb = DARK
style.paragraph_format.space_after = Pt(6)
style.paragraph_format.line_spacing = 1.15

for level, size, space_before in [(1, 20, 24), (2, 15, 18), (3, 12, 12)]:
    hs = doc.styles[f'Heading {level}']
    hs.font.color.rgb = BLUE
    hs.font.size = Pt(size)
    hs.font.bold = True
    hs.paragraph_format.space_before = Pt(space_before)
    hs.paragraph_format.space_after = Pt(6)

# Code style
if 'Code' not in [s.name for s in doc.styles]:
    code_style = doc.styles.add_style('Code', WD_STYLE_TYPE.PARAGRAPH)
    code_style.font.name = 'Consolas'
    code_style.font.size = Pt(9)
    code_style.font.color.rgb = DARK
    code_style.paragraph_format.space_before = Pt(4)
    code_style.paragraph_format.space_after = Pt(4)
    code_style.paragraph_format.left_indent = Cm(0.5)

# ── Helper functions ────────────────────────────────────────────────────
def add_para(text, bold=False, italic=False, style_name=None):
    p = doc.add_paragraph(style=style_name)
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    return p

def add_code(code_text):
    """Add a code block."""
    for line in code_text.strip().split('\n'):
        p = doc.add_paragraph(style='Code')
        p.add_run(line)

def add_table(headers, rows, col_widths=None):
    """Add a formatted table."""
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    # Header row
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = ''
        p = cell.paragraphs[0]
        run = p.add_run(h)
        run.bold = True
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        run.font.size = Pt(10)
        # shade header
        shading = OxmlElement('w:shd')
        shading.set(qn('w:fill'), '0b3d66')
        shading.set(qn('w:val'), 'clear')
        cell.paragraphs[0].runs[0].element.getparent().getparent().find(qn('w:tcPr')).append(shading) if cell._element.find(qn('w:tcPr')) is not None else None
        # ensure tcPr exists
        tcPr = cell._element.get_or_add_tcPr()
        shading2 = OxmlElement('w:shd')
        shading2.set(qn('w:fill'), '0b3d66')
        shading2.set(qn('w:val'), 'clear')
        tcPr.append(shading2)
    # Data rows
    for r_idx, row in enumerate(rows):
        for c_idx, val in enumerate(row):
            cell = table.rows[1 + r_idx].cells[c_idx]
            cell.text = str(val)
            for p in cell.paragraphs:
                p.style = doc.styles['Normal']
                for run in p.runs:
                    run.font.size = Pt(10)
            if r_idx % 2 == 1:
                tcPr = cell._element.get_or_add_tcPr()
                shading = OxmlElement('w:shd')
                shading.set(qn('w:fill'), 'f0f4f8')
                shading.set(qn('w:val'), 'clear')
                tcPr.append(shading)
    if col_widths:
        for i, w in enumerate(col_widths):
            for row in table.rows:
                row.cells[i].width = Cm(w)
    doc.add_paragraph()  # spacer
    return table

def page_break():
    doc.add_page_break()


# ══════════════════════════════════════════════════════════════════════════
#  FRONT MATTER
# ══════════════════════════════════════════════════════════════════════════
def build_front_matter():
    # Title page
    for _ in range(6):
        doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('ENCN205')
    run.font.size = Pt(36)
    run.font.color.rgb = BLUE
    run.bold = True

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('Geospatial Data Analysis\nfor Civil & Natural Resources Engineering')
    run.font.size = Pt(18)
    run.font.color.rgb = DARK

    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('Instructor Reference Guide')
    run.font.size = Pt(16)
    run.font.color.rgb = GREY
    run.italic = True

    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('University of Canterbury | 2026\nDavid Dempsey')
    run.font.size = Pt(12)
    run.font.color.rgb = GREY

    page_break()

    # Table of Contents placeholder
    doc.add_heading('Table of Contents', level=1)
    add_para('To generate the table of contents in Word: right-click this area and select '
             '"Update Field", or press Ctrl+A then F9. The TOC is built from Heading styles.', italic=True)
    # Insert TOC field
    p = doc.add_paragraph()
    run = p.add_run()
    fld_char_begin = OxmlElement('w:fldChar')
    fld_char_begin.set(qn('w:fldCharType'), 'begin')
    run._element.append(fld_char_begin)
    run2 = p.add_run()
    instr = OxmlElement('w:instrText')
    instr.set(qn('xml:space'), 'preserve')
    instr.text = ' TOC \\o "1-3" \\h \\z \\u '
    run2._element.append(instr)
    run3 = p.add_run()
    fld_char_end = OxmlElement('w:fldChar')
    fld_char_end.set(qn('w:fldCharType'), 'end')
    run3._element.append(fld_char_end)

    page_break()

    # Course overview
    doc.add_heading('Course Overview', level=1)
    add_para(
        'ENCN205 is a 15-point, second-year course in the Civil and Natural Resources Engineering '
        'programme at the University of Canterbury (Te Whare Wananga o Waitaha). The course is divided '
        'into two halves: Weeks 1-6 cover geospatial data analysis (GIS), and Weeks 7-12 cover '
        'statistics and optimisation. This reference guide covers the GIS component (Lectures 1-12).'
    )

    doc.add_heading('Weekly Schedule', level=2)
    add_table(
        ['Week', 'Lectures', 'Lab / Activity', 'Assessment'],
        [
            ['1', 'L1: Why Location Matters\nL2: Data Quality, Ethics & Professional Practice',
             'Lab 1: Spatial Data & CRS', ''],
            ['2', 'L3: Spatial Data Models\nL4: CRS & Projections',
             'Lab 2: Vector Analysis', ''],
            ['3', 'L5: Spatial Relationships\nL6: Vector Analysis',
             'Lab 3: Raster Analysis', 'Formative Quiz (L1-L4)'],
            ['4', 'L7: Cartography Essentials\nL8: Raster Analysis',
             'Lab 4: QGIS Map Production', ''],
            ['5', 'L9: Hydrological Analysis\nL10: Risk Assessment',
             'Lab 5: Surveying to GIS', ''],
            ['6', 'L11: Surveying to GIS\nL12: Future of GIS & Stats Bridge',
             'Review & Revision', 'Formative Quiz (L1-12)\nGIS Mid-term Test'],
        ],
        col_widths=[1.5, 5.5, 4.0, 4.0]
    )

    doc.add_heading('Assessment Structure (GIS Component)', level=2)
    add_table(
        ['Component', 'Weight', 'Timing'],
        [
            ['Field surveying outputs', '15%', 'Weeks 1-3'],
            ['Lab outputs (GIS)', '5%', 'Weeks 1-5'],
            ['GIS assignment', '10%', 'Week 6'],
            ['GIS mid-term test', '20%', 'Week 6'],
        ],
        col_widths=[6, 3, 3]
    )

    doc.add_heading('Core Toolchain', level=2)
    add_para(
        'The course uses a Python-centric workflow for reproducibility and automation. '
        'Students work in Jupyter Notebooks for Labs 1-3 and 5, and use QGIS (free, open-source '
        'desktop GIS software) for Lab 4 (map production). The primary Python libraries are:'
    )
    add_table(
        ['Library', 'Purpose', 'Key methods used in course'],
        [
            ['geopandas', 'Spatial vector data (GeoDataFrames)', 'read_file(), to_file(), sjoin(), dissolve(), plot()'],
            ['shapely', 'Geometry objects and operations', 'Point(), LineString(), Polygon(), buffer()'],
            ['rioxarray', 'Raster data (GeoTIFF I/O)', 'open_rasterio(), rio.crs, rio.clip()'],
            ['numpy', 'Array operations for rasters', 'gradient(), where(), nanmean()'],
            ['matplotlib', 'Static map visualisation', 'imshow(), plot(), colorbar()'],
            ['folium', 'Interactive web maps', '.explore() method on GeoDataFrame'],
            ['pyproj', 'CRS transformations (under the hood)', 'Used implicitly by geopandas .to_crs()'],
        ],
        col_widths=[3, 4.5, 7]
    )
    page_break()


# ══════════════════════════════════════════════════════════════════════════
#  CHAPTER 1: WHY LOCATION MATTERS
# ══════════════════════════════════════════════════════════════════════════
def build_chapter_1():
    doc.add_heading('Chapter 1: Why Location Matters', level=1)

    doc.add_heading('The Spatial Perspective in Civil Engineering', level=2)
    add_para(
        '"Everything happens somewhere." This deceptively simple observation underpins the entire '
        'field of geospatial analysis. For civil and natural resources engineers, the where of a '
        'problem is often as important as the what. A building foundation design depends not only on '
        'the applied loads but on the soil conditions at that specific location. A stormwater pipe '
        'network cannot be designed without knowing the topography, the impervious surfaces that '
        'generate runoff, and the receiving waterways \u2014 all of which are inherently spatial. '
        'Earthquake damage is not uniformly distributed; it clusters in areas of soft soil, '
        'liquefaction-prone ground, and near fault rupture zones.'
    )
    add_para(
        'Geographic Information Systems (GIS) provide the conceptual framework and software tools '
        'to capture, store, analyse, and visualise spatial data. In the engineering context, GIS '
        'is not merely a mapping tool \u2014 it is an analytical engine that enables engineers to '
        'answer questions that cannot be addressed by examining data in spreadsheets alone. '
        'Questions such as: Which buildings are within 500 metres of a liquefaction zone? What is '
        'the slope at each proposed building site? How does flood depth change if we raise a '
        'stopbank by one metre?'
    )

    doc.add_heading('What is GIS?', level=2)
    add_para(
        'A Geographic Information System comprises five integrated components: hardware (computers, '
        'GPS receivers, drones), software (QGIS, ArcGIS, Python libraries), data (spatial datasets '
        'with geometry and attributes), people (analysts, engineers, decision-makers), and methods '
        '(analytical workflows, spatial statistics, cartographic conventions). Modern GIS has evolved '
        'from its origins in the 1960s \u2014 when Roger Tomlinson developed the Canada Geographic '
        'Information System for land inventory \u2014 through the desktop GIS revolution of the 1990s '
        '(ArcView, MapInfo) to today\'s ecosystem of open-source tools, cloud-based platforms, and '
        'Python-driven analytical workflows.'
    )
    add_para(
        'The shift toward code-based GIS (Python, R) is particularly relevant for engineers. '
        'Unlike point-and-click desktop GIS, scripted workflows are reproducible, auditable, and '
        'version-controllable. If a colleague asks "How did you determine that 47 buildings are in '
        'the flood zone?", you can point to the exact code that performed the spatial query, rather '
        'than trying to recall which buttons you clicked six months ago. This principle of '
        'reproducibility is a professional obligation for engineers whose analyses inform public '
        'safety decisions.'
    )

    doc.add_heading('Spatial Data: A First Look', level=2)
    add_para(
        'Spatial data comes in two fundamental flavours: vector and raster. This dichotomy will be '
        'explored in depth in Chapter 3, but an overview is essential here.'
    )
    add_para(
        'Vector data represents discrete features using points, lines, and polygons. A borehole '
        'location is a point (with x, y coordinates and attributes such as depth, soil type, and '
        'water table level). A road centreline is a line (an ordered sequence of vertices). A '
        'property boundary is a polygon (a closed ring of vertices enclosing an area). Each feature '
        'carries both geometry (where it is) and attributes (what it is).'
    )
    add_para(
        'Raster data represents continuous phenomena as a regular grid of cells (pixels). A digital '
        'elevation model (DEM) stores terrain height as a value in each cell. A satellite image '
        'stores reflectance values across multiple spectral bands. Each cell has a fixed size '
        '(the resolution), and the entire grid has an extent (the geographic area covered) and a '
        'coordinate reference system (how the grid relates to locations on Earth).'
    )

    doc.add_heading('The New Zealand Spatial Data Ecosystem', level=2)
    add_para(
        'New Zealand has a rich and largely open spatial data infrastructure, which makes it an '
        'excellent context for teaching GIS. The key data providers are:'
    )
    add_table(
        ['Provider', 'Key datasets', 'Access'],
        [
            ['LINZ (Land Information NZ)', 'Cadastral boundaries, topo maps, aerial imagery, '
             'LiDAR DEMs, geodetic control', 'data.linz.govt.nz (free, open)'],
            ['Stats NZ', 'Census meshblocks, area units, NZ Deprivation Index, population data',
             'datafinder.stats.govt.nz'],
            ['Regional Councils', 'Hazard maps, flood models, water quality, consenting data',
             'Varies by council; often via GIS portals'],
            ['GNS Science', 'Active fault database, earthquake catalogue, volcanic hazard maps',
             'data.gns.cri.nz'],
            ['NIWA', 'River flows, rainfall, climate projections, coastal hazards',
             'niwa.co.nz/information-services'],
            ['Koordinates', 'Aggregator hosting LINZ, council, and other NZ datasets',
             'koordinates.com (free tier available)'],
            ['OpenStreetMap', 'Crowdsourced roads, buildings, amenities, land use',
             'openstreetmap.org / Overpass API'],
        ],
        col_widths=[3.5, 6, 5]
    )

    doc.add_heading('The Python Geospatial Stack', level=2)
    add_para(
        'This course adopts Python as the primary platform for spatial analysis. The Python '
        'geospatial ecosystem is mature, open-source, and widely used in both research and industry. '
        'The central library is GeoPandas, which extends the familiar Pandas DataFrame with a '
        'geometry column, enabling spatial operations alongside standard tabular data manipulation. '
        'GeoPandas builds on Shapely (for geometry operations), Fiona (for file I/O), and PyProj '
        '(for coordinate transformations).'
    )
    add_para(
        'For raster analysis, the course uses NumPy for direct array manipulation and rioxarray for '
        'reading and writing GeoTIFF files with full CRS metadata. Matplotlib provides static '
        'visualisation, while Folium (accessed via the .explore() method on GeoDataFrames) enables '
        'interactive web maps with Leaflet.js under the hood.'
    )
    add_para('A minimal example of loading and plotting spatial data:')
    add_code('''import geopandas as gpd

# Load a GeoPackage layer
buildings = gpd.read_file("data/christchurch.gpkg", layer="buildings")
print(buildings.crs)        # Check coordinate reference system
print(buildings.shape)      # (rows, columns)
print(buildings.head())     # First 5 rows with geometry

# Plot with colour by attribute
buildings.plot(column="height_m", legend=True, cmap="viridis")''')

    doc.add_heading('Canterbury Case Studies', level=2)
    add_para(
        'The 2010-2011 Canterbury Earthquake Sequence provides a compelling \u2014 and local \u2014 '
        'motivation for spatial analysis in engineering. The events demonstrated how spatial data '
        'underpins emergency response, recovery planning, and infrastructure resilience:'
    )
    add_para(
        'Liquefaction mapping: After the February 2011 earthquake, engineers used GIS to map '
        'areas of observed liquefaction (sand boils, lateral spreading) and overlay them with '
        'geotechnical data (CPT boreholes, soil profiles) to delineate technical categories (TC1, '
        'TC2, TC3) that determined rebuild requirements. The spatial clustering of damage in areas '
        'of soft, water-saturated soils near the Avon River was a direct demonstration of '
        'Tobler\'s First Law (Chapter 5): near things are more related than distant things.'
    )
    add_para(
        'Sea-level rise and flooding: Coastal suburbs such as South New Brighton, Southshore, and '
        'parts of the Avon-Heathcote Estuary margin face compounding hazards: ground subsidence '
        'from the earthquakes (up to 0.5 m in some areas) combined with projected sea-level rise '
        '(0.3-1.0 m by 2100, depending on emissions scenario). GIS enables engineers to overlay '
        'DEMs with tidal inundation scenarios and identify the specific properties, roads, and '
        'infrastructure assets at risk \u2014 a task that is fundamentally spatial.'
    )
    page_break()


# ══════════════════════════════════════════════════════════════════════════
#  CHAPTER 2: DATA QUALITY, ETHICS & PROFESSIONAL PRACTICE
# ══════════════════════════════════════════════════════════════════════════
def build_chapter_2():
    doc.add_heading('Chapter 2: Data Quality, Ethics & Professional Practice', level=1)

    doc.add_heading('Why Data Quality Matters', level=2)
    add_para(
        'In engineering practice, decisions based on spatial data have real-world consequences: '
        'a mislocated utility line can lead to excavation damage; an inaccurate flood map can result '
        'in under-designed stormwater infrastructure; a building placed in a liquefaction zone '
        'without adequate foundation treatment can fail catastrophically. The phrase "garbage in, '
        'garbage out" is a clich\u00e9 because it is universally true, but in spatial analysis the '
        'problem is more insidious: data that looks correct on a map may contain hidden errors that '
        'only manifest when used for a specific purpose at a specific scale.'
    )

    doc.add_heading('Five Dimensions of Spatial Data Quality', level=2)
    add_para(
        'Spatial data quality is not a single metric but a multi-dimensional concept. The five '
        'internationally recognised dimensions are:'
    )
    add_table(
        ['Dimension', 'Definition', 'Engineering example'],
        [
            ['Positional accuracy', 'How closely the recorded coordinates match the true location on Earth',
             'A GPS survey with \u00b12 m accuracy vs. LiDAR with \u00b10.1 m'],
            ['Attribute accuracy', 'How correctly the non-spatial properties are recorded',
             'A soil type recorded as "clay" when the actual material is "silt"'],
            ['Completeness', 'The degree to which all expected features and attributes are present',
             'A building dataset that is missing all structures built after 2018'],
            ['Logical consistency', 'Whether the data obeys defined rules (topology, domains, formats)',
             'Polygons that overlap when they should be adjacent; road segments that don\'t connect at intersections'],
            ['Temporal currency', 'How recently the data was collected or updated relative to the real world',
             'Using a 2015 aerial image to map a subdivision that was built in 2020'],
        ],
        col_widths=[3, 5, 6.5]
    )

    doc.add_heading('Error Propagation in Multi-Layer Analysis', level=2)
    add_para(
        'A critical concept for engineers is that errors compound when multiple spatial datasets '
        'are combined. If Layer A has 90% positional accuracy and Layer B has 88% accuracy, '
        'overlaying them does not produce a result with 89% accuracy. Instead, the combined '
        'reliability is multiplicative:'
    )
    add_para(
        'Combined reliability = 0.90 \u00d7 0.88 = 0.792 (79.2%)', bold=True
    )
    add_para(
        'If a third layer with 82% accuracy is added:'
    )
    add_para(
        'Combined reliability = 0.90 \u00d7 0.88 \u00d7 0.82 = 0.649 (64.9%)', bold=True
    )
    add_para(
        'This means that nearly 35% of the combined output is unreliable. The practical implication '
        'is stark: an engineer who overlays a 30 m DEM (\u00b15 m vertical), a building footprint '
        'layer (\u00b12 m horizontal), and a soil classification map (70% attribute accuracy) to '
        'assess foundation risk cannot trust the result for site-specific design. It may be adequate '
        'for regional screening or resource allocation, but not for engineering design at the '
        'individual-building scale.'
    )

    doc.add_heading('Worked Example: Error Propagation Assessment', level=3)
    add_para(
        'Scenario: You are tasked with identifying all residential buildings within a coastal flood '
        'zone that sit on liquefaction-susceptible soils. You have three datasets:'
    )
    add_para('\u2022 Coastal flood zone boundary (derived from a 10 m DEM with tidal modelling): '
             'positional accuracy 95%')
    add_para('\u2022 Building footprints (digitised from 2019 aerial imagery): positional accuracy 92%')
    add_para('\u2022 Soil liquefaction susceptibility map (interpolated from CPT data at 200 m spacing): '
             'attribute accuracy 85%')
    add_para(
        'Combined reliability = 0.95 \u00d7 0.92 \u00d7 0.85 = 0.743 (74.3%). '
        'This is adequate for a screening-level assessment to prioritise suburbs for detailed '
        'investigation, but it would not be appropriate for determining setback distances for '
        'individual properties. The engineering response is to communicate the uncertainty: '
        '"Based on available data, approximately 340 buildings are likely within the compound '
        'hazard zone, with an estimated 25% false-positive rate. Site-specific geotechnical '
        'investigation is required before design decisions."'
    )

    doc.add_heading('The Modifiable Areal Unit Problem (MAUP)', level=2)
    add_para(
        'The Modifiable Areal Unit Problem is one of the most important \u2014 and most '
        'under-appreciated \u2014 issues in spatial analysis. It arises because the same underlying '
        'data can produce different analytical results depending on how geographic units are defined. '
        'MAUP has two effects:'
    )
    add_para(
        'Scale effect: Changing the size of the aggregation units changes the statistical results. '
        'For example, median household income calculated at the meshblock level (small areas of '
        '\u223c100 people) will show high variability, with some very wealthy and some very poor '
        'blocks. Aggregating to the area unit level (thousands of people) smooths out this '
        'variability, hiding pockets of deprivation within apparently middle-income areas.',
    )
    add_para(
        'Zoning effect: Even at the same scale, different boundary configurations produce different '
        'results. If electoral boundaries are drawn to split a concentrated low-income community '
        'across two electorates, neither electorate appears deprived, and resources may not be '
        'allocated to the area. This is the spatial equivalent of Simpson\'s paradox.',
    )
    add_para(
        'Canterbury earthquake example: After the 2010-2011 earthquakes, recovery funding was '
        'allocated partly based on area-unit-level damage assessments. However, averaging damage '
        'across an entire area unit masked localised pockets of severe damage. Some streets with '
        'extensive liquefaction were within area units that, on average, appeared only moderately '
        'affected. The MAUP meant that spatial aggregation choices directly influenced which '
        'communities received priority resources.'
    )

    doc.add_heading('The Ecological Fallacy', level=2)
    add_para(
        'Closely related to MAUP, the ecological fallacy occurs when conclusions about individuals '
        'are drawn from aggregate (group-level) data. If a meshblock has a median income of '
        '$85,000, it does not follow that every household in that meshblock earns $85,000. Some may '
        'earn $30,000 while others earn $200,000. Engineers must be cautious about making '
        'individual-level claims from area-level data, particularly when the data is used for '
        'resource allocation, insurance pricing, or building consent decisions.'
    )

    doc.add_heading('Fitness for Purpose', level=2)
    add_para(
        'Data quality is not absolute \u2014 it is relative to the intended use. A 30 m resolution '
        'DEM (where each cell covers a 900 m\u00b2 area) is entirely adequate for regional '
        'hydrological modelling but wholly inappropriate for designing a building foundation, where '
        'sub-metre elevation differences matter. The key question is not "Is this data accurate?" '
        'but "Is this data accurate enough for this specific decision?"'
    )
    add_para('A practical fitness-for-purpose framework asks three questions:')
    add_para('\u2022 What decision am I making, and what is the tolerance for error?')
    add_para('\u2022 What is the accuracy / resolution / completeness of my data?')
    add_para('\u2022 Does the data quality exceed the decision tolerance? If not, what additional '
             'data or investigation is required?')

    doc.add_heading('Ethics in Spatial Data', level=2)

    doc.add_heading('NZ Privacy Act 2020', level=3)
    add_para(
        'The Privacy Act 2020 governs the collection, use, and disclosure of personal information '
        'in New Zealand. Spatial data becomes personal information when it can be linked to '
        'identifiable individuals. A dataset of residential addresses with earthquake damage '
        'assessments, for example, is personal information. Engineers working with such data must '
        'understand the 13 Information Privacy Principles (IPPs), particularly: '
        'IPP 1 (purpose of collection must be lawful and connected to the agency\'s function), '
        'IPP 5 (storage must prevent unauthorised access), '
        'IPP 10 (limits on use for purposes other than original collection), and '
        'IPP 11 (limits on disclosure).'
    )

    doc.add_heading('Te Mana Raraunga: M\u0101ori Data Sovereignty', level=3)
    add_para(
        'Te Mana Raraunga (the M\u0101ori Data Sovereignty Network, founded 2015) asserts that '
        'data about M\u0101ori people, culture, and taonga (treasures, including land and natural '
        'resources) should be subject to M\u0101ori governance. This is particularly relevant for '
        'spatial data because much of New Zealand\'s geographic information \u2014 land boundaries, '
        'waterways, sacred sites, resource locations \u2014 is intimately connected to M\u0101ori '
        'identity and rights under Te Tiriti o Waitangi.'
    )
    add_para('The five principles of Te Mana Raraunga are:')
    add_para('\u2022 Rangatiratanga: M\u0101ori have the right to self-determination over their data.')
    add_para('\u2022 Whakapapa: Data has genealogy; its origins and context must be maintained.')
    add_para('\u2022 Whanaungatanga: Data exists within relationships; obligations to communities apply.')
    add_para('\u2022 Kotahitanga: Collective benefit of data should be prioritised.')
    add_para('\u2022 Kaitiakitanga: M\u0101ori are guardians of their data, not merely subjects of it.')
    add_para(
        'For engineers, the practical implication is that spatial analysis involving M\u0101ori '
        'land, waterways, or communities requires engagement with the relevant hap\u016b or iwi. '
        'This is not merely a bureaucratic step; it is a recognition that spatial data about '
        'these areas carries cultural significance beyond its geometric coordinates.'
    )

    doc.add_heading('Professional Obligations', level=2)
    add_para(
        'Engineers in New Zealand operate under the Chartered Professional Engineers of New Zealand '
        '(CPENZ) code of ethical conduct, which requires competence, integrity, and responsibility '
        'to the public. In the GIS context, professional obligations include: documenting data '
        'sources and quality assessments for all spatial analyses; communicating uncertainty and '
        'limitations alongside results; ensuring that spatial analyses used for public safety '
        'decisions (e.g., flood zoning, liquefaction mapping, building consent) are based on data '
        'that is fit for purpose; and staying current with evolving data standards and technologies.'
    )
    page_break()


# ══════════════════════════════════════════════════════════════════════════
#  CHAPTER 3: SPATIAL DATA MODELS
# ══════════════════════════════════════════════════════════════════════════
def build_chapter_3():
    doc.add_heading('Chapter 3: Spatial Data Models', level=1)

    doc.add_heading('The Representation Problem', level=2)
    add_para(
        'All spatial data is a simplification of reality. The real world is infinitely complex: '
        'a river channel is not a clean line but a braided, shifting, three-dimensional volume of '
        'water, sediment, and biota. A building is not a flat polygon but a three-dimensional '
        'structure with foundations, walls, a roof, and internal spaces. The fundamental challenge '
        'of spatial data modelling is to reduce this complexity to a form that a computer can '
        'store and manipulate while retaining enough fidelity to answer the questions we need to ask.'
    )
    add_para(
        'The modelling pipeline proceeds through four stages: (1) the real world (the physical '
        'phenomenon as it exists); (2) the conceptual model (our mental simplification \u2014 '
        '"a river is a network of connected channels"); (3) the data model (the formal structure '
        '\u2014 "a river is a set of LineString geometries with attributes for name, flow, and '
        'catchment"); and (4) the file format (the specific encoding \u2014 GeoPackage, Shapefile, '
        'GeoTIFF). Each stage introduces abstraction and potential information loss.'
    )

    doc.add_heading('The Vector Data Model', level=2)
    add_para(
        'Vector data represents geographic features as discrete geometric objects with associated '
        'attributes. The three fundamental geometry types are:'
    )

    doc.add_heading('Point', level=3)
    add_para(
        'A point is defined by a single coordinate pair (x, y) or triplet (x, y, z). Points '
        'represent features that are effectively dimensionless at the working scale: borehole '
        'locations, monitoring wells, building centroids, GPS waypoints, earthquake epicentres. '
        'In engineering practice, CPT (Cone Penetration Test) locations are invariably represented '
        'as points, each carrying attributes such as depth, tip resistance (qc), friction ratio, '
        'and soil behaviour type index (Ic). Points are the simplest geometry type but carry '
        'arbitrarily complex attribute information.'
    )

    doc.add_heading('Line (LineString)', level=3)
    add_para(
        'A line (more precisely, a LineString) is an ordered sequence of vertices (coordinate pairs) '
        'connected by straight segments. Lines represent features that have length but negligible '
        'width at the working scale: road centrelines, pipe networks, power lines, river channels, '
        'contour lines, fault traces. The order of vertices matters \u2014 it defines the direction '
        'of the line, which is relevant for network analysis (flow direction in pipes, traffic '
        'direction on roads). A MultiLineString is a collection of disjoint LineStrings treated '
        'as a single feature, used when a road is interrupted by a bridge or tunnel.'
    )

    doc.add_heading('Polygon', level=3)
    add_para(
        'A polygon is a closed ring of vertices enclosing an area. Polygons represent features '
        'with measurable extent: building footprints, property boundaries, soil zones, flood '
        'inundation areas, land use parcels, geological units. A polygon may contain holes '
        '(interior rings) \u2014 for example, a park polygon with a lake polygon cut out of its '
        'interior. A MultiPolygon is a collection of disjoint polygons treated as a single '
        'feature, used when an administrative region consists of multiple non-contiguous areas '
        '(e.g., a district council with offshore islands).'
    )

    doc.add_heading('Scale Dependence', level=2)
    add_para(
        'The choice of geometry type depends on the scale of analysis, not on the intrinsic nature '
        'of the feature. A city is a polygon at the local planning scale (with defined boundaries '
        'enclosing suburbs, streets, and parks), a point at the national transport planning scale '
        '(a node in a network of inter-city routes), and irrelevant at the geological plate '
        'tectonic scale. Similarly, a building might be a polygon (footprint for site planning), '
        'a point (centroid for regional exposure assessment), or a 3D solid (for energy modelling '
        'or structural analysis). The engineer must choose the representation that matches the '
        'analytical question, not the one that looks most detailed.'
    )

    doc.add_heading('The Raster Data Model', level=2)
    add_para(
        'Raster data represents spatial phenomena as a regular grid of cells (pixels), where each '
        'cell stores one or more numeric values. This model is natural for continuous phenomena '
        'that vary smoothly across space: elevation, temperature, soil moisture, satellite '
        'reflectance, rainfall intensity. The key properties of a raster dataset are:'
    )
    add_table(
        ['Property', 'Definition', 'Example'],
        [
            ['Resolution', 'The ground size of each cell (e.g., 1 m, 10 m, 30 m)',
             'A 1 m LiDAR DEM vs. a 30 m SRTM DEM'],
            ['Extent', 'The geographic bounds of the entire grid (xmin, ymin, xmax, ymax)',
             'A DEM covering Canterbury from Kaikoura to Ashburton'],
            ['Bands', 'The number of values stored per cell',
             'A single-band DEM (elevation only) vs. a 4-band aerial image (R, G, B, NIR)'],
            ['CRS', 'The coordinate reference system that locates the grid on Earth',
             'NZTM2000 (EPSG:2193) for NZ engineering work'],
            ['NoData', 'A sentinel value indicating cells with no valid data',
             '-9999 for ocean cells in a land-only DEM'],
        ],
        col_widths=[2.5, 5.5, 6]
    )
    add_para(
        'The fundamental trade-off in raster data is between resolution and file size (and '
        'processing time). A 1 m resolution DEM of Canterbury requires roughly 900 times more '
        'storage than a 30 m resolution DEM of the same area. Higher resolution captures more '
        'detail but demands more compute resources and may introduce noise if the original '
        'measurement method cannot support that level of precision.'
    )

    doc.add_heading('Vector vs Raster: Trade-offs', level=2)
    add_table(
        ['Criterion', 'Vector', 'Raster'],
        [
            ['Best for', 'Discrete features (buildings, roads, boundaries)',
             'Continuous fields (elevation, temperature, rainfall)'],
            ['Precision', 'Exact geometry (vertices at known coordinates)',
             'Approximated to cell grid (features "snap" to nearest cell)'],
            ['Storage', 'Efficient for sparse features', 'Efficient for dense, continuous coverage'],
            ['Topology', 'Supports adjacency, connectivity queries',
             'Implicit neighbourhood via adjacent cells'],
            ['Analysis', 'Overlay, join, buffer, network analysis',
             'Map algebra, surface analysis, classification'],
            ['Display', 'Clean, sharp edges at any zoom level',
             'Pixelated at close zoom; smooth at coarse zoom'],
            ['Typical formats', 'GeoPackage, Shapefile, GeoJSON',
             'GeoTIFF, NetCDF, ASCII Grid'],
        ],
        col_widths=[2.5, 5.5, 6]
    )

    doc.add_heading('Spatial Data File Formats', level=2)

    doc.add_heading('GeoPackage (.gpkg)', level=3)
    add_para(
        'GeoPackage is the recommended format for this course and for modern GIS practice. It is '
        'an open, standards-based (OGC), SQLite-based container that can store multiple vector and '
        'raster layers in a single file. Unlike Shapefiles, GeoPackage supports long field names, '
        'multiple geometry types, large file sizes, and embedded CRS metadata. It is natively '
        'supported by geopandas, QGIS, ArcGIS, and most modern GIS software.'
    )

    doc.add_heading('Shapefile (.shp + .shx + .dbf + .prj)', level=3)
    add_para(
        'The Esri Shapefile remains widely encountered despite its well-documented limitations: '
        'it requires a minimum of four companion files (.shp for geometry, .shx for spatial index, '
        '.dbf for attributes, .prj for CRS); field names are truncated to 10 characters; file size '
        'is limited to 2 GB; and it cannot store multiple geometry types in one layer. Despite '
        'these limitations, Shapefiles are ubiquitous in legacy datasets and government data '
        'portals. Engineers must be able to read them but should prefer GeoPackage for new work.'
    )

    doc.add_heading('GeoTIFF (.tif / .tiff)', level=3)
    add_para(
        'GeoTIFF is the standard format for georeferenced raster data. It embeds CRS, extent, '
        'and resolution metadata directly within the TIFF file structure. GeoTIFFs can store '
        'multiple bands, support compression (LZW, DEFLATE), and handle NoData values. Cloud '
        'Optimised GeoTIFF (COG) is a newer variant designed for efficient streaming from '
        'cloud storage. In Python, GeoTIFFs are read using rioxarray or rasterio.'
    )

    doc.add_heading('GeoJSON (.geojson)', level=3)
    add_para(
        'GeoJSON is a lightweight, human-readable, text-based format for vector data, based on '
        'the JSON standard. It is widely used for web mapping and API responses. GeoJSON always '
        'uses WGS84 (EPSG:4326) as its CRS, which makes it suitable for web display but requires '
        'reprojection for metric analysis. It is not efficient for large datasets due to its '
        'text-based nature.'
    )

    doc.add_heading('CSV with Coordinates', level=3)
    add_para(
        'The simplest "spatial" format is a CSV file with columns for easting/northing or '
        'latitude/longitude. This is common for survey data, sensor logs, and exported spreadsheets. '
        'To use CSV data in GIS, coordinates must be converted to geometry objects and a CRS must '
        'be explicitly assigned. In geopandas:'
    )
    add_code('''import geopandas as gpd
import pandas as pd
from shapely.geometry import Point

df = pd.read_csv("boreholes.csv")  # Must have Easting, Northing columns
geometry = [Point(xy) for xy in zip(df["Easting"], df["Northing"])]
gdf = gpd.GeoDataFrame(df, geometry=geometry, crs="EPSG:2193")  # NZTM2000''')

    doc.add_heading('The GeoDataFrame', level=2)
    add_para(
        'In geopandas, the GeoDataFrame is the fundamental data structure. It is a Pandas DataFrame '
        'with an additional "geometry" column that stores Shapely geometry objects (Points, '
        'LineStrings, Polygons). This means that all familiar Pandas operations (filtering, '
        'grouping, merging, pivoting) work on the attribute columns, while spatial operations '
        '(buffering, intersection, spatial joining) work on the geometry column. The GeoDataFrame '
        'also carries a .crs property that records the coordinate reference system.'
    )
    add_para('Conceptual structure of a GeoDataFrame:')
    add_table(
        ['id', 'name', 'depth_m', 'soil_type', 'geometry'],
        [
            ['1', 'BH-01', '12.5', 'Clay', 'POINT (1570234.5 5180456.2)'],
            ['2', 'BH-02', '8.0', 'Sand', 'POINT (1570312.8 5180501.7)'],
            ['3', 'BH-03', '15.2', 'Gravel', 'POINT (1570189.3 5180389.4)'],
        ],
        col_widths=[1.5, 2.5, 2, 2.5, 6]
    )
    add_para(
        'The geometry column is what makes a GeoDataFrame spatial. Without it, the data is just '
        'a table of numbers and text. With it, every row has a location on Earth, and the full '
        'power of spatial analysis becomes available.'
    )
    page_break()


# ══════════════════════════════════════════════════════════════════════════
#  CHAPTER 4: COORDINATE REFERENCE SYSTEMS & PROJECTIONS
# ══════════════════════════════════════════════════════════════════════════
def build_chapter_4():
    doc.add_heading('Chapter 4: Coordinate Reference Systems and Projections', level=1)

    doc.add_heading('Why CRS Matters', level=2)
    add_para(
        'Coordinate Reference Systems are arguably the most important \u2014 and most frequently '
        'misunderstood \u2014 concept in GIS. Every spatial dataset has a CRS that defines how '
        'coordinates in the dataset relate to locations on Earth. If the CRS is wrong or missing, '
        'features will be plotted in the wrong location, distances will be meaningless, and overlay '
        'operations will produce garbage. Two datasets with different CRS cannot be overlaid '
        'until one is transformed to match the other.'
    )
    add_para(
        'The most vivid illustration of CRS importance is the Greenland-Africa problem. On a '
        'standard Mercator projection (used by most web maps), Greenland appears roughly the same '
        'size as Africa. In reality, Africa is approximately 14 times larger (30.4 million km\u00b2 '
        'vs. 2.2 million km\u00b2). The Mercator projection preserves angles (it is conformal) but '
        'grossly distorts areas, especially near the poles. An engineer who calculated the area of '
        'a country from Mercator coordinates would get spectacularly wrong results.'
    )

    doc.add_heading('Earth\'s Shape: Geoid, Ellipsoid, and Datum', level=2)

    doc.add_heading('The Geoid', level=3)
    add_para(
        'The geoid is the shape that the ocean surface would take under the influence of gravity '
        'and Earth\'s rotation alone, without winds, currents, or tides. It is an equipotential '
        'surface \u2014 a surface of constant gravitational potential energy. The geoid is lumpy '
        'and irregular because Earth\'s mass is not uniformly distributed: dense rock pulls the '
        'geoid surface closer, while less dense regions allow it to bulge outward. The geoid is '
        'the reference for what we mean by "sea level" and hence for all height measurements '
        '(orthometric heights).'
    )

    doc.add_heading('The Ellipsoid', level=3)
    add_para(
        'Because the geoid is mathematically complex, geodesists approximate Earth\'s shape with '
        'an ellipsoid (a mathematically defined surface obtained by rotating an ellipse about its '
        'polar axis). The GRS80 ellipsoid, used for most modern CRS including New Zealand\'s, '
        'has a semi-major axis a = 6,378,137 m and a flattening f = 1/298.257222101. The '
        'difference between the geoid and the ellipsoid (the "geoid undulation") varies globally '
        'from about -106 m to +85 m.'
    )

    doc.add_heading('The Datum', level=3)
    add_para(
        'A datum anchors the ellipsoid to the physical Earth. A geodetic datum specifies: which '
        'ellipsoid is used, how it is oriented relative to Earth\'s centre of mass, and (for '
        'local datums) which survey point on Earth\'s surface is defined as the origin. Two '
        'commonly encountered datums in NZ are NZGD1949 (the old datum, based on a 1949 survey '
        'network) and NZGD2000 (the modern datum, geocentric, based on the GRS80 ellipsoid and '
        'aligned with the International Terrestrial Reference Frame).'
    )

    doc.add_heading('Geographic vs Projected CRS', level=2)
    add_para(
        'A Geographic Coordinate Reference System (GCS) uses angular units \u2014 latitude '
        '(north-south, -90\u00b0 to +90\u00b0) and longitude (east-west, -180\u00b0 to +180\u00b0) '
        '\u2014 to locate points on the ellipsoid. The most familiar GCS is WGS84 (used by GPS). '
        'Coordinates in a GCS are in degrees, which are not units of distance. One degree of '
        'latitude is approximately 111 km everywhere on Earth, but one degree of longitude varies '
        'from 111 km at the equator to 0 km at the poles. This makes geographic coordinates '
        'unsuitable for calculating distances, areas, or any metric quantity.'
    )
    add_para(
        'A Projected Coordinate Reference System (PCS) transforms the curved ellipsoid surface '
        'onto a flat plane, producing coordinates in linear units (typically metres). This is '
        'achieved through a map projection, which is a mathematical transformation from 3D to 2D. '
        'All projections introduce distortion \u2014 it is mathematically impossible to flatten a '
        'sphere onto a plane without distorting something \u2014 but different projections control '
        'which properties are preserved and which are sacrificed.'
    )

    doc.add_heading('Distortion Properties', level=2)
    add_table(
        ['Property', 'What is preserved', 'What is sacrificed', 'Use case'],
        [
            ['Conformal', 'Local angles and shapes', 'Areas (especially far from standard parallel)',
             'Navigation, topographic maps, web maps'],
            ['Equal-area', 'Relative areas of features', 'Local shapes and angles',
             'Thematic maps, land-use statistics, density calculations'],
            ['Equidistant', 'Distances from one or two points', 'Angles and areas elsewhere',
             'Distance calculations, airline route maps'],
            ['Compromise', 'Balanced distortion of all properties', 'Nothing perfectly',
             'General-purpose world maps'],
        ],
        col_widths=[2.5, 4, 4, 4]
    )

    doc.add_heading('New Zealand Coordinate Systems', level=2)
    add_para(
        'New Zealand uses a suite of coordinate reference systems tailored to the country\'s '
        'location, shape, and tectonic activity. Engineers working in NZ must be familiar with '
        'these systems and know when to use each.'
    )

    doc.add_heading('NZGD2000 (EPSG:4167)', level=3)
    add_para(
        'New Zealand Geodetic Datum 2000 is the official geodetic datum, based on the GRS80 '
        'ellipsoid and aligned with the International Terrestrial Reference Frame 1996 '
        '(ITRF96) at epoch 2000.0. It is a semi-dynamic datum, meaning that coordinates include '
        'a reference epoch and can be adjusted for tectonic motion. New Zealand sits on the '
        'boundary between the Pacific and Australian tectonic plates, and points move up to '
        '50 mm/year relative to each other. The Canterbury earthquakes of 2010-2011 caused sudden '
        'shifts of up to several metres in some areas, demonstrating why a dynamic approach to '
        'coordinates is necessary.'
    )

    doc.add_heading('NZTM2000 (EPSG:2193)', level=3)
    add_para(
        'New Zealand Transverse Mercator 2000 is the standard projected CRS for engineering and '
        'mapping work in NZ. It uses a Transverse Mercator projection centred on 173\u00b0E '
        'longitude with a scale factor of 0.9996 on the central meridian. Coordinates are in '
        'metres, with a false easting of 1,600,000 m and a false northing of 10,000,000 m '
        '(to ensure all coordinates are positive). NZTM2000 is conformal (preserves local shapes '
        'and angles) and introduces less than 0.04% scale distortion across the entire country.'
    )
    add_para(
        'Rule: For any engineering calculation involving distance or area in New Zealand, '
        'always use NZTM2000 (EPSG:2193). Never compute distances or areas using geographic '
        'coordinates (degrees).', bold=True
    )

    doc.add_heading('NZVD2016', level=3)
    add_para(
        'New Zealand Vertical Datum 2016 is the official vertical datum, defining heights relative '
        'to a gravimetric geoid model (NZGeoid2016). It replaced thirteen regional vertical datums '
        'that had been in use since the 1950s-1970s, each defined by a local tide gauge. NZVD2016 '
        'provides a nationally consistent height system, which is essential for flood modelling, '
        'sea-level rise projections, and infrastructure design.'
    )

    doc.add_heading('Christchurch Drainage Datum (CDD)', level=3)
    add_para(
        'The Christchurch Drainage Datum is a legacy local datum used by Christchurch City Council '
        'for stormwater infrastructure. CDD zero is approximately 9.04 m below NZVD2016 (the '
        'offset varies slightly with location). All existing stormwater pipe inverts, manhole '
        'levels, and drainage plans in Christchurch use CDD. Engineers working on Christchurch '
        'infrastructure must convert between CDD and NZVD2016, particularly when combining '
        'stormwater network data with LiDAR-derived DEMs (which use NZVD2016).'
    )

    doc.add_heading('Meridional Circuits', level=3)
    add_para(
        'New Zealand also maintains 27 meridional circuit coordinate systems, each covering a '
        'narrow band of longitude. These are used primarily for cadastral surveying because they '
        'provide sub-centimetre accuracy within their coverage area (much lower distortion than '
        'NZTM2000 over small areas). Engineers encounter meridional circuits when working with '
        'survey data from licensed cadastral surveyors. Each circuit has its own EPSG code '
        '(e.g., EPSG:27200 for the Christchurch circuit under the old NZGD1949 datum).'
    )

    doc.add_heading('CRS in Python: set_crs() vs to_crs()', level=2)
    add_para(
        'One of the most common errors in spatial Python programming is confusing set_crs() and '
        'to_crs(). They do fundamentally different things:'
    )
    add_table(
        ['Method', 'What it does', 'When to use', 'Effect on coordinates'],
        [
            ['.set_crs("EPSG:2193")', 'Declares what CRS the data is already in',
             'When data has no CRS metadata (e.g., from CSV import)', 'None \u2014 coordinates unchanged'],
            ['.to_crs("EPSG:2193")', 'Transforms (reprojects) data from current CRS to target CRS',
             'When data has a CRS but you need it in a different CRS', 'Coordinates are recalculated'],
        ],
        col_widths=[3.5, 4, 4, 3.5]
    )
    add_para('Using set_crs() when you should use to_crs() will assign the wrong CRS without '
             'changing coordinates, silently placing features in the wrong location. Using to_crs() '
             'when there is no existing CRS will raise an error.')
    add_code('''# Correct workflow: import CSV, declare CRS, then reproject
gdf = gpd.GeoDataFrame(df, geometry=points)
gdf = gdf.set_crs("EPSG:4326")       # Data is in WGS84 lat/long
gdf = gdf.to_crs("EPSG:2193")        # Transform to NZTM2000 for analysis

# WRONG: setting CRS when you mean to reproject
gdf = gdf.set_crs("EPSG:2193")       # Does NOT transform; just relabels!''')
    page_break()


# ══════════════════════════════════════════════════════════════════════════
#  CHAPTER 5: SPATIAL RELATIONSHIPS & TOBLER'S LAW
# ══════════════════════════════════════════════════════════════════════════
def build_chapter_5():
    doc.add_heading('Chapter 5: Spatial Relationships and Tobler\'s Law', level=1)

    doc.add_heading('Spatial Thinking Frameworks', level=2)
    add_para(
        'Before examining specific spatial operations, it is useful to consider how we think about '
        'space itself. Three frameworks structure spatial reasoning in GIS:'
    )
    add_para(
        'Absolute space treats locations as fixed coordinates on a reference frame (latitude, '
        'longitude, elevation). A borehole is at NZTM E1570234, N5180456. This framework supports '
        'measurement, mapping, and georeferencing. It is the default mode for most GIS operations.'
    )
    add_para(
        'Relative space defines locations by their relationships to other locations: "the site is '
        '2.3 km from the nearest school" or "the pipe runs parallel to State Highway 1." This '
        'framework supports proximity analysis, accessibility modelling, and network routing.'
    )
    add_para(
        'Relational space considers locations as products of social, economic, or physical processes. '
        'A neighbourhood is "close" not because of physical distance but because of transport '
        'connectivity, social networks, or economic linkages. Two houses 500 m apart on opposite '
        'sides of a river with no bridge may be functionally farther apart than two houses 5 km '
        'apart along the same road.'
    )

    doc.add_heading('Tobler\'s First Law of Geography', level=2)
    add_para(
        'In 1970, Waldo Tobler articulated what has become known as the First Law of Geography: '
        '"Everything is related to everything else, but near things are more related than distant '
        'things." This simple statement is the foundation for much of spatial analysis. It is the '
        'reason that interpolation works (we can estimate the value at an unsampled location from '
        'nearby measurements), that geostatistics is useful (spatial autocorrelation is the norm, '
        'not the exception), and that spatial clustering is expected (disease outbreaks, property '
        'values, soil types, and earthquake damage all exhibit spatial dependence).'
    )
    add_para(
        'Spatial autocorrelation is the formal expression of Tobler\'s Law. It describes the '
        'degree to which values at nearby locations are similar (positive autocorrelation) or '
        'dissimilar (negative autocorrelation). Positive spatial autocorrelation is the norm in '
        'natural and engineered systems: soil properties change gradually across a site; house '
        'prices cluster by neighbourhood; earthquake shaking intensity decreases with distance '
        'from the fault. Moran\'s I is a common statistic for measuring spatial autocorrelation, '
        'ranging from -1 (perfect dispersion) through 0 (random) to +1 (perfect clustering).'
    )

    doc.add_heading('When Tobler\'s Law Breaks Down', level=2)
    add_para(
        'Tobler\'s Law is a useful assumption, not a physical law. It breaks down in several '
        'important situations that engineers must recognise:'
    )
    add_para(
        'Geological faults: Soil properties can change abruptly across a fault line. In '
        'Christchurch, liquefaction was severe in some streets but absent in adjacent streets '
        'where a buried channel of dense gravel interrupted the soft, saturated deposits. '
        'Interpolating soil properties across a fault or geological boundary can produce '
        'dangerously wrong estimates.'
    )
    add_para(
        'Administrative boundaries: Property values may change abruptly at a school zone boundary, '
        'a city limit, or a flood zone line \u2014 not because the physical environment changes '
        'but because human decisions create discontinuities.'
    )
    add_para(
        'Infrastructure networks: Two houses 200 m apart on either side of a motorway with no '
        'pedestrian crossing are physically close but functionally far apart. Network distance '
        '(the shortest path along the road network) may be 20 times the Euclidean distance.'
    )

    doc.add_heading('Spatial Relationship Types', level=2)
    add_para(
        'Four types of spatial relationships are fundamental to GIS analysis:'
    )
    add_table(
        ['Relationship', 'Definition', 'Engineering example', 'GIS operation'],
        [
            ['Proximity', 'How close features are to each other',
             'Buildings within 500 m of a fault trace', 'Buffer + spatial join'],
            ['Adjacency', 'Whether features share a boundary',
             'Land parcels sharing a common boundary', 'Touches predicate'],
            ['Containment', 'Whether one feature is entirely within another',
             'Buildings inside a flood zone polygon', 'Within predicate'],
            ['Connectivity', 'Whether features are linked through a network',
             'Pipe segments forming a connected stormwater system', 'Network analysis'],
        ],
        col_widths=[2.5, 4, 4.5, 3.5]
    )

    doc.add_heading('Topological Predicates', level=2)
    add_para(
        'Topological predicates are Boolean functions that test the spatial relationship between '
        'two geometries and return True or False. They are the building blocks of spatial queries '
        'and spatial joins. The six most commonly used predicates are:'
    )
    add_table(
        ['Predicate', 'Returns True when...', 'Example query'],
        [
            ['within', 'Geometry A is entirely inside Geometry B',
             '"Which boreholes are within the flood zone?"'],
            ['contains', 'Geometry A entirely contains Geometry B (inverse of within)',
             '"Which flood zones contain at least one school?"'],
            ['intersects', 'Geometries A and B share any space (overlap, touch, or contain)',
             '"Which pipes intersect the landslide area?"'],
            ['touches', 'Geometries share a boundary but no interior points',
             '"Which parcels touch the road reserve?"'],
            ['disjoint', 'Geometries share no points (inverse of intersects)',
             '"Which buildings are outside all hazard zones?"'],
            ['crosses', 'A line passes through a polygon or another line',
             '"Which roads cross the river?"'],
        ],
        col_widths=[2.5, 5, 7]
    )
    add_para(
        'These predicates are used in geopandas via gpd.sjoin() with the predicate parameter:'
    )
    add_code('''# Find buildings within the flood zone
at_risk = gpd.sjoin(buildings, flood_zone, predicate="within")

# Find pipes that intersect the landslide polygon
affected_pipes = gpd.sjoin(pipes, landslide, predicate="intersects")''')

    doc.add_heading('Distance Types', level=2)
    add_para(
        'Distance is not a single concept. Three distance measures are commonly used in spatial '
        'analysis, and the choice between them depends on the problem:'
    )
    add_para(
        'Euclidean distance is the straight-line ("as the crow flies") distance between two points. '
        'It is calculated as d = \u221a[(x\u2082-x\u2081)\u00b2 + (y\u2082-y\u2081)\u00b2] in '
        'projected coordinates. This is the default distance measure in most GIS operations.'
    )
    add_para(
        'Manhattan distance (or city-block distance) measures distance along orthogonal axes '
        'only: d = |x\u2082-x\u2081| + |y\u2082-y\u2081|. It approximates travel distance in '
        'a grid-pattern street network.'
    )
    add_para(
        'Network distance measures the shortest path along a network (road, pipe, river). This '
        'is the most realistic distance measure for questions involving human travel or utility '
        'flow but requires a network dataset and routing algorithms. Two houses 500 m apart by '
        'Euclidean distance may be 5 km apart by network distance if they are on opposite sides '
        'of a river with no nearby bridge. For emergency response planning, evacuation routing, '
        'and service area analysis, network distance is essential.'
    )
    page_break()


# ══════════════════════════════════════════════════════════════════════════
#  CHAPTER 6: VECTOR SPATIAL ANALYSIS
# ══════════════════════════════════════════════════════════════════════════
def build_chapter_6():
    doc.add_heading('Chapter 6: Vector Spatial Analysis', level=1)

    add_para(
        'Vector spatial analysis is the engine of applied GIS for civil engineering. It encompasses '
        'the operations that extract meaning from spatial data by querying, combining, and '
        'transforming vector datasets. This chapter covers the eight core operations, building '
        'from simple attribute queries to complex multi-layer spatial workflows.'
    )

    doc.add_heading('Attribute Queries and Filtering', level=2)
    add_para(
        'The simplest spatial analysis operation is non-spatial: filtering features based on their '
        'attribute values. In geopandas, this uses Pandas boolean indexing:'
    )
    add_code('''# Select residential buildings
residential = buildings[buildings["use_type"] == "Residential"]

# Compound query: residential buildings built before 1970
old_residential = buildings[
    (buildings["use_type"] == "Residential") & (buildings["year_built"] < 1970)
]''')
    add_para(
        'The result is a new GeoDataFrame containing only the features that match the condition. '
        'The geometry is preserved, enabling further spatial operations. Attribute queries are '
        'often the first step in a spatial analysis pipeline: select the relevant features before '
        'performing expensive spatial operations.'
    )

    doc.add_heading('Table Joins', level=2)
    add_para(
        'Table joins combine attributes from two datasets based on a shared key column, without '
        'considering geometry. This is identical to a database JOIN or Pandas .merge():'
    )
    add_code('''# Join valuation data to building footprints via shared building_id
buildings_valued = buildings.merge(valuations, on="building_id", how="left")''')
    add_para(
        'Table joins are essential for enriching spatial data with non-spatial attributes. For '
        'example, building footprints (with geometry) might be joined with a valuation table '
        '(with replacement cost, insurance status, age) to enable loss estimation after a hazard '
        'event. The join key must be present in both datasets and must uniquely identify records '
        'in at least one of the datasets to avoid unintended row duplication.'
    )

    doc.add_heading('Spatial Joins', level=2)
    add_para(
        'A spatial join is the quintessential GIS operation: it combines two datasets based on '
        'their spatial relationship rather than a shared key. "Which soil zone is each borehole '
        'in?" is a spatial join that attaches soil attributes to borehole points based on '
        'containment (the within predicate).'
    )
    add_code('''# Attach soil zone attributes to borehole points
boreholes_with_soil = gpd.sjoin(boreholes, soil_zones, predicate="within")

# Find buildings that intersect the flood zone
flooded_buildings = gpd.sjoin(buildings, flood_zone, predicate="intersects")''')
    add_para(
        'The predicate parameter controls the spatial relationship test. Common choices: '
        '"within" (point-in-polygon), "intersects" (any spatial overlap), "contains" (polygon '
        'contains point). The result includes attributes from both input datasets, enabling '
        'questions such as "What is the average soil bearing capacity for buildings in the '
        'liquefaction zone?"'
    )

    doc.add_heading('Overlay Operations', level=2)
    add_para(
        'Overlay operations create new geometries from the spatial intersection of two polygon '
        'layers. They are analogous to set operations in mathematics. The three primary overlay '
        'operations are:'
    )
    add_table(
        ['Operation', 'Output geometry', 'Output attributes', 'Analogy'],
        [
            ['Intersect', 'Only the area common to both layers', 'Attributes from both layers',
             'Set intersection (A \u2229 B)'],
            ['Union', 'All areas from both layers, split at every boundary',
             'Attributes from both where they overlap; partial elsewhere',
             'Set union (A \u222a B)'],
            ['Identity', 'The full extent of Layer A, split by Layer B boundaries',
             'Layer A attributes everywhere; Layer B attributes where they overlap',
             'A subdivided by B'],
        ],
        col_widths=[2, 4, 4.5, 4]
    )
    add_code('''# Intersect soil zones with flood hazard polygons
soil_flood = gpd.overlay(soil_zones, flood_zone, how="intersection")

# Union: combine land use and ownership polygons
combined = gpd.overlay(land_use, ownership, how="union")''')

    doc.add_heading('Buffer Analysis', level=2)
    add_para(
        'A buffer creates a polygon representing the area within a specified distance of a feature. '
        'Buffers are used for proximity analysis: identifying features within a setback distance, '
        'defining service areas, or delineating impact zones.'
    )
    add_code('''# Create 100 m buffer around all pipe segments
pipe_buffer = pipes.copy()
pipe_buffer["geometry"] = pipes.geometry.buffer(100)  # 100 m in CRS units

# Find buildings within the buffer (i.e., within 100 m of a pipe)
near_pipes = gpd.sjoin(buildings, pipe_buffer, predicate="within")''')
    add_para(
        'Critical: Buffer distances are in the units of the CRS. If the data is in NZTM2000 '
        '(metres), buffer(100) creates a 100-metre buffer. If the data is in WGS84 (degrees), '
        'buffer(100) creates a 100-degree buffer \u2014 which would cover more than a quarter '
        'of the Earth. Always reproject to a metric CRS before buffering.'
    )
    add_para(
        'Engineering applications of buffers include: utility corridor setbacks (30-50 m from '
        'major pipelines), blast zones around quarries (100-150 m), noise contours around '
        'highways (300-500 m at 70 dB), and riparian margins along waterways (typically 10-20 m '
        'for stormwater management).'
    )

    doc.add_heading('Spatial Aggregation (Dissolve)', level=2)
    add_para(
        'Dissolve merges adjacent polygons that share a common attribute value, creating larger '
        'polygons. It is the spatial equivalent of a GROUP BY in SQL. Optionally, attributes from '
        'the merged features can be aggregated (sum, mean, count, max, etc.).'
    )
    add_code('''# Dissolve meshblocks into suburbs, summing population
suburbs = meshblocks.dissolve(by="suburb_name", aggfunc={"population": "sum",
                                                          "area_m2": "sum"})''')

    doc.add_heading('Clipping', level=2)
    add_para(
        'Clipping cuts one layer to the boundary of another, retaining only the portions that '
        'fall within the clip polygon. It is conceptually similar to using a cookie cutter. '
        'Clipping is used to extract data for a specific study area:'
    )
    add_code('''# Clip all building footprints to the Christchurch city boundary
chch_buildings = gpd.clip(buildings, chch_boundary)''')

    doc.add_heading('Worked Pipeline: Infrastructure Exposure Assessment', level=2)
    add_para(
        'A typical engineering spatial analysis combines multiple operations in sequence. Consider '
        'the question: "Which stormwater pipes in poorly-drained soils are within 100 m of '
        'buildings in high-deprivation areas?"'
    )
    add_code('''# Step 1: Filter buildings in high-deprivation areas (attribute query)
deprived = buildings[buildings["deprivation_index"] >= 8]

# Step 2: Buffer high-deprivation buildings by 100 m
deprived_buffer = deprived.copy()
deprived_buffer["geometry"] = deprived.geometry.buffer(100)

# Step 3: Dissolve buffers into a single polygon (removes overlaps)
buffer_zone = deprived_buffer.dissolve()

# Step 4: Spatial join: pipes within the buffer zone
pipes_near = gpd.sjoin(pipes, buffer_zone, predicate="intersects")

# Step 5: Spatial join: pipes in poorly-drained soils
pipes_at_risk = gpd.sjoin(pipes_near, soil_zones[soil_zones["drainage"] == "poor"],
                           predicate="intersects")

# Step 6: Summary statistics
print(f"Total pipe length at risk: {pipes_at_risk.geometry.length.sum():.0f} m")
print(f"Number of segments: {len(pipes_at_risk)}")''')
    add_para(
        'This six-step pipeline demonstrates the power of chaining spatial operations. Each step '
        'reduces the dataset to focus on the question at hand. The result is a specific, '
        'quantitative answer to an engineering question that would be impossible to answer from '
        'spreadsheet data alone.'
    )
    page_break()


# ══════════════════════════════════════════════════════════════════════════
#  CHAPTER 7: CARTOGRAPHY ESSENTIALS
# ══════════════════════════════════════════════════════════════════════════
def build_chapter_7():
    doc.add_heading('Chapter 7: Cartography Essentials', level=1)

    add_para(
        'A map is a communication device. Its purpose is to convey spatial information to a reader '
        'clearly, accurately, and without ambiguity. Poor cartography can mislead \u2014 making '
        'sparsely populated rural areas appear more damaged than dense urban centres (the area-bias '
        'problem), or implying precision where none exists. For engineers, maps are professional '
        'products that appear in reports, consent applications, and public communications. '
        'Getting them right is not optional.'
    )

    doc.add_heading('Visual Variables', level=2)
    add_para(
        'Jacques Bertin\'s theory of visual variables (1967) identifies the graphic dimensions '
        'available to a cartographer. Each variable is suited to representing different types '
        'of data:'
    )
    add_table(
        ['Visual variable', 'Effective for', 'Example'],
        [
            ['Size', 'Quantitative data (ordered, ratio)', 'Circle size proportional to earthquake magnitude'],
            ['Colour hue', 'Categorical data (nominal)', 'Red = residential, blue = commercial, green = parks'],
            ['Colour value/saturation', 'Ordered data (sequential)', 'Light to dark blue for increasing rainfall'],
            ['Shape', 'Categorical data (nominal)', 'Triangle = school, circle = hospital, square = fire station'],
            ['Orientation', 'Directional data', 'Arrows showing wind or current direction'],
            ['Texture/pattern', 'Categorical data (area fills)', 'Cross-hatch = wetland, dots = sandy soil'],
        ],
        col_widths=[3, 4, 7.5]
    )

    doc.add_heading('Colour Theory for Maps', level=2)

    doc.add_heading('Sequential Palettes', level=3)
    add_para(
        'Used for data that progresses from low to high: light colours for low values, dark '
        'colours for high values. Examples: elevation (white to brown), population density (light '
        'yellow to dark red), rainfall (pale blue to navy). The "viridis" palette is recommended '
        'because it is perceptually uniform (equal steps in data produce equal steps in perceived '
        'colour) and readable by people with colour vision deficiencies.'
    )

    doc.add_heading('Diverging Palettes', level=3)
    add_para(
        'Used for data with a meaningful midpoint: one colour for values below the midpoint, '
        'a neutral colour at the midpoint, and a contrasting colour above. Examples: temperature '
        'anomaly (blue-white-red centred on 0\u00b0C), elevation change (red for subsidence, '
        'white for no change, blue for uplift).'
    )

    doc.add_heading('Colour Blindness', level=3)
    add_para(
        'Approximately 8% of males and 0.5% of females have some form of colour vision deficiency. '
        'The most common is deuteranopia (red-green colour blindness), which makes red and green '
        'hues indistinguishable. Cartographers must avoid relying solely on red-green distinctions. '
        'Safe combinations include blue-orange, blue-yellow, and purple-green. Tools such as '
        'ColorBrewer (colorbrewer2.org) provide palettes tested for colour-blind safety.'
    )

    doc.add_heading('Classification Methods', level=2)
    add_para(
        'When mapping continuous data using a choropleth, the data must be divided into discrete '
        'classes. The choice of classification method profoundly affects the visual message. Five '
        'methods are commonly used:'
    )
    add_table(
        ['Method', 'How it works', 'Best for', 'Caution'],
        [
            ['Natural Breaks (Jenks)', 'Minimises within-class variance; maximises between-class variance',
             'General-purpose; emphasises natural groupings in data',
             'Class breaks change if data changes; not comparable across datasets'],
            ['Quantile', 'Each class has the same number of features',
             'Ensuring visual balance; all classes equally represented',
             'Can place very different values in the same class; misleading for skewed data'],
            ['Equal Interval', 'Each class spans the same range of values',
             'Uniformly distributed data; comparing datasets with same scale',
             'Poorly suited to skewed data; some classes may be empty'],
            ['Standard Deviation', 'Class breaks at mean \u00b1 1\u03c3, \u00b1 2\u03c3, etc.',
             'Showing distribution relative to the mean; identifying outliers',
             'Assumes approximately normal distribution; misleading for multi-modal data'],
            ['Manual', 'Analyst defines class breaks based on domain knowledge',
             'Engineering thresholds (e.g., "safe", "caution", "danger")',
             'Subjective; must be justified and documented'],
        ],
        col_widths=[2.5, 4, 3.5, 4.5]
    )
    add_para(
        'Key insight: the same dataset classified with different methods produces visually '
        'different maps that tell different stories. A map using Natural Breaks may highlight '
        'spatial clusters; the same data with Equal Interval may make those clusters disappear. '
        'The classification method must be chosen deliberately and documented in the map metadata.'
    )

    doc.add_heading('The Area-Bias Problem in Choropleth Maps', level=2)
    add_para(
        'Choropleth maps colour polygons based on an attribute value. A critical problem arises '
        'when large polygons (rural areas) dominate the visual field while small polygons (dense '
        'urban areas) are barely visible. If damage severity is mapped at the suburb level, a '
        'large rural suburb with moderate damage will visually dominate a small, densely populated '
        'urban suburb with severe damage. The reader\'s eye is drawn to the large area, creating '
        'a misleading impression.'
    )
    add_para(
        'Mitigation strategies include: normalising data by area or population (map "damage per '
        'hectare" rather than "total damage"), using alternative map types (dot density, '
        'proportional symbols, or cartograms), or restricting the map extent to the area of '
        'interest to reduce the visual dominance of large peripheral polygons.'
    )

    doc.add_heading('Required Map Elements', level=2)
    add_para(
        'A professional engineering map must include six elements. Maps missing any of these '
        'elements are incomplete and should not appear in reports or consent applications.'
    )
    add_table(
        ['Element', 'Purpose', 'Best practice'],
        [
            ['Title', 'Tells the reader what the map shows', 'Descriptive, concise: "Flood Hazard Zones, '
             'Christchurch CBD, 1-in-100-year Event"'],
            ['Legend', 'Explains what colours, symbols, and patterns mean', 'Placed where it does not '
             'obscure map content; ordered logically'],
            ['Scale bar', 'Allows the reader to estimate distances', 'Graphical (not just "1:50,000"); '
             'placed at the bottom of the map'],
            ['North arrow', 'Orients the map', 'Simple design; unnecessary if north is clearly up'],
            ['Data source', 'Provides attribution and provenance', '"Data: LINZ (2024), CCC Flood '
             'Model v3.2 (2023)"'],
            ['CRS / projection note', 'Documents the coordinate system', '"Projection: NZTM2000 '
             '(EPSG:2193)"'],
        ],
        col_widths=[2.5, 3.5, 8.5]
    )
    page_break()


# ══════════════════════════════════════════════════════════════════════════
#  CHAPTER 8: RASTER ANALYSIS
# ══════════════════════════════════════════════════════════════════════════
def build_chapter_8():
    doc.add_heading('Chapter 8: Raster Analysis', level=1)

    add_para(
        'Raster analysis operates on gridded data \u2014 regular arrays of cells where each cell '
        'holds a numeric value. The most common engineering raster is the Digital Elevation Model '
        '(DEM), but the same principles apply to slope maps, rainfall grids, satellite imagery, '
        'land cover classifications, and any other continuously varying spatial phenomenon.'
    )

    doc.add_heading('Raster Properties', level=2)
    add_para(
        'Every raster dataset has five defining properties that must be understood before analysis:'
    )
    add_para(
        'Resolution determines the level of spatial detail. A 1 m LiDAR DEM resolves individual '
        'buildings and kerb lines; a 30 m SRTM DEM resolves major hills and valleys but not '
        'individual structures. The resolution must match the analytical question: a 30 m DEM '
        'is adequate for regional catchment delineation but wholly inadequate for site-specific '
        'foundation design.'
    )
    add_para(
        'Extent defines the geographic bounds of the grid (xmin, ymin, xmax, ymax). Operations '
        'on multiple rasters require compatible extents (or explicit handling of non-overlapping '
        'areas).'
    )
    add_para(
        'CRS locates the grid on Earth. All analysis requiring metric quantities (slope in degrees, '
        'area in m\u00b2) must use a projected CRS. DEMs in geographic CRS (degrees) produce '
        'meaningless slope values because the x and y cell sizes are in degrees while elevation '
        'is in metres.'
    )
    add_para(
        'Bands: A single-band raster stores one value per cell (e.g., elevation). A multi-band '
        'raster stores multiple values (e.g., a 4-band aerial image stores Red, Green, Blue, '
        'and Near-Infrared reflectance for each cell). Band arithmetic enables derived products '
        'such as NDVI (Normalized Difference Vegetation Index).'
    )
    add_para(
        'NoData: A sentinel value (commonly -9999 or NaN) indicating cells with no valid data. '
        'Ocean cells in a land-only DEM, cloud-masked pixels in satellite imagery, and areas '
        'outside the survey boundary are all NoData. NoData cells must be handled explicitly in '
        'analysis to avoid corrupting results.'
    )

    doc.add_heading('Map Algebra', level=2)
    add_para(
        'Map algebra, formalised by Dana Tomlin in 1990, provides a systematic framework for '
        'raster analysis. It classifies operations by the spatial scope of the input cells '
        'that contribute to each output cell. The four types are:'
    )

    doc.add_heading('Local Operations', level=3)
    add_para(
        'Local operations compute each output cell from the corresponding cell(s) in one or more '
        'input rasters. The output at cell (i,j) depends only on the input at cell (i,j). '
        'Examples include:'
    )
    add_para('\u2022 Reclassification: assign new values based on input ranges '
             '(e.g., elevation 0-5 m \u2192 "low", 5-50 m \u2192 "medium", >50 m \u2192 "high")')
    add_para('\u2022 Masking: set cells to NoData where a condition is not met '
             '(e.g., mask out all cells outside the study area)')
    add_para('\u2022 Arithmetic: add, subtract, multiply, or divide two rasters cell-by-cell '
             '(e.g., flood depth = water surface elevation - ground elevation)')
    add_code('''import numpy as np

# Reclassify: slope categories
slope_class = np.where(slope < 5, 1,           # Flat
              np.where(slope < 15, 2,           # Moderate
              np.where(slope < 25, 3, 4)))      # Steep, Very steep

# Mask: keep only cells inside study area
dem_masked = np.where(study_area_mask == 1, dem, np.nan)

# Arithmetic: flood depth
flood_depth = water_surface - dem
flood_depth[flood_depth < 0] = 0  # No negative depths''')

    doc.add_heading('Focal Operations', level=3)
    add_para(
        'Focal (neighbourhood) operations compute each output cell from a window of surrounding '
        'cells in the input raster. The window is typically a 3\u00d73 or 5\u00d75 grid centred '
        'on the target cell. The three most important focal operations for engineers are:'
    )
    add_para(
        'Slope measures the maximum rate of change of elevation between a cell and its neighbours. '
        'It is expressed in degrees (0\u00b0 = flat, 90\u00b0 = vertical) or percent rise. Slope '
        'is computed from the partial derivatives of elevation in the x and y directions using a '
        '3\u00d73 window. In engineering, slope maps identify areas that are too steep for '
        'construction (typically >25\u00b0 for most building types), areas prone to landslides, '
        'and terrain that affects water flow.'
    )
    add_para(
        'Aspect measures the compass direction that the steepest slope faces (0-360\u00b0, where '
        '0\u00b0 = north, 90\u00b0 = east, 180\u00b0 = south, 270\u00b0 = west). Aspect affects '
        'solar exposure (south-facing slopes in the Southern Hemisphere receive less direct '
        'sunlight), snow melt patterns, and vegetation distribution.'
    )
    add_para(
        'Hillshade simulates the illumination of a terrain surface by a light source at a '
        'specified azimuth (compass direction) and altitude (elevation angle). The conventional '
        'setting for NZ is 315\u00b0 azimuth (northwest) and 45\u00b0 altitude. Hillshade is '
        'primarily a visualisation tool \u2014 it makes terrain features (ridges, valleys, scarps) '
        'visually prominent and is commonly used as a background layer beneath semi-transparent '
        'thematic data.'
    )

    doc.add_heading('Zonal Operations', level=3)
    add_para(
        'Zonal operations compute a statistic for all raster cells that fall within each zone '
        'defined by a polygon layer. Typical statistics include mean, max, min, standard deviation, '
        'and sum. Engineering applications include:'
    )
    add_para('\u2022 Mean elevation per catchment (for hydrological modelling)')
    add_para('\u2022 Maximum slope per building site (for foundation design assessment)')
    add_para('\u2022 Mean shaking intensity per suburb (for earthquake loss estimation)')
    add_para('\u2022 Total rainfall per catchment (for runoff volume calculation)')
    add_code('''# Zonal statistics: mean elevation per catchment
from rasterstats import zonal_stats
stats = zonal_stats(catchments, "dem.tif", stats=["mean", "max", "min", "std"])''')

    doc.add_heading('Global Operations', level=3)
    add_para(
        'Global operations compute each output cell from the entire input raster. The most common '
        'are distance surfaces (Euclidean distance from each cell to the nearest feature of '
        'interest) and cost surfaces (accumulated cost of travel from a source, considering '
        'friction factors such as slope, land cover, or road quality). Cost surfaces are used '
        'for optimal path planning, accessibility analysis, and habitat connectivity modelling.'
    )

    doc.add_heading('DEM Preprocessing: Sink Filling', level=2)
    add_para(
        'A DEM sink is a cell (or group of cells) that is lower than all its neighbours, creating '
        'a local depression with no downhill outlet. Some sinks are real features (lakes, quarries), '
        'but most are artefacts of the DEM creation process (interpolation errors, rounding). Sinks '
        'must be filled before hydrological analysis because they trap flow and prevent correct '
        'flow direction and accumulation calculations. Sink filling raises the elevation of sink '
        'cells to the level of their lowest outlet, creating a "depressionless" DEM. In QGIS, '
        'this is performed using the SAGA "Fill Sinks" tool; in Python, the pysheds or whitebox '
        'libraries provide sink-filling algorithms.'
    )
    page_break()


# ══════════════════════════════════════════════════════════════════════════
#  CHAPTER 9: HYDROLOGICAL ANALYSIS
# ══════════════════════════════════════════════════════════════════════════
def build_chapter_9():
    doc.add_heading('Chapter 9: Hydrological Analysis and Catchment Delineation', level=1)

    add_para(
        'Hydrological analysis uses raster DEMs to model water flow across terrain. It is one of '
        'the most practically important applications of GIS for civil engineers, supporting flood '
        'risk assessment, stormwater design, water supply planning, and erosion modelling. The '
        'workflow proceeds from DEM preprocessing through flow direction and accumulation to '
        'catchment delineation.'
    )

    doc.add_heading('The DEM-Based Hydrology Workflow', level=2)
    add_para('The standard workflow follows six sequential steps:')
    add_para('1. Obtain a DEM of appropriate resolution for the application.')
    add_para('2. Fill sinks to remove spurious depressions (Chapter 8).')
    add_para('3. Calculate flow direction: which way does water flow from each cell?')
    add_para('4. Calculate flow accumulation: how many cells drain through each cell?')
    add_para('5. Extract stream networks by applying a threshold to flow accumulation.')
    add_para('6. Delineate catchment boundaries by tracing the drainage area upstream of pour points.')

    doc.add_heading('Flow Direction: The D8 Algorithm', level=2)
    add_para(
        'The D8 (Deterministic Eight-Node) algorithm is the simplest and most widely used method '
        'for determining flow direction from a DEM. For each cell, it examines the eight '
        'surrounding neighbours, calculates the slope to each (elevation difference divided by '
        'distance, using \u221a2 for diagonal neighbours), and assigns the flow direction to the '
        'neighbour with the steepest downhill slope.'
    )
    add_para(
        'The flow direction is encoded as a power of 2 corresponding to one of the eight compass '
        'directions:'
    )
    add_table(
        ['Direction', 'Code', 'Direction', 'Code'],
        [
            ['East', '1', 'West', '16'],
            ['Southeast', '2', 'Northwest', '32'],
            ['South', '4', 'North', '64'],
            ['Southwest', '8', 'Northeast', '128'],
        ],
        col_widths=[3, 2, 3, 2]
    )
    add_para(
        'D8 is a simplification \u2014 in reality, water does not flow in only eight directions, '
        'and flat areas create ambiguities. More sophisticated algorithms (D-infinity, Multiple '
        'Flow Direction) allow flow to be distributed proportionally to multiple downhill '
        'neighbours, producing more realistic flow patterns. However, D8 remains the standard '
        'for engineering applications because it produces unambiguous, single-path flow networks '
        'that are easy to trace and delineate catchments from.'
    )

    doc.add_heading('Flow Accumulation', level=2)
    add_para(
        'Flow accumulation counts the number of upstream cells that drain through each cell. '
        'Starting from cells with no upstream contributors (ridgelines, drainage divides), the '
        'algorithm traces flow downstream, incrementing the accumulation count at each step. '
        'Cells on ridgelines have accumulation = 0; cells in valley bottoms have accumulation '
        'values of thousands or millions, depending on the DEM extent and resolution.'
    )
    add_para(
        'Stream network extraction applies a threshold to the flow accumulation grid: cells '
        'with accumulation above the threshold are classified as "stream" cells. The threshold '
        'is an analyst\'s choice and significantly affects the result:'
    )
    add_para('\u2022 Low threshold (e.g., 100 cells): dense stream network, including ephemeral '
             'gullies and minor tributaries')
    add_para('\u2022 High threshold (e.g., 10,000 cells): sparse network, showing only major '
             'channels and rivers')
    add_para(
        'The appropriate threshold depends on the application. For flood modelling, a moderate '
        'threshold that captures the main channel and major tributaries is typically sufficient. '
        'For erosion modelling, a lower threshold that includes headwater channels may be needed. '
        'In all cases, the extracted network should be validated against known stream locations '
        '(e.g., from LINZ topographic data or field observation).'
    )

    doc.add_heading('Catchment Delineation', level=2)
    add_para(
        'A catchment (or watershed) is the area of land that drains to a specific point (the pour '
        'point or outlet). Catchment delineation traces upstream from the pour point, following '
        'the flow direction grid in reverse, and marks all cells that eventually drain to that '
        'point. The boundary of the catchment is the drainage divide \u2014 the ridgeline that '
        'separates water flowing to this outlet from water flowing to adjacent outlets.'
    )
    add_para(
        'In engineering practice, catchments are delineated for: sizing stormwater infrastructure '
        '(pipe capacity depends on catchment area and imperviousness), flood risk assessment '
        '(larger catchments generate larger floods), water supply planning (catchment area and '
        'rainfall determine available yield), and erosion and sediment control (critical during '
        'construction).'
    )

    doc.add_heading('Land Cover and Imperviousness', level=2)
    add_para(
        'The hydrological response of a catchment depends heavily on land cover. Impervious '
        'surfaces (roofs, roads, carparks) prevent infiltration and generate rapid surface runoff. '
        'Pervious surfaces (grass, forest, bare soil) absorb rainfall, reducing and delaying runoff. '
        'Urbanisation transforms natural catchments by increasing the proportion of impervious '
        'area, which increases peak flow rates, total runoff volume, and flood frequency.'
    )
    add_para(
        'In GIS, imperviousness is typically mapped from aerial imagery classification or land '
        'use databases. Each land cover class is assigned a runoff coefficient (C) representing '
        'the fraction of rainfall that becomes runoff:'
    )
    add_table(
        ['Land cover', 'Typical runoff coefficient (C)', 'Description'],
        [
            ['Impervious (roofs, roads)', '0.85 \u2013 0.95', 'Almost all rainfall becomes runoff'],
            ['Compacted gravel', '0.60 \u2013 0.80', 'Moderate infiltration'],
            ['Lawn/grass', '0.20 \u2013 0.40', 'Significant infiltration; depends on soil type'],
            ['Forest/bush', '0.05 \u2013 0.20', 'High infiltration; interception by canopy'],
            ['Open water', '1.00', 'All rainfall on water surfaces contributes to flow'],
        ],
        col_widths=[4, 4, 6.5]
    )

    doc.add_heading('The Water Balance Equation', level=2)
    add_para(
        'The fundamental water balance equation relates the components of the hydrological cycle:'
    )
    add_para('P = Q + E + \u0394S', bold=True)
    add_para(
        'Where P = precipitation (rainfall + snow), Q = runoff (surface + subsurface flow to '
        'streams), E = evapotranspiration (evaporation from surfaces + transpiration by plants), '
        'and \u0394S = change in storage (soil moisture, groundwater, snow pack). Over a full year '
        'in a steady-state catchment, \u0394S \u2248 0, giving P \u2248 Q + E.'
    )

    doc.add_heading('Worked Example: Canterbury Plains Catchment', level=3)
    add_para(
        'Consider a 50 km\u00b2 catchment on the Canterbury Plains with annual rainfall of '
        '750 mm. Measured streamflow at the outlet gives an annual runoff of 200 mm. '
        'Evapotranspiration = P - Q = 750 - 200 = 550 mm/year. This is consistent with a '
        'catchment that is roughly 60% pasture (high ET) and 40% dryland cropping. If the '
        'catchment were urbanised (increasing impervious area from ~5% to ~40%), we would expect '
        'runoff to increase substantially (perhaps to 400 mm/year) and ET to decrease accordingly, '
        'with major implications for downstream flooding and stormwater infrastructure capacity.'
    )

    doc.add_heading('NZ Context', level=2)
    add_para(
        'Canterbury presents a range of hydrological challenges. The Port Hills catchments drain '
        'steeply from volcanic terrain into the urban area of Christchurch, generating rapid '
        'runoff during intense rainfall events. The Canterbury Plains are underlain by highly '
        'permeable gravel aquifers that are recharged by alpine rivers (Waimakariri, Rakaia, '
        'Rangitata) and direct rainfall infiltration. Groundwater levels, river flows, and '
        'surface water quality are all spatially variable and require GIS-based analysis for '
        'effective management. NIWA provides national rainfall and river flow data; Environment '
        'Canterbury maintains regional hydrological models and flood hazard maps.'
    )
    page_break()


# ══════════════════════════════════════════════════════════════════════════
#  CHAPTER 10: RISK ASSESSMENT & MCE
# ══════════════════════════════════════════════════════════════════════════
def build_chapter_10():
    doc.add_heading('Chapter 10: Risk Assessment and Multi-Criteria Evaluation', level=1)

    doc.add_heading('The Risk Framework', level=2)
    add_para(
        'Risk assessment in a spatial context integrates three fundamental components:'
    )
    add_para('Risk = Hazard \u00d7 Exposure \u00d7 Vulnerability', bold=True)
    add_para(
        'Hazard is the probability and intensity of a threatening event (earthquake shaking, '
        'flooding, landslide, tsunami). Exposure is the inventory of assets (people, buildings, '
        'infrastructure) in the hazard zone. Vulnerability is the susceptibility of those assets '
        'to damage given a specific hazard intensity. Risk is the expected consequence \u2014 '
        'typically expressed as expected annual loss (dollars), expected casualties, or expected '
        'service disruption.'
    )
    add_para(
        'Each component is inherently spatial: hazards vary across space (shaking intensity '
        'decreases with distance from the fault; flood depth varies with elevation); exposure '
        'varies with land use and population density; vulnerability varies with building type, '
        'age, construction standard, and social factors. GIS is the natural platform for '
        'integrating these components.'
    )

    doc.add_heading('Mapping Hazards', level=2)
    add_para(
        'Hazard maps represent the spatial distribution of hazard intensity for a given scenario '
        'or probability level. Common hazard maps include:'
    )
    add_para('\u2022 Seismic shaking maps (Peak Ground Acceleration or Modified Mercalli Intensity '
             'for a scenario earthquake or a return period)')
    add_para('\u2022 Flood inundation maps (depth and extent for 1-in-50, 1-in-100, or 1-in-500 '
             'year events)')
    add_para('\u2022 Tsunami inundation maps (run-up height and extent for near-source and '
             'far-source scenarios)')
    add_para('\u2022 Landslide susceptibility maps (probability of slope failure given geology, '
             'slope, rainfall, and land cover)')
    add_para(
        'Hazard maps are typically produced by specialist modellers (seismologists, hydrologists, '
        'tsunami scientists) and consumed by engineers and planners via GIS. The engineer\'s '
        'role is to understand the limitations of the hazard model (resolution, assumptions, '
        'scenario dependence) and to integrate the hazard map with exposure and vulnerability '
        'data.'
    )

    doc.add_heading('Quantifying Exposure', level=2)
    add_para(
        'Exposure inventories catalogue the assets at risk within a hazard zone. For building '
        'exposure, the minimum data requirements are: location (point or polygon geometry), '
        'building use (residential, commercial, industrial, critical facility), construction '
        'type (timber frame, unreinforced masonry, reinforced concrete), replacement value, '
        'and occupancy (number of people, time of day). In NZ, building exposure data can be '
        'assembled from LINZ cadastral parcels, council building consent records, and rating '
        'valuations.'
    )
    add_para(
        'Infrastructure exposure includes: road and rail networks (from LINZ or NZTA), '
        'water supply and wastewater networks (from council asset management systems), '
        'electricity transmission and distribution (from Transpower and local lines companies), '
        'and telecommunications infrastructure. Network exposure is particularly important '
        'because damage to a single critical node (a bridge, a pump station, a substation) '
        'can cascade through the network, affecting areas far from the direct hazard zone.'
    )

    doc.add_heading('Vulnerability Assessment', level=2)
    add_para(
        'Vulnerability describes the expected damage ratio (0 = no damage, 1 = total destruction) '
        'for a given asset type at a given hazard intensity. Vulnerability functions (also called '
        'fragility curves or damage functions) relate hazard intensity to damage ratio. For '
        'example, an unreinforced masonry building might have a damage ratio of 0.1 at MMI VI '
        '(light damage), 0.4 at MMI VII (moderate damage), and 0.9 at MMI IX (heavy damage to '
        'collapse).'
    )
    add_para(
        'Social vulnerability adds a human dimension: not all people are equally capable of '
        'preparing for, responding to, and recovering from a hazard event. Factors that increase '
        'social vulnerability include: age (elderly and very young), income (limited resources for '
        'preparation and recovery), housing tenure (renters have less control over building '
        'resilience), language (non-English speakers may not receive warnings), disability, and '
        'social isolation. In NZ, the NZ Deprivation Index (NZDep) is a commonly used proxy for '
        'social vulnerability, combining nine census variables related to income, employment, '
        'education, housing, and access to transport and communications.'
    )

    doc.add_heading('Multi-Criteria Evaluation (MCE)', level=2)
    add_para(
        'Multi-Criteria Evaluation is a decision-support method for problems that involve '
        'multiple, potentially conflicting criteria. In spatial analysis, MCE is used for site '
        'suitability assessment, resource allocation, and risk prioritisation. The general '
        'workflow is:'
    )
    add_para('1. Identify criteria (e.g., slope, soil type, distance to roads, flood risk).')
    add_para('2. Normalise each criterion to a common scale (typically 0-1) so that criteria '
             'measured in different units can be combined.')
    add_para('3. Assign weights to each criterion reflecting its relative importance.')
    add_para('4. Compute the weighted sum: Score = w\u2081C\u2081 + w\u2082C\u2082 + ... + w\u2099C\u2099, '
             'where weights sum to 1.')
    add_para('5. Rank locations by their composite score.')
    add_para('6. Test sensitivity: vary weights systematically and observe how rankings change.')

    doc.add_heading('Worked Example: Site Suitability for a New Fire Station', level=3)
    add_para(
        'Suppose Christchurch City Council needs to select a site for a new fire station. '
        'Three candidate sites (A, B, C) are evaluated against three criteria:'
    )
    add_table(
        ['Criterion', 'Weight', 'Site A (score)', 'Site B (score)', 'Site C (score)'],
        [
            ['Response time (network distance to population centre)', '0.50', '0.9', '0.6', '0.7'],
            ['Land cost (normalised, lower is better)', '0.30', '0.4', '0.8', '0.6'],
            ['Flood risk (normalised, lower is better)', '0.20', '0.7', '0.5', '0.9'],
        ],
        col_widths=[5, 2, 2.5, 2.5, 2.5]
    )
    add_para(
        'Composite scores: Site A = 0.50(0.9) + 0.30(0.4) + 0.20(0.7) = 0.71; '
        'Site B = 0.50(0.6) + 0.30(0.8) + 0.20(0.5) = 0.64; '
        'Site C = 0.50(0.7) + 0.30(0.6) + 0.20(0.9) = 0.71.'
    )
    add_para(
        'Sites A and C tie at 0.71, but for different reasons: A excels on response time while '
        'C excels on flood resilience. The decision then depends on which criterion the council '
        'values more highly \u2014 which is a policy question, not a technical one. This is why '
        'sensitivity analysis is essential: if we increase the flood risk weight from 0.20 to 0.35 '
        '(and reduce response time to 0.35), Site C pulls ahead at 0.70 vs. Site A at 0.60. '
        'Conversely, increasing the response time weight makes Site A the clear winner.'
    )

    doc.add_heading('Case Study: Lyttelton Port Tsunami Risk', level=2)
    add_para(
        'Lyttelton Port, on the shore of Lyttelton Harbour in the Banks Peninsula volcanic '
        'complex, is Canterbury\'s primary shipping port. A tsunami generated by a large '
        'earthquake on the Alpine Fault or a submarine landslide in the harbour could inundate '
        'the port area. A spatial risk assessment requires:'
    )
    add_para('\u2022 Hazard: tsunami inundation modelling (run-up height and extent for multiple '
             'scenarios, from GNS Science)')
    add_para('\u2022 Exposure: wharf structures, container storage areas, fuel tank farm, rail '
             'infrastructure, port buildings, and worker population (from Lyttelton Port Company)')
    add_para('\u2022 Vulnerability: structural vulnerability of each asset type to wave loading '
             'and inundation depth (from engineering assessment)')
    add_para(
        'GIS integrates these components by overlaying the tsunami inundation polygon with the '
        'asset inventory, applying damage functions to estimate expected damage, and producing '
        'both spatial maps (showing where damage concentrates) and summary tables (total expected '
        'loss by asset type and scenario). The result informs both emergency planning (evacuation '
        'routes, assembly areas) and long-term resilience investment (raising critical '
        'infrastructure, relocating fuel storage).'
    )
    page_break()


# ══════════════════════════════════════════════════════════════════════════
#  CHAPTER 11: SURVEYING TO GIS
# ══════════════════════════════════════════════════════════════════════════
def build_chapter_11():
    doc.add_heading('Chapter 11: Surveying to GIS', level=1)

    add_para(
        'This chapter covers the complete pipeline from field survey observations to GIS-ready '
        'spatial data. For civil engineers, this is a critical workflow: survey data is the primary '
        'source of high-accuracy spatial information for design, construction, and as-built '
        'documentation. The ability to import, validate, and integrate survey data into a GIS '
        'environment is an essential professional skill.'
    )

    doc.add_heading('The Field-to-File Pipeline', level=2)
    add_para(
        'Survey data flows through a well-defined pipeline: (1) field observation using total '
        'station, GNSS, or level; (2) data download from the instrument to a file (typically CSV, '
        'raw instrument format, or RINEX for GNSS); (3) post-processing (coordinate computation, '
        'datum transformation, quality assessment); (4) import into GIS (creation of point '
        'geometries with attributes); (5) CRS assignment; (6) quality checking (outlier detection, '
        'comparison with existing data); and (7) export to a spatial data format (GeoPackage) for '
        'use in analysis and design.'
    )

    doc.add_heading('Total Station Surveys', level=2)
    add_para(
        'A total station is an electronic instrument that measures horizontal angles, vertical '
        'angles, and slope distances to a target (typically a prism mounted on a pole). From '
        'these observations, the instrument computes three-dimensional coordinates (Easting, '
        'Northing, Height) relative to a known setup point and backsight direction.'
    )
    add_para(
        'Total station data is typically exported as a CSV file with columns such as:'
    )
    add_table(
        ['Column', 'Description', 'Example value'],
        [
            ['Point_ID', 'Unique identifier for each surveyed point', 'TS-001'],
            ['Easting', 'East coordinate in the survey CRS (usually NZTM2000)', '1571042.583'],
            ['Northing', 'North coordinate in the survey CRS', '5181234.901'],
            ['Height', 'Elevation relative to a datum (NZVD2016 or local benchmark)', '12.347'],
            ['Code', 'Feature code describing the point type', 'BDY (boundary), INV (invert), '
             'GL (ground level)'],
            ['Description', 'Free-text notes', 'SW MH invert, 300mm pipe'],
        ],
        col_widths=[2.5, 5, 7]
    )
    add_para(
        'Typical positional accuracy of a total station survey is \u00b13-5 mm horizontally and '
        '\u00b15-10 mm vertically, depending on distance, atmospheric conditions, and instrument '
        'quality. This far exceeds the accuracy of most GIS datasets and is appropriate for '
        'engineering design and construction setout.'
    )

    doc.add_heading('GNSS/RTK Surveying', level=2)
    add_para(
        'Global Navigation Satellite System (GNSS) surveying uses signals from GPS, GLONASS, '
        'Galileo, and BeiDou satellites to determine position. Real-Time Kinematic (RTK) mode '
        'achieves centimetre-level accuracy by using a base station (or network of base stations) '
        'to compute real-time corrections for the rover receiver.'
    )
    add_para(
        'In New Zealand, LINZ operates PositioNZ, a network of continuously operating GNSS '
        'reference stations that supports RTK and post-processing corrections. RTK accuracy '
        'is typically \u00b110-20 mm horizontal and \u00b120-30 mm vertical. This is sufficient '
        'for most engineering survey tasks (topographic surveys, boundary surveys, construction '
        'setout) but not for precise levelling or deformation monitoring, which require total '
        'station or precise GNSS techniques.'
    )
    add_para(
        'GNSS coordinates are inherently in a global reference frame (ITRF/WGS84). For NZ '
        'engineering work, they must be transformed to NZGD2000 and projected to NZTM2000. The '
        'transformation includes both a datum shift (aligning the reference frame) and a '
        'deformation model adjustment (accounting for tectonic motion and earthquake-induced '
        'displacements). LINZ provides the NZ Deformation Model for this purpose.'
    )

    doc.add_heading('Importing Survey Data into Python', level=2)
    add_para(
        'The standard workflow for importing survey CSV data into a GeoDataFrame is:'
    )
    add_code('''import pandas as pd
import geopandas as gpd
from shapely.geometry import Point

# Step 1: Read the CSV
survey = pd.read_csv("field_survey_2026.csv")
print(survey.head())
print(f"Total points: {len(survey)}")

# Step 2: Create Point geometries from Easting/Northing columns
geometry = [Point(e, n) for e, n in zip(survey["Easting"], survey["Northing"])]

# Step 3: Build GeoDataFrame and assign CRS
gdf = gpd.GeoDataFrame(survey, geometry=geometry)
gdf = gdf.set_crs("EPSG:2193")  # NZTM2000 — the data is ALREADY in this CRS

# Step 4: Verify
print(f"CRS: {gdf.crs}")
print(f"Bounds: {gdf.total_bounds}")
gdf.plot(column="Code", legend=True)''')

    doc.add_heading('Quality Checking', level=2)
    add_para(
        'Survey data must be quality-checked before use in GIS analysis or engineering design. '
        'Common quality checks include:'
    )
    add_para(
        'Coordinate range validation: Do all Easting values fall within the expected NZTM2000 '
        'range for the survey area? Canterbury Eastings are approximately 1,540,000-1,600,000 m; '
        'Northings approximately 5,160,000-5,200,000 m. Values outside this range indicate data '
        'entry errors, wrong CRS, or corrupted records.'
    )
    add_para(
        'Height reasonableness: For Christchurch flat, heights should be approximately 0-20 m '
        '(NZVD2016). Values significantly outside this range suggest datum confusion (e.g., '
        'CDD heights mixed with NZVD2016), antenna height errors, or incorrect geoid model '
        'application.'
    )
    add_para(
        'Duplicate detection: Points with identical or near-identical coordinates may indicate '
        're-observations (which should be averaged) or data duplication errors (which should be '
        'removed).'
    )
    add_para(
        'Spatial outlier detection: Points that are far from the main cluster of observations '
        'may indicate errors. A simple check is to compute the distance of each point from the '
        'centroid and flag points more than a specified number of standard deviations away.'
    )
    add_code('''# Basic quality checks
print(f"Easting range: {gdf.geometry.x.min():.1f} to {gdf.geometry.x.max():.1f}")
print(f"Northing range: {gdf.geometry.y.min():.1f} to {gdf.geometry.y.max():.1f}")
print(f"Height range: {gdf['Height'].min():.2f} to {gdf['Height'].max():.2f}")

# Flag potential outliers (points > 3 std devs from centroid)
centroid = gdf.geometry.unary_union.centroid
gdf["dist_to_centroid"] = gdf.geometry.distance(centroid)
threshold = gdf["dist_to_centroid"].mean() + 3 * gdf["dist_to_centroid"].std()
outliers = gdf[gdf["dist_to_centroid"] > threshold]
print(f"Potential spatial outliers: {len(outliers)}")''')

    doc.add_heading('Export to GeoPackage', level=2)
    add_para(
        'After quality checking, the survey data should be exported to GeoPackage for long-term '
        'storage and sharing:'
    )
    add_code('''# Export to GeoPackage
gdf.to_file("survey_2026.gpkg", layer="total_station_points", driver="GPKG")

# Verify by reading back
check = gpd.read_file("survey_2026.gpkg", layer="total_station_points")
print(f"Saved {len(check)} points with CRS {check.crs}")''')

    doc.add_heading('Overlay with LINZ Cadastral Data', level=2)
    add_para(
        'A common task is to overlay survey points with official LINZ cadastral parcels to verify '
        'that surveyed boundary points align with the registered parcel boundaries. Discrepancies '
        'may indicate: survey errors, unregistered subdivisions, datum inconsistencies (particularly '
        'between old NZGD1949 surveys and modern NZGD2000 data), or legitimate boundary disputes. '
        'This overlay is performed using standard spatial join and distance calculations in '
        'geopandas, and the results are typically presented as a map showing survey points coloured '
        'by their distance to the nearest cadastral boundary.'
    )
    page_break()


# ══════════════════════════════════════════════════════════════════════════
#  CHAPTER 12: FUTURE OF GIS & STATISTICS BRIDGE
# ══════════════════════════════════════════════════════════════════════════
def build_chapter_12():
    doc.add_heading('Chapter 12: Future of GIS and the GIS\u2013Statistics Bridge', level=1)

    doc.add_heading('Python-Centric Reproducible Workflows', level=2)
    add_para(
        'The future of GIS in engineering is code-based, reproducible, and integrated with the '
        'broader data science ecosystem. The traditional model \u2014 an analyst clicking through '
        'a sequence of GUI operations in desktop GIS, producing a result that cannot be audited '
        'or reproduced \u2014 is being replaced by scripted workflows in Python (or R) that are '
        'version-controlled, testable, and shareable.'
    )
    add_para(
        'This shift matters for engineers because: (1) engineering analyses must be auditable '
        '(a reviewer must be able to verify how a result was obtained); (2) analyses are often '
        'iterative (requirements change, data is updated, scenarios are added); (3) engineering '
        'firms need to maintain institutional knowledge (a script outlives the individual who '
        'wrote it); and (4) Python connects GIS to the broader ecosystem of machine learning, '
        'statistics, optimisation, and web development.'
    )

    doc.add_heading('Remote Sensing', level=2)
    add_para(
        'Remote sensing acquires information about Earth\'s surface without physical contact, '
        'using sensors mounted on satellites, aircraft, or drones. Two broad categories exist:'
    )

    doc.add_heading('Passive Remote Sensing', level=3)
    add_para(
        'Passive sensors detect reflected sunlight or emitted thermal radiation. The most common '
        'passive sensors are optical and multispectral imagers. Examples include:'
    )
    add_para('\u2022 Sentinel-2 (ESA): 10 m resolution, 13 spectral bands, free global coverage '
             'every 5 days. Widely used for land cover classification, vegetation health (NDVI), '
             'and change detection.')
    add_para('\u2022 Landsat (NASA/USGS): 30 m resolution, continuous archive since 1972. '
             'Essential for long-term change analysis.')
    add_para('\u2022 High-resolution commercial imagery (Maxar, Planet): sub-metre resolution for '
             'detailed urban mapping, construction monitoring, and disaster assessment.')

    doc.add_heading('Active Remote Sensing', level=3)
    add_para(
        'Active sensors emit their own energy and measure the return signal. This allows data '
        'collection independent of sunlight and through cloud cover. Key technologies include:'
    )
    add_para(
        'LiDAR (Light Detection and Ranging): emits laser pulses and measures the return time to '
        'create dense 3D point clouds. Airborne LiDAR produces DEMs with 0.5-1 m resolution and '
        '\u00b10.1-0.3 m vertical accuracy. LINZ has commissioned LiDAR coverage of most of NZ\'s '
        'urban and peri-urban areas. LiDAR is the gold standard for high-resolution terrain data '
        'and is increasingly used for flood modelling, coastal erosion monitoring, and vegetation '
        'structure analysis.'
    )
    add_para(
        'SAR (Synthetic Aperture Radar): emits microwave pulses and measures backscatter. SAR '
        'penetrates clouds and works day/night. InSAR (Interferometric SAR) measures millimetre-'
        'scale ground deformation over time, making it invaluable for monitoring land subsidence, '
        'volcanic deformation, and fault creep. Sentinel-1 (ESA) provides free global SAR coverage.'
    )

    doc.add_heading('The Four Resolutions', level=2)
    add_para(
        'Remote sensing data is characterised by four types of resolution:'
    )
    add_table(
        ['Resolution type', 'Definition', 'Trade-off'],
        [
            ['Spatial', 'Ground size of each pixel (e.g., 10 m, 1 m)',
             'Higher spatial resolution = more detail but smaller coverage and larger file size'],
            ['Spectral', 'Number and width of wavelength bands recorded',
             'More bands = more information about surface properties but more complex analysis'],
            ['Temporal', 'How often the sensor revisits the same location',
             'More frequent = better for change detection but usually lower spatial resolution'],
            ['Radiometric', 'Sensitivity of the sensor (bit depth of recorded values)',
             'Higher bit depth = more subtle differences detected but larger data volume'],
        ],
        col_widths=[2.5, 5, 7]
    )

    doc.add_heading('GeoAI: Promise, Pitfalls, and Obligations', level=2)
    add_para(
        'The intersection of artificial intelligence and geospatial analysis (GeoAI) is rapidly '
        'evolving. Machine learning models can classify satellite imagery (identifying land cover '
        'types, detecting buildings, mapping flood extent), predict spatial patterns (property '
        'values, air quality, disease risk), and automate feature extraction (road networks from '
        'imagery, building footprints from LiDAR point clouds).'
    )
    add_para(
        'However, GeoAI carries significant risks that engineers must understand:'
    )
    add_para(
        'Misclassification with confidence: ML models can confidently misclassify features, '
        'especially in contexts they were not trained on. A model trained on European cities may '
        'misclassify NZ\'s distinctive housing stock. Bright roofs may be classified as water; '
        'irrigated fields as lakes. The model provides no uncertainty estimate, creating a false '
        'sense of precision.'
    )
    add_para(
        'Training data bias: Models trained on biased data perpetuate and amplify those biases '
        'spatially. If training data over-represents urban areas, the model will perform poorly '
        'in rural settings. If training data under-represents certain building types, those '
        'structures will be systematically missed or misclassified.'
    )
    add_para(
        'Ethical obligations: Engineers using GeoAI outputs for decisions that affect public safety '
        '(flood risk, building consent, infrastructure investment) have a professional obligation '
        'to validate the model\'s outputs, document its limitations, and communicate uncertainty '
        'to decision-makers. "The model said so" is not an engineering justification.'
    )

    doc.add_heading('Emerging Technologies', level=2)
    add_para(
        'Several emerging technologies are reshaping how engineers collect and use spatial data:'
    )
    add_para(
        'Drones (Unmanned Aerial Vehicles, UAVs) enable rapid, low-cost acquisition of '
        'high-resolution imagery and LiDAR data. Engineers use drones for site surveys, '
        'construction progress monitoring, stockpile volume estimation, and post-disaster '
        'damage assessment. Regulatory frameworks (CAA Part 101/102 in NZ) govern drone '
        'operations near airports, populated areas, and restricted airspace.'
    )
    add_para(
        'Digital twins are real-time, data-driven virtual replicas of physical assets or systems. '
        'A digital twin of a water supply network integrates sensor data (pressure, flow, quality), '
        'spatial data (pipe locations, materials, age), and hydraulic models to enable predictive '
        'maintenance, leak detection, and scenario testing. Digital twins depend on GIS for their '
        'spatial foundation.'
    )
    add_para(
        'Real-time sensors and IoT (Internet of Things) devices generate continuous spatial data '
        'streams: air quality monitors, weather stations, structural health sensors on bridges, '
        'water level gauges, and traffic counters. Integrating these real-time data streams with '
        'static GIS layers (infrastructure networks, land use, hazard zones) enables operational '
        'decision-making that was previously impossible.'
    )

    doc.add_heading('The GIS\u2013Statistics Bridge', level=2)
    add_para(
        'The second half of ENCN205 covers statistics and optimisation. The bridge between the '
        'GIS and statistics components is that GIS produces the spatial features that feed '
        'statistical models. For example:'
    )
    add_para('\u2022 Spatial feature extraction: GIS calculates distance to coast, elevation, '
             'slope, nearest road distance, and land use proportions for each property in a '
             'dataset. These become predictor variables in a regression model.')
    add_para('\u2022 Spatial regression: A model predicting property value as a function of '
             'spatial features (distance to CBD, proximity to parks, elevation, flood zone '
             'membership) inherently combines GIS (feature extraction) with statistics '
             '(regression).')
    add_para('\u2022 Spatial autocorrelation diagnostics: Standard regression assumes independent '
             'observations, but spatial data often violates this assumption (nearby houses have '
             'similar values). Diagnostic tests such as Moran\'s I on the residuals detect '
             'spatial autocorrelation, and spatial regression models (spatial lag, spatial error) '
             'account for it.')
    add_para(
        'The conceptual takeaway is that GIS and statistics are not separate disciplines but '
        'complementary tools in the same analytical pipeline: GIS processes spatial data and '
        'extracts features; statistics tests hypotheses and builds models using those features.'
    )
    page_break()


# ══════════════════════════════════════════════════════════════════════════
#  APPENDICES
# ══════════════════════════════════════════════════════════════════════════
def build_appendices():
    doc.add_heading('Appendix A: Python Quick Reference', level=1)

    doc.add_heading('GeoPandas Essential Methods', level=2)
    add_table(
        ['Method', 'Purpose', 'Example'],
        [
            ['gpd.read_file(path)', 'Load spatial data from file', 'gdf = gpd.read_file("data.gpkg")'],
            ['.to_file(path)', 'Save spatial data to file', 'gdf.to_file("out.gpkg", driver="GPKG")'],
            ['.set_crs(crs)', 'Declare the CRS (no reprojection)', 'gdf = gdf.set_crs("EPSG:2193")'],
            ['.to_crs(crs)', 'Reproject to new CRS', 'gdf = gdf.to_crs("EPSG:4326")'],
            ['.plot()', 'Static map', 'gdf.plot(column="val", legend=True)'],
            ['.explore()', 'Interactive Leaflet map', 'gdf.explore(column="val", cmap="viridis")'],
            ['gpd.sjoin(left, right)', 'Spatial join', 'result = gpd.sjoin(pts, polys, predicate="within")'],
            ['gpd.overlay(a, b)', 'Geometric overlay', 'x = gpd.overlay(a, b, how="intersection")'],
            ['.buffer(dist)', 'Create buffer polygons', 'gdf["geometry"] = gdf.buffer(100)'],
            ['.dissolve(by=col)', 'Merge polygons by attribute', 'merged = gdf.dissolve(by="zone")'],
            ['gpd.clip(gdf, mask)', 'Clip to mask boundary', 'clipped = gpd.clip(roads, study_area)'],
            ['.geometry.area', 'Area of each polygon (CRS units\u00b2)', 'gdf["area_m2"] = gdf.geometry.area'],
            ['.geometry.length', 'Length of each line (CRS units)', 'gdf["len_m"] = gdf.geometry.length'],
            ['.geometry.centroid', 'Centroid point of each feature', 'gdf["centroid"] = gdf.geometry.centroid'],
            ['.unary_union', 'Dissolve all geometries into one', 'outline = gdf.unary_union'],
        ],
        col_widths=[4, 4, 6.5]
    )

    doc.add_heading('Shapely Geometry Construction', level=2)
    add_code('''from shapely.geometry import Point, LineString, Polygon, MultiPoint, box

pt = Point(1571000, 5181000)
line = LineString([(0, 0), (1, 1), (2, 0)])
poly = Polygon([(0, 0), (1, 0), (1, 1), (0, 1)])
rect = box(1570000, 5180000, 1572000, 5182000)  # xmin, ymin, xmax, ymax

# Properties
print(pt.x, pt.y)
print(line.length)
print(poly.area)
print(poly.bounds)         # (xmin, ymin, xmax, ymax)
print(pt.within(poly))     # True/False
print(poly.buffer(50))     # Polygon expanded by 50 units''')

    doc.add_heading('Raster Operations with NumPy', level=2)
    add_code('''import numpy as np

# Array indexing for raster grids
row = int((y_coord - y_origin) / cell_size)
col = int((x_coord - x_origin) / cell_size)
value = dem[row, col]

# Slope from 3x3 window (simplified)
dx = (dem[1:-1, 2:] - dem[1:-1, :-2]) / (2 * cell_size)
dy = (dem[2:, 1:-1] - dem[:-2, 1:-1]) / (2 * cell_size)
slope_rad = np.arctan(np.sqrt(dx**2 + dy**2))
slope_deg = np.degrees(slope_rad)

# Reclassify
classified = np.where(slope_deg < 5, 1,
             np.where(slope_deg < 15, 2,
             np.where(slope_deg < 25, 3, 4)))

# Zonal mean (manual loop)
for zone_id in np.unique(zones):
    mask = zones == zone_id
    mean_elev = np.nanmean(dem[mask])
    print(f"Zone {zone_id}: mean elevation = {mean_elev:.1f} m")''')

    page_break()

    # ── Appendix B: EPSG Codes ──
    doc.add_heading('Appendix B: EPSG Code Reference for New Zealand', level=1)
    add_table(
        ['EPSG Code', 'Name', 'Type', 'Units', 'Use case'],
        [
            ['4326', 'WGS84', 'Geographic', 'Degrees', 'GPS coordinates, web mapping, data exchange'],
            ['4167', 'NZGD2000', 'Geographic', 'Degrees', 'Official NZ geodetic datum (lat/long)'],
            ['2193', 'NZTM2000', 'Projected', 'Metres', 'Standard NZ engineering/mapping projection'],
            ['3857', 'Web Mercator', 'Projected', 'Metres (distorted)', 'Web mapping tiles (Google, OSM, Bing)'],
            ['2105', 'NZGD2000 / Christchurch Circuit', 'Projected', 'Metres', 'High-accuracy cadastral surveys, Christchurch area'],
            ['4959', 'NZGD2000 (3D)', 'Geographic 3D', 'Degrees + m', 'GNSS applications with ellipsoidal height'],
            ['7839', 'NZGD2000 / NZVD2016 height', 'Vertical', 'Metres', 'Official NZ vertical datum'],
        ],
        col_widths=[2, 3.5, 2.5, 2.5, 4.5]
    )
    add_para(
        'Note: NZTM2000 (EPSG:2193) should be the default choice for all engineering spatial '
        'analysis in New Zealand. Use geographic CRS (4326 or 4167) only for data exchange or '
        'display. Never compute distances or areas in geographic CRS.', bold=True
    )

    page_break()

    # ── Appendix C: Glossary ──
    doc.add_heading('Appendix C: Glossary of Key Terms', level=1)
    terms = [
        ('Aspect', 'The compass direction (0-360\u00b0) that the steepest slope faces at a '
         'given point on a terrain surface.'),
        ('Attribute', 'A non-spatial property of a geographic feature (e.g., soil type, building '
         'height, population count).'),
        ('Buffer', 'A polygon representing the area within a specified distance of a feature.'),
        ('Cadastral', 'Relating to property boundaries and land ownership records.'),
        ('Catchment', 'The area of land that drains to a specific outlet point; also called a '
         'watershed or drainage basin.'),
        ('Choropleth map', 'A thematic map in which polygons are shaded based on the value of '
         'a statistical variable.'),
        ('Clip', 'To cut a spatial dataset to the boundary of another polygon, retaining only '
         'the interior portion.'),
        ('CRS', 'Coordinate Reference System: defines how coordinates relate to locations on '
         'Earth. Includes geographic (degrees) and projected (metres) types.'),
        ('D8 algorithm', 'Deterministic Eight-Node algorithm for computing flow direction from '
         'a DEM; assigns flow to the steepest downhill neighbour.'),
        ('Datum', 'A reference system that anchors an ellipsoid to the physical Earth. Examples: '
         'NZGD2000, WGS84.'),
        ('DEM', 'Digital Elevation Model: a raster grid of terrain elevation values.'),
        ('Dissolve', 'Merge adjacent polygons with a shared attribute value into larger polygons, '
         'optionally aggregating attributes.'),
        ('Ecological fallacy', 'The error of drawing conclusions about individuals from aggregate '
         '(group-level) data.'),
        ('Ellipsoid', 'A mathematical surface approximating Earth\'s shape, defined by a '
         'semi-major axis and flattening.'),
        ('EPSG', 'European Petroleum Survey Group; now used as a registry of CRS codes '
         '(e.g., EPSG:2193 = NZTM2000).'),
        ('Flow accumulation', 'A raster where each cell\'s value equals the count of upstream '
         'cells that drain through it.'),
        ('Flow direction', 'A raster indicating the downhill direction of water flow from each cell.'),
        ('GeoDataFrame', 'A Pandas DataFrame with a geometry column and CRS metadata, provided '
         'by the geopandas library.'),
        ('Geoid', 'The equipotential surface of Earth\'s gravity field that best fits mean '
         'sea level globally.'),
        ('GeoPackage', 'An open, SQLite-based file format for storing spatial data (vector and '
         'raster) in a single file.'),
        ('GIS', 'Geographic Information System: an integrated system of hardware, software, data, '
         'people, and methods for spatial analysis.'),
        ('GNSS', 'Global Navigation Satellite System: the umbrella term for satellite positioning '
         'systems (GPS, GLONASS, Galileo, BeiDou).'),
        ('Hillshade', 'A visualisation of terrain illumination from a simulated light source, '
         'making landforms visually prominent.'),
        ('Intersect', 'A spatial overlay operation that returns only the area common to both '
         'input layers.'),
        ('LiDAR', 'Light Detection and Ranging: an active remote sensing technology that uses '
         'laser pulses to create 3D point clouds.'),
        ('LINZ', 'Land Information New Zealand: the government agency responsible for geodetic, '
         'cadastral, and topographic data.'),
        ('Map algebra', 'A framework for raster analysis classifying operations as local, focal, '
         'zonal, or global.'),
        ('MAUP', 'Modifiable Areal Unit Problem: the sensitivity of analytical results to the '
         'choice of aggregation boundaries and scale.'),
        ('MCE', 'Multi-Criteria Evaluation: a decision-support method combining multiple '
         'normalised, weighted criteria.'),
        ('Moran\'s I', 'A statistic measuring spatial autocorrelation, ranging from -1 '
         '(dispersed) to +1 (clustered).'),
        ('NDVI', 'Normalized Difference Vegetation Index: (NIR - Red) / (NIR + Red); measures '
         'vegetation health from satellite imagery.'),
        ('NoData', 'A sentinel value in a raster indicating cells with no valid data '
         '(e.g., -9999, NaN).'),
        ('NZGD2000', 'New Zealand Geodetic Datum 2000: the official geodetic datum, based on '
         'GRS80 and aligned with ITRF96.'),
        ('NZTM2000', 'New Zealand Transverse Mercator 2000: the standard projected CRS for NZ '
         'engineering (EPSG:2193).'),
        ('NZVD2016', 'New Zealand Vertical Datum 2016: the official vertical datum based on a '
         'gravimetric geoid model.'),
        ('Overlay', 'A spatial operation that combines two polygon layers to create new features '
         'with attributes from both.'),
        ('Polygon', 'A closed geometry defined by a ring of vertices, representing an area feature.'),
        ('Pour point', 'The outlet of a catchment; the point to which all water in the catchment '
         'drains.'),
        ('Predicate', 'A Boolean function testing a spatial relationship (within, intersects, '
         'touches, disjoint, etc.).'),
        ('Raster', 'A spatial data model representing phenomena as a regular grid of cells, each '
         'storing a numeric value.'),
        ('Reclassify', 'Assign new values to raster cells based on input value ranges.'),
        ('Resolution', 'The ground dimension of a single raster cell (e.g., 1 m, 30 m).'),
        ('RTK', 'Real-Time Kinematic: a GNSS technique achieving centimetre-level accuracy using '
         'real-time base station corrections.'),
        ('SAR', 'Synthetic Aperture Radar: an active remote sensing technology using microwave '
         'pulses; penetrates clouds.'),
        ('set_crs()', 'A geopandas method that declares (assigns) a CRS without transforming '
         'coordinates.'),
        ('Shapefile', 'A legacy Esri format for spatial data, requiring multiple companion files '
         '(.shp, .shx, .dbf, .prj).'),
        ('Sink (DEM)', 'A cell or group of cells lower than all neighbours, trapping flow; '
         'usually an artefact requiring filling.'),
        ('Slope', 'The maximum rate of elevation change between a cell and its neighbours, in '
         'degrees or percent.'),
        ('Spatial autocorrelation', 'The degree to which values at nearby locations are correlated; '
         'a formalisation of Tobler\'s Law.'),
        ('Spatial join', 'Combining two datasets based on their spatial relationship '
         '(e.g., point-in-polygon) rather than a shared key.'),
        ('Te Mana Raraunga', 'The M\u0101ori Data Sovereignty Network; asserts M\u0101ori '
         'governance rights over data about M\u0101ori.'),
        ('to_crs()', 'A geopandas method that transforms (reprojects) data from the current CRS '
         'to a target CRS.'),
        ('Tobler\'s First Law', '"Everything is related to everything else, but near things are '
         'more related than distant things." (Waldo Tobler, 1970)'),
        ('Topology', 'The mathematical relationships between spatial features (adjacency, '
         'connectivity, containment) that are preserved under transformation.'),
        ('Total station', 'An electronic surveying instrument that measures angles and distances '
         'to compute 3D coordinates.'),
        ('Vector', 'A spatial data model representing features as discrete points, lines, or '
         'polygons with attributes.'),
        ('Vulnerability', 'The susceptibility of an asset to damage given a specific hazard '
         'intensity; expressed as a damage ratio (0-1).'),
        ('Zonal statistics', 'Computing summary statistics (mean, max, sum, etc.) of raster '
         'values within polygon zones.'),
    ]
    for term, defn in terms:
        p = doc.add_paragraph()
        run = p.add_run(term + ': ')
        run.bold = True
        p.add_run(defn)


# ══════════════════════════════════════════════════════════════════════════
#  BUILD
# ══════════════════════════════════════════════════════════════════════════
if __name__ == '__main__':
    print("Building ENCN205 Instructor Reference Guide...")
    build_front_matter()
    print("  Front matter done")
    build_chapter_1()
    print("  Chapter 1 done")
    build_chapter_2()
    print("  Chapter 2 done")
    build_chapter_3()
    print("  Chapter 3 done")
    build_chapter_4()
    print("  Chapter 4 done")
    build_chapter_5()
    print("  Chapter 5 done")
    build_chapter_6()
    print("  Chapter 6 done")
    build_chapter_7()
    print("  Chapter 7 done")
    build_chapter_8()
    print("  Chapter 8 done")
    build_chapter_9()
    print("  Chapter 9 done")
    build_chapter_10()
    print("  Chapter 10 done")
    build_chapter_11()
    print("  Chapter 11 done")
    build_chapter_12()
    print("  Chapter 12 done")
    build_appendices()
    print("  Appendices done")

    # Set page margins
    for section in doc.sections:
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)

    doc.save(OUT)
    print(f"\nSaved: {OUT}")
    print("Open in Word and press Ctrl+A, F9 to generate the Table of Contents.")
