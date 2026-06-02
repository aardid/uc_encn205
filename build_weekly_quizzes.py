"""
Build 5 weekly sign-off quizzes for ENCN205 GIS component.

Each quiz draws from a pool of questions (question bank + custom lab questions).
Each attempt randomly selects 10 questions with shuffled options.
Students must score >= 8/10 to pass. Unlimited retries with fresh random selection.

Worth 10% of the course total (2.5% per quiz).

Output: Assessment/Weekly_Quiz_Week{1-5}.html

Week-to-content mapping:
  Week 1: L1 (Why Location Matters) + L2 (Data Quality & Ethics) + Lab 1 (Spatial Data & CRS)
  Week 2: L3 (Spatial Data Models) + L4 (CRS & Projections) + Lab 2 (Vector Analysis)
  Week 3: L5 (Spatial Relationships) + L6 (Vector Analysis) + Lab 3 (Raster Analysis)
  Week 4: L7 (Cartography Essentials) + L8 (Raster Analysis) + Lab 4 (QGIS Map Production)
  Week 5: L9 (Hydrological Analysis) + L10 (Risk Assessment)
"""

import csv
import json
import html
import sys
import io
import os

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
os.makedirs("Assessment", exist_ok=True)

PASS_MARK = 8
QUESTIONS_PER_ATTEMPT = 10
CSV_PATH = "ENCN205_Question_Bank.csv"
QRLIB_PATH = "qrcode.min.js"

# Old lecture number in CSV -> quiz week
BANK_TO_WEEK = {1: 1, 10: 1, 2: 2, 3: 2, 4: 3, 5: 3, 9: 4, 6: 4, 7: 5, 8: 5}
# Old lecture number -> new lecture number (for display)
OLD_TO_NEW = {1: 1, 10: 2, 2: 3, 3: 4, 4: 5, 5: 6, 6: 8, 7: 9, 8: 10, 9: 7}


def esc(text):
    return html.escape(str(text), quote=True)


# ── Read QR code library for inline embedding ─────────────────────────────
with open(QRLIB_PATH, encoding="utf-8") as f:
    QRLIB_JS = f.read()
print(f"QR library loaded: {len(QRLIB_JS)} chars")


# ── Read question bank ─────────────────────────────────────────────────────
bank_by_week = {w: [] for w in range(1, 6)}
with open(CSV_PATH, encoding="utf-8-sig") as f:
    for row in csv.DictReader(f):
        old_lec = int(row["lecture"])
        week = BANK_TO_WEEK.get(old_lec)
        if week:
            bank_by_week[week].append({
                "q": esc(row["question"].strip()),
                "opts": [
                    esc(row["a"].strip()),
                    esc(row["b"].strip()),
                    esc(row["c"].strip()),
                    esc(row["d"].strip()),
                ],
                "ans": "abcd".index(row["answer"].strip().lower()),
                "exp": esc(row.get("explanation", "").strip()),
                "lec": f"L{OLD_TO_NEW[old_lec]}",
                "topic": esc(row["topic"].strip()),
                "diff": int(row["difficulty"]),
            })

for w in range(1, 6):
    print(f"Week {w}: {len(bank_by_week[w])} bank questions loaded")


# ── Custom lab questions ───────────────────────────────────────────────────
CUSTOM = {
    1: [
        {
            "q": "In GeoPandas, which function is used to read spatial data files such as GeoPackage, Shapefile, or GeoJSON?",
            "opts": [
                "gpd.read_file()",
                "pd.read_csv()",
                "gpd.load_data()",
                "gpd.open_spatial()",
            ],
            "ans": 0,
            "exp": "gpd.read_file() is the universal function for reading spatial data in GeoPandas. It automatically detects the file format and returns a GeoDataFrame with geometry, attributes, and CRS. pd.read_csv() reads tabular data only (no geometry column).",
            "lec": "Lab 1",
            "topic": "Python GIS: Reading Data",
            "diff": 1,
        },
        {
            "q": "You have a pandas DataFrame with 'easting' and 'northing' columns in NZTM2000 coordinates. Which approach correctly creates a GeoDataFrame?",
            "opts": [
                "gpd.GeoDataFrame(df, geometry=gpd.points_from_xy(df.easting, df.northing), crs='EPSG:2193')",
                "gpd.GeoDataFrame(df, geometry='easting', crs='EPSG:4326')",
                "gpd.read_file(df, x='easting', y='northing')",
                "df.set_geometry(Point(df.easting, df.northing))",
            ],
            "ans": 0,
            "exp": "gpd.points_from_xy() converts coordinate columns into Point geometry objects. The crs parameter must match the actual coordinate system of the input data — NZTM2000 is EPSG:2193. Option B assigns the wrong CRS and passes a column name instead of geometry. Options C and D use incorrect syntax.",
            "lec": "Lab 1",
            "topic": "Python GIS: Creating GeoDataFrames",
            "diff": 2,
        },
        {
            "q": "What is the critical difference between set_crs() and to_crs() in GeoPandas?",
            "opts": [
                "set_crs() declares the CRS without changing coordinates; to_crs() mathematically transforms coordinates to a new CRS",
                "set_crs() is for projected CRS only; to_crs() is for geographic CRS only",
                "They are identical — both reproject the data to a new coordinate system",
                "set_crs() is deprecated and should not be used in modern GeoPandas",
            ],
            "ans": 0,
            "exp": "set_crs() is like putting a label on data — it tells GeoPandas what CRS the coordinates are already in, without modifying them. to_crs() actually recalculates every coordinate to a different CRS. Using set_crs() when you should use to_crs() assigns wrong CRS metadata without fixing the coordinates — a common and dangerous mistake.",
            "lec": "Lab 1",
            "topic": "Python GIS: CRS Management",
            "diff": 2,
        },
        {
            "q": "What is the EPSG code for NZTM2000, New Zealand's standard projected coordinate system?",
            "opts": [
                "EPSG:2193",
                "EPSG:4326",
                "EPSG:4167",
                "EPSG:32759",
            ],
            "ans": 0,
            "exp": "NZTM2000 is EPSG:2193 — a Transverse Mercator projection optimised for New Zealand with units in metres. EPSG:4326 is WGS84 (geographic, degrees). EPSG:4167 is NZGD2000 (geographic). EPSG:32759 is UTM Zone 59S, which only covers part of NZ.",
            "lec": "Lab 1",
            "topic": "Python GIS: CRS Codes",
            "diff": 1,
        },
        {
            "q": "Which modern spatial data format is recommended over Shapefiles for engineering GIS projects?",
            "opts": [
                "GeoPackage (.gpkg) — single file, no field name limits, supports multiple layers",
                "GeoJSON — text-based and human-readable, works natively in all GIS software",
                "CSV — universal spreadsheet compatibility and smallest file size",
                "KML — designed for Google Earth and supports 3D visualisation",
            ],
            "ans": 0,
            "exp": "GeoPackage is the modern replacement for Shapefiles. Shapefiles have significant limitations: multiple files (.shp/.dbf/.shx/.prj), 10-character field name limits, 2GB size limit, and no multi-layer support. GeoPackage stores everything in a single .gpkg file with full CRS support.",
            "lec": "Lab 1",
            "topic": "Spatial Data Formats",
            "diff": 1,
        },
        {
            "q": "A student calculates the distance between two borehole points using .distance() while the data is in WGS84 (EPSG:4326) and gets a result of 0.0087. Why is this not useful for engineering?",
            "opts": [
                "The result is in degrees, not metres — distances in a geographic CRS have no consistent physical meaning",
                "The .distance() function does not work with geographic coordinate systems at all",
                "The result should be multiplied by 111,000 to convert degrees to metres exactly",
                "The calculation is incorrect because WGS84 only supports polygon geometry",
            ],
            "ans": 0,
            "exp": "In WGS84, coordinates are angular (degrees). The .distance() method computes Euclidean distance in CRS units — here that is degrees. A degree of longitude covers ~80 km at NZ's latitude but ~111 km at the equator, so the conversion factor is not constant. Always reproject to NZTM2000 (EPSG:2193) before distance or area calculations.",
            "lec": "Lab 1",
            "topic": "CRS and Distance Calculations",
            "diff": 2,
        },
        {
            "q": "What does the .crs property of a GeoDataFrame tell you, and why should you always check it before analysis?",
            "opts": [
                "It shows the coordinate reference system (e.g., EPSG:2193) — all layers must share the same CRS for spatial operations to be valid",
                "It shows the file format the data was originally stored in",
                "It displays the number of coordinate dimensions (2D or 3D)",
                "It returns the total number of coordinates across all features",
            ],
            "ans": 0,
            "exp": "The .crs property reveals the coordinate reference system of the data. If two layers have different CRS values, spatial joins, overlays, and distance calculations will produce wrong results or fail silently. Checking .crs before any spatial operation is a fundamental GIS safety practice.",
            "lec": "Lab 1",
            "topic": "CRS Inspection",
            "diff": 1,
        },
        {
            "q": "A GeoDataFrame has geometry type 'MultiPolygon'. What does this mean in terms of how features are stored?",
            "opts": [
                "Each feature can consist of multiple separate polygon parts — e.g., New Zealand as a single feature with North and South Island polygons",
                "The layer contains multiple different geometry types (points, lines, and polygons)",
                "Each polygon has multiple attributes attached to it",
                "The polygons overlap each other in the dataset",
            ],
            "ans": 0,
            "exp": "A MultiPolygon is a single feature composed of multiple disjoint polygon parts. This is common for countries or regions with islands (e.g., New Zealand = one feature, two main polygon parts). Each MultiPolygon is still one row in the GeoDataFrame with one set of attributes.",
            "lec": "Lab 1",
            "topic": "Geometry Types",
            "diff": 2,
        },
    ],
    2: [
        {
            "q": "Which GeoPandas function performs a spatial join — assigning attributes from one layer to another based on geographic relationships?",
            "opts": [
                "gpd.sjoin(left_gdf, right_gdf, predicate='within')",
                "left_gdf.merge(right_gdf, on='shared_column')",
                "gpd.overlay(left_gdf, right_gdf, how='intersection')",
                "left_gdf.join(right_gdf, how='spatial')",
            ],
            "ans": 0,
            "exp": "gpd.sjoin() performs a spatial join using a spatial predicate (within, intersects, contains). .merge() performs a table join on a shared attribute column — it does not consider location. gpd.overlay() computes geometric intersections (a different operation).",
            "lec": "Lab 2",
            "topic": "Spatial Joins in Python",
            "diff": 1,
        },
        {
            "q": "What is the key difference between a table join (.merge()) and a spatial join (gpd.sjoin())?",
            "opts": [
                ".merge() links records by a shared attribute column; gpd.sjoin() links records by their geographic relationship",
                ".merge() is faster but less accurate; gpd.sjoin() is slower but always correct",
                ".merge() only works with point features; gpd.sjoin() works with all geometry types",
                "They produce identical results whenever the dataset has both attribute and spatial keys",
            ],
            "ans": 0,
            "exp": "A table join matches rows using a shared key column (like SQL JOIN or VLOOKUP). A spatial join matches rows based on where features are located relative to each other (e.g., which polygon contains each point). Use .merge() when you have a shared ID; use gpd.sjoin() when you need to determine spatial relationships.",
            "lec": "Lab 2",
            "topic": "Join Types",
            "diff": 2,
        },
        {
            "q": "You create a 50 m buffer around pipes using pipes.geometry.buffer(50) while the data is in NZTM2000 (EPSG:2193). What determines the physical size of this buffer?",
            "opts": [
                "The CRS units — NZTM2000 uses metres, so buffer(50) creates a 50-metre zone around each pipe",
                "The buffer distance is always interpreted as metres regardless of the CRS",
                "The buffer distance is a percentage of the feature's total length",
                "GeoPandas automatically converts the buffer distance to the correct units",
            ],
            "ans": 0,
            "exp": "Buffer distance is in the same units as the CRS. NZTM2000 (EPSG:2193) uses metres, so buffer(50) = 50 metres. If the data were in WGS84 (degrees), buffer(50) would mean 50 degrees — approximately 5,500 km — which is obviously wrong. Always check your CRS before buffering.",
            "lec": "Lab 2",
            "topic": "Buffer Analysis",
            "diff": 2,
        },
        {
            "q": "A spatial join of 200 buildings to 40 statistical areas returns 287 rows instead of 200. What caused the extra rows?",
            "opts": [
                "Some buildings fall on area boundaries and intersect two areas, creating one row per match (one-to-many join)",
                "The join duplicated the attribute columns, inflating the apparent row count",
                "A CRS mismatch between the two layers caused false matches at incorrect locations",
                "The default join type is 'outer', which automatically includes unmatched rows from both sides",
            ],
            "ans": 0,
            "exp": "When using predicate='intersects', buildings near zone boundaries can match multiple statistical areas. Each match creates a separate row (one-to-many). Use predicate='within' for strict containment, or deduplicate afterwards using drop_duplicates().",
            "lec": "Lab 2",
            "topic": "Spatial Join Cardinality",
            "diff": 2,
        },
        {
            "q": "What does gpd.clip(buildings, study_area) do?",
            "opts": [
                "Extracts only the features that fall within the study_area boundary (like a cookie cutter)",
                "Removes the study area boundary from the buildings layer",
                "Merges the buildings and study area into a single combined layer",
                "Calculates the percentage of each building that overlaps the study area",
            ],
            "ans": 0,
            "exp": "gpd.clip() is a spatial extraction operation — it keeps only the features (or parts of features) that fall inside the clip boundary. For points, it retains points inside the polygon. For lines or polygons, it may trim features at the boundary edge.",
            "lec": "Lab 2",
            "topic": "Clip Operation",
            "diff": 1,
        },
        {
            "q": "In the coastal exposure assessment, the final step grouped at-risk buildings by deprivation category using .groupby().agg(). What does .dissolve() add beyond .groupby()?",
            "opts": [
                ".dissolve() merges both the attributes (aggregation) and the geometries (union) of grouped features into single features per group",
                ".dissolve() is identical to .groupby().agg() — it is just a GeoPandas alias",
                ".dissolve() only merges geometries without performing any attribute aggregation",
                ".dissolve() splits features into smaller pieces based on the group key",
            ],
            "ans": 0,
            "exp": ".groupby().agg() aggregates attributes but does not modify geometry. .dissolve() does both: it unions the geometries of grouped features into a single geometry per group and aggregates the specified attributes. Use .dissolve() when you want to merge polygons (e.g., combining statistical areas into deprivation zones).",
            "lec": "Lab 2",
            "topic": "Dissolve vs GroupBy",
            "diff": 2,
        },
        {
            "q": "In Lab 2, .explore() was used to create an interactive map. How does it differ from .plot()?",
            "opts": [
                ".explore() creates a zoomable, clickable web map (using Folium/Leaflet); .plot() creates a static image (using Matplotlib)",
                ".explore() is for 3D visualisation; .plot() is for 2D maps only",
                ".explore() only works with raster data; .plot() works with vector data",
                "They are identical — .explore() is just an alias for .plot()",
            ],
            "ans": 0,
            "exp": ".plot() uses Matplotlib to create static figures suitable for reports and publications. .explore() uses Folium (which wraps Leaflet.js) to create interactive web maps where users can zoom, pan, and click on features to see their attributes. Use .plot() for print outputs and .explore() for interactive exploration.",
            "lec": "Lab 2",
            "topic": "Interactive Mapping",
            "diff": 1,
        },
        {
            "q": "You need to filter buildings to find all residential buildings below 5 m elevation. Which pandas syntax is correct?",
            "opts": [
                "buildings[(buildings['type'] == 'Residential') & (buildings['elevation_m'] <= 5.0)]",
                "buildings.filter(type='Residential', elevation_m=5.0)",
                "buildings.query(type == Residential AND elevation_m <= 5)",
                "buildings.select(buildings.type == 'Residential').where(elevation_m <= 5.0)",
            ],
            "ans": 0,
            "exp": "Boolean indexing with & (and) is the standard pandas/geopandas filtering pattern. Each condition must be in parentheses. The & operator combines them element-wise. The other options use incorrect syntax.",
            "lec": "Lab 2",
            "topic": "Attribute Queries",
            "diff": 1,
        },
    ],
    3: [
        {
            "q": "In Lab 3, you created a Boolean flood mask using the expression dem <= 5.0. What type of map algebra operation is this?",
            "opts": [
                "Local operation — each cell is evaluated independently against the threshold value",
                "Focal operation — the value depends on neighbouring cells in a moving window",
                "Zonal operation — cells are grouped by polygon zones before evaluation",
                "Global operation — the entire raster is considered as a single unit",
            ],
            "ans": 0,
            "exp": "Reclassification and Boolean masking are local operations: the output at each cell depends only on the input value at that same cell location. Focal operations use a neighbourhood window (e.g., slope calculation uses adjacent cells). Zonal operations aggregate within defined zones. Global operations consider all cells (e.g., min, max, histogram).",
            "lec": "Lab 3",
            "topic": "Map Algebra Types",
            "diff": 2,
        },
        {
            "q": "You computed slope from a DEM using np.gradient(dem, resolution). Why is the resolution parameter essential?",
            "opts": [
                "It converts the gradient from 'elevation change per cell' to 'elevation change per metre', giving slope in physically meaningful units",
                "It controls how many neighbouring cells are included in the slope calculation",
                "It resamples the DEM to a finer resolution before computing slope",
                "It is only needed when the DEM is stored in geographic coordinates (degrees)",
            ],
            "ans": 0,
            "exp": "np.gradient() by default computes the rate of change per array index (per cell). Passing the resolution (e.g., 50 metres) converts this to metres/metre — a dimensionless ratio from which slope in degrees is computed using arctan. Without the resolution parameter, slope values would be in 'elevation per pixel' — physically meaningless.",
            "lec": "Lab 3",
            "topic": "Slope Computation",
            "diff": 2,
        },
        {
            "q": "What does np.where(flood_mask, dem, np.nan) return?",
            "opts": [
                "An array with DEM values where flood_mask is True, and NaN where it is False",
                "An array of all NaN values — np.where always returns the third argument",
                "The row and column indices of all cells where flood_mask is True",
                "An array with NaN where flood_mask is True, and DEM values where it is False",
            ],
            "ans": 0,
            "exp": "np.where(condition, x, y) returns x where condition is True and y where condition is False. So np.where(flood_mask, dem, np.nan) preserves DEM values inside the flood zone and masks everything else to NaN — useful for display and further analysis of just the flood area.",
            "lec": "Lab 3",
            "topic": "Raster Masking with NumPy",
            "diff": 2,
        },
        {
            "q": "You extracted PGA values at building locations by converting point coordinates to raster row/column indices. What determines which raster cell a point falls into?",
            "opts": [
                "col = int((x - x_origin) / resolution), row = int((y - y_origin) / resolution) — simple integer division using the raster's origin and cell size",
                "A KD-tree spatial index finds the nearest cell centre to the point",
                "GeoPandas automatically performs bilinear interpolation between the four surrounding cells",
                "The raster is first converted to vector polygons, then a spatial join assigns values",
            ],
            "ans": 0,
            "exp": "Point-in-cell lookup uses simple integer division: the point's offset from the raster origin divided by the cell size gives the column (x) and row (y) index. This is a fast O(1) operation. More sophisticated approaches like bilinear interpolation exist but were not used in this lab.",
            "lec": "Lab 3",
            "topic": "Raster Value Extraction",
            "diff": 2,
        },
        {
            "q": "A DEM has a resolution of 50 m. What is the physical area represented by a single cell?",
            "opts": [
                "2,500 m² (50 m × 50 m)",
                "50 m²",
                "100 m² (50 m + 50 m)",
                "250 m²",
            ],
            "ans": 0,
            "exp": "Each raster cell is a square with side length equal to the resolution. A 50 m resolution means each cell covers 50 × 50 = 2,500 m² (0.0025 km²). This is fundamental for converting cell counts to physical areas: total area = count × resolution².",
            "lec": "Lab 3",
            "topic": "Raster Resolution and Area",
            "diff": 1,
        },
        {
            "q": "Zonal statistics computed mean elevation per zone by combining a DEM raster with vector zone polygons. Why is this combination powerful?",
            "opts": [
                "Rasters represent continuous surfaces efficiently; vectors define meaningful boundaries — combining them enables area-based summary statistics",
                "Rasters and vectors must always be combined because neither data model works on its own",
                "Zonal statistics are only possible when both datasets share the same cell resolution",
                "The vector zones must first be converted to raster format before any statistics can be computed",
            ],
            "ans": 0,
            "exp": "Rasters excel at representing continuous fields (elevation, hazard intensity). Vectors define meaningful spatial units (catchments, suburbs, zones). Zonal statistics bridge the two: summarising continuous raster values within discrete vector boundaries. Example: mean slope per catchment, maximum PGA per suburb, total flood area per council ward.",
            "lec": "Lab 3",
            "topic": "Zonal Statistics",
            "diff": 2,
        },
        {
            "q": "In the hillshade calculation, what do the azimuth and altitude parameters control?",
            "opts": [
                "Azimuth sets the compass direction of the simulated sun; altitude sets the sun angle above the horizon",
                "Azimuth controls the vertical exaggeration; altitude controls the colour palette",
                "Azimuth sets the DEM resolution; altitude sets the elevation offset",
                "Azimuth controls the slope threshold; altitude controls the aspect direction",
            ],
            "ans": 0,
            "exp": "Hillshade simulates illumination on terrain. Azimuth (default 315° = northwest) is the compass direction the light comes from. Altitude (default 45°) is the sun's angle above the horizon. Changing these parameters reveals different terrain features by changing which slopes are lit and which are in shadow.",
            "lec": "Lab 3",
            "topic": "Hillshade Parameters",
            "diff": 2,
        },
        {
            "q": "In the seismic hazard assessment, PGA values were classified into damage categories: Light (<0.1g), Moderate (0.1-0.3g), Strong (0.3-0.5g), Severe (>0.5g). What type of raster operation is this classification?",
            "opts": [
                "Local reclassification — each cell is independently assigned to a category based on its PGA value",
                "Focal smoothing — neighbouring PGA values are averaged before classification",
                "Zonal classification — PGA values are grouped by building zone before categorisation",
                "Global thresholding — a single threshold is applied to the entire raster",
            ],
            "ans": 0,
            "exp": "Reclassifying a continuous raster into discrete categories is a local operation: each cell's output depends only on its own input value. No neighbouring cells or zones are involved. Multiple thresholds can be applied (as here with four classes), but the operation at each cell remains independent.",
            "lec": "Lab 3",
            "topic": "Raster Reclassification",
            "diff": 1,
        },
    ],
    4: [
        {
            "q": "According to Bertin's visual variables, which visual property is most appropriate for representing ordered quantitative data on a map?",
            "opts": [
                "Value (lightness) — a sequential light-to-dark scheme encodes magnitude and order",
                "Hue — distinct colours (red, blue, green) show magnitude differences most clearly",
                "Shape — different symbols for each value class maximise visual contrast",
                "Orientation — rotating symbols by different angles conveys increasing values",
            ],
            "ans": 0,
            "exp": "Bertin identified value (lightness) as the visual variable that naturally conveys order and magnitude: darker = more. Hue is nominal (red is not 'more' than blue). Shape and orientation do not convey quantity. Rule: use lightness for ordered data, hue for categorical data.",
            "lec": "Lab 4",
            "topic": "Visual Variables",
            "diff": 2,
        },
        {
            "q": "A map of stormwater pipe condition ratings (1=excellent to 5=failed) uses five distinct hues: red, blue, green, yellow, purple. What is wrong with this colour scheme?",
            "opts": [
                "Distinct hues imply unordered categories — condition ratings are ordinal and should use a sequential lightness scheme",
                "Five hues are too many — maps should use at most three colours",
                "The specific hues chosen will confuse colour-blind readers",
                "Nothing is wrong — distinct hues are always the best choice for any mapped variable",
            ],
            "ans": 0,
            "exp": "Condition ratings are ordinal data with a clear direction (1→5 = good→bad). Distinct hues suggest that categories are unordered and equal (like land use types). The correct choice is a sequential scheme: light colour for good condition, dark colour for failed. This lets the reader immediately see spatial patterns in pipe condition.",
            "lec": "Lab 4",
            "topic": "Colour Schemes for Ordered Data",
            "diff": 2,
        },
        {
            "q": "A choropleth map of post-earthquake insurance claims uses Equal Interval classification on highly right-skewed data. What visual problem will this cause?",
            "opts": [
                "Most features cluster in the lowest class, making the map appear uniformly light with almost no variation visible",
                "The class boundaries will be impossible to compute for skewed distributions",
                "Equal Interval automatically switches to Natural Breaks for skewed data",
                "The map will exaggerate variation by spreading features evenly across all classes",
            ],
            "ans": 0,
            "exp": "Insurance claims are typically highly right-skewed: many small, few very large. Equal Interval divides the full range into equal-width bands — most features fall into the lowest band (e.g., $0–$400K out of $0–$2M). Natural Breaks or Quantile classification better reveals the actual distribution of claims.",
            "lec": "Lab 4",
            "topic": "Classification Methods",
            "diff": 2,
        },
        {
            "q": "What essential elements must every professional engineering map include?",
            "opts": [
                "Title, legend, scale bar, north arrow, data source, and coordinate reference system",
                "A title and colourful symbology — other elements are optional enhancements",
                "A legend only — experienced readers can infer scale and orientation from context",
                "Title, 3D perspective view, and a satellite imagery basemap",
            ],
            "ans": 0,
            "exp": "Professional maps must be self-interpreting. Title tells the reader what the map shows. Legend decodes the symbols. Scale bar establishes distance. North arrow confirms orientation. Data source and CRS establish provenance and spatial accuracy. Missing any element forces the reader to guess — unacceptable in engineering practice.",
            "lec": "Lab 4",
            "topic": "Map Elements",
            "diff": 1,
        },
        {
            "q": "In QGIS, what is the Print Layout used for?",
            "opts": [
                "Composing a final map for export with title, legend, scale bar, and other elements arranged on a printable page",
                "Performing geoprocessing operations such as buffer and overlay analysis",
                "Editing the geometry of vector features directly on the map canvas",
                "Converting spatial data between raster and vector formats",
            ],
            "ans": 0,
            "exp": "The Print Layout is QGIS's map composition tool. It provides a blank page where you place map frames, titles, legends, scale bars, north arrows, and text boxes. The final composition can be exported as PDF, PNG, or SVG for reports and presentations.",
            "lec": "Lab 4",
            "topic": "QGIS Print Layout",
            "diff": 1,
        },
        {
            "q": "You are mapping earthquake damage intensity (continuous) and building use type (categorical) on the same map. Which combination of visual variables is correct?",
            "opts": [
                "Damage intensity → sequential colour ramp (lightness); building use → distinct symbol shapes or hues",
                "Both variables → a single rainbow colour ramp with different saturation levels",
                "Damage intensity → distinct shapes; building use → sequential lightness",
                "Both variables → size variation (small = low damage, large = high damage)",
            ],
            "ans": 0,
            "exp": "Continuous/ordered variables need lightness (sequential scheme). Categorical variables need hue or shape (qualitative scheme). Each visual variable type matches a data measurement level. Mixing them correctly is fundamental to cartographic communication.",
            "lec": "Lab 4",
            "topic": "Multi-Variable Mapping",
            "diff": 3,
        },
        {
            "q": "What is the purpose of a diverging colour scheme (e.g., blue–white–red), and when should it NOT be used?",
            "opts": [
                "It highlights departure from a meaningful midpoint (e.g., positive/negative change) — do not use it for data without a natural centre",
                "It is the default for all quantitative data and should be used whenever possible",
                "It is only valid for categorical data with exactly three classes",
                "It replaces the need for a legend because the colours are self-explanatory",
            ],
            "ans": 0,
            "exp": "Diverging schemes emphasise how values differ from a critical midpoint (e.g., zero change, average temperature, break-even threshold). The midpoint colour (often white or light grey) anchors the visual. Using a diverging scheme for data without a meaningful midpoint misleads readers into thinking the central value is special.",
            "lec": "Lab 4",
            "topic": "Diverging Colour Schemes",
            "diff": 2,
        },
        {
            "q": "You need to create a map showing population density per suburb for a council report. Which classification method would best reveal natural groupings in the data?",
            "opts": [
                "Natural Breaks (Jenks) — it minimises within-class variance to find natural clusters in the data distribution",
                "Equal Interval — it divides the range into equal-width classes for easy interpretation",
                "Manual classification — the analyst should always hand-pick class boundaries",
                "Standard Deviation — it shows how each suburb compares to the mean",
            ],
            "ans": 0,
            "exp": "Natural Breaks (Jenks Optimisation) identifies natural groupings in the data by minimising within-class variance and maximising between-class variance. It is the best default choice when you want the map to reflect the actual data distribution. Equal Interval is better when you need evenly spaced classes (e.g., for comparison across maps).",
            "lec": "Lab 4",
            "topic": "Natural Breaks Classification",
            "diff": 2,
        },
    ],
    5: [
        {
            "q": "Why must DEM sinks be filled before running the D8 flow direction algorithm?",
            "opts": [
                "Sinks trap water flow and prevent it from reaching the catchment outlet — filling ensures continuous drainage paths",
                "The D8 algorithm crashes when it encounters a sink cell with no lower neighbour",
                "Sinks indicate corrupted or missing elevation data that must be interpolated",
                "Filling sinks is optional — it only improves processing speed, not accuracy",
            ],
            "ans": 0,
            "exp": "DEM sinks (cells lower than all their neighbours) create internal drainage that never reaches the outlet. The D8 algorithm assigns flow to the steepest downhill neighbour — at a sink, there is no downhill path, so flow stops. Filling raises sink cells to the level of their lowest pour point, ensuring a connected drainage network.",
            "lec": "L9",
            "topic": "Hydrological Conditioning",
            "diff": 2,
        },
        {
            "q": "What does a flow accumulation raster represent, and how is it used to extract stream networks?",
            "opts": [
                "Each cell's value equals the count of upstream cells that drain through it — cells above a threshold define stream channels",
                "Each cell's value is the total rainfall volume — cells above average rainfall are classified as streams",
                "Each cell stores the distance to the nearest existing stream — low values indicate proximity to water",
                "Each cell's value is the elevation difference from the pour point — negative values indicate streams",
            ],
            "ans": 0,
            "exp": "Flow accumulation counts how many upstream cells contribute flow through each cell, following the D8 flow direction surface. High-accumulation cells are where water concentrates — these define channels. A threshold (e.g., >500 upstream cells) determines the minimum channel size extracted.",
            "lec": "L9",
            "topic": "Flow Accumulation",
            "diff": 2,
        },
        {
            "q": "In Multi-Criteria Evaluation (MCE), site A ranks first with the original weights. When one weight changes from 0.20 to 0.25, site C becomes first. What should the engineer do?",
            "opts": [
                "Conduct formal sensitivity analysis across plausible weight ranges and report which sites are robustly ranked",
                "Accept site C because it responds best to the most important criterion",
                "Average the two rankings and select whichever site has the higher average rank",
                "Reject MCE entirely because the results are unstable and unreliable",
            ],
            "ans": 0,
            "exp": "Weight sensitivity is inherent to additive MCE. Professional practice requires sensitivity analysis: test rankings across a range of plausible weights, identify robust results (sites that rank consistently regardless of weight variation), and transparently document the rationale for final weight choices.",
            "lec": "L10",
            "topic": "MCE Sensitivity Analysis",
            "diff": 3,
        },
        {
            "q": "An MCE scores a landfill site as [0.9, 0.6, 0.7, 0.8] on four criteria with weights [0.3, 0.25, 0.2, 0.25]. What is the composite score?",
            "opts": [
                "0.76 — calculated as (0.9×0.3) + (0.6×0.25) + (0.7×0.2) + (0.8×0.25)",
                "0.75 — the simple average of the four scores",
                "0.3024 — the product of all four scores multiplied together",
                "0.90 — the maximum score across all criteria determines the composite",
            ],
            "ans": 0,
            "exp": "Additive MCE: composite = Σ(score_i × weight_i) = (0.9×0.3) + (0.6×0.25) + (0.7×0.2) + (0.8×0.25) = 0.27 + 0.15 + 0.14 + 0.20 = 0.76. This is a weighted sum, not a simple average or product. The weights must sum to 1.0.",
            "lec": "L10",
            "topic": "MCE Weighted Sum Calculation",
            "diff": 2,
        },
        {
            "q": "What are cascading infrastructure failures, and why does GIS help identify them?",
            "opts": [
                "Failure of one system triggers failures in dependent systems — GIS maps interdependency networks to find critical single points of failure",
                "Sequential building collapses along a street during an earthquake — GIS predicts the collapse propagation order",
                "Errors propagating through multiple GIS overlay operations — each additional analysis layer compounds uncertainty",
                "Data corruption spreading through linked GIS databases — regular backups prevent data cascade losses",
            ],
            "ans": 0,
            "exp": "Infrastructure systems are interdependent: power → water pumping → fire-fighting → hospitals. When a critical node fails, cascading effects ripple through dependent systems. GIS can map these dependency networks, identify bottleneck nodes (whose failure disconnects many services), and prioritise hardening investments.",
            "lec": "L10",
            "topic": "Cascading Infrastructure Failures",
            "diff": 2,
        },
        {
            "q": "A catchment delineation in the Port Hills produces watershed boundaries that run through gullies and one catchment appears to drain uphill. What is the most likely cause?",
            "opts": [
                "The DEM was not hydrologically conditioned (sinks not filled) before running the flow direction algorithm",
                "The catchment delineation algorithm has a known bug in steep terrain above 300 m elevation",
                "The DEM resolution was too high, capturing too much surface detail for the algorithm to handle",
                "The pour point was placed at the ridge top instead of the catchment outlet",
            ],
            "ans": 0,
            "exp": "Unfilled sinks cause incorrect flow routing: water gets 'trapped' in depressions and the D8 algorithm produces nonsensical flow directions. This makes watershed boundaries cross valleys and produces catchments that appear to drain uphill. The fix: fill sinks with a hydrological conditioning algorithm before computing flow direction.",
            "lec": "L9",
            "topic": "Catchment Delineation Errors",
            "diff": 2,
        },
        {
            "q": "In the D8 flow direction algorithm, why are diagonal neighbours treated differently from cardinal (N/S/E/W) neighbours?",
            "opts": [
                "Diagonal cells are farther apart (cell_size × √2), so the same elevation drop produces a lower slope — the algorithm accounts for this distance difference",
                "Diagonal neighbours are ignored completely — D8 only considers four cardinal directions",
                "Diagonal neighbours receive double weight because water naturally prefers to flow diagonally",
                "Cardinal and diagonal directions are treated identically in D8 — only elevation matters",
            ],
            "ans": 0,
            "exp": "D8 evaluates slope to all 8 neighbours and routes flow to the steepest one. Diagonal cell centres are farther apart (cell_size × 1.414 vs cell_size for cardinal). The same elevation drop divided by a larger distance gives a lower slope. This means D8 slightly under-routes flow diagonally, which can produce artefacts on smooth terrain.",
            "lec": "L9",
            "topic": "D8 Algorithm Details",
            "diff": 3,
        },
        {
            "q": "A risk assessment map classifies earthquake risk as the product of Hazard × Exposure × Vulnerability. Which GIS data type typically represents each component?",
            "opts": [
                "Hazard: raster (PGA surface); Exposure: vector (building footprints with attributes); Vulnerability: attribute table (fragility curves or building class)",
                "All three components must be raster layers for the multiplication to work",
                "Hazard and Exposure are vector; Vulnerability is always a single numeric constant",
                "Risk assessment does not use GIS — it is a purely statistical calculation",
            ],
            "ans": 0,
            "exp": "Hazard is typically a continuous surface (raster PGA, flood depth). Exposure identifies what is at risk (vector buildings, infrastructure). Vulnerability describes how susceptible each asset is (attributes like building class, age, construction material). GIS integrates all three by extracting raster hazard values at vector asset locations and combining with vulnerability attributes.",
            "lec": "L10",
            "topic": "Risk = Hazard × Exposure × Vulnerability",
            "diff": 2,
        },
    ],
}

# Escape custom question text
for week, questions in CUSTOM.items():
    for q in questions:
        q["q"] = esc(q["q"])
        q["opts"] = [esc(o) for o in q["opts"]]
        q["exp"] = esc(q["exp"])
        q["topic"] = esc(q["topic"])
        q["lec"] = esc(q["lec"])


# ── Quiz metadata ─────────────────────────────────────────────────────────
QUIZ_INFO = {
    1: {
        "title": "Week 1: GIS Foundations &amp; Data Quality",
        "subtitle": "Lectures 1–2 + Lab 1",
        "lectures": "L1 (Why Location Matters) + L2 (Data Quality, Ethics &amp; Professional Practice)",
        "lab": "Lab 1 (Spatial Data &amp; CRS in Python)",
    },
    2: {
        "title": "Week 2: Spatial Data Models &amp; CRS",
        "subtitle": "Lectures 3–4 + Lab 2",
        "lectures": "L3 (Spatial Data Models) + L4 (CRS &amp; Projections)",
        "lab": "Lab 2 (Vector Analysis in Python)",
    },
    3: {
        "title": "Week 3: Spatial Relationships &amp; Vector Analysis",
        "subtitle": "Lectures 5–6 + Lab 3",
        "lectures": "L5 (Spatial Relationships) + L6 (Vector Analysis)",
        "lab": "Lab 3 (Raster Analysis in Python)",
    },
    4: {
        "title": "Week 4: Cartography &amp; Raster Analysis",
        "subtitle": "Lectures 7–8 + Lab 4",
        "lectures": "L7 (Cartography Essentials) + L8 (Raster Analysis)",
        "lab": "Lab 4 (QGIS Map Production)",
    },
    5: {
        "title": "Week 5: Hydrological Analysis &amp; Risk Assessment",
        "subtitle": "Lectures 9–10",
        "lectures": "L9 (Hydrological Analysis) + L10 (Risk Assessment)",
        "lab": "Revision &amp; synthesis (no lab)",
    },
}


# ── CSS ────────────────────────────────────────────────────────────────────
CSS = """
*{box-sizing:border-box;}
body{font-family:'Segoe UI',Arial,sans-serif;max-width:900px;margin:40px auto;
     padding:0 24px;color:#1a1a2e;background:#f5f7fa;}
h1{color:#0f3460;border-bottom:3px solid #00b4d8;padding-bottom:10px;margin-bottom:6px;}
.subtitle{color:#445;font-size:0.95em;margin-bottom:16px;}
.intro{color:#445;font-size:0.93em;margin-bottom:12px;line-height:1.6;}
.meta-bar{display:flex;flex-wrap:wrap;gap:12px;background:#0f3460;color:white;
          padding:12px 20px;border-radius:8px;margin-bottom:16px;font-size:0.88em;}
.meta-item{display:flex;align-items:center;gap:6px;}
.signoff-info{background:#fff3cd;border-left:4px solid #ffc107;padding:14px 18px;
              border-radius:0 8px 8px 0;margin-bottom:20px;font-size:0.92em;line-height:1.5;}
.start-btn{display:block;margin:24px auto;padding:14px 48px;font-size:1.1em;
           background:#00b4d8;color:white;border:none;border-radius:8px;
           cursor:pointer;font-weight:bold;transition:background 0.2s;}
.start-btn:hover{background:#0090b0;}
.attempt-bar{text-align:center;color:#556;font-size:0.9em;margin-bottom:12px;
             padding:8px;background:#e8f0fe;border-radius:6px;}
.progress-wrap{position:sticky;top:0;background:#f5f7fa;padding:8px 0 6px;z-index:10;
               border-bottom:1px solid #dde;}
.progress-bar-outer{background:#dde2e8;border-radius:10px;height:8px;}
.progress-bar-inner{background:#00b4d8;height:8px;border-radius:10px;
                    transition:width 0.4s;width:0%;}
.progress-info{display:flex;justify-content:space-between;font-size:0.82em;
               color:#667;margin-top:3px;}
.q-block{background:white;border-radius:10px;padding:20px 24px;margin-bottom:16px;
          box-shadow:0 1px 4px rgba(0,0,0,0.09);border-left:4px solid #dee2e6;
          transition:border-color 0.3s;}
.q-block.q-correct{border-left-color:#28a745;}
.q-block.q-wrong{border-left-color:#dc3545;}
.q-header{display:flex;justify-content:space-between;align-items:flex-start;
          margin-bottom:10px;flex-wrap:wrap;gap:6px;}
.q-num{background:#0f3460;color:white;padding:2px 10px;border-radius:12px;
        font-size:0.85em;font-weight:bold;white-space:nowrap;}
.badges{display:flex;gap:6px;flex-wrap:wrap;}
.badge{padding:2px 9px;border-radius:10px;font-size:0.78em;font-weight:bold;}
.b-easy{background:#d4edda;color:#155724;}
.b-mod{background:#fff3cd;color:#856404;}
.b-hard{background:#f8d7da;color:#721c24;}
.b-lec{background:#e8f0fe;color:#0f3460;}
.q-text{font-size:1.02em;margin-bottom:14px;line-height:1.55;}
.opt{padding:10px 14px;margin:5px 0;border-radius:7px;cursor:pointer;
     border:1.5px solid #dee2e6;transition:all 0.15s;font-size:0.96em;line-height:1.4;}
.opt:hover:not(.locked){background:#e8f7fd;border-color:#00b4d8;}
.o-correct{background:#d4edda!important;border-color:#28a745!important;font-weight:500;}
.o-wrong{background:#f8d7da!important;border-color:#dc3545!important;}
.locked{cursor:default;pointer-events:none;}
.explanation{background:#e8f4fd;border-left:4px solid #00b4d8;padding:12px 16px;
             margin-top:14px;border-radius:0 8px 8px 0;font-size:0.91em;
             line-height:1.55;display:none;}
.result-panel{border-radius:12px;padding:28px 32px;margin-top:32px;text-align:center;
              display:none;}
.r-pass{background:linear-gradient(135deg,#28a745,#20c997);color:white;}
.r-fail{background:linear-gradient(135deg,#495057,#6c757d);color:white;}
.result-panel h2{margin:0 0 8px;font-size:1.8em;}
.r-score{font-size:1.4em;margin-bottom:16px;}
.r-msg{font-size:1em;margin-bottom:16px;line-height:1.6;}
.signoff-box{background:rgba(255,255,255,0.15);border:2px dashed rgba(255,255,255,0.5);
             padding:16px 20px;border-radius:8px;margin-top:16px;font-size:0.95em;
             line-height:1.6;}
.retry-btn{display:inline-block;padding:12px 36px;font-size:1.05em;
           background:white;color:#1a1a2e;border:none;border-radius:8px;
           cursor:pointer;font-weight:bold;margin-top:16px;transition:background 0.2s;}
.retry-btn:hover{background:#f0f4f8;}
.footer{text-align:center;color:#999;font-size:0.8em;margin-top:40px;padding-top:20px;
        border-top:1px solid #ddd;}
#quiz-area{display:none;}
.input-group{margin:16px auto;max-width:420px;text-align:left;}
.input-group label{display:block;font-size:0.88em;color:#556;margin-bottom:4px;font-weight:600;}
.input-group input{width:100%;padding:10px 14px;border:1.5px solid #dee2e6;border-radius:7px;
                    font-size:1em;margin-bottom:14px;font-family:inherit;}
.input-group input:focus{outline:none;border-color:#00b4d8;box-shadow:0 0 0 3px rgba(0,180,216,0.15);}
.qr-area{margin-top:20px;}
.qr-area img{display:block;margin:12px auto;border:2px solid rgba(255,255,255,0.3);border-radius:8px;
             background:white;padding:4px;}
.dl-btn{display:none;padding:12px 36px;font-size:1.05em;background:white;color:#0f3460;
        border:none;border-radius:8px;cursor:pointer;font-weight:bold;margin-top:12px;
        text-decoration:none;transition:background 0.2s;}
.dl-btn:hover{background:#e8f0fe;}
"""


# ── JavaScript template ────────────────────────────────────────────────────
JS_TEMPLATE = r"""
const POOL=%%POOL%%;
const N=%%N%%;
const PASS=%%PASS%%;
const WEEK=%%WEEK%%;
const QTITLE=%%QTITLE%%;
let qs=[],answered=0,correct=0,attempts=0;
let studentName='',studentId='';

function shuffle(a){for(let i=a.length-1;i>0;i--){const j=Math.floor(Math.random()*(i+1));[a[i],a[j]]=[a[j],a[i]];}return a;}

function validateAndStart(){
  studentName=document.getElementById('student-name').value.trim();
  studentId=document.getElementById('student-id').value.trim();
  document.getElementById('input-err').textContent='';
  if(studentName)document.getElementById('student-name').disabled=true;
  if(studentId)document.getElementById('student-id').disabled=true;
  startQuiz();
}

function startQuiz(){
  attempts++;answered=0;correct=0;
  const pool=POOL.map(q=>({...q,opts:[...q.opts]}));
  shuffle(pool);
  qs=pool.slice(0,N);
  qs.forEach(q=>{
    const ct=q.opts[q.ans];
    shuffle(q.opts);
    q.si=q.opts.indexOf(ct);
  });
  document.getElementById('start-area').style.display='none';
  document.getElementById('quiz-area').style.display='block';
  document.getElementById('result-panel').style.display='none';
  document.getElementById('qr-section').style.display='none';
  document.getElementById('attempt-num').textContent=attempts;
  render();
  updateProg();
  window.scrollTo({top:0,behavior:'smooth'});
}

function render(){
  const c=document.getElementById('questions');
  c.innerHTML='';
  qs.forEach((q,i)=>{
    const dc=q.diff<=1?'b-easy':q.diff<=2?'b-mod':'b-hard';
    const dl=q.diff<=1?'Easy':q.diff<=2?'Moderate':'Hard';
    let h='<div class="q-block" id="q'+i+'">';
    h+='<div class="q-header"><span class="q-num">Q'+(i+1)+'</span>';
    h+='<div class="badges"><span class="badge '+dc+'">'+dl+'</span>';
    h+='<span class="badge b-lec">'+q.lec+'</span></div></div>';
    h+='<div class="q-text">'+q.q+'</div>';
    q.opts.forEach((o,j)=>{
      h+='<div class="opt" data-qi="'+i+'" data-oi="'+j+'" onclick="choose('+i+','+j+',this)">';
      h+='<b>'+'ABCD'[j]+'.</b> '+o+'</div>';
    });
    h+='<div class="explanation" id="exp'+i+'"><strong>Explanation:</strong> '+q.exp+'</div>';
    h+='</div>';
    c.innerHTML+=h;
  });
}

function choose(qi,oi,el){
  const block=document.getElementById('q'+qi);
  if(block.classList.contains('q-correct')||block.classList.contains('q-wrong'))return;
  const q=qs[qi];
  const ok=oi===q.si;
  block.classList.add(ok?'q-correct':'q-wrong');
  block.querySelectorAll('.opt').forEach((o,j)=>{
    o.classList.add('locked');
    if(j===q.si)o.classList.add('o-correct');
    else if(j===oi&&!ok)o.classList.add('o-wrong');
  });
  document.getElementById('exp'+qi).style.display='block';
  answered++;
  if(ok)correct++;
  updateProg();
  if(answered===N)setTimeout(showResult,400);
}

function updateProg(){
  document.getElementById('pb').style.width=(answered/N*100)+'%';
  document.getElementById('p-answered').textContent=answered+' / '+N+' answered';
  document.getElementById('p-correct').textContent=correct+' correct';
}

function showResult(){
  const panel=document.getElementById('result-panel');
  const passed=correct>=PASS;
  panel.className='result-panel '+(passed?'r-pass':'r-fail');
  panel.style.display='block';
  document.getElementById('r-title').textContent=passed?'PASSED':'Not Yet Passed';
  document.getElementById('r-score').textContent=correct+' / '+N;
  if(passed){
    const now=new Date();
    const dateStr=now.toLocaleDateString('en-NZ',{day:'numeric',month:'long',year:'numeric'})+
      ' '+now.toLocaleTimeString('en-NZ',{hour:'2-digit',minute:'2-digit'});
    if(studentName&&studentId){
      document.getElementById('r-msg').innerHTML=
        'Well done, <strong>'+studentName+'</strong>! You have passed.<br>Download your sign-off QR below and upload it to Learn.';
      generateQR(now,dateStr);
    } else {
      document.getElementById('r-msg').innerHTML=
        'You passed! To get your sign-off QR code, start a new attempt with your <strong>name</strong> and <strong>University ID</strong> filled in.';
      document.getElementById('qr-section').style.display='none';
    }
  } else {
    document.getElementById('r-msg').innerHTML=
      'You scored <strong>'+correct+'/'+N+'</strong>. You need <strong>'+PASS+'/'+N+'</strong> to pass.<br>'+
      'Review the explanations above, then try again with new questions.';
    document.getElementById('qr-section').style.display='none';
  }
  panel.scrollIntoView({behavior:'smooth',block:'start'});
}

function generateQR(now,dateStr){
  if(typeof QRCode==='undefined'){
    document.getElementById('r-msg').innerHTML+=
      '<br><br><strong style="color:#ffc107;">QR library could not be loaded.</strong><br>'+
      'Check your internet connection and refresh the page to try again.';
    return;
  }
  const iso=now.toISOString();
  const qrData='ENCN205|Week'+WEEK+'|'+studentName+'|'+studentId+'|'+correct+'/'+N+'|'+iso;
  const W=460,H=580,QS=220;
  const canvas=document.createElement('canvas');
  canvas.width=W;canvas.height=H;
  const ctx=canvas.getContext('2d');

  ctx.fillStyle='#ffffff';ctx.fillRect(0,0,W,H);
  ctx.fillStyle='#0f3460';ctx.fillRect(0,0,W,56);
  ctx.fillStyle='#ffffff';ctx.font='bold 19px "Segoe UI",Arial,sans-serif';
  ctx.textAlign='center';ctx.fillText('ENCN205 GIS Quiz Sign-Off',W/2,37);

  ctx.fillStyle='#1a1a2e';ctx.font='bold 15px "Segoe UI",Arial,sans-serif';
  ctx.fillText(QTITLE,W/2,84);
  ctx.font='14px "Segoe UI",Arial,sans-serif';ctx.fillStyle='#445';ctx.textAlign='left';
  const x=32;let y=114;const gap=24;
  ctx.fillText('Name:  '+studentName,x,y);y+=gap;
  ctx.fillText('ID:       '+studentId,x,y);y+=gap;
  ctx.fillStyle='#28a745';ctx.font='bold 14px "Segoe UI",Arial,sans-serif';
  ctx.fillText('Score:  '+correct+'/'+N+'  — PASSED',x,y);y+=gap;
  ctx.fillStyle='#445';ctx.font='14px "Segoe UI",Arial,sans-serif';
  ctx.fillText('Date:   '+dateStr,x,y);y+=gap;
  ctx.fillText('Attempt: #'+attempts,x,y);

  try{
    const qrCanvas=document.createElement('canvas');
    QRCode.toCanvas(qrCanvas,qrData,{width:QS,margin:2,color:{dark:'#0f3460',light:'#ffffff'}},function(err){
      if(err){console.error(err);return;}
      ctx.drawImage(qrCanvas,(W-QS)/2,240);
      ctx.fillStyle='#0f3460';ctx.fillRect(0,H-44,W,44);
      ctx.fillStyle='#aabbc8';ctx.font='11px "Segoe UI",Arial,sans-serif';ctx.textAlign='center';
      ctx.fillText('University of Canterbury | Te Whare Wānanga o Waitaha',W/2,H-18);

      const dataUrl=canvas.toDataURL('image/png');
      const img=document.getElementById('qr-img');
      img.src=dataUrl;img.style.display='block';
      const dl=document.getElementById('dl-btn');
      dl.href=dataUrl;
      dl.download='ENCN205_Week'+WEEK+'_'+studentId+'.png';
      dl.style.display='inline-block';
      document.getElementById('qr-section').style.display='block';
    });
  }catch(e){
    console.error(e);
    document.getElementById('r-msg').innerHTML+=
      '<br><br><strong style="color:#ffc107;">QR generation failed.</strong> Refresh and try again.';
  }
}

function newAttempt(){
  window.scrollTo({top:0,behavior:'smooth'});
  setTimeout(startQuiz,300);
}
"""


def build_quiz_html(week, pool, info):
    pool_json = json.dumps(pool, ensure_ascii=False)
    pool_json = pool_json.replace("</script>", "<\\/script>")

    title_json = json.dumps(info["title"].replace("&amp;", "&"), ensure_ascii=False)

    js = JS_TEMPLATE.replace("%%POOL%%", pool_json)
    js = js.replace("%%N%%", str(QUESTIONS_PER_ATTEMPT))
    js = js.replace("%%PASS%%", str(PASS_MARK))
    js = js.replace("%%WEEK%%", str(week))
    js = js.replace("%%QTITLE%%", title_json)

    lines = []
    lines.append(f'<!DOCTYPE html><html lang="en"><head>')
    lines.append(f'<meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">')
    lines.append(f'<title>ENCN205 Weekly Quiz — {info["title"]}</title>')
    lines.append(f'<style>{CSS}</style>')
    lines.append(f'<script>{QRLIB_JS}</'
                 f'script>')
    lines.append(f'</head><body>')

    lines.append(f'<h1>ENCN205 GIS Component — Weekly Sign-Off Quiz</h1>')
    lines.append(f'<div class="subtitle">{info["title"]}</div>')

    lines.append(f'<div class="meta-bar">')
    lines.append(f'<div class="meta-item">\U0001f4d6 {info["lectures"]}</div>')
    lines.append(f'<div class="meta-item">\U0001f4bb {info["lab"]}</div>')
    lines.append(f'<div class="meta-item">❓ {QUESTIONS_PER_ATTEMPT} questions per attempt</div>')
    lines.append(f'<div class="meta-item">✅ Pass mark: {PASS_MARK}/{QUESTIONS_PER_ATTEMPT}</div>')
    lines.append(f'</div>')

    lines.append(f'<div class="signoff-info">')
    lines.append(f'<strong>Sign-Off Activity (2.5% of course)</strong><br>')
    lines.append(f'Complete this quiz with a score of {PASS_MARK}/{QUESTIONS_PER_ATTEMPT} or higher. '
                 f'You may attempt the quiz as many times as you need — each attempt selects '
                 f'{QUESTIONS_PER_ATTEMPT} new random questions from a pool of {len(pool)}. '
                 f'Once you pass, download the QR code and upload it to the Learn course page.')
    lines.append(f'</div>')

    lines.append(f'<div class="intro">')
    lines.append(f'This quiz covers: <strong>{info["lectures"]}</strong> and <strong>{info["lab"]}</strong>. '
                 f'Questions and answer options are randomised each attempt. '
                 f'After answering each question, you will see immediate feedback with an explanation.')
    lines.append(f'</div>')

    # Start area with name/ID inputs
    lines.append(f'<div id="start-area">')
    lines.append(f'<div class="input-group">')
    lines.append(f'<label for="student-name">Full Name</label>')
    lines.append(f'<input type="text" id="student-name" placeholder="e.g. Jane Smith" autocomplete="name">')
    lines.append(f'<label for="student-id">University ID</label>')
    lines.append(f'<input type="text" id="student-id" placeholder="e.g. 12345678" autocomplete="off">')
    lines.append(f'<div id="input-err" style="color:#dc3545;font-size:0.88em;margin-bottom:8px;min-height:1.2em;"></div>')
    lines.append(f'</div>')
    lines.append(f'<button class="start-btn" onclick="validateAndStart()">Begin Quiz</button>')
    lines.append(f'</div>')

    # Quiz area (hidden until started)
    lines.append(f'<div id="quiz-area">')
    lines.append(f'<div class="attempt-bar">Attempt #<span id="attempt-num">1</span></div>')
    lines.append(f'<div class="progress-wrap">')
    lines.append(f'<div class="progress-bar-outer"><div class="progress-bar-inner" id="pb"></div></div>')
    lines.append(f'<div class="progress-info"><span id="p-answered">0 / {QUESTIONS_PER_ATTEMPT} answered</span>'
                 f'<span id="p-correct">0 correct</span></div>')
    lines.append(f'</div>')
    lines.append(f'<div id="questions"></div>')

    # Result panel
    lines.append(f'<div id="result-panel" class="result-panel">')
    lines.append(f'<h2 id="r-title"></h2>')
    lines.append(f'<div class="r-score" id="r-score"></div>')
    lines.append(f'<div class="r-msg" id="r-msg"></div>')
    lines.append(f'<div id="qr-section" class="qr-area" style="display:none;">')
    lines.append(f'<img id="qr-img" alt="Sign-off QR code" style="display:none;max-width:460px;width:100%;">')
    lines.append(f'<a id="dl-btn" class="dl-btn" style="display:none;">Download Sign-Off PNG</a>')
    lines.append(f'</div>')
    lines.append(f'<button class="retry-btn" onclick="newAttempt()">Try Again (New Questions)</button>')
    lines.append(f'</div>')

    lines.append(f'</div>')  # quiz-area

    lines.append(f'<div class="footer">')
    lines.append(f'ENCN205 Applied Data Analysis for Civil and Natural Systems | University of Canterbury')
    lines.append(f'<br>Weekly Sign-Off Quiz — Week {week} | Question pool: {len(pool)} questions')
    lines.append(f'</div>')

    lines.append(f'<script>{js}</script>')
    lines.append(f'</body></html>')

    return '\n'.join(lines)


# ── Generate all quizzes ──────────────────────────────────────────────────
print()
for week in range(1, 6):
    pool = bank_by_week[week] + CUSTOM[week]
    info = QUIZ_INFO[week]
    html_content = build_quiz_html(week, pool, info)
    path = f"Assessment/Weekly_Quiz_Week{week}.html"
    with open(path, "w", encoding="utf-8") as f:
        f.write(html_content)

    bank_count = len(bank_by_week[week])
    custom_count = len(CUSTOM[week])
    print(f"Week {week}: {path}")
    print(f"  {info['title']}")
    print(f"  Pool: {len(pool)} questions ({bank_count} bank + {custom_count} lab/custom)")
    diff_counts = {1: 0, 2: 0, 3: 0}
    for q in pool:
        diff_counts[q["diff"]] = diff_counts.get(q["diff"], 0) + 1
    print(f"  Difficulty: Easy={diff_counts.get(1,0)} Moderate={diff_counts.get(2,0)} Hard={diff_counts.get(3,0)}")
    print()

print("All 5 weekly quizzes generated successfully.")
print(f"Pass mark: {PASS_MARK}/{QUESTIONS_PER_ATTEMPT}")
print(f"Students may attempt each quiz unlimited times.")
