"""
Build the ENCN205 Study Tool — a self-contained HTML quiz app.

Reads ENCN205_Question_Bank.csv + custom lab questions, embeds all as JSON.
Each session randomly samples 20 questions across all lectures and labs,
presents interactive MCQ with instant feedback, and gives a final mark.

Output: Assessment/ENCN205_Study_Tool.html
"""

import csv
import json
import html
import sys
import io
import os

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
os.makedirs("Assessment", exist_ok=True)

CSV_PATH = "ENCN205_Question_Bank.csv"
TOTAL = 20

OLD_TO_NEW = {1: 1, 10: 2, 2: 3, 3: 4, 4: 5, 5: 6, 6: 8, 7: 9, 8: 10, 9: 7}
BANK_TO_WEEK = {1: 1, 10: 1, 2: 2, 3: 2, 4: 3, 5: 3, 9: 4, 6: 4, 7: 5, 8: 5}


def esc(text):
    return html.escape(str(text), quote=True)


# ── Load question bank ────────────────────────────────────────────────────────
questions = []
with open(CSV_PATH, encoding="utf-8-sig") as f:
    reader = csv.DictReader(f)
    for row in reader:
        old_lec = int(row["lecture"])
        new_lec = OLD_TO_NEW.get(old_lec, old_lec)
        questions.append(
            {
                "lecture": new_lec,
                "source": f"L{new_lec}",
                "week": BANK_TO_WEEK[old_lec],
                "topic": esc(row["topic"].strip()),
                "difficulty": int(row["difficulty"]),
                "question": esc(row["question"].strip()),
                "options": {
                    "a": esc(row["a"].strip()),
                    "b": esc(row["b"].strip()),
                    "c": esc(row["c"].strip()),
                    "d": esc(row["d"].strip()),
                },
                "answer": row["answer"].strip().lower(),
                "explanation": esc(row.get("explanation", "").strip()),
            }
        )

print(f"Loaded {len(questions)} questions from {CSV_PATH}")

# ── Custom lab questions ──────────────────────────────────────────────────────
CUSTOM_ALL = [
    # Lab 1
    {"q":"In GeoPandas, which function is used to read spatial data files such as GeoPackage, Shapefile, or GeoJSON?","opts":{"a":"gpd.read_file()","b":"pd.read_csv()","c":"gpd.load_data()","d":"gpd.open_spatial()"},"ans":"a","src":"Lab 1","topic":"Python GIS: Reading Data","diff":1,"expl":"gpd.read_file() is the standard GeoPandas function for reading any vector spatial data format."},
    {"q":"You have a pandas DataFrame with 'easting' and 'northing' columns in NZTM2000 coordinates. Which approach correctly creates a GeoDataFrame?","opts":{"a":"gpd.GeoDataFrame(df, geometry=gpd.points_from_xy(df.easting, df.northing), crs='EPSG:2193')","b":"gpd.GeoDataFrame(df, geometry='easting', crs='EPSG:4326')","c":"gpd.read_file(df, x='easting', y='northing')","d":"df.set_geometry(Point(df.easting, df.northing))"},"ans":"a","src":"Lab 1","topic":"Python GIS: Creating GeoDataFrames","diff":2,"expl":"gpd.points_from_xy() converts coordinate columns to Point geometries, and crs='EPSG:2193' declares the NZTM2000 coordinate system."},
    {"q":"What is the critical difference between set_crs() and to_crs() in GeoPandas?","opts":{"a":"set_crs() declares the CRS without changing coordinates; to_crs() mathematically transforms coordinates to a new CRS","b":"set_crs() is for projected CRS only; to_crs() is for geographic CRS only","c":"They are identical — both reproject the data to a new coordinate system","d":"set_crs() is deprecated and should not be used in modern GeoPandas"},"ans":"a","src":"Lab 1","topic":"Python GIS: CRS Management","diff":2,"expl":"set_crs() only labels the data with a CRS; to_crs() actually recalculates all coordinates into the target system."},
    {"q":"What is the EPSG code for NZTM2000, New Zealand's standard projected coordinate system?","opts":{"a":"EPSG:2193","b":"EPSG:4326","c":"EPSG:4167","d":"EPSG:32759"},"ans":"a","src":"Lab 1","topic":"Python GIS: CRS Codes","diff":1,"expl":"EPSG:2193 is the code for New Zealand Transverse Mercator 2000 (NZTM2000)."},
    {"q":"Which modern spatial data format is recommended over Shapefiles for engineering GIS projects?","opts":{"a":"GeoPackage (.gpkg) — single file, no field name limits, supports multiple layers","b":"GeoJSON — text-based and human-readable, works natively in all GIS software","c":"CSV — universal spreadsheet compatibility and smallest file size","d":"KML — designed for Google Earth and supports 3D visualisation"},"ans":"a","src":"Lab 1","topic":"Spatial Data Formats","diff":1,"expl":"GeoPackage is a modern, open-standard format that overcomes Shapefile limitations (10-char field names, multi-file format, 2GB size limit)."},
    {"q":"A student calculates the distance between two borehole points using .distance() while the data is in WGS84 (EPSG:4326) and gets a result of 0.0087. Why is this not useful for engineering?","opts":{"a":"The result is in degrees, not metres — distances in a geographic CRS have no consistent physical meaning","b":"The .distance() function does not work with geographic coordinate systems at all","c":"The result should be multiplied by 111,000 to convert degrees to metres exactly","d":"The calculation is incorrect because WGS84 only supports polygon geometry"},"ans":"a","src":"Lab 1","topic":"CRS and Distance Calculations","diff":2,"expl":"WGS84 uses degrees as units. The .distance() method computes Euclidean distance in CRS units, so the result is in degrees, not metres."},
    # Lab 2
    {"q":"Which GeoPandas function performs a spatial join — assigning attributes from one layer to another based on geographic relationships?","opts":{"a":"gpd.sjoin(left_gdf, right_gdf, predicate='within')","b":"left_gdf.merge(right_gdf, on='shared_column')","c":"gpd.overlay(left_gdf, right_gdf, how='intersection')","d":"left_gdf.join(right_gdf, how='spatial')"},"ans":"a","src":"Lab 2","topic":"Spatial Joins in Python","diff":1,"expl":"gpd.sjoin() joins two GeoDataFrames based on spatial predicates like 'within', 'intersects', or 'contains'."},
    {"q":"What is the key difference between a table join (.merge()) and a spatial join (gpd.sjoin())?","opts":{"a":".merge() links records by a shared attribute column; gpd.sjoin() links records by their geographic relationship","b":".merge() is faster but less accurate; gpd.sjoin() is slower but always correct","c":".merge() only works with point features; gpd.sjoin() works with all geometry types","d":"They produce identical results whenever the dataset has both attribute and spatial keys"},"ans":"a","src":"Lab 2","topic":"Join Types","diff":2,"expl":"Table joins match on shared column values; spatial joins match on geometric relationships (intersection, containment, etc.)."},
    {"q":"You create a 50 m buffer around pipes using pipes.geometry.buffer(50) while the data is in NZTM2000 (EPSG:2193). What determines the physical size of this buffer?","opts":{"a":"The CRS units — NZTM2000 uses metres, so buffer(50) creates a 50-metre zone around each pipe","b":"The buffer distance is always interpreted as metres regardless of the CRS","c":"The buffer distance is a percentage of the feature's total length","d":"GeoPandas automatically converts the buffer distance to the correct units"},"ans":"a","src":"Lab 2","topic":"Buffer Analysis","diff":2,"expl":"Buffer distance is in the CRS units. NZTM2000 (EPSG:2193) uses metres, so buffer(50) = 50 metres."},
    {"q":"A spatial join of 200 buildings to 40 statistical areas returns 287 rows instead of 200. What caused the extra rows?","opts":{"a":"Some buildings fall on area boundaries and intersect two areas, creating one row per match (one-to-many join)","b":"The join duplicated the attribute columns, inflating the apparent row count","c":"A CRS mismatch between the two layers caused false matches at incorrect locations","d":"The default join type is 'outer', which automatically includes unmatched rows from both sides"},"ans":"a","src":"Lab 2","topic":"Spatial Join Cardinality","diff":2,"expl":"When a feature intersects multiple features in the other layer, sjoin produces one row per match, increasing the row count."},
    {"q":"What does gpd.clip(buildings, study_area) do?","opts":{"a":"Extracts only the features that fall within the study_area boundary (like a cookie cutter)","b":"Removes the study area boundary from the buildings layer","c":"Merges the buildings and study area into a single combined layer","d":"Calculates the percentage of each building that overlaps the study area"},"ans":"a","src":"Lab 2","topic":"Clip Operation","diff":1,"expl":"gpd.clip() extracts the portion of features that fall within the clip geometry, similar to a cookie cutter."},
    {"q":"In the coastal exposure assessment, the final step grouped at-risk buildings by deprivation category using .groupby().agg(). What does .dissolve() add beyond .groupby()?","opts":{"a":".dissolve() merges both the attributes (aggregation) and the geometries (union) of grouped features into single features per group","b":".dissolve() is identical to .groupby().agg() — it is just a GeoPandas alias","c":".dissolve() only merges geometries without performing any attribute aggregation","d":".dissolve() splits features into smaller pieces based on the group key"},"ans":"a","src":"Lab 2","topic":"Dissolve vs GroupBy","diff":2,"expl":"dissolve() combines groupby aggregation with geometric union, producing one multi-geometry per group."},
    # Lab 3
    {"q":"You created a Boolean flood mask using the expression dem <= 5.0. What type of map algebra operation is this?","opts":{"a":"Local operation — each cell is evaluated independently against the threshold value","b":"Focal operation — the value depends on neighbouring cells in a moving window","c":"Zonal operation — cells are grouped by polygon zones before evaluation","d":"Global operation — the entire raster is considered as a single unit"},"ans":"a","src":"Lab 3","topic":"Map Algebra Types","diff":2,"expl":"Local operations compute each cell independently using only that cell's value(s)."},
    {"q":"You computed slope from a DEM using np.gradient(dem, resolution). Why is the resolution parameter essential?","opts":{"a":"It converts the gradient from 'elevation change per cell' to 'elevation change per metre', giving slope in physically meaningful units","b":"It controls how many neighbouring cells are included in the slope calculation","c":"It resamples the DEM to a finer resolution before computing slope","d":"It is only needed when the DEM is stored in geographic coordinates (degrees)"},"ans":"a","src":"Lab 3","topic":"Slope Computation","diff":2,"expl":"Without the resolution parameter, np.gradient returns change-per-cell. Dividing by cell size (in metres) gives change-per-metre."},
    {"q":"What does np.where(flood_mask, dem, np.nan) return?","opts":{"a":"An array with DEM values where flood_mask is True, and NaN where it is False","b":"An array of all NaN values — np.where always returns the third argument","c":"The row and column indices of all cells where flood_mask is True","d":"An array with NaN where flood_mask is True, and DEM values where it is False"},"ans":"a","src":"Lab 3","topic":"Raster Masking with NumPy","diff":2,"expl":"np.where(condition, x, y) returns x where condition is True, y where False."},
    {"q":"A DEM has a resolution of 50 m. What is the physical area represented by a single cell?","opts":{"a":"2,500 m² (50 m × 50 m)","b":"50 m²","c":"100 m² (50 m + 50 m)","d":"250 m²"},"ans":"a","src":"Lab 3","topic":"Raster Resolution and Area","diff":1,"expl":"Each raster cell is a square with side length equal to the resolution: 50 × 50 = 2,500 m²."},
    {"q":"Zonal statistics computed mean elevation per zone by combining a DEM raster with vector zone polygons. Why is this combination powerful?","opts":{"a":"Rasters represent continuous surfaces efficiently; vectors define meaningful boundaries — combining them enables area-based summary statistics","b":"Rasters and vectors must always be combined because neither data model works on its own","c":"Zonal statistics are only possible when both datasets share the same cell resolution","d":"The vector zones must first be converted to raster format before any statistics can be computed"},"ans":"a","src":"Lab 3","topic":"Zonal Statistics","diff":2,"expl":"Rasters capture continuous spatial variation; vectors define discrete boundaries. Combining them extracts meaningful summaries per zone."},
    # Lab 4
    {"q":"According to Bertin's visual variables, which visual property is most appropriate for representing ordered quantitative data on a map?","opts":{"a":"Value (lightness) — a sequential light-to-dark scheme encodes magnitude and order","b":"Hue — distinct colours (red, blue, green) show magnitude differences most clearly","c":"Shape — different symbols for each value class maximise visual contrast","d":"Orientation — rotating symbols by different angles conveys increasing values"},"ans":"a","src":"Lab 4","topic":"Visual Variables","diff":2,"expl":"Value (lightness) naturally implies order: darker = more. Hue implies categories, not order."},
    {"q":"A map of stormwater pipe condition ratings (1=excellent to 5=failed) uses five distinct hues: red, blue, green, yellow, purple. What is wrong with this colour scheme?","opts":{"a":"Distinct hues imply unordered categories — condition ratings are ordinal and should use a sequential lightness scheme","b":"Five hues are too many — maps should use at most three colours","c":"The specific hues chosen will confuse colour-blind readers","d":"Nothing is wrong — distinct hues are always the best choice for any mapped variable"},"ans":"a","src":"Lab 4","topic":"Colour Schemes for Ordered Data","diff":2,"expl":"Ordinal data should use a sequential scheme (e.g., light to dark) to imply order, not qualitative hues."},
    {"q":"A choropleth map of post-earthquake insurance claims uses Equal Interval classification on highly right-skewed data. What visual problem will this cause?","opts":{"a":"Most features cluster in the lowest class, making the map appear uniformly light with almost no variation visible","b":"The class boundaries will be impossible to compute for skewed distributions","c":"Equal Interval automatically switches to Natural Breaks for skewed data","d":"The map will exaggerate variation by spreading features evenly across all classes"},"ans":"a","src":"Lab 4","topic":"Classification Methods","diff":2,"expl":"With skewed data, Equal Interval puts most values in the first bin — the map looks uniform. Quantile or Natural Breaks better reveals the pattern."},
    {"q":"What essential elements must every professional engineering map include?","opts":{"a":"Title, legend, scale bar, north arrow, data source, and coordinate reference system","b":"A title and colourful symbology — other elements are optional enhancements","c":"A legend only — experienced readers can infer scale and orientation from context","d":"Title, 3D perspective view, and a satellite imagery basemap"},"ans":"a","src":"Lab 4","topic":"Map Elements","diff":1,"expl":"Professional maps require title, legend, scale bar, north arrow, data source, and CRS information."},
    # Synthesis (L9/L10 topics)
    {"q":"Why must DEM sinks be filled before running the D8 flow direction algorithm?","opts":{"a":"Sinks trap water flow and prevent it from reaching the catchment outlet — filling ensures continuous drainage paths","b":"The D8 algorithm crashes when it encounters a sink cell with no lower neighbour","c":"Sinks indicate corrupted or missing elevation data that must be interpolated","d":"Filling sinks is optional — it only improves processing speed, not accuracy"},"ans":"a","src":"L9","topic":"Hydrological Conditioning","diff":2,"expl":"Sinks create cells with no downslope neighbour, trapping flow. Filling them creates continuous drainage paths to the outlet."},
    {"q":"What does a flow accumulation raster represent, and how is it used to extract stream networks?","opts":{"a":"Each cell's value equals the count of upstream cells that drain through it — cells above a threshold define stream channels","b":"Each cell's value is the total rainfall volume — cells above average rainfall are classified as streams","c":"Each cell stores the distance to the nearest existing stream — low values indicate proximity to water","d":"Each cell's value is the elevation difference from the pour point — negative values indicate streams"},"ans":"a","src":"L9","topic":"Flow Accumulation","diff":2,"expl":"Flow accumulation counts how many cells drain through each cell. High values indicate concentrated flow — i.e., stream channels."},
    {"q":"In Multi-Criteria Evaluation (MCE), site A ranks first with the original weights. When one weight changes from 0.20 to 0.25, site C becomes first. What should the engineer do?","opts":{"a":"Conduct formal sensitivity analysis across plausible weight ranges and report which sites are robustly ranked","b":"Accept site C because it responds best to the most important criterion","c":"Average the two rankings and select whichever site has the higher average rank","d":"Reject MCE entirely because the results are unstable and unreliable"},"ans":"a","src":"L10","topic":"MCE Sensitivity Analysis","diff":3,"expl":"Sensitivity analysis tests how robust rankings are to weight changes, identifying which results are stable and which are sensitive."},
    {"q":"An MCE scores a landfill site as [0.9, 0.6, 0.7, 0.8] on four criteria with weights [0.3, 0.25, 0.2, 0.25]. What is the composite score?","opts":{"a":"0.76 — calculated as (0.9×0.3) + (0.6×0.25) + (0.7×0.2) + (0.8×0.25)","b":"0.75 — the simple average of the four scores","c":"0.3024 — the product of all four scores multiplied together","d":"0.90 — the maximum score across all criteria determines the composite"},"ans":"a","src":"L10","topic":"MCE Weighted Sum Calculation","diff":2,"expl":"Weighted sum: (0.9×0.3)+(0.6×0.25)+(0.7×0.2)+(0.8×0.25) = 0.27+0.15+0.14+0.20 = 0.76."},
    {"q":"What are cascading infrastructure failures, and why does GIS help identify them?","opts":{"a":"Failure of one system triggers failures in dependent systems — GIS maps interdependency networks to find critical single points of failure","b":"Sequential building collapses along a street during an earthquake — GIS predicts the collapse propagation order","c":"Errors propagating through multiple GIS overlay operations — each additional analysis layer compounds uncertainty","d":"Data corruption spreading through linked GIS databases — regular backups prevent data cascade losses"},"ans":"a","src":"L10","topic":"Cascading Infrastructure Failures","diff":2,"expl":"Infrastructure networks are interdependent. GIS can spatially model these dependencies to find critical failure points."},
    {"q":"A catchment delineation in the Port Hills produces watershed boundaries that run through gullies and one catchment appears to drain uphill. What is the most likely cause?","opts":{"a":"The DEM was not hydrologically conditioned (sinks not filled) before running the flow direction algorithm","b":"The catchment delineation algorithm has a known bug in steep terrain above 300 m elevation","c":"The DEM resolution was too high, capturing too much surface detail for the algorithm to handle","d":"The pour point was placed at the ridge top instead of the catchment outlet"},"ans":"a","src":"L9","topic":"Catchment Delineation Errors","diff":2,"expl":"Without sink filling, flow direction is incorrect at depressions, producing impossible drainage patterns."},
]

SRC_TO_WEEK = {"Lab 1": 1, "Lab 2": 2, "Lab 3": 3, "Lab 4": 4, "L9": 5, "L10": 5}
for cq in CUSTOM_ALL:
    questions.append({
        "lecture": cq["src"],
        "source": cq["src"],
        "week": SRC_TO_WEEK.get(cq["src"], 5),
        "topic": esc(cq["topic"]),
        "difficulty": cq["diff"],
        "question": esc(cq["q"]),
        "options": {k: esc(v) for k, v in cq["opts"].items()},
        "answer": cq["ans"],
        "explanation": esc(cq.get("expl", "")),
    })

print(f"Total pool: {len(questions)} questions ({len(questions) - len(CUSTOM_ALL)} bank + {len(CUSTOM_ALL)} custom)")

sources = sorted(set(q["source"] for q in questions), key=lambda s: (0 if s.startswith("L") and s[1:].isdigit() else 1, s))
for src in sources:
    n = sum(1 for q in questions if q["source"] == src)
    print(f"  {src:>6}: {n:>3} questions")

questions_json = json.dumps(questions, ensure_ascii=False)

# ── HTML template ─────────────────────────────────────────────────────────────
html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>ENCN205 Study Tool — Exam Preparation</title>
<style>
* {{ box-sizing: border-box; margin: 0; padding: 0; }}

body {{
  font-family: 'Segoe UI', Arial, sans-serif;
  max-width: 900px;
  margin: 0 auto;
  padding: 24px;
  color: #1a1a2e;
  background: #f0f2f5;
}}

/* ── Header ──────────────────────────────────────────────── */
.header {{
  background: linear-gradient(135deg, #0f3460 0%, #16213e 100%);
  color: white;
  padding: 28px 32px;
  border-radius: 12px;
  margin-bottom: 24px;
}}
.header h1 {{ font-size: 1.6em; margin-bottom: 6px; }}
.header .subtitle {{ opacity: 0.85; font-size: 0.95em; }}

/* ── Start screen ────────────────────────────────────────── */
#start-screen {{
  background: white;
  border-radius: 12px;
  padding: 32px;
  box-shadow: 0 2px 8px rgba(0,0,0,0.08);
  text-align: center;
}}
#start-screen h2 {{ color: #0f3460; margin-bottom: 16px; }}
#start-screen p {{ color: #555; margin-bottom: 20px; line-height: 1.6; }}

.btn {{
  display: inline-block;
  padding: 12px 32px;
  border: none;
  border-radius: 8px;
  font-size: 1.05em;
  font-weight: 600;
  cursor: pointer;
  transition: transform 0.1s, box-shadow 0.15s;
}}
.btn:hover {{ transform: translateY(-1px); box-shadow: 0 4px 12px rgba(0,0,0,0.15); }}
.btn-primary {{ background: #00b4d8; color: white; }}
.btn-secondary {{ background: #0f3460; color: white; }}

/* ── Progress bar ────────────────────────────────────────── */
.progress-container {{
  display: flex;
  align-items: center;
  gap: 14px;
  margin-bottom: 20px;
}}
.progress-text {{ font-size: 0.9em; color: #555; white-space: nowrap; font-weight: 600; }}
.progress-track {{
  flex: 1;
  background: #e0e0e0;
  border-radius: 10px;
  height: 10px;
  overflow: hidden;
}}
.progress-fill {{
  background: linear-gradient(90deg, #00b4d8, #0f3460);
  height: 100%;
  border-radius: 10px;
  transition: width 0.4s ease;
  width: 0%;
}}

/* ── Question card ───────────────────────────────────────── */
#quiz-area {{ display: none; }}

.q-card {{
  background: white;
  border-radius: 12px;
  padding: 24px 28px;
  margin-bottom: 20px;
  box-shadow: 0 2px 8px rgba(0,0,0,0.08);
  transition: opacity 0.3s;
}}
.q-top {{
  display: flex;
  justify-content: space-between;
  align-items: center;
  margin-bottom: 14px;
  flex-wrap: wrap;
  gap: 8px;
}}
.q-num {{
  background: #0f3460;
  color: white;
  padding: 3px 12px;
  border-radius: 14px;
  font-size: 0.85em;
  font-weight: bold;
}}
.q-tags {{ display: flex; gap: 8px; align-items: center; flex-wrap: wrap; }}
.badge {{
  padding: 3px 10px;
  border-radius: 10px;
  font-size: 0.78em;
  font-weight: bold;
}}
.diff-1 {{ background: #d4edda; color: #155724; }}
.diff-2 {{ background: #fff3cd; color: #856404; }}
.diff-3 {{ background: #f8d7da; color: #721c24; }}
.lec-tag {{ color: #0f3460; font-size: 0.82em; font-weight: bold; }}

.q-text {{
  font-size: 1.08em;
  line-height: 1.55;
  margin-bottom: 16px;
  color: #1a1a2e;
}}

/* ── Options ─────────────────────────────────────────────── */
.opt {{
  padding: 12px 16px;
  margin: 6px 0;
  border-radius: 8px;
  cursor: pointer;
  border: 2px solid #dee2e6;
  transition: all 0.2s;
  font-size: 0.98em;
  line-height: 1.4;
}}
.opt:hover:not(.locked) {{ background: #e8f7fd; border-color: #00b4d8; }}
.opt.locked {{ cursor: default; }}
.opt.correct {{
  background: #d4edda;
  border-color: #28a745;
}}
.opt.correct::after {{
  content: ' \\2714';
  color: #28a745;
  font-weight: bold;
}}
.opt.wrong {{
  background: #f8d7da;
  border-color: #dc3545;
}}
.opt.wrong::after {{
  content: ' \\2718';
  color: #dc3545;
  font-weight: bold;
}}
.opt.neutral {{
  opacity: 0.55;
}}

/* ── Feedback box ────────────────────────────────────────── */
.feedback {{
  margin-top: 14px;
  padding: 14px 18px;
  border-radius: 8px;
  font-size: 0.93em;
  line-height: 1.5;
  display: none;
}}
.feedback.show {{ display: block; }}
.feedback.fb-correct {{
  background: #e8f8ed;
  border-left: 4px solid #28a745;
  color: #155724;
}}
.feedback.fb-wrong {{
  background: #fef0f0;
  border-left: 4px solid #dc3545;
  color: #721c24;
}}

/* ── Results screen ──────────────────────────────────────── */
#results-screen {{ display: none; }}

.results-card {{
  background: white;
  border-radius: 12px;
  padding: 36px;
  box-shadow: 0 2px 8px rgba(0,0,0,0.08);
  text-align: center;
}}
.score-circle {{
  width: 160px;
  height: 160px;
  border-radius: 50%;
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  margin: 0 auto 24px;
  font-size: 2.4em;
  font-weight: bold;
  color: white;
}}
.score-circle .label {{ font-size: 0.35em; font-weight: 600; opacity: 0.9; }}
.grade-a {{ background: linear-gradient(135deg, #28a745, #20c997); }}
.grade-b {{ background: linear-gradient(135deg, #17a2b8, #00b4d8); }}
.grade-c {{ background: linear-gradient(135deg, #ffc107, #fd7e14); }}
.grade-d {{ background: linear-gradient(135deg, #dc3545, #c82333); }}

.results-details {{ margin: 24px 0; }}
.results-details h3 {{ color: #0f3460; margin-bottom: 12px; }}
.results-grid {{
  display: grid;
  grid-template-columns: repeat(auto-fill, minmax(200px, 1fr));
  gap: 10px;
  text-align: left;
  margin-bottom: 28px;
}}
.result-item {{
  padding: 10px 14px;
  border-radius: 8px;
  font-size: 0.9em;
  display: flex;
  justify-content: space-between;
}}
.result-item.ri-correct {{ background: #e8f8ed; color: #155724; }}
.result-item.ri-wrong {{ background: #fef0f0; color: #721c24; }}

.btn-row {{ display: flex; gap: 12px; justify-content: center; flex-wrap: wrap; }}

/* ── Start screen controls ──────────────────────────────── */
.control-section {{ margin: 18px 0; text-align: center; }}
.control-section h3 {{ color: #0f3460; font-size: 1em; margin-bottom: 10px; }}
.q-count-btns {{ display: flex; gap: 8px; justify-content: center; flex-wrap: wrap; }}
.q-count-btn {{
  padding: 8px 20px; border: 2px solid #dee2e6; border-radius: 8px;
  background: white; cursor: pointer; font-size: 0.95em; font-weight: 600;
  color: #555; transition: all 0.15s;
}}
.q-count-btn:hover {{ border-color: #00b4d8; color: #00b4d8; }}
.q-count-btn.active {{ background: #00b4d8; color: white; border-color: #00b4d8; }}

.week-toggles {{ display: flex; gap: 8px; justify-content: center; flex-wrap: wrap; margin-top: 6px; }}
.week-toggle {{
  padding: 6px 14px; border: 2px solid #dee2e6; border-radius: 8px;
  background: white; cursor: pointer; font-size: 0.85em; font-weight: 600;
  color: #555; transition: all 0.15s;
}}
.week-toggle:hover {{ border-color: #0f3460; }}
.week-toggle.active {{ background: #0f3460; color: white; border-color: #0f3460; }}
.pool-info {{ font-size: 0.82em; color: #888; margin-top: 8px; }}

/* ── Responsive ──────────────────────────────────────────── */
@media (max-width: 600px) {{
  body {{ padding: 12px; }}
  .header {{ padding: 20px; }}
  .header h1 {{ font-size: 1.3em; }}
  .q-card {{ padding: 18px; }}
  .results-card {{ padding: 24px; }}
}}
</style>
</head>
<body>

<div class="header">
  <h1>ENCN205 Study Tool &mdash; Exam Preparation</h1>
  <div class="subtitle">Applied Data Analysis for Civil &amp; Natural Systems &mdash; GIS Component</div>
</div>

<!-- ── Start screen ─────────────────────────────────────── -->
<div id="start-screen">
  <h2>Prepare for your GIS exam</h2>
  <p>
    {len(questions)} questions covering all lectures (L1&ndash;L10) and labs (1&ndash;4).<br>
    Click an answer to see instant feedback with explanations, then review your performance.
  </p>

  <div class="control-section">
    <h3>Number of Questions</h3>
    <div class="q-count-btns">
      <button class="q-count-btn" onclick="setCount(5)">5</button>
      <button class="q-count-btn" onclick="setCount(10)">10</button>
      <button class="q-count-btn active" onclick="setCount(20)">20</button>
      <button class="q-count-btn" onclick="setCount(40)">40</button>
    </div>
  </div>

  <div class="control-section">
    <h3>Topics</h3>
    <div class="week-toggles">
      <button class="week-toggle active" data-week="1" onclick="toggleWeek(this)">Week 1</button>
      <button class="week-toggle active" data-week="2" onclick="toggleWeek(this)">Week 2</button>
      <button class="week-toggle active" data-week="3" onclick="toggleWeek(this)">Week 3</button>
      <button class="week-toggle active" data-week="4" onclick="toggleWeek(this)">Week 4</button>
      <button class="week-toggle active" data-week="5" onclick="toggleWeek(this)">Week 5</button>
    </div>
    <div class="pool-info" id="pool-info">{len(questions)} questions available</div>
  </div>

  <p style="font-size:0.85em;color:#888;margin-bottom:18px;">
    Each session is different &mdash; practice as many times as you like.
  </p>
  <button class="btn btn-primary" onclick="startQuiz()">Start Practice Session</button>
</div>

<!-- ── Quiz area ────────────────────────────────────────── -->
<div id="quiz-area">
  <div class="progress-container">
    <span class="progress-text" id="progress-label">0 / {TOTAL}</span>
    <div class="progress-track"><div class="progress-fill" id="progress-bar"></div></div>
    <span class="progress-text" id="score-label">Score: 0</span>
  </div>
  <div id="questions-container"></div>
</div>

<!-- ── Results screen ───────────────────────────────────── -->
<div id="results-screen">
  <div class="results-card">
    <h2 style="color:#0f3460;margin-bottom:20px;">Quiz Complete!</h2>
    <div class="score-circle" id="score-circle">
      <span id="score-pct"></span>
      <span class="label" id="score-frac"></span>
    </div>
    <p id="score-msg" style="font-size:1.1em;color:#555;margin-bottom:24px;"></p>

    <div class="results-details">
      <h3>Question Summary</h3>
      <div class="results-grid" id="results-grid"></div>
    </div>

    <div class="results-details">
      <h3>Performance by Topic</h3>
      <div id="lecture-breakdown" style="text-align:left;margin-bottom:24px;"></div>
    </div>

    <div class="btn-row">
      <button class="btn btn-primary" onclick="startQuiz()">New Practice Session</button>
      <button class="btn btn-secondary" onclick="reviewQuiz()">Review Answers</button>
    </div>
  </div>
</div>

<div style="text-align:center;color:#999;font-size:0.78em;margin-top:32px;padding-top:16px;border-top:1px solid #ddd;">
  ENCN205 Applied Data Analysis for Civil &amp; Natural Systems &bull; University of Canterbury &bull; Exam Preparation Tool &bull; Pool: {len(questions)} questions
</div>

<script>
const BANK = {questions_json};

const DIFF_LABELS = {{1: 'Easy', 2: 'Moderate', 3: 'Hard'}};
let TOTAL = {TOTAL};
let activeWeeks = new Set([1,2,3,4,5]);

let quiz = [];
let answered = 0;
let score = 0;

function shuffle(arr) {{
  for (let i = arr.length - 1; i > 0; i--) {{
    const j = Math.floor(Math.random() * (i + 1));
    [arr[i], arr[j]] = [arr[j], arr[i]];
  }}
  return arr;
}}

function setCount(n) {{
  TOTAL = n;
  document.querySelectorAll('.q-count-btn').forEach(b => b.classList.remove('active'));
  event.target.classList.add('active');
  updatePoolInfo();
}}

function toggleWeek(btn) {{
  const w = parseInt(btn.dataset.week);
  if (activeWeeks.has(w)) {{
    if (activeWeeks.size <= 1) return;
    activeWeeks.delete(w);
    btn.classList.remove('active');
  }} else {{
    activeWeeks.add(w);
    btn.classList.add('active');
  }}
  updatePoolInfo();
}}

function getFilteredPool() {{
  return BANK.filter(q => activeWeeks.has(q.week));
}}

function updatePoolInfo() {{
  const pool = getFilteredPool();
  const info = document.getElementById('pool-info');
  const cap = Math.min(TOTAL, pool.length);
  info.textContent = pool.length + ' questions available — will sample ' + cap;
}}

function sampleQuiz() {{
  const pool = getFilteredPool();
  const total = Math.min(TOTAL, pool.length);

  const bySrc = {{}};
  pool.forEach(q => {{
    if (!bySrc[q.source]) bySrc[q.source] = [];
    bySrc[q.source].push(q);
  }});

  const sources = Object.keys(bySrc);
  const nSrc = sources.length;
  const base = Math.floor(total / nSrc);
  let remainder = total - base * nSrc;

  const picks = [];
  const srcOrder = shuffle([...sources]);

  for (const src of srcOrder) {{
    const srcPool = shuffle([...bySrc[src]]);
    let take = base + (remainder > 0 ? 1 : 0);
    if (remainder > 0) remainder--;
    take = Math.min(take, srcPool.length);
    picks.push(...srcPool.slice(0, take));
  }}

  return shuffle(picks).slice(0, total);
}}

function startQuiz() {{
  const pool = getFilteredPool();
  if (pool.length === 0) {{ alert('Select at least one week.'); return; }}
  quiz = sampleQuiz();
  answered = 0;
  score = 0;

  document.getElementById('start-screen').style.display = 'none';
  document.getElementById('results-screen').style.display = 'none';
  document.getElementById('quiz-area').style.display = 'block';

  updateProgress();
  renderQuestions();
  window.scrollTo({{top: 0, behavior: 'smooth'}});
}}

function renderQuestions() {{
  const container = document.getElementById('questions-container');
  container.innerHTML = '';

  quiz.forEach((q, idx) => {{
    const num = idx + 1;
    const diffCls = 'diff-' + q.difficulty;
    const diffLabel = DIFF_LABELS[q.difficulty];

    // Shuffle option order so the correct answer isn't always in the same slot
    const origLetters = ['a','b','c','d'];
    const shuffled = shuffle([...origLetters]);
    const displayLetters = ['a','b','c','d'];

    // Store the mapping: which display letter holds the correct answer
    const correctDisplay = displayLetters[shuffled.indexOf(q.answer)];
    q._correctDisplay = correctDisplay;
    q._shuffledOptions = {{}};
    for (let i = 0; i < 4; i++) {{
      q._shuffledOptions[displayLetters[i]] = q.options[shuffled[i]];
    }}
    // Also store the correct answer text for feedback
    q._correctText = q.options[q.answer];

    let html = `
      <div class="q-card" id="qcard-${{num}}">
        <div class="q-top">
          <span class="q-num">Q${{num}}</span>
          <div class="q-tags">
            <span class="badge ${{diffCls}}">${{diffLabel}}</span>
            <span class="lec-tag">${{q.source}}: ${{q.topic}}</span>
          </div>
        </div>
        <div class="q-text">${{q.question}}</div>`;

    for (const L of displayLetters) {{
      html += `<div class="opt" id="opt-${{num}}-${{L}}" data-q="${{num}}" data-val="${{L}}"
                    onclick="choose(${{num}},'${{L}}',${{idx}})">
                 <b>${{L.toUpperCase()}}.</b> ${{q._shuffledOptions[L]}}
               </div>`;
    }}

    html += `<div class="feedback" id="fb-${{num}}"></div>`;
    html += `</div>`;
    container.innerHTML += html;
  }});
}}

function choose(num, chosen, idx) {{
  const card = document.getElementById('qcard-' + num);
  if (card.dataset.answered) return;
  card.dataset.answered = '1';

  const q = quiz[idx];
  const correct = q._correctDisplay;
  const isCorrect = chosen === correct;
  if (isCorrect) score++;
  answered++;

  const letters = ['a','b','c','d'];
  for (const L of letters) {{
    const el = document.getElementById('opt-' + num + '-' + L);
    el.classList.add('locked');
    if (L === correct) {{
      el.classList.add('correct');
    }} else if (L === chosen && !isCorrect) {{
      el.classList.add('wrong');
    }} else {{
      el.classList.add('neutral');
    }}
  }}

  const fb = document.getElementById('fb-' + num);
  const expl = q.explanation ? `<br><br><em>${{q.explanation}}</em>` : '';
  if (isCorrect) {{
    fb.className = 'feedback show fb-correct';
    fb.innerHTML = `<strong>Correct!</strong> ${{correct.toUpperCase()}}. ${{q._correctText}}${{expl}}`;
  }} else {{
    fb.className = 'feedback show fb-wrong';
    fb.innerHTML = `<strong>Incorrect.</strong> You chose ${{chosen.toUpperCase()}}. The correct answer is <strong>${{correct.toUpperCase()}}. ${{q._correctText}}</strong>${{expl}}`;
  }}

  updateProgress();

  if (answered === quiz.length) {{
    setTimeout(showResults, 600);
  }}
}}

function updateProgress() {{
  const t = quiz.length;
  document.getElementById('progress-label').textContent = answered + ' / ' + t;
  document.getElementById('score-label').textContent = 'Score: ' + score;
  document.getElementById('progress-bar').style.width = (answered / t * 100) + '%';
}}

function showResults() {{
  document.getElementById('quiz-area').style.display = 'none';
  document.getElementById('results-screen').style.display = 'block';

  const t = quiz.length;
  const pct = Math.round(score / t * 100);
  document.getElementById('score-pct').textContent = pct + '%';
  document.getElementById('score-frac').textContent = score + ' / ' + t;

  const circle = document.getElementById('score-circle');
  circle.className = 'score-circle';
  if (pct >= 80) {{ circle.classList.add('grade-a'); }}
  else if (pct >= 60) {{ circle.classList.add('grade-b'); }}
  else if (pct >= 40) {{ circle.classList.add('grade-c'); }}
  else {{ circle.classList.add('grade-d'); }}

  let msg = '';
  if (pct >= 90) msg = 'Outstanding! You have an excellent grasp of the material.';
  else if (pct >= 80) msg = 'Great work! You know this content well.';
  else if (pct >= 65) msg = 'Good effort. Review the topics you missed to strengthen your understanding.';
  else if (pct >= 50) msg = 'Keep studying. Focus on the lectures where you lost marks.';
  else msg = 'More revision needed. Try reviewing the lecture notes and attempting another quiz.';
  document.getElementById('score-msg').textContent = msg;

  const grid = document.getElementById('results-grid');
  grid.innerHTML = '';
  quiz.forEach((q, idx) => {{
    const num = idx + 1;
    const card = document.getElementById('qcard-' + num);
    const opts = card.querySelectorAll('.opt');
    let chosen = '';
    opts.forEach(o => {{
      if (o.classList.contains('wrong') || (o.classList.contains('correct') && o.dataset.val === q.answer)) {{
        if (o.classList.contains('wrong')) chosen = o.dataset.val;
      }}
    }});
    const wasCorrect = !chosen || chosen === q.answer;
    const actuallyCorrect = card.querySelector('.opt.wrong') === null;

    const cls = actuallyCorrect ? 'result-item ri-correct' : 'result-item ri-wrong';
    const icon = actuallyCorrect ? '&#10004;' : '&#10008;';
    grid.innerHTML += `<div class="${{cls}}"><span>Q${{num}} &mdash; ${{q.source}}</span><span>${{icon}}</span></div>`;
  }});

  const srcStats = {{}};
  quiz.forEach((q, idx) => {{
    const num = idx + 1;
    if (!srcStats[q.source]) srcStats[q.source] = {{total: 0, correct: 0, topic: q.topic}};
    srcStats[q.source].total++;
    const card = document.getElementById('qcard-' + num);
    if (!card.querySelector('.opt.wrong')) srcStats[q.source].correct++;
  }});

  const breakdown = document.getElementById('lecture-breakdown');
  breakdown.innerHTML = '';
  const sortedSrcs = Object.keys(srcStats).sort((a,b) => {{
    const aIsL = a.match(/^L(\\d+)$/);
    const bIsL = b.match(/^L(\\d+)$/);
    if (aIsL && bIsL) return parseInt(aIsL[1]) - parseInt(bIsL[1]);
    if (aIsL) return -1;
    if (bIsL) return 1;
    return a.localeCompare(b);
  }});
  for (const src of sortedSrcs) {{
    const s = srcStats[src];
    const p = Math.round(s.correct / s.total * 100);
    const barColor = p >= 80 ? '#28a745' : p >= 50 ? '#ffc107' : '#dc3545';
    breakdown.innerHTML += `
      <div style="margin-bottom:10px;">
        <div style="display:flex;justify-content:space-between;font-size:0.9em;margin-bottom:3px;">
          <span><strong>${{src}}</strong>: ${{s.topic}}</span>
          <span>${{s.correct}}/${{s.total}}</span>
        </div>
        <div style="background:#e0e0e0;border-radius:6px;height:8px;overflow:hidden;">
          <div style="background:${{barColor}};height:100%;width:${{p}}%;border-radius:6px;transition:width 0.4s;"></div>
        </div>
      </div>`;
  }}

  window.scrollTo({{top: 0, behavior: 'smooth'}});
}}

function reviewQuiz() {{
  document.getElementById('results-screen').style.display = 'none';
  document.getElementById('quiz-area').style.display = 'block';
  window.scrollTo({{top: 0, behavior: 'smooth'}});
}}
</script>
</body>
</html>
"""

OUT = os.path.join("Assessment", "ENCN205_Study_Tool.html")
with open(OUT, "w", encoding="utf-8") as f:
    f.write(html)

print(f"\nSaved: {OUT}")
print("Open the HTML file in a browser to start studying!")
