"""
Generate the Week 3 formative quiz — 10 MCQ covering Lectures 1-4.
Output: Assessment/Formative_Quiz_Week3_Student.html  (student view, no answers)
        Assessment/Formative_Quiz_Week3_Key.html       (instructor key)
"""
import sys, io, os
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
os.makedirs("Assessment", exist_ok=True)

questions = [
    # L1 — Why Location Matters
    {
        "num": 1, "lecture": 1, "topic": "Why Location Matters",
        "difficulty": "Easy",
        "q": "Which of the following best describes Tobler's First Law of Geography?",
        "opts": [
            ("A", "All geographic features are independent of one another"),
            ("B", "Near things are more related to each other than distant things"),
            ("C", "Geographic relationships are always linear"),
            ("D", "Spatial data always follows a normal distribution"),
        ],
        "answer": "B",
        "explanation": "Tobler's First Law states: 'everything is related to everything else, but near things are more related than distant things.' It is the foundational principle behind spatial autocorrelation, interpolation, and spatial analysis."
    },
    {
        "num": 2, "lecture": 1, "topic": "Why Location Matters",
        "difficulty": "Moderate",
        "q": "A civil engineer wants to determine which buildings in Christchurch are within 500 m of a mapped liquefaction hazard zone. Which GIS capability is being used?",
        "opts": [
            ("A", "Attribute query (WHERE clause on a table)"),
            ("B", "Proximity analysis using spatial relationships"),
            ("C", "Remote sensing classification"),
            ("D", "Tabular join between two databases"),
        ],
        "answer": "B",
        "explanation": "Determining which features are within a specified distance of another feature is a proximity analysis — a fundamentally spatial operation that cannot be performed on a non-spatial table."
    },

    # L2 — Data Quality, Ethics & Professional Practice
    {
        "num": 3, "lecture": 2, "topic": "Data Quality",
        "difficulty": "Moderate",
        "q": "You overlay a flood depth raster (positional accuracy: 90%) with a building footprint layer (positional accuracy: 85%). What is the approximate reliability of the resulting analysis?",
        "opts": [
            ("A", "90% — the more accurate layer dominates"),
            ("B", "87.5% — the average of the two accuracies"),
            ("C", "76.5% — approximately 0.90 x 0.85"),
            ("D", "100% — overlaying two layers does not affect accuracy"),
        ],
        "answer": "C",
        "explanation": "Error propagates multiplicatively through overlay operations: 0.90 x 0.85 = 0.765, meaning the combined output is approximately 76.5% reliable. This is the fundamental principle of error propagation in multi-layer GIS analysis."
    },
    {
        "num": 4, "lecture": 2, "topic": "Data Quality",
        "difficulty": "Moderate",
        "q": "A GIS analyst maps the total number of earthquake-damaged buildings per suburb in Christchurch. A suburb with 5,000 buildings appears darkest on the map, even though its per-building damage rate is below average. What problem does this illustrate?",
        "opts": [
            ("A", "Positional accuracy error from GPS drift"),
            ("B", "Temporal currency — the data is out of date"),
            ("C", "Using raw counts on a choropleth map instead of normalised rates"),
            ("D", "A CRS mismatch between the damage data and suburb boundaries"),
        ],
        "answer": "C",
        "explanation": "This is the choropleth normalisation problem: large zones naturally contain more features and events. Mapping raw counts shows zone size, not the phenomenon of interest. The correct approach is to map damage rate per 100 buildings or per resident."
    },
    {
        "num": 5, "lecture": 2, "topic": "MAUP and Ecological Fallacy",
        "difficulty": "Hard",
        "q": "A study finds that census area units with higher average deprivation scores have more flood-damaged buildings per unit. A policy analyst concludes: 'Deprived individuals are more likely to live in flood-damaged houses.' What logical error has been made?",
        "opts": [
            ("A", "The MAUP scale effect — the result will change at a different spatial scale"),
            ("B", "The ecological fallacy — inferring individual-level behaviour from aggregate-zone data"),
            ("C", "A lineage error — the census data may have been processed incorrectly"),
            ("D", "A temporal currency error — the census and damage data may be from different years"),
        ],
        "answer": "B",
        "explanation": "This is a classic ecological fallacy: inferring individual characteristics from zone-level statistics. High average deprivation in a zone does not mean every damaged building is occupied by a deprived person. Individual-level claims require individual-level data."
    },

    # L3 — Spatial Data Models
    {
        "num": 6, "lecture": 3, "topic": "Spatial Data Models",
        "difficulty": "Easy",
        "q": "A stormwater network is to be stored in GIS. Manholes are stored as points and pipes are stored as lines. What fundamental property must the line features have to support flow direction analysis?",
        "opts": [
            ("A", "Each line must have an associated area attribute"),
            ("B", "Lines must be stored as closed polygons"),
            ("C", "Lines must have a defined start node and end node (topological direction)"),
            ("D", "Lines must be rasterised at 1 m resolution before analysis"),
        ],
        "answer": "C",
        "explanation": "Flow direction analysis requires topological direction — each line feature must have a defined start and end node. Without this, the GIS has no way to determine which direction water flows through the network."
    },
    {
        "num": 7, "lecture": 3, "topic": "Spatial Data Models",
        "difficulty": "Moderate",
        "q": "Which of the following is the main advantage of a raster data model over a vector model for representing a continuous surface such as soil moisture?",
        "opts": [
            ("A", "Raster files are always smaller than equivalent vector files"),
            ("B", "Raster cells can represent variation across a continuous field without requiring explicit boundary definitions"),
            ("C", "Raster data always has higher positional accuracy than vector data"),
            ("D", "Raster data supports topological relationships between features"),
        ],
        "answer": "B",
        "explanation": "Continuous phenomena such as soil moisture, elevation, or temperature do not have discrete boundaries — they vary gradually across space. The raster model represents this as a regular grid of cell values, which is more natural than trying to draw polygon boundaries around continuous gradients."
    },

    # L4 — CRS and Projections
    {
        "num": 8, "lecture": 4, "topic": "CRS and Projections",
        "difficulty": "Easy",
        "q": "A Python function returns an error when calculating the distance between two buildings in Christchurch. The GeoDataFrame is in WGS84 (EPSG:4326). What is the most likely cause of the error?",
        "opts": [
            ("A", "The building footprints are stored as polygons, not points"),
            ("B", "WGS84 uses angular units (degrees), not metric units, so distance calculations are incorrect"),
            ("C", "Christchurch buildings are outside the valid extent of WGS84"),
            ("D", "The GeoDataFrame has too many features for distance calculation"),
        ],
        "answer": "B",
        "explanation": "WGS84 (EPSG:4326) uses angular units (decimal degrees). Distance measured in degrees is not a metric and does not give meaningful results in metres or kilometres. The data must be reprojected to NZTM2000 (EPSG:2193) before calculating metric distances in New Zealand."
    },
    {
        "num": 9, "lecture": 4, "topic": "CRS and Projections",
        "difficulty": "Hard",
        "q": "An engineer uses gdf.set_crs('EPSG:2193') to 'fix' a layer that was loaded without CRS metadata. A colleague says this is wrong. Who is correct and why?",
        "opts": [
            ("A", "The engineer is correct — set_crs() assigns the correct CRS and reprojects the coordinates"),
            ("B", "The colleague is correct — set_crs() assigns CRS metadata only; it does NOT move the coordinates. If the coordinates are not already in EPSG:2193, the data will be wrongly placed."),
            ("C", "Both are wrong — CRS can only be assigned during data creation, not after loading"),
            ("D", "It depends on the Python version — set_crs() behaves differently in geopandas < 0.9"),
        ],
        "answer": "B",
        "explanation": "set_crs() is a metadata-only operation: it tells geopandas what CRS the coordinates are in but does NOT transform the coordinates. If the data is actually in WGS84 but you set_crs('EPSG:2193'), geopandas will misplace every feature by hundreds of metres. Use to_crs() to transform coordinates."
    },
    {
        "num": 10, "lecture": 4, "topic": "CRS and Projections",
        "difficulty": "Moderate",
        "q": "The Christchurch Drainage Datum (CDD) is used for stormwater network design in Christchurch. Following the 2010-2011 earthquake sequence, some benchmarks subsided by up to 0.8 m. What is the engineering implication for GIS data using CDD?",
        "opts": [
            ("A", "All CDD-referenced data must be reprojected to NZTM2000 before use"),
            ("B", "Gravity-fed stormwater pipes designed using pre-earthquake CDD levels may now be incorrectly graded, as the datum relationship has changed"),
            ("C", "CDD data is no longer valid and must be discarded"),
            ("D", "The earthquake had no effect on CDD because it is a horizontal datum"),
        ],
        "answer": "B",
        "explanation": "CDD is a vertical datum. When the land subsided, the absolute height of benchmarks changed relative to sea level and each other. Stormwater pipes graded using pre-earthquake CDD levels may now slope the wrong way or have insufficient gradient, potentially causing flooding. This is a real engineering problem from the Christchurch rebuild."
    },
]

# ── HTML generator ─────────────────────────────────────────────────────────
CSS = """
body{font-family:'Segoe UI',Arial,sans-serif;max-width:860px;margin:40px auto;
     padding:0 24px;color:#1a1a2e;background:#f8f9fa;}
h1{color:#0f3460;border-bottom:3px solid #00b4d8;padding-bottom:10px;}
.meta{color:#667;font-size:0.9em;margin-bottom:24px;}
.q-block{background:white;border-radius:8px;padding:20px 24px;margin-bottom:20px;
          box-shadow:0 1px 4px rgba(0,0,0,0.1);}
.q-header{display:flex;justify-content:space-between;align-items:center;margin-bottom:12px;}
.q-num{background:#0f3460;color:white;padding:2px 10px;border-radius:12px;font-size:0.85em;font-weight:bold;}
.badge{padding:2px 10px;border-radius:10px;font-size:0.8em;font-weight:bold;}
.easy{background:#d4edda;color:#155724;}
.moderate{background:#fff3cd;color:#856404;}
.hard{background:#f8d7da;color:#721c24;}
.lec-tag{color:#0f3460;font-size:0.82em;font-weight:bold;}
.q-text{font-size:1.05em;margin-bottom:14px;line-height:1.5;}
.opt{padding:8px 12px;margin:5px 0;border-radius:6px;cursor:pointer;
     border:1px solid #dee2e6;transition:background 0.15s;}
.opt:hover{background:#e8f7fd;}
.correct{background:#d4edda;border-color:#28a745;}
.wrong{background:#f8d7da;border-color:#dc3545;}
.explanation{background:#e8f4fd;border-left:4px solid #00b4d8;padding:10px 14px;
             margin-top:12px;border-radius:0 6px 6px 0;font-size:0.92em;display:none;}
.answered .explanation{display:block;}
.key-answer{color:#28a745;font-weight:bold;}
.footer{text-align:center;color:#999;font-size:0.8em;margin-top:40px;padding-top:20px;
        border-top:1px solid #ddd;}
.progress{background:#e0e0e0;border-radius:10px;height:8px;margin-bottom:24px;}
.progress-bar{background:#00b4d8;height:8px;border-radius:10px;transition:width 0.3s;width:0%;}
.score-box{background:#0f3460;color:white;padding:14px 20px;border-radius:8px;
           text-align:center;font-size:1.1em;margin-bottom:20px;display:none;}
"""

JS_STUDENT = """
let answered = 0;
const total = """ + str(len(questions)) + """;
function choose(qnum, chosen, correct) {
  const block = document.getElementById('q'+qnum);
  if (block.classList.contains('answered')) return;
  block.classList.add('answered');
  const opts = block.querySelectorAll('.opt');
  opts.forEach(o => {
    if (o.dataset.val === correct) o.classList.add('correct');
    else if (o.dataset.val === chosen) o.classList.add('wrong');
  });
  answered++;
  const pct = Math.round(answered/total*100);
  document.querySelector('.progress-bar').style.width = pct+'%';
  if (answered === total) {
    document.querySelector('.score-box').style.display='block';
  }
}
"""


def make_html(student=True):
    lines = [f"""<!DOCTYPE html><html lang="en"><head>
<meta charset="UTF-8"><title>ENCN205 Formative Quiz — Week 3</title>
<style>{CSS}</style></head><body>"""]
    lines.append('<h1>ENCN205 — Formative Quiz: Week 3</h1>')
    lines.append(f'<div class="meta">Covers: Lectures 1–4 &nbsp;|&nbsp; 10 questions &nbsp;|&nbsp; Ungraded — for self-assessment only &nbsp;|&nbsp; ~10 minutes</div>')

    if student:
        lines.append('<div class="progress"><div class="progress-bar" id="pb"></div></div>')
        lines.append('<div class="score-box">Quiz complete! Review the explanations above to check your understanding.</div>')

    for q in questions:
        diff_cls = q["difficulty"].lower()
        lines.append(f'<div class="q-block" id="q{q["num"]}">')
        lines.append(f'<div class="q-header">')
        lines.append(f'<span class="q-num">Q{q["num"]}</span>')
        lines.append(f'<span><span class="badge {diff_cls}">{q["difficulty"]}</span>&nbsp;&nbsp;<span class="lec-tag">L{q["lecture"]}: {q["topic"]}</span></span>')
        lines.append(f'</div>')
        lines.append(f'<div class="q-text">{q["q"]}</div>')

        for letter, text in q["opts"]:
            if student:
                lines.append(
                    f'<div class="opt" data-val="{letter}" '
                    f'onclick="choose({q["num"]},\'{letter}\',\'{q["answer"]}\')"><b>{letter}.</b> {text}</div>')
            else:
                cls = ' correct' if letter == q["answer"] else ''
                lines.append(f'<div class="opt{cls}"><b>{letter}.</b> {text}' +
                              (' <span class="key-answer">&#10004; CORRECT</span>' if letter == q["answer"] else '') +
                              '</div>')

        lines.append(f'<div class="explanation"><strong>Explanation:</strong> {q["explanation"]}</div>')
        lines.append('</div>')

    lines.append('<div class="footer">ENCN205 Applied Data Analysis for Civil and Natural Systems | University of Canterbury | Formative Quiz — not for submission</div>')

    if student:
        lines.append(f'<script>{JS_STUDENT}</script>')

    lines.append('</body></html>')
    return '\n'.join(lines)


student_html = make_html(student=True)
key_html     = make_html(student=False)

with open("Assessment/Formative_Quiz_Week3_Student.html", "w", encoding="utf-8") as f:
    f.write(student_html)
print("Saved: Assessment/Formative_Quiz_Week3_Student.html")

with open("Assessment/Formative_Quiz_Week3_Key.html", "w", encoding="utf-8") as f:
    f.write(key_html)
print("Saved: Assessment/Formative_Quiz_Week3_Key.html")
