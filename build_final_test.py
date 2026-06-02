"""
Build the ENCN205 GIS Final Test — a timed, self-contained HTML exam.

- 45 random questions from the full pool (question bank + all custom lab questions)
- No answer feedback during the test (no correct/wrong indicators)
- Students can change answers before submitting
- After submission: score as percentage + downloadable PNG with answer table
- Worth 45% of the course
- Designed for 2-hour lab sessions, works fully offline

Output: Assessment/Final_Test_GIS.html
"""

import csv
import json
import html
import sys
import io
import os

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
os.makedirs("Assessment", exist_ok=True)

NUM_QUESTIONS = 45
CSV_PATH = "ENCN205_Question_Bank.csv"
OLD_TO_NEW = {1: 1, 10: 2, 2: 3, 3: 4, 4: 5, 5: 6, 6: 8, 7: 9, 8: 10, 9: 7}


def esc(text):
    return html.escape(str(text), quote=True)


# ── Read question bank ─────────────────────────────────────────────────────
pool = []
with open(CSV_PATH, encoding="utf-8-sig") as f:
    for row in csv.DictReader(f):
        old_lec = int(row["lecture"])
        pool.append({
            "q": esc(row["question"].strip()),
            "opts": [
                esc(row["a"].strip()),
                esc(row["b"].strip()),
                esc(row["c"].strip()),
                esc(row["d"].strip()),
            ],
            "ans": "abcd".index(row["answer"].strip().lower()),
            "lec": f"L{OLD_TO_NEW.get(old_lec, old_lec)}",
            "topic": esc(row["topic"].strip()),
            "diff": int(row["difficulty"]),
        })
print(f"Bank: {len(pool)} questions loaded")


# ── Custom lab questions (same as weekly quizzes) ──────────────────────────
CUSTOM_ALL = [
    # Week 1 — Lab 1
    {"q":"In GeoPandas, which function is used to read spatial data files such as GeoPackage, Shapefile, or GeoJSON?","opts":["gpd.read_file()","pd.read_csv()","gpd.load_data()","gpd.open_spatial()"],"ans":0,"lec":"Lab 1","topic":"Python GIS: Reading Data","diff":1},
    {"q":"You have a pandas DataFrame with 'easting' and 'northing' columns in NZTM2000 coordinates. Which approach correctly creates a GeoDataFrame?","opts":["gpd.GeoDataFrame(df, geometry=gpd.points_from_xy(df.easting, df.northing), crs='EPSG:2193')","gpd.GeoDataFrame(df, geometry='easting', crs='EPSG:4326')","gpd.read_file(df, x='easting', y='northing')","df.set_geometry(Point(df.easting, df.northing))"],"ans":0,"lec":"Lab 1","topic":"Python GIS: Creating GeoDataFrames","diff":2},
    {"q":"What is the critical difference between set_crs() and to_crs() in GeoPandas?","opts":["set_crs() declares the CRS without changing coordinates; to_crs() mathematically transforms coordinates to a new CRS","set_crs() is for projected CRS only; to_crs() is for geographic CRS only","They are identical — both reproject the data to a new coordinate system","set_crs() is deprecated and should not be used in modern GeoPandas"],"ans":0,"lec":"Lab 1","topic":"Python GIS: CRS Management","diff":2},
    {"q":"What is the EPSG code for NZTM2000, New Zealand's standard projected coordinate system?","opts":["EPSG:2193","EPSG:4326","EPSG:4167","EPSG:32759"],"ans":0,"lec":"Lab 1","topic":"Python GIS: CRS Codes","diff":1},
    {"q":"Which modern spatial data format is recommended over Shapefiles for engineering GIS projects?","opts":["GeoPackage (.gpkg) — single file, no field name limits, supports multiple layers","GeoJSON — text-based and human-readable, works natively in all GIS software","CSV — universal spreadsheet compatibility and smallest file size","KML — designed for Google Earth and supports 3D visualisation"],"ans":0,"lec":"Lab 1","topic":"Spatial Data Formats","diff":1},
    {"q":"A student calculates the distance between two borehole points using .distance() while the data is in WGS84 (EPSG:4326) and gets a result of 0.0087. Why is this not useful for engineering?","opts":["The result is in degrees, not metres — distances in a geographic CRS have no consistent physical meaning","The .distance() function does not work with geographic coordinate systems at all","The result should be multiplied by 111,000 to convert degrees to metres exactly","The calculation is incorrect because WGS84 only supports polygon geometry"],"ans":0,"lec":"Lab 1","topic":"CRS and Distance Calculations","diff":2},
    # Week 2 — Lab 2
    {"q":"Which GeoPandas function performs a spatial join — assigning attributes from one layer to another based on geographic relationships?","opts":["gpd.sjoin(left_gdf, right_gdf, predicate='within')","left_gdf.merge(right_gdf, on='shared_column')","gpd.overlay(left_gdf, right_gdf, how='intersection')","left_gdf.join(right_gdf, how='spatial')"],"ans":0,"lec":"Lab 2","topic":"Spatial Joins in Python","diff":1},
    {"q":"What is the key difference between a table join (.merge()) and a spatial join (gpd.sjoin())?","opts":[".merge() links records by a shared attribute column; gpd.sjoin() links records by their geographic relationship",".merge() is faster but less accurate; gpd.sjoin() is slower but always correct",".merge() only works with point features; gpd.sjoin() works with all geometry types","They produce identical results whenever the dataset has both attribute and spatial keys"],"ans":0,"lec":"Lab 2","topic":"Join Types","diff":2},
    {"q":"You create a 50 m buffer around pipes using pipes.geometry.buffer(50) while the data is in NZTM2000 (EPSG:2193). What determines the physical size of this buffer?","opts":["The CRS units — NZTM2000 uses metres, so buffer(50) creates a 50-metre zone around each pipe","The buffer distance is always interpreted as metres regardless of the CRS","The buffer distance is a percentage of the feature's total length","GeoPandas automatically converts the buffer distance to the correct units"],"ans":0,"lec":"Lab 2","topic":"Buffer Analysis","diff":2},
    {"q":"A spatial join of 200 buildings to 40 statistical areas returns 287 rows instead of 200. What caused the extra rows?","opts":["Some buildings fall on area boundaries and intersect two areas, creating one row per match (one-to-many join)","The join duplicated the attribute columns, inflating the apparent row count","A CRS mismatch between the two layers caused false matches at incorrect locations","The default join type is 'outer', which automatically includes unmatched rows from both sides"],"ans":0,"lec":"Lab 2","topic":"Spatial Join Cardinality","diff":2},
    {"q":"What does gpd.clip(buildings, study_area) do?","opts":["Extracts only the features that fall within the study_area boundary (like a cookie cutter)","Removes the study area boundary from the buildings layer","Merges the buildings and study area into a single combined layer","Calculates the percentage of each building that overlaps the study area"],"ans":0,"lec":"Lab 2","topic":"Clip Operation","diff":1},
    {"q":"In the coastal exposure assessment, the final step grouped at-risk buildings by deprivation category using .groupby().agg(). What does .dissolve() add beyond .groupby()?","opts":[".dissolve() merges both the attributes (aggregation) and the geometries (union) of grouped features into single features per group",".dissolve() is identical to .groupby().agg() — it is just a GeoPandas alias",".dissolve() only merges geometries without performing any attribute aggregation",".dissolve() splits features into smaller pieces based on the group key"],"ans":0,"lec":"Lab 2","topic":"Dissolve vs GroupBy","diff":2},
    # Week 3 — Lab 3
    {"q":"You created a Boolean flood mask using the expression dem <= 5.0. What type of map algebra operation is this?","opts":["Local operation — each cell is evaluated independently against the threshold value","Focal operation — the value depends on neighbouring cells in a moving window","Zonal operation — cells are grouped by polygon zones before evaluation","Global operation — the entire raster is considered as a single unit"],"ans":0,"lec":"Lab 3","topic":"Map Algebra Types","diff":2},
    {"q":"You computed slope from a DEM using np.gradient(dem, resolution). Why is the resolution parameter essential?","opts":["It converts the gradient from 'elevation change per cell' to 'elevation change per metre', giving slope in physically meaningful units","It controls how many neighbouring cells are included in the slope calculation","It resamples the DEM to a finer resolution before computing slope","It is only needed when the DEM is stored in geographic coordinates (degrees)"],"ans":0,"lec":"Lab 3","topic":"Slope Computation","diff":2},
    {"q":"What does np.where(flood_mask, dem, np.nan) return?","opts":["An array with DEM values where flood_mask is True, and NaN where it is False","An array of all NaN values — np.where always returns the third argument","The row and column indices of all cells where flood_mask is True","An array with NaN where flood_mask is True, and DEM values where it is False"],"ans":0,"lec":"Lab 3","topic":"Raster Masking with NumPy","diff":2},
    {"q":"A DEM has a resolution of 50 m. What is the physical area represented by a single cell?","opts":["2,500 m² (50 m × 50 m)","50 m²","100 m² (50 m + 50 m)","250 m²"],"ans":0,"lec":"Lab 3","topic":"Raster Resolution and Area","diff":1},
    {"q":"Zonal statistics computed mean elevation per zone by combining a DEM raster with vector zone polygons. Why is this combination powerful?","opts":["Rasters represent continuous surfaces efficiently; vectors define meaningful boundaries — combining them enables area-based summary statistics","Rasters and vectors must always be combined because neither data model works on its own","Zonal statistics are only possible when both datasets share the same cell resolution","The vector zones must first be converted to raster format before any statistics can be computed"],"ans":0,"lec":"Lab 3","topic":"Zonal Statistics","diff":2},
    # Week 4 — Lab 4
    {"q":"According to Bertin's visual variables, which visual property is most appropriate for representing ordered quantitative data on a map?","opts":["Value (lightness) — a sequential light-to-dark scheme encodes magnitude and order","Hue — distinct colours (red, blue, green) show magnitude differences most clearly","Shape — different symbols for each value class maximise visual contrast","Orientation — rotating symbols by different angles conveys increasing values"],"ans":0,"lec":"Lab 4","topic":"Visual Variables","diff":2},
    {"q":"A map of stormwater pipe condition ratings (1=excellent to 5=failed) uses five distinct hues: red, blue, green, yellow, purple. What is wrong with this colour scheme?","opts":["Distinct hues imply unordered categories — condition ratings are ordinal and should use a sequential lightness scheme","Five hues are too many — maps should use at most three colours","The specific hues chosen will confuse colour-blind readers","Nothing is wrong — distinct hues are always the best choice for any mapped variable"],"ans":0,"lec":"Lab 4","topic":"Colour Schemes for Ordered Data","diff":2},
    {"q":"A choropleth map of post-earthquake insurance claims uses Equal Interval classification on highly right-skewed data. What visual problem will this cause?","opts":["Most features cluster in the lowest class, making the map appear uniformly light with almost no variation visible","The class boundaries will be impossible to compute for skewed distributions","Equal Interval automatically switches to Natural Breaks for skewed data","The map will exaggerate variation by spreading features evenly across all classes"],"ans":0,"lec":"Lab 4","topic":"Classification Methods","diff":2},
    {"q":"What essential elements must every professional engineering map include?","opts":["Title, legend, scale bar, north arrow, data source, and coordinate reference system","A title and colourful symbology — other elements are optional enhancements","A legend only — experienced readers can infer scale and orientation from context","Title, 3D perspective view, and a satellite imagery basemap"],"ans":0,"lec":"Lab 4","topic":"Map Elements","diff":1},
    # Week 5 — synthesis
    {"q":"Why must DEM sinks be filled before running the D8 flow direction algorithm?","opts":["Sinks trap water flow and prevent it from reaching the catchment outlet — filling ensures continuous drainage paths","The D8 algorithm crashes when it encounters a sink cell with no lower neighbour","Sinks indicate corrupted or missing elevation data that must be interpolated","Filling sinks is optional — it only improves processing speed, not accuracy"],"ans":0,"lec":"L9","topic":"Hydrological Conditioning","diff":2},
    {"q":"What does a flow accumulation raster represent, and how is it used to extract stream networks?","opts":["Each cell's value equals the count of upstream cells that drain through it — cells above a threshold define stream channels","Each cell's value is the total rainfall volume — cells above average rainfall are classified as streams","Each cell stores the distance to the nearest existing stream — low values indicate proximity to water","Each cell's value is the elevation difference from the pour point — negative values indicate streams"],"ans":0,"lec":"L9","topic":"Flow Accumulation","diff":2},
    {"q":"In Multi-Criteria Evaluation (MCE), site A ranks first with the original weights. When one weight changes from 0.20 to 0.25, site C becomes first. What should the engineer do?","opts":["Conduct formal sensitivity analysis across plausible weight ranges and report which sites are robustly ranked","Accept site C because it responds best to the most important criterion","Average the two rankings and select whichever site has the higher average rank","Reject MCE entirely because the results are unstable and unreliable"],"ans":0,"lec":"L10","topic":"MCE Sensitivity Analysis","diff":3},
    {"q":"An MCE scores a landfill site as [0.9, 0.6, 0.7, 0.8] on four criteria with weights [0.3, 0.25, 0.2, 0.25]. What is the composite score?","opts":["0.76 — calculated as (0.9×0.3) + (0.6×0.25) + (0.7×0.2) + (0.8×0.25)","0.75 — the simple average of the four scores","0.3024 — the product of all four scores multiplied together","0.90 — the maximum score across all criteria determines the composite"],"ans":0,"lec":"L10","topic":"MCE Weighted Sum Calculation","diff":2},
    {"q":"What are cascading infrastructure failures, and why does GIS help identify them?","opts":["Failure of one system triggers failures in dependent systems — GIS maps interdependency networks to find critical single points of failure","Sequential building collapses along a street during an earthquake — GIS predicts the collapse propagation order","Errors propagating through multiple GIS overlay operations — each additional analysis layer compounds uncertainty","Data corruption spreading through linked GIS databases — regular backups prevent data cascade losses"],"ans":0,"lec":"L10","topic":"Cascading Infrastructure Failures","diff":2},
    {"q":"A catchment delineation in the Port Hills produces watershed boundaries that run through gullies and one catchment appears to drain uphill. What is the most likely cause?","opts":["The DEM was not hydrologically conditioned (sinks not filled) before running the flow direction algorithm","The catchment delineation algorithm has a known bug in steep terrain above 300 m elevation","The DEM resolution was too high, capturing too much surface detail for the algorithm to handle","The pour point was placed at the ridge top instead of the catchment outlet"],"ans":0,"lec":"L9","topic":"Catchment Delineation Errors","diff":2},
]

for q in CUSTOM_ALL:
    q["q"] = esc(q["q"])
    q["opts"] = [esc(o) for o in q["opts"]]
    q["topic"] = esc(q["topic"])
    q["lec"] = esc(q["lec"])

pool.extend(CUSTOM_ALL)
print(f"Total pool: {len(pool)} questions ({len(pool) - len(CUSTOM_ALL)} bank + {len(CUSTOM_ALL)} custom)")


# ── CSS ────────────────────────────────────────────────────────────────────
CSS = """
*{box-sizing:border-box;}
body{font-family:'Segoe UI',Arial,sans-serif;max-width:960px;margin:0 auto;
     padding:20px 24px 60px;color:#1a1a2e;background:#f5f7fa;}
h1{color:#0f3460;border-bottom:3px solid #dc3545;padding-bottom:10px;margin-bottom:6px;font-size:1.5em;}
.subtitle{color:#445;font-size:0.95em;margin-bottom:16px;}
.meta-bar{display:flex;flex-wrap:wrap;gap:12px;background:#0f3460;color:white;
          padding:12px 20px;border-radius:8px;margin-bottom:16px;font-size:0.88em;}
.meta-item{display:flex;align-items:center;gap:6px;}
.exam-warn{background:#f8d7da;border-left:4px solid #dc3545;padding:14px 18px;
           border-radius:0 8px 8px 0;margin-bottom:20px;font-size:0.92em;line-height:1.5;color:#721c24;}
.input-group{margin:16px auto;max-width:420px;text-align:left;}
.input-group label{display:block;font-size:0.88em;color:#556;margin-bottom:4px;font-weight:600;}
.input-group input{width:100%;padding:10px 14px;border:1.5px solid #dee2e6;border-radius:7px;
                    font-size:1em;margin-bottom:14px;font-family:inherit;}
.input-group input:focus{outline:none;border-color:#0f3460;box-shadow:0 0 0 3px rgba(15,52,96,0.15);}
#input-err{color:#dc3545;font-size:0.88em;margin-bottom:8px;min-height:1.2em;text-align:center;}
.start-btn{display:block;margin:16px auto;padding:14px 48px;font-size:1.1em;
           background:#0f3460;color:white;border:none;border-radius:8px;
           cursor:pointer;font-weight:bold;transition:background 0.2s;}
.start-btn:hover{background:#0a2540;}

/* Timer bar */
.timer-bar{position:sticky;top:0;z-index:20;background:#0f3460;color:white;
           padding:8px 20px;border-radius:0 0 8px 8px;display:flex;
           justify-content:space-between;align-items:center;font-size:0.9em;
           box-shadow:0 2px 6px rgba(0,0,0,0.15);}
.timer-bar .clock{font-weight:bold;font-size:1.05em;font-variant-numeric:tabular-nums;}

/* Navigation grid */
.nav-grid{display:flex;flex-wrap:wrap;gap:4px;margin:12px 0 20px;justify-content:center;}
.nav-dot{width:32px;height:28px;border:1.5px solid #ccc;border-radius:5px;
         background:white;cursor:pointer;font-size:0.75em;font-weight:bold;
         color:#888;display:flex;align-items:center;justify-content:center;
         transition:all 0.15s;}
.nav-dot:hover{border-color:#0f3460;color:#0f3460;}
.nav-dot.answered{background:#0f3460;color:white;border-color:#0f3460;}
.nav-dot.flagged{border-color:#ffc107;box-shadow:0 0 0 2px #ffc107;}

/* Question blocks */
.q-block{background:white;border-radius:10px;padding:20px 24px;margin-bottom:14px;
          box-shadow:0 1px 4px rgba(0,0,0,0.09);border-left:4px solid #dee2e6;}
.q-block.q-answered{border-left-color:#0f3460;}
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
.opt:hover{background:#e8f0fe;border-color:#0f3460;}
.opt.selected{background:#0f3460;color:white;border-color:#0f3460;font-weight:500;}
.opt.locked{cursor:default;pointer-events:none;}

/* Submit */
.submit-area{text-align:center;margin:32px 0;padding:20px;background:white;
             border-radius:12px;box-shadow:0 1px 4px rgba(0,0,0,0.09);}
.submit-btn{padding:16px 60px;font-size:1.15em;background:#dc3545;color:white;border:none;
            border-radius:8px;cursor:pointer;font-weight:bold;transition:background 0.2s;}
.submit-btn:hover{background:#c82333;}
.submit-btn:disabled{background:#999;cursor:not-allowed;}
.submit-count{color:#667;font-size:0.9em;margin-bottom:12px;}

/* Results */
.result-panel{border-radius:12px;padding:28px 32px;margin-top:24px;text-align:center;
              background:linear-gradient(135deg,#0f3460,#1a5276);color:white;display:none;}
.result-panel h2{margin:0 0 8px;font-size:1.8em;}
.r-score{font-size:1.5em;margin-bottom:8px;font-weight:bold;}
.r-pct{font-size:2.2em;margin-bottom:20px;font-weight:bold;color:#00b4d8;}
.r-msg{font-size:1em;margin-bottom:16px;line-height:1.6;}
.qr-area{margin-top:20px;}
.qr-area img{display:block;margin:12px auto;border:2px solid rgba(255,255,255,0.3);
             border-radius:8px;background:white;padding:4px;}
.dl-btn{display:none;padding:14px 40px;font-size:1.08em;background:white;color:#0f3460;
        border:none;border-radius:8px;cursor:pointer;font-weight:bold;margin-top:14px;
        text-decoration:none;transition:background 0.2s;}
.dl-btn:hover{background:#e8f0fe;}

.footer{text-align:center;color:#999;font-size:0.8em;margin-top:40px;padding-top:20px;
        border-top:1px solid #ddd;}
#exam-area{display:none;}
"""


# ── JavaScript ─────────────────────────────────────────────────────────────
JS_TEMPLATE = r"""
const POOL=%%POOL%%;
const N=%%N%%;
let qs=[],answers=new Array(%%N%%).fill(-1);
let studentName='',studentId='',startTime=null,submitted=false;

function shuffle(a){for(let i=a.length-1;i>0;i--){const j=Math.floor(Math.random()*(i+1));[a[i],a[j]]=[a[j],a[i]];}return a;}

function validateAndStart(){
  studentName=document.getElementById('student-name').value.trim();
  studentId=document.getElementById('student-id').value.trim();
  if(!studentName||!studentId){
    document.getElementById('input-err').textContent='Both name and University ID are required for the final test.';
    return;
  }
  document.getElementById('input-err').textContent='';
  document.getElementById('student-name').disabled=true;
  document.getElementById('student-id').disabled=true;
  startExam();
}

function startExam(){
  const pool=POOL.map(q=>({...q,opts:[...q.opts]}));
  shuffle(pool);
  qs=pool.slice(0,N);
  qs.forEach(q=>{
    const ct=q.opts[q.ans];
    shuffle(q.opts);
    q.si=q.opts.indexOf(ct);
  });
  answers=new Array(N).fill(-1);
  startTime=new Date();
  document.getElementById('start-area').style.display='none';
  document.getElementById('exam-area').style.display='block';
  renderNav();
  renderQuestions();
  updateCounts();
  tickTimer();
  setInterval(tickTimer,1000);
  window.scrollTo({top:0,behavior:'smooth'});
}

function tickTimer(){
  if(!startTime||submitted)return;
  const diff=Math.floor((Date.now()-startTime.getTime())/1000);
  const h=Math.floor(diff/3600);
  const m=Math.floor((diff%3600)/60);
  const s=diff%60;
  document.getElementById('timer').textContent=
    (h>0?h+'h ':'')+(m<10?'0':'')+m+':'+(s<10?'0':'')+s;
}

function renderNav(){
  const c=document.getElementById('nav');
  c.innerHTML='';
  for(let i=0;i<N;i++){
    const d=document.createElement('div');
    d.className='nav-dot'+(answers[i]>=0?' answered':'');
    d.id='nav'+i;
    d.textContent=i+1;
    d.onclick=()=>document.getElementById('q'+i).scrollIntoView({behavior:'smooth',block:'center'});
    c.appendChild(d);
  }
}

function renderQuestions(){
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
      const sel=answers[i]===j?' selected':'';
      h+='<div class="opt'+sel+'" id="opt'+i+'_'+j+'" onclick="selectOpt('+i+','+j+')">';
      h+='<b>'+'ABCD'[j]+'.</b> '+o+'</div>';
    });
    h+='</div>';
    c.innerHTML+=h;
  });
}

function selectOpt(qi,oi){
  if(submitted)return;
  const prev=answers[qi];
  if(prev>=0)document.getElementById('opt'+qi+'_'+prev).classList.remove('selected');
  answers[qi]=oi;
  document.getElementById('opt'+qi+'_'+oi).classList.add('selected');
  document.getElementById('q'+qi).classList.add('q-answered');
  document.getElementById('nav'+qi).classList.add('answered');
  updateCounts();
}

function updateCounts(){
  const done=answers.filter(a=>a>=0).length;
  document.getElementById('ans-count').textContent=done+' / '+N+' answered';
  document.getElementById('submit-count').textContent=done+' of '+N+' questions answered';
}

function submitExam(){
  const done=answers.filter(a=>a>=0).length;
  const unanswered=N-done;
  let msg='Submit your test?\n\n'+done+' of '+N+' questions answered.';
  if(unanswered>0)msg+='\n\nWARNING: '+unanswered+' question(s) are unanswered and will score 0.';
  msg+='\n\nYou cannot change answers after submitting.';
  if(!confirm(msg))return;
  submitted=true;
  const endTime=new Date();

  // Lock all options
  document.querySelectorAll('.opt').forEach(o=>o.classList.add('locked'));
  document.getElementById('submit-btn').disabled=true;

  // Score
  let correct=0;
  const answerLetters=[];
  for(let i=0;i<N;i++){
    const picked=answers[i];
    if(picked>=0&&picked===qs[i].si)correct++;
    answerLetters.push(picked>=0?'ABCD'[picked]:'—');
  }
  const pct=(correct/N*100).toFixed(1);

  // Show result
  const panel=document.getElementById('result-panel');
  panel.style.display='block';
  document.getElementById('r-score').textContent=correct+' / '+N;
  document.getElementById('r-pct').textContent=pct+'%';

  // Duration
  const dur=Math.floor((endTime-startTime)/1000);
  const dh=Math.floor(dur/3600);
  const dm=Math.floor((dur%3600)/60);
  const ds=dur%60;
  const durStr=(dh>0?dh+'h ':'')+(dm<10?'0':'')+dm+'m '+(ds<10?'0':'')+ds+'s';

  const dateStr=endTime.toLocaleDateString('en-NZ',{day:'numeric',month:'long',year:'numeric'})+
    ' '+endTime.toLocaleTimeString('en-NZ',{hour:'2-digit',minute:'2-digit'});

  // Generate PNG
  generateResultPNG(correct,pct,answerLetters,dateStr,durStr,endTime);
  panel.scrollIntoView({behavior:'smooth',block:'start'});
}

function generateResultPNG(correct,pct,answerLetters,dateStr,durStr,endTime){
  const S=2; // scale factor for high-res
  const W=620,ROWS=15,COLS=3;
  const tableTop=260,rowH=24,tableH=ROWS*rowH+30;
  const H=tableTop+tableH+60;
  const canvas=document.createElement('canvas');
  canvas.width=W*S;canvas.height=H*S;
  canvas.style.width=W+'px';canvas.style.height=H+'px';
  const ctx=canvas.getContext('2d');
  ctx.scale(S,S);

  // Background
  ctx.fillStyle='#ffffff';ctx.fillRect(0,0,W,H);

  // Header
  ctx.fillStyle='#0f3460';ctx.fillRect(0,0,W,56);
  ctx.fillStyle='#ffffff';ctx.font='bold 20px "Segoe UI",Arial,sans-serif';
  ctx.textAlign='center';ctx.fillText('ENCN205 GIS Component — Final Test',W/2,37);

  // Student info
  ctx.textAlign='left';ctx.fillStyle='#1a1a2e';
  ctx.font='14px "Segoe UI",Arial,sans-serif';
  const x=30;let y=84;const gap=22;
  ctx.font='bold 14px "Segoe UI",Arial,sans-serif';
  ctx.fillText('Name:',x,y);ctx.font='14px "Segoe UI",Arial,sans-serif';ctx.fillText(studentName,x+90,y);y+=gap;
  ctx.font='bold 14px "Segoe UI",Arial,sans-serif';
  ctx.fillText('ID:',x,y);ctx.font='14px "Segoe UI",Arial,sans-serif';ctx.fillText(studentId,x+90,y);y+=gap;
  ctx.font='bold 14px "Segoe UI",Arial,sans-serif';
  ctx.fillText('Date:',x,y);ctx.font='14px "Segoe UI",Arial,sans-serif';ctx.fillText(dateStr,x+90,y);y+=gap;
  ctx.font='bold 14px "Segoe UI",Arial,sans-serif';
  ctx.fillText('Duration:',x,y);ctx.font='14px "Segoe UI",Arial,sans-serif';ctx.fillText(durStr,x+90,y);y+=gap;

  // Score bar
  const scoreY=y+10;
  ctx.fillStyle='#0f3460';ctx.fillRect(x-10,scoreY,W-40,36);
  ctx.fillStyle='#ffffff';ctx.font='bold 18px "Segoe UI",Arial,sans-serif';ctx.textAlign='center';
  ctx.fillText('Score:  '+correct+' / '+N+'    ('+pct+'%)',W/2,scoreY+25);

  // Answer table header
  const tY=tableTop;
  ctx.fillStyle='#e8f0fe';ctx.fillRect(x-10,tY,W-40,26);
  ctx.fillStyle='#0f3460';ctx.font='bold 12px "Segoe UI",Arial,sans-serif';
  const colW=(W-60)/COLS;
  for(let c=0;c<COLS;c++){
    const cx=x+c*colW;
    ctx.textAlign='left';
    ctx.fillText('Q#',cx,tY+18);
    ctx.fillText('Answer',cx+50,tY+18);
  }

  // Answer rows
  ctx.font='13px "Consolas","Courier New",monospace';
  for(let r=0;r<ROWS;r++){
    const ry=tY+28+r*rowH;
    if(r%2===0){ctx.fillStyle='#f8f9fa';ctx.fillRect(x-10,ry-2,W-40,rowH);}
    for(let c=0;c<COLS;c++){
      const idx=c*ROWS+r;
      if(idx>=N)continue;
      const cx=x+c*colW;
      ctx.fillStyle='#1a1a2e';ctx.textAlign='left';
      ctx.fillText('Q'+(idx+1<10?' ':'')+(idx+1),cx,ry+15);
      const letter=answerLetters[idx];
      ctx.fillStyle=letter==='—'?'#dc3545':'#1a1a2e';
      ctx.fillText(letter,cx+55,ry+15);
    }
  }

  // Footer
  ctx.fillStyle='#0f3460';ctx.fillRect(0,H-40,W,40);
  ctx.fillStyle='#aabbc8';ctx.font='11px "Segoe UI",Arial,sans-serif';ctx.textAlign='center';
  ctx.fillText('University of Canterbury | Te Whare Wānanga o Waitaha',W/2,H-16);

  const dataUrl=canvas.toDataURL('image/png');
  const img=document.getElementById('result-img');
  img.src=dataUrl;img.style.display='block';
  const dl=document.getElementById('dl-btn');
  dl.href=dataUrl;
  dl.download='ENCN205_FinalTest_'+studentName.replace(/\s+/g,'_')+'_'+studentId+'.png';
  dl.style.display='inline-block';
}

"""


# ── Build HTML ─────────────────────────────────────────────────────────────
def build_exam_html():
    pool_json = json.dumps(pool, ensure_ascii=False)
    pool_json = pool_json.replace("</script>", "<\\/script>")

    js = JS_TEMPLATE.replace("%%POOL%%", pool_json)
    js = js.replace("%%N%%", str(NUM_QUESTIONS))

    lines = []
    lines.append('<!DOCTYPE html><html lang="en"><head>')
    lines.append('<meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">')
    lines.append('<title>ENCN205 GIS Final Test</title>')
    lines.append(f'<style>{CSS}</style>')
    lines.append('</head><body>')

    lines.append('<h1>ENCN205 GIS Component — Final Test</h1>')
    lines.append('<div class="subtitle">All Lectures (L1–L10) + All Labs (1–4)</div>')

    lines.append('<div class="meta-bar">')
    lines.append(f'<div class="meta-item">📝 {NUM_QUESTIONS} questions</div>')
    lines.append('<div class="meta-item">⏱ 2 hours</div>')
    lines.append('<div class="meta-item">📊 45% of course</div>')
    lines.append(f'<div class="meta-item">📚 Pool: {len(pool)} questions</div>')
    lines.append('</div>')

    lines.append('<div class="exam-warn">')
    lines.append(f'<strong>Exam Conditions</strong><br>'
                 f'This test has {NUM_QUESTIONS} multiple-choice questions randomly selected from a pool of {len(pool)}. '
                 f'Answer options are shuffled. You will <strong>not</strong> see whether your answers are correct '
                 f'until after submission. You may change your answers at any time before submitting. '
                 f'Once submitted, your answers are final. After submission you will see your score and '
                 f'can download a results PNG to upload to Learn.')
    lines.append('</div>')

    # Start area
    lines.append('<div id="start-area">')
    lines.append('<div class="input-group">')
    lines.append('<label for="student-name">Full Name</label>')
    lines.append('<input type="text" id="student-name" placeholder="e.g. Jane Smith" autocomplete="name">')
    lines.append('<label for="student-id">University ID</label>')
    lines.append('<input type="text" id="student-id" placeholder="e.g. 12345678" autocomplete="off">')
    lines.append('<div id="input-err"></div>')
    lines.append('</div>')
    lines.append('<button class="start-btn" onclick="validateAndStart()">Begin Test</button>')
    lines.append('</div>')

    # Exam area
    lines.append('<div id="exam-area">')

    # Timer bar
    lines.append('<div class="timer-bar">')
    lines.append(f'<span id="ans-count">0 / {NUM_QUESTIONS} answered</span>')
    lines.append('<span class="clock" id="timer">00:00</span>')
    lines.append('</div>')

    # Navigation
    lines.append('<div id="nav" class="nav-grid"></div>')

    # Questions
    lines.append('<div id="questions"></div>')

    # Submit area
    lines.append('<div class="submit-area">')
    lines.append(f'<div class="submit-count" id="submit-count">0 of {NUM_QUESTIONS} questions answered</div>')
    lines.append('<button class="submit-btn" id="submit-btn" onclick="submitExam()">Submit Test</button>')
    lines.append('</div>')

    # Result panel
    lines.append('<div id="result-panel" class="result-panel">')
    lines.append('<h2>Test Complete</h2>')
    lines.append('<div class="r-score" id="r-score"></div>')
    lines.append('<div class="r-pct" id="r-pct"></div>')
    lines.append('<div class="r-msg">Download your results below and upload the PNG to Learn.</div>')
    lines.append('<div class="qr-area">')
    lines.append('<img id="result-img" alt="Results" style="display:none;max-width:620px;width:100%;">')
    lines.append('<a id="dl-btn" class="dl-btn" style="display:none;">Download Results PNG</a>')
    lines.append('</div>')
    lines.append('</div>')

    lines.append('</div>')  # exam-area

    lines.append('<div class="footer">')
    lines.append('ENCN205 Applied Data Analysis for Civil and Natural Systems | University of Canterbury')
    lines.append(f'<br>GIS Final Test | Question pool: {len(pool)} questions')
    lines.append('</div>')

    lines.append(f'<script>{js}</'
                 f'script>')
    lines.append('</body></html>')

    return '\n'.join(lines)


# ── Generate ──────────────────────────────────────────────────────────────
html_content = build_exam_html()
path = "Assessment/Final_Test_GIS.html"
with open(path, "w", encoding="utf-8") as f:
    f.write(html_content)

diff_counts = {1: 0, 2: 0, 3: 0}
for q in pool:
    diff_counts[q["diff"]] = diff_counts.get(q["diff"], 0) + 1

print(f"\nSaved: {path}")
print(f"Pool: {len(pool)} questions")
print(f"Difficulty: Easy={diff_counts.get(1,0)} Moderate={diff_counts.get(2,0)} Hard={diff_counts.get(3,0)}")
print(f"Questions per test: {NUM_QUESTIONS}")
print(f"Weight: 45% of course")
print(f"No answer feedback — score revealed only after submission")
