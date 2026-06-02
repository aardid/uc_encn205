"""
Build 10 self-contained interactive HTML demos — one per lecture.
Each is a single HTML file with embedded Plotly.js + JavaScript controls.
No server, no kernel — open in any browser.
"""
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
import json, os
import numpy as np

os.makedirs("Demos", exist_ok=True)

PLOTLY_CDN = "https://cdn.plot.ly/plotly-2.27.0.min.js"

HEADER = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{title}</title>
<script src="{cdn}"></script>
<style>
  body {{ font-family: 'Segoe UI', Arial, sans-serif; background:#0f1117; color:#e0e6f0;
         margin:0; padding:20px; }}
  h1   {{ color:#00b4d8; font-size:1.4em; margin-bottom:4px; }}
  .sub {{ color:#8899aa; font-size:0.9em; margin-bottom:18px; }}
  .controls {{ display:flex; flex-wrap:wrap; gap:12px; margin-bottom:16px; align-items:center; }}
  button {{ background:#0f3460; color:#00b4d8; border:1px solid #00b4d8; border-radius:6px;
            padding:8px 18px; cursor:pointer; font-size:0.95em; transition:all 0.2s; }}
  button:hover, button.active {{ background:#00b4d8; color:#0f0f1a; font-weight:bold; }}
  label  {{ color:#aabbcc; font-size:0.92em; }}
  input[type=range] {{ accent-color:#00b4d8; width:220px; }}
  .val   {{ color:#00b4d8; font-weight:bold; min-width:60px; display:inline-block; }}
  #plot  {{ border-radius:8px; overflow:hidden; }}
  .note  {{ color:#667788; font-size:0.82em; margin-top:10px; font-style:italic; }}
  .lec-badge {{ background:#00b4d8; color:#0f0f1a; padding:2px 10px; border-radius:12px;
                font-size:0.8em; font-weight:bold; margin-right:8px; }}
</style>
</head>
<body>
<span class="lec-badge">{badge}</span>
<h1>{title}</h1>
<div class="sub">{subtitle}</div>
<div class="controls" id="controls"></div>
<div id="plot"></div>
<div class="note">{note}</div>
<script>
{script}
</script>
</body>
</html>"""


def save(filename, title, badge, subtitle, note, script):
    html = HEADER.format(
        cdn=PLOTLY_CDN, title=title, badge=badge,
        subtitle=subtitle, note=note, script=script)
    path = f"Demos/{filename}"
    with open(path, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"  Saved: {path}")


# ── L01: Layer Toggle ──────────────────────────────────────────────────────
np.random.seed(42)
# Canterbury synthetic: buildings, hazard zone, pipes, boreholes
bldg_x = np.random.uniform(1572000, 1574000, 120).tolist()
bldg_y = np.random.uniform(5179000, 5181000, 120).tolist()
bldg_type = np.random.choice(["Residential","Commercial","Industrial"], 120).tolist()
pipe_x0 = [1572100,1572500,1573000,1573500,1573800]
pipe_x1 = [1572500,1573000,1573500,1573800,1574000]
pipe_y0 = [5180200,5180000,5179800,5179600,5180100]
pipe_y1 = [5180000,5179800,5179600,5180100,5180300]
bh_x  = np.random.uniform(1572200, 1573900, 15).tolist()
bh_y  = np.random.uniform(5179200, 5180800, 15).tolist()
bh_wt = np.random.uniform(1.5, 8.0, 15).tolist()
hz_x  = [1572300,1573700,1573700,1572300,1572300]
hz_y  = [5179300,5179300,5180600,5180600,5179300]

data = {
    "bx": bldg_x, "by": bldg_y, "btype": bldg_type,
    "px0": pipe_x0, "px1": pipe_x1, "py0": pipe_y0, "py1": pipe_y1,
    "hx": hz_x, "hy": hz_y,
    "bhx": bh_x, "bhy": bh_y, "bhwt": bh_wt
}
script_L01 = f"""
const D = {json.dumps(data)};
const colours = {{"Residential":"#4fc3f7","Commercial":"#ff8a65","Industrial":"#aed581"}};
const state = {{buildings:true, hazard:true, pipes:true, boreholes:true}};

function buildTraces() {{
  const traces = [];
  if (state.buildings) {{
    ['Residential','Commercial','Industrial'].forEach(t => {{
      const idx = D.btype.map((v,i)=>v===t?i:-1).filter(i=>i>=0);
      traces.push({{
        x: idx.map(i=>D.bx[i]), y: idx.map(i=>D.by[i]),
        mode:'markers', type:'scatter', name:t,
        marker:{{color:colours[t], size:7, symbol:'square'}},
        hovertemplate: t + '<br>(%{{x:.0f}}, %{{y:.0f}})<extra></extra>'
      }});
    }});
  }}
  if (state.hazard) {{
    traces.push({{
      x: D.hx, y: D.hy, fill:'toself', fillcolor:'rgba(255,100,50,0.18)',
      line:{{color:'rgba(255,100,50,0.7)',width:2}}, mode:'lines',
      name:'Flood Hazard Zone', hoverinfo:'skip'
    }});
  }}
  if (state.pipes) {{
    for (let i=0; i<D.px0.length; i++) {{
      traces.push({{
        x:[D.px0[i],D.px1[i]], y:[D.py0[i],D.py1[i]],
        mode:'lines', line:{{color:'#aed581',width:3}},
        name: i===0?'Stormwater Pipe':'', showlegend:i===0,
        hoverinfo:'skip'
      }});
    }}
  }}
  if (state.boreholes) {{
    traces.push({{
      x: D.bhx, y: D.bhy, mode:'markers', type:'scatter', name:'Borehole',
      marker:{{color:D.bhwt, colorscale:'Blues', size:10, symbol:'diamond',
               colorbar:{{title:'Water Table<br>Depth (m)', thickness:12}},
               showscale:true, cmin:1.5, cmax:8}},
      text: D.bhwt.map(v=>'WT depth: '+v.toFixed(1)+' m'),
      hovertemplate:'%{{text}}<extra>Borehole</extra>'
    }});
  }}
  return traces;
}}

const layout = {{
  paper_bgcolor:'#161b22', plot_bgcolor:'#1e2530',
  font:{{color:'#c9d1d9'}}, showlegend:true,
  legend:{{bgcolor:'#161b22',bordercolor:'#30363d',borderwidth:1}},
  xaxis:{{title:'Easting (NZTM2000)',color:'#8b949e',gridcolor:'#21262d'}},
  yaxis:{{title:'Northing (NZTM2000)',color:'#8b949e',gridcolor:'#21262d',
          scaleanchor:'x',scaleratio:1}},
  margin:{{l:80,r:40,t:20,b:60}}, height:520
}};
const config = {{responsive:true, displayModeBar:false}};

function render() {{
  Plotly.react('plot', buildTraces(), layout, config);
}}

// Build controls
const ctrl = document.getElementById('controls');
['buildings','hazard','pipes','boreholes'].forEach(layer => {{
  const btn = document.createElement('button');
  btn.textContent = layer.charAt(0).toUpperCase()+layer.slice(1);
  btn.className = 'active';
  btn.onclick = () => {{
    state[layer] = !state[layer];
    btn.className = state[layer] ? 'active' : '';
    render();
  }};
  ctrl.appendChild(btn);
}});

render();
"""
save("L01_LayerToggle.html",
     "L01 — Why Location Matters: Layer Toggle",
     "LECTURE 1",
     "Toggle spatial layers on/off. How does your ability to answer engineering questions change as layers are removed?",
     "ENCN205 | Each layer represents a different spatial dataset. Together they enable spatial reasoning that no table alone can provide.",
     script_L01)


# ── L02: Positional Error Slider ───────────────────────────────────────────
np.random.seed(7)
n_bh = 20
true_x = np.random.uniform(1572500, 1573500, n_bh).tolist()
true_y = np.random.uniform(5179500, 5180500, n_bh).tolist()
soil   = np.random.choice(["Gravel","Sand","Silt","Clay"], n_bh).tolist()
hz_px  = [1572400,1573600,1573600,1572400,1572400]
hz_py  = [5179400,5179400,5180600,5180600,5179400]
# pre-compute noisy versions at 5 sigma levels
noise_levels = [0, 2, 5, 10, 25]
noisy = {}
for s in noise_levels:
    np.random.seed(99)
    noisy[s] = {
        "x": (np.array(true_x) + np.random.normal(0, s, n_bh)).tolist(),
        "y": (np.array(true_y) + np.random.normal(0, s, n_bh)).tolist()
    }
# classify each point as in/out of hazard zone (simple rectangle)
def in_hz(x, y):
    return 1572400 <= x <= 1573600 and 5179400 <= y <= 5180600

true_in  = sum(in_hz(x,y) for x,y in zip(true_x, true_y))

data2 = {"tx": true_x, "ty": true_y, "soil": soil,
         "noisy": {str(k): v for k,v in noisy.items()},
         "hx": hz_px, "hy": hz_py, "true_in": true_in,
         "n": n_bh}

script_L02 = f"""
const D = {json.dumps(data2)};
const scol = {{"Gravel":"#ff8a65","Sand":"#ffd54f","Silt":"#81c784","Clay":"#4fc3f7"}};
let sigma = 0;

function inHz(x,y) {{
  return x>=1572400&&x<=1573600&&y>=5179400&&y<=5180600;
}}

function render() {{
  const nd = D.noisy[String(sigma)];
  const inside = nd.x.filter((x,i)=>inHz(x,nd.y[i])).length;
  document.getElementById('stat').textContent =
    sigma===0
      ? 'True count in hazard zone: ' + D.true_in + ' / ' + D.n
      : 'Count with +/-'+sigma+' m error: ' + inside + ' / ' + D.n +
        '  (true = ' + D.true_in + ')';

  const traces = [
    {{x:D.hx, y:D.hy, fill:'toself', fillcolor:'rgba(255,100,50,0.15)',
      line:{{color:'rgba(255,100,50,0.7)',width:2}}, mode:'lines',
      name:'Hazard Zone', hoverinfo:'skip'}}
  ];
  ['Gravel','Sand','Silt','Clay'].forEach(s => {{
    const idx = D.soil.map((v,i)=>v===s?i:-1).filter(i=>i>=0);
    traces.push({{
      x: idx.map(i=>nd.x[i]), y: idx.map(i=>nd.y[i]),
      mode:'markers', type:'scatter', name:s,
      marker:{{color:scol[s], size:10, symbol:'circle',
               line:{{color:'#ffffff',width:1}}}},
      hovertemplate: s+'<br>(%{{x:.1f}}, %{{y:.1f}})<extra></extra>'
    }});
  }});
  const layout = {{
    paper_bgcolor:'#161b22', plot_bgcolor:'#1e2530',
    font:{{color:'#c9d1d9'}}, showlegend:true,
    legend:{{bgcolor:'#161b22',bordercolor:'#30363d',borderwidth:1}},
    xaxis:{{title:'Easting (m)',color:'#8b949e',gridcolor:'#21262d',
            range:[1572000,1574000]}},
    yaxis:{{title:'Northing (m)',color:'#8b949e',gridcolor:'#21262d',
            range:[5179000,5181000],scaleanchor:'x',scaleratio:1}},
    margin:{{l:80,r:40,t:20,b:60}}, height:500
  }};
  Plotly.react('plot', traces, layout, {{responsive:true,displayModeBar:false}});
}}

// Controls
const ctrl = document.getElementById('controls');
const lbl = document.createElement('label');
lbl.innerHTML = 'Positional error (GPS accuracy): <span class="val" id="sval">0 m</span>';
ctrl.appendChild(lbl);
const sl = document.createElement('input');
sl.type='range'; sl.min=0; sl.max=4; sl.value=0; sl.step=1;
sl.oninput = () => {{
  const vals = [0,2,5,10,25];
  sigma = vals[parseInt(sl.value)];
  document.getElementById('sval').textContent = sigma===0?'0 m (perfect)':'+/-'+sigma+' m';
  render();
}};
ctrl.appendChild(sl);
const stat = document.createElement('div');
stat.id = 'stat';
stat.style = 'color:#00b4d8;font-weight:bold;margin-top:6px;width:100%';
document.querySelector('.controls').after(stat);
render();
"""
save("L02_PositionalError.html",
     "L02 — Data Quality: Positional Error Propagation",
     "LECTURE 2",
     "Drag the slider to add GPS positional error. Watch how the hazard zone assignment changes — and why this matters for engineering decisions.",
     "ENCN205 | Even small errors change which boreholes are classified as 'in' or 'out' of the hazard zone. Real GPS accuracy varies from +/-2 m (RTK) to +/-25 m (consumer grade).",
     script_L02)


# ── L03: Vector vs Raster Resolution ──────────────────────────────────────
np.random.seed(13)
# A simple polygon (suburb outline) + buildings as points
poly_x = [1572800,1573600,1573800,1573400,1572600,1572400,1572800]
poly_y = [5180600,5180400,5179800,5179400,5179600,5180200,5180600]
bx3 = np.random.uniform(1572600, 1573700, 60).tolist()
by3 = np.random.uniform(5179600, 5180500, 60).tolist()

resolutions = [100, 50, 25, 10]
grids = {}
for res in resolutions:
    x0,x1 = 1572000, 1574000
    y0,y1 = 5179000, 5181000
    xs = np.arange(x0, x1, res)
    ys = np.arange(y0, y1, res)
    # random elevation surface (smooth)
    XX, YY = np.meshgrid(xs[:40], ys[:40])
    Z = 5 + 8*np.sin((XX-x0)/500) + 6*np.cos((YY-y0)/700) + np.random.normal(0,0.5,XX.shape)
    grids[res] = {"x": xs[:40].tolist(), "y": ys[:40].tolist(),
                  "z": Z.tolist()}

data3 = {"poly_x": poly_x, "poly_y": poly_y,
         "bx": bx3, "by": by3, "grids": {str(k): v for k,v in grids.items()}}

script_L03 = f"""
const D = {json.dumps(data3)};
let mode = 'vector';
let res = 25;

function render() {{
  let traces = [];
  if (mode === 'vector') {{
    traces.push({{
      x:D.poly_x, y:D.poly_y, fill:'toself', fillcolor:'rgba(0,180,216,0.18)',
      line:{{color:'#00b4d8',width:2}}, mode:'lines', name:'Suburb polygon'
    }});
    traces.push({{
      x:D.bx, y:D.by, mode:'markers', type:'scatter', name:'Buildings',
      marker:{{color:'#ff8a65',size:8,symbol:'square'}},
      hovertemplate:'Building<br>(%{{x:.0f}}, %{{y:.0f}})<extra></extra>'
    }});
  }} else {{
    const g = D.grids[String(res)];
    traces.push({{
      x:g.x, y:g.y, z:g.z, type:'heatmap', colorscale:'Viridis',
      name:'Elevation raster', showscale:true,
      colorbar:{{title:'Elev (m)',thickness:12}},
      hovertemplate:'x=%{{x:.0f}}<br>y=%{{y:.0f}}<br>z=%{{z:.1f}} m<extra></extra>'
    }});
  }}
  const layout = {{
    paper_bgcolor:'#161b22', plot_bgcolor:'#1e2530',
    font:{{color:'#c9d1d9'}}, showlegend:mode==='vector',
    xaxis:{{title:'Easting (m)',color:'#8b949e',gridcolor:'#21262d',
            range:[1572000,1574000]}},
    yaxis:{{title:'Northing (m)',color:'#8b949e',gridcolor:'#21262d',
            range:[5179000,5181000]}},
    margin:{{l:80,r:60,t:20,b:60}}, height:500,
    title:{{text: mode==='vector'
      ? 'Vector model — exact geometry preserved'
      : 'Raster model — '+res+' m resolution ('+
        Math.round(2000/res)+'x'+Math.round(2000/res)+' grid)',
      font:{{color:'#c9d1d9',size:13}}, x:0.5}}
  }};
  Plotly.react('plot', traces, layout, {{responsive:true,displayModeBar:false}});
}}

const ctrl = document.getElementById('controls');
['vector','raster'].forEach(m => {{
  const btn = document.createElement('button');
  btn.textContent = m==='vector' ? 'Vector Model' : 'Raster Model';
  btn.className = m==='vector' ? 'active' : '';
  btn.onclick = () => {{
    mode = m;
    document.querySelectorAll('button').forEach(b=>b.className='');
    btn.className = 'active';
    document.getElementById('res-row').style.display = mode==='raster'?'flex':'none';
    render();
  }};
  ctrl.appendChild(btn);
}});

const rrow = document.createElement('div');
rrow.id='res-row';
rrow.style='display:none;align-items:center;gap:10px';
rrow.innerHTML = '<label>Resolution: <span class="val" id="rval">25 m</span></label>';
const rsl = document.createElement('input');
rsl.type='range'; rsl.min=0; rsl.max=3; rsl.value=2; rsl.step=1;
rsl.oninput = () => {{
  const vals=[100,50,25,10]; res=vals[parseInt(rsl.value)];
  document.getElementById('rval').textContent=res+' m';
  render();
}};
rrow.appendChild(rsl);
ctrl.appendChild(rrow);
render();
"""
save("L03_VectorRaster.html",
     "L03 — Spatial Data Models: Vector vs Raster",
     "LECTURE 3",
     "Toggle between vector (exact geometries) and raster (grid cells) representations. Adjust the raster resolution to see the precision-storage trade-off.",
     "ENCN205 | Vector preserves exact boundaries; raster discretises space into cells. Neither is universally better — the right choice depends on the phenomenon and the analysis.",
     script_L03)


# ── L04: CRS Projection Demo ───────────────────────────────────────────────
# Show a point in Christchurch and how its coordinates change between CRS
# Also show distance calculation in WGS84 degrees vs NZTM2000 metres
cities = {
    "Christchurch CBD": {"wgs_lat":-43.5321,"wgs_lon":172.6362,"nztm_e":1571989,"nztm_n":5180050},
    "Lyttelton Port":   {"wgs_lat":-43.6031,"wgs_lon":172.7207,"nztm_e":1578212,"nztm_n":5172147},
    "Kaikoura":         {"wgs_lat":-42.4004,"wgs_lon":173.6803,"nztm_e":1645460,"nztm_n":5303510},
    "Dunedin":          {"wgs_lat":-45.8788,"wgs_lon":170.5028,"nztm_e":1408700,"nztm_n":4934760},
    "Auckland CBD":     {"wgs_lat":-36.8509,"wgs_lon":174.7645,"nztm_e":1755136,"nztm_n":5921364},
}
data4 = {"cities": {k: v for k,v in cities.items()}}

script_L04 = f"""
const D = {json.dumps(data4)};
let crs = 'wgs84';
let selA = 'Christchurch CBD';
let selB = 'Lyttelton Port';

function haversine(lat1,lon1,lat2,lon2) {{
  const R=6371000,phi1=lat1*Math.PI/180,phi2=lat2*Math.PI/180;
  const dp=(lat2-lat1)*Math.PI/180,dl=(lon2-lon1)*Math.PI/180;
  const a=Math.sin(dp/2)**2+Math.cos(phi1)*Math.cos(phi2)*Math.sin(dl/2)**2;
  return R*2*Math.atan2(Math.sqrt(a),Math.sqrt(1-a));
}}
function euclidean(e1,n1,e2,n2) {{
  return Math.sqrt((e2-e1)**2+(n2-n1)**2);
}}

function getCoords(name, crs) {{
  const c=D.cities[name];
  return crs==='wgs84'?[c.wgs_lon,c.wgs_lat]:[c.nztm_e,c.nztm_n];
}}

function updateInfo() {{
  const cA=D.cities[selA], cB=D.cities[selB];
  const trueDist=haversine(cA.wgs_lat,cA.wgs_lon,cB.wgs_lat,cB.wgs_lon);
  let dispDist, dispUnit;
  if (crs==='wgs84') {{
    const dLon=cA.wgs_lon-cB.wgs_lon, dLat=cA.wgs_lat-cB.wgs_lat;
    dispDist=Math.sqrt(dLon**2+dLat**2).toFixed(4);
    dispUnit='degrees (MEANINGLESS for distance!)';
  }} else {{
    dispDist=(euclidean(cA.nztm_e,cA.nztm_n,cB.nztm_e,cB.nztm_n)/1000).toFixed(2);
    dispUnit='km (correct metric distance)';
  }}
  document.getElementById('dist-info').innerHTML =
    '<b>'+selA+'</b> to <b>'+selB+'</b><br>' +
    'Measured distance: <span style="color:#00b4d8;font-weight:bold">'+dispDist+' '+dispUnit+'</span><br>'+
    'True distance (Haversine): <span style="color:#ff8a65">'+( trueDist/1000).toFixed(2)+' km</span>';
  const cA_coord = getCoords(selA,crs), cB_coord = getCoords(selB,crs);
  document.getElementById('coord-A').textContent =
    crs==='wgs84'?'Lat: '+cA.wgs_lat+', Lon: '+cA.wgs_lon
                 :'E: '+cA.nztm_e+' m,  N: '+cA.nztm_n+' m';
  document.getElementById('coord-B').textContent =
    crs==='wgs84'?'Lat: '+cB.wgs_lat+', Lon: '+cB.wgs_lon
                 :'E: '+cB.nztm_e+' m,  N: '+cB.nztm_n+' m';
}}

function render() {{
  const names = Object.keys(D.cities);
  const xs = names.map(n=>getCoords(n,crs)[0]);
  const ys = names.map(n=>getCoords(n,crs)[1]);
  const cA=getCoords(selA,crs), cB=getCoords(selB,crs);

  const traces = [
    {{x:xs, y:ys, mode:'markers+text', type:'scatter', name:'Cities',
      text:names, textposition:'top center',
      marker:{{color:'#00b4d8',size:12,symbol:'circle',
               line:{{color:'white',width:1}}}},
      hovertemplate:'%{{text}}<br>(%{{x:.4f}}, %{{y:.4f}})<extra></extra>'}},
    {{x:[cA[0],cB[0]],y:[cA[1],cB[1]],mode:'lines',
      line:{{color:'#ff8a65',width:2,dash:'dot'}},name:'Measured path',showlegend:false}}
  ];
  const axTitle = crs==='wgs84'?'Longitude (degrees)':'Easting (metres NZTM2000)';
  const ayTitle = crs==='wgs84'?'Latitude (degrees)':'Northing (metres NZTM2000)';
  const layout = {{
    paper_bgcolor:'#161b22', plot_bgcolor:'#1e2530',
    font:{{color:'#c9d1d9'}},
    xaxis:{{title:axTitle,color:'#8b949e',gridcolor:'#21262d'}},
    yaxis:{{title:ayTitle,color:'#8b949e',gridcolor:'#21262d',scaleanchor:'x',scaleratio:1}},
    margin:{{l:90,r:40,t:20,b:60}}, height:480,
    title:{{text:crs==='wgs84'?'WGS84 (EPSG:4326) — angular units, degrees'
                              :'NZTM2000 (EPSG:2193) — metric units, metres',
      font:{{color:'#c9d1d9',size:13}},x:0.5}}
  }};
  Plotly.react('plot', traces, layout, {{responsive:true,displayModeBar:false}});
  updateInfo();
}}

const ctrl = document.getElementById('controls');
['wgs84','nztm2000'].forEach(c => {{
  const btn=document.createElement('button');
  btn.textContent=c==='wgs84'?'WGS84 (EPSG:4326)':'NZTM2000 (EPSG:2193)';
  btn.className=c==='wgs84'?'active':'';
  btn.onclick=()=>{{
    crs=c;
    document.querySelectorAll('button').forEach(b=>b.className='');
    btn.className='active'; render();
  }};
  ctrl.appendChild(btn);
}});

// City selectors
const names=Object.keys(D.cities);
['A','B'].forEach((ltr,li) => {{
  const lbl=document.createElement('label');
  lbl.textContent='  City '+ltr+': ';
  const sel=document.createElement('select');
  sel.style='background:#1e2530;color:#c9d1d9;border:1px solid #30363d;padding:4px;border-radius:4px';
  names.forEach(n=>{{const o=document.createElement('option');o.value=n;o.textContent=n;sel.appendChild(o);}});
  sel.value=li===0?selA:selB;
  sel.onchange=()=>{{if(li===0)selA=sel.value;else selB=sel.value;render();}};
  lbl.appendChild(sel);
  ctrl.appendChild(lbl);
}});

const info=document.createElement('div');
info.id='dist-info';
info.style='color:#aabbcc;margin-top:8px;width:100%;font-size:0.9em;';
document.querySelector('.controls').after(info);
const caDiv=document.createElement('div');
caDiv.style='display:flex;gap:30px;font-size:0.85em;color:#8899aa;margin-bottom:8px';
caDiv.innerHTML='<div>City A coords: <span id="coord-A" style="color:#00b4d8"></span></div>'+
                '<div>City B coords: <span id="coord-B" style="color:#00b4d8"></span></div>';
document.getElementById('dist-info').after(caDiv);
render();
"""
save("L04_CRS_Demo.html",
     "L04 — CRS & Projections: Coordinate Systems and Distance",
     "LECTURE 4",
     "Toggle between WGS84 and NZTM2000. Select two cities and see how distance calculations differ between coordinate systems.",
     "ENCN205 | Distance measured in degrees (WGS84) is meaningless for engineering calculations. NZTM2000 (metres) is the standard for all NZ spatial analysis.",
     script_L04)


# ── L05: Spatial Predicates ────────────────────────────────────────────────
np.random.seed(21)
# A flood zone polygon, some buildings (points), a road (line)
fz_x = [1572500,1573500,1573500,1572500,1572500]
fz_y = [5179500,5179500,5180500,5180500,5179500]
# Buildings at various spatial relationships to the zone
b_data = [
    {"name":"Bldg A","x":1573000,"y":5180000,"rel":"inside"},
    {"name":"Bldg B","x":1572600,"y":5179700,"rel":"inside"},
    {"name":"Bldg C","x":1574000,"y":5180000,"rel":"outside"},
    {"name":"Bldg D","x":1572200,"y":5180200,"rel":"outside"},
    {"name":"Bldg E","x":1572500,"y":5180000,"rel":"touches_boundary"},
    {"name":"Bldg F","x":1573800,"y":5179200,"rel":"outside"},
    {"name":"Bldg G","x":1573200,"y":5180800,"rel":"outside"},
    {"name":"Bldg H","x":1573500,"y":5179500,"rel":"corner"},
]
# Road that crosses the flood zone
road_x = [1572000,1572800,1573200,1574200]
road_y = [5179200,5179800,5180200,5180800]

data5 = {"fz_x":fz_x,"fz_y":fz_y,"buildings":b_data,"road_x":road_x,"road_y":road_y}

script_L05 = f"""
const D = {json.dumps(data5)};

function inRect(x,y,x0,x1,y0,y1){{ return x>=x0&&x<=x1&&y>=y0&&y<=y1; }}

const predicates = {{
  'within': b => b.rel==='inside',
  'intersects': b => b.rel==='inside'||b.rel==='touches_boundary'||b.rel==='corner',
  'touches': b => b.rel==='touches_boundary'||b.rel==='corner',
  'disjoint': b => b.rel==='outside',
}};
const descriptions = {{
  'within': 'within — building is completely inside the flood zone',
  'intersects': 'intersects — building shares any point with the flood zone',
  'touches': 'touches — building boundary meets flood zone boundary (not interior)',
  'disjoint': 'disjoint — building has no point in common with the flood zone',
}};
let pred = 'within';

function render() {{
  const matched = D.buildings.filter(b=>predicates[pred](b));
  const unmatched = D.buildings.filter(b=>!predicates[pred](b));
  const traces = [
    {{x:D.fz_x, y:D.fz_y, fill:'toself', fillcolor:'rgba(255,100,50,0.15)',
      line:{{color:'rgba(255,100,50,0.7)',width:2}}, mode:'lines', name:'Flood Zone'}},
    {{x:D.road_x, y:D.road_y, mode:'lines',
      line:{{color:'#aed581',width:3}}, name:'Road'}},
    {{x:matched.map(b=>b.x), y:matched.map(b=>b.y), mode:'markers+text',
      text:matched.map(b=>b.name), textposition:'top center',
      marker:{{color:'#00b4d8',size:14,symbol:'square',line:{{color:'white',width:2}}}},
      name:'MATCHED', type:'scatter'}},
    {{x:unmatched.map(b=>b.x), y:unmatched.map(b=>b.y), mode:'markers+text',
      text:unmatched.map(b=>b.name), textposition:'top center',
      marker:{{color:'#334455',size:14,symbol:'square',line:{{color:'#667788',width:1}}}},
      name:'not matched', type:'scatter'}},
  ];
  const layout = {{
    paper_bgcolor:'#161b22', plot_bgcolor:'#1e2530',
    font:{{color:'#c9d1d9'}}, showlegend:true,
    legend:{{bgcolor:'#161b22',bordercolor:'#30363d',borderwidth:1}},
    xaxis:{{title:'Easting (m)',color:'#8b949e',gridcolor:'#21262d',
            range:[1571800,1574500]}},
    yaxis:{{title:'Northing (m)',color:'#8b949e',gridcolor:'#21262d',
            range:[5179000,5181200],scaleanchor:'x',scaleratio:1}},
    margin:{{l:80,r:40,t:20,b:60}}, height:500,
    title:{{text:'Predicate: <b>'+descriptions[pred]+'</b>  |  '+matched.length+' building(s) matched',
      font:{{color:'#00b4d8',size:13}},x:0.5}}
  }};
  Plotly.react('plot', traces, layout, {{responsive:true,displayModeBar:false}});
}}

const ctrl = document.getElementById('controls');
['within','intersects','touches','disjoint'].forEach(p => {{
  const btn=document.createElement('button');
  btn.textContent=p; btn.className=p==='within'?'active':'';
  btn.onclick=()=>{{
    pred=p;
    document.querySelectorAll('button').forEach(b=>b.className='');
    btn.className='active'; render();
  }};
  ctrl.appendChild(btn);
}});
render();
"""
save("L05_SpatialPredicates.html",
     "L05 — Spatial Relationships: Topological Predicates",
     "LECTURE 5",
     "Click each predicate to see which buildings are selected from the flood zone. Note how the result count changes with each predicate.",
     "ENCN205 | 'within', 'intersects', 'touches', and 'disjoint' select fundamentally different sets of features. Choosing the wrong predicate gives wrong results — silently.",
     script_L05)


# ── L06: Buffer Radius Slider ──────────────────────────────────────────────
np.random.seed(33)
pipe_pts = [(1572500,5180000),(1572800,5179800),(1573100,5179600),(1573400,5179900),(1573700,5180100)]
n_bldg = 80
bx6 = np.random.uniform(1572000,1574200,n_bldg).tolist()
by6 = np.random.uniform(5179200,5180800,n_bldg).tolist()
data6 = {"pipe":pipe_pts,"bx":bx6,"by":by6,"n":n_bldg}

script_L06 = f"""
const D = {json.dumps(data6)};
let radius = 100;

function distToSegment(px,py,ax,ay,bx,by) {{
  const dx=bx-ax,dy=by-ay,len2=dx*dx+dy*dy;
  let t=((px-ax)*dx+(py-ay)*dy)/len2;
  t=Math.max(0,Math.min(1,t));
  return Math.sqrt((px-(ax+t*dx))**2+(py-(ay+t*dy))**2);
}}
function minDistToPipe(x,y) {{
  let minD=Infinity;
  const pipe=D.pipe;
  for(let i=0;i<pipe.length-1;i++)
    minD=Math.min(minD,distToSegment(x,y,pipe[i][0],pipe[i][1],pipe[i+1][0],pipe[i+1][1]));
  return minD;
}}

function render() {{
  const dists = D.bx.map((x,i)=>minDistToPipe(x,D.by[i]));
  const inside = dists.filter(d=>d<=radius).length;

  const tracePipe={{x:D.pipe.map(p=>p[0]),y:D.pipe.map(p=>p[1]),
    mode:'lines+markers',line:{{color:'#aed581',width:4}},
    marker:{{size:6,color:'#aed581'}},name:'Stormwater pipe'}};

  // Buffer polygon (approximate circle around pipe — use convex hull approx)
  // Simple: draw circles at each vertex and along segments
  const bufX=[],bufY=[];
  D.pipe.forEach(pt=>{{
    for(let a=0;a<360;a+=10){{
      bufX.push(pt[0]+radius*Math.cos(a*Math.PI/180));
      bufY.push(pt[1]+radius*Math.sin(a*Math.PI/180));
    }}
  }});

  const traceIn={{x:D.bx.filter((_,i)=>dists[i]<=radius),
    y:D.by.filter((_,i)=>dists[i]<=radius),
    mode:'markers',type:'scatter',name:'At-risk buildings',
    marker:{{color:'#ff8a65',size:10,symbol:'square'}}}};
  const traceOut={{x:D.bx.filter((_,i)=>dists[i]>radius),
    y:D.by.filter((_,i)=>dists[i]>radius),
    mode:'markers',type:'scatter',name:'Outside buffer',
    marker:{{color:'#334455',size:8,symbol:'square'}}}};
  const traceBuf={{x:bufX,y:bufY,mode:'markers',type:'scatter',
    marker:{{color:'rgba(255,150,50,0.08)',size:2}},
    name:'Buffer zone',showlegend:false,hoverinfo:'skip'}};

  document.getElementById('buf-stat').textContent =
    'Buffer radius: '+radius+' m  |  Buildings at risk: '+inside+' / '+D.n;

  const layout={{
    paper_bgcolor:'#161b22',plot_bgcolor:'#1e2530',
    font:{{color:'#c9d1d9'}},showlegend:true,
    legend:{{bgcolor:'#161b22',bordercolor:'#30363d',borderwidth:1}},
    xaxis:{{title:'Easting (m)',color:'#8b949e',gridcolor:'#21262d',range:[1571700,1574500]}},
    yaxis:{{title:'Northing (m)',color:'#8b949e',gridcolor:'#21262d',
            range:[5179000,5181000],scaleanchor:'x',scaleratio:1}},
    margin:{{l:80,r:40,t:20,b:60}},height:500
  }};
  Plotly.react('plot',[traceBuf,traceOut,traceIn,tracePipe],layout,{{responsive:true,displayModeBar:false}});
}}

const ctrl=document.getElementById('controls');
const lbl=document.createElement('label');
lbl.innerHTML='Buffer radius: <span class="val" id="bval">100 m</span>';
ctrl.appendChild(lbl);
const sl=document.createElement('input');
sl.type='range';sl.min=20;sl.max=500;sl.value=100;sl.step=10;
sl.oninput=()=>{{
  radius=parseInt(sl.value);
  document.getElementById('bval').textContent=radius+' m';
  render();
}};
ctrl.appendChild(sl);
const stat=document.createElement('div');
stat.id='buf-stat';
stat.style='color:#00b4d8;font-weight:bold;margin-top:8px;width:100%';
document.querySelector('.controls').after(stat);
render();
"""
save("L06_BufferAnalysis.html",
     "L06 — Vector Analysis: Buffer and Proximity",
     "LECTURE 6",
     "Adjust the buffer radius around the stormwater pipe. Watch how the count of at-risk buildings changes. What radius is appropriate for a 'service corridor' analysis?",
     "ENCN205 | The buffer distance is an analytical choice — not a default. It should be based on engineering criteria (e.g., 50 m service corridor, 100 m blast radius, 500 m noise contour).",
     script_L06)


# ── L07: Classification Methods ───────────────────────────────────────────
np.random.seed(55)
# NZ Deprivation scores for 50 synthetic meshblocks
n_mb = 50
dep_scores = np.concatenate([
    np.random.normal(3, 1.2, 30),   # mostly low deprivation
    np.random.normal(7.5, 1.0, 20)  # some high deprivation
])
dep_scores = np.clip(dep_scores, 1, 10)
mb_x = np.random.uniform(1572000,1574500,n_mb).tolist()
mb_y = np.random.uniform(5179000,5181500,n_mb).tolist()
mb_size = np.random.uniform(150,600,n_mb).tolist()
dep_list = dep_scores.tolist()

# Compute class breaks for each method
def natural_breaks(data, k=5):
    sd = sorted(data)
    n = len(sd)
    breaks = [sd[int(i*n/k)] for i in range(1,k)] + [max(sd)+0.01]
    return breaks

def equal_interval(data, k=5):
    lo,hi = min(data),max(data)+0.01
    w = (hi-lo)/k
    return [lo + w*i for i in range(1,k+1)]

def quantile_breaks(data, k=5):
    sd = sorted(data)
    n = len(sd)
    return [sd[int(i*n/k)-1] for i in range(1,k)] + [max(sd)+0.01]

def manual_breaks(data, k=5):
    return [2,4,6,8,10.01]

breaks = {
    "Natural Breaks (Jenks)": natural_breaks(dep_list),
    "Equal Interval": equal_interval(dep_list),
    "Quantile": quantile_breaks(dep_list),
    "Manual (2/4/6/8/10)": manual_breaks(dep_list),
}

def classify(val, brks):
    for i,b in enumerate(brks):
        if val < b: return i
    return len(brks)-1

classes_by_method = {}
for method, brks in breaks.items():
    classes_by_method[method] = [classify(v, brks) for v in dep_list]

data7 = {"x":mb_x,"y":mb_y,"size":mb_size,"dep":dep_list,
         "methods":list(breaks.keys()),
         "classes":classes_by_method,
         "breaks":{k:v for k,v in breaks.items()}}

script_L07 = f"""
const D = {json.dumps(data7)};
let method = D.methods[0];
const colScale = ['#ffffcc','#fed976','#fd8d3c','#e31a1c','#800026'];

function render() {{
  const cls = D.classes[method];
  const brks = D.breaks[method];
  const breakLabels = ['< '+brks[0].toFixed(1),
    brks[0].toFixed(1)+'-'+brks[1].toFixed(1),
    brks[1].toFixed(1)+'-'+brks[2].toFixed(1),
    brks[2].toFixed(1)+'-'+brks[3].toFixed(1),
    '> '+brks[3].toFixed(1)];

  // Map trace
  const mapTrace = {{
    x:D.x, y:D.y, mode:'markers', type:'scatter',
    marker:{{color:cls.map(c=>colScale[c]), size:D.size.map(s=>s/40),
             symbol:'square', line:{{color:'#334455',width:0.5}}}},
    text:D.dep.map((d,i)=>'Dep: '+d.toFixed(1)+'<br>Class: '+breakLabels[cls[i]]),
    hovertemplate:'%{{text}}<extra></extra>',
    showlegend:false
  }};

  // Histogram trace
  const histData = [0,1,2,3,4].map(c=>D.dep.filter((_,i)=>cls[i]===c).length);
  const histTrace = {{
    x:breakLabels, y:histData, type:'bar', name:'Count',
    marker:{{color:colScale}},
    hovertemplate:'%{{x}}: %{{y}} meshblocks<extra></extra>'
  }};

  const mapLayout = {{
    paper_bgcolor:'#161b22', plot_bgcolor:'#1e2530',
    font:{{color:'#c9d1d9'}},
    xaxis:{{title:'Easting (m)',color:'#8b949e',gridcolor:'#21262d'}},
    yaxis:{{title:'Northing (m)',color:'#8b949e',gridcolor:'#21262d',scaleanchor:'x',scaleratio:1}},
    margin:{{l:80,r:40,t:30,b:60}}, height:380,
    title:{{text:'Classification: <b>'+method+'</b>',font:{{color:'#00b4d8',size:13}},x:0.5}}
  }};
  const histLayout = {{
    paper_bgcolor:'#161b22', plot_bgcolor:'#1e2530',
    font:{{color:'#c9d1d9'}},
    xaxis:{{title:'Deprivation Class',color:'#8b949e',gridcolor:'#21262d'}},
    yaxis:{{title:'Meshblock Count',color:'#8b949e',gridcolor:'#21262d'}},
    margin:{{l:60,r:20,t:10,b:80}}, height:200,
    showlegend:false
  }};
  Plotly.react('plot-map', [mapTrace], mapLayout, {{responsive:true,displayModeBar:false}});
  Plotly.react('plot-hist', [histTrace], histLayout, {{responsive:true,displayModeBar:false}});
}}

// Add second plot div
document.getElementById('plot').id='plot-map';
const histDiv=document.createElement('div'); histDiv.id='plot-hist';
document.getElementById('plot-map').after(histDiv);

const ctrl=document.getElementById('controls');
D.methods.forEach(m=>{{
  const btn=document.createElement('button');
  btn.textContent=m; btn.className=m===method?'active':'';
  btn.onclick=()=>{{
    method=m;
    document.querySelectorAll('button').forEach(b=>b.className='');
    btn.className='active'; render();
  }};
  ctrl.appendChild(btn);
}});
render();
"""
save("L07_ClassificationMethods.html",
     "L07 — Cartography Essentials: Classification Methods",
     "LECTURE 7",
     "Click each classification method to see how the same NZ Deprivation Index data looks with different class breaks. The histogram below shows how features are distributed across classes.",
     "ENCN205 | Same data, four completely different maps. Classification is an analytical choice that determines what spatial pattern your audience sees. There is no neutral default.",
     script_L07)


# ── L08: Hillshade Illumination ────────────────────────────────────────────
np.random.seed(77)
# Synthetic Canterbury DEM
rows, cols = 60, 80
res = 50
x_orig, y_orig = 1571000, 5179000
xs8 = np.arange(x_orig, x_orig + cols*res, res)
ys8 = np.arange(y_orig, y_orig + rows*res, res)
XX8, YY8 = np.meshgrid(xs8, ys8)
# Smooth terrain
dem8 = (8 + 4*np.sin((XX8-x_orig)/800) + 3*np.cos((YY8-y_orig)/600)
        + 12*np.exp(-((XX8-1572500)**2+(YY8-5179800)**2)/(400**2))
        + 8*np.exp(-((XX8-1573200)**2+(YY8-5181000)**2)/(350**2))
        + np.random.normal(0,0.3,XX8.shape))

def hillshade(dem, az_deg, alt_deg, res_m=50):
    az = np.radians(360-az_deg+90)
    alt = np.radians(alt_deg)
    dzdx, dzdy = np.gradient(dem, res_m)
    slope = np.arctan(np.sqrt(dzdx**2+dzdy**2))
    aspect = np.arctan2(-dzdy, dzdx)
    hs = (np.cos(alt)*np.cos(slope)
          + np.sin(alt)*np.sin(slope)*np.cos(az-aspect))
    return np.clip(hs, 0, 1)

# Pre-compute hillshades for grid of azimuths and altitudes
azs  = [0, 45, 90, 135, 180, 225, 270, 315]
alts = [15, 30, 45, 60]
hs_data = {}
for az in azs:
    for al in alts:
        hs_data[f"{az}_{al}"] = hillshade(dem8, az, al).tolist()

data8 = {
    "x": xs8.tolist(), "y": ys8.tolist(),
    "dem": dem8.tolist(),
    "hs": hs_data,
    "azs": azs, "alts": alts
}

script_L08 = f"""
const D = {json.dumps(data8)};
let az = 315, al = 45;

function nearestKey() {{
  let bestAz=D.azs[0], minDaz=999;
  D.azs.forEach(a=>{{ if(Math.abs(a-az)<minDaz){{minDaz=Math.abs(a-az);bestAz=a;}} }});
  let bestAl=D.alts[0], minDal=999;
  D.alts.forEach(a=>{{ if(Math.abs(a-al)<minDal){{minDal=Math.abs(a-al);bestAl=a;}} }});
  return bestAz+'_'+bestAl;
}}

function render() {{
  const hs = D.hs[nearestKey()];
  const traces = [
    {{x:D.x, y:D.y, z:hs, type:'heatmap', colorscale:'Greys',
      showscale:false, hoverinfo:'skip'}},
    {{x:D.x, y:D.y, z:D.dem, type:'contour', showscale:false,
      contours:{{coloring:'none', showlines:true}},
      line:{{color:'rgba(100,150,200,0.35)',width:0.8}},
      hovertemplate:'Elev: %{{z:.1f}} m<extra></extra>',showlegend:false}}
  ];
  const layout = {{
    paper_bgcolor:'#161b22', plot_bgcolor:'#1e2530',
    font:{{color:'#c9d1d9'}},
    xaxis:{{title:'Easting (m)',color:'#8b949e',gridcolor:'rgba(0,0,0,0)'}},
    yaxis:{{title:'Northing (m)',color:'#8b949e',gridcolor:'rgba(0,0,0,0)',scaleanchor:'x',scaleratio:1}},
    margin:{{l:80,r:40,t:30,b:60}}, height:500,
    title:{{text:'Hillshade — Azimuth: <b>'+az+'°</b>  |  Altitude: <b>'+al+'°</b>',
      font:{{color:'#c9d1d9',size:13}},x:0.5}}
  }};
  Plotly.react('plot', traces, layout, {{responsive:true,displayModeBar:false}});
}}

const ctrl=document.getElementById('controls');
const azLbl=document.createElement('label');
azLbl.innerHTML='Sun Azimuth: <span class="val" id="az-val">315°</span>&nbsp;(N=0, E=90, S=180, W=270)';
ctrl.appendChild(azLbl);
const azSl=document.createElement('input');
azSl.type='range';azSl.min=0;azSl.max=315;azSl.value=315;azSl.step=45;
azSl.oninput=()=>{{
  az=parseInt(azSl.value);
  document.getElementById('az-val').textContent=az+'°';render();
}};
ctrl.appendChild(azSl);

const alLbl=document.createElement('label');
alLbl.innerHTML='&nbsp;&nbsp;Sun Altitude: <span class="val" id="al-val">45°</span>&nbsp;(0=horizon, 90=overhead)';
ctrl.appendChild(alLbl);
const alSl=document.createElement('input');
alSl.type='range';alSl.min=15;alSl.max=60;alSl.value=45;alSl.step=15;
alSl.oninput=()=>{{
  al=parseInt(alSl.value);
  document.getElementById('al-val').textContent=al+'°';render();
}};
ctrl.appendChild(alSl);
render();
"""
save("L08_Hillshade.html",
     "L08 — Raster Analysis: Hillshade Illumination",
     "LECTURE 8",
     "Adjust sun azimuth and altitude. How does the illumination direction affect which terrain features are visible? Which direction is conventional for NZ maps?",
     "ENCN205 | By convention, hillshade uses a sun azimuth of 315° (NW) and altitude of 45°. Different settings emphasise different terrain features — this is a cartographic choice, not a fixed parameter.",
     script_L08)


# ── L09: Flow Accumulation Threshold ──────────────────────────────────────
np.random.seed(88)
rows9, cols9 = 50, 60
res9 = 50
# Synthetic DEM with clear drainage
x_o9, y_o9 = 1571000, 5179000
X9 = np.arange(x_o9, x_o9+cols9*res9, res9)
Y9 = np.arange(y_o9, y_o9+rows9*res9, res9)
XX9, YY9 = np.meshgrid(X9, Y9)
# Create valleys (streams) in the terrain
dem9 = (200 - 0.02*(XX9-x_o9) - 0.015*(YY9-y_o9)
        + 30*np.sin((XX9-x_o9)/600)
        - 20*np.exp(-((XX9-1572200)**2+(YY9-5180200)**2)/(300**2))
        - 15*np.exp(-((XX9-1572800)**2+(YY9-5179500)**2)/(250**2))
        + np.random.normal(0,1,XX9.shape))

# Simplified flow accumulation: use gradient magnitude as proxy
# High gradient magnitude -> ridges; low gradient + low elevation -> streams
dzdx9, dzdy9 = np.gradient(dem9, res9)
slope9 = np.sqrt(dzdx9**2+dzdy9**2)
# Accumulation proxy: higher where elevation is low relative to neighbours
from scipy.ndimage import uniform_filter
dem_smooth = uniform_filter(dem9, size=5)
accum = np.exp(-(dem9-dem_smooth+5)/3)  # simplified
accum = np.clip(accum, 0, 1) * 1000

# Stream masks at different thresholds
thresholds = [100, 200, 400, 600, 800]
stream_masks = {}
for t in thresholds:
    mask = (accum >= t).astype(float).tolist()
    stream_masks[str(t)] = mask

data9 = {"x": X9.tolist(), "y": Y9.tolist(),
         "dem": dem9.tolist(), "accum": accum.tolist(),
         "thresholds": thresholds,
         "masks": stream_masks}

script_L09 = f"""
const D = {json.dumps(data9)};
let thresh = 200;

function render() {{
  const mask = D.masks[String(thresh)];
  const streamX=[], streamY=[];
  const rows=D.y.length, cols=D.x.length;
  for(let r=0;r<rows;r++) for(let c=0;c<cols;c++)
    if(mask[r][c]>0){{ streamX.push(D.x[c]); streamY.push(D.y[r]); }}

  const n_cells=streamX.length;
  document.getElementById('stream-stat').textContent =
    'Threshold: '+thresh+' cells  |  Stream cells: '+n_cells+
    '  ('+Math.round(n_cells*100/(D.x.length*D.y.length))+'% of DEM)';

  const traces = [
    {{x:D.x, y:D.y, z:D.dem, type:'heatmap', colorscale:'Earth',
      showscale:true, colorbar:{{title:'Elev (m)',thickness:12}},
      hovertemplate:'Elev: %{{z:.1f}} m<extra></extra>'}},
    {{x:streamX, y:streamY, mode:'markers', type:'scatter', name:'Stream',
      marker:{{color:'#00b4d8',size:4,symbol:'circle'}},
      hoverinfo:'skip', showlegend:true}}
  ];
  const layout={{
    paper_bgcolor:'#161b22', plot_bgcolor:'#1e2530',
    font:{{color:'#c9d1d9'}},showlegend:true,
    legend:{{bgcolor:'#161b22',bordercolor:'#30363d',borderwidth:1}},
    xaxis:{{title:'Easting (m)',color:'#8b949e',gridcolor:'rgba(0,0,0,0)'}},
    yaxis:{{title:'Northing (m)',color:'#8b949e',gridcolor:'rgba(0,0,0,0)',scaleanchor:'x',scaleratio:1}},
    margin:{{l:80,r:60,t:30,b:60}},height:500,
    title:{{text:'Stream Extraction — Accumulation Threshold: <b>'+thresh+'</b>',
      font:{{color:'#c9d1d9',size:13}},x:0.5}}
  }};
  Plotly.react('plot',traces,layout,{{responsive:true,displayModeBar:false}});
}}

const ctrl=document.getElementById('controls');
const lbl=document.createElement('label');
lbl.innerHTML='Flow Accumulation Threshold: <span class="val" id="tv">200</span>';
ctrl.appendChild(lbl);
const sl=document.createElement('input');
sl.type='range';sl.min=0;sl.max=4;sl.value=1;sl.step=1;
sl.oninput=()=>{{
  thresh=D.thresholds[parseInt(sl.value)];
  document.getElementById('tv').textContent=thresh+' cells';
  render();
}};
ctrl.appendChild(sl);
const stat=document.createElement('div');
stat.id='stream-stat';stat.style='color:#00b4d8;font-weight:bold;margin-top:8px;width:100%';
document.querySelector('.controls').after(stat);
render();
"""
save("L09_FlowAccumulation.html",
     "L09 — Hydrological Analysis: Stream Extraction Threshold",
     "LECTURE 9",
     "Adjust the flow accumulation threshold to change the stream network density. Lower threshold = more streams; higher threshold = only main channels.",
     "ENCN205 | The threshold is an analyst choice with major consequences — too low adds false streams; too high misses real ones. Always validate the extracted network against known stream locations.",
     script_L09)


# ── L10: MCE Weight Sliders ────────────────────────────────────────────────
sites = [
    {"name":"Site A","hazard":0.8,"exposure":0.3,"vulnerability":0.6},
    {"name":"Site B","hazard":0.4,"exposure":0.9,"vulnerability":0.4},
    {"name":"Site C","hazard":0.6,"exposure":0.6,"vulnerability":0.7},
    {"name":"Site D","hazard":0.9,"exposure":0.5,"vulnerability":0.2},
    {"name":"Site E","hazard":0.3,"exposure":0.4,"vulnerability":0.9},
    {"name":"Site F","hazard":0.7,"exposure":0.7,"vulnerability":0.5},
]
data10 = {"sites": sites}

script_L10 = f"""
const D = {json.dumps(data10)};
let wH=0.33, wE=0.33, wV=0.34;

function render() {{
  const scores = D.sites.map(s => wH*s.hazard + wE*s.exposure + wV*s.vulnerability);
  const order = scores.map((_,i)=>i).sort((a,b)=>scores[b]-scores[a]);
  const ranked = order.map((idx,rank)=>{{
    return {{name:D.sites[idx].name, score:scores[idx], rank:rank+1,
             h:D.sites[idx].hazard, e:D.sites[idx].exposure, v:D.sites[idx].vulnerability}};
  }});

  const cols = ranked.map(s=>{{
    if(s.rank===1) return '#ff4444';
    if(s.rank===2) return '#ff8a65';
    return '#334466';
  }});

  const barTrace = {{
    x: ranked.map(s=>s.name+' (#'+s.rank+')'),
    y: ranked.map(s=>parseFloat(s.score.toFixed(3))),
    type:'bar', marker:{{color:cols}},
    text: ranked.map(s=>s.score.toFixed(3)),
    textposition:'outside',
    hovertemplate:'%{{x}}<br>Risk score: %{{y:.3f}}<extra></extra>'
  }};

  // Breakdown bar chart
  const hTrace={{x:ranked.map(s=>s.name),y:ranked.map(s=>s.h*wH),name:'Hazard',
    type:'bar',marker:{{color:'rgba(255,80,50,0.8)'}}}};
  const eTrace={{x:ranked.map(s=>s.name),y:ranked.map(s=>s.e*wE),name:'Exposure',
    type:'bar',marker:{{color:'rgba(255,200,50,0.8)'}}}};
  const vTrace={{x:ranked.map(s=>s.name),y:ranked.map(s=>s.v*wV),name:'Vulnerability',
    type:'bar',marker:{{color:'rgba(50,180,100,0.8)'}}}};

  const layout1={{
    paper_bgcolor:'#161b22',plot_bgcolor:'#1e2530',font:{{color:'#c9d1d9'}},
    showlegend:false,
    xaxis:{{color:'#8b949e',gridcolor:'#21262d'}},
    yaxis:{{title:'Composite Risk Score',color:'#8b949e',gridcolor:'#21262d',range:[0,1.1]}},
    margin:{{l:70,r:20,t:40,b:60}},height:260,
    title:{{text:'Site Risk Rankings  |  Weights: H='+wH.toFixed(2)+' E='+wE.toFixed(2)+' V='+wV.toFixed(2),
      font:{{color:'#c9d1d9',size:12}},x:0.5}}
  }};
  const layout2={{
    paper_bgcolor:'#161b22',plot_bgcolor:'#1e2530',font:{{color:'#c9d1d9'}},
    barmode:'stack',showlegend:true,
    legend:{{bgcolor:'#161b22',bordercolor:'#30363d',borderwidth:1,orientation:'h',y:-0.3}},
    xaxis:{{color:'#8b949e',gridcolor:'#21262d'}},
    yaxis:{{title:'Contribution to Score',color:'#8b949e',gridcolor:'#21262d',range:[0,1.1]}},
    margin:{{l:70,r:20,t:10,b:80}},height:220
  }};
  Plotly.react('plot-rank',[barTrace],layout1,{{responsive:true,displayModeBar:false}});
  Plotly.react('plot-stack',[hTrace,eTrace,vTrace],layout2,{{responsive:true,displayModeBar:false}});
}}

document.getElementById('plot').id='plot-rank';
const stackDiv=document.createElement('div');stackDiv.id='plot-stack';
document.getElementById('plot-rank').after(stackDiv);

function makeSlider(id, label, initVal, onChange) {{
  const ctrl=document.getElementById('controls');
  const row=document.createElement('div');
  row.style='display:flex;align-items:center;gap:8px;';
  const lbl=document.createElement('label');
  lbl.innerHTML=label+': <span class="val" id="'+id+'-v">'+initVal.toFixed(2)+'</span>';
  const sl=document.createElement('input');
  sl.type='range';sl.min=0;sl.max=100;sl.value=Math.round(initVal*100);sl.step=1;sl.id=id+'-sl';
  sl.oninput=onChange;
  row.appendChild(lbl);row.appendChild(sl);ctrl.appendChild(row);
}}

makeSlider('wh','Hazard weight',wH,()=>{{
  wH=parseInt(document.getElementById('wh-sl').value)/100;
  document.getElementById('wh-v').textContent=wH.toFixed(2);
  // normalise
  const tot=wH+wE+wV; wH/=tot;wE/=tot;wV/=tot;
  document.getElementById('wh-v').textContent=wH.toFixed(2);
  document.getElementById('we-v').textContent=wE.toFixed(2);
  document.getElementById('wv-v').textContent=wV.toFixed(2);
  render();
}});
makeSlider('we','Exposure weight',wE,()=>{{
  wE=parseInt(document.getElementById('we-sl').value)/100;
  document.getElementById('we-v').textContent=wE.toFixed(2);
  const tot=wH+wE+wV; wH/=tot;wE/=tot;wV/=tot;
  document.getElementById('wh-v').textContent=wH.toFixed(2);
  document.getElementById('we-v').textContent=wE.toFixed(2);
  document.getElementById('wv-v').textContent=wV.toFixed(2);
  render();
}});
makeSlider('wv','Vulnerability weight',wV,()=>{{
  wV=parseInt(document.getElementById('wv-sl').value)/100;
  document.getElementById('wv-v').textContent=wV.toFixed(2);
  const tot=wH+wE+wV; wH/=tot;wE/=tot;wV/=tot;
  document.getElementById('wh-v').textContent=wH.toFixed(2);
  document.getElementById('we-v').textContent=wE.toFixed(2);
  document.getElementById('wv-v').textContent=wV.toFixed(2);
  render();
}});
render();
"""
save("L10_MCE_Weights.html",
     "L10 — Risk Assessment: Multi-Criteria Evaluation Weight Sensitivity",
     "LECTURE 10",
     "Adjust the Hazard, Exposure, and Vulnerability weights. Watch how the site ranking changes. Can you find a weighting that makes every site rank 1st?",
     "ENCN205 | MCE results are highly sensitive to weight choices. This is why sensitivity analysis is mandatory before presenting MCE results to a client or regulator.",
     script_L10)


print("All 10 HTML demos built.")
