# Module 1: Programmatic Map Generation

**Course:** Advanced GIS for Civil & Environmental Systems (400/600-level)
**Duration:** 4 lectures across 2 weeks
**Prerequisites:** GISC101 (spatial data fundamentals, projections, vector/raster analysis, basic mapmaking, remote sensing), ENCN205 (Python basics)

## Module Learning Outcomes

On successful completion of this module, students will be able to:

| # | Outcome | Bloom's Level |
|---|---------|---------------|
| MLO1 | **Create** static thematic maps programmatically using Python (geopandas, matplotlib), explaining why code-based workflows are preferred over GUI-based tools for reproducibility and automation | Create (L6) |
| MLO2 | **Apply** cartographic design principles — classification schemes, colour theory, and layout composition — through Python code to produce publication-quality maps | Apply (L3) |
| MLO3 | **Develop** interactive web maps using folium and plotly that communicate spatial patterns to diverse audiences | Create (L6) |
| MLO4 | **Design** automated map production pipelines that batch-generate maps across regions or time periods for reporting workflows | Create (L6) |

## Lecture Sequence

### Lecture 1: Introduction to Programmatic Cartography
- Why code-based maps: reproducibility, version control, automation, scalability
- The Python geospatial ecosystem: geopandas, matplotlib, shapely, contextily
- First maps with `GeoDataFrame.plot()`
- Map anatomy in code: title, legend, scale bar, north arrow, CRS labels
- Adding basemaps with contextily
- **Lab notebook:** Load Canterbury earthquake catalogue and regional boundaries; create a first programmatic map

### Lecture 2: Thematic Mapping in Python
- Choropleth maps programmatically (building on GISC101 L15 concepts)
- Classification schemes in code: `mapclassify` (Equal Interval, Quantile, Natural Breaks, Fisher-Jenks)
- Graduated and proportional symbol maps
- Colour theory: sequential, diverging, qualitative palettes; colourblind-safe design
- Multi-panel map layouts and subplots
- **Lab notebook:** Create thematic maps of Canterbury population, land use, and earthquake data

### Lecture 3: Interactive and Web Maps
- From static to interactive: the Leaflet.js ecosystem
- Folium fundamentals: tiles, markers, popups, tooltips
- Interactive choropleths with GeoJSON overlays
- Layer control and feature groups
- Plotly Express for spatial scatter and choropleth
- Exporting to standalone HTML
- **Lab notebook:** Build an interactive Canterbury hazard explorer with folium

### Lecture 4: Automated Map Production
- Map templates and style functions
- Batch map generation: looping over regions, time steps, scenarios
- Atlas-style workflows: one map per territorial authority
- Publication-quality export: DPI, formats (PNG, SVG, PDF), font embedding
- Integration with reporting: maps into automated PDF/HTML reports
- **Lab notebook:** Build a Canterbury district atlas generator

## Assessment

**Assignment 1: Programmatic Map Portfolio** (individual, due end of Week 3)
- Part A (30%): Static thematic maps — create 3 publication-quality maps of Canterbury spatial data using appropriate classification and colour schemes
- Part B (30%): Interactive map — build a folium-based interactive map with multiple layers, popups, and a layer control
- Part C (40%): Automated pipeline — write a Python script that batch-generates a set of maps from a provided dataset, demonstrating templating and reproducibility

### Alignment Matrix

| Assessment Part | MLO Assessed | Bloom's Level Tested |
|-----------------|--------------|----------------------|
| Part A          | MLO1, MLO2   | Apply, Create        |
| Part B          | MLO3         | Create               |
| Part C          | MLO4         | Create, Evaluate     |

## Required Python Packages

```
geopandas
matplotlib
contextily
mapclassify
folium
plotly
shapely
pandas
numpy
```

## Data Sources (NZ/Canterbury)

- LINZ Data Service: regional boundaries, building outlines, road centrelines
- GeoNet: earthquake catalogue
- Stats NZ: census meshblock data (population, dwellings)
- ECAN: land use, river networks
- OpenStreetMap: points of interest
