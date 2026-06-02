# Advanced GIS for Civil & Environmental Systems

**Level:** 400/600 (fourth-year elective, cross-creditable to postgraduate)
**Duration:** 12 teaching weeks (24 lectures + 24 labs)
**Prerequisites:** GISC101 (Introduction to GIS), ENCN205 (Python fundamentals)
**Target launch:** 2028

## Course Purpose

Students who have completed the second-year GIS introduction already know how to manage layers, projections, and classic vector/raster analyses. This course moves them from knowing the tools to designing, deploying, and critiquing spatial-data pipelines for decision-making in civil-infrastructure and environmental-risk contexts. The emphasis is on contemporary Python-based workflows — cloud-hosted datasets, remote sensing, machine-learning models, and programmatic visualisation — all anchored in Aotearoa New Zealand case studies.

## Course Learning Outcomes

On successful completion of this course, students will be able to:

1. **Create** publication-quality static, thematic, and interactive maps programmatically using Python, and automate map production for batch and atlas workflows.
2. **Use** cloud-based geospatial platforms (Google Earth Engine, spatial databases) and build reproducible, parameterised spatial analysis pipelines.
3. **Analyse** satellite imagery programmatically — computing spectral indices, performing change detection, and building end-to-end Earth observation workflows.
4. **Build** and **evaluate** machine-learning models (random forest, gradient boosting) for spatial classification and hazard susceptibility mapping, with rigorous spatial cross-validation and uncertainty quantification.
5. **Design** integrated spatial analytics solutions that combine multiple techniques to address sustainability, vulnerability, and multi-criteria decision problems using real New Zealand data.
6. **Critically assess** ethical dimensions of spatial analytics, including data sovereignty, algorithmic bias, and kaitiakitanga.

## Module Summary

### Module 1: Programmatic Map Generation (Weeks 1–2)

Transitions students from GUI-based mapping (QGIS/ArcGIS) to Python-coded cartography. Covers the geospatial Python stack (geopandas, matplotlib, contextily), thematic mapping with classification schemes (mapclassify), interactive web maps (folium, Plotly), and automated batch map production.

| Lecture | Topic |
|---------|-------|
| L1 | Introduction to Programmatic Cartography |
| L2 | Thematic Mapping in Python |
| L3 | Interactive and Web Maps |
| L4 | Automated Map Production |

**Assessment:** Assignment 1 — Programmatic Map Portfolio (static maps, interactive map, automated pipeline)

---

### Module 2: Cloud GIS & Spatial Pipelines (Weeks 3–4)

Introduces cloud-based geospatial infrastructure and reproducible analysis workflows. Covers cloud platforms and NZ open data governance, Google Earth Engine Python API, spatial databases (PostGIS/SpatiaLite), and pipeline design with parameterisation, logging, and testing.

| Lecture | Topic |
|---------|-------|
| L5 | Cloud GIS Fundamentals |
| L6 | Google Earth Engine Python API |
| L7 | Spatial Databases & PostGIS |
| L8 | Reproducible Spatial Pipelines |

**Assessment:** Assignment 2 — Cloud Spatial Pipeline (GEE analysis, spatial SQL, reproducible pipeline)

---

### Module 3: Remote Sensing in Python (Weeks 5–6)

Builds on GISC101 remote sensing fundamentals with fully programmatic workflows. Covers satellite imagery access (STAC, rasterio, xarray), spectral indices and image processing, multi-temporal change detection with accuracy assessment, and large-scale Earth observation pipelines.

| Lecture | Topic |
|---------|-------|
| L9 | Satellite Imagery Fundamentals in Python |
| L10 | Spectral Indices & Image Processing |
| L11 | Change Detection |
| L12 | Earth Observation Workflows |

**Assessment:** Assignment 3 — Remote Sensing Analysis (spectral indices, change detection, written interpretation)

---

### Module 4: Machine Learning for Spatial Data (Weeks 7–8)

Introduces supervised learning for spatial prediction — from feature engineering through to uncertainty-aware output maps. Covers spatial autocorrelation and cross-validation, random forests and gradient boosting, hazard susceptibility and suitability mapping, SHAP interpretation, and communicating uncertainty to stakeholders. All CPU-based (no GPU required).

| Lecture | Topic |
|---------|-------|
| L13 | Introduction to Spatial Machine Learning |
| L14 | Classification & Regression |
| L15 | Susceptibility & Suitability Mapping |
| L16 | Uncertainty & Validation |

**Assessment:** Assignment 4 — Spatial ML Pipeline (land cover classification, susceptibility mapping, uncertainty report)

---

### Module 5: Integration & Sustainability (Weeks 9–10)

Integrates all prior skills into applied sustainability and decision-making contexts. Covers carbon footprinting, nature-based solutions siting, social vulnerability indexing, environmental justice, multi-criteria decision analysis (AHP, sensitivity analysis, scenario modelling), and kaitiakitanga perspectives. Culminates in a capstone project workshop.

| Lecture | Topic |
|---------|-------|
| L17 | GIS for Sustainability |
| L18 | Social Vulnerability & Environmental Justice |
| L19 | Multi-Criteria Decision Analysis in Python |
| L20 | Capstone Project Workshop |

**Assessment:** Assignment 5 — Capstone Integration Project (proposal, end-to-end pipeline, reflective report)

---

### Module 6: Spatial Dashboards & Web Applications (Weeks 11–12)

Takes students from analysis notebooks to shareable, interactive products. Covers Streamlit fundamentals, embedding folium/plotly maps, user-driven filtering, multi-page app architecture, caching and performance, live data feeds (GeoNet API, ECAN sensors), auto-refreshing dashboards, and deployment to Streamlit Community Cloud. Concludes with project demonstrations and structured peer review.

| Lecture | Topic |
|---------|-------|
| L21 | Spatial Dashboards with Streamlit |
| L22 | Building Spatial Web Applications |
| L23 | Real-time GIS & Sensor Data |
| L24 | Project Showcase & Peer Review |

**Assessment:** Assignment 6 — Spatial Dashboard Deployment (design document, working Streamlit app, live demo, peer review)

---

## Assessment Scheme

| Assessment | Weight | Due |
|------------|--------|-----|
| Assignment 1: Programmatic Map Portfolio | TBD | End of Week 3 |
| Assignment 2: Cloud Spatial Pipeline | TBD | End of Week 5 |
| Assignment 3: Remote Sensing Analysis | TBD | End of Week 7 |
| Assignment 4: Spatial ML Pipeline | TBD | End of Week 9 |
| Assignment 5: Capstone Integration Project | TBD | End of Week 12 |
| Assignment 6: Spatial Dashboard Deployment | TBD | End of Week 14 |

All assignments are individual. Each includes an AI policy permitting use for syntax and debugging, with mandatory documentation and a brief oral check to verify understanding.

## Pedagogy

- **Slides + labs** format: each lecture has a concept-focused slide deck (18–20 slides with speaker notes) followed by a hands-on Jupyter notebook lab.
- **Synthetic Canterbury data** ensures all labs run without internet access or special credentials, while remaining grounded in realistic NZ geography and scenarios.
- **Progressive skill building**: each module builds on the previous — Module 1 skills (mapping) are used in every subsequent module; Module 2 skills (pipelines) structure the ML and capstone work.
- **Constructive alignment**: every assessment traces back to specific learning outcomes at appropriate Bloom's taxonomy levels (Apply through Create).

## Technical Requirements

### Python packages
```
geopandas, matplotlib, contextily, mapclassify, folium, plotly,
earthengine-api, geemap, sqlalchemy,
rasterio, xarray, rioxarray, rasterstats,
scikit-learn, shap, xgboost,
streamlit, streamlit-folium, requests,
numpy, pandas, shapely
```

### Software
- Python 3.10+ with Anaconda or equivalent
- Jupyter Lab or Jupyter Notebook
- Google Earth Engine account (free for academic use)
- No GPU, VR/AR headsets, or specialised hardware required

## File Structure

```
AdvancedGIS/
├── COURSE_OVERVIEW.md
├── Module1_MapGeneration/
│   ├── MODULE_OVERVIEW.md
│   ├── slides/
│   │   ├── build_L1_slides.py ... build_L4_slides.py
│   │   ├── L1_Intro_Programmatic_Cartography.pptx ... L4_Automated_Map_Production.pptx
│   │   └── figures/
│   ├── notebooks/
│   │   └── Lab1_...ipynb ... Lab4_...ipynb
│   └── assignment/
│       └── Assignment1_Map_Portfolio.md
├── Module2_CloudGIS/
│   ├── (same structure: overview, slides, notebooks, assignment)
├── Module3_RemoteSensing/
│   ├── ...
├── Module4_SpatialML/
│   ├── ...
├── Module5_Integration/
│   ├── ...
└── Module6_Dashboards/
    ├── ...
```

Each module contains:
- 1 module overview with learning outcomes and alignment matrix
- 4 slide build scripts (Python, re-runnable to regenerate .pptx)
- 4 PowerPoint slide decks (~20 slides each, with embedded figures and speaker notes)
- 4 Jupyter lab notebooks (synthetic NZ data, guided exercises, TODO markers)
- 1 assignment brief with detailed rubric

**Total: 6 modules, 24 lectures, 24 labs, 6 assignments, ~480 slides**

## Vertical Alignment with GISC101 and ENCN205

| GISC101 Foundation | Advanced GIS Extension |
|--------------------|----------------------|
| L7–L9: Spatial data, projections, ethics | M2: Cloud infrastructure, data governance, spatial databases |
| L10–L13: Vector/raster analysis | M3: Programmatic raster analysis, spectral indices |
| L14–L15: Basics of mapmaking, MCE | M1: Programmatic mapping; M5 L19: MCDA in Python |
| L16–L17: Remote sensing fundamentals | M3: Remote sensing pipelines, change detection |
| L19: Interpolation, kernel density | M4: ML-based spatial prediction |
| L20–L22: Movement analytics, network analysis | M5: Sustainability, connectivity analysis |
| ENCN205: Python basics, statistics | All modules: Python-first workflows throughout |
