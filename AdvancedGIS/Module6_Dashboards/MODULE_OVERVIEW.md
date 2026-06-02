# Module 6: Spatial Dashboards & Web Applications

**Course:** Advanced GIS for Civil & Environmental Systems (400/600-level)
**Duration:** 4 lectures across 2 weeks (Weeks 11-12)
**Prerequisites:** Modules 1-5. Students should be comfortable with geopandas, folium, plotly, and have built complete spatial analysis pipelines.

## Module Learning Outcomes

| # | Outcome | Bloom's Level |
|---|---------|---------------|
| MLO1 | **Build** interactive spatial dashboards using Streamlit that embed maps (folium/plotly), data tables, and user-driven filtering controls | Create (L6) |
| MLO2 | **Design** multi-page spatial web applications with caching, layout, and performance considerations for real-world datasets | Create (L6) |
| MLO3 | **Integrate** live data feeds (APIs, sensor streams) into auto-refreshing spatial dashboards | Apply (L3) |
| MLO4 | **Deploy** a spatial web application to a cloud platform and present it to a technical audience | Create (L6) |

## Lecture Sequence

### Lecture 21: Spatial Dashboards with Streamlit
- Why dashboards: from notebooks to shareable products
- Streamlit fundamentals: layout, widgets, state management
- Embedding folium maps in Streamlit (streamlit-folium)
- Embedding plotly charts and maps
- User-driven filtering: sliders, dropdowns, date pickers controlling spatial views
- Deploying to Streamlit Community Cloud
- Case study: Canterbury earthquake explorer dashboard

### Lecture 22: Building Spatial Web Applications
- Multi-page Streamlit apps: navigation, shared state
- Performance: caching with @st.cache_data, data management
- Connecting to external data: APIs, databases, cloud storage
- Layout and UX design for spatial applications
- Responsive design considerations
- Case study: Canterbury Hazard Dashboard (multi-layer, multi-page)

### Lecture 23: Real-time GIS & Sensor Data
- Streaming data concepts: APIs, webhooks, polling
- Accessing live NZ data feeds: GeoNet earthquakes API, ECAN air/water quality
- Auto-refreshing dashboards: st.rerun, polling intervals
- Time-series display: live-updating charts and maps
- Alert systems: threshold-based notifications
- Case study: live earthquake monitor for Canterbury

### Lecture 24: Project Showcase & Peer Review
- Course synthesis: connecting all 6 modules
- Student project demonstrations (5-min demos)
- Structured peer review and feedback
- Industry perspectives: what spatial dashboards look like in practice
- Career pathways: consulting, government, research
- Course evaluation and reflection

## Assessment

**Assignment 6: Spatial Dashboard Deployment** (individual, due end of Week 14 — 2 weeks after module)
- Part A (20%): Dashboard design document — wireframe, data sources, user stories, technical architecture
- Part B (50%): Working Streamlit application — deployed and accessible via URL, integrating at least 2 spatial visualisation types and 1 live or dynamic data source
- Part C (20%): Live demo — 5-minute demonstration to class with Q&A
- Part D (10%): Peer review — structured written feedback on 2 other students' dashboards

## Required Python Packages
```
streamlit, streamlit-folium, folium, plotly, geopandas, pandas, numpy, requests, matplotlib
```
