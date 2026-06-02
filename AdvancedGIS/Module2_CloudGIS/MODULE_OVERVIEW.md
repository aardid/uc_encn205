# Module 2: Cloud GIS & Spatial Pipelines

**Course:** Advanced GIS for Civil & Environmental Systems (400/600-level)
**Duration:** 4 lectures across 2 weeks (Weeks 3-4)
**Prerequisites:** Module 1 (Programmatic Map Generation)

## Module Learning Outcomes

| # | Outcome | Bloom's Level |
|---|---------|---------------|
| MLO1 | **Explain** the architecture of cloud-based GIS platforms and when they are preferred over desktop workflows | Understand (L2) |
| MLO2 | **Use** Google Earth Engine's Python API to access, filter, and analyse satellite imagery archives at scale | Apply (L3) |
| MLO3 | **Design** spatial database schemas in PostGIS and write SQL queries for spatial analysis | Create (L6) |
| MLO4 | **Build** reproducible, parameterised spatial analysis pipelines that chain data ingestion, processing, and output | Create (L6) |

## Lecture Sequence

### Lecture 5: Cloud GIS Fundamentals
- Why cloud GIS: local vs cloud processing trade-offs
- Platform landscape: Google Earth Engine, ArcGIS Online, QGIS Cloud, AWS/Azure geospatial
- Data governance: licensing, sovereignty, LINZ/Stats NZ open data policies
- Cloud tile services: XYZ tiles, WMS/WMTS, vector tiles
- Case study: Canterbury LiDAR/DEM repository as a shared cloud resource

### Lecture 6: Google Earth Engine Python API
- GEE architecture: server-side vs client-side computation
- Connecting via `ee.Initialize()` and authentication
- Image collections: filtering by date, bounds, cloud cover
- Computing spectral indices (NDVI) over Canterbury
- Reducing, compositing, and exporting results
- Case study: seasonal vegetation change in Canterbury Plains

### Lecture 7: Spatial Databases & PostGIS
- Why databases: limitations of file-based GIS at scale
- PostgreSQL/PostGIS architecture and spatial types
- Spatial SQL: ST_Contains, ST_Intersects, ST_Buffer, ST_Distance
- Spatial indexing (GiST) and query optimisation
- Connecting from Python: sqlalchemy + geopandas `read_postgis()`
- Case study: querying LINZ building outlines within flood zones

### Lecture 8: Reproducible Spatial Pipelines
- Pipeline design: modular functions, configuration files, logging
- Parameterised workflows: click/argparse for CLI tools
- Data versioning and provenance tracking
- Automating with scripts: cron jobs, GitHub Actions for spatial data
- Case study: automated Canterbury earthquake report generator

## Assessment

**Assignment 2: Cloud Spatial Pipeline** (individual, due end of Week 5)
- Part A (30%): GEE analysis — use the Earth Engine Python API to compute a temporal composite and extract statistics for Canterbury
- Part B (30%): Spatial SQL — write PostGIS queries to answer spatial questions about NZ infrastructure data
- Part C (40%): Reproducible pipeline — build a parameterised Python script that ingests, processes, and maps spatial data end-to-end

## Required Python Packages
```
earthengine-api, geemap, geopandas, sqlalchemy, psycopg2, matplotlib, contextily, pandas, click
```
