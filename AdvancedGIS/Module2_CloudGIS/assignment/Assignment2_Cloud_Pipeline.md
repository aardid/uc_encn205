# Assignment 2 --- Cloud Spatial Pipeline

**Course:** Advanced GIS (ENCN4XX/ENCN6XX), University of Canterbury  
**Module:** Module 2 --- Cloud GIS & Spatial Pipelines  
**Weight:** Part of overall course assessment (exact weighting TBD by course coordinator)  
**Due:** End of Week 5 (one week after module completion)  
**Submission:** Python scripts (`.py`) and/or Jupyter notebooks (`.ipynb`) + all output files, submitted via Learn  
**Mode:** Individual work

---

## Overview

In this assignment you will demonstrate your ability to work with cloud-based geospatial platforms, spatial databases, and reproducible analysis pipelines. The assignment integrates skills from all four lectures in Module 2: cloud GIS fundamentals, Google Earth Engine, spatial databases, and reproducible pipeline design.

The assignment is structured in three parts. Part A tests your ability to use Google Earth Engine for satellite-based spatial analysis. Part B assesses your spatial SQL skills. Part C requires you to build a complete, parameterised spatial analysis pipeline that could be run by someone else on different data without modifying the code.

**Total marks: 100**

---

## Data

You may use any combination of the following data sources:

- **Google Earth Engine Data Catalog** (Sentinel-2, Landsat, MODIS, terrain, land cover)
- **LINZ Data Service** (https://data.linz.govt.nz/) --- building outlines, parcels, transport networks, topographic data
- **Stats NZ Geographic Data** (https://datafinder.stats.govt.nz/) --- statistical boundaries, census meshblocks
- **GeoNet** (https://www.geonet.org.nz/) --- earthquake catalogue, volcanic activity
- **Environment Canterbury Open Data** (https://opendata.canterburymaps.govt.nz/) --- flood zones, land use, environmental monitoring
- Any other publicly available and appropriately licensed spatial dataset relevant to Canterbury/New Zealand

**You must cite all data sources** in your submission, including the dataset name, provider, access date, and licence.

---

## Part A: Google Earth Engine Analysis (30 marks)

Use the Google Earth Engine Python API (`ee` + `geemap`) to perform a temporal satellite analysis over Canterbury.

### Task

1. **Select an image collection** (e.g., Sentinel-2 Surface Reflectance, Landsat 8/9, or MODIS) and define a Canterbury study area (15 marks)
   - Define a region of interest covering at least one Canterbury district
   - Filter the collection by date range (at least 12 months), cloud cover (< 20%), and spatial bounds
   - Compute a temporal composite (e.g., median composite, seasonal composites, or before/after comparison)
   - Compute at least one spectral index (e.g., NDVI, NDWI, NDBI, NBR) from the composite

2. **Extract and visualise statistics** (15 marks)
   - Compute zonal statistics for your spectral index across at least 3 subregions (e.g., districts, land cover classes, or elevation bands)
   - Create at least one publication-quality map of your composite or index using `geemap` or by exporting to `matplotlib`
   - Present the zonal statistics in a clear table or chart
   - Write a brief interpretation (100--200 words) explaining what the spatial patterns reveal

### Requirements

- All GEE operations must use server-side computation (`ee.Image`, `ee.ImageCollection`, `ee.Reducer`) --- do not download raw imagery and process locally
- Include your GEE authentication setup (but redact any personal tokens)
- Your code must run from top to bottom in a Jupyter notebook

---

## Part B: Spatial SQL (30 marks)

Write spatial queries to answer questions about New Zealand spatial infrastructure data. You may use either PostGIS (if available) or SpatiaLite (recommended for portability).

### Task

Answer the following spatial questions using SQL. For each question, provide:
- The complete SQL query
- The result (as a table or summary)
- A brief explanation (1--2 sentences) of what the result means

**Questions (6 marks each):**

1. **Containment:** How many buildings (from LINZ building outlines or synthetic data) are located within each Canterbury district? Report counts per district, ordered by count descending.

2. **Proximity:** Which buildings are within 500 metres of a major river or waterway? Report the count and total footprint area (m^2) of buildings in this riparian buffer zone.

3. **Intersection:** What is the total area (km^2) of overlap between residential land-use zones and flood hazard zones in Canterbury? (You may use synthetic flood zone polygons if real data is unavailable.)

4. **Distance:** What is the average distance (km) from each district centroid to the nearest hospital or emergency service location? (You may use synthetic point locations.)

5. **Aggregation:** For each district, compute the total road network length (km) within its boundaries. Which district has the highest road density (km of road per km^2 of district area)?

### Requirements

- You may create synthetic datasets (using Python) if you cannot access the real LINZ/Stats NZ data, but clearly state which datasets are synthetic
- If using SpatiaLite, show your database creation and data loading steps
- If using PostGIS, include connection details (redact credentials) and show how you loaded the data
- Include at least one spatial index creation statement and explain why it improves performance

---

## Part C: Reproducible Pipeline (40 marks)

Build a parameterised Python script (or set of scripts) that ingests, processes, and maps spatial data end-to-end. The pipeline should be reproducible: someone else should be able to run it on a different machine with minimal setup.

### Task

Build a pipeline that performs the following steps:

1. **Ingest** spatial data (from files, an API, or a database) (8 marks)
2. **Validate** the data (check CRS, handle missing values, verify geometry) (5 marks)
3. **Process** the data using at least two spatial operations (buffer, join, overlay, aggregate, clip, etc.) (10 marks)
4. **Generate output**: at least one map (PNG, 200+ DPI) and one summary table (CSV) (7 marks)
5. **Parameterise** the pipeline using a configuration dictionary or YAML file so that key inputs (file paths, thresholds, CRS, output directory) can be changed without modifying the code (5 marks)
6. **Log** every major step using Python's `logging` module (5 marks)

### Requirements

- The pipeline must be runnable from a Jupyter notebook OR as a standalone `.py` script
- All functions must have docstrings explaining parameters and return values
- Include a `metadata.json` or equivalent provenance record in the output directory, recording: input files, parameters used, run timestamp, and output files created
- The pipeline must run without errors on synthetic or provided data (do not depend on data that the marker cannot access)

### Suggested Topics (choose one or propose your own)

- **Earthquake report generator:** ingest GeoNet earthquake data, filter by region/date/magnitude, compute statistics per district, generate a summary map
- **Building exposure analysis:** load building outlines and hazard zones, compute the number and area of exposed buildings per zone, generate a risk map
- **Land cover change detector:** load two time periods of land cover data, compute change statistics, map areas of significant change
- **Transport accessibility analysis:** compute distances from population centres to key infrastructure (hospitals, schools), map accessibility zones

---

## Submission Checklist

Before submitting, verify that your submission includes:

- [ ] Part A: Jupyter notebook with GEE analysis, maps, statistics, and interpretation
- [ ] Part B: Notebook or script with all 5 SQL queries, results, and explanations
- [ ] Part C: Pipeline script/notebook with modular functions, config, logging, and outputs
- [ ] All generated outputs (maps as PNG, tables as CSV, metadata as JSON)
- [ ] A "Data Sources" section citing every dataset used (name, provider, date, licence)
- [ ] A "Tools Used" section documenting any AI or external tool assistance (see AI Policy below)
- [ ] `requirements.txt` or environment specification listing all Python packages needed

---

## AI Policy

You may use AI tools (e.g., ChatGPT, GitHub Copilot, Claude) to assist with:

- Python syntax and debugging
- Understanding library documentation and SQL syntax
- Troubleshooting error messages
- Generating boilerplate code (e.g., argparse setup, logging configuration)

However, you **must**:

1. **Make your own analytical and design decisions** and justify them in your own words. AI-generated explanations that lack specificity to your data and context will not receive full marks.
2. **Document all AI assistance** in a "Tools Used" section at the end of your submission. For each instance, briefly describe the prompt or query and how the output was used.
3. **Be prepared to explain any code** in your submission during a brief **oral check (approximately 5 minutes)** that may be scheduled after submission. You should be able to walk through your pipeline, explain design decisions, and modify a function on the spot.

The pipeline design in Part C is specifically designed to assess genuine engineering judgement: how you structure code, handle errors, and parameterise workflows. Submissions that are clearly AI-generated monoliths without evidence of iterative design thinking will be assessed accordingly.

---

## Rubric

### Overview

Each criterion is assessed on a four-level scale. The table below provides specific, observable descriptors for each level.

| Level | Grade Range | General Descriptor |
|---|---|---|
| **Excellent** | A (85--100%) | Exceeds expectations; demonstrates mastery and independent judgement |
| **Good** | B (70--84%) | Meets all requirements competently with minor issues |
| **Satisfactory** | C (55--69%) | Meets most requirements but with notable gaps or errors |
| **Inadequate** | D/E (0--54%) | Fails to meet minimum requirements; major omissions or errors |

---

### Criterion 1: Technical Execution (Code Quality and Correct Use of Tools)

*Applies to Parts A, B, and C*

| Level | Descriptor |
|---|---|
| **Excellent** | Code is clean, well-organised, and follows Python conventions (PEP 8). Functions are modular with clear docstrings. GEE operations use server-side computation correctly. SQL queries are syntactically correct, efficient, and use appropriate spatial functions. Pipeline code is structured with separate functions for each stage. The submission runs without errors from top to bottom. |
| **Good** | Code is readable and mostly well-organised. GEE and SQL are used correctly with minor inefficiencies. Pipeline functions are defined and used appropriately. The submission runs without errors. |
| **Satisfactory** | Code works but is poorly structured (e.g., monolithic cells, copy-pasted blocks, hardcoded paths). Some GEE operations are client-side when they should be server-side. SQL queries work but are inefficient (e.g., missing indexes, unnecessary subqueries). Minor runtime warnings. |
| **Inadequate** | Code contains significant errors, does not run, or produces incorrect results. GEE API is misused. SQL queries are syntactically broken or return wrong results. Pipeline lacks modular structure. |

---

### Criterion 2: Spatial Analysis Quality

*Applies to Parts A and B*

| Level | Descriptor |
|---|---|
| **Excellent** | GEE analysis demonstrates thoughtful selection of imagery, appropriate compositing strategy, and meaningful spectral index computation. Zonal statistics are computed correctly and interpreted with domain knowledge. SQL queries efficiently answer the spatial questions and use appropriate spatial functions (ST_Contains, ST_Intersects, ST_Buffer, etc.). Results are validated and make physical/geographic sense. |
| **Good** | GEE analysis uses appropriate methods with minor issues in interpretation or compositing choices. SQL queries are correct and use appropriate spatial functions. Results are reasonable and briefly interpreted. |
| **Satisfactory** | GEE analysis works but uses a simplistic approach (e.g., single image instead of composite, no cloud filtering). SQL queries answer the questions but use suboptimal spatial functions or miss edge cases. Interpretation is superficial. |
| **Inadequate** | GEE analysis is fundamentally flawed (wrong band combinations, incorrect reducers, client-side processing of large datasets). SQL queries return incorrect results or do not use spatial functions. No interpretation provided. |

---

### Criterion 3: Reproducibility and Pipeline Design

*Applies primarily to Part C*

| Level | Descriptor |
|---|---|
| **Excellent** | Pipeline is fully parameterised via config file/dict. All major steps are logged with timestamps. Metadata/provenance JSON is saved with every run. Functions handle errors gracefully (try/except with informative messages). The pipeline can be run on different data by changing the config alone. Project structure follows best practices (separate code, config, data, outputs). |
| **Good** | Pipeline is parameterised for most settings. Logging is present for key steps. Metadata is saved. Some error handling is implemented. The pipeline mostly runs on different data with config changes. |
| **Satisfactory** | Pipeline has some parameterisation but key values are still hardcoded. Logging is minimal or uses print statements instead of the logging module. No metadata file. Limited error handling. Running on different data requires code modifications. |
| **Inadequate** | Pipeline is not parameterised (all values hardcoded). No logging. No metadata. No error handling. The pipeline only works on the specific data used during development and crashes on any variation. |

---

### Criterion 4: Documentation and Communication

*Applies to all parts*

| Level | Descriptor |
|---|---|
| **Excellent** | All functions have clear docstrings. Markdown cells explain the purpose of each section. SQL queries are accompanied by brief, insightful explanations. GEE interpretation demonstrates domain understanding. Data sources are fully cited. The submission tells a coherent analytical story. |
| **Good** | Most functions have docstrings. Markdown explanations are present but could be more detailed. SQL explanations are adequate. Data sources are cited. |
| **Satisfactory** | Some functions lack docstrings. Markdown explanations are minimal or absent in places. SQL results are presented without explanation. Data citations are incomplete. |
| **Inadequate** | No docstrings. No markdown explanations. SQL results are unexplained. Data sources are not cited. The submission is a collection of code cells with no narrative structure. |

---

### Marks Allocation Summary

| Component | Marks |
|---|---|
| **Part A: GEE Analysis** | **30** |
| Image collection and composite (15) | |
| Statistics and visualisation (15) | |
| **Part B: Spatial SQL** | **30** |
| Query 1 --- Containment (6) | |
| Query 2 --- Proximity (6) | |
| Query 3 --- Intersection (6) | |
| Query 4 --- Distance (6) | |
| Query 5 --- Aggregation (6) | |
| **Part C: Reproducible Pipeline** | **40** |
| Ingest (8) | |
| Validate (5) | |
| Process (10) | |
| Output (7) | |
| Parameterisation (5) | |
| Logging (5) | |
| **Total** | **100** |

---

## Late Submission Policy

Refer to the course outline for the late submission policy. Extensions must be requested **before** the due date through the standard university process.

---

## Academic Integrity

This is an individual assignment. While you may discuss general approaches with classmates, all submitted code, queries, and written content must be your own work. Refer to the University of Canterbury's Academic Integrity Policy and the AI Policy section above.
