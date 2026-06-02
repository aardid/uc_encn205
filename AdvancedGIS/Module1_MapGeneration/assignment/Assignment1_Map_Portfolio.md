# Assignment 1 --- Programmatic Map Portfolio

**Course:** Advanced GIS (ENCN4XX/ENCN6XX), University of Canterbury  
**Module:** Module 1 --- Programmatic Map Generation  
**Weight:** Part of overall course assessment (exact weighting TBD by course coordinator)  
**Due:** End of Week 3 (one week after module completion)  
**Submission:** Jupyter notebook (`.ipynb`) + exported map files (PNG/HTML), submitted via Learn  
**Mode:** Individual work

---

## Overview

In this assignment you will demonstrate your ability to produce publication-quality maps entirely through code. You will create static thematic maps, an interactive web map, and an automated map-generation pipeline, all using Python and the geospatial libraries introduced in Module 1 (GeoPandas, Matplotlib, Folium).

The assignment is structured in three parts of increasing complexity. Part A tests your command of static cartographic output. Part B extends your skills to interactive web mapping. Part C requires you to think like a spatial data engineer, building reusable and reproducible map-production workflows.

**Total marks: 100**

---

## Data

You may use any combination of the following data sources:

- Data provided during labs (Canterbury district boundaries, GeoNet earthquake catalogue)
- Publicly available New Zealand spatial data from:
  - [LINZ Data Service](https://data.linz.govt.nz/)
  - [Stats NZ Geographic Data](https://datafinder.stats.govt.nz/)
  - [GeoNet](https://www.geonet.org.nz/)
  - [Environment Canterbury (ECAN) Open Data](https://opendata.canterburymaps.govt.nz/)
- Any other publicly available and appropriately licensed spatial dataset relevant to Canterbury

**You must cite all data sources** in your notebook, including the dataset name, provider, access date, and licence.

---

## Part A: Static Thematic Maps (30 marks)

Create three publication-quality static maps of Canterbury spatial data using GeoPandas and Matplotlib. Each map must be exported as a PNG file at 300 dpi or higher.

### Map 1 --- Choropleth Map (10 marks)

Produce a choropleth map of a demographic or environmental variable (e.g., population density by district, median income by area unit, land-use category by meshblock).

**Requirements:**

- Use an appropriate classification method (e.g., quantiles, natural breaks, equal interval) and **justify your choice** in a markdown cell
- Use a colourblind-safe colour palette (e.g., from ColorBrewer)
- Include all essential map elements:
  - Descriptive title
  - Legend with class labels
  - Scale bar
  - North arrow
  - Data source attribution

### Map 2 --- Graduated/Proportional Symbol Map (10 marks)

Produce a map that displays two variables simultaneously by overlaying graduated or proportional symbols on a choropleth base layer (e.g., earthquake magnitude as proportional circles over a district-level population choropleth).

**Requirements:**

- Two distinct variables clearly represented
- Appropriate symbol scaling (explain your scaling approach in a markdown cell)
- Clear, uncluttered legend that distinguishes both the choropleth classes and the symbol sizes
- All essential map elements as listed for Map 1

### Map 3 --- Multi-Panel Comparison Map (10 marks)

Produce a multi-panel figure (2--4 panels) comparing different variables, time periods, or classification methods over the same spatial extent.

**Requirements:**

- All panels share the same spatial extent and projection
- Consistent styling across panels (same base colours, fonts, line weights)
- Shared figure title and individual panel labels (e.g., "(a)", "(b)")
- If comparing classification methods, explain in a markdown cell what the comparison reveals about each method's suitability

---

## Part B: Interactive Web Map (30 marks)

Build a Folium-based interactive web map that brings together multiple spatial layers into an explorable interface.

### Layers and Layer Control (10 marks)

- Include at least **two distinct spatial layers** (e.g., district boundaries and point locations)
- Implement a `LayerControl` widget so users can toggle layers on and off
- Each layer should use appropriate symbology (e.g., choropleth shading for polygons, markers or circle markers for points)

### Popups (10 marks)

- Each feature in at least one layer must have an **informative popup**
- Popups must contain **formatted HTML content** (not just raw attribute dumps), for example: a styled table of key attributes, an embedded thumbnail, or a mini summary
- Popup content should be meaningful and help the user understand the data

### Visual Design (5 marks)

- Select an appropriate **tile provider** for the map's purpose (justify briefly in a markdown cell)
- Set a sensible default **centre point and zoom level** for Canterbury
- Ensure the overall visual design is clean and professional

### Export (5 marks)

- Export the map as a **standalone HTML file** that opens correctly in a web browser without requiring a running Python kernel
- Verify the file works by opening it outside the notebook environment

---

## Part C: Automated Map Pipeline (40 marks)

Write a Python script or notebook section that automates the production of a series of maps. This part assesses your ability to build reproducible, parameterised geospatial workflows.

### Reusable Map Template Function (15 marks)

Define a function (or small set of functions) that accepts parameters and returns a styled map. At minimum, the function should accept:

- `region` --- a GeoDataFrame or region name to map
- `variable` --- the column/attribute to visualise
- `cmap` --- the colour map to apply
- `classification` --- the classification method (e.g., `"quantiles"`, `"natural_breaks"`, `"equal_interval"`)

The function should:

- Apply the requested classification and colour map
- Add all standard map elements (title, legend, scale bar, source)
- Return a Matplotlib figure object (or save directly to file)
- Handle edge cases gracefully (e.g., missing data, single-value columns)

### Batch Map Generation (10 marks)

Use your template function inside a loop to batch-generate maps for:

- All Canterbury districts (one map per district), **or**
- Multiple time periods of a temporal dataset (e.g., earthquake activity by decade), **or**
- A systematic comparison across classification methods or colour maps

The loop should run without manual intervention and produce a complete set of output maps.

### Export and File Management (5 marks)

- All maps must be exported with **consistent, descriptive file names** (e.g., `choropleth_Christchurch_pop_density.png`)
- Resolution must be at least **200 dpi**
- Output files should be saved to a clearly organised directory structure

### Written Reflection (10 marks)

Write a **300--500 word** reflection (in a markdown cell) addressing:

1. **Why is programmatic map production advantageous over GUI-based workflows?** Draw on your experience in this assignment to give specific examples (e.g., reproducibility, batch processing, version control).
2. **What was one significant limitation or challenge you encountered** when producing maps programmatically? How did you address it (or how might it be addressed in future)?

This reflection is assessed on depth of thought and grounding in your personal experience, not on length.

---

## Submission Checklist

Before submitting, verify that your submission includes:

- [ ] A single Jupyter notebook (`.ipynb`) containing all code, markdown explanations, and the Part C reflection
- [ ] Three exported static maps (PNG, 300 dpi) for Part A
- [ ] One exported interactive map (HTML) for Part B
- [ ] All batch-generated maps from Part C in a clearly named output folder
- [ ] A "Data Sources" section citing every dataset used
- [ ] A "Tools Used" section documenting any AI or external tool assistance (see AI Policy below)

---

## AI Policy

You may use AI tools (e.g., ChatGPT, GitHub Copilot, Claude) to assist with:

- Python syntax and debugging
- Understanding library documentation
- Troubleshooting error messages

However, you **must**:

1. **Make your own cartographic design decisions** and justify them in your own words. AI-generated justifications that lack specificity to your data and context will not receive full marks.
2. **Document all AI assistance** in a "Tools Used" section at the end of your notebook. For each instance, briefly describe the prompt or query and how the output was used.
3. **Be prepared to explain any code** in your submission during a brief **oral check (approximately 5 minutes)** that may be scheduled after submission. You should be able to walk through your code, explain design decisions, and modify a function on the spot.

The written reflection in Part C is specifically designed to assess genuine understanding grounded in your personal experience with the assignment. Generic or superficial reflections will score poorly regardless of the technical quality of the code.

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

### Criterion 1: Technical Execution (Code Quality and Correct Use of Libraries)

*Applies to Parts A, B, and C*

| Level | Descriptor |
|---|---|
| **Excellent** | Code is clean, well-organised, and follows Python conventions (PEP 8). Functions are modular with clear docstrings and parameter descriptions. Libraries (GeoPandas, Matplotlib, Folium) are used idiomatically and efficiently. No redundant code. Error handling is present where appropriate. The notebook runs from top to bottom without errors. |
| **Good** | Code is readable and mostly well-organised. Functions are defined and used appropriately. Libraries are used correctly with only minor inefficiencies (e.g., unnecessary intermediate variables, slightly verbose plotting code). The notebook runs without errors. |
| **Satisfactory** | Code works but is poorly structured (e.g., long monolithic cells, copy-pasted blocks instead of functions, inconsistent variable naming). Some library functions are used incorrectly or sub-optimally. Minor runtime warnings or issues that do not prevent output generation. |
| **Inadequate** | Code contains significant errors, does not run without modification, or produces incorrect outputs. Libraries are misused (e.g., wrong function for the task, incorrect parameter values). Large sections are copied without understanding. |

---

### Criterion 2: Cartographic Quality (Design Principles, Readability, Appropriateness)

*Applies to Parts A and B*

| Level | Descriptor |
|---|---|
| **Excellent** | Maps demonstrate strong cartographic design: appropriate visual hierarchy, effective use of whitespace, readable labels and legends, professional font choices. Maps communicate their message clearly and immediately. Interactive map (Part B) provides a smooth, intuitive user experience with well-designed popups and appropriate tile selection. |
| **Good** | Maps are well-designed and readable with minor aesthetic issues (e.g., slightly cramped legend, suboptimal label placement). All key design principles are followed. Interactive elements function correctly and are informative. |
| **Satisfactory** | Maps are functional but have noticeable design problems: cluttered layouts, overlapping labels, poor visual hierarchy, or legends that are difficult to interpret. Interactive map works but popups contain raw or poorly formatted content. |
| **Inadequate** | Maps are difficult to read or interpret. Major design failures such as missing legends, illegible text, inappropriate figure sizes, or broken interactive elements. The maps would not be suitable for any professional or academic context. |

---

### Criterion 3: Classification and Colour Choices

*Applies to Parts A and C*

| Level | Descriptor |
|---|---|
| **Excellent** | Classification method is well-suited to the data distribution, and the choice is clearly justified with reference to the data (e.g., "natural breaks was chosen because the histogram shows distinct clusters"). Colour palettes are perceptually appropriate (sequential for continuous data, diverging for data with a meaningful midpoint, qualitative for categorical), colourblind-safe, and sourced from an established scheme (e.g., ColorBrewer). Colour and classification work together to reveal spatial patterns effectively. |
| **Good** | Classification and colour choices are appropriate and justified, though the justification may lack depth (e.g., "quantiles were used to ensure equal-sized classes" without discussing whether this is optimal for the data). Colourblind-safe palettes are used. |
| **Satisfactory** | Classification or colour choices are reasonable but not well-justified, or one choice is inappropriate (e.g., a diverging palette for purely positive data, or equal interval classification on highly skewed data without acknowledgement of the limitation). |
| **Inadequate** | Classification and/or colour choices are inappropriate and unjustified (e.g., rainbow colour map for sequential data, no consideration of data distribution when choosing classification). No attempt to justify decisions. |

---

### Criterion 4: Completeness (All Required Elements Present)

*Applies to all parts*

| Level | Descriptor |
|---|---|
| **Excellent** | All required deliverables are present and complete. Every map includes all specified elements (title, legend, scale bar, north arrow, source). Interactive map has all required features. Batch pipeline generates a complete set of outputs. Reflection meets the word count and addresses both prompts. Data sources are fully cited. Tools Used section is thorough. |
| **Good** | All major deliverables are present. One or two minor elements are missing or incomplete (e.g., a north arrow missing from one map, data source listed but not formally cited). |
| **Satisfactory** | Most deliverables are present but several required elements are missing (e.g., no scale bars, incomplete citations, reflection is under the minimum word count). One component may be partially incomplete. |
| **Inadequate** | Multiple required deliverables are missing. Entire parts of the assignment are absent or non-functional. Submission does not meet the minimum requirements of the brief. |

---

### Criterion 5: Reflection Quality (Depth of Analysis, Specific Examples)

*Applies to Part C reflection*

| Level | Descriptor |
|---|---|
| **Excellent** | Reflection demonstrates genuine, thoughtful engagement with the question. Advantages of programmatic mapping are illustrated with specific, concrete examples from the student's own work in this assignment (e.g., "when I needed to regenerate all district maps after correcting a projection error, the pipeline re-ran in seconds"). The limitation discussed is specific and technically grounded, with a realistic discussion of how it could be overcome. Writing is clear and concise. |
| **Good** | Reflection addresses both prompts with reasonable depth. Examples are given but may be somewhat generic rather than specific to the student's experience. The limitation is identified and discussed but the analysis could go deeper. |
| **Satisfactory** | Reflection addresses the prompts but is superficial. Advantages are listed without elaboration or specific examples. The limitation discussed is vague or trivial (e.g., "it took a long time to learn"). Reads as though it could have been written without completing the assignment. |
| **Inadequate** | Reflection is missing, extremely brief (well under 300 words), or does not address the prompts. No specific examples are provided. Content is generic and shows no evidence of personal engagement with the assignment tasks. |

---

### Marks Allocation Summary

| Component | Marks |
|---|---|
| **Part A: Static Thematic Maps** | **30** |
| Map 1 --- Choropleth | 10 |
| Map 2 --- Graduated/Proportional Symbol | 10 |
| Map 3 --- Multi-Panel Comparison | 10 |
| **Part B: Interactive Web Map** | **30** |
| Layers and Layer Control | 10 |
| Popups | 10 |
| Visual Design | 5 |
| Export | 5 |
| **Part C: Automated Map Pipeline** | **40** |
| Reusable Template Function | 15 |
| Batch Generation | 10 |
| Export and File Management | 5 |
| Written Reflection | 10 |
| **Total** | **100** |

---

## Late Submission Policy

Refer to the course outline for the late submission policy. Extensions must be requested **before** the due date through the standard university process.

---

## Academic Integrity

This is an individual assignment. While you may discuss general approaches with classmates, all submitted code, maps, and written content must be your own work. Refer to the University of Canterbury's Academic Integrity Policy and the AI Policy section above.
