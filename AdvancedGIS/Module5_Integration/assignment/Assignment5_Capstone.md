# Assignment 5 --- Capstone Integration Project

**Course:** Advanced GIS (ENCN4XX/ENCN6XX), University of Canterbury  
**Module:** Module 5 --- Integration & Sustainability  
**Weight:** Part of overall course assessment (exact weighting TBD by course coordinator)  
**Due:** End of Week 12 (two weeks after module completion)  
**Submission:** Jupyter notebook (`.ipynb`) + exported files (PNG, HTML) + reflective report (PDF or included in notebook), submitted via Learn  
**Mode:** Individual work  
**Oral demo:** 5-minute presentation/demo during Week 12 tutorial session

---

## Overview

The capstone project is the culminating assessment for this course. You will design and implement an **end-to-end spatial analytics pipeline** that integrates at least **three techniques** from across the course modules. The project demonstrates your ability to combine programmatic mapping, cloud/remote sensing data, spatial analysis, machine learning, and sustainability analysis into a coherent solution to a real-world spatial problem.

The assignment has three parts:

| Part | Weight | Deliverable |
|------|--------|-------------|
| A: Project Proposal | 20% | 1-page scoping document |
| B: Implementation | 50% | Jupyter notebook with working pipeline |
| C: Reflective Report | 30% | 800-word analytical reflection |

**Total marks: 100**

---

## Data

You may use any combination of data sources:

- **Synthetic data** created in your notebook (entirely acceptable --- the assessment focuses on pipeline design and integration, not data access)
- Data from previous labs (Canterbury districts, earthquake catalogues, synthetic rasters)
- Publicly available New Zealand spatial data from:
  - [LINZ Data Service](https://data.linz.govt.nz/)
  - [Stats NZ Geographic Data](https://datafinder.stats.govt.nz/)
  - [GeoNet](https://www.geonet.org.nz/)
  - [Environment Canterbury Open Data](https://opendata.canterburymaps.govt.nz/)
  - [Google Earth Engine](https://earthengine.google.com/) (if used, document the data export process)
- Any other publicly available and appropriately licensed spatial dataset

**You must cite all data sources** in your notebook, including dataset name, provider, access date, and licence. If using synthetic data, clearly state this and describe the spatial patterns you are simulating.

---

## Part A: Project Proposal (20 marks)

Write a **1-page scoping document** (approximately 300--500 words) that defines your capstone project. This may be submitted as a markdown cell at the start of your notebook or as a separate document.

### Required Content

1. **Project title** (descriptive, specific)

2. **Problem statement** (2--3 sentences)  
   What spatial problem are you addressing? Why does it matter?

3. **Data sources** (table or list)  
   For each dataset: name, source/provider, format, how you will access it (download, API, synthetic creation)

4. **Methods** (bulleted list)  
   Which techniques from which modules will you use? You must integrate at least 3 techniques from across the course:
   - Module 1: Programmatic mapping, interactive web maps, automated map production
   - Module 2: Cloud data access, remote sensing, satellite imagery processing
   - Module 3: Geoprocessing, terrain analysis, spatial analysis
   - Module 4: Machine learning classification/regression, validation
   - Module 5: MCDA, sustainability analysis, vulnerability indices, carbon analysis

5. **Expected outputs**  
   What maps, metrics, or interactive elements will your notebook produce?

6. **Ethical considerations** (2--3 sentences)  
   What are the key ethical dimensions of your project? (Data sovereignty, bias, privacy, kaitiakitanga)

### Marking Criteria (Part A)

| Criterion | Excellent (18--20) | Good (14--17) | Adequate (10--13) | Inadequate (0--9) |
|-----------|-------------------|---------------|-------------------|-------------------|
| Problem definition | Clearly defined, specific, well-motivated spatial problem | Defined problem with some ambiguity | Vague problem statement | No clear problem |
| Data & methods | Appropriate sources identified, 3+ techniques from different modules | Sources identified, 3 techniques | Limited data description, fewer than 3 techniques | Missing or infeasible |
| Feasibility | Realistic scope for 2-week implementation | Mostly feasible, minor scope issues | Overly ambitious or too narrow | Not implementable |
| Ethics | Substantive ethical considerations identified | Ethics mentioned | Superficial ethics | No ethical consideration |

---

## Part B: Implementation (50 marks)

Submit a **Jupyter notebook** containing your end-to-end spatial analytics pipeline.

### Requirements

1. **Runs from top to bottom** without errors (Kernel > Restart & Run All)
2. **Integrates at least 3 techniques** from different modules (e.g., programmatic mapping + remote sensing + ML, or cloud data + MCDA + interactive map)
3. **Well-documented** with markdown cells explaining:
   - What each section does and why
   - Design decisions (why this method? why this data?)
   - Interpretation of intermediate results
4. **At least one publication-quality static map** with all essential elements (title, legend, scale/CRS info, data source attribution)
5. **Code quality**: functions with docstrings, meaningful variable names, no unnecessary duplication

### Marking Criteria (Part B)

| Criterion | Excellent (9--10) | Good (7--8) | Adequate (5--6) | Inadequate (0--4) |
|-----------|-------------------|-------------|-----------------|-------------------|
| Pipeline design (10) | Elegant, logical flow from data to output; clear pipeline stages | Logical structure with minor gaps | Pipeline works but structure unclear | No coherent pipeline |
| Technical execution (10) | Code runs flawlessly; efficient implementations; error handling | Code runs with minor issues | Code runs but with workarounds or hardcoded values | Code does not run |
| Integration (10) | 3+ techniques deeply integrated; each technique adds value to the analysis | 3 techniques used appropriately | 3 techniques present but loosely connected | Fewer than 3 techniques |
| Visualisation (10) | Publication-quality maps; effective use of colour, layout, annotations | Good maps with most elements | Basic maps with some missing elements | No maps or illegible output |
| Documentation (10) | Excellent markdown narrative; code comments; clear design rationale | Good documentation; some gaps | Minimal documentation | No documentation |

---

## Part C: Reflective Report (30 marks)

Write an **800-word analytical reflection** covering the four areas below. This may be included as markdown cells at the end of your notebook or submitted as a separate PDF.

### Required Sections

1. **What the spatial analysis reveals** (~200 words)  
   Interpret your key findings. What spatial patterns did you discover? What does the analysis tell a decision-maker?

2. **Limitations and uncertainties** (~200 words)  
   What are the key limitations of your analysis? Where does uncertainty enter? How would you improve the analysis with more time, data, or expertise?

3. **Ethical considerations** (~250 words)  
   Address at least three of the following:
   - **Data sovereignty**: whose data are you using? Would data subjects or communities have a say in how it is used?
   - **Algorithmic bias**: could your method systematically produce unfair results for certain groups or areas?
   - **Privacy**: could your results be linked to individuals? What aggregation is appropriate?
   - **Kaitiakitanga**: what is the relationship of tangata whenua to the land, water, or resources you are analysing? What consultation would be appropriate in a real project?
   - **Downstream use**: how might your results be used, and could they cause harm?

4. **Informing real decision-making** (~150 words)  
   If validated with real data, how could this analysis be used in practice? Who is the intended audience? What additional work would be needed?

### Marking Criteria (Part C)

| Criterion | Excellent (27--30) | Good (21--26) | Adequate (15--20) | Inadequate (0--14) |
|-----------|-------------------|---------------|-------------------|-------------------|
| Findings interpretation | Insightful spatial interpretation; connects patterns to real-world meaning | Good interpretation with some depth | Descriptive but lacks insight | No meaningful interpretation |
| Limitations | Honest, specific assessment of uncertainties; identifies how to improve | Acknowledges key limitations | Generic limitations listed | No limitations discussed |
| Ethical depth | Thoughtful engagement with 3+ ethical dimensions; NZ-specific context; nuanced discussion | Ethics addressed with some depth | Superficial treatment | Ethics absent or tokenistic |
| Decision relevance | Clear pathway from analysis to decision support; realistic audience identified | Plausible connection to practice | Vague connection to practice | No connection to use |

---

## Example Project Briefs

You may choose one of the following example briefs or propose your own project (subject to instructor approval). These briefs are deliberately open-ended --- you decide the specific data, methods, and scope.

### Brief 1: Canterbury Flood Risk Dashboard

**Problem:** Greater Christchurch faces increasing flood risk from climate change. Emergency managers need a spatial tool to identify areas with compound exposure (high physical susceptibility + high social vulnerability).

**Suggested pipeline:**
1. Terrain analysis from DEM data: slope, elevation, flow accumulation (Module 3)
2. ML flood susceptibility model: random forest trained on terrain features and historical flood data (Module 4)
3. Social vulnerability index from census-like indicators (Module 5, L18)
4. Composite risk index: susceptibility x vulnerability (Module 5)
5. Interactive Folium map with popups showing risk breakdown per meshblock (Module 1, L3)

**Minimum output:** Interactive map + static risk summary map + summary statistics table.

**Ethical focus:** Census data privacy, communicating uncertainty in ML predictions, equity implications of risk mapping, Ngai Tahu relationship to waterways.

---

### Brief 2: Agricultural Land Monitoring System

**Problem:** Canterbury's agricultural sector needs automated monitoring of vegetation health to detect drought stress, land use change, and crop performance across the plains.

**Suggested pipeline:**
1. Sentinel-2 NDVI time series via cloud processing (Module 2)
2. Vegetation health classification: healthy vs stressed vs bare (Module 4, ML classification)
3. Change detection: NDVI anomaly from baseline period (Module 3, spatial analysis)
4. Automated map production: monthly vegetation health report (Module 1, L4)
5. Summary statistics by district or land use zone

**Minimum output:** Time series plot + classified vegetation map + automated report with multiple maps.

**Ethical focus:** Farm-level data privacy, potential misuse for compliance enforcement, Maori land trust considerations, environmental stewardship.

---

### Brief 3: Infrastructure Siting Optimisation

**Problem:** Regional council needs to identify optimal locations for new renewable energy infrastructure (solar or wind farm) in Canterbury, balancing environmental, economic, social, and cultural constraints.

**Suggested pipeline:**
1. Create criteria layers from DEM, land cover, and network data (Module 3)
2. MCDA with AHP weight derivation and consistency checking (Module 5, L19)
3. Carbon lifecycle analysis: estimated emissions by candidate site (Module 5, L17)
4. Scenario comparison: environment-first vs cost-first vs low-risk weight sets (Module 5, L19)
5. Sensitivity analysis and recommendation report (Module 5)
6. Publication-quality comparison maps (Module 1)

**Minimum output:** 3 scenario suitability maps + sensitivity analysis plot + radar chart of top sites.

**Ethical focus:** Wahi tapu as absolute constraints (not weighted factors), visual impact on landscape values, community engagement in weight setting, data sovereignty for Maori land data.

---

## Oral Demonstration (verification only --- not separately marked)

During Week 12 tutorial sessions, each student will give a **5-minute oral demo** of their capstone project. This is a verification exercise to confirm that you understand the code and analysis you have submitted.

During the demo you should:
- Walk through your notebook structure
- Explain your key design decisions (why this method? why this data?)
- Answer 2--3 questions from the instructor about your methodology

The demo does not carry separate marks, but if you cannot explain your code or analysis, your Part B marks may be adjusted downward.

---

## AI Policy

The AI policy for this assignment follows the same principles as Module 1:

**Permitted uses:**
- Using AI tools (ChatGPT, GitHub Copilot, Claude, etc.) for code assistance, debugging, and learning
- Using AI to help structure your approach or understand techniques
- Using AI to improve your writing in the reflective report

**Requirements:**
- You must **understand** all code in your notebook. The oral demo will verify this.
- You must **acknowledge** any AI assistance in a markdown cell at the end of your notebook (e.g., "I used GitHub Copilot for code completion and ChatGPT to debug my AHP consistency ratio calculation.")
- You must be able to **modify** your code on request during the oral demo

**Not permitted:**
- Submitting AI-generated work that you cannot explain or modify
- Having AI generate your entire reflective report without your own analytical engagement
- Using AI to generate content for the ethical analysis without genuine personal reflection

The oral demonstration is the primary mechanism for verifying authentic understanding. A strong notebook with a weak demo will raise concerns; a moderate notebook with a strong demo demonstrates genuine learning.

---

## Submission Requirements

Submit the following via Learn by the end of Week 12:

1. **Jupyter notebook** (`.ipynb`) containing Parts A, B, and C (or Parts A and B with Part C as a separate PDF)
2. **Exported map files** (PNG at 300 DPI minimum)
3. **Interactive map** (HTML file, if applicable)
4. **Any additional data files** needed to run the notebook (or clear instructions for obtaining them)

**Formatting:**
- Notebook must run from top to bottom without errors
- Use clear section headers (## markdown headings) matching the structure above
- Include a final markdown cell acknowledging any AI tool usage

---

## Academic Integrity

This is an individual assignment. While you may discuss approaches with classmates, all submitted code and writing must be your own work. Refer to the University of Canterbury Academic Integrity Policy for details.

Sharing your notebook with other students, or submitting work that is substantially similar to another student's submission, constitutes academic misconduct.
