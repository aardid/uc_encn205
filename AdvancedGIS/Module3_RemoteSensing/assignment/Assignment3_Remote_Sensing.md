# Assignment 3: Remote Sensing Analysis

**Course:** Advanced GIS for Civil and Environmental Systems (400/600-level)  
**Module:** 3 — Remote Sensing in Python  
**Due:** End of Week 7  
**Weighting:** Equal to Assignments 1 and 2  
**Format:** Jupyter Notebook (.ipynb) submitted via Learn  

---

## Overview

In this assignment you will apply the remote sensing skills from Lectures 9–12 and Labs 9–12 to analyse satellite imagery of the Canterbury region. The assignment has three parts:

- **Part A (35%):** Spectral analysis — compute and map spectral indices
- **Part B (35%):** Change detection — pre/post comparison with accuracy assessment
- **Part C (30%):** Written interpretation — analysis of what the products reveal and their limitations

You may use either real satellite imagery (e.g., Sentinel-2 via STAC API) or the synthetic data generation methods from the labs. If using real data, include the data acquisition code in your notebook. If using synthetic data, your synthetic scene must be realistic and well-documented.

---

## Part A: Spectral Analysis (35%)

### Task

Compute and map **at least three** spectral indices for a Canterbury scene. Your analysis must include appropriate visualisation and interpretation of each index.

### Requirements

1. **Data preparation:**
   - Load or generate a multi-band raster covering a Canterbury sub-region
   - Include at minimum: Red, Green, Blue, NIR, and SWIR bands
   - Apply cloud masking if using real data
   - Document the data source, acquisition date, and spatial resolution

2. **Spectral indices (compute at least 3 from this list):**
   - NDVI (Normalized Difference Vegetation Index)
   - NDWI (Normalized Difference Water Index)
   - NBR (Normalized Burn Ratio)
   - BSI (Bare Soil Index)
   - MNDWI (Modified NDWI)
   - EVI (Enhanced Vegetation Index)
   - Any other published spectral index with proper citation

3. **Visualisation:**
   - Each index displayed as a map with appropriate colormap, colorbar, and title
   - At least one multi-panel figure comparing indices side by side
   - Histogram of each index showing the distribution of values
   - All maps must include: title, colorbar with label, and CRS annotation

4. **Interpretation:**
   - For each index, explain what it measures and why you selected it
   - Identify and label at least two distinct land cover types visible in each index
   - Compare how different indices highlight different features of the landscape

### Deliverables

- Code cells computing each index from band data
- At least 3 map figures and 1 histogram figure
- Markdown cells with interpretation (2–3 sentences per index)

---

## Part B: Change Detection (35%)

### Task

Perform a pre/post comparison for a Canterbury event (earthquake, flood, fire, urban expansion, or seasonal change). Produce a classified change map with a full accuracy assessment.

### Requirements

1. **Data preparation:**
   - Two images of the same area from different dates (pre-event and post-event)
   - Images must be from the same sensor or spectrally comparable
   - Document both dates and justify your choice of time period

2. **Change detection:**
   - Compute a difference image (and/or ratio image)
   - Apply at least two thresholding methods (e.g., statistical µ+/-2sigma, Otsu)
   - Generate a classified change map with at least two change classes (e.g., decrease, increase) plus no-change
   - Visualise the difference image and both change maps

3. **Accuracy assessment:**
   - Create or obtain reference (ground truth) data
   - Build a confusion matrix
   - Compute and report:
     - Overall accuracy
     - Kappa statistic
     - Producer's accuracy (recall) for each class
     - User's accuracy (precision) for each class
   - Visualise the confusion matrix as an annotated heatmap
   - Discuss which thresholding method performed better and why

4. **Visualisation:**
   - Pre and post images side by side
   - Difference image with threshold lines on the histogram
   - Change maps from both thresholding methods
   - Annotated confusion matrix

### Deliverables

- Code cells for differencing, thresholding, classification, and accuracy assessment
- At least 4 figures (pre/post, difference histogram, change maps, confusion matrix)
- Markdown cells discussing threshold choice and accuracy results

---

## Part C: Written Interpretation (30%)

### Task

Write a **500-word analysis** (approximately 2–3 paragraphs) addressing the following questions.

### Requirements

Your written analysis must address **all** of the following:

1. **What do the remote sensing products reveal?**
   - What spatial patterns are visible in the spectral indices from Part A?
   - What does the change map from Part B tell us about the event or process?
   - How do these results relate to known characteristics of the Canterbury landscape?

2. **What are the limitations?**
   - What sources of error or uncertainty affect your results?
   - How does spatial resolution limit what can be detected?
   - What assumptions did you make, and how might they affect the conclusions?
   - If using synthetic data: what real-world complications does your simulation not capture?

3. **How could these products be used for decision-making?**
   - Identify at least one practical application (e.g., emergency management, urban planning, agricultural monitoring, environmental assessment)
   - What additional data or analysis would strengthen the conclusions?

### Format

- Written in complete sentences and paragraphs (not bullet points)
- Placed in markdown cells within your notebook, clearly headed "Part C: Interpretation"
- Word count: 450–550 words
- Reference at least one published source (journal paper, government report, or technical standard)

---

## Submission Requirements

1. **Format:** A single Jupyter Notebook (.ipynb) containing all code, figures, and written analysis
2. **Code quality:**
   - All cells must run without error from top to bottom (Restart & Run All)
   - Code must be clearly commented
   - Use meaningful variable names
   - Include docstrings for any functions you define
3. **Figures:** All figures must have titles, axis labels (or colorbars), and be legible at screen resolution
4. **File name:** `Assignment3_<YourName>.ipynb`

---

## Rubric

### Part A: Spectral Analysis (35%)

| Criterion | Excellent (A) | Good (B) | Satisfactory (C) | Inadequate (D/E) |
|-----------|---------------|----------|-------------------|-------------------|
| **Index computation** (10%) | 3+ indices computed correctly with clean, well-documented code. Band math is accurate and handles edge cases (division by zero, nodata). | 3 indices computed correctly. Minor code quality issues. | 2 indices computed or minor errors in band math. | Fewer than 2 indices or significant computational errors. |
| **Index selection and justification** (10%) | Indices chosen thoughtfully for the scene. Clear explanation of what each measures and why it was selected. Indices reveal complementary information. | Indices appropriate for the scene. Adequate justification provided. | Indices are standard choices without strong justification. Limited explanation of selection rationale. | Indices selected without justification or are inappropriate for the scene. |
| **Visualisation quality** (10%) | Publication-quality maps with appropriate colormaps, colorbars, titles, CRS labels. Multi-panel comparisons are effective. Histograms are informative. | Good maps with all required elements. Minor aesthetic issues. | Maps present but missing some required elements (colorbar, title, etc.) or use inappropriate colormaps. | Poor or missing visualisations. Colormaps misleading or figures illegible. |
| **Interpretation** (5%) | Insightful interpretation linking index values to land cover types. Comparison between indices reveals understanding of spectral properties. | Adequate interpretation identifying major patterns. | Superficial interpretation with limited connection to spectral theory. | No interpretation or fundamentally incorrect interpretation. |

### Part B: Change Detection (35%)

| Criterion | Excellent (A) | Good (B) | Satisfactory (C) | Inadequate (D/E) |
|-----------|---------------|----------|-------------------|-------------------|
| **Change detection method** (10%) | Difference and/or ratio image computed correctly. Two thresholding methods applied and compared. Change map has appropriate classes. | Difference image correct. One thresholding method applied. Change map reasonable. | Difference image computed with minor issues. Single threshold applied without comparison. | Difference image incorrect or missing. No thresholding applied. |
| **Accuracy assessment** (15%) | Complete confusion matrix with all four metrics (OA, kappa, PA, UA) computed and reported correctly. Metrics interpreted in context. Comparison of methods is insightful. | Confusion matrix and most metrics computed correctly. Adequate interpretation. | Confusion matrix present but some metrics missing or incorrect. Limited interpretation. | No accuracy assessment or fundamentally flawed computation. |
| **Visualisation** (10%) | All four required figures present and well-designed. Change maps use appropriate categorical colormaps. Confusion matrix is annotated with counts and metrics. | Most figures present and adequate. Minor design issues. | Some figures missing or poorly formatted. | Missing multiple required figures or figures are misleading. |

### Part C: Written Interpretation (30%)

| Criterion | Excellent (A) | Good (B) | Satisfactory (C) | Inadequate (D/E) |
|-----------|---------------|----------|-------------------|-------------------|
| **Analysis depth** (15%) | All three questions addressed with insight. Connects results to Canterbury geography and real-world applications. Limitations discussed honestly and specifically. | All three questions addressed adequately. Some connection to real-world context. | Two of three questions addressed or analysis is superficial. | Fewer than two questions addressed or analysis is fundamentally incorrect. |
| **Writing quality** (10%) | Clear, concise scientific prose. Well-structured paragraphs. Appropriate use of technical terminology. Within word count. | Generally clear writing with minor issues. Mostly appropriate terminology. | Understandable but poorly structured or uses imprecise language. Outside word count by >20%. | Unclear writing, excessive bullet points, or significantly over/under word count. |
| **Evidence and referencing** (5%) | At least one published source cited correctly. Claims supported by evidence from the analysis. | One source cited. Most claims supported. | Weak or missing reference. Some unsupported claims. | No references. Claims unsupported by evidence. |

---

## AI Policy

Use of AI tools (e.g., ChatGPT, GitHub Copilot, Claude) is permitted under the following conditions:

1. **Acknowledge use:** If you use AI tools, include a brief statement at the end of your notebook describing how you used them (e.g., "I used ChatGPT to help debug my confusion matrix code").
2. **Understand your code:** You must be able to explain every line of code in your notebook during the oral assessment. Code you cannot explain will receive zero marks.
3. **Original interpretation:** The written analysis in Part C must be your own interpretation. AI-generated text that is submitted without substantial personal modification is academic misconduct.
4. **AI output is not ground truth:** AI tools can produce plausible but incorrect code and explanations. You are responsible for verifying correctness.

This policy is consistent with the University of Canterbury's guidelines on generative AI in assessment and applies identically to Assignments 1 and 2.

---

## Tips for Success

- **Start with the lab code.** Labs 9–12 contain all the building blocks you need. Adapt and extend them.
- **Use synthetic data if you cannot access real imagery.** Well-designed synthetic data can demonstrate all the required skills. Document your design choices.
- **Test your notebook.** Before submission, restart the kernel and run all cells. Fix any errors.
- **Focus on interpretation, not just computation.** Computing an index is Bloom's Level 3 (Apply). Interpreting what it means for Canterbury is Level 4–5 (Analyse/Evaluate). The higher marks are in interpretation.
- **Label your figures properly.** A map without a title and colorbar is just a coloured rectangle.
- **Check your accuracy metrics.** A common mistake is to confuse rows and columns in the confusion matrix, which swaps producer's and user's accuracy.

---

*Advanced GIS Module — University of Canterbury — Te Whare Wānanga o Waitaha*
