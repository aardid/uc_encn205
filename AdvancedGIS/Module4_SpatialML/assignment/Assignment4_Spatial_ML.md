# Assignment 4 --- Spatial ML Pipeline

**Course:** Advanced GIS (ENCN4XX/ENCN6XX), University of Canterbury  
**Module:** Module 4 --- Machine Learning for Spatial Data  
**Weight:** Part of overall course assessment (exact weighting TBD by course coordinator)  
**Due:** End of Week 9 (one week after module completion)  
**Submission:** Jupyter notebook (`.ipynb`) + exported maps (PNG), submitted via Learn  
**Mode:** Individual work

---

## Overview

In this assignment you will demonstrate your ability to build, evaluate, and interpret spatial machine learning models. You will train a land cover classifier, construct a hazard susceptibility model with interpretation, and write a critical analysis of model limitations and uncertainty.

The assignment is structured in three parts. Part A tests your ability to build and validate a spatial classifier. Part B extends this to susceptibility mapping with model interpretation. Part C assesses your capacity to think critically about what ML models can and cannot tell us about spatial phenomena.

**Total marks: 100**

---

## Data

You may use any combination of the following data sources:

- Synthetic datasets created in the Labs 13--16 notebooks
- Publicly available New Zealand spatial data from:
  - [LINZ Data Service](https://data.linz.govt.nz/) --- elevation, land cover, boundaries
  - [GeoNet](https://www.geonet.org.nz/) --- earthquake catalogues, landslide inventories
  - [GNS Science](https://www.gns.cri.nz/) --- geology (QMap), active faults
  - [NIWA](https://niwa.co.nz/) --- rainfall and climate grids
  - [Environment Canterbury (ECAN) Open Data](https://opendata.canterburymaps.govt.nz/) --- environmental layers
- Any other publicly available and appropriately licensed spatial dataset relevant to Canterbury

You may generate **synthetic data** for any or all parts. If you use synthetic data, you must describe how the data was generated and acknowledge that results are illustrative rather than operational.

**You must cite all data sources** in your notebook, including the dataset name, provider, access date, and licence.

---

## Part A: Classification --- Land Cover Mapping (35 marks)

Build a supervised land cover classifier using random forest and produce a classified map with accuracy assessment.

### Task

1. **Prepare training data** for at least 4 land cover classes (e.g., forest, grassland, urban, water, cropland). You may use synthetic data, manually labelled points, or an existing training dataset.

2. **Extract features** for each training sample. Features should include at least 4 variables relevant to land cover discrimination (e.g., spectral bands/indices, elevation, slope, texture measures).

3. **Train a RandomForestClassifier** with appropriate hyperparameters. Use **spatial cross-validation** (GroupKFold or equivalent) as discussed in L13.

4. **Produce a classified map** showing predicted land cover across a study area. The map must include title, legend, scale reference, and data source attribution.

5. **Evaluate accuracy** with:
   - A confusion matrix (displayed as a figure or formatted table)
   - Overall accuracy
   - Per-class F1 score
   - A brief interpretation (2--3 sentences) of which classes perform well and which are confused

### Requirements

- Minimum 4 land cover classes
- Spatial cross-validation (not random train/test split)
- Confusion matrix figure with class labels
- Per-class F1 scores reported
- Classified map exported as PNG

---

## Part B: Susceptibility Mapping (35 marks)

Train a hazard susceptibility model, generate a probability map, and interpret what drives the model's predictions.

### Task

1. **Prepare a binary classification dataset** for a hazard of your choice (landslide, liquefaction, flood, or erosion). Create positive samples (hazard locations) and negative samples (stable locations). You may use synthetic data.

2. **Select and justify features** (at least 5). Perform feature selection using:
   - Correlation matrix to identify highly correlated feature pairs
   - VIF analysis to check for multicollinearity
   - Remove or justify retaining any features with VIF > 10 or |r| > 0.8

3. **Train a RandomForestClassifier** with spatial cross-validation. Report AUC from cross-validation.

4. **Generate a susceptibility probability map** across the study area. The map must show continuous probabilities (0--1) with an appropriate colour ramp.

5. **Interpret feature importance** using at least one of:
   - **SHAP analysis**: beeswarm or bar plot showing feature contributions
   - **Partial dependence plots**: for the top 2--3 most important features

   Provide a brief interpretation (3--5 sentences) explaining what the importance/PDP/SHAP results reveal about the physical drivers of susceptibility.

### Requirements

- Binary classification dataset with positive and negative samples
- Feature selection with correlation matrix AND VIF
- Spatial cross-validation with AUC reported
- Probability map exported as PNG
- SHAP or PDP analysis with interpretation
- At least 5 features

---

## Part C: Uncertainty Report (30 marks)

Write a **500-word critical analysis** (in a markdown cell) addressing the following questions. This section is assessed primarily on the quality of your reasoning, not on technical execution.

### Questions to Address

1. **Model limitations**: What are the key limitations of the ML model(s) you built in Parts A and B? Consider: training data quality, feature completeness, spatial representativeness, class imbalance, and the assumption that past patterns predict future events.

2. **Spatial patterns in errors**: Did your model's errors show any spatial structure (clustering)? If so, what might explain this? If you did not observe spatial structure, what does that suggest about your model? Reference your residual maps or confusion matrix results.

3. **Decision-making implications**: How should (and should not) your susceptibility map be used for real-world decisions? Consider: threshold sensitivity, the difference between susceptibility and risk, the role of uncertainty, and what additional information a decision-maker would need.

### Requirements

- 500 words (+/- 10%)
- References to specific results from your own analysis (not generic statements)
- At least one figure showing prediction residuals or uncertainty
- Demonstrates critical thinking about the gap between model output and real-world application

---

## Submission Checklist

Before submitting, verify that your submission includes:

- [ ] A single Jupyter notebook (`.ipynb`) containing all code, markdown explanations, and the Part C analysis
- [ ] The notebook runs from top to bottom without errors (using synthetic data or bundled data)
- [ ] Part A: classified map (PNG), confusion matrix, per-class F1 scores
- [ ] Part B: susceptibility probability map (PNG), correlation matrix, VIF table, SHAP/PDP plots
- [ ] Part C: 500-word critical analysis with supporting figure(s)
- [ ] A "Data Sources" section citing every dataset used
- [ ] A "Tools Used" section documenting any AI or external tool assistance (see AI Policy below)

---

## AI Policy

You may use AI tools (e.g., ChatGPT, GitHub Copilot, Claude) to assist with:

- Python syntax and debugging
- Understanding library documentation (scikit-learn, shap, geopandas)
- Troubleshooting error messages

However, you **must**:

1. **Make your own modelling and interpretation decisions** and justify them in your own words. AI-generated interpretations that lack specificity to your data and results will not receive full marks.
2. **Document all AI assistance** in a "Tools Used" section at the end of your notebook. For each instance, briefly describe the prompt or query and how the output was used.
3. **Be prepared to explain any code** in your submission during a brief **oral check (approximately 5 minutes)** that may be scheduled after submission. You should be able to explain your feature selection choices, interpret your SHAP/PDP plots, and discuss model limitations.

The written analysis in Part C is specifically designed to assess genuine understanding. Generic statements about "ML limitations" that could apply to any model will score poorly. Your analysis must reference specific results from YOUR models.

---

## Rubric

### Overview

Each criterion is assessed on a four-level scale. The table below provides specific, observable descriptors for each level.

| Level | Grade Range | General Descriptor |
|---|---|---|
| **Excellent** | A (85--100%) | Exceeds expectations; demonstrates mastery and independent critical judgement |
| **Good** | B (70--84%) | Meets all requirements competently with minor issues |
| **Satisfactory** | C (55--69%) | Meets most requirements but with notable gaps or errors |
| **Inadequate** | D/E (0--54%) | Fails to meet minimum requirements; major omissions or errors |

---

### Criterion 1: Model Building (Technical Execution)

*Applies to Parts A and B*

| Level | Descriptor |
|---|---|
| **Excellent** | Models are correctly implemented with appropriate hyperparameters. Feature engineering is thoughtful and well-justified. Code is clean, modular, and follows Python conventions. Feature selection (correlation, VIF) is performed rigorously with clear documentation of decisions. The notebook runs without errors. |
| **Good** | Models are correctly implemented. Feature selection is performed but justification could be deeper. Code is readable with minor inefficiencies. Notebook runs without errors. |
| **Satisfactory** | Models produce outputs but with notable issues: inappropriate hyperparameters, missing feature selection steps, or poorly structured code. Some cells may require minor fixes to run. |
| **Inadequate** | Models are incorrectly implemented, produce invalid outputs, or the notebook does not run. Feature selection is missing. Major conceptual errors in the ML pipeline (e.g., data leakage, no train/test split). |

---

### Criterion 2: Spatial Awareness (CV Strategy and Spatial Thinking)

*Applies to Parts A and B*

| Level | Descriptor |
|---|---|
| **Excellent** | Spatial cross-validation is correctly implemented with clear justification. The student demonstrates understanding of WHY spatial CV is necessary (spatial autocorrelation) and compares spatial CV performance to random CV performance. Spatial aspects of the problem (e.g., feature engineering from spatial data, prediction across space) are handled thoughtfully. |
| **Good** | Spatial CV is implemented correctly. The student acknowledges spatial autocorrelation as the motivation but does not provide a detailed comparison with random CV. Spatial data handling is correct. |
| **Satisfactory** | Spatial CV is attempted but may be incorrectly implemented (e.g., wrong grouping variable, too few folds). Or spatial CV is correct but with no discussion of why it matters. |
| **Inadequate** | No spatial CV is used (random splits only), or the CV implementation contains fundamental errors. No awareness of spatial autocorrelation issues. |

---

### Criterion 3: Interpretation Quality (SHAP/PDP and Feature Importance)

*Applies to Part B*

| Level | Descriptor |
|---|---|
| **Excellent** | SHAP or PDP analysis is correctly implemented and thoroughly interpreted. The student explains what the plots reveal about physical drivers (e.g., "slope above 25 degrees sharply increases susceptibility, consistent with the angle of repose for loess soils"). Interpretation connects ML results to domain knowledge. Multiple interpretation methods may be compared. |
| **Good** | SHAP or PDP is correctly implemented with reasonable interpretation. The student identifies the most important features and describes their effects but may not connect deeply to physical mechanisms. |
| **Satisfactory** | SHAP or PDP plots are produced but interpretation is superficial (e.g., "slope is the most important feature" without explaining why or what the shape of the relationship means). |
| **Inadequate** | No SHAP or PDP analysis, or the analysis is incorrectly implemented. No meaningful interpretation of feature importance. |

---

### Criterion 4: Uncertainty Communication

*Applies to Parts B and C*

| Level | Descriptor |
|---|---|
| **Excellent** | Uncertainty is quantified (ensemble std or equivalent) and mapped alongside predictions. The student discusses what drives uncertainty (rare feature combinations, data gaps). Risk categories are defined with explicit acknowledgement that thresholds are choices, not truths. The student presents results in a format appropriate for both technical and non-technical audiences. |
| **Good** | Uncertainty is quantified and mapped. Some discussion of what drives uncertainty. Risk categories may be defined but threshold choices are not critically examined. |
| **Satisfactory** | Uncertainty is mentioned but not quantified or mapped. Or uncertainty is computed but not discussed or connected to decision-making. |
| **Inadequate** | No consideration of uncertainty. Predictions are presented as definitive with no acknowledgement of model limitations. |

---

### Criterion 5: Written Analysis (Part C)

| Level | Descriptor |
|---|---|
| **Excellent** | Analysis demonstrates genuine, critical engagement with the questions. Limitations are specific to the student's models (not generic ML limitations). Spatial error patterns are discussed with reference to specific figures. Decision-making implications show nuanced understanding of the gap between model output and real-world application (e.g., "my susceptibility map should not be used as the sole input for building consent because it does not account for seismic triggering frequency"). Writing is clear, concise, and well-structured. |
| **Good** | Analysis addresses all three questions with reasonable depth. References to own results are present but could be more specific. Decision-making discussion is sensible but may lack nuance. |
| **Satisfactory** | Analysis addresses the questions but is superficial. Limitations are generic ("the model could be improved with more data"). Spatial error discussion is vague. Decision-making implications are obvious or not grounded in the student's own results. |
| **Inadequate** | Analysis is missing, well under 500 words, or does not address the questions. No reference to the student's own results. Content is generic and could describe any ML project. |

---

### Marks Allocation Summary

| Component | Marks |
|---|---|
| **Part A: Classification** | **35** |
| Training data preparation and features | 8 |
| Model training with spatial CV | 10 |
| Classified map quality | 7 |
| Accuracy assessment (confusion matrix, F1) | 10 |
| **Part B: Susceptibility Mapping** | **35** |
| Data preparation and feature selection (corr + VIF) | 10 |
| Model training with spatial CV and AUC | 8 |
| Probability map | 7 |
| SHAP/PDP interpretation | 10 |
| **Part C: Uncertainty Report** | **30** |
| Model limitations (specific, not generic) | 10 |
| Spatial error analysis (with figure) | 10 |
| Decision-making implications | 10 |
| **Total** | **100** |

---

## Late Submission Policy

Refer to the course outline for the late submission policy. Extensions must be requested **before** the due date through the standard university process.

---

## Academic Integrity

This is an individual assignment. While you may discuss general approaches with classmates, all submitted code, maps, written analysis, and interpretation must be your own work. Refer to the University of Canterbury's Academic Integrity Policy and the AI Policy section above.
