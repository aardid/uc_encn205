# Module 4: Machine Learning for Spatial Data

**Course:** Advanced GIS for Civil & Environmental Systems (400/600-level)
**Duration:** 4 lectures across 2 weeks (Weeks 7-8)
**Prerequisites:** Modules 1-3. Students should be comfortable with geopandas, raster data, and spectral indices.

## Module Learning Outcomes

| # | Outcome | Bloom's Level |
|---|---------|---------------|
| MLO1 | **Explain** how supervised and unsupervised learning algorithms apply to spatial prediction problems, including the challenge of spatial autocorrelation | Understand (L2) |
| MLO2 | **Build** classification and regression models (random forest, gradient boosting) for land cover mapping and hazard susceptibility using scikit-learn | Create (L6) |
| MLO3 | **Evaluate** model performance using spatially-aware validation strategies (spatial cross-validation, confusion matrices, ROC curves) | Evaluate (L5) |
| MLO4 | **Quantify** prediction uncertainty and communicate model limitations to non-technical stakeholders | Evaluate (L5) |

## Lecture Sequence

### Lecture 13: Introduction to Spatial Machine Learning
- Why ML for GIS: prediction, classification, pattern recognition
- Supervised vs unsupervised learning recap
- Feature engineering for spatial data: terrain derivatives, proximity, spectral indices
- The spatial autocorrelation problem: why random train/test splits fail
- Spatial cross-validation strategies
- Case study: overview of Canterbury landslide susceptibility

### Lecture 14: Classification & Regression
- Random forests: ensemble of decision trees, feature importance
- Gradient boosting (XGBoost/LightGBM): sequential learning
- Land cover classification workflow: training data → features → model → prediction map
- Hyperparameter tuning: GridSearchCV with spatial folds
- From prediction array to GeoTIFF map
- Case study: classifying Canterbury land cover from Sentinel-2 features

### Lecture 15: Susceptibility & Suitability Mapping
- Hazard susceptibility mapping: landslides, flooding, liquefaction
- Feature selection and multicollinearity
- Model interpretation: feature importance, partial dependence plots, SHAP values
- Suitability modelling: combining ML predictions with constraints
- Case study: Canterbury slope failure susceptibility using terrain + geology + rainfall

### Lecture 16: Uncertainty & Validation
- Prediction uncertainty: ensemble variance, prediction intervals
- Confusion matrix, precision, recall, F1, ROC-AUC for classification
- RMSE, MAE, R² for regression
- Spatial patterns in residuals: are errors spatially structured?
- Communicating uncertainty: probability maps, confidence intervals
- Case study: uncertainty-aware liquefaction susceptibility map for Christchurch

## Assessment

**Assignment 4: Spatial ML Pipeline** (individual, due end of Week 9)
- Part A (35%): Classification — build a land cover classifier using random forest, produce a classified map with accuracy assessment
- Part B (35%): Susceptibility mapping — train a hazard susceptibility model, generate a probability map, and interpret feature importance
- Part C (30%): Uncertainty report — 500-word critical analysis of model limitations, spatial patterns in errors, and how results should (and should not) be used for decision-making

## Required Python Packages
```
scikit-learn, xgboost, numpy, pandas, geopandas, rasterio, matplotlib, shap, mapclassify
```
