# Module 5: Integration & Sustainability

**Course:** Advanced GIS for Civil & Environmental Systems (400/600-level)
**Duration:** 4 lectures across 2 weeks (Weeks 9-10)
**Prerequisites:** Modules 1-4. This module integrates all prior skills into applied sustainability and decision-making workflows.

## Module Learning Outcomes

| # | Outcome | Bloom's Level |
|---|---------|---------------|
| MLO1 | **Quantify** sustainability metrics (carbon footprint, habitat connectivity, flood exposure) from multi-scale spatial data | Apply (L3) |
| MLO2 | **Construct** composite vulnerability and suitability indices from multiple spatial layers using weighted overlay methods | Create (L6) |
| MLO3 | **Design** an end-to-end spatial analytics solution that integrates cloud data, remote sensing, ML predictions, and programmatic mapping to address a real-world NZ problem | Create (L6) |
| MLO4 | **Critically assess** the ethical dimensions of spatial analytics, including data sovereignty, algorithmic bias, and kaitiakitanga | Evaluate (L5) |

## Lecture Sequence

### Lecture 17: GIS for Sustainability
- Spatial dimensions of sustainability: carbon, biodiversity, resilience
- Carbon footprinting with spatial data: transport emissions, land use change emissions
- Nature-based solutions siting: where to plant, restore, protect
- Green infrastructure mapping and connectivity analysis
- Case study: estimating transport emissions by Canterbury district using road network and traffic data

### Lecture 18: Social Vulnerability & Environmental Justice
- Social vulnerability indices: construction methodology
- Combining census, spatial, and environmental data
- Exposure analysis: who lives in hazard zones?
- Environmental justice mapping: equity of access to green space, services
- Te Ao Māori perspectives: kaitiakitanga, data sovereignty, mātauranga
- Case study: social vulnerability to flooding in Greater Christchurch

### Lecture 19: Multi-Criteria Decision Analysis in Python
- Weighted overlay: translating expert judgment into spatial models
- Analytical Hierarchy Process (AHP) for weight derivation
- Sensitivity analysis: how robust are the results to weight changes?
- Scenario modelling: comparing alternatives spatially
- Case study: optimal site selection for new infrastructure in Canterbury (e.g., waste facility, solar farm)

### Lecture 20: Capstone Project Workshop
- End-to-end pipeline design: scoping, data, analysis, output
- Real NZ project briefs (Waka Kotahi, ECAN, CCC inspired)
- Project planning: breaking a spatial problem into pipeline stages
- Peer review of project designs
- Workshop: students begin their capstone project with instructor guidance

## Assessment

**Assignment 5: Capstone Integration Project** (individual, due end of Week 12 — 2 weeks after module ends)
- Part A (20%): Project proposal — 1-page scoping document defining the spatial problem, data sources, methods, and expected outputs
- Part B (50%): Implementation — Jupyter notebook demonstrating an end-to-end spatial analytics pipeline that integrates at least 3 techniques from the course (programmatic mapping, cloud/remote sensing data, ML or spatial analysis, interactive output)
- Part C (30%): Reflective report — 800-word analysis covering: what the spatial analysis reveals, limitations and uncertainties, ethical considerations, and how the results could inform real decision-making

## Required Python Packages
```
geopandas, pandas, numpy, matplotlib, folium, scikit-learn, rasterio, contextily, mapclassify
```
