# Module 3: Remote Sensing in Python

**Course:** Advanced GIS for Civil & Environmental Systems (400/600-level)
**Duration:** 4 lectures across 2 weeks (Weeks 5-6)
**Prerequisites:** Modules 1-2 (Map Generation, Cloud GIS). GISC101 L16-L17 (Remote Sensing fundamentals)

## Module Learning Outcomes

| # | Outcome | Bloom's Level |
|---|---------|---------------|
| MLO1 | **Access** satellite imagery programmatically from open archives (Sentinel-2, Landsat) using Python and STAC catalogues | Apply (L3) |
| MLO2 | **Compute** spectral indices (NDVI, NDWI, NBR) and apply image processing techniques (cloud masking, enhancement) in code | Apply (L3) |
| MLO3 | **Analyse** multi-temporal imagery to detect and quantify land cover change using differencing and thresholding methods | Analyse (L4) |
| MLO4 | **Evaluate** the quality and limitations of Earth observation products for engineering and environmental applications | Evaluate (L5) |

## Lecture Sequence

### Lecture 9: Satellite Imagery Fundamentals in Python
- Review: electromagnetic spectrum, spectral bands (bridge from GISC101 L16-L17)
- Sentinel-2 and Landsat missions: bands, resolution, revisit time
- Accessing imagery: STAC API, pystac-client, planetary computer
- Rasterio and xarray for raster data in Python
- Loading, inspecting, and visualising a satellite scene
- Case study: acquiring a cloud-free Sentinel-2 image of Canterbury

### Lecture 10: Spectral Indices & Image Processing
- Band math in Python: NDVI, NDWI, NBR, BSI
- Cloud masking: using SCL band, s2cloudless
- Image enhancement: histogram stretching, contrast adjustment
- Compositing: median, maximum NDVI composites
- Zonal statistics: extracting values by region (rasterstats)
- Case study: mapping vegetation health across Canterbury agricultural land

### Lecture 11: Change Detection
- Multi-temporal analysis: image differencing, ratio
- Pre/post event comparison: thresholding difference images
- Time series analysis: NDVI trends over months/years
- Accuracy assessment: confusion matrix, kappa statistic
- Case study: Canterbury earthquake urban damage detection (2010-2011)

### Lecture 12: Earth Observation Workflows
- Large-scale processing: tiling, chunked computation with dask
- Mosaicking and compositing across tiles
- Integrating raster and vector: clipping, masking, zonal stats
- Exporting analysis-ready products
- Case study: annual land cover composite for Canterbury region

## Assessment

**Assignment 3: Remote Sensing Analysis** (individual, due end of Week 7)
- Part A (35%): Spectral analysis — compute and map at least 3 spectral indices for a Canterbury scene, with appropriate visualisation and interpretation
- Part B (35%): Change detection — perform a pre/post comparison for a Canterbury event, produce a change map with accuracy assessment
- Part C (30%): Written interpretation — 500-word analysis of what the remote sensing products reveal and their limitations for decision-making

## Required Python Packages
```
rasterio, xarray, rioxarray, pystac-client, planetary-computer, rasterstats, numpy, matplotlib, geopandas
```
