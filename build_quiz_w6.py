"""
Build Week 6 comprehensive formative quiz — practice exam for the GIS final.
25 questions across all 12 lectures (L1-L12 new numbering).
Sources: question bank (L1, L3-L10 content) + custom questions (L2, L7, L12).

Output:
  Assessment/Formative_Quiz_Week6_Student.html   — interactive, self-marking
  Assessment/Formative_Quiz_Week6_Key.html        — instructor answer key
"""
import sys, io, os
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
os.makedirs("Assessment", exist_ok=True)

# ── 25 questions, shuffled within each section ─────────────────────────────
# new_lec = new lecture number (1-12)
# source: 'bank' = from question bank CSV; 'custom' = written for new lectures

SECTIONS = [
    {
        "title": "Section 1 — Foundations: Why GIS & Data Quality (Lectures 1 and 2)",
        "lectures": [1, 2],
        "questions": [
            {
                "num": 1, "new_lec": 1, "topic": "Why Location Matters", "difficulty": "Moderate",
                "source": "bank (ID 201)",
                "q": "An engineering firm needs to assess flood risk across a city. Which combination of GIS layers would they most likely use?",
                "opts": [("A","A road map and a bus timetable"),
                         ("B","A DEM, building footprints, and a flood hazard polygon"),
                         ("C","A photograph and a spreadsheet of names"),
                         ("D","A soil map and a satellite image of clouds")],
                "answer": "B",
                "explanation": "Flood risk assessment requires terrain data (DEM to determine elevation and inundation extent), asset data (building footprints to identify what is at risk), and hazard data (flood hazard polygon defining the zone). The other options are either non-spatial or unrelated to flood risk."
            },
            {
                "num": 2, "new_lec": 1, "topic": "Why Location Matters", "difficulty": "Moderate",
                "source": "bank (ID 19)",
                "q": "What is the relationship between the GIS and Statistics components of ENCN205?",
                "opts": [("A","They are completely unrelated — GIS is about maps, statistics is about numbers"),
                         ("B","GIS provides spatial data foundations; statistics analyses patterns in those data"),
                         ("C","Statistics must be completed before GIS can be attempted"),
                         ("D","GIS replaces the need for statistics in engineering")],
                "answer": "B",
                "explanation": "GIS and statistics are complementary. GIS produces spatially attributed datasets (e.g., building deprivation scores, catchment slopes); statistics then tests hypotheses about those attributes (e.g., do flood-exposed buildings have higher deprivation?). The two toolboxes are designed to be used together."
            },
            {
                "num": 3, "new_lec": 2, "topic": "Error Propagation", "difficulty": "Hard",
                "source": "custom",
                "q": "A risk assessment overlays three input layers: a soil liquefaction map (90% accurate), a groundwater depth raster (88% accurate), and a building footprint layer (82% accurate). Approximately what is the reliability of the combined output?",
                "opts": [("A","90% — the most accurate layer determines output quality"),
                         ("B","86.7% — the average of the three input accuracies"),
                         ("C","64.9% — approximately 0.90 x 0.88 x 0.82"),
                         ("D","100% — combining layers does not reduce accuracy")],
                "answer": "C",
                "explanation": "Error propagates multiplicatively: 0.90 x 0.88 x 0.82 = 0.649. With three layers at ~87% average accuracy, the combined output is only about 65% reliable. This is why reporting uncertainty bounds is mandatory in professional GIS analysis, not optional."
            },
            {
                "num": 4, "new_lec": 2, "topic": "MAUP", "difficulty": "Hard",
                "source": "bank (ID 311)",
                "q": "A council uses census area-level statistics to allocate earthquake recovery resources. How might the Modifiable Areal Unit Problem (MAUP) lead to inequitable outcomes?",
                "opts": [("A","MAUP has no real-world consequences for resource allocation"),
                         ("B","Large census areas may average out pockets of severe damage with less-affected areas, making high-need communities appear moderate — resources are then spread evenly instead of being targeted where most needed"),
                         ("C","Resources should be allocated randomly to avoid MAUP bias"),
                         ("D","Census data should not be used for earthquake recovery at any scale")],
                "answer": "B",
                "explanation": "MAUP's scale effect means that aggregating data to larger zones averages out local variation. A suburb with severe damage in one corner and mild damage elsewhere will appear moderately damaged at area unit scale — the affected community is 'hidden' inside the aggregate statistic. This is a real issue in the Canterbury rebuild."
            },
            {
                "num": 5, "new_lec": 2, "topic": "Data Ethics & Te Mana Raraunga", "difficulty": "Moderate",
                "source": "custom",
                "q": "An engineer is using publicly available Stats NZ meshblock data to map infrastructure vulnerability, including areas with significant Maori land ownership. Under the Te Mana Raraunga framework, which approach is most appropriate?",
                "opts": [("A","Proceed without consultation — Stats NZ data is publicly available, so no special obligations apply"),
                         ("B","Consult with the relevant hapu or iwi before publishing findings that affect their land, even when the underlying data is publicly sourced"),
                         ("C","Remove all Maori land parcels from the analysis entirely to avoid any obligation"),
                         ("D","Apply a different projection system for Maori land areas as a sign of respect")],
                "answer": "B",
                "explanation": "Te Mana Raraunga's rangatiratanga principle establishes that Maori have the right to govern data about their communities and land. The public availability of the source data does not override this obligation. Consultation is required when findings affect Maori communities, regardless of the data source."
            },
        ]
    },
    {
        "title": "Section 2 — Spatial Data Infrastructure: Data Models, CRS & Projections (Lectures 3 and 4)",
        "lectures": [3, 4],
        "questions": [
            {
                "num": 6, "new_lec": 3, "topic": "Spatial Data Models — Raster Resolution", "difficulty": "Hard",
                "source": "bank (ID 217)",
                "q": "A 10 m resolution land cover raster shows a small wetland as 3 pixels. The same area on a 1 m raster shows detailed wetland boundaries. How does this affect an environmental impact assessment?",
                "opts": [("A","It does not matter — raster resolution is only relevant for topographic analysis"),
                         ("B","The coarser resolution may significantly underestimate or overestimate wetland area, affecting regulatory compliance calculations and habitat protection decisions"),
                         ("C","The 10 m raster is always more accurate because coarser cells average out noise"),
                         ("D","Environmental assessments do not use raster data")],
                "answer": "B",
                "explanation": "Raster resolution determines the minimum detectable feature size. A 3-pixel wetland at 10 m resolution has an area of 300 m2; the same wetland at 1 m resolution might be 850 m2 or 120 m2 depending on its actual shape. When regulatory thresholds apply (e.g., 'any wetland > 500 m2 requires resource consent'), resolution choice can change the legal outcome."
            },
            {
                "num": 7, "new_lec": 3, "topic": "Spatial Data Models — Fitness for Purpose", "difficulty": "Hard",
                "source": "bank (ID 32)",
                "q": "A colleague proposes using a 30 m resolution DEM for designing a building foundation in Christchurch. Is this appropriate?",
                "opts": [("A","Yes, 30 m is fine for any engineering task as long as the CRS is correct"),
                         ("B","No, 30 m resolution cannot capture site-level terrain variations needed for foundation design — each cell covers 900 m2"),
                         ("C","Yes, as long as the DEM was derived from LiDAR rather than contours"),
                         ("D","No, because DEMs cannot be used for engineering design under NZ regulations")],
                "answer": "B",
                "explanation": "A 30 m DEM cell covers 900 m2 — roughly the footprint of a small apartment block. Foundation design requires sub-metre terrain information. The fitness-for-purpose test: match data resolution to the spatial scale of the engineering decision being made. For site-level foundation design, a 0.5-1 m LiDAR DEM is the minimum appropriate resolution."
            },
            {
                "num": 8, "new_lec": 4, "topic": "CRS — Area Calculation", "difficulty": "Moderate",
                "source": "bank (ID 46)",
                "q": "Why should engineers never compute area using geographic (WGS84, EPSG:4326) coordinates?",
                "opts": [("A","Because degrees are angular units, not distance units — areas in square degrees are physically meaningless"),
                         ("B","Because geographic coordinates are always less accurate than projected coordinates"),
                         ("C","Because Python cannot handle degree-based geometry calculations"),
                         ("D","Because it is too slow computationally for large datasets")],
                "answer": "A",
                "explanation": "A degree of longitude covers ~111 km at the equator but only ~80 km at Canterbury's latitude (44 S). Area in 'square degrees' has no consistent physical meaning. Always reproject to a metric CRS (NZTM2000 / EPSG:2193 for NZ) before computing areas or distances."
            },
            {
                "num": 9, "new_lec": 4, "topic": "CRS — NZTM2000", "difficulty": "Moderate",
                "source": "bank (ID 226)",
                "q": "Why does New Zealand use NZTM2000 instead of the global UTM projection system?",
                "opts": [("A","UTM does not cover New Zealand — NZ lies outside its valid extent"),
                         ("B","NZTM2000 is a single projection covering all of NZ with acceptable distortion, whereas UTM would split NZ across two zones with a problematic boundary through the South Island"),
                         ("C","NZTM2000 is a patented system required by NZ law"),
                         ("D","There is no practical difference — NZTM2000 and UTM give identical results for NZ")],
                "answer": "B",
                "explanation": "UTM Zone 59S and 60S split the South Island almost exactly through the main divide. Any analysis spanning both zones would require either zone-switching or re-projection mid-analysis. NZTM2000 (a single Transverse Mercator projection centred on NZ) covers the entire country in one consistent coordinate system, making national-scale engineering analysis straightforward."
            },
        ]
    },
    {
        "title": "Section 3 — Spatial Relationships & Vector Analysis (Lectures 5 and 6)",
        "lectures": [5, 6],
        "questions": [
            {
                "num": 10, "new_lec": 5, "topic": "Spatial Autocorrelation", "difficulty": "Moderate",
                "source": "bank (ID 62)",
                "q": "Which of the following is an example of positive spatial autocorrelation in a civil engineering context?",
                "opts": [("A","Random distribution of tree species across a forest"),
                         ("B","Soil contamination levels decreasing smoothly with distance from a contaminated site"),
                         ("C","Building heights alternating between tall and short along a street"),
                         ("D","Evenly spaced fire hydrants along a road")],
                "answer": "B",
                "explanation": "Positive spatial autocorrelation means near values are similar. Contamination spreading outward from a source decreases smoothly with distance — cells near the source have high values, and these cluster together. Alternating heights (C) would be negative autocorrelation; evenly spaced hydrants (D) would be dispersed (negative); random tree species (A) is approximately zero."
            },
            {
                "num": 11, "new_lec": 5, "topic": "Distance Metrics", "difficulty": "Moderate",
                "source": "bank (ID 69)",
                "q": "An emergency management planner is calculating which households can reach an evacuation centre within 10 minutes by ambulance. Which distance metric is most appropriate?",
                "opts": [("A","Euclidean (straight-line) distance, because it gives the lower bound"),
                         ("B","Manhattan distance, because Christchurch has a largely grid-based street layout"),
                         ("C","Network distance, because ambulances must follow the actual road network"),
                         ("D","All three metrics give the same result for urban areas")],
                "answer": "C",
                "explanation": "Emergency vehicles travel on roads, not in straight lines. Network distance — calculated along the actual road network — is the only metric that reflects real travel time and route constraints. Euclidean distance will systematically underestimate travel time; Manhattan distance is only valid on a perfect grid and still ignores road directionality and travel speeds."
            },
            {
                "num": 12, "new_lec": 6, "topic": "Spatial Joins", "difficulty": "Moderate",
                "source": "bank (ID 85)",
                "q": "A spatial join of 200 buildings to 40 statistical areas returns 287 rows instead of 200. What caused this?",
                "opts": [("A","One-to-many matching: some buildings overlap the boundaries of more than one statistical area, creating one row per intersection"),
                         ("B","The join produced duplicate attribute columns, inflating the row count"),
                         ("C","A CRS mismatch between the two layers caused false intersections"),
                         ("D","The geopandas library has a bug that adds extra rows")],
                "answer": "A",
                "explanation": "Buildings near zone boundaries can fall within two statistical areas (or intersect both). With predicate='intersects', each overlap creates a row. The correct fix depends on intent: use predicate='within' if buildings should be fully inside one zone, or deduplicate with drop_duplicates() if you want one row per building retaining only the dominant zone."
            },
            {
                "num": 13, "new_lec": 6, "topic": "Buffer Analysis & CRS", "difficulty": "Hard",
                "source": "bank (ID 257)",
                "q": "You run buffer(50) on a pipe GeoDataFrame in EPSG:4326 (WGS84) and the resulting buffer polygons look like squashed ellipses rather than circles, with inconsistent widths across the study area. Why?",
                "opts": [("A","The pipe data is corrupted — buffer() requires clean geometry"),
                         ("B","Buffer distance in WGS84 is measured in degrees, not metres — at Canterbury's latitude, 0.00045 degrees is ~50 m in latitude but only ~35 m in longitude, producing elliptical distortion"),
                         ("C","WGS84 does not support buffer operations — the function returns garbage"),
                         ("D","The buffer() function requires integer inputs, not floats")],
                "answer": "B",
                "explanation": "WGS84 coordinates are in degrees. The function interprets '50' as 50 degrees (not 50 metres), which is absurd, OR as a dimensionless distance that maps to different physical lengths along different axes. The fix is always to reproject to NZTM2000 (EPSG:2193) before any buffer, distance, or area calculation in New Zealand."
            },
        ]
    },
    {
        "title": "Section 4 — Cartography Essentials & Raster Analysis (Lectures 7 and 8)",
        "lectures": [7, 8],
        "questions": [
            {
                "num": 14, "new_lec": 7, "topic": "Classification Methods", "difficulty": "Moderate",
                "source": "bank (ID 167)",
                "q": "A map of post-earthquake insurance claim amounts uses Equal Interval classification. A colleague suggests switching to Natural Breaks. How would the map's message change?",
                "opts": [("A","It would not change — both methods always produce identical class boundaries"),
                         ("B","Equal Interval reveals the data's actual spread across its full range; Natural Breaks instead groups values by natural clusters, which may highlight high-value outliers more clearly for skewed claim distributions"),
                         ("C","Natural Breaks is always more accurate than Equal Interval"),
                         ("D","Equal Interval is for vector data; Natural Breaks is only for raster")],
                "answer": "B",
                "explanation": "Insurance claims are almost always highly right-skewed (most small, few very large). Equal Interval divides the full range (e.g., $0-$2M) into equal-width bands — most features fall into the lowest band, obscuring variation. Natural Breaks finds the natural cluster boundaries in the data, making high-value outliers visually distinct. The map tells a different story about where the worst damage occurred."
            },
            {
                "num": 15, "new_lec": 7, "topic": "Visual Variables", "difficulty": "Moderate",
                "source": "custom",
                "q": "A map shows stormwater pipe condition ratings from 1 (excellent) to 5 (failed). Which visual variable and colour scheme is most appropriate?",
                "opts": [("A","Distinct hues (e.g., red/blue/green/yellow/purple) — one hue per rating — because there are five categories"),
                         ("B","A sequential lightness scheme (light to dark in one hue, e.g., light blue to dark blue) — because the data is ordered and magnitude increases monotonically"),
                         ("C","Random symbol shapes — one shape per condition class — to maximise distinguishability"),
                         ("D","A diverging scheme centred on rating 3, with two contrasting hues for conditions below and above the midpoint")],
                "answer": "B",
                "explanation": "Pipe condition ratings are ordinal data with a clear direction: 1 is better than 5. Bertin's rule: use VALUE (lightness) for ordered/magnitude data, HUE for nominal categories. A light-to-dark sequential scheme encodes the direction correctly. Distinct hues (A) imply that categories are unordered and equal, which is wrong for condition ratings. A diverging scheme (D) would imply a meaningful neutral midpoint — condition 3 is not a 'normal' or neutral state."
            },
            {
                "num": 16, "new_lec": 8, "topic": "Raster Analysis — Map Algebra", "difficulty": "Moderate",
                "source": "bank (ID 269)",
                "q": "How would you create a flood inundation map from a DEM and a predicted flood level of 3.5 m above sea level?",
                "opts": [("A","Manually draw the inundation boundary by tracing contours on screen"),
                         ("B","Create a Boolean mask where DEM cells with elevation <= 3.5 m are classified as inundated — a local map algebra operation"),
                         ("C","Subtract 3.5 from every DEM cell and save the result"),
                         ("D","Convert the DEM to a vector polygon layer and clip it to the flood boundary")],
                "answer": "B",
                "explanation": "This is a local reclassification operation: dem_inundated = np.where(dem <= 3.5, 1, 0). Each cell is tested independently against the flood threshold. The output is a binary raster (0 = dry, 1 = inundated). This is one of the most common raster map algebra operations in flood engineering and requires that the DEM be in the same vertical datum as the flood level estimate."
            },
            {
                "num": 17, "new_lec": 8, "topic": "Raster Analysis — Zonal Statistics", "difficulty": "Moderate",
                "source": "bank (ID 111)",
                "q": "What is a zonal operation in raster analysis, and which engineering problem does it solve?",
                "opts": [("A","A focal operation on a single cell — used to smooth noise in elevation data"),
                         ("B","Computing summary statistics of raster values within defined polygon zones — for example, calculating mean PGA (peak ground acceleration) per census area to target retrofit funding"),
                         ("C","Changing the CRS of a raster to match a vector zone layer"),
                         ("D","Deleting cells that fall outside a defined zone")],
                "answer": "B",
                "explanation": "Zonal statistics aggregate raster values within polygon zones. Engineering applications: mean slope per catchment (to parameterise a hydrological model), max flood depth per suburb (to prioritise response), total impervious area per drainage zone (to size detention basins). In Python: for each polygon, mask the raster, then compute stats on the unmasked cells."
            },
        ]
    },
    {
        "title": "Section 5 — Hydrological Analysis & Risk Assessment (Lectures 9 and 10)",
        "lectures": [9, 10],
        "questions": [
            {
                "num": 18, "new_lec": 9, "topic": "Flow Accumulation", "difficulty": "Moderate",
                "source": "bank (ID 124)",
                "q": "What does the flow accumulation raster represent, and why is it used to extract stream networks?",
                "opts": [("A","The total rainfall volume in a catchment — used to size detention basins"),
                         ("B","A raster where each cell's value equals the number of upstream cells that drain through it — high values indicate channels where water concentrates"),
                         ("C","The volume of water currently stored in the soil — used for drought monitoring"),
                         ("D","The elevation of the lowest point in each sub-catchment")],
                "answer": "B",
                "explanation": "Flow accumulation counts how many cells drain through each cell, following the D8 flow direction surface. Cells with high accumulation values (e.g., > 500 upstream cells) represent locations where water concentrates — these define stream channels. The threshold choice determines the minimum channel size extracted, which is a key analyst decision affecting the resulting drainage network density."
            },
            {
                "num": 19, "new_lec": 9, "topic": "D8 Algorithm", "difficulty": "Moderate",
                "source": "bank (ID 140)",
                "q": "In the D8 flow direction algorithm, how are diagonal neighbours handled differently from cardinal (N/S/E/W) neighbours, and why does this matter?",
                "opts": [("A","Diagonal neighbours are ignored — D8 only considers the four cardinal directions"),
                         ("B","Diagonal slope is computed over a longer distance (cell_size x sqrt(2)) to account for the greater physical distance between diagonal cell centres, giving a lower apparent slope than cardinal cells at the same elevation difference"),
                         ("C","Diagonal neighbours are given double weight because water prefers to flow diagonally"),
                         ("D","Cardinal and diagonal directions are treated identically in D8")],
                "answer": "B",
                "explanation": "The D8 algorithm evaluates slope to each of 8 neighbours and routes flow to the steepest. Diagonal neighbours are farther away (cell_size x 1.414 vs cell_size), so the same elevation drop divided by the larger distance gives a lower slope. This means D8 slightly under-routes flow diagonally, which can cause artefacts (streams that prefer cardinal directions) particularly visible on smooth terrain."
            },
            {
                "num": 20, "new_lec": 10, "topic": "Cascading Failures", "difficulty": "Moderate",
                "source": "bank (ID 150)",
                "q": "What are cascading infrastructure failures, and how did the 2011 Canterbury earthquake demonstrate this in the Waimakariri region?",
                "opts": [("A","Multiple GIS layers becoming corrupted simultaneously when a server fails"),
                         ("B","Failure of one infrastructure system triggering failures in dependent systems — in Waimakariri, a single substation failure caused water pump failure, which reduced fire-fighting capacity, which affected hospital operations"),
                         ("C","Buildings collapsing sequentially along a street due to wave propagation"),
                         ("D","Data files being automatically deleted when a GIS software crashes")],
                "answer": "B",
                "explanation": "Infrastructure systems are interdependent: power -> water pumping -> fire-fighting -> hospital sterilisation. When one node fails, dependent systems lose their service. GIS can map these dependency networks, identify critical single points of failure (nodes whose removal disconnects large parts of the network), and prioritise hardening investments. This is the core application of risk assessment in infrastructure resilience planning."
            },
            {
                "num": 21, "new_lec": 10, "topic": "MCE Sensitivity", "difficulty": "Hard",
                "source": "bank (ID 153)",
                "q": "An engineer uses Multi-Criteria Evaluation (MCE) to rank five potential stormwater detention sites. Site A ranks first. When the weight for 'distance from receiving water' is increased from 0.20 to 0.25 (and another weight reduced to compensate), Site C becomes first. What does this demonstrate and what should the engineer do before submitting the recommendation?",
                "opts": [("A","The analysis contains a coding error that must be corrected before submission"),
                         ("B","MCE results are sensitive to weight choices — the engineer should conduct a formal sensitivity analysis, present the range of rankings under different plausible weight sets, and document the rationale for the chosen weights"),
                         ("C","Site C should always be preferred because it scored well on the most important criterion"),
                         ("D","MCE is not a valid method for site selection and should be replaced with visual inspection")],
                "answer": "B",
                "explanation": "Weight sensitivity is an inherent limitation of additive MCE. When ranking changes with small weight adjustments, no single site is objectively 'best' — the result is weight-dependent. Professional practice requires: (1) sensitivity analysis across a range of plausible weights, (2) transparent documentation of the chosen weights and their justification, (3) communication of which sites are robustly ranked (appear in top 2 regardless of weight variation) vs. borderline cases."
            },
        ]
    },
    {
        "title": "Section 6 — Future of GIS, Ethics, and Integration (Lecture 12 and course synthesis)",
        "lectures": [12, "synthesis"],
        "questions": [
            {
                "num": 22, "new_lec": 12, "topic": "Remote Sensing — InSAR", "difficulty": "Moderate",
                "source": "custom",
                "q": "After the 2010-2011 Canterbury earthquake sequence, InSAR was used to map ground deformation across Christchurch. What does InSAR measure, and why is it particularly valuable for post-earthquake engineering assessment?",
                "opts": [("A","InSAR measures surface temperature using infrared radiation, useful for identifying heated concrete structures"),
                         ("B","InSAR measures ground surface displacement to millimetre precision by comparing the radar phase shift between two satellite passes — post-earthquake subsidence of up to 0.5 m across Christchurch was mapped this way"),
                         ("C","InSAR measures rainfall intensity using radar backscatter, useful for flood prediction"),
                         ("D","InSAR measures building height using stereo optical photography from two satellites")],
                "answer": "B",
                "explanation": "InSAR (Interferometric Synthetic Aperture Radar) compares radar phase between two satellite passes over the same area. Ground deformation shifts the phase, which can be measured to millimetre precision over large areas. After the Canterbury earthquakes, InSAR revealed that parts of Christchurch subsided by up to 0.5 m — crucial for redefining floor level relationships relative to sea level and updating vertical datum references used in stormwater design."
            },
            {
                "num": 23, "new_lec": 12, "topic": "GIS-Statistics Bridge", "difficulty": "Moderate",
                "source": "custom",
                "q": "Using the coastal exposure dataset from Lab 2, a student has classified each building as 'inside' or 'outside' a flood hazard zone and extracted the NZ Deprivation Index score for each building. She wants to test whether buildings inside the zone have significantly higher deprivation scores on average. Which statistical test and null hypothesis are most appropriate?",
                "opts": [("A","A chi-squared test; H0: deprivation scores follow a uniform distribution"),
                         ("B","A two-sample t-test; H0: mean deprivation score inside the zone equals mean deprivation score outside the zone"),
                         ("C","A one-sample t-test; H0: mean deprivation score equals the NZ national average of 5.5"),
                         ("D","A linear regression; H0: the regression slope between flood exposure and deprivation is non-zero")],
                "answer": "B",
                "explanation": "Comparing the mean of a continuous variable (deprivation score) between two independent groups (inside/outside the zone) is exactly what the two-sample t-test is designed for. H0: mu_inside = mu_outside. If p < 0.05, we reject H0 and conclude that flood-exposed buildings are disproportionately located in more deprived areas — a spatial justice finding with policy implications. In Python: from scipy.stats import ttest_ind; t, p = ttest_ind(inside_scores, outside_scores)."
            },
            {
                "num": 24, "new_lec": 12, "topic": "Data Ethics", "difficulty": "Moderate",
                "source": "bank (ID 191)",
                "q": "What is the key distinction between 'legal' and 'ethical' in spatial data use?",
                "opts": [("A","They are the same thing — if something is legal, it is automatically ethical"),
                         ("B","Legal defines what you are allowed to do; ethical considers what you should do, including fairness, privacy, and potential harm — even when actions are fully legal"),
                         ("C","Ethical standards are more expensive to comply with than legal standards"),
                         ("D","Legal obligations apply only to government agencies; private engineers have only ethical obligations")],
                "answer": "B",
                "explanation": "Legal compliance is a minimum floor, not a ceiling. Publishing accurate flood risk maps that depress property values in a community without prior engagement may be legal but ethically questionable. Te Mana Raraunga, data minimisation, and community benefit considerations are ethical obligations that go beyond NZ Privacy Act requirements. Professional engineers are expected to hold both standards."
            },
            {
                "num": 25, "new_lec": "synthesis", "topic": "Synthesis — Workflow Design", "difficulty": "Hard",
                "source": "custom",
                "q": "A council engineer is asked to identify all residential buildings that are simultaneously: (1) within a tsunami inundation zone, (2) on liquefiable soil, and (3) more than 500 m from the nearest emergency evacuation route. Which sequence of GIS operations is most appropriate?",
                "opts": [("A","Convert all layers to raster at 1 m resolution and run a single map algebra expression multiplying the three binary masks"),
                         ("B","(1) Spatial join buildings to inundation zone; (2) spatial join result to liquefiable soil layer; (3) calculate network distance from each building to nearest evacuation route; (4) filter buildings where distance > 500 m — result is the triple-criteria set"),
                         ("C","Export all attribute data to Excel and use nested VLOOKUP functions to combine the three criteria"),
                         ("D","Use a proportional symbol map to visually identify high-risk buildings, then manually record which appear in all three hazard zones")],
                "answer": "B",
                "explanation": "This is a multi-condition spatial query combining: (1) and (2) spatial joins to filter by membership in two polygon layers, and (3) a proximity analysis using network distance. The correct approach is to chain spatial joins (each one refines the candidate set) and then apply the distance filter. Converting to raster (A) would work but loses building-level attribute precision. Excel (C) and visual inspection (D) are neither reproducible nor scalable."
            },
        ]
    },
]

# ── flatten all questions ──────────────────────────────────────────────────
all_questions = [q for sec in SECTIONS for q in sec["questions"]]
total = len(all_questions)


# ── build HTML ──────────────────────────────────────────────────────────────
CSS = """
*{box-sizing:border-box;}
body{font-family:'Segoe UI',Arial,sans-serif;max-width:900px;margin:40px auto;
     padding:0 24px;color:#1a1a2e;background:#f5f7fa;}
h1{color:#0f3460;border-bottom:3px solid #00b4d8;padding-bottom:10px;margin-bottom:4px;}
.intro{color:#445;font-size:0.93em;margin-bottom:8px;line-height:1.6;}
.meta-bar{display:flex;flex-wrap:wrap;gap:16px;background:#0f3460;color:white;
          padding:12px 20px;border-radius:8px;margin-bottom:24px;font-size:0.9em;}
.meta-item{display:flex;align-items:center;gap:6px;}
.section-header{background:#0f3460;color:white;padding:12px 20px;border-radius:8px;
                margin:28px 0 16px;font-weight:bold;font-size:1.05em;}
.section-lec{font-size:0.82em;color:#00b4d8;margin-top:2px;}
.q-block{background:white;border-radius:10px;padding:20px 24px;margin-bottom:16px;
          box-shadow:0 1px 4px rgba(0,0,0,0.09);border-left:4px solid #dee2e6;
          transition:border-color 0.2s;}
.q-block.answered{border-left-color:#00b4d8;}
.q-block.all-wrong{border-left-color:#dc3545;}
.q-header{display:flex;justify-content:space-between;align-items:flex-start;margin-bottom:10px;flex-wrap:wrap;gap:6px;}
.q-num{background:#0f3460;color:white;padding:2px 10px;border-radius:12px;
        font-size:0.85em;font-weight:bold;white-space:nowrap;}
.badges{display:flex;gap:6px;flex-wrap:wrap;}
.badge{padding:2px 9px;border-radius:10px;font-size:0.78em;font-weight:bold;}
.easy{background:#d4edda;color:#155724;}
.moderate{background:#fff3cd;color:#856404;}
.hard{background:#f8d7da;color:#721c24;}
.topic-tag{color:#0f3460;font-size:0.82em;font-style:italic;}
.q-text{font-size:1.02em;margin-bottom:14px;line-height:1.55;color:#1a1a2e;}
.opt{padding:10px 14px;margin:5px 0;border-radius:7px;cursor:pointer;
     border:1.5px solid #dee2e6;transition:all 0.15s;font-size:0.96em;line-height:1.4;}
.opt:hover:not(.locked){background:#e8f7fd;border-color:#00b4d8;}
.correct{background:#d4edda!important;border-color:#28a745!important;font-weight:500;}
.wrong{background:#f8d7da!important;border-color:#dc3545!important;}
.locked{cursor:default;}
.explanation{background:#e8f4fd;border-left:4px solid #00b4d8;padding:12px 16px;
             margin-top:14px;border-radius:0 8px 8px 0;font-size:0.91em;
             line-height:1.55;display:none;}
.answered .explanation{display:block;}
.progress-wrap{position:sticky;top:0;background:#f5f7fa;padding:8px 0;z-index:10;
               border-bottom:1px solid #dde;}
.progress-bar-outer{background:#dde2e8;border-radius:10px;height:8px;}
.progress-bar-inner{background:#00b4d8;height:8px;border-radius:10px;
                    transition:width 0.4s;width:0%;}
.progress-label{font-size:0.82em;color:#667;margin-top:3px;}
.score-panel{background:#0f3460;color:white;border-radius:12px;padding:28px 32px;
             margin-top:32px;display:none;}
.score-panel h2{margin:0 0 8px;color:#00b4d8;font-size:1.6em;}
.score-total{font-size:1.2em;margin-bottom:20px;}
.section-scores{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-top:16px;}
.sec-score-card{background:rgba(255,255,255,0.08);border-radius:8px;padding:12px 16px;}
.sec-score-card h4{margin:0 0 4px;font-size:0.88em;color:#aad8e6;}
.sec-score-card .frac{font-size:1.4em;font-weight:bold;color:white;}
.sec-score-card .pct{font-size:0.85em;color:#aaa;}
.revisit{background:rgba(255,100,100,0.15);border:1px solid rgba(255,100,100,0.3);
         border-radius:6px;padding:10px 14px;margin-top:16px;font-size:0.88em;color:#ffaaaa;}
.revisit strong{color:#ff9999;}
.well-done{color:#aed581;margin-top:12px;font-size:0.92em;}
.footer{text-align:center;color:#999;font-size:0.8em;margin-top:40px;padding-top:20px;
        border-top:1px solid #ddd;}
"""

def make_html(student=True):
    lines = [f'<!DOCTYPE html><html lang="en"><head>\n'
             f'<meta charset="UTF-8"><title>ENCN205 Week 6 Formative Quiz</title>\n'
             f'<style>{CSS}</style></head><body>']

    lines.append('<h1>ENCN205 GIS Component — Week 6 Formative Quiz</h1>')
    lines.append(
        '<p class="intro">This is a comprehensive practice exam covering all GIS lectures (Weeks 1–6). '
        'It is <strong>ungraded</strong> and designed to help you identify which topics to revise before the mid-term test. '
        'After completing all 25 questions, a section-by-section score breakdown will appear.</p>'
    )
    lines.append(
        '<div class="meta-bar">'
        '<div class="meta-item">📋 25 questions</div>'
        '<div class="meta-item">📚 Covers Lectures 1–12</div>'
        '<div class="meta-item">⏱ ~30–35 minutes</div>'
        '<div class="meta-item">✅ Ungraded — for self-assessment only</div>'
        '</div>'
    )

    if student:
        lines.append('<div class="progress-wrap">'
                     '<div class="progress-bar-outer">'
                     '<div class="progress-bar-inner" id="pb"></div></div>'
                     '<div class="progress-label" id="plabel">0 / 25 answered</div>'
                     '</div>')

    for sec in SECTIONS:
        lec_str = ', '.join(str(l) for l in sec["lectures"])
        lines.append(f'<div class="section-header">{sec["title"]}'
                     f'<div class="section-lec">Lectures {lec_str}</div></div>')

        for q in sec["questions"]:
            diff_cls = q["difficulty"].lower()
            lec_label = f"L{q['new_lec']}" if q['new_lec'] != 'synthesis' else 'Synthesis'
            lines.append(f'<div class="q-block" id="q{q["num"]}">')
            lines.append(f'<div class="q-header">'
                         f'<span class="q-num">Q{q["num"]}</span>'
                         f'<div class="badges">'
                         f'<span class="badge {diff_cls}">{q["difficulty"]}</span>'
                         f'<span class="badge" style="background:#e8f0fe;color:#0f3460">{lec_label}</span>'
                         f'</div>'
                         f'</div>')
            lines.append(f'<div class="topic-tag">{q["topic"]}</div>')
            lines.append(f'<div class="q-text" style="margin-top:8px">{q["q"]}</div>')

            for letter, text in q["opts"]:
                if student:
                    lines.append(
                        f'<div class="opt" data-val="{letter}" '
                        f'onclick="choose({q["num"]},\'{letter}\',\'{q["answer"]}\',this)">'
                        f'<b>{letter}.</b> {text}</div>')
                else:
                    cls = ' correct' if letter == q["answer"] else ''
                    tick = ' <span style="color:#28a745;font-weight:bold">&#10004; CORRECT</span>' if letter == q["answer"] else ''
                    lines.append(f'<div class="opt locked{cls}"><b>{letter}.</b> {text}{tick}</div>')

            lines.append(f'<div class="explanation"><strong>Explanation:</strong> {q["explanation"]}</div>')
            lines.append('</div>')  # q-block

    # Score panel (student only)
    if student:
        # Build section data for JS
        sec_data = []
        for sec in SECTIONS:
            sec_data.append({
                "title": sec["title"].split("—")[1].strip() if "—" in sec["title"] else sec["title"],
                "qnums": [q["num"] for q in sec["questions"]]
            })

        js = f"""
const TOTAL = {total};
const CORRECT_ANSWER = {{{', '.join(f'{q["num"]}: "{q["answer"]}"' for q in all_questions)}}};
const SECTIONS = {json.dumps(sec_data, ensure_ascii=False)};
let answeredCount = 0;
const results = {{}};

function choose(qnum, chosen, correct, el) {{
  const block = document.getElementById('q'+qnum);
  if (block.classList.contains('answered')) return;
  block.classList.add('answered');
  const opts = block.querySelectorAll('.opt');
  opts.forEach(o => {{
    o.classList.add('locked');
    if (o.dataset.val === correct) o.classList.add('correct');
    else if (o.dataset.val === chosen) o.classList.add('wrong');
  }});
  results[qnum] = (chosen === correct);
  answeredCount++;
  document.getElementById('pb').style.width = (answeredCount/TOTAL*100)+'%';
  document.getElementById('plabel').textContent = answeredCount+' / '+TOTAL+' answered';
  if (answeredCount === TOTAL) showScore();
}}

function showScore() {{
  const panel = document.getElementById('score-panel');
  panel.style.display = 'block';
  const total_correct = Object.values(results).filter(Boolean).length;
  const pct = Math.round(total_correct/TOTAL*100);
  document.getElementById('score-total').textContent =
    total_correct+' / '+TOTAL+' correct  ('+pct+'%)';

  let grade = '';
  if (pct>=80) grade = 'Strong performance — you are well prepared for the mid-term.';
  else if (pct>=60) grade = 'Good foundation — review the sections where you scored below 50%.';
  else grade = 'Use this quiz to guide your revision. Focus on the sections marked below.';
  document.getElementById('grade-msg').textContent = grade;

  const secGrid = document.getElementById('sec-grid');
  let revisitSecs = [];
  SECTIONS.forEach((sec, i) => {{
    const q_correct = sec.qnums.filter(n=>results[n]===true).length;
    const q_total = sec.qnums.length;
    const s_pct = Math.round(q_correct/q_total*100);
    const card = document.createElement('div');
    card.className = 'sec-score-card';
    card.innerHTML =
      '<h4>'+sec.title+'</h4>'+
      '<span class="frac">'+q_correct+'/'+q_total+'</span>'+
      ' <span class="pct">'+s_pct+'%</span>';
    if (s_pct < 60) {{
      card.style.borderLeft = '3px solid #ff6b6b';
      revisitSecs.push(sec.title);
    }} else if (s_pct >= 80) {{
      card.style.borderLeft = '3px solid #aed581';
    }}
    secGrid.appendChild(card);
  }});
  if (revisitSecs.length > 0) {{
    document.getElementById('revisit-box').style.display='block';
    document.getElementById('revisit-list').textContent =
      revisitSecs.map(s=>'• '+s).join('\\n');
  }}
  panel.scrollIntoView({{behavior:'smooth', block:'start'}});
}}
"""
        lines.append(f'<div id="score-panel" class="score-panel">')
        lines.append('<h2>Quiz Complete</h2>')
        lines.append('<div class="score-total" id="score-total"></div>')
        lines.append('<div id="grade-msg" class="well-done"></div>')
        lines.append('<div class="section-scores" id="sec-grid"></div>')
        lines.append('<div class="revisit" id="revisit-box" style="display:none">')
        lines.append('<strong>Sections to revisit:</strong><pre id="revisit-list" style="margin:6px 0;white-space:pre-wrap"></pre>')
        lines.append('</div></div>')
        lines.append(f'<script>{js}</script>')

    import json as _json
    lines.append('<div class="footer">ENCN205 Applied Data Analysis for Civil and Natural Systems | University of Canterbury'
                 '<br>Week 6 Formative Quiz — not for submission | ungraded self-assessment</div>')
    lines.append('</body></html>')
    return '\n'.join(lines)


import json

student_html = make_html(student=True)
key_html     = make_html(student=False)

with open("Assessment/Formative_Quiz_Week6_Student.html", "w", encoding="utf-8") as f:
    f.write(student_html)
print("Saved: Assessment/Formative_Quiz_Week6_Student.html")

with open("Assessment/Formative_Quiz_Week6_Key.html", "w", encoding="utf-8") as f:
    f.write(key_html)
print("Saved: Assessment/Formative_Quiz_Week6_Key.html")

print(f"\nQuiz summary: {total} questions across {len(SECTIONS)} sections")
for sec in SECTIONS:
    qs = sec["questions"]
    diff_counts = {"Easy":0,"Moderate":0,"Hard":0}
    for q in qs: diff_counts[q["difficulty"]] += 1
    print(f"  {sec['title'][:55]}... ({len(qs)} Q | E:{diff_counts['Easy']} M:{diff_counts['Moderate']} H:{diff_counts['Hard']})")
