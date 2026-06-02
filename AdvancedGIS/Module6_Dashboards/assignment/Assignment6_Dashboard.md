# Assignment 6 --- Spatial Dashboard Deployment

**Course:** Advanced GIS (ENCN4XX/ENCN6XX), University of Canterbury  
**Module:** Module 6 --- Spatial Dashboards & Web Applications  
**Weight:** Part of overall course assessment (exact weighting TBD by course coordinator)  
**Due:** End of Week 14 (two weeks after module completion)  
**Submission:** Design document (PDF) + deployed Streamlit application URL + peer review forms, submitted via Learn  
**Mode:** Individual work  
**Live demo:** 5-minute presentation + 2-minute Q&A during Week 13/14 tutorial session

---

## Overview

This assignment is the culminating assessment for Module 6 and the course as a whole. You will design, build, deploy, and present a **spatial dashboard** as a Streamlit web application. The dashboard must integrate spatial data, interactive visualisations, and at least one dynamic or live data source into a coherent tool that supports spatial decision-making.

The assignment has four parts:

| Part | Weight | Deliverable |
|------|--------|-------------|
| A: Design Document | 20% | Wireframes, user stories, technical architecture |
| B: Working Application | 50% | Deployed Streamlit app accessible via URL |
| C: Live Demo | 20% | 5-minute presentation to class |
| D: Peer Review | 10% | Structured feedback on 2 other students' dashboards |

**Total marks: 100**

---

## Data

You may use any combination of data sources:

- **Live API data** from NZ providers:
  - [GeoNet Earthquake API](https://api.geonet.org.nz/) --- real-time seismic data
  - [LINZ Data Service](https://data.linz.govt.nz/) --- authoritative NZ spatial data
  - [Stats NZ Geographic Data](https://datafinder.stats.govt.nz/) --- census and statistical data
  - [Environment Canterbury Open Data](https://opendata.canterburymaps.govt.nz/) --- environmental monitoring
- **Synthetic data** generated in your application (entirely acceptable --- the assessment focuses on dashboard design and interactivity, not data access)
- Data from previous labs and assignments (Canterbury districts, earthquake catalogues, rasters, MCDA results)
- Any publicly available and appropriately licensed spatial dataset

**You must cite all data sources** in your application (e.g., in a sidebar "About" section or footer), including dataset name, provider, access date, and licence. If using synthetic data, clearly state this.

---

## Part A: Design Document (20 marks)

Submit a **design document** (2--4 pages, PDF) that plans your dashboard before you build it.

### Required Content

1. **Wireframe sketches** (hand-drawn or digital)
   - Show the layout of your dashboard: sidebar, main content area, map placement, chart placement
   - Annotate each element with its purpose
   - Include at least 2 alternative layouts and explain why you chose the final one

2. **User stories** (at least 4)
   - Follow the format: *"As a [role], I want to [action] so that [benefit]"*
   - Example: *"As an emergency manager, I want to filter earthquakes by magnitude so that I can focus on significant events"*
   - At least one user story must relate to spatial visualisation
   - At least one must relate to interactivity or filtering

3. **Data sources** (table)
   - For each dataset: name, provider, format (GeoJSON, CSV, API), how accessed (live API, downloaded file, synthetic), update frequency
   - If using a live API: document the endpoint URL, required headers, and rate limits

4. **Technical architecture**
   - Which APIs will you connect to?
   - What caching strategy will you use? (e.g., @st.cache_data with TTL)
   - How will you handle errors? (e.g., fallback to synthetic data)
   - What is your auto-refresh strategy (if applicable)?

### Marking Criteria (Part A)

| Criterion | Excellent (18--20) | Good (14--17) | Satisfactory (10--13) | Inadequate (0--9) |
|-----------|-------------------|---------------|----------------------|-------------------|
| Wireframes | Clear, detailed layouts with annotations; alternative designs compared | Adequate layouts with some annotation | Basic sketches without detail | No wireframes |
| User stories | 4+ specific, well-formed stories covering spatial + interactive aspects | 3--4 stories, mostly well-formed | Fewer than 3 stories or vaguely written | No user stories |
| Data documentation | Complete data inventory with access methods and rate limits documented | Most sources documented | Incomplete data documentation | No data documentation |
| Architecture | Caching, error handling, and refresh strategy clearly planned | Most architecture decisions documented | Vague technical plan | No architecture plan |

---

## Part B: Working Streamlit Application (50 marks)

Build and deploy a **Streamlit web application** that is accessible via a public URL (Streamlit Cloud, or equivalent platform).

### Requirements

1. **Deployed and accessible** via a public URL that the instructor can visit at any time during the marking period
2. **At least 2 spatial visualisation types** (e.g., choropleth map + point map, heatmap + scatter map, folium + plotly geographic chart)
3. **At least 1 interactive control that updates the map** (e.g., slider filters magnitude range, selectbox changes the displayed variable, date picker selects time window)
4. **At least 1 dynamic or live data source** (live API with polling, or synthetic data that changes each refresh, or user-uploaded data)
5. **Clear layout with sidebar navigation** (use st.sidebar for controls, st.columns for layout, st.tabs or multi-page for organisation)
6. **Error handling**: the app must not crash if a data source is temporarily unavailable; show a meaningful message and fallback data
7. **Code quality**: functions with docstrings, meaningful variable names, no unnecessary duplication, comments explaining non-obvious logic
8. **Performance**: the app should load within 10 seconds on a reasonable connection; use caching where appropriate

### Marking Criteria (Part B)

| Criterion | Excellent (9--10) | Good (7--8) | Satisfactory (5--6) | Inadequate (0--4) |
|-----------|-------------------|-------------|---------------------|-------------------|
| Deployment & reliability (10) | App loads reliably; no crashes; responsive to user interaction | Loads with minor delays; occasional issues | Loads but with errors or very slow | Does not load or crashes immediately |
| Spatial visualisation (10) | 2+ high-quality map types; appropriate colour schemes; clear legends; effective spatial communication | 2 map types with some quality issues | 1 map type or poor visualisation quality | No spatial visualisation |
| Interactivity (10) | Multiple interactive controls that meaningfully update spatial display; smooth user experience | 1--2 controls that update display | Controls present but do not affect display meaningfully | No interactivity |
| Data integration (10) | Live API or dynamic data source with caching, error handling, and status indicator | Dynamic data with some error handling | Static data only, or dynamic without error handling | No data integration |
| Code quality (10) | Well-structured code with functions, docstrings, caching, and clear documentation | Adequate code structure; some documentation | Working but poorly organised code | Code does not run or is incomprehensible |

---

## Part C: Live Demo (20 marks)

Present your dashboard to the class in a **5-minute live demonstration** followed by **2 minutes of Q&A**.

### Demo Structure

| Segment | Duration | Content |
|---------|----------|---------|
| Problem statement | ~1 min | What spatial problem does your dashboard address? Who is the intended user? |
| Live app demo | ~2.5 min | Show the dashboard working. Demonstrate key interactions: filter, explore, discover. |
| Key insights | ~1 min | What does the dashboard reveal? What spatial patterns or decisions does it support? |
| Limitations | ~0.5 min | Acknowledge one limitation and one future improvement. |
| Q&A | 2 min | Respond to questions from peers and the instructor. |

### Marking Criteria (Part C)

| Criterion | Excellent (18--20) | Good (14--17) | Satisfactory (10--13) | Inadequate (0--9) |
|-----------|-------------------|---------------|----------------------|-------------------|
| Problem framing | Clear, compelling problem statement with identified audience | Adequate problem statement | Vague problem framing | No problem statement |
| Demo execution | Smooth, well-rehearsed demo showing key features; app works live | Mostly smooth demo with minor issues | Demo shows app but lacks structure | App does not work or no demo given |
| Spatial insight | Demonstrates genuine spatial understanding; identifies patterns and implications | Some spatial insight communicated | Describes features but no spatial insight | No spatial interpretation |
| Q&A handling | Confident, knowledgeable responses demonstrating deep understanding | Adequate responses with some uncertainty | Responds but with limited understanding | Cannot explain own work |

---

## Part D: Peer Review (10 marks)

Complete structured peer review forms for **2 other students' dashboards** during the demo session.

### Review Format

For each dashboard you review, provide:

1. **Design quality** (1--4 rating + 2--3 sentence justification)
   - Is the layout clear and well-organised? Do the visual elements work together?

2. **Technical quality** (1--4 rating + 2--3 sentence justification)
   - Does the app work reliably? Is interactivity smooth? Is caching effective?

3. **Spatial visualisation** (1--4 rating + 2--3 sentence justification)
   - Are the maps effective? Are colour schemes appropriate? Do interactive controls enhance spatial understanding?

4. **Communication** (1--4 rating + 2--3 sentence justification)
   - Was the demo clear and well-structured? Did the presenter communicate spatial insights effectively?

5. **One specific strength** (2--3 sentences)
   - What was the best feature or aspect of this dashboard?

6. **One constructive suggestion** (2--3 sentences)
   - What specific improvement would make this dashboard better?

Rating scale: 1 = Inadequate, 2 = Satisfactory, 3 = Good, 4 = Excellent

### Marking Criteria (Part D)

| Criterion | Excellent (9--10) | Good (7--8) | Satisfactory (5--6) | Inadequate (0--4) |
|-----------|-------------------|-------------|---------------------|-------------------|
| Quality of feedback | Specific, constructive, actionable feedback demonstrating engagement with the work | Mostly specific feedback with some generic comments | Generic or superficial feedback | No feedback or unhelpful comments |

---

## Example Project Ideas

You may choose one of the following ideas or propose your own project. These are starting points --- adapt and extend them to match your interests and skills.

### Idea 1: Canterbury Earthquake Explorer

**Problem:** Citizens and emergency managers need a real-time view of seismic activity in Canterbury to understand current risk levels and historical patterns.

**Data sources:**
- GeoNet earthquake API (live, GeoJSON)
- Canterbury district boundaries (LINZ, static)
- Synthetic population data (for impact estimation)

**Key features:**
- Live earthquake feed with auto-refresh (every 60 seconds)
- Magnitude filtering slider (M2.0 to M7.0+)
- Depth visualisation (colour-coded circles, size = magnitude)
- Time-series chart: earthquake frequency over last 7/30/90 days
- Alert system: st.error for M5.0+, st.warning for M4.0+
- District summary: earthquake count and max magnitude per district

**Techniques from course:** L21-L23 (Streamlit, APIs, real-time), M1 (interactive maps), M3 (spatial analysis)

---

### Idea 2: District Sustainability Dashboard

**Problem:** Regional planners need a spatial tool to compare districts across sustainability metrics and identify areas requiring intervention.

**Data sources:**
- Synthetic district-level indicators (carbon emissions, vulnerability index, land cover)
- Canterbury district boundaries (LINZ or synthetic)
- MCDA results from Module 5 labs (or recreated)

**Key features:**
- Choropleth map of selected sustainability indicator (dropdown to switch)
- MCDA suitability overlay from Module 5
- Radar chart comparing selected districts across all indicators
- Sidebar: weight adjustment sliders for MCDA criteria (live recalculation)
- Scenario comparison: environment-first vs cost-first weight sets
- Summary statistics table with download button

**Techniques from course:** M5 (MCDA, vulnerability), M1 (choropleth mapping), L21-L22 (Streamlit, multi-page apps)

---

### Idea 3: Land Cover Change Monitor

**Problem:** Environmental scientists need to visualise and compare land cover change across Canterbury districts over time.

**Data sources:**
- Synthetic remote sensing results (NDVI, classification) mimicking Module 3 outputs
- Canterbury district boundaries
- Temporal data: synthetic 5-year time series of land cover proportions

**Key features:**
- Temporal slider: select year, map updates to show land cover for that year
- District comparison: side-by-side or overlay maps for two selected years
- Change detection summary: bar chart showing area of each land cover class over time
- Click-on-district: popup showing change statistics for that district
- Classification accuracy display (from Module 4 ML results)

**Techniques from course:** M3 (remote sensing, change detection), M4 (ML classification), L21-L22 (Streamlit dashboards)

---

## Oral Demonstration as Authenticity Check

The live demonstration (Part C) serves as the primary mechanism for verifying that you understand the code and design decisions in your submitted application. During Q&A, you should be able to:

- Explain how your caching strategy works and why you chose it
- Describe your error handling approach
- Modify a filter or threshold on the spot (if asked)
- Explain why you chose specific visualisation types
- Discuss limitations of your data or analysis

If you cannot explain your application during the demo, your Part B marks may be adjusted downward to reflect concerns about authentic authorship.

---

## AI Policy

The AI policy for this assignment is consistent with all modules in this course:

**Permitted uses:**
- Using AI tools (ChatGPT, GitHub Copilot, Claude, etc.) for code assistance, debugging, syntax help, and learning
- Using AI to help with layout design, colour scheme selection, or UX principles
- Using AI to improve the writing in your design document

**Requirements:**
- You must **understand** all code in your application. The live demo will verify this.
- You must **acknowledge** any AI assistance in your design document and in an "About" section of your app (e.g., "Code assistance from GitHub Copilot for Plotly chart formatting")
- You must be able to **modify** your application on request during the demo

**Not permitted:**
- Submitting an AI-generated application that you cannot explain or modify
- Having AI generate your entire design document without your own analytical engagement
- Using AI to generate peer review feedback without genuine engagement with others' work

The live demonstration is the primary mechanism for verifying authentic understanding. A polished application with a weak demo will raise concerns; a simpler application with a strong demo demonstrates genuine learning.

---

## Submission Requirements

Submit the following via Learn by the end of Week 14:

1. **Design document** (PDF) containing Part A content (wireframes, user stories, architecture)
2. **Application URL** (Streamlit Cloud link or equivalent) --- the app must be accessible during the marking period (at least 2 weeks after submission)
3. **Source code repository** (GitHub link) --- public or shared with the instructor
4. **Peer review forms** (2 completed forms, PDF or submitted via Learn)

**Technical requirements:**
- Application must load without errors when visiting the URL
- Include a `requirements.txt` file in your repository listing all dependencies
- Include a README.md in your repository with: project description, data sources, how to run locally, and deployed URL
- If using live APIs: include a fallback mechanism so the app works even when APIs are unavailable

---

## Academic Integrity

This is an individual assignment. While you may discuss approaches with classmates, all submitted code and writing must be your own work. Refer to the University of Canterbury Academic Integrity Policy for details.

Sharing your application code with other students, or submitting work that is substantially similar to another student's submission, constitutes academic misconduct.

The peer review component requires genuine engagement with other students' work. Submitting identical or near-identical reviews for both students you review is not acceptable.
