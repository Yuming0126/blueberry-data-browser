# Streamlit Code Guide

This note is for future editing. It explains how the Streamlit app is organized and where to look before changing behavior.

## Main Files

- `streamlit_app.py`: preferred Streamlit entry point in `BB_flavortest`.
- `streamlit_app_final_v2.py`: same app with the historical Final_v2 name.
- `scripts/r_gsheets_bridge.R`: optional bridge that lets Python reuse the R/Shiny `googlesheets4` login cache.
- `db/blueberry.db`: local SQLite cache for fast browsing.

## Data Flow

1. Google Sheets is the source of truth.
2. SQLite is a local read cache for the long-format phenotype table.
3. Helper sheets such as `Definitions`, `Synonyms`, `Category Definitions`, and `Trait Names` are read from Google when access is available.
4. If Google access fails, the app can still browse and visualize cached data.

## Main Script Sections

- Data Cleaning Helpers: normalizes column names, dates, blank rows, and trait names.
- Secrets And Google Authentication: handles Streamlit secrets, service account auth, Python OAuth, and the R `googlesheets4` bridge.
- Google Sheets Data Access: reads/writes sheets through the active auth backend.
- Trait Metadata And Vocabulary: loads definitions, category metadata, synonyms, trait configuration, and vocabulary lists.
- Data Reshaping, Filtering, And Visualization Prep: converts long data to wide format, filters records, prepares summaries, and builds Plotly figures.
- Input Validation And Admin Data Changes: validates quick input and bulk upload, standardizes trait names, and syncs categories.
- SQLite Local Cache: reads, writes, and repairs `db/blueberry.db`.
- Page Renderers: Streamlit UI for Home, View / Export, Input Data, Visualize Data, Top 10, and Admin.

## Important Design Choices

- The app does not need to copy the Shiny app exactly. Streamlit can use simpler flows when they are easier to maintain.
- The R auth bridge exists only to reuse an already-working local Shiny login. A future deployment should prefer normal Streamlit secrets or Python OAuth.
- Multi-trait visualization aggregates repeated numeric observations by pairing key and trait before plotting. This avoids the old Cartesian product behavior, which could create extremely large scatter matrix inputs.
- `Find & Replace` in `View / Export` is in-memory only unless a future edit explicitly adds persistence.

## Before Editing

- Run `python3 -m py_compile streamlit_app.py` after Python edits.
- If you touch the R bridge, run `Rscript -e "parse(file='scripts/r_gsheets_bridge.R')"`.
- Avoid testing write actions on the real Google Sheet unless you intend to add a real record.
