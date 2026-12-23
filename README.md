# Blueberry Browser — Streamlit phenotype data app

A Python/Streamlit implementation I built for a blueberry breeding data app — to
store, browse, enter, validate, visualize, and export multi-source phenotype data.
It ports and extends an R/Shiny tool (the version the team ultimately adopted, which
I co-developed); this Streamlit app is my own implementation. AI coding assistants
(Claude Code / Codex) were used throughout development, with all generated code
reviewed and tested before use.

## What it does
- **Browse / export** long-format phenotype records with filtering and pivoting
- **Data entry** with validation and consistency checks
- **Visualize** traits (interactive Plotly charts), including multi-trait scatter
- **Top 10 / Bottom 10** trait rankings
- **Admin tools** (login-gated)

## Architecture (3 layers)
1. **Data access** — Google Sheets is the source of truth; a local **SQLite** cache
   keeps browsing fast. Multiple Google auth backends: user OAuth, service account,
   an R `googlesheets4` bridge, or local-cache-only fallback.
2. **Data shaping** — long-format records are cleaned, filtered, pivoted, validated,
   and summarized before reaching the UI.
3. **UI** — Streamlit pages for each workflow.

## Tech
Python · Streamlit · pandas · Plotly · gspread / google-auth · SQLite · openpyxl

## Run
```bash
pip install -r requirements.txt
streamlit run streamlit_app_final_v2.py
```
Copy `.streamlit/secrets.toml.example` to `.streamlit/secrets.toml` and fill in your
own admin credentials / Google auth. **Secrets are never committed** (see `.gitignore`).

## Notes & next improvements
See `STREAMLIT_CODE_GUIDE.md` for a map of the code. Planned improvements include
automatic cache refresh/version checking for multi-user copies, a richer editable
table in View/Export, and tighter admin-workflow parity.
