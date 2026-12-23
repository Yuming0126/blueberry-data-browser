# Streamlit Port of `Blueberry_Consolidated_Final_v2.R`

This file describes the new Python/Streamlit version of the blueberry browser.

## Main App File

- `streamlit_app_final_v2.py`
- `STREAMLIT_CODE_GUIDE.md` gives a human-readable map of the code sections and maintenance notes.

## What It Tries To Match From The R App

- Home
- View / Export
- Input Data
- Visualize Data
- Top 10 / Bottom 10
- Admin tools

## Data Model

- Source of truth: Google Sheets
- Local cache: SQLite `db/blueberry.db`
- Main worksheet: `Long_Format_Data`
- Helper sheets:
  - `Definitions`
  - `Synonyms`
  - `Category Definitions`
  - `Trait Names`

## Google Access

The app now tries Google authentication in this order:

1. Existing R `googlesheets4` cache, if enabled from the app
2. User OAuth token plus OAuth client file
3. Service account credentials
4. Local SQLite cache only, if Google access fails

### Existing R Login

This is the easiest local option when the Shiny app already works. The Streamlit app can call a small R bridge script and reuse the same `googlesheets4` cache that the R app uses.

Project-local control files:

- Enable flag:
  - `.auth/use_r_gargle`
- Selected R account:
  - `.auth/r_gargle_email`
- R bridge script:
  - `scripts/r_gsheets_bridge.R`

The app shows a `Use Existing R Login` button when it detects a compatible R cache. Clicking that button enables the bridge and reloads Google-backed data.

Optional environment overrides:

- `GOOGLE_AUTH_BACKEND=r_gargle`
- `R_GARGLE_CACHE_DIR`
- `R_GARGLE_EMAIL`

### User OAuth

This is the mode that most closely matches the R app, because it signs in as a real Google user instead of a service account.

Project-local OAuth files:

- OAuth client JSON:
  - `.auth/credentials.json`
- Saved user token:
  - `.auth/authorized_user.json`

Optional environment overrides:

- `GOOGLE_OAUTH_CLIENT_JSON`
- `GOOGLE_OAUTH_TOKEN_JSON`

If the client JSON exists but the token does not, the app shows a `Connect Google Account` button and will save the token after the first sign-in.

### Service Account

The Streamlit app looks for Google credentials in this order:

1. `st.secrets["gcp_service_account"]`
2. `GOOGLE_SERVICE_ACCOUNT_JSON` environment variable pointing to a JSON file
3. `GOOGLE_SERVICE_ACCOUNT_INFO` environment variable containing JSON text
4. Local fallback file:
   - `SHINY/cs590blueberrywebbrowser-9c43947e1413.json`

Admin login uses:

- `BBADMIN_USER`
- `BBADMIN_PASS`

It can now also read admin login from `.streamlit/secrets.toml` using either:

```toml
BBADMIN_USER = "admin"
BBADMIN_PASS = "change-me-now"
```

or:

```toml
[admin]
user = "admin"
pass = "change-me-now"
```

## Packages Needed

- `streamlit`
- `gspread`
- `google-auth`
- `google-auth-oauthlib`
- `pandas`
- `plotly`
- `openpyxl`

## Run Command

```bash
streamlit run streamlit_app_final_v2.py
```

## Important Notes

- The app is based on the current R file `Blueberry_Consolidated_Final_v2.R`.
- It keeps the same idea that Google Sheets is authoritative and SQLite is only a speed cache.
- It now supports user OAuth to better match the R app's sign-in behavior.
- Multi-trait scatter plots now aggregate repeated observations by pairing key before plotting, which keeps the app responsive on common traits.
- `Find & Replace` is still in-memory only, just like the R app.
- Multi-user local SQLite auto-sync is still not solved here; each local app instance has its own cache.

## Expected Next Improvements

- Add automatic cache refresh/version checking for multi-user local copies
- Add a richer editable table experience in View / Export
- Tighten parity for every small R admin workflow if needed
