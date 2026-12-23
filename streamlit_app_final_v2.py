"""
Streamlit blueberry phenotype browser.

The app has three layers:

1. Data access: Google Sheets is the source of truth, while SQLite is a local
   read cache used to keep browsing fast.
2. Data shaping: long-format phenotype records are cleaned, filtered, pivoted,
   validated, and summarized before they reach the UI.
3. UI pages: Streamlit pages expose browsing/export, input, visualization,
   rankings, and admin tools.

Keep this file conservative: user-facing behavior should stay predictable, and
new logic should usually live in a small helper before it appears in a page
renderer.
"""

from __future__ import annotations

import io
import json
import os
import re
import sqlite3
import subprocess
import tempfile
import tomllib
from datetime import date, datetime
from pathlib import Path
from typing import Any

import gspread
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from google.oauth2.service_account import Credentials
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation


st.set_page_config(
    page_title="CS590 Blueberry Web Browser",
    page_icon="🫐",
    layout="wide",
)


APP_DIR = Path(__file__).resolve().parent
DB_DIR = APP_DIR / "db"
DB_FILE = DB_DIR / "blueberry.db"
DB_TABLE = "long_format_data"
LOCAL_SECRETS_FILE = APP_DIR / ".streamlit" / "secrets.toml"
AUTH_DIR = APP_DIR / ".auth"
OAUTH_CLIENT_FILE = AUTH_DIR / "credentials.json"
OAUTH_TOKEN_FILE = AUTH_DIR / "authorized_user.json"
R_GARGLE_MARKER_FILE = AUTH_DIR / "use_r_gargle"
R_GARGLE_EMAIL_FILE = AUTH_DIR / "r_gargle_email"
R_BRIDGE_SCRIPT = APP_DIR / "scripts" / "r_gsheets_bridge.R"
HOME_GSPREAD_DIR = Path.home() / ".config" / "gspread"
HOME_GSPREAD_CLIENT_FILE = HOME_GSPREAD_DIR / "credentials.json"
HOME_GSPREAD_TOKEN_FILE = HOME_GSPREAD_DIR / "authorized_user.json"
LEGACY_R_GARGLE_CACHE = (
    Path.home()
    / "Desktop"
    / "CS 590 DS applications in PB"
    / "CS590BlueberryWebBrowser"
    / "LATEST FILES"
    / ".secrets"
)

SHEET_ID = "1g96QUJSQfVElRN4Fbb9AwIccOVL5nopq8FqNx2la4U4"
LONG_SHEET = "Long_Format_Data"
DEFS_SHEET = "Definitions"
SYNONYMS_SHEET = "Synonyms"
CAT_DEFS_SHEET = "Category Definitions"
TRAIT_NAMES_SHEET = "Trait Names"
TRAIT_CONFIG_CATEGORY = "Trait_Config"

BRAND_BLUE = "#4a90d9"
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

LONG_FORMAT_COLS = [
    "Germplasm Name",
    "Cross ID",
    "Trial ID",
    "Plot",
    "Field",
    "Rep",
    "Row",
    "Column",
    "Set entry",
    "Date",
    "Person",
    "Source",
    "Trait Category",
    "Trait Name",
    "Trait Value",
    "Trait Unit",
]
LONG_FORMAT_COLS_R = [
    "Germplasm_Name",
    "Cross_ID",
    "Trial_ID",
    "Plot",
    "Field",
    "Rep",
    "Row",
    "Column",
    "Set_Entry",
    "Date",
    "Person",
    "Source",
    "Trait_Category",
    "Trait_Name",
    "Trait_Value",
    "Trait_Unit",
]
METADATA_COLS = [
    "Germplasm_Name",
    "Cross_ID",
    "Trial_ID",
    "Plot",
    "Field",
    "Rep",
    "Row",
    "Column",
    "Set_Entry",
    "Date",
    "Person",
    "Source",
]
NUMERIC_META_FIELDS = ["Plot", "Field", "Rep", "Row", "Column", "Set_Entry"]
PAIRING_KEY_COLS = ["Trial_ID", "Rep", "Row", "Column", "Set_Entry"]
NUMERIC_UNITS = {"g", "count", "rating", "percent", "percentage", "scale_1-9"}
MULTI_VALUE_TRAITS = {"Taste", "Hardness", "Consistency", "Aroma"}
AUTO_UPDATE_TRAITS = {
    "Taste": "Taste",
    "Consistency": "Consistency",
    "Size": "Size",
    "Color": "Color",
    "Firmness": "Hardness",
}


# -----------------------------------------------------------------------------
# Data Cleaning Helpers
# -----------------------------------------------------------------------------

def empty_long_df() -> pd.DataFrame:
    return pd.DataFrame(columns=LONG_FORMAT_COLS_R)


def safe_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and pd.isna(value):
        return ""
    if pd.isna(value):
        return ""
    return str(value).strip()


def normalize_col_names(df: pd.DataFrame) -> pd.DataFrame:
    strip = lambda x: re.sub(r"[^a-z0-9]", "", safe_text(x).lower())
    mapping = {strip(src): dest for src, dest in zip(LONG_FORMAT_COLS, LONG_FORMAT_COLS_R)}
    renamed = []
    for col in df.columns:
        key = strip(col)
        renamed.append(mapping.get(key, col))
    out = df.copy()
    out.columns = renamed
    return out


def restore_trait_names(df: pd.DataFrame) -> pd.DataFrame:
    if "Trait_Name" not in df.columns:
        return df
    out = df.copy()
    out["Trait_Name"] = (
        out["Trait_Name"]
        .astype(str)
        .replace({"<NA>": "", "nan": "", "None": ""})
        .map(
            lambda x: re.sub(r"^X\.\.", "% ", x)
            if re.match(r"^X\.\.", x)
            else re.sub(r"^X\.", "%", x)
            if re.match(r"^X\.", x)
            else x
        )
    )
    return out


def parse_any_date(value: Any) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    text = safe_text(value)
    if not text:
        return ""
    if re.fullmatch(r"\d+(\.\d+)?", text):
        try:
            dt = pd.to_datetime(float(text), unit="D", origin="1899-12-30", utc=True)
            return dt.strftime("%Y-%m-%d %H:%M:%S")
        except Exception:
            pass
    dt = pd.to_datetime(text, errors="coerce", utc=True)
    if pd.isna(dt):
        return text
    return dt.strftime("%Y-%m-%d %H:%M:%S")


def standardize_date_column(df: pd.DataFrame) -> pd.DataFrame:
    if "Date" not in df.columns:
        return df
    out = df.copy()
    out["Date"] = out["Date"].map(parse_any_date)
    return out


def remove_blank_rows(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df
    mask = df.apply(lambda row: any(safe_text(v) for v in row), axis=1)
    return df.loc[mask].reset_index(drop=True)


def remove_empty_columns(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df
    keep = [col for col in df.columns if df[col].map(safe_text).astype(bool).any()]
    return df[keep].copy() if keep else df.iloc[:, :0].copy()


def to_sheet_rows(df: pd.DataFrame) -> list[list[str]]:
    safe_df = df.copy()
    safe_df = safe_df.fillna("")
    safe_df = safe_df.astype(str)
    return [safe_df.columns.tolist()] + safe_df.values.tolist()


def clear_data_caches() -> None:
    st.cache_data.clear()


def find_col(columns: list[str], patterns: list[str]) -> str | None:
    for pattern in patterns:
        for col in columns:
            if re.search(pattern, col, flags=re.IGNORECASE):
                return col
    return None


def strip_key(text: str) -> str:
    return re.sub(r"[^a-z0-9]", "", safe_text(text).lower())


def empty_category_definitions() -> pd.DataFrame:
    return pd.DataFrame(
        columns=[
            "Trait_Name",
            "Trait_Category",
            "Trait_Unit",
            "Category_Definition",
            "Trait_Metadata",
            "Short_Name",
            "Trait_Description",
            "Vocab_Col",
        ]
    )


def current_db_age_string() -> str:
    if not DB_FILE.exists():
        return "No database"
    age = (datetime.now() - datetime.fromtimestamp(DB_FILE.stat().st_mtime)).total_seconds()
    if age < 60:
        return f"{round(age)} seconds ago"
    if age < 3600:
        return f"{round(age / 60)} minutes ago"
    return f"{round(age / 3600, 1)} hours ago"


# -----------------------------------------------------------------------------
# Secrets And Google Authentication
# -----------------------------------------------------------------------------

def local_secrets() -> dict[str, Any]:
    if not LOCAL_SECRETS_FILE.exists():
        return {}
    try:
        return tomllib.loads(LOCAL_SECRETS_FILE.read_text())
    except Exception:
        return {}


def streamlit_secrets_available() -> bool:
    candidates = [
        Path.home() / ".streamlit" / "secrets.toml",
        Path.cwd() / ".streamlit" / "secrets.toml",
    ]
    return any(path.exists() for path in candidates)


def streamlit_secret_or_local(key: str, default: Any = "") -> Any:
    local_value = local_secrets().get(key, default)
    if local_value not in (None, "", {}):
        return local_value
    if not streamlit_secrets_available():
        return default
    try:
        value = st.secrets.get(key, default)
        if value not in (None, "", {}):
            return value
    except Exception:
        pass
    return default


def oauth_client_path(existing_only: bool = False) -> Path | None:
    env_path = os.getenv("GOOGLE_OAUTH_CLIENT_JSON", "").strip()
    candidates = [Path(env_path).expanduser()] if env_path else []
    candidates.extend([OAUTH_CLIENT_FILE, APP_DIR / "credentials.json", HOME_GSPREAD_CLIENT_FILE])
    if existing_only:
        return next((path for path in candidates if path.exists()), None)
    return candidates[0] if candidates else OAUTH_CLIENT_FILE


def oauth_token_path() -> Path:
    env_path = os.getenv("GOOGLE_OAUTH_TOKEN_JSON", "").strip()
    return Path(env_path).expanduser() if env_path else OAUTH_TOKEN_FILE


def oauth_status() -> dict[str, Any]:
    client_existing = oauth_client_path(existing_only=True)
    token_path = oauth_token_path()
    return {
        "client_path": client_existing or oauth_client_path(existing_only=False),
        "client_exists": client_existing is not None,
        "token_path": token_path,
        "token_exists": token_path.exists(),
        "home_client_exists": HOME_GSPREAD_CLIENT_FILE.exists(),
        "home_token_exists": HOME_GSPREAD_TOKEN_FILE.exists(),
    }


def r_gargle_cache_path(existing_only: bool = False) -> Path | None:
    secret_auth = streamlit_secret_or_local("google_auth", {})
    configured = ""
    if isinstance(secret_auth, dict):
        configured = safe_text(secret_auth.get("r_gargle_cache_dir", ""))
    configured = os.getenv("R_GARGLE_CACHE_DIR", configured).strip()
    candidates = [Path(configured).expanduser()] if configured else []
    candidates.extend([APP_DIR / ".secrets", LEGACY_R_GARGLE_CACHE])
    if existing_only:
        return next((path for path in candidates if path.exists() and path.is_dir()), None)
    return candidates[0] if candidates else APP_DIR / ".secrets"


def r_gargle_email_options() -> list[str]:
    cache_dir = r_gargle_cache_path(existing_only=True)
    if cache_dir is None:
        return []
    emails: list[str] = []
    for path in cache_dir.iterdir():
        if not path.is_file() or path.name.startswith("._"):
            continue
        match = re.search(r"_([^_@\s]+@[^_@\s]+)$", path.name)
        if match:
            emails.append(match.group(1))
    return sorted(set(emails))


def r_gargle_backend_requested() -> bool:
    secret_auth = streamlit_secret_or_local("google_auth", {})
    backend = ""
    if isinstance(secret_auth, dict):
        backend = safe_text(secret_auth.get("backend", ""))
    backend = os.getenv("GOOGLE_AUTH_BACKEND", backend).strip().lower()
    return backend in {"r", "r_gargle", "r-gargle"} or R_GARGLE_MARKER_FILE.exists()


def r_gargle_email() -> str:
    secret_auth = streamlit_secret_or_local("google_auth", {})
    configured = ""
    if isinstance(secret_auth, dict):
        configured = safe_text(secret_auth.get("r_gargle_email", ""))
    configured = os.getenv("R_GARGLE_EMAIL", configured).strip()
    if configured:
        return configured
    if R_GARGLE_EMAIL_FILE.exists():
        return safe_text(R_GARGLE_EMAIL_FILE.read_text())
    return "TRUE"


def r_gargle_available() -> bool:
    return R_BRIDGE_SCRIPT.exists() and r_gargle_cache_path(existing_only=True) is not None


def use_r_gargle_backend() -> bool:
    return r_gargle_backend_requested() and r_gargle_available()


def enable_r_gargle_backend(email: str) -> None:
    AUTH_DIR.mkdir(parents=True, exist_ok=True)
    R_GARGLE_MARKER_FILE.write_text("1\n")
    if safe_text(email):
        R_GARGLE_EMAIL_FILE.write_text(f"{safe_text(email)}\n")
    get_spreadsheet.clear()
    clear_data_caches()


def disable_r_gargle_backend() -> None:
    for path in [R_GARGLE_MARKER_FILE, R_GARGLE_EMAIL_FILE]:
        if path.exists():
            path.unlink()
    get_spreadsheet.clear()
    clear_data_caches()


def r_bridge_run(operation: str, sheet_name: str, payload: Any | None = None) -> Any:
    """Run the small R bridge that reuses the Shiny app's googlesheets4 token.

    This is intentionally isolated from the rest of the Python data layer. If a
    future deployment uses pure Python OAuth or a service account, the rest of
    the app can keep calling `read_sheet_values()`, `write_frame_to_sheet()`,
    and `append_long_rows_to_sheet()` without caring which auth backend won.
    """
    cache_dir = r_gargle_cache_path(existing_only=True)
    if cache_dir is None:
        raise RuntimeError("No R gargle OAuth cache folder was found.")
    if not R_BRIDGE_SCRIPT.exists():
        raise RuntimeError(f"R bridge script is missing: {R_BRIDGE_SCRIPT}")

    payload_path = ""
    with tempfile.NamedTemporaryFile("w", suffix=".json", delete=False) as tmp:
        payload_path = tmp.name
        if payload is not None:
            json.dump(payload, tmp)
    try:
        cmd = [
            "Rscript",
            str(R_BRIDGE_SCRIPT),
            operation,
            SHEET_ID,
            sheet_name,
            str(cache_dir),
            r_gargle_email(),
            payload_path,
        ]
        result = subprocess.run(cmd, check=True, capture_output=True, text=True)
        text = result.stdout.strip()
        return json.loads(text) if text else None
    except subprocess.CalledProcessError as exc:
        message = exc.stderr.strip() or exc.stdout.strip() or str(exc)
        raise RuntimeError(message) from exc
    finally:
        if payload_path:
            Path(payload_path).unlink(missing_ok=True)


def read_sheet_values(sheet_name: str) -> list[list[str]]:
    """Read raw worksheet values through the active Google auth backend."""
    if use_r_gargle_backend():
        values = r_bridge_run("read_values", sheet_name)
        return values or []
    return get_worksheet(sheet_name).get_all_values()


def r_bridge_write_frame(sheet_name: str, df: pd.DataFrame) -> None:
    safe_df = df.fillna("").astype(str)
    r_bridge_run(
        "write_frame",
        sheet_name,
        {"columns": safe_df.columns.tolist(), "rows": safe_df.values.tolist()},
    )
    clear_data_caches()


def r_bridge_append_rows(sheet_name: str, df: pd.DataFrame) -> None:
    safe_df = df.fillna("").astype(str)
    r_bridge_run(
        "append_rows",
        sheet_name,
        {"columns": safe_df.columns.tolist(), "rows": safe_df.values.tolist()},
    )
    clear_data_caches()


def explain_google_access_error(exc: Exception) -> str:
    text = safe_text(exc)
    lower = text.lower()
    if isinstance(exc, PermissionError) or "permission" in lower or "[403]" in lower:
        return (
            "Google authentication succeeded, but the spreadsheet is not shared with the "
            "credentials currently used by this Python app."
        )
    if "credentials" in lower or "secret" in lower or "oauth" in lower:
        return text
    return text or exc.__class__.__name__


def check_credentials(username: str, password: str) -> bool:
    env_user = os.getenv("BBADMIN_USER", "").strip()
    env_pass = os.getenv("BBADMIN_PASS", "").strip()
    secret_user = safe_text(streamlit_secret_or_local("BBADMIN_USER", ""))
    secret_pass = safe_text(streamlit_secret_or_local("BBADMIN_PASS", ""))
    admin_block = streamlit_secret_or_local("admin", {})
    if not secret_user and isinstance(admin_block, dict):
        secret_user = safe_text(admin_block.get("user", ""))
    if not secret_pass and isinstance(admin_block, dict):
        secret_pass = safe_text(admin_block.get("pass", ""))

    admin_user = env_user or secret_user
    admin_pass = env_pass or secret_pass
    return bool(admin_user and admin_pass and username.strip() == admin_user and password == admin_pass)


def ensure_session_defaults() -> None:
    defaults = {
        "admin_authed": False,
        "edited_view_df": None,
        "pending_quick_rows": None,
        "quick_input_message": None,
        "bulk_override": False,
        "trait_name_scan_hits": None,
        "sheet_access_ok": True,
        "sheet_access_error": "",
    }
    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value


def service_account_info() -> dict[str, Any]:
    secrets_info = streamlit_secret_or_local("gcp_service_account", {})
    if isinstance(secrets_info, dict) and secrets_info:
        return dict(secrets_info)

    json_env_path = os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()
    if json_env_path and Path(json_env_path).exists():
        return json.loads(Path(json_env_path).read_text())

    json_env_blob = os.getenv("GOOGLE_SERVICE_ACCOUNT_INFO", "").strip()
    if json_env_blob:
        return json.loads(json_env_blob)

    candidates = [
        APP_DIR / "SHINY" / "cs590blueberrywebbrowser-9c43947e1413.json",
        APP_DIR / "cs590blueberrywebbrowser-9c43947e1413.json",
    ]
    for path in candidates:
        if path.exists():
            return json.loads(path.read_text())

    raise RuntimeError(
        "No Google service account credentials found. "
        "Use Streamlit secrets, GOOGLE_SERVICE_ACCOUNT_JSON, GOOGLE_SERVICE_ACCOUNT_INFO, "
        "or place the JSON key in the project folder."
    )


def oauth_client() -> gspread.Client:
    client_path = oauth_client_path(existing_only=True)
    if client_path is None:
        raise RuntimeError(
            "No Google OAuth client file found. Save a Desktop app client JSON to "
            f"`{oauth_client_path(existing_only=False)}`."
        )
    token_path = oauth_token_path()
    token_path.parent.mkdir(parents=True, exist_ok=True)
    return gspread.oauth(
        scopes=SCOPES,
        credentials_filename=str(client_path),
        authorized_user_filename=str(token_path),
    )


def start_google_oauth_signin() -> str:
    client = oauth_client()
    client.open_by_key(SHEET_ID)
    get_spreadsheet.clear()
    clear_data_caches()
    return str(oauth_token_path())


@st.cache_resource(show_spinner=False)
def get_spreadsheet() -> gspread.Spreadsheet:
    oauth_info = oauth_status()
    if oauth_info["client_exists"] and oauth_info["token_exists"]:
        client = oauth_client()
    else:
        info = service_account_info()
        creds = Credentials.from_service_account_info(info, scopes=SCOPES)
        client = gspread.authorize(creds)
    return client.open_by_key(SHEET_ID)


def get_worksheet(sheet_name: str) -> gspread.Worksheet:
    return get_spreadsheet().worksheet(sheet_name)


# -----------------------------------------------------------------------------
# Google Sheets Data Access
# -----------------------------------------------------------------------------

@st.cache_data(ttl=300, show_spinner=False)
def read_sheet_frame(sheet_name: str) -> pd.DataFrame:
    values = read_sheet_values(sheet_name)
    if not values:
        return pd.DataFrame()
    headers = [safe_text(h) for h in values[0]]
    rows = values[1:]
    width = len(headers)
    padded = [(row + [""] * width)[:width] for row in rows]
    return pd.DataFrame(padded, columns=headers)


def long_sheet_header_info() -> tuple[int, list[str]]:
    values = read_sheet_values(LONG_SHEET)
    if not values:
        raise RuntimeError("Long_Format_Data is empty.")
    expected = {"Germplasm Name", "Germplasm_Name", "Trait Name", "Trait_Name", "Trait Value", "Trait_Value"}
    for idx, row in enumerate(values[:3]):
        if len(expected.intersection({safe_text(v) for v in row})) >= 2:
            return idx + 1, [safe_text(v) for v in row]
    return 1, [safe_text(v) for v in values[0]]


@st.cache_data(ttl=300, show_spinner=False)
def load_long_data_from_sheet() -> pd.DataFrame:
    values = read_sheet_values(LONG_SHEET)
    if not values:
        return empty_long_df()
    header_idx = 0
    headers: list[str] | None = None
    expected = {"Germplasm Name", "Germplasm_Name", "Trait Name", "Trait_Name", "Trait Value", "Trait_Value"}
    for idx, row in enumerate(values[:3]):
        if len(expected.intersection({safe_text(v) for v in row})) >= 2:
            header_idx = idx
            headers = [safe_text(v) for v in row]
            break
    if headers is None:
        headers = [safe_text(v) for v in values[0]]
    width = len(headers)
    rows = [(row + [""] * width)[:width] for row in values[header_idx + 1 :]]
    df = pd.DataFrame(rows, columns=headers)
    df = remove_blank_rows(df)
    df = normalize_col_names(df)
    df = restore_trait_names(df)
    df = standardize_date_column(df)
    if "Germplasm_Name" in df.columns:
        df = df.loc[~df["Germplasm_Name"].isin(["Germplasm_Name", "Germplasm Name"])].copy()
    for col in LONG_FORMAT_COLS_R:
        if col not in df.columns:
            df[col] = ""
    df = df[LONG_FORMAT_COLS_R].reset_index(drop=True)
    return df


def write_frame_to_sheet(sheet_name: str, df: pd.DataFrame) -> None:
    if use_r_gargle_backend():
        r_bridge_write_frame(sheet_name, df)
        return
    worksheet = get_worksheet(sheet_name)
    worksheet.clear()
    worksheet.update("A1", to_sheet_rows(df), value_input_option="USER_ENTERED")
    clear_data_caches()


def append_long_rows_to_sheet(rows_df: pd.DataFrame) -> None:
    if rows_df.empty:
        return
    _, headers = long_sheet_header_info()
    aligned = rows_df.copy()
    for col in headers:
        if col not in aligned.columns:
            aligned[col] = ""
    aligned = aligned[headers].fillna("").astype(str)
    if use_r_gargle_backend():
        r_bridge_append_rows(LONG_SHEET, aligned)
        return
    get_worksheet(LONG_SHEET).append_rows(aligned.values.tolist(), value_input_option="USER_ENTERED")
    clear_data_caches()


# -----------------------------------------------------------------------------
# Trait Metadata And Vocabulary
# -----------------------------------------------------------------------------

def load_definitions() -> dict[str, list[str]]:
    raw = read_sheet_frame(DEFS_SHEET)
    if raw.empty:
        return {}

    def make_key(header: str) -> str:
        key = re.sub(r"(?i)\s+(words|traits|options|values|list|descriptors)$", "", safe_text(header))
        return re.sub(r"\s+", "_", key).strip("_")

    defs: dict[str, list[str]] = {}
    for col in raw.columns:
        values = sorted({safe_text(v) for v in raw[col] if safe_text(v)})
        if not values:
            continue
        key = make_key(col)
        if key:
            defs[key] = values

    if "Hardness" in defs and "Firmness" not in defs:
        defs["Firmness"] = defs["Hardness"]
    if "Bush" in defs and "Bush_Description" not in defs:
        defs["Bush_Description"] = defs["Bush"]
    if "Flavor" in defs and "Taste" not in defs:
        defs["Taste"] = defs["Flavor"]
    return defs


def load_definition_options(column_keyword: str) -> list[str]:
    raw = read_sheet_frame(DEFS_SHEET)
    if raw.empty:
        return []
    hit = next((col for col in raw.columns if re.search(column_keyword, col, flags=re.IGNORECASE)), None)
    if not hit:
        return []
    return sorted({safe_text(v) for v in raw[hit] if safe_text(v)})


def add_definition_option(column_keyword: str, new_value: str) -> bool:
    value = safe_text(new_value)
    if not value:
        return False
    raw = read_sheet_frame(DEFS_SHEET)
    if raw.empty:
        return False
    hit = next((col for col in raw.columns if re.search(column_keyword, col, flags=re.IGNORECASE)), None)
    if not hit:
        return False
    existing = {safe_text(v).lower() for v in raw[hit] if safe_text(v)}
    if value.lower() in existing:
        return True
    append_idx = raw[hit].map(safe_text).ne("").sum()
    if append_idx >= len(raw):
        raw.loc[len(raw)] = {col: "" for col in raw.columns}
    raw.loc[append_idx, hit] = value
    write_frame_to_sheet(DEFS_SHEET, raw)
    return True


def add_vocab_column_to_definitions(column_name: str, vocab_words: list[str]) -> bool:
    words = [safe_text(w) for w in vocab_words if safe_text(w)]
    if not column_name or not words:
        return False
    raw = read_sheet_frame(DEFS_SHEET)
    if raw.empty:
        raw = pd.DataFrame({column_name: words})
    else:
        if column_name not in raw.columns:
            raw[column_name] = ""
        existing = [safe_text(v) for v in raw[column_name] if safe_text(v)]
        merged = []
        seen: set[str] = set()
        for value in existing + words:
            key = value.lower()
            if value and key not in seen:
                seen.add(key)
                merged.append(value)
        if len(raw) < len(merged):
            for _ in range(len(merged) - len(raw)):
                raw.loc[len(raw)] = {col: "" for col in raw.columns}
        raw[column_name] = (merged + [""] * len(raw))[: len(raw)]
    write_frame_to_sheet(DEFS_SHEET, raw)
    return True


def process_new_options(trait_name: str, trait_value: str) -> None:
    if trait_name not in AUTO_UPDATE_TRAITS:
        return
    values = [safe_text(v) for v in safe_text(trait_value).split(",") if safe_text(v)]
    if not values:
        return
    existing = {v.lower() for v in load_definition_options(AUTO_UPDATE_TRAITS[trait_name])}
    for value in values:
        if value.lower() not in existing:
            add_definition_option(AUTO_UPDATE_TRAITS[trait_name], value)
            existing.add(value.lower())


def load_category_definitions() -> pd.DataFrame:
    empty = empty_category_definitions()
    raw = read_sheet_frame(CAT_DEFS_SHEET)
    if raw.empty:
        return empty
    cols = list(raw.columns)
    name_col = find_col(cols, [r"^trait.?name$", r"trait.?name", r"^name$"])
    cat_col = find_col(cols, [r"^trait.?category$", r"^category$", r"trait.?cat"])
    unit_col = find_col(cols, [r"^trait.?unit$", r"^unit$"])
    catdef_col = find_col(cols, [r"category.?definition", r"cat.?def", r"definition"])
    meta_col = find_col(cols, [r"^metadata$", r"meta.?data"])
    short_col = find_col(cols, [r"short.?name", r"^short$", r"abbreviation"])
    desc_col = find_col(cols, [r"trait.?description", r"trait.?desc", r"^description$"])
    totalcat_col = find_col(cols, [r"total.?categor", r"^total.?cat"])
    vocab_col = find_col(cols, [r"vocab", r"definition.?column"])

    if not (name_col and cat_col and unit_col):
        return empty

    df = pd.DataFrame(
        {
            "Trait_Name": raw[name_col].map(safe_text),
            "Trait_Category": raw[cat_col].map(safe_text),
            "Trait_Unit": raw[unit_col].map(safe_text),
            "Category_Definition": raw[catdef_col].map(safe_text) if catdef_col else "",
            "Trait_Metadata": raw[meta_col].map(safe_text) if meta_col else "",
            "Short_Name": raw[short_col].map(safe_text) if short_col else "",
            "Trait_Description": raw[desc_col].map(safe_text) if desc_col else "",
            "Vocab_Col": raw[vocab_col].map(safe_text) if vocab_col else "",
        }
    )

    if catdef_col:
        lookup_source = raw[totalcat_col].map(safe_text) if totalcat_col else raw[cat_col].map(safe_text)
        lookup = pd.DataFrame(
            {
                "Trait_Category": lookup_source,
                "Category_Definition": raw[catdef_col].map(safe_text),
            }
        )
        lookup = lookup[(lookup["Trait_Category"] != "") & (lookup["Category_Definition"] != "")]
        lookup = lookup.drop_duplicates(subset=["Trait_Category"])
        df = df.drop(columns=["Category_Definition"]).merge(lookup, on="Trait_Category", how="left")

    df = df[
        (df["Trait_Name"] != "")
        & (df["Trait_Category"] != "")
        & (~df["Trait_Name"].isin(LONG_FORMAT_COLS + LONG_FORMAT_COLS_R))
    ].reset_index(drop=True)
    return df


def fallback_category_definitions(data_df: pd.DataFrame) -> pd.DataFrame:
    empty = empty_category_definitions()
    if data_df.empty:
        return empty
    needed = [col for col in ["Trait_Name", "Trait_Category", "Trait_Unit"] if col in data_df.columns]
    if len(needed) < 3:
        return empty
    base = (
        data_df.loc[data_df["Trait_Category"] != TRAIT_CONFIG_CATEGORY, needed]
        .fillna("")
        .astype(str)
        .rename(columns={"Trait_Name": "Trait_Name", "Trait_Category": "Trait_Category", "Trait_Unit": "Trait_Unit"})
    )
    base = base[(base["Trait_Name"].str.strip() != "") & (base["Trait_Category"].str.strip() != "")]
    base = base.drop_duplicates(subset=["Trait_Name"]).reset_index(drop=True)
    for col in ["Category_Definition", "Trait_Metadata", "Short_Name", "Trait_Description", "Vocab_Col"]:
        base[col] = ""
    return base[empty.columns]


def load_synonyms() -> pd.DataFrame:
    raw = read_sheet_frame(SYNONYMS_SHEET)
    if raw.empty:
        return pd.DataFrame(columns=["Cross_ID", "Individual_ID", "NC_State_ID", "Cultivar_Name"])
    return raw.fillna("")


def expand_synonyms(names: list[str], synonyms_df: pd.DataFrame) -> list[str]:
    if synonyms_df.empty:
        return names
    search_cols = [col for col in ["Cross_ID", "Individual_ID", "NC_State_ID", "Cultivar_Name"] if col in synonyms_df.columns]
    if not search_cols:
        return names
    expanded = list(names)
    lowered = {n.lower() for n in names if safe_text(n)}
    for _, row in synonyms_df.iterrows():
        row_values = [safe_text(row.get(col, "")) for col in search_cols]
        row_lower = {v.lower() for v in row_values if v}
        if lowered.intersection(row_lower):
            for value in row_values:
                if value and value not in expanded:
                    expanded.append(value)
    return expanded


def get_vocab_for_trait(trait_name: str, cat_defs_df: pd.DataFrame, defs: dict[str, list[str]]) -> list[str]:
    rows = cat_defs_df[cat_defs_df["Trait_Name"] == trait_name] if not cat_defs_df.empty else pd.DataFrame()
    if not rows.empty and "Vocab_Col" in rows.columns:
        vocab_col = safe_text(rows.iloc[0].get("Vocab_Col", ""))
        if vocab_col:
            hit = next((key for key in defs if re.search(vocab_col, key, flags=re.IGNORECASE)), None)
            if hit and defs.get(hit):
                return defs[hit]
            exact = next((key for key in defs if strip_key(key) == strip_key(vocab_col)), None)
            if exact and defs.get(exact):
                return defs[exact]
    if trait_name in defs and defs.get(trait_name):
        return defs[trait_name]
    legacy = {
        "Taste": "Taste",
        "Color": "Color",
        "Consistency": "Consistency",
        "Firmness": "Firmness",
        "Hardness": "Hardness",
        "Size": "Size",
        "Bush_Description": "Bush_Description",
    }
    key = legacy.get(trait_name)
    if key and defs.get(key):
        return defs[key]
    parts = re.split(r"[_ ]+", trait_name)
    for size in range(len(parts), 0, -1):
        prefix = "_".join(parts[:size])
        exact = next((name for name in defs if strip_key(name) == strip_key(prefix)), None)
        if exact and defs.get(exact):
            return defs[exact]
        fuzzy = next((name for name in defs if re.search(rf"^{re.escape(prefix).replace('_', '[_ ]')}", name, flags=re.IGNORECASE)), None)
        if fuzzy and defs.get(fuzzy):
            return defs[fuzzy]
    return []


def get_all_vocabs(cat_defs_df: pd.DataFrame, defs: dict[str, list[str]]) -> dict[str, list[str]]:
    result: dict[str, list[str]] = {}
    if not cat_defs_df.empty:
        for trait_name in cat_defs_df["Trait_Name"].dropna().astype(str).tolist():
            vocab = get_vocab_for_trait(trait_name, cat_defs_df, defs)
            if vocab:
                result[trait_name] = vocab
    for key, values in defs.items():
        display = key.replace("_", " ").title()
        if display not in result and values:
            result[display] = values
    return result


def load_trait_config(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty or "Trait_Category" not in df.columns:
        return pd.DataFrame(columns=["Trait_Name", "Input_Type", "Trait_Unit", "Trait_Category", "Min", "Max", "Vocab_Col"])
    tc = df[df["Trait_Category"] == TRAIT_CONFIG_CATEGORY].copy()
    if tc.empty:
        return pd.DataFrame(columns=["Trait_Name", "Input_Type", "Trait_Unit", "Trait_Category", "Min", "Max", "Vocab_Col"])
    return pd.DataFrame(
        {
            "Trait_Name": tc["Trait_Name"].map(safe_text),
            "Input_Type": tc["Trait_Value"].map(safe_text),
            "Trait_Unit": tc["Trait_Unit"].map(safe_text),
            "Trait_Category": tc["Source"].map(safe_text),
            "Min": tc["Plot"].map(safe_text),
            "Max": tc["Field"].map(safe_text),
            "Vocab_Col": tc["Rep"].map(safe_text),
        }
    ).reset_index(drop=True)


def get_full_trait_lookup(cat_defs_df: pd.DataFrame, trait_config_df: pd.DataFrame) -> pd.DataFrame:
    base = cat_defs_df.copy()
    if trait_config_df.empty:
        return base
    dyn = pd.DataFrame(
        {
            "Trait_Name": trait_config_df["Trait_Name"].map(safe_text),
            "Trait_Category": trait_config_df["Trait_Category"].map(safe_text),
            "Trait_Unit": trait_config_df["Trait_Unit"].replace("", "text"),
            "Category_Definition": "",
            "Trait_Metadata": "",
            "Short_Name": "",
            "Trait_Description": "",
            "Vocab_Col": trait_config_df["Vocab_Col"].map(safe_text),
        }
    )
    if base.empty:
        return dyn
    missing = dyn[~dyn["Trait_Name"].isin(base["Trait_Name"])]
    return pd.concat([base, missing], ignore_index=True)


def get_numeric_traits(full_lookup: pd.DataFrame) -> list[str]:
    if full_lookup.empty:
        return []
    return sorted(full_lookup.loc[full_lookup["Trait_Unit"].str.lower().isin(NUMERIC_UNITS), "Trait_Name"].dropna().astype(str).unique().tolist())


def get_unit_threshold(unit: str) -> dict[str, float] | None:
    key = safe_text(unit).lower()
    return {
        "g": {"min": 0, "max": 10000},
        "count": {"min": 0, "max": 10000},
        "rating": {"min": 1, "max": 9},
        "percent": {"min": 0, "max": 100},
        "percentage": {"min": 0, "max": 100},
        "scale_1-9": {"min": 1, "max": 9},
    }.get(key)


def input_vals_to_long(germplasm: str, meta: dict[str, Any], input_vals: dict[str, Any], trait_lookup: pd.DataFrame) -> pd.DataFrame:
    rows: list[dict[str, Any]] = []
    for trait_name, value in input_vals.items():
        if value is None or safe_text(value) == "":
            continue
        match = trait_lookup[trait_lookup["Trait_Name"] == trait_name]
        if match.empty:
            continue
        rows.append(
            {
                "Germplasm_Name": safe_text(germplasm),
                "Cross_ID": safe_text(meta.get("Cross_ID", "")),
                "Trial_ID": safe_text(meta.get("Trial_ID", "")),
                "Plot": safe_text(meta.get("Plot", "")),
                "Field": safe_text(meta.get("Field", "")),
                "Rep": safe_text(meta.get("Rep", "")),
                "Row": safe_text(meta.get("Row", "")),
                "Column": safe_text(meta.get("Column", "")),
                "Set_Entry": safe_text(meta.get("Set_Entry", "")),
                "Date": safe_text(meta.get("Date", "")),
                "Person": safe_text(meta.get("Person", "")),
                "Source": safe_text(meta.get("Source", "")),
                "Trait_Category": safe_text(match.iloc[0].get("Trait_Category", "")),
                "Trait_Name": trait_name,
                "Trait_Value": safe_text(value),
                "Trait_Unit": safe_text(match.iloc[0].get("Trait_Unit", "")),
            }
        )
    return pd.DataFrame(rows, columns=LONG_FORMAT_COLS_R)


# -----------------------------------------------------------------------------
# Data Reshaping, Filtering, And Visualization Prep
# -----------------------------------------------------------------------------

def explode_multi_value_traits(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df
    rows: list[dict[str, Any]] = []
    for _, row in df.iterrows():
        trait_name = safe_text(row.get("Trait_Name", ""))
        value = safe_text(row.get("Trait_Value", ""))
        if trait_name in MULTI_VALUE_TRAITS and value:
            pieces = [safe_text(v) for v in value.split(",") if safe_text(v)]
            if len(pieces) > 1:
                for piece in pieces:
                    record = row.to_dict()
                    record["Trait_Value"] = piece
                    rows.append(record)
                continue
        rows.append(row.to_dict())
    return pd.DataFrame(rows, columns=df.columns)


def pivot_to_wide(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame()
    work = df.copy()
    if not {"Trait_Name", "Trait_Value"}.issubset(work.columns):
        return work
    id_cols = [col for col in METADATA_COLS if col in work.columns]
    if not id_cols:
        id_cols = [col for col in ["Germplasm_Name", "Date"] if col in work.columns]
    wide = (
        work[id_cols + ["Trait_Name", "Trait_Value"]]
        .groupby(id_cols + ["Trait_Name"], dropna=False)["Trait_Value"]
        .agg(lambda vals: ", ".join([safe_text(v) for v in vals if safe_text(v)]))
        .reset_index()
        .pivot(index=id_cols, columns="Trait_Name", values="Trait_Value")
        .reset_index()
    )
    wide.columns.name = None
    return remove_empty_columns(wide)


def build_sort_key(series: pd.Series, col_name: str) -> pd.Series:
    if col_name == "Date":
        dt = pd.to_datetime(series, errors="coerce")
        if dt.notna().mean() >= 0.8:
            return dt
    numeric = pd.to_numeric(series, errors="coerce")
    if col_name in NUMERIC_META_FIELDS or numeric.notna().mean() >= 0.95:
        return numeric
    return series.astype(str)


def filter_view_df(
    df: pd.DataFrame,
    category: str,
    trait_names: list[str],
    germplasm: list[str],
    use_synonyms: bool,
    synonyms_df: pd.DataFrame,
    date_range: tuple[date, date] | None,
    search_text: str,
) -> pd.DataFrame:
    work = df.copy()
    if category:
        work = work[work["Trait_Category"] == category]
    trait_names = [safe_text(v) for v in trait_names if safe_text(v)]
    if trait_names:
        work = work[work["Trait_Name"].isin(trait_names)]
    germplasm = [safe_text(v) for v in germplasm if safe_text(v)]
    if germplasm:
        names = expand_synonyms(germplasm, synonyms_df) if use_synonyms else germplasm
        work = work[work["Germplasm_Name"].isin(names)]
    if date_range and "Date" in work.columns:
        dates = pd.to_datetime(work["Date"], errors="coerce")
        start = pd.Timestamp(date_range[0])
        end = pd.Timestamp(date_range[1]) + pd.Timedelta(days=1) - pd.Timedelta(seconds=1)
        work = work[(dates.isna()) | ((dates >= start) & (dates <= end))]
    text = safe_text(search_text).lower()
    if text:
        mask = work.astype(str).apply(lambda col: col.str.lower().str.contains(re.escape(text), regex=True, na=False))
        work = work[mask.any(axis=1)]
    return work.reset_index(drop=True)


def numeric_trait_summary(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame()
    work = df.copy()
    work["Trait_Value_Numeric"] = pd.to_numeric(work["Trait_Value"], errors="coerce")
    work = work.dropna(subset=["Trait_Value_Numeric"])
    if work.empty:
        return pd.DataFrame()
    rows = []
    for trait_name, group in work.groupby("Trait_Name", dropna=False):
        vals = group["Trait_Value_Numeric"]
        rows.append(
            {
                "Trait": trait_name,
                "N": int(vals.count()),
                "Mean": round(vals.mean(), 3),
                "Median": round(vals.median(), 3),
                "Std Dev": round(vals.std(ddof=1), 3) if vals.count() > 1 else "",
                "Min": round(vals.min(), 3),
                "Max": round(vals.max(), 3),
            }
        )
    return pd.DataFrame(rows)


def categorical_trait_summary(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame()
    rows = []
    for trait_name, group in df.groupby("Trait_Name", dropna=False):
        vals = [safe_text(v) for v in group["Trait_Value"] if safe_text(v)]
        if not vals:
            continue
        counts = pd.Series(vals).value_counts()
        rows.append(
            {
                "Trait": trait_name,
                "N": len(vals),
                "Distinct Values": counts.shape[0],
                "Most Common": counts.index[0],
                "Top Count": int(counts.iloc[0]),
            }
        )
    return pd.DataFrame(rows)


def chart_dataframe_for_single(df: pd.DataFrame) -> tuple[pd.DataFrame, bool]:
    work = df.copy()
    numeric = pd.to_numeric(work["Trait_Value"], errors="coerce")
    is_numeric = numeric.notna().mean() >= 0.8 if len(work) else False
    work["Trait_Value_Numeric"] = numeric
    return work, is_numeric


def build_single_trait_chart(df: pd.DataFrame, chart_type: str, title: str, color_by: str) -> Any:
    work, is_numeric = chart_dataframe_for_single(df)
    if work.empty:
        return None
    color_arg = color_by if color_by in work.columns else "Trait_Name"
    if is_numeric:
        work = work.dropna(subset=["Trait_Value_Numeric"])
        if work.empty:
            return None
        if chart_type == "Bar Chart (Mean)":
            summary = (
                work.groupby(["Germplasm_Name", "Trait_Name"], dropna=False)["Trait_Value_Numeric"]
                .mean()
                .reset_index()
            )
            return px.bar(summary, x="Germplasm_Name", y="Trait_Value_Numeric", color="Trait_Name", title=title)
        if chart_type == "Box Plot":
            return px.box(work, x="Germplasm_Name", y="Trait_Value_Numeric", color="Trait_Name", title=title)
        if chart_type == "Violin":
            return px.violin(work, x="Germplasm_Name", y="Trait_Value_Numeric", color="Trait_Name", box=True, title=title)
        if chart_type == "Histogram":
            return px.histogram(work, x="Trait_Value_Numeric", color="Trait_Name", nbins=30, title=title)
        if chart_type == "Scatter":
            return px.scatter(work, x="Germplasm_Name", y="Trait_Value_Numeric", color=color_arg, title=title)
        if chart_type == "Line (Time Series)":
            work["Date_dt"] = pd.to_datetime(work["Date"], errors="coerce")
            work = work.sort_values("Date_dt")
            return px.line(work, x="Date_dt", y="Trait_Value_Numeric", color="Germplasm_Name", markers=True, title=title)
        return px.strip(work, x="Germplasm_Name", y="Trait_Value_Numeric", color="Trait_Name", title=title)
    if chart_type == "Pie Chart":
        summary = work.groupby("Trait_Value", dropna=False).size().reset_index(name="Count")
        summary = summary[summary["Trait_Value"].map(safe_text) != ""]
        return px.pie(summary, names="Trait_Value", values="Count", title=title)
    summary = work.groupby(["Trait_Name", "Trait_Value"], dropna=False).size().reset_index(name="Count")
    summary = summary[summary["Trait_Value"].map(safe_text) != ""]
    return px.bar(summary, x="Trait_Value", y="Count", color="Trait_Name", title=title, barmode="stack")


def build_paired_trait_data(df: pd.DataFrame, trait_names: list[str]) -> dict[str, Any]:
    """Build a compact wide table for multi-trait plots.

    Older versions paired every repeated measurement by Cartesian product inside
    each plot/rep row. That preserved all combinations, but it could explode to
    millions of rows for common traits. For interactive exploration, we now
    aggregate repeated numeric values by the pairing key and trait, then pivot
    each complete pairing key into one row. This keeps scatter matrices fast and
    predictable while still showing the relationship among traits.
    """
    requested = [safe_text(v) for v in trait_names if safe_text(v)]
    requested = list(dict.fromkeys(requested))
    empty = {
        "traits": [],
        "requested": requested,
        "invalid_traits": [],
        "data": pd.DataFrame(),
        "trait_meta": pd.DataFrame(),
        "pair_count": 0,
        "source_counts": pd.DataFrame(),
        "top_groups": pd.DataFrame(),
    }
    if len(requested) < 2 or df.empty:
        return empty
    work = df[df["Trait_Name"].isin(requested)].copy()
    work["Trait_Value_Numeric"] = pd.to_numeric(work["Trait_Value"], errors="coerce")
    valid = []
    for trait_name in requested:
        subset = work[work["Trait_Name"] == trait_name]
        if subset["Trait_Value_Numeric"].notna().any():
            valid.append(trait_name)
    invalid = [trait_name for trait_name in requested if trait_name not in valid]
    if len(valid) < 2:
        empty["invalid_traits"] = invalid
        return empty
    work = work[(work["Trait_Name"].isin(valid)) & work["Trait_Value_Numeric"].notna()].copy()
    group_cols = [col for col in PAIRING_KEY_COLS if col in work.columns]
    if not group_cols:
        empty["traits"] = valid
        empty["invalid_traits"] = invalid
        return empty

    trait_meta = pd.DataFrame(
        {
            "trait": valid,
            "value_col": [f"value_{idx}" for idx in range(1, len(valid) + 1)],
        }
    )

    agg = (
        work.groupby(group_cols + ["Trait_Name"], dropna=False)
        .agg(
            Trait_Value_Numeric=("Trait_Value_Numeric", "mean"),
            Date=("Date", lambda values: safe_text(next((v for v in values if safe_text(v)), ""))),
            Germplasm_Name=("Germplasm_Name", lambda values: safe_text(next((v for v in values if safe_text(v)), ""))),
            N_Records=("Trait_Value_Numeric", "size"),
        )
        .reset_index()
    )
    value_wide = agg.pivot_table(
        index=group_cols,
        columns="Trait_Name",
        values="Trait_Value_Numeric",
        aggfunc="mean",
        dropna=False,
    ).reset_index()
    if value_wide.empty:
        paired_df = pd.DataFrame()
    else:
        value_wide = value_wide.dropna(subset=valid).reset_index(drop=True)
        pair_rows: list[dict[str, Any]] = []
        for _, row in value_wide.iterrows():
            record: dict[str, Any] = {
                "pairing_group": " | ".join(f"{col}={safe_text(row[col])}" for col in group_cols)
            }
            for idx, trait_name in enumerate(valid, start=1):
                record[f"value_{idx}"] = row[trait_name]
            pair_rows.append(record)
        paired_df = pd.DataFrame(pair_rows)

    top_source = (
        agg.groupby(group_cols, dropna=False)["N_Records"].sum().reset_index(name="source_records")
        if not agg.empty
        else pd.DataFrame()
    )
    if top_source.empty:
        top_groups = pd.DataFrame()
    else:
        top_groups = top_source.copy()
        top_groups["pairing_group"] = top_groups.apply(
            lambda row: " | ".join(f"{col}={safe_text(row[col])}" for col in group_cols), axis=1
        )
        top_groups["pair_count"] = 1
        top_groups = top_groups.sort_values("source_records", ascending=False).head(10)[
            ["pairing_group", "pair_count", "source_records"]
        ]
    source_counts = pd.DataFrame(
        {
            "trait": valid,
            "n_records": [int((work["Trait_Name"] == trait_name).sum()) for trait_name in valid],
        }
    )
    return {
        "traits": valid,
        "requested": requested,
        "invalid_traits": invalid,
        "data": paired_df,
        "trait_meta": trait_meta,
        "pair_count": len(paired_df),
        "source_counts": source_counts,
        "top_groups": top_groups,
    }


def build_paired_chart(pair_obj: dict[str, Any], chart_type: str, x_trait: str, y_trait: str, title: str) -> Any:
    df = pair_obj["data"]
    meta = pair_obj["trait_meta"]
    if df.empty or meta.empty:
        return None
    if chart_type == "Scatter Matrix":
        plot_df = pd.DataFrame({row["trait"]: df[row["value_col"]] for _, row in meta.iterrows()})
        dimensions = [
            {"label": trait_name, "values": plot_df[trait_name]}
            for trait_name in meta["trait"].tolist()
            if trait_name in plot_df.columns
        ]
        fig = go.Figure(data=go.Splom(dimensions=dimensions, diagonal_visible=False))
        fig.update_layout(title=title, dragmode="select")
        return fig
    traits = meta["trait"].tolist()
    x_trait = x_trait if x_trait in traits else traits[0]
    y_candidates = [trait for trait in traits if trait != x_trait]
    y_trait = y_trait if y_trait in y_candidates else y_candidates[0]
    x_col = meta.loc[meta["trait"] == x_trait, "value_col"].iloc[0]
    y_col = meta.loc[meta["trait"] == y_trait, "value_col"].iloc[0]
    return px.scatter(df, x=x_col, y=y_col, title=title, hover_data=["pairing_group"])


def top_bottom_rankings(df: pd.DataFrame, trait_names: list[str], agg: str, n: int) -> list[dict[str, Any]]:
    work = df.copy()
    work["Trait_Value_Numeric"] = pd.to_numeric(work["Trait_Value"], errors="coerce")
    work = work.dropna(subset=["Trait_Value_Numeric"])
    results: list[dict[str, Any]] = []
    for trait_name in trait_names:
        subset = work[work["Trait_Name"] == trait_name]
        if subset.empty:
            continue
        grouped = subset.groupby("Germplasm_Name", dropna=False)["Trait_Value_Numeric"]
        if agg == "median":
            summary = grouped.median().reset_index(name="Value")
        elif agg == "max":
            summary = grouped.max().reset_index(name="Value")
        elif agg == "min":
            summary = grouped.min().reset_index(name="Value")
        else:
            summary = grouped.mean().reset_index(name="Value")
        obs_counts = subset.groupby("Germplasm_Name", dropna=False).size().reset_index(name="N_Obs")
        summary = summary.merge(obs_counts, on="Germplasm_Name", how="left").sort_values("Value", ascending=False)
        unit = safe_text(subset["Trait_Unit"].dropna().astype(str).iloc[0]) if subset["Trait_Unit"].notna().any() else ""
        results.append(
            {
                "trait": trait_name,
                "unit": unit,
                "high": summary.head(n).reset_index(drop=True),
                "low": summary.tail(n).sort_values("Value", ascending=True).reset_index(drop=True),
            }
        )
    return results


# -----------------------------------------------------------------------------
# Input Validation And Admin Data Changes
# -----------------------------------------------------------------------------

def read_bulk_file(uploaded_file) -> pd.DataFrame:
    name = uploaded_file.name.lower()
    if name.endswith(".csv"):
        df = pd.read_csv(uploaded_file, dtype=str).fillna("")
    else:
        df = pd.read_excel(uploaded_file, dtype=str).fillna("")
    return remove_blank_rows(df)


def validate_bulk_wide(df: pd.DataFrame, full_lookup: pd.DataFrame) -> pd.DataFrame:
    issues: list[dict[str, Any]] = []
    if "Germplasm_Name" not in df.columns:
        issues.append({"row": 0, "col_name": "Germplasm_Name", "value": "", "issue_type": "missing_column", "detail": "Required column 'Germplasm_Name' is missing"})
        return pd.DataFrame(issues)
    for idx, value in enumerate(df["Germplasm_Name"], start=1):
        if not safe_text(value):
            issues.append({"row": idx, "col_name": "Germplasm_Name", "value": "", "issue_type": "type_error", "detail": "Germplasm_Name is required"})
    if "Date" in df.columns:
        for idx, value in enumerate(df["Date"], start=1):
            if not safe_text(value):
                issues.append({"row": idx, "col_name": "Date", "value": "", "issue_type": "type_error", "detail": "Date is required"})
            elif parse_any_date(value) == safe_text(value) and not re.match(r"\d{4}-\d{2}-\d{2}", safe_text(value)):
                issues.append({"row": idx, "col_name": "Date", "value": safe_text(value), "issue_type": "type_error", "detail": f"Unrecognised date format: '{safe_text(value)}'"})
    for col in [col for col in NUMERIC_META_FIELDS if col in df.columns]:
        for idx, value in enumerate(df[col], start=1):
            text = safe_text(value)
            if text and pd.isna(pd.to_numeric(pd.Series([text]), errors="coerce").iloc[0]):
                issues.append({"row": idx, "col_name": col, "value": text, "issue_type": "type_error", "detail": f"'{col}' must be a number"})
    numeric_rows = full_lookup[full_lookup["Trait_Unit"].str.lower().isin(NUMERIC_UNITS)] if not full_lookup.empty else pd.DataFrame()
    for _, trait_row in numeric_rows.iterrows():
        col = safe_text(trait_row["Trait_Name"])
        unit = safe_text(trait_row["Trait_Unit"])
        if col not in df.columns:
            continue
        threshold = get_unit_threshold(unit)
        for idx, value in enumerate(df[col], start=1):
            text = safe_text(value)
            if not text:
                continue
            num = pd.to_numeric(pd.Series([text]), errors="coerce").iloc[0]
            if pd.isna(num):
                issues.append({"row": idx, "col_name": col, "value": text, "issue_type": "type_error", "detail": f"Expected number in '{col}'"})
            elif threshold and (num < threshold["min"] or num > threshold["max"]):
                issues.append({"row": idx, "col_name": col, "value": text, "issue_type": "range_flag", "detail": f"{col} = {num} outside [{threshold['min']}, {threshold['max']}]"})
    return pd.DataFrame(issues)


def bulk_wide_to_long(df: pd.DataFrame, full_lookup: pd.DataFrame) -> pd.DataFrame:
    if df.empty or full_lookup.empty:
        return empty_long_df()
    meta_cols = [col for col in METADATA_COLS if col in df.columns]
    trait_names = set(full_lookup["Trait_Name"].dropna().astype(str).tolist())
    trait_cols = [col for col in df.columns if col in trait_names]
    rows: list[dict[str, Any]] = []
    for _, row in df.iterrows():
        meta = {col: safe_text(row.get(col, "")) for col in meta_cols}
        for trait_name in trait_cols:
            value = safe_text(row.get(trait_name, ""))
            if not value:
                continue
            match = full_lookup[full_lookup["Trait_Name"] == trait_name]
            if match.empty:
                continue
            rows.append(
                {
                    "Germplasm_Name": safe_text(row.get("Germplasm_Name", "")),
                    "Cross_ID": meta.get("Cross_ID", ""),
                    "Trial_ID": meta.get("Trial_ID", ""),
                    "Plot": meta.get("Plot", ""),
                    "Field": meta.get("Field", ""),
                    "Rep": meta.get("Rep", ""),
                    "Row": meta.get("Row", ""),
                    "Column": meta.get("Column", ""),
                    "Set_Entry": meta.get("Set_Entry", ""),
                    "Date": safe_text(row.get("Date", "")),
                    "Person": meta.get("Person", ""),
                    "Source": meta.get("Source", ""),
                    "Trait_Category": safe_text(match.iloc[0].get("Trait_Category", "")),
                    "Trait_Name": trait_name,
                    "Trait_Value": value,
                    "Trait_Unit": safe_text(match.iloc[0].get("Trait_Unit", "")),
                }
            )
    return pd.DataFrame(rows, columns=LONG_FORMAT_COLS_R)


def save_trait_config_row(df: pd.DataFrame, trait_name: str, trait_category: str, unit: str, input_type: str, min_val: str, max_val: str, vocab_col: str) -> pd.DataFrame:
    work = df.copy()
    mask = (work["Trait_Category"] == TRAIT_CONFIG_CATEGORY) & (work["Trait_Name"] == trait_name)
    work = work.loc[~mask].copy()
    new_row = pd.DataFrame(
        [
            {
                "Germplasm_Name": "",
                "Cross_ID": "",
                "Trial_ID": "",
                "Plot": safe_text(min_val),
                "Field": safe_text(max_val),
                "Rep": safe_text(vocab_col),
                "Row": "",
                "Column": "",
                "Set_Entry": "",
                "Date": date.today().isoformat(),
                "Person": "",
                "Source": safe_text(trait_category),
                "Trait_Category": TRAIT_CONFIG_CATEGORY,
                "Trait_Name": safe_text(trait_name),
                "Trait_Value": safe_text(input_type),
                "Trait_Unit": safe_text(unit or "text"),
            }
        ]
    )
    updated = pd.concat([work, new_row], ignore_index=True)
    write_frame_to_sheet(LONG_SHEET, updated[LONG_FORMAT_COLS_R])
    db_write(updated[LONG_FORMAT_COLS_R])
    return updated[LONG_FORMAT_COLS_R]


def load_trait_name_map() -> pd.DataFrame:
    raw = read_sheet_frame(TRAIT_NAMES_SHEET)
    if raw.empty:
        return pd.DataFrame(columns=["Full_Name", "Database_Name"])
    full_col = find_col(list(raw.columns), [r"full.?name", r"^full$"])
    db_col = find_col(list(raw.columns), [r"database.?name", r"^database$", r"db.?name", r"^db$"])
    if not full_col or not db_col:
        return pd.DataFrame(columns=["Full_Name", "Database_Name"])
    df = pd.DataFrame(
        {
            "Full_Name": raw[full_col].map(safe_text),
            "Database_Name": raw[db_col].map(safe_text),
        }
    )
    df = df[(df["Full_Name"] != "") & (df["Database_Name"] != "") & (df["Full_Name"] != df["Database_Name"])].reset_index(drop=True)
    return df


def scan_nonstandard_trait_names(df: pd.DataFrame, name_map: pd.DataFrame) -> pd.DataFrame:
    if df.empty or name_map.empty:
        return pd.DataFrame(columns=["Full_Name", "Database_Name", "N_Rows"])
    all_traits = (
        df[df["Trait_Category"] != TRAIT_CONFIG_CATEGORY]
        .groupby("Trait_Name", dropna=False)
        .size()
        .reset_index(name="N_Rows")
    )
    hits = name_map[name_map["Full_Name"].isin(all_traits["Trait_Name"])].copy()
    if hits.empty:
        return pd.DataFrame(columns=["Full_Name", "Database_Name", "N_Rows"])
    hits["N_Rows"] = hits["Full_Name"].map(dict(zip(all_traits["Trait_Name"], all_traits["N_Rows"])))
    return hits.sort_values("Full_Name").reset_index(drop=True)


def apply_trait_name_standardisation(df: pd.DataFrame, hits: pd.DataFrame) -> pd.DataFrame:
    if hits.empty:
        return df
    updated = df.copy()
    for _, row in hits.iterrows():
        updated.loc[updated["Trait_Name"] == row["Full_Name"], "Trait_Name"] = row["Database_Name"]
    write_frame_to_sheet(LONG_SHEET, updated[LONG_FORMAT_COLS_R])
    db_write(updated[LONG_FORMAT_COLS_R])
    return updated[LONG_FORMAT_COLS_R]


def sync_category_definitions(df: pd.DataFrame, cat_defs_df: pd.DataFrame) -> tuple[pd.DataFrame, str]:
    if df.empty or cat_defs_df.empty:
        return df, "No mismatches found. Long_Format_Data is already in sync."
    updated = df.copy()
    changes: list[str] = []
    for _, row in cat_defs_df.iterrows():
        trait_name = safe_text(row["Trait_Name"])
        new_cat = safe_text(row["Trait_Category"])
        mask = (
            (updated["Trait_Name"] == trait_name)
            & (updated["Trait_Category"] != "")
            & (updated["Trait_Category"] != new_cat)
            & (updated["Trait_Category"] != TRAIT_CONFIG_CATEGORY)
        )
        if mask.any():
            old_cats = sorted(updated.loc[mask, "Trait_Category"].dropna().astype(str).unique().tolist())
            updated.loc[mask, "Trait_Category"] = new_cat
            changes.append(f"  • {trait_name}: {', '.join(old_cats)} → {new_cat} ({int(mask.sum())} rows)")
    if not changes:
        return df, "No mismatches found. Long_Format_Data is already in sync."
    write_frame_to_sheet(LONG_SHEET, updated[LONG_FORMAT_COLS_R])
    db_write(updated[LONG_FORMAT_COLS_R])
    summary = f"{len(changes)} trait(s) recategorised:\n" + "\n".join(changes)
    return updated[LONG_FORMAT_COLS_R], summary


# -----------------------------------------------------------------------------
# SQLite Local Cache
# -----------------------------------------------------------------------------

def ensure_db_dir() -> None:
    DB_DIR.mkdir(parents=True, exist_ok=True)


def db_exists() -> bool:
    if not DB_FILE.exists():
        return False
    try:
        with sqlite3.connect(DB_FILE) as con:
            cur = con.execute("SELECT name FROM sqlite_master WHERE type='table' AND name=?", (DB_TABLE,))
            if cur.fetchone() is None:
                return False
            count = con.execute(f"SELECT COUNT(*) FROM {DB_TABLE}").fetchone()[0]
            return count >= 1
    except Exception:
        return False


def db_fix_trait_names() -> None:
    if not db_exists():
        return
    with sqlite3.connect(DB_FILE) as con:
        con.execute(
            f"UPDATE {DB_TABLE} SET Trait_Name = '%' || SUBSTR(Trait_Name, 3) "
            "WHERE Trait_Name LIKE 'X.%' AND SUBSTR(Trait_Name, 3, 1) != '.'"
        )
        con.execute(
            f"UPDATE {DB_TABLE} SET Trait_Name = '% ' || SUBSTR(Trait_Name, 4) "
            "WHERE Trait_Name LIKE 'X..%'"
        )
        con.commit()


def db_write(df: pd.DataFrame) -> None:
    ensure_db_dir()
    work = standardize_date_column(restore_trait_names(df.copy()))
    with sqlite3.connect(DB_FILE) as con:
        work.to_sql(DB_TABLE, con, if_exists="replace", index=False)
        for col in ["Germplasm_Name", "Trait_Category", "Trait_Name", "Date"]:
            con.execute(f"CREATE INDEX IF NOT EXISTS idx_{col.lower()} ON {DB_TABLE} ({col})")
        con.commit()
    db_fix_trait_names()


def db_append(df: pd.DataFrame) -> bool:
    if df.empty:
        return True
    try:
        ensure_db_dir()
        work = standardize_date_column(restore_trait_names(df.copy()))
        with sqlite3.connect(DB_FILE) as con:
            work.to_sql(DB_TABLE, con, if_exists="append", index=False)
            con.commit()
        return True
    except Exception:
        return False


@st.cache_data(ttl=120, show_spinner=False)
def db_query_all() -> pd.DataFrame:
    if not db_exists():
        return empty_long_df()
    with sqlite3.connect(DB_FILE) as con:
        df = pd.read_sql_query(f"SELECT * FROM {DB_TABLE}", con)
    return restore_trait_names(df)


@st.cache_data(ttl=120, show_spinner=False)
def get_base_data() -> pd.DataFrame:
    if db_exists():
        db_fix_trait_names()
        return db_query_all()
    df = load_long_data_from_sheet()
    if not df.empty:
        db_write(df)
    return df


# -----------------------------------------------------------------------------
# Shared UI Helpers
# -----------------------------------------------------------------------------

def info_box(message: str) -> None:
    st.markdown(
        f"<div style='background:#e8f4fd;border-left:4px solid {BRAND_BLUE};padding:0.7rem 0.9rem;border-radius:0.35rem;margin-bottom:0.8rem'>{message}</div>",
        unsafe_allow_html=True,
    )


def render_google_access_panel() -> None:
    status = oauth_status()
    r_cache = r_gargle_cache_path(existing_only=True)
    r_emails = r_gargle_email_options()
    with st.expander("Google Sheets Access", expanded=True):
        if st.session_state.sheet_access_error:
            st.warning(st.session_state.sheet_access_error)

        if r_gargle_available():
            st.info(
                "The Shiny app's existing R Google login cache was found. You can reuse it here "
                "so Streamlit reads and writes with the same Google account."
            )
            st.code(
                f"R cache folder: {r_cache}\n"
                f"Selected R account: {r_gargle_email()}"
            )
            selected_email = "TRUE"
            if r_emails:
                default_email = r_gargle_email()
                default_index = r_emails.index(default_email) if default_email in r_emails else 0
                selected_email = st.selectbox("R Google Account", r_emails, index=default_index)
            if use_r_gargle_backend():
                if st.button("Disable Existing R Login", use_container_width=True, key="disable_r_gargle"):
                    disable_r_gargle_backend()
                    st.success("Existing R login disabled for this Streamlit app.")
                    st.rerun()
            else:
                if st.button("Use Existing R Login", use_container_width=True, key="enable_r_gargle"):
                    enable_r_gargle_backend(selected_email)
                    st.success("Existing R login enabled. Reloading Google-backed data...")
                    st.rerun()
            st.markdown("---")

        if status["client_exists"] and not status["token_exists"]:
            st.info(
                "User OAuth is configured but not connected yet. Connect your Google account once, "
                "and the token will be saved for later runs."
            )
            st.code(
                f"OAuth client file: {status['client_path']}\n"
                f"OAuth token file:  {status['token_path']}"
            )
            if st.button("Connect Google Account", use_container_width=True, key="connect_google_account"):
                try:
                    with st.spinner("Opening Google sign-in in your browser..."):
                        token_file = start_google_oauth_signin()
                    st.success(f"Google sign-in completed. Token saved to `{token_file}`.")
                    st.rerun()
                except Exception as exc:
                    st.error(f"Google sign-in failed: {explain_google_access_error(exc)}")
        elif status["client_exists"] and status["token_exists"]:
            st.info(
                "A cached Google user token already exists. If the app is still in cache mode, "
                "try reloading after confirming the signed-in Google account can access the spreadsheet."
            )
            st.code(
                f"OAuth client file: {status['client_path']}\n"
                f"OAuth token file:  {status['token_path']}"
            )
        else:
            st.info(
                "To enable edit mode with user OAuth, download a Google Desktop app client JSON and "
                f"save it as `{oauth_client_path(existing_only=False)}`."
            )
            st.code(
                f"Expected OAuth client file: {oauth_client_path(existing_only=False)}\n"
                f"OAuth token will be saved to: {oauth_token_path()}"
            )


def auth_gate() -> bool:
    if st.session_state.admin_authed:
        return True
    st.warning("This section is restricted to authorised users.")
    with st.form("admin_login_form"):
        username = st.text_input("Username")
        password = st.text_input("Password", type="password")
        submitted = st.form_submit_button("Sign In", use_container_width=True)
    if submitted:
        if check_credentials(username, password):
            st.session_state.admin_authed = True
            st.success("Signed in.")
            st.rerun()
        else:
            st.error("Incorrect username or password.")
    return False


def excel_workbook_bytes(data_df: pd.DataFrame, vocab_map: dict[str, list[str]], instructions: list[tuple[str, str]]) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    header_fill = PatternFill("solid", fgColor=BRAND_BLUE.replace("#", ""))
    white_font = Font(color="FFFFFF", bold=True)
    thin = Side(style="thin", color="D0D7DE")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    align = Alignment(horizontal="center", vertical="center")

    for col_idx, col_name in enumerate(data_df.columns, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = white_font
        cell.border = border
        cell.alignment = align

    for row_idx, (_, row) in enumerate(data_df.fillna("").iterrows(), start=2):
        for col_idx, value in enumerate(row.tolist(), start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)

    if vocab_map:
        vocab_ws = wb.create_sheet("Vocabulary")
        max_len = max(len(values) for values in vocab_map.values())
        for col_idx, (trait_name, values) in enumerate(vocab_map.items(), start=1):
            header = vocab_ws.cell(row=1, column=col_idx, value=trait_name)
            header.fill = header_fill
            header.font = white_font
            header.border = border
            for row_idx in range(max_len):
                vocab_ws.cell(row=row_idx + 2, column=col_idx, value=values[row_idx] if row_idx < len(values) else "")
            data_col_idx = next((idx for idx, name in enumerate(data_df.columns, start=1) if name == trait_name), None)
            if data_col_idx:
                letter = chr(64 + col_idx) if col_idx <= 26 else None
                if letter:
                    rng = f"Vocabulary!${letter}$2:${letter}${len(values)+1}"
                    dv = DataValidation(type="list", formula1=rng, allow_blank=True)
                    ws.add_data_validation(dv)
                    dv.add(f"{ws.cell(3, data_col_idx).coordinate}:{ws.cell(502, data_col_idx).coordinate}")

    inst_ws = wb.create_sheet("Instructions")
    inst_ws["A1"] = "Section"
    inst_ws["B1"] = "Content"
    inst_ws["A1"].fill = inst_ws["B1"].fill = header_fill
    inst_ws["A1"].font = inst_ws["B1"].font = white_font
    for row_idx, (section, content) in enumerate(instructions, start=2):
        inst_ws.cell(row=row_idx, column=1, value=section)
        inst_ws.cell(row=row_idx, column=2, value=content)
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.read()


# -----------------------------------------------------------------------------
# Page Renderers
# -----------------------------------------------------------------------------

def render_home(df: pd.DataFrame, cat_defs_df: pd.DataFrame, synonyms_df: pd.DataFrame) -> None:
    st.title("🫐 CS590 Blueberry Web Browser")
    st.caption("Explore blueberry phenotype data by trait category or by germplasm.")
    if not st.session_state.sheet_access_ok:
        info_box(
            "The app is running from the local SQLite cache. Browsing, export, and charts work, "
            "but Google-backed editing is disabled until the spreadsheet is shared with the Python "
            "credentials or user OAuth is connected."
        )
        render_google_access_panel()
    clean = df[df["Trait_Category"] != TRAIT_CONFIG_CATEGORY].copy() if "Trait_Category" in df.columns else df.copy()
    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Total Records", f"{len(clean):,}")
    col2.metric("Germplasm", f"{clean['Germplasm_Name'].nunique():,}" if "Germplasm_Name" in clean.columns else "0")
    col3.metric("Dates", f"{clean['Date'].nunique():,}" if "Date" in clean.columns else "0")
    col4.metric("Trait Types", f"{clean['Trait_Name'].nunique():,}" if "Trait_Name" in clean.columns else "0")

    c1, c2 = st.columns(2)
    with c1:
        st.subheader("Browse by Trait Category")
        categories = sorted([v for v in clean["Trait_Category"].dropna().astype(str).unique().tolist() if v])
        selected_category = st.selectbox("Trait Category", [""] + categories)
        if selected_category:
            preview = clean[clean["Trait_Category"] == selected_category]
            if "Category_Definition" in cat_defs_df.columns:
                row = cat_defs_df[cat_defs_df["Trait_Category"] == selected_category]
                if not row.empty:
                    info_box(safe_text(row.iloc[0].get("Category_Definition", "")))
            st.dataframe(preview.head(50), use_container_width=True, hide_index=True)

    with c2:
        st.subheader("Browse by Germplasm")
        germplasm = sorted([v for v in clean["Germplasm_Name"].dropna().astype(str).unique().tolist() if v])
        selected_germ = st.selectbox("Germplasm", [""] + germplasm)
        use_syn = st.checkbox("Include synonyms", value=False, key="home_use_synonyms")
        if selected_germ:
            names = expand_synonyms([selected_germ], synonyms_df) if use_syn else [selected_germ]
            preview = clean[clean["Germplasm_Name"].isin(names)]
            st.dataframe(preview.head(50), use_container_width=True, hide_index=True)


def render_view_export(df: pd.DataFrame, cat_defs_df: pd.DataFrame, defs: dict[str, list[str]], synonyms_df: pd.DataFrame) -> None:
    st.title("View / Export")
    base_df = st.session_state.edited_view_df if isinstance(st.session_state.edited_view_df, pd.DataFrame) else df
    if st.button("Reload Data Into View", type="secondary"):
        st.session_state.edited_view_df = None
        st.rerun()

    categories = sorted([v for v in base_df["Trait_Category"].dropna().astype(str).unique().tolist() if v and v != TRAIT_CONFIG_CATEGORY])
    c1, c2, c3, c4 = st.columns([1.2, 1.2, 1.6, 1.0])
    with c1:
        category = st.selectbox("Trait Category", [""] + categories)
    available_traits = sorted(base_df.loc[base_df["Trait_Category"] == category, "Trait_Name"].dropna().astype(str).unique().tolist()) if category else sorted(base_df["Trait_Name"].dropna().astype(str).unique().tolist())
    with c2:
        traits = st.multiselect("Trait Name", available_traits)
    with c3:
        germplasm_options = sorted(base_df["Germplasm_Name"].dropna().astype(str).unique().tolist())
        germplasm = st.multiselect("Germplasm", germplasm_options)
    with c4:
        use_synonyms = st.checkbox("Use synonyms", value=False)

    d1, d2, d3, d4 = st.columns([1.2, 1.2, 1.0, 1.0])
    min_date = pd.to_datetime(base_df["Date"], errors="coerce").dropna().min()
    max_date = pd.to_datetime(base_df["Date"], errors="coerce").dropna().max()
    default_range = (
        min_date.date() if pd.notna(min_date) else date(2015, 1, 1),
        max_date.date() if pd.notna(max_date) else date.today(),
    )
    with d1:
        date_range = st.date_input("Date Range", value=default_range)
    with d2:
        display_format = st.radio("Table Format", ["Long", "Wide"], horizontal=True)
    with d3:
        search_text = st.text_input("Search rows")
    with d4:
        reset_edits = st.checkbox("Ignore in-memory edits", value=False)

    working_df = df if reset_edits else base_df
    range_tuple = tuple(date_range) if isinstance(date_range, tuple) or isinstance(date_range, list) else None
    filtered = filter_view_df(working_df, category, traits, germplasm, use_synonyms, synonyms_df, range_tuple, search_text)
    display_df = pivot_to_wide(filtered) if display_format == "Wide" else filtered.copy()

    s1, s2, s3 = st.columns([1.2, 1.2, 1.2])
    with s1:
        sort1 = st.selectbox("Primary Sort", [""] + display_df.columns.tolist())
    with s2:
        order1 = st.selectbox("Order", ["Ascending", "Descending"], index=0)
    with s3:
        sort2 = st.selectbox("Secondary Sort", [""] + display_df.columns.tolist())

    if sort1:
        display_df = display_df.sort_values(by=sort1, ascending=(order1 == "Ascending"), key=lambda s: build_sort_key(s, sort1), na_position="last")
    if sort2:
        display_df = display_df.sort_values(by=sort2, ascending=True, key=lambda s: build_sort_key(s, sort2), na_position="last")

    st.caption(f"{len(display_df):,} rows × {len(display_df.columns):,} columns")
    st.dataframe(display_df, use_container_width=True, hide_index=True)

    csv_bytes = remove_empty_columns(display_df).to_csv(index=False).encode("utf-8")
    vocab_map = get_all_vocabs(cat_defs_df, defs)
    xlsx_bytes = excel_workbook_bytes(
        remove_empty_columns(display_df),
        vocab_map,
        [
            ("REQUIRED", "Germplasm_Name and Date are the most important fields for downstream use."),
            ("FORMAT", "Long format is computer-friendly. Wide format is easier for direct reading."),
            ("VOCABULARY", "The Vocabulary sheet shows controlled options for categorical traits."),
        ],
    )
    down1, down2 = st.columns(2)
    down1.download_button("Download CSV", csv_bytes, file_name=f"blueberry_view_{date.today().isoformat()}.csv", mime="text/csv", use_container_width=True)
    down2.download_button("Download XLSX with Vocabulary", xlsx_bytes, file_name=f"blueberry_view_{date.today().isoformat()}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)

    with st.expander("Find & Replace (in memory only)"):
        if reset_edits:
            st.info("In-memory edits are currently being ignored. Uncheck 'Ignore in-memory edits' to work on the editable view state.")
        column = st.selectbox("Column to search", [""] + working_df.columns.tolist(), key="fr_col")
        find_value = st.text_input("Find value", key="fr_find")
        replace_value = st.text_input("Replace with", key="fr_replace")
        if find_value:
            if column:
                match_count = int(working_df[column].astype(str).str.contains(re.escape(find_value), case=False, na=False).sum())
            else:
                mask = working_df.astype(str).apply(lambda col: col.str.contains(re.escape(find_value), case=False, regex=True, na=False))
                match_count = int(mask.any(axis=1).sum())
            st.write(f"Matches found: **{match_count}**")
        if st.button("Apply Replacement In Memory", type="secondary", use_container_width=True):
            if not find_value:
                st.warning("Enter a value to find first.")
            else:
                edit_df = working_df.copy()
                if column:
                    edit_df[column] = edit_df[column].astype(str).str.replace(find_value, replace_value, case=False, regex=True)
                else:
                    for col in edit_df.columns:
                        edit_df[col] = edit_df[col].astype(str).str.replace(find_value, replace_value, case=False, regex=True)
                st.session_state.edited_view_df = edit_df
                st.success("Replacements applied in memory.")
                st.rerun()
        if st.button("Clear In-Memory Edits", use_container_width=True):
            st.session_state.edited_view_df = None
            st.success("In-memory edits cleared.")
            st.rerun()


def render_quick_input(data_df: pd.DataFrame, full_lookup: pd.DataFrame, defs: dict[str, list[str]]) -> pd.DataFrame | None:
    st.subheader("Quick Input")
    st.caption("Use this for single observations. Categorical values can grow the Definitions sheet automatically for selected traits.")
    categories = sorted(full_lookup["Trait_Category"].dropna().astype(str).unique().tolist()) if not full_lookup.empty else []
    numeric_traits = set(get_numeric_traits(full_lookup))
    germplasm_options = sorted(data_df["Germplasm_Name"].dropna().astype(str).unique().tolist()) if "Germplasm_Name" in data_df.columns else []
    selected_categories = st.multiselect("Measurement Type(s)", categories)

    with st.form("quick_input_form"):
        left, right = st.columns([1.0, 1.4])
        with left:
            germplasm = st.selectbox("Germplasm Name *", [""] + germplasm_options)
            obs_date = st.date_input("Date *", value=date.today())
            cross_id = st.text_input("Cross ID")
            trial_id = st.text_input("Trial ID")
            plot = st.number_input("Plot", min_value=0, step=1, value=0)
            field = st.number_input("Field", min_value=0, step=1, value=0)
            rep = st.number_input("Rep", min_value=0, step=1, value=0)
            row_num = st.number_input("Row", min_value=0, step=1, value=0)
            column_num = st.number_input("Column", min_value=0, step=1, value=0)
            set_entry = st.number_input("Set Entry", min_value=0, step=1, value=0)
            person = st.text_input("Person")
            source = st.text_input("Source")
        input_vals: dict[str, Any] = {}
        with right:
            for category in selected_categories:
                st.markdown(f"#### {category}")
                traits_df = full_lookup[full_lookup["Trait_Category"] == category]
                for _, trait_row in traits_df.iterrows():
                    trait_name = safe_text(trait_row["Trait_Name"])
                    unit = safe_text(trait_row.get("Trait_Unit", ""))
                    label = f"{trait_name} ({unit})" if unit and unit not in {"text", "rating", "scale_1-9"} else trait_name
                    vocab = get_vocab_for_trait(trait_name, full_lookup, defs)
                    key = f"quick_{category}_{trait_name}"
                    if trait_name in MULTI_VALUE_TRAITS and vocab:
                        input_vals[trait_name] = st.multiselect(label, vocab, key=key)
                    elif vocab:
                        input_vals[trait_name] = st.selectbox(label, [""] + vocab, key=key)
                    elif trait_name in numeric_traits:
                        raw = st.text_input(label, key=key)
                        input_vals[trait_name] = raw
                    else:
                        input_vals[trait_name] = st.text_input(label, key=key)
        submitted = st.form_submit_button("Submit", use_container_width=True, type="primary")

    if not submitted:
        if st.session_state.quick_input_message:
            st.info(st.session_state.quick_input_message)
        return None

    meta = {
        "Cross_ID": cross_id,
        "Trial_ID": trial_id,
        "Plot": plot if plot else "",
        "Field": field if field else "",
        "Rep": rep if rep else "",
        "Row": row_num if row_num else "",
        "Column": column_num if column_num else "",
        "Set_Entry": set_entry if set_entry else "",
        "Date": obs_date.isoformat(),
        "Person": person,
        "Source": source,
    }
    cleaned_vals: dict[str, Any] = {}
    for trait_name, value in input_vals.items():
        if isinstance(value, list):
            cleaned_vals[trait_name] = ", ".join([safe_text(v) for v in value if safe_text(v)])
        else:
            cleaned_vals[trait_name] = safe_text(value)

    rows = input_vals_to_long(germplasm, meta, cleaned_vals, full_lookup)
    rows = explode_multi_value_traits(rows)
    if not germplasm or rows.empty:
        st.error("Germplasm, date, and at least one trait value are required.")
        return None

    existing = data_df.copy()
    duplicate_traits = []
    if not existing.empty:
        for trait_name in rows["Trait_Name"].tolist():
            mask = (
                (existing["Germplasm_Name"] == germplasm)
                & (existing["Date"].astype(str).str.startswith(obs_date.isoformat()))
                & (existing["Trait_Name"] == trait_name)
            )
            if mask.any():
                duplicate_traits.append(trait_name)
    if duplicate_traits and st.session_state.pending_quick_rows is None:
        st.session_state.pending_quick_rows = rows
        st.warning(
            f"Duplicate data warning: {germplasm} already has data on {obs_date.isoformat()} for {', '.join(sorted(set(duplicate_traits)))}."
        )
        st.info("Click the confirm button below to submit anyway.")
        return None
    return rows


def render_bulk_input(data_df: pd.DataFrame, full_lookup: pd.DataFrame, defs: dict[str, list[str]]) -> pd.DataFrame | None:
    st.subheader("Bulk Upload")
    grouped = {cat: group["Trait_Name"].tolist() for cat, group in full_lookup.groupby("Trait_Category")} if not full_lookup.empty else {}
    categories = sorted(grouped)
    selected_traits: list[str] = []
    for category in categories:
        selected = st.multiselect(f"{category} traits", grouped[category], default=grouped[category], key=f"bulk_{category}")
        selected_traits.extend(selected)

    template_cols = METADATA_COLS + selected_traits
    if st.button("Download Custom Template", use_container_width=True):
        example_row = {col: "" for col in template_cols}
        example_row["Germplasm_Name"] = "Example_Variety"
        example_row["Date"] = date.today().isoformat()
        template_df = pd.DataFrame([example_row])
        vocab_map = {trait: get_vocab_for_trait(trait, full_lookup, defs) for trait in selected_traits}
        vocab_map = {k: v for k, v in vocab_map.items() if v}
        xlsx_bytes = excel_workbook_bytes(
            template_df[template_cols],
            vocab_map,
            [
                ("REQUIRED", "Germplasm_Name and Date are required."),
                ("IDENTITY", "Plot, Field, Rep, Row, Column, Set_Entry should be numeric if used."),
                ("TRAITS", "Leave unmeasured traits blank."),
                ("VOCABULARY", "Use the Vocabulary sheet for controlled categorical options."),
            ],
        )
        st.download_button(
            "Download the template file",
            xlsx_bytes,
            file_name=f"blueberry_bulk_template_{date.today().isoformat()}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    uploaded_file = st.file_uploader("Upload completed Excel or CSV file", type=["xlsx", "xls", "csv"])
    if uploaded_file is None:
        return None
    wide_df = read_bulk_file(uploaded_file)
    issues = validate_bulk_wide(wide_df, full_lookup)
    st.caption(f"Preview: {len(wide_df):,} row(s) × {len(wide_df.columns):,} column(s)")
    st.dataframe(wide_df.head(20), use_container_width=True, hide_index=True)
    if not issues.empty:
        st.dataframe(issues, use_container_width=True, hide_index=True)
    type_errors = issues[issues["issue_type"] == "type_error"] if not issues.empty else pd.DataFrame()
    range_flags = issues[issues["issue_type"] == "range_flag"] if not issues.empty else pd.DataFrame()
    if not type_errors.empty:
        st.error(f"{len(type_errors):,} type error(s) must be fixed before upload.")
        return None
    if not range_flags.empty and not st.checkbox("Upload anyway despite range flags", value=False):
        st.warning(f"{len(range_flags):,} range flag(s) detected. Review them or tick the box above to continue.")
        return None
    if not st.button("Confirm Upload", use_container_width=True, type="primary"):
        return None
    long_rows = bulk_wide_to_long(wide_df, full_lookup)
    if long_rows.empty:
        st.error("No valid long-format rows were created from the uploaded file.")
        return None
    return long_rows


def render_input_page(data_df: pd.DataFrame, full_lookup: pd.DataFrame, defs: dict[str, list[str]]) -> pd.DataFrame:
    st.title("Input Data")
    if not st.session_state.sheet_access_ok:
        st.warning("Input is disabled in cache mode because this app cannot write to Google Sheets yet.")
        render_google_access_panel()
        return data_df
    if not auth_gate():
        return data_df

    tabs = st.tabs(["Quick Input", "Bulk Upload"])
    new_rows: pd.DataFrame | None = None
    with tabs[0]:
        pending_rows = render_quick_input(data_df, full_lookup, defs)
        if st.session_state.pending_quick_rows is not None:
            c1, c2 = st.columns(2)
            if c1.button("Submit Anyway", use_container_width=True, type="primary"):
                pending_rows = st.session_state.pending_quick_rows
                st.session_state.pending_quick_rows = None
            if c2.button("Cancel Pending Submit", use_container_width=True):
                st.session_state.pending_quick_rows = None
        if pending_rows is not None:
            new_rows = pending_rows
    with tabs[1]:
        bulk_rows = render_bulk_input(data_df, full_lookup, defs)
        if bulk_rows is not None:
            new_rows = bulk_rows

    if new_rows is not None and not new_rows.empty:
        append_long_rows_to_sheet(new_rows[LONG_FORMAT_COLS_R])
        for _, row in new_rows.iterrows():
            process_new_options(safe_text(row["Trait_Name"]), safe_text(row["Trait_Value"]))
        db_ok = db_append(standardize_date_column(new_rows[LONG_FORMAT_COLS_R]))
        updated = pd.concat([data_df, standardize_date_column(new_rows[LONG_FORMAT_COLS_R])], ignore_index=True)
        clear_data_caches()
        st.session_state.edited_view_df = None
        st.success(f"{len(new_rows):,} row(s) added.")
        if not db_ok:
            st.warning("Data was saved to Google Sheets, but local SQLite append failed. Reload to sync.")
        return updated
    return data_df


def render_visualize_page(data_df: pd.DataFrame, full_lookup: pd.DataFrame) -> None:
    st.title("Visualize Data")
    mode = st.radio("Visualization Mode", ["Single Trait", "Multiple Traits"], horizontal=True)
    working = data_df[data_df["Trait_Category"] != TRAIT_CONFIG_CATEGORY].copy() if "Trait_Category" in data_df.columns else data_df.copy()
    if working.empty:
        st.info("No data loaded.")
        return

    if mode == "Single Trait":
        categories = sorted([v for v in working["Trait_Category"].dropna().astype(str).unique().tolist() if v])
        category = st.selectbox("Trait Category", [""] + categories)
        trait_options = sorted(working.loc[working["Trait_Category"] == category, "Trait_Name"].dropna().astype(str).unique().tolist()) if category else sorted(working["Trait_Name"].dropna().astype(str).unique().tolist())
        traits = st.multiselect("Trait Name(s)", trait_options)
        if not traits:
            st.info("Select at least one trait.")
            return
        filtered = working[working["Trait_Name"].isin(traits)].copy()
        group_col_candidates = [col for col in ["Source", "Person", "Trial_ID", "Rep"] if col in filtered.columns]
        color_by = st.selectbox("Color By", ["Trait_Name"] + group_col_candidates)
        chart_df, is_numeric = chart_dataframe_for_single(filtered)
        chart_options = ["Box Plot", "Bar Chart (Mean)", "Histogram", "Scatter", "Strip Plot", "Line (Time Series)"] if is_numeric else ["Count Bar Chart", "Pie Chart"]
        chart_type = st.selectbox("Chart Type", chart_options)
        fig = build_single_trait_chart(filtered, chart_type, "Trait Visualization", color_by)
        if fig is not None:
            st.plotly_chart(fig, use_container_width=True)
        summary = numeric_trait_summary(filtered) if is_numeric else categorical_trait_summary(filtered)
        if not summary.empty:
            st.dataframe(summary, use_container_width=True, hide_index=True)
    else:
        numeric_traits = get_numeric_traits(full_lookup)
        selected_traits = st.multiselect("Traits to pair", numeric_traits)
        if len(selected_traits) < 2:
            st.info("Select at least two numeric traits.")
            return
        pair_obj = build_paired_trait_data(working, selected_traits)
        if pair_obj["pair_count"] == 0:
            st.warning("No matched key groups contained all selected traits after filtering.")
            return
        chart_type = "Scatter Matrix" if len(pair_obj["traits"]) > 2 else st.selectbox("Chart Type", ["Scatter Plot", "Scatter Matrix"])
        x_trait = st.selectbox("X Trait", pair_obj["traits"], index=0)
        y_choices = [trait for trait in pair_obj["traits"] if trait != x_trait]
        y_trait = st.selectbox("Y Trait", y_choices, index=0) if y_choices else x_trait
        fig = build_paired_chart(pair_obj, chart_type, x_trait, y_trait, "Paired Trait Visualization")
        if fig is not None:
            st.plotly_chart(fig, use_container_width=True)
        top = pair_obj["top_groups"]
        metrics = st.columns(3)
        metrics[0].metric("Traits", str(len(pair_obj["traits"])))
        metrics[1].metric("Pair Rows", f"{pair_obj['pair_count']:,}")
        metrics[2].metric("Source Records", f"{int(pair_obj['source_counts']['n_records'].sum()):,}" if not pair_obj["source_counts"].empty else "0")
        if pair_obj["invalid_traits"]:
            st.info("Ignored non-numeric or empty traits: " + ", ".join(pair_obj["invalid_traits"]))
        if not pair_obj["source_counts"].empty:
            st.dataframe(pair_obj["source_counts"], use_container_width=True, hide_index=True)
        if not top.empty:
            st.dataframe(top, use_container_width=True, hide_index=True)


def render_top10_page(data_df: pd.DataFrame) -> None:
    st.title("Top 10 / Bottom 10 Rankings")
    working = data_df[data_df["Trait_Category"] != TRAIT_CONFIG_CATEGORY].copy() if "Trait_Category" in data_df.columns else data_df.copy()
    working["Trait_Value_Numeric"] = pd.to_numeric(working["Trait_Value"], errors="coerce")
    numeric_df = working.dropna(subset=["Trait_Value_Numeric"]).copy()
    if numeric_df.empty:
        st.info("No numeric traits available.")
        return
    categories = sorted(numeric_df["Trait_Category"].dropna().astype(str).unique().tolist())
    c1, c2, c3 = st.columns(3)
    with c1:
        category = st.selectbox("Trait Category", [""] + categories)
    trait_options = sorted(numeric_df.loc[numeric_df["Trait_Category"] == category, "Trait_Name"].dropna().astype(str).unique().tolist()) if category else sorted(numeric_df["Trait_Name"].dropna().astype(str).unique().tolist())
    with c2:
        trait = st.selectbox("Trait Name", [""] + trait_options)
    with c3:
        agg = st.selectbox("Summarise by", ["mean", "median", "max", "min"], index=0)
    n = st.slider("Number of rankings to show", min_value=3, max_value=25, value=10)
    if not trait:
        st.info("Select a trait.")
        return
    results = top_bottom_rankings(numeric_df, [trait], agg, n)
    if not results:
        st.warning("No rankings could be computed.")
        return
    result = results[0]
    col1, col2 = st.columns(2)
    col1.subheader(f"Top {n} — {trait}")
    col1.dataframe(result["high"], use_container_width=True, hide_index=True)
    col2.subheader(f"Bottom {n} — {trait}")
    col2.dataframe(result["low"], use_container_width=True, hide_index=True)
    combined = pd.concat(
        [
            result["high"].assign(Direction=f"Top {n}"),
            result["low"].assign(Direction=f"Bottom {n}"),
        ],
        ignore_index=True,
    )
    csv_bytes = combined.to_csv(index=False).encode("utf-8")
    st.download_button("Download Rankings CSV", csv_bytes, file_name=f"blueberry_rankings_{date.today().isoformat()}.csv", mime="text/csv")


def render_admin_page(data_df: pd.DataFrame, cat_defs_df: pd.DataFrame, defs: dict[str, list[str]]) -> pd.DataFrame:
    st.title("Admin")
    if not st.session_state.sheet_access_ok:
        st.warning("Admin tools are disabled in cache mode because Google Sheets access is not available.")
        render_google_access_panel()
        return data_df
    if not auth_gate():
        return data_df

    st.caption(f"SQLite database last synced {current_db_age_string()}")
    a1, a2 = st.columns(2)
    if a1.button("Reload Data from Google Sheets", use_container_width=True, type="primary"):
        latest = load_long_data_from_sheet()
        db_write(latest)
        clear_data_caches()
        st.session_state.edited_view_df = None
        st.success(f"Reloaded {len(latest):,} rows from Google Sheets.")
        return latest
    if a2.button("Sync Category Definitions → Long Format Data", use_container_width=True):
        updated, summary = sync_category_definitions(data_df, cat_defs_df)
        clear_data_caches()
        st.success(summary)
        return updated

    summary_df = data_df[data_df["Trait_Category"] != TRAIT_CONFIG_CATEGORY].copy() if "Trait_Category" in data_df.columns else data_df.copy()
    col1, col2, col3 = st.columns(3)
    col1.metric("Rows", f"{len(summary_df):,}")
    col2.metric("Germplasm", f"{summary_df['Germplasm_Name'].nunique():,}" if "Germplasm_Name" in summary_df.columns else "0")
    col3.metric("Categories", f"{summary_df['Trait_Category'].nunique():,}" if "Trait_Category" in summary_df.columns else "0")

    with st.expander("Trait Manager", expanded=False):
        trait_config = load_trait_config(data_df)
        categories = sorted(summary_df["Trait_Category"].dropna().astype(str).unique().tolist())
        with st.form("trait_manager_form"):
            trait_name = st.text_input("Trait Name *")
            category_choice = st.selectbox("Category *", categories + ["-- New Category --"] if categories else ["-- New Category --"])
            new_category = st.text_input("New Category Name") if category_choice == "-- New Category --" else ""
            unit = st.text_input("Unit", placeholder="e.g. %, g, count")
            input_type = st.radio("Input Type", ["numeric", "categorical", "text"], horizontal=True)
            min_val = st.text_input("Min") if input_type == "numeric" else ""
            max_val = st.text_input("Max") if input_type == "numeric" else ""
            vocab_col = st.text_input("Definitions column name") if input_type == "categorical" else ""
            vocab_words = st.text_area("Vocabulary words (one per line)") if input_type == "categorical" else ""
            save_trait = st.form_submit_button("Save Trait", use_container_width=True)
        if save_trait:
            category_value = new_category.strip() if category_choice == "-- New Category --" else category_choice
            if not trait_name.strip() or not category_value.strip():
                st.error("Trait Name and Category are required.")
            else:
                if input_type == "categorical" and vocab_col.strip() and vocab_words.strip():
                    add_vocab_column_to_definitions(vocab_col.strip(), [line for line in vocab_words.splitlines() if line.strip()])
                updated = save_trait_config_row(
                    data_df,
                    trait_name.strip(),
                    category_value.strip(),
                    unit.strip() or "text",
                    input_type,
                    min_val,
                    max_val,
                    vocab_col.strip(),
                )
                clear_data_caches()
                st.success(f"Trait '{trait_name.strip()}' saved.")
                return updated
        if not trait_config.empty:
            st.dataframe(trait_config, use_container_width=True, hide_index=True)

    with st.expander("Trait Name Standardisation", expanded=False):
        if st.button("Scan for Non-Standard Names", use_container_width=True):
            name_map = load_trait_name_map()
            hits = scan_nonstandard_trait_names(data_df, name_map)
            st.session_state.trait_name_scan_hits = hits
        hits = st.session_state.trait_name_scan_hits
        if isinstance(hits, pd.DataFrame):
            if hits.empty:
                st.success("All trait names are already standardised.")
            else:
                st.dataframe(hits, use_container_width=True, hide_index=True)
                if st.button("Apply Trait Name Standardisation", use_container_width=True, type="primary"):
                    updated = apply_trait_name_standardisation(data_df, hits)
                    clear_data_caches()
                    st.session_state.trait_name_scan_hits = pd.DataFrame()
                    st.success(f"Standardised {len(hits):,} trait name(s).")
                    return updated

    return data_df


def main() -> None:
    """Load app state, choose a page, and delegate rendering.

    The startup path intentionally prefers the SQLite cache for the main long
    data table and separately loads Google-backed helper sheets. If Google
    access is unavailable, the app remains useful for browsing and charts.
    """
    ensure_session_defaults()
    try:
        data_df = get_base_data()
        trait_config_df = load_trait_config(data_df)
    except Exception as exc:
        st.error(f"Failed to load app data: {exc}")
        st.stop()

    try:
        cat_defs_df = load_category_definitions()
        defs = load_definitions()
        synonyms_df = load_synonyms()
        st.session_state.sheet_access_ok = True
        st.session_state.sheet_access_error = ""
    except Exception as exc:
        st.session_state.sheet_access_ok = False
        st.session_state.sheet_access_error = explain_google_access_error(exc)
        cat_defs_df = fallback_category_definitions(data_df)
        defs = {}
        synonyms_df = pd.DataFrame(columns=["Cross_ID", "Individual_ID", "NC_State_ID", "Cultivar_Name"])

    full_lookup = get_full_trait_lookup(cat_defs_df, trait_config_df)

    with st.sidebar:
        st.title("🫐 Navigation")
        page = st.radio(
            "Go to",
            ["Home", "View / Export", "Input Data", "Visualize Data", "Top 10", "Admin"],
        )
        st.markdown("---")
        st.caption(f"Google Sheet ID: `{SHEET_ID}`")
        st.caption(f"SQLite cache: `{DB_FILE}`")
        st.caption(f"Last local sync: {current_db_age_string()}")
        if not st.session_state.sheet_access_ok:
            st.warning("Read-only cache mode: Google Sheets is unavailable to this Python app.")

    if page == "Home":
        render_home(data_df, cat_defs_df, synonyms_df)
    elif page == "View / Export":
        render_view_export(data_df, cat_defs_df, defs, synonyms_df)
    elif page == "Input Data":
        data_df = render_input_page(data_df, full_lookup, defs)
    elif page == "Visualize Data":
        render_visualize_page(data_df, full_lookup)
    elif page == "Top 10":
        render_top10_page(data_df)
    else:
        data_df = render_admin_page(data_df, cat_defs_df, defs)


if __name__ == "__main__":
    main()
