# =============================================================================
# Container Load Planner — Amazon Direct Import (DI) Compliance Tool
# =============================================================================
#
# GOOGLE CLOUD SERVICE ACCOUNT SETUP (read this before running):
# ---------------------------------------------------------------
# 1. Go to https://console.cloud.google.com/ and create/select a project.
# 2. Enable APIs:
#      - "Google Sheets API"
#      - "Google Drive API"
#    (APIs & Services → Library → search each one → Enable)
# 3. Create a Service Account:
#      IAM & Admin → Service Accounts → "+ Create Service Account"
#      Give it any name → Continue → Role: "Viewer" → Done
# 4. Download the JSON key:
#      Click the service account → Keys tab → Add Key → Create new key → JSON
#      Save the downloaded .json file — you will upload it in the sidebar.
# 5. Share the Google Sheet with the service account's email:
#      Open your Google Sheet → Share → paste the "client_email" value
#      from the JSON file → set role "Viewer" → Send.
#
# FOR STREAMLIT CLOUD DEPLOYMENT (instead of uploading the JSON):
#   Create a file  .streamlit/secrets.toml  with this structure:
#
#   [gcp_service_account]
#   type                        = "service_account"
#   project_id                  = "your-project-id"
#   private_key_id              = "abc123..."
#   private_key                 = "-----BEGIN RSA PRIVATE KEY-----\n...\n-----END RSA PRIVATE KEY-----\n"
#   client_email                = "your-sa@your-project.iam.gserviceaccount.com"
#   client_id                   = "123456789"
#   auth_uri                    = "https://accounts.google.com/o/oauth2/auth"
#   token_uri                   = "https://oauth2.googleapis.com/token"
#   auth_provider_x509_cert_url = "https://www.googleapis.com/oauth2/v1/certs"
#   client_x509_cert_url        = "https://www.googleapis.com/robot/v1/metadata/x509/..."
#
#   Copy every field exactly from the downloaded JSON. Keep the \n escapes
#   inside private_key as literal characters (not real newlines).
# =============================================================================

import io
import pathlib
import json
import math

import gspread
import pandas as pd
import streamlit as st
from google.oauth2.service_account import Credentials

# ---------------------------------------------------------------------------
# Page configuration
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="Container Load Planner",
    page_icon="🚢",
    layout="wide",
)

# ---------------------------------------------------------------------------
# Custom theme — modern logistics look (ocean gradient + glass cards)
# ---------------------------------------------------------------------------
st.markdown(
    """
    <style>
    /* ---------- App background: ocean gradient ---------- */
    .stApp {
        background:
            radial-gradient(1200px 600px at 10% -10%, rgba(14,165,233,0.18), transparent 60%),
            radial-gradient(900px 500px at 90% 0%, rgba(6,182,212,0.18), transparent 55%),
            linear-gradient(180deg, #f1f5f9 0%, #e0f2fe 45%, #f8fafc 100%) fixed;
    }

    /* Top header bar */
    header[data-testid="stHeader"] {
        background: transparent;
        backdrop-filter: blur(8px);
    }

    /* ---------- Main block container — center column ---------- */
    section.main > div.block-container {
        padding-top: 2rem;
        padding-bottom: 4rem;
        max-width: 1400px;
    }

    /* ---------- Page title ---------- */
    h1 {
        font-weight: 800 !important;
        letter-spacing: -0.02em;
        background: linear-gradient(120deg, #0c4a6e 0%, #0ea5e9 50%, #06b6d4 100%);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        background-clip: text;
        padding-bottom: 0.25rem;
    }
    h2, h3 {
        font-weight: 700 !important;
        color: #0f172a;
        letter-spacing: -0.01em;
    }

    /* ---------- Sidebar — frosted glass ---------- */
    section[data-testid="stSidebar"] {
        background: linear-gradient(180deg, rgba(255,255,255,0.85) 0%, rgba(241,245,249,0.85) 100%);
        backdrop-filter: blur(14px);
        border-right: 1px solid rgba(15,23,42,0.06);
    }
    section[data-testid="stSidebar"] h2 {
        color: #0c4a6e;
        font-size: 1.05rem !important;
        text-transform: uppercase;
        letter-spacing: 0.08em;
    }
    section[data-testid="stSidebar"] h3 {
        color: #334155;
        font-size: 0.85rem !important;
        text-transform: uppercase;
        letter-spacing: 0.06em;
        margin-top: 1rem;
    }

    /* ---------- Metric KPI cards ---------- */
    div[data-testid="stMetric"] {
        background: #ffffff;
        border: 1px solid rgba(14,165,233,0.15);
        border-radius: 16px;
        padding: 1rem 1.1rem;
        box-shadow: 0 1px 2px rgba(15,23,42,0.04), 0 6px 20px -8px rgba(14,165,233,0.18);
        transition: transform 0.15s ease, box-shadow 0.15s ease;
    }
    div[data-testid="stMetric"]:hover {
        transform: translateY(-2px);
        box-shadow: 0 1px 2px rgba(15,23,42,0.05), 0 12px 28px -8px rgba(14,165,233,0.30);
    }
    div[data-testid="stMetric"] label {
        color: #64748b !important;
        font-size: 0.78rem !important;
        font-weight: 600 !important;
        text-transform: uppercase;
        letter-spacing: 0.05em;
    }
    div[data-testid="stMetric"] div[data-testid="stMetricValue"] {
        color: #0c4a6e;
        font-weight: 700;
        font-size: 1.6rem !important;
    }

    /* ---------- Buttons (download / generic) ---------- */
    .stDownloadButton button, .stButton > button {
        background: linear-gradient(135deg, #0ea5e9 0%, #0284c7 100%);
        color: white !important;
        border: none;
        border-radius: 12px;
        font-weight: 600;
        padding: 0.6rem 1.2rem;
        box-shadow: 0 4px 14px -2px rgba(14,165,233,0.45);
        transition: all 0.18s ease;
    }
    .stDownloadButton button:hover, .stButton > button:hover {
        transform: translateY(-1px);
        box-shadow: 0 8px 22px -2px rgba(14,165,233,0.55);
        filter: brightness(1.05);
    }

    /* ---------- File uploader ---------- */
    div[data-testid="stFileUploader"] section {
        background: rgba(255,255,255,0.7);
        border: 2px dashed rgba(14,165,233,0.35) !important;
        border-radius: 14px;
        transition: border-color 0.2s ease, background 0.2s ease;
    }
    div[data-testid="stFileUploader"] section:hover {
        background: rgba(255,255,255,0.95);
        border-color: rgba(14,165,233,0.7) !important;
    }

    /* ---------- DataFrames ---------- */
    div[data-testid="stDataFrame"] {
        border-radius: 12px;
        overflow: hidden;
        box-shadow: 0 1px 3px rgba(15,23,42,0.05), 0 4px 16px -6px rgba(15,23,42,0.10);
    }

    /* ---------- Expanders ---------- */
    div[data-testid="stExpander"] {
        background: rgba(255,255,255,0.85);
        border: 1px solid rgba(14,165,233,0.15);
        border-radius: 12px;
        backdrop-filter: blur(6px);
        margin-bottom: 0.5rem;
    }
    div[data-testid="stExpander"] summary {
        font-weight: 600;
        color: #0c4a6e;
    }
    div[data-testid="stExpander"] summary:hover {
        color: #0ea5e9;
    }

    /* ---------- Alerts (info/success/warning/error) ---------- */
    div[data-testid="stAlert"] {
        border-radius: 12px;
        border: none;
        box-shadow: 0 1px 2px rgba(15,23,42,0.04), 0 4px 12px -4px rgba(15,23,42,0.08);
    }

    /* ---------- Progress bars ---------- */
    div[data-testid="stProgress"] > div > div > div {
        background: linear-gradient(90deg, #06b6d4 0%, #0ea5e9 50%, #0284c7 100%);
        border-radius: 999px;
    }
    div[data-testid="stProgress"] > div > div {
        background: rgba(14,165,233,0.10);
        border-radius: 999px;
    }

    /* ---------- Caption under title ---------- */
    div[data-testid="stCaptionContainer"], .stCaption, p[data-testid="stMarkdownContainer"] em {
        color: #475569;
    }

    /* ---------- Dividers ---------- */
    hr {
        border: none;
        height: 1px;
        background: linear-gradient(90deg, transparent, rgba(14,165,233,0.25), transparent);
        margin: 1.5rem 0;
    }

    /* ---------- Radio / selectbox / inputs ---------- */
    div[data-baseweb="select"] > div, .stTextInput input, .stNumberInput input {
        border-radius: 10px !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
MAX_WEIGHT_LBS: float = 44_000.0
LOCAL_CREDS_PATH = pathlib.Path(__file__).parent / "credentials.json"
SHEET_TAB_NAME: str = "ProductData"

# Factory Matrix sheet (Factory → Port + extra context)
DEFAULT_MATRIX_URL: str = (
    "https://docs.google.com/spreadsheets/d/"
    "1IDK2ZepbTgIaUoRwpHaMdKAx2lyrO4E5fI-inGs2BvQ/edit?gid=0"
)
MATRIX_TAB_NAME: str = "Overseas Matrix"

# Column names as they appear in the Google Sheet
SHEET_COL_CASE_PACK = "Case Pack"
SHEET_COL_CBM       = "Master Carton CBM"
SHEET_COL_WEIGHT_KG = "Master Carton Gross Weight (kg)"

REQUIRED_ORDER_COLS   = {"SKU", "Order Qty"}   # "Factory" is optional
REQUIRED_PRODUCT_COLS = {"SKU", SHEET_COL_CASE_PACK, SHEET_COL_CBM, SHEET_COL_WEIGHT_KG}

GSHEETS_SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets.readonly",
    "https://www.googleapis.com/auth/drive.readonly",
]

# ---------------------------------------------------------------------------
# Factory → Shipping Port mapping (fallback)
# At runtime the app loads the live mapping from the Factory Matrix Google
# Sheet (see DEFAULT_MATRIX_URL); this dict is used only as a safety net
# when the sheet can't be reached or a factory isn't listed there.
# ---------------------------------------------------------------------------
FACTORY_PORT_MAP: dict[str, str] = {
    "Tones":                   "Tianjin Xingang",
    "Wangbin":                 "Ningbo",
    "Jinhuan":                 "Ningbo",
    "Nisensi":                 "Ningbo",
    "Yibei":                   "Ningbo",
    "Aijin":                   "Ningbo",
    "Zhile":                   "Ningbo",
    "Kimtoon":                 "Ningbo",
    "Jinlida":                 "Ningbo",
    "XYBP":                    "Ningbo",
    "Easha":                   "Ningbo",
    "Longtai":                 "Ningbo",
    "Rongli (Juxing)":         "Ningbo",
    "Jinda":                   "Ningbo",
    "Winway":                  "Shanghai / Ningbo",
    "EDI":                     "Ningbo",
    "Intco":                   "Qingdao",
    "Rongyue":                 "Tianjin Xingang",
    "Lambert":                 "Yantian",
    "Golden":                  "Shenzhen",
    "Y&J":                     "Ho Chi Minh, VN",
    "Bac Ninh":                "HPH",
    "Concept":                 "Nhava Sheva",
    "Creative Home - Concept": "Nhava Sheva",
    "Antaric - Concept":       "Nhava Sheva",
    "Joece":                   "India",
}
FACTORY_NAMES = sorted(FACTORY_PORT_MAP.keys())

# ---------------------------------------------------------------------------
# Title
# ---------------------------------------------------------------------------
st.markdown(
    """
    <div style="
        background: linear-gradient(135deg, rgba(255,255,255,0.85) 0%, rgba(224,242,254,0.85) 100%);
        border: 1px solid rgba(14,165,233,0.18);
        border-radius: 20px;
        padding: 1.6rem 2rem;
        margin-bottom: 1.5rem;
        backdrop-filter: blur(10px);
        box-shadow: 0 4px 24px -8px rgba(14,165,233,0.25);
    ">
        <div style="display:flex; align-items:center; gap:1rem;">
            <div style="font-size:2.6rem; line-height:1;">🚢</div>
            <div>
                <div style="
                    font-size:2rem; font-weight:800; letter-spacing:-0.02em;
                    background: linear-gradient(120deg,#0c4a6e 0%,#0ea5e9 55%,#06b6d4 100%);
                    -webkit-background-clip:text; -webkit-text-fill-color:transparent;
                    background-clip:text; line-height:1.1;
                ">Container Load Planner</div>
                <div style="color:#475569; font-size:0.95rem; margin-top:0.15rem;">
                    Amazon Direct Import (DI) &nbsp;·&nbsp; 40′HC Compliance &nbsp;·&nbsp; Factory + Port Optimization
                </div>
            </div>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

# =============================================================================
# SIDEBAR — Configuration
# =============================================================================
with st.sidebar:
    st.header("⚙️ Configuration")

    # --- Google Sheet URL ------------------------------------------------
    sheet_url = st.text_input(
        "Google Sheet URL",
        value="https://docs.google.com/spreadsheets/d/1TQsWr2IHBG0RD3yTYqfKDDFnrPDTLNRgFq3cMnEmUA8/edit",
        help="Paste the full URL of your productData Google Sheet.",
    )

    # --- Credentials source ----------------------------------------------
    st.subheader("Google Credentials")

    _default_cred_idx = 0 if LOCAL_CREDS_PATH.exists() else 1
    cred_source = st.radio(
        "Credential Source",
        [
            "Local file (credentials.json)",
            "Upload JSON file",
            "Use st.secrets (Streamlit Cloud)",
        ],
        index=_default_cred_idx,
        help=(
            "Local file → place your JSON key as 'credentials.json' next to app.py — "
            "no upload needed ever again.\n"
            "Upload → select the file manually each session.\n"
            "Streamlit Cloud → configure .streamlit/secrets.toml."
        ),
    )

    if cred_source == "Local file (credentials.json)":
        if LOCAL_CREDS_PATH.exists():
            st.success("✅ credentials.json found — ready to connect.")
        else:
            st.warning(
                f"⚠️ No `credentials.json` found in the app folder.\n\n"
                f"Copy your service account JSON file to:\n`{LOCAL_CREDS_PATH}`"
            )

    uploaded_creds_file = None
    if cred_source == "Upload JSON file":
        uploaded_creds_file = st.file_uploader(
            "Service Account JSON",
            type=["json"],
            help="The .json key file downloaded from Google Cloud Console.",
        )

    # --- Volume optimization target --------------------------------------
    st.subheader("Volume Optimization Target")
    volume_option = st.radio(
        "Container Fill Target",
        options=["CY Minimum (61 CBM)", "CFS Target (66 CBM)"],
        index=0,
    )
    max_cbm: float = 61.0 if "61" in volume_option else 66.0

    # --- Factory consolidation behavior ----------------------------------
    st.subheader("Factory Consolidation")
    consolidate_below_pct: int = st.slider(
        "Consolidate leftover when previous container is below % full",
        min_value=0, max_value=100, value=40, step=5,
        help=(
            "Within a shipping port, factories are packed one-by-one (largest "
            "first). When a factory finishes, if its last container is under "
            "this fill level, the next factory shares it to soak up leftover "
            "space. Otherwise that container is sealed and a fresh one opens.\n\n"
            "• 0%   → strict per-factory (never share)\n"
            "• 40%  → default (consolidate small leftovers only)\n"
            "• 100% → maximum consolidation (legacy per-port behavior)"
        ),
    )
    consolidate_below: float = consolidate_below_pct / 100.0

    merge_under_pct: int = st.slider(
        "Merge containers under % full",
        min_value=0, max_value=100, value=30, step=5,
        help=(
            "Post-process: after initial packing, any container below this "
            "fill level has its cartons redistributed into other containers "
            "at the same port (if room exists). Eliminates wasteful near-empty "
            "containers like a small factory ending up alone in its own slot.\n\n"
            "• 0%   → no post-merge (legacy behavior)\n"
            "• 30%  → default (clean up clearly wasteful containers)\n"
            "• 50%+ → aggressive merging, more factory mixing"
        ),
    )
    merge_under: float = merge_under_pct / 100.0

    # --- Factory matrix sheet --------------------------------------------
    st.subheader("Factory Matrix Sheet")
    matrix_sheet_url = st.text_input(
        "Factory Matrix URL",
        value=DEFAULT_MATRIX_URL,
        help=(
            "Google Sheet with Factory → Shipping Port mapping (tab: "
            f"'{MATRIX_TAB_NAME}'). Loaded at runtime; the hardcoded "
            "FACTORY_PORT_MAP is used only as a fallback."
        ),
    )

    st.divider()
    st.info(
        f"**Max Volume:** {max_cbm} CBM  \n"
        f"**Max Weight:** {MAX_WEIGHT_LBS:,.0f} lbs"
    )

    # --- Factory → Port reference ----------------------------------------
    # NB: this expander shows the hardcoded fallback only. After the matrix
    # sheet loads, the active map (sheet + fallback) is shown lower in the
    # main panel.
    st.divider()
    st.subheader("🏭 Fallback Factory → Port Map")
    with st.expander("View hardcoded fallback", expanded=False):
        st.dataframe(
            pd.DataFrame(
                [(f, p) for f, p in FACTORY_PORT_MAP.items()],
                columns=["Factory", "Shipping Port"],
            ),
            hide_index=True,
            use_container_width=True,
        )

# =============================================================================
# HELPER FUNCTIONS
# =============================================================================


def _resolve_credentials() -> str | None:
    """
    Return the service-account credentials as a JSON string, or None if
    the user hasn't provided them yet.
    """
    if cred_source == "Local file (credentials.json)":
        if not LOCAL_CREDS_PATH.exists():
            return None
        return LOCAL_CREDS_PATH.read_text(encoding="utf-8")

    if cred_source == "Upload JSON file":
        if uploaded_creds_file is None:
            return None
        return uploaded_creds_file.read().decode("utf-8")

    # st.secrets path
    if "gcp_service_account" not in st.secrets:
        st.error(
            "No `gcp_service_account` key found in st.secrets. "
            "Configure .streamlit/secrets.toml or switch to JSON upload."
        )
        return None
    return json.dumps(dict(st.secrets["gcp_service_account"]))


@st.cache_data(ttl=300, show_spinner="Fetching product master data from Google Sheets…")
def load_product_data(sheet_url: str, creds_json: str) -> pd.DataFrame:
    """
    Authenticate with the service account and pull the ProductData worksheet.
    Uses get_all_values() to avoid crashing on duplicate column headers.
    Result is cached for 5 minutes.
    """
    creds_dict = json.loads(creds_json)
    creds = Credentials.from_service_account_info(creds_dict, scopes=GSHEETS_SCOPES)
    client = gspread.authorize(creds)

    spreadsheet = client.open_by_url(sheet_url)
    try:
        worksheet = spreadsheet.worksheet(SHEET_TAB_NAME)
    except gspread.WorksheetNotFound:
        worksheet = spreadsheet.get_worksheet(0)

    all_values = worksheet.get_all_values()
    if not all_values:
        return pd.DataFrame()

    # De-duplicate column headers by appending _1, _2 … where needed
    raw_headers = [c.strip() for c in all_values[0]]
    seen: dict = {}
    headers: list = []
    for h in raw_headers:
        if h in seen:
            seen[h] += 1
            headers.append(f"{h}_{seen[h]}")
        else:
            seen[h] = 0
            headers.append(h)

    return pd.DataFrame(all_values[1:], columns=headers)


@st.cache_data(ttl=300, show_spinner="Loading factory → port matrix…")
def load_factory_matrix(matrix_url: str, creds_json: str) -> pd.DataFrame:
    """
    Load the Factory Matrix sheet (Factory, Country, Shipping Port, Region/City).
    Filters out blank rows and rows tagged "no business". Cached 5 min.
    """
    creds_dict = json.loads(creds_json)
    creds = Credentials.from_service_account_info(creds_dict, scopes=GSHEETS_SCOPES)
    client = gspread.authorize(creds)
    spreadsheet = client.open_by_url(matrix_url)
    try:
        ws = spreadsheet.worksheet(MATRIX_TAB_NAME)
    except gspread.WorksheetNotFound:
        ws = spreadsheet.get_worksheet(0)

    rows = ws.get_all_values()
    if not rows:
        return pd.DataFrame()

    headers = [h.strip() for h in rows[0]]
    df = pd.DataFrame(rows[1:], columns=headers)

    wanted = ["Factory", "Country", "Shipping Port", "Region/City"]
    keep = [c for c in wanted if c in df.columns]
    df = df[keep].copy()

    for c in keep:
        df[c] = df[c].astype(str).str.strip()

    df = df[df["Factory"] != ""]
    df = df[~df["Factory"].str.lower().isin({"nan", "none"})]
    # Filter rows explicitly marked as inactive
    df = df[~df["Factory"].str.contains("no business", case=False, na=False)]

    return df.reset_index(drop=True)


def build_factory_port_map(
    matrix_df: pd.DataFrame,
    fallback: dict[str, str],
) -> dict[str, str]:
    """Overlay the sheet mapping on top of the hardcoded fallback dict."""
    merged_map = dict(fallback)
    if matrix_df.empty or "Shipping Port" not in matrix_df.columns:
        return merged_map
    for _, row in matrix_df.iterrows():
        factory = row["Factory"]
        port    = row.get("Shipping Port", "")
        if factory and port and port.lower() not in {"nan", ""}:
            merged_map[factory] = port
    return merged_map


def load_order_file(file) -> pd.DataFrame:
    """Parse the uploaded CSV or Excel order file into a DataFrame."""
    if file.name.lower().endswith(".csv"):
        df = pd.read_csv(file)
    else:
        df = pd.read_excel(file, engine="openpyxl")
    df.columns = [c.strip() for c in df.columns]
    return df


# =============================================================================
# Bin-packing engine
#
# Optimisations in play:
#   1. FFD (First-Fit Decreasing) — within each factory, cartons are sorted by
#      CBM descending before placement.
#   2. Best-Fit across all open containers at the port — each carton checks
#      every open container and goes into the one with the tightest fit,
#      preferring same-factory containers first. Eliminates the "stranded
#      leftover" problem of pure sequential First-Fit.
#   3. Undersized-container merge pass — after initial packing, any container
#      below `merge_under` utilisation has its cartons redistributed into
#      other containers at the same port (best-fit). Fixes cases like a
#      small factory ending up with its own near-empty container.
# =============================================================================


def _expand_to_unit_cartons(rows: pd.DataFrame) -> list[dict]:
    """Expand row-level data into a list of individual cartons (FFD-sorted)."""
    cartons: list[dict] = []
    for _, row in rows.iterrows():
        for _ in range(int(row["Carton Count"])):
            cartons.append({
                "factory": str(row["Factory"]),
                "sku":     str(row["SKU"]),
                "cbm":     float(row["Carton CBM"]),
                "wt":      float(row["Carton Weight (lbs)"]),
                "units":   int(row["Units per Carton"]),
            })
    cartons.sort(key=lambda c: c["cbm"], reverse=True)
    return cartons


def _new_container(cnum: int, primary_factory: str) -> dict:
    return {
        "cnum":    cnum,
        "primary": primary_factory,
        "cbm":     0.0,
        "wt":      0.0,
        "slots":   {},  # (factory, sku) → aggregated slot dict
    }


def _add_carton(container: dict, carton: dict) -> None:
    """Place one unit-carton into a container (mutates)."""
    key = (carton["factory"], carton["sku"])
    s = container["slots"].get(key)
    if s is None:
        s = {
            "factory": carton["factory"],
            "sku":     carton["sku"],
            "cartons": 0,
            "units":   0,
            "cbm":     0.0,
            "wt":      0.0,
        }
        container["slots"][key] = s
    s["cartons"] += 1
    s["units"]   += carton["units"]
    s["cbm"]     += carton["cbm"]
    s["wt"]      += carton["wt"]
    container["cbm"] += carton["cbm"]
    container["wt"]  += carton["wt"]


def _best_fit_target(
    carton: dict,
    containers: list[dict],
    max_cbm: float,
    max_weight: float,
    consolidate_below: float,
) -> dict | None:
    """
    Find the best existing container for this carton.

    Pass 1: containers whose primary factory == carton's factory and have room.
            Best-fit = container with the least remaining CBM that still fits.
    Pass 2: cross-factory containers whose utilisation is below
            `consolidate_below` (i.e. mostly empty) and have room.

    Returns the chosen container or None if no fit.
    """
    cbm, wt = carton["cbm"], carton["wt"]
    factory = carton["factory"]

    same: list[dict] = []
    cross: list[dict] = []
    for c in containers:
        if c["cbm"] + cbm > max_cbm or c["wt"] + wt > max_weight:
            continue
        if c["primary"] == factory:
            same.append(c)
        else:
            util = c["cbm"] / max_cbm if max_cbm > 0 else 0.0
            if util < consolidate_below:
                cross.append(c)

    if same:
        return min(same, key=lambda c: max_cbm - c["cbm"])
    if cross:
        return min(cross, key=lambda c: max_cbm - c["cbm"])
    return None


def _merge_undersized(
    containers: list[dict],
    max_cbm: float,
    max_weight: float,
    merge_under: float,
) -> list[dict]:
    """
    Post-process: redistribute cartons from containers under `merge_under`
    utilisation into other containers at the same port. Iterates: smallest
    first, attempts full evacuation; if all cartons can be relocated
    (best-fit), the tiny container is deleted. Stops when no further merges
    are possible.
    """
    if merge_under <= 0 or len(containers) < 2:
        return containers

    while True:
        candidates = [c for c in containers if c["cbm"] / max_cbm < merge_under]
        if not candidates:
            break
        candidates.sort(key=lambda c: c["cbm"])  # smallest first

        merged_one = False
        for tiny in candidates:
            others = [c for c in containers if c is not tiny]

            # Expand tiny's slots into unit cartons (FFD)
            tiny_cartons: list[dict] = []
            for s in tiny["slots"].values():
                qty = s["cartons"]
                if qty == 0:
                    continue
                cbm_each = s["cbm"] / qty
                wt_each  = s["wt"]  / qty
                units_each = s["units"] // qty if qty else 0
                for _ in range(qty):
                    tiny_cartons.append({
                        "factory": s["factory"], "sku": s["sku"],
                        "cbm": cbm_each, "wt": wt_each, "units": units_each,
                    })
            tiny_cartons.sort(key=lambda c: c["cbm"], reverse=True)

            # Simulate redistribution to verify ALL cartons can be relocated
            sim = [{"cbm": c["cbm"], "wt": c["wt"], "idx": i}
                   for i, c in enumerate(others)]
            plan: list[tuple[int, dict]] = []
            ok = True
            for carton in tiny_cartons:
                cands = [s for s in sim
                         if s["cbm"] + carton["cbm"] <= max_cbm
                         and s["wt"] + carton["wt"] <= max_weight]
                if not cands:
                    ok = False
                    break
                target = min(cands, key=lambda s: max_cbm - s["cbm"])
                target["cbm"] += carton["cbm"]
                target["wt"]  += carton["wt"]
                plan.append((target["idx"], carton))

            if ok and plan:
                # Commit
                for idx, carton in plan:
                    _add_carton(others[idx], carton)
                containers.remove(tiny)
                merged_one = True
                break  # restart outer loop to re-evaluate

        if not merged_one:
            break

    return containers


def _emit_manifest_rows(
    containers: list[dict],
    port: str,
) -> list[dict]:
    """Convert container dicts into flat manifest rows."""
    rows: list[dict] = []
    for c in sorted(containers, key=lambda c: c["cnum"]):
        for s in c["slots"].values():
            rows.append({
                "Container Number":          c["cnum"],
                "Shipping Port":             port,
                "Factory":                   s["factory"],
                "SKU":                       s["sku"],
                "Carton Qty Loaded":         s["cartons"],
                "Units Loaded":              s["units"],
                "CBM Contribution":          s["cbm"],
                "Weight Contribution (lbs)": s["wt"],
            })
    return rows


def run_grouped_bin_packing(
    merged: pd.DataFrame,
    max_cbm: float,
    max_weight: float,
    consolidate_below: float = 0.40,
    merge_under: float = 0.30,
) -> pd.DataFrame:
    """
    Hybrid Factory + Port bin-packing with FFD + Best-Fit + Merge-pass.

    For each Shipping Port:
      1. Factories sorted by total CBM descending (largest first)
      2. Within a factory, cartons are sorted by CBM descending (FFD)
      3. Each carton is placed via best-fit into existing open containers:
         - first into containers whose primary factory matches
         - then into cross-factory containers below `consolidate_below`
         - else a new container is opened (this factory becomes its primary)
      4. After all factories at the port are packed, undersized containers
         (below `merge_under` utilisation) are evacuated if possible.

    Container numbers are then renumbered globally to stay contiguous.
    """
    if "Shipping Port" not in merged.columns or merged["Shipping Port"].isna().all():
        merged = merged.assign(**{"Shipping Port": "Unknown"})

    port_results: list[tuple[str, list[dict]]] = []  # (port, [containers])
    next_cnum = 1

    for port in sorted(merged["Shipping Port"].dropna().unique()):
        port_rows = merged[merged["Shipping Port"] == port].copy()
        if port_rows.empty:
            continue

        # Order factories by total CBM descending
        port_rows["_carton_vol"] = port_rows["Carton Count"] * port_rows["Carton CBM"]
        factory_order = (
            port_rows.groupby("Factory")["_carton_vol"].sum()
            .sort_values(ascending=False).index.tolist()
        )
        port_rows = port_rows.drop(columns="_carton_vol")

        containers: list[dict] = []

        for factory in factory_order:
            f_rows = port_rows[port_rows["Factory"] == factory]
            if f_rows.empty:
                continue
            cartons = _expand_to_unit_cartons(f_rows)

            for carton in cartons:
                target = _best_fit_target(
                    carton, containers, max_cbm, max_weight, consolidate_below,
                )
                if target is None:
                    target = _new_container(next_cnum, factory)
                    next_cnum += 1
                    containers.append(target)
                _add_carton(target, carton)

        # Post-process: merge undersized containers
        containers = _merge_undersized(containers, max_cbm, max_weight, merge_under)

        port_results.append((port, containers))

    # Renumber globally so numbering stays contiguous after merges
    all_rows: list[dict] = []
    next_global = 1
    for port, containers in port_results:
        for c in sorted(containers, key=lambda c: c["cnum"]):
            c["cnum"] = next_global
            next_global += 1
        all_rows.extend(_emit_manifest_rows(containers, port))

    if not all_rows:
        return pd.DataFrame()

    df = pd.DataFrame(all_rows)
    df["CBM Contribution"]          = df["CBM Contribution"].round(4)
    df["Weight Contribution (lbs)"] = df["Weight Contribution (lbs)"].round(2)
    df = df.sort_values(["Container Number", "Factory", "SKU"]).reset_index(drop=True)

    cols = df.columns.tolist()
    cols.insert(1, cols.pop(cols.index("Shipping Port")))
    return df[cols]


def build_container_summary(manifest_df: pd.DataFrame) -> pd.DataFrame:
    """Roll up per-container totals. Includes Shipping Port and Factories columns."""
    container_ports = (
        manifest_df.groupby("Container Number")["Shipping Port"]
        .first()
        .reset_index()
    )
    container_factories = (
        manifest_df.groupby("Container Number")["Factory"]
        .apply(lambda s: ", ".join(sorted(s[s.notna() & (s != "")].unique())))
        .reset_index()
        .rename(columns={"Factory": "Factories"})
    )

    summary = (
        manifest_df.groupby("Container Number", as_index=False)
        .agg(
            **{
                "Total Cartons":      ("Carton Qty Loaded", "sum"),
                "Total Units":        ("Units Loaded", "sum"),
                "Total CBM":          ("CBM Contribution", "sum"),
                "Total Weight (lbs)": ("Weight Contribution (lbs)", "sum"),
            }
        )
    )

    summary = summary.merge(container_ports,    on="Container Number")
    summary = summary.merge(container_factories, on="Container Number")
    summary["Total CBM"]          = summary["Total CBM"].round(4)
    summary["Total Weight (lbs)"] = summary["Total Weight (lbs)"].round(2)
    summary["Volume Utilization"] = (
        (summary["Total CBM"] / max_cbm * 100).round(1).astype(str) + "%"
    )
    summary["Weight Utilization"] = (
        (summary["Total Weight (lbs)"] / MAX_WEIGHT_LBS * 100).round(1).astype(str) + "%"
    )

    ordered_cols = [
        "Container Number", "Shipping Port", "Factories",
        "Total Cartons", "Total Units", "Total CBM",
        "Total Weight (lbs)", "Volume Utilization", "Weight Utilization",
    ]
    summary = summary[[c for c in ordered_cols if c in summary.columns]]
    summary.rename(columns={"Container Number": "Container #"}, inplace=True)
    return summary


def build_export_df(manifest_df: pd.DataFrame) -> pd.DataFrame:
    """
    Build an export-friendly DataFrame that interleaves a TOTAL row after
    each container's SKU lines. Includes Shipping Port and Factory columns.
    """
    chunks: list = []
    for cnum in sorted(manifest_df["Container Number"].unique()):
        rows = manifest_df[manifest_df["Container Number"] == cnum].copy()
        port = rows["Shipping Port"].iloc[0] if "Shipping Port" in rows.columns else ""
        chunks.append(rows)
        totals = pd.DataFrame([{
            "Container Number":          cnum,
            "Shipping Port":             port,
            "Factory":                   "─── CONTAINER TOTAL ───",
            "SKU":                       "",
            "Carton Qty Loaded":         rows["Carton Qty Loaded"].sum(),
            "Units Loaded":              rows["Units Loaded"].sum(),
            "CBM Contribution":          round(rows["CBM Contribution"].sum(), 4),
            "Weight Contribution (lbs)": round(rows["Weight Contribution (lbs)"].sum(), 2),
        }])
        chunks.append(totals)
    return pd.concat(chunks, ignore_index=True)


# =============================================================================
# MAIN — Order File Upload
# =============================================================================
st.header("📂 Step 1 — Upload Your Order File")

order_file = st.file_uploader(
    "Upload Order CSV or Excel (.xlsx)",
    type=["csv", "xlsx"],
    help=(
        "Required columns: 'SKU', 'Order Qty'.  "
        "Optional: 'Factory' — if absent, you will be asked to select it below."
    ),
)

if order_file is None:
    st.info("👈 Configure credentials in the sidebar, then upload your order file above to begin.")
    with st.expander("📋 Expected File Formats — click to preview"):
        c1, c2 = st.columns(2)
        with c1:
            st.subheader("Order File")
            st.dataframe(
                pd.DataFrame({
                    "SKU":       ["SKU-001", "SKU-002", "SKU-003"],
                    "Order Qty": [500, 1200, 300],
                    "Factory":   ["Wangbin", "Kimtoon", "Wangbin"],
                }),
                hide_index=True,
            )
            st.caption("'Factory' column is optional — you can assign it below if missing.")
        with c2:
            st.subheader("ProductData Sheet (Google Sheets)")
            st.dataframe(
                pd.DataFrame({
                    "SKU":                             ["SKU-001", "SKU-002", "SKU-003"],
                    "Case Pack":                       [12, 6, 24],
                    "Master Carton CBM":               [0.08, 0.12, 0.05],
                    "Master Carton Gross Weight (kg)": [11.3, 18.1, 8.4],
                }),
                hide_index=True,
            )
    st.stop()

# =============================================================================
# MAIN — Processing pipeline (runs once an order file is uploaded)
# =============================================================================

# 1. Resolve credentials -------------------------------------------------
creds_json = _resolve_credentials()
if creds_json is None:
    st.warning("⬅️ Please provide your Google Service Account credentials in the sidebar.")
    st.stop()

# 2. Load product master data from Google Sheets -------------------------
try:
    product_df = load_product_data(sheet_url, creds_json)
except Exception as exc:
    st.error(f"❌ Could not connect to Google Sheets: {exc}")
    st.stop()

st.success(f"✅ Loaded **{len(product_df):,}** SKU records from *{SHEET_TAB_NAME}* sheet.")

# 2b. Load Factory Matrix (Factory → Port + Country + Region) -----------
matrix_df: pd.DataFrame = pd.DataFrame()
try:
    matrix_df = load_factory_matrix(matrix_sheet_url, creds_json)
except Exception as exc:
    st.warning(
        f"⚠️ Could not load Factory Matrix sheet — falling back to hardcoded map. "
        f"Error: {exc}"
    )

active_factory_port_map = build_factory_port_map(matrix_df, FACTORY_PORT_MAP)
active_factory_names = sorted(active_factory_port_map.keys())

if not matrix_df.empty:
    st.success(
        f"✅ Loaded **{len(matrix_df)}** factory records from *{MATRIX_TAB_NAME}* "
        f"(active map: {len(active_factory_port_map)} factories)."
    )

# 3. Load & validate order file ------------------------------------------
order_df = load_order_file(order_file)

missing_order_cols   = REQUIRED_ORDER_COLS   - set(order_df.columns)
missing_product_cols = REQUIRED_PRODUCT_COLS - set(product_df.columns)

if missing_order_cols:
    st.error(f"❌ Order file is missing required columns: **{missing_order_cols}**")
    st.stop()
if missing_product_cols:
    st.error(f"❌ ProductData sheet is missing required columns: **{missing_product_cols}**")
    st.stop()

# 3b. Handle Factory column ---------------------------------------------
# If the order file has a Factory column → use it.
# Otherwise ask the user to pick a factory for the whole batch.
has_factory_col = "Factory" in order_df.columns

if not has_factory_col:
    st.info(
        "ℹ️ Your order file does not include a **Factory** column.  "
        "Select the factory for this order below — all SKUs will be assigned to it."
    )
    selected_factory = st.selectbox(
        "Select Factory for this order",
        options=active_factory_names,
        help=(
            "All SKUs in this upload will be assigned to the selected factory "
            "and routed through its shipping port."
        ),
    )
    if selected_factory:
        order_df["Factory"] = selected_factory
        port_for_selected = active_factory_port_map.get(selected_factory, "Unknown")
        st.success(
            f"✅ All SKUs assigned to **{selected_factory}** "
            f"→ Shipping Port: **{port_for_selected}**"
        )
    else:
        st.warning("Please select a factory to continue.")
        st.stop()

# 4. Merge order with product master -------------------------------------
merge_cols = ["SKU", "Order Qty", "Factory"]
merged = pd.merge(
    order_df[[c for c in merge_cols if c in order_df.columns]],
    product_df[list(REQUIRED_PRODUCT_COLS)],
    on="SKU",
    how="left",
)

unmatched_skus = merged[merged[SHEET_COL_CBM].isna()]["SKU"].tolist()
if unmatched_skus:
    st.warning(
        f"⚠️ The following SKUs were **not found** in ProductData and will be skipped: "
        f"`{'`, `'.join(map(str, unmatched_skus))}`"
    )
    merged = merged.dropna(subset=[SHEET_COL_CBM])

if merged.empty:
    st.error("No matched SKUs remain after the merge. Verify SKUs exist in the ProductData sheet.")
    st.stop()

# 5. Coerce numeric types ------------------------------------------------
for col in ["Order Qty", SHEET_COL_CASE_PACK]:
    merged[col] = pd.to_numeric(merged[col], errors="coerce").fillna(0).astype(int)
for col in [SHEET_COL_CBM, SHEET_COL_WEIGHT_KG]:
    merged[col] = pd.to_numeric(merged[col], errors="coerce").fillna(0.0)

# Convert kg → lbs
KG_TO_LBS = 2.20462
merged["Carton Weight (lbs)"] = (merged[SHEET_COL_WEIGHT_KG] * KG_TO_LBS).round(2)

# Normalise column names
merged = merged.rename(columns={
    SHEET_COL_CASE_PACK: "Units per Carton",
    SHEET_COL_CBM:       "Carton CBM",
})

# 6. Map Factory → Shipping Port (active map = sheet ⊕ fallback) --------
unmapped = [f for f in merged["Factory"].unique() if f not in active_factory_port_map]
if unmapped:
    st.warning(
        f"⚠️ These factories are not in the port mapping and will be grouped "
        f"under **'Unknown'**: {', '.join(f'`{f}`' for f in unmapped)}"
    )
merged["Shipping Port"] = merged["Factory"].map(active_factory_port_map).fillna("Unknown")

# Enrich with Country / Region from the matrix sheet (display only)
if not matrix_df.empty:
    enrich_cols = [c for c in ["Factory", "Country", "Region/City"] if c in matrix_df.columns]
    if len(enrich_cols) > 1:
        merged = merged.merge(
            matrix_df[enrich_cols].drop_duplicates("Factory"),
            on="Factory", how="left",
        )

# 7. Carton count (ceiling division) ------------------------------------
merged["Carton Count"] = merged.apply(
    lambda r: math.ceil(r["Order Qty"] / r["Units per Carton"])
    if r["Units per Carton"] > 0
    else 0,
    axis=1,
)

with st.expander("🔍 Merged Order Data (with carton counts) — click to expand", expanded=False):
    st.dataframe(merged.reset_index(drop=True), use_container_width=True, hide_index=True)

# =============================================================================
# MAIN — Grouped Bin Packing & Results
# =============================================================================
st.header("📦 Step 2 — Load Plan")

with st.spinner("Running hybrid Factory + Port bin-packing…"):
    manifest_df = run_grouped_bin_packing(
        merged,
        max_cbm=max_cbm,
        max_weight=MAX_WEIGHT_LBS,
        consolidate_below=consolidate_below,
        merge_under=merge_under,
    )

if manifest_df.empty:
    st.warning("Manifest is empty — check that order quantities and product dimensions are non-zero.")
    st.stop()

summary_df = build_container_summary(manifest_df)

# --- Top-level KPI metrics -------------------------------------------
total_containers = manifest_df["Container Number"].nunique()
shipment_groups  = manifest_df["Shipping Port"].nunique()
grand_cbm        = manifest_df["CBM Contribution"].sum()
grand_weight     = manifest_df["Weight Contribution (lbs)"].sum()
total_cartons    = int(manifest_df["Carton Qty Loaded"].sum())
total_units      = int(manifest_df["Units Loaded"].sum())

k1, k2, k3, k4, k5, k6 = st.columns(6)
k1.metric("🚢 Containers Required", f"{total_containers}")
k2.metric("🗺️ Shipment Groups",     f"{shipment_groups}",
          help="Number of distinct shipping ports in this plan")
k3.metric("📦 Total Cartons",       f"{total_cartons:,}")
k4.metric("🔢 Total Units",         f"{total_units:,}")
k5.metric("📐 Grand Total Volume",  f"{grand_cbm:,.3f} CBM")
k6.metric("⚖️ Grand Total Weight",  f"{grand_weight:,.0f} lbs")

st.divider()

# --- Container summary table -----------------------------------------
st.subheader("Container Summary")
st.dataframe(summary_df, use_container_width=True, hide_index=True)

st.divider()

# --- Detailed manifest grouped by Port → Container -------------------
st.subheader("Detailed Load Manifest")

DETAIL_COLS = [
    "Container Number",
    "Shipping Port",
    "Factory",
    "SKU",
    "Carton Qty Loaded",
    "Units Loaded",
    "CBM Contribution",
    "Weight Contribution (lbs)",
]

for port in sorted(manifest_df["Shipping Port"].unique()):
    port_data        = manifest_df[manifest_df["Shipping Port"] == port]
    port_containers  = sorted(port_data["Container Number"].unique())
    port_factories   = ", ".join(sorted(port_data["Factory"].dropna().unique()))
    port_total_cbm   = port_data["CBM Contribution"].sum()

    st.markdown(
        f"### 🚢 Port: **{port}** &nbsp;&nbsp;│&nbsp;&nbsp;"
        f" {len(port_containers)} container(s) &nbsp;│&nbsp;"
        f" Factories: {port_factories}"
    )

    for cnum in port_containers:
        rows   = manifest_df[manifest_df["Container Number"] == cnum]
        c_cbm  = rows["CBM Contribution"].sum()
        c_wt   = rows["Weight Contribution (lbs)"].sum()
        cbm_pct = c_cbm  / max_cbm        * 100
        wt_pct  = c_wt   / MAX_WEIGHT_LBS * 100

        label = (
            f"📦 Container {cnum}  │  "
            f"{c_cbm:.3f} CBM ({cbm_pct:.1f}% full)  │  "
            f"{c_wt:,.0f} lbs ({wt_pct:.1f}% of max)"
        )

        with st.expander(label, expanded=(cnum <= 2)):
            col_cbm, col_wt = st.columns(2)
            col_cbm.progress(
                min(cbm_pct / 100, 1.0),
                text=f"Volume: {c_cbm:.3f} / {max_cbm} CBM",
            )
            col_wt.progress(
                min(wt_pct / 100, 1.0),
                text=f"Weight: {c_wt:,.0f} / {MAX_WEIGHT_LBS:,.0f} lbs",
            )
            st.dataframe(
                rows[[c for c in DETAIL_COLS if c in rows.columns]].reset_index(drop=True),
                use_container_width=True,
                hide_index=True,
            )

st.divider()

# --- Download -------------------------------------------------------
st.subheader("⬇️ Download Load Plan")

export_df  = build_export_df(manifest_df)
csv_bytes  = export_df.to_csv(index=False).encode("utf-8")

st.download_button(
    label="📥 Download Load Plan as CSV",
    data=csv_bytes,
    file_name="container_load_plan.csv",
    mime="text/csv",
    use_container_width=True,
)
