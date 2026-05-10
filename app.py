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
# Constants
# ---------------------------------------------------------------------------
MAX_WEIGHT_LBS: float = 44_000.0

# Path to a credentials file placed alongside app.py (used by the auto-load option)
LOCAL_CREDS_PATH = pathlib.Path(__file__).parent / "credentials.json"
SHEET_TAB_NAME: str = "ProductData"

# Column names as they appear in the Google Sheet
SHEET_COL_CASE_PACK      = "Case Pack"
SHEET_COL_CBM            = "Master Carton CBM"
SHEET_COL_WEIGHT_KG      = "Master Carton Gross Weight (kg)"

REQUIRED_ORDER_COLS = {"SKU", "Order Qty"}
REQUIRED_PRODUCT_COLS = {"SKU", SHEET_COL_CASE_PACK, SHEET_COL_CBM, SHEET_COL_WEIGHT_KG}

GSHEETS_SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets.readonly",
    "https://www.googleapis.com/auth/drive.readonly",
]

# ---------------------------------------------------------------------------
# Title
# ---------------------------------------------------------------------------
st.title("🚢 Container Load Planner")
st.caption("Amazon Direct Import (DI) — 40′HC Container Compliance Tool")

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

    # Auto-select local file option if credentials.json already exists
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
            st.success(f"✅ credentials.json found — ready to connect.")
        else:
            st.warning(
                f"⚠️ No `credentials.json` found in the app folder.\n\n"
                f"Copy your service account JSON file to:\n"
                f"`{LOCAL_CREDS_PATH}`"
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

    st.divider()
    st.info(
        f"**Max Volume:** {max_cbm} CBM  \n"
        f"**Max Weight:** {MAX_WEIGHT_LBS:,.0f} lbs"
    )

# =============================================================================
# HELPER FUNCTIONS
# =============================================================================


def _resolve_credentials() -> str | None:
    """
    Return the service-account credentials as a JSON string, or None if
    the user hasn't provided them yet. Shows UI warnings as needed.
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
    Authenticate with the service account and pull the productData worksheet.
    Result is cached for 5 minutes (ttl=300) to avoid hammering the Sheets API.
    """
    creds_dict = json.loads(creds_json)
    creds = Credentials.from_service_account_info(creds_dict, scopes=GSHEETS_SCOPES)
    client = gspread.authorize(creds)

    spreadsheet = client.open_by_url(sheet_url)
    try:
        worksheet = spreadsheet.worksheet(SHEET_TAB_NAME)
    except gspread.WorksheetNotFound:
        # Graceful fallback: use first tab and warn later
        worksheet = spreadsheet.get_worksheet(0)

    # Use get_all_values() instead of get_all_records() so that sheets with
    # duplicate column headers (e.g. two "Sell unit weight (kg)" columns) do
    # not raise a GSpreadException.
    all_values = worksheet.get_all_values()
    if not all_values:
        return pd.DataFrame()

    # First row = headers; de-duplicate by appending _1, _2 … where needed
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

    df = pd.DataFrame(all_values[1:], columns=headers)
    return df


def load_order_file(file) -> pd.DataFrame:
    """Parse the uploaded CSV or Excel order file into a DataFrame."""
    if file.name.lower().endswith(".csv"):
        df = pd.read_csv(file)
    else:
        df = pd.read_excel(file, engine="openpyxl")
    df.columns = [c.strip() for c in df.columns]
    return df


def run_bin_packing(
    merged: pd.DataFrame,
    max_cbm: float,
    max_weight: float,
) -> pd.DataFrame:
    """
    Sequential First-Fit bin-packing algorithm.

    Iterates carton-by-carton through every SKU in `merged`.  Before placing
    each carton into the current container it checks:
        current_cbm  + carton_cbm    > max_cbm    →  overflow on volume
        current_wt   + carton_weight > max_weight  →  overflow on weight

    If either limit would be exceeded the current container is sealed and a
    new one is opened.  Multiple cartons of the same SKU that land in the same
    container are accumulated into a single manifest row.

    Returns
    -------
    pd.DataFrame with columns:
        Container Number, SKU, Carton Qty Loaded, Units Loaded,
        CBM Contribution, Weight Contribution (lbs)
    """
    container_num: int = 1
    current_cbm: float = 0.0
    current_weight: float = 0.0

    # Accumulate in-progress cartons: (container_num, sku) → slot dict
    active_slots: dict = {}
    # Completed manifest rows (flushed when a container is sealed)
    manifest: list = []

    def _flush_slots() -> None:
        """Move all active_slots into the manifest list and clear them."""
        for slot in active_slots.values():
            manifest.append(slot.copy())
        active_slots.clear()

    for _, row in merged.iterrows():
        sku = str(row["SKU"])
        total_cartons = int(row["Carton Count"])
        cbm_per_carton = float(row["Carton CBM"])
        wt_per_carton = float(row["Carton Weight (lbs)"])
        units_per_carton = int(row["Units per Carton"])

        for _ in range(total_cartons):
            # --- Check if this carton fits; if not, seal and open new ---
            volume_overflow = current_cbm + cbm_per_carton > max_cbm
            weight_overflow = current_weight + wt_per_carton > max_weight

            if volume_overflow or weight_overflow:
                _flush_slots()
                container_num += 1
                current_cbm = 0.0
                current_weight = 0.0

            # --- Place carton in current container ----------------------
            key = (container_num, sku)
            if key not in active_slots:
                active_slots[key] = {
                    "Container Number": container_num,
                    "SKU": sku,
                    "Carton Qty Loaded": 0,
                    "Units Loaded": 0,
                    "CBM Contribution": 0.0,
                    "Weight Contribution (lbs)": 0.0,
                }

            slot = active_slots[key]
            slot["Carton Qty Loaded"] += 1
            slot["Units Loaded"] += units_per_carton
            slot["CBM Contribution"] += cbm_per_carton
            slot["Weight Contribution (lbs)"] += wt_per_carton

            current_cbm += cbm_per_carton
            current_weight += wt_per_carton

    # Flush the final container
    _flush_slots()

    df = pd.DataFrame(manifest)
    if not df.empty:
        df["CBM Contribution"] = df["CBM Contribution"].round(4)
        df["Weight Contribution (lbs)"] = df["Weight Contribution (lbs)"].round(2)
        df = df.sort_values(["Container Number", "SKU"]).reset_index(drop=True)
    return df


def build_container_summary(manifest_df: pd.DataFrame) -> pd.DataFrame:
    """Roll up per-container totals from the detailed manifest."""
    summary = (
        manifest_df.groupby("Container Number", as_index=False)
        .agg(
            **{
                "Total Cartons": ("Carton Qty Loaded", "sum"),
                "Total Units": ("Units Loaded", "sum"),
                "Total CBM": ("CBM Contribution", "sum"),
                "Total Weight (lbs)": ("Weight Contribution (lbs)", "sum"),
            }
        )
    )
    summary["Total CBM"] = summary["Total CBM"].round(4)
    summary["Total Weight (lbs)"] = summary["Total Weight (lbs)"].round(2)
    summary["Volume Utilization"] = (
        (summary["Total CBM"] / max_cbm * 100).round(1).astype(str) + "%"
    )
    summary["Weight Utilization"] = (
        (summary["Total Weight (lbs)"] / MAX_WEIGHT_LBS * 100).round(1).astype(str) + "%"
    )
    summary.rename(columns={"Container Number": "Container #"}, inplace=True)
    return summary


def build_export_df(manifest_df: pd.DataFrame) -> pd.DataFrame:
    """
    Build an export-friendly DataFrame that interleaves a TOTAL row after
    each container's SKU lines.
    """
    chunks: list = []
    for cnum in sorted(manifest_df["Container Number"].unique()):
        rows = manifest_df[manifest_df["Container Number"] == cnum].copy()
        chunks.append(rows)
        totals = pd.DataFrame(
            [
                {
                    "Container Number": cnum,
                    "SKU": "─── CONTAINER TOTAL ───",
                    "Carton Qty Loaded": rows["Carton Qty Loaded"].sum(),
                    "Units Loaded": rows["Units Loaded"].sum(),
                    "CBM Contribution": round(rows["CBM Contribution"].sum(), 4),
                    "Weight Contribution (lbs)": round(
                        rows["Weight Contribution (lbs)"].sum(), 2
                    ),
                }
            ]
        )
        chunks.append(totals)
    return pd.concat(chunks, ignore_index=True)


# =============================================================================
# MAIN — Order File Upload
# =============================================================================
st.header("📂 Step 1 — Upload Your Order File")

order_file = st.file_uploader(
    "Upload Order CSV or Excel (.xlsx)",
    type=["csv", "xlsx"],
    help="File must contain exactly two columns: 'SKU' and 'Order Qty'.",
)

# Show expected format when no file is uploaded yet
if order_file is None:
    st.info("👈 Configure credentials in the sidebar, then upload your order file above to begin.")
    with st.expander("📋 Expected File Formats — click to preview"):
        c1, c2 = st.columns(2)
        with c1:
            st.subheader("Order File")
            st.dataframe(
                pd.DataFrame(
                    {"SKU": ["SKU-001", "SKU-002", "SKU-003"], "Order Qty": [500, 1200, 300]}
                ),
                hide_index=True,
            )
        with c2:
            st.subheader("ProductData Sheet (Google Sheets)")
            st.dataframe(
                pd.DataFrame(
                    {
                        "SKU": ["SKU-001", "SKU-002", "SKU-003"],
                        "Case Pack": [12, 6, 24],
                        "Master Carton CBM": [0.08, 0.12, 0.05],
                        "Master Carton Gross Weight (kg)": [11.3, 18.1, 8.4],
                    }
                ),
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

# 3. Load & validate order file ------------------------------------------
order_df = load_order_file(order_file)

missing_order_cols = REQUIRED_ORDER_COLS - set(order_df.columns)
missing_product_cols = REQUIRED_PRODUCT_COLS - set(product_df.columns)

if missing_order_cols:
    st.error(f"❌ Order file is missing required columns: **{missing_order_cols}**")
    st.stop()
if missing_product_cols:
    st.error(f"❌ ProductData sheet is missing required columns: **{missing_product_cols}**")
    st.stop()

# 4. Merge order with product master -------------------------------------
merged = pd.merge(
    order_df[["SKU", "Order Qty"]],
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

# Convert kg → lbs (sheet stores weight in kg)
KG_TO_LBS = 2.20462
merged["Carton Weight (lbs)"] = (merged[SHEET_COL_WEIGHT_KG] * KG_TO_LBS).round(2)

# Normalise column names so the rest of the pipeline stays unchanged
merged = merged.rename(columns={
    SHEET_COL_CASE_PACK: "Units per Carton",
    SHEET_COL_CBM:       "Carton CBM",
})

# 6. Carton count (ceiling division) ------------------------------------
merged["Carton Count"] = merged.apply(
    lambda r: math.ceil(r["Order Qty"] / r["Units per Carton"])
    if r["Units per Carton"] > 0
    else 0,
    axis=1,
)

with st.expander("🔍 Merged Order Data (with carton counts) — click to expand", expanded=False):
    st.dataframe(merged.reset_index(drop=True), use_container_width=True, hide_index=True)

# =============================================================================
# MAIN — Bin Packing & Results
# =============================================================================
st.header("📦 Step 2 — Load Plan")

with st.spinner("Running bin-packing algorithm…"):
    manifest_df = run_bin_packing(merged, max_cbm=max_cbm, max_weight=MAX_WEIGHT_LBS)

if manifest_df.empty:
    st.warning("Manifest is empty — check that order quantities and product dimensions are non-zero.")
    st.stop()

summary_df = build_container_summary(manifest_df)

# --- Top-level KPI metrics -------------------------------------------
total_containers = manifest_df["Container Number"].nunique()
grand_cbm = manifest_df["CBM Contribution"].sum()
grand_weight = manifest_df["Weight Contribution (lbs)"].sum()
total_cartons = int(manifest_df["Carton Qty Loaded"].sum())
total_units = int(manifest_df["Units Loaded"].sum())

k1, k2, k3, k4, k5 = st.columns(5)
k1.metric("🚢 Containers Required", f"{total_containers}")
k2.metric("📦 Total Cartons", f"{total_cartons:,}")
k3.metric("🔢 Total Units", f"{total_units:,}")
k4.metric("📐 Grand Total Volume", f"{grand_cbm:,.3f} CBM")
k5.metric("⚖️ Grand Total Weight", f"{grand_weight:,.0f} lbs")

st.divider()

# --- Container summary table -----------------------------------------
st.subheader("Container Summary")
st.dataframe(summary_df, use_container_width=True, hide_index=True)

st.divider()

# --- Detailed manifest grouped by container --------------------------
st.subheader("Detailed Load Manifest")

DETAIL_COLS = [
    "Container Number",
    "SKU",
    "Carton Qty Loaded",
    "Units Loaded",
    "CBM Contribution",
    "Weight Contribution (lbs)",
]

for cnum in sorted(manifest_df["Container Number"].unique()):
    rows = manifest_df[manifest_df["Container Number"] == cnum]
    c_cbm = rows["CBM Contribution"].sum()
    c_wt = rows["Weight Contribution (lbs)"].sum()
    cbm_pct = c_cbm / max_cbm * 100
    wt_pct = c_wt / MAX_WEIGHT_LBS * 100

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
            rows[DETAIL_COLS].reset_index(drop=True),
            use_container_width=True,
            hide_index=True,
        )

st.divider()

# --- Download -------------------------------------------------------
st.subheader("⬇️ Download Load Plan")

export_df = build_export_df(manifest_df)
csv_bytes = export_df.to_csv(index=False).encode("utf-8")

st.download_button(
    label="📥 Download Load Plan as CSV",
    data=csv_bytes,
    file_name="container_load_plan.csv",
    mime="text/csv",
    use_container_width=True,
)
