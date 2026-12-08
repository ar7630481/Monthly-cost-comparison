import io
import re
from datetime import datetime
from typing import Dict, List, Optional, Tuple

import duckdb
import numpy as np
import pandas as pd
import pyarrow as pa
import pyarrow.parquet as pq
import streamlit as st

# ==============================================================================
# PAGE CONFIGURATION & LIGHT THEME CSS
# ==============================================================================
st.set_page_config(
    page_title="Contractual & Market Cost Comparison",
    page_icon="🚚",
    layout="wide",
    initial_sidebar_state="collapsed",
)

CUSTOM_CSS = """
<style>
    .block-container {
        padding-top: 1.0rem;
        padding-bottom: 2rem;
        max-width: 98%;
    }
    .app-header {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 10px;
        padding: 14px 18px;
        margin-bottom: 10px;
        display: flex;
        justify-content: space-between;
        align-items: center;
    }
    .app-title {
        font-size: 1.35rem;
        font-weight: 700;
        color: #0F172A;
        margin: 0;
    }
    .app-subtitle {
        font-size: 0.85rem;
        color: #475569;
        margin: 2px 0 0 0;
    }
    .kpi-card {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 10px;
        padding: 12px 14px;
        box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
        height: 100%;
    }
    .kpi-label {
        font-size: 0.76rem;
        font-weight: 600;
        color: #64748B;
        text-transform: uppercase;
        letter-spacing: 0.03em;
        margin-bottom: 4px;
    }
    .kpi-value {
        font-size: 1.28rem;
        font-weight: 700;
        color: #0F172A;
        line-height: 1.2;
    }
    .kpi-sub {
        font-size: 0.78rem;
        color: #475569;
        margin-top: 4px;
    }
    .delta-pos-bad {
        color: #DC2626;
        font-weight: 700;
    }
    .delta-neg-good {
        color: #15803D;
        font-weight: 700;
    }
    .delta-neutral {
        color: #475569;
        font-weight: 600;
    }
    .check-bar {
        background: #FFFFFF;
        border: 1px solid #CBD5E1;
        border-left: 5px solid #16A34A;
        border-radius: 8px;
        padding: 10px 14px;
        margin-bottom: 12px;
        font-size: 0.84rem;
        color: #0F172A;
    }
    .check-bar-warn {
        border-left-color: #DC2626;
        background: #FEF2F2;
    }
    .highlights-box {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-left: 4px solid #2563EB;
        border-radius: 8px;
        padding: 12px 16px;
        margin-bottom: 14px;
    }
    .section-title {
        font-size: 1.05rem;
        font-weight: 700;
        color: #0F172A;
        margin: 12px 0 6px 0;
    }
    div[data-testid="stExpander"] {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 8px;
        margin-bottom: 8px;
    }
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

# ==============================================================================
# CONSTANTS & COLUMN PRIORITY DEFINITIONS
# ==============================================================================
FRONT_COLUMNS = [
    "Month",
    "Date",
    "LH_Type",
    "Route_Pair",
    "Direction",
    "Route_Validation",
    "Vehicle_No",
    "Vendor_Name",
    "Trip_Cost",
    "Vehicle_Capacity_KG",
    "Carried_Weight_KG",
    "Utilization_%",
    "Cost_per_KG",
]

PREFERRED_BACK_ORDER = [
    "MasterCDNo",
    "Schedule_Type",
    "VehicleType",
    "RouteCode",
    "MCD_Status",
    "Route_Raw",
    "TripCost_Raw",
    "VehicleCapacity_Raw",
    "CarriedWeight_Raw",
    "MCD_FromZone",
    "MCD_FromRO",
    "MCD_FromBranch",
    "MCD_ToZone",
    "MCD_ToRO",
    "MCD_ToBranch",
    "MCD_EndDate",
    "ReplaceVehicleNo",
    "Remarks",
    "Dice_Vendor_Name",
    "Week",
    "Invoice_No",
    "Vendor_Name_Alt",
    "Source_File",
]

INTERNAL_HIDDEN_COLS = ["_row_id", "_month_sort"]


# ==============================================================================
# HELPER FUNCTIONS: PARSING, CLEANING & ROUTE PAIRING
# ==============================================================================
def normalize_header(col_name: str) -> str:
    """Collapse repeated whitespace and strip for reliable header matching."""
    return re.sub(r"\s+", " ", str(col_name).strip()).lower()


def clean_numeric_series(series: pd.Series) -> pd.Series:
    """Safely convert currency/formatted text to float64, replacing blanks/NaNs with 0."""
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce").fillna(0.0).astype("float64")
    cleaned = (
        series.astype(str)
        .str.replace("₹", "", regex=False)
        .str.replace(",", "", regex=False)
        .str.replace(" ", "", regex=False)
        .str.strip()
        .replace({"": np.nan, "nan": np.nan, "None": np.nan, "NaT": np.nan, "-": np.nan})
    )
    return pd.to_numeric(cleaned, errors="coerce").fillna(0.0).astype("float64")


def extract_month_from_filename(filename: str) -> Tuple[str, int]:
    """Fallback month parser from uploaded filename (e.g. 'Market Cost Nov 2026.xlsx')."""
    match = re.search(
        r"(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*[\s_-]*(20\d{2})",
        filename,
        flags=re.IGNORECASE,
    )
    if match:
        m_str = match.group(1)[:3].title()
        y_str = match.group(2)
        try:
            dt = datetime.strptime(f"{m_str} {y_str}", "%b %Y")
            return dt.strftime("%b %Y"), int(dt.strftime("%Y%m"))
        except ValueError:
            pass
    return "Unknown Month", 999999


def parse_route_pair_and_direction(route_series: pd.Series) -> Tuple[pd.Series, pd.Series]:
    """
    Group multi-stop routes into alphabetical Route Pairs and UP/DOWN direction.
    Example:
      BKLH-JPRBPH-DELAP -> Pair: BKLH-DELAP | Direction: UP (BKLH -> DELAP)
      DELAP-JPRH-BKLH   -> Pair: BKLH-DELAP | Direction: DOWN (DELAP -> BKLH)
    Uses unique-value mapping for fast execution on 300k+ rows.
    """
    cleaned = route_series.fillna("").astype(str).str.strip().str.upper()
    unique_routes = cleaned.unique()
    pair_map: Dict[str, str] = {}
    dir_map: Dict[str, str] = {}

    for r in unique_routes:
        if not r or r in ("NAN", "NONE"):
            pair_map[r] = "UNMAPPED"
            dir_map[r] = "UNKNOWN"
            continue
        parts = [p.strip() for p in r.split("-") if p.strip()]
        if len(parts) < 2:
            pair_map[r] = r
            dir_map[r] = f"SINGLE ({r})"
        else:
            start, end = parts[0], parts[-1]
            a, b = sorted([start, end])
            pair_map[r] = f"{a}-{b}"
            if start == a:
                dir_map[r] = f"UP ({a} → {b})"
            else:
                dir_map[r] = f"DOWN ({b} → {a})"

    return cleaned.map(pair_map), cleaned.map(dir_map)


def compute_derived_metrics(df: pd.DataFrame) -> pd.DataFrame:
    """Recalculate Route_Pair, Direction, Utilization_%, and Cost_per_KG."""
    df["Route_Validation"] = (
        df["Route_Validation"].fillna("").astype(str).str.strip().str.upper()
    )
    df["LH_Type"] = df["LH_Type"].fillna("Unassigned").astype(str).str.strip()
    df["Trip_Cost"] = clean_numeric_series(df["Trip_Cost"])
    df["Vehicle_Capacity_KG"] = clean_numeric_series(df["Vehicle_Capacity_KG"])
    df["Carried_Weight_KG"] = clean_numeric_series(df["Carried_Weight_KG"])

    pairs, dirs = parse_route_pair_and_direction(df["Route_Validation"])
    df["Route_Pair"] = pairs
    df["Direction"] = dirs

    df["Utilization_%"] = np.where(
        df["Vehicle_Capacity_KG"] > 0,
        (df["Carried_Weight_KG"] / df["Vehicle_Capacity_KG"]) * 100.0,
        0.0,
    )
    df["Cost_per_KG"] = np.where(
        df["Carried_Weight_KG"] > 0,
        df["Trip_Cost"] / df["Carried_Weight_KG"],
        0.0,
    )
    return df


def order_dataframe_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Place core operational columns in front, extra columns in back, internal hidden last."""
    front = [c for c in FRONT_COLUMNS if c in df.columns]
    back_known = [
        c
        for c in PREFERRED_BACK_ORDER
        if c in df.columns and c not in front and c not in INTERNAL_HIDDEN_COLS
    ]
    back_other = [
        c
        for c in df.columns
        if c not in front and c not in back_known and c not in INTERNAL_HIDDEN_COLS
    ]
    internal = [c for c in INTERNAL_HIDDEN_COLS if c in df.columns]
    return df[front + back_known + back_other + internal]


# ==============================================================================
# FAST CACHED EXCEL INGESTION (.xlsx -> PARQUET BYTES)
# ==============================================================================
@st.cache_data(show_spinner=False)
def inspect_excel_sheets(file_bytes: bytes, file_name: str) -> List[str]:
    """Return all sheet names using calamine (fast) with openpyxl fallback."""
    try:
        xls = pd.ExcelFile(io.BytesIO(file_bytes), engine="calamine")
        return list(xls.sheet_names)
    except Exception:
        xls = pd.ExcelFile(io.BytesIO(file_bytes), engine="openpyxl")
        return list(xls.sheet_names)


def pick_default_sheet(sheet_names: List[str], section_key: str) -> str:
    """Auto-select main data sheet (handles 'Line haul', 'Line Hual', 'Market')."""
    if section_key == "market":
        for s in sheet_names:
            if "market" in s.strip().lower():
                return s
    for s in sheet_names:
        norm = s.strip().lower()
        if "line" in norm and ("haul" in norm or "hual" in norm):
            return s
    return sheet_names[0]


@st.cache_data(show_spinner=False)
def read_single_excel_to_parquet(
    file_bytes: bytes, file_name: str, sheet_name: str
) -> Tuple[bytes, int]:
    """
    Read one .xlsx file once using python-calamine (openpyxl fallback),
    standardize both Contractual and Market schemas (Sep/Oct/Nov formats),
    and return compressed Parquet bytes + raw row count.
    """
    try:
        raw_df = pd.read_excel(
            io.BytesIO(file_bytes), sheet_name=sheet_name, engine="calamine"
        )
    except Exception:
        raw_df = pd.read_excel(
            io.BytesIO(file_bytes), sheet_name=sheet_name, engine="openpyxl"
        )

    raw_row_count = len(raw_df)
    if raw_row_count == 0:
        empty_table = pa.Table.from_pandas(pd.DataFrame())
        buf = io.BytesIO()
        pq.write_table(empty_table, buf, compression="snappy")
        return buf.getvalue(), 0

    # Map normalized header -> original column name (first match wins)
    norm_to_orig: Dict[str, str] = {}
    for c in raw_df.columns:
        nc = normalize_header(c)
        if nc not in norm_to_orig:
            norm_to_orig[nc] = c

    def find_col(candidates: List[str]) -> Optional[str]:
        for cand in candidates:
            nc = normalize_header(cand)
            if nc in norm_to_orig:
                return norm_to_orig[nc]
        return None

    # Identify core columns across Contractual + Market (Sep validation & Oct/Nov raw schemas)
    col_date = find_col(["MCD_StartDate", "StartDate", "Date", "TripDate"])
    col_lh = find_col(["LH_Type", "Line_Haul", "Line Haul", "LH Type"])
    col_route_val = find_col(
        ["Route validation", "Route  validation", "Route_Validation", "Route"]
    )
    col_route_raw = find_col(["Route"])
    col_cost_val = find_col(
        [
            "TripCost validation",
            "TripCost_Validation",
            "TripCost",
            "tripcost",
            "Cost",
            "Freight",
        ]
    )
    col_cost_raw = find_col(["TripCost", "tripcost"])
    col_cap_val = find_col(
        [
            "VehicleCapacity validation",
            "VehicleCapacity_Validation",
            "VehicleCapacity",
            "Vehcap",
            "Capacity",
        ]
    )
    col_cap_raw = find_col(["VehicleCapacity", "Vehcap"])
    col_wt_val = find_col(
        [
            "Route_Wt(Complete_Route) validation",
            "Route_Wt(Complete_Route)_Validation",
            "Complete_Route_Wt",
            "Route_Wt(Complete_Route)",
            "Carried_Weight",
            "Weight",
            "Tonnage",
        ]
    )
    col_wt_raw = find_col(["Route_Wt(Complete_Route)", "Complete_Route_Wt"])
    col_veh = find_col(["VehicleNo", "Vehicle_No", "Vehicle No"])
    col_vendor = find_col(["VendorName", "Vendor_Name", "Vendor Name", "Dice Vendor Name"])
    col_sched = find_col(["MCD_Created_By", "NON SCHEDULED", "Schedule_Type"])
    col_dice_vendor = find_col(["Dice Vendor Name", "Dice Vendor Name "])
    col_invoice = find_col(["Invoice No", "Invoice_No"])
    col_vendor_alt = find_col(["Vendor Name"])

    out = pd.DataFrame(index=raw_df.index)

    # Parse Date & Month cleanly
    fallback_month, fallback_sort = extract_month_from_filename(file_name)
    if col_date is not None:
        parsed_dt = pd.to_datetime(raw_df[col_date], errors="coerce")
        out["Date"] = parsed_dt.dt.strftime("%Y-%m-%d").fillna("")
        out["Month"] = parsed_dt.dt.strftime("%b %Y").fillna(fallback_month)
        out["_month_sort"] = (
            parsed_dt.dt.strftime("%Y%m").fillna(str(fallback_sort)).astype(int)
        )
    else:
        out["Date"] = ""
        out["Month"] = fallback_month
        out["_month_sort"] = fallback_sort

    # Core operational columns
    out["LH_Type"] = (
        raw_df[col_lh].fillna("Unassigned").astype(str).str.strip()
        if col_lh
        else "Unassigned"
    )
    out["Route_Validation"] = (
        raw_df[col_route_val].fillna("").astype(str).str.strip().str.upper()
        if col_route_val
        else ""
    )
    out["Vehicle_No"] = (
        raw_df[col_veh].fillna("").astype(str).str.strip().str.upper()
        if col_veh
        else ""
    )
    out["Vendor_Name"] = (
        raw_df[col_vendor].fillna("").astype(str).str.strip()
        if col_vendor
        else ""
    )
    out["Trip_Cost"] = (
        clean_numeric_series(raw_df[col_cost_val]) if col_cost_val else 0.0
    )
    out["Vehicle_Capacity_KG"] = (
        clean_numeric_series(raw_df[col_cap_val]) if col_cap_val else 0.0
    )
    out["Carried_Weight_KG"] = (
        clean_numeric_series(raw_df[col_wt_val]) if col_wt_val else 0.0
    )

    # Secondary / Raw / Extra columns preserved at the back
    used_orig = {
        c
        for c in [
            col_date,
            col_lh,
            col_route_val,
            col_cost_val,
            col_cap_val,
            col_wt_val,
            col_veh,
            col_vendor,
        ]
        if c is not None
    }

    if col_route_raw and col_route_raw != col_route_val:
        out["Route_Raw"] = raw_df[col_route_raw].fillna("").astype(str).str.strip()
        used_orig.add(col_route_raw)
    if col_cost_raw and col_cost_raw != col_cost_val:
        out["TripCost_Raw"] = clean_numeric_series(raw_df[col_cost_raw])
        used_orig.add(col_cost_raw)
    if col_cap_raw and col_cap_raw != col_cap_val:
        out["VehicleCapacity_Raw"] = clean_numeric_series(raw_df[col_cap_raw])
        used_orig.add(col_cap_raw)
    if col_wt_raw and col_wt_raw != col_wt_val:
        out["CarriedWeight_Raw"] = clean_numeric_series(raw_df[col_wt_raw])
        used_orig.add(col_wt_raw)
    if col_sched:
        out["Schedule_Type"] = raw_df[col_sched].fillna("").astype(str).str.strip()
        used_orig.add(col_sched)
    if col_dice_vendor and col_dice_vendor != col_vendor:
        out["Dice_Vendor_Name"] = (
            raw_df[col_dice_vendor].fillna("").astype(str).str.strip()
        )
        used_orig.add(col_dice_vendor)
    if col_invoice:
        out["Invoice_No"] = raw_df[col_invoice].fillna("").astype(str).str.strip()
        used_orig.add(col_invoice)
    if col_vendor_alt and col_vendor_alt != col_vendor:
        out["Vendor_Name_Alt"] = (
            raw_df[col_vendor_alt].fillna("").astype(str).str.strip()
        )
        used_orig.add(col_vendor_alt)

    # Carry forward all remaining unmapped columns safely as clean strings/numbers
    for orig_c in raw_df.columns:
        if orig_c in used_orig:
            continue
        clean_name = re.sub(r"\s+", "_", str(orig_c).strip())
        if clean_name in out.columns:
            clean_name = f"{clean_name}_Extra"
        series = raw_df[orig_c]
        if pd.api.types.is_datetime64_any_dtype(series):
            out[clean_name] = (
                pd.to_datetime(series, errors="coerce")
                .dt.strftime("%Y-%m-%d")
                .fillna("")
            )
        elif pd.api.types.is_numeric_dtype(series):
            out[clean_name] = pd.to_numeric(series, errors="coerce")
        else:
            out[clean_name] = series.fillna("").astype(str).str.strip()

    out["Source_File"] = file_name
    out = compute_derived_metrics(out)

    # Serialize to in-memory Parquet via PyArrow
    table = pa.Table.from_pandas(out, preserve_index=False)
    buf = io.BytesIO()
    pq.write_table(table, buf, compression="snappy")
    return buf.getvalue(), raw_row_count


@st.cache_data(show_spinner=False)
def build_combined_parquet(
    file_payloads: Tuple[Tuple[str, bytes, str], ...]
) -> Tuple[bytes, Dict[str, float]]:
    """Combine all uploaded files into one cached Parquet buffer + baseline totals."""
    frames: List[pd.DataFrame] = []
    uploaded_rows = 0

    for fname, fbytes, sheet_name in file_payloads:
        pq_bytes, r_count = read_single_excel_to_parquet(fbytes, fname, sheet_name)
        uploaded_rows += r_count
        if r_count > 0:
            part_df = pq.read_table(io.BytesIO(pq_bytes)).to_pandas()
            frames.append(part_df)

    if not frames:
        empty_buf = io.BytesIO()
        pq.write_table(pa.Table.from_pandas(pd.DataFrame()), empty_buf)
        return empty_buf.getvalue(), {
            "uploaded_rows": 0,
            "file_cost": 0.0,
            "file_weight": 0.0,
            "file_capacity": 0.0,
        }

    combined = pd.concat(frames, ignore_index=True, sort=False)

    # Fill missing string values across mismatched file schemas (e.g. Sep vs Oct/Nov)
    for col in combined.columns:
        if pd.api.types.is_object_dtype(combined[col]) or pd.api.types.is_string_dtype(
            combined[col]
        ):
            combined[col] = combined[col].fillna("").astype(str)

    combined["_row_id"] = np.arange(1, len(combined) + 1, dtype=np.int64)
    combined = order_dataframe_columns(combined)

    baseline_totals = {
        "uploaded_rows": int(uploaded_rows),
        "file_cost": float(combined["Trip_Cost"].sum()),
        "file_weight": float(combined["Carried_Weight_KG"].sum()),
        "file_capacity": float(combined["Vehicle_Capacity_KG"].sum()),
    }

    out_buf = io.BytesIO()
    pq.write_table(
        pa.Table.from_pandas(combined, preserve_index=False),
        out_buf,
        compression="snappy",
    )
    return out_buf.getvalue(), baseline_totals


# ==============================================================================
# DUCKDB FAST AGGREGATION ENGINE
# ==============================================================================
def run_comparison_query(
    df: pd.DataFrame,
    base_month: str,
    compare_month: str,
    group_cols: List[str],
) -> pd.DataFrame:
    """
    Fast DuckDB in-memory aggregation for Base vs Compare month comparison.
    Computes Trips, Cost, Capacity, Weight, Utilization %, Cost/KG, and all differences.
    """
    if df.empty:
        return pd.DataFrame()

    con = duckdb.connect(":memory:")
    con.register("trips_tbl", df)

    grp_sql = ", ".join([f'"{c}"' for c in group_cols])
    query = f"""
        SELECT
            {grp_sql},
            SUM(CASE WHEN "Month" = ? THEN 1 ELSE 0 END) AS Base_Trips,
            SUM(CASE WHEN "Month" = ? THEN 1 ELSE 0 END) AS Compare_Trips,
            SUM(CASE WHEN "Month" = ? THEN "Trip_Cost" ELSE 0.0 END) AS Base_Cost,
            SUM(CASE WHEN "Month" = ? THEN "Trip_Cost" ELSE 0.0 END) AS Compare_Cost,
            SUM(CASE WHEN "Month" = ? THEN "Vehicle_Capacity_KG" ELSE 0.0 END) AS Base_Capacity_KG,
            SUM(CASE WHEN "Month" = ? THEN "Vehicle_Capacity_KG" ELSE 0.0 END) AS Compare_Capacity_KG,
            SUM(CASE WHEN "Month" = ? THEN "Carried_Weight_KG" ELSE 0.0 END) AS Base_Weight_KG,
            SUM(CASE WHEN "Month" = ? THEN "Carried_Weight_KG" ELSE 0.0 END) AS Compare_Weight_KG
        FROM trips_tbl
        WHERE "Month" IN (?, ?)
        GROUP BY {grp_sql}
        ORDER BY {grp_sql}
    """
    params = [
        base_month,
        compare_month,
        base_month,
        compare_month,
        base_month,
        compare_month,
        base_month,
        compare_month,
        base_month,
        compare_month,
    ]
    res = con.execute(query, params).df()
    con.close()

    if res.empty:
        return res

    res["Trips_Diff"] = res["Compare_Trips"] - res["Base_Trips"]
    res["Cost_Diff"] = res["Compare_Cost"] - res["Base_Cost"]
    res["Cost_Diff_%"] = np.where(
        res["Base_Cost"] > 0,
        (res["Cost_Diff"] / res["Base_Cost"]) * 100.0,
        np.where(res["Compare_Cost"] > 0, 100.0, 0.0),
    )

    res["Capacity_Diff_KG"] = res["Compare_Capacity_KG"] - res["Base_Capacity_KG"]
    res["Weight_Diff_KG"] = res["Compare_Weight_KG"] - res["Base_Weight_KG"]
    res["Weight_Diff_%"] = np.where(
        res["Base_Weight_KG"] > 0,
        (res["Weight_Diff_KG"] / res["Base_Weight_KG"]) * 100.0,
        np.where(res["Compare_Weight_KG"] > 0, 100.0, 0.0),
    )

    res["Base_Util_%"] = np.where(
        res["Base_Capacity_KG"] > 0,
        (res["Base_Weight_KG"] / res["Base_Capacity_KG"]) * 100.0,
        0.0,
    )
    res["Compare_Util_%"] = np.where(
        res["Compare_Capacity_KG"] > 0,
        (res["Compare_Weight_KG"] / res["Compare_Capacity_KG"]) * 100.0,
        0.0,
    )
    res["Util_Diff_%"] = res["Compare_Util_%"] - res["Base_Util_%"]

    res["Base_Cost_per_KG"] = np.where(
        res["Base_Weight_KG"] > 0,
        res["Base_Cost"] / res["Base_Weight_KG"],
        0.0,
    )
    res["Compare_Cost_per_KG"] = np.where(
        res["Compare_Weight_KG"] > 0,
        res["Compare_Cost"] / res["Compare_Weight_KG"],
        0.0,
    )
    res["Cost_per_KG_Diff"] = res["Compare_Cost_per_KG"] - res["Base_Cost_per_KG"]

    return res


def add_top_grand_total(
    summary_df: pd.DataFrame, label_col: str, label_text: str = "GRAND TOTAL"
) -> pd.DataFrame:
    """Prepend a Grand Total row at the very top of a comparison summary table."""
    if summary_df.empty:
        return summary_df

    base_trips = int(summary_df["Base_Trips"].sum())
    comp_trips = int(summary_df["Compare_Trips"].sum())
    base_cost = float(summary_df["Base_Cost"].sum())
    comp_cost = float(summary_df["Compare_Cost"].sum())
    base_cap = float(summary_df["Base_Capacity_KG"].sum())
    comp_cap = float(summary_df["Compare_Capacity_KG"].sum())
    base_wt = float(summary_df["Base_Weight_KG"].sum())
    comp_wt = float(summary_df["Compare_Weight_KG"].sum())

    cost_diff = comp_cost - base_cost
    cost_pct = (cost_diff / base_cost * 100.0) if base_cost > 0 else 0.0
    wt_diff = comp_wt - base_wt
    wt_pct = (wt_diff / base_wt * 100.0) if base_wt > 0 else 0.0
    base_util = (base_wt / base_cap * 100.0) if base_cap > 0 else 0.0
    comp_util = (comp_wt / comp_cap * 100.0) if comp_cap > 0 else 0.0
    base_cpkg = (base_cost / base_wt) if base_wt > 0 else 0.0
    comp_cpkg = (comp_cost / comp_wt) if comp_wt > 0 else 0.0

    total_row = {col: "" for col in summary_df.columns}
    total_row[label_col] = label_text
    total_row.update(
        {
            "Base_Trips": base_trips,
            "Compare_Trips": comp_trips,
            "Trips_Diff": comp_trips - base_trips,
            "Base_Cost": base_cost,
            "Compare_Cost": comp_cost,
            "Cost_Diff": cost_diff,
            "Cost_Diff_%": cost_pct,
            "Base_Capacity_KG": base_cap,
            "Compare_Capacity_KG": comp_cap,
            "Capacity_Diff_KG": comp_cap - base_cap,
            "Base_Weight_KG": base_wt,
            "Compare_Weight_KG": comp_wt,
            "Weight_Diff_KG": wt_diff,
            "Weight_Diff_%": wt_pct,
            "Base_Util_%": base_util,
            "Compare_Util_%": comp_util,
            "Util_Diff_%": comp_util - base_util,
            "Base_Cost_per_KG": base_cpkg,
            "Compare_Cost_per_KG": comp_cpkg,
            "Cost_per_KG_Diff": comp_cpkg - base_cpkg,
        }
    )

    for cnt_col in [
        "Trips_Incr_Routes",
        "Trips_Decr_Routes",
        "Cost_Incr_Routes",
        "Cost_Decr_Routes",
    ]:
        if cnt_col in summary_df.columns:
            total_row[cnt_col] = int(summary_df[cnt_col].sum())

    return pd.concat([pd.DataFrame([total_row]), summary_df], ignore_index=True)


# ==============================================================================
# FORMATTING & STYLING HELPERS
# ==============================================================================
def fmt_inr(val: float) -> str:
    sign = "-" if val < 0 else ""
    return f"{sign}₹{abs(val):,.0f}"


def fmt_signed_inr(val: float) -> str:
    sign = "+" if val > 0 else ("-" if val < 0 else "")
    return f"{sign}₹{abs(val):,.0f}"


def style_comparison_table(
    df: pd.DataFrame,
    base_label: str,
    compare_label: str,
    id_cols: List[str],
    extra_cols: Optional[List[str]] = None,
):
    """Rename columns cleanly with active month names and apply red/green highlights."""
    extra_cols = extra_cols or []
    display_cols = id_cols + extra_cols + [
        "Base_Trips",
        "Compare_Trips",
        "Trips_Diff",
        "Base_Cost",
        "Compare_Cost",
        "Cost_Diff",
        "Cost_Diff_%",
        "Base_Capacity_KG",
        "Compare_Capacity_KG",
        "Base_Weight_KG",
        "Compare_Weight_KG",
        "Weight_Diff_KG",
        "Base_Util_%",
        "Compare_Util_%",
        "Util_Diff_%",
        "Base_Cost_per_KG",
        "Compare_Cost_per_KG",
        "Cost_per_KG_Diff",
    ]
    display_cols = [c for c in display_cols if c in df.columns]
    view = df[display_cols].copy()

    rename_map = {
        "Route_Pair": "Route Pair",
        "LH_Type": "LH Type",
        "Direction": "Direction",
        "Vehicle_Capacity_KG": "Capacity (KG)",
        "Unit_Trip_Cost": "Per-Trip Cost (₹)",
        "Trips_Incr_Routes": "Trips ↑ Routes",
        "Trips_Decr_Routes": "Trips ↓ Routes",
        "Cost_Incr_Routes": "Cost ↑ Routes",
        "Cost_Decr_Routes": "Cost ↓ Routes",
        "Base_Trips": f"Trips ({base_label})",
        "Compare_Trips": f"Trips ({compare_label})",
        "Trips_Diff": "Trips Diff",
        "Base_Cost": f"Cost ₹ ({base_label})",
        "Compare_Cost": f"Cost ₹ ({compare_label})",
        "Cost_Diff": "Cost Diff (₹)",
        "Cost_Diff_%": "Cost Diff (%)",
        "Base_Capacity_KG": f"Capacity KG ({base_label})",
        "Compare_Capacity_KG": f"Capacity KG ({compare_label})",
        "Base_Weight_KG": f"Weight KG ({base_label})",
        "Compare_Weight_KG": f"Weight KG ({compare_label})",
        "Weight_Diff_KG": "Weight Diff (KG)",
        "Base_Util_%": f"Util % ({base_label})",
        "Compare_Util_%": f"Util % ({compare_label})",
        "Util_Diff_%": "Util Diff (%)",
        "Base_Cost_per_KG": f"Cost/KG ({base_label})",
        "Compare_Cost_per_KG": f"Cost/KG ({compare_label})",
        "Cost_per_KG_Diff": "Cost/KG Diff",
    }
    view = view.rename(columns=rename_map)

    first_col = view.columns[0]

    def highlight_rows(row):
        styles = [""] * len(row)
        is_total = str(row[first_col]).upper() == "GRAND TOTAL"
        for idx, col in enumerate(view.columns):
            val = row[col]
            cell_css = "font-weight: 700; background-color: #EFF6FF;" if is_total else ""

            if col in ("Cost Diff (₹)", "Cost Diff (%)", "Cost/KG Diff"):
                if isinstance(val, (int, float, np.number)):
                    if val > 0:
                        cell_css += " color: #DC2626; font-weight: 700;"
                    elif val < 0:
                        cell_css += " color: #15803D; font-weight: 700;"
            elif col in ("Util Diff (%)", "Weight Diff (KG)"):
                if isinstance(val, (int, float, np.number)):
                    if val < 0:
                        cell_css += " color: #DC2626; font-weight: 600;"
                    elif val > 0:
                        cell_css += " color: #15803D; font-weight: 600;"
            elif col.startswith("Util %"):
                if isinstance(val, (int, float, np.number)) and val > 0:
                    if val < 60:
                        cell_css += " color: #DC2626; font-weight: 700;"
                    else:
                        cell_css += " color: #15803D; font-weight: 600;"
            styles[idx] = cell_css.strip()
        return styles

    fmt_dict = {}
    for col in view.columns:
        if "Cost ₹" in col or col in ("Cost Diff (₹)", "Per-Trip Cost (₹)"):
            fmt_dict[col] = "₹{:,.0f}"
        elif "Cost/KG" in col:
            fmt_dict[col] = "₹{:,.2f}"
        elif "Trips" in col or "Routes" in col:
            fmt_dict[col] = "{:,.0f}"
        elif "KG" in col:
            fmt_dict[col] = "{:,.0f}"
        elif "%" in col:
            fmt_dict[col] = "{:,.1f}%"

    return view.style.apply(highlight_rows, axis=1).format(fmt_dict, na_rep="-")


# ==============================================================================
# AUTO-GENERATED KEY HIGHLIGHTS (OFFLINE, DETERMINISTIC)
# ==============================================================================
def build_key_highlights(
    route_df: pd.DataFrame,
    lh_df: pd.DataFrame,
    base_month: str,
    compare_month: str,
    section_label: str,
) -> List[str]:
    """Generate simple, plain-language operational bullet points."""
    bullets: List[str] = []
    if route_df.empty:
        return ["No matching trips found for the selected months and filters."]

    total_base_cost = route_df["Base_Cost"].sum()
    total_comp_cost = route_df["Compare_Cost"].sum()
    total_cost_diff = total_comp_cost - total_base_cost
    total_cost_pct = (
        (total_cost_diff / total_base_cost * 100.0) if total_base_cost > 0 else 0.0
    )

    total_base_wt = route_df["Base_Weight_KG"].sum()
    total_comp_wt = route_df["Compare_Weight_KG"].sum()
    total_wt_diff = total_comp_wt - total_base_wt
    total_wt_pct = (total_wt_diff / total_base_wt * 100.0) if total_base_wt > 0 else 0.0

    total_base_cap = route_df["Base_Capacity_KG"].sum()
    total_comp_cap = route_df["Compare_Capacity_KG"].sum()
    base_util = (total_base_wt / total_base_cap * 100.0) if total_base_cap > 0 else 0.0
    comp_util = (total_comp_wt / total_comp_cap * 100.0) if total_comp_cap > 0 else 0.0

    cost_dir = (
        "increased"
        if total_cost_diff > 0
        else ("decreased" if total_cost_diff < 0 else "stayed flat")
    )
    wt_dir = (
        "increased"
        if total_wt_diff > 0
        else ("decreased" if total_wt_diff < 0 else "stayed flat")
    )

    bullets.append(
        f"**Overall {section_label} Cost vs. Weight ({base_month} → {compare_month}):** "
        f"Total Cost {cost_dir} by **{fmt_signed_inr(total_cost_diff)} ({total_cost_pct:+.1f}%)**, "
        f"while Carried Weight {wt_dir} by **{total_wt_diff:+,.0f} KG ({total_wt_pct:+.1f}%)** "
        f"and Utilization moved from **{base_util:.1f}%** to **{comp_util:.1f}% ({comp_util - base_util:+.1f}%)**."
    )

    if not lh_df.empty and "National LH" in lh_df["LH_Type"].values:
        nat = lh_df[lh_df["LH_Type"] == "National LH"].iloc[0]
        bullets.append(
            f"**National LH Spotlight:** Trips moved **{int(nat['Base_Trips']):,} → {int(nat['Compare_Trips']):,} "
            f"({int(nat['Trips_Diff']):+,})**, Cost moved **{fmt_inr(nat['Base_Cost'])} → {fmt_inr(nat['Compare_Cost'])} "
            f"({fmt_signed_inr(nat['Cost_Diff'])}, {nat['Cost_Diff_%']:+.1f}%)**, "
            f"and Utilization is **{nat['Compare_Util_%']:.1f}%**."
        )

    inc = (
        route_df[route_df["Cost_Diff"] > 0]
        .sort_values("Cost_Diff", ascending=False)
        .head(3)
    )
    if not inc.empty:
        inc_items = [
            f"{r['Route_Pair']} ({fmt_signed_inr(r['Cost_Diff'])}, {r['Cost_Diff_%']:+.1f}%, Trips {int(r['Trips_Diff']):+,})"
            for _, r in inc.iterrows()
        ]
        bullets.append("**Top 3 Cost Increase Routes:** " + " | ".join(inc_items))
    else:
        bullets.append(
            "**Top 3 Cost Increase Routes:** None (no routes had a cost increase)."
        )

    dec = (
        route_df[route_df["Cost_Diff"] < 0]
        .sort_values("Cost_Diff", ascending=True)
        .head(3)
    )
    if not dec.empty:
        dec_items = [
            f"{r['Route_Pair']} ({fmt_signed_inr(r['Cost_Diff'])}, {r['Cost_Diff_%']:+.1f}%, Trips {int(r['Trips_Diff']):+,})"
            for _, r in dec.iterrows()
        ]
        bullets.append("**Top 3 Cost Savings Routes:** " + " | ".join(dec_items))
    else:
        bullets.append(
            "**Top 3 Cost Savings Routes:** None (no routes had a cost decrease)."
        )

    c_inc_cnt = int((route_df["Cost_Diff"] > 0).sum())
    c_dec_cnt = int((route_df["Cost_Diff"] < 0).sum())
    t_inc_cnt = int((route_df["Trips_Diff"] > 0).sum())
    t_dec_cnt = int((route_df["Trips_Diff"] < 0).sum())
    bullets.append(
        f"**Route Movement Count:** Cost increased on **{c_inc_cnt}** routes and decreased on **{c_dec_cnt}** routes. "
        f"Trips increased on **{t_inc_cnt}** routes and decreased on **{t_dec_cnt}** routes."
    )

    return bullets


# ==============================================================================
# CLEANLY FORMATTED 3-SHEET EXCEL EXPORT (XLSXWRITER)
# ==============================================================================
def build_formatted_excel(
    highlights: List[str],
    lh_summary: pd.DataFrame,
    route_summary: pd.DataFrame,
    direction_summary: pd.DataFrame,
    raw_export_df: pd.DataFrame,
    base_month: str,
    compare_month: str,
    active_lh: List[str],
    active_routes: List[str],
    export_all_flag: bool,
    section_label: str,
) -> bytes:
    """
    Generate a 3-sheet formatted Excel workbook:
      1. Key Highlights (Filter Banner + Bullet Notes + LH-Wise Summary)
      2. Route Comparison (Route Pair Summary with Top Grand Total + UP/DOWN Breakdown)
      3. Filtered Raw Data (Front operational columns first, extra columns back, no _row_id)
    """
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        wb = writer.book

        fmt_title = wb.add_format(
            {"bold": True, "font_size": 13, "font_color": "#0F172A", "valign": "vcenter"}
        )
        fmt_banner_lbl = wb.add_format(
            {"bold": True, "bg_color": "#EFF6FF", "border": 1, "font_color": "#1E3A8A"}
        )
        fmt_banner_val = wb.add_format(
            {"bg_color": "#FFFFFF", "border": 1, "font_color": "#0F172A"}
        )
        fmt_header = wb.add_format(
            {
                "bold": True,
                "bg_color": "#0F172A",
                "font_color": "#FFFFFF",
                "border": 1,
                "align": "center",
                "valign": "vcenter",
                "text_wrap": True,
            }
        )
        fmt_total_text = wb.add_format(
            {"bold": True, "bg_color": "#DBEAFE", "border": 1, "font_color": "#0F172A"}
        )
        fmt_total_inr = wb.add_format(
            {
                "bold": True,
                "bg_color": "#DBEAFE",
                "border": 1,
                "num_format": "₹#,##0",
                "font_color": "#0F172A",
            }
        )
        fmt_total_int = wb.add_format(
            {
                "bold": True,
                "bg_color": "#DBEAFE",
                "border": 1,
                "num_format": "#,##0",
                "font_color": "#0F172A",
            }
        )
        fmt_total_pct = wb.add_format(
            {
                "bold": True,
                "bg_color": "#DBEAFE",
                "border": 1,
                "num_format": "0.0%",
                "font_color": "#0F172A",
            }
        )
        fmt_total_dec = wb.add_format(
            {
                "bold": True,
                "bg_color": "#DBEAFE",
                "border": 1,
                "num_format": "₹#,##0.00",
                "font_color": "#0F172A",
            }
        )
        fmt_text = wb.add_format({"border": 1, "font_color": "#0F172A"})
        fmt_int = wb.add_format({"border": 1, "num_format": "#,##0"})
        fmt_inr = wb.add_format({"border": 1, "num_format": "₹#,##0"})
        fmt_dec = wb.add_format({"border": 1, "num_format": "₹#,##0.00"})
        fmt_pct = wb.add_format({"border": 1, "num_format": "0.0%"})
        fmt_bullet = wb.add_format(
            {"text_wrap": True, "valign": "vcenter", "font_color": "#0F172A", "border": 1}
        )
        fmt_red = wb.add_format({"font_color": "#DC2626", "bold": True})
        fmt_green = wb.add_format({"font_color": "#15803D", "bold": True})

        def write_styled_table(ws, df_in: pd.DataFrame, start_row: int, title: str):
            ws.write(start_row, 0, title, fmt_title)
            hdr_row = start_row + 1
            if df_in.empty:
                ws.write(hdr_row, 0, "No data available.", fmt_text)
                return hdr_row + 2

            df_prep = df_in.copy()
            pct_cols = [c for c in df_prep.columns if "%" in c]
            for pc in pct_cols:
                df_prep[pc] = (
                    pd.to_numeric(df_prep[pc], errors="coerce").fillna(0.0) / 100.0
                )

            for col_idx, col_name in enumerate(df_prep.columns):
                ws.write(hdr_row, col_idx, col_name, fmt_header)
            ws.set_row(hdr_row, 28)

            first_col_name = df_prep.columns[0]
            for r_offset, (_, row) in enumerate(df_prep.iterrows()):
                r_idx = hdr_row + 1 + r_offset
                is_total = str(row[first_col_name]).upper() == "GRAND TOTAL"
                for c_idx, col_name in enumerate(df_prep.columns):
                    val = row[col_name]
                    if pd.isna(val):
                        val = ""
                    if "%" in col_name:
                        fmt = fmt_total_pct if is_total else fmt_pct
                    elif "Cost/KG" in col_name:
                        fmt = fmt_total_dec if is_total else fmt_dec
                    elif "Cost" in col_name and "Routes" not in col_name:
                        fmt = fmt_total_inr if is_total else fmt_inr
                    elif any(k in col_name for k in ["Trips", "KG", "Routes", "Capacity"]):
                        fmt = fmt_total_int if is_total else fmt_int
                    else:
                        fmt = fmt_total_text if is_total else fmt_text
                    ws.write(r_idx, c_idx, val, fmt)

            last_row = hdr_row + len(df_prep)
            for c_idx, col_name in enumerate(df_prep.columns):
                if col_name in ("Cost Diff (₹)", "Cost Diff (%)", "Cost/KG Diff"):
                    ws.conditional_format(
                        hdr_row + 1,
                        c_idx,
                        last_row,
                        c_idx,
                        {"type": "cell", "criteria": ">", "value": 0, "format": fmt_red},
                    )
                    ws.conditional_format(
                        hdr_row + 1,
                        c_idx,
                        last_row,
                        c_idx,
                        {"type": "cell", "criteria": "<", "value": 0, "format": fmt_green},
                    )
                elif col_name.startswith("Util %"):
                    ws.conditional_format(
                        hdr_row + 1,
                        c_idx,
                        last_row,
                        c_idx,
                        {
                            "type": "cell",
                            "criteria": "between",
                            "minimum": 0.0001,
                            "maximum": 0.5999,
                            "format": fmt_red,
                        },
                    )
                    ws.conditional_format(
                        hdr_row + 1,
                        c_idx,
                        last_row,
                        c_idx,
                        {"type": "cell", "criteria": ">=", "value": 0.60, "format": fmt_green},
                    )

            for c_idx, col_name in enumerate(df_prep.columns):
                max_len = max(
                    len(str(col_name)),
                    int(df_prep[col_name].astype(str).str.len().max())
                    if len(df_prep)
                    else 0,
                )
                ws.set_column(c_idx, c_idx, min(max(max_len + 4, 13), 36))

            return last_row + 2

        def rename_for_export(df_in: pd.DataFrame) -> pd.DataFrame:
            rmap = {
                "Route_Pair": "Route Pair",
                "LH_Type": "LH Type",
                "Direction": "Direction",
                "Trips_Incr_Routes": "Trips ↑ Routes",
                "Trips_Decr_Routes": "Trips ↓ Routes",
                "Cost_Incr_Routes": "Cost ↑ Routes",
                "Cost_Decr_Routes": "Cost ↓ Routes",
                "Base_Trips": f"Trips ({base_month})",
                "Compare_Trips": f"Trips ({compare_month})",
                "Trips_Diff": "Trips Diff",
                "Base_Cost": f"Cost ₹ ({base_month})",
                "Compare_Cost": f"Cost ₹ ({compare_month})",
                "Cost_Diff": "Cost Diff (₹)",
                "Cost_Diff_%": "Cost Diff (%)",
                "Base_Capacity_KG": f"Capacity KG ({base_month})",
                "Compare_Capacity_KG": f"Capacity KG ({compare_month})",
                "Base_Weight_KG": f"Weight KG ({base_month})",
                "Compare_Weight_KG": f"Weight KG ({compare_month})",
                "Weight_Diff_KG": "Weight Diff (KG)",
                "Base_Util_%": f"Util % ({base_month})",
                "Compare_Util_%": f"Util % ({compare_month})",
                "Util_Diff_%": "Util Diff (%)",
                "Base_Cost_per_KG": f"Cost/KG ({base_month})",
                "Compare_Cost_per_KG": f"Cost/KG ({compare_month})",
                "Cost_per_KG_Diff": "Cost/KG Diff",
            }
            drop_cols = ["Capacity_Diff_KG", "Weight_Diff_%"]
            clean = df_in.drop(
                columns=[c for c in drop_cols if c in df_in.columns], errors="ignore"
            )
            return clean.rename(columns=rmap)

        # SHEET 1: Key Highlights
        ws1 = wb.add_worksheet("Key Highlights")
        ws1.hide_gridlines(2)
        ws1.write(
            0,
            0,
            f"{section_label} — Route & Line-Haul Comparison: {base_month} vs {compare_month}",
            fmt_title,
        )

        scope_str = "ALL UNFILTERED DATA" if export_all_flag else "ACTIVE FILTERED VIEW"
        lh_str = ", ".join(active_lh) if active_lh else "All LH Types"
        rt_str = (
            "All Route Pairs"
            if not active_routes
            else (
                f"{len(active_routes)} Selected Routes"
                if len(active_routes) > 5
                else ", ".join(active_routes)
            )
        )
        banner_rows = [
            ("Report Category", section_label),
            ("Comparison Period", f"{base_month} (Base) vs {compare_month} (Compare)"),
            ("Export Scope", scope_str),
            ("Line-Haul Filter", lh_str),
            ("Route Filter", rt_str),
            ("Exported On", datetime.now().strftime("%d-%b-%Y %I:%M %p")),
        ]
        for idx, (k, v) in enumerate(banner_rows, start=2):
            ws1.write(idx, 0, k, fmt_banner_lbl)
            ws1.merge_range(idx, 1, idx, 6, v, fmt_banner_val)

        ws1.write(9, 0, "Key Highlights", fmt_title)
        for idx, b in enumerate(highlights, start=10):
            plain_b = b.replace("**", "")
            ws1.merge_range(idx, 0, idx, 10, f"• {plain_b}", fmt_bullet)
            ws1.set_row(idx, 24)

        lh_start = 11 + len(highlights) + 1
        lh_export = rename_for_export(lh_summary)
        write_styled_table(
            ws1, lh_export, lh_start, f"{section_label} — Line-Haul Type Comparison"
        )
        ws1.set_column(0, 0, 22)

        # SHEET 2: Route Comparison
        ws2 = wb.add_worksheet("Route Comparison")
        route_export = rename_for_export(route_summary)
        next_r = write_styled_table(
            ws2,
            route_export,
            0,
            f"{section_label} — Route Pair Comparison ({base_month} vs {compare_month})",
        )
        ws2.freeze_panes(2, 1)

        dir_export = rename_for_export(direction_summary)
        write_styled_table(
            ws2,
            dir_export,
            next_r + 1,
            f"{section_label} — UP / DOWN Direction Breakdown ({base_month} vs {compare_month})",
        )

        # SHEET 3: Filtered Raw Data
        ws3 = wb.add_worksheet("Filtered Raw Data")
        raw_clean = raw_export_df.drop(
            columns=[c for c in INTERNAL_HIDDEN_COLS if c in raw_export_df.columns],
            errors="ignore",
        ).copy()
        raw_clean = order_dataframe_columns(raw_clean)

        for c_idx, col_name in enumerate(raw_clean.columns):
            ws3.write(0, c_idx, col_name, fmt_header)
        ws3.set_row(0, 24)
        ws3.freeze_panes(1, 0)

        col_types = {}
        for col_name in raw_clean.columns:
            if col_name in ("Trip_Cost", "TripCost_Raw"):
                col_types[col_name] = fmt_inr
            elif col_name in ("Cost_per_KG",):
                col_types[col_name] = fmt_dec
            elif col_name in ("Utilization_%",):
                col_types[col_name] = wb.add_format({"border": 1, "num_format": "0.0"})
            elif col_name in (
                "Vehicle_Capacity_KG",
                "Carried_Weight_KG",
                "VehicleCapacity_Raw",
                "CarriedWeight_Raw",
            ):
                col_types[col_name] = fmt_int
            else:
                col_types[col_name] = fmt_text

        records = raw_clean.to_numpy()
        col_names = list(raw_clean.columns)
        for r_idx, row_vals in enumerate(records, start=1):
            for c_idx, val in enumerate(row_vals):
                if pd.isna(val):
                    val = ""
                ws3.write(r_idx, c_idx, val, col_types[col_names[c_idx]])

        if len(raw_clean) > 0:
            ws3.autofilter(0, 0, len(raw_clean), len(col_names) - 1)
        for c_idx, col_name in enumerate(col_names):
            ws3.set_column(c_idx, c_idx, min(max(len(col_name) + 4, 14), 28))

    return output.getvalue()


# ==============================================================================
# MODULAR WORKSPACE RENDERER (SHARED BY CONTRACTUAL & MARKET TABS)
# ==============================================================================
def init_section_state(sec: str):
    defaults = {
        f"{sec}_dataset_signature": None,
        f"{sec}_master_df": None,
        f"{sec}_original_parquet": None,
        f"{sec}_baseline_totals": None,
        f"{sec}_edited_row_ids": set(),
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


def render_comparison_workspace(
    section_key: str,
    section_label: str,
    example_hint: str,
):
    """Render a complete, isolated comparison workspace for Contractual or Market."""
    init_section_state(section_key)

    k_sig = f"{section_key}_dataset_signature"
    k_df = f"{section_key}_master_df"
    k_pq = f"{section_key}_original_parquet"
    k_base = f"{section_key}_baseline_totals"
    k_edits = f"{section_key}_edited_row_ids"

    has_data = (
        st.session_state[k_df] is not None and not st.session_state[k_df].empty
    )

    # --------------------------------------------------------------------------
    # FILE UPLOADER (COLLAPSIBLE ONCE LOADED)
    # --------------------------------------------------------------------------
    with st.expander(
        f"📁 Upload {section_label} Excel Files (.xlsx) — Click to Manage Files"
        if has_data
        else f"📁 Upload 2 or More Monthly {section_label} Excel Files (.xlsx)",
        expanded=not has_data,
    ):
        uploaded_files = st.file_uploader(
            f"Upload raw monthly {section_label} .xlsx files ({example_hint})",
            type=["xlsx"],
            accept_multiple_files=True,
            key=f"{section_key}_xlsx_uploader",
        )

        if uploaded_files:
            file_payloads_list = []
            multi_sheet_files = []

            for uf in uploaded_files:
                fbytes = uf.getvalue()
                sheets = inspect_excel_sheets(fbytes, uf.name)
                default_sheet = pick_default_sheet(sheets, section_key)
                selected_sheet = default_sheet
                if len(sheets) > 1:
                    multi_sheet_files.append((uf.name, sheets, default_sheet))
                file_payloads_list.append([uf.name, fbytes, selected_sheet])

            if multi_sheet_files:
                st.caption(
                    "Multiple tabs detected — auto-selected main sheet (change if needed):"
                )
                s_cols = st.columns(min(len(multi_sheet_files), 3))
                for idx, (fname, sheets, def_sheet) in enumerate(multi_sheet_files):
                    chosen = s_cols[idx % len(s_cols)].selectbox(
                        f"Sheet for {fname}",
                        options=sheets,
                        index=sheets.index(def_sheet),
                        key=f"{section_key}_sheet_pick_{fname}",
                    )
                    for item in file_payloads_list:
                        if item[0] == fname:
                            item[2] = chosen

            file_payloads = tuple((x[0], x[1], x[2]) for x in file_payloads_list)
            signature = tuple((x[0], len(x[1]), x[2]) for x in file_payloads)

            if st.session_state[k_sig] != signature:
                with st.spinner(
                    f"Reading {section_label} Excel files & building fast Parquet cache..."
                ):
                    pq_bytes, base_totals = build_combined_parquet(file_payloads)
                    loaded_df = pq.read_table(io.BytesIO(pq_bytes)).to_pandas()

                    st.session_state[k_sig] = signature
                    st.session_state[k_pq] = pq_bytes
                    st.session_state[k_df] = loaded_df
                    st.session_state[k_base] = base_totals
                    st.session_state[k_edits] = set()
                st.rerun()

    if st.session_state[k_df] is None or st.session_state[k_df].empty:
        st.info(
            f"Upload your monthly **{section_label}** `.xlsx` files above ({example_hint}) to start the comparison."
        )
        return

    master_df: pd.DataFrame = st.session_state[k_df]
    baseline_totals: Dict[str, float] = st.session_state[k_base]

    month_order_df = (
        master_df[["Month", "_month_sort"]]
        .drop_duplicates()
        .sort_values("_month_sort")
    )
    available_months = month_order_df["Month"].tolist()

    if len(available_months) < 2:
        st.warning(
            f"Only 1 month detected ({available_months[0] if available_months else 'None'}). "
            f"Upload at least 2 monthly {section_label} files to run a Month-vs-Month comparison."
        )
        return

    default_base = available_months[-2]
    default_compare = available_months[-1]
    all_lh_types = sorted(master_df["LH_Type"].dropna().unique().tolist())

    k_flt_base = f"{section_key}_flt_base_month"
    k_flt_comp = f"{section_key}_flt_compare_month"
    k_flt_lh = f"{section_key}_flt_lh"
    k_flt_rt = f"{section_key}_flt_routes"
    k_flt_srch = f"{section_key}_flt_search"

    if k_flt_base not in st.session_state or st.session_state[k_flt_base] not in available_months:
        st.session_state[k_flt_base] = default_base
    if k_flt_comp not in st.session_state or st.session_state[k_flt_comp] not in available_months:
        st.session_state[k_flt_comp] = default_compare
    if k_flt_lh not in st.session_state:
        st.session_state[k_flt_lh] = all_lh_types
    if k_flt_rt not in st.session_state:
        st.session_state[k_flt_rt] = []
    if k_flt_srch not in st.session_state:
        st.session_state[k_flt_srch] = ""

    # --------------------------------------------------------------------------
    # QUICK COMPARISON & LH SHORTCUT BAR
    # --------------------------------------------------------------------------
    q_cols = st.columns([2.2, 1.3, 1.3, 1.2, 1.5])
    with q_cols[0]:
        preset_pairs = []
        if len(available_months) >= 2:
            preset_pairs.append((available_months[-2], available_months[-1]))
        if len(available_months) >= 3:
            preset_pairs.append((available_months[-3], available_months[-2]))
            preset_pairs.append((available_months[-3], available_months[-1]))
        p_cols = st.columns(len(preset_pairs))
        for i, (m1, m2) in enumerate(preset_pairs):
            if p_cols[i].button(
                f"{m1} vs {m2}",
                use_container_width=True,
                key=f"{section_key}_preset_{i}",
            ):
                st.session_state[k_flt_base] = m1
                st.session_state[k_flt_comp] = m2
                st.rerun()

    with q_cols[1]:
        if "National LH" in all_lh_types:
            if st.button(
                "🎯 National LH Only",
                use_container_width=True,
                key=f"{section_key}_btn_nat",
            ):
                st.session_state[k_flt_lh] = ["National LH"]
                st.session_state[k_flt_rt] = []
                st.rerun()

    with q_cols[2]:
        if st.button(
            "🌐 All LH Types",
            use_container_width=True,
            key=f"{section_key}_btn_all_lh",
        ):
            st.session_state[k_flt_lh] = all_lh_types
            st.rerun()

    with q_cols[3]:
        if st.button(
            "🔄 Reset Filters",
            use_container_width=True,
            key=f"{section_key}_btn_reset_flt",
        ):
            st.session_state[k_flt_base] = default_base
            st.session_state[k_flt_comp] = default_compare
            st.session_state[k_flt_lh] = all_lh_types
            st.session_state[k_flt_rt] = []
            st.session_state[k_flt_srch] = ""
            st.rerun()

    with q_cols[4]:
        edit_cnt = len(st.session_state[k_edits])
        if st.button(
            f"↩️ Reset All Edits ({edit_cnt})" if edit_cnt > 0 else "↩️ Reset All Edits",
            disabled=(edit_cnt == 0),
            use_container_width=True,
            key=f"{section_key}_btn_reset_edits",
        ):
            st.session_state[k_df] = pq.read_table(
                io.BytesIO(st.session_state[k_pq])
            ).to_pandas()
            st.session_state[k_edits] = set()
            st.success(f"Restored all original uploaded {section_label} values.")
            st.rerun()

    # --------------------------------------------------------------------------
    # MAIN FILTER CONTROL BAR
    # --------------------------------------------------------------------------
    f1, f2, f3, f4, f5 = st.columns([1.15, 1.15, 1.8, 2.0, 1.7])

    with f1:
        base_month = st.selectbox(
            "Base Month",
            options=available_months,
            key=k_flt_base,
        )
    with f2:
        compare_month = st.selectbox(
            "Compare Month",
            options=available_months,
            key=k_flt_comp,
        )
    with f3:
        selected_lh = st.multiselect(
            "Line-Haul Type (LH)",
            options=all_lh_types,
            key=k_flt_lh,
        )

    lh_scoped_df = (
        master_df[master_df["LH_Type"].isin(selected_lh)]
        if selected_lh
        else master_df.iloc[0:0]
    )
    available_route_pairs = sorted(
        lh_scoped_df["Route_Pair"].dropna().unique().tolist()
    )

    valid_selected_routes = [
        r for r in st.session_state[k_flt_rt] if r in available_route_pairs
    ]
    if valid_selected_routes != st.session_state[k_flt_rt]:
        st.session_state[k_flt_rt] = valid_selected_routes

    with f4:
        selected_routes = st.multiselect(
            "Route Pair Filter",
            options=available_route_pairs,
            placeholder="All Route Pairs",
            key=k_flt_rt,
        )
    with f5:
        search_text = st.text_input(
            "Quick Search",
            placeholder="Route, Vehicle No, Vendor...",
            key=k_flt_srch,
        )

    if base_month == compare_month:
        st.warning(
            "Base Month and Compare Month are the same. Pick two different months to compare."
        )

    # --------------------------------------------------------------------------
    # APPLY FILTERS
    # --------------------------------------------------------------------------
    active_months = [base_month, compare_month]
    mask = master_df["Month"].isin(active_months)
    if selected_lh:
        mask &= master_df["LH_Type"].isin(selected_lh)
    else:
        mask &= False

    if selected_routes:
        mask &= master_df["Route_Pair"].isin(selected_routes)

    if search_text.strip():
        q = search_text.strip().upper()
        s_mask = (
            master_df["Route_Pair"].str.upper().str.contains(q, na=False, regex=False)
            | master_df["Route_Validation"]
            .str.upper()
            .str.contains(q, na=False, regex=False)
            | master_df["Vehicle_No"].str.upper().str.contains(q, na=False, regex=False)
            | master_df["Vendor_Name"]
            .str.upper()
            .str.contains(q, na=False, regex=False)
        )
        mask &= s_mask

    filtered_df = master_df.loc[mask].copy()

    # --------------------------------------------------------------------------
    # DUCKDB AGGREGATIONS
    # --------------------------------------------------------------------------
    route_summary_raw = run_comparison_query(
        filtered_df, base_month, compare_month, ["Route_Pair"]
    )
    direction_summary_raw = run_comparison_query(
        filtered_df, base_month, compare_month, ["Route_Pair", "Direction"]
    )
    lh_summary_raw = run_comparison_query(
        filtered_df, base_month, compare_month, ["LH_Type"]
    )

    if not lh_summary_raw.empty:
        lh_route_grp = run_comparison_query(
            filtered_df, base_month, compare_month, ["LH_Type", "Route_Pair"]
        )
        cnt_agg = lh_route_grp.groupby("LH_Type", as_index=False).agg(
            Trips_Incr_Routes=("Trips_Diff", lambda s: int((s > 0).sum())),
            Trips_Decr_Routes=("Trips_Diff", lambda s: int((s < 0).sum())),
            Cost_Incr_Routes=("Cost_Diff", lambda s: int((s > 0).sum())),
            Cost_Decr_Routes=("Cost_Diff", lambda s: int((s < 0).sum())),
        )
        lh_summary_raw = lh_summary_raw.merge(cnt_agg, on="LH_Type", how="left")
        for cc in [
            "Trips_Incr_Routes",
            "Trips_Decr_Routes",
            "Cost_Incr_Routes",
            "Cost_Decr_Routes",
        ]:
            lh_summary_raw[cc] = lh_summary_raw[cc].fillna(0).astype(int)

    # --------------------------------------------------------------------------
    # DATA CHECK (TOTAL MATCH) STATUS BAR
    # --------------------------------------------------------------------------
    processed_rows = len(master_df)
    uploaded_rows = int(baseline_totals["uploaded_rows"])
    master_cost = float(master_df["Trip_Cost"].sum())

    filtered_cost = float(filtered_df["Trip_Cost"].sum())
    filtered_wt = float(filtered_df["Carried_Weight_KG"].sum())
    summary_cost = (
        float(
            route_summary_raw["Base_Cost"].sum()
            + route_summary_raw["Compare_Cost"].sum()
        )
        if not route_summary_raw.empty and base_month != compare_month
        else (
            float(route_summary_raw["Base_Cost"].sum())
            if not route_summary_raw.empty
            else 0.0
        )
    )
    summary_wt = (
        float(
            route_summary_raw["Base_Weight_KG"].sum()
            + route_summary_raw["Compare_Weight_KG"].sum()
        )
        if not route_summary_raw.empty and base_month != compare_month
        else (
            float(route_summary_raw["Base_Weight_KG"].sum())
            if not route_summary_raw.empty
            else 0.0
        )
    )

    rows_match = processed_rows == uploaded_rows
    cost_match = abs(filtered_cost - summary_cost) < 1.0
    wt_match = abs(filtered_wt - summary_wt) < 1.0
    all_matched = rows_match and cost_match and wt_match

    edit_note = ""
    if len(st.session_state[k_edits]) > 0:
        cost_delta_edit = master_cost - baseline_totals["file_cost"]
        edit_note = (
            f" &nbsp;|&nbsp; <b>Live Edits Active:</b> {len(st.session_state[k_edits])} row(s) "
            f"(Net Cost Change vs Original File: {fmt_signed_inr(cost_delta_edit)})"
        )

    status_badge = "✅ <b>TOTAL MATCHED</b>" if all_matched else "⚠️ <b>CHECK MISMATCH</b>"
    bar_class = "check-bar" if all_matched else "check-bar check-bar-warn"

    st.markdown(
        f"""
        <div class="{bar_class}">
            <b>Data Check (Total Match):</b> {status_badge}
            &nbsp;|&nbsp; <b>Rows:</b> {uploaded_rows:,} uploaded / {processed_rows:,} processed ({len(filtered_df):,} in active filter)
            &nbsp;|&nbsp; <b>Filtered Cost:</b> {fmt_inr(filtered_cost)} vs Summary {fmt_inr(summary_cost)}
            &nbsp;|&nbsp; <b>Filtered Weight:</b> {filtered_wt:,.0f} KG vs Summary {summary_wt:,.0f} KG
            {edit_note}
        </div>
        """,
        unsafe_allow_html=True,
    )

    # --------------------------------------------------------------------------
    # COST & SAVINGS SUMMARY (KPI CARDS)
    # --------------------------------------------------------------------------
    st.markdown(
        f'<div class="section-title">{section_label} — Cost & Savings Summary</div>',
        unsafe_allow_html=True,
    )

    if route_summary_raw.empty:
        st.warning("No rows match your current filter selection. Try resetting filters.")
        return

    tot_b_trips = int(route_summary_raw["Base_Trips"].sum())
    tot_c_trips = int(route_summary_raw["Compare_Trips"].sum())
    tot_t_diff = tot_c_trips - tot_b_trips
    tot_t_pct = (tot_t_diff / tot_b_trips * 100.0) if tot_b_trips > 0 else 0.0

    tot_b_cost = float(route_summary_raw["Base_Cost"].sum())
    tot_c_cost = float(route_summary_raw["Compare_Cost"].sum())
    tot_cost_diff = tot_c_cost - tot_b_cost
    tot_cost_pct = (tot_cost_diff / tot_b_cost * 100.0) if tot_b_cost > 0 else 0.0

    tot_b_wt = float(route_summary_raw["Base_Weight_KG"].sum())
    tot_c_wt = float(route_summary_raw["Compare_Weight_KG"].sum())
    tot_wt_diff = tot_c_wt - tot_b_wt
    tot_wt_pct = (tot_wt_diff / tot_b_wt * 100.0) if tot_b_wt > 0 else 0.0

    tot_b_cap = float(route_summary_raw["Base_Capacity_KG"].sum())
    tot_c_cap = float(route_summary_raw["Compare_Capacity_KG"].sum())
    tot_b_util = (tot_b_wt / tot_b_cap * 100.0) if tot_b_cap > 0 else 0.0
    tot_c_util = (tot_c_wt / tot_c_cap * 100.0) if tot_c_cap > 0 else 0.0
    tot_u_diff = tot_c_util - tot_b_util

    tot_b_cpkg = (tot_b_cost / tot_b_wt) if tot_b_wt > 0 else 0.0
    tot_c_cpkg = (tot_c_cost / tot_c_wt) if tot_c_wt > 0 else 0.0
    tot_cpkg_diff = tot_c_cpkg - tot_b_cpkg

    cost_inc_routes = int((route_summary_raw["Cost_Diff"] > 0).sum())
    cost_dec_routes = int((route_summary_raw["Cost_Diff"] < 0).sum())
    trips_inc_routes = int((route_summary_raw["Trips_Diff"] > 0).sum())
    trips_dec_routes = int((route_summary_raw["Trips_Diff"] < 0).sum())

    k1, k2, k3, k4, k5, k6 = st.columns(6)

    cost_cls = (
        "delta-pos-bad"
        if tot_cost_diff > 0
        else ("delta-neg-good" if tot_cost_diff < 0 else "delta-neutral")
    )
    util_cls = (
        "delta-neg-good"
        if tot_u_diff > 0
        else ("delta-pos-bad" if tot_u_diff < 0 else "delta-neutral")
    )
    wt_cls = (
        "delta-neg-good"
        if tot_wt_diff > 0
        else ("delta-pos-bad" if tot_wt_diff < 0 else "delta-neutral")
    )
    cpkg_cls = (
        "delta-pos-bad"
        if tot_cpkg_diff > 0
        else ("delta-neg-good" if tot_cpkg_diff < 0 else "delta-neutral")
    )

    with k1:
        st.markdown(
            f"""<div class="kpi-card">
                <div class="kpi-label">Total Cost ({compare_month})</div>
                <div class="kpi-value">{fmt_inr(tot_c_cost)}</div>
                <div class="kpi-sub">Base ({base_month}): {fmt_inr(tot_b_cost)}<br>
                <span class="{cost_cls}">{fmt_signed_inr(tot_cost_diff)} ({tot_cost_pct:+.1f}%)</span></div>
            </div>""",
            unsafe_allow_html=True,
        )
    with k2:
        st.markdown(
            f"""<div class="kpi-card">
                <div class="kpi-label">Total Trips ({compare_month})</div>
                <div class="kpi-value">{tot_c_trips:,}</div>
                <div class="kpi-sub">Base ({base_month}): {tot_b_trips:,}<br>
                <span class="delta-neutral">{tot_t_diff:+,} ({tot_t_pct:+.1f}%)</span></div>
            </div>""",
            unsafe_allow_html=True,
        )
    with k3:
        st.markdown(
            f"""<div class="kpi-card">
                <div class="kpi-label">Carried Weight ({compare_month})</div>
                <div class="kpi-value">{tot_c_wt:,.0f} KG</div>
                <div class="kpi-sub">Base ({base_month}): {tot_b_wt:,.0f} KG<br>
                <span class="{wt_cls}">{tot_wt_diff:+,.0f} KG ({tot_wt_pct:+.1f}%)</span></div>
            </div>""",
            unsafe_allow_html=True,
        )
    with k4:
        st.markdown(
            f"""<div class="kpi-card">
                <div class="kpi-label">Utilization % ({compare_month})</div>
                <div class="kpi-value">{tot_c_util:.1f}%</div>
                <div class="kpi-sub">Base ({base_month}): {tot_b_util:.1f}%<br>
                <span class="{util_cls}">{tot_u_diff:+.1f}% pts</span></div>
            </div>""",
            unsafe_allow_html=True,
        )
    with k5:
        st.markdown(
            f"""<div class="kpi-card">
                <div class="kpi-label">Cost per KG ({compare_month})</div>
                <div class="kpi-value">₹{tot_c_cpkg:,.2f}</div>
                <div class="kpi-sub">Base ({base_month}): ₹{tot_b_cpkg:,.2f}<br>
                <span class="{cpkg_cls}">{tot_cpkg_diff:+.2f} ₹/KG</span></div>
            </div>""",
            unsafe_allow_html=True,
        )
    with k6:
        st.markdown(
            f"""<div class="kpi-card">
                <div class="kpi-label">Route Pair Counts</div>
                <div class="kpi-value">{len(route_summary_raw):,} Pairs</div>
                <div class="kpi-sub">
                Cost: <span class="delta-pos-bad">↑{cost_inc_routes}</span> / <span class="delta-neg-good">↓{cost_dec_routes}</span><br>
                Trips: ↑{trips_inc_routes} / ↓{trips_dec_routes}
                </div>
            </div>""",
            unsafe_allow_html=True,
        )

    # --------------------------------------------------------------------------
    # KEY HIGHLIGHTS + EXCEL DOWNLOAD
    # --------------------------------------------------------------------------
    highlights = build_key_highlights(
        route_summary_raw, lh_summary_raw, base_month, compare_month, section_label
    )

    hl_col, exp_col = st.columns([3.4, 1.2])
    with hl_col:
        st.markdown('<div class="section-title">Key Highlights</div>', unsafe_allow_html=True)
        hl_html = "<div class='highlights-box'><ul style='margin:0; padding-left:18px; line-height:1.65; font-size:0.9rem;'>"
        for b in highlights:
            b_fmt = re.sub(r"\*\*(.*?)\*\*", r"<b>\1</b>", b)
            hl_html += f"<li>{b_fmt}</li>"
        hl_html += "</ul></div>"
        st.markdown(hl_html, unsafe_allow_html=True)

    with exp_col:
        st.markdown('<div class="section-title">Excel Download</div>', unsafe_allow_html=True)
        export_all = st.checkbox(
            "Export All Unfiltered Rows",
            value=False,
            key=f"{section_key}_export_all_chk",
            help="Unchecked = exports only currently filtered data (with live edits).",
        )
        export_source_df = master_df if export_all else filtered_df

        lh_for_xl = add_top_grand_total(
            run_comparison_query(export_source_df, base_month, compare_month, ["LH_Type"])
            if export_all
            else lh_summary_raw,
            "LH_Type",
        )
        rt_for_xl = add_top_grand_total(
            run_comparison_query(
                export_source_df, base_month, compare_month, ["Route_Pair"]
            )
            if export_all
            else route_summary_raw,
            "Route_Pair",
        )
        dir_for_xl = (
            run_comparison_query(
                export_source_df, base_month, compare_month, ["Route_Pair", "Direction"]
            )
            if export_all
            else direction_summary_raw
        )

        safe_b = base_month.replace(" ", "")
        safe_c = compare_month.replace(" ", "")
        scope_tag = "AllData" if export_all else "Filtered"
        dl_filename = (
            f"{section_label.replace(' ', '_')}_Comparison_{safe_b}_vs_{safe_c}_{scope_tag}.xlsx"
        )

        excel_bytes = build_formatted_excel(
            highlights=highlights,
            lh_summary=lh_for_xl,
            route_summary=rt_for_xl,
            direction_summary=dir_for_xl,
            raw_export_df=export_source_df,
            base_month=base_month,
            compare_month=compare_month,
            active_lh=selected_lh,
            active_routes=selected_routes,
            export_all_flag=export_all,
            section_label=section_label,
        )
        st.download_button(
            label=f"📥 Download {section_label} Excel",
            data=excel_bytes,
            file_name=dl_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
            key=f"{section_key}_dl_btn",
        )

    # --------------------------------------------------------------------------
    # SUB-TABS: ROUTE COMPARISON & DRILL-DOWN | LH-WISE COMPARISON
    # --------------------------------------------------------------------------
    sub_route, sub_lh = st.tabs(
        [
            "📍 Route & Line-Haul Comparison (with + Drill-Down & Live Edit)",
            "📊 Line-Haul Type Comparison (LH-Wise)",
        ]
    )

    with sub_lh:
        st.markdown(
            f'<div class="section-title">{section_label} — Line-Haul Type Comparison ({base_month} vs {compare_month})</div>',
            unsafe_allow_html=True,
        )
        lh_display = add_top_grand_total(lh_summary_raw, "LH_Type")
        styled_lh = style_comparison_table(
            lh_display,
            base_month,
            compare_month,
            id_cols=["LH_Type"],
            extra_cols=[
                "Trips_Incr_Routes",
                "Trips_Decr_Routes",
                "Cost_Incr_Routes",
                "Cost_Decr_Routes",
            ],
        )
        st.dataframe(styled_lh, use_container_width=True, hide_index=True)

    with sub_route:
        s1, s2, s3 = st.columns([2.2, 1.5, 1.5])
        with s1:
            st.markdown(
                f'<div class="section-title">{section_label} — Route Pair Comparison ({base_month} vs {compare_month})</div>',
                unsafe_allow_html=True,
            )
        with s2:
            sort_option = st.selectbox(
                "Sort Route Pairs By",
                options=[
                    "Route Pair (A → Z)",
                    "Highest Cost Increase (₹)",
                    "Highest Cost Savings (₹)",
                    f"Highest Cost ({compare_month})",
                    "Lowest Utilization %",
                ],
                label_visibility="collapsed",
                key=f"{section_key}_sort_opt",
            )
        with s3:
            show_extra_cols = st.checkbox(
                "Show Extra Columns in Raw Edit",
                value=False,
                key=f"{section_key}_show_extra_cols",
                help="Reveals raw/secondary columns (MasterCDNo, Remarks, Raw Cost, Zone/RO, etc.) in the drill-down editor.",
            )

        route_sorted = route_summary_raw.copy()
        if sort_option == "Route Pair (A → Z)":
            route_sorted = route_sorted.sort_values("Route_Pair", ascending=True)
        elif sort_option == "Highest Cost Increase (₹)":
            route_sorted = route_sorted.sort_values("Cost_Diff", ascending=False)
        elif sort_option == "Highest Cost Savings (₹)":
            route_sorted = route_sorted.sort_values("Cost_Diff", ascending=True)
        elif sort_option.startswith("Highest Cost ("):
            route_sorted = route_sorted.sort_values("Compare_Cost", ascending=False)
        elif sort_option == "Lowest Utilization %":
            route_sorted = route_sorted.sort_values("Compare_Util_%", ascending=True)

        route_with_total = add_top_grand_total(route_sorted, "Route_Pair")
        styled_routes = style_comparison_table(
            route_with_total,
            base_month,
            compare_month,
            id_cols=["Route_Pair"],
        )
        st.dataframe(
            styled_routes,
            use_container_width=True,
            hide_index=True,
            height=min(460, 42 + 35 * len(route_with_total)),
        )

        # LEVEL 2 & 3: EXPANDABLE ROUTE PAIR DRILL-DOWN
        st.markdown(
            '<div class="section-title">Route Drill-Down (+ Expand for UP/DOWN, Cost/Capacity Split & Live Edit)</div>',
            unsafe_allow_html=True,
        )

        ordered_pairs = route_sorted["Route_Pair"].tolist()
        page_size = 15
        total_pages = max(1, (len(ordered_pairs) + page_size - 1) // page_size)

        nav1, nav2 = st.columns([2.5, 1.5])
        with nav1:
            quick_jump = st.selectbox(
                "Jump directly to a Route Pair (optional)",
                options=["-- Browse All Below --"] + ordered_pairs,
                key=f"{section_key}_drill_jump_pair",
            )
        with nav2:
            if quick_jump == "-- Browse All Below --" and total_pages > 1:
                page_num = st.number_input(
                    f"Page (1 to {total_pages})",
                    min_value=1,
                    max_value=total_pages,
                    value=1,
                    step=1,
                    key=f"{section_key}_page_num",
                )
            else:
                page_num = 1

        if quick_jump != "-- Browse All Below --":
            pairs_to_render = [quick_jump]
        else:
            start_i = (page_num - 1) * page_size
            pairs_to_render = ordered_pairs[start_i : start_i + page_size]

        for pair in pairs_to_render:
            p_row = route_sorted[route_sorted["Route_Pair"] == pair].iloc[0]
            diff_icon = (
                "🔴"
                if p_row["Cost_Diff"] > 0
                else ("🟢" if p_row["Cost_Diff"] < 0 else "⚪")
            )
            exp_label = (
                f"{diff_icon} {pair}  |  "
                f"Trips: {int(p_row['Base_Trips']):,} → {int(p_row['Compare_Trips']):,} ({int(p_row['Trips_Diff']):+,})  |  "
                f"Cost: {fmt_inr(p_row['Base_Cost'])} → {fmt_inr(p_row['Compare_Cost'])} "
                f"({fmt_signed_inr(p_row['Cost_Diff'])}, {p_row['Cost_Diff_%']:+.1f}%)  |  "
                f"Util: {p_row['Base_Util_%']:.1f}% → {p_row['Compare_Util_%']:.1f}%"
            )

            with st.expander(exp_label, expanded=(quick_jump == pair)):
                pair_raw = filtered_df[filtered_df["Route_Pair"] == pair].copy()

                # Level 2: UP / DOWN Direction Comparison
                st.markdown("**1. Direction Comparison (UP vs. DOWN)**")
                dir_sub = direction_summary_raw[
                    direction_summary_raw["Route_Pair"] == pair
                ].copy()
                dir_sub = add_top_grand_total(dir_sub, "Direction")
                st.dataframe(
                    style_comparison_table(
                        dir_sub, base_month, compare_month, id_cols=["Direction"]
                    ),
                    use_container_width=True,
                    hide_index=True,
                )

                # Level 3: Cost & Capacity Slab Split per Direction
                st.markdown(
                    "**2. Cost & Capacity Split (by Direction, Capacity KG & Per-Trip Cost)**"
                )
                slab_input = pair_raw.copy()
                slab_input["Unit_Trip_Cost"] = slab_input["Trip_Cost"].round(0)
                slab_summary = run_comparison_query(
                    slab_input,
                    base_month,
                    compare_month,
                    ["Direction", "Vehicle_Capacity_KG", "Unit_Trip_Cost"],
                )
                if not slab_summary.empty:
                    st.dataframe(
                        style_comparison_table(
                            slab_summary,
                            base_month,
                            compare_month,
                            id_cols=["Direction", "Vehicle_Capacity_KG", "Unit_Trip_Cost"],
                        ),
                        use_container_width=True,
                        hide_index=True,
                    )

                # Level 4: Row-ID Safe Live Editable Raw Table
                st.markdown(
                    f"**3. Raw Trips for {pair} ({len(pair_raw):,} rows) — Edit & Recalculate Live**"
                )
                pair_raw = order_dataframe_columns(pair_raw)
                visible_front = [c for c in FRONT_COLUMNS if c in pair_raw.columns]
                extra_back = [
                    c
                    for c in pair_raw.columns
                    if c not in visible_front and c not in INTERNAL_HIDDEN_COLS
                ]
                editor_cols = visible_front + (extra_back if show_extra_cols else [])

                editor_input = pair_raw.set_index("_row_id")[editor_cols].copy()
                disabled_cols = [
                    c
                    for c in [
                        "Route_Pair",
                        "Direction",
                        "Utilization_%",
                        "Cost_per_KG",
                        "Source_File",
                    ]
                    if c in editor_cols
                ]

                with st.form(
                    key=f"{section_key}_edit_form_{pair}", clear_on_submit=False
                ):
                    edited_df = st.data_editor(
                        editor_input,
                        use_container_width=True,
                        hide_index=True,
                        disabled=disabled_cols,
                        num_rows="fixed",
                        key=f"{section_key}_editor_{pair}",
                        column_config={
                            "Trip_Cost": st.column_config.NumberColumn(
                                "Trip Cost (₹)", format="₹%.2f"
                            ),
                            "Vehicle_Capacity_KG": st.column_config.NumberColumn(
                                "Capacity (KG)", format="%.0f"
                            ),
                            "Carried_Weight_KG": st.column_config.NumberColumn(
                                "Weight (KG)", format="%.2f"
                            ),
                            "Utilization_%": st.column_config.NumberColumn(
                                "Util %", format="%.1f%%"
                            ),
                            "Cost_per_KG": st.column_config.NumberColumn(
                                "Cost/KG (₹)", format="₹%.2f"
                            ),
                        },
                    )

                    submit_edit = st.form_submit_button(
                        "✅ Apply Changes & Recalculate", type="primary"
                    )

                    if submit_edit:
                        editable_check_cols = [
                            c for c in editor_cols if c not in disabled_cols
                        ]
                        orig_sub = editor_input[editable_check_cols]
                        new_sub = edited_df[editable_check_cols]

                        changed_mask = (
                            orig_sub.fillna("").astype(str)
                            != new_sub.fillna("").astype(str)
                        ).any(axis=1)
                        changed_ids = edited_df.index[changed_mask].tolist()

                        if not changed_ids:
                            st.info("No cell changes detected.")
                        else:
                            mdf = st.session_state[k_df]
                            id_to_pos = pd.Series(
                                mdf.index.values, index=mdf["_row_id"].values
                            )
                            target_positions = id_to_pos.loc[changed_ids].values

                            for col in editable_check_cols:
                                if col in mdf.columns:
                                    mdf.loc[target_positions, col] = edited_df.loc[
                                        changed_ids, col
                                    ].values

                            updated_slice = compute_derived_metrics(
                                mdf.loc[target_positions].copy()
                            )
                            for dcol in [
                                "Route_Validation",
                                "LH_Type",
                                "Trip_Cost",
                                "Vehicle_Capacity_KG",
                                "Carried_Weight_KG",
                                "Route_Pair",
                                "Direction",
                                "Utilization_%",
                                "Cost_per_KG",
                            ]:
                                mdf.loc[target_positions, dcol] = updated_slice[
                                    dcol
                                ].values

                            st.session_state[k_df] = mdf
                            st.session_state[k_edits].update(changed_ids)
                            st.success(
                                f"Updated {len(changed_ids)} row(s) and recalculated all {section_label} summaries."
                            )
                            st.rerun()


# ==============================================================================
# MAIN HEADER & TOP-LEVEL WORKSPACE TABS
# ==============================================================================
st.markdown(
    """
    <div class="app-header">
        <div>
            <div class="app-title">🚚 Route & Line-Haul Cost Comparison</div>
            <div class="app-subtitle">Contractual & Market Monthly Comparison • Route Pairing (UP/DOWN) • Live Drill-Down Editing • Formatted Excel Export</div>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

main_tab_contractual, main_tab_market = st.tabs(
    [
        "🚚 Contractual Cost Comparison",
        "🚛 Market Cost Comparison",
    ]
)

with main_tab_contractual:
    render_comparison_workspace(
        section_key="contractual",
        section_label="Contractual",
        example_hint="e.g., Contractual Cost Sep 2026.xlsx, Oct 2026.xlsx, Nov 2026.xlsx",
    )

with main_tab_market:
    render_comparison_workspace(
        section_key="market",
        section_label="Market",
        example_hint="e.g., Market Cost Sep 2026.xlsx, Oct 2026.xlsx, Nov 2026.xlsx",
    )
