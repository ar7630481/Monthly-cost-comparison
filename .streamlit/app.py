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
from xlsxwriter.utility import xl_col_to_name

# ==============================================================================
# PAGE CONFIGURATION & MODERN LIGHT UI CSS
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
        padding-top: 2.3rem;
        padding-bottom: 2rem;
        max-width: 98.5%;
    }
    .app-header {
        background: linear-gradient(135deg, #0F172A 0%, #1E293B 100%);
        border-radius: 12px;
        padding: 15px 22px;
        margin-bottom: 12px;
        color: #FFFFFF;
        box-shadow: 0 4px 12px rgba(15, 23, 42, 0.08);
    }
    .app-title {
        font-size: 1.35rem;
        font-weight: 700;
        color: #FFFFFF;
        margin: 0;
        letter-spacing: -0.01em;
    }
    .app-subtitle {
        font-size: 0.84rem;
        color: #CBD5E1;
        margin: 3px 0 0 0;
    }
    .kpi-card {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-top: 4px solid #2563EB;
        border-radius: 10px;
        padding: 12px 14px;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.04);
        height: 100%;
    }
    .kpi-card-red { border-top-color: #DC2626; }
    .kpi-card-green { border-top-color: #16A34A; }
    .kpi-card-slate { border-top-color: #475569; }
    .kpi-label {
        font-size: 0.72rem;
        font-weight: 700;
        color: #64748B;
        text-transform: uppercase;
        letter-spacing: 0.04em;
        margin-bottom: 4px;
    }
    .kpi-value {
        font-size: 1.3rem;
        font-weight: 800;
        color: #0F172A;
        line-height: 1.2;
    }
    .kpi-sub {
        font-size: 0.77rem;
        color: #475569;
        margin-top: 5px;
        line-height: 1.45;
    }
    .pill-bad {
        display: inline-block;
        background: #FEE2E2;
        color: #B91C1C;
        font-weight: 700;
        padding: 1px 6px;
        border-radius: 5px;
        font-size: 0.75rem;
    }
    .pill-good {
        display: inline-block;
        background: #DCFCE7;
        color: #15803D;
        font-weight: 700;
        padding: 1px 6px;
        border-radius: 5px;
        font-size: 0.75rem;
    }
    .pill-neutral {
        display: inline-block;
        background: #F1F5F9;
        color: #334155;
        font-weight: 600;
        padding: 1px 6px;
        border-radius: 5px;
        font-size: 0.75rem;
    }
    .check-bar {
        background: #FFFFFF;
        border: 1px solid #CBD5E1;
        border-left: 5px solid #16A34A;
        border-radius: 8px;
        padding: 9px 14px;
        margin-bottom: 12px;
        font-size: 0.83rem;
        color: #0F172A;
    }
    .check-bar-warn {
        border-left-color: #DC2626;
        background: #FEF2F2;
    }
    .section-title {
        font-size: 1.05rem;
        font-weight: 700;
        color: #0F172A;
        margin: 10px 0 6px 0;
    }
    .bulk-box {
        background: #F8FAFC;
        border: 1px dashed #94A3B8;
        border-radius: 8px;
        padding: 10px 12px 4px 12px;
        margin-bottom: 10px;
    }
    div[data-testid="stExpander"] {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 9px;
        margin-bottom: 8px;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.03);
    }
    div[data-testid="stDataFrame"] {
        border: 1px solid #CBD5E1;
        border-radius: 10px;
        overflow: hidden;
        box-shadow: 0 2px 8px rgba(15, 23, 42, 0.05);
    }
    button[data-baseweb="tab"] {
        font-weight: 700 !important;
        font-size: 0.92rem !important;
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

NUMERIC_CORE_COLS = {
    "Trip_Cost",
    "Vehicle_Capacity_KG",
    "Carried_Weight_KG",
    "TripCost_Raw",
    "VehicleCapacity_Raw",
    "CarriedWeight_Raw",
}

BULK_EDITABLE_COLS = [
    "Trip_Cost",
    "Vehicle_Capacity_KG",
    "Carried_Weight_KG",
    "Route_Validation",
    "LH_Type",
    "Vendor_Name",
    "Vehicle_No",
    "Month",
]

# Automatic LH_Type corrections (applied everywhere: ingestion, cached state & derived metrics)
ROUTE_LH_OVERRIDES: Dict[str, str] = {
    "PATH-VNS1": "Zonal LH",
    "VNS1-PATH": "Zonal LH",
    "GZBH-MZNH-RRKH-HRDH-RKSH": "Regional LH",
    "RKSH-HRDH-RRKH-MZNH-GZBH": "Regional LH",
    "INDH-BHOH-GWLH-DELAP": "Zonal LH",
    "DELAP-GWLH-BHOH-INDH": "Zonal LH",
    "VPIH-SRTKDH-ANKH-BDQH-BKLH": "Regional LH",
    "BKLH-BDQH-ANKH-SRTKDH-VPIH": "Regional LH",
}

CACHE_SCHEMA_VERSION = "v3_lh_overrides"


def apply_route_lh_overrides(df: pd.DataFrame) -> pd.DataFrame:
    """Force-correct LH_Type for configured routes regardless of spaces around hyphens."""
    if df is None or df.empty or "Route_Validation" not in df.columns or "LH_Type" not in df.columns:
        return df
    norm_route = (
        df["Route_Validation"]
        .fillna("")
        .astype(str)
        .str.upper()
        .str.replace(r"\s*-\s*", "-", regex=True)
        .str.strip()
    )
    mapped = norm_route.map(ROUTE_LH_OVERRIDES)
    if mapped.notna().any():
        df["LH_Type"] = np.where(mapped.notna(), mapped, df["LH_Type"])
    return df


# ==============================================================================
# HELPER FUNCTIONS: CLEANING, ROUTE PAIRING & DERIVED METRICS
# ==============================================================================
def normalize_header(col_name: str) -> str:
    return re.sub(r"\s+", " ", str(col_name).strip()).lower()


def clean_numeric_series(series: pd.Series) -> pd.Series:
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
            dir_map[r] = f"UP ({a} → {b})" if start == a else f"DOWN ({b} → {a})"

    return cleaned.map(pair_map), cleaned.map(dir_map)


def compute_derived_metrics(df: pd.DataFrame) -> pd.DataFrame:
    df["Route_Validation"] = (
        df["Route_Validation"].fillna("").astype(str).str.strip().str.upper()
    )
    df["LH_Type"] = df["LH_Type"].fillna("Unassigned").astype(str).str.strip()
    df = apply_route_lh_overrides(df)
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
    try:
        xls = pd.ExcelFile(io.BytesIO(file_bytes), engine="calamine")
        return list(xls.sheet_names)
    except Exception:
        xls = pd.ExcelFile(io.BytesIO(file_bytes), engine="openpyxl")
        return list(xls.sheet_names)


def pick_default_sheet(sheet_names: List[str], section_key: str) -> str:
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
    file_bytes: bytes, file_name: str, sheet_name: str, schema_ver: str = CACHE_SCHEMA_VERSION
) -> Tuple[bytes, int]:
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
        buf = io.BytesIO()
        pq.write_table(pa.Table.from_pandas(pd.DataFrame()), buf, compression="snappy")
        return buf.getvalue(), 0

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

    col_date = find_col(["MCD_StartDate", "StartDate", "Date", "TripDate"])
    col_lh = find_col(["LH_Type", "Line_Haul", "Line Haul", "LH Type"])
    col_route_val = find_col(
        ["Route validation", "Route  validation", "Route_Validation", "Route"]
    )
    col_route_raw = find_col(["Route"])
    col_cost_val = find_col(
        ["TripCost validation", "TripCost_Validation", "TripCost", "tripcost", "Cost", "Freight"]
    )
    col_cost_raw = find_col(["TripCost", "tripcost"])
    col_cap_val = find_col(
        ["VehicleCapacity validation", "VehicleCapacity_Validation", "VehicleCapacity", "Vehcap", "Capacity"]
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

    fallback_month, fallback_sort = extract_month_from_filename(file_name)
    if col_date is not None:
        parsed_dt = pd.to_datetime(raw_df[col_date], errors="coerce")
        out["Date"] = parsed_dt.dt.strftime("%Y-%m-%d").fillna("")
        out["Month"] = parsed_dt.dt.strftime("%b %Y").fillna(fallback_month)
        out["_month_sort"] = parsed_dt.dt.strftime("%Y%m").fillna(str(fallback_sort)).astype(int)
    else:
        out["Date"] = ""
        out["Month"] = fallback_month
        out["_month_sort"] = fallback_sort

    out["LH_Type"] = raw_df[col_lh].fillna("Unassigned").astype(str).str.strip() if col_lh else "Unassigned"
    out["Route_Validation"] = raw_df[col_route_val].fillna("").astype(str).str.strip().str.upper() if col_route_val else ""
    # Apply configured LH_Type route overrides
    override_series = out["Route_Validation"].map(ROUTE_LH_OVERRIDES)
    out["LH_Type"] = np.where(override_series.notna(), override_series, out["LH_Type"])
    out["Vehicle_No"] = raw_df[col_veh].fillna("").astype(str).str.strip().str.upper() if col_veh else ""
    out["Vendor_Name"] = raw_df[col_vendor].fillna("").astype(str).str.strip() if col_vendor else ""
    out["Trip_Cost"] = clean_numeric_series(raw_df[col_cost_val]) if col_cost_val else 0.0
    out["Vehicle_Capacity_KG"] = clean_numeric_series(raw_df[col_cap_val]) if col_cap_val else 0.0
    out["Carried_Weight_KG"] = clean_numeric_series(raw_df[col_wt_val]) if col_wt_val else 0.0

    used_orig = {
        c for c in [col_date, col_lh, col_route_val, col_cost_val, col_cap_val, col_wt_val, col_veh, col_vendor] if c is not None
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
        out["Dice_Vendor_Name"] = raw_df[col_dice_vendor].fillna("").astype(str).str.strip()
        used_orig.add(col_dice_vendor)
    if col_invoice:
        out["Invoice_No"] = raw_df[col_invoice].fillna("").astype(str).str.strip()
        used_orig.add(col_invoice)
    if col_vendor_alt and col_vendor_alt != col_vendor:
        out["Vendor_Name_Alt"] = raw_df[col_vendor_alt].fillna("").astype(str).str.strip()
        used_orig.add(col_vendor_alt)

    for orig_c in raw_df.columns:
        if orig_c in used_orig:
            continue
        clean_name = re.sub(r"\s+", "_", str(orig_c).strip())
        if clean_name in out.columns:
            clean_name = f"{clean_name}_Extra"
        series = raw_df[orig_c]
        if pd.api.types.is_datetime64_any_dtype(series):
            out[clean_name] = pd.to_datetime(series, errors="coerce").dt.strftime("%Y-%m-%d").fillna("")
        elif pd.api.types.is_numeric_dtype(series):
            out[clean_name] = pd.to_numeric(series, errors="coerce")
        else:
            out[clean_name] = series.fillna("").astype(str).str.strip()

    out["Source_File"] = file_name
    out = compute_derived_metrics(out)

    buf = io.BytesIO()
    pq.write_table(pa.Table.from_pandas(out, preserve_index=False), buf, compression="snappy")
    return buf.getvalue(), raw_row_count


@st.cache_data(show_spinner=False)
def build_combined_parquet(
    file_payloads: Tuple[Tuple[str, bytes, str], ...], schema_ver: str = CACHE_SCHEMA_VERSION
) -> Tuple[bytes, Dict[str, float]]:
    frames: List[pd.DataFrame] = []
    uploaded_rows = 0

    for fname, fbytes, sheet_name in file_payloads:
        pq_bytes, r_count = read_single_excel_to_parquet(fbytes, fname, sheet_name, CACHE_SCHEMA_VERSION)
        uploaded_rows += r_count
        if r_count > 0:
            frames.append(pq.read_table(io.BytesIO(pq_bytes)).to_pandas())

    if not frames:
        empty_buf = io.BytesIO()
        pq.write_table(pa.Table.from_pandas(pd.DataFrame()), empty_buf)
        return empty_buf.getvalue(), {"uploaded_rows": 0, "file_cost": 0.0, "file_weight": 0.0, "file_capacity": 0.0}

    combined = pd.concat(frames, ignore_index=True, sort=False)
    for col in combined.columns:
        if pd.api.types.is_object_dtype(combined[col]) or pd.api.types.is_string_dtype(combined[col]):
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
    pq.write_table(pa.Table.from_pandas(combined, preserve_index=False), out_buf, compression="snappy")
    return out_buf.getvalue(), baseline_totals


# ==============================================================================
# DUCKDB FAST AGGREGATION ENGINE (INCLUDES 'Route' COLUMN)
# ==============================================================================
@st.cache_data(show_spinner=False)
def run_comparison_query(
    df: pd.DataFrame,
    base_month: str,
    compare_month: str,
    group_cols: List[str],
    include_routes: bool = False,
) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame()

    con = duckdb.connect(":memory:")
    con.register("trips_tbl", df)

    grp_sql = ", ".join([f'"{c}"' for c in group_cols])
    route_agg_sql = (
        """, STRING_AGG(DISTINCT "Route_Validation", ' | ' ORDER BY "Route_Validation") AS "Route" """
        if include_routes
        else ""
    )

    query = f"""
        SELECT
            {grp_sql}
            {route_agg_sql},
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
        base_month, compare_month,
        base_month, compare_month,
        base_month, compare_month,
        base_month, compare_month,
        base_month, compare_month,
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
        res["Base_Capacity_KG"] > 0, (res["Base_Weight_KG"] / res["Base_Capacity_KG"]) * 100.0, 0.0
    )
    res["Compare_Util_%"] = np.where(
        res["Compare_Capacity_KG"] > 0, (res["Compare_Weight_KG"] / res["Compare_Capacity_KG"]) * 100.0, 0.0
    )
    res["Util_Diff_%"] = res["Compare_Util_%"] - res["Base_Util_%"]

    res["Base_Cost_per_KG"] = np.where(
        res["Base_Weight_KG"] > 0, res["Base_Cost"] / res["Base_Weight_KG"], 0.0
    )
    res["Compare_Cost_per_KG"] = np.where(
        res["Compare_Weight_KG"] > 0, res["Compare_Cost"] / res["Compare_Weight_KG"], 0.0
    )
    res["Cost_per_KG_Diff"] = res["Compare_Cost_per_KG"] - res["Base_Cost_per_KG"]

    return res


def add_top_grand_total(
    summary_df: pd.DataFrame, label_col: str, label_text: str = "GRAND TOTAL"
) -> pd.DataFrame:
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

    total_row = {
        col: (np.nan if pd.api.types.is_numeric_dtype(summary_df[col]) else "")
        for col in summary_df.columns
    }
    total_row[label_col] = label_text
    if "Route" in summary_df.columns and label_col != "Route":
        total_row["Route"] = f"{len(summary_df):,} Routes"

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

    for cnt_col in ["Trips_Incr_Routes", "Trips_Decr_Routes", "Cost_Incr_Routes", "Cost_Decr_Routes"]:
        if cnt_col in summary_df.columns:
            total_row[cnt_col] = int(summary_df[cnt_col].sum())

    return pd.concat([pd.DataFrame([total_row]), summary_df], ignore_index=True)


# ==============================================================================
# SHARED COLUMN ORDER & MODERN TABLE STYLING (STREAMLIT + EXCEL SYNC)
# ==============================================================================
def fmt_inr(val: float) -> str:
    sign = "-" if val < 0 else ""
    return f"{sign}₹{abs(val):,.0f}"


def fmt_signed_inr(val: float) -> str:
    sign = "+" if val > 0 else ("-" if val < 0 else "")
    return f"{sign}₹{abs(val):,.0f}"


def prepare_display_dataframe(
    df: pd.DataFrame,
    base_label: str,
    compare_label: str,
    id_cols: List[str],
    extra_cols: Optional[List[str]] = None,
    compact_mode: bool = False,
) -> pd.DataFrame:
    """Single source of truth for exact column sequence in BOTH Streamlit & Excel."""
    extra_cols = extra_cols or []
    metric_cols = (
        [
            "Base_Trips",
            "Compare_Trips",
            "Trips_Diff",
            "Base_Cost",
            "Compare_Cost",
            "Cost_Diff",
            "Cost_Diff_%",
            "Compare_Weight_KG",
            "Weight_Diff_KG",
            "Base_Util_%",
            "Compare_Util_%",
            "Util_Diff_%",
            "Compare_Cost_per_KG",
        ]
        if compact_mode
        else [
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
    )
    display_cols = [c for c in (id_cols + extra_cols + metric_cols) if c in df.columns]
    view = df[display_cols].copy()

    rename_map = {
        "Route_Pair": "Route Pair",
        "Route": "Route",
        "LH_Type": "LH Type",
        "Direction": "Direction",
        "Vehicle_Capacity_KG": "Capacity (KG)",
        "Unit_Trip_Cost": "Per-Trip Cost (₹)",
        "Trips_Incr_Routes": "Trips ↑",
        "Trips_Decr_Routes": "Trips ↓",
        "Cost_Incr_Routes": "Cost ↑",
        "Cost_Decr_Routes": "Cost ↓",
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
    return view.rename(columns=rename_map)


def style_comparison_table(
    df: pd.DataFrame,
    base_label: str,
    compare_label: str,
    id_cols: List[str],
    extra_cols: Optional[List[str]] = None,
    compact_mode: bool = False,
):
    """Apply rich executive styling (zebra rows, soft-red/green badges, arrows, bold Grand Total)."""
    view = prepare_display_dataframe(
        df, base_label, compare_label, id_cols, extra_cols, compact_mode
    )
    if view.empty:
        return view.style

    first_col = view.columns[0]

    def highlight_rows(row):
        styles = [""] * len(row)
        is_total = str(row[first_col]).upper() == "GRAND TOTAL"
        row_bg = "#E0E7FF" if is_total else ("#F8FAFC" if (row.name % 2 == 1) else "#FFFFFF")

        for idx, col in enumerate(view.columns):
            val = row[col]
            if is_total:
                cell_css = f"background-color: {row_bg}; color: #1E1B4B; font-weight: 800; border-bottom: 2px solid #2563EB;"
            else:
                cell_css = f"background-color: {row_bg}; color: #0F172A;"
                if col in ("Route Pair", "LH Type", "Direction"):
                    cell_css += " font-weight: 700;"

            if isinstance(val, (int, float, np.number)) and not pd.isna(val):
                if col in ("Cost Diff (₹)", "Cost Diff (%)", "Cost/KG Diff"):
                    if val > 0:
                        cell_css = "background-color: #FEE2E2; color: #B91C1C; font-weight: 700;"
                    elif val < 0:
                        cell_css = "background-color: #DCFCE7; color: #15803D; font-weight: 700;"
                elif col in ("Util Diff (%)", "Weight Diff (KG)"):
                    if val < 0:
                        cell_css = "background-color: #FEF2F2; color: #B91C1C; font-weight: 600;"
                    elif val > 0:
                        cell_css = "background-color: #F0FDF4; color: #15803D; font-weight: 600;"
                elif col.startswith("Util %") and val > 0:
                    if val < 60:
                        cell_css = "background-color: #FEE2E2; color: #B91C1C; font-weight: 700;"
                    else:
                        cell_css = "background-color: #DCFCE7; color: #15803D; font-weight: 700;"
                elif col == "Trips Diff":
                    if val > 0:
                        cell_css += " color: #1D4ED8; font-weight: 700;"
                    elif val < 0:
                        cell_css += " color: #B45309; font-weight: 700;"

            styles[idx] = cell_css
        return styles

    def _is_num(v) -> bool:
        return isinstance(v, (int, float, np.number)) and pd.notna(v)

    def fmt_signed_curr(v):
        if not _is_num(v):
            return "-"
        if v > 0:
            return f"▲ +₹{v:,.0f}"
        if v < 0:
            return f"▼ -₹{abs(v):,.0f}"
        return "₹0"

    def fmt_signed_pct(v):
        if not _is_num(v):
            return "-"
        if v > 0:
            return f"+{v:,.1f}%"
        if v < 0:
            return f"{v:,.1f}%"
        return "0.0%"

    def fmt_signed_int(v):
        if not _is_num(v):
            return "-"
        return f"{v:+,.0f}" if v != 0 else "0"

    def fmt_safe_inr(v):
        return f"₹{v:,.0f}" if _is_num(v) else "-"

    def fmt_safe_dec(v):
        return f"₹{v:,.2f}" if _is_num(v) else "-"

    def fmt_safe_signed_dec(v):
        return f"{v:+,.2f}" if _is_num(v) else "-"

    def fmt_safe_int(v):
        return f"{v:,.0f}" if _is_num(v) else "-"

    def fmt_safe_pct(v):
        return f"{v:,.1f}%" if _is_num(v) else "-"

    fmt_dict = {}
    for col in view.columns:
        if col == "Cost Diff (₹)":
            fmt_dict[col] = fmt_signed_curr
        elif col in ("Cost Diff (%)", "Util Diff (%)"):
            fmt_dict[col] = fmt_signed_pct
        elif col in ("Trips Diff", "Weight Diff (KG)"):
            fmt_dict[col] = fmt_signed_int
        elif col == "Cost/KG Diff":
            fmt_dict[col] = fmt_safe_signed_dec
        elif "Cost ₹" in col or col == "Per-Trip Cost (₹)":
            fmt_dict[col] = fmt_safe_inr
        elif "Cost/KG" in col:
            fmt_dict[col] = fmt_safe_dec
        elif "Trips" in col or col in ("Cost ↑", "Cost ↓"):
            fmt_dict[col] = fmt_safe_int
        elif "KG" in col:
            fmt_dict[col] = fmt_safe_int
        elif "%" in col:
            fmt_dict[col] = fmt_safe_pct

    return view.style.apply(highlight_rows, axis=1).format(fmt_dict, na_rep="-")


# ==============================================================================
# EXECUTIVE 4-SHEET EXCEL EXPORT
# ROW 1 = TITLE | ROW 2 = DYNAMIC SUBTOTAL GRAND TOTAL | ROW 3 = HEADER (FILTER)
# ROW 4+ = DATA ROWS (SO GRAND TOTAL UPDATES LIVE ON EXCEL FILTER!)
# ==============================================================================
@st.cache_data(show_spinner=False)
def build_formatted_excel(
    lh_summary_data: pd.DataFrame,
    route_summary_data: pd.DataFrame,
    direction_summary_data: pd.DataFrame,
    raw_export_df: pd.DataFrame,
    base_month: str,
    compare_month: str,
    active_lh: List[str],
    active_routes: List[str],
    export_all_flag: bool,
    section_label: str,
    sort_label: str,
) -> bytes:
    """
    4-sheet executive workbook with dynamic SUBTOTAL Grand Total in Row 2:
      1. LH Summary
      2. Route Comparison (Route Pair + Route as col 1 & 2, exact active sort order)
      3. Direction Breakdown (UP/DOWN + Route in exact same Route Pair order)
      4. Filtered Raw Data (Row 2 dynamic SUBTOTAL for Cost/Cap/Weight/Util/Cost per KG)
    """
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        wb = writer.book
        font_name = "Segoe UI"

        fmt_title = wb.add_format(
            {
                "font_name": font_name,
                "bold": True,
                "font_size": 12,
                "font_color": "#0F172A",
                "bg_color": "#F1F5F9",
                "valign": "vcenter",
                "border": 1,
                "border_color": "#CBD5E1",
            }
        )
        fmt_header = wb.add_format(
            {
                "font_name": font_name,
                "bold": True,
                "font_size": 10,
                "bg_color": "#1E293B",
                "font_color": "#FFFFFF",
                "border": 1,
                "border_color": "#334155",
                "align": "center",
                "valign": "vcenter",
                "text_wrap": True,
            }
        )

        def make_cell_fmt(
            bg: str,
            num_fmt: Optional[str] = None,
            bold: bool = False,
            color: str = "#0F172A",
            align: str = "right",
            bottom_border: int = 1,
            bottom_color: str = "#CBD5E1",
        ):
            props = {
                "font_name": font_name,
                "font_size": 10,
                "bg_color": bg,
                "font_color": color,
                "bold": bold,
                "border": 1,
                "border_color": "#CBD5E1",
                "bottom": bottom_border,
                "bottom_color": bottom_color,
                "valign": "vcenter",
                "align": align,
            }
            if num_fmt:
                props["num_format"] = num_fmt
            return wb.add_format(props)

        styles = {}
        for tag, bg, is_b, tc, bb, bc in [
            ("tot", "#DBEAFE", True, "#1E1B4B", 2, "#2563EB"),
            ("even", "#FFFFFF", False, "#0F172A", 1, "#CBD5E1"),
            ("odd", "#F8FAFC", False, "#0F172A", 1, "#CBD5E1"),
        ]:
            styles[tag] = {
                "text": make_cell_fmt(bg, None, is_b, tc, "left", bb, bc),
                "text_bold": make_cell_fmt(bg, None, True, tc, "left", bb, bc),
                "int": make_cell_fmt(bg, "#,##0", is_b, tc, "right", bb, bc),
                "signed_int": make_cell_fmt(bg, "+#,##0;-#,##0;0", is_b, tc, "right", bb, bc),
                "inr": make_cell_fmt(bg, "₹#,##0", is_b, tc, "right", bb, bc),
                "signed_inr": make_cell_fmt(bg, "+₹#,##0;-₹#,##0;₹0", is_b, tc, "right", bb, bc),
                "dec": make_cell_fmt(bg, "₹#,##0.00", is_b, tc, "right", bb, bc),
                "signed_dec": make_cell_fmt(bg, "+₹#,##0.00;-₹#,##0.00;₹0.00", is_b, tc, "right", bb, bc),
                "pct": make_cell_fmt(bg, "0.0%", is_b, tc, "right", bb, bc),
                "signed_pct": make_cell_fmt(bg, "+0.0%;-0.0%;0.0%", is_b, tc, "right", bb, bc),
            }

        fmt_cond_red = wb.add_format(
            {"font_name": font_name, "bg_color": "#FEE2E2", "font_color": "#B91C1C", "bold": True}
        )
        fmt_cond_green = wb.add_format(
            {"font_name": font_name, "bg_color": "#DCFCE7", "font_color": "#15803D", "bold": True}
        )

        def get_col_style(tag: str, col_name: str):
            if col_name in ("Cost Diff (%)", "Util Diff (%)"):
                return styles[tag]["signed_pct"]
            if "%" in col_name:
                return styles[tag]["pct"]
            if col_name == "Cost/KG Diff":
                return styles[tag]["signed_dec"]
            if "Cost/KG" in col_name:
                return styles[tag]["dec"]
            if col_name == "Cost Diff (₹)":
                return styles[tag]["signed_inr"]
            if "Cost ₹" in col_name or col_name == "Per-Trip Cost (₹)":
                return styles[tag]["inr"]
            if col_name in ("Trips Diff", "Weight Diff (KG)"):
                return styles[tag]["signed_int"]
            if any(k in col_name for k in ["Trips", "KG", "Cost ↑", "Cost ↓", "Capacity"]):
                return styles[tag]["int"]
            if col_name in ("Route Pair", "LH Type", "Direction"):
                return styles[tag]["text_bold"]
            return styles[tag]["text"]

        def write_dynamic_summary_sheet(
            ws,
            df_view: pd.DataFrame,
            title_text: str,
            freeze_col: int = 1,
        ):
            """
            Row 1 (idx 0): Title & Scope bar
            Row 2 (idx 1): GRAND TOTAL (dynamic =SUBTOTAL(9, ...) + live Excel formulas!)
            Row 3 (idx 2): Headers (AutoFilter enabled on Row 3..LastRow)
            Row 4+ (idx 3+): Data rows
            """
            ws.hide_gridlines(2)
            ws.set_landscape()
            ws.fit_to_pages(1, 0)

            num_cols = max(len(df_view.columns), 1)
            ws.merge_range(0, 0, 0, num_cols - 1, title_text, fmt_title)
            ws.set_row(0, 24)

            if df_view.empty:
                ws.write(1, 0, "GRAND TOTAL", styles["tot"]["text_bold"])
                ws.write(2, 0, "No data available.", styles["even"]["text"])
                return

            df_prep = df_view.copy()
            for col in df_prep.columns:
                if "%" in col:
                    df_prep[col] = pd.to_numeric(df_prep[col], errors="coerce").fillna(0.0) / 100.0

            cols = list(df_prep.columns)
            col_to_letter = {c: xl_col_to_name(i) for i, c in enumerate(cols)}

            # Row 3 (idx 2): Header Row
            for c_idx, col_name in enumerate(cols):
                ws.write(2, c_idx, col_name, fmt_header)
            ws.set_row(2, 30)

            # Row 4+ (idx 3+): Data Rows
            data_first_excel_row = 4
            data_last_excel_row = 3 + len(df_prep)

            for r_offset, (_, row) in enumerate(df_prep.iterrows()):
                r_idx = 3 + r_offset
                tag = "odd" if r_offset % 2 == 1 else "even"
                ws.set_row(r_idx, 21)
                for c_idx, col_name in enumerate(cols):
                    val = row[col_name]
                    if pd.isna(val):
                        val = ""
                    ws.write(r_idx, c_idx, val, get_col_style(tag, col_name))

            # Row 2 (idx 1): DYNAMIC GRAND TOTAL USING =SUBTOTAL(9, ...)
            ws.set_row(1, 25)
            c_bt = col_to_letter.get(f"Trips ({base_month})")
            c_ct = col_to_letter.get(f"Trips ({compare_month})")
            c_bc = col_to_letter.get(f"Cost ₹ ({base_month})")
            c_cc = col_to_letter.get(f"Cost ₹ ({compare_month})")
            c_cd = col_to_letter.get("Cost Diff (₹)")
            c_bcap = col_to_letter.get(f"Capacity KG ({base_month})")
            c_ccap = col_to_letter.get(f"Capacity KG ({compare_month})")
            c_bwt = col_to_letter.get(f"Weight KG ({base_month})")
            c_cwt = col_to_letter.get(f"Weight KG ({compare_month})")
            c_bu = col_to_letter.get(f"Util % ({base_month})")
            c_cu = col_to_letter.get(f"Util % ({compare_month})")
            c_bck = col_to_letter.get(f"Cost/KG ({base_month})")
            c_cck = col_to_letter.get(f"Cost/KG ({compare_month})")

            additive_cols = {
                f"Trips ({base_month})",
                f"Trips ({compare_month})",
                f"Cost ₹ ({base_month})",
                f"Cost ₹ ({compare_month})",
                f"Capacity KG ({base_month})",
                f"Capacity KG ({compare_month})",
                f"Weight KG ({base_month})",
                f"Weight KG ({compare_month})",
                "Trips ↑",
                "Trips ↓",
                "Cost ↑",
                "Cost ↓",
            }

            for c_idx, col_name in enumerate(cols):
                L = col_to_letter[col_name]
                tot_fmt = get_col_style("tot", col_name)

                if c_idx == 0:
                    ws.write(1, c_idx, "GRAND TOTAL", styles["tot"]["text_bold"])
                elif col_name == "Route":
                    ws.write_formula(
                        1,
                        c_idx,
                        f'=SUBTOTAL(3,{L}{data_first_excel_row}:{L}{data_last_excel_row})&" Visible"',
                        styles["tot"]["text_bold"],
                    )
                elif col_name in additive_cols:
                    ws.write_formula(
                        1,
                        c_idx,
                        f"=SUBTOTAL(9,{L}{data_first_excel_row}:{L}{data_last_excel_row})",
                        tot_fmt,
                    )
                elif col_name == "Trips Diff" and c_bt and c_ct:
                    ws.write_formula(1, c_idx, f"={c_ct}2-{c_bt}2", tot_fmt)
                elif col_name == "Cost Diff (₹)" and c_bc and c_cc:
                    ws.write_formula(1, c_idx, f"={c_cc}2-{c_bc}2", tot_fmt)
                elif col_name == "Cost Diff (%)" and c_cd and c_bc:
                    ws.write_formula(1, c_idx, f"=IFERROR({c_cd}2/{c_bc}2,0)", tot_fmt)
                elif col_name == "Weight Diff (KG)" and c_bwt and c_cwt:
                    ws.write_formula(1, c_idx, f"={c_cwt}2-{c_bwt}2", tot_fmt)
                elif col_name == f"Util % ({base_month})" and c_bwt and c_bcap:
                    ws.write_formula(1, c_idx, f"=IFERROR({c_bwt}2/{c_bcap}2,0)", tot_fmt)
                elif col_name == f"Util % ({compare_month})" and c_cwt and c_ccap:
                    ws.write_formula(1, c_idx, f"=IFERROR({c_cwt}2/{c_ccap}2,0)", tot_fmt)
                elif col_name == "Util Diff (%)" and c_bu and c_cu:
                    ws.write_formula(1, c_idx, f"={c_cu}2-{c_bu}2", tot_fmt)
                elif col_name == f"Cost/KG ({base_month})" and c_bc and c_bwt:
                    ws.write_formula(1, c_idx, f"=IFERROR({c_bc}2/{c_bwt}2,0)", tot_fmt)
                elif col_name == f"Cost/KG ({compare_month})" and c_cc and c_cwt:
                    ws.write_formula(1, c_idx, f"=IFERROR({c_cc}2/{c_cwt}2,0)", tot_fmt)
                elif col_name == "Cost/KG Diff" and c_bck and c_cck:
                    ws.write_formula(1, c_idx, f"={c_cck}2-{c_bck}2", tot_fmt)
                else:
                    ws.write(1, c_idx, "", styles["tot"]["text"])

            # Conditional formatting on Data Rows (Row 4..LastRow)
            last_row_idx = 2 + len(df_prep)
            if last_row_idx >= 3:
                for c_idx, col_name in enumerate(cols):
                    if col_name in ("Cost Diff (₹)", "Cost Diff (%)", "Cost/KG Diff"):
                        ws.conditional_format(
                            3, c_idx, last_row_idx, c_idx,
                            {"type": "cell", "criteria": ">", "value": 0, "format": fmt_cond_red},
                        )
                        ws.conditional_format(
                            3, c_idx, last_row_idx, c_idx,
                            {"type": "cell", "criteria": "<", "value": 0, "format": fmt_cond_green},
                        )
                    elif col_name in ("Util Diff (%)", "Weight Diff (KG)"):
                        ws.conditional_format(
                            3, c_idx, last_row_idx, c_idx,
                            {"type": "cell", "criteria": "<", "value": 0, "format": fmt_cond_red},
                        )
                        ws.conditional_format(
                            3, c_idx, last_row_idx, c_idx,
                            {"type": "cell", "criteria": ">", "value": 0, "format": fmt_cond_green},
                        )
                    elif col_name.startswith("Util %"):
                        ws.conditional_format(
                            3, c_idx, last_row_idx, c_idx,
                            {"type": "cell", "criteria": "between", "minimum": 0.0001, "maximum": 0.5999, "format": fmt_cond_red},
                        )
                        ws.conditional_format(
                            3, c_idx, last_row_idx, c_idx,
                            {"type": "cell", "criteria": ">=", "value": 0.60, "format": fmt_cond_green},
                        )

            # AutoFilter on Row 3 (Header) -> Row 2 (GRAND TOTAL) stays visible & recalculates live!
            ws.autofilter(2, 0, last_row_idx, num_cols - 1)
            ws.freeze_panes(3, freeze_col)

            for c_idx, col_name in enumerate(cols):
                sample_max = int(df_prep[col_name].astype(str).str.len().quantile(0.95)) if len(df_prep) else 0
                width = min(max(len(str(col_name)) + 4, sample_max + 4, 13), 46 if col_name == "Route" else 26)
                ws.set_column(c_idx, c_idx, width)

        scope_str = "All Unfiltered Data" if export_all_flag else "Active Filtered View"
        lh_str = ", ".join(active_lh) if active_lh else "All LH"
        meta_suffix = f" | Scope: {scope_str} | LH: {lh_str} | Sorted: {sort_label} | Exported: {datetime.now().strftime('%d-%b-%Y %I:%M %p')}"

        # SHEET 1: LH Summary
        ws1 = wb.add_worksheet("LH Summary")
        lh_view = prepare_display_dataframe(
            lh_summary_data,
            base_month,
            compare_month,
            id_cols=["LH_Type"],
            extra_cols=["Trips_Incr_Routes", "Trips_Decr_Routes", "Cost_Incr_Routes", "Cost_Decr_Routes"],
            compact_mode=False,
        )
        write_dynamic_summary_sheet(
            ws1,
            lh_view,
            title_text=f"{section_label} — Line-Haul Type Comparison ({base_month} vs {compare_month}){meta_suffix}",
            freeze_col=1,
        )

        # SHEET 2: Route Comparison (Exact Streamlit Sort & Columns with Route as 2nd col)
        ws2 = wb.add_worksheet("Route Comparison")
        route_view = prepare_display_dataframe(
            route_summary_data,
            base_month,
            compare_month,
            id_cols=["Route_Pair", "Route"],
            compact_mode=False,
        )
        write_dynamic_summary_sheet(
            ws2,
            route_view,
            title_text=f"{section_label} — Route Pair Comparison ({base_month} vs {compare_month}){meta_suffix}",
            freeze_col=2,
        )

        # SHEET 3: Direction Breakdown (UP/DOWN in exact same Route Pair order)
        ws3 = wb.add_worksheet("Direction Breakdown")
        dir_view = prepare_display_dataframe(
            direction_summary_data,
            base_month,
            compare_month,
            id_cols=["Route_Pair", "Direction", "Route"],
            compact_mode=False,
        )
        write_dynamic_summary_sheet(
            ws3,
            dir_view,
            title_text=f"{section_label} — UP / DOWN Direction Breakdown ({base_month} vs {compare_month}){meta_suffix}",
            freeze_col=3,
        )

        # SHEET 4: Filtered Raw Data (Row 1 = Title | Row 2 = Dynamic SUBTOTAL | Row 3 = Header | Row 4+ = Raw Rows)
        ws4 = wb.add_worksheet("Filtered Raw Data")
        ws4.hide_gridlines(2)
        raw_clean = raw_export_df.drop(
            columns=[c for c in INTERNAL_HIDDEN_COLS if c in raw_export_df.columns],
            errors="ignore",
        ).copy()
        sort_keys = [c for c in ["Route_Pair", "Direction", "Month", "Date"] if c in raw_clean.columns]
        if sort_keys:
            raw_clean = raw_clean.sort_values(sort_keys, kind="mergesort")
        raw_clean = order_dataframe_columns(raw_clean)

        raw_cols = list(raw_clean.columns)
        raw_num_cols = max(len(raw_cols), 1)
        ws4.merge_range(
            0, 0, 0, raw_num_cols - 1,
            f"{section_label} — Filtered Raw Data ({base_month} vs {compare_month}){meta_suffix}",
            fmt_title,
        )
        ws4.set_row(0, 24)

        for c_idx, col_name in enumerate(raw_cols):
            ws4.write(2, c_idx, col_name, fmt_header)
        ws4.set_row(2, 26)

        raw_first_row = 4
        raw_last_row = 3 + len(raw_clean)
        raw_col_map = {c: xl_col_to_name(i) for i, c in enumerate(raw_cols)}

        # Row 2: Dynamic SUBTOTAL Grand Total on Raw Data
        ws4.set_row(1, 24)
        c_cost = raw_col_map.get("Trip_Cost")
        c_cap = raw_col_map.get("Vehicle_Capacity_KG")
        c_wt = raw_col_map.get("Carried_Weight_KG")

        for c_idx, col_name in enumerate(raw_cols):
            L = raw_col_map[col_name]
            if c_idx == 0:
                ws4.write(1, c_idx, "GRAND TOTAL", styles["tot"]["text_bold"])
            elif c_idx == 1 and len(raw_clean) > 0:
                ws4.write_formula(
                    1, c_idx,
                    f'=SUBTOTAL(3,{L}{raw_first_row}:{L}{raw_last_row})&" Trips"',
                    styles["tot"]["text_bold"],
                )
            elif col_name in ("Trip_Cost", "TripCost_Raw") and len(raw_clean) > 0:
                ws4.write_formula(1, c_idx, f"=SUBTOTAL(9,{L}{raw_first_row}:{L}{raw_last_row})", styles["tot"]["inr"])
            elif col_name in ("Vehicle_Capacity_KG", "Carried_Weight_KG", "VehicleCapacity_Raw", "CarriedWeight_Raw") and len(raw_clean) > 0:
                ws4.write_formula(1, c_idx, f"=SUBTOTAL(9,{L}{raw_first_row}:{L}{raw_last_row})", styles["tot"]["int"])
            elif col_name == "Utilization_%" and c_wt and c_cap and len(raw_clean) > 0:
                ws4.write_formula(1, c_idx, f"=IFERROR({c_wt}2/{c_cap}2*100,0)", styles["tot"]["int"])
            elif col_name == "Cost_per_KG" and c_cost and c_wt and len(raw_clean) > 0:
                ws4.write_formula(1, c_idx, f"=IFERROR({c_cost}2/{c_wt}2,0)", styles["tot"]["dec"])
            else:
                ws4.write(1, c_idx, "", styles["tot"]["text"])

        # Row 4+: Raw Data Rows
        records = raw_clean.to_numpy()
        for r_offset, row_vals in enumerate(records):
            r_idx = 3 + r_offset
            tag = "odd" if r_offset % 2 == 1 else "even"
            for c_idx, val in enumerate(row_vals):
                if pd.isna(val):
                    val = ""
                cn = raw_cols[c_idx]
                if cn in ("Trip_Cost", "TripCost_Raw"):
                    f = styles[tag]["inr"]
                elif cn == "Cost_per_KG":
                    f = styles[tag]["dec"]
                elif cn in ("Utilization_%", "Vehicle_Capacity_KG", "Carried_Weight_KG", "VehicleCapacity_Raw", "CarriedWeight_Raw"):
                    f = styles[tag]["int"]
                else:
                    f = styles[tag]["text"]
                ws4.write(r_idx, c_idx, val, f)

        if len(raw_clean) > 0:
            ws4.autofilter(2, 0, 2 + len(raw_clean), raw_num_cols - 1)
        ws4.freeze_panes(3, 3)

        for c_idx, col_name in enumerate(raw_cols):
            ws4.set_column(c_idx, c_idx, min(max(len(col_name) + 4, 14), 30))

    return output.getvalue()


# ==============================================================================
# LIVE CELL EDIT & BULK EDIT ENGINE (100% _row_id SAFE)
# ==============================================================================
def commit_row_updates(
    master_df: pd.DataFrame,
    row_updates: Dict[int, Dict[str, object]],
    allowed_cols: List[str],
) -> Tuple[pd.DataFrame, List[int]]:
    if not row_updates:
        return master_df, []

    mdf = master_df.copy()
    id_to_pos = pd.Series(mdf.index.values, index=mdf["_row_id"].values)

    updated_positions = []
    updated_rids: List[int] = []
    for rid, col_changes in row_updates.items():
        if rid not in id_to_pos.index:
            continue
        target_pos = id_to_pos.loc[rid]
        updated_positions.append(target_pos)
        updated_rids.append(int(rid))

        for col, new_val in col_changes.items():
            if col not in mdf.columns or col not in allowed_cols:
                continue
            if col in NUMERIC_CORE_COLS or pd.api.types.is_numeric_dtype(mdf[col]):
                num_val = pd.to_numeric(
                    str(new_val).replace("₹", "").replace(",", "").strip(),
                    errors="coerce",
                )
                mdf.at[target_pos, col] = 0.0 if pd.isna(num_val) else float(num_val)
            else:
                mdf.at[target_pos, col] = "" if pd.isna(new_val) else str(new_val).strip()

            if col == "Month":
                dt = pd.to_datetime(str(new_val).strip(), format="%b %Y", errors="coerce")
                if pd.notna(dt):
                    mdf.at[target_pos, "_month_sort"] = int(dt.strftime("%Y%m"))

    if not updated_positions:
        return master_df, []

    slice_recalc = compute_derived_metrics(mdf.loc[updated_positions].copy())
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
        mdf.loc[updated_positions, dcol] = slice_recalc[dcol].values

    return mdf, updated_rids


def extract_cell_edits(
    row_ids_list: List[int],
    edited_rows_dict: Dict,
    orig_df: pd.DataFrame,
    edited_df: pd.DataFrame,
    editable_cols: List[str],
) -> Dict[int, Dict[str, object]]:
    row_updates: Dict[int, Dict[str, object]] = {}

    if isinstance(edited_rows_dict, dict):
        for pos_key, changes in edited_rows_dict.items():
            try:
                pos_idx = int(pos_key)
            except (TypeError, ValueError):
                continue
            if 0 <= pos_idx < len(row_ids_list) and isinstance(changes, dict):
                rid = int(row_ids_list[pos_idx])
                for col, val in changes.items():
                    if col in editable_cols:
                        row_updates.setdefault(rid, {})[col] = val

    for pos_idx in range(min(len(orig_df), len(edited_df), len(row_ids_list))):
        rid = int(row_ids_list[pos_idx])
        for col in editable_cols:
            if col not in orig_df.columns or col not in edited_df.columns:
                continue
            v_old = orig_df.iloc[pos_idx][col]
            v_new = edited_df.iloc[pos_idx][col]
            if pd.isna(v_old) and pd.isna(v_new):
                continue
            if str(v_old) != str(v_new):
                row_updates.setdefault(rid, {})[col] = v_new

    return row_updates


def apply_bulk_edit(
    master_df: pd.DataFrame,
    target_rids: List[int],
    col_name: str,
    mode: str,
    raw_value: str,
) -> Tuple[pd.DataFrame, List[int]]:
    if not target_rids:
        return master_df, []

    is_num = col_name in NUMERIC_CORE_COLS
    row_updates: Dict[int, Dict[str, object]] = {}

    if is_num:
        val_num = pd.to_numeric(
            str(raw_value).replace("₹", "").replace(",", "").strip(), errors="coerce"
        )
        if pd.isna(val_num):
            return master_df, []

        sub = master_df[master_df["_row_id"].isin(target_rids)][["_row_id", col_name]]
        for _, r in sub.iterrows():
            rid = int(r["_row_id"])
            curr = float(r[col_name]) if pd.notna(r[col_name]) else 0.0
            if mode == "Set Exact Value":
                nxt = float(val_num)
            elif mode == "Add / Subtract (+/-)":
                nxt = max(0.0, curr + float(val_num))
            else:
                nxt = max(0.0, curr * (1.0 + float(val_num) / 100.0))
            row_updates[rid] = {col_name: round(nxt, 2)}
    else:
        clean_txt = str(raw_value).strip()
        if col_name in ("Route_Validation", "Vehicle_No"):
            clean_txt = clean_txt.upper()
        for rid in target_rids:
            row_updates[int(rid)] = {col_name: clean_txt}

    return commit_row_updates(master_df, row_updates, BULK_EDITABLE_COLS)


# ==============================================================================
# MODULAR WORKSPACE RENDERER (CONTRACTUAL & MARKET TABS)
# ==============================================================================
def init_section_state(sec: str):
    defaults = {
        f"{sec}_dataset_signature": None,
        f"{sec}_master_df": None,
        f"{sec}_original_parquet": None,
        f"{sec}_baseline_totals": None,
        f"{sec}_edited_row_ids": set(),
        f"{sec}_editor_versions": {},
        f"{sec}_active_pair": None,
        f"{sec}_last_edit_msg": None,
        f"{sec}_quick_chip": "All Routes",
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


def render_comparison_workspace(section_key: str, section_label: str, example_hint: str):
    init_section_state(section_key)

    k_sig = f"{section_key}_dataset_signature"
    k_df = f"{section_key}_master_df"
    k_pq = f"{section_key}_original_parquet"
    k_base = f"{section_key}_baseline_totals"
    k_edits = f"{section_key}_edited_row_ids"
    k_ed_ver = f"{section_key}_editor_versions"
    k_active_pair = f"{section_key}_active_pair"
    k_last_msg = f"{section_key}_last_edit_msg"
    k_chip = f"{section_key}_quick_chip"

    has_data = st.session_state[k_df] is not None and not st.session_state[k_df].empty

    # --------------------------------------------------------------------------
    # FILE UPLOADER (COLLAPSIBLE ONCE DATA IS LOADED)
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
                st.caption("Multiple tabs detected — auto-selected main sheet (change if needed):")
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
                with st.spinner(f"Reading {section_label} files & building fast Parquet cache..."):
                    pq_bytes, base_totals = build_combined_parquet(file_payloads, CACHE_SCHEMA_VERSION)
                    loaded_df = pq.read_table(io.BytesIO(pq_bytes)).to_pandas()

                    st.session_state[k_sig] = signature
                    st.session_state[k_pq] = pq_bytes
                    st.session_state[k_df] = loaded_df
                    st.session_state[k_base] = base_totals
                    st.session_state[k_edits] = set()
                    st.session_state[k_ed_ver] = {}
                    st.session_state[k_active_pair] = None
                    st.session_state[k_last_msg] = None
                st.rerun()

    if st.session_state[k_df] is None or st.session_state[k_df].empty:
        st.info(f"Upload your monthly **{section_label}** `.xlsx` files above ({example_hint}) to start.")
        return

    master_df: pd.DataFrame = apply_route_lh_overrides(st.session_state[k_df])
    st.session_state[k_df] = master_df
    baseline_totals: Dict[str, float] = st.session_state[k_base]

    available_months = (
        master_df[["Month", "_month_sort"]]
        .drop_duplicates()
        .sort_values("_month_sort")["Month"]
        .tolist()
    )

    if len(available_months) < 2:
        st.warning(f"Only 1 month detected ({available_months[0] if available_months else 'None'}). Upload at least 2 files.")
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
    # QUICK COMPARISON DROPDOWN & LH SHORTCUT BAR
    # --------------------------------------------------------------------------
    # Build all valid month-vs-month comparison pairs (newest first)
    comp_pair_map: Dict[str, Tuple[str, str]] = {}
    for i_m in range(len(available_months) - 1, 0, -1):
        for j_m in range(i_m - 1, -1, -1):
            lbl = f"{available_months[j_m]} vs {available_months[i_m]}"
            comp_pair_map[lbl] = (available_months[j_m], available_months[i_m])
    comp_pair_options = list(comp_pair_map.keys())
    k_comp_preset = f"{section_key}_comp_preset"
    curr_pair_lbl = f"{st.session_state[k_flt_base]} vs {st.session_state[k_flt_comp]}"
    if k_comp_preset not in st.session_state or st.session_state[k_comp_preset] not in comp_pair_options:
        st.session_state[k_comp_preset] = curr_pair_lbl if curr_pair_lbl in comp_pair_options else comp_pair_options[0]

    def _on_preset_change():
        chosen = st.session_state[k_comp_preset]
        if chosen in comp_pair_map:
            st.session_state[k_flt_base], st.session_state[k_flt_comp] = comp_pair_map[chosen]

    q_cols = st.columns([2.0, 1.25, 1.1, 1.1, 1.4])
    with q_cols[0]:
        st.selectbox(
            "📅 Comparison Period",
            options=comp_pair_options,
            key=k_comp_preset,
            on_change=_on_preset_change,
        )

    with q_cols[1]:
        st.markdown("<div style='height:27px;'></div>", unsafe_allow_html=True)
        if "National LH" in all_lh_types:
            if st.button("🎯 National LH Only", use_container_width=True, key=f"{section_key}_btn_nat"):
                st.session_state[k_flt_lh] = ["National LH"]
                st.session_state[k_flt_rt] = []
                st.rerun()

    with q_cols[2]:
        st.markdown("<div style='height:27px;'></div>", unsafe_allow_html=True)
        if st.button("🌐 All LH Types", use_container_width=True, key=f"{section_key}_btn_all_lh"):
            st.session_state[k_flt_lh] = all_lh_types
            st.rerun()

    with q_cols[3]:
        st.markdown("<div style='height:27px;'></div>", unsafe_allow_html=True)
        if st.button("🔄 Reset Filters", use_container_width=True, key=f"{section_key}_btn_reset_flt"):
            st.session_state[k_flt_base] = default_base
            st.session_state[k_flt_comp] = default_compare
            st.session_state[k_comp_preset] = f"{default_base} vs {default_compare}"
            st.session_state[k_flt_lh] = all_lh_types
            st.session_state[k_flt_rt] = []
            st.session_state[k_flt_srch] = ""
            st.session_state[k_chip] = "All Routes"
            st.session_state[k_active_pair] = None
            st.rerun()

    with q_cols[4]:
        st.markdown("<div style='height:27px;'></div>", unsafe_allow_html=True)
        edit_cnt = len(st.session_state[k_edits])
        if st.button(
            f"↩️ Reset All Edits ({edit_cnt})" if edit_cnt > 0 else "↩️ Reset All Edits",
            disabled=(edit_cnt == 0),
            use_container_width=True,
            key=f"{section_key}_btn_reset_edits",
        ):
            st.session_state[k_df] = pq.read_table(io.BytesIO(st.session_state[k_pq])).to_pandas()
            st.session_state[k_edits] = set()
            st.session_state[k_ed_ver] = {}
            st.session_state[k_last_msg] = f"Restored all original uploaded {section_label} values."
            st.rerun()

    # --------------------------------------------------------------------------
    # MAIN FILTER CONTROL BAR
    # --------------------------------------------------------------------------
    f1, f2, f3, f4, f5 = st.columns([1.1, 1.1, 1.8, 2.0, 1.7])
    with f1:
        base_month = st.selectbox("Base Month", options=available_months, key=k_flt_base)
    with f2:
        compare_month = st.selectbox("Compare Month", options=available_months, key=k_flt_comp)
    with f3:
        selected_lh = st.multiselect("Line-Haul Type (LH)", options=all_lh_types, key=k_flt_lh)

    lh_scoped_df = master_df[master_df["LH_Type"].isin(selected_lh)] if selected_lh else master_df.iloc[0:0]
    available_route_pairs = sorted(lh_scoped_df["Route_Pair"].dropna().unique().tolist())

    valid_selected_routes = [r for r in st.session_state[k_flt_rt] if r in available_route_pairs]
    if valid_selected_routes != st.session_state[k_flt_rt]:
        st.session_state[k_flt_rt] = valid_selected_routes

    with f4:
        selected_routes = st.multiselect(
            "Route Pair Filter", options=available_route_pairs, placeholder="All Route Pairs", key=k_flt_rt
        )
    with f5:
        search_text = st.text_input("Quick Search", placeholder="Route, Vehicle No, Vendor...", key=k_flt_srch)

    if base_month == compare_month:
        st.warning("Base Month and Compare Month are the same. Pick two different months to compare.")

    # --------------------------------------------------------------------------
    # APPLY FILTERS
    # --------------------------------------------------------------------------
    mask = master_df["Month"].isin([base_month, compare_month])
    mask &= master_df["LH_Type"].isin(selected_lh) if selected_lh else False
    if selected_routes:
        mask &= master_df["Route_Pair"].isin(selected_routes)
    if search_text.strip():
        q = search_text.strip().upper()
        mask &= (
            master_df["Route_Pair"].str.upper().str.contains(q, na=False, regex=False)
            | master_df["Route_Validation"].str.upper().str.contains(q, na=False, regex=False)
            | master_df["Vehicle_No"].str.upper().str.contains(q, na=False, regex=False)
            | master_df["Vendor_Name"].str.upper().str.contains(q, na=False, regex=False)
        )

    filtered_df = master_df.loc[mask].copy()

    # --------------------------------------------------------------------------
    # DUCKDB AGGREGATIONS (WITH 'Route' INCLUDED)
    # --------------------------------------------------------------------------
    route_summary_raw = run_comparison_query(
        filtered_df, base_month, compare_month, ["Route_Pair"], include_routes=True
    )
    direction_summary_raw = run_comparison_query(
        filtered_df, base_month, compare_month, ["Route_Pair", "Direction"], include_routes=True
    )
    lh_summary_raw = run_comparison_query(
        filtered_df, base_month, compare_month, ["LH_Type"], include_routes=False
    )

    if not lh_summary_raw.empty:
        lh_route_grp = run_comparison_query(filtered_df, base_month, compare_month, ["LH_Type", "Route_Pair"])
        cnt_agg = lh_route_grp.groupby("LH_Type", as_index=False).agg(
            Trips_Incr_Routes=("Trips_Diff", lambda s: int((s > 0).sum())),
            Trips_Decr_Routes=("Trips_Diff", lambda s: int((s < 0).sum())),
            Cost_Incr_Routes=("Cost_Diff", lambda s: int((s > 0).sum())),
            Cost_Decr_Routes=("Cost_Diff", lambda s: int((s < 0).sum())),
        )
        lh_summary_raw = lh_summary_raw.merge(cnt_agg, on="LH_Type", how="left")
        for cc in ["Trips_Incr_Routes", "Trips_Decr_Routes", "Cost_Incr_Routes", "Cost_Decr_Routes"]:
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
        float(route_summary_raw["Base_Cost"].sum() + route_summary_raw["Compare_Cost"].sum())
        if not route_summary_raw.empty and base_month != compare_month
        else (float(route_summary_raw["Base_Cost"].sum()) if not route_summary_raw.empty else 0.0)
    )
    summary_wt = (
        float(route_summary_raw["Base_Weight_KG"].sum() + route_summary_raw["Compare_Weight_KG"].sum())
        if not route_summary_raw.empty and base_month != compare_month
        else (float(route_summary_raw["Base_Weight_KG"].sum()) if not route_summary_raw.empty else 0.0)
    )

    all_matched = (
        processed_rows == uploaded_rows
        and abs(filtered_cost - summary_cost) < 1.0
        and abs(filtered_wt - summary_wt) < 1.0
    )

    edit_note = ""
    if len(st.session_state[k_edits]) > 0:
        cost_delta_edit = master_cost - baseline_totals["file_cost"]
        edit_note = (
            f" &nbsp;|&nbsp; <b>Live Edits Active:</b> {len(st.session_state[k_edits])} row(s) "
            f"(Net Cost Change: {fmt_signed_inr(cost_delta_edit)})"
        )

    st.markdown(
        f"""
        <div class="{'check-bar' if all_matched else 'check-bar check-bar-warn'}">
            <b>Data Check (Total Match):</b> {'✅ <b>TOTAL MATCHED</b>' if all_matched else '⚠️ <b>CHECK MISMATCH</b>'}
            &nbsp;|&nbsp; <b>Rows:</b> {uploaded_rows:,} uploaded / {processed_rows:,} processed ({len(filtered_df):,} active)
            &nbsp;|&nbsp; <b>Filtered Cost:</b> {fmt_inr(filtered_cost)} vs Summary {fmt_inr(summary_cost)}
            &nbsp;|&nbsp; <b>Filtered Weight:</b> {filtered_wt:,.0f} KG vs Summary {summary_wt:,.0f} KG
            {edit_note}
        </div>
        """,
        unsafe_allow_html=True,
    )

    if st.session_state[k_last_msg]:
        st.success(st.session_state[k_last_msg])
        st.session_state[k_last_msg] = None

    if route_summary_raw.empty:
        st.warning("No rows match your current filter selection. Try resetting filters.")
        return

    # --------------------------------------------------------------------------
    # COST & SAVINGS SUMMARY (KPI CARDS)
    # --------------------------------------------------------------------------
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
    cost_pill = "pill-bad" if tot_cost_diff > 0 else ("pill-good" if tot_cost_diff < 0 else "pill-neutral")
    cost_card = "kpi-card-red" if tot_cost_diff > 0 else ("kpi-card-green" if tot_cost_diff < 0 else "")
    util_pill = "pill-good" if tot_u_diff > 0 else ("pill-bad" if tot_u_diff < 0 else "pill-neutral")
    util_card = "kpi-card-green" if tot_c_util >= 60 else "kpi-card-red"
    wt_pill = "pill-good" if tot_wt_diff > 0 else ("pill-bad" if tot_wt_diff < 0 else "pill-neutral")
    cpkg_pill = "pill-bad" if tot_cpkg_diff > 0 else ("pill-good" if tot_cpkg_diff < 0 else "pill-neutral")

    with k1:
        st.markdown(
            f"""<div class="kpi-card {cost_card}">
                <div class="kpi-label">Total Cost ({compare_month})</div>
                <div class="kpi-value">{fmt_inr(tot_c_cost)}</div>
                <div class="kpi-sub">Base ({base_month}): {fmt_inr(tot_b_cost)}<br>
                <span class="{cost_pill}">{fmt_signed_inr(tot_cost_diff)} ({tot_cost_pct:+.1f}%)</span></div>
            </div>""",
            unsafe_allow_html=True,
        )
    with k2:
        st.markdown(
            f"""<div class="kpi-card kpi-card-slate">
                <div class="kpi-label">Total Trips ({compare_month})</div>
                <div class="kpi-value">{tot_c_trips:,}</div>
                <div class="kpi-sub">Base ({base_month}): {tot_b_trips:,}<br>
                <span class="pill-neutral">{tot_t_diff:+,} ({tot_t_pct:+.1f}%)</span></div>
            </div>""",
            unsafe_allow_html=True,
        )
    with k3:
        st.markdown(
            f"""<div class="kpi-card">
                <div class="kpi-label">Carried Weight ({compare_month})</div>
                <div class="kpi-value">{tot_c_wt:,.0f} KG</div>
                <div class="kpi-sub">Base ({base_month}): {tot_b_wt:,.0f} KG<br>
                <span class="{wt_pill}">{tot_wt_diff:+,.0f} KG ({tot_wt_pct:+.1f}%)</span></div>
            </div>""",
            unsafe_allow_html=True,
        )
    with k4:
        st.markdown(
            f"""<div class="kpi-card {util_card}">
                <div class="kpi-label">Utilization % ({compare_month})</div>
                <div class="kpi-value">{tot_c_util:.1f}%</div>
                <div class="kpi-sub">Base ({base_month}): {tot_b_util:.1f}%<br>
                <span class="{util_pill}">{tot_u_diff:+.1f}% pts</span></div>
            </div>""",
            unsafe_allow_html=True,
        )
    with k5:
        st.markdown(
            f"""<div class="kpi-card">
                <div class="kpi-label">Cost per KG ({compare_month})</div>
                <div class="kpi-value">₹{tot_c_cpkg:,.2f}</div>
                <div class="kpi-sub">Base ({base_month}): ₹{tot_b_cpkg:,.2f}<br>
                <span class="{cpkg_pill}">{tot_cpkg_diff:+.2f} ₹/KG</span></div>
            </div>""",
            unsafe_allow_html=True,
        )
    with k6:
        st.markdown(
            f"""<div class="kpi-card kpi-card-slate">
                <div class="kpi-label">Route Pair Movement</div>
                <div class="kpi-value">{len(route_summary_raw):,} Pairs</div>
                <div class="kpi-sub">
                Cost: <span class="pill-bad">↑{cost_inc_routes}</span> <span class="pill-good">↓{cost_dec_routes}</span><br>
                Trips: ↑{trips_inc_routes} / ↓{trips_dec_routes}
                </div>
            </div>""",
            unsafe_allow_html=True,
        )

    # --------------------------------------------------------------------------
    # DYNAMIC CONTROLS BAR: QUICK CHIPS + SORT + COMPACT TOGGLE + EXCEL EXPORT
    # --------------------------------------------------------------------------
    st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
    ctrl1, ctrl2, ctrl3, ctrl4, ctrl5 = st.columns([2.2, 1.4, 1.0, 1.15, 1.45])
    with ctrl1:
        quick_chip = st.radio(
            "Quick View",
            options=["All Routes", "🔴 Cost ↑", "🟢 Cost ↓", "⚠️ Util < 60%"],
            horizontal=True,
            label_visibility="collapsed",
            key=k_chip,
        )
    with ctrl2:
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
    with ctrl3:
        compact_mode = st.toggle(
            "Compact View",
            value=False,
            key=f"{section_key}_compact_mode",
            help="Switch between compact call-friendly columns and all metrics.",
        )
    with ctrl4:
        export_all = st.checkbox(
            "Export All Rows",
            value=False,
            key=f"{section_key}_export_all_chk",
            help="Unchecked = exports exact filtered view (including quick chip & live edits).",
        )

    route_view_df = route_summary_raw.copy()
    if quick_chip == "🔴 Cost ↑":
        route_view_df = route_view_df[route_view_df["Cost_Diff"] > 0]
    elif quick_chip == "🟢 Cost ↓":
        route_view_df = route_view_df[route_view_df["Cost_Diff"] < 0]
    elif quick_chip == "⚠️ Util < 60%":
        route_view_df = route_view_df[
            (route_view_df["Compare_Util_%"] > 0) & (route_view_df["Compare_Util_%"] < 60.0)
        ]

    if sort_option == "Route Pair (A → Z)":
        route_view_df = route_view_df.sort_values("Route_Pair", ascending=True)
    elif sort_option == "Highest Cost Increase (₹)":
        route_view_df = route_view_df.sort_values("Cost_Diff", ascending=False)
    elif sort_option == "Highest Cost Savings (₹)":
        route_view_df = route_view_df.sort_values("Cost_Diff", ascending=True)
    elif sort_option.startswith("Highest Cost ("):
        route_view_df = route_view_df.sort_values("Compare_Cost", ascending=False)
    elif sort_option == "Lowest Utilization %":
        route_view_df = route_view_df.sort_values("Compare_Util_%", ascending=True)

    ordered_pairs_for_sync = route_view_df["Route_Pair"].tolist()

    pair_rank = {p: i for i, p in enumerate(ordered_pairs_for_sync)}
    dir_view_df = direction_summary_raw[
        direction_summary_raw["Route_Pair"].isin(ordered_pairs_for_sync)
    ].copy()
    if not dir_view_df.empty:
        dir_view_df["_rank"] = dir_view_df["Route_Pair"].map(pair_rank)
        dir_view_df = dir_view_df.sort_values(["_rank", "Direction"]).drop(columns=["_rank"])

    with ctrl5:
        if export_all:
            xl_raw_df = master_df
            xl_lh_data = run_comparison_query(master_df, base_month, compare_month, ["LH_Type"])
            xl_rt_data = run_comparison_query(
                master_df, base_month, compare_month, ["Route_Pair"], include_routes=True
            )
            xl_dir_data = run_comparison_query(
                master_df, base_month, compare_month, ["Route_Pair", "Direction"], include_routes=True
            )
        else:
            xl_raw_df = filtered_df[filtered_df["Route_Pair"].isin(ordered_pairs_for_sync)].copy()
            xl_lh_data = lh_summary_raw
            xl_rt_data = route_view_df
            xl_dir_data = dir_view_df

        safe_b = base_month.replace(" ", "")
        safe_c = compare_month.replace(" ", "")
        scope_tag = "AllData" if export_all else "Filtered"
        dl_filename = f"{section_label}_{safe_b}_vs_{safe_c}_{scope_tag}.xlsx"

        excel_bytes = build_formatted_excel(
            lh_summary_data=xl_lh_data,
            route_summary_data=xl_rt_data,
            direction_summary_data=xl_dir_data,
            raw_export_df=xl_raw_df,
            base_month=base_month,
            compare_month=compare_month,
            active_lh=selected_lh,
            active_routes=selected_routes,
            export_all_flag=export_all,
            section_label=section_label,
            sort_label=sort_option,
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
    # SUB-TABS: ROUTE PAIR | UP/DOWN DIRECTION | LH-WISE COMPARISON
    # --------------------------------------------------------------------------
    sub_route, sub_dir, sub_lh = st.tabs(
        [
            f"📍 Route Pair Comparison ({len(route_view_df)} Pairs)",
            f"↕️ UP / DOWN Direction Comparison ({len(dir_view_df)} Legs)",
            "📊 Line-Haul Type Comparison (LH-Wise)",
        ]
    )

    with sub_dir:
        d_top1, d_top2 = st.columns([2.6, 1.4])
        with d_top1:
            st.markdown(
                f'<div class="section-title">{section_label} — UP / DOWN Direction Comparison ({base_month} vs {compare_month})</div>',
                unsafe_allow_html=True,
            )
        with d_top2:
            dir_filter_choice = st.radio(
                "Direction Filter",
                options=["Both (UP & DOWN)", "UP Only", "DOWN Only"],
                horizontal=True,
                label_visibility="collapsed",
                key=f"{section_key}_dir_only_flt",
            )

        dir_tab_df = dir_view_df.copy()
        if dir_filter_choice == "UP Only":
            dir_tab_df = dir_tab_df[dir_tab_df["Direction"].str.startswith("UP", na=False)]
        elif dir_filter_choice == "DOWN Only":
            dir_tab_df = dir_tab_df[dir_tab_df["Direction"].str.startswith("DOWN", na=False)]

        if dir_tab_df.empty:
            st.info("No UP / DOWN legs match your current filters.")
        else:
            dir_with_total = add_top_grand_total(dir_tab_df, "Route_Pair")
            styled_dir_tab = style_comparison_table(
                dir_with_total,
                base_month,
                compare_month,
                id_cols=["Route_Pair", "Direction", "Route"],
                compact_mode=compact_mode,
            )
            st.dataframe(
                styled_dir_tab,
                use_container_width=True,
                hide_index=True,
                height=min(540, 46 + 35 * len(dir_with_total)),
                column_config={
                    "Route": st.column_config.TextColumn("Route", width="large"),
                },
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
            extra_cols=["Trips_Incr_Routes", "Trips_Decr_Routes", "Cost_Incr_Routes", "Cost_Decr_Routes"],
            compact_mode=compact_mode,
        )
        st.dataframe(styled_lh, use_container_width=True, hide_index=True)

    with sub_route:
        st.markdown(
            f'<div class="section-title">{section_label} — Route Pair Comparison ({base_month} vs {compare_month})</div>',
            unsafe_allow_html=True,
        )

        if route_view_df.empty:
            st.info(f"No route pairs match '{quick_chip}'. Switch back to 'All Routes'.")
        else:
            route_with_total = add_top_grand_total(route_view_df, "Route_Pair")
            styled_routes = style_comparison_table(
                route_with_total,
                base_month,
                compare_month,
                id_cols=["Route_Pair", "Route"],
                compact_mode=compact_mode,
            )
            st.dataframe(
                styled_routes,
                use_container_width=True,
                hide_index=True,
                height=min(470, 44 + 35 * len(route_with_total)),
                column_config={
                    "Route": st.column_config.TextColumn("Route", width="large"),
                },
            )

            # ------------------------------------------------------------------
            # LEVEL 2, 3 & 4: EXPANDABLE DRILL-DOWN + LIVE EDIT + BULK EDIT
            # ------------------------------------------------------------------
            d_hdr1, d_hdr2 = st.columns([3.0, 1.5])
            with d_hdr1:
                st.markdown(
                    '<div class="section-title">Route Drill-Down (+ Expand for UP/DOWN, Cost/Capacity Split, Cell & Bulk Edit)</div>',
                    unsafe_allow_html=True,
                )
            with d_hdr2:
                show_extra_cols = st.checkbox(
                    "Show Extra Columns in Raw Edit",
                    value=False,
                    key=f"{section_key}_show_extra_cols",
                )

            page_size = 15
            total_pages = max(1, (len(ordered_pairs_for_sync) + page_size - 1) // page_size)

            nav1, nav2 = st.columns([2.5, 1.5])
            with nav1:
                quick_jump = st.selectbox(
                    "Jump directly to a Route Pair (optional)",
                    options=["-- Browse All Below --"] + ordered_pairs_for_sync,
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

            pairs_to_render = (
                [quick_jump]
                if quick_jump != "-- Browse All Below --"
                else ordered_pairs_for_sync[(page_num - 1) * page_size : page_num * page_size]
            )

            for pair in pairs_to_render:
                p_row = route_view_df[route_view_df["Route_Pair"] == pair].iloc[0]
                diff_icon = "🔴" if p_row["Cost_Diff"] > 0 else ("🟢" if p_row["Cost_Diff"] < 0 else "⚪")
                exp_label = (
                    f"{diff_icon} {pair}  |  "
                    f"Trips: {int(p_row['Base_Trips']):,} → {int(p_row['Compare_Trips']):,} ({int(p_row['Trips_Diff']):+,})  |  "
                    f"Cost: {fmt_inr(p_row['Base_Cost'])} → {fmt_inr(p_row['Compare_Cost'])} "
                    f"({fmt_signed_inr(p_row['Cost_Diff'])}, {p_row['Cost_Diff_%']:+.1f}%)  |  "
                    f"Util: {p_row['Base_Util_%']:.1f}% → {p_row['Compare_Util_%']:.1f}%"
                )

                keep_open = (quick_jump == pair) or (st.session_state[k_active_pair] == pair)
                with st.expander(exp_label, expanded=keep_open):
                    pair_raw_all = filtered_df[filtered_df["Route_Pair"] == pair].copy()

                    # 1. UP / DOWN Direction Comparison
                    st.markdown("**1. Direction Comparison (UP vs. DOWN)**")
                    dir_sub = direction_summary_raw[direction_summary_raw["Route_Pair"] == pair].copy()
                    dir_sub = add_top_grand_total(dir_sub, "Direction")
                    st.dataframe(
                        style_comparison_table(
                            dir_sub, base_month, compare_month, id_cols=["Direction", "Route"], compact_mode=compact_mode
                        ),
                        use_container_width=True,
                        hide_index=True,
                    )

                    # 2. Cost & Capacity Slab Split
                    st.markdown("**2. Cost & Capacity Split (by Direction, Capacity KG & Per-Trip Cost)**")
                    slab_input = pair_raw_all.copy()
                    slab_input["Unit_Trip_Cost"] = slab_input["Trip_Cost"].round(0)
                    slab_summary = run_comparison_query(
                        slab_input,
                        base_month,
                        compare_month,
                        ["Direction", "Vehicle_Capacity_KG", "Unit_Trip_Cost"],
                    )
                    if not slab_summary.empty:
                        slab_with_tot = add_top_grand_total(slab_summary, "Direction")
                        st.dataframe(
                            style_comparison_table(
                                slab_with_tot,
                                base_month,
                                compare_month,
                                id_cols=["Direction", "Vehicle_Capacity_KG", "Unit_Trip_Cost"],
                                compact_mode=compact_mode,
                            ),
                            use_container_width=True,
                            hide_index=True,
                        )

                    # 3. Raw Trips + Mini Filter + Bulk Edit + Live Cell Edit
                    st.markdown(f"**3. Raw Trips for {pair} ({len(pair_raw_all):,} total rows) — Filter, Bulk Edit & Live Cell Edit**")

                    mf1, mf2, mf3, mf4 = st.columns([1.1, 1.3, 1.5, 1.3])
                    with mf1:
                        raw_m_opts = ["All Months"] + sorted(pair_raw_all["Month"].dropna().unique().tolist())
                        raw_m_flt = st.selectbox("Filter Month", raw_m_opts, key=f"{section_key}_rm_{pair}")
                    with mf2:
                        raw_d_opts = ["All Directions"] + sorted(pair_raw_all["Direction"].dropna().unique().tolist())
                        raw_d_flt = st.selectbox("Filter Direction", raw_d_opts, key=f"{section_key}_rd_{pair}")
                    with mf3:
                        raw_r_opts = ["All Routes"] + sorted(pair_raw_all["Route_Validation"].dropna().unique().tolist())
                        raw_r_flt = st.selectbox("Filter Route", raw_r_opts, key=f"{section_key}_rr_{pair}")
                    with mf4:
                        raw_txt_flt = st.text_input("Vehicle / Vendor", placeholder="Filter...", key=f"{section_key}_rt_{pair}")

                    pair_view = pair_raw_all.copy()
                    if raw_m_flt != "All Months":
                        pair_view = pair_view[pair_view["Month"] == raw_m_flt]
                    if raw_d_flt != "All Directions":
                        pair_view = pair_view[pair_view["Direction"] == raw_d_flt]
                    if raw_r_flt != "All Routes":
                        pair_view = pair_view[pair_view["Route_Validation"] == raw_r_flt]
                    if raw_txt_flt.strip():
                        rq = raw_txt_flt.strip().upper()
                        pair_view = pair_view[
                            pair_view["Vehicle_No"].str.upper().str.contains(rq, na=False, regex=False)
                            | pair_view["Vendor_Name"].str.upper().str.contains(rq, na=False, regex=False)
                        ]

                    pair_view = order_dataframe_columns(pair_view).reset_index(drop=True)
                    row_ids_list = pair_view["_row_id"].astype(int).tolist()

                    visible_front = [c for c in FRONT_COLUMNS if c in pair_view.columns]
                    extra_back = [c for c in pair_view.columns if c not in visible_front and c not in INTERNAL_HIDDEN_COLS]
                    editor_cols = visible_front + (extra_back if show_extra_cols else [])

                    ed_ver = st.session_state[k_ed_ver].get(pair, 0)
                    sel_all_visible = st.checkbox(
                        f"Select All {len(pair_view)} Visible Rows for Bulk Edit",
                        value=False,
                        key=f"{section_key}_sel_all_{pair}_v{ed_ver}",
                    )

                    editor_input = pair_view[editor_cols].copy()
                    editor_input.insert(0, "Select", sel_all_visible)

                    disabled_cols = [
                        c for c in ["Route_Pair", "Direction", "Utilization_%", "Cost_per_KG", "Source_File"] if c in editor_cols
                    ]
                    editable_cols = [c for c in editor_cols if c not in disabled_cols]

                    editor_key = f"{section_key}_editor_{pair}_v{ed_ver}"
                    edited_df = st.data_editor(
                        editor_input,
                        use_container_width=True,
                        hide_index=True,
                        disabled=disabled_cols,
                        num_rows="fixed",
                        key=editor_key,
                        column_config={
                            "Select": st.column_config.CheckboxColumn("Select", default=False, width="small"),
                            "Trip_Cost": st.column_config.NumberColumn("Trip Cost (₹)", format="₹%.2f"),
                            "Vehicle_Capacity_KG": st.column_config.NumberColumn("Capacity (KG)", format="%.0f"),
                            "Carried_Weight_KG": st.column_config.NumberColumn("Weight (KG)", format="%.2f"),
                            "Utilization_%": st.column_config.NumberColumn("Util %", format="%.1f%%"),
                            "Cost_per_KG": st.column_config.NumberColumn("Cost/KG (₹)", format="₹%.2f"),
                        },
                    )

                    selected_mask = edited_df["Select"].fillna(False).astype(bool).tolist()
                    selected_rids = [row_ids_list[i] for i, flag in enumerate(selected_mask) if flag]

                    raw_widget_edits = st.session_state.get(editor_key, {}).get("edited_rows", {})
                    cell_updates = extract_cell_edits(
                        row_ids_list=row_ids_list,
                        edited_rows_dict=raw_widget_edits,
                        orig_df=editor_input.drop(columns=["Select"]),
                        edited_df=edited_df.drop(columns=["Select"]),
                        editable_cols=editable_cols,
                    )

                    ac1, ac2 = st.columns([1.8, 3.2])
                    with ac1:
                        apply_cell_btn = st.button(
                            f"✅ Apply Cell Edits ({len(cell_updates)} rows)" if cell_updates else "✅ Apply Cell Edits & Recalculate",
                            type="primary",
                            use_container_width=True,
                            key=f"{section_key}_apply_cell_{pair}_v{ed_ver}",
                        )
                    with ac2:
                        if cell_updates:
                            st.info(f"✏️ {len(cell_updates)} row(s) modified in table — click **Apply Cell Edits** to recalculate all summaries.")
                        else:
                            st.caption("Edit any cell directly in the table above and click Apply, OR use Bulk Edit below to update an entire column at once.")

                    if apply_cell_btn:
                        if not cell_updates:
                            st.warning("No cell changes detected yet. Press Enter after typing in a cell, then click Apply.")
                        else:
                            new_master, updated_rids = commit_row_updates(
                                st.session_state[k_df], cell_updates, editable_cols
                            )
                            st.session_state[k_df] = new_master
                            st.session_state[k_edits].update(updated_rids)
                            st.session_state[k_ed_ver][pair] = ed_ver + 1
                            st.session_state[k_active_pair] = pair
                            st.session_state[k_last_msg] = (
                                f"✅ Updated {len(updated_rids)} row(s) in {pair} and recalculated all {section_label} summaries."
                            )
                            st.rerun()

                    # ⚡ BULK EDIT PANEL
                    st.markdown('<div class="bulk-box">', unsafe_allow_html=True)
                    st.markdown("**⚡ Bulk Edit (Update Full Column at Once)**")
                    bk1, bk2, bk3, bk4, bk5 = st.columns([1.5, 1.4, 1.3, 1.3, 1.4])
                    with bk1:
                        scope_opts = [
                            f"Selected Rows ({len(selected_rids)})",
                            f"All Visible Filtered Rows ({len(row_ids_list)})",
                        ]
                        default_scope_idx = 0 if len(selected_rids) > 0 else 1
                        bulk_scope = st.selectbox(
                            "Apply To",
                            options=scope_opts,
                            index=default_scope_idx,
                            key=f"{section_key}_bk_scope_{pair}_v{ed_ver}",
                        )
                    with bk2:
                        bulk_col = st.selectbox(
                            "Column",
                            options=BULK_EDITABLE_COLS,
                            key=f"{section_key}_bk_col_{pair}_v{ed_ver}",
                        )
                    with bk3:
                        mode_opts = (
                            ["Set Exact Value", "Add / Subtract (+/-)", "Percentage Change (%)"]
                            if bulk_col in NUMERIC_CORE_COLS
                            else ["Set Exact Value"]
                        )
                        bulk_mode = st.selectbox(
                            "Mode",
                            options=mode_opts,
                            key=f"{section_key}_bk_mode_{pair}_v{ed_ver}",
                        )
                    with bk4:
                        bulk_val = st.text_input(
                            "New Value",
                            placeholder="e.g. 25000 or -500",
                            key=f"{section_key}_bk_val_{pair}_v{ed_ver}",
                        )
                    with bk5:
                        st.markdown("<div style='height:27px;'></div>", unsafe_allow_html=True)
                        apply_bulk_btn = st.button(
                            "⚡ Apply Bulk Edit",
                            use_container_width=True,
                            key=f"{section_key}_bk_btn_{pair}_v{ed_ver}",
                        )
                    st.markdown("</div>", unsafe_allow_html=True)

                    if apply_bulk_btn:
                        target_rids = selected_rids if bulk_scope.startswith("Selected Rows") else row_ids_list
                        if not target_rids:
                            st.warning("No rows selected. Either tick rows in 'Select' or switch Apply To -> 'All Visible Filtered Rows'.")
                        elif not bulk_val.strip():
                            st.warning("Please enter a New Value before clicking Apply Bulk Edit.")
                        else:
                            new_master, updated_rids = apply_bulk_edit(
                                master_df=st.session_state[k_df],
                                target_rids=target_rids,
                                col_name=bulk_col,
                                mode=bulk_mode,
                                raw_value=bulk_val,
                            )
                            if not updated_rids:
                                st.error("Invalid numeric value entered. Please check and try again.")
                            else:
                                st.session_state[k_df] = new_master
                                st.session_state[k_edits].update(updated_rids)
                                st.session_state[k_ed_ver][pair] = ed_ver + 1
                                st.session_state[k_active_pair] = pair
                                st.session_state[k_last_msg] = (
                                    f"⚡ Bulk updated '{bulk_col}' across {len(updated_rids)} row(s) in {pair} and recalculated all {section_label} totals."
                                )
                                st.rerun()


# ==============================================================================
# MAIN HEADER & TOP-LEVEL WORKSPACE TABS
# ==============================================================================
st.markdown(
    """
    <div class="app-header">
        <div class="app-title">🚚 Route & Line-Haul Cost Comparison</div>
        <div class="app-subtitle">Contractual & Market Monthly Comparison • Route Pairing (UP/DOWN) • Live Cell & Bulk Editing • Dynamic SUBTOTAL Excel Export</div>
    </div>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# MONTHLY SUMMARY ENGINE (VEHICLE / VENDOR / ROUTE COUNT) + EXCEL EXPORT
# ==============================================================================
@st.cache_data(show_spinner=False)
def compute_monthly_count_summary(df: pd.DataFrame, by_lh: bool = False) -> pd.DataFrame:
    """
    Compute clean monthly summary with:
      Total Trips, Unique Vehicles, Unique Vendors, Unique Routes, Route Pairs,
      Total Cost (₹), Capacity (KG), Weight (KG), Util %, Cost/KG (₹)
    Includes exact distinct Grand Total row pinned at Row 1 (index 0).
    """
    if df is None or df.empty:
        return pd.DataFrame()

    con = duckdb.connect(":memory:")
    con.register("m_tbl", df)

    if by_lh:
        query = """
            SELECT
                "LH_Type" AS "LH Type",
                "Month",
                MIN("_month_sort") AS "_ms",
                COUNT(*) AS "Total Trips",
                COUNT(DISTINCT NULLIF(TRIM("Vehicle_No"), '')) AS "Vehicle Count",
                COUNT(DISTINCT NULLIF(TRIM("Vendor_Name"), '')) AS "Vendor Count",
                COUNT(DISTINCT NULLIF(TRIM("Route_Validation"), '')) AS "Route Count",
                COUNT(DISTINCT NULLIF(TRIM("Route_Pair"), '')) AS "Route Pairs",
                SUM("Trip_Cost") AS "Total Cost (₹)",
                SUM("Vehicle_Capacity_KG") AS "Capacity (KG)",
                SUM("Carried_Weight_KG") AS "Weight (KG)"
            FROM m_tbl
            GROUP BY "LH_Type", "Month"
            ORDER BY "LH_Type", "_ms"
        """
    else:
        query = """
            SELECT
                "Month",
                MIN("_month_sort") AS "_ms",
                COUNT(*) AS "Total Trips",
                COUNT(DISTINCT NULLIF(TRIM("Vehicle_No"), '')) AS "Vehicle Count",
                COUNT(DISTINCT NULLIF(TRIM("Vendor_Name"), '')) AS "Vendor Count",
                COUNT(DISTINCT NULLIF(TRIM("Route_Validation"), '')) AS "Route Count",
                COUNT(DISTINCT NULLIF(TRIM("Route_Pair"), '')) AS "Route Pairs",
                SUM("Trip_Cost") AS "Total Cost (₹)",
                SUM("Vehicle_Capacity_KG") AS "Capacity (KG)",
                SUM("Carried_Weight_KG") AS "Weight (KG)"
            FROM m_tbl
            GROUP BY "Month"
            ORDER BY "_ms"
        """
    res = con.execute(query).df()

    tot_q = """
        SELECT
            COUNT(*) AS trips,
            COUNT(DISTINCT NULLIF(TRIM("Vehicle_No"), '')) AS vehs,
            COUNT(DISTINCT NULLIF(TRIM("Vendor_Name"), '')) AS vends,
            COUNT(DISTINCT NULLIF(TRIM("Route_Validation"), '')) AS rts,
            COUNT(DISTINCT NULLIF(TRIM("Route_Pair"), '')) AS pairs,
            SUM("Trip_Cost") AS cost,
            SUM("Vehicle_Capacity_KG") AS cap,
            SUM("Carried_Weight_KG") AS wt
        FROM m_tbl
    """
    t = con.execute(tot_q).df().iloc[0]
    con.close()

    if res.empty:
        return res

    res = res.drop(columns=["_ms"])
    res["Util %"] = np.where(res["Capacity (KG)"] > 0, (res["Weight (KG)"] / res["Capacity (KG)"]) * 100.0, 0.0)
    res["Cost/KG (₹)"] = np.where(res["Weight (KG)"] > 0, res["Total Cost (₹)"] / res["Weight (KG)"], 0.0)

    t_cost = float(t["cost"] or 0.0)
    t_cap = float(t["cap"] or 0.0)
    t_wt = float(t["wt"] or 0.0)
    tot_row = {col: "" for col in res.columns}
    tot_row[res.columns[0]] = "GRAND TOTAL"
    if by_lh:
        tot_row["Month"] = "All Months (Distinct)"
    tot_row.update(
        {
            "Total Trips": int(t["trips"] or 0),
            "Vehicle Count": int(t["vehs"] or 0),
            "Vendor Count": int(t["vends"] or 0),
            "Route Count": int(t["rts"] or 0),
            "Route Pairs": int(t["pairs"] or 0),
            "Total Cost (₹)": t_cost,
            "Capacity (KG)": t_cap,
            "Weight (KG)": t_wt,
            "Util %": (t_wt / t_cap * 100.0) if t_cap > 0 else 0.0,
            "Cost/KG (₹)": (t_cost / t_wt) if t_wt > 0 else 0.0,
        }
    )

    return pd.concat([pd.DataFrame([tot_row]), res], ignore_index=True)


def style_monthly_summary_table(df: pd.DataFrame):
    if df.empty:
        return df.style

    first_col = df.columns[0]

    def _is_num(v) -> bool:
        return isinstance(v, (int, float, np.number)) and pd.notna(v)

    def _row_css(row):
        styles = [""] * len(row)
        is_tot = str(row[first_col]).upper() == "GRAND TOTAL"
        bg = "#DBEAFE" if is_tot else ("#F8FAFC" if (row.name % 2 == 1) else "#FFFFFF")
        for idx, col in enumerate(df.columns):
            val = row[col]
            if is_tot:
                css = f"background-color: {bg}; color: #1E1B4B; font-weight: 800; border-bottom: 2px solid #2563EB;"
            else:
                css = f"background-color: {bg}; color: #0F172A;"
                if col in ("Month", "LH Type"):
                    css += " font-weight: 700;"
            if col == "Util %" and _is_num(val) and val > 0:
                if val < 60:
                    css = "background-color: #FEE2E2; color: #B91C1C; font-weight: 700;"
                else:
                    css = "background-color: #DCFCE7; color: #15803D; font-weight: 700;"
            styles[idx] = css
        return styles

    fmt_map = {}
    for col in df.columns:
        if col == "Total Cost (₹)":
            fmt_map[col] = lambda v: f"₹{v:,.0f}" if _is_num(v) else "-"
        elif col == "Cost/KG (₹)":
            fmt_map[col] = lambda v: f"₹{v:,.2f}" if _is_num(v) else "-"
        elif col == "Util %":
            fmt_map[col] = lambda v: f"{v:,.1f}%" if _is_num(v) else "-"
        elif col in ("Total Trips", "Vehicle Count", "Vendor Count", "Route Count", "Route Pairs", "Capacity (KG)", "Weight (KG)"):
            fmt_map[col] = lambda v: f"{v:,.0f}" if _is_num(v) else "-"

    return df.style.apply(_row_css, axis=1).format(fmt_map, na_rep="-")


@st.cache_data(show_spinner=False)
def build_monthly_overview_excel(
    sheets_payload: Tuple[Tuple[str, str, pd.DataFrame], ...]
) -> bytes:
    """Export formatted Monthly Overview tables (Contractual & Market) to Excel."""
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        wb = writer.book
        font = "Segoe UI"

        fmt_title = wb.add_format(
            {"font_name": font, "bold": True, "font_size": 12, "font_color": "#0F172A", "bg_color": "#F1F5F9", "valign": "vcenter", "border": 1, "border_color": "#CBD5E1"}
        )
        fmt_hdr = wb.add_format(
            {"font_name": font, "bold": True, "font_size": 10, "bg_color": "#1E293B", "font_color": "#FFFFFF", "border": 1, "border_color": "#334155", "align": "center", "valign": "vcenter", "text_wrap": True}
        )

        def mk(bg, nf=None, bold=False, tc="#0F172A", align="right", bb=1, bc="#CBD5E1"):
            p = {"font_name": font, "font_size": 10, "bg_color": bg, "font_color": tc, "bold": bold, "border": 1, "border_color": "#CBD5E1", "bottom": bb, "bottom_color": bc, "valign": "vcenter", "align": align}
            if nf:
                p["num_format"] = nf
            return wb.add_format(p)

        pal = {}
        for tag, bg, b, tc, bb, bc in [
            ("tot", "#DBEAFE", True, "#1E1B4B", 2, "#2563EB"),
            ("even", "#FFFFFF", False, "#0F172A", 1, "#CBD5E1"),
            ("odd", "#F8FAFC", False, "#0F172A", 1, "#CBD5E1"),
        ]:
            pal[tag] = {
                "txt": mk(bg, None, b, tc, "left", bb, bc),
                "txt_b": mk(bg, None, True, tc, "left", bb, bc),
                "int": mk(bg, "#,##0", b, tc, "right", bb, bc),
                "inr": mk(bg, "₹#,##0", b, tc, "right", bb, bc),
                "dec": mk(bg, "₹#,##0.00", b, tc, "right", bb, bc),
                "pct": mk(bg, "0.0%", b, tc, "right", bb, bc),
            }

        fmt_red = wb.add_format({"font_name": font, "bg_color": "#FEE2E2", "font_color": "#B91C1C", "bold": True})
        fmt_green = wb.add_format({"font_name": font, "bg_color": "#DCFCE7", "font_color": "#15803D", "bold": True})

        for sheet_name, title_txt, df_in in sheets_payload:
            if df_in is None or df_in.empty:
                continue
            ws = wb.add_worksheet(sheet_name[:31])
            ws.hide_gridlines(2)
            ws.set_landscape()
            ws.fit_to_pages(1, 0)

            cols = list(df_in.columns)
            ws.merge_range(0, 0, 0, len(cols) - 1, title_txt, fmt_title)
            ws.set_row(0, 24)

            # Row 2 (idx 1) = GRAND TOTAL (from df_in row 0), Row 3 (idx 2) = Header, Row 4+ = Data
            df_prep = df_in.copy()
            if "Util %" in df_prep.columns:
                df_prep["Util %"] = pd.to_numeric(df_prep["Util %"], errors="coerce").fillna(0.0) / 100.0

            tot_row = df_prep.iloc[0]
            data_rows = df_prep.iloc[1:].reset_index(drop=True)

            # Write Row 2: Grand Total
            ws.set_row(1, 24)
            for c_idx, col in enumerate(cols):
                val = tot_row[col]
                if pd.isna(val):
                    val = ""
                if col == "Total Cost (₹)":
                    f = pal["tot"]["inr"]
                elif col == "Cost/KG (₹)":
                    f = pal["tot"]["dec"]
                elif col == "Util %":
                    f = pal["tot"]["pct"]
                elif col in ("Total Trips", "Vehicle Count", "Vendor Count", "Route Count", "Route Pairs", "Capacity (KG)", "Weight (KG)"):
                    f = pal["tot"]["int"]
                else:
                    f = pal["tot"]["txt_b"]
                ws.write(1, c_idx, val, f)

            # Write Row 3: Header
            ws.set_row(2, 28)
            for c_idx, col in enumerate(cols):
                ws.write(2, c_idx, col, fmt_hdr)

            # Write Row 4+: Data
            for r_off, (_, row) in enumerate(data_rows.iterrows()):
                r_idx = 3 + r_off
                tag = "odd" if r_off % 2 == 1 else "even"
                ws.set_row(r_idx, 21)
                for c_idx, col in enumerate(cols):
                    val = row[col]
                    if pd.isna(val):
                        val = ""
                    if col == "Total Cost (₹)":
                        f = pal[tag]["inr"]
                    elif col == "Cost/KG (₹)":
                        f = pal[tag]["dec"]
                    elif col == "Util %":
                        f = pal[tag]["pct"]
                    elif col in ("Total Trips", "Vehicle Count", "Vendor Count", "Route Count", "Route Pairs", "Capacity (KG)", "Weight (KG)"):
                        f = pal[tag]["int"]
                    elif col in ("Month", "LH Type"):
                        f = pal[tag]["txt_b"]
                    else:
                        f = pal[tag]["txt"]
                    ws.write(r_idx, c_idx, val, f)

            last_r = 2 + len(data_rows)
            if "Util %" in cols and last_r >= 3:
                u_idx = cols.index("Util %")
                ws.conditional_format(3, u_idx, last_r, u_idx, {"type": "cell", "criteria": "between", "minimum": 0.0001, "maximum": 0.5999, "format": fmt_red})
                ws.conditional_format(3, u_idx, last_r, u_idx, {"type": "cell", "criteria": ">=", "value": 0.60, "format": fmt_green})

            if len(data_rows) > 0:
                ws.autofilter(2, 0, last_r, len(cols) - 1)
            ws.freeze_panes(3, 1)
            for c_idx, col in enumerate(cols):
                ws.set_column(c_idx, c_idx, max(len(col) + 5, 16))

    return output.getvalue()


def render_monthly_overview_tab():
    """Dedicated Monthly Summary Tab: Vehicle Count, Vendor Count, Route Count for Contractual & Market."""
    c_df = apply_route_lh_overrides(st.session_state.get("contractual_master_df"))
    m_df = apply_route_lh_overrides(st.session_state.get("market_master_df"))

    has_c = c_df is not None and not c_df.empty
    has_m = m_df is not None and not m_df.empty

    if not has_c and not has_m:
        st.info(
            "Upload your **Contractual** and/or **Market** Excel files in the first two tabs — "
            "Monthly Vehicle Count, Vendor Count, and Route Count summaries will appear here automatically."
        )
        return

    # Optional LH Type filter for this overview tab
    all_lh_set = set()
    if has_c:
        all_lh_set.update(c_df["LH_Type"].dropna().unique().tolist())
    if has_m:
        all_lh_set.update(m_df["LH_Type"].dropna().unique().tolist())
    all_lh_opts = sorted(all_lh_set)

    top1, top2, top3 = st.columns([2.4, 2.0, 1.4])
    with top1:
        st.markdown(
            '<div class="section-title">📊 Monthly Summary — Vehicle, Vendor & Route Counts</div>',
            unsafe_allow_html=True,
        )
    with top2:
        ov_lh_flt = st.multiselect(
            "Filter LH Type",
            options=all_lh_opts,
            default=all_lh_opts,
            key="overview_lh_filter",
        )

    c_filt = c_df[c_df["LH_Type"].isin(ov_lh_flt)].copy() if (has_c and ov_lh_flt) else pd.DataFrame()
    m_filt = m_df[m_df["LH_Type"].isin(ov_lh_flt)].copy() if (has_m and ov_lh_flt) else pd.DataFrame()

    c_mon = compute_monthly_count_summary(c_filt, by_lh=False)
    c_lh = compute_monthly_count_summary(c_filt, by_lh=True)
    m_mon = compute_monthly_count_summary(m_filt, by_lh=False)
    m_lh = compute_monthly_count_summary(m_filt, by_lh=True)

    xl_sheets = []
    lh_tag = ", ".join(ov_lh_flt) if ov_lh_flt else "None"
    ts_str = datetime.now().strftime("%d-%b-%Y %I:%M %p")
    if not c_mon.empty:
        xl_sheets.append(("Contractual Monthly", f"Contractual — Monthly Vehicle / Vendor / Route Summary | LH: {lh_tag} | {ts_str}", c_mon))
        xl_sheets.append(("Contractual LH Monthly", f"Contractual — LH-Wise Monthly Summary | LH: {lh_tag} | {ts_str}", c_lh))
    if not m_mon.empty:
        xl_sheets.append(("Market Monthly", f"Market — Monthly Vehicle / Vendor / Route Summary | LH: {lh_tag} | {ts_str}", m_mon))
        xl_sheets.append(("Market LH Monthly", f"Market — LH-Wise Monthly Summary | LH: {lh_tag} | {ts_str}", m_lh))

    with top3:
        st.markdown("<div style='height:27px;'></div>", unsafe_allow_html=True)
        if xl_sheets:
            ov_bytes = build_monthly_overview_excel(tuple(xl_sheets))
            st.download_button(
                label="📥 Download Summary Excel",
                data=ov_bytes,
                file_name=f"Monthly_Vehicle_Vendor_Route_Summary_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
                key="overview_dl_btn",
            )

    ov_tab_c, ov_tab_m = st.tabs(
        [
            "🚚 Contractual Monthly Summary",
            "🚛 Market Monthly Summary",
        ]
    )

    with ov_tab_c:
        if c_mon.empty:
            st.info("No Contractual data loaded yet (or none matches selected LH Type). Upload files in the Contractual tab.")
        else:
            st.markdown('<div class="section-title">Contractual — Month-Wise Vehicle, Vendor & Route Count</div>', unsafe_allow_html=True)
            st.dataframe(style_monthly_summary_table(c_mon), use_container_width=True, hide_index=True)

            st.markdown('<div class="section-title">Contractual — LH-Type × Month Breakdown</div>', unsafe_allow_html=True)
            st.dataframe(
                style_monthly_summary_table(c_lh),
                use_container_width=True,
                hide_index=True,
                height=min(480, 44 + 35 * len(c_lh)),
            )

    with ov_tab_m:
        if m_mon.empty:
            st.info("No Market data loaded yet (or none matches selected LH Type). Upload files in the Market tab.")
        else:
            st.markdown('<div class="section-title">Market — Month-Wise Vehicle, Vendor & Route Count</div>', unsafe_allow_html=True)
            st.dataframe(style_monthly_summary_table(m_mon), use_container_width=True, hide_index=True)

            st.markdown('<div class="section-title">Market — LH-Type × Month Breakdown</div>', unsafe_allow_html=True)
            st.dataframe(
                style_monthly_summary_table(m_lh),
                use_container_width=True,
                hide_index=True,
                height=min(480, 44 + 35 * len(m_lh)),
            )


main_tab_contractual, main_tab_market, main_tab_monthly = st.tabs(
    [
        "🚚 Contractual Cost Comparison",
        "🚛 Market Cost Comparison",
        "📊 Monthly Summary (Vehicle / Vendor / Route Count)",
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

with main_tab_monthly:
    render_monthly_overview_tab()
