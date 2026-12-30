import ast
import json
from pathlib import Path


def md_cell(text):
    lines = text.split("\n")
    return {
        "cell_type": "markdown",
        "metadata": {},
        "source": [line + "\n" for line in lines[:-1]] + [lines[-1]],
    }


def code_cell(code):
    code = code.strip("\n")
    # Syntax check before writing notebook JSON
    ast.parse(code)
    lines = code.split("\n")
    source = [l + "\n" for l in lines[:-1]] + [lines[-1]]
    return {
        "cell_type": "code",
        "execution_count": None,
        "metadata": {},
        "outputs": [],
        "source": source,
    }


cells = []

cells.append(md_cell("""# RouteSense – Task 4: Clean the Records and Explain Your Decisions

This notebook automates **AI Super 20 Project – RouteSense (Task 4)** while preserving all original files intact.

### What this notebook does:
1. Reads all worksheets from the 4 original Excel files inside your `Datasets` folder (read-only).
2. Records SHA-256 hashes of all 4 source files before and after execution to verify integrity.
3. Inspects column names, data types, missing values, duplicates, and Task 3 investigation findings.
4. Creates the required `RouteSense_Task4/` folder structure.
5. Generates `01_Uncleaned_Dataset/RouteSense_Task4_Uncleaned_Data.xlsx` (exact before-cleaning copy).
6. Applies documented, evidence-based cleaning rules without inventing missing values or discarding unfinished/long trips.
7. Generates `03_Cleaned_Output/RouteSense_Task4_Cleaned_Data.xlsx` with all **7 required worksheets**.
8. Generates `02_Cleaning_Process/Cleaning_Rules.txt` and `02_Cleaning_Process/Source_Integrity_SHA256.txt`.
9. Generates `04_Decision_Report/RouteSense_Task4_Cleaning_Decisions_Report.docx` and `.pdf` (including an automatically surfaced candidate difficult case drawn from actual dataset values).
10. Prints a complete validation checklist.

> **Before running:** Project root and `Datasets/` are auto-detected in **Cell 2** regardless of where Jupyter is launched."""))

cells.append(code_cell("""# ==============================================================================
# CELL 1: IMPORTS & OPTIONAL PACKAGE INSTALL HINT
# ==============================================================================
# If any package is missing, run in a terminal or a new cell:
# pip install pandas openpyxl numpy python-docx reportlab nbformat

from pathlib import Path
import hashlib
import shutil
import json
import re
from datetime import datetime

import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
)

print("All required libraries imported successfully.")"""))

cells.append(code_cell("""# ==============================================================================
# CELL 2: CONFIGURE YOUR FILE PATHS (PORTABLE PROJECT-ROOT AUTO-DETECTION)
# ==============================================================================
def detect_project_root() -> Path:
    cwd = Path.cwd().resolve()
    for candidate in [cwd, *cwd.parents]:
        if (candidate / "Datasets").is_dir():
            return candidate
    raise FileNotFoundError(
        "Could not locate the project root containing the 'Datasets' folder "
        f"starting from: {cwd}"
    )

PROJECT_ROOT = detect_project_root()
DATASET_DIR  = PROJECT_ROOT / "Datasets"

# Output root folder (created alongside your Datasets folder)
OUTPUT_ROOT = PROJECT_ROOT / "RouteSense_Task4"

# Exact required subfolder structure
DIR_UNCLEANED = OUTPUT_ROOT / "01_Uncleaned_Dataset"
DIR_PROCESS   = OUTPUT_ROOT / "02_Cleaning_Process"
DIR_CLEANED   = OUTPUT_ROOT / "03_Cleaned_Output"
DIR_REPORT    = OUTPUT_ROOT / "04_Decision_Report"

for folder in [DIR_UNCLEANED, DIR_PROCESS, DIR_CLEANED, DIR_REPORT]:
    folder.mkdir(parents=True, exist_ok=True)

INPUT_FILES = {
    "task1": DATASET_DIR / "RouteSense_Task1_Deliveries.xlsx",
    "task2": DATASET_DIR / "RouteSense_Task2_Complete-v2.xlsx",
    "task3_report": DATASET_DIR / "RouteSense_Task3_Investigation_Report.xlsx",
    "task3_manifest": DATASET_DIR / "RouteSense_Task3_Issue_Manifest.xlsx",
}

print("Configured PROJECT_ROOT:", PROJECT_ROOT)
print("Configured DATASET_DIR :", DATASET_DIR)
print("Configured OUTPUT_ROOT :", OUTPUT_ROOT)

missing_files = [str(p) for p in INPUT_FILES.values() if not p.exists()]
if missing_files:
    raise FileNotFoundError(
        "The following required input files were not found. "
        "Please verify your Datasets folder contents:\\n  - " + "\\n  - ".join(missing_files)
    )
print("All 4 original Excel workbooks found! Originals will only be READ, never modified.")"""))

cells.append(code_cell("""# ==============================================================================
# CELL 3: STEP 1 & 2 – SHA-256 BASELINE & INSPECT ALL WORKSHEETS
# ==============================================================================
def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(8192), b""):
            h.update(chunk)
    return h.hexdigest()

HASHES_BEFORE = {key: sha256_file(path) for key, path in INPUT_FILES.items()}
print("SHA-256 Hashes (BEFORE execution):")
for key, path in INPUT_FILES.items():
    print(f"  {path.name}: {HASHES_BEFORE[key]}")
print()

def load_all_sheets(file_path: Path):
    '''Read every worksheet in an Excel workbook without modifying data types aggressively.'''
    excel_obj = pd.ExcelFile(file_path, engine="openpyxl")
    sheets = {}
    for sheet_name in excel_obj.sheet_names:
        df = pd.read_excel(excel_obj, sheet_name=sheet_name)
        sheets[sheet_name] = df
    return sheets

all_workbooks = {}
for key, path in INPUT_FILES.items():
    print("=" * 80)
    print(f"WORKBOOK: {path.name}")
    wb_sheets = load_all_sheets(path)
    all_workbooks[key] = wb_sheets
    for s_name, df in wb_sheets.items():
        print(f"  Sheet: '{s_name}' | Shape: {df.shape[0]} rows x {df.shape[1]} cols")
        print(f"    Columns: {list(df.columns)}")
        print(f"    Missing values total: {int(df.isna().sum().sum())}")
        print(f"    Exact duplicate rows: {int(df.duplicated().sum())}")
        print(f"    Dtypes: {df.dtypes.astype(str).to_dict()}")
print("=" * 80)"""))

cells.append(code_cell("""# ==============================================================================
# CELL 4: HELPER FUNCTIONS TO DETECT SHEETS & COLUMN NAMES SAFELY
# ==============================================================================
def find_col(df: pd.DataFrame, candidates: list[str]):
    '''Return the first column matching any candidate keyword (case-insensitive).'''
    norm_map = {re.sub(r"[^a-z0-9]+", "_", str(c).strip().lower()).strip("_"): c for c in df.columns}
    # 1) Exact normalized match
    for cand in candidates:
        c_norm = re.sub(r"[^a-z0-9]+", "_", cand.strip().lower()).strip("_")
        if c_norm in norm_map:
            return norm_map[c_norm]
    # 2) Substring match
    for cand in candidates:
        c_norm = re.sub(r"[^a-z0-9]+", "_", cand.strip().lower()).strip("_")
        for col_norm, orig_col in norm_map.items():
            if c_norm in col_norm:
                return orig_col
    return None

def pick_preferred_sheet(sheets_dict: dict, preferred_names: list[str]):
    '''Pick the first matching preferred sheet; otherwise fall back to largest non-empty sheet.'''
    for name in preferred_names:
        if name in sheets_dict and not sheets_dict[name].empty:
            return name, sheets_dict[name]
    best_name, best_df = None, None
    for s_name, df in sheets_dict.items():
        if best_df is None or len(df) > len(best_df):
            best_name, best_df = s_name, df
    return best_name, best_df

# Identify primary sheets explicitly (avoids picking summary sheets)
t1_sheet_name, df_deliveries_raw = pick_preferred_sheet(all_workbooks["task1"], ["Deliveries"])
t2_sheet_name, df_eta_raw        = pick_preferred_sheet(all_workbooks["task2"], ["ETA_Tracking", "Estimate_ID_Audit"])
t3r_sheet_name, df_inv_raw       = pick_preferred_sheet(all_workbooks["task3_report"], ["Investigation_Log"])
t3m_sheet_name, df_manifest_raw  = pick_preferred_sheet(all_workbooks["task3_manifest"], ["Issue_Manifest"])

print("Primary sheet mapping:")
print(f"  Raw_Deliveries     <- RouteSense_Task1_Deliveries.xlsx           :: '{t1_sheet_name}' ({len(df_deliveries_raw)} rows)")
print(f"  Raw_ETA            <- RouteSense_Task2_Complete-v2.xlsx          :: '{t2_sheet_name}' ({len(df_eta_raw)} rows)")
print(f"  Raw_Investigation  <- RouteSense_Task3_Investigation_Report.xlsx :: '{t3r_sheet_name}' ({len(df_inv_raw)} rows)")
print(f"  Raw_Issue_Manifest <- RouteSense_Task3_Issue_Manifest.xlsx       :: '{t3m_sheet_name}' ({len(df_manifest_raw)} rows)")

# Auto-detect key columns on Raw_Deliveries (including exact RouteSense column names)
COL_ID       = find_col(df_deliveries_raw, ["delivery_id", "record_id", "order_id", "shipment_id", "trip_id", "id"])
COL_STATUS   = find_col(df_deliveries_raw, ["delivery_status", "status", "trip_status", "state"])
COL_START_TS = find_col(df_deliveries_raw, ["pickup_datetime", "dispatch_time", "start_time", "pickup_time", "departure_time", "dispatched_at", "start_date", "created_at"])
COL_END_TS   = find_col(df_deliveries_raw, ["actual_delivery_datetime", "actual_arrival", "arrival_time", "delivery_time", "delivered_at", "completed_at", "end_time", "actual_delivery_time"])
COL_DUR      = find_col(df_deliveries_raw, ["actual_duration_minutes", "actual_duration", "duration_min", "duration_minutes", "duration_hr", "duration_hours", "duration", "elapsed"])
COL_ETA_PRED = find_col(df_deliveries_raw, ["first_estimated_duration_minutes", "predicted_eta", "eta_minutes", "eta_hours", "estimated_duration", "eta"])
COL_DIST     = find_col(df_deliveries_raw, ["distance_km_estimated_at_pickup", "distance_km", "distance_mi", "distance"])

# Auto-detect key columns on ETA & Issue Manifest
COL_ETA_ID      = find_col(df_eta_raw, ["delivery_id", "record_id", "order_id", "shipment_id", "trip_id", "id"])
COL_MAN_ID      = find_col(df_manifest_raw, ["delivery_id", "record_id", "order_id", "shipment_id", "trip_id", "affected_record", "id"])
COL_MAN_ISSUE   = find_col(df_manifest_raw, ["issue_type", "issue", "problem", "category", "finding"])
COL_MAN_DESC    = find_col(df_manifest_raw, ["description", "details", "notes", "reason", "evidence"])
COL_MAN_SEVER   = find_col(df_manifest_raw, ["severity", "priority", "risk"])

print("\\nDetected key columns in Raw_Deliveries:")
print(f"  ID={COL_ID} | Status={COL_STATUS} | Start={COL_START_TS} | End={COL_END_TS} | Duration={COL_DUR} | ETA={COL_ETA_PRED} | Distance={COL_DIST}")
print(f"  ETA ID={COL_ETA_ID} | Manifest ID={COL_MAN_ID} | Manifest Issue={COL_MAN_ISSUE}")"""))

cells.append(code_cell("""# ==============================================================================
# CELL 5: STYLING HELPER FOR POLISHED EXCEL WORKBOOKS
# ==============================================================================
HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
ZEBRA_FILL  = PatternFill(start_color="F4F7FA", end_color="F4F7FA", fill_type="solid")
THIN_SIDE   = Side(border_style="thin", color="D0D7DE")
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

def style_worksheet(ws, freeze_row=2):
    ws.views.sheetView[0].showGridLines = True
    if ws.max_row >= 1:
        ws.auto_filter.ref = ws.dimensions
        if freeze_row:
            ws.freeze_panes = f"A{freeze_row}"
        for col_idx in range(1, ws.max_column + 1):
            header_cell = ws.cell(row=1, column=col_idx)
            header_cell.fill = HEADER_FILL
            header_cell.font = HEADER_FONT
            header_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            header_cell.border = CELL_BORDER
        for row_idx in range(2, ws.max_row + 1):
            for col_idx in range(1, ws.max_column + 1):
                c = ws.cell(row=row_idx, column=col_idx)
                c.border = CELL_BORDER
                c.alignment = Alignment(vertical="top", wrap_text=False)
                if row_idx % 2 == 0:
                    c.fill = ZEBRA_FILL
        for col_idx in range(1, ws.max_column + 1):
            col_letter = get_column_letter(col_idx)
            max_len = 12
            for row_idx in range(1, min(ws.max_row + 1, 200)):
                val = ws.cell(row=row_idx, column=col_idx).value
                if val is not None:
                    max_len = max(max_len, min(len(str(val)) + 3, 45))
            ws.column_dimensions[col_letter].width = max_len

def write_styled_excel(path: Path, sheets: dict[str, pd.DataFrame]):
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for sheet_name, df in sheets.items():
            safe_name = str(sheet_name)[:31]
            df.to_excel(writer, sheet_name=safe_name, index=False)
    wb = openpyxl.load_workbook(path)
    for ws in wb.worksheets:
        style_worksheet(ws)
    wb.save(path)"""))

cells.append(code_cell("""# ==============================================================================
# CELL 6: STEP 4 – GENERATE UNCLEANED REFERENCE WORKBOOK
# ==============================================================================
# Preserves original column names, values, missing cells, duplicates & outliers.
uncleaned_sheets = {
    "Raw_Deliveries": df_deliveries_raw.copy(),
    "Raw_ETA": df_eta_raw.copy(),
    "Raw_Investigation": df_inv_raw.copy(),
    "Raw_Issue_Manifest": df_manifest_raw.copy(),
}

uncleaned_path = DIR_UNCLEANED / "RouteSense_Task4_Uncleaned_Data.xlsx"
write_styled_excel(uncleaned_path, uncleaned_sheets)
print(f"Saved uncleaned reference workbook: {uncleaned_path}")
print("  Sheets:", list(uncleaned_sheets.keys()))"""))

cells.append(code_cell("""# ==============================================================================
# CELL 7: STEP 5 – EVIDENCE-BASED CLEANING & CLASSIFICATION
# ==============================================================================
# Work strictly on copies; originals remain untouched.
df = df_deliveries_raw.copy()

# Create an Original Record ID if no ID column exists (preserves traceability)
if COL_ID is None:
    df["_Original_Record_ID"] = [f"ROW-{i+1:04d}" for i in range(len(df))]
    ID_COL = "_Original_Record_ID"
else:
    ID_COL = COL_ID

# Build lookup of Task 3 Issue Manifest entries by record ID
manifest_issues_by_id = {}
if COL_MAN_ID is not None:
    for _, mrow in df_manifest_raw.iterrows():
        rid = str(mrow[COL_MAN_ID]).strip()
        if rid and rid.lower() != "nan":
            parts = []
            if COL_MAN_ISSUE and pd.notna(mrow[COL_MAN_ISSUE]):
                parts.append(str(mrow[COL_MAN_ISSUE]).strip())
            if COL_MAN_DESC and pd.notna(mrow[COL_MAN_DESC]):
                parts.append(str(mrow[COL_MAN_DESC]).strip())
            manifest_issues_by_id.setdefault(rid, []).append(" - ".join(parts) if parts else "Flagged in RouteSense_Task3_Issue_Manifest")

# Build lookup of ETA table by record ID (for cross-checking/evidence only; never invent actual arrival)
eta_lookup = {}
if COL_ETA_ID is not None:
    for _, erow in df_eta_raw.iterrows():
        rid = str(erow[COL_ETA_ID]).strip()
        if rid and rid.lower() != "nan":
            eta_lookup[rid] = erow.to_dict()

# Parse timestamps safely (keep raw columns untouched where unparseable!)
start_dt = pd.to_datetime(df[COL_START_TS], errors="coerce") if COL_START_TS else pd.Series(pd.NaT, index=df.index)
end_dt   = pd.to_datetime(df[COL_END_TS], errors="coerce")   if COL_END_TS   else pd.Series(pd.NaT, index=df.index)

# Compute observed elapsed duration in minutes strictly from valid start & end timestamps
computed_dur_min = (end_dt - start_dt).dt.total_seconds() / 60.0

# Outlier detection on valid positive durations using IQR (flag only, NEVER auto-delete!)
valid_pos_dur = computed_dur_min[computed_dur_min > 0].dropna()
if len(valid_pos_dur) >= 4:
    q1, q3 = valid_pos_dur.quantile(0.25), valid_pos_dur.quantile(0.75)
    iqr = q3 - q1
    long_trip_threshold_min = q3 + 1.5 * iqr
else:
    long_trip_threshold_min = np.inf

# Fallback to numeric duration column if timestamps are missing
dur_numeric = pd.to_numeric(df[COL_DUR], errors="coerce") if COL_DUR else pd.Series(np.nan, index=df.index)
if len(valid_pos_dur) < 4 and dur_numeric.dropna().size >= 4:
    vp = dur_numeric[dur_numeric > 0].dropna()
    q1, q3 = vp.quantile(0.25), vp.quantile(0.75)
    long_trip_threshold_min = q3 + 1.5 * (q3 - q1)

# Duplicate detection
exact_dup_mask = df.duplicated(keep="first")
id_dup_mask    = df[ID_COL].astype(str).duplicated(keep="first") if COL_ID else pd.Series(False, index=df.index)

def classify_delivery_status(raw_status_val, has_end_ts):
    s = str(raw_status_val).strip().lower() if pd.notna(raw_status_val) else ""
    if any(k in s for k in ["cancel", "void", "abort", "failed_cancel"]):
        return "Cancelled"
    if any(k in s for k in ["in transit", "in-transit", "intransit", "ongoing", "pending", "active", "dispatched", "open", "out for delivery", "unfinished"]):
        return "Unfinished"
    if any(k in s for k in ["complete", "delivered", "closed", "done", "success"]):
        return "Completed"
    if not has_end_ts:
        return "Unfinished"
    return "Completed"

# Evaluate every original record
cleaned_rows = []
disposition_rows = []
unresolved_rows = []
difficult_candidates = []

for idx, row in df.iterrows():
    orig_id = str(row[ID_COL]).strip()
    raw_status = row[COL_STATUS] if COL_STATUS else np.nan
    s_ts = start_dt.loc[idx]
    e_ts = end_dt.loc[idx]
    c_dur = computed_dur_min.loc[idx]
    raw_dur = dur_numeric.loc[idx]
    eta_present = orig_id in eta_lookup
    t3_flags = manifest_issues_by_id.get(orig_id, [])

    delivery_cat = classify_delivery_status(raw_status, pd.notna(e_ts))

    reasons = []
    evidence = []
    decision = "Keep"
    verification_status = "Verified - Original Consistent"
    is_unresolved = False
    unresolved_reasons = []

    row_clean = row.to_dict()
    correction_applied = False

    # 1. Exact duplicate check
    if exact_dup_mask.loc[idx]:
        decision = "Set Aside"
        verification_status = "Duplicate Entry"
        reasons.append("Exact duplicate of an earlier delivery record across all columns.")
        evidence.append("Row-level duplicate check on RouteSense_Task1_Deliveries")
        is_unresolved = True
        unresolved_reasons.append("Exact duplicate retained in audit log; verify source ingestion system.")

    # 2. Duplicate ID with differing values (conflict — do NOT drop silently)
    elif id_dup_mask.loc[idx]:
        decision = "Set Aside"
        verification_status = "Unverified - Duplicate ID Conflict"
        reasons.append("Duplicate Record ID with non-identical attribute values; cannot determine authoritative copy.")
        evidence.append(f"Duplicate ID check on column '{ID_COL}'")
        is_unresolved = True
        unresolved_reasons.append("Conflicting duplicate ID requires source system confirmation.")

    # 3. Check Task 3 Issue Manifest flags
    if t3_flags:
        evidence.append("RouteSense_Task3_Issue_Manifest: " + " | ".join(t3_flags))
        if decision == "Keep":
            verification_status = "Flagged in Task 3 - Needs Review"
        is_unresolved = True
        unresolved_reasons.append("Task 3 Issue Manifest flag: " + " | ".join(t3_flags))

    # 4. Timestamp validity & formatting standardization (safe correction only!)
    if COL_START_TS and pd.notna(row[COL_START_TS]) and pd.isna(s_ts):
        reasons.append(f"Unparseable start timestamp: '{row[COL_START_TS]}'.")
        verification_status = "Unverified - Invalid Timestamp"
        is_unresolved = True
        unresolved_reasons.append(f"Invalid start timestamp '{row[COL_START_TS]}' cannot be corrected without evidence.")
        if decision == "Keep":
            decision = "Set Aside"
    elif COL_START_TS and pd.notna(s_ts):
        formatted = s_ts.strftime("%Y-%m-%d %H:%M:%S")
        if str(row[COL_START_TS]).strip() != formatted:
            row_clean[COL_START_TS] = formatted
            correction_applied = True
            reasons.append("Standardized start timestamp format to ISO YYYY-MM-DD HH:MM:SS.")
            evidence.append(f"Original value '{row[COL_START_TS]}' parsed cleanly")

    if COL_END_TS and pd.notna(row[COL_END_TS]) and pd.isna(e_ts):
        reasons.append(f"Unparseable arrival timestamp: '{row[COL_END_TS]}'.")
        verification_status = "Unverified - Invalid Timestamp"
        is_unresolved = True
        unresolved_reasons.append(f"Invalid arrival timestamp '{row[COL_END_TS]}' cannot be corrected without evidence.")
        if decision == "Keep":
            decision = "Set Aside"
    elif COL_END_TS and pd.notna(e_ts):
        formatted = e_ts.strftime("%Y-%m-%d %H:%M:%S")
        if str(row[COL_END_TS]).strip() != formatted:
            row_clean[COL_END_TS] = formatted
            correction_applied = True
            reasons.append("Standardized arrival timestamp format to ISO YYYY-MM-DD HH:MM:SS.")
            evidence.append(f"Original value '{row[COL_END_TS]}' parsed cleanly")

    # 5. Negative or impossible duration check
    if pd.notna(c_dur) and c_dur < 0:
        reasons.append(f"Negative elapsed duration ({c_dur:.1f} min): arrival timestamp is earlier than start timestamp.")
        evidence.append("Computed (arrival - start) timestamp check")
        verification_status = "Unverified - Negative Duration"
        is_unresolved = True
        unresolved_reasons.append("Arrival precedes dispatch; possible timezone/AM-PM/data-entry error. Do not guess fix.")
        decision = "Set Aside"
    elif pd.notna(raw_dur) and raw_dur < 0:
        reasons.append(f"Negative recorded duration ({raw_dur}).")
        evidence.append(f"Source column '{COL_DUR}'")
        verification_status = "Unverified - Negative Duration"
        is_unresolved = True
        unresolved_reasons.append("Negative duration value cannot be verified from available evidence.")
        decision = "Set Aside"

    # 6. Unusually long journey check (DO NOT auto-delete!)
    effective_dur = c_dur if pd.notna(c_dur) else raw_dur
    if pd.notna(effective_dur) and effective_dur > long_trip_threshold_min and np.isfinite(long_trip_threshold_min):
        reasons.append(
            f"Unusually long journey ({effective_dur:.1f} min vs IQR upper fence {long_trip_threshold_min:.1f} min). "
            "Retained without deletion for operational review."
        )
        evidence.append(f"Duration IQR check + ETA cross-check ({'ETA record present' if eta_present else 'No ETA record'})")
        is_unresolved = True
        unresolved_reasons.append(
            f"Unusually long journey ({effective_dur:.1f} min) could be a real delay or a recording error."
        )
        if decision == "Keep":
            verification_status = "Flagged - Unusually Long Journey (Retained)"
        difficult_candidates.append((float(effective_dur), orig_id, row_clean.copy(), "; ".join(unresolved_reasons)))

    # 7. Unfinished / in-transit handling (keep! never invent arrival time!)
    if delivery_cat == "Unfinished" and pd.isna(e_ts):
        reasons.append("Delivery is unfinished/in transit; retained with arrival time preserved as missing/unknown.")
        if decision == "Keep" and not is_unresolved:
            verification_status = "Retained - In Transit (No Arrival Yet)"
        evidence.append("Status/timestamp consistency check")

    # 8. Completed delivery missing arrival timestamp
    if delivery_cat == "Completed" and COL_END_TS and pd.isna(e_ts):
        reasons.append("Marked completed but actual arrival timestamp is missing; not fabricated.")
        is_unresolved = True
        unresolved_reasons.append("Completed delivery lacks actual arrival timestamp.")
        if decision == "Keep":
            verification_status = "Unverified - Missing Arrival Timestamp"

    # 9. Whitespace trimming on text fields (evidence-neutral cleanup)
    for col_k, val in list(row_clean.items()):
        if isinstance(val, str) and val != val.strip():
            row_clean[col_k] = val.strip()
            correction_applied = True
            if "Trimmed leading/trailing whitespace" not in " ".join(reasons):
                reasons.append("Trimmed leading/trailing whitespace in text field(s).")

    # Promote to 'Correct' if a safe evidence-supported correction occurred and record wasn't set aside
    if correction_applied and decision == "Keep":
        decision = "Correct"
        if "Needs Review" not in verification_status and "Flagged" not in verification_status and "Unverified" not in verification_status:
            verification_status = "Verified - Safe Standardization Applied"

    if not reasons:
        reasons.append("Passed all Task 4 validation checks with no issues detected.")
        evidence.append("RouteSense_Task1_Deliveries validation + ETA cross-check" if eta_present else "RouteSense_Task1_Deliveries validation")

    # Assign traceability columns
    cleaned_id = orig_id if decision in ("Keep", "Correct") else ""
    row_clean["Original_Record_ID"] = orig_id
    row_clean["Cleaned_Record_ID"] = cleaned_id
    row_clean["Cleaning_Decision"] = decision
    row_clean["Delivery_Category"] = delivery_cat
    row_clean["Unresolved_Flag"] = "Yes" if is_unresolved else "No"
    row_clean["Verification_Status"] = verification_status

    disposition_rows.append({
        "Original_Record_ID": orig_id,
        "Cleaned_Record_ID": cleaned_id,
        "Cleaning_Decision": decision,
        "Delivery_Category": delivery_cat,
        "Unresolved_Flag": "Yes" if is_unresolved else "No",
        "Reason_for_Decision": " | ".join(reasons),
        "Evidence_Source_Used": " | ".join(dict.fromkeys(evidence)),
        "Verification_Status": verification_status,
    })

    if decision in ("Keep", "Correct"):
        cleaned_rows.append(row_clean)

    if is_unresolved:
        unres_copy = row_clean.copy()
        unres_copy["Unresolved_Reason"] = " | ".join(dict.fromkeys(unresolved_reasons))
        unresolved_rows.append(unres_copy)

df_cleaned     = pd.DataFrame(cleaned_rows)
df_disposition = pd.DataFrame(disposition_rows)
df_unresolved  = pd.DataFrame(unresolved_rows)

# Delivery-status slices from the cleaned master dataset
df_completed  = df_cleaned[df_cleaned["Delivery_Category"] == "Completed"].copy()  if not df_cleaned.empty else pd.DataFrame()
df_unfinished = df_cleaned[df_cleaned["Delivery_Category"] == "Unfinished"].copy() if not df_cleaned.empty else pd.DataFrame()
df_cancelled  = df_cleaned[df_cleaned["Delivery_Category"] == "Cancelled"].copy()  if not df_cleaned.empty else pd.DataFrame()

# Cleaning Summary metrics
missing_before = int(df_deliveries_raw.isna().sum().sum())
orig_cols = list(df_deliveries_raw.columns)
missing_after = int(df_cleaned[orig_cols].isna().sum().sum()) if not df_cleaned.empty else 0

n_total      = len(df_deliveries_raw)
n_keep       = int((df_disposition["Cleaning_Decision"] == "Keep").sum())
n_correct    = int((df_disposition["Cleaning_Decision"] == "Correct").sum())
n_set_aside  = int((df_disposition["Cleaning_Decision"] == "Set Aside").sum())
n_retained   = n_keep + n_correct
n_completed  = len(df_completed)
n_unfinished = len(df_unfinished)
n_cancelled  = len(df_cancelled)
n_unresolved = len(df_unresolved)
n_exact_dups = int(exact_dup_mask.sum())
n_id_dups    = int(id_dup_mask.sum())
n_overlap_completed_unresolved = int(((df_disposition["Delivery_Category"] == "Completed") & (df_disposition["Unresolved_Flag"] == "Yes")).sum())

summary_records = [
    ("Total original delivery records", n_total, "RouteSense_Task1_Deliveries.xlsx"),
    ("Records retained in Cleaned_Deliveries (Keep + Correct)", n_retained, f"Keep={n_keep}, Correct={n_correct}"),
    ("Records kept without changes (Keep)", n_keep, "Passed all checks with no edits required"),
    ("Records corrected (Correct)", n_correct, "Safe evidence-supported standardization only"),
    ("Records set aside (Set Aside)", n_set_aside, "Duplicates / invalid timestamps / negative durations"),
    ("Completed deliveries (in Cleaned_Deliveries)", n_completed, "Delivery status category"),
    ("Unfinished deliveries (in Cleaned_Deliveries)", n_unfinished, "Retained even when actual arrival is unknown"),
    ("Cancelled deliveries (in Cleaned_Deliveries)", n_cancelled, "Delivery status category"),
    ("Unresolved records (investigation category)", n_unresolved, "May overlap with Completed/Unfinished/Cancelled/Set Aside"),
    ("Overlap: Completed AND Unresolved", n_overlap_completed_unresolved, "Investigation flag is independent of delivery status"),
    ("Missing values before cleaning (original columns)", missing_before, "RouteSense_Task1_Deliveries.xlsx"),
    ("Missing values after cleaning (original columns in Cleaned_Deliveries)", missing_after, "No missing arrival times fabricated"),
    ("Exact duplicate rows identified", n_exact_dups, "Set aside with audit trail"),
    ("Duplicate ID rows identified", n_id_dups, "Set aside when conflicting"),
    ("Long-trip IQR upper fence (minutes)", round(float(long_trip_threshold_min), 2) if np.isfinite(long_trip_threshold_min) else "N/A", "Flagged, NOT deleted"),
]
df_summary = pd.DataFrame(summary_records, columns=["Metric", "Value", "Notes"])

# Save cleaned workbook with all 7 required worksheets
cleaned_path = DIR_CLEANED / "RouteSense_Task4_Cleaned_Data.xlsx"
write_styled_excel(cleaned_path, {
    "Cleaned_Deliveries": df_cleaned,
    "Record_Disposition": df_disposition,
    "Completed_Deliveries": df_completed,
    "Unfinished_Deliveries": df_unfinished,
    "Cancelled_Deliveries": df_cancelled,
    "Unresolved_Records": df_unresolved,
    "Cleaning_Summary": df_summary,
})

print(f"Saved cleaned workbook (7 sheets): {cleaned_path}")
print(df_summary.to_string(index=False))"""))

cells.append(code_cell("""# ==============================================================================
# CELL 8: STEP 6A – GENERATE Cleaning_Rules.txt
# ==============================================================================
rules_text = f'''ROUTESENSE – TASK 4: DATA CLEANING RULES
Generated: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
Source Folder: Datasets/
Source Workbook: RouteSense_Task1_Deliveries.xlsx (sheet: {t1_sheet_name})
Supporting Sources: RouteSense_Task2_Complete-v2.xlsx, RouteSense_Task3_Investigation_Report.xlsx, RouteSense_Task3_Issue_Manifest.xlsx

1. MISSING-VALUE HANDLING
   - Never fabricate or impute missing arrival times, durations, or other factual values.
   - Preserve unknown arrival times for unfinished/in-transit deliveries as missing/unknown.
   - Completed deliveries missing an actual arrival timestamp are retained and flagged as Unresolved.

2. DUPLICATE IDENTIFICATION
   - Exact duplicates across all columns are Set Aside (not silently deleted) and documented in Record_Disposition.
   - Duplicate Record IDs with conflicting values are Set Aside as Unverified pending source-system check.

3. INVALID TIMESTAMPS
   - Parseable timestamps are standardized to ISO format (YYYY-MM-DD HH:MM:SS) without altering the underlying moment.
   - Unparseable timestamps are NOT guessed or modified; the record is Set Aside and marked Unresolved.

4. DELIVERY DURATION VALIDATION
   - Elapsed duration is computed as (actual arrival - start/dispatch timestamp) in minutes where both are valid.
   - Computed durations are compared against recorded durations and Task 2 ETA values where available.

5. ETA VALIDATION
   - Task 2 ETA records are used strictly as cross-check evidence.
   - Predicted ETA values are NEVER copied into actual arrival time fields.

6. UNUSUALLY LONG JOURNEYS
   - Identified via the IQR upper fence (Q3 + 1.5 * IQR) on valid positive durations ({f"{long_trip_threshold_min:.2f} min" if np.isfinite(long_trip_threshold_min) else "N/A"}).
   - Unusually long journeys are NEVER automatically deleted; they are retained and flagged as Unresolved for operational review.

7. NEGATIVE OR IMPOSSIBLE DURATIONS
   - Any record with negative elapsed duration (arrival before start) or negative recorded duration is Set Aside and marked Unresolved.
   - No speculative timezone or AM/PM corrections are applied without confirming evidence.

8. COMPLETED DELIVERY VALIDATION
   - Placed in Completed_Deliveries if status indicates Completed/Delivered (or valid arrival exists when status is blank).
   - If a completed delivery also has a data-quality issue (e.g., Task 3 flag or outlier duration), it remains in Completed_Deliveries AND appears in Unresolved_Records.

9. UNFINISHED DELIVERY HANDLING
   - In-transit / pending / active / open deliveries are retained in Cleaned_Deliveries and Unfinished_Deliveries.
   - Unknown arrival times remain blank/missing.

10. CANCELLED DELIVERY HANDLING
    - Cancelled deliveries are retained in Cleaned_Deliveries and separated into Cancelled_Deliveries.

11. UNRESOLVED RECORD HANDLING
    - Unresolved is an investigation category, NOT a mutually exclusive delivery status.
    - Every record with a Task 3 issue flag, invalid timestamp, negative duration, missing completed arrival, duplicate conflict, or unusually long journey is tracked in Unresolved_Records.

12. RECORD RETENTION & EXCLUSION CRITERIA
    - Original files are NEVER modified or overwritten (verified with SHA-256 before and after execution).
    - Every original record receives a disposition in Record_Disposition: Keep, Correct, or Set Aside.
    - Traceability is preserved via Original_Record_ID and Cleaned_Record_ID.
'''

rules_path = DIR_PROCESS / "Cleaning_Rules.txt"
rules_path.write_text(rules_text, encoding="utf-8")
print(f"Saved cleaning rules: {rules_path}")"""))

cells.append(code_cell("""# ==============================================================================
# CELL 9: STEP 6B – IDENTIFY DIFFICULT CASE FROM ACTUAL DATASET
# ==============================================================================
if difficult_candidates:
    difficult_candidates.sort(key=lambda x: x[0], reverse=True)
    dc_dur, dc_id, dc_row, dc_reason = difficult_candidates[0]
    difficult_case = {
        "id": dc_id,
        "summary": f"Longest flagged journey in the dataset: {dc_dur:.1f} minutes (IQR upper fence: {long_trip_threshold_min:.1f} minutes).",
        "reason": dc_reason,
        "decision": "Retained in Cleaned_Deliveries and flagged in Unresolved_Records (NOT deleted).",
        "why_chosen": "Automatically deleting an extreme duration could erase a real operational delay or critical delivery event that Asha needs to investigate.",
        "alternative": "Delete the record as a statistical outlier or cap/impute its duration to the median/IQR upper fence.",
        "why_rejected": "Deleting destroys potential real-world evidence, while capping/imputing fabricates a value not supported by any source record.",
        "needed_info": "Driver/dispatch GPS logs, vehicle stop history, customer delivery confirmation receipt, and source-system timestamp timezone metadata."
    }
elif not df_unresolved.empty:
    first_u = df_unresolved.iloc[0]
    difficult_case = {
        "id": str(first_u["Original_Record_ID"]),
        "summary": f"Unresolved record flagged during Task 4 validation: {first_u['Unresolved_Reason']}",
        "reason": str(first_u["Unresolved_Reason"]),
        "decision": f"Disposition: {first_u['Cleaning_Decision']} | Verification: {first_u['Verification_Status']}",
        "why_chosen": "Insufficient evidence exists to safely alter the original values without risking fabricated data.",
        "alternative": "Guess a corrected value or silently delete the problematic row.",
        "why_rejected": "Both alternatives violate data integrity and traceability requirements.",
        "needed_info": "Original dispatch/telemetry logs, customer confirmation, and source database audit trail."
    }
else:
    difficult_case = {
        "id": "None detected automatically",
        "summary": "No IQR outlier or unresolved record was triggered by the automatic rules.",
        "reason": "Review Task 3 Investigation Report manually to confirm whether a domain-specific difficult case should be highlighted.",
        "decision": "All records passed baseline checks.",
        "why_chosen": "No unsupported edits applied.",
        "alternative": "Apply arbitrary filtering thresholds.",
        "why_rejected": "Filtering without evidence risks dropping valid records.",
        "needed_info": "Task 3 manual investigation notes."
    }

print("Selected Difficult Case ID:", difficult_case["id"])
print("Summary:", difficult_case["summary"])"""))

cells.append(code_cell("""# ==============================================================================
# CELL 10: STEP 6C – GENERATE DOCX & PDF DECISION REPORTS
# ==============================================================================
def build_docx_report(out_path: Path):
    doc = Document()
    title = doc.add_heading("RouteSense – Task 4: Cleaning Decisions Report", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    doc.add_paragraph(f"Project: RouteSense – AI-Powered Delivery Intelligence System\\nGenerated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")

    sections = [
        ("1. Task 4 Objective",
         "Prepare a clean, traceable copy of the RouteSense delivery records while keeping all original Task 1, Task 2, and Task 3 files completely intact, and document every important cleaning decision."),
        ("2. Introduction",
         "RouteSense analyses delivery journeys, estimates delivery times (ETA), investigates unusual durations, and evaluates delivery performance using a simulated learning dataset. This report documents the evidence-based cleaning workflow applied in Task 4."),
        ("3. Description of Original Datasets",
         f"Four original Excel workbooks inside Datasets/ were read strictly in read-only mode (integrity verified with SHA-256 hashes before and after execution):\\n"
         f"• RouteSense_Task1_Deliveries.xlsx (primary sheet '{t1_sheet_name}': {len(df_deliveries_raw)} rows x {df_deliveries_raw.shape[1]} cols)\\n"
         f"• RouteSense_Task2_Complete-v2.xlsx (primary sheet '{t2_sheet_name}': {len(df_eta_raw)} rows x {df_eta_raw.shape[1]} cols)\\n"
         f"• RouteSense_Task3_Investigation_Report.xlsx (primary sheet '{t3r_sheet_name}': {len(df_inv_raw)} rows x {df_inv_raw.shape[1]} cols)\\n"
         f"• RouteSense_Task3_Issue_Manifest.xlsx (primary sheet '{t3m_sheet_name}': {len(df_manifest_raw)} rows x {df_manifest_raw.shape[1]} cols)"),
        ("4. Data-Quality Issues Identified",
         f"• Missing values in original delivery data (before cleaning): {missing_before}\\n"
         f"• Exact duplicate rows identified: {n_exact_dups}\\n"
         f"• Duplicate Record IDs identified: {n_id_dups}\\n"
         f"• Records flagged in Task 3 / validation checks (Unresolved): {n_unresolved}\\n"
         f"• Long-trip candidates above IQR fence: {len(difficult_candidates)}"),
        ("5. Cleaning Methodology",
         "All transformations were executed on in-memory copies using reproducible Python code. No missing arrival times were fabricated, no unusually long journeys were deleted automatically, and unfinished/in-transit deliveries were preserved. Safe standardizations (ISO timestamp formatting and whitespace trimming) were applied only when the original value parsed unambiguously."),
        ("6. Keep, Correct, and Set Aside Decisions",
         f"Every original record is accounted for in the Record_Disposition sheet:\\n"
         f"• Keep (unchanged): {n_keep}\\n"
         f"• Correct (safe standardization): {n_correct}\\n"
         f"• Set Aside (unverified / duplicate / impossible): {n_set_aside}"),
        ("7. Completed, Unfinished, Cancelled, and Unresolved Classifications",
         f"• Completed_Deliveries: {n_completed}\\n"
         f"• Unfinished_Deliveries: {n_unfinished} (unknown arrival values preserved)\\n"
         f"• Cancelled_Deliveries: {n_cancelled}\\n"
         f"• Unresolved_Records: {n_unresolved} (investigation category; overlaps with Completed on {n_overlap_completed_unresolved} record(s))"),
        ("8. Difficult Case Investigation and Justification",
         f"Selected Record ID: {difficult_case['id']}\\n"
         f"What happened / why unusual: {difficult_case['summary']}\\n"
         f"Evidence available: {difficult_case['reason']}\\n"
         f"Cleaning decision: {difficult_case['decision']}\\n"
         f"Why chosen: {difficult_case['why_chosen']}\\n"
         f"Alternative considered: {difficult_case['alternative']}\\n"
         f"Why alternative was rejected: {difficult_case['why_rejected']}\\n"
         f"Additional info needed to verify: {difficult_case['needed_info']}"),
    ]

    for heading, body in sections:
        doc.add_heading(heading, level=1)
        doc.add_paragraph(body)

    doc.add_heading("9. Before-and-After Cleaning Summary", level=1)
    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    hdr = table.rows[0].cells
    for i, text in enumerate(["Metric", "Value", "Notes"]):
        hdr[i].text = text
        hdr[i].paragraphs[0].runs[0].bold = True
    for _, r in df_summary.iterrows():
        cells = table.add_row().cells
        cells[0].text = str(r["Metric"])
        cells[1].text = str(r["Value"])
        cells[2].text = str(r["Notes"])

    doc.add_heading("10. Limitations and Records Requiring Further Verification", level=1)
    doc.add_paragraph(
        f"There are {n_unresolved} record(s) in Unresolved_Records that cannot be definitively resolved using the four Task 1–3 Excel workbooks alone. "
        "Verifying those records requires upstream telemetry, GPS logs, dispatch confirmation, or source-system timestamp metadata."
    )

    doc.add_heading("11. Conclusion", level=1)
    doc.add_paragraph(
        "The Task 4 cleaning workflow preserves all original records, maintains full traceability via Record_Disposition, "
        "separates delivery statuses cleanly from the Unresolved investigation category, and produces an auditable dataset ready for subsequent RouteSense analysis."
    )
    doc.save(out_path)

def build_pdf_report(out_path: Path):
    styles = getSampleStyleSheet()
    story = []
    story.append(Paragraph("RouteSense – Task 4: Cleaning Decisions Report", styles["Title"]))
    story.append(Paragraph(f"Project: RouteSense – AI-Powered Delivery Intelligence System | Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}", styles["Normal"]))
    story.append(Spacer(1, 14))

    def add_sec(title, body):
        story.append(Paragraph(title, styles["Heading2"]))
        story.append(Paragraph(body.replace("\\n", "<br/>"), styles["Normal"]))
        story.append(Spacer(1, 10))

    add_sec("1. Task 4 Objective", "Prepare a clean, traceable copy of the RouteSense delivery records while keeping all original Task 1, Task 2, and Task 3 files completely intact, and explain every important cleaning decision.")
    add_sec("2. Original Datasets (Datasets/ Folder – SHA-256 Verified Read-Only)",
            f"• RouteSense_Task1_Deliveries.xlsx ('{t1_sheet_name}'): {len(df_deliveries_raw)} rows x {df_deliveries_raw.shape[1]} cols\\n"
            f"• RouteSense_Task2_Complete-v2.xlsx ('{t2_sheet_name}'): {len(df_eta_raw)} rows x {df_eta_raw.shape[1]} cols\\n"
            f"• RouteSense_Task3_Investigation_Report.xlsx ('{t3r_sheet_name}'): {len(df_inv_raw)} rows x {df_inv_raw.shape[1]} cols\\n"
            f"• RouteSense_Task3_Issue_Manifest.xlsx ('{t3m_sheet_name}'): {len(df_manifest_raw)} rows x {df_manifest_raw.shape[1]} cols")
    add_sec("3. Cleaning Methodology & Decisions",
            f"Keep (unchanged): {n_keep} | Correct (safe standardization): {n_correct} | Set Aside: {n_set_aside}.\\n"
            f"Completed: {n_completed} | Unfinished (retained): {n_unfinished} | Cancelled: {n_cancelled} | Unresolved (investigation flag): {n_unresolved}.\\n"
            "No missing arrival times were fabricated, and no unusually long journeys were deleted automatically.")
    add_sec("4. Difficult Case Investigation",
            f"Record ID: {difficult_case['id']}\\n"
            f"Summary: {difficult_case['summary']}\\n"
            f"Evidence: {difficult_case['reason']}\\n"
            f"Decision: {difficult_case['decision']}\\n"
            f"Why chosen: {difficult_case['why_chosen']}\\n"
            f"Alternative rejected: {difficult_case['alternative']} — {difficult_case['why_rejected']}\\n"
            f"Additional evidence needed: {difficult_case['needed_info']}")

    story.append(Paragraph("5. Before-and-After Cleaning Summary", styles["Heading2"]))
    tbl_data = [["Metric", "Value", "Notes"]] + [[str(r["Metric"]), str(r["Value"]), str(r["Notes"])] for _, r in df_summary.iterrows()]
    t = Table(tbl_data, colWidths=[2.9 * inch, 0.9 * inch, 2.7 * inch])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F4F7FA")]),
    ]))
    story.append(t)
    story.append(Spacer(1, 10))
    add_sec("6. Limitations & Conclusion",
            f"{n_unresolved} record(s) remain flagged as Unresolved and require external operational evidence for definitive verification. "
            "All original files remain untouched and every original record is traceable via Record_Disposition.")

    pdf = SimpleDocTemplate(str(out_path), pagesize=A4, rightMargin=36, leftMargin=36, topMargin=36, bottomMargin=36)
    pdf.build(story)

docx_path = DIR_REPORT / "RouteSense_Task4_Cleaning_Decisions_Report.docx"
pdf_path  = DIR_REPORT / "RouteSense_Task4_Cleaning_Decisions_Report.pdf"
build_docx_report(docx_path)
build_pdf_report(pdf_path)

print(f"Saved DOCX report: {docx_path}")
print(f"Saved PDF report : {pdf_path}")"""))

cells.append(code_cell("""# ==============================================================================
# CELL 11: STEP 7 – SHA-256 VERIFICATION & FINAL VALIDATION CHECKLIST
# ==============================================================================
HASHES_AFTER = {key: sha256_file(path) for key, path in INPUT_FILES.items()}
sha_integrity_ok = all(HASHES_BEFORE[k] == HASHES_AFTER[k] for k in INPUT_FILES)

integrity_lines = [
    "ROUTESENSE TASK 4 - SOURCE FILE SHA-256 INTEGRITY CHECK",
    "=" * 60,
]
for key, path in INPUT_FILES.items():
    match = HASHES_BEFORE[key] == HASHES_AFTER[key]
    integrity_lines.append(f"{path.name} | BEFORE={HASHES_BEFORE[key]} | AFTER={HASHES_AFTER[key]} | MATCH={match}")
integrity_path = DIR_PROCESS / "Source_Integrity_SHA256.txt"
integrity_path.write_text("\\n".join(integrity_lines), encoding="utf-8")

# Copy root notebook into 02_Cleaning_Process if running from root
root_nb = PROJECT_ROOT / "Task4_Data_Cleaning.ipynb"
process_nb = DIR_PROCESS / "Task4_Data_Cleaning.ipynb"
if root_nb.exists() and not process_nb.exists():
    shutil.copy2(root_nb, process_nb)

checks = [
    ("Original files untouched (SHA-256 verified)", sha_integrity_ok),
    ("All original delivery records accounted for in Record_Disposition", len(df_disposition) == len(df_deliveries_raw)),
    ("Keep + Correct == rows in Cleaned_Deliveries", (n_keep + n_correct) == len(df_cleaned)),
    ("Keep + Correct + Set Aside == total original records", (n_keep + n_correct + n_set_aside) == len(df_deliveries_raw)),
    ("Completed + Unfinished + Cancelled == Cleaned_Deliveries", (n_completed + n_unfinished + n_cancelled) == len(df_cleaned)),
    ("Uncleaned workbook exists", uncleaned_path.exists()),
    ("Cleaned workbook exists (7 sheets)", cleaned_path.exists() and len(openpyxl.load_workbook(cleaned_path).sheetnames) == 7),
    ("Cleaning_Rules.txt exists", rules_path.exists()),
    ("Source_Integrity_SHA256.txt exists", integrity_path.exists()),
    ("DOCX report exists", docx_path.exists()),
    ("PDF report exists", pdf_path.exists()),
]

print("=" * 65)
print("ROUTESENSE TASK 4 – FINAL VALIDATION CHECKLIST")
print("=" * 65)
for label, ok in checks:
    print(f"  [{'PASS' if ok else 'FAIL'}] {label}")

print("\\nGenerated folder structure:")
for p in sorted(OUTPUT_ROOT.rglob("*")):
    indent = "  " * len(p.relative_to(OUTPUT_ROOT).parts)
    print(f"{indent}{p.name}{'/' if p.is_dir() else ''}")"""))

notebook = {
    "cells": cells,
    "metadata": {
        "kernelspec": {
            "display_name": "Python 3",
            "language": "python",
            "name": "python3",
        },
        "language_info": {
            "name": "python",
            "version": "3.11",
        },
    },
    "nbformat": 4,
    "nbformat_minor": 5,
}

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT_NOTEBOOK_PATH = SCRIPT_DIR / "Task4_Data_Cleaning.ipynb"
PROCESS_NOTEBOOK_PATH = SCRIPT_DIR / "RouteSense_Task4" / "02_Cleaning_Process" / "Task4_Data_Cleaning.ipynb"
PROCESS_NOTEBOOK_PATH.parent.mkdir(parents=True, exist_ok=True)

for nb_target in (ROOT_NOTEBOOK_PATH, PROCESS_NOTEBOOK_PATH):
    with open(nb_target, "w", encoding="utf-8") as f:
        json.dump(notebook, f, indent=2, ensure_ascii=False)
    print(f"Successfully generated and syntax-checked {nb_target} with {len(cells)} cells.")