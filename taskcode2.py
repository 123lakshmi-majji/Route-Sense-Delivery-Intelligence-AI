"""
RouteSense – AI Super20 / Quasar Project
Task 2 (v4 - Auto-Detect Mode): Generate & Validate the Standalone 14-Column Compact
ETA Tracking Workbook (plus Full 6-Sheet v2 Workbook when v1 is supplied).

Runs cleanly in TWO modes (Python 3.13 | Cross-Platform | VS Code):
- Mode A (v1 -> v2 + Compact): If RouteSense_Task2_Complete.xlsx (v1) is found,
  keeps Task 1 & v1 read-only (SHA-256 verified), builds RouteSense_Task2_Complete-v2.xlsx
  (100 tracked deliveries, 105 updates), RouteSense_Task2_ETA_Tracking_Compact_100.xlsx
  (exact 14 requested columns, 105 rows), and routesense_task2_overview-v2.png.
  Runs 16/16 full checks + 6/6 compact checks.
- Mode B (Existing v2 -> Compact, NO v1 needed): If v1 is absent and
  RouteSense_Task2_Complete-v2.xlsx is already present, keeps BOTH Task 1 & v2
  read-only (SHA-256 verified), validates v2 directly against Task 1 (15/15 checks;
  VAL-16 skipped because v1 is absent), exports & validates
  RouteSense_Task2_ETA_Tracking_Compact_100.xlsx (6/6 checks), and regenerates
  routesense_task2_overview-v2.png.

Libraries required:
    pip install pandas numpy openpyxl matplotlib
"""

from datetime import timedelta
import hashlib
import math
from pathlib import Path
import random

import matplotlib.pyplot as plt
import numpy as np
import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

# =============================================================================
# 1. CONFIGURATION & AUTO-DETECT INPUT PATHS (portable project-relative paths)
# =============================================================================
SCRIPT_DIR = Path(__file__).resolve().parent
DATA_DIR = SCRIPT_DIR / "Datasets"

TASK1_CANDIDATES = [
    "RouteSense_Task1_Deliveries.xlsx",
    "RouteSense_Task1_Deliveries(1).xlsx",
    "RouteSense_Task1_Deliveries (1).xlsx",
]
PRIOR_TASK2_CANDIDATES = [
    "RouteSense_Task2_Complete.xlsx",
    "RouteSense_Task2_Complete(1).xlsx",
    "RouteSense_Task2_Complete (1).xlsx",
]
EXISTING_V2_CANDIDATES = [
    "RouteSense_Task2_Complete-v2.xlsx",
    "RouteSense_Task2_Complete-v2(1).xlsx",
    "RouteSense_Task2_Complete-v2 (1).xlsx",
]

OUTPUT_TASK2_FILENAME = "RouteSense_Task2_Complete-v2.xlsx"
OUTPUT_COMPACT_FILENAME = "RouteSense_Task2_ETA_Tracking_Compact_100.xlsx"
CHART_OUTPUT_FILENAME = "routesense_task2_overview-v2.png"

SEED = 2026
ADDITIONAL_DELIVERIES_TARGET = 50
TOTAL_TRACKED_TARGET = 100

# Exact factor tables verified directly from Task 1 (150/150 math.ceil match)
TRAFFIC_FACTOR = {"Low": 1.00, "Medium": 1.20, "High": 1.45}
WEATHER_FACTOR = {"Clear": 1.00, "Cloudy": 1.03, "Light rain": 1.15}

# Exact 14 columns requested for the standalone compact workbook (in exact order)
COMPACT_SHEET_NAME = "ETA_Tracking_Compact"
COMPACT_COLUMNS = [
    "delivery_id",
    "original_row_id",
    "initial_estimate_id",
    "revised_estimate_id",
    "initial_estimated_duration",
    "revised_estimated_duration",
    "duration_unit",
    "initial_estimate_time",
    "revised_estimate_time",
    "information_received_time",
    "initial_projected_arrival",
    "revised_projected_arrival",
    "trigger_event",
    "rider_update_id",
]

# Column mapping from full ETA_Tracking (16 cols) -> compact workbook (14 cols)
COMPACT_RENAME_MAP = {
    "delivery_id": "delivery_id",
    "original_row_id": "original_row_id",
    "initial_estimate_id": "initial_estimate_id",
    "revised_estimate_id": "revised_estimate_id",
    "initial_estimated_duration_value": "initial_estimated_duration",
    "revised_estimated_duration_value": "revised_estimated_duration",
    "initial_duration_unit": "duration_unit",
    "initial_estimate_issued_time": "initial_estimate_time",
    "revised_estimate_issued_time": "revised_estimate_time",
    "information_received_time": "information_received_time",
    "initial_projected_arrival_time": "initial_projected_arrival",
    "revised_projected_arrival_time": "revised_projected_arrival",
    "trigger_event": "trigger_event",
    "rider_update_id": "rider_update_id",
}

DEFAULT_VAL_COLS = [
    "validation_id",
    "validation_check",
    "description",
    "expected_result",
    "actual_result",
    "status",
]

# Realistic simulated rider messages (consistent with prior Task 2 style)
RIDER_MESSAGES = {
    "Heavy traffic": [
        "Traffic has slowed down heavily ahead near the main junction. Moving slowly.",
        "Heavy congestion built up along the route; vehicles barely moving right now.",
        "Stuck in a dense traffic queue on the stretch ahead. Expect delay.",
        "Slow-moving traffic near the market stretch; creeping forward right now.",
    ],
    "Traffic improvement": [
        "Traffic has eased ahead and the lane is moving freely now.",
        "Congestion dropped quickly past the junction; cruising at normal pace.",
        "Much lighter traffic than expected on the rest of this road.",
        "Main road opened up nicely after the signal; moving steadily now.",
    ],
    "Rain starting": [
        "Light rain has started here; roads are getting slick so riding carefully.",
        "Drizzle just began on the route; reducing speed slightly for safety.",
        "Unexpected light rain started mid-trip; visibility is lower.",
        "Passing shower started along this stretch; slowing down on wet turns.",
    ],
    "Weather improvement": [
        "Rain has stopped and the road surface is clearing up. Resuming steady pace.",
        "Sky cleared up past the main stretch; riding smoothly again.",
        "Drizzle ended; riding conditions are normal now.",
    ],
    "Unexpected road delay": [
        "Temporary roadblock due to repair work ahead; taking a short detour.",
        "Stopped briefly at a railway level crossing gate; waiting for clearance.",
        "Minor waterlogging and road diversion ahead; detouring around the stretch.",
        "Utility maintenance narrowed one lane ahead; waiting for oncoming traffic to clear.",
    ],
    "Rider progress update": [
        "Good clear stretch so far; making faster progress than initially projected.",
        "Passed halfway smoothly with minimal signal holds; arriving slightly earlier.",
        "Steady riding pace and easy crossings; ahead of the first ETA.",
        "Smooth ride through the side streets; keeping ahead of the initial estimate.",
    ],
}

# Exact sheet schema (matches RouteSense_Task2_Complete.xlsx verbatim)
SHEET_ORDER = [
    "Original_Deliveries",
    "Original_Notes",
    "ETA_Tracking",
    "Estimate_ID_Audit",
    "Rider_Updates",
    "Validation_Summary",
]


def get_search_dirs() -> list[Path]:
    """Returns deduplicated folders checked for input workbooks."""
    search_dirs: list[Path] = []
    for d in (DATA_DIR, SCRIPT_DIR / "Datasets", SCRIPT_DIR, Path.cwd() / "Datasets", Path.cwd()):
        if d not in search_dirs:
            search_dirs.append(d)
    return search_dirs


def format_folder_report(search_dirs: list[Path]) -> str:
    """Builds a readable listing of .xlsx files seen in each checked folder."""
    lines = []
    for d in search_dirs:
        if d.exists():
            found = sorted(p.name for p in d.glob("*.xlsx"))
            lines.append(f"  - {d}: {found if found else '(no .xlsx files)'}")
        else:
            lines.append(f"  - {d}: (folder does not exist)")
    return "\n".join(lines)


def find_optional_file(candidates: list[str], search_dirs: list[Path]) -> Path | None:
    """Returns the first matching candidate file found, or None."""
    for d in search_dirs:
        if not d.exists():
            continue
        for name in candidates:
            candidate = d / name
            if candidate.is_file():
                return candidate
    return None


def find_required_file(candidates: list[str], label: str, search_dirs: list[Path]) -> Path:
    """Returns the first matching candidate file found, or raises a detailed FileNotFoundError."""
    found = find_optional_file(candidates, search_dirs)
    if found is not None:
        return found
    raise FileNotFoundError(
        f"Required {label} not found.\n"
        f"Looked for: {candidates}\n"
        f"Checked folders:\n{format_folder_report(search_dirs)}"
    )


def resolve_paths() -> tuple[Path, Path | None, Path | None, str, Path, Path, Path]:
    """
    Resolves inputs and selects execution mode:
      - 'v1_to_v2': builds v2 + compact + chart from Task 1 + v1
      - 'v2_to_compact': validates existing v2 read-only against Task 1 + builds compact + chart
    """
    search_dirs = get_search_dirs()
    task1_path = find_required_file(TASK1_CANDIDATES, "Task 1 workbook", search_dirs)
    prior_v1_path = find_optional_file(PRIOR_TASK2_CANDIDATES, search_dirs)
    existing_v2_path = find_optional_file(EXISTING_V2_CANDIDATES, search_dirs)

    if prior_v1_path is not None:
        mode = "v1_to_v2"
        out_dir = task1_path.parent
        output_v2_path = out_dir / OUTPUT_TASK2_FILENAME
        compact_path = out_dir / OUTPUT_COMPACT_FILENAME
        chart_path = out_dir / CHART_OUTPUT_FILENAME
    elif existing_v2_path is not None:
        mode = "v2_to_compact"
        out_dir = existing_v2_path.parent
        output_v2_path = existing_v2_path  # read-only in this mode!
        compact_path = out_dir / OUTPUT_COMPACT_FILENAME
        chart_path = out_dir / CHART_OUTPUT_FILENAME
    else:
        raise FileNotFoundError(
            "Neither a prior Task 2 (v1) workbook nor an existing Task 2 (v2) workbook was found.\n"
            f"Looked for v1: {PRIOR_TASK2_CANDIDATES}\n"
            f"Looked for v2: {EXISTING_V2_CANDIDATES}\n"
            f"Checked folders:\n{format_folder_report(search_dirs)}"
        )

    return task1_path, prior_v1_path, existing_v2_path, mode, output_v2_path, compact_path, chart_path


# =============================================================================
# 2. HELPER FUNCTIONS
# =============================================================================
def sha256_file(path: Path) -> str:
    """Computes SHA-256 hash to prove read-only source files were never modified."""
    digest = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            digest.update(chunk)
    return digest.hexdigest()


def verify_v2_workbook_structure(v2_path: Path) -> None:
    """Ensures an existing v2 workbook has the expected 6 sheets and ETA_Tracking source columns."""
    xls = pd.ExcelFile(v2_path)
    missing_sheets = [s for s in SHEET_ORDER if s not in xls.sheet_names]
    if missing_sheets:
        raise ValueError(
            f"Existing v2 workbook '{v2_path.name}' is missing sheets: {missing_sheets}. "
            f"Found sheets: {xls.sheet_names}"
        )
    et_cols = list(pd.read_excel(v2_path, sheet_name="ETA_Tracking", nrows=0).columns)
    required_et_cols = list(COMPACT_RENAME_MAP.keys()) + ["revised_duration_unit", "update_source"]
    missing_cols = [c for c in required_et_cols if c not in et_cols]
    if missing_cols:
        raise ValueError(
            f"Sheet 'ETA_Tracking' in '{v2_path.name}' is missing required columns: {missing_cols}. "
            f"Found columns: {et_cols}"
        )


def choose_first_event(rng: random.Random, traffic: str, weather: str, base_rem: int):
    """Selects a logically consistent mid-trip event based on pickup conditions."""
    options = []

    if traffic in ("Low", "Medium"):
        options.append(("Heavy traffic", "High", weather, 0))
    else:
        options.append(("Heavy traffic", "High", weather, rng.randint(4, 7)))

    if traffic == "High":
        options.append(("Traffic improvement", "Medium", weather, 0))
        options.append(("Traffic improvement", "Low", weather, 0))
    elif traffic == "Medium" and base_rem >= 10:
        options.append(("Traffic improvement", "Low", weather, 0))

    if weather in ("Clear", "Cloudy"):
        options.append(("Rain starting", traffic, "Light rain", 0))

    if weather == "Light rain":
        options.append(("Weather improvement", traffic, "Clear", 0))
        options.append(("Weather improvement", traffic, "Cloudy", 0))

    options.append(("Unexpected road delay", traffic, weather, rng.randint(5, 9)))

    if base_rem >= 10:
        options.append(("Rider progress update", traffic, weather, -rng.randint(2, 4)))

    return rng.choice(options)


def compute_revised_duration(
    base_remaining_min: int,
    prev_traffic: str,
    prev_weather: str,
    new_traffic: str,
    new_weather: str,
    extra_delay_min: int,
) -> int:
    """
    Ex-ante remaining duration from revised_estimate_issued_time until drop-off:
        R_new = ceil( base_remaining_min * (new_t / prev_t) * (new_w / prev_w) + extra_delay_min )
    Never reads actual_delivery_datetime or actual_duration_minutes.
    """
    ratio = (TRAFFIC_FACTOR[new_traffic] / TRAFFIC_FACTOR[prev_traffic]) * (
        WEATHER_FACTOR[new_weather] / WEATHER_FACTOR[prev_weather]
    )
    revised = max(2, math.ceil(base_remaining_min * ratio + extra_delay_min))

    if revised == base_remaining_min:
        if extra_delay_min > 0 or ratio > 1.0:
            revised = base_remaining_min + 1
        elif (extra_delay_min < 0 or ratio < 1.0) and base_remaining_min > 2:
            revised = base_remaining_min - 1

    return int(revised)


def select_additional_deliveries(
    original_deliveries_df: pd.DataFrame,
    already_tracked_ids: set,
    n_add: int,
    seed: int,
) -> pd.DataFrame:
    """
    Selects n_add additional Completed deliveries not already tracked, balancing
    service_area x delivery_method counts across the combined 100 tracked deliveries.
    Requires actual_duration_minutes >= 20 and first_estimated_duration_minutes >= 22
    so simulated mid-trip updates always land strictly before completion.
    """
    untracked_eligible = original_deliveries_df[
        (~original_deliveries_df["delivery_id"].isin(already_tracked_ids))
        & (original_deliveries_df["delivery_status"] == "Completed")
        & (original_deliveries_df["actual_duration_minutes"] >= 20)
        & (original_deliveries_df["first_estimated_duration_minutes"] >= 22)
    ].copy()

    if len(untracked_eligible) < n_add:
        raise ValueError(
            f"Only {len(untracked_eligible)} eligible untracked Completed deliveries available; "
            f"cannot select {n_add}."
        )

    tracked_cur = original_deliveries_df[original_deliveries_df["delivery_id"].isin(already_tracked_ids)]
    groups = sorted(untracked_eligible.groupby(["service_area", "delivery_method"]).groups.keys())
    cur_counts = {
        g: int(((tracked_cur["service_area"] == g[0]) & (tracked_cur["delivery_method"] == g[1])).sum())
        for g in groups
    }
    avail_counts = {
        g: int(((untracked_eligible["service_area"] == g[0]) & (untracked_eligible["delivery_method"] == g[1])).sum())
        for g in groups
    }

    alloc = {g: 0 for g in groups}
    for _ in range(n_add):
        candidates = [g for g in groups if alloc[g] < avail_counts[g]]
        best = min(candidates, key=lambda g: (cur_counts[g] + alloc[g], avail_counts[g] - alloc[g], g))
        alloc[best] += 1

    parts = []
    for idx, g in enumerate(groups):
        if alloc[g] > 0:
            grp_df = untracked_eligible[
                (untracked_eligible["service_area"] == g[0])
                & (untracked_eligible["delivery_method"] == g[1])
            ]
            parts.append(grp_df.sample(n=alloc[g], random_state=seed + idx))

    return pd.concat(parts, ignore_index=True).sort_values("original_row_id").reset_index(drop=True)


def build_compact_dataframe(eta_tracking_df: pd.DataFrame) -> pd.DataFrame:
    """Builds the exact 14-column compact DataFrame from the 16-column ETA_Tracking sheet."""
    units_match = bool(
        (eta_tracking_df["initial_duration_unit"] == eta_tracking_df["revised_duration_unit"]).all()
    )
    if not units_match:
        raise ValueError(
            "Cannot collapse initial_duration_unit and revised_duration_unit into one "
            "'duration_unit' column because at least one row has mismatched units."
        )

    compact_df = eta_tracking_df[list(COMPACT_RENAME_MAP.keys())].rename(columns=COMPACT_RENAME_MAP)
    compact_df = compact_df[COMPACT_COLUMNS].copy().reset_index(drop=True)
    return compact_df


def format_excel_workbook(path: Path) -> None:
    """Applies clean formatting without altering cell values or adding columns/rows."""
    wb = openpyxl.load_workbook(path)
    header_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="1A1A1A")
    zebra_fill = PatternFill(start_color="F4F7FA", end_color="F4F7FA", fill_type="solid")
    pass_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    pass_font = Font(name="Calibri", size=10, bold=True, color="274E13")
    fail_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    fail_font = Font(name="Calibri", size=10, bold=True, color="9C0006")
    thin_side = Side(style="thin", color="D0D7DE")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    datetime_keywords = ("datetime", "timestamp", "_time", "projected_arrival")
    right_align_cols = {
        "estimated_duration_value",
        "initial_estimated_duration_value",
        "revised_estimated_duration_value",
        "initial_estimated_duration",
        "revised_estimated_duration",
        "estimate_sequence",
        "first_estimated_duration_minutes",
        "actual_duration_minutes",
        "difference_from_first_estimate_minutes",
        "assumed_average_speed_kmph",
        "fixed_handling_buffer_minutes",
        "distance_km_estimated_at_pickup",
        "traffic_factor_used",
        "weather_factor_used",
    }

    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        ws.sheet_view.showGridLines = True
        ws.print_title_rows = "1:1"

        headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]

        ws.row_dimensions[1].height = 30
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(1, c)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = cell_border

        tall_sheet = ws.title in ("Original_Notes", "Rider_Updates", "Validation_Summary")
        for r in range(2, ws.max_row + 1):
            ws.row_dimensions[r].height = 32 if tall_sheet else 20
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(r, c)
                col_name = str(headers[c - 1] or "").lower()
                cell.font = body_font
                cell.border = cell_border
                if r % 2 == 1:
                    cell.fill = zebra_fill

                if any(k in col_name for k in datetime_keywords) and cell.value is not None:
                    cell.number_format = "yyyy-mm-dd hh:mm:ss"
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif col_name in ("rider_message", "note_content", "description", "actual_result", "expected_result"):
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                elif col_name in right_align_cols:
                    if col_name in ("distance_km_estimated_at_pickup", "traffic_factor_used", "weather_factor_used"):
                        cell.number_format = "0.00"
                    elif col_name in (
                        "actual_duration_minutes",
                        "difference_from_first_estimate_minutes",
                        "initial_estimated_duration",
                        "revised_estimated_duration",
                    ):
                        cell.number_format = "0"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif col_name in (
                    "initial_duration_unit",
                    "revised_duration_unit",
                    "duration_unit",
                    "delivery_status",
                    "service_area",
                    "delivery_method",
                ):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif ws.title == "Validation_Summary" and col_name == "status":
                    val = str(cell.value or "").upper()
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    if val == "PASS":
                        cell.fill = pass_fill
                        cell.font = pass_font
                    elif val == "FAIL":
                        cell.fill = fail_fill
                        cell.font = fail_font
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")

        if ws.title == "Validation_Summary" and "status" in [str(h).lower() for h in headers]:
            status_col_idx = [str(h).lower() for h in headers].index("status") + 1
            col_ltr = get_column_letter(status_col_idx)
            rng_str = f"{col_ltr}2:{col_ltr}{ws.max_row}"
            ws.conditional_formatting.add(
                rng_str,
                CellIsRule(operator="equal", formula=['"PASS"'], fill=pass_fill, font=pass_font),
            )
            ws.conditional_formatting.add(
                rng_str,
                CellIsRule(operator="equal", formula=['"FAIL"'], fill=fail_fill, font=fail_font),
            )

        for c in range(1, ws.max_column + 1):
            col_name = str(headers[c - 1] or "")
            max_len = len(col_name)
            for r in range(2, min(ws.max_row + 1, 260)):
                val = ws.cell(r, c).value
                if val is not None:
                    max_len = max(max_len, min(len(str(val)), 55))
            if col_name.lower() in ("rider_message", "note_content", "description"):
                ws.column_dimensions[get_column_letter(c)].width = 50
            elif col_name.lower() in ("actual_result", "expected_result"):
                ws.column_dimensions[get_column_letter(c)].width = 40
            elif any(k in col_name.lower() for k in datetime_keywords):
                ws.column_dimensions[get_column_letter(c)].width = max(21, min(max_len + 3, 28))
            else:
                ws.column_dimensions[get_column_letter(c)].width = max(14, min(max_len + 4, 34))

        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    wb.save(path)
    wb.close()


# =============================================================================
# 3. INDEPENDENT VALIDATION ENGINES (read ALL saved files fresh from disk!)
# =============================================================================
def run_independent_validation(
    task1_path: Path,
    prior_task2_path: Path | None,
    v2_task2_path: Path,
    t1_hash_before: str,
    prior_hash_before: str | None,
    val_cols: list[str],
    v2_readonly_hash_before: str | None = None,
) -> pd.DataFrame:
    """
    Re-reads Task 1, saved full Task 2 (v2), and (if provided) prior Task 2 (v1) from disk.
    Runs 16 checks in v1_to_v2 mode, or 15 checks (VAL-01..VAL-15) in v2_to_compact mode.
    """
    t1 = pd.read_excel(task1_path, sheet_name="Deliveries")
    orig_cols = list(t1.columns)

    xls_new = pd.ExcelFile(v2_task2_path)
    od = pd.read_excel(v2_task2_path, sheet_name="Original_Deliveries")
    notes = pd.read_excel(v2_task2_path, sheet_name="Original_Notes")
    et = pd.read_excel(v2_task2_path, sheet_name="ETA_Tracking")
    ea = pd.read_excel(v2_task2_path, sheet_name="Estimate_ID_Audit")
    ru = pd.read_excel(v2_task2_path, sheet_name="Rider_Updates")

    checks = []

    def add_check(vid, name, desc, expected, actual, passed):
        checks.append({
            "validation_id": vid,
            "validation_check": name,
            "description": desc,
            "expected_result": expected,
            "actual_result": actual,
            "status": "PASS" if passed else "FAIL",
        })

    # VAL-01
    t1_hash_after = sha256_file(task1_path)
    hashes_ok = t1_hash_before == t1_hash_after
    hash_label = "Task 1"
    if prior_task2_path is not None and prior_hash_before is not None:
        hashes_ok = hashes_ok and (prior_hash_before == sha256_file(prior_task2_path))
        hash_label = "Task 1 & v1"
    if v2_readonly_hash_before is not None:
        hashes_ok = hashes_ok and (v2_readonly_hash_before == sha256_file(v2_task2_path))
        hash_label = "Task 1 & v2"

    od_orig = od[orig_cols].copy().reset_index(drop=True)
    t1_cmp = t1[orig_cols].copy().reset_index(drop=True)
    cols_equal = list(od.columns[1:]) == orig_cols if "original_row_id" in od.columns else False
    try:
        pd.testing.assert_frame_equal(od_orig, t1_cmp, check_dtype=False, check_exact=True)
        frames_match = True
        mismatch_note = "0 differences"
    except AssertionError as exc:
        frames_match = False
        mismatch_note = str(exc)[:100]
    add_check(
        "VAL-01",
        "Original delivery record preservation",
        "Verifies all 150 rows and 20 original columns match Task 1 identically and read-only file hashes are unchanged.",
        f"150x20 exact match; {hash_label} SHA-256 unchanged",
        f"{len(od)}x{len(od.columns)-1} match={frames_match} ({mismatch_note}); hashes_ok={hashes_ok}",
        len(od) == 150 and cols_equal and frames_match and hashes_ok,
    )

    # VAL-02
    row_ids = od["original_row_id"]
    row_id_fmt = bool(row_ids.astype(str).str.match(r"^ROW-\d{3}$").all())
    row_id_ok = bool(row_ids.notna().all() and row_ids.nunique() == len(od) == 150 and row_id_fmt)
    add_check(
        "VAL-02",
        "Original row ID uniqueness",
        "Checks every Original_Deliveries row has a unique non-null original_row_id in ROW-### format.",
        "150 unique non-null IDs (ROW-001 to ROW-150)",
        f"{row_ids.nunique()} unique, {row_ids.isna().sum()} nulls, format_ok={row_id_fmt}",
        row_id_ok,
    )

    # VAL-03
    t1_dels = set(t1["delivery_id"])
    et_bad = set(et["delivery_id"]) - t1_dels
    ea_bad = set(ea["delivery_id"]) - t1_dels
    ru_bad = set(ru["delivery_id"]) - t1_dels
    tracked_unique = et["delivery_id"].nunique()
    del_ok = (
        len(et_bad) == 0
        and len(ea_bad) == 0
        and len(ru_bad) == 0
        and set(ea["delivery_id"]) == t1_dels
        and tracked_unique == TOTAL_TRACKED_TARGET
    )
    add_check(
        "VAL-03",
        "Delivery ID matching",
        "Ensures all delivery_id values match Task 1, 150/150 appear in audit, and exactly 100 unique deliveries are ETA-tracked.",
        "0 unmatched IDs; EA=150/150; ETA_Tracking unique=100",
        f"unmatched=(ET:{len(et_bad)}, EA:{len(ea_bad)}, RU:{len(ru_bad)}); EA_unique={ea['delivery_id'].nunique()}/150; ET_unique={tracked_unique}",
        del_ok,
    )

    # VAL-04
    ea_ids = ea["estimate_id"]
    ea_unique_ok = bool(ea_ids.notna().all() and ea_ids.nunique() == len(ea))
    missing_init_ref = set(et["initial_estimate_id"]) - set(ea_ids)
    missing_rev_ref = set(et["revised_estimate_id"]) - set(ea_ids)
    est_ok = ea_unique_ok and len(missing_init_ref) == 0 and len(missing_rev_ref) == 0
    add_check(
        "VAL-04",
        "Estimate ID uniqueness",
        "Confirms every estimate_id in Estimate_ID_Audit is unique and every ETA_Tracking estimate reference exists.",
        f"{len(ea)} unique IDs; 0 missing refs",
        f"{ea_ids.nunique()}/{len(ea)} unique; missing_init={len(missing_init_ref)}, missing_rev={len(missing_rev_ref)}",
        est_ok,
    )

    # VAL-05
    ru_ids = ru["rider_update_id"]
    ru_unique_ok = bool(ru_ids.notna().all() and ru_ids.nunique() == len(ru))
    et_ru_match = set(et["rider_update_id"]) == set(ru_ids) and len(et) == len(ru)
    add_check(
        "VAL-05",
        "Rider update ID uniqueness",
        "Checks all rider_update_id values are unique in Rider_Updates and matched 1-to-1 with ETA_Tracking.",
        f"{len(ru)} unique IDs; 1-to-1 match with ETA_Tracking",
        f"{ru_ids.nunique()}/{len(ru)} unique; 1-to-1_match={et_ru_match}",
        ru_unique_ok and et_ru_match,
    )

    # VAL-06
    seq_errors = 0
    for _, grp in ea.groupby("delivery_id"):
        seqs = sorted(grp["estimate_sequence"].tolist())
        if seqs != list(range(1, len(seqs) + 1)):
            seq_errors += 1
    add_check(
        "VAL-06",
        "Correct estimate sequences",
        "Verifies estimate_sequence starts at 1 and increments consecutively without gaps for every delivery.",
        "0 sequence errors across 150 deliveries",
        f"{seq_errors} sequence errors across {ea['delivery_id'].nunique()} deliveries",
        seq_errors == 0,
    )

    # VAL-07
    t1_idx = t1.set_index("delivery_id")
    ea_init = ea[ea["estimate_sequence"] == 1]
    init_mismatches = 0
    for _, r in ea_init.iterrows():
        src = t1_idx.loc[r["delivery_id"]]
        if (
            int(r["estimated_duration_value"]) != int(src["first_estimated_duration_minutes"])
            or pd.Timestamp(r["timestamp_issued"]) != pd.Timestamp(src["pickup_datetime"])
            or pd.Timestamp(r["projected_arrival_time"]) != pd.Timestamp(src["first_estimated_arrival_datetime"])
        ):
            init_mismatches += 1
    et_init_mismatches = 0
    for _, r in et.iterrows():
        src = t1_idx.loc[r["delivery_id"]]
        if (
            int(r["initial_estimated_duration_value"]) != int(src["first_estimated_duration_minutes"])
            or pd.Timestamp(r["initial_estimate_issued_time"]) != pd.Timestamp(src["pickup_datetime"])
            or pd.Timestamp(r["initial_projected_arrival_time"]) != pd.Timestamp(src["first_estimated_arrival_datetime"])
        ):
            et_init_mismatches += 1
    add_check(
        "VAL-07",
        "Correct initial ETA preservation",
        "Checks initial duration, issue time, and projected arrival in Audit and Tracking equal Task 1.",
        f"0 mismatches (150 audit baseline + {len(et)} tracking rows)",
        f"audit_mismatches={init_mismatches}, tracking_mismatches={et_init_mismatches}",
        len(ea_init) == 150 and init_mismatches == 0 and et_init_mismatches == 0,
    )

    # VAL-08
    u1_ok = bool((et["initial_duration_unit"] == "minutes").all())
    u2_ok = bool((et["revised_duration_unit"] == "minutes").all())
    u3_ok = bool((ea["duration_unit"] == "minutes").all())
    add_check(
        "VAL-08",
        "Correct duration units",
        "Verifies explicit unit label 'minutes' appears in every duration unit cell across Tracking and Audit.",
        "100% 'minutes' in all unit columns",
        f"ET_init={u1_ok}, ET_rev={u2_ok}, EA={u3_ok}",
        u1_ok and u2_ok and u3_ok,
    )

    # VAL-09
    et_init_calc_ok = bool(
        (
            pd.to_datetime(et["initial_estimate_issued_time"])
            + pd.to_timedelta(et["initial_estimated_duration_value"], unit="m")
            == pd.to_datetime(et["initial_projected_arrival_time"])
        ).all()
    )
    et_rev_calc_ok = bool(
        (
            pd.to_datetime(et["revised_estimate_issued_time"])
            + pd.to_timedelta(et["revised_estimated_duration_value"], unit="m")
            == pd.to_datetime(et["revised_projected_arrival_time"])
        ).all()
    )
    ea_calc_ok = bool(
        (
            pd.to_datetime(ea["timestamp_issued"])
            + pd.to_timedelta(ea["estimated_duration_value"], unit="m")
            == pd.to_datetime(ea["projected_arrival_time"])
        ).all()
    )
    add_check(
        "VAL-09",
        "Correct projected arrival calculations",
        "Checks projected_arrival = issued_time + remaining_duration (revised uses revised issue time, not pickup).",
        "0 formula errors across ETA_Tracking and Estimate_ID_Audit",
        f"ET_init={et_init_calc_ok}, ET_rev={et_rev_calc_ok}, EA={ea_calc_ok}",
        et_init_calc_ok and et_rev_calc_ok and ea_calc_ok,
    )

    # VAL-10
    ea_rev = ea[ea["estimate_sequence"] > 1]
    null_init_info = bool(ea_init["information_received_time"].isna().all())
    nonnull_rev_info = bool(
        ea_rev["information_received_time"].notna().all()
        and et["information_received_time"].notna().all()
        and ru["information_received_time"].notna().all()
    )
    ru_idx = ru.set_index("rider_update_id")
    ea_idx = ea.set_index("estimate_id")
    info_sync_errors = 0
    for _, r in et.iterrows():
        t_et = pd.Timestamp(r["information_received_time"])
        t_ru = pd.Timestamp(ru_idx.loc[r["rider_update_id"], "information_received_time"])
        t_ea = pd.Timestamp(ea_idx.loc[r["revised_estimate_id"], "information_received_time"])
        if not (t_et == t_ru == t_ea):
            info_sync_errors += 1
    add_check(
        "VAL-10",
        "Information receipt timestamps",
        "Checks baseline ETA-1 has null receipt time, all updates have non-null receipt time, and sheets match.",
        "null on ETA-1; non-null on updates; 0 sync mismatches",
        f"ETA1_null={null_init_info}, updates_nonnull={nonnull_rev_info}, sync_errors={info_sync_errors}",
        null_init_info and nonnull_rev_info and info_sync_errors == 0,
    )

    # VAL-11
    merged_time = et.merge(ru[["rider_update_id", "update_timestamp"]], on="rider_update_id", how="left")
    chrono_ok = bool(
        (
            (pd.to_datetime(merged_time["initial_estimate_issued_time"]) < pd.to_datetime(merged_time["update_timestamp"]))
            & (pd.to_datetime(merged_time["update_timestamp"]) <= pd.to_datetime(merged_time["information_received_time"]))
            & (pd.to_datetime(merged_time["information_received_time"]) <= pd.to_datetime(merged_time["revised_estimate_issued_time"]))
        ).all()
    )
    seq_time_errors = 0
    for _, grp in ea.sort_values("estimate_sequence").groupby("delivery_id"):
        times = pd.to_datetime(grp["timestamp_issued"]).tolist()
        if any(times[i] >= times[i + 1] for i in range(len(times) - 1)):
            seq_time_errors += 1
    add_check(
        "VAL-11",
        "Chronological estimate timestamps",
        "Verifies initial_issued < update_sent <= info_received <= revised_issued and strictly increasing sequence times.",
        "100% chronological; 0 sequence inversions",
        f"row_chrono_ok={chrono_ok}, seq_time_errors={seq_time_errors}",
        chrono_ok and seq_time_errors == 0,
    )

    # VAL-12
    od_idx = od.set_index("delivery_id")
    cancelled_updates = 0
    post_completion_updates = 0
    for _, r in et.iterrows():
        src = od_idx.loc[r["delivery_id"]]
        if src["delivery_status"] == "Cancelled":
            cancelled_updates += 1
        elif src["delivery_status"] == "Completed":
            if pd.Timestamp(r["revised_estimate_issued_time"]) >= pd.Timestamp(src["actual_delivery_datetime"]):
                post_completion_updates += 1
    add_check(
        "VAL-12",
        "No updates after completion or cancellation",
        "Confirms 0 updates on Cancelled trips and every update on Completed trips occurs strictly before arrival.",
        "0 cancelled updates; 0 post-completion updates",
        f"cancelled_updates={cancelled_updates}, post_completion_updates={post_completion_updates}",
        cancelled_updates == 0 and post_completion_updates == 0,
    )

    # VAL-13
    pair_map = dict(zip(od["delivery_id"], od["original_row_id"]))
    rel_errors = 0
    for df_chk in (et, ea, ru):
        for _, r in df_chk.iterrows():
            if pair_map.get(r["delivery_id"]) != r["original_row_id"]:
                rel_errors += 1
    event_errors = 0
    for _, r in et.iterrows():
        if r["trigger_event"] != ru_idx.loc[r["rider_update_id"], "reported_event"]:
            event_errors += 1
        if r["trigger_event"] != ea_idx.loc[r["revised_estimate_id"], "trigger_event"]:
            event_errors += 1
    add_check(
        "VAL-13",
        "Cross-sheet relational integrity",
        "Verifies (delivery_id, original_row_id) pairs and trigger/reported events align across all sheets.",
        "0 pair errors; 0 event mismatches",
        f"pair_errors={rel_errors}, event_mismatches={event_errors}",
        rel_errors == 0 and event_errors == 0,
    )

    # VAL-14
    sim_et = bool(et["update_source"].astype(str).str.contains("Simulated", case=False).all())
    sim_ea = bool(ea["update_source"].astype(str).str.contains("Simulated", case=False).all())
    sim_ru = bool(ru["update_source"].astype(str).str.contains("Simulated", case=False).all())
    notes_ok = bool((notes["note_status"] == "Not Supplied").any())
    add_check(
        "VAL-14",
        "Simulation disclosure & notes honesty",
        "Ensures all update_source values disclose simulated data and Original_Notes marks missing notes honestly.",
        "100% labeled Simulated; missing notes disclosed",
        f"ET_sim={sim_et}, EA_sim={sim_ea}, RU_sim={sim_ru}, notes_disclosed={notes_ok}",
        sim_et and sim_ea and sim_ru and notes_ok,
    )

    # VAL-15
    pos_rev = bool((et["revised_estimated_duration_value"] > 0).all())
    pos_ea = bool((ea["estimated_duration_value"] > 0).all())
    pos_elapsed = bool(
        (pd.to_datetime(et["revised_estimate_issued_time"]) > pd.to_datetime(et["initial_estimate_issued_time"])).all()
    )
    add_check(
        "VAL-15",
        "Positive remaining durations & elapsed times",
        "Ensures every revised remaining duration is strictly positive (>0 min) and issued after pickup.",
        "All durations > 0 min; all updates after pickup",
        f"ET_pos={pos_rev}, EA_pos={pos_ea}, elapsed_pos={pos_elapsed}",
        pos_rev and pos_ea and pos_elapsed,
    )

    # VAL-16 (only when v1 baseline file is supplied)
    if prior_task2_path is not None:
        p_od = pd.read_excel(prior_task2_path, sheet_name="Original_Deliveries")
        p_notes = pd.read_excel(prior_task2_path, sheet_name="Original_Notes")
        p_et = pd.read_excel(prior_task2_path, sheet_name="ETA_Tracking")
        p_ea = pd.read_excel(prior_task2_path, sheet_name="Estimate_ID_Audit")
        p_ru = pd.read_excel(prior_task2_path, sheet_name="Rider_Updates")
        p_vs = pd.read_excel(prior_task2_path, sheet_name="Validation_Summary")

        sheets_ok = xls_new.sheet_names == SHEET_ORDER
        schemas_ok = (
            list(od.columns) == list(p_od.columns)
            and list(notes.columns) == list(p_notes.columns)
            and list(et.columns) == list(p_et.columns)
            and list(ea.columns) == list(p_ea.columns)
            and list(ru.columns) == list(p_ru.columns)
            and list(val_cols) == list(p_vs.columns)
        )
        try:
            pd.testing.assert_frame_equal(p_notes.reset_index(drop=True), notes.reset_index(drop=True), check_dtype=False, check_exact=True)
            pd.testing.assert_frame_equal(p_et.reset_index(drop=True), et.iloc[: len(p_et)].reset_index(drop=True), check_dtype=False, check_exact=True)
            pd.testing.assert_frame_equal(p_ru.reset_index(drop=True), ru.iloc[: len(p_ru)].reset_index(drop=True), check_dtype=False, check_exact=True)
            ea_subset = ea[ea["estimate_id"].isin(set(p_ea["estimate_id"]))].sort_values(["original_row_id", "estimate_sequence"]).reset_index(drop=True)
            p_ea_sorted = p_ea.sort_values(["original_row_id", "estimate_sequence"]).reset_index(drop=True)
            pd.testing.assert_frame_equal(p_ea_sorted, ea_subset, check_dtype=False, check_exact=True)
            prior_preserved = True
            prior_note = "0 differences"
        except AssertionError as exc:
            prior_preserved = False
            prior_note = str(exc)[:100]

        add_check(
            "VAL-16",
            "Exact schema & prior 50 tracked records preserved",
            "Checks identical 6 sheet names/columns and confirms all 4 notes, 55 v1 ETA/Rider rows, and 205 v1 audit rows are untouched.",
            "Exact schema; 0 diffs vs v1 existing records",
            f"sheets_ok={sheets_ok}, schemas_ok={schemas_ok}, prior_match={prior_preserved} ({prior_note})",
            sheets_ok and schemas_ok and prior_preserved,
        )

    return pd.DataFrame(checks, columns=val_cols)


def validate_compact_workbook(full_task2_path: Path, compact_path: Path) -> list:
    """Re-reads both saved Excel files fresh from disk and verifies the 14-col compact file."""
    et_full = pd.read_excel(full_task2_path, sheet_name="ETA_Tracking")
    xls_cmp = pd.ExcelFile(compact_path)
    cmp_df = pd.read_excel(compact_path, sheet_name=COMPACT_SHEET_NAME)

    expected_df = build_compact_dataframe(et_full)

    try:
        pd.testing.assert_frame_equal(expected_df, cmp_df, check_dtype=False, check_exact=True)
        exact_match = True
    except AssertionError:
        exact_match = False

    init_calc_ok = bool(
        (
            pd.to_datetime(cmp_df["initial_estimate_time"])
            + pd.to_timedelta(cmp_df["initial_estimated_duration"], unit="m")
            == pd.to_datetime(cmp_df["initial_projected_arrival"])
        ).all()
    )
    rev_calc_ok = bool(
        (
            pd.to_datetime(cmp_df["revised_estimate_time"])
            + pd.to_timedelta(cmp_df["revised_estimated_duration"], unit="m")
            == pd.to_datetime(cmp_df["revised_projected_arrival"])
        ).all()
    )
    chrono_ok = bool(
        (
            (pd.to_datetime(cmp_df["initial_estimate_time"]) < pd.to_datetime(cmp_df["information_received_time"]))
            & (pd.to_datetime(cmp_df["information_received_time"]) <= pd.to_datetime(cmp_df["revised_estimate_time"]))
        ).all()
    )

    results = [
        ("CMP-01", "Single sheet & exact 14 column names/order",
         xls_cmp.sheet_names == [COMPACT_SHEET_NAME] and list(cmp_df.columns) == COMPACT_COLUMNS,
         f"sheets={xls_cmp.sheet_names}, cols={len(cmp_df.columns)}"),
        ("CMP-02", "Row count, unique deliveries & 0 nulls",
         len(cmp_df) == len(et_full) and cmp_df["delivery_id"].nunique() == TOTAL_TRACKED_TARGET and int(cmp_df.isna().sum().sum()) == 0,
         f"rows={len(cmp_df)}, unique_deliveries={cmp_df['delivery_id'].nunique()}, nulls={int(cmp_df.isna().sum().sum())}"),
        ("CMP-03", "No duplicate rider_update_id or revised_estimate_id",
         cmp_df["rider_update_id"].nunique() == len(cmp_df) and cmp_df["revised_estimate_id"].nunique() == len(cmp_df),
         f"unique_RID={cmp_df['rider_update_id'].nunique()}/{len(cmp_df)}, unique_rev_ETA={cmp_df['revised_estimate_id'].nunique()}/{len(cmp_df)}"),
        ("CMP-04", "Exact cell-for-cell match with full ETA_Tracking sheet",
         exact_match,
         f"exact_match={exact_match}"),
        ("CMP-05", "Projected arrival formulas & chronology intact",
         init_calc_ok and rev_calc_ok and chrono_ok,
         f"init_calc={init_calc_ok}, rev_calc={rev_calc_ok}, chrono={chrono_ok}"),
    ]

    wb_chk = openpyxl.load_workbook(compact_path, data_only=True)
    err_tokens = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!"}
    err_count = 0
    for ws in wb_chk.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.strip() in err_tokens:
                    err_count += 1
    wb_chk.close()
    results.append((
        "CMP-06",
        "Zero Excel error tokens",
        err_count == 0,
        f"error_tokens={err_count}",
    ))

    return results


# =============================================================================
# 4. VISUAL SUMMARY CHART
# =============================================================================
def create_overview_chart(od_df: pd.DataFrame, et_df: pd.DataFrame, ru_df: pd.DataFrame, chart_path: Path) -> None:
    """Creates a clean 3-panel summary chart for all ETA-tracked deliveries."""
    fig, axes = plt.subplots(1, 3, figsize=(16.5, 5.4), dpi=140)
    fig.patch.set_facecolor("white")

    tracked_ids = set(et_df["delivery_id"])
    n_tracked = len(tracked_ids)
    n_untracked = len(od_df) - n_tracked
    status_order = ["Unfinished", "Completed", "Cancelled"]
    tracked_counts = [
        int(((od_df["delivery_status"] == s) & od_df["delivery_id"].isin(tracked_ids)).sum())
        for s in status_order
    ]
    untracked_counts = [
        int(((od_df["delivery_status"] == s) & ~od_df["delivery_id"].isin(tracked_ids)).sum())
        for s in status_order
    ]
    totals = [t + u for t, u in zip(tracked_counts, untracked_counts)]
    x = np.arange(len(status_order))
    axes[0].bar(x, tracked_counts, color="#1B365D", label=f"ETA-tracked (n = {n_tracked})")
    axes[0].bar(x, untracked_counts, bottom=tracked_counts, color="#CFD8E3", label=f"Not updated (n = {n_untracked})")
    axes[0].set_xticks(x)
    axes[0].set_xticklabels(status_order, fontsize=10)
    axes[0].set_ylabel("Number of Deliveries", fontsize=10)
    axes[0].set_title(f"Deliveries by Status (n = {len(od_df)})", fontsize=11, fontweight="bold")
    axes[0].set_ylim(0, max(totals) + 20)
    axes[0].legend(loc="upper right", fontsize=8.5, frameon=False)
    for i, (tr, un) in enumerate(zip(tracked_counts, untracked_counts)):
        if tr > 0:
            axes[0].text(i, tr / 2, str(tr), ha="center", va="center", color="white", fontweight="bold", fontsize=9.5)
        if un > 0:
            axes[0].text(i, tr + un / 2, str(un), ha="center", va="center", color="#1A1A1A", fontsize=9.5)
    axes[0].grid(axis="y", alpha=0.25)
    axes[0].spines[["top", "right"]].set_visible(False)

    ev_counts = ru_df["reported_event"].value_counts().sort_values(ascending=True)
    axes[1].barh(ev_counts.index, ev_counts.values, color="#2E75B6")
    axes[1].set_xlabel("Number of Simulated Updates", fontsize=10)
    axes[1].set_title(f"Trigger Events (n = {len(ru_df)} Updates)", fontsize=11, fontweight="bold")
    for idx, val in enumerate(ev_counts.values):
        axes[1].text(val + 0.5, idx, str(val), va="center", fontsize=9, color="#1B365D", fontweight="bold")
    axes[1].set_xlim(0, ev_counts.max() + 6)
    axes[1].grid(axis="x", alpha=0.25)
    axes[1].spines[["top", "right"]].set_visible(False)

    shift_min = (
        pd.to_datetime(et_df["revised_projected_arrival_time"])
        - pd.to_datetime(et_df["initial_projected_arrival_time"])
    ).dt.total_seconds() / 60.0
    hist_counts, _, _ = axes[2].hist(shift_min, bins=16, color="#4A90A4", edgecolor="white")
    axes[2].axvline(0, color="#C0392B", linestyle="--", linewidth=1.3, label="No shift (0 min)")
    axes[2].axvline(shift_min.mean(), color="#1B365D", linestyle=":", linewidth=1.4, label=f"Mean ({shift_min.mean():+.1f} min)")
    axes[2].set_xlabel("Arrival Shift vs Initial ETA (minutes)", fontsize=10)
    axes[2].set_ylabel("Number of Revisions", fontsize=10)
    axes[2].set_title(f"ETA Shift Distribution (n = {len(et_df)} Revisions)", fontsize=11, fontweight="bold")
    axes[2].set_ylim(0, max(24, int(hist_counts.max()) + 4))
    axes[2].legend(loc="upper right", fontsize=8.5, frameon=False)
    axes[2].grid(axis="y", alpha=0.25)
    axes[2].spines[["top", "right"]].set_visible(False)

    fig.suptitle(
        f"RouteSense – Task 2 ETA Update Tracking ({n_tracked} Tracked Deliveries, {len(ru_df)} Simulated Updates)",
        fontsize=13,
        fontweight="bold",
        y=1.01,
    )
    plt.tight_layout()
    plt.savefig(chart_path, bbox_inches="tight", dpi=140)
    plt.close(fig)


# =============================================================================
# 5. MAIN EXECUTION PIPELINE
# =============================================================================
def main() -> None:
    (
        task1_path,
        prior_v1_path,
        existing_v2_path,
        mode,
        output_v2_path,
        compact_output_path,
        chart_path,
    ) = resolve_paths()

    t1_hash_before = sha256_file(task1_path)
    print(f"Detected mode: {mode}")
    print(f"Task 1 input:  {task1_path}")

    if mode == "v1_to_v2":
        assert prior_v1_path is not None
        print(f"Task 2 v1 in:  {prior_v1_path}")

        rng = random.Random(SEED)
        np.random.seed(SEED)
        prior_hash_before = sha256_file(prior_v1_path)

        original_deliveries_df = pd.read_excel(prior_v1_path, sheet_name="Original_Deliveries")
        original_notes_df = pd.read_excel(prior_v1_path, sheet_name="Original_Notes")
        existing_et_df = pd.read_excel(prior_v1_path, sheet_name="ETA_Tracking")
        existing_ea_df = pd.read_excel(prior_v1_path, sheet_name="Estimate_ID_Audit")
        existing_ru_df = pd.read_excel(prior_v1_path, sheet_name="Rider_Updates")
        existing_vs_df = pd.read_excel(prior_v1_path, sheet_name="Validation_Summary")

        et_cols = list(existing_et_df.columns)
        ea_cols = list(existing_ea_df.columns)
        ru_cols = list(existing_ru_df.columns)
        vs_cols = list(existing_vs_df.columns)

        already_tracked_ids = set(existing_et_df["delivery_id"])
        max_existing_rid = max(int(str(x).split("-")[1]) for x in existing_ru_df["rider_update_id"])
        print(
            f"Loaded v1 Task 2: {len(already_tracked_ids)} unique tracked deliveries, "
            f"{len(existing_et_df)} ETA_Tracking rows, max RID-{max_existing_rid:03d}"
        )

        new_tracked_df = select_additional_deliveries(
            original_deliveries_df, already_tracked_ids, ADDITIONAL_DELIVERIES_TARGET, SEED
        )
        print(f"Selected {len(new_tracked_df)} additional Completed deliveries for simulated mid-trip updates.")

        new_et_rows = []
        new_ea_rows = []
        new_ru_rows = []
        rid_counter = max_existing_rid + 1

        for _, row in new_tracked_df.iterrows():
            del_id = row["delivery_id"]
            orig_row_id = row["original_row_id"]
            pickup_dt = pd.Timestamp(row["pickup_datetime"])
            init_dur = int(row["first_estimated_duration_minutes"])
            init_arr = pd.Timestamp(row["first_estimated_arrival_datetime"])
            init_traffic = row["traffic_at_pickup"]
            init_weather = row["weather_at_pickup"]
            actual_dt = pd.Timestamp(row["actual_delivery_datetime"])

            latest_allowed_rev = actual_dt - timedelta(minutes=5)
            max_window = int((latest_allowed_rev - pickup_dt).total_seconds() // 60)
            low_off = max(3, min(int(init_dur * 0.25), max_window - 2))
            high_off = max(low_off, min(int(init_dur * 0.55), max_window - 2))

            send_offset = rng.randint(low_off, high_off)
            transmit_lag = rng.choice([0, 1])
            process_lag = rng.choice([1, 2])

            update_ts = pickup_dt + timedelta(minutes=send_offset)
            info_recv = update_ts + timedelta(minutes=transmit_lag)
            rev_issue = info_recv + timedelta(minutes=process_lag)

            if rev_issue >= actual_dt:
                process_lag = 0
                transmit_lag = 0
                rev_issue = info_recv = update_ts

            elapsed = int((rev_issue - pickup_dt).total_seconds() // 60)
            base_rem = max(3, init_dur - elapsed)

            event, new_traffic, new_weather, extra_min = choose_first_event(
                rng, init_traffic, init_weather, base_rem
            )
            rev_dur = compute_revised_duration(
                base_rem, init_traffic, init_weather, new_traffic, new_weather, extra_min
            )
            rev_arr = rev_issue + timedelta(minutes=rev_dur)

            rid = f"RID-{rid_counter:03d}"
            rid_counter += 1
            est_id_1 = f"{del_id}-ETA-1"
            est_id_2 = f"{del_id}-ETA-2"

            new_ru_rows.append({
                "rider_update_id": rid,
                "delivery_id": del_id,
                "original_row_id": orig_row_id,
                "update_timestamp": update_ts,
                "information_received_time": info_recv,
                "rider_message": rng.choice(RIDER_MESSAGES[event]),
                "reported_event": event,
                "traffic_condition": new_traffic,
                "weather_condition": new_weather,
                "update_source": "Simulated Rider Update",
            })
            new_ea_rows.append({
                "estimate_id": est_id_2,
                "delivery_id": del_id,
                "original_row_id": orig_row_id,
                "estimate_sequence": 2,
                "timestamp_issued": rev_issue,
                "information_received_time": info_recv,
                "estimated_duration_value": rev_dur,
                "duration_unit": "minutes",
                "projected_arrival_time": rev_arr,
                "trigger_event": event,
                "update_source": "Simulated Rider Update",
            })
            new_et_rows.append({
                "delivery_id": del_id,
                "original_row_id": orig_row_id,
                "initial_estimate_id": est_id_1,
                "revised_estimate_id": est_id_2,
                "initial_estimated_duration_value": init_dur,
                "initial_duration_unit": "minutes",
                "revised_estimated_duration_value": rev_dur,
                "revised_duration_unit": "minutes",
                "initial_estimate_issued_time": pickup_dt,
                "revised_estimate_issued_time": rev_issue,
                "information_received_time": info_recv,
                "initial_projected_arrival_time": init_arr,
                "revised_projected_arrival_time": rev_arr,
                "trigger_event": event,
                "rider_update_id": rid,
                "update_source": "Simulated Rider Update",
            })

        eta_tracking_df = pd.concat(
            [existing_et_df, pd.DataFrame(new_et_rows, columns=et_cols)],
            ignore_index=True,
        )[et_cols]
        rider_updates_df = pd.concat(
            [existing_ru_df, pd.DataFrame(new_ru_rows, columns=ru_cols)],
            ignore_index=True,
        )[ru_cols]
        estimate_audit_df = (
            pd.concat(
                [existing_ea_df, pd.DataFrame(new_ea_rows, columns=ea_cols)],
                ignore_index=True,
            )[ea_cols]
            .sort_values(["original_row_id", "estimate_sequence"])
            .reset_index(drop=True)
        )

        placeholder_val = pd.DataFrame(columns=vs_cols)
        with pd.ExcelWriter(output_v2_path, engine="openpyxl") as writer:
            original_deliveries_df.to_excel(writer, sheet_name="Original_Deliveries", index=False)
            original_notes_df.to_excel(writer, sheet_name="Original_Notes", index=False)
            eta_tracking_df.to_excel(writer, sheet_name="ETA_Tracking", index=False)
            estimate_audit_df.to_excel(writer, sheet_name="Estimate_ID_Audit", index=False)
            rider_updates_df.to_excel(writer, sheet_name="Rider_Updates", index=False)
            placeholder_val.to_excel(writer, sheet_name="Validation_Summary", index=False)

        validation_df = run_independent_validation(
            task1_path, prior_v1_path, output_v2_path, t1_hash_before, prior_hash_before, vs_cols
        )

        with pd.ExcelWriter(output_v2_path, engine="openpyxl") as writer:
            original_deliveries_df.to_excel(writer, sheet_name="Original_Deliveries", index=False)
            original_notes_df.to_excel(writer, sheet_name="Original_Notes", index=False)
            eta_tracking_df.to_excel(writer, sheet_name="ETA_Tracking", index=False)
            estimate_audit_df.to_excel(writer, sheet_name="Estimate_ID_Audit", index=False)
            rider_updates_df.to_excel(writer, sheet_name="Rider_Updates", index=False)
            validation_df.to_excel(writer, sheet_name="Validation_Summary", index=False)

        format_excel_workbook(output_v2_path)
        v2_hash_before = None

    else:
        # Mode B: use existing RouteSense_Task2_Complete-v2.xlsx read-only (no v1 needed!)
        assert existing_v2_path is not None
        print(f"Task 2 v2 in:  {existing_v2_path} (read-only; v1 not needed)")
        verify_v2_workbook_structure(existing_v2_path)

        prior_hash_before = None
        v2_hash_before = sha256_file(existing_v2_path)

        original_deliveries_df = pd.read_excel(existing_v2_path, sheet_name="Original_Deliveries")
        eta_tracking_df = pd.read_excel(existing_v2_path, sheet_name="ETA_Tracking")
        rider_updates_df = pd.read_excel(existing_v2_path, sheet_name="Rider_Updates")

        validation_df = run_independent_validation(
            task1_path,
            None,
            existing_v2_path,
            t1_hash_before,
            None,
            DEFAULT_VAL_COLS,
            v2_readonly_hash_before=v2_hash_before,
        )

    # Build, save, format, and independently validate the standalone 14-column compact workbook
    compact_df = build_compact_dataframe(eta_tracking_df)
    with pd.ExcelWriter(compact_output_path, engine="openpyxl") as writer:
        compact_df.to_excel(writer, sheet_name=COMPACT_SHEET_NAME, index=False)
    format_excel_workbook(compact_output_path)

    compact_checks = validate_compact_workbook(output_v2_path, compact_output_path)

    # Generate visual overview chart PNG
    create_overview_chart(original_deliveries_df, eta_tracking_df, rider_updates_df, chart_path)

    # Print validation reports
    print("\n" + "=" * 72)
    print(f"FULL WORKBOOK VALIDATION REPORT ({output_v2_path.name})")
    print("=" * 72)
    for _, r in validation_df.iterrows():
        print(f"[{r['status']}] {r['validation_id']} - {r['validation_check']}: {r['actual_result']}")
    if mode == "v2_to_compact":
        print("[SKIP] VAL-16 - v1 comparison skipped (RouteSense_Task2_Complete.xlsx not supplied)")
    full_passed = int((validation_df["status"] == "PASS").sum())
    print("-" * 72)
    print(f"FULL WORKBOOK PASSED: {full_passed}/{len(validation_df)}")

    print("\n" + "=" * 72)
    print("COMPACT 14-COL WORKBOOK VALIDATION REPORT")
    print("=" * 72)
    for cid, cname, ok, detail in compact_checks:
        print(f"[{'PASS' if ok else 'FAIL'}] {cid} - {cname}: {detail}")
    cmp_passed = sum(1 for _, _, ok, _ in compact_checks if ok)
    print("-" * 72)
    print(f"COMPACT WORKBOOK PASSED: {cmp_passed}/{len(compact_checks)}")

    if mode == "v1_to_v2":
        print(f"\nSaved full workbook:    {output_v2_path}")
    else:
        print(f"\nKept v2 workbook untouched (read-only): {output_v2_path}")
        print(f"Task 2 v2 SHA-256 unchanged: {sha256_file(output_v2_path) == v2_hash_before}")
    print(f"Saved compact workbook: {compact_output_path}")
    print(f"Saved summary chart:    {chart_path}")
    print(f"Task 1 SHA-256 unchanged:    {sha256_file(task1_path) == t1_hash_before}")
    if prior_v1_path is not None and prior_hash_before is not None:
        print(f"Task 2 v1 SHA-256 unchanged: {sha256_file(prior_v1_path) == prior_hash_before}")


if __name__ == "__main__":
    main()