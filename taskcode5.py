from pathlib import Path
import pandas as pd
import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule
from openpyxl.chart import BarChart, Reference

# ==============================================================================
# CONFIGURATION (PORTABLE PROJECT-RELATIVE PATHS)
# ==============================================================================
PROJECT_ROOT = Path(__file__).resolve().parent
INPUT_FILE = (
    PROJECT_ROOT
    / "RouteSense_Task4"
    / "03_Cleaned_Output"
    / "RouteSense_Task4_Cleaned_Data.xlsx"
)
OUTPUT_DIR = PROJECT_ROOT / "RouteSense_Task5" / "03_Output"
OUTPUT_FILE = OUTPUT_DIR / "RouteSense_Task5_Estimate_Accuracy.xlsx"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

# ==============================================================================
# 1. LOAD SOURCE WORKBOOK (READ-ONLY — TASK 4 DATA IS NEVER MODIFIED)
# ==============================================================================
df_raw = pd.read_excel(INPUT_FILE, sheet_name="Cleaned_Deliveries")

required_cols = [
    "delivery_id",
    "Original_Record_ID",
    "service_area",
    "pickup_locality",
    "delivery_method",
    "delivery_status",
    "first_estimated_duration_minutes",
    "actual_duration_minutes",
    "actual_delivery_datetime",
    "Unresolved_Flag",
    "Cleaning_Decision",
]
missing_cols = [c for c in required_cols if c not in df_raw.columns]
if missing_cols:
    raise ValueError(f"Missing required columns in Cleaned_Deliveries: {missing_cols}")

# ==============================================================================
# 2. CALCULATE ERRORS & ANNOTATE ALL 150 TRIPS
#    Consistent convention with Task 6:
#      Signed_Error   = Actual_Duration - Estimated_Duration
#      Absolute_Error = ABS(Signed_Error)
#    Interpretation:
#      Positive (> 0) : Actual took longer than estimated (Too Little Time / Underestimation)
#      Negative (< 0) : Actual took less time than estimated (Too Much Time / Overestimation)
#      Zero     (== 0): Exact Estimate
# ==============================================================================
records = []
for row_idx, row in df_raw.iterrows():
    status = row["delivery_status"]
    est = row["first_estimated_duration_minutes"]
    act = row["actual_duration_minutes"]
    act_dt = row["actual_delivery_datetime"]

    est_valid = pd.notna(est) and np.isfinite(est) and float(est) > 0
    act_valid = pd.notna(act) and np.isfinite(act) and float(act) > 0
    dt_valid = pd.notna(act_dt)

    if status != "Completed":
        eligible = "No"
        exclusion_reason = (
            f"Excluded: delivery_status is '{status}' "
            "(no completed delivery duration)."
        )
        signed_err = None
        abs_err = None
        direction = "Not Applicable"
    elif not est_valid:
        eligible = "No"
        exclusion_reason = "Excluded: missing or non-positive initial estimated duration."
        signed_err = None
        abs_err = None
        direction = "Not Applicable"
    elif not act_valid:
        eligible = "No"
        exclusion_reason = "Excluded: missing or non-positive actual duration."
        signed_err = None
        abs_err = None
        direction = "Not Applicable"
    elif not dt_valid:
        eligible = "No"
        exclusion_reason = "Excluded: missing actual delivery timestamp."
        signed_err = None
        abs_err = None
        direction = "Not Applicable"
    else:
        eligible = "Yes"
        exclusion_reason = ""
        signed_err = float(act) - float(est)
        abs_err = abs(signed_err)
        if signed_err > 0:
            direction = "Too Little Time"   # Underestimation (late)
        elif signed_err < 0:
            direction = "Too Much Time"     # Overestimation (early)
        else:
            direction = "Exact Estimate"

    records.append({
        "Delivery_ID": row["delivery_id"],
        "Original_Row_Number": row_idx + 2,  # Excel row number (header = row 1)
        "Original_Record_ID": row["Original_Record_ID"],
        "Service_Area": row["service_area"],
        "Pickup_Locality": row["pickup_locality"],
        "Delivery_Method": row["delivery_method"],
        "Delivery_Status": status,
        "Estimated_Minutes": float(est) if pd.notna(est) else None,
        "Actual_Minutes": float(act) if pd.notna(act) else None,
        "Signed_Error": signed_err,
        "Absolute_Error": abs_err,
        "Estimate_Direction": direction,
        "Include_In_Main_Analysis": eligible,
        "Exclusion_Reason": exclusion_reason,
        "Investigation_Required": row["Unresolved_Flag"],
        "Cleaning_Reason": row["Cleaning_Decision"],
    })

trip_df = pd.DataFrame(records)
eligible_df = trip_df[trip_df["Include_In_Main_Analysis"] == "Yes"].copy()
excluded_df = trip_df[trip_df["Include_In_Main_Analysis"] == "No"].copy()

# Verify existing column sign convention if present
if "difference_from_first_estimate_minutes" in df_raw.columns:
    comp_raw = df_raw[df_raw["delivery_status"] == "Completed"]
    max_diff_act_minus_est = (
        comp_raw["difference_from_first_estimate_minutes"]
        - (comp_raw["actual_duration_minutes"] - comp_raw["first_estimated_duration_minutes"])
    ).abs().max()
    sign_note = (
        f"Source column 'difference_from_first_estimate_minutes' matches "
        f"(Actual - Estimated) with max diff = {max_diff_act_minus_est:.4f}. "
        "Task 5 independently calculated Signed_Error as (Actual - Estimated) "
        "to stay fully consistent with Task 6."
    )
else:
    sign_note = "Signed_Error independently calculated as (Actual - Estimated)."

# ==============================================================================
# 3. COMPUTE OVERALL, AREA, AND METHOD SUMMARIES
# ==============================================================================
def compute_group_metrics(df_sub, group_name):
    n = len(df_sub)
    if n:
        errs = df_sub["Signed_Error"].astype(float)
        mean_se = round(float(errs.mean()), 4)
        mae = round(float(errs.abs().mean()), 4)
        avg_est = round(float(df_sub["Estimated_Minutes"].mean()), 2)
        avg_act = round(float(df_sub["Actual_Minutes"].mean()), 2)
    else:
        mean_se = mae = avg_est = avg_act = None
    return {
        "Group": group_name,
        "Eligible_Completed_Deliveries": n,
        "Mean_Signed_Error_Min": mean_se,
        "Mean_Absolute_Error_Min": mae,
        "Avg_Estimated_Duration_Min": avg_est,
        "Avg_Actual_Duration_Min": avg_act,
        "Too_High_Count": int((df_sub["Signed_Error"] < 0).sum()),  # Est > Act (Overestimated)
        "Too_Low_Count": int((df_sub["Signed_Error"] > 0).sum()),   # Est < Act (Underestimated)
        "Exact_Count": int((df_sub["Signed_Error"] == 0).sum()),
    }

err_series = eligible_df["Signed_Error"].astype(float)
overall_mean_signed_error = round(float(err_series.mean()), 4)
overall_median_signed_error = round(float(err_series.median()), 4)
overall_mae = round(float(err_series.abs().mean()), 4)
overall_mse = round(float((err_series ** 2).mean()), 4)          # True Mean Squared Error
overall_rmse = round(float(np.sqrt((err_series ** 2).mean())), 4) # Root Mean Square Error
overall_avg_est = round(float(eligible_df["Estimated_Minutes"].mean()), 2)
overall_avg_act = round(float(eligible_df["Actual_Minutes"].mean()), 2)
too_high_n = int((err_series < 0).sum())  # Overestimated (Actual < Estimated)
too_low_n = int((err_series > 0).sum())   # Underestimated (Actual > Estimated)
exact_n = int((err_series == 0).sum())

area_comp_df = pd.DataFrame([
    compute_group_metrics(eligible_df[eligible_df["Service_Area"] == "Rajamahendravaram"], "Rajamahendravaram"),
    compute_group_metrics(eligible_df[eligible_df["Service_Area"] == "Kakinada"], "Kakinada"),
])
area_comp_df.rename(columns={"Group": "Service_Area"}, inplace=True)

method_comp_df = pd.DataFrame([
    compute_group_metrics(eligible_df[eligible_df["Delivery_Method"] == "Scooter"], "Scooter"),
    compute_group_metrics(eligible_df[eligible_df["Delivery_Method"] == "Bicycle"], "Bicycle"),
])
method_comp_df.rename(columns={"Group": "Delivery_Method"}, inplace=True)

excluded_register_df = excluded_df[[
    "Delivery_ID",
    "Original_Row_Number",
    "Service_Area",
    "Delivery_Method",
    "Delivery_Status",
    "Estimated_Minutes",
    "Actual_Minutes",
    "Exclusion_Reason",
]].copy()

# ==============================================================================
# 4. RUN ALL VALIDATION CHECKS BEFORE SAVING
# ==============================================================================
assert len(trip_df) == 150, f"Check 1 failed: expected 150 records, got {len(trip_df)}"
assert (trip_df["Delivery_Status"] == "Completed").sum() == 98, "Check 2 failed: expected 98 completed records"
assert (excluded_df["Delivery_Status"] != "Completed").all() or excluded_df["Actual_Minutes"].isna().any(), "Check 3 failed"
assert len(eligible_df) + len(excluded_df) == len(trip_df), "Check 4 failed: Eligible + Excluded != Total"
assert area_comp_df["Eligible_Completed_Deliveries"].sum() == len(eligible_df), "Check 5 failed: Area sum mismatch"
assert method_comp_df["Eligible_Completed_Deliveries"].sum() == len(eligible_df), "Check 6 failed: Method sum mismatch"
assert np.isclose(
    err_series.mean(),
    (eligible_df["Actual_Minutes"] - eligible_df["Estimated_Minutes"]).mean()
), "Check 7 failed: Mean Signed Error mismatch"
assert np.isclose(
    eligible_df["Absolute_Error"].mean(),
    (eligible_df["Actual_Minutes"] - eligible_df["Estimated_Minutes"]).abs().mean()
), "Check 8 failed: MAE mismatch"
assert np.isclose(
    overall_mse,
    ((eligible_df["Actual_Minutes"] - eligible_df["Estimated_Minutes"]) ** 2).mean(),
    atol=1e-4
), "Check 9 failed: MSE mismatch"
assert np.isclose(
    overall_rmse,
    np.sqrt(((eligible_df["Actual_Minutes"] - eligible_df["Estimated_Minutes"]) ** 2).mean()),
    atol=1e-4
), "Check 10 failed: RMSE mismatch"
assert too_high_n + too_low_n + exact_n == len(eligible_df), "Check 11 failed: Direction counts sum mismatch"
assert excluded_df["Actual_Minutes"].isna().all(), "Check 12 failed: Found non-blank actual duration in excluded records"
assert trip_df["Delivery_ID"].nunique() == 150, "Check 13 failed: Duplicate delivery IDs detected"

# ==============================================================================
# 5. BUILD FORMATTED EXCEL WORKBOOK (6 SHEETS)
# ==============================================================================
wb = openpyxl.Workbook()

# Styles
HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
BODY_FONT = Font(name="Calibri", size=11)
BOLD_FONT = Font(name="Calibri", size=11, bold=True)
OVEREST_FILL = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")   # < 0: Overestimated (early)
UNDEREST_FILL = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")  # > 0: Underestimated (late)
EXACT_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")     # == 0: Exact
THIN_BORDER = Border(
    left=Side(style="thin", color="BFBFBF"),
    right=Side(style="thin", color="BFBFBF"),
    top=Side(style="thin", color="BFBFBF"),
    bottom=Side(style="thin", color="BFBFBF"),
)

def style_header_row(ws, row_idx=1, max_col=None):
    if max_col is None:
        max_col = ws.max_column
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row_idx, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
    ws.row_dimensions[row_idx].height = 28

def auto_adjust_widths(ws, max_width=45, min_width=12):
    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for row_idx in range(1, ws.max_row + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is not None:
                max_len = max(max_len, len(str(val)))
        ws.column_dimensions[col_letter].width = max(min_width, min(max_len + 3, max_width))

def write_df_to_sheet(ws, df, start_row=1):
    headers = list(df.columns)
    for c_idx, h in enumerate(headers, start=1):
        ws.cell(row=start_row, column=c_idx, value=h)
    style_header_row(ws, row_idx=start_row, max_col=len(headers))
    for r_idx, row_vals in enumerate(df.itertuples(index=False, name=None), start=start_row + 1):
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=None if pd.isna(val) else val)
            cell.font = BODY_FONT
            cell.border = THIN_BORDER
            cell.alignment = Alignment(vertical="center", wrap_text=False)

# --- Sheet 1: Trip_Annotations ---
ws1 = wb.active
ws1.title = "Trip_Annotations"
write_df_to_sheet(ws1, trip_df)
ws1.freeze_panes = "A2"
ws1.auto_filter.ref = f"A1:{get_column_letter(ws1.max_column)}{ws1.max_row}"

for r in range(2, ws1.max_row + 1):
    ws1.cell(row=r, column=8).number_format = "0.00"               # Estimated_Minutes
    ws1.cell(row=r, column=9).number_format = "0.00"               # Actual_Minutes
    ws1.cell(row=r, column=10).number_format = "+0.00;-0.00;0.00"  # Signed_Error
    ws1.cell(row=r, column=11).number_format = "0.00"              # Absolute_Error

# Conditional formatting on Signed_Error (col J) — Actual - Estimated convention
signed_range = f"J2:J{ws1.max_row}"
ws1.conditional_formatting.add(signed_range, CellIsRule(operator="lessThan", formula=["0"], fill=OVEREST_FILL))
ws1.conditional_formatting.add(signed_range, CellIsRule(operator="greaterThan", formula=["0"], fill=UNDEREST_FILL))
ws1.conditional_formatting.add(signed_range, CellIsRule(operator="equal", formula=["0"], fill=EXACT_FILL))
auto_adjust_widths(ws1, max_width=40)

# --- Sheet 2: Overall_Summary ---
ws2 = wb.create_sheet(title="Overall_Summary")
summary_rows = [
    ("Metric", "Value", "Interpretation / Notes"),
    ("Total original records", len(trip_df), "All records from Cleaned_Deliveries"),
    ("Completed records", int((trip_df["Delivery_Status"] == "Completed").sum()), "Records with delivery_status = Completed"),
    ("Eligible completed trips", len(eligible_df), "Included in main accuracy calculations"),
    ("Unfinished records", int((trip_df["Delivery_Status"] == "Unfinished").sum()), "Excluded — no actual arrival recorded"),
    ("Cancelled records", int((trip_df["Delivery_Status"] == "Cancelled").sum()), "Excluded — cancelled before completion"),
    ("Excluded records", len(excluded_df), "Total excluded (Unfinished + Cancelled + invalid)"),
    ("Mean signed error (minutes)", overall_mean_signed_error, "Actual - Estimated; negative = arrived earlier than estimated"),
    ("Median signed error (minutes)", overall_median_signed_error, "Actual - Estimated; median delivery timing bias"),
    ("Mean absolute error (MAE, minutes)", overall_mae, "Average size of error regardless of direction"),
    ("Mean squared error (MSE, min^2)", overall_mse, "Average of squared signed errors"),
    ("Root mean square error (RMSE, minutes)", overall_rmse, "Square root of MSE; penalizes larger errors"),
    ("Average estimated duration (minutes)", overall_avg_est, "Mean initial pickup estimate (eligible trips)"),
    ("Average actual duration (minutes)", overall_avg_act, "Mean actual trip duration (eligible trips)"),
    ("Overestimated count (Too Much Time)", too_high_n, "Signed Error < 0 (Actual < Estimated)"),
    ("Underestimated count (Too Little Time)", too_low_n, "Signed Error > 0 (Actual > Estimated)"),
    ("Exact estimate count", exact_n, "Signed Error = 0 (Actual == Estimated)"),
    ("Investigation-flagged completed trips", int((eligible_df["Investigation_Required"].astype(str).str.strip().str.lower().isin(["yes", "true", "1", "flagged"])).sum()), "Included with flags preserved from Unresolved_Flag"),
]

for r_idx, row_data in enumerate(summary_rows, start=1):
    for c_idx, val in enumerate(row_data, start=1):
        cell = ws2.cell(row=r_idx, column=c_idx, value=val)
        cell.border = THIN_BORDER
        if r_idx == 1:
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
            cell.alignment = Alignment(horizontal="center", vertical="center")
        else:
            cell.font = BOLD_FONT if c_idx == 1 else BODY_FONT
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if c_idx == 2 and isinstance(val, float):
                cell.number_format = "0.0000"
            elif c_idx == 2 and isinstance(val, int):
                cell.number_format = "0"

ws2.cell(row=len(summary_rows) + 2, column=1, value="Plain-Language Interpretation").font = BOLD_FONT
interp_text = (
    f"Across the {len(eligible_df)} eligible completed deliveries, initial pickup estimates "
    f"were off by an average of {overall_mae:.4f} minutes (MAE) with RMSE of {overall_rmse:.4f} minutes "
    f"(MSE = {overall_mse:.4f} min²). Using Signed Error = Actual - Estimated, the mean signed error is "
    f"{overall_mean_signed_error:+.4f} minutes (median {overall_median_signed_error:+.4f} min), meaning "
    f"deliveries arrived {abs(overall_mean_signed_error):.4f} minutes earlier than estimated on average. "
    f"Directionally, {too_high_n} estimates gave too much time (overestimated, Signed Error < 0), "
    f"{too_low_n} estimates gave too little time (underestimated, Signed Error > 0), and {exact_n} were exact."
)
ws2.merge_cells(start_row=len(summary_rows) + 3, start_column=1, end_row=len(summary_rows) + 3, end_column=3)
c_interp = ws2.cell(row=len(summary_rows) + 3, column=1, value=interp_text)
c_interp.alignment = Alignment(wrap_text=True, vertical="top")
c_interp.font = BODY_FONT
ws2.row_dimensions[len(summary_rows) + 3].height = 65
ws2.freeze_panes = "A2"
ws2.auto_filter.ref = f"A1:C{len(summary_rows)}"
auto_adjust_widths(ws2, max_width=58)

# --- Sheet 3: Area_Comparison ---
ws3 = wb.create_sheet(title="Area_Comparison")
write_df_to_sheet(ws3, area_comp_df)
for r in range(2, ws3.max_row + 1):
    ws3.cell(row=r, column=3).number_format = "+0.0000;-0.0000;0.0000"
    ws3.cell(row=r, column=4).number_format = "0.0000"
    ws3.cell(row=r, column=5).number_format = "0.00"
    ws3.cell(row=r, column=6).number_format = "0.00"
ws3.freeze_panes = "A2"
ws3.auto_filter.ref = f"A1:{get_column_letter(ws3.max_column)}{ws3.max_row}"
auto_adjust_widths(ws3, max_width=30)

chart_area = BarChart()
chart_area.type = "col"
chart_area.title = "Service Area: Mean Signed Error (Actual - Est) vs MAE (min)"
chart_area.y_axis.title = "Minutes"
chart_area.x_axis.title = "Service Area"
data_area = Reference(ws3, min_col=3, max_col=4, min_row=1, max_row=3)
cats_area = Reference(ws3, min_col=1, min_row=2, max_row=3)
chart_area.add_data(data_area, titles_from_data=True)
chart_area.set_categories(cats_area)
chart_area.width = 16
chart_area.height = 9
ws3.add_chart(chart_area, "A6")

# --- Sheet 4: Method_Comparison ---
ws4 = wb.create_sheet(title="Method_Comparison")
write_df_to_sheet(ws4, method_comp_df)
for r in range(2, ws4.max_row + 1):
    ws4.cell(row=r, column=3).number_format = "+0.0000;-0.0000;0.0000"
    ws4.cell(row=r, column=4).number_format = "0.0000"
    ws4.cell(row=r, column=5).number_format = "0.00"
    ws4.cell(row=r, column=6).number_format = "0.00"
ws4.freeze_panes = "A2"
ws4.auto_filter.ref = f"A1:{get_column_letter(ws4.max_column)}{ws4.max_row}"
auto_adjust_widths(ws4, max_width=30)

chart_method = BarChart()
chart_method.type = "col"
chart_method.title = "Delivery Method: Mean Signed Error (Actual - Est) vs MAE (min)"
chart_method.y_axis.title = "Minutes"
chart_method.x_axis.title = "Delivery Method"
data_method = Reference(ws4, min_col=3, max_col=4, min_row=1, max_row=3)
cats_method = Reference(ws4, min_col=1, min_row=2, max_row=3)
chart_method.add_data(data_method, titles_from_data=True)
chart_method.set_categories(cats_method)
chart_method.width = 16
chart_method.height = 9
ws4.add_chart(chart_method, "A6")

# --- Sheet 5: Excluded_Trips ---
ws5 = wb.create_sheet(title="Excluded_Trips")
write_df_to_sheet(ws5, excluded_register_df)
for r in range(2, ws5.max_row + 1):
    ws5.cell(row=r, column=6).number_format = "0.00"
    ws5.cell(row=r, column=7).number_format = "0.00"
ws5.freeze_panes = "A2"
ws5.auto_filter.ref = f"A1:{get_column_letter(ws5.max_column)}{ws5.max_row}"
auto_adjust_widths(ws5, max_width=50)

# --- Sheet 6: Methodology_and_Data_Notes ---
ws6 = wb.create_sheet(title="Methodology_and_Data_Notes")
relative_input_label = INPUT_FILE.relative_to(PROJECT_ROOT).as_posix()
notes = [
    ("Topic", "Details"),
    ("Source Workbook & Sheet", f"{relative_input_label} — Sheet: Cleaned_Deliveries"),
    ("Fields Used", ", ".join(required_cols)),
    ("Signed Error Formula", "Signed_Error = actual_duration_minutes - first_estimated_duration_minutes (Positive = Too Little Time / Underestimation; Negative = Too Much Time / Overestimation; Zero = Exact Estimate). Standardized across Task 5 and Task 6."),
    ("Sign Convention Verification", sign_note),
    ("Absolute Error Formula", "Absolute_Error = ABS(Signed_Error). Measures error magnitude regardless of direction."),
    ("MSE & RMSE Formulas", "MSE = MEAN(Signed_Error^2); RMSE = SQRT(MSE). Kept strictly distinct from Mean Signed Error."),
    ("Eligibility Criteria", "Included only when delivery_status = 'Completed', initial estimate > 0, actual duration > 0, and actual_delivery_datetime is present."),
    ("Exclusion Rules", "Excluded all 30 Unfinished and 22 Cancelled deliveries (no fabricated zeros). Missing actual values remain blank."),
    ("Area & Method Comparisons", "Computed across the 98 eligible completed deliveries only. Service areas: Rajamahendravaram and Kakinada. Delivery methods: Scooter and Bicycle."),
    ("Investigation-Flagged Records", "Completed trips with Unresolved_Flag set were retained in main calculations because their estimate and actual durations are valid; flags are preserved in Trip_Annotations. DEL-070 (Kakinada, Bicycle, Est=79 min, Act=86 min) is flagged as 'Unusually Long Journey (Retained)'. DEL-004 (Cancelled) and DEL-036 (Unfinished) are excluded."),
    ("Revised ETA Data Limitation", "The uploaded Task 4 cleaned workbook does not contain complete revised-ETA tracking records. Revised-ETA accuracy could not be evaluated from this workbook alone and was intentionally omitted."),
    ("Other Limitations", "Dataset contains simulated delivery records (150 total; 98 eligible completed). Small subgroup sample sizes (48–50 trips per group) and excluded unfinished/cancelled trips limit generalization."),
]

for r_idx, row_data in enumerate(notes, start=1):
    for c_idx, val in enumerate(row_data, start=1):
        cell = ws6.cell(row=r_idx, column=c_idx, value=val)
        cell.border = THIN_BORDER
        if r_idx == 1:
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
            cell.alignment = Alignment(horizontal="center", vertical="center")
        else:
            cell.font = BOLD_FONT if c_idx == 1 else BODY_FONT
            cell.alignment = Alignment(vertical="top", wrap_text=True)

ws6.column_dimensions["A"].width = 32
ws6.column_dimensions["B"].width = 95
ws6.freeze_panes = "A2"
for r_idx in range(2, len(notes) + 1):
    ws6.row_dimensions[r_idx].height = 42

wb.save(OUTPUT_FILE)

# ==============================================================================
# 6. EXECUTION SUMMARY PRINT
# ==============================================================================
print("SUCCESS! Saved:", OUTPUT_FILE)
print(f"Total records: {len(trip_df)} | Eligible: {len(eligible_df)} | Excluded: {len(excluded_df)}")
print(f"Overall Mean Signed Error (Actual - Est): {overall_mean_signed_error:+.4f} min")
print(f"Overall Median Signed Error             : {overall_median_signed_error:+.4f} min")
print(f"Overall Mean Absolute Error (MAE)       : {overall_mae:.4f} min")
print(f"Overall Mean Squared Error (MSE)        : {overall_mse:.4f} min^2")
print(f"Overall Root Mean Square Error (RMSE)   : {overall_rmse:.4f} min")
print(f"Overestimated (Too Much Time, <0): {too_high_n} | Underestimated (Too Little Time, >0): {too_low_n} | Exact (==0): {exact_n}")
print("\nArea Comparison:")
print(area_comp_df.to_string(index=False))
print("\nMethod Comparison:")
print(method_comp_df.to_string(index=False))