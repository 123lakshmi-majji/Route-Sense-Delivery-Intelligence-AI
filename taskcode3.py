from pathlib import Path
import shutil
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference
import pandas as pd

# ---------------------------------------------------------
# Paths (portable project-relative paths to Datasets/)
# ---------------------------------------------------------
PROJECT_ROOT = Path(__file__).resolve().parent
DATASETS_DIR = PROJECT_ROOT / "Datasets"
DATASETS_DIR.mkdir(parents=True, exist_ok=True)

SOURCE_FILE = DATASETS_DIR / "RouteSense_Task2_Complete-v2.xlsx"
INV_COPY_FILE = DATASETS_DIR / "RouteSense_Task2_Investigation_Copy.xlsx"
MANIFEST_FILE = DATASETS_DIR / "RouteSense_Task3_Issue_Manifest.xlsx"
REPORT_FILE = DATASETS_DIR / "RouteSense_Task3_Investigation_Report.xlsx"

if not SOURCE_FILE.exists():
    raise FileNotFoundError(
        f"Could not find source file at:\n  {SOURCE_FILE}\n"
        "Please make sure RouteSense_Task2_Complete-v2.xlsx is inside the Datasets folder."
    )

# ---------------------------------------------------------
# 1. Create Investigation Copy & Apply 12 Controlled Issues
#    (14 cell-level edits; original Task 2 file is untouched)
# ---------------------------------------------------------
shutil.copyfile(SOURCE_FILE, INV_COPY_FILE)
wb_inv = openpyxl.load_workbook(INV_COPY_FILE)

def find_row_by_col(ws, col_name, target_val):
    headers = {ws.cell(1, c).value: c for c in range(1, ws.max_column + 1)}
    col_idx = headers[col_name]
    for r in range(2, ws.max_row + 1):
        if str(ws.cell(r, col_idx).value) == str(target_val):
            return r, headers
    raise ValueError(f"Could not find {col_name}={target_val} in sheet {ws.title}")

def modify_cell(ws_name, key_col, key_val, target_col, new_val):
    ws = wb_inv[ws_name]
    r, headers = find_row_by_col(ws, key_col, key_val)
    c = headers[target_col]
    orig_val = ws.cell(r, c).value
    ws.cell(r, c).value = new_val
    return orig_val, new_val

manifest_rows = []

def add_issue(issue_id, sheet_name, record_id, delivery_id, key_col, key_val,
              target_col, new_val, issue_type, reason, expected_inv, task4_action):
    orig_val, mod_val = modify_cell(sheet_name, key_col, key_val, target_col, new_val)
    manifest_rows.append({
        "Issue_ID": issue_id,
        "Sheet_Name": sheet_name,
        "Record_ID": record_id,
        "Delivery_ID": delivery_id,
        "Column_Modified": target_col,
        "Original_Value": "BLANK/NULL" if orig_val is None else str(orig_val),
        "Modified_Value": "BLANK/NULL" if mod_val is None else str(mod_val),
        "Issue_Type": issue_type,
        "Reason": reason,
        "Expected_Investigation": expected_inv,
        "Task4_Action": task4_action,
    })

add_issue(
    "ISS-001", "Original_Deliveries", "ROW-012", "DEL-012",
    "delivery_id", "DEL-012", "actual_delivery_datetime", None,
    "Missing value",
    "Simulate a completed delivery missing its actual drop-off scan timestamp.",
    "Check delivery_status, actual_duration_minutes (30 min), and request drop-off scan log / GPS arrival log.",
    "Verify original drop-off scan timestamp from courier log; impute only if verified, otherwise keep flagged."
)
add_issue(
    "ISS-002", "Original_Deliveries", "ROW-018", "DEL-018",
    "delivery_id", "DEL-018", "actual_duration_minutes", None,
    "Missing value",
    "Simulate a completed delivery where duration failed to calculate/export despite both timestamps existing.",
    "Compare pickup_datetime (2026-11-06 17:09) and actual_delivery_datetime (2026-11-06 17:39) to verify derivable 30 min duration.",
    "Recompute actual_duration_minutes = (actual_delivery_datetime - pickup_datetime) in minutes after verifying timestamps."
)
add_issue(
    "ISS-003", "Original_Deliveries", "ROW-019", "DEL-019",
    "delivery_id", "DEL-019", "actual_delivery_datetime", "Pending Sync",
    "Invalid timestamp",
    "Simulate a text sync-placeholder stored in a datetime column for a Completed delivery.",
    'Identify non-datetime string "Pending Sync" preventing duration/ETA error computation; check app sync logs.',
    "Replace placeholder with verified delivery scan timestamp or set to NULL and flag for review."
)
add_issue(
    "ISS-004", "Original_Deliveries", "ROW-020", "DEL-020",
    "delivery_id", "DEL-020", "actual_duration_minutes", 72,
    "Duration mismatch",
    "Simulate a logged duration (72 min) that conflicts with pickup (08:45) and actual delivery (09:21 = 36 min).",
    "Verify whether 72 min includes pre-pickup wait time, a manual entry typo, or a wrong delivery timestamp.",
    "Confirm true elapsed duration with courier scan logs; update to 36 min or document wait-time component."
)
add_issue(
    "ISS-005a", "Original_Deliveries", "ROW-011", "DEL-011",
    "delivery_id", "DEL-011", "pickup_datetime", "2026-11-06 23:50:00",
    "Timestamp error (midnight rollover)",
    "Simulate Official Example 1: late-night pickup at 11:50 PM to test midnight-crossing date errors.",
    "Investigate pickup date (2026-11-06 23:50) vs delivery date (2026-11-06 00:10) and actual duration (26 min).",
    "If scan logs confirm next-day delivery, correct actual_delivery_datetime to 2026-11-07 00:10:00."
)
add_issue(
    "ISS-005b", "Original_Deliveries", "ROW-011", "DEL-011",
    "delivery_id", "DEL-011", "actual_delivery_datetime", "2026-11-06 00:10:00",
    "Timestamp error (midnight rollover)",
    "Companion edit for Official Example 1: 12:10 AM recorded on same calendar date as 11:50 PM pickup.",
    "Confirm whether delivery occurred on the following calendar day (2026-11-07 00:10:00).",
    "Correct calendar date to 2026-11-07 after validating original scan logs."
)
add_issue(
    "ISS-006", "Original_Deliveries", "ROW-004", "DEL-004",
    "delivery_id", "DEL-004", "cancellation_reason", None,
    "Missing value",
    "Simulate a cancelled delivery record missing its cancellation reason.",
    "Check dispatch cancellation log and customer/rider notes to identify why DEL-004 was cancelled.",
    'Backfill verified cancellation_reason from dispatch log; otherwise mark "Unknown - Pending Verification".'
)
add_issue(
    "ISS-007a", "Rider_Updates", "RID-013", "DEL-036",
    "rider_update_id", "RID-013", "update_timestamp", "2026-11-04 08:19:00",
    "Possible duplicate",
    "Simulate a second rider update logged just 2 minutes after RID-012 on the same delivery DEL-036.",
    "Compare RID-012 and RID-013 timestamps, message text, weather_condition, and event IDs.",
    "Deduplicate only if confirmed retry/double-tap in app event logs; otherwise retain both as distinct events."
)
add_issue(
    "ISS-007b", "Rider_Updates", "RID-013", "DEL-036",
    "rider_update_id", "RID-013", "rider_message", "Unexpected light rain started mid-trip; visibility is lower.",
    "Possible duplicate",
    "Companion edit: match RID-013 message text to RID-012 to create a realistic near-duplicate pair.",
    "Determine whether RID-013 is an accidental duplicate submission or a follow-up confirmation.",
    "Flag or merge based on client_event_id and device telemetry verification in Task 4."
)
add_issue(
    "ISS-008", "ETA_Tracking", "DEL-028-ETA-2", "DEL-028",
    "revised_estimate_id", "DEL-028-ETA-2", "information_received_time", "2026-11-06 18:09:00",
    "Chronological timestamp error",
    "Simulate information_received_time (18:09) occurring 7 minutes AFTER revised_estimate_issued_time (18:02).",
    "Verify clock skew, timezone offset, or out-of-order batch ingestion between Rider_Updates and ETA_Tracking.",
    "Align timestamps to authoritative UTC server logs; document root cause."
)
add_issue(
    "ISS-009", "ETA_Tracking", "DEL-030-ETA-2", "DEL-030",
    "revised_estimate_id", "DEL-030-ETA-2", "revised_estimated_duration_value", 18,
    "ETA calculation mismatch",
    "Simulate revised_estimated_duration_value (18 min) conflicting with issued (12:28) to projected arrival (13:08 = 40 min).",
    "Check Estimate_ID_Audit and ETA model logs to confirm whether duration or projected arrival timestamp is wrong.",
    "Recompute revised_estimated_duration_value or revised_projected_arrival_time once verified against model output."
)
add_issue(
    "ISS-010", "Rider_Updates", "RID-062", "DEL-031",
    "rider_update_id", "RID-062", "reported_event", "Traffic improvement",
    "Cross-sheet mismatch",
    'Simulate a cross-sheet mismatch: Rider_Updates says "Traffic improvement" while ETA_Tracking says "Unexpected road delay".',
    'Compare message text ("Utility maintenance narrowed one lane ahead...") against both sheet labels.',
    'Restore consistent event label ("Unexpected road delay") after confirming original rider report.'
)
add_issue(
    "ISS-011", "Rider_Updates", "RID-004", "DEL-009",
    "rider_update_id", "RID-004", "traffic_condition", None,
    "Missing value",
    'Simulate a missing traffic_condition field in a rider update that claims "Traffic improvement".',
    "Review rider_message and concurrent traffic feed to determine traffic state at 2026-11-03 12:56.",
    "Backfill from external traffic API or leave NULL with explicit missing-data flag."
)
add_issue(
    "ISS-012", "ETA_Tracking", "DEL-015-ETA-2", "DEL-015",
    "revised_estimate_id", "DEL-015-ETA-2", "revised_projected_arrival_time", "2026-11-07 16:46:00",
    "Unusual ETA shift",
    'Simulate an unusually large +25 min jump beyond initial ETA (16:21 -> 16:46) despite trigger "Traffic improvement".',
    "Check whether this is a valid extreme delay (accident/road closure), a typo, or a sign inversion in ETA logic.",
    "Validate against GPS trace and traffic/weather reports; retain if valid event or correct if calculation bug."
)

# Add disclosure note to Original_Notes (preserving NOTE-001 to NOTE-004)
ws_notes = wb_inv["Original_Notes"]
next_r = ws_notes.max_row + 1
ws_notes.cell(next_r, 1, "NOTE-005")
ws_notes.cell(next_r, 2, "Task 3 Controlled Issues Disclosure")
ws_notes.cell(next_r, 3, "Simulated Data Notice")
ws_notes.cell(
    next_r, 4,
    "THIS IS THE TASK 3 INVESTIGATION COPY. Twelve (12) distinct simulated data-quality issues "
    "(14 cell-level edits across Original_Deliveries, ETA_Tracking, and Rider_Updates) were "
    "deliberately introduced for investigation practice. All 150 delivery records, original columns, "
    "IDs, and unrelated legitimate records are preserved. Original Task 2 workbook remains untouched. "
    "Every modification is traced in RouteSense_Task3_Issue_Manifest.xlsx."
)
wb_inv.save(INV_COPY_FILE)

# ---------------------------------------------------------
# Styling Helper
# ---------------------------------------------------------
NAVY_FILL = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
SLATE_FILL = PatternFill(start_color="334E68", end_color="334E68", fill_type="solid")
ZEBRA_FILL = PatternFill(start_color="F0F4F8", end_color="F0F4F8", fill_type="solid")
WHITE_FILL = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
BODY_FONT = Font(name="Calibri", size=10, color="102A43")
THIN_BORDER = Border(
    left=Side(style="thin", color="CBD2D9"),
    right=Side(style="thin", color="CBD2D9"),
    top=Side(style="thin", color="CBD2D9"),
    bottom=Side(style="thin", color="CBD2D9"),
)

def style_sheet(ws, header_fill=NAVY_FILL, max_col_width=42):
    ws.views.sheetView[0].showGridLines = True
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(1, c)
        cell.fill = header_fill
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
    ws.row_dimensions[1].height = 28

    for r in range(2, ws.max_row + 1):
        fill = ZEBRA_FILL if r % 2 == 0 else WHITE_FILL
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            cell.font = BODY_FONT
            cell.fill = fill
            cell.border = THIN_BORDER
            cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

    for c in range(1, ws.max_column + 1):
        col_letter = get_column_letter(c)
        max_len = 12
        for r in range(1, ws.max_row + 1):
            val = ws.cell(r, c).value
            if val is not None:
                length = max(len(line) for line in str(val).split("\n"))
                max_len = max(max_len, min(length + 3, max_col_width))
        ws.column_dimensions[col_letter].width = max_len

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"

# ---------------------------------------------------------
# 2. Create RouteSense_Task3_Issue_Manifest.xlsx
# ---------------------------------------------------------
wb_man = openpyxl.Workbook()
ws_man = wb_man.active
ws_man.title = "Issue_Manifest"
man_headers = [
    "Issue_ID", "Sheet_Name", "Record_ID", "Delivery_ID", "Column_Modified",
    "Original_Value", "Modified_Value", "Issue_Type", "Reason",
    "Expected_Investigation", "Task4_Action",
]
ws_man.append(man_headers)
for row in manifest_rows:
    ws_man.append([row[h] for h in man_headers])
style_sheet(ws_man, header_fill=NAVY_FILL)

ws_ms = wb_man.create_sheet("Manifest_Summary")
ws_ms.append(["Metric", "Count", "Notes"])
ws_ms.append(["Total cell-level modifications", f"=COUNTA(Issue_Manifest!A2:A{len(manifest_rows)+1})", "Includes companion edits (ISS-005a/b, ISS-007a/b)"])
ws_ms.append(["Distinct investigation issues", 12, "ISS-001 through ISS-012"])
ws_ms.append(["Original_Deliveries edits", f'=COUNTIF(Issue_Manifest!B2:B{len(manifest_rows)+1},"Original_Deliveries")', "Rows affected: DEL-004, DEL-011, DEL-012, DEL-018, DEL-019, DEL-020"])
ws_ms.append(["ETA_Tracking edits", f'=COUNTIF(Issue_Manifest!B2:B{len(manifest_rows)+1},"ETA_Tracking")', "Rows affected: DEL-015, DEL-028, DEL-030"])
ws_ms.append(["Rider_Updates edits", f'=COUNTIF(Issue_Manifest!B2:B{len(manifest_rows)+1},"Rider_Updates")', "Rows affected: DEL-009, DEL-031, DEL-036"])
ws_ms.append(["Simulated Data Disclosure", "YES", "All issues above are deliberately introduced for Task 3 investigation. Original Task 2 workbook is untouched."])
style_sheet(ws_ms, header_fill=SLATE_FILL)
wb_man.save(MANIFEST_FILE)

# ---------------------------------------------------------
# 3. Create RouteSense_Task3_Investigation_Report.xlsx
# ---------------------------------------------------------
wb_rep = openpyxl.Workbook()

# Sheet 1: Investigation_Log
ws_log = wb_rep.active
ws_log.title = "Investigation_Log"
ws_log.append([
    "Investigation_ID", "Delivery_ID", "Original_Row_ID", "Sheet_Name",
    "Concern", "Evidence_Found", "Why_It_Matters", "Possible_Explanation",
    "Evidence_Required", "Investigation_Status", "Recommended_Action",
])
log_rows = [
    ["INV-001", "DEL-012", "ROW-012", "Original_Deliveries",
     "Missing actual delivery timestamp on Completed order (Confirmed Data Error)",
     'delivery_status="Completed", actual_duration_minutes=30, actual_delivery_datetime is BLANK.',
     "Cannot verify delivery punctuality or compute ETA error without the actual arrival timestamp.",
     "App sync dropped the drop-off scan timestamp while retaining duration.",
     "Original delivery scan log; GPS geofence arrival timestamp; courier app sync log.",
     "Unresolved - Awaiting Evidence",
     "Verify drop-off scan timestamp in Task 4 before filling; keep flagged until confirmed."],
    ["INV-002", "DEL-018", "ROW-018", "Original_Deliveries",
     "Missing actual delivery duration (Confirmed Data Error)",
     'pickup_datetime="2026-11-06 17:09:00", actual_delivery_datetime="2026-11-06 17:39:00", actual_duration_minutes is BLANK.',
     "Missing durations skew average delivery time metrics and drop the record from model training.",
     "Formula or ETL calculation skipped this row during export.",
     "Confirm both timestamps are accurate via pickup/delivery scan logs.",
     "Pending Verification",
     "In Task 4, recompute actual_duration_minutes = 30 min after confirming timestamp accuracy."],
    ["INV-003", "DEL-019", "ROW-019", "Original_Deliveries",
     "Invalid actual delivery timestamp string (Confirmed Data Error)",
     'delivery_status="Completed", actual_delivery_datetime="Pending Sync" (non-datetime text).',
     "Text placeholders break datetime parsing, duration calculations, and automated ETA pipelines.",
     "Rider app failed to sync final scan before dataset export.",
     "Mobile sync queue logs; original delivery confirmation timestamp.",
     "Unresolved - Awaiting Evidence",
     "Replace with verified timestamp in Task 4 or convert to NULL and flag."],
    ["INV-004", "DEL-020", "ROW-020", "Original_Deliveries",
     "Actual duration inconsistent with timestamps (Possible Issue)",
     "pickup=08:45, actual_delivery=09:21 (elapsed = 36 min), but actual_duration_minutes=72 min (2x discrepancy).",
     "Doubles reported trip duration, inflating route averages and biasing ETA predictions upward.",
     "Manual typo (36*2), inclusion of pre-pickup wait time, or wrong drop-off timestamp.",
     "Original pickup/delivery scan logs; GPS breadcrumb duration; dispatch timer log.",
     "Unresolved - Awaiting Evidence",
     "Verify true elapsed time; correct to 36 min in Task 4 or document separate wait-time field."],
    ["INV-005", "DEL-011", "ROW-011", "Original_Deliveries",
     "Official Example 1: Delivery appears before pickup — Midnight rollover check (Confirmed Data Error / Date Issue)",
     'pickup_datetime="2026-11-06 23:50:00", actual_delivery_datetime="2026-11-06 00:10:00" (-1,420 min apparent gap), actual_duration_minutes=26 min.',
     "Produces impossible negative duration (-23h 40m), corrupting duration distributions and ETA error analysis.",
     "Parcel picked up at 11:50 PM on Nov 6 and delivered at 12:10 AM on Nov 7 (next calendar day), but date did not roll over.",
     "Original pickup & delivery scan logs with timezone/UTC date; GPS trace across midnight.",
     "Unresolved - Awaiting Evidence",
     "Confirm Nov 7 date in Task 4; update actual_delivery_datetime to 2026-11-07 00:10:00 (20 min elapsed)."],
    ["INV-006", "DEL-004", "ROW-004", "Original_Deliveries",
     "Missing cancellation reason (Incomplete Record)",
     'delivery_status="Cancelled", cancellation_reason is BLANK.',
     "Prevents root-cause analysis of failed/cancelled orders (customer vs merchant vs rider issue).",
     "Rider or system cancelled without selecting a reason code.",
     "Dispatch cancellation record; customer support ticket; merchant notification log.",
     "Unresolved - Awaiting Evidence",
     'Backfill verified reason in Task 4; otherwise label "Unknown - Pending Verification".'],
    ["INV-007", "DEL-036", "ROW-036", "Rider_Updates",
     "Possible duplicate rider update (Official Example 2 variant — Possible Issue)",
     'RID-012 (08:17, Rain starting) and RID-013 (08:19, Weather improvement) share identical message text "Unexpected light rain started mid-trip; visibility is lower." just 2 min apart on DEL-036.',
     "Duplicate updates double-count trigger events and distort ETA revision frequency metrics.",
     "Either an accidental double-tap/retry submission, OR a separate event where the message body was accidentally copied.",
     "Client event IDs; device/rider ID; server receipt logs; raw rider message payloads.",
     "Unresolved - Awaiting Evidence",
     "Do not delete automatically; deduplicate in Task 4 only if client_event_id confirms duplicate."],
    ["INV-008", "DEL-028", "ROW-028", "ETA_Tracking",
     "Chronological timestamp inversion (Confirmed Data Error)",
     'revised_estimate_issued_time="2026-11-06 18:02:00", information_received_time="2026-11-06 18:09:00" (received 7 min AFTER estimate issued).',
     "Violates causal timeline — a revised ETA cannot be issued using information that arrived 7 minutes later.",
     "Device clock skew, timezone mismatch, or asynchronous batch ingestion delay.",
     "Authoritative server UTC logs for both rider message receipt and ETA engine run.",
     "Unresolved - Awaiting Evidence",
     "Align timestamps to server UTC logs in Task 4; document root cause."],
    ["INV-009", "DEL-030", "ROW-030", "ETA_Tracking",
     "ETA duration inconsistent with projected arrival time (Confirmed Data Error)",
     "revised_estimate_issued_time=12:28, revised_projected_arrival_time=13:08 (40 min span), but revised_estimated_duration_value=18 min.",
     "22-minute internal contradiction makes ETA accuracy evaluation unreliable.",
     "Stale or mis-mapped duration value from a prior calculation step.",
     "Estimate_ID_Audit record; ETA prediction engine output log for DEL-030-ETA-2.",
     "Unresolved - Awaiting Evidence",
     "Verify which field matches model output; recompute the incorrect field in Task 4."],
    ["INV-010", "DEL-031", "ROW-031", "Rider_Updates / ETA_Tracking",
     "Cross-sheet event label mismatch (Confirmed Data Error)",
     'Rider_Updates (RID-062) reported_event="Traffic improvement", while ETA_Tracking trigger_event="Unexpected road delay" and message describes utility maintenance narrowing one lane.',
     "Cross-sheet disagreement breaks automated grouping and root-cause analysis by trigger event.",
     "Dropdown mis-selection or mapping error during Rider_Updates export.",
     "Original rider message payload; dispatch event audit log.",
     "Pending Verification",
     'Align Rider_Updates.reported_event to "Unexpected road delay" in Task 4 once confirmed.'],
    ["INV-011", "DEL-009", "ROW-009", "Rider_Updates",
     "Missing traffic_condition value (Incomplete Record)",
     'RID-004 reported_event="Traffic improvement", message="Traffic has eased ahead...", traffic_condition is BLANK.',
     "Limits traffic-segmented ETA performance analysis and leaves feature missing for ML models.",
     "Optional field left blank or sensor feed dropped.",
     "Historical traffic API snapshot for 2026-11-03 12:56 in Kakinada.",
     "Unresolved - Awaiting Evidence",
     "Populate from historical traffic API if verified; otherwise retain NULL with flag."],
    ["INV-012", "DEL-015", "ROW-015", "ETA_Tracking",
     "Unusual ETA shift contradicting trigger event (Unusual Potentially Valid / Possible Issue)",
     'Initial projected arrival=16:21, revised projected arrival=16:46 (+25 min delay) despite trigger_event="Traffic improvement" and actual delivery=15:56.',
     "Large unsubstantiated ETA jumps reduce customer trust and flag potential sign-inversion bugs.",
     "Could be a genuine secondary incident (road closure) not captured in trigger_event, OR a sign error (+25 instead of -10 min).",
     "Traffic reports; weather reports; GPS trace for DEL-015; ETA model calculation log.",
     "Unresolved - Awaiting Evidence",
     "Investigate model logs; retain if valid secondary event or fix sign error in Task 4."],
]
for r in log_rows:
    ws_log.append(r)
style_sheet(ws_log, header_fill=NAVY_FILL)

# Sheet 2: Similar_Records
ws_sim = wb_rep.create_sheet("Similar_Records")
ws_sim.append([
    "Record_ID", "Delivery_ID", "Timestamp", "Rider_or_Sender", "Message",
    "Similar_Record_ID", "Comparison_Result", "Why_It_Needs_Investigation", "Evidence_Required",
])
for r in [
    ["RID-012", "DEL-036", "2026-11-04 08:17:00", "Rider (ID not stored in Task 2)",
     "Unexpected light rain started mid-trip; visibility is lower.",
     "RID-013", "Same Delivery, Identical Message, 2 min apart (High Duplicate Risk)",
     'Same delivery_id and identical text, yet reported_event differs ("Rain starting" vs "Weather improvement"). Could be accidental retry OR copy-paste error.',
     "Client event IDs, device ID, raw rider payload, server receipt timestamps."],
    ["RID-002", "DEL-005", "2026-11-02 12:50:00", "Rider (ID not stored in Task 2)",
     "Traffic has slowed down heavily ahead near the main junction. Moving slowly.",
     "RID-007", "Different Deliveries (DEL-005 vs DEL-019), Different Dates, Identical Template Message (NOT a Duplicate)",
     "Identical wording reflects reusable rider template messages, NOT a duplicate event. Occurs on different days (Nov 2 vs Nov 1) and cities (Kakinada vs Rajamahendravaram).",
     "Rider ID and GPS location confirm separate events; retain both."],
    ["RID-006", "DEL-018", "2026-11-06 17:26:00", "Rider (ID not stored in Task 2)",
     "Heavy congestion built up along the route; vehicles barely moving right now.",
     "RID-008", "Different Deliveries (DEL-018 vs DEL-020), Different Dates, Identical Template Message (NOT a Duplicate)",
     "Same standard phrasing across separate trips 3 days apart. Demonstrates why text matching alone must not trigger deduplication.",
     "Delivery ID, date, and GPS coordinates verify distinct trips."],
    ["HYP-EX2-A", "HYP-DEL-X", "Hypothetical Example (Official Instructions #2)", "Rider / App",
     "Almost identical message/entry noticed by Asha.",
     "HYP-EX2-B", "Hypothetical Reference Only (Not in Dataset)",
     "Official Example 2: Compare IDs, timestamps, delivery IDs, riders, locations, and message text before labeling as duplicate.",
     "Event UUID, device telemetry, GPS coordinates, and original message logs."],
]:
    ws_sim.append(r)
style_sheet(ws_sim, header_fill=SLATE_FILL)

# Sheet 3: Missing_Information
ws_miss = wb_rep.create_sheet("Missing_Information")
ws_miss.append([
    "Delivery_ID", "Missing_Field", "Current_Value", "Why_Information_Is_Needed",
    "Required_Evidence", "Possible_Source", "Impact_on_Analysis",
])
for r in [
    ["DEL-012", "actual_delivery_datetime", "BLANK/NULL",
     "Needed to verify delivery completion time and compute ETA error.",
     "Drop-off scan timestamp / geofence log.", "Courier delivery scan logs / GPS history",
     "Excludes completed order from on-time and ETA error metrics."],
    ["DEL-018", "actual_duration_minutes", "BLANK/NULL",
     "Needed for average trip duration and ML training targets.",
     "Confirmation of pickup & delivery timestamps.", "Calculated from verified scan logs",
     "Reduces sample size for duration analysis; easily recoverable after verification."],
    ["DEL-019", "actual_delivery_datetime", '"Pending Sync" (invalid text)',
     "Valid datetime required for duration and accuracy calculations.",
     "Synced drop-off timestamp.", "Mobile app sync queue / server logs",
     "Breaks datetime data typing and causes pipeline errors."],
    ["DEL-004", "cancellation_reason", "BLANK/NULL",
     "Needed to classify customer vs merchant vs rider cancellations.",
     "Cancellation reason code.", "Dispatch cancellation records / support tickets",
     "Obscures cancellation root causes and operational KPIs."],
    ["DEL-009", "traffic_condition", "BLANK/NULL",
     'Needed to contextualize "Traffic improvement" rider update.',
     "Historical traffic level at 2026-11-03 12:56.", "External traffic API / archived congestion reports",
     "Prevents traffic-segmented analysis for this ETA revision."],
    ["ALL (105 updates)", "rider_id / event_uuid / GPS coords", "Not in Task 2 schema",
     "Needed to definitively distinguish duplicate retries from distinct events.",
     "Rider identifier, device event UUID, latitude/longitude.", "Operational rider telemetry database",
     "Increases ambiguity when resolving similar-looking updates (e.g., RID-012 vs RID-013)."],
]:
    ws_miss.append(r)
style_sheet(ws_miss, header_fill=NAVY_FILL)

# Sheet 4: Additional_Records_Required
ws_add = wb_rep.create_sheet("Additional_Records_Required")
ws_add.append(["Evidence_Type", "Reason_Requested", "Investigations_Supported", "Priority", "Expected_Source"])
for r in [
    ["GPS tracking history", "Verify actual departure/arrival times, midnight crossings, and unexpected route delays.",
     "INV-001, INV-004, INV-005, INV-012", "High", "Rider app GPS telemetry archive"],
    ["Original pickup and delivery scan logs", "Confirm authoritative timestamps and validate duration discrepancies.",
     "INV-001, INV-002, INV-003, INV-004, INV-005", "High", "POS / courier barcode scan logs"],
    ["Original rider messages (raw payload)", "Resolve event label mismatches and compare similar-looking update texts.",
     "INV-007, INV-010, INV-011", "High", "Messaging server / raw JSON logs"],
    ["Rider identity and event identifiers", "Definitively determine whether RID-012 & RID-013 are duplicate retries or distinct events.",
     "INV-007, INV-008", "High", "Authentication & event ingestion logs"],
    ["Traffic reports", 'Validate "Traffic improvement" vs unusual ETA jumps and backfill missing traffic_condition.',
     "INV-011, INV-012", "Medium", "Historical traffic API (Kakinada / Rajamahendravaram)"],
    ["Weather reports", "Verify rain/weather-improvement events reported on DEL-036 and DEL-015.",
     "INV-007, INV-012", "Medium", "Local weather archive / radar data"],
    ["Cancellation records", "Backfill missing cancellation_reason and cancellation timestamp for DEL-004.",
     "INV-006", "Medium", "Dispatch & customer support system"],
    ["Delivery attempt history", "Check whether DEL-020 (72 min duration) included a failed first attempt or wait time.",
     "INV-004", "Low", "Courier attempt log table"],
]:
    ws_add.append(r)
style_sheet(ws_add, header_fill=SLATE_FILL)

# Sheet 5: Investigation_Summary
ws_sum = wb_rep.create_sheet("Investigation_Summary")
ws_sum.append(["Metric", "Value", "Counting Method / Notes"])
for r in [
    ["Total delivery records examined", 150, "All records in Original_Deliveries (DEL-001 to DEL-150), preserved from Task 2."],
    ["Total suspicious / investigated issues (distinct)", "=COUNTA(Investigation_Log!A2:A13)", "One row per distinct investigation ID (INV-001 to INV-012)."],
    ["Distinct deliveries affected", 12, "DEL-004, DEL-009, DEL-011, DEL-012, DEL-015, DEL-018, DEL-019, DEL-020, DEL-028, DEL-030, DEL-031, DEL-036."],
    ["Missing-value / incomplete cases", 4, "INV-001, INV-002, INV-006, INV-011."],
    ["Invalid / corrupt value cases", 1, 'INV-003 ("Pending Sync" text in datetime column).'],
    ["Possible duplicate cases", 1, "INV-007 (RID-012 vs RID-013 on DEL-036). RID-002/RID-007 & RID-006/RID-008 are template messages on separate deliveries, NOT duplicates."],
    ["Timestamp & duration concerns", 3, "INV-004 (duration mismatch), INV-005 (midnight rollover), INV-008 (chronological inversion)."],
    ["ETA calculation / shift concerns", 2, "INV-009 (duration vs projected arrival mismatch), INV-012 (unusual +25 min jump)."],
    ["Cross-sheet inconsistency cases", 1, "INV-010 (Rider_Updates vs ETA_Tracking event mismatch)."],
    ["Unresolved investigations", '=COUNTIF(Investigation_Log!J2:J13,"Unresolved*")', "Awaiting external evidence before Task 4 cleaning."],
    ["Additional evidence types required", "=COUNTA(Additional_Records_Required!A2:A9)", "See Additional_Records_Required sheet for full breakdown."],
]:
    ws_sum.append(r)
style_sheet(ws_sum, header_fill=NAVY_FILL)

# Issue Category Breakdown Table + Bar Chart
ws_sum.cell(15, 1, "Issue Category Breakdown").fill = SLATE_FILL
ws_sum.cell(15, 1).font = HEADER_FONT
ws_sum.cell(15, 2, "Count").fill = SLATE_FILL
ws_sum.cell(15, 2).font = HEADER_FONT
for idx, (cat, cnt) in enumerate([
    ("Missing/Incomplete", 4),
    ("Timestamp/Duration", 3),
    ("ETA Calculation/Shift", 2),
    ("Invalid Format", 1),
    ("Possible Duplicate", 1),
    ("Cross-Sheet Mismatch", 1),
], start=16):
    ws_sum.cell(idx, 1, cat).font = BODY_FONT
    ws_sum.cell(idx, 2, cnt).font = BODY_FONT

chart = BarChart()
chart.title = "Task 3 Issues by Category (n = 12 Distinct)"
chart.y_axis.title = "Number of Issues"
chart.legend = None
chart.add_data(Reference(ws_sum, min_col=2, min_row=15, max_row=21), titles_from_data=True)
chart.set_categories(Reference(ws_sum, min_col=1, min_row=16, max_row=21))
chart.series[0].graphicalProperties.solidFill = "1B365D"
chart.width = 16
chart.height = 9
ws_sum.add_chart(chart, "E2")

wb_rep.save(REPORT_FILE)

# ---------------------------------------------------------
# 4. Quality Checks
# ---------------------------------------------------------
orig_od = pd.read_excel(SOURCE_FILE, sheet_name="Original_Deliveries")
inv_od = pd.read_excel(INV_COPY_FILE, sheet_name="Original_Deliveries")
orig_et = pd.read_excel(SOURCE_FILE, sheet_name="ETA_Tracking")
inv_et = pd.read_excel(INV_COPY_FILE, sheet_name="ETA_Tracking")
orig_ru = pd.read_excel(SOURCE_FILE, sheet_name="Rider_Updates")
inv_ru = pd.read_excel(INV_COPY_FILE, sheet_name="Rider_Updates")

print("=== TASK 3 GENERATION COMPLETE ===")
print("Saved inside:", DATASETS_DIR)
print("1. Original row count preserved (150):", len(inv_od) == 150, f"({len(inv_od)})")
print("2. All original delivery_ids retained:", set(orig_od["delivery_id"]) == set(inv_od["delivery_id"]))
print("3. ETA_Tracking row count preserved:", len(inv_et) == len(orig_et), f"({len(inv_et)})")
print("4. Rider_Updates row count preserved:", len(inv_ru) == len(orig_ru), f"({len(inv_ru)})")
print("5. Total manifest entries:", len(manifest_rows))
print("6. Created files:")
for fn in [INV_COPY_FILE, MANIFEST_FILE, REPORT_FILE]:
    print(f"   - {fn} ({fn.stat().st_size:,} bytes)")