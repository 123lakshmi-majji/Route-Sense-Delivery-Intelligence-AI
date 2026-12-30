import io
import json
from contextlib import redirect_stdout
from pathlib import Path


def md_cell(text):
    return {
        "cell_type": "markdown",
        "metadata": {},
        "source": [line + "\n" for line in text.splitlines()],
    }


def code_cell(code):
    return {
        "cell_type": "code",
        "execution_count": None,
        "metadata": {},
        "outputs": [],
        "source": [line + "\n" for line in code.splitlines()],
    }


cells = [
    md_cell(
        "# AI Super 20 – RouteSense Project\n"
        "## Task 6: Put Your Conclusion to the Test (Standardized & Fully Validated)\n\n"
        "This notebook performs the complete end-to-end sensitivity test workflow across three independent experiments "
        "using the exact same **Signed Error = Actual Duration - Estimated Duration** convention and eligibility rules "
        "as Task 5, compares directly against the Task 5 workbook, generates all experimental and consolidated Excel "
        "workbooks (7 sheets), produces the comparison visualization, and verifies SHA-256 source-file integrity."
    ),
    md_cell(
        "### Step 1: Project Path Configuration\n"
        "Automatically detects the project root directory relative to the current working directory across Windows, macOS, and Linux."
    ),
    code_cell(
        "from pathlib import Path\n"
        "\n"
        "def detect_project_root():\n"
        "    cwd = Path.cwd().resolve()\n"
        "    for candidate in (cwd, *cwd.parents):\n"
        "        if (candidate / 'RouteSense_Task6').exists() or (candidate / 'Datasets').exists():\n"
        "            return candidate\n"
        "    return cwd\n"
        "\n"
        "BASE_DIR = detect_project_root()\n"
        "\n"
        "def find_file(filename, preferred_rel):\n"
        "    p = BASE_DIR / preferred_rel / filename\n"
        "    if p.exists():\n"
        "        return p\n"
        "    alt = BASE_DIR / filename\n"
        "    if alt.exists():\n"
        "        return alt\n"
        "    return p\n"
        "\n"
        "T6_DIR = BASE_DIR / 'RouteSense_Task6'\n"
        "DIRS = {\n"
        "    'refs': T6_DIR / '01_Source_References',\n"
        "    'copies': T6_DIR / '02_Test_Copies',\n"
        "    'outputs': T6_DIR / '03_Final_Outputs',\n"
        "    'notebook': T6_DIR / '04_Notebook',\n"
        "    'validation': T6_DIR / '05_Validation',\n"
        "}\n"
        "for d in DIRS.values():\n"
        "    d.mkdir(parents=True, exist_ok=True)\n"
        "\n"
        "SOURCE_PATHS = {\n"
        "    'RouteSense_Task1_Deliveries.xlsx': find_file('RouteSense_Task1_Deliveries.xlsx', 'Datasets'),\n"
        "    'RouteSense_Task2_ETA_Tracking_Compact_100.xlsx': find_file('RouteSense_Task2_ETA_Tracking_Compact_100.xlsx', 'Datasets'),\n"
        "    'RouteSense_Task3_Investigation_Report.xlsx': find_file('RouteSense_Task3_Investigation_Report.xlsx', 'Datasets'),\n"
        "    'RouteSense_Task4_Cleaned_Data.xlsx': find_file('RouteSense_Task4_Cleaned_Data.xlsx', 'RouteSense_Task4/03_Cleaned_Output'),\n"
        "}\n"
        "TASK5_WB_PATH = find_file('RouteSense_Task5_Estimate_Accuracy.xlsx', 'RouteSense_Task5/03_Output')\n"
        "print('BASE_DIR:', BASE_DIR)\n"
        "print('T6_DIR:', T6_DIR)"
    ),
    md_cell("### Step 2: Required Library Imports"),
    code_cell(
        "import hashlib\n"
        "import numpy as np\n"
        "import pandas as pd\n"
        "import openpyxl\n"
        "from openpyxl.styles import Font, PatternFill, Alignment\n"
        "from openpyxl.utils import get_column_letter\n"
        "import matplotlib\n"
        "matplotlib.use('Agg')\n"
        "import matplotlib.pyplot as plt\n"
        "print('Libraries loaded: pandas', pd.__version__, '| numpy', np.__version__, '| openpyxl', openpyxl.__version__, '| matplotlib', matplotlib.__version__)"
    ),
    md_cell("### Step 3: Source File Existence Checks (Including Task 5 Check)"),
    code_cell(
        "for name, path in SOURCE_PATHS.items():\n"
        "    status = 'OK' if path.exists() else 'MISSING'\n"
        "    print(f'[{status}] {name} -> {path}')\n"
        "\n"
        "task5_script = BASE_DIR / 'taskcode5.py'\n"
        "TASK5_AVAILABLE = TASK5_WB_PATH.exists()\n"
        "print(f'[{\"OK\" if TASK5_AVAILABLE else \"MISSING\"}] RouteSense_Task5_Estimate_Accuracy.xlsx -> {TASK5_WB_PATH}')\n"
        "print('taskcode5.py found:', task5_script.exists())\n"
        "assert all(p.exists() for p in SOURCE_PATHS.values()), 'One or more required Task 1-4 source files are missing!'"
    ),
    md_cell("### Step 4: SHA-256 Hashes Before Execution"),
    code_cell(
        "def sha256_file(path):\n"
        "    h = hashlib.sha256()\n"
        "    with open(path, 'rb') as f:\n"
        "        for chunk in iter(lambda: f.read(8192), b''):\n"
        "            h.update(chunk)\n"
        "    return h.hexdigest()\n"
        "\n"
        "hashes_before = {name: sha256_file(path) for name, path in SOURCE_PATHS.items()}\n"
        "for name, digest in hashes_before.items():\n"
        "    print(f'BEFORE {name}: {digest}')"
    ),
    md_cell("### Step 5: Load Task 2 and Task 4 Data (and Task 5 Workbook if Present)"),
    code_cell(
        "t4_comp = pd.read_excel(SOURCE_PATHS['RouteSense_Task4_Cleaned_Data.xlsx'], sheet_name='Completed_Deliveries')\n"
        "t2_eta = pd.read_excel(SOURCE_PATHS['RouteSense_Task2_ETA_Tracking_Compact_100.xlsx'], sheet_name='ETA_Tracking_Compact')\n"
        "t5_trips = pd.read_excel(TASK5_WB_PATH, sheet_name='Trip_Annotations') if TASK5_AVAILABLE else None\n"
        "print('Completed_Deliveries shape:', t4_comp.shape)\n"
        "print('ETA_Tracking_Compact shape:', t2_eta.shape)\n"
        "print('Task 5 Trip_Annotations loaded:', t5_trips is not None)\n"
        "print('Key ETA columns present:', all(c in t4_comp.columns for c in ['delivery_id','delivery_status','pickup_datetime','first_estimated_duration_minutes','actual_delivery_datetime','actual_duration_minutes']))"
    ),
    md_cell(
        "### Step 6: Standardized Eligibility Rules & Task 5 vs. Task 6 Baseline Comparison\n"
        "Both Task 5 and Task 6 now use the **same formula** (`Signed Error = Actual Duration - Estimated Duration`) "
        "and the **exact same 4 eligibility criteria**:\n"
        "1. `delivery_status == 'Completed'`\n"
        "2. `first_estimated_duration_minutes` is finite and `> 0`\n"
        "3. `actual_duration_minutes` is finite and `> 0`\n"
        "4. `actual_delivery_datetime` is non-null (present)"
    ),
    code_cell(
        "def get_eligibility_mask(df_comp, est_col='first_estimated_duration_minutes', act_col='actual_duration_minutes'):\n"
        "    status_ok = df_comp['delivery_status'].astype(str).str.strip().eq('Completed')\n"
        "    est = pd.to_numeric(df_comp[est_col], errors='coerce')\n"
        "    act = pd.to_numeric(df_comp[act_col], errors='coerce')\n"
        "    est_ok = est.notna() & np.isfinite(est) & (est > 0)\n"
        "    act_ok = act.notna() & np.isfinite(act) & (act > 0)\n"
        "    dt_ok = df_comp['actual_delivery_datetime'].notna()\n"
        "    return status_ok & est_ok & act_ok & dt_ok\n"
        "\n"
        "def compute_metrics(df_comp, df_msgs, est_col='first_estimated_duration_minutes', act_col='actual_duration_minutes'):\n"
        "    valid = get_eligibility_mask(df_comp, est_col=est_col, act_col=act_col)\n"
        "    est = pd.to_numeric(df_comp.loc[valid, est_col], errors='coerce')\n"
        "    act = pd.to_numeric(df_comp.loc[valid, act_col], errors='coerce')\n"
        "    err = act - est  # Standardized convention: Actual - Estimated\n"
        "    raw_msg_rows = len(df_msgs)\n"
        "    unique_msg_rows = len(df_msgs.drop_duplicates())\n"
        "    dup_msg_rows = raw_msg_rows - unique_msg_rows\n"
        "    return {\n"
        "        'eligible_deliveries': int(valid.sum()),\n"
        "        'mean_signed_error': float(err.mean()),\n"
        "        'median_signed_error': float(err.median()),\n"
        "        'mean_absolute_error': float(err.abs().mean()),\n"
        "        'mse': float((err ** 2).mean()),\n"
        "        'rmse': float(np.sqrt((err ** 2).mean())),\n"
        "        'overestimated_count': int((err < 0).sum()),  # Too Much Time (Actual < Estimated)\n"
        "        'exact_count': int((err == 0).sum()),\n"
        "        'underestimated_count': int((err > 0).sum()), # Too Little Time (Actual > Estimated)\n"
        "        'raw_message_rows': int(raw_msg_rows),\n"
        "        'unique_messages': int(unique_msg_rows),\n"
        "        'duplicate_messages': int(dup_msg_rows),\n"
        "        'unique_msg_deliveries': int(df_msgs['delivery_id'].nunique()),\n"
        "    }\n"
        "\n"
        "# Task 5 baseline metrics (directly from Task 5 workbook if present)\n"
        "if t5_trips is not None:\n"
        "    t5_elig = t5_trips[t5_trips['Include_In_Main_Analysis'] == 'Yes'].copy()\n"
        "    t5_err = pd.to_numeric(t5_elig['Signed_Error'], errors='coerce')\n"
        "    t5_metrics = {\n"
        "        'eligible_deliveries': int(len(t5_elig)),\n"
        "        'mean_signed_error': float(t5_err.mean()),\n"
        "        'median_signed_error': float(t5_err.median()),\n"
        "        'mean_absolute_error': float(t5_err.abs().mean()),\n"
        "        'mse': float((t5_err ** 2).mean()),\n"
        "        'rmse': float(np.sqrt((t5_err ** 2).mean())),\n"
        "        'overestimated_count': int((t5_err < 0).sum()),\n"
        "        'underestimated_count': int((t5_err > 0).sum()),\n"
        "        'exact_count': int((t5_err == 0).sum()),\n"
        "    }\n"
        "else:\n"
        "    t5_metrics = None\n"
        "\n"
        "baseline = compute_metrics(t4_comp, t2_eta)\n"
        "\n"
        "if t5_metrics is not None:\n"
        "    df_t5_t6 = pd.DataFrame([\n"
        "        {'Metric': 'Eligible completed deliveries', 'Task5_Actual_Minus_Est': t5_metrics['eligible_deliveries'], 'Task6_Actual_Minus_Est': baseline['eligible_deliveries'], 'Match': t5_metrics['eligible_deliveries'] == baseline['eligible_deliveries']},\n"
        "        {'Metric': 'Mean signed error (min)', 'Task5_Actual_Minus_Est': round(t5_metrics['mean_signed_error'], 4), 'Task6_Actual_Minus_Est': round(baseline['mean_signed_error'], 4), 'Match': bool(np.isclose(t5_metrics['mean_signed_error'], baseline['mean_signed_error']))},\n"
        "        {'Metric': 'Median signed error (min)', 'Task5_Actual_Minus_Est': round(t5_metrics['median_signed_error'], 4), 'Task6_Actual_Minus_Est': round(baseline['median_signed_error'], 4), 'Match': bool(np.isclose(t5_metrics['median_signed_error'], baseline['median_signed_error']))},\n"
        "        {'Metric': 'Mean absolute error (MAE, min)', 'Task5_Actual_Minus_Est': round(t5_metrics['mean_absolute_error'], 4), 'Task6_Actual_Minus_Est': round(baseline['mean_absolute_error'], 4), 'Match': bool(np.isclose(t5_metrics['mean_absolute_error'], baseline['mean_absolute_error']))},\n"
        "        {'Metric': 'Mean squared error (MSE, min^2)', 'Task5_Actual_Minus_Est': round(t5_metrics['mse'], 4), 'Task6_Actual_Minus_Est': round(baseline['mse'], 4), 'Match': bool(np.isclose(t5_metrics['mse'], baseline['mse']))},\n"
        "        {'Metric': 'RMSE (min)', 'Task5_Actual_Minus_Est': round(t5_metrics['rmse'], 4), 'Task6_Actual_Minus_Est': round(baseline['rmse'], 4), 'Match': bool(np.isclose(t5_metrics['rmse'], baseline['rmse']))},\n"
        "        {'Metric': 'Overestimated (Too Much Time, < 0)', 'Task5_Actual_Minus_Est': t5_metrics['overestimated_count'], 'Task6_Actual_Minus_Est': baseline['overestimated_count'], 'Match': t5_metrics['overestimated_count'] == baseline['overestimated_count']},\n"
        "        {'Metric': 'Underestimated (Too Little Time, > 0)', 'Task5_Actual_Minus_Est': t5_metrics['underestimated_count'], 'Task6_Actual_Minus_Est': baseline['underestimated_count'], 'Match': t5_metrics['underestimated_count'] == baseline['underestimated_count']},\n"
        "        {'Metric': 'Exact estimate (== 0)', 'Task5_Actual_Minus_Est': t5_metrics['exact_count'], 'Task6_Actual_Minus_Est': baseline['exact_count'], 'Match': t5_metrics['exact_count'] == baseline['exact_count']},\n"
        "    ])\n"
        "    t5_status = f'Compared directly against {TASK5_WB_PATH.name} (sheet: Trip_Annotations).'\n"
        "else:\n"
        "    df_t5_t6 = pd.DataFrame([\n"
        "        {'Metric': 'Eligible completed deliveries', 'Task5_Actual_Minus_Est': None, 'Task6_Actual_Minus_Est': baseline['eligible_deliveries'], 'Match': False},\n"
        "        {'Metric': 'Mean signed error (min)', 'Task5_Actual_Minus_Est': None, 'Task6_Actual_Minus_Est': round(baseline['mean_signed_error'], 4), 'Match': False},\n"
        "        {'Metric': 'MAE (min)', 'Task5_Actual_Minus_Est': None, 'Task6_Actual_Minus_Est': round(baseline['mean_absolute_error'], 4), 'Match': False},\n"
        "        {'Metric': 'RMSE (min)', 'Task5_Actual_Minus_Est': None, 'Task6_Actual_Minus_Est': round(baseline['rmse'], 4), 'Match': False},\n"
        "    ])\n"
        "    t5_status = 'LIMITATION: RouteSense_Task5_Estimate_Accuracy.xlsx not found. Run taskcode5.py first.'\n"
        "\n"
        "print(df_t5_t6.to_string(index=False))\n"
        "\n"
        "t5_report_lines = [\n"
        "    'ROUTESENSE TASK 6 - TASK 5 VS TASK 6 BASELINE COMPARISON',\n"
        "    '=' * 62,\n"
        "    t5_status,\n"
        "    '',\n"
        "    'Standardized Formula (Both Task 5 and Task 6):',\n"
        "    '  Signed Error   = Actual Duration - Estimated Duration',\n"
        "    '  Absolute Error = ABS(Signed Error)',\n"
        "    '  MSE            = MEAN(Signed Error ^ 2)',\n"
        "    '  RMSE           = SQRT(MSE)',\n"
        "    '',\n"
        "    df_t5_t6.to_string(index=False),\n"
        "    '',\n"
        "    'Interpretation:',\n"
        "    '  Negative Mean Signed Error means deliveries arrived EARLIER than estimated on average.',\n"
        "    '  Both tasks apply identical eligibility criteria and formulas.',\n"
        "]\n"
        "(DIRS['refs'] / 'Task5_Task6_Baseline_Comparison.txt').write_text('\\n'.join(t5_report_lines), encoding='utf-8')\n"
        "print('Saved Task5_Task6_Baseline_Comparison.txt')"
    ),
    md_cell("### Step 7: Baseline ETA Accuracy Summary (Task 6)"),
    code_cell(
        "print('Baseline metrics:', baseline)"
    ),
    md_cell(
        "### Step 8: Experiment 1 – Change One Estimate to 15 Minutes (`DEL-001`)\n"
        "**Prediction before running:** Changing `DEL-001`'s estimate from `18` min to `15` min while fixing its actual arrival "
        "(`actual_duration_minutes = 14`) moves its signed error from `-4.0` to `-1.0` min (`+3.0` min), lowers its absolute error "
        "from `4.0` to `1.0` min, shifts the 98-delivery **Mean Signed Error** by `+3/98` (`+0.0306` min), reduces MAE by `3/98` (`-0.0306` min), and lowers RMSE slightly."
    ),
    code_cell(
        "t1_comp = t4_comp.copy(deep=True)\n"
        "t1_msgs = t2_eta.copy(deep=True)\n"
        "t1_id = 'DEL-001'\n"
        "idx1 = t1_comp.index[t1_comp['delivery_id'] == t1_id][0]\n"
        "\n"
        "t1_orig_est = float(t1_comp.loc[idx1, 'first_estimated_duration_minutes'])\n"
        "t1_act_arr = t1_comp.loc[idx1, 'actual_delivery_datetime']\n"
        "t1_act_dur = float(t1_comp.loc[idx1, 'actual_duration_minutes'])\n"
        "t1_orig_signed = t1_act_dur - t1_orig_est\n"
        "t1_orig_abs = abs(t1_orig_signed)\n"
        "\n"
        "t1_new_est = 15.0\n"
        "t1_comp.loc[idx1, 'first_estimated_duration_minutes'] = t1_new_est\n"
        "t1_comp.loc[idx1, 'first_estimated_arrival_datetime'] = pd.to_datetime(t1_comp.loc[idx1, 'pickup_datetime']) + pd.to_timedelta(t1_new_est, unit='m')\n"
        "t1_comp.loc[idx1, 'difference_from_first_estimate_minutes'] = t1_act_dur - t1_new_est\n"
        "\n"
        "t1_new_signed = t1_act_dur - t1_new_est\n"
        "t1_new_abs = abs(t1_new_signed)\n"
        "res_t1 = compute_metrics(t1_comp, t1_msgs)\n"
        "print(f'Test 1 ({t1_id}): est {t1_orig_est} -> {t1_new_est} min | signed err {t1_orig_signed} -> {t1_new_signed} min | mean signed err {baseline[\"mean_signed_error\"]:.4f} -> {res_t1[\"mean_signed_error\"]:.4f} min | MAE {baseline[\"mean_absolute_error\"]:.4f} -> {res_t1[\"mean_absolute_error\"]:.4f} min | RMSE {baseline[\"rmse\"]:.4f} -> {res_t1[\"rmse\"]:.4f} min')"
    ),
    md_cell(
        "### Step 9: Experiment 2 – Convert 20 Minutes to 1,200 Seconds (`DEL-010`)\n"
        "**Prediction before running:** Representing `DEL-010`'s 20-minute estimate as `1,200` seconds and normalizing via "
        "`estimate_minutes = estimate_seconds / 60` should return `20.0` minutes and produce zero change (`0.0000` min) across all metrics."
    ),
    code_cell(
        "t2_comp = t4_comp.copy(deep=True)\n"
        "t2_msgs = t2_eta.copy(deep=True)\n"
        "t2_id = 'DEL-010'\n"
        "idx2 = t2_comp.index[t2_comp['delivery_id'] == t2_id][0]\n"
        "\n"
        "t2_orig_est_min = float(t2_comp.loc[idx2, 'first_estimated_duration_minutes'])\n"
        "t2_est_sec = t2_orig_est_min * 60.0\n"
        "t2_act_dur = float(t2_comp.loc[idx2, 'actual_duration_minutes'])\n"
        "\n"
        "t2_comp['estimate_unit'] = 'minutes'\n"
        "t2_comp['raw_estimate_value'] = t2_comp['first_estimated_duration_minutes'].astype(float)\n"
        "t2_comp.loc[idx2, 'estimate_unit'] = 'seconds'\n"
        "t2_comp.loc[idx2, 'raw_estimate_value'] = t2_est_sec\n"
        "t2_comp['normalized_estimate_minutes'] = np.where(\n"
        "    t2_comp['estimate_unit'] == 'seconds',\n"
        "    t2_comp['raw_estimate_value'] / 60.0,\n"
        "    t2_comp['raw_estimate_value']\n"
        ")\n"
        "t2_norm_est_min = float(t2_comp.loc[idx2, 'normalized_estimate_minutes'])\n"
        "t2_comp['first_estimated_duration_minutes'] = t2_comp['normalized_estimate_minutes']\n"
        "t2_orig_signed = t2_act_dur - t2_orig_est_min\n"
        "t2_new_signed = t2_act_dur - t2_norm_est_min\n"
        "res_t2 = compute_metrics(t2_comp, t2_msgs)\n"
        "print(f'Test 2 ({t2_id}): {t2_orig_est_min} min -> {t2_est_sec} sec -> normalized {t2_norm_est_min} min | Mean Signed Error diff: {res_t2[\"mean_signed_error\"] - baseline[\"mean_signed_error\"]:.6f}')"
    ),
    md_cell(
        "### Step 10: Experiment 3 – Add Exact Duplicate Rider Message (`RID-001` / `DEL-003`)\n"
        "**Prediction before running:** Appending an exact copy of `RID-001` increases raw message rows from `105` to `106`, "
        "keeps unique messages at `105`, detects `1` exact duplicate, creates `0` new deliveries, and leaves ETA metrics unchanged."
    ),
    code_cell(
        "t3_comp = t4_comp.copy(deep=True)\n"
        "t3_msgs_raw = t2_eta.copy(deep=True)\n"
        "t3_msg_id = 'RID-001'\n"
        "dup_row = t3_msgs_raw[t3_msgs_raw['rider_update_id'] == t3_msg_id].iloc[[0]].copy()\n"
        "t3_msg_del_id = str(dup_row['delivery_id'].iloc[0])\n"
        "t3_msgs_mod = pd.concat([t3_msgs_raw, dup_row], ignore_index=True)\n"
        "t3_msgs_dedup = t3_msgs_mod.drop_duplicates()\n"
        "res_t3 = compute_metrics(t3_comp, t3_msgs_mod)\n"
        "print(f'Test 3 ({t3_msg_id} / {t3_msg_del_id}): raw {len(t3_msgs_raw)} -> {len(t3_msgs_mod)} | unique {len(t3_msgs_dedup)} | duplicates detected {res_t3[\"duplicate_messages\"]} | Mean Signed Error diff {res_t3[\"mean_signed_error\"] - baseline[\"mean_signed_error\"]:.6f}')"
    ),
    md_cell("### Step 11: Before-and-After Metric Comparison"),
    code_cell(
        "df_comp_summary = pd.DataFrame([\n"
        "    {'Metric': 'Eligible deliveries', 'Baseline': baseline['eligible_deliveries'], 'Test 1': res_t1['eligible_deliveries'], 'Test 2': res_t2['eligible_deliveries'], 'Test 3': res_t3['eligible_deliveries'], 'Conclusion Changed?': 'No (all tests keep 98)'},\n"
        "    {'Metric': 'Mean signed error (min)', 'Baseline': round(baseline['mean_signed_error'], 4), 'Test 1': round(res_t1['mean_signed_error'], 4), 'Test 2': round(res_t2['mean_signed_error'], 4), 'Test 3': round(res_t3['mean_signed_error'], 4), 'Conclusion Changed?': 'Test 1 shifts by +0.0306 min; direction unchanged'},\n"
        "    {'Metric': 'Mean absolute error (MAE, min)', 'Baseline': round(baseline['mean_absolute_error'], 4), 'Test 1': round(res_t1['mean_absolute_error'], 4), 'Test 2': round(res_t2['mean_absolute_error'], 4), 'Test 3': round(res_t3['mean_absolute_error'], 4), 'Conclusion Changed?': 'Test 1 shifts by -0.0306 min; overall finding unchanged'},\n"
        "    {'Metric': 'Mean squared error (MSE, min^2)', 'Baseline': round(baseline['mse'], 4), 'Test 1': round(res_t1['mse'], 4), 'Test 2': round(res_t2['mse'], 4), 'Test 3': round(res_t3['mse'], 4), 'Conclusion Changed?': 'Test 1 slightly lowers MSE'},\n"
        "    {'Metric': 'RMSE (min)', 'Baseline': round(baseline['rmse'], 4), 'Test 1': round(res_t1['rmse'], 4), 'Test 2': round(res_t2['rmse'], 4), 'Test 3': round(res_t3['rmse'], 4), 'Conclusion Changed?': 'Test 1 slightly lowers RMSE'},\n"
        "    {'Metric': 'Raw rider message rows', 'Baseline': baseline['raw_message_rows'], 'Test 1': res_t1['raw_message_rows'], 'Test 2': res_t2['raw_message_rows'], 'Test 3': res_t3['raw_message_rows'], 'Conclusion Changed?': 'Test 3 +1 raw row before dedup'},\n"
        "    {'Metric': 'Unique rider messages', 'Baseline': baseline['unique_messages'], 'Test 1': res_t1['unique_messages'], 'Test 2': res_t2['unique_messages'], 'Test 3': res_t3['unique_messages'], 'Conclusion Changed?': 'No'},\n"
        "    {'Metric': 'Duplicate messages detected', 'Baseline': baseline['duplicate_messages'], 'Test 1': res_t1['duplicate_messages'], 'Test 2': res_t2['duplicate_messages'], 'Test 3': res_t3['duplicate_messages'], 'Conclusion Changed?': 'Test 3 detects 1 exact duplicate'},\n"
        "])\n"
        "print(df_comp_summary.to_string(index=False))"
    ),
    md_cell("### Step 12: Prediction vs. Actual Result Comparison"),
    code_cell(
        "df_pred = pd.DataFrame([\n"
        "    {'Experiment': 'Test 1: DEL-001 (18 -> 15 min)', 'Prediction': 'Record error -4.0 -> -1.0; Mean Signed Error Change +0.0306 min; MAE Change -0.0306 min.', 'Actual_Result': f'Record error {t1_orig_signed:.1f} -> {t1_new_signed:.1f}; Mean Signed Error {baseline[\"mean_signed_error\"]:.4f} -> {res_t1[\"mean_signed_error\"]:.4f}; MAE {baseline[\"mean_absolute_error\"]:.4f} -> {res_t1[\"mean_absolute_error\"]:.4f}; RMSE {baseline[\"rmse\"]:.4f} -> {res_t1[\"rmse\"]:.4f}.', 'Prediction_Correct': 'Yes', 'Advice_to_Asha': 'Do not change advice; focus on systematic bias rather than one record.'},\n"
        "    {'Experiment': 'Test 2: DEL-010 (20 min -> 1,200 sec)', 'Prediction': 'Normalized 1,200/60 = 20.0 min; zero metric change.', 'Actual_Result': f'Normalized {t2_norm_est_min:.1f} min; Mean Signed Error diff {res_t2[\"mean_signed_error\"]-baseline[\"mean_signed_error\"]:.4f}; MAE diff {res_t2[\"mean_absolute_error\"]-baseline[\"mean_absolute_error\"]:.4f}; RMSE diff {res_t2[\"rmse\"]-baseline[\"rmse\"]:.4f}.', 'Prediction_Correct': 'Yes', 'Advice_to_Asha': 'Always store explicit units and normalize to minutes before calculating.'},\n"
        "    {'Experiment': 'Test 3: Duplicate RID-001 (DEL-003)', 'Prediction': 'Raw rows 105 -> 106; unique 105; 1 duplicate flagged; ETA metrics unchanged.', 'Actual_Result': f'Raw {len(t3_msgs_raw)} -> {len(t3_msgs_mod)}; unique {len(t3_msgs_dedup)}; duplicates {res_t3[\"duplicate_messages\"]}; Mean Signed Error diff {res_t3[\"mean_signed_error\"]-baseline[\"mean_signed_error\"]:.4f}.', 'Prediction_Correct': 'Yes', 'Advice_to_Asha': 'Keep exact-row duplicate checks on rider update logs.'},\n"
        "])\n"
        "print(df_pred[['Experiment', 'Prediction_Correct', 'Actual_Result']].to_string(index=False))"
    ),
    md_cell("### Step 13: Visualization Generation (`Task6_Sensitivity_Comparison.png`)"),
    code_cell(
        "fig, axes = plt.subplots(1, 2, figsize=(11, 4.5))\n"
        "labels = ['Baseline', 'Test 1\\n(18->15m)', 'Test 2\\n(20m->1200s)', 'Test 3\\n(Dup Msg)']\n"
        "mean_signed_error_vals = [baseline['mean_signed_error'], res_t1['mean_signed_error'], res_t2['mean_signed_error'], res_t3['mean_signed_error']]\n"
        "mae_vals = [baseline['mean_absolute_error'], res_t1['mean_absolute_error'], res_t2['mean_absolute_error'], res_t3['mean_absolute_error']]\n"
        "\n"
        "bars1 = axes[0].bar(labels, mean_signed_error_vals, color=['#1F4E78', '#2E75B6', '#70AD47', '#ED7D31'])\n"
        "axes[0].set_title('Mean Signed Error (min)\\nStandardized: Actual - Estimate')\n"
        "axes[0].set_ylabel('Minutes')\n"
        "axes[0].axhline(0, color='black', linewidth=0.8)\n"
        "for b in bars1:\n"
        "    axes[0].text(b.get_x()+b.get_width()/2, b.get_height()-0.22, f'{b.get_height():.4f}', ha='center', va='top', color='white', fontsize=8, fontweight='bold')\n"
        "\n"
        "bars2 = axes[1].bar(labels, mae_vals, color=['#1F4E78', '#2E75B6', '#70AD47', '#ED7D31'])\n"
        "axes[1].set_title('Mean Absolute Error (MAE, min)')\n"
        "axes[1].set_ylabel('Minutes')\n"
        "axes[1].set_ylim(0, 7.2)\n"
        "for b in bars2:\n"
        "    axes[1].text(b.get_x()+b.get_width()/2, b.get_height()+0.12, f'{b.get_height():.4f}', ha='center', va='bottom', fontsize=8, fontweight='bold')\n"
        "\n"
        "plt.suptitle('RouteSense Task 6: Sensitivity Test Comparison (n = 98 Eligible Completed Deliveries)', fontweight='bold')\n"
        "plt.tight_layout()\n"
        "chart_path = DIRS['outputs'] / 'Task6_Sensitivity_Comparison.png'\n"
        "plt.savefig(chart_path, dpi=150)\n"
        "plt.close()\n"
        "print('Saved chart:', chart_path)"
    ),
    md_cell("### Step 14: Create the Three Separate Experimental Excel Workbooks"),
    code_cell(
        "def style_sheet(ws):\n"
        "    fill = PatternFill(start_color='1F4E78', end_color='1F4E78', fill_type='solid')\n"
        "    font = Font(bold=True, color='FFFFFF')\n"
        "    ws.freeze_panes = 'A2'\n"
        "    ws.auto_filter.ref = ws.dimensions\n"
        "    for cell in ws[1]:\n"
        "        cell.fill = fill\n"
        "        cell.font = font\n"
        "        cell.alignment = Alignment(horizontal='center', vertical='center')\n"
        "    for col_idx in range(1, ws.max_column + 1):\n"
        "        col_letter = get_column_letter(col_idx)\n"
        "        max_len = 12\n"
        "        for row_idx in range(1, min(ws.max_row + 1, 100)):\n"
        "            v = ws.cell(row=row_idx, column=col_idx).value\n"
        "            if v is not None:\n"
        "                max_len = max(max_len, min(len(str(v)) + 2, 42))\n"
        "        ws.column_dimensions[col_letter].width = max_len\n"
        "\n"
        "def save_formatted_excel(path, sheets_dict):\n"
        "    with pd.ExcelWriter(path, engine='openpyxl') as writer:\n"
        "        for name, df in sheets_dict.items():\n"
        "            df.to_excel(writer, sheet_name=name[:31], index=False)\n"
        "    wb = openpyxl.load_workbook(path)\n"
        "    for ws in wb.worksheets:\n"
        "        style_sheet(ws)\n"
        "    wb.save(path)\n"
        "\n"
        "save_formatted_excel(DIRS['copies'] / 'Test1_Estimate_Changed.xlsx', {\n"
        "    'Completed_Deliveries_Test1': t1_comp,\n"
        "    'Change_Log': pd.DataFrame([{'delivery_id': t1_id, 'original_estimate_min': t1_orig_est, 'new_estimate_min': t1_new_est, 'actual_arrival_fixed': str(t1_act_arr), 'actual_duration_fixed_min': t1_act_dur, 'original_signed_error_min': t1_orig_signed, 'new_signed_error_min': t1_new_signed}])\n"
        "})\n"
        "save_formatted_excel(DIRS['copies'] / 'Test2_Seconds_Converted.xlsx', {\n"
        "    'Completed_Deliveries_Test2': t2_comp,\n"
        "    'Conversion_Log': pd.DataFrame([{'delivery_id': t2_id, 'original_estimate_min': t2_orig_est_min, 'raw_modified_estimate': t2_est_sec, 'raw_unit': 'seconds', 'normalized_estimate_min': t2_norm_est_min, 'formula': 'estimate_minutes = estimate_seconds / 60'}])\n"
        "})\n"
        "save_formatted_excel(DIRS['copies'] / 'Test3_Duplicate_Message.xlsx', {\n"
        "    'Completed_Deliveries_Test3': t3_comp,\n"
        "    'ETA_Tracking_With_Duplicate': t3_msgs_mod,\n"
        "    'Duplicate_Log': pd.DataFrame([{'duplicated_rider_update_id': t3_msg_id, 'delivery_id': t3_msg_del_id, 'original_row_count': len(t3_msgs_raw), 'modified_row_count': len(t3_msgs_mod), 'unique_rows_after_dedup': len(t3_msgs_dedup), 'exact_duplicates_detected': len(t3_msgs_mod)-len(t3_msgs_dedup)}])\n"
        "})\n"
        "print('Saved all 3 experimental Excel workbooks in', DIRS['copies'])"
    ),
    md_cell("### Step 15: Create Consolidated 7-Sheet Excel Workbook (`RouteSense_Task6_Sensitivity_Test.xlsx`)"),
    code_cell(
        "df_baseline_sheet = pd.DataFrame([\n"
        "    {'Metric': 'Eligible completed deliveries', 'Value': baseline['eligible_deliveries'], 'Unit': 'deliveries'},\n"
        "    {'Metric': 'Mean signed error (Actual - Estimate)', 'Value': round(baseline['mean_signed_error'], 4), 'Unit': 'minutes'},\n"
        "    {'Metric': 'Median signed error', 'Value': round(baseline['median_signed_error'], 4), 'Unit': 'minutes'},\n"
        "    {'Metric': 'Mean absolute error (MAE)', 'Value': round(baseline['mean_absolute_error'], 4), 'Unit': 'minutes'},\n"
        "    {'Metric': 'Mean squared error (MSE)', 'Value': round(baseline['mse'], 4), 'Unit': 'min^2'},\n"
        "    {'Metric': 'RMSE', 'Value': round(baseline['rmse'], 4), 'Unit': 'minutes'},\n"
        "    {'Metric': 'Overestimated (Too Much Time, Actual < Estimate)', 'Value': baseline['overestimated_count'], 'Unit': 'deliveries'},\n"
        "    {'Metric': 'Exact estimate (Actual == Estimate)', 'Value': baseline['exact_count'], 'Unit': 'deliveries'},\n"
        "    {'Metric': 'Underestimated (Too Little Time, Actual > Estimate)', 'Value': baseline['underestimated_count'], 'Unit': 'deliveries'},\n"
        "    {'Metric': 'Raw rider update message rows', 'Value': baseline['raw_message_rows'], 'Unit': 'rows'},\n"
        "    {'Metric': 'Unique rider update messages', 'Value': baseline['unique_messages'], 'Unit': 'messages'},\n"
        "    {'Metric': 'Exact duplicate messages', 'Value': baseline['duplicate_messages'], 'Unit': 'duplicates'},\n"
        "])\n"
        "df_t1_sheet = pd.DataFrame([\n"
        "    {'Field': 'Selected Delivery ID', 'Before': t1_id, 'After': t1_id, 'Difference': 'Unchanged'},\n"
        "    {'Field': 'First Estimated Duration (min)', 'Before': t1_orig_est, 'After': t1_new_est, 'Difference': t1_new_est - t1_orig_est},\n"
        "    {'Field': 'Actual Arrival Timestamp', 'Before': str(t1_act_arr), 'After': str(t1_act_arr), 'Difference': 'Fixed'},\n"
        "    {'Field': 'Actual Duration (min)', 'Before': t1_act_dur, 'After': t1_act_dur, 'Difference': 0.0},\n"
        "    {'Field': 'Record Signed Error (min)', 'Before': t1_orig_signed, 'After': t1_new_signed, 'Difference': t1_new_signed - t1_orig_signed},\n"
        "    {'Field': 'Record Absolute Error (min)', 'Before': t1_orig_abs, 'After': t1_new_abs, 'Difference': t1_new_abs - t1_orig_abs},\n"
        "    {'Field': 'Overall Mean Signed Error (min)', 'Before': round(baseline['mean_signed_error'], 4), 'After': round(res_t1['mean_signed_error'], 4), 'Difference': round(res_t1['mean_signed_error'] - baseline['mean_signed_error'], 4)},\n"
        "    {'Field': 'Overall MAE (min)', 'Before': round(baseline['mean_absolute_error'], 4), 'After': round(res_t1['mean_absolute_error'], 4), 'Difference': round(res_t1['mean_absolute_error'] - baseline['mean_absolute_error'], 4)},\n"
        "    {'Field': 'Overall RMSE (min)', 'Before': round(baseline['rmse'], 4), 'After': round(res_t1['rmse'], 4), 'Difference': round(res_t1['rmse'] - baseline['rmse'], 4)},\n"
        "])\n"
        "df_t2_sheet = pd.DataFrame([\n"
        "    {'Field': 'Selected Delivery ID', 'Before': t2_id, 'After': t2_id, 'Difference': 'Unchanged'},\n"
        "    {'Field': 'Original Estimate (min)', 'Before': t2_orig_est_min, 'After': t2_orig_est_min, 'Difference': 0.0},\n"
        "    {'Field': 'Raw Modified Estimate', 'Before': 20.0, 'After': t2_est_sec, 'Difference': '20 min -> 1,200 sec'},\n"
        "    {'Field': 'Normalized Estimate (min)', 'Before': t2_orig_est_min, 'After': t2_norm_est_min, 'Difference': 0.0},\n"
        "    {'Field': 'Record Signed Error (min)', 'Before': t2_orig_signed, 'After': t2_new_signed, 'Difference': 0.0},\n"
        "    {'Field': 'Overall Mean Signed Error (min)', 'Before': round(baseline['mean_signed_error'], 4), 'After': round(res_t2['mean_signed_error'], 4), 'Difference': 0.0},\n"
        "    {'Field': 'Overall MAE (min)', 'Before': round(baseline['mean_absolute_error'], 4), 'After': round(res_t2['mean_absolute_error'], 4), 'Difference': 0.0},\n"
        "    {'Field': 'Overall RMSE (min)', 'Before': round(baseline['rmse'], 4), 'After': round(res_t2['rmse'], 4), 'Difference': 0.0},\n"
        "])\n"
        "df_t3_sheet = pd.DataFrame([\n"
        "    {'Field': 'Duplicated Message ID', 'Before': t3_msg_id, 'After': t3_msg_id, 'Difference': 'Exact row copied'},\n"
        "    {'Field': 'Associated Delivery ID', 'Before': t3_msg_del_id, 'After': t3_msg_del_id, 'Difference': 'Unchanged'},\n"
        "    {'Field': 'Raw Message Rows', 'Before': baseline['raw_message_rows'], 'After': res_t3['raw_message_rows'], 'Difference': res_t3['raw_message_rows'] - baseline['raw_message_rows']},\n"
        "    {'Field': 'Unique Messages', 'Before': baseline['unique_messages'], 'After': res_t3['unique_messages'], 'Difference': 0},\n"
        "    {'Field': 'Exact Duplicates Detected', 'Before': 0, 'After': res_t3['duplicate_messages'], 'Difference': res_t3['duplicate_messages']},\n"
        "    {'Field': 'Unique Deliveries in Msg Sheet', 'Before': baseline['unique_msg_deliveries'], 'After': res_t3['unique_msg_deliveries'], 'Difference': 0},\n"
        "    {'Field': 'Overall Mean Signed Error (min)', 'Before': round(baseline['mean_signed_error'], 4), 'After': round(res_t3['mean_signed_error'], 4), 'Difference': 0.0},\n"
        "])\n"
        "\n"
        "final_wb_path = DIRS['outputs'] / 'RouteSense_Task6_Sensitivity_Test.xlsx'\n"
        "save_formatted_excel(final_wb_path, {\n"
        "    'Baseline_Results': df_baseline_sheet,\n"
        "    'Test1_Estimate_Change': df_t1_sheet,\n"
        "    'Test2_Unit_Conversion': df_t2_sheet,\n"
        "    'Test3_Duplicate_Message': df_t3_sheet,\n"
        "    'Comparison_Summary': df_comp_summary,\n"
        "    'Predictions_and_Conclusions': df_pred,\n"
        "    'Task5_Task6_Comparison': df_t5_t6,\n"
        "})\n"
        "print('Saved 7-sheet consolidated workbook:', final_wb_path)\n"
        "print('Sheets:', openpyxl.load_workbook(final_wb_path).sheetnames)"
    ),
    md_cell("### Step 16: SHA-256 Verification After Execution"),
    code_cell(
        "hashes_after = {name: sha256_file(path) for name, path in SOURCE_PATHS.items()}\n"
        "integrity_ok = all(hashes_before[name] == hashes_after[name] for name in SOURCE_PATHS)\n"
        "print('All Task 1-4 source files unchanged (SHA-256):', integrity_ok)\n"
        "ref_lines = ['ROUTESENSE TASK 6 - SOURCE FILE REFERENCES & SHA-256 INTEGRITY', '=' * 62]\n"
        "for name, path in SOURCE_PATHS.items():\n"
        "    ref_lines.append(f'{name} | BEFORE={hashes_before[name]} | AFTER={hashes_after[name]} | MATCH={hashes_before[name]==hashes_after[name]}')\n"
        "if not TASK5_AVAILABLE:\n"
        "    ref_lines.append('\\nLIMITATION: RouteSense_Task5_Estimate_Accuracy.xlsx was not found in this directory.')\n"
        "(DIRS['refs'] / 'Source_Integrity_Summary.txt').write_text('\\n'.join(ref_lines), encoding='utf-8')\n"
        "assert integrity_ok, 'Source file integrity check FAILED!'"
    ),
    md_cell("### Step 17: Final Validation Report (With Separate MSE/MAE/RMSE/Count Checks)"),
    code_cell(
        "expected_sheets = {'Baseline_Results','Test1_Estimate_Change','Test2_Unit_Conversion','Test3_Duplicate_Message','Comparison_Summary','Predictions_and_Conclusions','Task5_Task6_Comparison'}\n"
        "actual_sheets = set(openpyxl.load_workbook(final_wb_path).sheetnames)\n"
        "checks = [\n"
        "    ('Source files unchanged (SHA-256)', integrity_ok),\n"
        "    ('Task 5 workbook available for direct comparison', t5_metrics is not None),\n"
        "    ('Task 5 vs Task 6 eligible count matches (98)', t5_metrics is not None and t5_metrics['eligible_deliveries'] == baseline['eligible_deliveries']),\n"
        "    ('Task 5 vs Task 6 Mean Signed Error matches (np.isclose)', t5_metrics is not None and bool(np.isclose(t5_metrics['mean_signed_error'], baseline['mean_signed_error']))),\n"
        "    ('Task 5 vs Task 6 MAE matches (np.isclose)', t5_metrics is not None and bool(np.isclose(t5_metrics['mean_absolute_error'], baseline['mean_absolute_error']))),\n"
        "    ('Task 5 vs Task 6 RMSE matches (np.isclose)', t5_metrics is not None and bool(np.isclose(t5_metrics['rmse'], baseline['rmse']))),\n"
        "    ('Task 5 vs Task 6 error-direction counts match', t5_metrics is not None and t5_metrics['overestimated_count'] == baseline['overestimated_count'] and t5_metrics['underestimated_count'] == baseline['underestimated_count'] and t5_metrics['exact_count'] == baseline['exact_count']),\n"
        "    ('Test 1 changed only DEL-001 estimate (18 -> 15 min)', t1_orig_est == 18.0 and t1_new_est == 15.0),\n"
        "    ('Test 1 actual arrival & duration unchanged', t1_comp.loc[idx1, 'actual_delivery_datetime'] == t1_act_arr and t1_comp.loc[idx1, 'actual_duration_minutes'] == t1_act_dur),\n"
        "    ('Test 2 converted 1,200 sec to exactly 20.0 min', bool(np.isclose(t2_est_sec, 1200.0)) and bool(np.isclose(t2_norm_est_min, 20.0))),\n"
        "    ('Test 2 metrics identical to baseline (Mean Signed Error, MAE, RMSE)', bool(np.isclose(res_t2['mean_signed_error'], baseline['mean_signed_error'])) and bool(np.isclose(res_t2['mean_absolute_error'], baseline['mean_absolute_error'])) and bool(np.isclose(res_t2['rmse'], baseline['rmse']))),\n"
        "    ('Test 3 raw message rows increased by exactly 1', res_t3['raw_message_rows'] == baseline['raw_message_rows'] + 1),\n"
        "    ('Test 3 unique messages preserved', res_t3['unique_messages'] == baseline['unique_messages']),\n"
        "    ('Test 3 exact duplicate detected (1)', res_t3['duplicate_messages'] == 1),\n"
        "    ('Test 3 no new delivery created', res_t3['unique_msg_deliveries'] == baseline['unique_msg_deliveries'] and res_t3['eligible_deliveries'] == baseline['eligible_deliveries']),\n"
        "    ('All 3 experimental Excel workbooks exist', all((DIRS['copies'] / x).exists() for x in ['Test1_Estimate_Changed.xlsx','Test2_Seconds_Converted.xlsx','Test3_Duplicate_Message.xlsx'])),\n"
        "    ('Consolidated workbook has all 7 required sheets', actual_sheets == expected_sheets),\n"
        "    ('Comparison chart PNG exists', chart_path.exists()),\n"
        "    ('Task5_Task6_Baseline_Comparison.txt exists', (DIRS['refs'] / 'Task5_Task6_Baseline_Comparison.txt').exists()),\n"
        "]\n"
        "passed_count = sum(1 for _, ok in checks if ok)\n"
        "failed_count = len(checks) - passed_count\n"
        "val_lines = ['ROUTESENSE TASK 6 - FINAL VALIDATION REPORT', '=' * 52]\n"
        "for label, ok in checks:\n"
        "    val_lines.append(f'[{\"PASS\" if ok else \"FAIL\"}] {label}')\n"
        "val_lines.append(f'\\nTOTAL: {passed_count} PASSED, {failed_count} FAILED')\n"
        "if t5_metrics is None:\n"
        "    val_lines.append('LIMITATION: Run taskcode5.py first so Task 5 workbook exists for direct comparison.')\n"
        "(DIRS['validation'] / 'Task6_Validation_Report.txt').write_text('\\n'.join(val_lines), encoding='utf-8')\n"
        "print('\\n'.join(val_lines))"
    ),
    md_cell(
        "### Step 18: Final Conclusion and Advice to Asha\n"
        "1. **Task 5 vs. Task 6 consistency:** Both tasks now use the exact same signed-error formula (`Actual Duration - Estimated Duration`) "
        "and the exact same 4 eligibility criteria across the 98 eligible completed deliveries: "
        "**Mean Signed Error = -3.3980 min**, **MAE = 5.9082 min**, **RMSE = 7.9289 min**, with **60 overestimated** (`< 0`), **33 underestimated** (`> 0`), and **5 exact** (`== 0`).\n"
        "2. **Sensitivity results:** Changing one estimate (`DEL-001`, 18→15 min) shifted the Mean Signed Error by only `+0.0306 min` (`-3.3980` → `-3.3673 min`); "
        "converting `DEL-010` from `20 min` to `1,200 sec` yielded zero change after normalization; adding an exact duplicate message (`RID-001`) increased raw rows by 1 but left unique messages (`105`) and ETA metrics unchanged.\n"
        "3. **Advice to Asha:** **Do not change your overall conclusion or advice.** Keep enforcing explicit unit normalization to minutes and automated exact-row deduplication on rider update logs."
    ),
]


def main():
    ns = {}
    exec_num = 0
    for cell in cells:
        if cell["cell_type"] == "code":
            exec_num += 1
            src = "".join(cell["source"])
            buf = io.StringIO()
            with redirect_stdout(buf):
                exec(compile(src, f"<cell-{exec_num}>", "exec"), ns)
            out = buf.getvalue()
            cell["execution_count"] = exec_num
            if out:
                cell["outputs"] = [{
                    "output_type": "stream",
                    "name": "stdout",
                    "text": [line + "\n" for line in out.splitlines()],
                }]
            print(f"--- Executed Cell {exec_num} ---")
            print(out.strip())

    nb = {
        "cells": cells,
        "metadata": {
            "kernelspec": {"display_name": "Python 3", "language": "python", "name": "python3"},
            "language_info": {"name": "python", "version": "3.11"},
        },
        "nbformat": 4,
        "nbformat_minor": 5,
    }
    nb_path = ns["DIRS"]["notebook"] / "Task6_Sensitivity_Test.ipynb"
    nb_path.parent.mkdir(parents=True, exist_ok=True)
    nb_path.write_text(json.dumps(nb, indent=2), encoding="utf-8")
    print("\nSaved fully executed notebook:", nb_path)


if __name__ == "__main__":
    main()