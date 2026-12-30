from pathlib import Path
import hashlib
import json
import pandas as pd

ROOT = Path.cwd().resolve()
SKIP_DIRS = {".git"}

TEMP_PATTERNS = ("~$", ".tmp", ".bak")
TEMP_DIR_NAMES = {".ipynb_checkpoints", "__pycache__"}

def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()

def excel_content_signature(path: Path):
    """Hash sheet names + cell values to catch identical Excel data with different filenames."""
    try:
        xls = pd.ExcelFile(path, engine="openpyxl")
        parts = []
        for sheet in xls.sheet_names:
            df = pd.read_excel(xls, sheet_name=sheet).fillna("__NA__")
            parts.append(f"SHEET:{sheet}:{df.shape}:{df.to_csv(index=False)}")
        return hashlib.sha256("\n".join(parts).encode("utf-8", errors="replace")).hexdigest()
    except Exception:
        return None

def notebook_code_signature(path: Path):
    """Hash cell types + source text (ignores execution_count and outputs)."""
    try:
        nb = json.loads(path.read_text(encoding="utf-8"))
        cells_sig = [
            f"{c.get('cell_type')}:{''.join(c.get('source', []))}"
            for c in nb.get("cells", [])
        ]
        return hashlib.sha256("\n---\n".join(cells_sig).encode("utf-8")).hexdigest()
    except Exception:
        return None

def is_protected(rel_path: Path) -> bool:
    name = rel_path.name.lower()
    parts = {p.lower() for p in rel_path.parts}
    if "datasets" in parts or "01_uncleaned_dataset" in parts:
        return True
    protected_keywords = (
        "routesense_task1_deliveries",
        "routesense_task2_complete",
        "eta_tracking",
        "investigation_report",
        "issue_manifest",
        "cleaned_data",
        "cleaning_rules",
        "sensitivity",
        "taskcode4",
        "task4_data_cleaning",
    )
    return any(k in name for k in protected_keywords)

records = []
sha_map = {}
excel_map = {}
nb_map = {}

for p in sorted(ROOT.rglob("*")):
    if not p.is_file():
        continue
    rel = p.relative_to(ROOT)
    if any(part in SKIP_DIRS for part in rel.parts):
        continue

    is_temp = (
        p.name.startswith(TEMP_PATTERNS)
        or p.name.endswith((".tmp", ".bak", ".pyc"))
        or any(part in TEMP_DIR_NAMES for part in rel.parts)
    )
    fhash = sha256_file(p)
    ext = p.suffix.lower()

    status = "Unique"
    match_name = ""
    reason = "No identical file detected."
    rec = "KEEP"

    if is_temp:
        status = "Temporary / Generated"
        reason = "Temporary lock file, cache, or checkpoint folder."
        rec = "REMOVE"
    elif fhash in sha_map:
        status = "Exact Duplicate (SHA-256)"
        match_name = sha_map[fhash]
        reason = f"Identical SHA-256 hash ({fhash[:12]}...)."
        rec = "REVIEW" if is_protected(rel) else "REMOVE"
    else:
        sha_map[fhash] = str(rel)

        if ext in (".xlsx", ".xlsm") and not p.name.startswith("~$"):
            sig = excel_content_signature(p)
            if sig and sig in excel_map:
                status = "Content Duplicate (Excel)"
                match_name = excel_map[sig]
                reason = "Different file hash, but identical sheet names and data values."
                rec = "REVIEW"
            elif sig:
                excel_map[sig] = str(rel)

        elif ext == ".ipynb":
            sig = notebook_code_signature(p)
            if sig and sig in nb_map:
                status = "Content Duplicate (Notebook)"
                match_name = nb_map[sig]
                reason = "Identical cell source code (only outputs or metadata differ)."
                rec = "REVIEW"
            elif sig:
                nb_map[sig] = str(rel)

    records.append({
        "File Name": p.name,
        "Complete Folder Path": str(p.parent),
        "File Type": ext or "no_ext",
        "Status": status,
        "Matching File": match_name,
        "Reason": reason,
        "Recommendation": rec,
        "SHA-256": fhash,
        "Size (Bytes)": p.stat().st_size,
    })

df = pd.DataFrame(records)
out_csv = ROOT / "RouteSense_Duplicate_Audit_Report.csv"
df.to_csv(out_csv, index=False, encoding="utf-8")

print(f"Scanned {len(df)} files.")
print(df["Status"].value_counts().to_string())
print(f"\nSaved full audit table to: {out_csv}")