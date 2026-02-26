#!/usr/bin/env python3
"""
sync_xlsx_to_json.py
────────────────────
Updates data.json from the Excel workbook (refrence_review.xlsx).

Usage:
    python sync_xlsx_to_json.py                              # uses defaults below
    python sync_xlsx_to_json.py --xlsx refrence_review.xlsx --json data.json

Each Excel sheet maps to a section in data.json:
  Sheet "Datasets Features"            → data["datasets"] + data["total"]
  Sheet "Organs-Level Report"          → data["organs"]
  Sheet "Resolved Bias Evaluation"     → data["bias"]

The script preserves all other keys in data.json (columns, etc.)
and only overwrites the three sections listed above.
"""

import argparse
import json
import re
import sys
from pathlib import Path

try:
    from openpyxl import load_workbook
except ImportError:
    sys.exit("❌  openpyxl not found. Run:  pip install openpyxl")

# ─── defaults ────────────────────────────────────────────────────────────────
DEFAULT_XLSX = "refrence_review.xlsx"
DEFAULT_JSON = "data.json"

# ─── Sheet name patterns (substring match, case-insensitive) ─────────────────
SHEET_DATASETS = "datasets"          # "Datasets Features" / "Copy of Datasets features"
SHEET_ORGANS   = "organs-level"      # "Organs-Level Report"
SHEET_BIAS     = "bias"              # "Copy of Resolved_Bias_Evaluatio"

# ─── Column name aliases: JSON key → possible xlsx header spellings ───────────
# (The xlsx may use slightly different names than what data.json expects)
DATASET_NAME_MAP = {
    # xlsx dataset name  →  canonical JSON name
    "WAW-TACE":                             "WAW-TACE (Warsaw TACE)",
    "CT Lymph Nodes - Abd":                "CT Lymph Nodes",
    "ULS23":                               "ULS23 (Universal Lesion Segmentation 2023)",
}

# Fields that should be numeric
NUMERIC_FIELDS = {
    "year of publication", "citation", "# of centers",
    "# of new CTs (public)", "# of new CTs (private)",
    "# of new CTs (total)", "new cases percent(%)",
}

# Fields that are boolean (True/False)
BOOL_FIELDS = {"anomaly label \n(cancer, tumor, enlarge,..)"}

# Fields NOT to overwrite from xlsx if the xlsx cell is empty
# (keeps the rich narrative text already in data.json)
PRESERVE_IF_EMPTY = {
    'Labels for image/segmentation \n(what are the labels for CT scans. e.g: lebeled liver cancer or segmented liver cancer)',
    'Inclusion criteria \n(how they found CT scans. e.g. before kidney donation, pancreatic cancer patients)',
    'Who & How they did labeling\n(how they find these labeles. e.g. hospital information system (disease coding), clinican vavlidated, pathology confirmed)',
    'Who & How they did segmentation\n(who and how they segmented these images. Was there any doubel check or reportof inter-segmenter variability?)',
}

# ─── helpers ──────────────────────────────────────────────────────────────────

def clean(val):
    """Strip illegal XML chars and return None for empty/nan."""
    if val is None:
        return None
    s = str(val).strip()
    if s.lower() in ("", "none", "nan"):
        return None
    # Remove control characters except \n \t
    s = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]', '', s)
    return s or None


def coerce(field, val):
    """Type-coerce a value based on field name."""
    if val is None:
        return None
    if field in BOOL_FIELDS:
        if isinstance(val, bool):
            return val
        return str(val).strip().lower() in ("true", "1", "yes")
    if field in NUMERIC_FIELDS:
        raw = clean(val)
        if raw is None:
            return None
        try:
            f = float(raw)
            return int(f) if f == int(f) else round(f, 4)
        except ValueError:
            return raw
    cleaned = clean(val)
    return cleaned


def find_sheet(wb, keyword):
    """Return first sheet whose name contains keyword (case-insensitive)."""
    for name in wb.sheetnames:
        if keyword.lower() in name.lower():
            return wb[name]
    return None


def rows_to_dicts(ws, header_row=1, data_start=2):
    """Convert worksheet rows to list-of-dicts using header_row as keys."""
    headers = [c.value for c in ws[header_row]]
    result = []
    for row in ws.iter_rows(min_row=data_start, values_only=True):
        if all(v is None for v in row):
            continue
        d = {}
        for h, v in zip(headers, row):
            if h is not None:
                d[str(h).strip()] = v
        if d:
            result.append(d)
    return result


# ─── Section parsers ──────────────────────────────────────────────────────────

def parse_datasets(ws):
    """
    Parse the Datasets Features sheet.
    Returns (datasets_list, total_dict).
    Header is row 1, data starts row 2.
    Last data row with dataset=='Total' is extracted as total.
    """
    raw = rows_to_dicts(ws, header_row=1, data_start=2)
    datasets = []
    total = {}

    for row in raw:
        name = clean(row.get("dataset"))
        if not name:
            continue

        d = {}
        for field, val in row.items():
            coerced = coerce(field, val)
            d[field] = coerced if coerced is not None else ""

        if name.lower() == "total":
            total = d
        else:
            datasets.append(d)

    return datasets, total


def parse_organs(ws):
    """
    Organs sheet has a 2-row header:
      Row 1: organ names (merged cells, so Nones between)
      Row 2: column codes like 'S - P', 'New - P', 'A - P', 'dataset'
    Data starts row 3.

    We build flat column names like 'Pancreas segmented', 
    'New CTs - Pancreas segmented', 'Pancreas Abnormalities'.
    """
    row1 = [c.value for c in ws[1]]
    row2 = [c.value for c in ws[2]]

    # Forward-fill organ name across merged cells
    organ_name = None
    organs_ff = []
    for v in row1:
        if v is not None:
            organ_name = str(v).strip()
        organs_ff.append(organ_name)

    # Build column name per column index
    col_names = []
    for idx, (organ, code) in enumerate(zip(organs_ff, row2)):
        if code == "dataset" or code is None:
            col_names.append(code)
            continue
        code = str(code).strip()
        if code.startswith("S -"):
            col_names.append(f"{organ} segmented")
        elif code.startswith("New -"):
            col_names.append(f"New CTs - {organ} segmented")
        elif code.startswith("A -"):
            col_names.append(f"{organ} Abnormalities")
        else:
            col_names.append(f"{organ} {code}")

    result = []
    for row in ws.iter_rows(min_row=3, values_only=True):
        if all(v is None for v in row):
            continue
        d = {}
        for name, val in zip(col_names, row):
            if name:
                d[name] = clean(val) if clean(val) is not None else ""
        if d.get("dataset"):
            result.append(d)

    return result


def parse_bias(ws):
    """
    Bias sheet: row 1 = headers, data starts row 2.
    """
    return rows_to_dicts(ws, header_row=1, data_start=2)


# ─── Merge helpers ────────────────────────────────────────────────────────────

def merge_datasets(existing, new_list, total):
    """
    Merge new_list into existing:
    - Match by dataset name (with alias map)
    - Update fields from xlsx, preserve rich text if xlsx cell is empty
    - Keep datasets that are in existing but not in xlsx (e.g. AbdomenAtlas 1.0)
    Returns updated list.
    """
    # Index existing by canonical name
    existing_idx = {d["dataset"]: d for d in existing}

    updated = []
    new_names_canonical = set()

    for new_d in new_list:
        xlsx_name = new_d.get("dataset", "")
        canonical = DATASET_NAME_MAP.get(xlsx_name, xlsx_name)
        new_d["dataset"] = canonical
        new_names_canonical.add(canonical)

        if canonical in existing_idx:
            merged = dict(existing_idx[canonical])  # start from existing
            for field, val in new_d.items():
                if field in PRESERVE_IF_EMPTY and (val == "" or val is None):
                    pass  # keep existing rich text
                else:
                    merged[field] = val
            updated.append(merged)
        else:
            updated.append(new_d)

    # Keep datasets that exist in JSON but weren't in the xlsx
    for name, d in existing_idx.items():
        if name not in new_names_canonical:
            print(f"  ℹ️  Keeping '{name}' (not in xlsx, preserved from data.json)")
            updated.append(d)

    return updated, total


# ─── Main ─────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--xlsx", default=DEFAULT_XLSX,
                        help=f"Path to Excel workbook (default: {DEFAULT_XLSX})")
    parser.add_argument("--json", default=DEFAULT_JSON,
                        help=f"Path to data.json to update (default: {DEFAULT_JSON})")
    args = parser.parse_args()

    xlsx_path = Path(args.xlsx)
    json_path = Path(args.json)

    if not xlsx_path.exists():
        sys.exit(f"❌  Excel file not found: {xlsx_path}")
    if not json_path.exists():
        sys.exit(f"❌  JSON file not found: {json_path}")

    print(f"📂  Loading workbook:  {xlsx_path}")
    wb = load_workbook(xlsx_path, data_only=True)
    print(f"    Sheets found: {wb.sheetnames}")

    print(f"📂  Loading JSON:      {json_path}")
    with open(json_path, encoding="utf-8") as f:
        data = json.load(f)

    # ── Datasets ──
    ws_ds = find_sheet(wb, SHEET_DATASETS)
    if ws_ds:
        print(f"\n✅  Parsing datasets sheet: '{ws_ds.title}'")
        new_datasets, new_total = parse_datasets(ws_ds)
        print(f"    Found {len(new_datasets)} datasets + total row")
        existing_datasets = data.get("datasets", [])
        merged_datasets, merged_total = merge_datasets(existing_datasets, new_datasets, new_total)
        data["datasets"] = merged_datasets
        # Only update total if xlsx had a real total row (not all empty)
        if any(v not in ("", None) for k, v in new_total.items() if k != "dataset"):
            data["total"] = merged_total
            print(f"    Total row updated")
        else:
            print(f"    Total row empty in xlsx — kept existing")
        # Update columns list
        if merged_datasets:
            data.setdefault("columns", {})["datasets"] = list(merged_datasets[0].keys())
    else:
        print(f"⚠️   No datasets sheet found (looked for '{SHEET_DATASETS}')")

    # ── Organs ──
    ws_org = find_sheet(wb, SHEET_ORGANS)
    if ws_org:
        print(f"\n✅  Parsing organs sheet: '{ws_org.title}'")
        organs = parse_organs(ws_org)
        print(f"    Found {len(organs)} organ rows")
        data["organs"] = organs
        if organs:
            data.setdefault("columns", {})["organs"] = list(organs[0].keys())
    else:
        print(f"⚠️   No organs sheet found (looked for '{SHEET_ORGANS}')")

    # ── Bias ──
    ws_bias = find_sheet(wb, SHEET_BIAS)
    if ws_bias:
        print(f"\n✅  Parsing bias sheet: '{ws_bias.title}'")
        bias = parse_bias(ws_bias)
        bias_clean = []
        for row in bias:
            d = {k: (clean(v) if clean(v) is not None else "") for k, v in row.items()}
            if d.get("Datasets") or d.get("dataset"):
                bias_clean.append(d)
        print(f"    Found {len(bias_clean)} bias rows")
        data["bias"] = bias_clean
        if bias_clean:
            data.setdefault("columns", {})["bias"] = list(bias_clean[0].keys())
    else:
        print(f"⚠️   No bias sheet found (looked for '{SHEET_BIAS}')")

    # ── Save ──
    print(f"\n💾  Writing updated JSON to: {json_path}")
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2, default=str)

    print(f"\n🎉  Done!")
    print(f"    Datasets: {len(data.get('datasets', []))}")
    print(f"    Organs:   {len(data.get('organs', []))}")
    print(f"    Bias:     {len(data.get('bias', []))}")


if __name__ == "__main__":
    main()
