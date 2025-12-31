from __future__ import annotations

from pathlib import Path
import re
from typing import Dict, Iterable, List, Optional, Tuple

import pandas as pd

# Configurable paths
OLD_FILE = Path(r"C:\Users\RichardZuoYueming\Desktop\working space\old.xlsx")
NEW_FILE = Path(r"C:\Users\RichardZuoYueming\Desktop\working space\new.xlsx")
OUTPUT_FILE = Path(r"C:\Users\RichardZuoYueming\Desktop\working space\new_with_migrated.xlsx")

# None means "use the first sheet"
OLD_SHEET_NAME: Optional[str] = None
NEW_SHEET_NAME: Optional[str] = None

# Columns to migrate: canonical name -> possible header variants (case/space/punctuation-insensitive)
SOURCE_COLUMN_SPECS: Dict[str, List[str]] = {
    "FILE_NAME": ["file_name", "filename"],
    "BCI": ["bci"],
    "DATE-EMAIL": ["date-email", "date_email", "date email"],
    "Amount from HDB": ["amount from hdb", "amount_from_hdb", "amountfromhdb"],
    "Remarks": ["remarks", "remark"],
    "Ops list can find in Finance?": [
        "ops list can find in finance?",
        "ops list can find in finance",
        "ops list",
        "finance list",
    ],
}

# Work order columns to try (ordered by priority)
OLD_WORK_ORDER_CANDIDATES = [
    "Work_order_key",
    "Clean_WO_Ops",
    "WO_Ops",
    "WO_SOP",
    "Clean_WO_SOP",
    "Clean_WC_SOP",
    "Key",
    "WO_with_suffix_Ops",
    "WO_with_suffix_SOP",
    "Ops::WO",
    "SOP::Works Order No.",
]
NEW_WORK_ORDER_CANDIDATES = [
    "Work_order_key",
    "WO_with_suffix_Ops",
    "WO_with_suffix_SOP",
    "Ops::WO",
    "SOP::Works Order No.",
]

MIGRATION_NOTE_COL = "Migration_note"
MISSING_WO_NOTE = "Added from old.xlsx without work order (not in PDF)"


def normalize_label(label: str | int | float) -> str:
    text = re.sub(r"[^A-Za-z0-9]+", "", str(label)).lower()
    return text


def find_column(columns: Iterable[str], candidates: List[str]) -> Optional[str]:
    norm_map = {normalize_label(col): col for col in columns}
    for cand in candidates:
        norm = normalize_label(cand)
        if norm in norm_map:
            return norm_map[norm]
    return None


def locate_work_order_column(df: pd.DataFrame, candidates: List[str]) -> str:
    column = find_column(df.columns, candidates)
    if not column:
        raise KeyError(f"Work order column not found. Tried: {candidates}")
    return column


def normalize_work_order(value) -> Optional[str]:
    if pd.isna(value):
        return None
    text = str(value).strip()
    if not text:
        return None
    text = re.sub(r"\s+", "", text)
    text = re.sub(r"-W[OC]\d+$", "", text, flags=re.IGNORECASE)
    return text.upper()


def first_non_empty(series: pd.Series):
    for val in series:
        if pd.isna(val):
            continue
        text = str(val).strip()
        if text:
            return val
    return pd.NA


def resolve_source_columns(df: pd.DataFrame) -> Dict[str, Optional[str]]:
    mapping: Dict[str, Optional[str]] = {}
    for canonical, variants in SOURCE_COLUMN_SPECS.items():
        column = find_column(df.columns, variants + [canonical])
        mapping[canonical] = column
    return mapping


def load_single_sheet(path: Path, sheet_name: Optional[str]) -> Tuple[pd.DataFrame, str]:
    xls = pd.ExcelFile(path)
    name = sheet_name or xls.sheet_names[0]
    df = pd.read_excel(xls, sheet_name=name)
    return df, name


def build_old_lookup(
    df: pd.DataFrame,
    key_col: str,
    source_mapping: Dict[str, Optional[str]],
) -> Tuple[Dict[str, Dict], pd.DataFrame, Dict[str, int]]:
    work = df.copy()
    work["_norm_key"] = work[key_col].apply(normalize_work_order)
    lookup: Dict[str, Dict] = {}
    duplicate_counts: Dict[str, int] = {}

    keyed = work[work["_norm_key"].notna()]
    for key, group in keyed.groupby("_norm_key"):
        entry = {}
        for canonical, colname in source_mapping.items():
            if colname is None:
                entry[canonical] = pd.NA
            else:
                entry[canonical] = first_non_empty(group[colname])
        entry["source_rows"] = (group.index + 2).tolist()  # Excel-style row numbers
        entry["raw_keys"] = group[key_col].dropna().unique().tolist()
        lookup[key] = entry
        if len(group) > 1:
            duplicate_counts[key] = len(group)

    missing_key_rows = work[work["_norm_key"].isna()]
    return lookup, missing_key_rows, duplicate_counts


def append_missing_work_orders(
    missing_rows: pd.DataFrame,
    source_mapping: Dict[str, Optional[str]],
    target_columns: List[str],
) -> pd.DataFrame:
    rows = []
    for idx, row in missing_rows.iterrows():
        payload = {}
        for canonical, colname in source_mapping.items():
            payload[canonical] = row[colname] if colname is not None else pd.NA
        if all(pd.isna(v) or str(v).strip() == "" for v in payload.values()):
            continue
        new_row = {col: pd.NA for col in target_columns}
        new_row.update(payload)
        new_row[MIGRATION_NOTE_COL] = f"{MISSING_WO_NOTE}; source row {idx + 2}"
        rows.append(new_row)
    return pd.DataFrame(rows)


def main() -> None:
    old_df, old_sheet_name = load_single_sheet(OLD_FILE, OLD_SHEET_NAME)
    new_df, new_sheet_name = load_single_sheet(NEW_FILE, NEW_SHEET_NAME)

    source_mapping = resolve_source_columns(old_df)
    old_key_col = locate_work_order_column(old_df, OLD_WORK_ORDER_CANDIDATES)
    new_key_col = locate_work_order_column(new_df, NEW_WORK_ORDER_CANDIDATES)

    old_lookup, missing_key_rows, duplicate_old_keys = build_old_lookup(
        old_df, old_key_col, source_mapping
    )

    updated_df = new_df.copy()
    base_columns = list(updated_df.columns)

    for col in SOURCE_COLUMN_SPECS:
        if col not in updated_df.columns:
            updated_df[col] = pd.NA
    if MIGRATION_NOTE_COL not in updated_df.columns:
        updated_df[MIGRATION_NOTE_COL] = pd.NA

    updated_df["_norm_key"] = updated_df[new_key_col].apply(normalize_work_order)

    matched_keys: set[str] = set()
    for idx, norm_key in updated_df["_norm_key"].items():
        if norm_key and norm_key in old_lookup:
            info = old_lookup[norm_key]
            for col in SOURCE_COLUMN_SPECS:
                val = info.get(col, pd.NA)
                if pd.isna(val) or str(val).strip() == "":
                    continue
                updated_df.at[idx, col] = val
            matched_keys.add(norm_key)

    old_keys = set(old_lookup.keys())
    new_keys = set(updated_df["_norm_key"].dropna())
    old_only_keys = sorted(old_keys - new_keys)
    new_only_keys = sorted(new_keys - old_keys)

    append_df = append_missing_work_orders(
        missing_key_rows,
        source_mapping,
        list(updated_df.columns),
    )
    appended_count = len(append_df)
    if appended_count:
        updated_df = pd.concat([updated_df, append_df], ignore_index=True)

    updated_df = updated_df.drop(columns=["_norm_key"])

    extra_cols = [c for c in list(SOURCE_COLUMN_SPECS) + [MIGRATION_NOTE_COL] if c not in base_columns]
    final_columns = base_columns + extra_cols
    updated_df = updated_df.reindex(columns=final_columns)

    summary_rows = [
        {"Metric": "Old rows", "Value": len(old_df)},
        {"Metric": "New rows", "Value": len(new_df)},
        {"Metric": "Matched keys", "Value": len(matched_keys)},
        {"Metric": "Old keys only", "Value": len(old_only_keys)},
        {"Metric": "New keys only", "Value": len(new_only_keys)},
        {"Metric": "Duplicate old keys", "Value": len(duplicate_old_keys)},
        {"Metric": "Rows appended without WO", "Value": appended_count},
    ]
    summary_df = pd.DataFrame(summary_rows)

    column_map_df = pd.DataFrame(
        [
            {
                "Target_column": col,
                "Old_source_column": source_mapping.get(col),
                "Found_in_old": source_mapping.get(col) is not None,
            }
            for col in SOURCE_COLUMN_SPECS
        ]
    )

    key_diff_rows = []
    for key in old_only_keys:
        key_diff_rows.append(
            {
                "Status": "only_in_old",
                "Work_order_key": key,
                "Old_rows": ";".join(map(str, old_lookup[key]["source_rows"])),
            }
        )
    for key in new_only_keys:
        key_diff_rows.append({"Status": "only_in_new", "Work_order_key": key, "Old_rows": ""})
    key_diff_df = pd.DataFrame(key_diff_rows)

    missing_payload_rows = []
    for idx, row in missing_key_rows.iterrows():
        payload = {
            "Source_row": idx + 2,
        }
        for canonical, colname in source_mapping.items():
            payload[canonical] = row[colname] if colname is not None else pd.NA
        if all(pd.isna(v) or str(v).strip() == "" for k, v in payload.items() if k != "Source_row"):
            continue
        missing_payload_rows.append(payload)
    missing_payload_df = pd.DataFrame(missing_payload_rows)

    duplicate_df = pd.DataFrame(
        [{"Work_order_key": k, "Old_row_count": v} for k, v in duplicate_old_keys.items()]
    )

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        updated_df.to_excel(writer, sheet_name=new_sheet_name, index=False)
        summary_df.to_excel(writer, sheet_name="Migration_report", index=False)
        column_map_df.to_excel(writer, sheet_name="Column_mapping", index=False)
        key_diff_df.to_excel(writer, sheet_name="Key_differences", index=False)
        if not missing_payload_df.empty:
            missing_payload_df.to_excel(writer, sheet_name="Old_rows_no_WO", index=False)
        if not duplicate_df.empty:
            duplicate_df.to_excel(writer, sheet_name="Old_duplicate_WO", index=False)

    print("Migration complete.")
    print("Output file:", OUTPUT_FILE.resolve())
    print("Matched keys:", len(matched_keys))
    if old_only_keys:
        print("Old keys not in new:", len(old_only_keys))
    if new_only_keys:
        print("New keys not in old:", len(new_only_keys))
    if appended_count:
        print("Rows appended without work order:", appended_count)


if __name__ == "__main__":
    main()
