"""
Compare two sheets in Jennifersum.xlsx to find WO+WC differences.

Rules:
- Match on WO + WC together.
- Strip all whitespace from WO/WC for comparison (do not alter raw columns in output).
- If a value repeats within the same column, label its occurrences as value_#1, value_#2, ...
- Output a new Excel report with clear tabs for differences and duplicate summaries.

This module is written to be reusable: adjust SOURCE_PATH or sheet names as needed.
"""

from __future__ import annotations

from pathlib import Path
from typing import Dict, Iterable, Tuple

import pandas as pd

# File and sheet configuration
SOURCE_PATH = Path(r"C:\Users\RichardZuoYueming\Desktop\Jennifersum.xlsx")
SHEET_JENNIFER = "SOP_Z4_Jennifer"
SHEET_DB = "SOP_Z4_DB"
OUTPUT_PATH = SOURCE_PATH.with_name(f"{SOURCE_PATH.stem}_diff_Z4.xlsx")


def _normalize_text(value: object) -> str:
    """
    Remove all whitespace characters and cast to string.
    Empty/NaN -> "".
    """
    if pd.isna(value):
        return ""
    text = str(value)
    return "".join(text.split())  # removes spaces, tabs, and newlines


def _add_duplicate_suffix(values: Iterable[str]) -> Tuple[pd.Series, Dict[str, int]]:
    """
    Label repeated values within one column as value_#1, value_#2, ...
    Returns labeled Series and the frequency map.
    Blank values are left as-is (no numbering).
    """
    series = pd.Series(list(values))
    counts = series.value_counts(dropna=False).to_dict()
    seen: Dict[str, int] = {}
    labeled = []

    for val in series:
        if val == "":
            labeled.append(val)
            continue

        total = counts.get(val, 0)
        if total > 1:
            idx = seen.get(val, 0) + 1
            seen[val] = idx
            labeled.append(f"{val}_#{idx}")
        else:
            labeled.append(val)

    return pd.Series(labeled, index=series.index), counts


def _load_sheet(sheet_name: str) -> pd.DataFrame:
    """
    Read a sheet (A-C columns) and prepare normalized/labeled columns.
    Columns:
        seq          - original column A
        WO_raw/WC_raw- original values
        WO_clean/WC_clean - whitespace removed
        WO_label/WC_label - duplicate-numbered values
        pair_key     - tuple used for comparison
        pair_label   - human-readable WO_label || WC_label
    """
    df = pd.read_excel(SOURCE_PATH, sheet_name=sheet_name, usecols="A:C", dtype=str)
    if df.shape[1] < 3:
        raise ValueError(f"Sheet {sheet_name} must have at least 3 columns (A-C).")

    df = df.rename(columns={df.columns[0]: "seq", df.columns[1]: "WO", df.columns[2]: "WC"})
    df["WO_raw"] = df["WO"].fillna("")
    df["WC_raw"] = df["WC"].fillna("")
    df["WO_clean"] = df["WO_raw"].map(_normalize_text)
    df["WC_clean"] = df["WC_raw"].map(_normalize_text)

    df["WO_label"], wo_counts = _add_duplicate_suffix(df["WO_clean"])
    df["WC_label"], wc_counts = _add_duplicate_suffix(df["WC_clean"])

    df["pair_key"] = list(zip(df["WO_label"], df["WC_label"]))
    df["pair_label"] = df["WO_label"] + " || " + df["WC_label"]

    ordered = [
        "seq",
        "WO_raw",
        "WC_raw",
        "WO_clean",
        "WC_clean",
        "WO_label",
        "WC_label",
        "pair_label",
        "pair_key",
    ]

    return df[ordered], wo_counts, wc_counts


def _duplicate_table(counts: Dict[str, int], column_name: str) -> pd.DataFrame:
    """Return a two-column table of duplicate values (>1 occurrences)."""
    rows = [
        {column_name: value, "count": count}
        for value, count in counts.items()
        if value and count > 1
    ]
    if not rows:
        # Return an empty frame with consistent columns to avoid KeyError on sort
        return pd.DataFrame(columns=[column_name, "count"])
    return pd.DataFrame(rows).sort_values(by="count", ascending=False).reset_index(drop=True)


def main() -> None:
    # Load and prepare both sheets
    j_df, j_wo_counts, j_wc_counts = _load_sheet(SHEET_JENNIFER)
    db_df, db_wo_counts, db_wc_counts = _load_sheet(SHEET_DB)

    # Compare pair keys (WO_label + WC_label)
    j_keys = set(j_df["pair_key"])
    db_keys = set(db_df["pair_key"])

    only_in_j = j_df[~j_df["pair_key"].isin(db_keys)].copy()
    only_in_db = db_df[~db_df["pair_key"].isin(j_keys)].copy()
    common = j_df[j_df["pair_key"].isin(db_keys)].copy()

    # Duplicate summaries
    dup_j_wo = _duplicate_table(j_wo_counts, "WO_clean")
    dup_j_wc = _duplicate_table(j_wc_counts, "WC_clean")
    dup_db_wo = _duplicate_table(db_wo_counts, "WO_clean")
    dup_db_wc = _duplicate_table(db_wc_counts, "WC_clean")

    summary = pd.DataFrame(
        [
            {
                "metric": "total_rows",
                "SOP_Z2_Jennifer": len(j_df),
                "SOP_Z2_DB": len(db_df),
            },
            {
                "metric": "unique_pairs_after_label",
                "SOP_Z2_Jennifer": j_df["pair_key"].nunique(),
                "SOP_Z2_DB": db_df["pair_key"].nunique(),
            },
            {
                "metric": "only_in_jennifer",
                "SOP_Z2_Jennifer": len(only_in_j),
                "SOP_Z2_DB": len(only_in_db),
            },
        ]
    )

    with pd.ExcelWriter(OUTPUT_PATH, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="summary", index=False)
        only_in_j.drop(columns=["pair_key"]).to_excel(writer, sheet_name="only_in_jennifer", index=False)
        only_in_db.drop(columns=["pair_key"]).to_excel(writer, sheet_name="only_in_db", index=False)
        common.drop(columns=["pair_key"]).to_excel(writer, sheet_name="common_pairs", index=False)
        dup_j_wo.to_excel(writer, sheet_name="dup_WO_jennifer", index=False)
        dup_j_wc.to_excel(writer, sheet_name="dup_WC_jennifer", index=False)
        dup_db_wo.to_excel(writer, sheet_name="dup_WO_db", index=False)
        dup_db_wc.to_excel(writer, sheet_name="dup_WC_db", index=False)

    print(f"Wrote diff report to: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
