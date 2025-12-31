"""
Cleaning helper for Ops/SOP dataset to derive plotting data and validation tables.

Inputs:
- Excel: C:\\Users\\RichardZuoYueming\\Desktop\\data base\\Ops_SOP_Merged_new.xlsx
- Sheet: Final_all

Outputs (new Excel in the same folder, suffix “已清洗for5a5c”):
- Sheet cleaned_for_plot: Zone, Work order, Match, Package, Has date?, Actual date deemed, date_issue_flag
- Sheet validation: rows with all date fields present + day deltas vs actual HO date

The logic follows the user instructions:
1) Highest priority date: temp:: signed HO Date (actual HO).
2) Next: SOP::Work Completion Date.
3) Next: temp::WO Plan Completion.
4) Next: SOP::Work Completion Document Submission Date (Final) to HDB.
5) Fallback: derive from Work_order_key (YYMM -> first day of that month + 3 months).

Date cleaning rules:
- Normalize MM/DD/YYYY or YYYY-MM-DD into datetime with 00:00:00.
- Correct DD/MM/YYYY by detecting when the first number is > 12.
- Preserve clearly invalid dates (bad year like 2035/1015/0204 or too many separators) and flag them; do not coerce.
- Strings like “NO”, “signed without date”, or blanks are treated as missing (not invalid).
"""

from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path
from typing import Optional, Tuple

import pandas as pd


# Column names (as read from the sheet; some contain newlines)
COL_HO_DATE = "temp:: signed HO Date"
COL_WORK_COMPLETE = "SOP::Work\nCompletion Date"
COL_DOC_FINAL = "SOP::Work\nCompletion Document Submission Date (Final) to HDB"
COL_PLAN_COMPLETE = "temp::WO Plan Completion"
COL_ZONE = "Zone_summary"
COL_WO_KEY = "Work_order_key"
COL_MATCH = "Match_status"
COL_PACKAGE = "Package_combined"

VALID_YEAR_MIN = 2000
VALID_YEAR_MAX = 2034  # 2035+ is treated as invalid per requirement

MISSING_TOKENS = {
    "",
    "no",
    "none",
    "nan",
    "n/a",
    "na",
    "nil",
    "signed without date",
    "signed w/o date",
    "without date",
}


def _is_missing_like(value) -> bool:
    """Return True if the cell represents an explicit 'no date' marker or is blank."""
    if pd.isna(value):
        return True
    text = str(value).strip().lower()
    return text in MISSING_TOKENS


def _is_valid_year(year: int) -> bool:
    return VALID_YEAR_MIN <= year <= VALID_YEAR_MAX


def _excel_number_to_datetime(val: float) -> Optional[pd.Timestamp]:
    """Convert Excel serial numbers when they look plausible."""
    try:
        dt = pd.to_datetime("1899-12-30") + pd.to_timedelta(val, unit="D")
    except Exception:
        return None
    return dt.normalize() if _is_valid_year(dt.year) else None


def parse_date_with_status(value) -> Tuple[Optional[pd.Timestamp], bool]:
    """
    Parse a date value.
    Returns (datetime or None, invalid_flag).
    invalid_flag=True means the cell looked like a date but was rejected (e.g., bad year/separators).
    Missing markers (NO/blank) yield (None, False).
    """
    if _is_missing_like(value):
        return None, False

    # Direct datetime handling
    if isinstance(value, (pd.Timestamp, datetime)):
        dt = pd.Timestamp(value).normalize()
        return (dt, False) if _is_valid_year(dt.year) else (None, True)

    # Numeric Excel serials
    if isinstance(value, (int, float)):
        dt = _excel_number_to_datetime(value)
        return (dt, True) if dt is None else (dt, False)

    text = str(value).strip()
    # Fast reject of multiple separators (e.g., 1/2/3/4)
    if text.count("/") > 2 or text.count("-") > 2:
        return None, True

    # Keep only the first token before whitespace (drops trailing time if present)
    token = text.replace("\n", " ").split()[0]

    def _from_parts(year: int, month: int, day: int) -> Optional[pd.Timestamp]:
        try:
            dt = pd.Timestamp(year=year, month=month, day=day).normalize()
        except Exception:
            return None
        return dt if _is_valid_year(dt.year) else None

    # Pattern with separators: supports YYYY-MM-DD, DD/MM/YYYY, MM/DD/YYYY, etc.
    m = re.fullmatch(r"(\d{1,4})[/-](\d{1,2})[/-](\d{1,4})", token)
    if m:
        a, b, c = m.groups()
        a_i, b_i, c_i = int(a), int(b), int(c)
        if len(a) == 4:  # year-first
            dt = _from_parts(a_i, b_i, c_i)
        elif len(c) == 4:  # year-last
            year = c_i
            if a_i > 12:  # likely DD/MM/YYYY
                day, month = a_i, b_i
            elif b_i > 12:  # likely MM/DD/YYYY
                month, day = a_i, b_i
            else:  # ambiguous -> assume MM/DD/YYYY
                month, day = a_i, b_i
            dt = _from_parts(year, month, day)
        else:  # two-digit year
            year = 2000 + c_i if c_i < 100 else c_i
            if a_i > 12:
                day, month = a_i, b_i
            elif b_i > 12:
                month, day = a_i, b_i
            else:
                month, day = a_i, b_i
            dt = _from_parts(year, month, day)
        return (dt, dt is None)

    # Fallback: allow formats like 24-Aug-23 with dayfirst parsing.
    dt = pd.to_datetime(token, errors="coerce", dayfirst=True)
    if pd.notna(dt) and _is_valid_year(dt.year):
        return dt.normalize(), False

    return None, True


def fallback_from_work_order(wo_key: str) -> Optional[pd.Timestamp]:
    """
    Extract YYMM from the Work_order_key (third segment), set day=1, then add 3 months.
    Example: AM/WC/2310/0146 -> 2023-10-01 -> +3 months -> 2024-01-01.
    """
    if not isinstance(wo_key, str):
        return None
    parts = wo_key.split("/")
    if len(parts) < 3:
        return None
    yymm = parts[2]
    if not re.fullmatch(r"\d{4}", yymm):
        return None
    year = 2000 + int(yymm[:2])
    month = int(yymm[2:])
    if not (1 <= month <= 12) or not _is_valid_year(year):
        return None
    dt = pd.Timestamp(year=year, month=month, day=1).normalize()
    return (dt + pd.DateOffset(months=3)).normalize()


def main():
    input_path = Path(r"C:\\Users\\RichardZuoYueming\\Desktop\\data base\\Ops_SOP_Merged_new.xlsx")
    output_path = input_path.with_name(f"{input_path.stem}已清洗for5a5c.xlsx")

    df = pd.read_excel(input_path, sheet_name="Final_all")

    # Clean relevant date columns
    ho_clean, ho_invalid = zip(*df[COL_HO_DATE].map(parse_date_with_status))
    work_clean, work_invalid = zip(*df[COL_WORK_COMPLETE].map(parse_date_with_status))
    plan_clean, plan_invalid = zip(*df[COL_PLAN_COMPLETE].map(parse_date_with_status))
    doc_clean, doc_invalid = zip(*df[COL_DOC_FINAL].map(parse_date_with_status))

    df_dates = pd.DataFrame(
        {
            "ho_clean": ho_clean,
            "work_clean": work_clean,
            "plan_clean": plan_clean,
            "doc_clean": doc_clean,
            "ho_invalid": ho_invalid,
            "work_invalid": work_invalid,
            "plan_invalid": plan_invalid,
            "doc_invalid": doc_invalid,
        }
    )

    # Compute Actual date deemed with priority chain
    actual_dates = []
    fallback_dates = []
    for (_, row), dates in zip(df.iterrows(), df_dates.itertuples()):
        ho_dt = dates.ho_clean
        work_dt = dates.work_clean
        plan_dt = dates.plan_clean
        doc_dt = dates.doc_clean
        fallback_dt = fallback_from_work_order(row[COL_WO_KEY])
        fallback_dates.append(fallback_dt)

        if pd.notna(ho_dt):
            actual_dates.append(ho_dt)
        elif pd.notna(work_dt):
            actual_dates.append(work_dt)
        elif pd.notna(plan_dt):
            actual_dates.append(plan_dt)
        elif pd.notna(doc_dt):
            actual_dates.append(doc_dt)
        else:
            actual_dates.append(fallback_dt)

    df_dates["actual_deemed"] = actual_dates
    df_dates["wo_fallback"] = fallback_dates

    # Build cleaned dataset for plotting
    cleaned = pd.DataFrame(
        {
            "Zone": df[COL_ZONE],
            "Work_order": df[COL_WO_KEY],
            "Match_status": df[COL_MATCH],
            "Package": df[COL_PACKAGE],
            "Has_date": pd.Series(df_dates["ho_clean"]).notna(),
            "Actual_date_deemed": df_dates["actual_deemed"],
            "date_issue_flag": (
                pd.Series(df_dates["ho_invalid"])
                | pd.Series(df_dates["work_invalid"])
                | pd.Series(df_dates["plan_invalid"])
                | pd.Series(df_dates["doc_invalid"])
            ),
        }
    )

    # Validation table: rows with all dates present
    mask_all = (
        pd.Series(df_dates["ho_clean"]).notna()
        & pd.Series(df_dates["work_clean"]).notna()
        & pd.Series(df_dates["doc_clean"]).notna()
        & pd.Series(df_dates["plan_clean"]).notna()
    )

    validation = pd.DataFrame(
        {
            "Date_HO": pd.Series(df_dates["ho_clean"])[mask_all],
            "Work Completion Date 1a": pd.Series(df_dates["work_clean"])[mask_all],
            "1a - actual (days)": (
                pd.Series(df_dates["work_clean"])[mask_all]
                - pd.Series(df_dates["ho_clean"])[mask_all]
            ).dt.days,
            "Work Completion Document Submission Date (Final) to HDB 1b": pd.Series(df_dates["doc_clean"])[mask_all],
            "1b - actual (days)": (
                pd.Series(df_dates["doc_clean"])[mask_all]
                - pd.Series(df_dates["ho_clean"])[mask_all]
            ).dt.days,
            "Plan Completion_2 1c": pd.Series(df_dates["plan_clean"])[mask_all],
            "1c - actual (days)": (
                pd.Series(df_dates["plan_clean"])[mask_all]
                - pd.Series(df_dates["ho_clean"])[mask_all]
            ).dt.days,
        }
    ).reset_index(drop=True)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        cleaned.to_excel(writer, sheet_name="cleaned_for_plot", index=False)
        validation.to_excel(writer, sheet_name="validation", index=False)

    print(f"Wrote cleaned data to: {output_path}")


if __name__ == "__main__":
    main()
