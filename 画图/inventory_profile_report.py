"""
Inventory profile report generator (Excel-native charts & heatmaps).

CRITICAL EXECUTION GATE
- Default RUN_MODE = "PLAN": prints an execution plan and exits (no report is created/modified).
- Change RUN_MODE to "EXECUTE" (or run `--run EXECUTE`) only after you approve the plan.

Dependencies (Windows):
  pip install pandas numpy openpyxl pywin32
  Microsoft Excel desktop must be installed for COM automation (charts + conditional formatting).
"""

from __future__ import annotations

import argparse
import importlib.util
import math
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Tuple

RUN_MODE = "PLAN"  # "PLAN" (default) or "EXECUTE"

# Use 8.3 short path to avoid Unicode path issues on some consoles.
DEFAULT_INPUT_PATH = r"C:\Users\RichardZuoYueming\Desktop\INVENT~2\21422~1.5PR\workbook_profile_new.xlsx"
LEFT_SHEET_NAME = "Inventory Turnover Detail (2)"
RIGHT_SHEET_NAME = "Cleaned (FY22 to FY25)"

# Layout guard: A10 table area must not overwrite A35/A36 conclusion block.
ROWS_PER_BLOCK = 24
BLOCK_GAP_COLS = 1

TEXT_COLS = ["No", "Row Labels", "No.", "Item No.", "Description", "Item No + Description"]

LEFT_REQUIRED_COLS = [
    "No",
    "Row Labels",
    "No.",
    "Item No.",
    "Description",
    "Item No + Description",
    "FY21/22 Opening",
    "FY21/22 Closing",
    "Total FY21/22 Cost of sale",
    "FY21/22 Inventory Turnover",
    "FY22/23 Closing",
    "FY22/23 Cost of sales",
    "FY22/23 Inventory Turnover",
    "FY23/24 Closing",
    "FY23/24 Cost of Sales",
    "FY23/24 Inventory Turnover",
    "FY24/25 Closing",
    "FY24/25 Cost of sales",
    "FY24/25 Inventory Turnover",
]

RIGHT_REQUIRED_COLS = ["Item No.", "Value (FY25)"]

NUMERIC_COLS_LEFT = [
    "FY21/22 Opening",
    "FY21/22 Closing",
    "Total FY21/22 Cost of sale",
    "FY21/22 Inventory Turnover",
    "FY22/23 Closing",
    "FY22/23 Cost of sales",
    "FY22/23 Inventory Turnover",
    "FY23/24 Closing",
    "FY23/24 Cost of Sales",
    "FY23/24 Inventory Turnover",
    "FY24/25 Closing",
    "FY24/25 Cost of sales",
    "FY24/25 Inventory Turnover",
]

YEAR_DEFS = [
    ("FY21/22", "FY21/22 Closing", "Total FY21/22 Cost of sale"),
    ("FY22/23", "FY22/23 Closing", "FY22/23 Cost of sales"),
    ("FY23/24", "FY23/24 Closing", "FY23/24 Cost of Sales"),
    ("FY24/25", "FY24/25 Closing", "FY24/25 Cost of sales"),
]

EXECUTION_PLAN_STEPS = [
    "Validate the input workbook path, required sheets, and required columns.",
    "Load both source sheets into pandas while preserving key text fields (No, Row Labels).",
    "Build the Data (Mapped Layer): left-join FY25 values, flag subtotal rows, and create numeric-clean columns.",
    "Aggregate category Summary_Table excluding subtotal rows and compute yearly turnover, Avg_Turnover, and Days metrics.",
    "Compute IQR bounds for Avg_Turnover and Value_FY25 and assign abnormal classes; write IQR stats at the top of Summary_Table.",
    "Create the output workbook skeleton: Content Page + Data + Summary + chart sheets with fixed cell layout and tables starting at A10.",
    "Open the output workbook via Excel COM, apply heatmap conditional formatting, and insert native Excel chart objects (bubble, bar, combo).",
    "Save/close the workbook and print the output path plus key stats (abnormal counts, medians, IQR bounds).",
]


@dataclass(frozen=True)
class IQRStats:
    q1: float
    q3: float
    iqr: float
    lower: float
    upper: float


def print_execution_plan() -> None:
    print("=" * 84)
    print("EXECUTION PLAN (PLAN mode: no output workbook will be generated/modified)")
    print("=" * 84)
    for i, step in enumerate(EXECUTION_PLAN_STEPS, start=1):
        print(f"{i}. {step}")
    print("=" * 84)


def _has_module(module_name: str) -> bool:
    return importlib.util.find_spec(module_name) is not None


def validate_prereqs_light(input_path: Path) -> List[str]:
    issues: List[str] = []

    if not sys.platform.startswith("win"):
        issues.append("Windows is required (uses Excel COM automation).")

    if sys.version_info < (3, 9):
        issues.append(f"Python 3.9+ recommended (current: {sys.version.split()[0]}).")

    for mod in ("pandas", "numpy", "openpyxl", "win32com.client", "pythoncom"):
        if not _has_module(mod):
            issues.append(
                f"Missing dependency: {mod} (install: pip install pandas numpy openpyxl pywin32)"
            )

    if not input_path.exists():
        issues.append(f"Input workbook not found: {input_path}")
    else:
        if input_path.suffix.lower() not in {".xlsx", ".xlsm"}:
            issues.append("Input workbook should be .xlsx/.xlsm (openpyxl engine).")

    return issues


def _year_code(label: str) -> str:
    return label.replace("/", "_")


def compute_iqr(series) -> IQRStats:
    import numpy as np

    s = series.dropna()
    if s.empty:
        return IQRStats(np.nan, np.nan, np.nan, np.nan, np.nan)

    q1 = float(s.quantile(0.25))
    q3 = float(s.quantile(0.75))
    iqr = q3 - q1
    lower = q1 - 1.5 * iqr
    upper = q3 + 1.5 * iqr
    return IQRStats(q1=q1, q3=q3, iqr=iqr, lower=lower, upper=upper)


def classify_iqr(value, stats: IQRStats, low_label: str, high_label: str) -> str:
    import pandas as pd

    if pd.isna(value) or pd.isna(stats.lower) or pd.isna(stats.upper):
        return "NA"
    if value < stats.lower:
        return low_label
    if value > stats.upper:
        return high_label
    return "Normal"


def determine_output_path(input_path: Path, output_path_arg: Optional[str]) -> Path:
    if output_path_arg:
        return Path(output_path_arg)
    return input_path.with_name(f"{input_path.stem}_REPORT.xlsx")


def _validate_required_columns(df, required_cols: List[str], label: str) -> None:
    missing = [c for c in required_cols if c not in df.columns]
    if missing:
        raise ValueError(f"{label}: missing required columns: {missing}")


def _to_number(series):
    import pandas as pd

    s = series.astype("string")
    s = s.str.replace(",", "", regex=False).str.strip()
    s = s.replace({"-": pd.NA, "": pd.NA, "nan": pd.NA, "None": pd.NA, "<NA>": pd.NA})
    return pd.to_numeric(s, errors="coerce")


def _strip_columns(df):
    cols = []
    for c in df.columns:
        if c is None:
            cols.append("")
        else:
            cols.append(str(c).strip())
    df = df.copy()
    df.columns = cols
    return df


def load_source_data(input_path: Path):
    import pandas as pd

    try:
        left_raw = pd.read_excel(
            input_path, sheet_name=LEFT_SHEET_NAME, dtype=str, engine="openpyxl"
        )
    except Exception as e:
        raise RuntimeError(
            f"Failed to read left sheet '{LEFT_SHEET_NAME}' from: {input_path}"
        ) from e

    try:
        right_raw = pd.read_excel(
            input_path, sheet_name=RIGHT_SHEET_NAME, dtype=str, engine="openpyxl", header=None
        )
    except Exception as e:
        raise RuntimeError(
            f"Failed to read right sheet '{RIGHT_SHEET_NAME}' from: {input_path}"
        ) from e

    left = _strip_columns(left_raw)
    _validate_required_columns(left, LEFT_REQUIRED_COLS, f"Left sheet '{LEFT_SHEET_NAME}'")
    left = left[LEFT_REQUIRED_COLS].copy()

    # Detect header row in the right sheet (look for Item No. and Value (FY25))
    header_idx = None
    header_row = None
    for idx, row in right_raw.iterrows():
        normalized = row.astype("string").str.strip().str.lower()
        if "item no." in normalized.values and "value (fy25)" in normalized.values:
            header_idx = idx
            header_row = row.astype("string").str.strip()
            break

    if header_row is None:
        raise ValueError(
            f"Right sheet '{RIGHT_SHEET_NAME}': could not locate header row containing 'Item No.' and 'Value (FY25)'."
        )

    right_data = right_raw.iloc[header_idx + 1 :].copy()
    right_data.columns = header_row
    right_data = _strip_columns(right_data)
    right_data = right_data.dropna(how="all")

    def _find_col(df, target: str) -> Optional[str]:
        for c in df.columns:
            if str(c).strip().lower() == target.lower():
                return c
        return None

    item_col = _find_col(right_data, "Item No.")
    value_col = _find_col(right_data, "Value (FY25)")
    if item_col is None or value_col is None:
        raise ValueError(
            f"Right sheet '{RIGHT_SHEET_NAME}': missing required columns after header detection (found: {list(right_data.columns)})"
        )

    right = right_data[[item_col, value_col]].copy()
    right.columns = RIGHT_REQUIRED_COLS

    _validate_required_columns(right, RIGHT_REQUIRED_COLS, f"Right sheet '{RIGHT_SHEET_NAME}'")
    return left, right


def build_mapped_layer(left_df, right_df):
    # right: aggregate by Item No. first
    right = right_df.copy()
    right["Item_No_Key"] = right["Item No."].astype("string").str.strip()
    right["Value_FY25_Num"] = _to_number(right["Value (FY25)"])
    right_agg = (
        right.groupby("Item_No_Key", as_index=False)["Value_FY25_Num"]
        .sum(min_count=1)
        .rename(columns={"Value_FY25_Num": "Value (FY25)"})
    )

    mapped = left_df.copy()
    mapped["Item_No_Key"] = mapped["Item No."].astype("string").str.strip()
    mapped = mapped.merge(right_agg, on="Item_No_Key", how="left")

    # subtotal flags
    row_labels = mapped["Row Labels"].astype("string")
    has_total = row_labels.str.contains("total", case=False, na=False)

    item_key_norm = mapped["Item_No_Key"].fillna("").astype("string").str.strip()
    blank_item = item_key_norm.eq("") | item_key_norm.eq("-")

    mapped["IsSubtotalRow"] = (has_total | blank_item).astype(bool)

    # cleaned numeric versions
    for col in NUMERIC_COLS_LEFT:
        mapped[f"{col}_Num"] = _to_number(mapped[col])

    mapped["Value (FY25)_Num"] = mapped["Value (FY25)"]
    return mapped


def build_summary_table(mapped_df):
    import numpy as np
    import pandas as pd

    detail = mapped_df.loc[~mapped_df["IsSubtotalRow"]].copy()
    group_keys = ["No", "Row Labels"]
    g = detail.groupby(group_keys, dropna=False)

    # base summary
    summary = pd.DataFrame(index=g.size().index)
    summary["SubItem_Count"] = g["Item_No_Key"].nunique(dropna=True)
    summary["Value_FY25"] = g["Value (FY25)"].sum(min_count=1)

    turnover_cols: List[str] = []
    days_cols: List[str] = []

    for year_label, closing_col, cost_col in YEAR_DEFS:
        yc = _year_code(year_label)

        closing_sum = g[f"{closing_col}_Num"].sum(min_count=1)
        cost_sum = g[f"{cost_col}_Num"].sum(min_count=1)

        summary[f"Closing_{yc}"] = closing_sum
        summary[f"Cost_{yc}"] = cost_sum

        turnover = cost_sum / closing_sum
        turnover = turnover.where(closing_sum > 0)
        turn_col = f"Turnover_{yc}"
        summary[turn_col] = turnover
        turnover_cols.append(turn_col)

        days = 365 / turnover
        days = days.where(turnover > 0)
        day_col = f"Days_{yc}"
        summary[day_col] = days
        days_cols.append(day_col)

    summary["Avg_Turnover"] = summary[turnover_cols].mean(axis=1, skipna=True)

    summary["Days_Avg"] = 365 / summary["Avg_Turnover"]
    summary.loc[summary["Avg_Turnover"] <= 0, "Days_Avg"] = np.nan

    # IQR + classes
    turnover_iqr = compute_iqr(summary["Avg_Turnover"])
    value_iqr = compute_iqr(summary["Value_FY25"])

    summary = summary.reset_index()

    summary["Turnover_Class"] = summary["Avg_Turnover"].apply(
        lambda v: classify_iqr(v, turnover_iqr, "Abnormally low turnover", "Abnormally high turnover")
    )
    summary["Value_Class"] = summary["Value_FY25"].apply(
        lambda v: classify_iqr(v, value_iqr, "Abnormally low value", "Abnormally high value")
    )

    # medians for quadrant cuts
    x_cut = float(summary["Avg_Turnover"].median(skipna=True)) if not summary["Avg_Turnover"].dropna().empty else float("nan")
    y_cut = float(summary["Value_FY25"].median(skipna=True)) if not summary["Value_FY25"].dropna().empty else float("nan")

    meta = {
        "turnover_iqr": turnover_iqr,
        "value_iqr": value_iqr,
        "x_cut": x_cut,
        "y_cut": y_cut,
        "turnover_cols": turnover_cols,
        "days_cols": days_cols,
    }
    return summary, meta


def prepare_chart_tables(summary_df, meta: Dict) -> Tuple[Dict[str, object], Dict[str, object]]:
    import numpy as np
    import pandas as pd

    turnover_cols = meta["turnover_cols"]
    days_cols = meta["days_cols"]

    # B-1 Heatmap_Turnover (show all; wrapped into blocks in Excel to protect A35/A36)
    heatmap_turnover = summary_df[["Row Labels"] + turnover_cols + ["Avg_Turnover"]].copy()
    heatmap_turnover = heatmap_turnover.sort_values("Avg_Turnover", ascending=True, na_position="last")

    # B-2 Heatmap_Value (show all; wrap into blocks)
    heatmap_value = summary_df[["Row Labels", "Value_FY25"]].copy()
    heatmap_value = heatmap_value.sort_values("Value_FY25", ascending=False, na_position="last")

    # C-1 Quadrant_Bubble (cap to keep A35/A36 untouched)
    bubble = summary_df[["Row Labels", "Avg_Turnover", "Value_FY25", "SubItem_Count"]].copy()
    bubble = bubble.dropna(subset=["Avg_Turnover", "Value_FY25"])
    bubble = bubble.sort_values("Value_FY25", ascending=False, na_position="last").head(ROWS_PER_BLOCK)

    if bubble.empty:
        x_min = x_max = y_min = y_max = np.nan
    else:
        x_min = float(bubble["Avg_Turnover"].min())
        x_max = float(bubble["Avg_Turnover"].max())
        y_min = float(bubble["Value_FY25"].min())
        y_max = float(bubble["Value_FY25"].max())

        # padding for median line visibility
        x_pad = (x_max - x_min) * 0.05 if x_max != x_min else (abs(x_max) * 0.05 + 1.0)
        y_pad = (y_max - y_min) * 0.05 if y_max != y_min else (abs(y_max) * 0.05 + 1.0)
        x_min -= x_pad
        x_max += x_pad
        y_min -= y_pad
        y_max += y_pad

    # D-1 Abnormal_Turnover_Bar (cap to layout)
    abnormal_turn = summary_df[
        (summary_df["Turnover_Class"] != "Normal") & (summary_df["Turnover_Class"] != "NA")
    ].copy()
    abnormal_turn = abnormal_turn.dropna(subset=["Days_Avg"])
    abnormal_turn = abnormal_turn.sort_values("Days_Avg", ascending=False, na_position="last").head(ROWS_PER_BLOCK)
    abnormal_turn = abnormal_turn[["Row Labels", "Days_Avg", "Avg_Turnover", "Turnover_Class"]]

    # D-2 Abnormal_Value_Bar (cap)
    abnormal_value = summary_df[
        (summary_df["Value_Class"] != "Normal") & (summary_df["Value_Class"] != "NA")
    ].copy()
    abnormal_value = abnormal_value.dropna(subset=["Value_FY25"])
    abnormal_value = abnormal_value.sort_values("Value_FY25", ascending=False, na_position="last").head(ROWS_PER_BLOCK)
    abnormal_value = abnormal_value[["Row Labels", "Value_FY25", "Value_Class"]]

    # E-1 Closing_BarLine_Trend (top 10 by value)
    top10 = summary_df.sort_values("Value_FY25", ascending=False, na_position="last").head(10).copy()
    closing_cols = [f"Closing_{_year_code(y)}" for y, _, _ in YEAR_DEFS]
    days_year_cols = [f"Days_{_year_code(y)}" for y, _, _ in YEAR_DEFS]
    trend = top10[["Row Labels"] + closing_cols + days_year_cols].copy()

    chart_tables = {
        "Heatmap_Turnover": heatmap_turnover,
        "Heatmap_Value": heatmap_value,
        "Quadrant_Bubble": bubble,
        "Abnormal_Turnover_Bar": abnormal_turn,
        "Abnormal_Value_Bar": abnormal_value,
        "Closing_BarLine_Trend": trend,
    }

    com_meta = {
        "bubble_helper": {
            "x_min": x_min,
            "x_max": x_max,
            "y_min": y_min,
            "y_max": y_max,
        }
    }
    return chart_tables, com_meta


def _content_page_rows() -> List[List[str]]:
    return [
        ["A-1", "Data (Mapped Layer)", "A", "Flat mapped detail table (formula-friendly).", "2 source sheets + left-join by Item No.", "Mapped rows + IsSubtotalRow + numeric-clean columns"],
        ["A-2", "Summary_Table", "A", "Category summary + IQR stats + abnormal flags.", "Mapped layer (subtotal rows excluded)", "Turnover/Days/Value metrics + classes"],
        ["B-1", "Heatmap_Turnover", "B", "Turnover heatmap by category and year (Excel conditional formatting).", "Summary_Table turnover columns", "Heatmap table at A10 + conditional formatting"],
        ["B-2", "Heatmap_Value", "B", "FY25 value heatmap by category (Excel conditional formatting).", "Summary_Table Value_FY25", "Heatmap table at A10 + conditional formatting"],
        ["C-1", "Quadrant_Bubble", "C", "Bubble quadrant: turnover vs value; size = sub-item count.", "Summary_Table Avg_Turnover/Value_FY25/SubItem_Count", "Excel bubble chart + median cut lines"],
        ["D-1", "Abnormal_Turnover_Bar", "D", "Abnormal turnover categories (IQR) shown as Days_Avg bars.", "Summary_Table Turnover_Class + Days_Avg", "Excel horizontal bar chart"],
        ["D-2", "Abnormal_Value_Bar", "D", "Abnormal value categories (IQR) shown as Value_FY25 bars.", "Summary_Table Value_Class + Value_FY25", "Excel horizontal bar chart"],
        ["E-1", "Closing_BarLine_Trend", "E", "Top 10 categories: yearly Closing (bars) + FY24/25 Days (line).", "Summary_Table closing + days per year", "Excel combo chart"],
    ]


def build_workbook_phase1(
    output_path: Path,
    mapped_df,
    summary_df,
    meta: Dict,
    chart_tables: Dict[str, object],
    com_meta: Dict[str, object],
) -> Dict[str, object]:
    import pandas as pd
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    def write_df(ws, df, start_row: int, start_col: int) -> None:
        header_fill = PatternFill("solid", fgColor="1F4E79")  # dark blue
        header_font = Font(name="Arial", bold=True, color="FFFFFF")
        normal_font = Font(name="Arial", size=11)

        # header
        for j, col in enumerate(df.columns, start=start_col):
            cell = ws.cell(row=start_row, column=j, value=str(col))
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        # rows
        for i, row in enumerate(df.itertuples(index=False, name=None), start=start_row + 1):
            for j, val in enumerate(row, start=start_col):
                if pd.isna(val):
                    v = None
                else:
                    v = val
                cell = ws.cell(row=i, column=j, value=v)
                cell.font = normal_font

    def set_col_widths(ws, widths: Dict[int, float]) -> None:
        for col_idx, width in widths.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = width

    def populate_chart_shell(ws, title: str, steps: List[str], conclusion: str) -> None:
        ws["A1"] = title
        ws["A3"] = "Working steps:"
        for i, step in enumerate(steps, start=1):
            ws.cell(row=3 + i, column=1, value=f"{i}. {step}")
        ws["A35"] = "Conclusion:"
        ws["A36"] = conclusion
        ws["A36"].alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[36].height = 60

    def write_wrapped_blocks(ws, df, start_row: int, start_col: int) -> Dict[str, int]:
        nrows = int(df.shape[0])
        ncols = int(df.shape[1])
        blocks = int(math.ceil(nrows / ROWS_PER_BLOCK)) if nrows else 1

        for b in range(blocks):
            r0 = b * ROWS_PER_BLOCK
            r1 = min((b + 1) * ROWS_PER_BLOCK, nrows)
            block_df = df.iloc[r0:r1].copy()

            c0 = start_col + b * (ncols + BLOCK_GAP_COLS)
            write_df(ws, block_df, start_row=start_row, start_col=c0)

        return {"nrows": nrows, "ncols": ncols, "blocks": blocks}

    wb = Workbook()
    wb.remove(wb.active)

    # Sheet order (must follow)
    ws_content = wb.create_sheet("Content Page")
    ws_data = wb.create_sheet("Data (Mapped Layer)")
    ws_summary = wb.create_sheet("Summary_Table")
    ws_b1 = wb.create_sheet("Heatmap_Turnover")
    ws_b2 = wb.create_sheet("Heatmap_Value")
    ws_c1 = wb.create_sheet("Quadrant_Bubble")
    ws_d1 = wb.create_sheet("Abnormal_Turnover_Bar")
    ws_d2 = wb.create_sheet("Abnormal_Value_Bar")
    ws_e1 = wb.create_sheet("Closing_BarLine_Trend")

    # Content Page
    content_rows = _content_page_rows()
    content_df = pd.DataFrame(
        content_rows,
        columns=["Ref ID", "Sheet Name", "Topic", "Description", "Key Inputs", "Main Outputs"],
    )
    write_df(ws_content, content_df, start_row=1, start_col=1)
    set_col_widths(ws_content, {1: 10, 2: 26, 3: 8, 4: 44, 5: 34, 6: 34})

    # Data (Mapped Layer)
    numeric_clean_cols = [f"{c}_Num" for c in NUMERIC_COLS_LEFT] + ["Value (FY25)_Num"]
    data_out_cols = (
        TEXT_COLS + NUMERIC_COLS_LEFT + ["Value (FY25)", "IsSubtotalRow"] + numeric_clean_cols
    )

    data_out = mapped_df.copy()
    data_out = data_out[data_out_cols].copy()
    write_df(ws_data, data_out, start_row=1, start_col=1)
    ws_data.freeze_panes = "A2"
    set_col_widths(ws_data, {1: 10, 2: 36, 3: 10, 4: 16, 5: 40, 6: 44})

    # Summary_Table: IQR stats block + main table
    turnover_iqr: IQRStats = meta["turnover_iqr"]
    value_iqr: IQRStats = meta["value_iqr"]

    ws_summary["A1"] = "IQR Stats (Category-level; subtotal rows excluded)"
    ws_summary["A2"] = "Metric"
    ws_summary["B2"] = "Q1"
    ws_summary["C2"] = "Q3"
    ws_summary["D2"] = "IQR"
    ws_summary["E2"] = "Lower"
    ws_summary["F2"] = "Upper"

    ws_summary["A3"] = "Avg_Turnover"
    ws_summary["B3"] = turnover_iqr.q1
    ws_summary["C3"] = turnover_iqr.q3
    ws_summary["D3"] = turnover_iqr.iqr
    ws_summary["E3"] = turnover_iqr.lower
    ws_summary["F3"] = turnover_iqr.upper

    ws_summary["A4"] = "Value_FY25"
    ws_summary["B4"] = value_iqr.q1
    ws_summary["C4"] = value_iqr.q3
    ws_summary["D4"] = value_iqr.iqr
    ws_summary["E4"] = value_iqr.lower
    ws_summary["F4"] = value_iqr.upper

    summary_cols = [
        "No",
        "Row Labels",
        "SubItem_Count",
        "Value_FY25",
        *[f"Turnover_{_year_code(y)}" for y, _, _ in YEAR_DEFS],
        "Avg_Turnover",
        "Days_Avg",
        *[f"Days_{_year_code(y)}" for y, _, _ in YEAR_DEFS],
        "Turnover_Class",
        "Value_Class",
    ]
    summary_out = summary_df[summary_cols].copy()
    write_df(ws_summary, summary_out, start_row=6, start_col=1)
    ws_summary.freeze_panes = "A7"
    set_col_widths(ws_summary, {1: 10, 2: 36, 3: 14, 4: 16})

    # Chart sheets shells + tables at A10
    populate_chart_shell(
        ws_b1,
        title="B-1 Heatmap: Inventory Turnover (Category x Year)",
        steps=[
            'Exclude subtotal rows ("Total" in Row Labels OR blank/"-" Item No.).',
            "Group by (No, Row Labels) and sum Cost of sales and Closing by year.",
            "Compute Turnover_year = SUM(Cost)/SUM(Closing) (safe divide; Closing<=0 => NA).",
            "Compute Avg_Turnover as the mean of available yearly turnovers.",
            "Sort by Avg_Turnover for readability.",
            "Apply Excel 3-color scale conditional formatting to the numeric area.",
        ],
        conclusion=(
            "Look for categories that stay low-turnover across multiple years. "
            "Those are slower-moving items and may need actions like promotion, substitution, or tighter purchasing."
        ),
    )
    b1_info = write_wrapped_blocks(ws_b1, chart_tables["Heatmap_Turnover"], start_row=10, start_col=1)
    set_col_widths(ws_b1, {1: 36, 2: 16, 3: 16, 4: 16, 5: 16, 6: 16})

    populate_chart_shell(
        ws_b2,
        title="B-2 Heatmap: FY25 Value by Category",
        steps=[
            "Aggregate the right sheet by Item No. (sum Value (FY25)) before joining.",
            "Left-join FY25 values to the detail sheet by Item No.",
            'Exclude subtotal rows ("Total" in Row Labels OR blank/"-" Item No.) from category sums.',
            "Sum Value_FY25 by (No, Row Labels) and sort descending.",
            "Apply Excel 3-color scale conditional formatting to highlight high/low value categories.",
        ],
        conclusion=(
            "Focus first on the top-value categories. If a top-value category also has slow turnover, "
            "it can tie up cash and increase aging risk."
        ),
    )
    b2_info = write_wrapped_blocks(ws_b2, chart_tables["Heatmap_Value"], start_row=10, start_col=1)
    set_col_widths(ws_b2, {1: 36, 2: 18})

    populate_chart_shell(
        ws_c1,
        title="C-1 Quadrant Bubble: Turnover vs Value (Bubble size = SubItem_Count)",
        steps=[
            "Use category-level metrics from Summary_Table (subtotal rows excluded).",
            "Plot bubbles: X=Avg_Turnover, Y=Value_FY25, Size=SubItem_Count.",
            "Draw median reference lines to split results into 4 quadrants.",
            "Use this view to spot high-value slow-turnover categories (high cash tied up).",
            f"Note: Table is capped to top {ROWS_PER_BLOCK} categories by Value_FY25 to protect the fixed layout.",
        ],
        conclusion=(
            "The upper-left quadrant (high value, low turnover) is usually the highest risk: "
            "big money tied up and moving slowly. Prioritize those categories for review."
        ),
    )
    write_df(ws_c1, chart_tables["Quadrant_Bubble"], start_row=10, start_col=1)
    set_col_widths(ws_c1, {1: 36, 2: 16, 3: 18, 4: 14})

    # median helper cells for COM (placed far right)
    x_cut = meta["x_cut"]
    y_cut = meta["y_cut"]
    helper = com_meta["bubble_helper"]

    ws_c1["L10"] = "Median_Line_Helper"
    ws_c1["L11"] = "X_vert"
    ws_c1["M11"] = "Y_vert"
    ws_c1["L12"] = x_cut
    ws_c1["M12"] = helper["y_min"]
    ws_c1["L13"] = x_cut
    ws_c1["M13"] = helper["y_max"]

    ws_c1["O11"] = "X_horz"
    ws_c1["P11"] = "Y_horz"
    ws_c1["O12"] = helper["x_min"]
    ws_c1["P12"] = y_cut
    ws_c1["O13"] = helper["x_max"]
    ws_c1["P13"] = y_cut

    populate_chart_shell(
        ws_d1,
        title="D-1 Abnormal Turnover (IQR) — Days_Avg (Higher = Slower)",
        steps=[
            "Classify categories using IQR bounds on Avg_Turnover.",
            'Filter to Turnover_Class != "Normal".',
            "Convert to Days_Avg = 365 / Avg_Turnover.",
            "Sort by Days_Avg descending to highlight the slowest movers.",
            "Create an Excel horizontal bar chart from the table at A10.",
        ],
        conclusion=(
            "These categories have unusually slow or fast turnover compared to the rest. "
            "Slow-turnover categories (high Days_Avg) usually deserve immediate follow-up."
        ),
    )
    write_df(ws_d1, chart_tables["Abnormal_Turnover_Bar"], start_row=10, start_col=1)
    set_col_widths(ws_d1, {1: 36, 2: 16, 3: 16, 4: 22})

    populate_chart_shell(
        ws_d2,
        title="D-2 Abnormal FY25 Value (IQR)",
        steps=[
            "Classify categories using IQR bounds on Value_FY25.",
            'Filter to Value_Class != "Normal".',
            "Sort by Value_FY25 descending to show the biggest outliers first.",
            "Create an Excel horizontal bar chart from the table at A10.",
        ],
        conclusion=(
            "Value outliers can dominate cash exposure. Confirm whether high-value outliers are expected "
            "(strategic stock) or accidental (overbuy / slow sell-through)."
        ),
    )
    write_df(ws_d2, chart_tables["Abnormal_Value_Bar"], start_row=10, start_col=1)
    set_col_widths(ws_d2, {1: 36, 2: 18, 3: 22})

    populate_chart_shell(
        ws_e1,
        title="E-1 Trend: Top 10 Categories — Closing (Bars) + FY24/25 Days (Line)",
        steps=[
            "Select the top 10 categories by Value_FY25.",
            "Sum yearly Closing by category for FY21/22–FY24/25.",
            "Compute Days per year = 365 / Turnover_year.",
            "Create a combo chart: clustered columns for Closing; dashed line for FY24/25 Days (secondary axis).",
        ],
        conclusion=(
            "Use this view to see which high-value categories are growing or shrinking in Closing stock, "
            "and whether the most recent year is becoming slower to move."
        ),
    )
    write_df(ws_e1, chart_tables["Closing_BarLine_Trend"], start_row=10, start_col=1)
    set_col_widths(ws_e1, {1: 36, 2: 16, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16, 8: 16, 9: 16})

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)

    com_ctx = {
        "Heatmap_Turnover": b1_info,
        "Heatmap_Value": b2_info,
        "Quadrant_Bubble": {"nrows": int(chart_tables["Quadrant_Bubble"].shape[0]), "ncols": int(chart_tables["Quadrant_Bubble"].shape[1])},
        "Abnormal_Turnover_Bar": {"nrows": int(chart_tables["Abnormal_Turnover_Bar"].shape[0]), "ncols": int(chart_tables["Abnormal_Turnover_Bar"].shape[1])},
        "Abnormal_Value_Bar": {"nrows": int(chart_tables["Abnormal_Value_Bar"].shape[0]), "ncols": int(chart_tables["Abnormal_Value_Bar"].shape[1])},
        "Closing_BarLine_Trend": {"nrows": int(chart_tables["Closing_BarLine_Trend"].shape[0]), "ncols": int(chart_tables["Closing_BarLine_Trend"].shape[1])},
        "x_cut": meta["x_cut"],
        "y_cut": meta["y_cut"],
    }
    return com_ctx


def _ole_rgb(r: int, g: int, b: int) -> int:
    # Excel COM expects OLE_COLOR (same as VBA RGB(): r + g*256 + b*65536)
    return int(r) + int(g) * 256 + int(b) * 65536


def excel_com_postprocess(report_path: Path, com_ctx: Dict[str, object], excel_visible: bool = False) -> None:
    import gc

    import pythoncom
    import win32com.client as win32

    pythoncom.CoInitialize()
    excel = None
    wb = None

    try:
        excel = win32.gencache.EnsureDispatch("Excel.Application")
        xl = win32.constants

        excel.Visible = bool(excel_visible)
        excel.DisplayAlerts = False

        wb = excel.Workbooks.Open(str(report_path))

        def format_sheet_text(ws) -> None:
            ws.Range("A1").Font.Name = "Arial"
            ws.Range("A1").Font.Size = 18
            ws.Range("A1").Font.Bold = True

            ws.Range("A3").Font.Name = "Arial"
            ws.Range("A3").Font.Size = 11
            ws.Range("A3").Font.Bold = True
            ws.Range("A3").Font.Underline = xl.xlUnderlineStyleSingle

            ws.Range("A4:A20").Font.Name = "Arial"
            ws.Range("A4:A20").Font.Size = 11

            ws.Range("A35").Font.Name = "Arial"
            ws.Range("A35").Font.Size = 11
            ws.Range("A35").Font.Bold = True

            ws.Range("A36").Font.Name = "Arial"
            ws.Range("A36").Font.Size = 11
            ws.Range("A36").WrapText = True

        def apply_3color_scale(rng) -> None:
            try:
                rng.FormatConditions.Delete()
            except Exception:
                pass

            cs = rng.FormatConditions.AddColorScale(3)
            cs.ColorScaleCriteria(1).Type = xl.xlConditionValueLowestValue
            cs.ColorScaleCriteria(1).FormatColor.Color = _ole_rgb(248, 105, 107)  # red

            cs.ColorScaleCriteria(2).Type = xl.xlConditionValuePercentile
            cs.ColorScaleCriteria(2).Value = 50
            cs.ColorScaleCriteria(2).FormatColor.Color = _ole_rgb(255, 235, 156)  # yellow

            cs.ColorScaleCriteria(3).Type = xl.xlConditionValueHighestValue
            cs.ColorScaleCriteria(3).FormatColor.Color = _ole_rgb(99, 190, 123)  # green

        # Format all chart sheets (A1/A3/A4../A35/A36)
        for name in (
            "Heatmap_Turnover",
            "Heatmap_Value",
            "Quadrant_Bubble",
            "Abnormal_Turnover_Bar",
            "Abnormal_Value_Bar",
            "Closing_BarLine_Trend",
        ):
            format_sheet_text(wb.Worksheets(name))

        # B-1 Heatmap_Turnover conditional formatting (wrapped blocks)
        ws_b1 = wb.Worksheets("Heatmap_Turnover")
        b1 = com_ctx["Heatmap_Turnover"]
        nrows_total = int(b1["nrows"])
        ncols = int(b1["ncols"])
        blocks = int(b1["blocks"])

        for b in range(blocks):
            rows_in_block = min(ROWS_PER_BLOCK, max(0, nrows_total - b * ROWS_PER_BLOCK))
            if rows_in_block <= 0:
                break
            start_col = 1 + b * (ncols + BLOCK_GAP_COLS)
            start_row = 10

            # numeric area (skip Row Labels col)
            r1 = start_row + 1
            r2 = start_row + rows_in_block
            c1 = start_col + 1
            c2 = start_col + ncols - 1

            rng = ws_b1.Range(ws_b1.Cells(r1, c1), ws_b1.Cells(r2, c2))
            apply_3color_scale(rng)

        # B-2 Heatmap_Value conditional formatting (wrapped blocks)
        ws_b2 = wb.Worksheets("Heatmap_Value")
        b2 = com_ctx["Heatmap_Value"]
        nrows_total = int(b2["nrows"])
        ncols = int(b2["ncols"])
        blocks = int(b2["blocks"])

        for b in range(blocks):
            rows_in_block = min(ROWS_PER_BLOCK, max(0, nrows_total - b * ROWS_PER_BLOCK))
            if rows_in_block <= 0:
                break
            start_col = 1 + b * (ncols + BLOCK_GAP_COLS)
            start_row = 10

            r1 = start_row + 1
            r2 = start_row + rows_in_block
            value_col = start_col + 1  # column B of the block
            rng = ws_b2.Range(ws_b2.Cells(r1, value_col), ws_b2.Cells(r2, value_col))
            apply_3color_scale(rng)

        # C-1 Bubble chart + median lines
        ws_c1 = wb.Worksheets("Quadrant_Bubble")
        nrows = int(com_ctx["Quadrant_Bubble"]["nrows"])
        if nrows > 0:
            data_row1 = 11
            data_row2 = 10 + nrows

            left = ws_c1.Range("F10").Left
            top = ws_c1.Range("F10").Top
            width = 520
            height = 320

            chart_obj = ws_c1.ChartObjects().Add(left, top, width, height)
            ch = chart_obj.Chart
            ch.ChartType = xl.xlBubble
            ch.HasLegend = True

            # Clear any default series before building fresh ones
            while ch.SeriesCollection().Count > 0:
                ch.SeriesCollection(1).Delete()

            ch.SeriesCollection().NewSeries()
            s1 = ch.SeriesCollection(1)
            s1.Name = "Categories"
            s1.XValues = ws_c1.Range(f"B{data_row1}:B{data_row2}")
            s1.Values = ws_c1.Range(f"C{data_row1}:C{data_row2}")
            s1.BubbleSizes = ws_c1.Range(f"D{data_row1}:D{data_row2}")
            try:
                s1.ChartType = xl.xlBubble
            except Exception:
                pass
            try:
                s1.Format.Line.Visible = False
            except Exception:
                pass

            # Median line helper ranges are in L12:M13 and O12:P13
            ch.SeriesCollection().NewSeries()
            s2 = ch.SeriesCollection(2)
            s2.Name = "Median Turnover"
            s2.XValues = ws_c1.Range("L12:L13")
            s2.Values = ws_c1.Range("M12:M13")
            s2.ChartType = xl.xlXYScatterLinesNoMarkers
            s2.Format.Line.ForeColor.RGB = _ole_rgb(120, 120, 120)
            try:
                s2.Format.Line.DashStyle = xl.xlDash
            except Exception:
                try:
                    s2.Format.Line.DashStyle = xl.xlContinuous
                except Exception:
                    pass

            ch.SeriesCollection().NewSeries()
            s3 = ch.SeriesCollection(3)
            s3.Name = "Median Value"
            s3.XValues = ws_c1.Range("O12:O13")
            s3.Values = ws_c1.Range("P12:P13")
            s3.ChartType = xl.xlXYScatterLinesNoMarkers
            s3.Format.Line.ForeColor.RGB = _ole_rgb(120, 120, 120)
            try:
                s3.Format.Line.DashStyle = xl.xlDash
            except Exception:
                try:
                    s3.Format.Line.DashStyle = xl.xlContinuous
                except Exception:
                    pass

            try:
                ch.Axes(xl.xlCategory).HasTitle = True
                ch.Axes(xl.xlCategory).AxisTitle.Text = "Avg_Turnover"
                ch.Axes(xl.xlValue).HasTitle = True
                ch.Axes(xl.xlValue).AxisTitle.Text = "Value_FY25"
            except Exception:
                pass

        # D-1 Abnormal Turnover bar chart
        ws_d1 = wb.Worksheets("Abnormal_Turnover_Bar")
        nrows = int(com_ctx["Abnormal_Turnover_Bar"]["nrows"])
        if nrows > 0:
            data_row1 = 11
            data_row2 = 10 + nrows

            left = ws_d1.Range("F10").Left
            top = ws_d1.Range("F10").Top
            width = 520
            height = 320

            chart_obj = ws_d1.ChartObjects().Add(left, top, width, height)
            ch = chart_obj.Chart
            ch.ChartType = xl.xlBarClustered
            ch.SetSourceData(ws_d1.Range(f"A10:B{data_row2}"))
            ch.HasLegend = False
            try:
                ch.Axes(xl.xlCategory).ReversePlotOrder = True
            except Exception:
                pass

        # D-2 Abnormal Value bar chart
        ws_d2 = wb.Worksheets("Abnormal_Value_Bar")
        nrows = int(com_ctx["Abnormal_Value_Bar"]["nrows"])
        if nrows > 0:
            data_row2 = 10 + nrows

            left = ws_d2.Range("F10").Left
            top = ws_d2.Range("F10").Top
            width = 520
            height = 320

            chart_obj = ws_d2.ChartObjects().Add(left, top, width, height)
            ch = chart_obj.Chart
            ch.ChartType = xl.xlBarClustered
            ch.SetSourceData(ws_d2.Range(f"A10:B{data_row2}"))
            ch.HasLegend = False
            try:
                ch.Axes(xl.xlCategory).ReversePlotOrder = True
            except Exception:
                pass

        # E-1 Combo chart (Closing bars + FY24/25 Days line)
        ws_e1 = wb.Worksheets("Closing_BarLine_Trend")
        nrows = int(com_ctx["Closing_BarLine_Trend"]["nrows"])
        if nrows > 0:
            data_row1 = 11
            data_row2 = 10 + nrows

            left = ws_e1.Range("K10").Left
            top = ws_e1.Range("K10").Top
            width = 620
            height = 320

            chart_obj = ws_e1.ChartObjects().Add(left, top, width, height)
            ch = chart_obj.Chart
            ch.ChartType = xl.xlColumnClustered
            ch.SetSourceData(ws_e1.Range(f"A10:E{data_row2}"))
            ch.HasLegend = True

            # Add FY24/25 days as dashed line on secondary axis (Days_FY24_25 is the last Days_ column)
            # Table columns: A Row Labels, B-E Closing, F-I Days
            days_col_letter = "I"
            ch.SeriesCollection().NewSeries()
            s = ch.SeriesCollection(ch.SeriesCollection().Count)
            s.Name = "Days_FY24/25"
            s.XValues = ws_e1.Range(f"A{data_row1}:A{data_row2}")
            s.Values = ws_e1.Range(f"{days_col_letter}{data_row1}:{days_col_letter}{data_row2}")
            s.ChartType = xl.xlLine
            s.AxisGroup = xl.xlSecondary
            try:
                s.Format.Line.DashStyle = xl.xlDash
            except Exception:
                pass

        wb.Save()

    finally:
        try:
            if wb is not None:
                wb.Close(SaveChanges=True)
        except Exception:
            pass
        try:
            if excel is not None:
                excel.Quit()
        except Exception:
            pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass
        gc.collect()


def run_execute(input_path: Path, output_path: Path, excel_visible: bool = False) -> None:
    left_df, right_df = load_source_data(input_path)
    mapped = build_mapped_layer(left_df, right_df)
    summary, meta = build_summary_table(mapped)
    chart_tables, com_meta = prepare_chart_tables(summary, meta)

    com_ctx = build_workbook_phase1(
        output_path=output_path,
        mapped_df=mapped,
        summary_df=summary,
        meta=meta,
        chart_tables=chart_tables,
        com_meta=com_meta,
    )

    excel_com_postprocess(output_path, com_ctx, excel_visible=excel_visible)

    # FINAL PRINTS (EXECUTE MODE)
    turnover_iqr: IQRStats = meta["turnover_iqr"]
    value_iqr: IQRStats = meta["value_iqr"]

    turnover_low = int((summary["Turnover_Class"] == "Abnormally low turnover").sum())
    turnover_high = int((summary["Turnover_Class"] == "Abnormally high turnover").sum())
    value_low = int((summary["Value_Class"] == "Abnormally low value").sum())
    value_high = int((summary["Value_Class"] == "Abnormally high value").sum())

    print("\nREPORT GENERATED")
    print(f"- Output path: {output_path}")
    print(f"- Abnormal turnover: low={turnover_low}, high={turnover_high}")
    print(f"- Abnormal value:    low={value_low}, high={value_high}")
    print(f"- Quadrant medians:  x_cut(Avg_Turnover)={meta['x_cut']}, y_cut(Value_FY25)={meta['y_cut']}")
    print(
        f"- IQR Avg_Turnover:  lower={turnover_iqr.lower}, upper={turnover_iqr.upper} (Q1={turnover_iqr.q1}, Q3={turnover_iqr.q3})"
    )
    print(
        f"- IQR Value_FY25:    lower={value_iqr.lower}, upper={value_iqr.upper} (Q1={value_iqr.q1}, Q3={value_iqr.q3})"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate refreshable inventory profile report (Excel-native charts).")
    parser.add_argument("--run", choices=["PLAN", "EXECUTE"], default=RUN_MODE)
    parser.add_argument("--input", default=DEFAULT_INPUT_PATH, help="Source workbook path")
    parser.add_argument("--output", default="", help="Output report path (default: <input>_REPORT.xlsx)")
    parser.add_argument("--excel-visible", action="store_true", help="Show Excel while running COM steps")
    args = parser.parse_args()

    input_path = Path(args.input)
    output_path = determine_output_path(input_path, args.output or None)

    if args.run != "EXECUTE":
        issues = validate_prereqs_light(input_path)
        print("Prerequisite check (light):")
        if issues:
            for msg in issues:
                print(f"- {msg}")
        else:
            print("- OK")

        print()
        print_execution_plan()
        print('\nTo run the full pipeline after approval: set RUN_MODE="EXECUTE" or run `--run EXECUTE`.')
        return

    # EXECUTE
    run_execute(input_path=input_path, output_path=output_path, excel_visible=bool(args.excel_visible))


if __name__ == "__main__":
    main()
