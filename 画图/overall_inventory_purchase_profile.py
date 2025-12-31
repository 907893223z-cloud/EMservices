from __future__ import annotations

import math
import os
import re
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Tuple

import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

# ---------------------------------------------------------------------------
# Paths and configuration
# ---------------------------------------------------------------------------
INPUT_FILE = Path(
    r"C:\Users\RichardZuoYueming\Desktop\inventory仿制\2. profile for purchase\working_space\source_file_all.xlsx"
)
OUTPUT_FILE = INPUT_FILE.with_name("overall_inventory_purchase_profile_V2.xlsx")

SHEET_MASTER_ITEMS = "unique_item_no."
SHEET_PURCHASE = "value_entires_purchase_D365"
YEAR_END_SHEETS = {
    "FY 21/22": "FY22",
    "FY22/23": "FY23",
    "FY23/24": "FY24",
    "FY24/25": "FY25",
}
FY_LABELS = ["FY 21/22", "FY22/23", "FY23/24", "FY24/25"]

CONTENT_SHEETS = [
    ("A-1-DataLayer", "Data_Layer", "A", "Data source and mapped tables"),
    ("B-1-Summary", "Overall_Purchase_Profile", "B", "Summary table for FY21/22 to FY24/25"),
    ("C-1-Charts", "Charts", "C", "Top 10 purchase charts"),
    ("D-1-Pivot", "Pivot", "D", "Pivot (native if Excel present, fallback via pandas)"),
    ("D-2-Description", "description", "D", "Item descriptions from purchase receipts"),
    ("D-3-QA", "QA_Log", "D", "QA metrics and data quality flags"),
]

NUMBER_FMT_INT = "#,##0"
NUMBER_FMT_DECIMAL = "#,##0.00"

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def as_text(value) -> Optional[str]:
    if pd.isna(value):
        return None
    text = str(value).strip()
    if text == "":
        return None
    return text


def normalize_item_key(value) -> Optional[str]:
    text = as_text(value)
    if text is None:
        return None
    return text.strip().upper()


def normalize_financial_year(value) -> Optional[str]:
    text = as_text(value)
    if text is None:
        return None
    compact = re.sub(r"[\s\-]+", "", text).upper()
    # Examples handled: FY21/22, FY 21/22, FY21-22, 21/22, 2122
    m = re.search(r"FY?(\d{2})[\/\-]?(\d{2})", compact)
    if not m:
        m = re.search(r"(\d{2})[\/\-](\d{2})", compact)
    if not m and re.match(r"^\d{4}$", compact):
        m = re.match(r"(\d{2})(\d{2})", compact)
    if not m:
        return None
    start, end = m.group(1), m.group(2)
    try:
        start_int = int(start)
        end_int = int(end)
    except ValueError:
        return None
    if start_int not in {21, 22, 23, 24} or end_int not in {22, 23, 24, 25}:
        return None
    label = f"FY {start}/{end}" if start == "21" else f"FY{start}/{end}"
    if label in FY_LABELS:
        return label
    return None


def find_column(df: pd.DataFrame, target: str) -> str:
    target_norm = normalize_label(target)
    for col in df.columns:
        if normalize_label(col) == target_norm:
            return col
    raise KeyError(f"Column '{target}' not found. Available columns: {list(df.columns)}")


def normalize_label(label: str | float | int) -> str:
    text = str(label)
    text = re.sub(r"\s+", " ", text)
    return text.strip().lower()


def is_valid_item_code(value) -> bool:
    text = as_text(value)
    if text is None:
        return False
    if text.upper() in {"RAW", "GRAND TOTAL"}:
        return False
    return re.match(r"^[A-Za-z0-9][A-Za-z0-9\-]*$", text) is not None


def ensure_parent(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)


def pick_numeric(value) -> Optional[float]:
    if isinstance(value, str):
        value = value.replace(",", "")
    try:
        num = float(value)
    except (TypeError, ValueError):
        return None
    if math.isnan(num):
        return None
    return num


# ---------------------------------------------------------------------------
# Data loading
# ---------------------------------------------------------------------------
def load_master_items() -> pd.DataFrame:
    df = pd.read_excel(INPUT_FILE, sheet_name=SHEET_MASTER_ITEMS)
    item_col = find_column(df, "Item")
    df["Item No"] = df[item_col]
    df["join_key"] = df["Item No"].apply(normalize_item_key)
    df = df[(df["join_key"].notna()) & (~df["Item No"].astype(str).str.contains(r"^\s*\(blank\)\s*$", case=False))]
    df = df[~df["Item No"].astype(str).str.contains(r"Grand Total", case=False)]
    df = df.drop_duplicates(subset=["join_key"], keep="first")
    df = df[["Item No", "join_key"]].reset_index(drop=True)
    return df


def load_purchase_receipts() -> pd.DataFrame:
    df = pd.read_excel(INPUT_FILE, sheet_name=SHEET_PURCHASE, dtype={"Document No.": str})
    fy_col = find_column(df, "Financial Year")
    doc_type_col = find_column(df, "Document Type")
    doc_no_col = find_column(df, "Document No.")
    qty_col = find_column(df, "Valued Quantity")
    item_col = find_column(df, "Item No.")
    desc_col = find_column(df, "Description")

    df["Document Type_norm"] = df[doc_type_col].apply(lambda x: as_text(x).lower() if as_text(x) else "")
    df = df[df["Document Type_norm"] == "purchase receipt"].copy()

    df["Financial Year_norm"] = df[fy_col].apply(normalize_financial_year)
    df["join_key"] = df[item_col].apply(normalize_item_key)
    df = df[(df["Financial Year_norm"].notna()) & (df["join_key"].notna())]

    df_subset = df[[fy_col, item_col, doc_no_col, qty_col, desc_col, "Financial Year_norm", "join_key"]].rename(
        columns={
            fy_col: "Financial Year",
            item_col: "Item No",
            doc_no_col: "Document No",
            qty_col: "Valued Quantity",
            desc_col: "Description",
        }
    )
    return df_subset.reset_index(drop=True)


def aggregate_purchases(df: pd.DataFrame) -> pd.DataFrame:
    grouped = (
        df.groupby(["join_key", "Financial Year_norm"])
        .agg(
            **{
                "No. of purchases": ("Document No", "nunique"),
                "Purchase Quantity": ("Valued Quantity", "sum"),
            }
        )
        .reset_index()
        .rename(columns={"Financial Year_norm": "Financial Year"})
    )
    return grouped


def load_year_end_quantities() -> Dict[str, Dict[str, float]]:
    results: Dict[str, Dict[str, float]] = {}
    for fy_label, sheet_name in YEAR_END_SHEETS.items():
        raw = pd.read_excel(INPUT_FILE, sheet_name=sheet_name, header=None)
        header_row = None
        for idx in range(len(raw)):
            first_cell = as_text(raw.iloc[idx, 0])
            if first_cell and first_cell.lower() == "item no.":
                header_row = idx
                break
        if header_row is None:
            raise ValueError(f"Header row not found in sheet {sheet_name} (looking for 'Item No.' in column A)")

        data = raw.iloc[header_row + 1 :].reset_index(drop=True)
        qty_map: Dict[str, float] = {}
        for _, row in data.iterrows():
            item = row.iloc[0]
            if not is_valid_item_code(item):
                continue
            qty = pick_numeric(row.iloc[15] if len(row) > 15 else None)
            if qty is None:
                continue
            key = normalize_item_key(item)
            if key:
                qty_map[key] = qty
        results[fy_label] = qty_map
    return results


# ---------------------------------------------------------------------------
# Data shaping
# ---------------------------------------------------------------------------
def build_long_profile(
    master_items: pd.DataFrame,
    purchase_agg: pd.DataFrame,
    year_end: Dict[str, Dict[str, float]],
) -> pd.DataFrame:
    purchase_lookup: Dict[Tuple[str, str], Tuple[int, float]] = {}
    for _, row in purchase_agg.iterrows():
        purchase_lookup[(row["join_key"], row["Financial Year"])] = (
            int(row["No. of purchases"]),
            float(row["Purchase Quantity"]),
        )

    rows: List[Dict] = []
    for _, item_row in master_items.iterrows():
        item_no = item_row["Item No"]
        key = item_row["join_key"]
        for fy in FY_LABELS:
            no_purch, qty = purchase_lookup.get((key, fy), (0, 0.0))
            year_end_qty = year_end.get(fy, {}).get(key, None)
            rows.append(
                {
                    "Item No": item_no,
                    "join_key": key,
                    "Financial Year": fy,
                    "No. of purchases": no_purch,
                    "Purchase Quantity": qty,
                    "Year End Quantity": year_end_qty,
                }
            )
    return pd.DataFrame(rows)


def build_summary_wide(long_df: pd.DataFrame, master_items: pd.DataFrame) -> pd.DataFrame:
    cols: List[str] = ["S/n", "Item no."]
    for fy in FY_LABELS:
        cols.extend(
            [
                f"{fy} No. of purchases",
                f"{fy} Purchase Quantity",
                f"{fy} Year End Quantity Balance Inventory Valuation Report",
            ]
        )

    summary_rows: List[List] = []
    for idx, item_row in enumerate(master_items.itertuples(index=False), start=1):
        row_vals: List = [idx, item_row[0]]
        key = item_row[1]
        item_data = long_df[long_df["join_key"] == key]
        for fy in FY_LABELS:
            subset = item_data[item_data["Financial Year"] == fy]
            no_p = int(subset["No. of purchases"].iloc[0]) if not subset.empty else 0
            qty = float(subset["Purchase Quantity"].iloc[0]) if not subset.empty else 0.0
            year_end_qty = subset["Year End Quantity"].iloc[0] if not subset.empty else None
            row_vals.extend([no_p, qty, year_end_qty])
        summary_rows.append(row_vals)

    return pd.DataFrame(summary_rows, columns=cols)


def build_description_dict(
    purchase_receipts: pd.DataFrame, master_items: pd.DataFrame
) -> Tuple[pd.DataFrame, Dict[str, str]]:
    """Return (description table df, primary description mapping by Item No)."""
    join_to_item = {row["join_key"]: row["Item No"] for _, row in master_items.iterrows()}
    desc_map: Dict[str, List[str]] = {}
    for _, row in purchase_receipts.iterrows():
        key = row.get("join_key")
        desc = as_text(row.get("Description"))
        if not key or not desc:
            continue
        lst = desc_map.setdefault(key, [])
        if desc not in lst:
            lst.append(desc)

    rows: List[Dict] = []
    primary_map: Dict[str, str] = {}
    serial = 1
    for key in sorted(desc_map.keys()):
        item_display = join_to_item.get(key, key)
        descs = desc_map[key]
        if descs:
            primary_map[item_display] = descs[0]
        for desc in descs:
            rows.append({"S/n": serial, "Item No": item_display, "Description": desc})
            serial += 1
    desc_df = pd.DataFrame(rows)
    return desc_df, primary_map


def build_topn(long_df: pd.DataFrame, n: int = 10) -> Tuple[pd.DataFrame, pd.DataFrame]:
    total_qty = (
        long_df.groupby("Item No")["Purchase Quantity"]
        .sum()
        .reset_index()
        .sort_values(by="Purchase Quantity", ascending=False)
        .head(n)
    )
    total_cnt = (
        long_df.groupby("Item No")["No. of purchases"]
        .sum()
        .reset_index()
        .sort_values(by="No. of purchases", ascending=False)
        .head(n)
    )
    return total_qty, total_cnt


def build_pivot_fallback(long_df: pd.DataFrame) -> Dict[str, pd.DataFrame]:
    qty = (
        long_df.pivot_table(
            index="Item No",
            columns="Financial Year",
            values="Purchase Quantity",
            aggfunc="sum",
            fill_value=0,
        )
        .reset_index()
    )
    qty_cols = ["Item No"] + [fy for fy in FY_LABELS if fy in qty.columns]
    qty = qty.reindex(columns=qty_cols)
    cnt = (
        long_df.pivot_table(
            index="Item No",
            columns="Financial Year",
            values="No. of purchases",
            aggfunc="sum",
            fill_value=0,
        )
        .reset_index()
    )
    cnt_cols = ["Item No"] + [fy for fy in FY_LABELS if fy in cnt.columns]
    cnt = cnt.reindex(columns=cnt_cols)
    ordered = long_df.copy()
    ordered["Financial Year"] = pd.Categorical(ordered["Financial Year"], categories=FY_LABELS, ordered=True)
    latest_year_end = ordered.sort_values(by="Financial Year").groupby("Item No")["Year End Quantity"].last().reset_index()
    return {"Purchase Quantity": qty, "No. of purchases": cnt, "Year End Quantity (last FY)": latest_year_end}


def build_qa_checks(
    master_items: pd.DataFrame,
    long_df: pd.DataFrame,
    year_end: Dict[str, Dict[str, float]],
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    items_with_purchase = long_df.groupby("Item No")["Purchase Quantity"].sum()
    purchase_items = items_with_purchase[items_with_purchase != 0].index.tolist()
    year_end_items = set()
    for qty_map in year_end.values():
        year_end_items.update(qty_map.keys())

    missing_year_end_rows = long_df[(long_df["Purchase Quantity"] != 0) & (long_df["Year End Quantity"].isna())]
    missing_items = sorted(missing_year_end_rows["Item No"].unique().tolist())

    metrics = [
        {"Check": "Total master items", "Value": len(master_items)},
        {"Check": "Items with Purchase Receipt in FY window", "Value": len(purchase_items)},
        {"Check": "Items with any year-end qty found", "Value": len(year_end_items)},
        {"Check": "Items with purchases but missing year-end qty (any FY)", "Value": len(missing_items)},
    ]
    metrics_df = pd.DataFrame(metrics)

    missing_df = pd.DataFrame({"Item No": missing_items})
    return metrics_df, missing_df


# ---------------------------------------------------------------------------
# Excel writing helpers
# ---------------------------------------------------------------------------
def autofit_columns(ws, min_width: int = 8, max_width: int = 40) -> None:
    for col_cells in ws.columns:
        col_letter = get_column_letter(col_cells[0].column)
        max_len = 0
        for cell in col_cells:
            val = cell.value
            try:
                val_len = len(str(val))
            except Exception:
                val_len = 0
            if val_len > max_len:
                max_len = val_len
        width = min(max(max_len + 2, min_width), max_width)
        ws.column_dimensions[col_letter].width = width


def apply_border(ws, min_row: int, max_row: int, min_col: int, max_col: int) -> None:
    border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            ws.cell(row=r, column=c).border = border


def add_table(ws, ref: str, name: str) -> None:
    table = Table(displayName=name, ref=ref)
    style = TableStyleInfo(name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False, showRowStripes=True)
    table.tableStyleInfo = style
    ws.add_table(table)


def add_bar_chart(
    ws,
    data_start_row: int,
    data_end_row: int,
    category_col: int,
    value_col: int,
    anchor: str,
    title: str,
    y_axis_title: str,
) -> None:
    chart = BarChart()
    chart.type = "col"
    chart.title = title
    chart.y_axis.title = y_axis_title
    data = Reference(ws, min_col=value_col, max_col=value_col, min_row=data_start_row, max_row=data_end_row)
    cats = Reference(ws, min_col=category_col, max_col=category_col, min_row=data_start_row + 1, max_row=data_end_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.legend = None
    chart.height = 12
    chart.width = 24
    ws.add_chart(chart, anchor)


def write_dataframe(ws, df: pd.DataFrame, start_row: int, start_col: int = 1, header_font: Optional[Font] = None) -> None:
    header_font = header_font or Font(bold=True)
    for col_idx, col_name in enumerate(df.columns, start=start_col):
        cell = ws.cell(row=start_row, column=col_idx, value=col_name)
        cell.font = header_font
    for row_offset, (_, row) in enumerate(df.iterrows(), start=1):
        for col_idx, value in enumerate(row, start=start_col):
            ws.cell(row=start_row + row_offset, column=col_idx, value=value)


def format_data_layer(ws, raw_rows: int, raw_cols: int, long_start: int, long_rows: int, long_cols: int) -> None:
    ws.freeze_panes = "A2"
    header_font = Font(bold=True)
    # Raw header row
    for cell in ws[1]:
        cell.font = header_font
    # Long header row
    long_header_row = long_start + 1
    for cell in ws[long_header_row]:
        cell.font = header_font
    # Add tables with precise ranges
    raw_ref = f"A1:{get_column_letter(raw_cols)}{raw_rows + 1}"
    add_table(ws, raw_ref, "tbl_purchase_receipt_raw")
    long_end_row = long_header_row + long_rows
    long_ref = f"A{long_header_row}:{get_column_letter(long_cols)}{long_end_row}"
    add_table(ws, long_ref, "tbl_purchase_profile_long")
    # Number formats for long table
    for r in range(long_header_row + 1, long_end_row + 1):
        ws.cell(row=r, column=3).number_format = NUMBER_FMT_INT
        ws.cell(row=r, column=4).number_format = NUMBER_FMT_DECIMAL
        ws.cell(row=r, column=5).number_format = NUMBER_FMT_DECIMAL
    autofit_columns(ws)


def build_summary_sheet(ws, summary_df: pd.DataFrame) -> None:
    ws.delete_rows(1, ws.max_row)
    max_cols = 2 + 3 * len(FY_LABELS)
    last_col_letter = get_column_letter(max_cols)

    title = "Summary on Inventory Purchase (Overall Inventory) from FY21/22 to FY24/25"
    source = (
        "Source: D365 Transaction Detail (Purchase Receipt only) & Inventory Valuation Report (RAW). Generated by script."
    )

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_cols)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_cols)
    ws["A1"] = title
    ws["A2"] = source
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"].font = Font(italic=True)

    # Blank rows 3-4
    ws.append([])
    ws.append([])

    # Headers row 5 (group) and row 6 (sub)
    header_font = Font(bold=True)
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Merge S/n and Item no. vertically
    ws.merge_cells("A5:A6")
    ws.merge_cells("B5:B6")
    ws["A5"] = "S/n"
    ws["B5"] = "Item no."
    ws["A5"].font = header_font
    ws["B5"].font = header_font
    ws["A5"].alignment = align_center
    ws["B5"].alignment = align_center

    col_pointer = 3
    for fy in FY_LABELS:
        start_col = col_pointer
        end_col = col_pointer + 2
        ws.merge_cells(
            start_row=5, start_column=start_col, end_row=5, end_column=end_col
        )
        ws.cell(row=5, column=start_col, value=fy).font = header_font
        ws.cell(row=5, column=start_col).alignment = align_center
        ws.cell(row=6, column=start_col, value="No. of purchases").font = header_font
        ws.cell(row=6, column=start_col + 1, value="Purchase Quantity").font = header_font
        ws.cell(
            row=6,
            column=start_col + 2,
            value="Year End Quantity Balance Inventory Valuation Report",
        ).font = header_font
        for c in range(start_col, end_col + 1):
            ws.cell(row=6, column=c).alignment = align_center
        col_pointer += 3

    # Data rows start at row 7
    data_start_row = 7
    for row_idx, (_, row) in enumerate(summary_df.iterrows(), start=0):
        excel_row = data_start_row + row_idx
        for col_idx, value in enumerate(row, start=1):
            ws.cell(row=excel_row, column=col_idx, value=value)

    # Number formats
    max_row = data_start_row + len(summary_df) - 1
    for col_idx in range(3, max_cols + 1):
        header_label = ws.cell(row=6, column=col_idx).value
        number_format = NUMBER_FMT_INT if "No. of purchases" in str(header_label) else NUMBER_FMT_DECIMAL
        for r in range(data_start_row, max_row + 1):
            ws.cell(row=r, column=col_idx).number_format = number_format

    apply_border(ws, 5, max_row, 1, max_cols)
    ws.freeze_panes = "C7"
    autofit_columns(ws)


def build_charts_sheet(ws, top_qty: pd.DataFrame, top_cnt: pd.DataFrame, item_desc_map: Dict[str, str]) -> None:
    ws.delete_rows(1, ws.max_row)
    header_font = Font(bold=True)
    wrap = Alignment(wrap_text=True)

    if top_qty.empty and top_cnt.empty:
        ws["A1"] = "No purchase data available to build charts."
        autofit_columns(ws)
        return

    # Chart 1 description
    desc1 = (
        "Top 10 items by total Purchase Quantity across FY21/22 to FY24/25. "
        "Filtered to Document Type = Purchase Receipt only; counts distinct Document No per FY; "
        "Purchase Quantity is summed Valued Quantity (negatives retained); year-end quantities come from FY valuation sheets column P."
    )
    ws["A1"] = desc1
    ws["A1"].alignment = wrap

    start_row_qty = 3
    if not top_qty.empty:
        ws.cell(row=start_row_qty, column=1, value="Item No").font = header_font
        ws.cell(row=start_row_qty, column=2, value="Description").font = header_font
        ws.cell(row=start_row_qty, column=3, value="Total Purchase Quantity").font = header_font
        for idx, (_, row) in enumerate(top_qty.iterrows(), start=1):
            item = row["Item No"]
            ws.cell(row=start_row_qty + idx, column=1, value=item)
            ws.cell(row=start_row_qty + idx, column=2, value=item_desc_map.get(item, ""))
            ws.cell(row=start_row_qty + idx, column=3, value=row["Purchase Quantity"]).number_format = NUMBER_FMT_DECIMAL
        qty_end_row = start_row_qty + len(top_qty)
        add_bar_chart(
            ws,
            data_start_row=start_row_qty,
            data_end_row=qty_end_row,
            category_col=1,
            value_col=3,
            anchor="F2",
            title="Top 10 by Total Purchase Quantity",
            y_axis_title="Purchase Quantity",
        )
        conclusion_row = qty_end_row + 2
        ws.cell(
            row=conclusion_row,
            column=1,
            value="Conclusion: Purchases are concentrated in the items above; monitor spikes or negative quantities for potential returns.",
        ).alignment = wrap
    else:
        conclusion_row = start_row_qty
        ws.cell(
            row=conclusion_row,
            column=1,
            value="No Purchase Quantity data available.",
        )

    # Chart 2
    desc2_row = conclusion_row + 2
    desc2 = (
        "Top 10 items by total number of purchase receipts (distinct Document No) across FYs. "
        "Data source is Purchase Receipt only; each FY counts distinct Document No; totals sum across FYs."
    )
    ws.cell(row=desc2_row, column=1, value=desc2).alignment = wrap

    start_row_cnt = desc2_row + 2
    if not top_cnt.empty:
        ws.cell(row=start_row_cnt, column=1, value="Item No").font = header_font
        ws.cell(row=start_row_cnt, column=2, value="Description").font = header_font
        ws.cell(row=start_row_cnt, column=3, value="Total No. of purchases").font = header_font
        for idx, (_, row) in enumerate(top_cnt.iterrows(), start=1):
            item = row["Item No"]
            ws.cell(row=start_row_cnt + idx, column=1, value=item)
            ws.cell(row=start_row_cnt + idx, column=2, value=item_desc_map.get(item, ""))
            ws.cell(row=start_row_cnt + idx, column=3, value=row["No. of purchases"]).number_format = NUMBER_FMT_INT
        cnt_end_row = start_row_cnt + len(top_cnt)
        add_bar_chart(
            ws,
            data_start_row=start_row_cnt,
            data_end_row=cnt_end_row,
            category_col=1,
            value_col=3,
            anchor="F" + str(desc2_row + 1),
            title="Top 10 by Total No. of Purchases",
            y_axis_title="No. of purchases",
        )

        ws.cell(
            row=cnt_end_row + 2,
            column=1,
            value="Conclusion: Items above drive the highest receipt frequency; consider inventory review and supplier performance for these SKUs.",
        ).alignment = wrap
    else:
        ws.cell(row=start_row_cnt, column=1, value="No purchase count data available.")

    autofit_columns(ws)


def build_content_sheet(ws) -> None:
    ws.delete_rows(1, ws.max_row)
    df = pd.DataFrame(CONTENT_SHEETS, columns=["ID", "Sheet Name", "Topic/Theme", "Description"])
    write_dataframe(ws, df, start_row=1)
    autofit_columns(ws)


def build_description_sheet(ws, desc_df: pd.DataFrame) -> None:
    ws.delete_rows(1, ws.max_row)
    header_font = Font(bold=True)
    center = Alignment(horizontal="center", vertical="center")

    ws["A2"] = "Source: Purchase Receipt descriptions from value_entires_purchase_D365 (Document Type = Purchase Receipt)"
    ws["A2"].font = Font(italic=True)

    ws["A4"] = "S/n"
    ws["A4"].font = header_font
    ws["B4"] = "Extraction from Value Entries"
    ws["B4"].font = header_font
    ws.merge_cells(start_row=4, start_column=2, end_row=4, end_column=3)
    ws["A4"].alignment = center
    ws["B4"].alignment = center

    ws["B5"] = "Item No."
    ws["C5"] = "Description"
    ws["B5"].font = header_font
    ws["C5"].font = header_font
    ws["B5"].alignment = center
    ws["C5"].alignment = center

    start_row = 6
    for idx, (_, row) in enumerate(desc_df.iterrows(), start=0):
        excel_row = start_row + idx
        ws.cell(row=excel_row, column=1, value=row["S/n"])
        ws.cell(row=excel_row, column=2, value=row["Item No"])
        ws.cell(row=excel_row, column=3, value=row["Description"])

    max_row = start_row + len(desc_df) - 1 if not desc_df.empty else 6
    apply_border(ws, 4, max_row, 1, 3)
    autofit_columns(ws)


def build_qa_sheet(ws, metrics: pd.DataFrame, missing_items: pd.DataFrame) -> None:
    ws.delete_rows(1, ws.max_row)
    write_dataframe(ws, metrics, start_row=1)
    start_missing = len(metrics) + 3
    if not missing_items.empty:
        ws.cell(row=start_missing - 1, column=1, value="Items with purchases but missing year-end qty")
        write_dataframe(ws, missing_items, start_row=start_missing)
    autofit_columns(ws)


def build_pivot_sheet(ws, pivot_data: Dict[str, pd.DataFrame]) -> None:
    ws.delete_rows(1, ws.max_row)
    header_font = Font(bold=True)
    current_row = 1
    for title, df in pivot_data.items():
        ws.cell(row=current_row, column=1, value=title).font = header_font
        write_dataframe(ws, df, start_row=current_row + 1)
        current_row += len(df) + 3
    autofit_columns(ws)


# ---------------------------------------------------------------------------
# win32com pivot (best-effort; falls back silently)
# ---------------------------------------------------------------------------
def try_add_win32com_pivot(long_start_row: int, long_rows: int) -> None:
    try:
        import win32com.client as win32
    except ImportError:
        print("win32com not available; using pandas pivot output.")
        return

    xl = win32.Dispatch("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False

    wb = xl.Workbooks.Open(str(OUTPUT_FILE))
    try:
        ws_data = wb.Worksheets("Data_Layer")
        ws_pivot = wb.Worksheets("Pivot")
    except Exception:
        wb.Close(SaveChanges=False)
        xl.Quit()
        print("Pivot sheet or Data_Layer not found for win32com; skipping native pivot.")
        return

    last_col = ws_data.Cells(long_start_row, ws_data.Columns.Count).End(-4159).Column  # xlToLeft
    last_row = long_start_row + long_rows
    source_range = ws_data.Range(
        ws_data.Cells(long_start_row, 1),
        ws_data.Cells(last_row, last_col),
    )
    pivot_cache = wb.PivotCaches().Create(SourceType=1, SourceData=source_range)

    ws_pivot.Cells.Clear()
    pt = pivot_cache.CreatePivotTable(
        TableDestination=ws_pivot.Cells(3, 1),
        TableName="Pivot_Purchase_Profile",
    )
    try:
        pf_item = pt.PivotFields("Item No")
        pf_item.Orientation = 1  # xlRowField
        pf_item.Position = 1

        pf_fy = pt.PivotFields("Financial Year")
        pf_fy.Orientation = 2  # xlColumnField
        pf_fy.Position = 1

        pf_qty = pt.PivotFields("Purchase Quantity")
        pf_qty.Orientation = 4  # xlDataField
        pf_qty.Function = -4157  # xlSum
        pf_qty.Name = "Sum of Purchase Qty"

        pf_cnt = pt.PivotFields("No. of purchases")
        pf_cnt.Orientation = 4
        pf_cnt.Function = -4157  # xlSum
        pf_cnt.Name = "Sum of No. of purchases"

        chart_obj = ws_pivot.Shapes.AddChart2()
        chart = chart_obj.Chart
        chart.SetSourceData(pt.TableRange2)
        chart.ChartType = 51  # xlColumnClustered
        chart.HasTitle = True
        chart.ChartTitle.Text = "Pivot Chart - Purchases by Item/FY"
        chart_obj.Left = 350
        chart_obj.Top = 20
        chart_obj.Width = 500
        chart_obj.Height = 320
    except Exception as exc:  # noqa: BLE001
        print(f"win32com pivot creation failed: {exc}")
    wb.Save()
    wb.Close(SaveChanges=True)
    xl.Quit()


# ---------------------------------------------------------------------------
# Main flow
# ---------------------------------------------------------------------------
def main() -> None:
    if not INPUT_FILE.exists():
        raise FileNotFoundError(f"Input workbook not found: {INPUT_FILE}")

    ensure_parent(OUTPUT_FILE)
    if OUTPUT_FILE.exists():
        os.remove(OUTPUT_FILE)

    master_items = load_master_items()
    purchase_receipts = load_purchase_receipts()
    purchase_agg = aggregate_purchases(purchase_receipts)
    year_end = load_year_end_quantities()
    long_df = build_long_profile(master_items, purchase_agg, year_end)
    summary_df = build_summary_wide(long_df, master_items)
    top_qty, top_cnt = build_topn(long_df)
    pivot_data = build_pivot_fallback(long_df)
    qa_metrics, qa_missing = build_qa_checks(master_items, long_df, year_end)
    desc_df, item_desc_map = build_description_dict(purchase_receipts, master_items)

    # Write base workbook with pandas (for data-heavy sheets)
    long_display_df = long_df.drop(columns=["join_key"])
    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        pd.DataFrame(CONTENT_SHEETS, columns=["ID", "Sheet Name", "Topic/Theme", "Description"]).to_excel(
            writer, sheet_name="Content Page", index=False
        )
        raw_startrow = 0
        purchase_receipts.to_excel(writer, sheet_name="Data_Layer", index=False, startrow=raw_startrow)
        long_startrow = len(purchase_receipts) + 2
        long_display_df.to_excel(writer, sheet_name="Data_Layer", index=False, startrow=long_startrow)

        pd.DataFrame().to_excel(writer, sheet_name="Overall_Purchase_Profile", index=False)
        pd.DataFrame().to_excel(writer, sheet_name="Charts", index=False)
        pd.DataFrame().to_excel(writer, sheet_name="description", index=False)
        # Pivot fallback
        start_row = 0
        for title, df in pivot_data.items():
            df.to_excel(writer, sheet_name="Pivot", index=False, startrow=start_row)
            start_row += len(df) + 3
        # QA
        qa_metrics.to_excel(writer, sheet_name="QA_Log", index=False, startrow=0)
        qa_missing.to_excel(writer, sheet_name="QA_Log", index=False, startrow=len(qa_metrics) + 2)

    # Format with openpyxl
    wb = load_workbook(OUTPUT_FILE)
    build_content_sheet(wb["Content Page"])
    format_data_layer(
        wb["Data_Layer"],
        raw_rows=len(purchase_receipts),
        raw_cols=purchase_receipts.shape[1],
        long_start=long_startrow,
        long_rows=len(long_display_df),
        long_cols=long_display_df.shape[1],
    )
    build_summary_sheet(wb["Overall_Purchase_Profile"], summary_df)
    build_charts_sheet(wb["Charts"], top_qty, top_cnt, item_desc_map)
    build_pivot_sheet(wb["Pivot"], pivot_data)
    build_description_sheet(wb["description"], desc_df)
    build_qa_sheet(wb["QA_Log"], qa_metrics, qa_missing)
    wb.save(OUTPUT_FILE)

    # Best-effort native pivot (does not affect data layer if unavailable)
    try_add_win32com_pivot(long_startrow + 1, len(long_df))

    print(f"Output written to: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
