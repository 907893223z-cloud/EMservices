import math
import re
import datetime as dt
from pathlib import Path
from typing import Any, Dict, List, Tuple

import pandas as pd
from win32com.client import Dispatch


# --------------------
# Paths / constants
# --------------------
RAW_FOLDER = Path(r"C:\Users\RichardZuoYueming\Desktop\122625 dates\raw_data")
RAW_FILE_PRIORITY = ["data.xlsx", "Ops_SOP_Merged_new_Krithiga.xlsx"]
OUTPUT_FILE = Path(r"C:\Users\RichardZuoYueming\Desktop\122625 dates\aging anlysis_V2.xlsx")

DATA_SHEET = "Data"
LONG_SHEET = "Data_PackageLong"
CONTENT_SHEET = "Content Page"

# Excel constants
XL_DATABASE = 1
XL_ROW_FIELD = 1
XL_COLUMN_FIELD = 2
XL_PAGE_FIELD = 3
XL_DATA_FIELD = 4
XL_COUNT = -4112
XL_AVERAGE = -4106

# Chart types
XL_BAR_STACKED_100 = 59
XL_BAR_CLUSTERED = 57
XL_COLUMN_CLUSTERED = 51

PACKAGE_ORDER = ["A", "B", "C", "D", "E", "Piecemeal", "OCS"]
PACKAGE_ORDER_MAP = {p: i + 1 for i, p in enumerate(PACKAGE_ORDER)}

BUCKET_ORDER = [
    "Ahead of schedule",
    "0–30 days",
    "30–60 days",
    "60–90 days",
    "Over 90 days",
]

DATE_MIN = dt.date(2023, 1, 1)
DATE_MAX = dt.date(2026, 12, 31)


# --------------------
# Helpers
# --------------------
def pick_raw_file() -> Path:
    for fname in RAW_FILE_PRIORITY:
        candidate = RAW_FOLDER / fname
        if candidate.exists():
            return candidate
    raise FileNotFoundError(f"No raw file found in {RAW_FOLDER}")


def trim_text(val: Any) -> str:
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return ""
    if isinstance(val, (int, float)):
        return str(val)
    return str(val).replace("\u00a0", " ").strip()


def is_time_only_text(text: str) -> bool:
    return bool(re.fullmatch(r"\d{1,2}:\d{2}(:\d{2})?", text))


def clean_date(value: Any, is_c_field: bool = False) -> Tuple[Any, int, int, str]:
    """
    Returns clean_date_or_blank, missing_flag, abn_flag, reason
    """
    raw_text = trim_text(value)

    if raw_text == "":
        return "", 1, 0, ""

    # Numeric Excel date/time
    if isinstance(value, (int, float)) and not (isinstance(value, float) and math.isnan(value)):
        num = float(value)
        if num < 1:
            return "", 1, 1, "time-only"
        base = dt.date(1899, 12, 30)
        candidate = base + dt.timedelta(days=int(math.floor(num)))
        if candidate < DATE_MIN or candidate > DATE_MAX:
            return "", 1, 1, "out-of-range"
        return candidate, 0, 0, ""

    # Text checks
    upper = raw_text.upper()
    if is_c_field and upper in {"NO", "NO DATE", "SIGNED HANDOVER WITH OUT DATE", "SIGNED HO FORM WITHOUT DATE"}:
        return "", 1, 1, "non-date text"
    if raw_text == "00:00:00" or is_time_only_text(raw_text):
        return "", 1, 1, "time-only text"

    parsed = pd.to_datetime(raw_text, dayfirst=True, errors="coerce")
    if pd.isna(parsed):
        return "", 1, 1, "non-date text"
    candidate = parsed.date()
    if candidate < DATE_MIN or candidate > DATE_MAX:
        return "", 1, 1, "out-of-range"
    return candidate, 0, 0, ""


def split_package(raw_val: Any) -> Tuple[str, str, int]:
    text = trim_text(raw_val).replace(".", "")
    if text == "":
        return "", "", 0
    v = text.upper().replace("\n", " ").replace("  ", " ")
    if "+" in v:
        left, right = v.split("+", 1)
        left_letter = left[0] if left and left[0] in "ABCDE" else ""
        right_pkg = ""
        if "OCS" in right:
            right_pkg = "OCS"
        elif "PIECEMEAL" in right or "P E" in right or "PE" in right or "P.E" in right:
            right_pkg = "Piecemeal"
        return ("D" if left_letter == "D" else left_letter), right_pkg, 1
    if "OCS" in v:
        return "OCS", "", 0
    if "PIECEMEAL" in v or "P E" in v or "PE" in v or "P.E" in v:
        return "Piecemeal", "", 0
    first_char = v[0] if v else ""
    if first_char in "ABCDE":
        return ("D" if first_char == "D" else first_char), "", 0
    return "", "", 0


def compute_ageing(d1: Any, d2: Any) -> Any:
    if d1 == "" or d2 == "":
        return None
    return (d2 - d1).days


def bucketize(days: Any) -> str:
    if days is None or days == "" or (isinstance(days, float) and math.isnan(days)):
        return ""
    if days < 0:
        return "Ahead of schedule"
    if days <= 30:
        return "0–30 days"
    if days <= 60:
        return "30–60 days"
    if days <= 90:
        return "60–90 days"
    return "Over 90 days"


def col_letter(n: int) -> str:
    letters = ""
    while n:
        n, rem = divmod(n - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


# --------------------
# Data preparation
# --------------------
def prepare_data() -> Tuple[pd.DataFrame, pd.DataFrame]:
    raw_file = pick_raw_file()
    xl = pd.ExcelFile(raw_file)
    df_raw = xl.parse(xl.sheet_names[0])

    # Normalize column names to locate variants with newlines/quotes/spaces
    def norm_col(name: str) -> str:
        return re.sub(r"[^A-Z0-9]", "", str(name).upper())

    norm_map = {norm_col(c): c for c in df_raw.columns}

    def get_col_value(row, aliases: List[str]):
        for alias in aliases:
            key = norm_col(alias)
            if key in norm_map:
                return row.get(norm_map[key], "")
        return ""

    def zone_norm(z):
        zt = trim_text(z).upper()
        if "4" in zt:
            return "Z4"
        if "2" in zt:
            return "Z2"
        return zt

    records: List[Dict[str, Any]] = []

    for _, row in df_raw.iterrows():
        zone = zone_norm(row.get("Zone_summary", ""))
        pkg_combined = row.get("Package_combined", "")
        work_order = row.get("Work_order_key", "")
        sop_package = row.get("SOP::PACKAGE", "")

        date_sources = {
            "A": get_col_value(row, ["SOP::Approval Date"]),
            "B": get_col_value(row, ["SOP::Commencement  Date", "SOP::Commencement Date"]),
            "C": get_col_value(row, ["temp:: signed HO Date", "temp::signed HO Date"]),
            "D": get_col_value(
                row,
                [
                    "SOP::Work Completion Document Submission Date (Final) to HDB",
                    "SOP::Work Completion Document Submission Date (Final) to HDB ",
                    "SOP::Work Completion Document Submission Date (Final) to HDB\n",
                ],
            ),
            "E": get_col_value(
                row,
                [
                    "SOP::Work Completion Date",
                    "SOP::Work Completion Date ",
                ],
            ),
            "F": get_col_value(row, ["Date extract from Remittance advice"]),
        }

        clean_results: Dict[str, Any] = {}
        abn_reasons = []
        for key, val in date_sources.items():
            clean, miss, abn, reason = clean_date(val, is_c_field=(key == "C"))
            clean_results[f"{key}_raw"] = val
            clean_results[f"{key}_clean"] = clean
            clean_results[f"Missing_{key}"] = miss
            clean_results[f"Abn_{key}"] = abn
            if abn and reason:
                abn_reasons.append(f"{key}:{reason}")

        part1, part2, long_flag = split_package(sop_package)

        record: Dict[str, Any] = {
            "Zone": zone,
            "Package_combined": pkg_combined,
            "Work_order_key": work_order,
            "SOP_PACKAGE_raw": sop_package,
            "Package_part1_clean": part1,
            "Package_part2_clean": part2,
            "Package_long_flag": long_flag,
            "WO Issued date A": date_sources["A"],
            "Sart Date B": date_sources["B"],
            "Actual Signed Handover Date C": date_sources["C"],
            "Actual Completion D": date_sources["D"],
            "Expected Completion E": date_sources["E"],
            "Payment F": date_sources["F"],
            **clean_results,
        }
        record["Abn_Reason"] = "; ".join(abn_reasons)
        records.append(record)

    df_data = pd.DataFrame(records)

    def col_clean(letter: str):
        return df_data[f"{letter}_clean"]

    df_data["ageing of WO issued till completion = D - A"] = [
        compute_ageing(a, d) for a, d in zip(col_clean("A"), col_clean("D"))
    ]
    df_data["ageing of WO issued till handover = C - A"] = [
        compute_ageing(a, c) for a, c in zip(col_clean("A"), col_clean("C"))
    ]
    df_data["Actual Completion time from WO issued against expected completion time in WO = E - D"] = [
        compute_ageing(d, e) for d, e in zip(col_clean("D"), col_clean("E"))
    ]
    df_data["Handover time from Completion date of WO issued = C - D"] = [
        compute_ageing(d, c) for d, c in zip(col_clean("D"), col_clean("C"))
    ]
    df_data["WO handover date till payment received date from HDB = F - C"] = [
        compute_ageing(c, f) for c, f in zip(col_clean("C"), col_clean("F"))
    ]

    df_data["Bucket_a"] = [bucketize(x) for x in df_data["ageing of WO issued till completion = D - A"]]
    df_data["Bucket_b"] = [bucketize(x) for x in df_data["ageing of WO issued till handover = C - A"]]
    df_data["Bucket_d"] = [bucketize(x) for x in df_data["Handover time from Completion date of WO issued = C - D"]]
    df_data["Bucket_e"] = [bucketize(x) for x in df_data["WO handover date till payment received date from HDB = F - C"]]

    df_data["Package_Order_single"] = [PACKAGE_ORDER_MAP.get(trim_text(p)) for p in df_data["Package_combined"]]

    # Build long table
    long_rows: List[Dict[str, Any]] = []
    for _, r in df_data.iterrows():
        base = {
            "Work_order_key": r["Work_order_key"],
            "Zone": r["Zone"],
            "A_clean": r["A_clean"],
            "B_clean": r["B_clean"],
            "C_clean": r["C_clean"],
            "D_clean": r["D_clean"],
            "E_clean": r["E_clean"],
            "F_clean": r["F_clean"],
            "Missing_A": r["Missing_A"],
            "Missing_B": r["Missing_B"],
            "Missing_C": r["Missing_C"],
            "Missing_D": r["Missing_D"],
            "Missing_E": r["Missing_E"],
            "Missing_F": r["Missing_F"],
            "Abn_A": r["Abn_A"],
            "Abn_B": r["Abn_B"],
            "Abn_C": r["Abn_C"],
            "Abn_D": r["Abn_D"],
            "Abn_E": r["Abn_E"],
            "Abn_F": r["Abn_F"],
            "ageing of WO issued till completion = D - A": r["ageing of WO issued till completion = D - A"],
            "ageing of WO issued till handover = C - A": r["ageing of WO issued till handover = C - A"],
            "Actual Completion time from WO issued against expected completion time in WO = E - D": r[
                "Actual Completion time from WO issued against expected completion time in WO = E - D"
            ],
            "Handover time from Completion date of WO issued = C - D": r[
                "Handover time from Completion date of WO issued = C - D"
            ],
            "WO handover date till payment received date from HDB = F - C": r[
                "WO handover date till payment received date from HDB = F - C"
            ],
            "Bucket_a": r["Bucket_a"],
            "Bucket_b": r["Bucket_b"],
            "Bucket_d": r["Bucket_d"],
            "Bucket_e": r["Bucket_e"],
        }

        pkg1 = r["Package_part1_clean"]
        pkg2 = r["Package_part2_clean"]

        if pkg1:
            row1 = base.copy()
            row1["Package_single"] = pkg1
            row1["Package_Order_single"] = PACKAGE_ORDER_MAP.get(pkg1)
            long_rows.append(row1)
        if pkg2:
            row2 = base.copy()
            row2["Package_single"] = pkg2
            row2["Package_Order_single"] = PACKAGE_ORDER_MAP.get(pkg2)
            long_rows.append(row2)
        if not pkg1 and not pkg2:
            rowx = base.copy()
            rowx["Package_single"] = ""
            rowx["Package_Order_single"] = None
            long_rows.append(rowx)

    df_long = pd.DataFrame(long_rows)
    return df_data, df_long


# --------------------
# Excel build
# --------------------
def add_instruction_block(ws, top_row: int, lines: List[str]):
    for offset, line in enumerate(lines):
        cell = ws.Cells(top_row + offset, 1)
        cell.Value = line
        cell.Font.Name = "Arial"
        cell.Font.Size = 11
        if line.startswith("Working steps:"):
            cell.Font.Bold = True
            cell.Font.Underline = True


def set_package_order(pivot_field):
    for idx, name in enumerate(PACKAGE_ORDER, start=1):
        try:
            pivot_field.PivotItems(name).Position = idx
        except Exception:
            pass
    try:
        pivot_field.PivotItems("(blank)").Visible = False
    except Exception:
        pass


def set_bucket_order(pivot_field):
    for idx, name in enumerate(BUCKET_ORDER, start=1):
        try:
            pivot_field.PivotItems(name).Position = idx
        except Exception:
            pass
    try:
        pivot_field.PivotItems("(blank)").Visible = False
    except Exception:
        pass


def build_workbook(df_data: pd.DataFrame, df_long: pd.DataFrame):
    if OUTPUT_FILE.exists():
        try:
            OUTPUT_FILE.unlink()
        except PermissionError:
            raise RuntimeError(f"请先关闭已打开的 {OUTPUT_FILE} 再运行脚本。")

    # Write base workbook with pandas
    with pd.ExcelWriter(OUTPUT_FILE) as writer:
        df_data.to_excel(writer, sheet_name=DATA_SHEET, index=False)
        df_long.to_excel(writer, sheet_name=LONG_SHEET, index=False)
        pd.DataFrame().to_excel(writer, sheet_name=CONTENT_SHEET, index=False)

    excel = Dispatch("Excel.Application")
    excel.DisplayAlerts = False
    excel.Visible = False
    wb = excel.Workbooks.Open(str(OUTPUT_FILE))
    ws_content = wb.Worksheets(CONTENT_SHEET)
    ws_data = wb.Worksheets(DATA_SHEET)
    ws_long = wb.Worksheets(LONG_SHEET)

    data_headers = list(df_data.columns)
    long_headers = list(df_long.columns)
    data_rows = len(df_data) + 1
    data_cols = len(data_headers)
    long_rows = len(df_long) + 1
    long_cols = len(long_headers)

    # Convert to tables
    def add_table(ws, rows: int, cols: int, name: str):
        rng = ws.Range(f"A1:{col_letter(cols)}{rows}")
        lo = ws.ListObjects.Add(SourceType=1, Source=rng, LinkSource=None, XlListObjectHasHeaders=1)
        lo.Name = name
        lo.TableStyle = "TableStyleMedium2"
        return lo

    lo_data = add_table(ws_data, data_rows, data_cols, "tblData")
    lo_long = add_table(ws_long, long_rows, long_cols, "tblDataLong")

    # Content page with hyperlinks
    content_rows = [
        ("A-1", "Date completeness heatmap (Missing/Abn by date field)", "Chart0_DateCompleteness"),
        ("B-1", "Issue to Completion ageing (D-A)", "Chart_a_D_to_A"),
        ("B-2", "Issue to Handover ageing (C-A)", "Chart_b_C_to_A"),
        ("C-1", "Actual vs Expected deviation (E-D)", "Chart_c_E_minus_D"),
        ("D-1", "Completion to Handover gap (C-D)", "Chart_d_C_minus_D"),
        ("E-1", "Handover to Payment gap (F-C)", "Chart_e_F_minus_C"),
    ]
    ws_content.Cells(1, 1).Value = "编号"
    ws_content.Cells(1, 2).Value = "描述"
    ws_content.Cells(1, 3).Value = "工作表"
    for idx, (code, desc, sheet_name) in enumerate(content_rows, start=2):
        ws_content.Cells(idx, 1).Value = code
        ws_content.Cells(idx, 2).Value = desc
        ws_content.Cells(idx, 3).Formula = f'=HYPERLINK("#{sheet_name}!A1","{sheet_name}")'
    ws_content.Cells(len(content_rows) + 3, 1).Value = (
        "注：含“+”的 SOP::PACKAGE 会拆分计入字母包及 Piecemeal/OCS，两者都会在按Package汇总中出现，总数可能大于原始工单数。"
    )
    ws_content.Columns.AutoFit()

    # Helper to create pivot via Wizard to avoid path issues
    def create_pivot(table_name: str, dest_ws, dest_cell):
        return dest_ws.PivotTableWizard(
            SourceType=XL_DATABASE,
            SourceData=ws_long.Range(f"A1:{col_letter(long_cols)}{long_rows}"),
            TableDestination=dest_cell,
            TableName=table_name,
        )

    # ----- Chart 0: completeness -----
    ws0 = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
    ws0.Name = "Chart0_DateCompleteness"
    add_instruction_block(
        ws0,
        1,
        [
            "Working steps:",
            "1. 将A–F六个日期字段从指定源字段映射到Data层，并生成A_raw…F_raw与A_clean…F_clean。",
            "2. 对A_clean…F_clean执行清洗：去空格/不可见空格、剔除仅时间值（如00:00:00）、解析可识别日期、并做2023–2026范围检查（范围外视为异常且不纳入分析）。",
            "3. 生成Missing_A…Missing_F与Abn_A…Abn_F，用Pivot统计缺失率（及可选异常率），并用条件格式色阶展示热力矩阵；按Zone分Z2/Z4并排展示。",
            "4. 注意：SOP::PACKAGE存在少量复合值（如A+P.E., D1+OCS），需拆分并分别计入字母包与Piecemeal/OCS；所有按Package汇总均基于Data_PackageLong实现。",
            "Conclusion:",
            "该图反映各Zone与Package在关键日期字段A–F上的缺失与异常程度。缺失或异常比例高会削弱后续ageing分析的覆盖范围与可信度，应优先动员团队补齐日期证据并纠正异常日期来源。",
        ],
    )

    def add_missing_pivot(ws, top_row: int, left_col: int, zone_value: str):
        pt = create_pivot(f"pt_miss_{zone_value}", ws, ws.Cells(top_row, left_col))
        pf_zone = pt.PivotFields("Zone")
        pf_zone.Orientation = XL_PAGE_FIELD
        pf_zone.CurrentPage = zone_value

        pf_row = pt.PivotFields("Package_single")
        pf_row.Orientation = XL_ROW_FIELD
        set_package_order(pf_row)

        for miss_col in ["Missing_A", "Missing_B", "Missing_C", "Missing_D", "Missing_E", "Missing_F"]:
            pf_val = pt.PivotFields(miss_col)
            pf_val.Orientation = XL_DATA_FIELD
            pf_val.Function = XL_AVERAGE
            pf_val.NumberFormat = "0%"

        pf_count = pt.PivotFields("Work_order_key")
        pf_count.Orientation = XL_DATA_FIELD
        pf_count.Function = XL_COUNT
        try:
            pt.DataBodyRange.FormatConditions.AddColorScale(3)
        except Exception:
            pass
        return pt

    add_missing_pivot(ws0, top_row=10, left_col=1, zone_value="Z2")
    add_missing_pivot(ws0, top_row=10, left_col=10, zone_value="Z4")

    # common chart helper
    def add_bucket_chart(ws, top_row: int, left_col: int, zone_value: str, bucket_col: str, chart_left: int, chart_top: int, chart_name: str):
        pt = create_pivot(f"pt_{bucket_col}_{zone_value}", ws, ws.Cells(top_row, left_col))
        pf_zone = pt.PivotFields("Zone")
        pf_zone.Orientation = XL_PAGE_FIELD
        pf_zone.CurrentPage = zone_value

        pf_row = pt.PivotFields("Package_single")
        pf_row.Orientation = XL_ROW_FIELD
        set_package_order(pf_row)

        pf_col = pt.PivotFields(bucket_col)
        pf_col.Orientation = XL_COLUMN_FIELD
        set_bucket_order(pf_col)

        pf_count = pt.PivotFields("Work_order_key")
        pf_count.Orientation = XL_DATA_FIELD
        pf_count.Function = XL_COUNT

        chart_obj = ws.ChartObjects().Add(chart_left, chart_top, 380, 260)
        chart = chart_obj.Chart
        chart.SetSourceData(pt.TableRange1)
        chart.ChartType = XL_COLUMN_CLUSTERED
        chart.HasTitle = True
        chart.ChartTitle.Text = f"{chart_name} ({zone_value})"
        return pt, chart

    # ----- Chart (a) -----
    ws_a = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
    ws_a.Name = "Chart_a_D_to_A"
    add_instruction_block(
        ws_a,
        1,
        [
            "Working steps:",
            "1. 基于A_clean与D_clean计算“ageing of WO issued till completion = D - A”；任一为空则结果留空。",
            "2. 将D-A分箱为Bucket_a：<0、0–30、30–60、60–90、>90（文本固定）。",
            "3. 建立PivotTable：Row=Package_single（按Package_Order_single排序）；Column=Bucket_a；Values=Count of Work_order_key；按Zone分Z2/Z4并排展示。",
            "4. 插入100%堆叠条形图，并固定图例顺序与配色，确保跨图可比。",
            "Conclusion:",
            "该图反映不同Zone/Package从工单发出（A）到实际完成（D）的耗时结构。若“60–90 days/Over 90 days”占比高，说明存在持续延误风险，应优先作为审计抽样与原因追查重点。",
        ],
    )
    add_bucket_chart(ws_a, top_row=12, left_col=1, zone_value="Z2", bucket_col="Bucket_a", chart_left=320, chart_top=80, chart_name="D-A")
    add_bucket_chart(ws_a, top_row=12, left_col=9, zone_value="Z4", bucket_col="Bucket_a", chart_left=700, chart_top=80, chart_name="D-A")

    # ----- Chart (b) -----
    ws_b = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
    ws_b.Name = "Chart_b_C_to_A"
    add_instruction_block(
        ws_b,
        1,
        [
            "Working steps:",
            "1. 基于A_clean与C_clean计算“ageing of WO issued till handover = C - A”；任一为空则结果留空。",
            "2. 将C-A分箱为Bucket_b：<0、0–30、30–60、60–90、>90（文本固定）。",
            "3. 建立PivotTable：Row=Package_single（按Package_Order_single排序）；Column=Bucket_b；Values=Count of Work_order_key；按Zone分Z2/Z4并排展示。",
            "4. 插入100%堆叠条形图，并与(a)保持一致的分箱、图例顺序与配色，便于直接对比。",
            "Conclusion:",
            "该图反映不同Zone/Package从工单发出（A）到交付签收（C）的耗时结构。若(b)相对(a)明显更慢，通常表示完成后至交付环节可能存在流程卡点（签收、资料、复检或审批），值得进一步拆解并作为审计方向。",
        ],
    )
    add_bucket_chart(ws_b, top_row=12, left_col=1, zone_value="Z2", bucket_col="Bucket_b", chart_left=320, chart_top=80, chart_name="C-A")
    add_bucket_chart(ws_b, top_row=12, left_col=9, zone_value="Z4", bucket_col="Bucket_b", chart_left=700, chart_top=80, chart_name="C-A")

    # ----- Chart (c) -----
    ws_c = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
    ws_c.Name = "Chart_c_E_minus_D"
    add_instruction_block(
        ws_c,
        1,
        [
            "Working steps:",
            "1. 基于E_clean与D_clean计算“Actual Completion time from WO issued against expected completion time in WO = E - D”；任一为空则结果留空。",
            "2. 建立PivotTable：Row=Package_single（按Package_Order_single排序）；Values=Average(E-D)；按Zone分Z2/Z4并排展示。",
            "3. 插入条形图并突出0基准线：数值>0表示提前于预期完成，数值<0表示延后于预期完成。",
            "4. 可按平均值从最负到最正排序，以便快速识别超期风险Package。",
            "Conclusion:",
            "该图反映不同Zone/Package的按期完成能力（相对预期日期的偏差方向与幅度）。若某些Package平均值长期为负且绝对值较大，说明存在持续超期风险，应重点追查预期日期设定依据与导致延后的关键控制点。",
        ],
    )

    def add_average_chart(ws, top_row: int, left_col: int, zone_value: str, value_field: str, chart_left: int, chart_top: int):
        pt = create_pivot(f"pt_avg_{zone_value}", ws, ws.Cells(top_row, left_col))
        pf_zone = pt.PivotFields("Zone")
        pf_zone.Orientation = XL_PAGE_FIELD
        pf_zone.CurrentPage = zone_value

        pf_row = pt.PivotFields("Package_single")
        pf_row.Orientation = XL_ROW_FIELD
        set_package_order(pf_row)

        pf_val = pt.PivotFields(value_field)
        pf_val.Orientation = XL_DATA_FIELD
        pf_val.Function = XL_AVERAGE
        pf_val.NumberFormat = "0"

        chart_obj = ws.ChartObjects().Add(chart_left, chart_top, 380, 260)
        chart = chart_obj.Chart
        chart.SetSourceData(pt.TableRange1)
        chart.ChartType = XL_BAR_CLUSTERED
        chart.HasTitle = True
        chart.ChartTitle.Text = f"E-D avg ({zone_value})"
        try:
            chart.Axes(2).CrossesAt = 0
        except Exception:
            pass
        return pt, chart

    add_average_chart(
        ws_c,
        top_row=12,
        left_col=1,
        zone_value="Z2",
        value_field="Actual Completion time from WO issued against expected completion time in WO = E - D",
        chart_left=320,
        chart_top=80,
    )
    add_average_chart(
        ws_c,
        top_row=12,
        left_col=9,
        zone_value="Z4",
        value_field="Actual Completion time from WO issued against expected completion time in WO = E - D",
        chart_left=700,
        chart_top=80,
    )

    # ----- Chart (d) -----
    ws_d = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
    ws_d.Name = "Chart_d_C_minus_D"
    add_instruction_block(
        ws_d,
        1,
        [
            "Working steps:",
            "1. 基于C_clean与D_clean计算“Handover time from Completion date of WO issued = C - D”；任一为空则结果留空。",
            "2. 将C-D分箱为Bucket_d：<0、0–30、30–60、60–90、>90（文本固定）。",
            "3. 建立PivotTable：Row=Package_single（按Package_Order_single排序）；Column=Bucket_d；Values=Count of Work_order_key；按Zone分Z2/Z4并排展示。",
            "4. 插入100%堆叠条形图，并保持与(a)(b)一致的图例顺序与配色，便于对比不同节点耗时差异。",
            "Conclusion:",
            "该图反映工单完成（D）到交付签收（C）之间的等待时间结构。若长等待（60天以上）占比高，通常意味着交付环节存在流程滞后；若负值或极端值较多，提示日期逻辑/录入可能异常，建议作为审计抽样核对证据的切入点。",
        ],
    )
    add_bucket_chart(ws_d, top_row=12, left_col=1, zone_value="Z2", bucket_col="Bucket_d", chart_left=320, chart_top=80, chart_name="C-D")
    add_bucket_chart(ws_d, top_row=12, left_col=9, zone_value="Z4", bucket_col="Bucket_d", chart_left=700, chart_top=80, chart_name="C-D")

    # ----- Chart (e) -----
    ws_e = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
    ws_e.Name = "Chart_e_F_minus_C"
    add_instruction_block(
        ws_e,
        1,
        [
            "Working steps:",
            "1. 基于F_clean与C_clean计算“WO handover date till payment received date from HDB = F - C”；任一为空则结果留空。",
            "2. 仅纳入F_clean与C_clean均不为空的记录（Payment或Handover缺失则不计入），避免分母不一致导致误读。",
            "3. 将F-C分箱为Bucket_e：<0、0–30、30–60、60–90、>90（文本固定）。",
            "4. 建立PivotTable：Row=Package_single（按Package_Order_single排序）；Column=Bucket_e；Values=Count of Work_order_key；按Zone分Z2/Z4并排展示，并插入100%堆叠条形图。",
            "Conclusion:",
            "该图反映交付签收（C）到收到HDB付款（F）的回款速度结构。若某些Zone/Package在“Over 90 days”占比高，提示回款滞后风险或流程卡点（对账、文件提交、付款批次等）；同时若Payment缺失或异常比例高，应结合图表0优先补齐与纠正，否则结论覆盖面不足。",
        ],
    )
    add_bucket_chart(ws_e, top_row=12, left_col=1, zone_value="Z2", bucket_col="Bucket_e", chart_left=320, chart_top=80, chart_name="F-C")
    add_bucket_chart(ws_e, top_row=12, left_col=9, zone_value="Z4", bucket_col="Bucket_e", chart_left=700, chart_top=80, chart_name="F-C")

    wb.SaveAs(str(OUTPUT_FILE))
    wb.Close(SaveChanges=True)
    excel.Quit()


def main():
    df_data, df_long = prepare_data()
    build_workbook(df_data, df_long)
    print(f"Workbook created: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
