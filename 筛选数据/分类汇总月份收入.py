"""
按 Month (SP) + Zone(2/4) 汇总收入（供内部审计对账用）

数据来源（不修改原始文件，仅读取）：
    Excel: C:\\Users\\RichardZuoYueming\\Desktop\\Reconcile 16_Dec.xlsx
    Sheet: IA Supertable_Z2nZ4_251014
    表头从第 8 行开始（pandas header=7）

汇总口径：
    - 时间区段：Jul-23 到 Sep-25（含首尾），以 Month (SP) 为基准
    - Zone：仅保留 2 / 4（来自 Zone 字段）
    - 金额字段：Received Amount from HDB(before GST)（负数视为退款，按负值计算）

PACKAGE -> 新分类（优先级从高到低）：
    1) 包含 “+”         => FOT
    2) 包含 “MF”        => MF（输出行名显示为 MA）
    3) 包含 “Piecemeal” => Piecemeal（含 Piecemeal(Non Residential Unit) 等）
    4) 包含 “OCS”       => OCS
    5) 其余（A-E0+）    => FOT

输出格式说明：
    - 不做合并单元格；需要“合并”效果的地方，重复写入相同字段名：
        - 每个月份占两列（Zone 2 / Zone 4），月份名在两列都写同一个月（例如 Jul-23 / Jul-23）
        - BU 行同理（例如 CPM / CPM）
    - 新文件名：在原文件名后追加后缀 “——按月份汇总”

复用方式：
    直接运行本脚本即可；也可通过命令行参数覆盖输入/输出路径、sheet、月份范围等。
"""

from __future__ import annotations

import argparse
import re
from datetime import datetime
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Sequence, Tuple

import pandas as pd

# -----------------------------
# 默认配置（可通过命令行覆盖）
# -----------------------------
DEFAULT_INPUT_PATH = Path(r"C:\Users\RichardZuoYueming\Desktop\Reconcile 16_Dec.xlsx")
DEFAULT_SHEET_NAME = "IA Supertable_Z2nZ4_251014"

# 表头：第 8 行开始 => pandas header=7（0-based）
DEFAULT_HEADER_ROW_1BASED = 8

DEFAULT_MONTH_START = "Jul-23"
DEFAULT_MONTH_END = "Sep-25"

# 输出文件：在原文件名后追加该后缀（不修改原始文件）
OUTPUT_SUFFIX = "——按月份汇总"

# 输出表格第二行（BU）默认填充内容；如需改为 EMRE，可用 --bu-label
DEFAULT_BU_LABEL = "CPM"

# 仅汇总这两类 Zone
ZONES: Tuple[int, int] = (2, 4)

# 输出行顺序
PACKAGE_ROWS: Tuple[str, ...] = ("FOT", "Piecemeal", "OCS")

# Month (SP) 解析用：固定英文月份缩写，避免受系统 locale 影响
_MONTH_ABBR_TO_NUM = {
    "jan": 1,
    "feb": 2,
    "mar": 3,
    "apr": 4,
    "may": 5,
    "jun": 6,
    "jul": 7,
    "aug": 8,
    "sep": 9,
    "oct": 10,
    "nov": 11,
    "dec": 12,
}
_NUM_TO_MONTH_ABBR = {v: k.title() for k, v in _MONTH_ABBR_TO_NUM.items()}

_ZONE_RE = re.compile(r"\b(2|4)\b")
_MONTH_RE = re.compile(r"^\s*([A-Za-z]{3})\s*[-/ ]\s*(\d{2,4})\s*$")


def _normalize_header(value: object) -> str:
    """
    规范化表头：去除换行、收缩多空格，便于匹配列名。
    注意：仅用于脚本内部识别列，不会写回原始数据。
    """
    text = "" if pd.isna(value) else str(value)
    text = text.replace("\n", " ").replace("\r", " ")
    return " ".join(text.split()).strip()


def _pick_column(columns: Sequence[object], *, exact: Iterable[str] = (), contains_all: Iterable[str] = ()) -> str:
    """
    在 columns 中挑选目标列：
    - 先按 exact（规范化后不区分大小写）精确匹配
    - 再按 contains_all（规范化后不区分大小写）包含匹配（所有 token 都要包含）
    """
    normalized_map: Dict[str, str] = {}
    for col in columns:
        normalized_map[_normalize_header(col).lower()] = str(col)

    for name in exact:
        key = _normalize_header(name).lower()
        if key in normalized_map:
            return normalized_map[key]

    if contains_all:
        needles = [n.lower() for n in contains_all]
        for col in columns:
            hay = _normalize_header(col).lower()
            if all(n in hay for n in needles):
                return str(col)

    raise KeyError(f"Cannot find column. exact={list(exact)}, contains_all={list(contains_all)}")


def _parse_zone(value: object) -> Optional[int]:
    """解析 Zone，仅接受 2/4；无法解析返回 None。"""
    if pd.isna(value):
        return None

    # numeric-like
    if isinstance(value, (int, float)) and not pd.isna(value):
        try:
            zone = int(value)
        except Exception:
            zone = None
        return zone if zone in ZONES else None

    text = str(value).strip()
    m = _ZONE_RE.search(text)
    if not m:
        return None
    zone = int(m.group(1))
    return zone if zone in ZONES else None


def _parse_month_sp(value: object) -> Optional[pd.Timestamp]:
    """
    解析 Month (SP)，返回当月月初 Timestamp（YYYY-MM-01）。
    支持典型格式：Jul-23 / Jul 23 / Jul-2023 / datetime。
    """
    if pd.isna(value):
        return None

    if isinstance(value, (pd.Timestamp, datetime)):
        ts = pd.Timestamp(value)
        return pd.Timestamp(year=ts.year, month=ts.month, day=1)

    text = str(value).strip()
    if not text:
        return None

    m = _MONTH_RE.match(text)
    if m:
        mon_abbr, year_raw = m.groups()
        mon = _MONTH_ABBR_TO_NUM.get(mon_abbr.lower())
        if not mon:
            return None
        year = int(year_raw)
        if year < 100:
            year += 2000
        return pd.Timestamp(year=year, month=mon, day=1)

    ts = pd.to_datetime(text, errors="coerce", dayfirst=True)
    if pd.isna(ts):
        return None
    ts = pd.Timestamp(ts)
    return pd.Timestamp(year=ts.year, month=ts.month, day=1)


def _format_month_label(month_start: pd.Timestamp) -> str:
    """将 YYYY-MM-01 格式化为 Jul-23（固定英文月份缩写）。"""
    abbr = _NUM_TO_MONTH_ABBR.get(int(month_start.month))
    if not abbr:
        raise ValueError(f"Invalid month: {month_start}")
    yy = str(int(month_start.year))[-2:]
    return f"{abbr}-{yy}"


def _parse_amount(value: object) -> Optional[float]:
    """
    解析金额：支持数字、带逗号、括号负数等形式。
    返回 float；无法解析返回 None（后续会按 0 处理，同时计入 warning）。
    """
    if pd.isna(value):
        return None

    if isinstance(value, (int, float)) and not pd.isna(value):
        return float(value)

    text = str(value).strip()
    if not text:
        return None

    negative = False
    if text.startswith("(") and text.endswith(")"):
        negative = True
        text = text[1:-1].strip()

    text = text.replace(",", "")

    # 仅保留数字/小数点/负号
    cleaned = re.sub(r"[^0-9.\-]", "", text)
    if cleaned in {"", "-", ".", "-."}:
        return None

    try:
        amount = float(cleaned)
    except Exception:
        return None

    if negative:
        amount = -abs(amount)
    return amount


def _classify_package(package_value: object) -> str:
    """
    PACKAGE 分类规则（严格按优先级）：
        +  => FOT
        MF => MF
        Piecemeal => Piecemeal
        OCS => OCS
        else => FOT
    """
    if pd.isna(package_value):
        return "FOT"

    text = str(package_value).strip()
    upper = text.upper()

    if "+" in text:
        return "FOT"
    if "MF" in upper:
        return "MF"
    if "PIECEMEAL" in upper:
        return "Piecemeal"
    if "OCS" in upper:
        return "OCS"
    return "FOT"


def _month_range(start_label: str, end_label: str) -> List[pd.Timestamp]:
    """生成 [start, end] 的月初 Timestamp 列表。"""
    start = _parse_month_sp(start_label)
    end = _parse_month_sp(end_label)
    if start is None or end is None:
        raise ValueError(f"Invalid month range: start={start_label}, end={end_label}")
    if start > end:
        raise ValueError(f"Month range start > end: {start_label} > {end_label}")
    months = pd.date_range(start=start, end=end, freq="MS")
    return [pd.Timestamp(x) for x in months]


def build_monthly_summary_table(
    *,
    input_path: Path,
    sheet_name: str,
    header_row_1based: int,
    month_start: str,
    month_end: str,
    bu_label: str,
) -> Tuple[pd.DataFrame, Dict[str, int]]:
    """
    读取原始数据并生成“已排版”的输出表（含三行表头，不合并单元格）。
    返回：
        - output_df: 可直接 to_excel(header=False, index=False) 的表格
        - stats: 一些行数/异常统计，便于自检
    """
    df_raw = pd.read_excel(
        input_path,
        sheet_name=sheet_name,
        header=header_row_1based - 1,
        dtype=object,
    )

    col_zone = _pick_column(df_raw.columns, exact=["Zone"])
    col_package = _pick_column(df_raw.columns, exact=["PACKAGE", "Package"])
    col_month = _pick_column(df_raw.columns, exact=["Month (SP)"], contains_all=["month", "sp"])
    col_amount = _pick_column(
        df_raw.columns,
        exact=["Received Amount from HDB(before GST)"],
        contains_all=["received", "amount", "hdb", "before", "gst"],
    )

    work = df_raw[[col_zone, col_package, col_month, col_amount]].copy()
    work = work.rename(columns={col_zone: "zone_raw", col_package: "package_raw", col_month: "month_raw", col_amount: "amount_raw"})

    work["zone"] = work["zone_raw"].map(_parse_zone)
    work["month"] = work["month_raw"].map(_parse_month_sp)
    work["amount"] = work["amount_raw"].map(_parse_amount)
    work["category"] = work["package_raw"].map(_classify_package)

    stats: Dict[str, int] = {"rows_loaded": int(len(work))}

    # 统计解析失败（非空但无法解析）
    stats["zone_parse_failed"] = int(work["zone_raw"].notna().sum() - work["zone"].notna().sum())
    stats["month_parse_failed"] = int(work["month_raw"].notna().sum() - work["month"].notna().sum())
    stats["amount_parse_failed"] = int(work["amount_raw"].notna().sum() - work["amount"].notna().sum())

    # 仅保留 zone=2/4 且 month 落入区间的数据；金额无法解析的按 0 处理
    months = _month_range(month_start, month_end)
    month_set = set(months)

    work_filtered = work[
        work["zone"].isin(ZONES)
        & work["month"].isin(month_set)
    ].copy()
    stats["rows_after_filter"] = int(len(work_filtered))

    work_filtered["amount"] = work_filtered["amount"].fillna(0.0)

    # 汇总：category × (month, zone)
    ordered_cols = pd.MultiIndex.from_product([months, list(ZONES)], names=["month", "zone"])
    base = (
        work_filtered.pivot_table(
            index="category",
            columns=["month", "zone"],
            values="amount",
            aggfunc="sum",
            fill_value=0.0,
        )
        .reindex(columns=ordered_cols, fill_value=0.0)
        .reindex(index=["FOT", "Piecemeal", "OCS", "MF"], fill_value=0.0)
    )

    # 计算 subtotal / total
    subtotal = base.loc["FOT"] + base.loc["Piecemeal"] + base.loc["OCS"]
    total = subtotal + base.loc["MF"]

    # 输出表头（不合并：月份/BU 都重复写两次）
    month_labels = [_format_month_label(m) for m in months]
    header_row_1 = ["Scope of Services"] + [lab for lab in month_labels for _ in ZONES]
    header_row_2 = ["BU- CPM/EMRE"] + [bu_label for _ in month_labels for _ in ZONES]
    header_row_3 = ["Zone"] + [z for _ in month_labels for z in ZONES]

    # 输出行：按用户要求显示 MA（对应 MF）
    def _row_values(series: pd.Series) -> List[float]:
        return [float(x) for x in series.reindex(ordered_cols).astype(float).round(2).to_list()]

    rows: List[List[object]] = []
    rows.append(header_row_1)
    rows.append(header_row_2)
    rows.append(header_row_3)
    rows.append(["Packages"] + [""] * (len(month_labels) * len(ZONES)))

    rows.append(["FOT"] + _row_values(base.loc["FOT"]))
    rows.append(["Piecemeal"] + _row_values(base.loc["Piecemeal"]))
    rows.append(["OCS"] + _row_values(base.loc["OCS"]))
    rows.append(["Subtotal FOT + Piecemeal+OCS"] + _row_values(subtotal))
    rows.append(["MA"] + _row_values(base.loc["MF"]))
    rows.append(["Total"] + _row_values(total))

    output_df = pd.DataFrame(rows)
    return output_df, stats


def write_summary_excel(*, output_df: pd.DataFrame, output_path: Path, sheet_name: str) -> None:
    """写出 Excel（不合并单元格；金额列统一为 0.00 格式）。"""
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        output_df.to_excel(writer, sheet_name=sheet_name, index=False, header=False)

        ws = writer.sheets[sheet_name]
        ws.freeze_panes = "B4"  # 冻结前三行表头 + 第一列行名

        # 列宽：第一列更宽一些，数字列适中
        ws.column_dimensions["A"].width = 34
        for col_idx in range(2, ws.max_column + 1):
            col_letter = ws.cell(row=1, column=col_idx).column_letter
            ws.column_dimensions[col_letter].width = 14

        # 数字格式：从第 5 行开始（FOT 行），第 2 列开始为金额
        first_amount_row = 5
        for r in range(first_amount_row, ws.max_row + 1):
            for c in range(2, ws.max_column + 1):
                cell = ws.cell(row=r, column=c)
                if isinstance(cell.value, (int, float)) and cell.value is not None:
                    cell.number_format = "#,##0.00"


def _build_arg_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="按 Month(SP)+Zone 汇总 PACKAGE 四分类金额，并输出新 Excel（不修改原文件）。")
    p.add_argument("--input", type=Path, default=DEFAULT_INPUT_PATH, help="输入 Excel 路径")
    p.add_argument("--sheet", type=str, default=DEFAULT_SHEET_NAME, help="sheet 名称")
    p.add_argument("--header-row", type=int, default=DEFAULT_HEADER_ROW_1BASED, help="表头起始行（1-based），默认 8")
    p.add_argument("--month-start", type=str, default=DEFAULT_MONTH_START, help="起始月份（例如 Jul-23）")
    p.add_argument("--month-end", type=str, default=DEFAULT_MONTH_END, help="结束月份（例如 Sep-25）")
    p.add_argument("--bu-label", type=str, default=DEFAULT_BU_LABEL, help="第二行 BU 内容（默认 CPM）")
    p.add_argument("--output", type=Path, default=None, help="输出 Excel 路径（默认：输入文件名+后缀）")
    p.add_argument("--output-sheet", type=str, default="按月份汇总", help="输出 sheet 名称")
    return p


def main() -> None:
    args = _build_arg_parser().parse_args()

    input_path: Path = args.input
    output_path: Path = args.output or input_path.with_name(f"{input_path.stem}{OUTPUT_SUFFIX}{input_path.suffix}")

    output_df, stats = build_monthly_summary_table(
        input_path=input_path,
        sheet_name=args.sheet,
        header_row_1based=int(args.header_row),
        month_start=args.month_start,
        month_end=args.month_end,
        bu_label=args.bu_label,
    )

    write_summary_excel(output_df=output_df, output_path=output_path, sheet_name=args.output_sheet)

    # 控制台尽量输出 ASCII，避免 Windows 终端编码差异导致异常
    msg = f"Wrote summary to: {output_path}"
    try:
        print(msg)
    except UnicodeEncodeError:
        # 退化为输出 UTF-8 bytes 表示（ASCII 安全）
        print(msg.encode("utf-8", "backslashreplace"))

    print("Stats:", stats)


if __name__ == "__main__":
    main()
