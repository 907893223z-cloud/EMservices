"""
BCI重算.xlsx 清洗与对账汇总（含明细）

核心要求（按用户最新口径）
-------------------------
1) MF规则：用 MF 表的 Zone(2/4) + Month (SP) 做匹配口径；MF金额固定 33825。
   BCI 中 Type of Service == MANAGEMENT_FEE_SERVICE 的行，与 MF 表按 Zone+月份匹配。
2) SOP口径：SOP_all = SOP_pure + MF（MF 视作 SOP 的一部分参与 BCI vs SOP）。
3) 去重：不丢数据。对匹配主键做“重复标记” _#2/_#3…，保留所有行。
4) 生成 4 张汇总表（Z2/Z4 × Ops/SOP），再追加 4 张明细表：
   - BCI vs Ops：BCI only 明细、Ops only 明细
   - BCI vs SOP：BCI only 明细、SOP only 明细（含 MF）
5) 月份口径：优先从编号 YYMM 取，失败用日期列，再 ffill；最终 clamp 到 2023-02 ~ 2025-11。
6) Ops-only 金额填“无法取得”；MF 金额固定 33825（可能在 BCI 里显示 33825.00）。

用法
-----
python BCI清洗.py
（默认读取桌面 BCI重算.xlsx，输出同目录加后缀 _已清洗出表格数据.xlsx）
"""

from __future__ import annotations

import argparse
import re
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Dict, Iterable, Optional, Sequence

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows

# -----------------------------
# 常量
# -----------------------------

MANAGEMENT_FEE_SERVICE = "Provision of Maintenance and Management Services to Vacant Unsold Flats"

MONTH_START = pd.Timestamp(year=2023, month=2, day=1)
MONTH_END = pd.Timestamp(year=2025, month=11, day=1)
MONTHS = pd.date_range(start=MONTH_START, end=MONTH_END, freq="MS")

ZONES = ("Z2", "Z4")
OUTPUT_SUFFIX = "_已清洗出表格数据"
MF_FIXED_AMOUNT = 33825.0

_YYMM_RE = re.compile(r"^\d{4}$")
_MONTH_RE = re.compile(r"^\s*([A-Za-z]+)\s*[-/ ]\s*(\d{2,4})\s*$")
_MONTH_MAP: Dict[str, int] = {
    "jan": 1,
    "january": 1,
    "feb": 2,
    "february": 2,
    "mar": 3,
    "march": 3,
    "apr": 4,
    "april": 4,
    "may": 5,
    "jun": 6,
    "june": 6,
    "jul": 7,
    "july": 7,
    "aug": 8,
    "august": 8,
    "sep": 9,
    "sept": 9,
    "september": 9,
    "oct": 10,
    "october": 10,
    "nov": 11,
    "november": 11,
    "dec": 12,
    "december": 12,
}


# -----------------------------
# 通用工具
# -----------------------------

def _normalize_header(value: object) -> str:
    text = "" if pd.isna(value) else str(value)
    text = text.replace("\n", " ").replace("\r", " ")
    return " ".join(text.split()).strip()


def _pick_column(columns: Sequence[object], *, exact: Iterable[str] = (), contains_all: Iterable[str] = ()) -> str:
    normalized_map: Dict[str, str] = {_normalize_header(col).lower(): str(col) for col in columns}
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
    raise KeyError(f"Cannot find column: exact={list(exact)}, contains_all={list(contains_all)}")


def _norm_text(value: object) -> str:
    if pd.isna(value):
        return ""
    return " ".join(str(value).replace("\n", " ").split()).strip()


def _strip_dup_suffix(text: str) -> str:
    """去掉末尾的 _#数字 后缀，仅用于 Ops 去重口径。"""
    if not text:
        return ""
    m = re.match(r"^(.*?)(?:_#\d+)$", text)
    return m.group(1) if m else text


def _parse_amount(value: object) -> float:
    if pd.isna(value):
        return 0.0
    if isinstance(value, (int, float)) and not pd.isna(value):
        return float(value)
    text = _norm_text(value)
    if not text:
        return 0.0
    negative = False
    if text.startswith("(") and text.endswith(")"):
        negative = True
        text = text[1:-1].strip()
    text = text.replace(",", "")
    cleaned = re.sub(r"[^0-9.\-]", "", text)
    if cleaned in {"", "-", ".", "-."}:
        return 0.0
    try:
        amount = float(cleaned)
    except Exception:
        return 0.0
    return -abs(amount) if negative else amount


def _excel_serial_to_datetime(val: float) -> Optional[pd.Timestamp]:
    try:
        dt = pd.Timestamp("1899-12-30") + pd.to_timedelta(float(val), unit="D")
    except Exception:
        return None
    return dt.normalize()


def _parse_datetime(value: object) -> Optional[pd.Timestamp]:
    if pd.isna(value):
        return None
    if isinstance(value, (pd.Timestamp, datetime)):
        return pd.Timestamp(value).normalize()
    if isinstance(value, (int, float)) and not pd.isna(value):
        if 1 <= float(value) <= 60000:
            return _excel_serial_to_datetime(float(value))
        return None
    text = _norm_text(value)
    if not text:
        return None
    dt = pd.to_datetime(text, errors="coerce", dayfirst=True)
    if pd.isna(dt):
        return None
    return pd.Timestamp(dt).normalize()


def _month_from_identifier(identifier: object) -> Optional[pd.Timestamp]:
    text = _norm_text(identifier)
    if not text:
        return None
    parts = text.split("/")
    if len(parts) < 3:
        return None
    yymm = parts[2].strip()
    if not _YYMM_RE.fullmatch(yymm):
        return None
    yy = int(yymm[:2])
    mm = int(yymm[2:])
    if not (1 <= mm <= 12):
        return None
    return pd.Timestamp(year=2000 + yy, month=mm, day=1)


def _parse_month_sp(value: object) -> Optional[pd.Timestamp]:
    if pd.isna(value):
        return None
    if isinstance(value, (pd.Timestamp, datetime)):
        ts = pd.Timestamp(value)
        return pd.Timestamp(year=ts.year, month=ts.month, day=1)
    text = _norm_text(value)
    if not text:
        return None
    m = _MONTH_RE.match(text)
    if m:
        mon_raw, year_raw = m.groups()
        mon = _MONTH_MAP.get(mon_raw.lower())
        if mon is None:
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


def _clamp_month(month_start: pd.Timestamp) -> pd.Timestamp:
    if month_start < MONTH_START:
        return MONTH_START
    if month_start > MONTH_END:
        return MONTH_END
    return month_start


def _derive_month(df: pd.DataFrame, *, id_cols_priority: Sequence[str], date_cols_priority: Sequence[str]) -> pd.Series:
    month = pd.Series(pd.NaT, index=df.index, dtype="datetime64[ns]")
    for col in id_cols_priority:
        if col not in df.columns:
            continue
        parsed = df[col].map(_month_from_identifier)
        month = month.fillna(parsed)
    date_series = pd.Series(pd.NaT, index=df.index, dtype="datetime64[ns]")
    for col in date_cols_priority:
        if col not in df.columns:
            continue
        parsed = df[col].map(_parse_datetime)
        parsed = pd.to_datetime(parsed, errors="coerce")
        date_series = date_series.fillna(parsed)
    if date_cols_priority:
        date_series = date_series.ffill()
        month_date = date_series.dt.to_period("M").dt.to_timestamp()
        month = month.fillna(month_date)
    month = month.ffill()
    month = month.fillna(MONTH_START)
    month = month.map(lambda x: _clamp_month(pd.Timestamp(x)))
    return month


def _mark_duplicates(series: pd.Series) -> pd.Series:
    counts: Dict[str, int] = {}
    marked = []
    for val in series.fillna(""):
        base = str(val)
        if base == "":
            marked.append("")
            continue
        counts[base] = counts.get(base, 0) + 1
        if counts[base] == 1:
            marked.append(base)
        else:
            marked.append(f"{base}_#{counts[base]}")
    return pd.Series(marked, index=series.index)


def _zone_to_std(value: object) -> str:
    text = _norm_text(value).upper()
    if text in {"2", "Z2"}:
        return "Z2"
    if text in {"4", "Z4"}:
        return "Z4"
    return text


# -----------------------------
# 读取与标准化
# -----------------------------


@dataclass(frozen=True)
class BciColumns:
    work_costing_no: str
    work_order_no: str
    bci_no: str
    subtotal_ex_gst: str
    type_of_service: str
    zone: str
    dt_creation: str
    dt_closure: str
    dt_due: str
    dt_payment: str


def _load_bci(path: Path) -> tuple[pd.DataFrame, BciColumns]:
    df = pd.read_excel(path, sheet_name="HDB_pure", dtype=object)
    cols = BciColumns(
        work_costing_no=_pick_column(df.columns, exact=["Work Costing No."]),
        work_order_no=_pick_column(df.columns, exact=["Work Order No."]),
        bci_no=_pick_column(df.columns, exact=["BCI No."]),
        subtotal_ex_gst=_pick_column(df.columns, contains_all=["subtotal", "excluding", "gst"]),
        type_of_service=_pick_column(df.columns, contains_all=["type", "service"]),
        zone=_pick_column(df.columns, contains_all=["zone"]),
        dt_creation=_pick_column(df.columns, contains_all=["bci", "creation"]),
        dt_closure=_pick_column(df.columns, contains_all=["bci", "closure"]),
        dt_due=_pick_column(df.columns, contains_all=["bci", "due"]),
        dt_payment=_pick_column(df.columns, contains_all=["payment", "date"]),
    )
    work = df.copy()
    work.rename(
        columns={
            cols.work_costing_no: "work_costing_no",
            cols.work_order_no: "work_order_no",
            cols.bci_no: "bci_no",
            cols.subtotal_ex_gst: "amount_bci",
            cols.type_of_service: "type_of_service",
            cols.zone: "zone",
            cols.dt_creation: "dt_creation",
            cols.dt_closure: "dt_closure",
            cols.dt_due: "dt_due",
            cols.dt_payment: "dt_payment",
        },
        inplace=True,
    )

    work["zone"] = work["zone"].map(_zone_to_std)
    work["work_costing_no_norm"] = work["work_costing_no"].map(_norm_text)
    work["work_order_no_norm"] = work["work_order_no"].map(_norm_text)
    work["bci_no_norm"] = work["bci_no"].map(_norm_text)
    work["type_of_service_norm"] = work["type_of_service"].map(_norm_text)
    work["amount_bci"] = work["amount_bci"].map(_parse_amount)

    work["work_costing_no_marked"] = _mark_duplicates(work["work_costing_no_norm"])
    work["work_order_no_marked"] = _mark_duplicates(work["work_order_no_norm"])
    work["bci_no_marked"] = _mark_duplicates(work["bci_no_norm"])

    work["month"] = _derive_month(
        work,
        id_cols_priority=["work_order_no_norm", "work_costing_no_norm", "bci_no_norm"],
        date_cols_priority=["dt_creation", "dt_closure", "dt_due", "dt_payment"],
    )

    work["source"] = "BCI"
    return work, cols


def _load_ops(path: Path) -> pd.DataFrame:
    df = pd.read_excel(path, sheet_name="Ops_pure", dtype=object)
    col_zone = _pick_column(df.columns, contains_all=["zone"])
    col_wo = _pick_column(df.columns, contains_all=["wo_with_suffix"])

    work = df.copy()
    work.rename(columns={col_zone: "zone", col_wo: "wo"}, inplace=True)
    work["zone"] = work["zone"].map(_zone_to_std)
    work["wo_norm"] = work["wo"].map(_norm_text)
    work["wo_base"] = work["wo_norm"].map(_strip_dup_suffix)

    # 过滤空 key
    work = work[work["wo_base"] != ""].copy()

    # 按 zone+wo_base 标记重复：首条 dup_flag=0；后续 dup_flag=1，标记 _#dup_XX
    work["dup_seq"] = work.groupby(["zone", "wo_base"]).cumcount() + 1
    work["dup_flag"] = (work["dup_seq"] > 1).astype(int)
    work["wo_marked"] = work.apply(
        lambda r: r["wo_base"] if r["dup_seq"] == 1 else f"{r['wo_base']}_#dup_{int(r['dup_seq']-1):02d}",
        axis=1,
    )

    work["month"] = _derive_month(work, id_cols_priority=["wo_base"], date_cols_priority=[])
    work["source"] = "Ops"
    return work


def _load_sop(path: Path) -> pd.DataFrame:
    df = pd.read_excel(path, sheet_name="SOP_pure", dtype=object)
    col_zone = _pick_column(df.columns, contains_all=["zone"])
    col_tax = _pick_column(df.columns, contains_all=["hdb", "tax", "inv"])
    col_amount = _pick_column(df.columns, contains_all=["received", "amount", "before", "gst"])
    col_wo = _pick_column(df.columns, contains_all=["works", "order", "no"])
    col_wc = _pick_column(df.columns, contains_all=["works", "costing", "no"])
    col_date = _pick_column(df.columns, contains_all=["date", "payment", "received"])

    work = df.copy()
    work.rename(
        columns={
            col_zone: "zone",
            col_tax: "tax_inv",
            col_amount: "amount_sop",
            col_wo: "works_order_no",
            col_wc: "works_costing_no",
            col_date: "dt_payment_received",
        },
        inplace=True,
    )

    work["zone"] = work["zone"].map(_zone_to_std)
    work["tax_inv_norm"] = work["tax_inv"].map(_norm_text)
    work["amount_sop"] = work["amount_sop"].map(_parse_amount)
    work["works_order_no_norm"] = work["works_order_no"].map(_norm_text)
    work["works_costing_no_norm"] = work["works_costing_no"].map(_norm_text)
    work["tax_inv_marked"] = _mark_duplicates(work["tax_inv_norm"])

    work = work[work["tax_inv_norm"] != ""].copy()
    work["month"] = _derive_month(
        work,
        id_cols_priority=["works_order_no_norm", "works_costing_no_norm", "tax_inv_norm"],
        date_cols_priority=["dt_payment_received"],
    )
    work["source"] = "SOP"
    return work


def _load_mf(path: Path) -> pd.DataFrame:
    df = pd.read_excel(path, sheet_name="MF", dtype=object)
    col_zone = _pick_column(df.columns, contains_all=["zone"])
    col_month = _pick_column(df.columns, contains_all=["month", "sp"])
    col_tax = _pick_column(df.columns, contains_all=["hdb", "tax", "invoice", "bci"])
    col_wo = _pick_column(df.columns, contains_all=["works", "order", "no"])
    col_wc = _pick_column(df.columns, contains_all=["works", "costing", "no"])
    col_date_payment = _pick_column(df.columns, contains_all=["date", "payment", "finance"])

    work = df.copy()
    work.rename(
        columns={
            col_zone: "zone",
            col_month: "month_sp",
            col_tax: "tax_inv",
            col_wo: "works_order_no",
            col_wc: "works_costing_no",
            col_date_payment: "dt_payment_received",
        },
        inplace=True,
    )

    work["zone"] = work["zone"].map(_zone_to_std)
    work["month"] = work["month_sp"].map(_parse_month_sp)
    work["month"] = work["month"].map(lambda x: _clamp_month(x) if pd.notna(x) else MONTH_START)
    work["tax_inv_norm"] = work["tax_inv"].map(_norm_text)
    work["tax_inv_marked"] = _mark_duplicates(work["tax_inv_norm"])
    work["works_order_no_norm"] = work["works_order_no"].map(_norm_text)
    work["works_costing_no_norm"] = work["works_costing_no"].map(_norm_text)
    work["amount_sop"] = MF_FIXED_AMOUNT
    work["source"] = "MF"
    return work


# -----------------------------
# 汇总基础
# -----------------------------

def _build_month_base() -> pd.DataFrame:
    base = pd.DataFrame({"month": list(MONTHS)})
    base["year"] = base["month"].dt.year.astype(int)
    base["month_name"] = base["month"].dt.strftime("%B")
    return base


def _merge_monthly(base: pd.DataFrame, series: pd.Series, *, col_name: str) -> pd.DataFrame:
    tmp = series.rename(col_name).reset_index()
    out = base.merge(tmp, on="month", how="left")
    return out


def _sum_by_month(df: pd.DataFrame, amount_col: str) -> pd.Series:
    return df.groupby("month", dropna=False)[amount_col].sum()


def _count_by_month(df: pd.DataFrame) -> pd.Series:
    return df.groupby("month", dropna=False).size()


# -----------------------------
# 汇总：BCI vs Ops
# -----------------------------

def build_bci_vs_ops_summary(bci: pd.DataFrame, ops: pd.DataFrame, zone: str):
    bci_z = bci[(bci["zone"] == zone) & (bci["type_of_service_norm"] != MANAGEMENT_FEE_SERVICE)].copy()
    ops_all = ops[ops["zone"] == zone].copy()

    # 匹配 key 使用 base，允许存在重复录入；dup 行不计为匹配，但计入总数
    ops_keys = set(ops_all["wo_base"].tolist())
    bci_key_set = set(bci_z["work_costing_no_norm"].tolist()) | set(bci_z["work_order_no_norm"].tolist())
    bci_key_set.discard("")

    bci_z["is_match"] = bci_z.apply(
        lambda r: (r["work_costing_no_norm"] in ops_keys) or (r["work_order_no_norm"] in ops_keys),
        axis=1,
    )
    ops_all["is_match"] = ops_all.apply(
        lambda r: False if r["dup_flag"] == 1 else (r["wo_base"] in bci_key_set),
        axis=1,
    )

    base = _build_month_base()
    bci_count = _count_by_month(bci_z)
    bci_amount = _sum_by_month(bci_z, "amount_bci")
    ops_count = _count_by_month(ops_all)
    match_count = _count_by_month(bci_z[bci_z["is_match"]])
    match_amount = _sum_by_month(bci_z[bci_z["is_match"]], "amount_bci")
    bci_only_count = _count_by_month(bci_z[~bci_z["is_match"]])
    bci_only_amount = _sum_by_month(bci_z[~bci_z["is_match"]], "amount_bci")
    ops_only_count = _count_by_month(ops_all[~ops_all["is_match"]])

    out = base.copy()
    out = _merge_monthly(out, bci_count, col_name="bci_count")
    out = _merge_monthly(out, bci_amount, col_name="bci_amount")
    out = _merge_monthly(out, ops_count, col_name="ops_count")
    out = _merge_monthly(out, match_count, col_name="match_count")
    out = _merge_monthly(out, match_amount, col_name="match_amount")
    out = _merge_monthly(out, bci_only_count, col_name="only_bci_count")
    out = _merge_monthly(out, bci_only_amount, col_name="only_bci_amount")
    out = _merge_monthly(out, ops_only_count, col_name="only_ops_count")

    for c in ["bci_count", "ops_count", "match_count", "only_bci_count", "only_ops_count"]:
        out[c] = out[c].fillna(0).astype(int)
    for c in ["bci_amount", "match_amount", "only_bci_amount"]:
        out[c] = out[c].fillna(0.0).astype(float)

    out["ops_amount"] = ""
    out["only_ops_amount"] = out["only_ops_count"].map(lambda n: "无法取得" if int(n) > 0 else "")
    out["difference_count"] = (out["ops_count"] - out["bci_count"]).astype(int)
    out["issue_only_bci_count"] = out["only_bci_count"]
    out["issue_only_ops_count"] = out["only_ops_count"]

    detail = {
        "bci": bci_z,
        "ops_all": ops_all,
        "ops_dup": ops_all[ops_all["dup_flag"] == 1].copy(),
    }
    return out, detail


# -----------------------------
# 汇总：BCI vs SOP_all (SOP + MF)
# -----------------------------

def build_bci_vs_sop_summary(bci: pd.DataFrame, sop_all: pd.DataFrame, zone: str):
    bci_z = bci[bci["zone"] == zone].copy()
    sop_z = sop_all[sop_all["zone"] == zone].copy()

    sop_keys = set(sop_z["tax_inv_norm"].tolist())
    bci_no_set = set(bci_z["bci_no_norm"].tolist())
    bci_no_set.discard("")
    sop_wo_wc_keys = set(
        x for x in sop_z["works_order_no_norm"].tolist() + sop_z["works_costing_no_norm"].tolist() if x
    )
    bci_wo_wc_keys = set(
        x for x in bci_z["work_order_no_norm"].tolist() + bci_z["work_costing_no_norm"].tolist() if x
    )

    mf_df = sop_z[sop_z["source"] == "MF"][["zone", "month"]].dropna()
    mf_months = set(zip(mf_df["zone"], mf_df["month"]))

    def _bci_match_method(row) -> str:
        if row["type_of_service_norm"] == MANAGEMENT_FEE_SERVICE:
            return "mf_zone_month" if (row["zone"], row["month"]) in mf_months else ""
        if row["bci_no_norm"] in sop_keys:
            return "tax_inv"
        if (row["work_order_no_norm"] in sop_wo_wc_keys) or (row["work_costing_no_norm"] in sop_wo_wc_keys):
            return "fallback_wo_wc"
        return ""

    bci_z["match_method"] = bci_z.apply(_bci_match_method, axis=1)
    bci_z["is_match"] = bci_z["match_method"] != ""
    bci_z["typo_flag"] = (bci_z["match_method"] == "fallback_wo_wc").astype(int)

    mf_bci_df = bci_z[bci_z["type_of_service_norm"] == MANAGEMENT_FEE_SERVICE][["zone", "month"]]
    mf_bci_months = set(zip(mf_bci_df["zone"], mf_bci_df["month"]))

    def _sop_match_method(row) -> str:
        if row["source"] == "MF":
            return "mf_zone_month" if (row["zone"], row["month"]) in mf_bci_months else ""
        if row["tax_inv_norm"] in bci_no_set:
            return "tax_inv"
        if (row["works_order_no_norm"] in bci_wo_wc_keys) or (row["works_costing_no_norm"] in bci_wo_wc_keys):
            return "fallback_wo_wc"
        return ""

    sop_z["match_method"] = sop_z.apply(_sop_match_method, axis=1)
    sop_z["is_match"] = sop_z["match_method"] != ""
    sop_z["typo_flag"] = (sop_z["match_method"] == "fallback_wo_wc").astype(int)

    base = _build_month_base()
    bci_count = _count_by_month(bci_z)
    bci_amount = _sum_by_month(bci_z, "amount_bci")
    sop_count = _count_by_month(sop_z)
    sop_amount = _sum_by_month(sop_z, "amount_sop")
    match_count = _count_by_month(bci_z[bci_z["is_match"]])
    match_amount = _sum_by_month(bci_z[bci_z["is_match"]], "amount_bci")
    bci_only_count = _count_by_month(bci_z[~bci_z["is_match"]])
    bci_only_amount = _sum_by_month(bci_z[~bci_z["is_match"]], "amount_bci")
    sop_only_count = _count_by_month(sop_z[~sop_z["is_match"]])
    sop_only_amount = _sum_by_month(sop_z[~sop_z["is_match"]], "amount_sop")

    out = base.copy()
    out = _merge_monthly(out, bci_count, col_name="bci_count")
    out = _merge_monthly(out, bci_amount, col_name="bci_amount")
    out = _merge_monthly(out, sop_count, col_name="sop_count")
    out = _merge_monthly(out, sop_amount, col_name="sop_amount")
    out = _merge_monthly(out, match_count, col_name="match_count")
    out = _merge_monthly(out, match_amount, col_name="match_amount")
    out = _merge_monthly(out, bci_only_count, col_name="only_bci_count")
    out = _merge_monthly(out, bci_only_amount, col_name="only_bci_amount")
    out = _merge_monthly(out, sop_only_count, col_name="only_sop_count")
    out = _merge_monthly(out, sop_only_amount, col_name="only_sop_amount")

    for c in ["bci_count", "sop_count", "match_count", "only_bci_count", "only_sop_count"]:
        out[c] = out[c].fillna(0).astype(int)
    for c in ["bci_amount", "sop_amount", "match_amount", "only_bci_amount", "only_sop_amount"]:
        out[c] = out[c].fillna(0.0).astype(float)

    out["difference_count"] = (out["sop_count"] - out["bci_count"]).astype(int)
    out["issue_only_bci_count"] = out["only_bci_count"]
    out["issue_only_sop_count"] = out["only_sop_count"]

    detail = {"bci": bci_z, "sop": sop_z}
    return out, detail


# -----------------------------
# 样式与汇总表写入（openpyxl）
# -----------------------------

def _style_worksheet(ws, *, data_start_row: int) -> None:
    header_fill = PatternFill("solid", fgColor="D9E1F2")
    header_font = Font(bold=True)
    title_font = Font(bold=True, name="Arial", size=12)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(style="thin", color="9E9E9E")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Title row (row 1)
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=c)
        cell.font = title_font
        cell.alignment = center

    # Header rows (rows 2,3)
    for r in (2, 3):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=r, column=c)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = center
            cell.border = border

    # Body
    for r in range(data_start_row, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = border
            if c in (1, 2):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="right", vertical="center")

    widths = {
        1: 8,
        2: 12,
        3: 14,
        4: 16,
        5: 18,
        6: 16,
        7: 12,
        8: 10,
        9: 16,
        10: 28,
        11: 16,
        12: 28,
        13: 16,
        14: 24,
        15: 24,
    }
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.freeze_panes = "A4"


def _apply_number_formats(ws, *, numeric_cols: Iterable[int], integer_cols: Iterable[int], data_start_row: int) -> None:
    int_fmt = "#,##0;(#,##0)"
    amt_fmt = "#,##0.00;(#,##0.00)"
    for r in range(data_start_row, ws.max_row + 1):
        for c in integer_cols:
            cell = ws.cell(row=r, column=c)
            if isinstance(cell.value, (int, float)) and cell.value is not None:
                cell.number_format = int_fmt
        for c in numeric_cols:
            cell = ws.cell(row=r, column=c)
            if isinstance(cell.value, (int, float)) and cell.value is not None:
                cell.number_format = amt_fmt


def _merge_year_cells(ws, *, data_start_row: int) -> None:
    start_row = data_start_row
    last_year = ws.cell(row=start_row, column=1).value
    block_start = start_row
    for r in range(start_row + 1, ws.max_row + 2):
        year_val = ws.cell(row=r, column=1).value if r <= ws.max_row else None
        if year_val != last_year:
            if last_year is not None and r - 1 > block_start:
                ws.merge_cells(start_row=block_start, start_column=1, end_row=r - 1, end_column=1)
                ws.cell(row=block_start, column=1).alignment = Alignment(horizontal="center", vertical="center")
            block_start = r
            last_year = year_val


def _write_sheet_bci_vs_ops(ws, summary: pd.DataFrame, *, zone: str) -> None:
    ws.merge_cells("A1:O1"); ws["A1"] = f"BCI vs Ops - {zone}"
    ws.merge_cells("A2:B2"); ws["A2"] = "Date"
    ws.merge_cells("C2:D2"); ws["C2"] = "BCI report from HDB date"
    ws.merge_cells("E2:F2"); ws["E2"] = "Work Order Status Report (Steven)"
    ws.merge_cells("G2:M2"); ws["G2"] = "Comparison"
    ws.merge_cells("N2:O2"); ws["N2"] = "For the difference, Work Order issued in which period?"

    headers = [
        "Year",
        "Month",
        "BCI WO no.",
        "amount",
        "Work Order Status Report",
        "amount",
        "Difference",
        "Match",
        "amount",
        "Only in BCI - Missing in Work Order status",
        "amount",
        "Only in Work Order status - Missing in BCI",
        "amount",
        "Only in BCI - Missing in Work Order status",
        "Only in Work Order status - Missing in BCI",
    ]
    for idx, h in enumerate(headers, start=1):
        ws.cell(row=3, column=idx, value=h)

    for r_idx, row in enumerate(summary.itertuples(index=False), start=4):
        ws.cell(row=r_idx, column=1, value=int(row.year))
        ws.cell(row=r_idx, column=2, value=str(row.month_name))
        ws.cell(row=r_idx, column=3, value=int(row.bci_count))
        ws.cell(row=r_idx, column=4, value=float(row.bci_amount))
        ws.cell(row=r_idx, column=5, value=int(row.ops_count))
        ws.cell(row=r_idx, column=6, value=row.ops_amount)
        ws.cell(row=r_idx, column=7, value=int(row.difference_count))
        ws.cell(row=r_idx, column=8, value=int(row.match_count))
        ws.cell(row=r_idx, column=9, value=float(row.match_amount))
        ws.cell(row=r_idx, column=10, value=int(row.only_bci_count))
        ws.cell(row=r_idx, column=11, value=float(row.only_bci_amount))
        ws.cell(row=r_idx, column=12, value=int(row.only_ops_count))
        ws.cell(row=r_idx, column=13, value=row.only_ops_amount)
        ws.cell(row=r_idx, column=14, value=int(row.issue_only_bci_count))
        ws.cell(row=r_idx, column=15, value=int(row.issue_only_ops_count))

    ws.title = f"BCI_vs_Ops_{zone}"
    _style_worksheet(ws, data_start_row=4)
    _apply_number_formats(ws, numeric_cols=[4, 9, 11], integer_cols=[3, 5, 7, 8, 10, 12, 14, 15], data_start_row=4)
    _merge_year_cells(ws, data_start_row=4)


def _write_sheet_bci_vs_sop(ws, summary: pd.DataFrame, *, zone: str) -> None:
    ws.merge_cells("A1:O1"); ws["A1"] = f"BCI vs SOP - {zone}"
    ws.merge_cells("A2:B2"); ws["A2"] = "Date"
    ws.merge_cells("C2:D2"); ws["C2"] = "BCI report from HDB date"
    ws.merge_cells("E2:F2"); ws["E2"] = "SOP report"
    ws.merge_cells("G2:M2"); ws["G2"] = "Comparison"
    ws.merge_cells("N2:O2"); ws["N2"] = "For the difference, Work Order issued in which period?"

    headers = [
        "Year",
        "Month",
        "BCI WO no.",
        "amount",
        "SOP entries",
        "amount",
        "Difference",
        "Match",
        "amount",
        "Only in BCI - Missing in SOP",
        "amount",
        "Only in SOP - Missing in BCI",
        "amount",
        "Only in BCI - Missing in SOP",
        "Only in SOP - Missing in BCI",
    ]
    for idx, h in enumerate(headers, start=1):
        ws.cell(row=3, column=idx, value=h)

    for r_idx, row in enumerate(summary.itertuples(index=False), start=4):
        ws.cell(row=r_idx, column=1, value=int(row.year))
        ws.cell(row=r_idx, column=2, value=str(row.month_name))
        ws.cell(row=r_idx, column=3, value=int(row.bci_count))
        ws.cell(row=r_idx, column=4, value=float(row.bci_amount))
        ws.cell(row=r_idx, column=5, value=int(row.sop_count))
        ws.cell(row=r_idx, column=6, value=float(row.sop_amount))
        ws.cell(row=r_idx, column=7, value=int(row.difference_count))
        ws.cell(row=r_idx, column=8, value=int(row.match_count))
        ws.cell(row=r_idx, column=9, value=float(row.match_amount))
        ws.cell(row=r_idx, column=10, value=int(row.only_bci_count))
        ws.cell(row=r_idx, column=11, value=float(row.only_bci_amount))
        ws.cell(row=r_idx, column=12, value=int(row.only_sop_count))
        ws.cell(row=r_idx, column=13, value=float(row.only_sop_amount))
        ws.cell(row=r_idx, column=14, value=int(row.issue_only_bci_count))
        ws.cell(row=r_idx, column=15, value=int(row.issue_only_sop_count))

    ws.title = f"BCI_vs_SOP_{zone}"
    _style_worksheet(ws, data_start_row=4)
    _apply_number_formats(ws, numeric_cols=[4, 6, 9, 11, 13], integer_cols=[3, 5, 7, 8, 10, 12, 14, 15], data_start_row=4)
    _merge_year_cells(ws, data_start_row=4)


def write_output_excel(out_path: Path, summaries_ops: Dict[str, pd.DataFrame], summaries_sop: Dict[str, pd.DataFrame]) -> None:
    wb = Workbook()
    ws0 = wb.active
    _write_sheet_bci_vs_ops(ws0, summaries_ops["Z2"], zone="Z2")
    ws1 = wb.create_sheet()
    _write_sheet_bci_vs_ops(ws1, summaries_ops["Z4"], zone="Z4")
    ws2 = wb.create_sheet()
    _write_sheet_bci_vs_sop(ws2, summaries_sop["Z2"], zone="Z2")
    ws3 = wb.create_sheet()
    _write_sheet_bci_vs_sop(ws3, summaries_sop["Z4"], zone="Z4")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)

# -----------------------------
# 明细写入（追加到已有工作簿）
# -----------------------------


def _format_month_label(series: pd.Series) -> pd.Series:
    return series.map(lambda x: pd.Timestamp(x).strftime("%Y-%m") if pd.notna(x) else "")


def _write_detail_sheet(writer, sheet_name: str, df: pd.DataFrame) -> None:
    df_out = df.copy()
    if "month" in df_out.columns:
        df_out.insert(0, "month_label", _format_month_label(df_out["month"]))
    df_out.to_excel(writer, sheet_name=sheet_name, index=False)


# -----------------------------
# CLI / 主流程
# -----------------------------


def _default_input_path() -> Path:
    desktop = Path.home() / "Desktop"
    candidate = desktop / "BCI重算.xlsx"
    if candidate.exists():
        return candidate
    matches = sorted(desktop.glob("BCI*.xlsx"))
    if not matches:
        raise FileNotFoundError(f"Cannot find input Excel under: {desktop}")
    return matches[0]


def _build_arg_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="BCI重算.xlsx 清洗与对账汇总（含明细，Z2/Z4 × Ops/SOP）")
    p.add_argument("--input", type=Path, default=None, help="输入Excel路径，默认桌面 BCI重算.xlsx")
    p.add_argument("--output", type=Path, default=None, help="输出Excel路径，默认同目录加后缀 _已清洗出表格数据.xlsx")
    return p


def main() -> None:
    args = _build_arg_parser().parse_args()
    input_path = args.input or _default_input_path()
    output_path = args.output or input_path.with_name(f"{input_path.stem}{OUTPUT_SUFFIX}{input_path.suffix}")

    bci, _ = _load_bci(input_path)
    ops = _load_ops(input_path)
    sop = _load_sop(input_path)
    mf = _load_mf(input_path)

    sop_all = pd.concat([sop, mf], ignore_index=True, sort=False)

    summaries_ops = {}
    ops_details = {}
    for z in ZONES:
        summary, detail = build_bci_vs_ops_summary(bci=bci, ops=ops, zone=z)
        summaries_ops[z] = summary
        ops_details[z] = detail

    summaries_sop = {}
    sop_details = {}
    for z in ZONES:
        summary, detail = build_bci_vs_sop_summary(bci=bci, sop_all=sop_all, zone=z)
        summaries_sop[z] = summary
        sop_details[z] = detail

    write_output_excel(output_path, summaries_ops, summaries_sop)

    with pd.ExcelWriter(output_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
        # BCI vs Ops detail
        bci_only_z2 = ops_details["Z2"]["bci"][~ops_details["Z2"]["bci"]["is_match"]]
        ops_only_z2 = ops_details["Z2"]["ops_all"][~ops_details["Z2"]["ops_all"]["is_match"]]
        bci_only_z4 = ops_details["Z4"]["bci"][~ops_details["Z4"]["bci"]["is_match"]]
        ops_only_z4 = ops_details["Z4"]["ops_all"][~ops_details["Z4"]["ops_all"]["is_match"]]

        _write_detail_sheet(writer, "BCI_vs_Ops_Z2_BCI_only", bci_only_z2)
        _write_detail_sheet(writer, "BCI_vs_Ops_Z2_Ops_only", ops_only_z2)
        _write_detail_sheet(writer, "BCI_vs_Ops_Z4_BCI_only", bci_only_z4)
        _write_detail_sheet(writer, "BCI_vs_Ops_Z4_Ops_only", ops_only_z4)

        # Ops duplication sheets
        ops_dup_z2 = ops_details["Z2"]["ops_dup"]
        ops_dup_z4 = ops_details["Z4"]["ops_dup"]
        _write_detail_sheet(writer, "BCI_vs_Ops_Z2_Ops_dup", ops_dup_z2)
        _write_detail_sheet(writer, "BCI_vs_Ops_Z4_Ops_dup", ops_dup_z4)

        # BCI vs SOP detail
        bci_only_z2_sop = sop_details["Z2"]["bci"][~sop_details["Z2"]["bci"]["is_match"]]
        sop_only_z2 = sop_details["Z2"]["sop"][~sop_details["Z2"]["sop"]["is_match"]]
        bci_only_z4_sop = sop_details["Z4"]["bci"][~sop_details["Z4"]["bci"]["is_match"]]
        sop_only_z4 = sop_details["Z4"]["sop"][~sop_details["Z4"]["sop"]["is_match"]]

        _write_detail_sheet(writer, "BCI_vs_SOP_Z2_BCI_only", bci_only_z2_sop)
        _write_detail_sheet(writer, "BCI_vs_SOP_Z2_SOP_only", sop_only_z2)
        _write_detail_sheet(writer, "BCI_vs_SOP_Z4_BCI_only", bci_only_z4_sop)
        _write_detail_sheet(writer, "BCI_vs_SOP_Z4_SOP_only", sop_only_z4)

        # Typo matches (fallback via WO/WC)
        typo_bci_z2 = sop_details["Z2"]["bci"][sop_details["Z2"]["bci"]["match_method"] == "fallback_wo_wc"]
        typo_sop_z2 = sop_details["Z2"]["sop"][sop_details["Z2"]["sop"]["match_method"] == "fallback_wo_wc"]
        typo_bci_z4 = sop_details["Z4"]["bci"][sop_details["Z4"]["bci"]["match_method"] == "fallback_wo_wc"]
        typo_sop_z4 = sop_details["Z4"]["sop"][sop_details["Z4"]["sop"]["match_method"] == "fallback_wo_wc"]

        if len(typo_bci_z2) or len(typo_sop_z2):
            typo_z2 = pd.concat(
                [
                    typo_bci_z2.assign(side="BCI"),
                    typo_sop_z2.assign(side="SOP_or_MF"),
                ],
                ignore_index=True,
                sort=False,
            )
            _write_detail_sheet(writer, "BCI_vs_SOP_Z2_typo_matches", typo_z2)
        if len(typo_bci_z4) or len(typo_sop_z4):
            typo_z4 = pd.concat(
                [
                    typo_bci_z4.assign(side="BCI"),
                    typo_sop_z4.assign(side="SOP_or_MF"),
                ],
                ignore_index=True,
                sort=False,
            )
            _write_detail_sheet(writer, "BCI_vs_SOP_Z4_typo_matches", typo_z4)

    msg = f"Wrote output to: {output_path}"
    try:
        print(msg)
    except UnicodeEncodeError:
        print(msg.encode("utf-8", "backslashreplace"))


if __name__ == "__main__":
    main()
