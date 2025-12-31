"""
清洗 Ops/SOP 数据以生成作图用的数据集与验证表（for5b 版本）。

规则摘要：
1) 日期来源：
   - actual HO：temp:: signed HO Date（只要能解析成日期即算有效，可标记异常年/格式）
   - 1a：SOP::Work Completion Date
   - 1b：SOP::Work Completion Document Submission Date (Final) to HDB
   - plan：temp::WO Plan Completion（用于基准）
2) Extension days 计算（仅 package A–E；其它保留空）：
   actual HO → 1a → 1c → A-E 映射 (A:67, B:97, C:50, D:25, E:22)，减法基准为 plan。
3) Status 分箱：ahead of schedule (<0)，0-30，30-60，60-90，Over 90 (>=90)。
4) 是否有date：仅看 HO 列能否解析出日期。
5) 日期脏数据：多斜杠/错误年等，按列分别打标（ho_issue/work_issue/doc_issue/plan_issue）。
输出：
   - cleaned_for_plot：作图主表
   - validation：四日期都成功解析的记录及差值
"""

from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path
from typing import Iterable, Optional, Tuple

import pandas as pd

# 源文件与 sheet
INPUT_PATH = Path(r"C:\Users\RichardZuoYueming\Desktop\data base\Ops_SOP_Merged_new.xlsx")
INPUT_SHEET = "Final_all"
OUTPUT_PATH = INPUT_PATH.with_name(f"{INPUT_PATH.stem}-for5b.xlsx")

# 列名（包含换行的保持原样）
COL_HO_DATE = "temp:: signed HO Date"
COL_WORK_COMPLETE = "SOP::Work\nCompletion Date"  # 1a
COL_DOC_FINAL = "SOP::Work\nCompletion Document Submission Date (Final) to HDB"  # 1c
COL_PLAN_COMPLETE = "temp::WO Plan Completion"
COL_ZONE = "Zone_summary"
COL_WO_KEY = "Work_order_key"
COL_MATCH = "Match_status"
COL_PACKAGE = "Package_combined"

VALID_YEAR_MIN = 2000
VALID_YEAR_MAX = 2034  # 超出则视为异常年

PACKAGE_EXTENSION_MAP = {"A": 67, "B": 97, "C": 50, "D": 25, "E": 22}

STATUS_BINS = [
    ("ahead of schedule", lambda d: d < 0),
    ("0-30 days", lambda d: 0 <= d < 30),
    ("30-60 days", lambda d: 30 <= d < 60),
    ("60-90 days", lambda d: 60 <= d < 90),
    ("Over 90 days", lambda d: d >= 90),
]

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
    """是否为空/无日期标记。"""
    if pd.isna(value):
        return True
    text = str(value).strip().lower()
    return text in MISSING_TOKENS


def _is_valid_year(year: int) -> bool:
    return VALID_YEAR_MIN <= year <= VALID_YEAR_MAX


def _excel_number_to_datetime(val: float) -> Optional[pd.Timestamp]:
    """Excel 序列号转日期（若失败返回 None）。"""
    try:
        dt = pd.to_datetime("1899-12-30") + pd.to_timedelta(val, unit="D")
    except Exception:
        return None
    return dt.normalize()


def _build_date(year: int, month: int, day: int, allow_any_year: bool) -> Tuple[Optional[pd.Timestamp], bool]:
    """从年月日创建日期；返回 (日期或 None, 是否年份异常)。"""
    try:
        dt = pd.Timestamp(year=year, month=month, day=day).normalize()
    except Exception:
        return None, True
    bad_year = False if allow_any_year else not _is_valid_year(dt.year)
    if bad_year and allow_any_year:
        return dt, True  # 返回日期但标记异常年
    if bad_year:
        return None, True
    return dt, False


def parse_date(value, *, allow_any_year: bool) -> Tuple[Optional[pd.Timestamp], bool]:
    """
    解析日期，返回 (标准化日期或 None, issue_flag)。
    allow_any_year=True 用于 HO：年份越界仍返回日期但 issue_flag=True。
    """
    if _is_missing_like(value):
        return None, False

    # 已是 datetime/timestamp
    if isinstance(value, (pd.Timestamp, datetime)):
        dt = pd.Timestamp(value).normalize()
        if allow_any_year:
            issue = not _is_valid_year(dt.year)
            return dt, issue
        return (dt, False) if _is_valid_year(dt.year) else (None, True)

    # Excel 数字
    if isinstance(value, (int, float)):
        dt = _excel_number_to_datetime(value)
        if dt is None:
            return None, True
        if allow_any_year:
            issue = not _is_valid_year(dt.year)
            return dt, issue
        return (dt, False) if _is_valid_year(dt.year) else (None, True)

    text = str(value).strip()
    if text.count("/") > 2 or text.count("-") > 2:
        return None, True
    token = text.replace("\n", " ").split()[0]  # 去掉尾部时间

    def _from_parts(year: int, month: int, day: int) -> Tuple[Optional[pd.Timestamp], bool]:
        return _build_date(year, month, day, allow_any_year)

    m = re.fullmatch(r"(\d{1,4})[/-](\d{1,2})[/-](\d{1,4})", token)
    if m:
        a, b, c = m.groups()
        a_i, b_i, c_i = int(a), int(b), int(c)
        # 年在首
        if len(a) == 4:
            dt, bad = _from_parts(a_i, b_i, c_i)
            return dt, bad or dt is None
        # 年在末
        if len(c) == 4:
            year = c_i
            if a_i > 12:
                day, month = a_i, b_i  # DD/MM/YYYY
            elif b_i > 12:
                month, day = a_i, b_i  # MM/DD/YYYY
            else:
                month, day = a_i, b_i  # 模糊按 MM/DD
            dt, bad = _from_parts(year, month, day)
            return dt, bad or dt is None
        # 两位年
        year = 2000 + c_i if c_i < 100 else c_i
        if a_i > 12:
            day, month = a_i, b_i
        elif b_i > 12:
            month, day = a_i, b_i
        else:
            month, day = a_i, b_i
        dt, bad = _from_parts(year, month, day)
        return dt, bad or dt is None

    # 兜底：如 24-Aug-23
    dt = pd.to_datetime(token, errors="coerce", dayfirst=True)
    if pd.notna(dt):
        dt = dt.normalize()
        if allow_any_year:
            issue = not _is_valid_year(dt.year)
            return dt, issue
        return (dt, False) if _is_valid_year(dt.year) else (None, True)

    return None, True


def pick_actual_date(ho, work, doc) -> Optional[pd.Timestamp]:
    """HO → 1a → 1c 优先级选择实际日期。"""
    if pd.notna(ho):
        return ho
    if pd.notna(work):
        return work
    if pd.notna(doc):
        return doc
    return None


def compute_extension_days(
    ho: Optional[pd.Timestamp],
    work: Optional[pd.Timestamp],
    doc: Optional[pd.Timestamp],
    plan: Optional[pd.Timestamp],
    package: str,
) -> Optional[int]:
    """按优先级计算 extension 天数（仅 A–E；其它返回 None）。"""
    pkg = str(package).strip().upper() if not pd.isna(package) else ""
    pkg_key = pkg[:1] if pkg else ""
    if pkg_key not in PACKAGE_EXTENSION_MAP:
        return None

    if pd.notna(plan):
        if pd.notna(ho):
            return int((ho - plan).days)
        if pd.notna(work):
            return int((work - plan).days)
        if pd.notna(doc):
            return int((doc - plan).days)

    # 三个日期都缺或 plan 不可用时使用映射
    return PACKAGE_EXTENSION_MAP.get(pkg_key)


def status_from_extension(ext: Optional[int]) -> Optional[str]:
    """根据 extension 落桶。"""
    if ext is None:
        return None
    for label, predicate in STATUS_BINS:
        if predicate(ext):
            return label
    return None


def build_cleaned(df: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """生成作图主表与验证表。"""
    ho_clean, ho_issue = zip(*df[COL_HO_DATE].map(lambda v: parse_date(v, allow_any_year=True)))
    work_clean, work_issue = zip(*df[COL_WORK_COMPLETE].map(lambda v: parse_date(v, allow_any_year=False)))
    doc_clean, doc_issue = zip(*df[COL_DOC_FINAL].map(lambda v: parse_date(v, allow_any_year=False)))
    plan_clean, plan_issue = zip(*df[COL_PLAN_COMPLETE].map(lambda v: parse_date(v, allow_any_year=False)))

    ho_clean_s = pd.Series(ho_clean)
    work_clean_s = pd.Series(work_clean)
    doc_clean_s = pd.Series(doc_clean)
    plan_clean_s = pd.Series(plan_clean)

    actual_dates = [
        pick_actual_date(h, w, d) for h, w, d in zip(ho_clean, work_clean, doc_clean)
    ]

    extension_days = [
        compute_extension_days(h, w, d, p, pkg)
        for h, w, d, p, pkg in zip(ho_clean, work_clean, doc_clean, plan_clean, df[COL_PACKAGE])
    ]
    status = [status_from_extension(ext) for ext in extension_days]

    cleaned = pd.DataFrame(
        {
            "Zone": df[COL_ZONE],
            "Work_order": df[COL_WO_KEY],
            "Match_status": df[COL_MATCH],
            "Package": df[COL_PACKAGE],
            "Has_date": ho_clean_s.notna(),
            "Actual_date_deemed": actual_dates,
            "Extension_days": extension_days,
            "Status": status,
            "ho_issue": ho_issue,
            "work_issue": work_issue,
            "doc_issue": doc_issue,
            "plan_issue": plan_issue,
        }
    )

    # 验证表：四日期都成功解析（非空）
    mask_all = ho_clean_s.notna() & work_clean_s.notna() & doc_clean_s.notna() & plan_clean_s.notna()
    validation = pd.DataFrame(
        {
            "Date_HO": ho_clean_s[mask_all],
            "Work Completion Date 1a": work_clean_s[mask_all],
            "1a - actual (days)": (work_clean_s[mask_all] - ho_clean_s[mask_all]).dt.days,
            "Work Completion Document Submission Date (Final) to HDB 1b": doc_clean_s[mask_all],
            "1b - actual (days)": (doc_clean_s[mask_all] - ho_clean_s[mask_all]).dt.days,
            "Plan Completion 1c": plan_clean_s[mask_all],
            "1c - actual (days)": (plan_clean_s[mask_all] - ho_clean_s[mask_all]).dt.days,
        }
    ).reset_index(drop=True)

    return cleaned, validation


def main():
    df = pd.read_excel(INPUT_PATH, sheet_name=INPUT_SHEET)
    cleaned, validation = build_cleaned(df)

    with pd.ExcelWriter(OUTPUT_PATH, engine="openpyxl") as writer:
        cleaned.to_excel(writer, sheet_name="cleaned_for_plot", index=False)
        validation.to_excel(writer, sheet_name="validation", index=False)

    print(f"Wrote cleaned data to: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
