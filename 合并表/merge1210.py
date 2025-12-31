from __future__ import annotations

from pathlib import Path
import re
import pandas as pd
from pandas._libs.missing import NAType

# ---------------------------------------------------------------------------
# Configuration: 已按你提供的 1210 文件路径和表头设置，如有变动请修改这里。
#   - 表头行会自动识别（寻找含 “WO / Works Order No. / BLK”等关键列的行）。
#   - Ops 地址使用 BLK/STREET/UNIT/ROOM 拼接；SOP 地址用 ADDRESS 列。
# ---------------------------------------------------------------------------
OPS_FILE = Path(r"C:\Users\RichardZuoYueming\Desktop\Ops_1210.xlsx")
SOP_FILE = Path(r"C:\Users\RichardZuoYueming\Desktop\SOP_1210.xlsx")

OPS_SHEETS = {"Z2": "Ops_Z2", "Z4": "Ops_Z4"}
SOP_SHEETS = {"Z2": "SOP_Z2", "Z4": "SOP_Z4"}

# Ops 列名（与表头一致，区分大小写/空格）：WO 是工单号；地址由下列多列拼接
OPS_WO_COL = "WO"
OPS_ADDRESS_PARTS = ["BLK", "STREET", "UNIT", "ROOM"]

# SOP 列名（与表头一致）：主键优先用 Works Order No.，若为空再用 Works Costing No.
SOP_WO_COL = "Works Order No."
SOP_WC_COL = "Works Costing No."
SOP_ADDR_COL = "ADDRESS"
SOP_PACKAGE_COL = "PACKAGE"

# Ops package 列名
OPS_PACKAGE_COL = "PACKAGE"
PACKAGE_CATEGORIES = ["A", "B", "C", "D", "E", "Piecemeal", "OCS", "Unknown"]

# 输出文件
OUTPUT_FILE = Path("Ops_SOP_Merged_1210.xlsx")


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def as_text(value) -> str | NAType:
    """Normalize a cell to stripped text; return <NA> for blank/NaN."""
    if pd.isna(value):
        return pd.NA
    text = str(value).strip()
    if text == "":
        return pd.NA
    return text


def normalize_address(value) -> str:
    """Looser address normalization for duplicate pairing."""
    if pd.isna(value):
        return ""
    text = str(value).lower()
    text = re.sub(r"\s+", " ", text)  # collapse whitespace
    text = text.strip()
    return text


def tag_work_order(base_text: str | NAType, dup_index: int, is_dup: bool) -> str | NAType:
    """Append _#NN only when a work order is duplicated."""
    if pd.isna(base_text):
        return pd.NA
    if not is_dup:
        return base_text
    return f"{base_text}_#{dup_index:02d}"


def normalize_label(label: str | float | int) -> str:
    """Collapse whitespace/newlines and lowercase for matching column names."""
    text = str(label)
    text = re.sub(r"\s+", " ", text)
    return text.strip().lower()


def normalize_work_code(value) -> tuple[str | NAType, str | NAType, str | None]:
    """
    Normalize a work code and infer its type (WO / WC).
    Returns (text_clean, key_base, key_type).
    - text_clean: original text stripped (or <NA>)
    - key_base : uppercase, whitespace removed, trailing '-WOxx' removed
    - key_type : 'WO' / 'WC' / None (if pattern not found)
    """
    if pd.isna(value):
        return pd.NA, pd.NA, None
    text = str(value).strip()
    text_clean = text if text else pd.NA
    compact = re.sub(r"\s+", "", text).upper()
    key_base = re.sub(r"-WO\d+$", "", compact)
    m = re.search(r"/W([OC])/", key_base)
    key_type = f"W{m.group(1)}" if m else None
    return text_clean if text_clean else pd.NA, key_base if text_clean else pd.NA, key_type


def normalize_package_value(value) -> str:
    """
    Map package to 7 classes: A/B/C/D/E/Piecemeal/OCS/Unknown.
    Rules:
      - If contains '+', take the part before '+' and match leading A-E+digits.
      - Else match leading A-E+digits.
      - Else if contains 'piecemeal' -> Piecemeal
      - Else if contains 'ocs' -> OCS
      - Else Unknown
    """
    if pd.isna(value):
        return "Unknown"
    text = str(value).strip()
    if not text:
        return "Unknown"
    main = text.split("+")[0].strip()
    main_up = main.upper().replace(" ", "")
    m = re.match(r"([ABCDE])\d*", main_up)
    if m:
        return m.group(1)
    text_up = text.upper()
    if "PIECEMEAL" in text_up:
        return "Piecemeal"
    if "OCS" in text_up:
        return "OCS"
    return "Unknown"


def extract_year_month_from_code(code: str | NAType) -> str | None:
    """
    Extract issuance year-month from work code, e.g., HG/WO/2303/1034 -> 2023-03.
    Looks for any 4-digit block; returns the first valid YYMM as 20YY-MM.
    """
    if pd.isna(code):
        return None
    text = str(code)
    nums = re.findall(r"(\d{4})", text)
    for num in nums:
        yy, mm = num[:2], num[2:]
        try:
            mm_int = int(mm)
        except ValueError:
            continue
        if 1 <= mm_int <= 12:
            return f"20{yy}-{mm_int:02d}"
    return None


def summarize_months(codes: pd.Series) -> str:
    """Summarize counts per YYYY-MM; returns '' if none."""
    counts: dict[str, int] = {}
    for code in codes.dropna():
        ym = extract_year_month_from_code(code)
        if ym:
            counts[ym] = counts.get(ym, 0) + 1
    if not counts:
        return ""
    parts = [f"{counts[k]} in {k}" for k in sorted(counts)]
    return "; ".join(parts)


def pick_code_series(df: pd.DataFrame, columns: list[str]) -> pd.Series:
    """Return first non-null code across given columns (order priority)."""
    for col in columns:
        if col in df.columns:
            series = df[col]
            if series.notna().any():
                return series
    return pd.Series([], dtype=object)


def find_header_row(raw_df: pd.DataFrame, must_have: list[str]) -> int:
    """Auto-detect header row by checking presence of required column labels."""
    for idx in range(min(20, len(raw_df))):
        row = raw_df.iloc[idx].dropna().astype(str).tolist()
        norm_row = [normalize_label(x) for x in row]
        if all(any(normalize_label(mh) == c for c in norm_row) for mh in must_have):
            return idx
    raise ValueError(f"Header row not found; expected columns: {must_have}")


def pick_column(columns: list[str], desired: str) -> str:
    """Find real column name matching desired (case/space-insensitive)."""
    norm_target = normalize_label(desired)
    for col in columns:
        if normalize_label(col) == norm_target:
            return col
    raise KeyError(f"Column '{desired}' not found in sheet: {columns}")


def combine_address_parts(row: pd.Series, col_names: list[str]) -> str:
    parts = []
    for name in col_names:
        val = row.get(name, pd.NA)
        if pd.isna(val):
            continue
        text = str(val).strip()
        if text:
            parts.append(text)
    return " ".join(parts)


def load_ops() -> tuple[pd.DataFrame, list[str]]:
    frames = []
    for zone, sheet_name in OPS_SHEETS.items():
        raw = pd.read_excel(OPS_FILE, sheet_name=sheet_name, header=None)
        header_row = find_header_row(raw, ["WO", "BLK", "STREET"])
        header = raw.iloc[header_row].tolist()
        data = raw.iloc[header_row + 1 :].copy().reset_index(drop=True)
        data.columns = header
        data = data.loc[:, ~pd.Index(data.columns).duplicated()]
        data = data.dropna(how="all", axis=0).dropna(how="all", axis=1)
        data["Zone"] = zone
        data["Sheet_name"] = sheet_name
        data["Row_in_sheet"] = header_row + 2 + data.index  # Excel row number (1-based)
        data["Source"] = "Ops"
        frames.append(data)
    if not frames:
        raise ValueError("No Ops sheets loaded")
    merged = pd.concat(frames, ignore_index=True)
    user_cols = [c for c in merged.columns if c not in {"Zone", "Sheet_name", "Row_in_sheet", "Source"}]
    return merged, user_cols


def load_sop() -> tuple[pd.DataFrame, list[str]]:
    frames = []
    for zone, sheet_name in SOP_SHEETS.items():
        raw = pd.read_excel(SOP_FILE, sheet_name=sheet_name, header=None)
        header_row = find_header_row(raw, ["works order no.", "address", "zone"])
        header = raw.iloc[header_row].tolist()
        data = raw.iloc[header_row + 1 :].copy().reset_index(drop=True)
        data.columns = header
        data = data.loc[:, ~pd.Index(data.columns).duplicated()]
        data = data.dropna(how="all", axis=0).dropna(how="all", axis=1)
        data["Zone"] = zone
        data["Sheet_name"] = sheet_name
        data["Row_in_sheet"] = header_row + 2 + data.index
        data["Source"] = "SOP"
        frames.append(data)
    if not frames:
        raise ValueError("No SOP sheets loaded")
    merged = pd.concat(frames, ignore_index=True)
    user_cols = [c for c in merged.columns if c not in {"Zone", "Sheet_name", "Row_in_sheet", "Source"}]
    return merged, user_cols


def prepare_ops(df: pd.DataFrame, wo_col: str, address_cols: list[str]) -> tuple[pd.DataFrame, list[str]]:
    """Clean Ops side: parse WO/WC, build address, duplicate flags."""
    user_cols = [c for c in df.columns if c not in {"Zone", "Sheet_name", "Row_in_sheet", "Source"}]
    df = df.copy()

    parsed = df[wo_col].apply(normalize_work_code)
    df["WO_text"] = parsed.apply(lambda x: x[0])
    df["WO_key"] = parsed.apply(lambda x: x[1])
    df["WO_type"] = parsed.apply(lambda x: x[2])

    # drop summary rows like "Total No of Works Order Completed :"
    df = df[~df["WO_text"].fillna("").str.lower().str.contains("total no of works order completed")].copy()

    df["Address_raw"] = df.apply(lambda r: combine_address_parts(r, address_cols), axis=1)
    df["Address_norm"] = df["Address_raw"].apply(normalize_address)

    # Package
    pkg_col = pick_column(list(df.columns), OPS_PACKAGE_COL)
    df["Package_raw"] = df[pkg_col]
    df["Package_std"] = df["Package_raw"].apply(normalize_package_value)
    df["Package_combined"] = df["Package_std"]

    df["Duplicate_count"] = df.groupby("WO_key", dropna=True)["WO_key"].transform("count")
    df["Duplicate_count"] = df["Duplicate_count"].fillna(0).astype(int)
    df["Is_duplicate"] = df["Duplicate_count"] > 1
    df["Dup_index"] = df.groupby("WO_key", dropna=False).cumcount() + 1
    df.loc[df["WO_key"].isna(), "Dup_index"] = pd.NA

    df["WO_with_suffix"] = df.apply(
        lambda row: tag_work_order(
            row["WO_text"],
            int(row["Dup_index"]) if pd.notna(row["Dup_index"]) else 0,
            row["Is_duplicate"],
        ),
        axis=1,
    )

    df["Zone_summary"] = df["Zone"]
    df["Source"] = "Ops"  # re-assert for safety
    return df, user_cols


def prepare_sop(
    df: pd.DataFrame,
    wo_col: str,
    wc_col: str | None,
    address_col: str,
) -> tuple[pd.DataFrame, list[str]]:
    """Clean SOP side: parse both WO and WC columns, build address, duplicate flags."""
    user_cols = [c for c in df.columns if c not in {"Zone", "Sheet_name", "Row_in_sheet", "Source"}]
    df = df.copy()

    parsed_wo = df[wo_col].apply(normalize_work_code)
    df["WO_text_WO"] = parsed_wo.apply(lambda x: x[0])
    df["WO_key_WO"] = parsed_wo.apply(lambda x: x[1])
    df["WO_type_WO"] = parsed_wo.apply(lambda x: x[2])

    if wc_col:
        parsed_wc = df[wc_col].apply(normalize_work_code)
        df["WO_text_WC"] = parsed_wc.apply(lambda x: x[0])
        df["WO_key_WC"] = parsed_wc.apply(lambda x: x[1])
        df["WO_type_WC"] = parsed_wc.apply(lambda x: x[2])
    else:
        df["WO_text_WC"] = pd.NA
        df["WO_key_WC"] = pd.NA
        df["WO_type_WC"] = None

    df["WO_text_preferred"] = df["WO_text_WO"].combine_first(df["WO_text_WC"])
    df["WO_key_preferred"] = df["WO_key_WO"].combine_first(df["WO_key_WC"])
    df["WO_type_preferred"] = df["WO_type_WO"]
    df.loc[df["WO_type_preferred"].isna(), "WO_type_preferred"] = df["WO_type_WC"]

    # drop rows with no WO/WC at all
    df = df[df["WO_key_preferred"].notna()].copy()

    df["Address_raw"] = df[address_col].apply(lambda v: as_text(v))
    df["Address_norm"] = df["Address_raw"].apply(normalize_address)

    # Package
    pkg_col = pick_column(list(df.columns), SOP_PACKAGE_COL)
    df["Package_raw"] = df[pkg_col]
    df["Package_std"] = df["Package_raw"].apply(normalize_package_value)
    df["Package_combined"] = df["Package_std"]

    df["Duplicate_count"] = df.groupby("WO_key_preferred", dropna=True)["WO_key_preferred"].transform("count")
    df["Duplicate_count"] = df["Duplicate_count"].fillna(0).astype(int)
    df["Is_duplicate"] = df["Duplicate_count"] > 1
    df["Dup_index"] = df.groupby("WO_key_preferred", dropna=False).cumcount() + 1
    df.loc[df["WO_key_preferred"].isna(), "Dup_index"] = pd.NA

    df["WO_with_suffix"] = df.apply(
        lambda row: tag_work_order(
            row["WO_text_preferred"],
            int(row["Dup_index"]) if pd.notna(row["Dup_index"]) else 0,
            row["Is_duplicate"],
        ),
        axis=1,
    )

    df["Zone_summary"] = df["Zone"]
    df["Source"] = "SOP"  # re-assert for safety
    return df, user_cols


def match_groups(
    ops_group: pd.DataFrame,
    sop_entries: list[dict],
    sop_df: pd.DataFrame,
) -> tuple[list[tuple[int, int, str, str | None]], list[int], list[int]]:
    """
    Pair rows within a single key.
    Priority order per Ops row:
      1) same type + same address
      2) same type
      3) cross type + same address
      4) cross type
    Returns:
      pairs: list of (ops_idx, sop_idx, method, sop_type_used)
      ops_only: leftover ops indices
      sop_only: leftover sop indices
    """
    pairs: list[tuple[int, int, str, str | None]] = []
    matched_ops: set[int] = set()
    matched_sop: set[int] = set()

    def available_entries():
        return [e for e in sop_entries if e["sop_idx"] not in matched_sop]

    for op_idx in ops_group.index:
        op_type = ops_group.at[op_idx, "WO_type"]
        op_addr = ops_group.at[op_idx, "Address_norm"]

        def pick(pred):
            for entry in available_entries():
                sop_idx = entry["sop_idx"]
                sop_type = entry.get("key_type")
                sop_addr = sop_df.at[sop_idx, "Address_norm"]
                if pred(sop_type, sop_addr):
                    return entry
            return None

        # 1) same type + same address (non-empty)
        chosen = pick(lambda st, sa: st == op_type and sa == op_addr and sa != "")
        method = "type+address"

        # 2) same type any
        if chosen is None:
            chosen = pick(lambda st, sa: st == op_type)
            method = "type-only"

        # 3) cross type + same address
        if chosen is None:
            chosen = pick(lambda st, sa: sa == op_addr and sa != "")
            method = "cross-type+address"

        # 4) cross type any
        if chosen is None:
            chosen = pick(lambda st, sa: True)
            method = "cross-type"

        if chosen:
            sop_idx = chosen["sop_idx"]
            sop_type = chosen.get("key_type")
            pairs.append((op_idx, sop_idx, method, sop_type))
            matched_ops.add(op_idx)
            matched_sop.add(sop_idx)

    ops_only = [idx for idx in ops_group.index if idx not in matched_ops]
    sop_only = list({entry["sop_idx"] for entry in sop_entries if entry["sop_idx"] not in matched_sop})
    return pairs, ops_only, sop_only


def build_matches(
    ops: pd.DataFrame,
    sop: pd.DataFrame,
    ops_user_cols: list[str],
    sop_user_cols: list[str],
) -> pd.DataFrame:
    """Create the final wide table with matched and unmatched rows."""
    results: list[dict] = []
    matched_ops: set[int] = set()
    matched_sop: set[int] = set()

    def append_row(op_idx: int | None, sop_idx: int | None, status: str, method: str, sop_type_used: str | None = None) -> None:
        row: dict = {
            "Match_status": status,
            "Pair_method": method,
            "Work_order_key": None,
            "Ops_index": None,
            "SOP_index": None,
            "WO_with_suffix_Ops": None,
            "WO_with_suffix_SOP": None,
            "WO_type_Ops": None,
            "WO_type_SOP": sop_type_used,
            "Package_std_Ops": None,
            "Package_std_SOP": None,
            "Package_match": None,
            "Package_combined": None,
            "Zone_Ops": None,
            "Zone_SOP": None,
            "Zone_summary": None,
            "Sheet_Ops": None,
            "Sheet_SOP": None,
            "Row_in_sheet_Ops": None,
            "Row_in_sheet_SOP": None,
            "Is_duplicate_Ops": None,
            "Is_duplicate_SOP": None,
        }

        if op_idx is not None:
            op_row = ops.loc[op_idx]
            row["Work_order_key"] = op_row["WO_key"] if row["Work_order_key"] is None else row["Work_order_key"]
            row["Ops_index"] = int(op_idx)
            row["WO_with_suffix_Ops"] = op_row["WO_with_suffix"]
            row["WO_type_Ops"] = op_row["WO_type"]
            row["Package_std_Ops"] = op_row["Package_std"]
            row["Zone_Ops"] = op_row["Zone"]
            row["Sheet_Ops"] = op_row["Sheet_name"]
            row["Row_in_sheet_Ops"] = int(op_row["Row_in_sheet"])
            row["Is_duplicate_Ops"] = bool(op_row["Is_duplicate"])
            for col in ops_user_cols:
                row[f"Ops::{col}"] = op_row[col]
        else:
            for col in ops_user_cols:
                row[f"Ops::{col}"] = None

        if sop_idx is not None:
            sop_row = sop.loc[sop_idx]
            if row["Work_order_key"] is None:
                row["Work_order_key"] = sop_row["WO_key_preferred"]
            row["SOP_index"] = int(sop_idx)
            row["WO_with_suffix_SOP"] = sop_row["WO_with_suffix"]
            if row["WO_type_SOP"] is None:
                row["WO_type_SOP"] = sop_type_used
            row["Package_std_SOP"] = sop_row["Package_std"]
            row["Zone_SOP"] = sop_row["Zone"]
            row["Sheet_SOP"] = sop_row["Sheet_name"]
            row["Row_in_sheet_SOP"] = int(sop_row["Row_in_sheet"])
            row["Is_duplicate_SOP"] = bool(sop_row["Is_duplicate"])
            for col in sop_user_cols:
                row[f"SOP::{col}"] = sop_row[col]
        else:
            for col in sop_user_cols:
                row[f"SOP::{col}"] = None

        # zone for summary: prefer Ops zone, fallback SOP
        row["Zone_summary"] = row["Zone_Ops"] if row["Zone_Ops"] else row["Zone_SOP"]

        # package match flag
        if row["Package_std_Ops"] and row["Package_std_SOP"]:
            row["Package_match"] = "Match" if row["Package_std_Ops"] == row["Package_std_SOP"] else "Mismatch"
        else:
            row["Package_match"] = "Missing"

        # unified package for counting (prefer non-Unknown Ops, else non-Unknown SOP, else Ops, else SOP)
        def pick_package(ops_pkg, sop_pkg):
            if ops_pkg and ops_pkg != "Unknown":
                return ops_pkg
            if sop_pkg and sop_pkg != "Unknown":
                return sop_pkg
            return ops_pkg if ops_pkg else sop_pkg

        row["Package_combined"] = pick_package(row["Package_std_Ops"], row["Package_std_SOP"]) or "Unknown"

        results.append(row)

    # Build key -> SOP entries (allow both WO/WC columns)
    sop_entries_by_key: dict[str, list[dict]] = {}
    sop_seen_tokens: set[tuple[str, int, str]] = set()
    for sop_idx, sop_row in sop.iterrows():
        for key_col, ktype in [("WO_key_WO", "WO"), ("WO_key_WC", "WC")]:
            key_val = sop_row.get(key_col)
            if pd.isna(key_val):
                continue
            token = (str(key_val), sop_idx, ktype)
            if token in sop_seen_tokens:
                continue
            sop_seen_tokens.add(token)
            sop_entries_by_key.setdefault(key_val, []).append(
                {"sop_idx": sop_idx, "key_type": ktype}
            )

    # Keys with real WO values on Ops
    ops_valid = ops[ops["WO_key"].notna()]
    all_keys = sorted(set(ops_valid["WO_key"]).union(set(sop_entries_by_key.keys())))

    for key in all_keys:
        ops_group = ops_valid[ops_valid["WO_key"] == key]
        sop_entries = [e for e in sop_entries_by_key.get(key, []) if e["sop_idx"] not in matched_sop]
        pairs, ops_only, sop_only = match_groups(ops_group, sop_entries, sop)
        for op_idx, sop_idx, method, sop_type in pairs:
            matched_ops.add(op_idx)
            matched_sop.add(sop_idx)
            append_row(op_idx, sop_idx, "Matched", method, sop_type_used=sop_type)
        for op_idx in ops_only:
            matched_ops.add(op_idx)
            append_row(op_idx, None, "Ops_only", "no SOP row")

    # Rows with missing WO are automatically only-side
    ops_missing = ops[ops["WO_key"].isna()]
    for op_idx in ops_missing.index:
        if op_idx not in matched_ops:
            matched_ops.add(op_idx)
            append_row(op_idx, None, "Ops_only", "missing work order")

    # SOP rows not matched anywhere -> SOP_only
    all_unmatched_sop = [idx for idx in sop.index if idx not in matched_sop]
    for sop_idx in all_unmatched_sop:
        append_row(None, sop_idx, "SOP_only", "no Ops row")

    final_df = pd.DataFrame(results)
    return final_df


def build_summary(final_df: pd.DataFrame, ops: pd.DataFrame, sop: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Return (coverage_by_zone, high_level_checks) for quick validation."""
    coverage_by_zone = (
        pd.concat(
            {
                "Ops_total": ops.groupby("Zone").size(),
                "SOP_total": sop.groupby("Zone").size(),
            },
            axis=1,
        )
        .fillna(0)
        .astype(int)
        .reset_index()
        .rename(columns={"index": "Zone"})
    )

    ops_final_counts = final_df.dropna(subset=["Ops_index"]).groupby("Zone_Ops").size()
    sop_final_counts = final_df.dropna(subset=["SOP_index"]).groupby("Zone_SOP").size()
    coverage_by_zone["Ops_in_final"] = coverage_by_zone["Zone"].map(ops_final_counts).fillna(0).astype(int)
    coverage_by_zone["SOP_in_final"] = coverage_by_zone["Zone"].map(sop_final_counts).fillna(0).astype(int)

    checks = [
        {
            "Check": "Matched pairs count",
            "Value": len(final_df[final_df["Match_status"] == "Matched"]),
        },
        {
            "Check": "Ops rows accounted for",
            "Value": final_df["Ops_index"].notna().sum(),
            "Expected": len(ops),
        },
        {
            "Check": "SOP rows accounted for",
            "Value": final_df["SOP_index"].notna().sum(),
            "Expected": len(sop),
        },
        {
            "Check": "Ops_only rows",
            "Value": len(final_df[final_df["Match_status"] == "Ops_only"]),
        },
        {
            "Check": "SOP_only rows",
            "Value": len(final_df[final_df["Match_status"] == "SOP_only"]),
        },
    ]
    high_level_checks = pd.DataFrame(checks)
    return coverage_by_zone, high_level_checks


def package_counts(df: pd.DataFrame, pkg_col: str) -> pd.Series:
    return (
        df[pkg_col]
        .value_counts()
        .reindex(PACKAGE_CATEGORIES, fill_value=0)
        .astype(int)
    )


def build_zone_package_summary(final_df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    """Per-zone package summary counting each侧按自身分区，避免跨区重复。"""
    summaries: dict[str, pd.DataFrame] = {}
    zones = sorted(set(final_df["Zone_Ops"].dropna()).union(set(final_df["Zone_SOP"].dropna())))
    for zone in zones:
        matched_same_zone = final_df[
            (final_df["Match_status"] == "Matched") &
            (final_df["Zone_Ops"] == zone) &
            (final_df["Zone_SOP"] == zone)
        ]
        ops_only = final_df[(final_df["Match_status"] == "Ops_only") & (final_df["Zone_Ops"] == zone)]
        sop_only = final_df[(final_df["Match_status"] == "SOP_only") & (final_df["Zone_SOP"] == zone)]

        # Totals per side (all rows that belong to the side's zone, including matched even跨区)
        ops_total_pkg = package_counts(final_df[final_df["Zone_Ops"] == zone], "Package_combined")
        sop_total_pkg = package_counts(final_df[final_df["Zone_SOP"] == zone], "Package_combined")

        matched_pkg = package_counts(matched_same_zone, "Package_combined")
        ops_only_pkg = package_counts(ops_only, "Package_combined")
        sop_only_pkg = package_counts(sop_only, "Package_combined")
        diff_pkg = (ops_total_pkg - sop_total_pkg).astype(int)

        rows = {}
        for pkg in PACKAGE_CATEGORIES:
            ops_only_rows = ops_only[ops_only["Package_combined"] == pkg]
            sop_only_rows = sop_only[sop_only["Package_combined"] == pkg]
            ops_codes = pick_code_series(ops_only_rows, ["Work_order_key", "WO_with_suffix_Ops", "WO_with_suffix_SOP"])
            sop_codes = pick_code_series(sop_only_rows, ["Work_order_key", "WO_with_suffix_SOP", "WO_with_suffix_Ops"])
            rows[pkg] = {
                "SOP_total": int(sop_total_pkg.get(pkg, 0)),
                "Ops_total": int(ops_total_pkg.get(pkg, 0)),
                "Difference": int(diff_pkg.get(pkg, 0)),
                "Matched": int(matched_pkg.get(pkg, 0)),
                "Only_in_Ops": int(ops_only_pkg.get(pkg, 0)),
                "Only_in_SOP": int(sop_only_pkg.get(pkg, 0)),
                "Only_in_Ops_by_month": summarize_months(ops_codes),
                "Only_in_SOP_by_month": summarize_months(sop_codes),
            }

        summary = pd.DataFrame.from_dict(rows, orient="index")
        summary.index.name = "Package"

        # Subtotal row
        subtotal = summary[["SOP_total", "Ops_total", "Difference", "Matched", "Only_in_Ops", "Only_in_SOP"]].sum()
        subtotal_ops_codes = pick_code_series(ops_only, ["Work_order_key", "WO_with_suffix_Ops", "WO_with_suffix_SOP"])
        subtotal_sop_codes = pick_code_series(sop_only, ["Work_order_key", "WO_with_suffix_SOP", "WO_with_suffix_Ops"])
        subtotal["Only_in_Ops_by_month"] = summarize_months(subtotal_ops_codes)
        subtotal["Only_in_SOP_by_month"] = summarize_months(subtotal_sop_codes)
        summary.loc["Subtotal"] = subtotal

        summaries[zone] = summary
    return summaries


def write_output(
    final_df: pd.DataFrame,
    ops: pd.DataFrame,
    sop: pd.DataFrame,
    ops_user_cols: list[str],
    sop_user_cols: list[str],
    coverage_by_zone: pd.DataFrame,
    high_level_checks: pd.DataFrame,
    zone_pkg_summaries: dict[str, pd.DataFrame],
    output_path: Path,
) -> None:
    """Save all views to Excel."""
    ops_order = ops_user_cols + [
        "WO_text",
        "WO_key",
        "WO_type",
        "WO_with_suffix",
        "Is_duplicate",
        "Duplicate_count",
        "Dup_index",
        "Package_raw",
        "Package_std",
        "Package_combined",
        "Address_raw",
        "Address_norm",
        "Zone",
        "Zone_summary",
        "Sheet_name",
        "Row_in_sheet",
    ]
    sop_order = sop_user_cols + [
        "WO_text_WO",
        "WO_key_WO",
        "WO_type_WO",
        "WO_text_WC",
        "WO_key_WC",
        "WO_type_WC",
        "WO_text_preferred",
        "WO_key_preferred",
        "WO_type_preferred",
        "WO_with_suffix",
        "Is_duplicate",
        "Duplicate_count",
        "Dup_index",
        "Package_raw",
        "Package_std",
        "Package_combined",
        "Address_raw",
        "Address_norm",
        "Zone",
        "Zone_summary",
        "Sheet_name",
        "Row_in_sheet",
    ]

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        final_df.to_excel(writer, sheet_name="Final_all", index=False)
        final_df[final_df["Match_status"] == "Matched"].to_excel(writer, sheet_name="Matched", index=False)
        final_df[final_df["Match_status"] == "Ops_only"].to_excel(writer, sheet_name="Ops_only", index=False)
        final_df[final_df["Match_status"] == "SOP_only"].to_excel(writer, sheet_name="SOP_only", index=False)
        for zone, summary in zone_pkg_summaries.items():
            summary.to_excel(writer, sheet_name=f"Summary_{zone}", index=True)
            final_df[(final_df["Match_status"] == "Ops_only") & (final_df["Zone_Ops"] == zone)].to_excel(
                writer, sheet_name=f"{zone}_only_Ops", index=False
            )
            final_df[(final_df["Match_status"] == "SOP_only") & (final_df["Zone_SOP"] == zone)].to_excel(
                writer, sheet_name=f"{zone}_only_SOP", index=False
            )
        ops[ops_order].to_excel(writer, sheet_name="Ops_with_flags", index=False)
        sop[sop_order].to_excel(writer, sheet_name="SOP_with_flags", index=False)
        ops[ops["Is_duplicate"]].to_excel(writer, sheet_name="Dup_Ops", index=False)
        sop[sop["Is_duplicate"]].to_excel(writer, sheet_name="Dup_SOP", index=False)
        coverage_by_zone.to_excel(writer, sheet_name="Zone_totals", index=False)
        high_level_checks.to_excel(writer, sheet_name="Checks", index=False)


def main() -> None:
    # 1) Read all sheets (auto-detect header rows)
    ops_raw, ops_user_cols = load_ops()
    sop_raw, sop_user_cols = load_sop()

    # Map configured column names to actual sheet names (tolerant to whitespace/newlines)
    ops_wo_col = pick_column(list(ops_raw.columns), OPS_WO_COL)
    ops_addr_cols = [pick_column(list(ops_raw.columns), col) for col in OPS_ADDRESS_PARTS if col]

    sop_wo_col = pick_column(list(sop_raw.columns), SOP_WO_COL)
    try:
        sop_wc_col = pick_column(list(sop_raw.columns), SOP_WC_COL)
    except KeyError:
        sop_wc_col = None
    sop_addr_col = pick_column(list(sop_raw.columns), SOP_ADDR_COL)

    # 2) Prepare (clean WO/WC, flag duplicates, add suffixes)
    ops_prepped, ops_user_cols = prepare_ops(ops_raw, ops_wo_col, ops_addr_cols)
    sop_prepped, sop_user_cols = prepare_sop(sop_raw, sop_wo_col, sop_wc_col, sop_addr_col)

    # 3) Match with address-first logic
    final_df = build_matches(ops_prepped, sop_prepped, ops_user_cols, sop_user_cols)

    # 4) Quick validations
    coverage_by_zone, high_level_checks = build_summary(final_df, ops_prepped, sop_prepped)
    zone_pkg_summaries = build_zone_package_summary(final_df)

    # 5) Write Excel
    try:
        write_output(
            final_df,
            ops_prepped,
            sop_prepped,
            ops_user_cols,
            sop_user_cols,
            coverage_by_zone,
            high_level_checks,
            zone_pkg_summaries,
            OUTPUT_FILE,
        )
        final_path = OUTPUT_FILE
    except PermissionError:
        alt_path = OUTPUT_FILE.with_name(OUTPUT_FILE.stem + "_new" + OUTPUT_FILE.suffix)
        write_output(
            final_df,
            ops_prepped,
            sop_prepped,
            ops_user_cols,
            sop_user_cols,
            coverage_by_zone,
            high_level_checks,
            zone_pkg_summaries,
            alt_path,
        )
        final_path = alt_path
        print(f"Warning: original file in use, wrote to: {alt_path}")

    # 6) Print console hints
    print("Output:", final_path.resolve())
    print("\n== Zone totals ==")
    print(coverage_by_zone.to_string(index=False))
    print("\n== Checks ==")
    print(high_level_checks.to_string(index=False))
    print("\nTips:")
    print("- Matched rows are 1-to-1; duplicates are numbered with _#01/_#02.")
    print("- Address match is prioritized; remaining duplicates pair by row order.")
    print("- Ops_only and SOP_only sheets list untouched rows for investigation.")


if __name__ == "__main__":
    main()
