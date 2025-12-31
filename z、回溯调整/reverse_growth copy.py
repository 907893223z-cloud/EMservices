"""
逆生长 - 从 target.xlsx 的 WO 列表回溯 original.xlsx 并汇总输出。

按用户描述的步骤实现（Zone 2 / Zone 4 分开处理）：
1) 读取 `target table\\target.xlsx` 的 `SOP_Z2_tgt` / `SOP_Z4_tgt`，取列 `Clean_WO_SOP`
2) 用 Clean_WO_SOP 匹配 `original table\\original.xlsx` 的 `SOP_Z2_Ori` / `SOP_Z4_Ori`
   - 命中 `Works Order No.` 或 `Works Costing No.` 的 SOP 行标记为 `SOP_Only`
   - 其余 SOP 行标记为 `Matched`（并写入输出）
3) 对 `Matched` 的 SOP 行，按 `Works Order No.` / `Works Costing No.` 去匹配 Ops 表 `WO`
   - 命中的 Ops 信息写入 `_Ops` 后缀列
4) Ops 表中未被任何 `Matched` 命中的行标记为 `Ops_only` 并写入输出
5) 输出结果按：Zone -> combined package -> (Matched, SOP_Only, Ops_only) 排序（状态列在首列）
6) 输出新增 `Package_combined` 列及 `map` sheet（用于统计/公式）

红线：不改动原始表内容；输出中来自源表的值直接拷贝（保留单元格数值类型/日期类型），仅增加状态列/combined/ops 列与 map 表。
"""

from __future__ import annotations

import argparse
import dataclasses
import datetime as _dt
import os
import re
from collections import defaultdict
from typing import Any, Dict, Iterable, List, Mapping, Optional, Sequence, Tuple

import openpyxl


STATUS_COLUMN_NAME_DEFAULT = "Ops_SOP_status"
COMBINED_PACKAGE_HEADER = "Package_combined"

# SOP 输出列：以 Zone2 的 SOP 表头为基准（不含 S/N，保留原始换行/空格）
SOP_OUTPUT_HEADERS: List[str] = [
    "S/N",
    "Work Costing No.",
    "Work Order No.",
    "Work Order\nApproval Date",
    "Work Order\nCommencement  Date",
    "Work Order\nTarget\nCompletion Date",
    " \nAmount\n ",
    "GST",
    "Total Amt",
    "BO",
    "ADDRESS",
    "PACKAGE",
    "Work\nCompletion Date",
    "Work\nCompletion Document Submission Date (1st) to HDB \n",
    "Work\nCompletion Document Submission Date (Final) to HDB \n",
    "HDB Tax Invoice\n(BCI No./Date)",
    "HDB Remittance Advice\n(IBG Ref No./Date)",
    "\nReceived \nAmount from HDB\n(before GST)\n",
    "Date of Payment Received\n(Finance-Jayce)\nEmail Date",
    "Aik San\nTax Invoice\n",
    "Payment Amount\n   to Aik San\n(Less 2.5%)  \n(Less 50% For MA Fees WEF\n1 Jun 25)\n(Before GST)",
    "EM INVOICE",
    "PAID AIK SAN\n(FA-CM)",
    "2.5% \nOnly MA Fees at 50%",
]

# Ops 输出列：加 `_Ops` 后缀避免与 SOP 列名冲突（例如 Target Completion Date / BO / PACKAGE）
OPS_OUTPUT_HEADERS: List[str] = [
    "WO_Ops",
    "Target Completion Date_Ops",
    "BO_Ops",
    "BLK_Ops",
    "STREET_Ops",
    "UNIT_Ops",
    "ROOM_Ops",
    "PACKAGE_Ops",
    "REMARKS_Ops",
]

# Ops 输出列 -> 源表列名映射
OPS_SOURCE_HEADERS: Dict[str, str] = {
    "WO_Ops": "WO",
    "Target Completion Date_Ops": "Target Completion Date",
    "BO_Ops": "BO",
    "BLK_Ops": "BLK",
    "STREET_Ops": "STREET",
    "UNIT_Ops": "UNIT",
    "ROOM_Ops": "ROOM",
    "PACKAGE_Ops": "PACKAGE",
    "REMARKS_Ops": "REMARKS",
}
# 包顺序：combined package 仅 7 类（A/B/C/D/E/Piecemeal/OCS）。
DEFAULT_PACKAGE_ORDER: List[str] = [
    "A",
    "B",
    "C",
    "D",
    "E",
    "Piecemeal",
    "OCS",
]

MAP_SHEET_NAME_DEFAULT = "map"
MAP_SEQ_HEADER = "Seq"
STATUS_ORDER = ["Matched", "SOP_Only", "Ops_only"]
STATUS_SUMMARY_LABEL = {"Matched": "match", "SOP_Only": "sop", "Ops_only": "ops"}
UNKNOWN_PACKAGE_LABEL = "Unknown"


@dataclasses.dataclass(frozen=True)
class ZoneConfig:
    zone_number: int
    target_sheet: str
    sop_sheet: str
    ops_sheet: str


ZONE_CONFIGS: List[ZoneConfig] = [
    ZoneConfig(zone_number=2, target_sheet="SOP_Z2_tgt", sop_sheet="SOP_Z2_Ori", ops_sheet="Ops_Z2_Ori"),
    ZoneConfig(zone_number=4, target_sheet="SOP_Z4_tgt", sop_sheet="SOP_Z4_Ori", ops_sheet="Ops_Z4_Ori"),
]


def _normalize_key(value: Any) -> Optional[str]:
    """
    用于匹配 WO / WC：内部做轻量规范化（不影响输出内容）。
    - 去掉首尾空格
    - 数字 123.0 -> "123"
    - 统一大写（WO 通常大小写不敏感）
    """

    if value is None:
        return None

    if isinstance(value, bool):
        return str(value).upper()

    if isinstance(value, int):
        return str(value).strip().upper()

    if isinstance(value, float):
        if value.is_integer():
            return str(int(value)).strip().upper()
        return str(value).strip().upper()

    if isinstance(value, (_dt.date, _dt.datetime)):
        return str(value).strip().upper()

    text = str(value).strip()
    if not text:
        return None

    if re.fullmatch(r"\d+\.0", text):
        text = text[:-2]

    return text.upper()


def _trim_trailing_nones(values: Sequence[Any]) -> List[Any]:
    end = len(values)
    while end > 0 and values[end - 1] is None:
        end -= 1
    return list(values[:end])


def _normalize_header_text(value: Any) -> Optional[str]:
    if value is None:
        return None
    text = str(value)
    if not text:
        return None
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    return text.strip()


def _find_header_row(ws: "openpyxl.worksheet.worksheet.Worksheet", required_headers: Sequence[str]) -> int:
    """
    在工作表的前 50 行里寻找表头行（包含 required_headers 的那一行）。
    """

    required = {value for value in (_normalize_header_text(h) for h in required_headers) if value}
    for row_idx in range(1, 51):
        row_values = [cell.value for cell in next(ws.iter_rows(min_row=row_idx, max_row=row_idx))]
        row_values = _trim_trailing_nones(row_values)
        row_values = [value for value in (_normalize_header_text(v) for v in row_values) if value]
        if not row_values:
            continue
        if required.issubset(set(row_values)):
            return row_idx
    raise ValueError(f"在工作表 {ws.title!r} 的前 50 行未找到表头：{sorted(required)}")


def _build_header_map(ws: "openpyxl.worksheet.worksheet.Worksheet", header_row: int) -> Dict[str, int]:
    """
    返回：header 文本 -> 1-based 列号
    """

    headers = [cell.value for cell in next(ws.iter_rows(min_row=header_row, max_row=header_row))]
    headers = _trim_trailing_nones(headers)
    mapping: Dict[str, int] = {}
    for idx, name in enumerate(headers, start=1):
        if name is None or name == "":
            continue
        raw = str(name)
        mapping.setdefault(raw, idx)
        normalized = _normalize_header_text(raw)
        if normalized and normalized not in mapping:
            mapping[normalized] = idx
    return mapping


def _iter_rows_by_needed_headers(
    ws: "openpyxl.worksheet.worksheet.Worksheet",
    header_row: int,
    header_map: Mapping[str, int],
    needed_headers: Sequence[str],
) -> Iterable[Tuple[int, Dict[str, "openpyxl.cell.cell.Cell"]]]:
    """
    迭代数据行（表头下一行开始），每行返回：
    - Excel 行号（1-based）
    - {header: cell}，仅包含 needed_headers
    """

    needed_cols: List[int] = []
    col_to_header: Dict[int, str] = {}
    for header in needed_headers:
        col = header_map.get(header)
        if col is None:
            normalized = _normalize_header_text(header)
            col = header_map.get(normalized) if normalized else None
        if col is None:
            raise ValueError(f"工作表 {ws.title!r} 缺少列：{header!r}")
        needed_cols.append(col)
        col_to_header[col] = header

    min_col = min(needed_cols)
    max_col = max(needed_cols)

    for row in ws.iter_rows(min_row=header_row + 1, max_row=ws.max_row, min_col=min_col, max_col=max_col):
        if all(cell.value is None for cell in row):
            continue

        row_idx = row[0].row
        by_header: Dict[str, openpyxl.cell.cell.Cell] = {}
        for offset, cell in enumerate(row):
            # read_only=True 时，空单元格可能是 EmptyCell（不一定有 .column / .col_idx）
            col_number = min_col + offset
            header = col_to_header.get(col_number)
            if header is not None:
                by_header[header] = cell
        yield row_idx, by_header


def _cell_payload(cell: Optional["openpyxl.cell.cell.Cell"]) -> Tuple[Any, Optional[str]]:
    """
    返回 (value, number_format)。用于把源表的单元格内容原样写入输出。
    """

    if cell is None:
        return None, None
    return cell.value, getattr(cell, "number_format", None)


def _classify_package_text(value: Any) -> Optional[str]:
    """
    将单元格文本归类到 A/B/C/D/E/Piecemeal/OCS 之一。
    """

    if value is None:
        return None

    text = str(value).strip()
    if not text:
        return None

    if "+" in text:
        prefix = text.split("+", 1)[0].strip()
        match = re.search(r"[A-E]", prefix, re.IGNORECASE)
        if match:
            return match.group(0).upper()

    if re.fullmatch(r"[A-E][0-9]?", text.strip(), re.IGNORECASE):
        return text.strip()[0].upper()

    upper = text.upper()
    if "PIECEMEAL" in upper:
        return "Piecemeal"
    if "OCS" in upper:
        return "OCS"

    return None


def _combined_package_value(sop_value: Any, ops_value: Any) -> Optional[str]:
    sop_pkg = _classify_package_text(sop_value)
    ops_pkg = _classify_package_text(ops_value)

    if sop_pkg and not ops_pkg:
        return sop_pkg
    if ops_pkg and not sop_pkg:
        return ops_pkg
    if sop_pkg and ops_pkg:
        return sop_pkg if sop_pkg == ops_pkg else ops_pkg
    return None


def _make_output_headers(status_column_name: str) -> List[str]:
    """
    输出列：状态列(首列) + SOP 列 + combined package + Ops 列
    """

    headers: List[str] = [status_column_name]
    for header in SOP_OUTPUT_HEADERS:
        headers.append(header)
        if header == "PACKAGE":
            headers.append(COMBINED_PACKAGE_HEADER)
    headers.extend(OPS_OUTPUT_HEADERS)
    return headers


def _build_sop_payload(sop_cells: Mapping[str, "openpyxl.cell.cell.Cell"]) -> Dict[str, Tuple[Any, Optional[str]]]:
    return {header: _cell_payload(sop_cells.get(header)) for header in SOP_OUTPUT_HEADERS}


def _build_empty_sop_payload() -> Dict[str, Tuple[Any, Optional[str]]]:
    return {header: (None, None) for header in SOP_OUTPUT_HEADERS}


def _build_ops_payload(
    ops_cells: Optional[Mapping[str, "openpyxl.cell.cell.Cell"]],
) -> Dict[str, Tuple[Any, Optional[str]]]:
    payload: Dict[str, Tuple[Any, Optional[str]]] = {}
    for out_header in OPS_OUTPUT_HEADERS:
        if ops_cells is None:
            payload[out_header] = (None, None)
            continue
        source_header = OPS_SOURCE_HEADERS.get(out_header)
        payload[out_header] = _cell_payload(ops_cells.get(source_header)) if source_header else (None, None)
    return payload


def _coerce_zone_value(value: Any) -> Any:
    if value is None:
        return None
    try:
        return int(value)
    except Exception:
        return value


def _map_package_key(value: Any) -> str:
    if value is None:
        return UNKNOWN_PACKAGE_LABEL
    text = str(value).strip()
    return text if text else UNKNOWN_PACKAGE_LABEL


def _build_map_rows(
    rows: Sequence[Mapping[str, Tuple[Any, Optional[str]]]],
    output_headers: Sequence[str],
    status_column_name: str,
    package_order: Sequence[str],
    zone_order: Sequence[int],
) -> List[Dict[str, Tuple[Any, Optional[str]]]]:
    groups: Dict[Any, Dict[str, Dict[str, List[Mapping[str, Tuple[Any, Optional[str]]]]]]] = defaultdict(
        lambda: defaultdict(lambda: defaultdict(list))
    )

    for payload in rows:
        zone_value = _coerce_zone_value(payload.get("Zone", (None, None))[0])
        package_value = _combined_package_for_sort(payload)
        package_key = _map_package_key(package_value)
        status_value = str(payload.get(status_column_name, ("", None))[0])
        groups[zone_value][package_key][status_value].append(payload)

    extra_packages = sorted(
        {
            pkg
            for zone_packages in groups.values()
            for pkg in zone_packages.keys()
            if pkg not in package_order
        }
    )
    package_sequence = list(package_order) + extra_packages

    zone_sequence = list(zone_order)
    for zone in sorted(groups.keys()):
        if zone not in zone_sequence:
            zone_sequence.append(zone)

    map_rows: List[Dict[str, Tuple[Any, Optional[str]]]] = []
    total_groups = len(zone_sequence) * len(package_sequence)
    group_index = 0

    for zone in zone_sequence:
        for package in package_sequence:
            group_index += 1
            for status in STATUS_ORDER:
                label_text = f"zone {zone} package {package} - {status}"
                map_rows.append({MAP_SEQ_HEADER: (label_text, None)})

                segment_rows = groups.get(zone, {}).get(package, {}).get(status, [])
                for idx, payload in enumerate(segment_rows, start=1):
                    row_payload: Dict[str, Tuple[Any, Optional[str]]] = {MAP_SEQ_HEADER: (idx, None)}
                    for header in output_headers:
                        row_payload[header] = payload.get(header, (None, None))
                    map_rows.append(row_payload)

                summary_label = STATUS_SUMMARY_LABEL.get(status, status.lower())
                summary_text = f"sum of package {package} in {summary_label} = {len(segment_rows)}"
                map_rows.append({MAP_SEQ_HEADER: (summary_text, None)})

            if group_index < total_groups:
                map_rows.append({MAP_SEQ_HEADER: ("进入下一个package区段", None)})
                map_rows.append({})

    return map_rows


def _package_sort_key(package: Any, order_map: Mapping[str, int]) -> Tuple[int, str]:
    if package is None:
        return (10_000, "")
    package_str = str(package).strip()
    if not package_str:
        return (10_000, "")
    return (order_map.get(package_str, 9_999), package_str)


def _combined_package_for_sort(payload: Mapping[str, Tuple[Any, Optional[str]]]) -> Any:
    combined_value = payload.get(COMBINED_PACKAGE_HEADER, (None, None))[0]
    if combined_value is not None and str(combined_value).strip() != "":
        return combined_value
    return payload.get("PACKAGE", (None, None))[0]


def _status_rank(status: str) -> int:
    ranks = {"Matched": 0, "SOP_Only": 1, "Ops_only": 2}
    return ranks.get(status, 99)


def _read_target_clean_wos(
    wb_target: "openpyxl.Workbook", sheet_name: str, clean_wo_header: str = "Clean_WO_SOP"
) -> List[Any]:
    ws = wb_target[sheet_name]
    header_row = _find_header_row(ws, required_headers=[clean_wo_header])
    header_map = _build_header_map(ws, header_row)
    clean_col = header_map[clean_wo_header]
    values: List[Any] = []
    for row in ws.iter_rows(min_row=header_row + 1, max_row=ws.max_row, min_col=clean_col, max_col=clean_col):
        v = row[0].value
        if v is None or v == "":
            continue
        values.append(v)
    return values


def _index_ops_rows(
    wb_original: "openpyxl.Workbook", sheet_name: str
) -> Tuple[
    List[Tuple[int, Dict[str, openpyxl.cell.cell.Cell]]],
    Dict[str, List[Tuple[int, Dict[str, openpyxl.cell.cell.Cell]]]],
]:
    """
    返回：
    - ops_rows: [(row_idx, cells_by_header)]
    - ops_index: normalized WO -> list of (row_idx, cells_by_header)
    """

    ws = wb_original[sheet_name]
    header_row = _find_header_row(ws, required_headers=["WO", "PACKAGE"])
    header_map = _build_header_map(ws, header_row)

    needed = ["WO", "Target Completion Date", "BO", "BLK", "STREET", "UNIT", "ROOM", "PACKAGE"]
    has_remarks = "REMARKS" in header_map  # Zone4 的 Ops 表可能没有该列（当前文件确实没有表头）
    if has_remarks:
        needed.append("REMARKS")

    ops_rows = list(_iter_rows_by_needed_headers(ws, header_row, header_map, needed))

    ops_index: Dict[str, List[Tuple[int, Dict[str, openpyxl.cell.cell.Cell]]]] = defaultdict(list)
    for row_idx, cells in ops_rows:
        key = _normalize_key(cells.get("WO").value if cells.get("WO") else None)
        if key is None:
            continue
        ops_index[key].append((row_idx, cells))
    return ops_rows, ops_index


def _build_zone_output_rows(
    cfg: ZoneConfig,
    wb_target: "openpyxl.Workbook",
    wb_original: "openpyxl.Workbook",
    *,
    status_column_name: str,
    explode_ops_matches: bool,
    package_order_map: Mapping[str, int],
) -> Tuple[List[Dict[str, Tuple[Any, Optional[str]]]], Dict[str, Any]]:
    """
    为单个 zone 生成输出行。

    返回：
    - output_rows: List[ {output_header: (value, number_format)} ]
    - stats: 汇总信息（用于控制台输出）
    """

    # 1) target clean WO list
    clean_wos_raw = _read_target_clean_wos(wb_target, cfg.target_sheet, clean_wo_header="Clean_WO_SOP")
    clean_wos_norm = [_normalize_key(v) for v in clean_wos_raw]
    clean_wos_set = {v for v in clean_wos_norm if v is not None}

    # 2) SOP rows (SOP_Only / Matched)
    ws_sop = wb_original[cfg.sop_sheet]
    sop_header_row = _find_header_row(ws_sop, required_headers=["Work Order No.", "Work Costing No.", "PACKAGE"])
    sop_header_map = _build_header_map(ws_sop, sop_header_row)
    sop_rows = list(_iter_rows_by_needed_headers(ws_sop, sop_header_row, sop_header_map, SOP_OUTPUT_HEADERS))

    sop_only_rows: List[Tuple[int, Dict[str, openpyxl.cell.cell.Cell]]] = []
    matched_sop_rows: List[Tuple[int, Dict[str, openpyxl.cell.cell.Cell]]] = []

    matched_target_keys: set[str] = set()
    for _row_idx, cells in sop_rows:
        wo_key = _normalize_key(cells.get("Work Order No.").value if cells.get("Work Order No.") else None)
        wc_key = _normalize_key(cells.get("Work Costing No.").value if cells.get("Work Costing No.") else None)
        is_sop_only = (wo_key in clean_wos_set) or (wc_key in clean_wos_set)

        if is_sop_only:
            sop_only_rows.append((_row_idx, cells))
            if wo_key is not None and wo_key in clean_wos_set:
                matched_target_keys.add(wo_key)
            if wc_key is not None and wc_key in clean_wos_set:
                matched_target_keys.add(wc_key)
        else:
            matched_sop_rows.append((_row_idx, cells))

    target_not_found = [
        raw
        for raw, key in zip(clean_wos_raw, clean_wos_norm)
        if key is not None and key not in matched_target_keys
    ]

    # 3) Ops index
    ops_rows, ops_index = _index_ops_rows(wb_original, cfg.ops_sheet)
    matched_ops_row_ids: set[int] = set()

    output_rows: List[Dict[str, Tuple[Any, Optional[str]]]] = []

    def add_sop_row(
        sop_cells: Dict[str, openpyxl.cell.cell.Cell],
        status: str,
        ops_cells: Optional[Dict[str, openpyxl.cell.cell.Cell]] = None,
    ) -> None:
        out: Dict[str, Tuple[Any, Optional[str]]] = _build_sop_payload(sop_cells)
        if "Zone" not in out or out["Zone"][0] in (None, ""):
            out["Zone"] = (cfg.zone_number, None)
        sop_pkg_value = sop_cells.get("PACKAGE").value if sop_cells.get("PACKAGE") else None
        ops_pkg_value = ops_cells.get("PACKAGE").value if ops_cells and ops_cells.get("PACKAGE") else None
        out[COMBINED_PACKAGE_HEADER] = (_combined_package_value(sop_pkg_value, ops_pkg_value), None)
        out[status_column_name] = (status, None)
        out.update(_build_ops_payload(ops_cells))
        output_rows.append(out)

    # SOP_Only：直接写出（不去匹配 Ops）
    for _row_idx, cells in sop_only_rows:
        add_sop_row(cells, status="SOP_Only", ops_cells=None)

    # Matched：去匹配 Ops，写入 ops 字段
    matched_without_ops = 0
    for _row_idx, cells in matched_sop_rows:
        wo_key = _normalize_key(cells.get("Work Order No.").value if cells.get("Work Order No.") else None)
        wc_key = _normalize_key(cells.get("Work Costing No.").value if cells.get("Work Costing No.") else None)

        candidate_ops: List[Tuple[int, Dict[str, openpyxl.cell.cell.Cell]]] = []
        if wo_key is not None and wo_key in ops_index:
            candidate_ops.extend(ops_index[wo_key])
        if wc_key is not None and wc_key in ops_index and wc_key != wo_key:
            candidate_ops.extend(ops_index[wc_key])

        # 如同一行因 wo/wc 两次命中而重复，按 row_id 去重
        seen_row_ids: set[int] = set()
        unique_ops: List[Tuple[int, Dict[str, openpyxl.cell.cell.Cell]]] = []
        for ops_row_id, ops_cells in candidate_ops:
            if ops_row_id in seen_row_ids:
                continue
            seen_row_ids.add(ops_row_id)
            unique_ops.append((ops_row_id, ops_cells))

        if not unique_ops:
            matched_without_ops += 1
            add_sop_row(cells, status="Matched", ops_cells=None)
            continue

        if explode_ops_matches:
            for ops_row_id, ops_cells in unique_ops:
                matched_ops_row_ids.add(ops_row_id)
                add_sop_row(cells, status="Matched", ops_cells=ops_cells)
        else:
            ops_row_id, ops_cells = unique_ops[0]
            matched_ops_row_ids.add(ops_row_id)
            add_sop_row(cells, status="Matched", ops_cells=ops_cells)

    # Ops_only：严格按步骤 6，仅排除被 Matched 使用过的 Ops 行
    # 即使 Ops 行能匹配 SOP_Only，也仍归入 Ops_only
    for ops_row_id, ops_cells in ops_rows:
        if ops_row_id in matched_ops_row_ids:
            continue

        out: Dict[str, Tuple[Any, Optional[str]]] = _build_empty_sop_payload()
        out["Zone"] = (cfg.zone_number, None)
        out["PACKAGE"] = _cell_payload(ops_cells.get("PACKAGE"))
        out[COMBINED_PACKAGE_HEADER] = (_combined_package_value(None, ops_cells.get("PACKAGE").value if ops_cells.get("PACKAGE") else None), None)
        out[status_column_name] = ("Ops_only", None)
        out.update(_build_ops_payload(ops_cells))
        output_rows.append(out)

    # 排序（按步骤 8）
    def row_sort_key(payload: Mapping[str, Tuple[Any, Optional[str]]], stable_index: int) -> Tuple[int, Tuple[int, str], int, int]:
        zone_val = payload.get("Zone", (cfg.zone_number, None))[0]
        try:
            zone_int = int(zone_val)
        except Exception:
            zone_int = cfg.zone_number

        package_val = _combined_package_for_sort(payload)
        package_key = _package_sort_key(package_val, package_order_map)

        status_val = str(payload.get(status_column_name, ("", None))[0])
        status_key = _status_rank(status_val)

        return (zone_int, package_key, status_key, stable_index)

    output_rows = [
        row
        for row, _ in sorted(
            ((row, idx) for idx, row in enumerate(output_rows)),
            key=lambda pair: row_sort_key(pair[0], pair[1]),
        )
    ]

    stats = {
        "zone": cfg.zone_number,
        "target_clean_wo_total": len(clean_wos_raw),
        "target_clean_wo_not_found_in_sop": len(target_not_found),
        "sop_total_rows": len(sop_rows),
        "sop_only_rows": len(sop_only_rows),
        "matched_sop_rows": len(matched_sop_rows),
        "matched_sop_without_ops": matched_without_ops,
        "ops_total_rows": len(ops_rows),
        "ops_used_rows": len(matched_ops_row_ids),
        "ops_only_rows": len(ops_rows) - len(matched_ops_row_ids),
    }
    return output_rows, stats


def _write_output_xlsx(
    output_path: str,
    output_sheet_name: str,
    output_headers: Sequence[str],
    rows: Sequence[Mapping[str, Tuple[Any, Optional[str]]]],
    *,
    map_sheet_name: str,
    status_column_name: str,
    package_order: Sequence[str],
    zone_order: Sequence[int],
) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = output_sheet_name

    for col_idx, header in enumerate(output_headers, start=1):
        ws.cell(row=1, column=col_idx, value=header)

    for row_idx, payload in enumerate(rows, start=2):
        for col_idx, header in enumerate(output_headers, start=1):
            value, number_format = payload.get(header, (None, None))
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            if number_format:
                cell.number_format = number_format

    ws.freeze_panes = "A2"

    map_ws = wb.create_sheet(map_sheet_name)
    map_headers = [MAP_SEQ_HEADER, *output_headers]
    for col_idx, header in enumerate(map_headers, start=1):
        map_ws.cell(row=1, column=col_idx, value=header)

    map_rows = _build_map_rows(rows, output_headers, status_column_name, package_order, zone_order)
    for row_idx, payload in enumerate(map_rows, start=2):
        for col_idx, header in enumerate(map_headers, start=1):
            value, number_format = payload.get(header, (None, None))
            cell = map_ws.cell(row=row_idx, column=col_idx, value=value)
            if number_format:
                cell.number_format = number_format

    map_ws.freeze_panes = "A2"
    wb.save(output_path)


def _parse_package_order_arg(package_order_arg: Optional[str]) -> List[str]:
    if not package_order_arg:
        return DEFAULT_PACKAGE_ORDER
    parts = [p.strip() for p in package_order_arg.split(",")]
    return [p for p in parts if p]


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="生成“逆生长”汇总表（SOP/Ops 回溯匹配）。")
    parser.add_argument(
        "--workdir",
        default=r"C:\Users\RichardZuoYueming\Desktop\Working_逆生长",
        help="工作目录（包含 target table / original table 两个子目录）",
    )
    parser.add_argument("--target-xlsx", default=None, help="target.xlsx 路径（默认：<workdir>\\target table\\target.xlsx）")
    parser.add_argument(
        "--original-xlsx",
        default=None,
        help="original.xlsx 路径（默认：<workdir>\\original table\\original.xlsx）",
    )
    parser.add_argument("--output-xlsx", default=None, help="输出 xlsx 路径（默认：<workdir>\\target table\\逆生长.xlsx）")
    parser.add_argument("--output-sheet", default="逆生长", help="输出 sheet 名称")
    parser.add_argument("--map-sheet", default=MAP_SHEET_NAME_DEFAULT, help="map sheet 名称")
    parser.add_argument(
        "--status-column",
        default=STATUS_COLUMN_NAME_DEFAULT,
        help="状态列列名（写入 Matched/SOP_Only/Ops_only，且作为输出首列）",
    )
    parser.add_argument(
        "--ops-join",
        choices=["explode", "first"],
        default="explode",
        help="Matched SOP 行命中多条 Ops 时：explode=逐条展开；first=仅取第一条",
    )
    parser.add_argument(
        "--package-order",
        default=None,
        help="自定义 package 排序（逗号分隔），例如：A,B,C,D,E,Piecemeal,OCS",
    )

    args = parser.parse_args(list(argv) if argv is not None else None)

    workdir = os.path.abspath(args.workdir)
    target_xlsx = args.target_xlsx or os.path.join(workdir, "target table", "target.xlsx")
    original_xlsx = args.original_xlsx or os.path.join(workdir, "original table", "original.xlsx")
    output_xlsx = args.output_xlsx or os.path.join(workdir, "target table", "逆生长.xlsx")

    explode_ops_matches = args.ops_join == "explode"
    package_order = _parse_package_order_arg(args.package_order)
    package_order_map = {name: idx for idx, name in enumerate(package_order)}
    output_headers = _make_output_headers(args.status_column)

    wb_target = openpyxl.load_workbook(target_xlsx, read_only=True, data_only=True)
    wb_original = openpyxl.load_workbook(original_xlsx, read_only=True, data_only=True)

    try:
        all_rows: List[Dict[str, Tuple[Any, Optional[str]]]] = []
        all_stats: List[Dict[str, Any]] = []

        for cfg in ZONE_CONFIGS:
            zone_rows, stats = _build_zone_output_rows(
                cfg,
                wb_target,
                wb_original,
                status_column_name=args.status_column,
                explode_ops_matches=explode_ops_matches,
                package_order_map=package_order_map,
            )
            all_rows.extend(zone_rows)
            all_stats.append(stats)

        # 全局再排序一次：保证 Zone2 在前、Zone4 在后
        def global_sort_key(payload: Mapping[str, Tuple[Any, Optional[str]]], stable_index: int) -> Tuple[int, Tuple[int, str], int, int]:
            zone_val = payload.get("Zone", (999, None))[0]
            try:
                zone_int = int(zone_val)
            except Exception:
                zone_int = 999
            package_val = _combined_package_for_sort(payload)
            package_key = _package_sort_key(package_val, package_order_map)
            status_val = str(payload.get(args.status_column, ("", None))[0])
            status_key = _status_rank(status_val)
            return (zone_int, package_key, status_key, stable_index)

        all_rows = [
            row
            for row, _ in sorted(
                ((row, idx) for idx, row in enumerate(all_rows)),
                key=lambda pair: global_sort_key(pair[0], pair[1]),
            )
        ]

        zone_order = [cfg.zone_number for cfg in ZONE_CONFIGS]
        _write_output_xlsx(
            output_xlsx,
            args.output_sheet,
            output_headers,
            all_rows,
            map_sheet_name=args.map_sheet,
            status_column_name=args.status_column,
            package_order=package_order,
            zone_order=zone_order,
        )

        print(f"输出完成: {output_xlsx}")
        for s in all_stats:
            print(
                "Zone {zone}: target={target_clean_wo_total} (not_in_sop={target_clean_wo_not_found_in_sop}) | "
                "SOP total={sop_total_rows}, SOP_Only={sop_only_rows}, Matched={matched_sop_rows} (no_ops={matched_sop_without_ops}) | "
                "Ops total={ops_total_rows}, used={ops_used_rows}, Ops_only={ops_only_rows}".format(**s)
            )

    finally:
        wb_target.close()
        wb_original.close()

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
