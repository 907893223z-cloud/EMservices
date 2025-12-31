import os
from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter


INPUT_PATH = r"C:\Users\RichardZuoYueming\Desktop\Ops_SOP_Merged_new_23_12.xlsx"
OUTPUT_PATH = r"C:\Users\RichardZuoYueming\Desktop\Ops_SOP_Merged_new_23_12_profile.xlsx"
SOURCE_SHEET = "Final_all"

MATCH_STATUS_FIELD = "Match_status"
ZONE_FIELD = "Zone_summary"
WORK_ORDER_FIELD = "Work_order_key"
PACKAGE_COMBINED_FIELD = "Package_combined"
SIGNED_HO_FIELD = "temp:: signed HO Date"

DATE_FIELDS = [
    {"key": "Commencement", "source": "SOP::Commencement  Date"},
    {"key": "Approval", "source": "SOP::Approval Date"},
    {"key": "TargetCompletion", "source": "SOP::Target Completion Date"},
    {"key": "Remittance", "source": "Date extract from Remittance advice"},
]

PACKAGE_CATEGORIES = ["A", "B", "C", "D", "E", "Piecemeal", "OCS"]


def _build_computed_headers():
    headers = [
        "Match_status_norm",
        "Package_source_used",
        "Package_raw_used",
        "Package_letter",
        "Package_has_piecemeal",
        "Package_has_ocs",
        "Package_combo_flag",
        "Package_combo_detail",
        "Package_used_for_stats",
        "Package_cnt_total",
    ]

    for pkg in PACKAGE_CATEGORIES:
        headers.append(f"pkg_cnt_{pkg}")

    for pkg in PACKAGE_CATEGORIES:
        headers.append(f"signed_ho_cnt_{pkg}")

    for field in DATE_FIELDS:
        key = field["key"]
        headers.append(f"{key}_has_date")
        headers.append(f"{key}_YearMonth")
        for pkg in PACKAGE_CATEGORIES:
            headers.append(f"{key}_cnt_{pkg}")
        for pkg in PACKAGE_CATEGORIES:
            headers.append(f"{key}_missing_{pkg}")

    return headers


def _safe_header_lookup(headers, name):
    try:
        return headers.index(name) + 1
    except ValueError:
        raise ValueError(f"Required column not found: {name}")


def _clean_expr(cell):
    return f'TRIM(SUBSTITUTE({cell}&"",CHAR(160),""))'


def _blank_expr(cell):
    return f"LEN({_clean_expr(cell)})=0"


def _formula_map_from_data(data_cell_ref):
    # Excel quirk: a direct reference like "=Data!A2" returns 0 when Data!A2 is blank.
    # This wrapper keeps blanks as "" (and treats whitespace-only as blank) so date/missing
    # checks don't get polluted by zeros.
    clean = _clean_expr(data_cell_ref)
    blank = f"LEN({clean})=0"
    return (
        f"=IF(ISERROR({data_cell_ref}),{data_cell_ref},"
        f'IF({blank},"",{data_cell_ref}))'
    )


def _formula_match_status_norm(match_cell):
    # Normalize Match_status for slicer without changing the raw text.
    clean = _clean_expr(match_cell)
    blank = _blank_expr(match_cell)
    return (
        f'=IF({blank},"",'
        f'IF(LEFT(UPPER({clean}),3)="MAT","Matched",'
        f'IF(ISNUMBER(SEARCH("OPS",UPPER({clean}))),"Ops_only",'
        f'IF(ISNUMBER(SEARCH("SOP",UPPER({clean}))),"SOP_only",{clean}))))'
    )


def _formula_package_source(pkg_combined_cell):
    return f'=IF({_blank_expr(pkg_combined_cell)},"","Package_combined")'


def _formula_package_raw(pkg_combined_cell):
    return f'=IF({_blank_expr(pkg_combined_cell)},"",{pkg_combined_cell})'


def _formula_package_letter(raw_cell):
    # Map Package_combined into A-E; FOT (if any) defaults to E per requirement.
    clean = _clean_expr(raw_cell)
    return (
        f'=IF(LEN({clean})=0,"",'
        f'IF(ISNUMBER(SEARCH("FOT",UPPER({clean}))),"E",'
        f'IF(ISNUMBER(SEARCH(LEFT(UPPER({clean}),1),"ABCDE")),LEFT(UPPER({clean}),1),"")))'
    )


def _formula_has_piecemeal(raw_cell):
    clean = _clean_expr(raw_cell)
    return (
        f'=IF(LEN({clean})=0,0,'
        f'IF(OR(ISNUMBER(SEARCH("PIECEMEAL",UPPER({clean}))),'
        f'ISNUMBER(SEARCH("PICEMEAL",UPPER({clean}))),'
        f'ISNUMBER(SEARCH("P.E.",UPPER({clean}))),'
        f'ISNUMBER(SEARCH("+PE",UPPER({clean})))),1,0))'
    )


def _formula_has_ocs(raw_cell):
    clean = _clean_expr(raw_cell)
    return (
        f'=IF(LEN({clean})=0,0,'
        f'IF(ISNUMBER(SEARCH("OCS",UPPER({clean}))),1,0))'
    )


def _formula_combo_flag(letter_cell, piecemeal_cell, ocs_cell):
    return (
        f'=IF(AND({letter_cell}<>"",OR({piecemeal_cell}=1,{ocs_cell}=1)),"Y","")'
    )


def _formula_combo_detail(letter_cell, piecemeal_cell, ocs_cell, combo_flag_cell):
    return (
        f'=IF({combo_flag_cell}="","",{letter_cell}&"+"'
        f'&IF({piecemeal_cell}=1,"Piecemeal","")'
        f'&IF(AND({piecemeal_cell}=1,{ocs_cell}=1),"+","")'
        f'&IF({ocs_cell}=1,"OCS",""))'
    )


def _formula_package_used(letter_cell, piecemeal_cell, ocs_cell, combo_detail_cell):
    return (
        f'=IF({letter_cell}<>"",'
        f'IF(OR({piecemeal_cell}=1,{ocs_cell}=1),{combo_detail_cell},{letter_cell}),'
        f'IF({piecemeal_cell}=1,"Piecemeal",IF({ocs_cell}=1,"OCS","")))'
    )


def _formula_pkg_cnt(letter_cell, expected_letter):
    return f'=IF({letter_cell}="{expected_letter}",1,0)'


def _formula_piecemeal_cnt(piecemeal_cell):
    return f'=IF({piecemeal_cell}=1,1,0)'


def _formula_ocs_cnt(ocs_cell):
    return f'=IF({ocs_cell}=1,1,0)'


def _formula_has_date(date_cell):
    return f'=IF(AND(ISNUMBER({date_cell}),{date_cell}>0),1,0)'


def _formula_year_month(date_cell):
    # Use zero-padded month for correct lexical sort in pivots.
    return f'=IF(AND(ISNUMBER({date_cell}),{date_cell}>0),TEXT({date_cell},"yyyy-mm"),"")'


def _formula_date_cnt(has_date_cell, pkg_cell):
    return f'=IF(AND({has_date_cell}=1,{pkg_cell}=1),1,0)'


def _formula_date_missing(has_date_cell, pkg_cell):
    return f'=IF(AND({has_date_cell}=0,{pkg_cell}=1),1,0)'


def _formula_signed_ho_cnt(signed_ho_cell, pkg_cell):
    return f'=IF(AND(ISNUMBER({signed_ho_cell}),{signed_ho_cell}>0,{pkg_cell}=1),1,0)'


def build_base_workbook():
    wb_src = load_workbook(INPUT_PATH, data_only=True)
    if SOURCE_SHEET not in wb_src.sheetnames:
        raise ValueError(f"Sheet not found: {SOURCE_SHEET}")

    ws_src = wb_src[SOURCE_SHEET]

    wb = Workbook()
    wb.remove(wb.active)

    # Data layer: raw copy of Final_all values (no transformation).
    ws_data = wb.create_sheet("Data")
    for row_idx, row in enumerate(ws_src.iter_rows(values_only=True), start=1):
        if row_idx == 1:
            fixed = []
            for col_idx, value in enumerate(row, start=1):
                if value is None or str(value).strip() == "":
                    fixed.append(f"Unnamed_{col_idx}")
                else:
                    fixed.append(value)
            ws_data.append(fixed)
        else:
            ws_data.append(row)

    data_last_row = ws_data.max_row
    data_last_col = ws_data.max_column

    # Map layer: references Data and adds computed fields for stats.
    headers = [cell.value for cell in ws_data[1]]
    computed_headers = _build_computed_headers()

    ws_map = wb.create_sheet("Map")
    ws_map.append(headers + computed_headers)

    header_to_col = {h: i + 1 for i, h in enumerate(headers + computed_headers)}

    # Column letters for required fields (in Map).
    match_col = get_column_letter(_safe_header_lookup(headers, MATCH_STATUS_FIELD))
    pkg_combined_col = get_column_letter(_safe_header_lookup(headers, PACKAGE_COMBINED_FIELD))
    signed_ho_col = get_column_letter(_safe_header_lookup(headers, SIGNED_HO_FIELD))

    date_col_letters = {}
    for field in DATE_FIELDS:
        src = field["source"]
        date_col_letters[field["key"]] = get_column_letter(_safe_header_lookup(headers, src))

    # Column letters for computed columns (Map).
    def col_letter(name):
        return get_column_letter(header_to_col[name])

    # Fill formulas row-by-row so the map layer updates when Data changes.
    for r in range(2, data_last_row + 1):
        # Raw columns: direct mapping from Data.
        for c in range(1, len(headers) + 1):
            data_cell = f"Data!{get_column_letter(c)}{r}"
            ws_map.cell(row=r, column=c).value = _formula_map_from_data(data_cell)

        # Computed columns (referencing Map cells in the same row).
        match_cell = f"{match_col}{r}"
        pkg_combined_cell = f"{pkg_combined_col}{r}"
        signed_ho_cell = f"{signed_ho_col}{r}"

        match_norm_cell = f"{col_letter('Match_status_norm')}{r}"
        ws_map[match_norm_cell] = _formula_match_status_norm(match_cell)

        pkg_source_cell = f"{col_letter('Package_source_used')}{r}"
        ws_map[pkg_source_cell] = _formula_package_source(pkg_combined_cell)

        pkg_raw_cell = f"{col_letter('Package_raw_used')}{r}"
        ws_map[pkg_raw_cell] = _formula_package_raw(pkg_combined_cell)

        pkg_letter_cell = f"{col_letter('Package_letter')}{r}"
        ws_map[pkg_letter_cell] = _formula_package_letter(pkg_raw_cell)

        pkg_piecemeal_cell = f"{col_letter('Package_has_piecemeal')}{r}"
        ws_map[pkg_piecemeal_cell] = _formula_has_piecemeal(pkg_raw_cell)

        pkg_ocs_cell = f"{col_letter('Package_has_ocs')}{r}"
        ws_map[pkg_ocs_cell] = _formula_has_ocs(pkg_raw_cell)

        combo_flag_cell = f"{col_letter('Package_combo_flag')}{r}"
        ws_map[combo_flag_cell] = _formula_combo_flag(pkg_letter_cell, pkg_piecemeal_cell, pkg_ocs_cell)

        combo_detail_cell = f"{col_letter('Package_combo_detail')}{r}"
        ws_map[combo_detail_cell] = _formula_combo_detail(
            pkg_letter_cell, pkg_piecemeal_cell, pkg_ocs_cell, combo_flag_cell
        )

        pkg_used_cell = f"{col_letter('Package_used_for_stats')}{r}"
        ws_map[pkg_used_cell] = _formula_package_used(
            pkg_letter_cell, pkg_piecemeal_cell, pkg_ocs_cell, combo_detail_cell
        )

        # Package count flags (double-count for combos via multiple flags).
        pkg_cnt_cells = {}
        for pkg in PACKAGE_CATEGORIES:
            cell_addr = f"{col_letter(f'pkg_cnt_{pkg}')}{r}"
            if pkg in ["Piecemeal", "OCS"]:
                if pkg == "Piecemeal":
                    ws_map[cell_addr] = _formula_piecemeal_cnt(pkg_piecemeal_cell)
                else:
                    ws_map[cell_addr] = _formula_ocs_cnt(pkg_ocs_cell)
            else:
                ws_map[cell_addr] = _formula_pkg_cnt(pkg_letter_cell, pkg)
            pkg_cnt_cells[pkg] = cell_addr

        pkg_total_cell = f"{col_letter('Package_cnt_total')}{r}"
        ws_map[pkg_total_cell] = "=" + "+".join(pkg_cnt_cells[p] for p in PACKAGE_CATEGORIES)

        # Signed HO counts by package.
        for pkg in PACKAGE_CATEGORIES:
            cell_addr = f"{col_letter(f'signed_ho_cnt_{pkg}')}{r}"
            ws_map[cell_addr] = _formula_signed_ho_cnt(signed_ho_cell, pkg_cnt_cells[pkg])

        # Date-based counts and missing counts.
        for field in DATE_FIELDS:
            key = field["key"]
            date_cell = f"{date_col_letters[key]}{r}"

            has_cell = f"{col_letter(f'{key}_has_date')}{r}"
            ws_map[has_cell] = _formula_has_date(date_cell)

            ym_cell = f"{col_letter(f'{key}_YearMonth')}{r}"
            ws_map[ym_cell] = _formula_year_month(date_cell)

            for pkg in PACKAGE_CATEGORIES:
                cnt_cell = f"{col_letter(f'{key}_cnt_{pkg}')}{r}"
                ws_map[cnt_cell] = _formula_date_cnt(has_cell, pkg_cnt_cells[pkg])

            for pkg in PACKAGE_CATEGORIES:
                miss_cell = f"{col_letter(f'{key}_missing_{pkg}')}{r}"
                ws_map[miss_cell] = _formula_date_missing(has_cell, pkg_cnt_cells[pkg])

    map_last_col = len(headers) + len(computed_headers)
    map_last_row = data_last_row

    wb.save(OUTPUT_PATH)


def add_pivots_charts_and_cover():
    import win32com.client as win32

    xl = win32.Dispatch("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False

    wb = xl.Workbooks.Open(OUTPUT_PATH)

    # Ensure sheets exist.
    ws_cover = wb.Worksheets.Add()
    ws_cover.Name = "Cover"
    ws_cover.Move(Before=wb.Worksheets(1))

    ws_data = wb.Worksheets("Data")
    ws_map = wb.Worksheets("Map")

    # Pivot cache from map table for all pivots.
    map_range = ws_map.UsedRange
    pivot_cache = wb.PivotCaches().Create(SourceType=1, SourceData=map_range)

    def add_pivot_sheet(name):
        ws = wb.Worksheets.Add()
        ws.Name = name
        return ws
 
    def add_sheet_header(ws, title, steps):
        ws.Range("A1").Value = title
        ws.Range("A2").Value = f"Working steps: {steps}"

    def add_data_fields(pt, prefix):
        for pkg in PACKAGE_CATEGORIES:
            field_name = f"{prefix}{pkg}"
            pf = pt.PivotFields(field_name)
            pf.Orientation = 4  # xlDataField
            pf.Function = -4157  # xlSum
            pf.Name = pkg

    def add_match_status_filter(pt):
        pf_match = pt.PivotFields("Match_status_norm")
        pf_match.Orientation = 3  # xlPageField
        pf_match.Position = 1

    # 1) Zone 2 & Zone 4 package counts.
    ws_z2z4 = add_pivot_sheet("01_Package_Z2Z4")
    add_sheet_header(
        ws_z2z4,
        "Zone Z2/Z4 Package Counts",
        "Use Package_combined to count A-E, Piecemeal, and OCS; combo rows count both categories.",
    )
    pt = pivot_cache.CreatePivotTable(
        TableDestination=ws_z2z4.Cells(4, 1),
        TableName="pt_zone_pkg",
    )
    pf_zone = pt.PivotFields(ZONE_FIELD)
    pf_zone.Orientation = 1  # xlRowField
    pf_zone.Position = 1
    add_data_fields(pt, "pkg_cnt_")
    add_match_status_filter(pt)

    # Filter to Z2 and Z4 only.
    for item in pf_zone.PivotItems():
        name = str(item.Name)
        item.Visible = name in ["Z2", "Z4"]

    chart_obj = ws_z2z4.ChartObjects().Add(350, 20, 500, 280)
    chart = chart_obj.Chart
    chart.SetSourceData(pt.TableRange1)
    chart.ChartType = 51  # xlColumnClustered
    chart.HasTitle = True
    chart.ChartTitle.Text = "Zone Z2/Z4 Package Counts"

    # 2) Signed HO Date counts by zone/package.
    ws_signed = add_pivot_sheet("02_SignedHO")
    add_sheet_header(
        ws_signed,
        "Signed Handover Date Counts by Zone/Package",
        "Count rows where temp:: signed HO Date is a valid Excel date.",
    )
    pt = pivot_cache.CreatePivotTable(
        TableDestination=ws_signed.Cells(4, 1),
        TableName="pt_signed_ho",
    )
    pf_zone = pt.PivotFields(ZONE_FIELD)
    pf_zone.Orientation = 1
    pf_zone.Position = 1
    add_data_fields(pt, "signed_ho_cnt_")
    add_match_status_filter(pt)

    chart_obj = ws_signed.ChartObjects().Add(350, 20, 500, 280)
    chart = chart_obj.Chart
    chart.SetSourceData(pt.TableRange1)
    chart.ChartType = 51
    chart.HasTitle = True
    chart.ChartTitle.Text = "Signed Handover Date Counts by Zone/Package"

    # Date field pivots.
    for field in DATE_FIELDS:
        key = field["key"]

        # Missing table.
        ws_miss = add_pivot_sheet(f"03_{key}_Missing")
        add_sheet_header(
            ws_miss,
            f"{key} Missing Counts by Zone/Package",
            f"Count rows where {key} is blank or non-date.",
        )
        pt_miss = pivot_cache.CreatePivotTable(
            TableDestination=ws_miss.Cells(4, 1),
            TableName=f"pt_{key}_missing",
        )
        pf_zone = pt_miss.PivotFields(ZONE_FIELD)
        pf_zone.Orientation = 1
        pf_zone.Position = 1
        add_data_fields(pt_miss, f"{key}_missing_")
        add_match_status_filter(pt_miss)

        # Month chart.
        ws_month = add_pivot_sheet(f"04_{key}_Month")
        add_sheet_header(
            ws_month,
            f"{key} (Non-missing) by Year-Month",
            f"Count rows with valid {key} dates grouped by Year-Month (YYYY-MM).",
        )
        pt_month = pivot_cache.CreatePivotTable(
            TableDestination=ws_month.Cells(4, 1),
            TableName=f"pt_{key}_month",
        )
        pf_month = pt_month.PivotFields(f"{key}_YearMonth")
        pf_month.Orientation = 1
        pf_month.Position = 1
        pf_month.AutoSort(1, pf_month.Name)

        # Exclude blank month items.
        for item in pf_month.PivotItems():
            if str(item.Name).strip() == "":
                item.Visible = False

        add_data_fields(pt_month, f"{key}_cnt_")
        add_match_status_filter(pt_month)

        chart_obj = ws_month.ChartObjects().Add(350, 20, 500, 280)
        chart = chart_obj.Chart
        chart.SetSourceData(pt_month.TableRange1)
        chart.ChartType = 51
        chart.HasTitle = True
        chart.ChartTitle.Text = f"{key} (Non-missing) by Year-Month (YYYY-MM)"

    # Combo summary table.
    ws_combo = add_pivot_sheet("05_Package_Combo")
    add_sheet_header(
        ws_combo,
        "Package Combo Summary",
        "Count rows where Package_combined includes A-E plus Piecemeal or OCS.",
    )
    pt_combo = pivot_cache.CreatePivotTable(
        TableDestination=ws_combo.Cells(4, 1),
        TableName="pt_pkg_combo",
    )
    pf_combo = pt_combo.PivotFields("Package_combo_detail")
    pf_combo.Orientation = 1
    pf_combo.Position = 1
    pf_combo.AutoSort(1, pf_combo.Name)
    # Count Work_order_key for combo occurrences.
    pf_count = pt_combo.PivotFields(WORK_ORDER_FIELD)
    pf_count.Orientation = 4
    pf_count.Function = -4112  # xlCount
    pf_count.Name = "Count"
    add_match_status_filter(pt_combo)

    # Slicer for Match_status_norm on Cover, connected to all pivots.
    slicer_cache = wb.SlicerCaches.Add2(pt_combo, "Match_status_norm")
    slicer = slicer_cache.Slicers.Add(ws_cover)
    slicer.Name = "MatchStatusSlicer"
    slicer.Caption = "Match status"
    slicer.Top = 20
    slicer.Left = 140
    slicer.Width = 240
    slicer.Height = 200

    # Connect slicer to all pivot tables.
    for ws in wb.Worksheets:
        try:
            pts = ws.PivotTables()
        except Exception:
            continue
        for pt in pts:
            try:
                slicer_cache.PivotTables.AddPivotTable(pt)
            except Exception:
                # Ignore duplicates or unsupported tables.
                pass

    # Cover page content (English only).
    cover_lines = [
        "PROFILE REPORT (Pivot + Slicer)",
        "",
        "How to use:",
        "1) Use the Match status slicer on this page to filter all pivots.",
        "2) Data layer: sheet 'Data' (paste new data here).",
        "3) Map layer: sheet 'Map' (formulas map from Data).",
        "4) After updating data, refresh pivots in Excel (Data > Refresh All).",
        "",
        "Charts/Tables:",
        "01_Package_Z2Z4: Zone Z2 & Z4 package counts (double-count combos).",
        "02_SignedHO: Signed Handover Date counts by zone/package (valid dates only).",
        "03_*_Missing: Missing counts by zone/package for each date field.",
        "04_*_Month: Non-missing values by Year-Month (YYYY-MM) for each date field.",
        "05_Package_Combo: Count of A/B/C/D/E + Piecemeal/OCS combos.",
        "",
        "Notes:",
        "- Package logic uses Package_combined only.",
        "- Combo rows (e.g., A+Piecemeal) are counted in both categories.",
        "- Date checks use valid Excel dates; blanks and non-date text are treated as missing.",
    ]

    for idx, line in enumerate(cover_lines, start=1):
        ws_cover.Cells(idx, 1).Value = line

    ws_cover.Move(Before=wb.Worksheets(1))

    wb.Save()
    wb.Close(SaveChanges=True)
    xl.Quit()


def main():
    if not os.path.exists(INPUT_PATH):
        raise FileNotFoundError(INPUT_PATH)

    build_base_workbook()
    add_pivots_charts_and_cover()
    print(f"Output written to: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
