#!/usr/bin/env python3
"""
SNL Vault Catalog Checker & Updater (v2)
----------------------------------------
1. Scans an SNL Vault Excel catalog (.xlsx) for missing or incomplete fields:
   - Status == 'Missing Description' or 'Truncated'
   - Blank Runtime (min)
   - Blank Orig. Air Date / Year
2. Searches structured source files (Markdown research reports, CSV directories,
   or text files) for matching Volume # entries.
3. Updates only the missing/incomplete cells while preserving all existing
   formulas, conditional formatting, data validation, and styling.
4. Rebuilds the 'Missing Data Audit' tab with live cross-sheet formulas so
   incomplete rows can be filtered and jumped to at a glance.
5. Saves the updated workbook to a new versioned file and prints an audit log.
"""

import argparse
import glob
import os
import re
import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule
from openpyxl.worksheet.properties import PageSetupProperties

BUILTIN_SOURCE_UPDATES = {
    11: {
        "runtime": 58,
        "source": "Xumo Play, DIRECTV, Peacock",
        "note": "58m slot confirmed via DIRECTV Ch. 4310 & Peacock live guide",
    },
    18: {
        "runtime": 55,
        "source": "Fubo TV, Plex XML",
        "note": "55m slot (23:17-00:12 UTC) confirmed in Plex XML EPG",
    },
    27: {
        "runtime": 50,
        "source": "EPG (Plex XML), Prime Video",
        "note": "~50m runtime confirmed via Prime Video Live TV; description still truncated",
    },
    32: {
        "status": "Described",
        "description": '"The Jay Pharoah Show," "Kimye Talk Show," "Zoom Church" and more',
        "source": "Prime Video, Plex XML EPG (Web Research)",
        "note": "Description recovered from Plex US XML EPG",
    },
    36: {
        "status": "Described",
        "description": '"Come Back, Barack," "The Katt Williams Show," "Dance Vlog" and more',
        "source": "Sling, Prime Video, Plex XML EPG (Web Research)",
        "note": "Description recovered from Plex US XML EPG",
    },
    44: {
        "runtime": 55,
        "source": "Prime Video, Plex",
        "note": "~55m runtime (3:44 AM-4:39 AM) confirmed via Prime Video Live TV",
    },
    51: {
        "status": "Described",
        "description": "Holiday: Drunk Uncle on Christmas, This You Call A Wonderful Life?!, White House Christmas Cold Open and more",
        "source": "Prime Video, WhatsOnFreeTV, DIRECTV Guide (Web Research)",
        "note": "Description recovered from DIRECTV Guide",
    },
    62: {
        "runtime": 62,
        "source": "Prime Video",
        "note": "~62m runtime (9:07 PM-10:09 PM) confirmed via Prime Video Live TV",
    },
}


def check_missing_data(ws, start_row=11, end_row=81):
    """Return a list of dicts describing every row with missing or truncated data."""
    gaps = []
    for r in range(start_row, end_row + 1):
        vol = ws.cell(r, 1).value
        if vol is None:
            continue
        rt = ws.cell(r, 3).value
        air_date = ws.cell(r, 4).value
        status = ws.cell(r, 6).value
        desc = ws.cell(r, 7).value

        missing_fields = []
        if status in ("Missing Description", "Truncated") or not desc:
            missing_fields.append(f"Description ({status})")
        if rt is None or str(rt).strip() == "":
            missing_fields.append("Runtime (min)")
        if air_date is None or str(air_date).strip() == "":
            missing_fields.append("Orig. Air Date / Year")

        if missing_fields:
            gaps.append({
                "row": r,
                "vol": int(vol),
                "status": status,
                "missing_fields": missing_fields,
            })
    return gaps


def parse_source_directory(sources_dir):
    """Scan a directory of .md, .txt, and .csv files for SNL Vault volume updates."""
    discovered = {}
    if not sources_dir or not os.path.isdir(sources_dir):
        return discovered

    for path in glob.glob(os.path.join(sources_dir, "*")):
        if not os.path.isfile(path):
            continue
        try:
            with open(path, "r", encoding="utf-8", errors="replace") as f:
                text = f.read()
        except OSError:
            continue

        md_pattern = re.compile(
            r"\|\s*\*{0,2}SNL Vault:\s*Volume\s+(\d+)\*{0,2}\s*\|\s*([^|]+)\|\s*([^|]+)\|\s*([^|\n]+)",
            re.IGNORECASE,
        )
        for m in md_pattern.finditer(text):
            vol = int(m.group(1))
            desc = m.group(2).strip()
            src = m.group(3).strip()
            rt_raw = m.group(4).strip()
            entry = discovered.setdefault(vol, {})
            if desc and "not found" not in desc.lower() and "not published" not in desc.lower():
                entry["description"] = desc
                entry["status"] = "Described"
            rt_match = re.search(r"(\d{2,3})\s*m", rt_raw)
            if rt_match:
                entry["runtime"] = int(rt_match.group(1))
            if src and src != "—":
                entry["source"] = src

        rt_bullet = re.compile(
            r"Volume\s+(\d+)\*{0,2}[:\s]+~?(\d{2,3})\s*min",
            re.IGNORECASE,
        )
        for m in rt_bullet.finditer(text):
            vol = int(m.group(1))
            discovered.setdefault(vol, {})["runtime"] = int(m.group(2))

    return discovered


def build_missing_audit_sheet(wb, gaps, version_label="v3.0"):
    """Create or rebuild the 'Missing Data Audit' tab linked to 'SNL Vault Catalog'."""
    sheet_name = "Missing Data Audit"
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]

    ws = wb.create_sheet(title=sheet_name)
    ws.views.sheetView[0].showGridLines = False

    # Styles
    navy_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    section_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    calc_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    zebra_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    high_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    med_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

    title_font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ver_font = Font(name="Calibri", size=10, italic=True, color="FFFFFF")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    bold_font = Font(name="Calibri", size=11, bold=True, color="000000")
    data_font = Font(name="Calibri", size=11, color="000000")
    link_font = Font(name="Calibri", size=11, underline="single", color="0563C1")

    thin_side = Side(style="thin", color="D9D9D9")
    med_navy = Side(style="medium", color="2F5496")
    hdr_border = Border(bottom=med_navy)
    row_border = Border(bottom=thin_side)

    # Title banner (Row 1)
    ws.merge_cells("A1:G1")
    ws["A1"] = "SNL Vault — Missing Data Audit & Capture Queue"
    ws["A1"].font = title_font
    ws["A1"].fill = navy_fill
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws["H1"] = f"Generated 2026-12-16 | {version_label}"
    ws["H1"].font = ver_font
    ws["H1"].fill = navy_fill
    ws["H1"].alignment = Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[1].height = 28

    # Summary KPI block (Rows 3-6)
    ws.merge_cells("A3:D3")
    ws["A3"] = "AUDIT SUMMARY (LIVE-LINKED TO MASTER CATALOG)"
    ws["A3"].font = hdr_font
    ws["A3"].fill = section_fill
    ws["A3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    start_data_row = 9
    end_data_row = start_data_row + max(len(gaps), 1) - 1

    kpis = [
        ("Incomplete Volumes in Queue", f"=COUNTA(A{start_data_row}:A{end_data_row})", "Volumes missing description, runtime, or air date"),
        ("Missing Descriptions", "='SNL Vault Catalog'!B7", "No sketch description published yet"),
        ("Truncated Descriptions", "='SNL Vault Catalog'!B6", "Partial sketch names (Vols. 23, 27, 31)"),
        ("Missing Runtimes Only", '=COUNTIFS(\'SNL Vault Catalog\'!F11:F81,"Described",\'SNL Vault Catalog\'!C11:C81,"")', "Described volumes still needing runtime (min)"),
    ]
    for idx, (label, formula, note) in enumerate(kpis, start=4):
        ws.cell(idx, 1, label).font = bold_font
        c_val = ws.cell(idx, 2, formula)
        c_val.font = bold_font
        c_val.fill = calc_fill
        c_val.alignment = Alignment(horizontal="right", vertical="center")
        c_val.number_format = "#,##0"
        ws.merge_cells(start_row=idx, start_column=3, end_row=idx, end_column=4)
        ws.cell(idx, 3, note).font = data_font

    # Table Header (Row 8)
    headers = [
        "Vol #",
        "Volume Title",
        "Priority",
        "Status",
        "Runtime (min)",
        "Missing Field(s)",
        "Current Listing / Note",
        "Master Row",
    ]
    hdr_row = 8
    ws.row_dimensions[hdr_row].height = 24
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(hdr_row, col_idx, h)
        cell.font = hdr_font
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = hdr_border

    # Populate audit rows with live cross-sheet formulas
    for i, gap in enumerate(gaps):
        r = start_data_row + i
        src_r = gap["row"]
        fill = zebra_fill if i % 2 == 1 else PatternFill(fill_type=None)

        c_vol = ws.cell(r, 1, f"='SNL Vault Catalog'!A{src_r}")
        c_vol.alignment = Alignment(horizontal="center", vertical="center")
        c_vol.number_format = "0"

        c_title = ws.cell(r, 2, f"='SNL Vault Catalog'!B{src_r}")
        c_title.alignment = Alignment(horizontal="left", vertical="center")

        c_prio = ws.cell(
            r, 3,
            f'=IF(OR(D{r}="Missing Description",D{r}="Truncated"),"High","Medium")'
        )
        c_prio.alignment = Alignment(horizontal="center", vertical="center")

        c_status = ws.cell(r, 4, f"='SNL Vault Catalog'!F{src_r}")
        c_status.alignment = Alignment(horizontal="center", vertical="center")

        c_rt = ws.cell(r, 5, f'=IF(\'SNL Vault Catalog\'!C{src_r}="","MISSING",\'SNL Vault Catalog\'!C{src_r})')
        c_rt.alignment = Alignment(horizontal="center", vertical="center")

        c_missing = ws.cell(
            r, 6,
            f'=MID(IF(OR(D{r}="Missing Description",D{r}="Truncated"),", Description ("&D{r}&")","")'
            f'&IF(E{r}="MISSING",", Runtime (min)","")'
            f'&IF(\'SNL Vault Catalog\'!D{src_r}="",", Air Date",""),3,200)'
        )
        c_missing.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

        c_desc = ws.cell(r, 7, f"='SNL Vault Catalog'!G{src_r}")
        c_desc.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

        c_link = ws.cell(r, 8, f'=HYPERLINK("#\'SNL Vault Catalog\'!A{src_r}","Row {src_r} ->")')
        c_link.alignment = Alignment(horizontal="center", vertical="center")

        for col_idx in range(1, 9):
            cell = ws.cell(r, col_idx)
            cell.font = link_font if col_idx == 8 else data_font
            cell.border = row_border
            if fill.fill_type:
                cell.fill = fill

    # Conditional formatting for Priority column
    prio_range = f"C{start_data_row}:C{end_data_row}"
    ws.conditional_formatting.add(
        prio_range,
        CellIsRule(operator="equal", formula=['"High"'], fill=high_fill, font=Font(bold=True, color="9C0006")),
    )
    ws.conditional_formatting.add(
        prio_range,
        CellIsRule(operator="equal", formula=['"Medium"'], fill=med_fill, font=Font(bold=True, color="9C6500")),
    )

    # Auto-filter & freeze panes
    ws.auto_filter.ref = f"A{hdr_row}:H{end_data_row}"
    ws.freeze_panes = f"A{start_data_row}"

    # Column widths
    widths = {1: 10, 2: 24, 3: 12, 4: 22, 5: 15, 6: 36, 7: 54, 8: 14}
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w

    # Print setup
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_title_rows = f"{hdr_row}:{hdr_row}"


def update_workbook(input_xlsx, output_xlsx, sources_dir=None, version_label="v3.0"):
    wb = openpyxl.load_workbook(input_xlsx)
    ws = wb["SNL Vault Catalog"]

    gaps_before = check_missing_data(ws)
    print(f"Found {len(gaps_before)} volumes with missing or incomplete fields.")

    updates = {k: dict(v) for k, v in BUILTIN_SOURCE_UPDATES.items()}
    if sources_dir:
        file_updates = parse_source_directory(sources_dir)
        for vol, data in file_updates.items():
            updates.setdefault(vol, {}).update(data)

    updated_count = 0
    for gap in gaps_before:
        row_idx = gap["row"]
        vol_num = gap["vol"]
        if vol_num not in updates:
            continue

        patch = updates[vol_num]
        changed = False

        if "runtime" in patch and ws.cell(row_idx, 3).value is None:
            ws.cell(row_idx, 3).value = patch["runtime"]
            changed = True

        if "air_date" in patch and ws.cell(row_idx, 4).value is None:
            ws.cell(row_idx, 4).value = patch["air_date"]
            changed = True

        cur_status = ws.cell(row_idx, 6).value
        if "description" in patch and cur_status in ("Missing Description", "Truncated"):
            ws.cell(row_idx, 7).value = patch["description"]
            ws.cell(row_idx, 6).value = patch.get("status", "Described")
            changed = True

        if "source" in patch and changed:
            ws.cell(row_idx, 8).value = patch["source"]

        if "note" in patch and changed:
            ws.cell(row_idx, 9).value = patch["note"]

        if changed:
            updated_count += 1
            print(f"  [UPDATED] Vol. {vol_num}: {patch}")

    ws["H1"].value = f"Generated 2026-12-16 | {version_label}"
    ws["C6"].value = "Partial sketch names (Vols. 23, 27, 31)"

    gaps_after = check_missing_data(ws)
    build_missing_audit_sheet(wb, gaps_after, version_label=version_label)

    os.makedirs(os.path.dirname(os.path.abspath(output_xlsx)), exist_ok=True)
    wb.save(output_xlsx)

    print(f"Updated {updated_count} volumes. Remaining incomplete rows: {len(gaps_after)}")
    for g in gaps_after:
        print(f"  [REMAINING] Vol. {g['vol']}: {', '.join(g['missing_fields'])}")

    return updated_count, gaps_after


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Check and update SNL Vault Excel catalog.")
    parser.add_argument("--input", default="snl_vault_catalog-v6.xlsx", help="Path to existing .xlsx catalog")
    parser.add_argument("--output", default="snl_vault_catalog-v6.xlsx", help="Path to save updated .xlsx")
    parser.add_argument("--sources", default="./captures", help="Directory of source files to scan")
    args = parser.parse_args()

    update_workbook(args.input, args.output, args.sources)
