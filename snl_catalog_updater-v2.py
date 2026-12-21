#!/usr/bin/env python3
"""
SNL Vault Catalog Checker & Updater (v3)
----------------------------------------
1. Scans an SNL Vault Excel catalog for missing or incomplete fields:
   - Status == 'Missing Description' or 'Truncated'
   - Blank Runtime (min)
   - Blank Orig. Air Date / Year
2. Merges captured guide listings (Markdown capture files) into only the
   missing/incomplete cells, preserving formulas, formatting and styling.
3. Records the observed air date when a capture carries one.
4. Rebuilds the 'Missing Data Audit' tab with live cross-sheet formulas.

Shares all catalog/capture parsing with snl_core.py so the poller and updater
always agree on which volumes are incomplete.
"""

from __future__ import annotations

import argparse
import datetime as dt
import os

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

import snl_core as core

VERSION_LABEL = "v4.0"

# One-time manual corrections carried from earlier research passes.
BUILTIN_UPDATES: dict[int, dict[str, object]] = {
    11: {"runtime": 58, "source": "Xumo Play, DIRECTV, Peacock"},
    18: {"runtime": 55, "source": "Fubo TV, Plex XML"},
    27: {"runtime": 50, "source": "EPG (Plex XML), Prime Video"},
    32: {
        "description": '"The Jay Pharoah Show," "Kimye Talk Show," "Zoom Church" and more',
        "status": "Described",
        "source": "Prime Video, Plex XML EPG",
    },
    36: {
        "description": '"Come Back, Barack," "The Katt Williams Show," "Dance Vlog" and more',
        "status": "Described",
        "source": "Sling, Prime Video, Plex XML EPG",
    },
    44: {"runtime": 55, "source": "Prime Video, Plex"},
    51: {
        "description": "Holiday: Drunk Uncle on Christmas, This You Call A Wonderful Life?!, "
        "White House Christmas Cold Open and more",
        "status": "Described",
        "source": "Prime Video, WhatsOnFreeTV, DIRECTV Guide",
    },
    62: {"runtime": 62, "source": "Prime Video"},
}


def _captures_to_updates(captures: list[core.Capture]) -> dict[int, dict[str, object]]:
    """Fold capture files into per-volume patch dicts (last capture wins)."""
    updates: dict[int, dict[str, object]] = {}
    for cap in sorted(captures, key=lambda c: c.air_start or dt.datetime.min):
        patch = updates.setdefault(cap.vol, {})
        if cap.description:
            patch["description"] = cap.description
            patch["status"] = "Described"
        if cap.runtime_min:
            patch["runtime"] = cap.runtime_min
        if cap.air_start:
            patch["air_date"] = cap.air_start.strftime("%Y-%m-%d %H:%M")
        if cap.source:
            patch["source"] = cap.source
    return updates


def apply_updates(ws, volumes: list[core.Volume], updates: dict[int, dict[str, object]]) -> int:
    """Patch only missing cells on incomplete rows. Returns the count changed."""
    by_number = {v.number: v for v in volumes}
    changed_count = 0
    for vol_num, patch in updates.items():
        vol = by_number.get(vol_num)
        if vol is None or not vol.incomplete:
            continue

        row = vol.row
        changed = False
        if "runtime" in patch and vol.runtime_min is None:
            ws.cell(row, core.COL_RUNTIME).value = patch["runtime"]
            changed = True
        if "air_date" in patch and not vol.air_date:
            ws.cell(row, core.COL_AIR_DATE).value = patch["air_date"]
            changed = True
        if "description" in patch and not vol.is_described:
            ws.cell(row, core.COL_DESC).value = patch["description"]
            ws.cell(row, core.COL_STATUS).value = patch.get("status", "Described")
            changed = True
        if "source" in patch and changed:
            ws.cell(row, 8).value = patch["source"]

        if changed:
            changed_count += 1
            print(f"  [UPDATED] Vol. {vol_num}: {patch}")
    return changed_count


def build_missing_audit_sheet(wb, gaps: list[core.Volume]) -> None:
    """Create or rebuild the 'Missing Data Audit' tab linked to the catalog."""
    sheet_name = "Missing Data Audit"
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(title=sheet_name)
    ws.views.sheetView[0].showGridLines = False

    navy = PatternFill("solid", fgColor="2F5496")
    section = PatternFill("solid", fgColor="4472C4")
    calc = PatternFill("solid", fgColor="E2EFDA")
    zebra = PatternFill("solid", fgColor="F2F2F2")
    high = PatternFill("solid", fgColor="FCE4D6")
    med = PatternFill("solid", fgColor="FFF2CC")

    title_font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ver_font = Font(name="Calibri", size=10, italic=True, color="FFFFFF")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    bold = Font(name="Calibri", size=11, bold=True, color="000000")
    data = Font(name="Calibri", size=11, color="000000")
    link = Font(name="Calibri", size=11, underline="single", color="0563C1")

    thin = Side(style="thin", color="D9D9D9")
    med_navy = Side(style="medium", color="2F5496")
    row_border = Border(bottom=thin)

    ws.merge_cells("A1:G1")
    ws["A1"] = "SNL Vault — Missing Data Audit & Capture Queue"
    ws["A1"].font = title_font
    ws["A1"].fill = navy
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws["H1"] = f"Generated {dt.date.today().isoformat()} | {VERSION_LABEL}"
    ws["H1"].font = ver_font
    ws["H1"].fill = navy
    ws["H1"].alignment = Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A3:D3")
    ws["A3"] = "AUDIT SUMMARY (LIVE-LINKED TO MASTER CATALOG)"
    ws["A3"].font = hdr_font
    ws["A3"].fill = section
    ws["A3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    start_data_row = 9
    end_data_row = start_data_row + max(len(gaps), 1) - 1
    kpis = [
        ("Incomplete Volumes in Queue", f"=COUNTA(A{start_data_row}:A{end_data_row})",
         "Volumes missing description, runtime, or air date"),
        ("Missing Descriptions", f"='{core.CATALOG_SHEET}'!B7", "No sketch description published yet"),
        ("Truncated Descriptions", f"='{core.CATALOG_SHEET}'!B6", "Partial sketch names"),
        ("Missing Runtimes Only",
         f'=COUNTIFS(\'{core.CATALOG_SHEET}\'!F{core.FIRST_DATA_ROW}:F{core.LAST_DATA_ROW},"Described",'
         f'\'{core.CATALOG_SHEET}\'!C{core.FIRST_DATA_ROW}:C{core.LAST_DATA_ROW},"")',
         "Described volumes still needing runtime (min)"),
    ]
    for idx, (label, formula, note) in enumerate(kpis, start=4):
        ws.cell(idx, 1, label).font = bold
        c = ws.cell(idx, 2, formula)
        c.font = bold
        c.fill = calc
        c.alignment = Alignment(horizontal="right", vertical="center")
        c.number_format = "#,##0"
        ws.merge_cells(start_row=idx, start_column=3, end_row=idx, end_column=4)
        ws.cell(idx, 3, note).font = data

    headers = ["Vol #", "Volume Title", "Priority", "Status", "Runtime (min)",
               "Missing Field(s)", "Current Listing / Note", "Master Row"]
    hdr_row = 8
    ws.row_dimensions[hdr_row].height = 24
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(hdr_row, col_idx, h)
        cell.font = hdr_font
        cell.fill = navy
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(bottom=med_navy)

    cat = core.CATALOG_SHEET
    for i, gap in enumerate(gaps):
        r = start_data_row + i
        src_r = gap.row
        fill = zebra if i % 2 == 1 else None

        ws.cell(r, 1, f"='{cat}'!A{src_r}").number_format = "0"
        ws.cell(r, 2, f"='{cat}'!B{src_r}")
        ws.cell(r, 3, f'=IF(OR(D{r}="Missing Description",D{r}="Truncated"),"High","Medium")')
        ws.cell(r, 4, f"='{cat}'!F{src_r}")
        ws.cell(r, 5, f'=IF(\'{cat}\'!C{src_r}="","MISSING",\'{cat}\'!C{src_r})')
        ws.cell(
            r, 6,
            f'=MID(IF(OR(D{r}="Missing Description",D{r}="Truncated"),", Description ("&D{r}&")","")'
            f'&IF(E{r}="MISSING",", Runtime (min)","")'
            f'&IF(\'{cat}\'!D{src_r}="",", Air Date",""),3,200)',
        )
        ws.cell(r, 7, f"='{cat}'!G{src_r}")
        ws.cell(r, 8, f'=HYPERLINK("#\'{cat}\'!A{src_r}","Row {src_r} ->")')

        for col_idx in range(1, 9):
            cell = ws.cell(r, col_idx)
            cell.font = link if col_idx == 8 else data
            cell.border = row_border
            cell.alignment = Alignment(
                horizontal="center" if col_idx in (1, 3, 4, 5, 8) else "left",
                vertical="center",
                wrap_text=col_idx in (6, 7),
            )
            if fill:
                cell.fill = fill

    prio_range = f"C{start_data_row}:C{end_data_row}"
    ws.conditional_formatting.add(
        prio_range,
        CellIsRule(operator="equal", formula=['"High"'], fill=high,
                   font=Font(bold=True, color="9C0006")),
    )
    ws.conditional_formatting.add(
        prio_range,
        CellIsRule(operator="equal", formula=['"Medium"'], fill=med,
                   font=Font(bold=True, color="9C6500")),
    )

    ws.auto_filter.ref = f"A{hdr_row}:H{end_data_row}"
    ws.freeze_panes = f"A{start_data_row}"
    for col_idx, w in {1: 10, 2: 24, 3: 12, 4: 22, 5: 15, 6: 36, 7: 54, 8: 14}.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_title_rows = f"{hdr_row}:{hdr_row}"


def update_workbook(input_xlsx, output_xlsx, sources_dir=None) -> tuple[int, list[core.Volume]]:
    wb = openpyxl.load_workbook(input_xlsx)
    ws = wb[core.CATALOG_SHEET]
    volumes = core.read_catalog(input_xlsx)
    gaps_before = core.incomplete_volumes(volumes)
    print(f"Found {len(gaps_before)} volumes with missing or incomplete fields.")

    updates = {k: dict(v) for k, v in BUILTIN_UPDATES.items()}
    if sources_dir:
        for vol, patch in _captures_to_updates(core.read_captures(sources_dir)).items():
            updates.setdefault(vol, {}).update(patch)

    updated_count = apply_updates(ws, volumes, updates)
    ws["H1"] = f"Generated {dt.date.today().isoformat()} | {VERSION_LABEL}"

    build_missing_audit_sheet(wb, _post_update_gaps(ws))

    os.makedirs(os.path.dirname(os.path.abspath(output_xlsx)), exist_ok=True)
    wb.save(output_xlsx)

    remaining = _post_update_gaps(ws)
    print(f"Updated {updated_count} volumes. Remaining incomplete rows: {len(remaining)}")
    for g in remaining:
        print(f"  [REMAINING] Vol. {g.number}: {', '.join(g.missing)}")
    return updated_count, remaining


def _post_update_gaps(ws) -> list[core.Volume]:
    """Re-derive gaps from the in-memory sheet after patching."""
    volumes = []
    for row in range(core.FIRST_DATA_ROW, core.LAST_DATA_ROW + 1):
        raw = ws.cell(row, core.COL_VOL).value
        if raw is None:
            continue
        rt = ws.cell(row, core.COL_RUNTIME).value
        volumes.append(
            core.Volume(
                number=int(raw),
                row=row,
                title=str(ws.cell(row, 2).value or ""),
                runtime_min=int(rt) if isinstance(rt, (int, float)) else None,
                air_date=(str(ws.cell(row, core.COL_AIR_DATE).value).strip()
                          if ws.cell(row, core.COL_AIR_DATE).value else None),
                status=(str(ws.cell(row, core.COL_STATUS).value).strip()
                        if ws.cell(row, core.COL_STATUS).value else None),
                description=(str(ws.cell(row, core.COL_DESC).value).strip()
                             if ws.cell(row, core.COL_DESC).value else None),
            )
        )
    return core.incomplete_volumes(volumes)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Check and update the SNL Vault Excel catalog.")
    parser.add_argument("--input", default="snl_vault_catalog-v6.xlsx", help="Existing .xlsx catalog")
    parser.add_argument("--output", default="snl_vault_catalog-v7.xlsx", help="Output .xlsx path")
    parser.add_argument("--sources", default="./captures", help="Directory of capture files")
    args = parser.parse_args()
    update_workbook(args.input, args.output, args.sources)
