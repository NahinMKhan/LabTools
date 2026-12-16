"""Command-line batch mode: fills every sheet of a closed workbook and saves a copy.
Same rules as the button: only rows marked "si" or "energy" in column C whose file name isn't red; written cells turn
light green.

    python extract_data.py --workbook X.xlsx --logs <folder> --out X_updated.xlsx [--sheet NAME] [--reactants 6,10]
"""
import argparse
import os
import sys

# The portable runtime doesn't put this script's folder on sys.path.
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import openpyxl  # noqa: E402
from openpyxl.styles import Color, PatternFill  # noqa: E402

from fill import (FILLED_THEME, FILLED_TINT, Report, WorkbookReport, add_reactant_rows, is_red, parse_reactants,  # noqa: E402
                  plan_fill, select_rows)
from log_cache import finish_cache, open_cache  # noqa: E402
from log_index import find_inputs  # noqa: E402
from orca_parser import ORCA_SUFFIX  # noqa: E402
from sheet_layout import HEADER_ROWS_TO_SCAN, NOTE_COLUMN, inspect_sheet  # noqa: E402

if hasattr(sys.stdout, "reconfigure"):   # not when imported under pythonw.exe or with stdout redirected
    sys.stdout.reconfigure(encoding="utf-8")

DEFAULT_WORKBOOK = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "example.xlsx")
DEFAULT_LOGS = r"C:\path\to\logs"

FILLED = PatternFill("solid", fgColor=Color(theme=FILLED_THEME, tint=FILLED_TINT))


def font_rgb(cell):
    """(r, g, b) of an explicit RGB font color, else None (openpyxl can't resolve theme colors)."""
    color = cell.font.color if cell.font else None
    if color is None or color.type != "rgb" or not isinstance(color.rgb, str) or len(color.rgb) != 8:
        return None
    return tuple(int(color.rgb[i:i + 2], 16) for i in (2, 4, 6))


def parse_args(argv):
    parser = argparse.ArgumentParser(description="Fill Gaussian energies into every sheet of a workbook (file on disk).")
    parser.add_argument("--workbook", default=DEFAULT_WORKBOOK)
    parser.add_argument("--sheet", default=None, help="only this sheet (default: all sheets)")
    parser.add_argument("--logs", default=DEFAULT_LOGS, help="folder that contains the .log files")
    parser.add_argument("--orca-folder", default=None, help="also look here for _orca.out files (the ORCA folder)")
    parser.add_argument("--out", default=None, help="output workbook (default: <name>_updated.xlsx)")
    parser.add_argument("--report", default=None, help="report text file (default: next to the output)")
    parser.add_argument("--overwrite", action="store_true", help="replace values that are already filled in")
    parser.add_argument("--cache", default=None, help="parse cache file (default: parse_cache.json in LOCALAPPDATA/LabTools)")
    parser.add_argument("--no-cache", action="store_true", help="read every log again, ignore the cache")
    parser.add_argument("--reactants", default=None,
                        help="reactant rows, e.g. 6,10: fills DH (0 K) / DH (298 K) relative to them (CCSD(T) DH too)")
    return parser.parse_args(argv)


def fill_sheet(ws, index, duplicates, overwrite, cache, store=None, orca=None, shown=None, reactants=None):
    """Returns (Report, None) after writing into the sheet, or (None, reason) when the sheet isn't a data sheet."""
    top_rows = [list(r) for r in ws.iter_rows(min_row=1, max_row=min(HEADER_ROWS_TO_SCAN, ws.max_row), values_only=True)]
    layout, scale_cell, scale_value, error = inspect_sheet(top_rows)
    if error:
        return None, error
    start, last = layout.data_start_row, ws.max_row
    if last < start:
        return None, "no rows below the header"

    report = Report(
        sheet=ws.title, scale_cell=scale_cell, scale_value=scale_value,
        columns={f: c.letter for f, c in layout.columns.items()},
    )
    file_col = layout.columns["file"].index
    all_names = [(r, ws.cell(r, file_col).value) for r in range(start, last + 1)]
    notes = {r: ws.cell(r, NOTE_COLUMN).value for r in range(start, last + 1)}
    red = lambda r: is_red(font_rgb(ws.cell(r, file_col)))  # noqa: E731
    names = add_reactant_rows(all_names, select_rows(all_names, notes, red, report), reactants, red, report)
    existing = {
        (r, f): ws.cell(r, col.index).value
        for f, col in layout.columns.items() if f != "file"
        for r in range(start, last + 1)
    }
    old_values = None
    if overwrite and shown is not None:  # the values formula cells showed when the file was last saved in Excel
        old_values = {(r, f): shown.cell(r, col.index).value for (r, f), v in existing.items()
                      if isinstance(v, str) and v.startswith("=") for col in [layout.columns[f]]}
    writes = plan_fill(names, existing, layout, scale_cell, index, duplicates, overwrite, report, cache, store, orca,
                       old_values=old_values, reactants=reactants)
    for f, rows in writes.items():
        col = layout.columns[f].index
        for r, value in rows.items():
            ws.cell(r, col).value = value
            ws.cell(r, col).fill = FILLED
    return report, None


def main(argv=None):
    args = parse_args(argv)
    stem, ext = os.path.splitext(args.workbook)
    out = args.out or f"{stem}_updated{ext}"
    report_path = args.report or f"{os.path.splitext(out)[0]}_extract_report.txt"

    if not os.path.isdir(args.logs):
        print(f"Log folder not found: {args.logs}")
        return 2
    try:
        reactants = None if args.reactants is None else parse_reactants(args.reactants)
    except ValueError as exc:
        print(exc)
        return 5

    wb = openpyxl.load_workbook(args.workbook)
    if args.sheet and args.sheet not in wb.sheetnames:
        print(f"Sheet '{args.sheet}' not found. Sheets: {', '.join(wb.sheetnames)}")
        return 3
    sheets = [wb[args.sheet]] if args.sheet else wb.worksheets
    shown = openpyxl.load_workbook(args.workbook, data_only=True) if args.overwrite else None

    (index, duplicates), orca = find_inputs(args.logs, ORCA_SUFFIX, args.orca_folder)
    print(f"Indexed {len(index)} log files and {len(orca[0])} ORCA outputs under {args.logs}")
    report = WorkbookReport(
        workbook=args.workbook, log_folder=args.logs, logs_indexed=len(index),
        duplicate_names=len(duplicates), orca_indexed=len(orca[0]), orca_folder=args.orca_folder or "",
        overwrite=args.overwrite,
    )
    cache = {}
    store, cache_note = open_cache(args.cache, args.no_cache)
    for ws in sheets:
        sheet_report, skip_reason = fill_sheet(ws, index, duplicates, args.overwrite, cache, store, orca,
                                               shown[ws.title] if shown else None, reactants)
        if sheet_report:
            report.sheets.append(sheet_report)
        else:
            report.skipped.append((ws.title, skip_reason))
    finish_cache(store, cache_note, report)

    if not report.sheets:
        print("\n".join(report.summary_lines()))
        print("No sheet could be filled, nothing was saved.")
        return 1

    wb.save(out)
    with open(report_path, "w", encoding="utf-8") as fh:
        fh.write(report.to_text())
    print("\n".join(report.summary_lines()))
    print(f"Saved to {out}")
    print(f"Report: {report_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
