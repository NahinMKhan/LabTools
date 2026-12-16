"""Entry point for the Excel button: writes into the workbook that is already open in Excel.

Fills the sheet named by --sheet (the button passes the active sheet), or every worksheet without it.
Only rows whose column C note is marked "si" or "energy" ("energy": Gaussian columns only, nothing from ORCA) and whose
file name isn't red are filled; written cells turn light green.
With --reactants (the button asks for them) the DH (0 K) / DH (298 K) columns are filled relative to those rows, and the
CCSD(T) DH (eV) columns use the same rows.
Exit codes: 0 ok, 1 no sheet could be filled, 2 log folder missing, 3 workbook or sheet not found, 4 unexpected error,
5 reactant rows not understood.
"""
import argparse
import os
import sys
import traceback

# The portable runtime doesn't put this script's folder on sys.path, and the shared folder may not be writable.
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.dont_write_bytecode = True

import xlwings as xw  # noqa: E402

from fill import (Progress, FILLED_TINT, Report, WorkbookReport, add_reactant_rows, is_marked, is_red,  # noqa: E402
                  parse_reactants, plan_fill, range_addresses, select_rows)
from log_cache import finish_cache, open_cache  # noqa: E402
from log_index import find_inputs  # noqa: E402
from orca_parser import ORCA_SUFFIX  # noqa: E402
from sheet_layout import HEADER_ROWS_TO_SCAN, NOTE_COLUMN, inspect_sheet  # noqa: E402

XL_THEME_ACCENT6 = 10   # Excel's number for accent 6 (openpyxl counts it as 9)


def parse_args(argv):
    parser = argparse.ArgumentParser()
    parser.add_argument("--workbook", required=True, help="full path of the workbook open in Excel")
    parser.add_argument("--sheet", default=None, help="only this sheet (default: all sheets)")
    parser.add_argument("--logs", required=True)
    parser.add_argument("--orca-folder", default=None, help="also look here for _orca.out files (the ORCA folder)")
    parser.add_argument("--overwrite", default="false")
    parser.add_argument("--in-place", action="store_true", help="the workbook is the original, not a copy (report only)")
    parser.add_argument("--cache", default=None, help="parse cache file (default: parse_cache.json in LOCALAPPDATA/LabTools)")
    parser.add_argument("--no-cache", action="store_true", help="read every log again, ignore the cache")
    parser.add_argument("--report", default=None)
    parser.add_argument("--reactants", default=None, help="reactant rows, e.g. 6,10 (DH columns); \"\" or 0 = none")
    return parser.parse_args(argv)


def default_report_path(workbook):
    stem = os.path.splitext(workbook)[0]
    return f"{stem}_extract_report.txt"


def find_open_book(path):
    target = os.path.normcase(path)
    name = os.path.basename(target)
    by_name = []
    for app in xw.apps:
        for book in app.books:
            if os.path.normcase(book.fullname) == target:
                return book
            if os.path.normcase(book.name) == name:
                by_name.append(book)
    return by_name[0] if len(by_name) == 1 else None


def as_grid(data):
    if data is None:
        return [[None]]
    if not isinstance(data, (list, tuple)):
        return [[data]]
    return [list(r) if isinstance(r, (list, tuple)) else [r] for r in data]


def apply_writes(sheet, layout, writes, existing, start, last, progress=None):
    """One write per column: untouched cells get their current formula text written back unchanged.
    The written cells are then colored light green, a few multi-area ranges per column.
    progress(done, total) is called per column written and per column colored."""
    steps = 2 * len(writes)
    for i, (f, rows) in enumerate(writes.items()):
        if progress:
            progress(i, steps)
        col = layout.columns[f].index
        column = [[existing.get((r, f), "")] for r in range(start, last + 1)]
        for r, value in rows.items():
            column[r - start] = [value]
        sheet.range((start, col), (last, col)).formula = column
    for i, (f, rows) in enumerate(writes.items(), len(writes)):
        if progress:
            progress(i, steps)
        for address in range_addresses(layout.columns[f].letter, sorted(rows)):
            interior = sheet.api.Range(address).Interior
            interior.ThemeColor = XL_THEME_ACCENT6
            interior.TintAndShade = FILLED_TINT


def bgr_to_rgb(color):
    """Excel's Font.Color (a BGR number, theme colors already resolved) as (r, g, b); None for mixed colors."""
    if color is None:
        return None
    color = int(color)
    return color & 0xFF, (color >> 8) & 0xFF, (color >> 16) & 0xFF


def red_rows(sheet, letter, rows):
    """The rows (of `rows`, sorted) whose cell in column `letter` has a red font.

    Each call into another process's Excel costs time, so whole blocks are asked at once: a block with one font color
    answers for all its rows, and only mixed blocks are split (about 400 calls on the NH2 sheet instead of ~1,000).
    """
    api, found = sheet.api, set()

    def walk(lo, hi, todo):
        rgb = bgr_to_rgb(api.Range(f"{letter}{lo}:{letter}{hi}").Font.Color)
        if rgb is not None or lo == hi:
            if is_red(rgb):
                found.update(todo)
            return
        mid = (lo + hi) // 2
        for a, b in ((lo, mid), (mid + 1, hi)):
            part = [r for r in todo if a <= r <= b]
            if part:
                walk(part[0], part[-1], part)

    if rows:
        walk(rows[0], rows[-1], rows)
    return found


def excel_error_text(exc):
    info = getattr(exc, "excepinfo", None)
    text = info[2] if info and len(info) > 2 and info[2] else str(exc)
    return " ".join(str(text).split())[:200]


def show_status(app, text):
    """Shows text in Excel's status bar (the add-in clears it when Python exits); never stops the run."""
    try:
        app.status_bar = text
    except Exception:
        pass


def excel_progress(app):
    """A fill.Progress drawing a bar with a percentage in Excel's status bar."""
    return Progress(lambda text: show_status(app, text))


def fill_sheet(sheet, index, duplicates, overwrite, cache, store=None, orca=None, reactants=None):
    """Returns (Report, None), or (None, reason) when the sheet isn't a data sheet."""
    last_cell = sheet.used_range.last_cell
    last_row, last_col = last_cell.row, last_cell.column
    top_rows = as_grid(sheet.range((1, 1), (min(HEADER_ROWS_TO_SCAN, last_row), last_col)).value)
    layout, scale_cell, scale_value, error = inspect_sheet(top_rows)
    if error:
        return None, error
    start = layout.data_start_row
    if last_row < start:
        return None, "no rows below the header"

    report = Report(
        sheet=sheet.name, scale_cell=scale_cell, scale_value=scale_value,
        columns={f: c.letter for f, c in layout.columns.items()},
    )
    progress = excel_progress(sheet.book.app)
    progress("reading the sheet (file names and si/energy marks)", 0.01)
    file_col = layout.columns["file"].index
    name_grid = as_grid(sheet.range((start, file_col), (last_row, file_col)).value)
    names = [(start + i, row[0]) for i, row in enumerate(name_grid)]
    note_grid = as_grid(sheet.range((start, NOTE_COLUMN), (last_row, NOTE_COLUMN)).value)
    notes = {start + i: row[0] for i, row in enumerate(note_grid)}
    marked = [r for r, name in names if isinstance(name, str) and name.strip()
              and (is_marked(notes.get(r)) or r in (reactants or ()))]
    progress("reading the sheet (checking for red file names)", 0.02)
    red = red_rows(sheet, layout.columns["file"].letter, marked)
    names = add_reactant_rows(names, select_rows(names, notes, lambda r: r in red, report), reactants,
                              lambda r: r in red, report)
    existing, old_values = {}, {}
    for i, (f, col) in enumerate(layout.columns.items()):
        progress("reading the sheet (values already filled in)", 0.03 + 0.02 * i / len(layout.columns))
        if f == "file":
            continue
        cells = sheet.range((start, col.index), (last_row, col.index))
        grid = as_grid(cells.formula)
        for i, row in enumerate(grid):
            existing[(start + i, f)] = row[0]
        if overwrite:                    # what formula cells show now, to describe the cells "Replace" changes
            for i, row in enumerate(as_grid(cells.value)):
                if isinstance(grid[i][0], str) and grid[i][0].startswith("="):
                    old_values[(start + i, f)] = row[0]

    writes = plan_fill(names, existing, layout, scale_cell, index, duplicates, overwrite, report, cache, store, orca,
                       progress, old_values, reactants)
    try:
        apply_writes(sheet, layout, writes, existing, start, last_row,
                     progress.part("writing values into the sheet and coloring them green", 0.92, 1.0))
    except Exception as exc:
        report.write_error = excel_error_text(exc)
        report.filled = report.ccsd_filled = 0
    progress("done", 1.0)
    return report, None


def run(args):
    if not os.path.isdir(args.logs):
        return 2, f"Log folder not found: {args.logs}"
    try:
        reactants = None if args.reactants is None else parse_reactants(args.reactants)
    except ValueError as exc:
        return 5, str(exc)

    book = find_open_book(args.workbook)
    if book is None:
        return 3, f"Workbook is not open in Excel: {args.workbook}"
    sheet_names = [ws.Name for ws in book.api.Worksheets]
    if args.sheet:
        if args.sheet not in sheet_names:
            return 3, f"Sheet '{args.sheet}' not found in {book.name}"
        sheet_names = [args.sheet]

    overwrite = str(args.overwrite).lower() in ("true", "1", "yes")
    excel_progress(book.app)("finding .log and _orca.out files", 0.0)
    (index, duplicates), orca = find_inputs(args.logs, ORCA_SUFFIX, args.orca_folder)
    report = WorkbookReport(
        workbook=book.fullname, log_folder=args.logs, logs_indexed=len(index),
        duplicate_names=len(duplicates), orca_indexed=len(orca[0]), orca_folder=args.orca_folder or "",
        overwrite=overwrite, in_place=args.in_place,
    )

    app = book.app
    previous_calculation = app.calculation
    app.screen_updating = False
    app.calculation = "manual"
    cache = {}
    store, cache_note = open_cache(args.cache, args.no_cache)
    try:
        for name in sheet_names:
            sheet_report, skip_reason = fill_sheet(book.sheets[name], index, duplicates, overwrite, cache, store, orca,
                                                   reactants)
            if sheet_report:
                report.sheets.append(sheet_report)
            else:
                report.skipped.append((name, skip_reason))
    finally:
        app.calculation = previous_calculation
        app.screen_updating = True
    finish_cache(store, cache_note, report)

    if not report.sheets:
        return 1, report
    return 0, report


def main(argv=None):
    args = parse_args(argv)
    report_path = args.report or default_report_path(args.workbook)
    try:
        code, outcome = run(args)
    except Exception:
        code, outcome = 4, "Unexpected error:\n" + traceback.format_exc()

    if isinstance(outcome, WorkbookReport):
        text = outcome.to_text()
        if code == 1:
            text = text.replace("Extract Data report", "Extract Data: no sheet could be filled", 1)
    else:
        text = f"Extract Data failed (exit code {code})\n{outcome}\n"
    try:
        with open(report_path, "w", encoding="utf-8") as fh:
            fh.write(text)
    except OSError:
        pass
    sys.stdout.reconfigure(encoding="utf-8")
    print("\n".join(outcome.summary_lines()) if isinstance(outcome, WorkbookReport) else outcome)
    return code


if __name__ == "__main__":
    sys.exit(main())
