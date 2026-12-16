r"""Entry point of the "Extract AP" button: fills the approximate spin projection (AP) rows of one sheet.

The add-in first saves the workbook as <workbook>_AP.xlsx and opens that copy; this works in the copy only. It fills
the yellow "<name>_1_3" / "AP" rows (added by Make AP Inputs) from the <name>_1_3.log results (ap_fill.plan_ap): only
empty cells, or every AP cell with --overwrite true ("Rewrite the AP rows", each changed cell listed in the report).
It never adds rows: structures that need AP but have no rows yet are listed ("run Make AP Inputs first"). The rows
keep their yellow. Extract Data never touches them.

    python extract_ap.py --workbook X_AP.xlsx --sheet NAME --logs <folder> [--ap-folder <folder>] [--overwrite true]
                         [--reactants 6,10] [--report FILE]

Exit codes: 0 ok, 1 not a data sheet, 2 log folder missing, 3 workbook or sheet not found, 4 error,
5 reactant rows not understood.
"""
import argparse
import os
import sys
import traceback
from datetime import datetime

# The portable runtime doesn't put this script's folder on sys.path, and the shared folder may not be writable.
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.dont_write_bytecode = True

from ap_fill import ApReport, plan_ap, rows_to_add  # noqa: E402
from fill import choose_reference, parse_reactants  # noqa: E402
from log_index import build_file_index, with_folder  # noqa: E402
from run_from_excel import as_grid, excel_progress, find_open_book, red_rows  # noqa: E402
from sheet_layout import HEADER_ROWS_TO_SCAN, NOTE_COLUMN, inspect_sheet  # noqa: E402
from thermo import DFT_DH_PAIRS  # noqa: E402

if hasattr(sys.stdout, "reconfigure"):   # stdout is None under pythonw.exe (the button)
    sys.stdout.reconfigure(encoding="utf-8")


def read_sheet(sheet, layout):
    """(names, notes, existing (row, field) -> formula or value, last row) of a data sheet."""
    start, last = layout.data_start_row, sheet.used_range.last_cell.row
    column = lambda c: as_grid(sheet.range((start, c), (last, c)).formula)  # noqa: E731
    names = [(start + i, r[0] or None) for i, r in enumerate(column(layout.columns["file"].index))]
    notes = {start + i: r[0] for i, r in enumerate(column(NOTE_COLUMN))}
    existing = {}
    for f, col in layout.columns.items():
        if f != "file":
            for i, r in enumerate(column(col.index)):
                existing[(start + i, f)] = r[0] if r[0] != "" else None
    return names, notes, existing, last


def write_cells(sheet, layout, writes, existing, start, last):
    """One write per column (as run_from_excel.apply_writes, untouched cells get their own content back), no colour."""
    for f, rows in writes.items():
        col = layout.columns[f].index
        values = [[existing.get((r, f)) if existing.get((r, f)) is not None else ""] for r in range(start, last + 1)]
        for r, value in rows.items():
            values[r - start] = [value]
        sheet.range((start, col), (last, col)).formula = values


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
    if args.sheet not in [ws.Name for ws in book.api.Worksheets]:
        return 3, f"Sheet '{args.sheet}' not found in {book.name}"
    sheet = book.sheets[args.sheet]
    progress = excel_progress(book.app)
    progress("reading the sheet", 0.02)
    last_cell = sheet.used_range.last_cell
    top = as_grid(sheet.range((1, 1), (min(HEADER_ROWS_TO_SCAN, last_cell.row), last_cell.column)).value)
    layout, _, _, error = inspect_sheet(top)
    if error:
        return 1, f"Sheet: {args.sheet}\n{error}"
    letters = {k: c.letter for k, c in layout.columns.items()}
    report = ApReport(sheet=args.sheet, overwrite=str(args.overwrite).lower() in ("true", "1", "yes"))

    progress("finding .log files", 0.05)
    logs = with_folder(build_file_index(args.logs)[".log"], args.ap_folder)
    names, notes, existing, last = read_sheet(sheet, layout)
    marked = [r for r, n in names if isinstance(n, str) and n.strip() and notes.get(r)]
    red = red_rows(sheet, layout.columns["file"].letter, marked)
    s2 = {r: existing.get((r, "s2_before")) for r, _ in names}

    progress("checking which structures need AP", 0.15)
    report.missing = rows_to_add(names, notes, red, s2, logs, report)    # only reported: Make AP Inputs adds rows

    ref = None
    if reactants:
        ref, note = choose_reference(existing, letters, {}, reactants, DFT_DH_PAIRS, "scaled_h0k",
                                     "scaled H(0K) / H(298K) value")
        report.dh_note = f"relative to {note}" if ref is not None else f"not written ({note})"
    elif reactants is not None:
        report.dh_note = "not written (no reactant rows given)"
    progress("reading the _1_3.log files", 0.6)
    writes = plan_ap(names, existing, letters, logs, report.overwrite, report, ref)
    if writes:
        progress("writing the AP rows", 0.85)
        write_cells(sheet, layout, writes, existing, layout.data_start_row, last)
    progress("done", 1.0)
    return 0, report


def report_text(report, args):
    lines = [*report.popup_lines(), "", "--- Details ---", "Extract AP report", f"Date: {datetime.now():%Y-%m-%d %H:%M}",
             f"Workbook: {args.workbook}", f"Log folder: {args.logs}", f"AP folder: {args.ap_folder or '(none)'}"]
    return "\n".join(lines + report.details_lines())


def parse_args(argv):
    parser = argparse.ArgumentParser(description="Fill the AP rows of one sheet (in the _AP copy).")
    parser.add_argument("--workbook", required=True, help="full path of the workbook open in Excel (the _AP copy)")
    parser.add_argument("--sheet", required=True)
    parser.add_argument("--logs", required=True, help="folder with the structures' .log files")
    parser.add_argument("--ap-folder", default=None, help="folder with the _1_3.log results (also searched: --logs)")
    parser.add_argument("--overwrite", default="false", help="true: rewrite every AP cell; false: only empty ones")
    parser.add_argument("--reactants", default=None, help="reactant rows for the AP rows' DH (298 K), e.g. 6,10")
    parser.add_argument("--report", default=None)
    return parser.parse_args(argv)


def main(argv=None):
    args = parse_args(argv)
    report_path = args.report or os.path.join(os.path.dirname(os.path.abspath(args.workbook)),
                                              f"{args.sheet}_ap_report.txt")
    try:
        code, result = run(args)
        text = result if isinstance(result, str) else report_text(result, args)
    except Exception:
        code, text = 4, "Extract AP failed:\n---\n" + traceback.format_exc()
    with open(report_path, "w", encoding="utf-8") as fh:
        fh.write(text + "\n")
    print(text.split("\n---")[0])       # short: the add-in never reads this pipe (see make_orca_inputs.py)
    return code


if __name__ == "__main__":
    sys.exit(main())
