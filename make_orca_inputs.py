r"""Writes the ORCA DLPNO-CCSD(T) input (<name>_orca.inp) for every "si" row of one sheet (button "Make ORCA Inputs").

Rows marked "si" in column C whose file name isn't red ("energy" rows are Gaussian-only: skipped). Inputs follow the
reference layout:
an Orca folder (with an empty Orca\Output for ORCA's results) next to each Gaussian log. With --orca-folder (chosen
with the "ORCA Folder" button) the log folder's subfolders are recreated there instead, each with its Orca folder. A row is skipped
(and the report says why) when its log is missing, duplicated, didn't finish normally or doesn't end on an optimized
geometry, or when an input with that name already exists where it would go (existing inputs are never replaced).
The workbook is only read, never changed.

    python make_orca_inputs.py --workbook X.xlsx --sheet NAME --logs <folder> [--orca-folder DIR] [--nprocs 50]
                               [--maxcore 8000] [--report FILE]

If the workbook is open in Excel its current contents are read from there (the button), otherwise from the file.
Exit codes: 0 ok, 1 sheet has no File Name column, 2 log folder missing, 3 workbook or sheet not found, 4 error,
5 invalid --nprocs/--maxcore.
"""
import argparse
import os
import sys
import traceback
from dataclasses import dataclass, field
from datetime import datetime

# The portable runtime doesn't put this script's folder on sys.path, and the shared folder may not be writable.
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.dont_write_bytecode = True

from fill import count_lines, is_empty, is_marked, is_red, row_marker  # noqa: E402
from log_index import build_file_index, find_log_file  # noqa: E402
from orca_input import (DEFAULT_MAXCORE, DEFAULT_NPROCS, INPUT_SUFFIX, OUTPUT_FOLDER, input_path,  # noqa: E402
                        input_text, positive_whole_number, read_geometry)
from orca_parser import orca_name  # noqa: E402
from sheet_layout import HEADER_ROWS_TO_SCAN, NOTE_COLUMN, find_columns  # noqa: E402

if hasattr(sys.stdout, "reconfigure"):   # stdout is None under pythonw.exe (the button)
    sys.stdout.reconfigure(encoding="utf-8")


@dataclass
class InputsReport:
    sheet: str = ""
    marked_rows: int = 0                           # marked "si" or "energy" (red ones included)
    energy_skipped: list = field(default_factory=list)  # (row, name): "energy" rows get no ORCA input
    nprocs: int = DEFAULT_NPROCS
    maxcore: int = DEFAULT_MAXCORE
    written: list = field(default_factory=list)    # (row, name, path)
    existing: list = field(default_factory=list)   # (row, name, path of the input already there)
    red_skipped: list = field(default_factory=list)  # (row, name)
    no_log: list = field(default_factory=list)     # (row, name, reason)
    failed: list = field(default_factory=list)     # (row, name, reason)
    destination: str = ""                           # where the inputs go (shown in the pop-up)

    def popup_lines(self):
        title = f"Sheet: {self.sheet}"
        if not self.marked_rows:
            return [title, "No rows marked 'si' in column C, so no inputs were made."]
        reasons = {}
        for _, _, reason in self.failed:
            reasons[reason] = reasons.get(reason, 0) + 1
        marked = (f"{self.marked_rows} rows marked si" if not self.energy_skipped else
                  f"{self.marked_rows} rows marked: {self.marked_rows - len(self.energy_skipped)} si, "
                  f"{len(self.energy_skipped)} energy")
        lines = [f"{title}   ({marked})", "", "ORCA inputs (_orca.inp)"]
        lines += count_lines([
            (len(self.written), "written"),
            (len(self.existing), "already exist (left unchanged)"),
            (len(self.red_skipped), "skipped - file name in red"),
            (len(self.energy_skipped), "skipped - energy-only row (no ORCA)"),
            (len(self.no_log), "skipped - no matching .log file (or several)"),
            *[(n, "skipped - " + reason) for reason, n in reasons.items()],
        ])
        if self.destination:
            lines += ["", f"Inputs folder: {self.destination}"]
        lines.append(f"ORCA settings: {self.nprocs} processors (nprocs), {self.maxcore} MB per processor (maxcore)")
        return lines

    def to_text(self, workbook, log_folder):
        out = [*self.popup_lines(), "", "--- Details ---", "Make ORCA Inputs report",
               f"Date: {datetime.now():%Y-%m-%d %H:%M}", f"Workbook: {workbook}", f"Log folder: {log_folder}", ""]
        # Problems first; the long lists (already there, written: about 300 lines each) at the end.
        sections = (
            ("Not written, the Gaussian job can't be used:", self.failed),
            ("Not written, no matching .log file:", self.no_log),
            ("Skipped, file name in red:", [(r, n, "") for r, n in self.red_skipped]),
            ("Skipped, energy-only rows (Gaussian columns only, no ORCA):", [(r, n, "") for r, n in self.energy_skipped]),
            ("Already exist (left unchanged):", self.existing),
            ("Written:", [(r, n, p) for r, n, p in self.written]),
        )
        for title, items in sections:
            if items:
                out.append(title)
                out += [f"  row {r}: {n}" + (f"  ->  {extra}" if extra else "") for r, n, extra in items]
                out.append("")
        return "\n".join(out)


def make_inputs(names, logs, inputs, report, log_root=None, dest_root=None, progress=None,
                nprocs=DEFAULT_NPROCS, maxcore=DEFAULT_MAXCORE):
    """Writes the inputs. names: [(row, name)] of the "si", non-red rows; logs/inputs: (index, duplicates) of the
    .log files and of the _orca.inp files that already exist where inputs go. dest_root: a folder chosen for the
    inputs (the log folder's subfolders are recreated in it), or None for an Orca folder next to each log."""
    log_index, log_dups = logs
    inp_index, inp_dups = inputs
    for done, (row, name) in enumerate(names):
        if progress:
            progress(done, len(names))
        key = (orca_name(name) + ".inp").lower()
        if key in inp_index or key in inp_dups:
            report.existing.append((row, name, inp_index.get(key) or inp_dups[key][0]))
            continue
        log, reason = find_log_file(name, log_index, log_dups)
        if log is None:
            report.no_log.append((row, name, reason))
            continue
        geometry = read_geometry(log)
        if geometry.error:
            report.failed.append((row, name, geometry.error))
            continue
        path = input_path(log, log_root, dest_root)
        try:
            # The lab's layout: <...>\Orca\<name>_orca.inp, ORCA's results later in <...>\Orca\Output
            os.makedirs(os.path.join(os.path.dirname(path), OUTPUT_FOLDER), exist_ok=True)
            with open(path, "xb") as fh:       # "x": never replaces a file, even one made a moment ago
                fh.write(input_text(geometry, nprocs, maxcore).encode("ascii"))
        except OSError as exc:
            report.failed.append((row, name, f"could not write {path}: {exc.strerror or exc}"))
            continue
        inp_index[key] = path
        report.written.append((row, name, path))


def choose_rows(names, notes, name_is_red, report):
    chosen = []
    for row, name in names:
        marker = row_marker(notes.get(row)) if not is_empty(name) and isinstance(name, str) else None
        if marker is None:
            continue
        report.marked_rows += 1
        if marker == "energy":
            report.energy_skipped.append((row, name))
        elif name_is_red(row):
            report.red_skipped.append((row, name))
        else:
            chosen.append((row, name.strip()))
    return chosen


def rows_from_excel(book, sheet_name):
    """(names, notes, red rows) read from the workbook open in Excel, or None when it has no File Name column."""
    from run_from_excel import as_grid, red_rows
    sheet = book.sheets[sheet_name]
    last = sheet.used_range.last_cell
    top = as_grid(sheet.range((1, 1), (min(HEADER_ROWS_TO_SCAN, last.row), last.column)).value)
    layout = find_columns(top)
    if "file" not in layout.columns:
        return None
    start, col = layout.data_start_row, layout.columns["file"]
    if last.row < start:
        return [], {}, set()
    names = [(start + i, r[0]) for i, r in enumerate(as_grid(sheet.range((start, col.index), (last.row, col.index)).value))]
    notes = {start + i: r[0] for i, r in
             enumerate(as_grid(sheet.range((start, NOTE_COLUMN), (last.row, NOTE_COLUMN)).value))}
    marked = [r for r, n in names if isinstance(n, str) and n.strip() and is_marked(notes.get(r))]
    return names, notes, red_rows(sheet, col.letter, marked)


def rows_from_file(ws):
    from extract_data import font_rgb
    top = [list(r) for r in ws.iter_rows(min_row=1, max_row=min(HEADER_ROWS_TO_SCAN, ws.max_row), values_only=True)]
    layout = find_columns(top)
    if "file" not in layout.columns:
        return None
    start, col = layout.data_start_row, layout.columns["file"].index
    rows = range(start, ws.max_row + 1)
    names = [(r, ws.cell(r, col).value) for r in rows]
    notes = {r: ws.cell(r, NOTE_COLUMN).value for r in rows}
    red = {r for r in rows if is_red(font_rgb(ws.cell(r, col)))}
    return names, notes, red


def open_book(path):
    """The book open in Excel (xlwings) if it is open, else None."""
    try:
        from run_from_excel import find_open_book
        return find_open_book(path)
    except Exception:
        return None


def run(args):
    nprocs, error = positive_whole_number(args.nprocs, "The number of processors (nprocs)")
    maxcore, error2 = positive_whole_number(args.maxcore, "The memory per processor (maxcore, in MB)")
    if error or error2:
        return 5, "Make ORCA Inputs did not run: " + (error or error2)
    if not os.path.isdir(args.logs):
        return 2, f"Log folder not found: {args.logs}"
    progress = None                                 # set when run from the button (the workbook is open in Excel)
    book = open_book(args.workbook)
    if book is not None:
        if args.sheet not in [ws.Name for ws in book.api.Worksheets]:
            return 3, f"Sheet '{args.sheet}' not found in {book.name}"
        from run_from_excel import excel_progress
        progress = excel_progress(book.app)        # the button: a bar in Excel's status bar
        progress("reading the sheet (file names, si/energy marks, red names)", 0.0)
        rows = rows_from_excel(book, args.sheet)
    else:
        import openpyxl
        if not os.path.isfile(args.workbook):
            return 3, f"Workbook not found: {args.workbook}"
        wb = openpyxl.load_workbook(args.workbook)
        if args.sheet not in wb.sheetnames:
            return 3, f"Sheet '{args.sheet}' not found in {os.path.basename(args.workbook)}"
        rows = rows_from_file(wb[args.sheet])
    report = InputsReport(sheet=args.sheet, nprocs=nprocs, maxcore=maxcore)
    if rows is None:
        return 1, f"Sheet: {args.sheet}\nCould not find a 'File Name' column in the first {HEADER_ROWS_TO_SCAN} rows."
    names, notes, red = rows
    chosen = choose_rows(names, notes, lambda r: r in red, report)
    if book is not None:
        progress("finding .log files", 0.03)
    # Default: an Orca folder next to each log. A chosen folder gets the same subfolders, each with its Orca folder.
    # An input that already exists anywhere under the destination is kept.
    dest = args.orca_folder if args.orca_folder and not same_folder(args.orca_folder, args.logs) else None
    if dest:
        report.destination = f"{dest} (the log folder's subfolders, each with an Orca folder)"
        logs = build_file_index(args.logs)[".log"]
        existing = build_file_index(dest, (INPUT_SUFFIX,))[INPUT_SUFFIX]
    else:
        report.destination = "an Orca folder next to each log"
        found = build_file_index(args.logs, (".log", INPUT_SUFFIX))
        logs, existing = found[".log"], found[INPUT_SUFFIX]
    step = progress.part(f"writing ORCA inputs ({len(chosen)} rows)", 0.05, 1.0) if progress else None
    make_inputs(chosen, logs, existing, report, args.logs, dest, step, nprocs, maxcore)
    if progress:
        progress("done", 1.0)
    return 0, report


def same_folder(a, b):
    return os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))


def default_report_path(workbook, sheet):
    return os.path.join(os.path.dirname(os.path.abspath(workbook)), f"{sheet}_orca_inputs_report.txt")


def parse_args(argv):
    parser = argparse.ArgumentParser(description="Write ORCA DLPNO-CCSD(T) inputs for the si rows of one sheet.")
    parser.add_argument("--workbook", required=True)
    parser.add_argument("--sheet", required=True)
    parser.add_argument("--logs", required=True, help="folder that contains the .log files")
    parser.add_argument("--orca-folder", default=None,
                        help="recreate the log folder's subfolders here, each with an Orca folder (default: next to each log)")
    parser.add_argument("--nprocs", default=str(DEFAULT_NPROCS), help=f"processors, %%pal nprocs (default {DEFAULT_NPROCS})")
    parser.add_argument("--maxcore", default=str(DEFAULT_MAXCORE),
                        help=f"memory per processor in MB, %%maxcore (default {DEFAULT_MAXCORE})")
    parser.add_argument("--report", default=None, help="report file (default: <sheet>_orca_inputs_report.txt)")
    return parser.parse_args(argv)


def main(argv=None):
    args = parse_args(argv)
    report_path = args.report or default_report_path(args.workbook, args.sheet)
    try:
        code, result = run(args)
        text = result if isinstance(result, str) else result.to_text(args.workbook, args.logs)
    except Exception:
        code, text = 4, "Make ORCA Inputs failed:\n---\n" + traceback.format_exc()
    with open(report_path, "w", encoding="utf-8") as fh:
        fh.write(text + "\n")
    # Only the short summary: the add-in starts Python with an output pipe it never reads, and a long print fills the
    # pipe's buffer and blocks Python forever (the whole report, ~60 KB for 300 rows, did).
    print(text.split("\n---")[0])
    return code


if __name__ == "__main__":
    sys.exit(main())
