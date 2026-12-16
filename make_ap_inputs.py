r"""Writes the triplet input (<name>_1_3.gjf) for every structure of one sheet that needs AP (button "Make AP Inputs").

Approximate spin projection (AP) corrects a broken-symmetry singlet with the triplet at the same geometry. A structure
needs it when it is marked si, its name isn't red, its S**2 before annihilation on the sheet is above 0 and its own log
is a singlet (doublets, S**2 about 0.75, don't). Structures that already have a yellow "<name>_1_3" row count too. The
input is made from <name>.log: its optimized geometry and charge, multiplicity 3 (ap_input.py). All inputs go into one
folder (the button: a chosen folder or a new AP_<sheet name> folder). A structure is skipped, and the report says why, when
its S**2 before is 0 or blank, its log is missing, duplicated, didn't finish normally or doesn't end on an optimized
geometry, or when the input already exists there (inputs are never replaced).
With --add-rows true (the button) it first adds the two yellow rows, "<name>_1_3" and "AP", under every structure that
needs AP and doesn't have them yet, and an "AP" row under every "<name>_1_3" row that has none right below it (or
writes "AP" back into a yellow row there whose label was cleared), in the open workbook: the add-in runs it on
<workbook>_AP.xlsx, a copy it has just made, and saves that. Extract AP later fills the rows, in that _AP workbook.

    python make_ap_inputs.py --workbook X.xlsx --sheet NAME --logs <folder> --ap-folder <folder>
                             [--nprocs 60] [--mem 60GB] [--report FILE]

Exit codes: 0 ok, 1 sheet has no File Name column, 2 log folder missing, 3 workbook or sheet not found, 4 error,
5 invalid --nprocs/--mem.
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

from ap_input import (DEFAULT_MEMORY, DEFAULT_NPROCS, INPUT_EXTENSION, input_text, memory_text,  # noqa: E402
                      TRIPLET_SUFFIX, needs_ap, structure_name)
from ap_fill import YELLOW, is_ap_row_name, missing_ap_rows, rows_to_add  # noqa: E402
from fill import count_lines, is_empty, row_marker  # noqa: E402
from log_index import build_file_index, find_log_file  # noqa: E402
from make_orca_inputs import open_book, rows_from_excel, rows_from_file  # noqa: E402
from orca_input import positive_whole_number, read_geometry  # noqa: E402
from sheet_layout import HEADER_ROWS_TO_SCAN, find_columns  # noqa: E402

if hasattr(sys.stdout, "reconfigure"):   # stdout is None under pythonw.exe (the button)
    sys.stdout.reconfigure(encoding="utf-8")


@dataclass
class ApReport:
    sheet: str = ""
    rows: int = 0                                  # structures that may need AP (see ap_structures)
    by_rule: int = 0                               # of those, found by the rule (no _1_3 row on the sheet yet)
    nprocs: int = DEFAULT_NPROCS
    memory: str = DEFAULT_MEMORY
    folder: str = ""
    written: list = field(default_factory=list)    # (row, name, path)
    existing: list = field(default_factory=list)   # (row, name, path)
    repeated: list = field(default_factory=list)   # (row, name, "same name as row N"): one input per name
    not_needed: list = field(default_factory=list)  # (row, name, why): the structure's S**2 before is 0 or blank
    not_singlet: list = field(default_factory=list)  # (row, name, why): found by the rule, but a doublet etc.
    no_log: list = field(default_factory=list)     # (row, name, reason)
    failed: list = field(default_factory=list)     # (row, name, reason)
    rows_added: list = field(default_factory=list)  # (structure row before adding, name): got their two yellow rows
    ap_rows_added: list = field(default_factory=list)  # (_1_3 row before adding, name, how): got their AP row back
    not_inserted: list = field(default_factory=list)  # (row, name, why): si with S**2 > 0, but its log can't be used
    rows_not_added: str = ""                       # why rows that were needed weren't added

    def popup_lines(self):
        title = f"Sheet: {self.sheet}"
        added = []
        if self.rows_added:
            added.append(f"{len(self.rows_added)} structures got their two yellow rows (_1_3 and AP)")
        if self.ap_rows_added:
            added.append(f"{len(self.ap_rows_added)} _1_3 rows got back the missing AP row right below them")
        if added:
            added += ["The workbook is saved.", ""]
        if self.rows_not_added:
            added = [f"Yellow rows NOT added: {self.rows_not_added}", ""]
        if not self.rows:
            return [title, "No structure needs AP on this sheet (si rows with S**2 before above 0, or rows named "
                           "<name>_1_3), so no inputs were made."]
        reasons = {}
        for _, _, reason in self.failed:
            reasons[reason] = reasons.get(reason, 0) + 1
        lines = [f"{title}   ({self.rows} structures: {self.rows - self.by_rule} with a _1_3 row, {self.by_rule} si "
                 "rows with S**2 before > 0 without one)", "", *added, "AP triplet inputs (_1_3.gjf)"]
        lines += count_lines([
            (len(self.written), "written"),
            (len(self.existing), "already exist (left unchanged)"),
            (len(self.not_needed), "not needed - the structure's S**2 before is 0 or blank"),
            (len(self.not_singlet), "not needed - not a singlet (e.g. a doublet radical)"),
            (len(self.repeated), "skipped - the same name is on an earlier row"),
            (len(self.no_log), "skipped - no matching structure .log file (or several)"),
            *[(n, "skipped - " + reason) for reason, n in reasons.items()],
        ])
        lines += ["", f"Inputs folder: {self.folder}",
                  f"Gaussian settings: {self.nprocs} processors (%nprocshared), {self.memory} memory (%mem)"]
        return lines

    def to_text(self, workbook, log_folder):
        out = [*self.popup_lines(), "", "--- Details ---", "Make AP Inputs report",
               f"Date: {datetime.now():%Y-%m-%d %H:%M}", f"Workbook: {workbook}", f"Log folder: {log_folder}", ""]
        sections = (
            ("Yellow rows added (<name>_1_3 and AP) under these structures (row numbers before adding):",
             [(r, n, "") for r, n in self.rows_added]),
            ("AP row given back right below these _1_3 rows (row numbers before adding):", self.ap_rows_added),
            ("No yellow rows added, although marked si with S**2 before > 0 (the log can't be used):",
             self.not_inserted),
            ("Not written, the structure's Gaussian job can't be used:", self.failed),
            ("Not written, no matching structure .log file:", self.no_log),
            ("Not needed, not a singlet (AP pairs a singlet with its triplet):", self.not_singlet),
            ("Not needed, the structure's S**2 before is 0 or blank (no spin contamination; if it is blank only "
             "because Extract Data hasn't filled it yet, run Extract Data first):", self.not_needed),
            ("Not written, the same name is on an earlier row:", self.repeated),
            ("Already exist (left unchanged):", self.existing),
            ("Written:", self.written),
        )
        for title, items in sections:
            if items:
                out.append(title)
                out += [f"  row {r}: {n}" + (f"  ->  {extra}" if extra else "") for r, n, extra in items]
                out.append("")
        return "\n".join(out)


def ap_rows(names):
    """[(row, '<name>_1_3')] of the sheet's AP triplet rows."""
    return [(row, name.strip()) for row, name in names
            if not is_empty(name) and isinstance(name, str) and structure_name(name)]


def structure_row(names, row, triplet_name):
    """The row of the structure a "<name>_1_3" row belongs to: the nearest row above named <name>, or None."""
    base = structure_name(triplet_name).lower()
    above = [r for r, n in names if r < row and isinstance(n, str) and n.strip().lower() == base]
    return max(above) if above else None


def s2_column(book, sheet_name, ws):
    """row -> the sheet's S**2 before annihilation value (open workbook via xlwings, else the openpyxl sheet)."""
    if book is not None:
        from run_from_excel import as_grid
        sheet = book.sheets[sheet_name]
        last = sheet.used_range.last_cell
        layout = find_columns(as_grid(sheet.range((1, 1), (min(HEADER_ROWS_TO_SCAN, last.row), last.column)).value))
        col = layout.columns.get("s2_before")
        if col is None or last.row < layout.data_start_row:
            return {}
        start = layout.data_start_row
        return {start + i: r[0] for i, r in enumerate(as_grid(sheet.range((start, col.index), (last.row, col.index)).value))}
    top = [list(r) for r in ws.iter_rows(min_row=1, max_row=min(HEADER_ROWS_TO_SCAN, ws.max_row), values_only=True)]
    layout = find_columns(top)
    col = layout.columns.get("s2_before")
    if col is None:
        return {}
    return {r: ws.cell(r, col.index).value for r in range(layout.data_start_row, ws.max_row + 1)}


XL_SHIFT_DOWN, XL_NONE = -4121, -4142


def add_rows(sheet, names, to_add, missing_ap=()):
    """Inserts the two yellow rows, "<name>_1_3" and "AP", under each structure row of to_add [(row, name)], and an
    "AP" row under each "<name>_1_3" row of missing_ap [(row, name)], through Excel (bottom up, so the rows above keep
    their numbers; every formula below follows the rows it points at). When the row right under such a _1_3 row has
    no name but is still yellow (an AP row whose label was cleared, its formulas still there), "AP" is only written
    back into it. The cell colours are copied from an existing _1_3/AP pair of the sheet (yellow A-N, the orange DE
    column, ...); without one, yellow from column A to the DH (298 K) column. The colour Excel copies from the row above
    is never kept. Returns [(_1_3 row, name, how)] for missing_ap, row numbers as before adding."""
    from run_from_excel import as_grid
    api = sheet.api
    last = sheet.used_range.last_cell
    layout = find_columns(as_grid(sheet.range((1, 1), (min(HEADER_ROWS_TO_SCAN, last.row), last.column)).value))
    yellow_to = layout.columns["dh298k"].index if "dh298k" in layout.columns else 14
    file_col = layout.columns["file"].index if "file" in layout.columns else 1
    by_row = dict(names)
    template = next((t for t, n in names if isinstance(n, str) and structure_name(n)
                     and is_ap_row_name(by_row.get(t + 1))), None)
    yellows = {YELLOW}
    if template and api.Cells(template + 1, file_col).Interior.Pattern != XL_NONE:
        yellows.add(api.Cells(template + 1, file_col).Interior.Color)

    def colour(first, count):
        """Colours rows first..first+count-1 like the template pair's last count rows (or plain yellow)."""
        api.Rows(f"{first}:{first + count - 1}").Interior.Pattern = XL_NONE
        if template:
            for k in range(count):
                for c in range(1, last.column + 1):
                    src = api.Cells(template + 2 - count + k, c).Interior
                    if src.Pattern != XL_NONE:
                        api.Cells(first + k, c).Interior.Color = src.Color
        else:
            api.Range(api.Cells(first, 1), api.Cells(first + count - 1, yellow_to)).Interior.Color = YELLOW

    jobs = [(row, name, 2) for row, name in to_add] + [(row, name, 1) for row, name in missing_ap]
    done = []
    app = sheet.book.app
    app.screen_updating = False
    try:
        for row, name, count in sorted(jobs, reverse=True):
            if count == 1:
                below = api.Cells(row + 1, file_col)
                if is_empty(below.Value) and below.Interior.Pattern != XL_NONE and below.Interior.Color in yellows:
                    below.Value = "AP"
                    done.append((row, name, "\"AP\" written back into the yellow row below (its label was cleared)"))
                    continue
            if template and row < template:      # the pair to copy from moves down with this insert
                template += count
            api.Rows(f"{row + 1}:{row + count}").Insert(XL_SHIFT_DOWN)
            colour(row + 1, count)
            if count == 2:
                api.Cells(row + 1, file_col).Value = name + TRIPLET_SUFFIX
            else:
                done.append((row, name, "AP row inserted"))
            api.Cells(row + count, file_col).Value = "AP"
    finally:
        app.screen_updating = True
    return sorted(done)


def ap_structures(names, notes, red_rows, s2):
    """[(row, '<name>_1_3', structure row, found_by_rule)] in row order: every "<name>_1_3" row of the sheet (its
    structure is the nearest row above named <name>), plus every structure that needs AP but has no such row yet:
    marked si, name not red, S**2 before above 0 (whether it is a singlet is checked in its log later)."""
    items = [(row, name, structure_row(names, row, name), False) for row, name in ap_rows(names)]
    have = {structure_name(name).lower() for _, name, _, _ in items}
    for row, name in names:
        if is_empty(name) or not isinstance(name, str) or structure_name(name) or row in red_rows:
            continue
        if row_marker(notes.get(row)) == "si" and needs_ap(s2.get(row)) and name.strip().lower() not in have:
            items.append((row, name.strip() + TRIPLET_SUFFIX, row, True))
            have.add(name.strip().lower())
    return sorted(items)


def make_inputs(items, s2, logs, folder, report, progress=None, nprocs=DEFAULT_NPROCS, memory=DEFAULT_MEMORY):
    """Writes <folder>\\<name>_1_3.gjf for each item of ap_structures. s2: row -> the sheet's S**2 before
    annihilation; logs: (index, duplicates) of the .log files."""
    os.makedirs(folder, exist_ok=True)
    first_row = {}
    for done, (row, name, s, by_rule) in enumerate(items):
        if progress:
            progress(done, len(items))
        path = os.path.join(folder, name + INPUT_EXTENSION)
        if name.lower() in first_row:
            report.repeated.append((row, name, f"same name as row {first_row[name.lower()]}"))
            continue
        first_row[name.lower()] = row
        if s is None:
            report.failed.append((row, name, f"no row named {structure_name(name)} above it"))
            continue
        if not needs_ap(s2.get(s)):
            value = s2.get(s)
            report.not_needed.append((row, name, f"S**2 before on row {s} is {'blank' if is_empty(value) else value}"))
            continue
        if os.path.exists(path):
            report.existing.append((row, name, path))
            continue
        log, reason = find_log_file(structure_name(name), *logs)
        if log is None:
            report.no_log.append((row, name, f"{structure_name(name)}.log: {reason}"))
            continue
        geometry = read_geometry(log)
        if geometry.error:
            report.failed.append((row, name, geometry.error))
            continue
        if geometry.multiplicity != 1 and by_rule:
            report.not_singlet.append((row, name, f"multiplicity {geometry.multiplicity}"))
            continue
        if geometry.multiplicity != 1:
            report.failed.append((row, name, f"the structure is not a singlet (multiplicity {geometry.multiplicity}); "
                                             "AP pairs a singlet with its triplet"))
            continue
        try:
            with open(path, "xb") as fh:       # "x": never replaces a file, even one made a moment ago
                fh.write(input_text(geometry, nprocs, memory).encode("ascii"))
        except OSError as exc:
            report.failed.append((row, name, f"could not write {path}: {exc.strerror or exc}"))
            continue
        report.written.append((row, name, path))


def run(args):
    nprocs, error = positive_whole_number(args.nprocs, "The number of processors (%nprocshared)")
    memory, error2 = memory_text(args.mem)
    if error or error2:
        return 5, "Make AP Inputs did not run: " + (error or error2)
    if not os.path.isdir(args.logs):
        return 2, f"Log folder not found: {args.logs}"
    progress, ws = None, None
    book = open_book(args.workbook)
    if book is not None:
        if args.sheet not in [ws.Name for ws in book.api.Worksheets]:
            return 3, f"Sheet '{args.sheet}' not found in {book.name}"
        from run_from_excel import excel_progress
        progress = excel_progress(book.app)
        progress("reading the sheet (file names)", 0.0)
        rows = rows_from_excel(book, args.sheet)
    else:
        import openpyxl
        if not os.path.isfile(args.workbook):
            return 3, f"Workbook not found: {args.workbook}"
        wb = openpyxl.load_workbook(args.workbook)
        if args.sheet not in wb.sheetnames:
            return 3, f"Sheet '{args.sheet}' not found in {os.path.basename(args.workbook)}"
        ws = wb[args.sheet]
        rows = rows_from_file(ws)
    report = ApReport(sheet=args.sheet, nprocs=nprocs, memory=memory, folder=args.ap_folder)
    if rows is None:
        return 1, f"Sheet: {args.sheet}\nCould not find a 'File Name' column in the first {HEADER_ROWS_TO_SCAN} rows."
    names, notes, red = rows
    s2 = s2_column(book, args.sheet, ws)
    if progress:
        progress("finding .log files", 0.03)
    logs = build_file_index(args.logs)[".log"]

    # The two yellow rows (<name>_1_3 and AP) for structures that need AP and don't have them yet, and the AP row
    # under _1_3 rows that lost it.
    if str(args.add_rows).lower() in ("true", "1", "yes"):
        if progress:
            progress("finding the structures that need AP", 0.05)
        to_add = rows_to_add(names, notes, red, s2, logs, report)
        missing = missing_ap_rows(names)
        if (to_add or missing) and book is None:
            report.rows_not_added = ("the workbook isn't open in Excel (rows are added through Excel, so the formulas "
                                     "below them move along)")
        elif to_add or missing:
            if progress:
                progress(f"adding the yellow rows ({len(to_add) + len(missing)} structures)", 0.08)
            report.ap_rows_added = add_rows(book.sheets[args.sheet], names, to_add, missing)
            report.rows_added = to_add
            names, notes, red = rows_from_excel(book, args.sheet)
            s2 = s2_column(book, args.sheet, ws)

    chosen = ap_structures(names, notes, red, s2)
    report.rows = len(chosen)
    report.by_rule = sum(1 for *_, by_rule in chosen if by_rule)
    if chosen:
        step = progress.part(f"writing AP inputs ({len(chosen)} rows)", 0.1, 1.0) if progress else None
        make_inputs(chosen, s2, logs, args.ap_folder, report, step, nprocs, memory)
    if progress:
        progress("done", 1.0)
    return 0, report


def default_report_path(workbook, sheet):
    return os.path.join(os.path.dirname(os.path.abspath(workbook)), f"{sheet}_ap_inputs_report.txt")


def parse_args(argv):
    parser = argparse.ArgumentParser(description="Write the AP triplet inputs (_1_3.gjf) for one sheet.")
    parser.add_argument("--workbook", required=True)
    parser.add_argument("--sheet", required=True)
    parser.add_argument("--logs", required=True, help="folder that contains the structures' .log files")
    parser.add_argument("--ap-folder", required=True, help="folder the _1_3.gjf inputs go into (made if missing)")
    parser.add_argument("--nprocs", default=str(DEFAULT_NPROCS), help=f"%%nprocshared (default {DEFAULT_NPROCS})")
    parser.add_argument("--mem", default=DEFAULT_MEMORY, help=f"%%mem (default {DEFAULT_MEMORY})")
    parser.add_argument("--add-rows", default="false",
                        help="true: first add the two yellow rows (<name>_1_3, AP) where missing (workbook open in Excel)")
    parser.add_argument("--report", default=None, help="report file (default: <sheet>_ap_inputs_report.txt)")
    return parser.parse_args(argv)


def main(argv=None):
    args = parse_args(argv)
    report_path = args.report or default_report_path(args.workbook, args.sheet)
    try:
        code, result = run(args)
        text = result if isinstance(result, str) else result.to_text(args.workbook, args.logs)
    except Exception:
        code, text = 4, "Make AP Inputs failed:\n---\n" + traceback.format_exc()
    with open(report_path, "w", encoding="utf-8") as fh:
        fh.write(text + "\n")
    # Only the short summary: the add-in's output pipe is never read (see make_orca_inputs.py).
    print(text.split("\n---")[0])
    return code


if __name__ == "__main__":
    sys.exit(main())
