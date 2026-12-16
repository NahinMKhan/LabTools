import os
import re
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field

from gaussian_parser import S2_FIELDS, VALUE_FIELDS, parse_log
from log_index import find_log_file, lookup_key
from orca_parser import ORCA_SUFFIX, orca_name, parse_orca
from thermo import (CCSD_DH_PAIRS, CCSD_FORMULA_FIELDS, DFT_DH_PAIRS, DH_FIELDS, FORMULA_FIELDS, ccsd_formulas,
                    dft_dh_formulas, scaled_formulas)

FIELD_LABELS = {
    "ele": "ELE",
    "zpe": "ZPE",
    "h0k": "H(0K)",
    "h298k": "H(298K)",
    "g298k": "G(298K)",
    "scaled_h0k": "scaled H(0K)",
    "scaled_h298k": "scaled H(298K)",
    "scaled_zpe": "scaled ZPE",
    "scaled_thermal": "scaled thermal correction",
    "dh0k": "DH (0 K)",
    "dh298k": "DH (298 K)",
    "s2_before": "<S**2> before",
    "s2_after": "<S**2> after",
    "orca_file": "DLPNO CCSD(T) file",
    "ccsd_ele": "CCSD ELE",
    "ccsd_h0k": "CCSD H(0K)",
    "ccsd_h298k": "CCSD H(298K)",
    "ccsd_dh0k": "DH (0 K, eV)",
    "ccsd_dh298k": "DH (298 K, eV)",
}
ORCA_FIELDS = ("orca_file", "ccsd_ele", *CCSD_FORMULA_FIELDS)   # the CCSD(T) part, from ORCA files

# Reasons a matched log leaves its row blank, in the order the summary shows them (always shown, even at 0).
FAILURE_GROUPS = (
    ("no frequency calculation", "no frequency data"),
    ("did not terminate normally", "not Normal termination"),
    ("top-down and bottom-up disagree", "top-down/bottom-up disagree"),
)


# Plain-language reasons for the pop-up, by how the reason text starts; anything else is shown as it is.
POPUP_REASONS = (
    ("no frequency calculation", "blank - no frequency data (a scan, not a frequency job)"),
    ("did not terminate normally", "blank - job did not finish normally"),
    ("ORCA did not terminate normally", "blank - ORCA job did not finish normally"),
    ("top-down and bottom-up disagree", "blank - the two readings of the log disagree"),
    ("duplicate", "blank - same .log name in several folders"),
)


def reason_counts(items, labels):
    """[(count, label)] for a list of (row, name, reason), grouped by the reason's plain-language label."""
    counts = {}
    for *_, reason in items:
        label = next((text for prefix, text in labels if reason.startswith(prefix)), f"blank - {reason}")
        counts[label] = counts.get(label, 0) + 1
    return [(n, label) for label, n in counts.items()]


def count_lines(items):
    """Indented "count  text" lines; the counts line up using figure spaces (digit-wide).

    Zero counts are left out, except the first line ("filled"), so a run that filled nothing says "0 filled".
    """
    shown = items[:1] + [(n, text) for n, text in items[1:] if n]
    width = max(len(str(n)) for n, _ in shown)
    return [f"   {chr(0x2007) * (width - len(str(n)))}{n}  {text}" for n, text in shown]


def failure_group(reason):
    for prefix, label in FAILURE_GROUPS:
        if reason.startswith(prefix):
            return label
    return "duplicate file name" if reason.startswith("duplicate") else reason


PARSE_WORKERS = 8


def progress_text(step, fraction, width=20):
    """ "Lab Tools: <step>  ██████░░░░░░  30%" for Excel's status bar."""
    pct = max(0, min(100, int(fraction * 100)))
    filled = round(pct * width / 100)
    return f"Lab Tools: {step}  {'█' * filled}{'░' * (width - filled)}  {pct}%"


class Progress:
    """Calls show(text) with an overall percentage; only when the shown text changes (each call reaches Excel)."""

    def __init__(self, show):
        self.show, self.last = show, None

    def __call__(self, step, fraction):
        text = progress_text(step, fraction)
        if text != self.last:
            self.last = text
            self.show(text)

    def part(self, step, start, end):
        """A function (done, total) that moves the bar from start to end while one step runs."""
        return lambda done, total: self(step, start + (end - start) * (done / total if total else 1))


def parse_all(paths, cache=None, store=None, parse=None, progress=None):
    """Parses each distinct file once per run (`cache`, so a log used on several sheets is read once).

    `store` is an optional log_cache.LogCache: unchanged files from earlier runs are reused instead of read again.
    `parse` reads one file: parse_log (the default, looked up at call time) or parse_orca for ORCA outputs.
    `progress(done, total)` is called on this thread as files finish (Excel can only be called from this thread).
    """
    parse = parse or parse_log
    cache = {} if cache is None else cache
    todo = [p for p in dict.fromkeys(paths) if p not in cache]
    if todo:
        load = (lambda p: store.get_or_parse(p, parse)) if store else parse
        with ThreadPoolExecutor(max_workers=PARSE_WORKERS) as pool:
            futures = {pool.submit(load, p): p for p in todo}
            for done, future in enumerate(as_completed(futures), 1):
                cache[futures[future]] = future.result()
                if progress:
                    progress(done, len(todo))
    if progress:
        progress(1, 1)
    return cache


def same_value(current, new):
    try:
        return round(float(current), 6) == round(float(new), 6)
    except (TypeError, ValueError):
        return False


def _number(value):
    if isinstance(value, bool):
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def _formula_key(text):
    return re.sub(r"\s+", "", text).upper()


def same_cell(old, new):
    """Whether rewriting a cell keeps its content: formulas compare as text (spaces and case ignored), numbers within
    the same 6-decimal tolerance as the OUT OF DATE check, other text exactly (outer spaces ignored)."""
    if is_formula(old) or is_formula(new):
        return is_formula(old) and is_formula(new) and _formula_key(old) == _formula_key(new)
    a, b = _number(old), _number(new)
    if a is not None and b is not None:
        return same_value(a, b)
    return str(old).strip() == str(new).strip()


def cell_kind(value):
    if is_formula(value):
        return "formula"
    return "typed number" if _number(value) is not None else "text"


def record_overwrite(writes, existing, report, letters, sources, old_values=None):
    """With "Replace existing values": counts rewritten cells that kept their content and lists every one that changed.

    sources: dict row -> (log file, ORCA file or None). old_values: optional dict (row, field) -> the value the cell
    showed before (for formula cells; read from Excel or from the file's saved values)."""
    old_values = old_values or {}
    for f, rows in writes.items():
        for row, new in rows.items():
            old = existing.get((row, f))
            if is_empty(old):
                continue
            if same_cell(old, new):
                report.overwrite_same += 1
                continue
            log, orca_file = sources.get(row, (None, None))
            a, b = _number(old), _number(new)
            report.overwrite_changes.append({
                "row": row, "letter": letters[f], "label": FIELD_LABELS.get(f, f),
                "source": (orca_file if f in ORCA_FIELDS else log) or "?",
                "old": old, "old_kind": cell_kind(old), "old_shown": old_values.get((row, f)),
                "new": new, "new_kind": cell_kind(new),
                "diff": b - a if a is not None and b is not None and not is_formula(old) and not is_formula(new) else None,
            })
    report.overwrite_changes.sort(key=lambda c: (c["row"], len(c["letter"]), c["letter"]))


def overwrite_change_text(c):
    """One line of the report: where, which file, old -> new, difference."""
    old = f"{c['old']} ({c['old_kind']}"
    if c["old_kind"] == "formula" and _number(c["old_shown"]) is not None:
        old += f", showed {c['old_shown']}"
    old += ")"
    if c["diff"] is not None:
        diff = f"difference {c['diff']:+.10g}"
    elif "formula" in (c["old_kind"], c["new_kind"]):
        diff = "difference: not computed (a formula; Excel recalculates it)"
    else:
        diff = "difference: none (text)"
    return (f"  row {c['row']}, column {c['letter']} ({c['label']}), from {os.path.basename(c['source'])}: "
            f"{old} -> {c['new']} ({c['new_kind']}); {diff}")


@dataclass
class Report:
    """Result for one sheet."""
    sheet: str = ""
    scale_cell: str | None = None
    scale_value: object = None
    columns: dict = field(default_factory=dict)
    filled: int = 0
    unchanged: int = 0
    no_match: list = field(default_factory=list)
    failed: list = field(default_factory=list)
    kept_formulas: list = field(default_factory=list)
    out_of_date: list = field(default_factory=list)   # (row, name, [(field, value in sheet, value in log), ...])
    marked_rows: int = 0                              # rows marked "si" or "energy" in column C (red ones included)
    energy_marked: int = 0                            # of those, marked "energy"
    energy_rows: list = field(default_factory=list)   # (row, name): "energy" rows being filled, Gaussian part only
    red_skipped: list = field(default_factory=list)   # (row, name)
    # DFT DH (0 K) / DH (298 K), relative to the reactant rows the user named (None: not asked, columns left alone)
    dh_reactants: list | None = None
    dh_ref: object = None                             # the "sum" row used, a tuple of reactant rows, or None
    dh_note: str = ""                                 # how the reactants are subtracted, or why DH wasn't filled
    dh_filled: int = 0                                # rows that got a DH formula
    dh_parts: list = field(default_factory=list)      # (row, name): one piece of a "sum" row, so no DH
    reactants_added: list = field(default_factory=list)  # (row, name): reactant rows filled although not marked
    reactant_no_log: list = field(default_factory=list)  # (row, name): of those, the ones with no log (not "blank")
    # "Replace existing values": every non-empty cell that was rewritten
    overwrite: bool = False
    overwrite_same: int = 0                           # rewritten with the value it already had
    overwrite_changes: list = field(default_factory=list)  # dicts, see overwrite_change()
    # CCSD(T) part (ORCA files); only used when the sheet has a "CCSD ELE" column
    ccsd_columns: bool = False
    ccsd_filled: int = 0
    ccsd_unchanged: int = 0
    ccsd_no_match: list = field(default_factory=list)   # (row, name, ORCA file name looked for)
    ccsd_dup_conflict: list = field(default_factory=list)  # (row, name, "path = energy; ...") copies disagree
    ccsd_dup_agreed: list = field(default_factory=list)    # (row, name, number of copies) all copies agree, used
    ccsd_failed: list = field(default_factory=list)     # (row, name, reason)
    ccsd_no_dft: list = field(default_factory=list)     # (row, name): energy written, H/DH formulas not
    ccsd_parts: list = field(default_factory=list)      # (row, name): one piece of a "sum" row, so no DH
    ccsd_ref: object = None                             # as dh_ref
    ccsd_ref_note: str = ""
    write_error: str | None = None

    def popup_block(self):
        """The short, grouped summary shown in the pop-up after a run (the top of the report)."""
        title = f"Sheet: {self.sheet}"
        if self.write_error:
            return [title, f"NOT WRITTEN: {self.write_error}"]
        if not self.marked_rows:
            return [title, "No rows marked 'si' (or 'energy') in column C, so nothing was filled."]
        lines = [f"{title}   ({self.marked_line()})"]
        if self.overwrite:
            lines.append(self.overwrite_line())
        lines += ["", "DFT energies (Gaussian .log)"]
        lines += count_lines([
            (self.filled, "filled"),
            (self.unchanged, "already filled"),
            (len(self.red_skipped), "skipped - file name in red"),
            (len(self.no_match), "blank - no matching .log file"),
            *reason_counts(self.failed, POPUP_REASONS),
            (len(self.kept_formulas), "cells kept - they already hold a formula"),
        ])
        if self.reactants_added:
            lines.append(f"   reactant rows {', '.join(str(r) for r, _ in self.reactants_added)} filled too "
                         "(not marked si, but DH needs them)")
        if self.dh_reactants is not None:
            lines.append(f"   {self.dh_line()}")
        if self.ccsd_columns:
            lines += ["", "CCSD(T) energies (ORCA _orca.out)"]
            lines += count_lines([
                (self.ccsd_filled, "filled"),
                (self.ccsd_unchanged, "already filled"),
                (len(self.ccsd_parts), "no DH - one part of a 'sum' row (as in the sheet)"),
                (len(self.ccsd_no_dft), "no H/DH - the row has no DFT values"),
                (len(self.ccsd_no_match), "blank - no matching _orca.out file"),
                (len(self.ccsd_dup_conflict), "blank - same ORCA file in several folders, energies differ"),
                *reason_counts(self.ccsd_failed, POPUP_REASONS),
                (len(self.ccsd_dup_agreed), "found in several folders, all copies agree (used)"),
                (len(self.energy_rows), "energy-only rows, no ORCA"),
            ])
            if self.ccsd_ref is None:
                lines.append(f"   DH not filled: {self.ccsd_ref_note}")
            elif self.dh_reactants is not None:
                lines.append(f"   DH relative to {self.ccsd_ref_note}")
        if self.out_of_date:
            lines += ["", f"OUT OF DATE: {len(self.out_of_date)} rows keep values that differ from their files "
                          "(run again with 'Replace existing values' to update them)"]
        return lines

    def dh_line(self):
        """DFT DH (0 K) / DH (298 K): what was done with the reactant rows the user named."""
        if not self.dh_reactants:
            return "DH (0 K) / DH (298 K): not filled (no reactant rows given)"
        if self.dh_ref is None:
            return f"DH (0 K) / DH (298 K) not filled: {self.dh_note}"
        line = f"DH (0 K) / DH (298 K): {self.dh_filled} rows, relative to {self.dh_note}"
        if self.dh_parts:
            line += f" ({len(self.dh_parts)} pieces of a 'sum' row get none, as in the sheet)"
        return line

    def marked_line(self):
        if not self.energy_marked:
            return f"{self.marked_rows} rows marked si"
        return f"{self.marked_rows} rows marked: {self.marked_rows - self.energy_marked} si, {self.energy_marked} energy"

    def overwrite_line(self):
        total = len(self.overwrite_changes) + self.overwrite_same
        if not total:
            return "Replace existing values: no filled cell was rewritten"
        if not self.overwrite_changes:
            return f"Replace existing values: none of the {total:,} rewritten cells changed (all were already correct)"
        return (f"Overwrite changed {len(self.overwrite_changes):,} of {total:,} cells; {self.overwrite_same:,} were "
                "already correct (every change is listed in the report)")

    def summary_line(self):
        if self.write_error:
            return f"Sheet '{self.sheet}': NOT WRITTEN ({self.write_error})"
        if not self.marked_rows:
            return f"Sheet '{self.sheet}': no rows marked 'si' (or 'energy') in column C, nothing filled"
        line = self._dft_summary()
        return line + "\n" + self._ccsd_summary() if self.ccsd_columns else line

    def _ccsd_summary(self):
        parts = [f"{self.ccsd_filled} rows filled"]
        if self.ccsd_unchanged:
            parts.append(f"{self.ccsd_unchanged} already filled")
        parts.append(f"{len(self.ccsd_no_match)} blank (no matching _orca.out file)")
        parts.append(f"{len(self.ccsd_failed)} blank (ORCA file rejected)")
        if self.ccsd_dup_conflict:
            parts.append(f"{len(self.ccsd_dup_conflict)} blank (same _orca.out name in several folders, energies differ)")
        if self.ccsd_dup_agreed:
            parts.append(f"{len(self.ccsd_dup_agreed)} from a name in several folders (all copies agree)")
        if self.ccsd_no_dft:
            parts.append(f"{len(self.ccsd_no_dft)} without CCSD H/DH formulas (no DFT values in the row)")
        if self.ccsd_parts:
            parts.append(f"{len(self.ccsd_parts)} pieces of a 'sum' row (no DH, as in the sheet)")
        if self.energy_rows:
            parts.append(f"{len(self.energy_rows)} energy-only rows (no ORCA)")
        if self.ccsd_ref is None:
            parts.append(f"DH (eV) not filled: {self.ccsd_ref_note}")
        return "  CCSD(T) from ORCA: " + ", ".join(parts)

    def _dft_summary(self):
        parts = [self.marked_line(), f"{self.filled} rows filled"]
        if self.red_skipped:
            parts.append(f"{len(self.red_skipped)} skipped (file name in red)")
        if self.unchanged:
            parts.append(f"{self.unchanged} already filled")
        parts.append(f"{len(self.no_match)} blank (no matching .log)")
        counts = {label: 0 for _, label in FAILURE_GROUPS}
        for _, _, reason in self.failed:
            label = failure_group(reason)
            counts[label] = counts.get(label, 0) + 1
        parts += [f"{n} blank ({label})" for label, n in counts.items()]
        if self.kept_formulas:
            parts.append(f"{len(self.kept_formulas)} cells kept (existing formula)")
        if self.out_of_date:
            parts.append(f"{len(self.out_of_date)} OUT OF DATE (kept, differs from log)")
        if self.dh_reactants is not None:
            parts.append(self.dh_line())
        line = f"Sheet '{self.sheet}': " + ", ".join(parts)
        return line + "\n  " + self.overwrite_line() if self.overwrite else line

    def details_text(self):
        cols = ", ".join(f"{FIELD_LABELS.get(k, k)}={v}" for k, v in self.columns.items())
        lines = [
            f"--- Sheet: {self.sheet} ---",
            f"Scaling factor cell: {self.scale_cell} (value {self.scale_value})",
            f"Columns used: {cols}",
        ]
        if self.overwrite:
            lines += ["", self.overwrite_line()]
            if self.overwrite_changes:
                lines.append(f"Changed cells on sheet '{self.sheet}' (old value -> new value; formulas are compared as "
                             "text, Excel recalculates their values):")
                lines += [overwrite_change_text(c) for c in self.overwrite_changes]
        if self.dh_reactants is not None:
            lines.append(f"Reactant rows given: {' + '.join(map(str, self.dh_reactants)) or 'none'}")
            lines.append(self.dh_line())
        if self.ccsd_columns and self.dh_reactants is not None:
            lines.append(f"CCSD(T) DH (eV): " + (f"relative to {self.ccsd_ref_note}" if self.ccsd_ref
                                                 else f"not filled ({self.ccsd_ref_note})"))
        elif self.ccsd_columns:
            ref = f"row {self.ccsd_ref} ({self.ccsd_ref_note})" if self.ccsd_ref else f"none ({self.ccsd_ref_note})"
            lines.append(f"CCSD(T) DH (eV) reference row: {ref}")
        stale = [f"  row {r}: {n}  " + "; ".join(f"{FIELD_LABELS[f]} {old} in sheet vs {new} in log" for f, old, new in diffs)
                 for r, n, diffs in self.out_of_date]
        sections = [
            ("OUT OF DATE, the sheet keeps values that differ from the log (run again with 'Replace existing values'):",
             stale),
            ("Skipped, file name in red:", [f"  row {r}: {n}" for r, n in self.red_skipped]),
            ("Reactant rows filled although column C doesn't mark them (DH subtracts their energies):",
             [f"  row {r}: {n}" for r, n in self.reactants_added]),
            ("Energy-only rows (marked 'energy': Gaussian columns filled, no ORCA input and no CCSD(T) values):",
             [f"  row {r}: {n}" for r, n in self.energy_rows]),
            ("Left blank, no matching .log file:", [f"  row {r}: {n}" for r, n, _ in self.no_match]),
            ("Left blank, log file rejected:", [f"  row {r}: {n}  ({why})" for r, n, why in self.failed]),
            ("Kept existing formulas:", [f"  row {r}: {FIELD_LABELS[f]}" for r, f in self.kept_formulas]),
            ("CCSD(T) left blank, no matching _orca.out file:",
             [f"  row {r}: {n}  (looked for {o})" for r, n, o in self.ccsd_no_match]),
            ("CCSD(T) left blank, ORCA file rejected:", [f"  row {r}: {n}  ({why})" for r, n, why in self.ccsd_failed]),
            ("CCSD(T) left blank, the same _orca.out name is in several folders and the copies differ:",
             [f"  row {r}: {n}  ({found})" for r, n, found in self.ccsd_dup_conflict]),
            ("CCSD(T) filled from a _orca.out name found in several folders (every copy gives the same energy):",
             [f"  row {r}: {n}  ({k} copies)" for r, n, k in self.ccsd_dup_agreed]),
            ("CCSD(T) energy filled, but no CCSD H / DH formulas (the row has no DFT scaled ZPE or thermal correction):",
             [f"  row {r}: {n}" for r, n in self.ccsd_no_dft]),
            ("CCSD(T) DH (eV) not written, the row is one piece of a 'sum' row (its DH belongs on the sum row):",
             [f"  row {r}: {n}" for r, n in self.ccsd_parts]),
            ("DH (0 K) / DH (298 K) not written, the row is one piece of a 'sum' row (its DH belongs on the sum row):",
             [f"  row {r}: {n}" for r, n in self.dh_parts]),
        ]
        for title, body in sections:
            if body:
                lines += ["", title, *body]
        return "\n".join(lines)


@dataclass
class WorkbookReport:
    workbook: str = ""
    log_folder: str = ""
    logs_indexed: int = 0
    duplicate_names: int = 0
    orca_indexed: int = 0
    orca_folder: str = ""
    overwrite: bool = False
    in_place: bool = False
    cache_line: str = ""
    sheets: list = field(default_factory=list)
    skipped: list = field(default_factory=list)

    def summary_lines(self):
        total = len(self.sheets) + len(self.skipped)
        lines = [f"Sheets processed: {len(self.sheets)} of {total}  |  rows filled: {sum(r.filled for r in self.sheets)}"]
        stale = sum(len(r.out_of_date) for r in self.sheets)
        if stale:
            lines.append(f"WARNING: {stale} rows keep values that no longer match their log "
                         "(run again with 'Replace existing values')")
        lines += [r.summary_line() for r in self.sheets]
        lines += [f"Skipped sheet '{name}': {why}" for name, why in self.skipped]
        if self.cache_line:
            lines.append(self.cache_line)
        return lines

    def popup_lines(self):
        """The grouped summary at the top of the report. The add-in's pop-up shows everything above the first
        line that starts with "---", so this block must not contain one."""
        lines = [] if self.sheets else ["No sheet could be filled."]
        for i, sheet in enumerate(self.sheets):
            lines += ([""] if i else []) + sheet.popup_block()
        if self.skipped:
            lines += [""] + [f"Sheet '{name}' not filled: {why}" for name, why in self.skipped]
        return lines

    def to_text(self):
        head = [
            "--- Details ---",
            "Extract Data report",
            f"Workbook: {self.workbook}",
            f"Log folder: {self.log_folder} ({self.logs_indexed} .log files, {self.duplicate_names} duplicate names, "
            f"{self.orca_indexed} ORCA _orca.out files)",
            *([f"ORCA folder (also searched for _orca.out): {self.orca_folder}"] if self.orca_folder else []),
            f"Written into: {'the original workbook (in place)' if self.in_place else 'a copy in a new folder'}",
            f"Overwrite existing values: {'yes' if self.overwrite else 'no'}",
            "Rows filled: only file names marked 'si' or 'energy' in column C and not in red ('energy' rows: Gaussian "
            "columns only); filled cells are light green",
            "",
            *self.summary_lines(),
        ]
        blocks = ["\n".join(self.popup_lines()), "\n".join(head), *(r.details_text() for r in self.sheets)]
        return "\n\n".join(blocks) + "\n"


def is_empty(value):
    return value is None or (isinstance(value, str) and value.strip() == "")


def is_formula(value):
    return isinstance(value, str) and value.startswith("=")


# Column C marks the rows to fill, as a word inside the note ("14. si. biradical", "si8-9 open"; "basis" doesn't count):
#   "si"     (supporting information: results for the paper) - Gaussian columns and the CCSD(T) columns from ORCA
#   "energy" - Gaussian columns only: never an ORCA input, never a CCSD(T) value
# A note can hold both words ("1. si. low energy complex" is a comment on an si row), so "si" is checked first.
MARKERS = ("si", "energy")
_MARKER_WORDS = {m: re.compile(rf"(?<![a-z]){m}(?![a-z])", re.IGNORECASE) for m in MARKERS}
# Every cell the tool writes gets the light green the lab's sheets already use: theme color "Green, Accent 6, Lighter 80%"
# (openpyxl theme index 9 = accent 6, tint 0.8). Being a theme color, it matches the workbook's own palette exactly.
FILLED_THEME, FILLED_TINT = 9, 0.8


def row_marker(note):
    """"si", "energy" or None for a column C note; formulas (the sheet's own totals) never count."""
    if not isinstance(note, str) or is_formula(note):
        return None
    return next((m for m in MARKERS if _MARKER_WORDS[m].search(note)), None)


def is_marked(note):
    return row_marker(note) is not None


def is_red(rgb):
    """rgb: (r, g, b) of a file name's font color, or None when unknown or mixed."""
    return rgb is not None and rgb[0] >= 0xC0 and rgb[1] <= 0x60 and rgb[2] <= 0x60


def select_rows(names, notes, name_is_red, report):
    """Keeps the (row, name) pairs whose column C note is marked "si" or "energy" and whose file name isn't red.
    The kept "energy" rows are also listed in report.energy_rows (they get no ORCA part).

    notes: dict row -> column C value. name_is_red: function row -> bool, only asked for marked rows (it can be slow).
    """
    chosen = []
    for row, name in names:
        marker = row_marker(notes.get(row)) if not is_empty(name) and isinstance(name, str) else None
        if marker is None:
            continue
        report.marked_rows += 1
        report.energy_marked += marker == "energy"
        if name_is_red(row):
            report.red_skipped.append((row, name))
            continue
        chosen.append((row, name))
        if marker == "energy":
            report.energy_rows.append((row, name))
    return chosen


def add_reactant_rows(all_names, chosen, reactants, name_is_red, report):
    """The rows to fill plus the reactant rows the user named, even when column C doesn't mark them: DH subtracts their
    energies, so they must be filled too (the lab's sheets mark them "dup."). Red names stay skipped. They are filled
    like si rows (Gaussian and CCSD(T) columns) and listed in report.reactants_added.

    all_names: every (row, name) of the file-name column; chosen: the output of select_rows."""
    taken = {r for r, _ in chosen} | {r for r, _ in report.red_skipped}
    added = []
    for row, name in all_names:
        if row not in (reactants or ()) or row in taken or is_empty(name) or not isinstance(name, str):
            continue
        if name_is_red(row):
            report.red_skipped.append((row, name))
            continue
        added.append((row, name))
    report.reactants_added = added
    return sorted(chosen + added)


def range_addresses(letter, rows, limit=255):
    """Groups rows of one column into multi-area addresses ("D5:D9,D12") no longer than Excel's 255 characters."""
    runs, start = [], None
    for i, row in enumerate(rows):
        if start is None:
            start = row
        if i + 1 == len(rows) or rows[i + 1] != row + 1:
            runs.append(f"{letter}{start}" if start == row else f"{letter}{start}:{letter}{row}")
            start = None
    groups, current = [], ""
    for run in runs:
        if current and len(current) + 1 + len(run) > limit:
            groups.append(current)
            current = ""
        current = f"{current},{run}" if current else run
    if current:
        groups.append(current)
    return groups


_ABSOLUTE_ROW = re.compile(r"\$(\d+)")


def dh_reference_row(existing):
    """(row, note): the row the CCSD DH (eV) formulas subtract, i.e. the reactants' "sum" row.

    Taken from the sheet's existing DH (eV) formulas (e.g. "=(T13-T$11)*27.2116" -> 11). If there are none yet, the
    first row whose DLPNO CCSD(T) file cell says "sum". (None, why) when neither works or the existing ones disagree.
    """
    refs = set()
    for (row, f), value in existing.items():
        if f in ("ccsd_dh0k", "ccsd_dh298k") and is_formula(value):
            refs.update(int(r) for r in _ABSOLUTE_ROW.findall(value))
    if len(refs) == 1:
        return refs.pop(), "from the sheet's existing DH (eV) formulas"
    if refs:
        return None, f"the existing DH (eV) formulas use different reference rows ({', '.join(map(str, sorted(refs)))})"
    sums = sorted(row for (row, f), value in existing.items()
                  if f == "orca_file" and isinstance(value, str) and value.strip().lower() == "sum")
    if sums:
        return sums[0], "first row labelled 'sum'"
    return None, "no existing DH (eV) formula and no row labelled 'sum' to subtract"


# Columns where a "sum" row adds up its pieces: the DFT ones (sheets write the sum in ELE...H or in scaled H) and CCSD ELE.
DFT_SUM_FIELDS = ("ele", "zpe", "h0k", "h298k", "g298k", "scaled_h0k", "scaled_h298k")
CCSD_SUM_FIELDS = ("ccsd_ele",)


def sum_groups(existing, letters, fields):
    """{sum row: {its pieces}} from formulas adding other rows of the same column, e.g. "=S29+S30" -> {31: {29, 30}}.

    The pieces are separate molecules computed apart. The sheet gives DH to their sum row, not to the pieces. Only
    formulas that just add cells count (a spin-projection row's "=((O32-0)/(O32-O31))*J31-..." is not a sum).
    """
    cell = re.compile(r"\$?([A-Z]{1,3})\$?(\d+)")
    groups = {}
    for f in fields:
        if f not in letters:
            continue
        for (row, field_), value in existing.items():
            if field_ != f or not is_formula(value):
                continue
            terms = [cell.fullmatch(t) for t in re.sub(r"\s+", "", value[1:]).upper().split("+")]
            if len(terms) < 2 or not all(terms):
                continue
            pieces = {int(m.group(2)) for m in terms if m.group(1) == letters[f] and int(m.group(2)) != row}
            if pieces:
                groups.setdefault(row, set()).update(pieces)
    return groups


def summed_rows(existing, letter, field="ccsd_ele"):
    """Rows whose energy another row adds up (the pieces of every "sum" row) in one column."""
    return set().union(*sum_groups(existing, {field: letter}, (field,)).values())


def parse_reactants(text):
    """The reactant rows typed by the user ("6,10" or "6 10") as a list; [] for "", "0" or "none" (DH not filled).
    Raises ValueError with a plain message."""
    words = [w for w in re.split(r"[\s,;+]+", str(text or "").strip()) if w]
    if not words or words == ["0"] or [w.lower() for w in words] == ["none"]:
        return []
    if not all(w.isdigit() and int(w) > 0 for w in words):
        raise ValueError(f"Reactant rows must be row numbers greater than 0, like 6,10 (got '{text}').")
    rows = [int(w) for w in words]
    if len(set(rows)) != len(rows):
        raise ValueError(f"A reactant row is given twice ('{text}').")
    return rows


def find_sum_row(existing, letters, field, reactants):
    """The row whose `field` cell is exactly the reactant rows added up (e.g. "=I6+I10" for rows 6 and 10), or None.
    The DH formulas then subtract that row, as the lab's own formulas do ("=(I13-$I$11)*27.2116")."""
    if field not in letters:
        return None
    term = re.compile(rf"\$?{letters[field]}\$?(\d+)")
    for (row, f), value in sorted(existing.items()):
        if f != field or not is_formula(value) or row in reactants:
            continue
        terms = re.sub(r"\s+", "", value[1:]).upper().split("+")
        matches = [term.fullmatch(t) for t in terms]
        if all(matches) and sorted(int(m.group(1)) for m in matches) == sorted(reactants):
            return row
    return None


def has_value(letters, writes, existing, row, f):
    """Whether the row's `f` cell is being written now or already holds something."""
    return f in letters and (row in writes.get(f, {}) or not is_empty(existing.get((row, f))))


def choose_reference(existing, letters, writes, reactants, pairs, sum_field, what):
    """(ref, note) for the DH formulas of one kind (pairs: DFT_DH_PAIRS or CCSD_DH_PAIRS): the "sum" row of exactly
    these reactants if the sheet has one, else the reactant rows themselves; (None, why) if a reactant has no value."""
    needed = [h for dh, h in pairs if dh in letters and h in letters]
    if not needed:
        return None, "the sheet has no matching columns"

    def complete(row):
        return all(has_value(letters, writes, existing, row, h) for h in needed)

    named = " + ".join(map(str, reactants))
    # The sum row computes its own H from the summed energy (e.g. "=S11+K11"), so then only it needs the H values and
    # the reactants only need the value it adds up.
    sum_row = find_sum_row(existing, letters, sum_field, reactants)
    if sum_row and complete(sum_row) and all(has_value(letters, writes, existing, r, sum_field) for r in reactants):
        return sum_row, f"reactant rows {named} (through their 'sum' row {sum_row})"
    missing = [r for r in reactants if not complete(r)]
    if missing:
        rows = ", ".join(map(str, missing))
        return None, f"reactant row{'s' if len(missing) > 1 else ''} {rows} {'have' if len(missing) > 1 else 'has'} no {what}"
    return tuple(reactants), f"reactant row{'s' if len(reactants) > 1 else ''} {named}"


def dh_targets(rows, groups, skip):
    """(rows that get a DH, [(row, name)] pieces left without one). rows: (row, name) being filled. A piece of a "sum"
    row gets no DH; its sum row (no file name, so never filled itself) gets one when any of its pieces is filled."""
    pieces = set().union(*groups.values()) if groups else set()
    filled = {r for r, _ in rows}
    targets = [r for r, _ in rows if r not in pieces]
    targets += sorted(s for s, parts in groups.items() if parts & filled and s not in filled and s not in skip)
    return targets, [(r, n) for r, n in rows if r in pieces and r not in skip]


def plan_dh(rows, pairs, build, existing, letters, writes, overwrite, ref, skip):
    """Writes the DH formulas (pairs: (DH column, H column)) of `rows` that have the H value; returns the rows written."""
    done = set()
    for row in rows:
        if row in skip:
            continue
        for dh, formula in build(letters, row, ref).items():
            h = dict(pairs)[dh]
            if not has_value(letters, writes, existing, row, h):
                continue
            if not is_empty(existing.get((row, dh))) and not overwrite:
                continue
            writes[dh][row] = formula
            done.add(row)
    return done


def _ccsd_dh_only(letters, row, ref):
    return {f: v for f, v in ccsd_formulas(letters, row, ref).items() if f in dict(CCSD_DH_PAIRS)}


def plan_fill(names, existing, layout, scale_cell, index, duplicates, overwrite, report, parse_cache=None,
              store=None, orca=None, progress=None, old_values=None, reactants=None):
    """Decide what to write without touching the sheet.

    names: list of (row, cell_value) from the file-name column
    existing: dict (row, field) -> current cell content ("=..." for formulas)
    orca: (index, duplicates) of the *_orca.out files, for the CCSD(T) columns (None = skip them)
    progress: optional Progress (the button's bar in Excel's status bar): Gaussian logs move it 5-75%, ORCA files 75-92%
    old_values: optional dict (row, field) -> value a formula cell showed, only used to describe overwritten cells
    reactants: the reactant rows the user named (list, [] = none). Given, the DFT DH (0 K) / DH (298 K) columns are
        filled relative to them and the CCSD(T) DH (eV) columns use them too. None (not asked): the DFT DH columns are
        left alone and the CCSD(T) DH uses the sheet's own reference row (dh_reference_row).
    returns: dict field -> dict row -> value or formula
    """
    report.overwrite = overwrite
    report.dh_reactants = None if reactants is None else list(reactants)
    sources = {}                       # row -> (log file, ORCA file), for the overwrite list
    letters = {k: col.letter for k, col in layout.columns.items()}
    value_fields = [f for f in (*VALUE_FIELDS, *S2_FIELDS) if f in letters]
    writes = {f: {} for f in (*value_fields, *FORMULA_FIELDS, *DH_FIELDS, "orca_file", "ccsd_ele", *CCSD_FORMULA_FIELDS)}
    dft_rows, dft_unchanged = [], set()   # rows whose log was read fine; of those, the ones nothing was written into

    resolved = []
    reactant_only = {r for r, _ in report.reactants_added}
    for row, name in names:
        if is_empty(name) or not isinstance(name, str):
            continue
        path, reason = find_log_file(name, index, duplicates)
        if path is None:
            if row in reactant_only:     # filled only for DH; often typed in already, so not counted as blank
                report.reactant_no_log.append((row, name))
                continue
            (report.failed if reason.startswith("duplicate") else report.no_match).append((row, name, reason))
            continue
        resolved.append((row, name, path))
        sources[row] = (path, None)

    step = progress.part(f"reading {len(resolved)} Gaussian log files", 0.05, 0.75) if progress else None
    parsed = parse_all([path for _, _, path in resolved], parse_cache, store, progress=step)

    for row, name, path in resolved:
        result = parsed[path]
        if result.error:
            report.failed.append((row, name, result.error))
            continue

        values = dict(result.values)
        values["ele"] = round(values["ele"], 6)
        wrote = False
        diffs = []
        for f in value_fields:
            if values.get(f) is None:
                continue
            current = existing.get((row, f))
            if is_formula(current):
                report.kept_formulas.append((row, f))
                continue
            if not is_empty(current) and not overwrite:
                if not same_value(current, values[f]):
                    diffs.append((f, current, values[f]))
                continue
            writes[f][row] = values[f]
            wrote = True
        if diffs:
            report.out_of_date.append((row, name, diffs))
        for f, formula in scaled_formulas(letters, row, scale_cell).items():
            current = existing.get((row, f))
            if not is_empty(current) and not overwrite:
                continue
            writes[f][row] = formula
            wrote = True
        dft_rows.append((row, name))
        if wrote:
            report.filled += 1
        else:
            report.unchanged += 1
            dft_unchanged.add(row)

    if reactants:
        plan_dft_dh(dft_rows, dft_unchanged, existing, letters, writes, overwrite, report, reactants)
    elif reactants is not None:
        report.dh_note = "no reactant rows given"

    if "ccsd_ele" in letters and orca is not None:
        step = progress.part("reading ORCA _orca.out files (CCSD(T))", 0.75, 0.92) if progress else None
        energy_only = {row for row, _ in report.energy_rows}
        plan_ccsd([(r, n) for r, n in names if r not in energy_only], existing, letters, writes, orca, overwrite,
                  report, parse_cache, store, step, sources, reactants, {r for r, _ in report.reactants_added})

    report.failed.sort(key=lambda item: item[0])
    if overwrite:
        record_overwrite(writes, existing, report, letters, sources, old_values)
    return {f: rows for f, rows in writes.items() if rows}


def plan_dft_dh(rows, unchanged, existing, letters, writes, overwrite, report, reactants):
    """DFT DH (0 K) / DH (298 K) of the rows whose log was read, relative to the reactant rows (adds to `writes`).

    The reactant rows themselves get none (the sheet compares them with each other there), and neither do the pieces
    of a "sum" row: the sum row gets the DH instead. A row whose only new cell is a DH formula counts as filled.
    """
    if not any(dh in letters for dh, _ in DFT_DH_PAIRS):
        report.dh_note = "the sheet has no DH (0 K) / DH (298 K) columns"
        return
    report.dh_ref, report.dh_note = choose_reference(existing, letters, writes, reactants, DFT_DH_PAIRS, "scaled_h0k",
                                                     "scaled H(0K) / H(298K) value")
    if report.dh_ref is None:
        if report.reactant_no_log:
            report.dh_note += " (no log in the log folder for " + ", ".join(
                f"row {r}: {n}.log" for r, n in report.reactant_no_log) + ")"
        return
    skip = set(reactants) | ({report.dh_ref} if isinstance(report.dh_ref, int) else set())
    # The CCSD ELE sums count too: they pair the same molecules, and a fresh sheet may have them before the DFT sums.
    groups = sum_groups(existing, letters, DFT_SUM_FIELDS + CCSD_SUM_FIELDS)
    targets, report.dh_parts = dh_targets(rows, groups, skip)
    done = plan_dh(targets, DFT_DH_PAIRS, dft_dh_formulas, existing, letters, writes, overwrite, report.dh_ref, skip)
    report.dh_filled = len(done)
    moved = len(done & unchanged)
    report.unchanged -= moved
    report.filled += moved


def plan_ccsd(names, existing, letters, writes, orca, overwrite, report, parse_cache, store, progress=None,
              sources=None, reactants=None, quiet=()):
    """The CCSD(T) columns of the "si" rows, from each row's <name>_orca.out (adds to `writes`). "energy" rows are
    left out by the caller: they never get anything from ORCA.

    Independent of the DFT part: the energy is filled whenever the ORCA file is good. The CCSD H formulas add the
    row's DFT scaled ZPE / thermal correction, so they are only written when the row has those values. The DH (eV)
    formulas come last, once every row's CCSD H is known: relative to the reactant rows when the user named them,
    else to the sheet's own reference row. quiet: rows filled only because they are reactants; a missing ORCA file
    isn't reported for them (the sheet usually has their CCSD energy already).
    """
    report.ccsd_columns = True
    orca_index, orca_dups = orca
    groups = sum_groups(existing, letters, CCSD_SUM_FIELDS)
    pieces = set().union(*groups.values()) if groups else set()
    dh_rows, unchanged = [], set()     # (row, name) with a CCSD H; rows nothing was written into

    # Unlike Gaussian logs, an ORCA name found in several folders is still used when every copy gives the same energy
    # (on the shared drive such copies are the same calculation filed twice). Different energies -> left blank.
    resolved = []
    for row, name in names:
        if is_empty(name) or not isinstance(name, str):
            continue
        wanted = orca_name(name)
        key = lookup_key(wanted + ".out", ORCA_SUFFIX)
        paths = orca_dups.get(key) or ([orca_index[key]] if key in orca_index else [])
        if not paths:
            if row not in quiet:
                report.ccsd_no_match.append((row, name, wanted + ".out"))
            continue
        resolved.append((row, name, wanted, paths))
    parsed = parse_all([p for *_, paths in resolved for p in paths], parse_cache, store, parse_orca, progress)

    for row, name, wanted, paths in resolved:
        results = [parsed[p] for p in paths]
        if len(paths) > 1:
            energies = {r.values.get("ccsd_ele") for r in results}
            if any(r.error for r in results) or len(energies) != 1:
                found = "; ".join(f"{p} = {r.error or r.values['ccsd_ele']}" for p, r in zip(paths, results))
                report.ccsd_dup_conflict.append((row, name, found))
                continue
            report.ccsd_dup_agreed.append((row, name, len(paths)))
        result = results[0]
        if sources is not None:
            sources[row] = (sources.get(row, (None, None))[0], paths[0])
        if result.error:
            report.ccsd_failed.append((row, name, result.error))
            continue
        wrote = False
        if "orca_file" in letters:
            current = existing.get((row, "orca_file"))
            if not is_formula(current) and (is_empty(current) or overwrite) and current != wanted:
                writes["orca_file"][row] = wanted
                wrote = True
        energy = result.values["ccsd_ele"]
        current = existing.get((row, "ccsd_ele"))
        if is_formula(current):
            report.kept_formulas.append((row, "ccsd_ele"))
        elif not is_empty(current) and not overwrite:
            if not same_value(current, energy):
                report.out_of_date.append((row, name, [("ccsd_ele", current, energy)]))
        else:
            writes["ccsd_ele"][row] = energy
            wrote = True

        formulas = ccsd_formulas(letters, row, None)          # CCSD H only; the DH formulas are planned below
        missing_dft = False
        for h, correction in (("ccsd_h0k", "scaled_zpe"), ("ccsd_h298k", "scaled_thermal")):
            if h in formulas and not has_value(letters, writes, existing, row, correction):
                formulas.pop(h)
                missing_dft = True
        if missing_dft:
            report.ccsd_no_dft.append((row, name))
        if row in pieces:
            report.ccsd_parts.append((row, name))
        if not missing_dft:
            dh_rows.append((row, name))
        for f, formula in formulas.items():
            current = existing.get((row, f))
            if not is_empty(current) and not overwrite:
                continue
            writes[f][row] = formula
            wrote = True
        if wrote:
            report.ccsd_filled += 1
        else:
            report.ccsd_unchanged += 1
            unchanged.add(row)

    skip = set()
    if reactants is None:
        ref, report.ccsd_ref_note = dh_reference_row(existing)
    elif not reactants:
        ref, report.ccsd_ref_note = None, "no reactant rows given"
    else:
        ref, report.ccsd_ref_note = choose_reference(existing, letters, writes, reactants, CCSD_DH_PAIRS, "ccsd_ele",
                                                     "CCSD(T) H value")
        skip = set(reactants) | ({ref} if isinstance(ref, int) else set())
    report.ccsd_ref = ref
    if ref:
        skip |= {ref} if isinstance(ref, int) else set()
        targets, _ = dh_targets(dh_rows, groups, skip)
        done = plan_dh(targets, CCSD_DH_PAIRS, _ccsd_dh_only, existing, letters, writes, overwrite, ref, skip)
        moved = len(done & unchanged)
        report.ccsd_unchanged -= moved
        report.ccsd_filled += moved
