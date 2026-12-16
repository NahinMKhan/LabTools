"""Approximate spin projection (AP) rows: which structures need them, and what goes into them (button "Extract AP").

The lab's layout, under a structure that needs AP (rows 255-257 of the SET_A sheet):

    255  1-CH3NH[MOL-H+HN2]_2      the broken-symmetry singlet: a normal si row (green)
    256  1-CH3NH[MOL-H+HN2]_2_1_3  yellow: the triplet. D, O, P from its _1_3.log; J = D256+L255
    257  AP                         yellow: D and J by thermo.ap_formula; N = DH (when the reactants are known)

A structure needs AP when it is marked si, its name isn't red, its <S**2> before annihilation on the sheet is above 0
and its own log is a singlet (multiplicity 1); doublets (<S**2> about 0.75) don't. Rows already named <name>_1_3 count
too, whatever their structure row says. Extract Data never touches these rows: Make AP Inputs adds them, Extract AP fills them (in a copy).
"""
import re
from dataclasses import dataclass, field

from ap_input import needs_ap, structure_name
from fill import (count_lines, is_empty, is_formula, parse_all, record_overwrite, row_marker)
from gaussian_parser import parse_single_point
from log_index import find_log_file
from orca_input import read_geometry
from thermo import ap_formula, relative_energy

AP_FIELDS = ("ele", "scaled_h298k", "dh298k", "s2_before", "s2_after")
_AP_ROW = re.compile(r"AP(?![A-Za-z0-9])", re.IGNORECASE)      # "AP", "AP_SET_B_N1_precursor"; not "APx"
YELLOW = 65535                                                    # Excel's Interior.Color for FFFF00 (BGR)


def close(a, b, tolerance=1e-6):
    """Two numbers (or number texts) that differ by no more than tolerance; False when either isn't a number."""
    try:
        return abs(float(a) - float(b)) <= tolerance
    except (TypeError, ValueError):
        return False


def is_ap_row_name(name):
    return isinstance(name, str) and bool(_AP_ROW.match(name.strip()))


@dataclass
class ApReport:
    sheet: str = ""
    overwrite: bool = False
    triplets: int = 0                                      # "<name>_1_3" rows
    missing: list = field(default_factory=list)            # (row, name): needs AP, no yellow rows yet (Make AP Inputs)
    not_inserted: list = field(default_factory=list)       # (row, name, why): si with <S**2> > 0, log can't be used
    filled: int = 0
    unchanged: int = 0
    waiting: list = field(default_factory=list)            # (row, name): no <name>_1_3.log yet
    not_needed: list = field(default_factory=list)         # (row, name): the structure's <S**2> before is 0 or blank
    failed: list = field(default_factory=list)             # (row, name, reason)
    no_ap_row: list = field(default_factory=list)          # (row, name): no AP row right below the triplet
    out_of_date: list = field(default_factory=list)        # (row, name, [(field, sheet, log)])
    overwrite_same: int = 0
    overwrite_changes: list = field(default_factory=list)  # dicts, as fill.record_overwrite makes them
    dh_note: str = ""

    def popup_lines(self):
        lines = [f"Sheet: {self.sheet}", "", "AP - approximate spin projection (the yellow _1_3 and AP rows)"]
        lines += count_lines([
            (self.filled, "filled"),
            (self.unchanged, "already filled"),
            (len(self.waiting), "waiting - no _1_3.log yet (run the inputs from Make AP Inputs)"),
            (len(self.not_needed), "not needed - the structure's S**2 before is 0 or blank"),
            (len(self.failed), "blank - the _1_3.log or the rows can't be used (see the report)"),
            (len(self.no_ap_row), "no AP row right below the _1_3 row, AP formulas not written (Make AP Inputs "
                                  "adds it)"),
            (len(self.missing), "need AP but have no yellow rows yet - run Make AP Inputs first"),
            (len(self.not_inserted), "si rows with S**2 before > 0 whose log can't be used (see the report)"),
        ])
        if self.overwrite:
            n = len(self.overwrite_changes)
            lines.append(f"Rewrite AP rows: {n:,} cells changed, {self.overwrite_same:,} were already correct"
                         + (" (every change is listed in the report)" if n else ""))
        if self.dh_note:
            lines.append(f"DH (298 K) of the AP rows: {self.dh_note}")
        if self.out_of_date:
            lines.append(f"OUT OF DATE: {len(self.out_of_date)} triplet rows keep values that differ from their "
                         "_1_3.log (run again with 'Rewrite the AP rows')")
        return lines

    def details_lines(self):
        from fill import FIELD_LABELS, overwrite_change_text
        sections = (
            ("Changed cells (old value -> new value):", [overwrite_change_text(c) for c in self.overwrite_changes]),
            ("OUT OF DATE, the sheet keeps values that differ from the _1_3.log:",
             [f"  row {r}: {n}  " + "; ".join(f"{FIELD_LABELS[f]} {old} in sheet vs {new} in log" for f, old, new in d)
              for r, n, d in self.out_of_date]),
            ("Need AP but have no yellow _1_3 / AP rows yet (Make AP Inputs adds them):",
             [f"  row {r}: {n}" for r, n in self.missing]),
            ("Marked si with S**2 before > 0, but the log can't be used:",
             [f"  row {r}: {n}  ({why})" for r, n, why in self.not_inserted]),
            ("AP left blank, can't be used:", [f"  row {r}: {n}  ({why})" for r, n, why in self.failed]),
            ("Triplet filled, but no AP row right below it (the AP formulas need one; Make AP Inputs adds it):",
             [f"  row {r}: {n}" for r, n in self.no_ap_row]),
            ("Waiting, no _1_3.log in the AP folder or the log folder yet:", [f"  row {r}: {n}" for r, n in self.waiting]),
            ("Not needed, the structure's S**2 before is 0 or blank (no spin contamination):",
             [f"  row {r}: {n}" for r, n in self.not_needed]),
        )
        out = []
        for title, body in sections:
            if body:
                out += ["", title, *body]
        return out


def structure_rows(names):
    """{triplet row -> its structure row (the nearest row above named <name>), or None} for every "<name>_1_3" row."""
    by_row = {r: n.strip() for r, n in names if isinstance(n, str) and n.strip()}
    found = {}
    for t, n in sorted(by_row.items()):
        base = structure_name(n)
        if base:
            above = [r for r in by_row if r < t and by_row[r].lower() == base.lower()]
            found[t] = max(above) if above else None
    return found


def rows_to_add(names, notes, red_rows, s2, logs, report):
    """Structure rows (with their names) that need AP but have no "<name>_1_3" row yet: marked si, not red, <S**2>
    before above 0, and their own log a singlet. The others with <S**2> > 0 go to report.not_inserted, except doublets
    and the like (not singlets), which simply need no AP."""
    have = {structure_name(n).lower() for _, n in names if isinstance(n, str) and structure_name(n)}
    todo = []
    for row, name in names:
        if is_empty(name) or not isinstance(name, str) or structure_name(name) or row in red_rows:
            continue
        if row_marker(notes.get(row)) != "si" or not needs_ap(s2.get(row)) or name.strip().lower() in have:
            continue
        log, reason = find_log_file(name, *logs)
        if log is None:
            report.not_inserted.append((row, name.strip(), f"{name.strip()}.log: {reason}"))
            continue
        geometry = read_geometry(log)
        if geometry.error:
            report.not_inserted.append((row, name.strip(), geometry.error))
            continue
        if geometry.multiplicity == 1:
            todo.append((row, name.strip()))
            have.add(name.strip().lower())
    return todo


def missing_ap_rows(names):
    """[(row, '<name>_1_3')] of the triplet rows with no AP row right below them (deleted, or its label cleared):
    Make AP Inputs gives each one back, so that Extract AP can write the AP formulas."""
    by_row = dict(names)
    return [(r, n.strip()) for r, n in names
            if isinstance(n, str) and structure_name(n) and not is_ap_row_name(by_row.get(r + 1))]


def plan_ap(names, existing, letters, logs, overwrite, report, ref=None):
    """What to write into the AP rows. names: every (row, file name); existing: (row, field) -> cell content;
    logs: (index, duplicates) of the .log files (AP folder + log folder); ref: the reactants' row(s) for the AP row's
    DH (None: no DH). overwrite: rewrite every AP cell, else only empty ones. Returns field -> row -> value."""
    writes = {f: {} for f in AP_FIELDS}
    triplet_of = structure_rows(names)
    report.triplets = len(triplet_of)
    if not triplet_of or "ele" not in letters or "s2_before" not in letters:
        return {}
    by_row = {r: n.strip() for r, n in names if isinstance(n, str) and n.strip()}
    sources, found = {}, []
    for t, s in sorted(triplet_of.items()):
        name = by_row[t]
        if s is None:
            report.failed.append((t, name, f"no row named {structure_name(name)} above it"))
            continue
        if not needs_ap(existing.get((s, "s2_before"))):
            report.not_needed.append((t, name))
            continue
        path, reason = find_log_file(name, *logs)
        if path is None:
            if reason.startswith("duplicate"):
                report.failed.append((t, name, reason))
            elif all(not is_empty(existing.get((t, f))) for f in ("ele", "s2_before")):
                found.append((t, s, name, None))     # typed in already: only the formulas are written
            else:
                report.waiting.append((t, name))
            continue
        found.append((t, s, name, path))
    # A throwaway cache: these logs must never be read as frequency jobs (parse_log would reject them).
    parsed = parse_all([p for *_, p in found if p], {}, parse=parse_single_point)

    def put(row, f, value, diffs=None):
        if f not in letters:
            return False
        current = existing.get((row, f))
        if not is_formula(value) and not is_formula(current) and close(current, value):
            return False          # e.g. typed with 7 decimals (-500.7480575) vs 6 from the log: the same energy, kept
        if not overwrite and not is_empty(current):
            if diffs is not None and not is_formula(current) and not close(current, value):
                diffs.append((f, current, value))
            return False
        writes[f][row] = value
        return True

    for t, s, name, path in found:
        diffs, wrote = [], False
        if path:
            result = parsed[path]
            if result.error:
                report.failed.append((t, name, result.error))
                continue
            values = dict(result.values)
            values["ele"] = round(values["ele"], 6)
            for f in ("ele", "s2_before", "s2_after"):
                wrote |= put(t, f, values[f], diffs)
        sources[t] = sources[t + 1] = (path, None)
        if "scaled_thermal" in letters:
            wrote |= put(t, "scaled_h298k", f"={letters['ele']}{t}+{letters['scaled_thermal']}{s}")
        if diffs:
            report.out_of_date.append((t, name, diffs))
        a = t + 1
        if not is_ap_row_name(by_row.get(a)):
            report.no_ap_row.append((t, name))
        else:
            s2 = letters["s2_before"]
            wrote |= put(a, "ele", ap_formula(letters["ele"], s2, s, t))
            if "scaled_h298k" in letters:
                wrote |= put(a, "scaled_h298k", ap_formula(letters["scaled_h298k"], s2, s, t))
                if ref is not None and "dh298k" in letters:
                    wrote |= put(a, "dh298k", relative_energy(letters["scaled_h298k"], a, ref, absolute_column=True))
        if wrote:
            report.filled += 1
        else:
            report.unchanged += 1
    if overwrite:
        record_overwrite(writes, existing, report, letters, sources)
    return {f: rows for f, rows in writes.items() if rows}
