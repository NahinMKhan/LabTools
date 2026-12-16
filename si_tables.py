"""The structures for a paper's Supporting Information (button "Make SI Tables"): which rows, in which order, and
each one's optimized geometry and energies. Writing them into Word is make_si_tables.py's job.

The reference rules:
1. Rows: every row marked "si" in column C, in the sheet's row order (not in the order of column C's numbers).
2. Coordinates: in the log, find "Optimized" (the last "Optimized Parameters" of the optimization), then the first
   "Standard orientation" after it (read_optimized_geometry).
3. Energies: the thermochemistry block near the end of the log (read_thermo), printed as Gaussian wrote them.
The Gaussian values Extract Data reads (gaussian_parser.parse_log, through the parse cache) are read too. A log
Extract Data would refuse (no Normal termination, ...) is still used when its coordinates and thermochemistry block
are there (the numbers are often good enough), with a warning: the Word file highlights it so the team checks it. Without them (e.g. a scan: no frequency calculation) it is left out.
"""
import os
import re
from dataclasses import dataclass, field

from fill import is_empty, parse_all, row_marker
from log_index import find_log_file
from orca_input import _ATOM, SYMBOLS, Geometry

_NUMBER = re.compile(r"\s*(\d+)(?!\d)")
THERMO_LABELS = (
    "Zero-point correction",
    "Thermal correction to Energy",
    "Thermal correction to Enthalpy",
    "Thermal correction to Gibbs Free Energy",
    "Sum of electronic and zero-point Energies",
    "Sum of electronic and thermal Energies",
    "Sum of electronic and thermal Enthalpies",
    "Sum of electronic and thermal Free Energies",
)
_THERMO_LINE = re.compile(rb"^\s*([A-Za-z][A-Za-z -]*?)=\s*(-?\d+\.\d+)")
THERMO_TAIL = 256 * 1024       # first read; doubled until the last thermochemistry block is inside


def read_thermo(path):
    """([(label, value as printed)] of the last thermochemistry block of a Gaussian log, error or None)."""
    try:
        size = os.path.getsize(path)
        with open(path, "rb") as fh:
            nbytes = THERMO_TAIL
            while True:
                fh.seek(max(0, size - nbytes))
                data = fh.read()
                pos = data.rfind(b" Zero-point correction=")
                if pos >= 0 or nbytes >= size:
                    break
                nbytes *= 2
    except OSError:
        return [], "file unreadable"
    if pos < 0:
        return [], "no thermochemistry (Zero-point correction) in the log"
    found = []
    for line in data[pos:].splitlines()[:len(THERMO_LABELS)]:
        m = _THERMO_LINE.match(line)
        if m:
            found.append((m.group(1).decode().strip(), m.group(2).decode()))
    if [label for label, _ in found] != list(THERMO_LABELS):
        return [], "the thermochemistry block is incomplete"
    return found, None


GEOMETRY_TAIL = 1 << 20        # first read; doubled until the "Optimized" marker and an orientation after it are inside
_OPTIMIZED = (b"Optimized Parameters", b"Stationary point found", b"Optimization completed")


def _orientation_atoms(data, pos):
    """[(atomic number, x, y, z as text)] of the orientation block starting at pos."""
    atoms = []
    # title, dashes, two header lines, dashes, then one line per atom until the closing dashes
    for line in data[pos:pos + 200 * 1024].splitlines()[5:]:
        m = _ATOM.match(line)
        if not m:
            break
        atoms.append((int(m.group(1)), *(g.decode() for g in m.group(2, 3, 4))))
    return atoms


def read_optimized_geometry(path):
    """The reference rule: the last "Optimized" marker of the log (Optimized Parameters; else Stationary point found
    or Optimization completed), then the first "Standard orientation" after it ("Input orientation" when the job
    printed none, e.g. nosymm). Geometry(atoms=...) or Geometry(error=reason)."""
    try:
        size = os.path.getsize(path)
        with open(path, "rb") as fh:
            nbytes = GEOMETRY_TAIL
            while True:
                fh.seek(max(0, size - nbytes))
                data = fh.read()
                marker = next((p for p in (data.rfind(m) for m in _OPTIMIZED) if p >= 0), -1)
                after = data.find(b"Standard orientation:", marker) if marker >= 0 else -1
                if after < 0 and marker >= 0:
                    after = data.find(b"Input orientation:", marker)
                if after >= 0 or nbytes >= size:
                    break
                nbytes *= 2
    except OSError:
        return Geometry(error="file unreadable")
    if marker < 0:
        return Geometry(error="no 'Optimized' in the log (not an optimization)")
    if after < 0:
        return Geometry(error="no Standard orientation after 'Optimized'")
    atoms = _orientation_atoms(data, after)
    if not atoms:
        return Geometry(error="the Standard orientation after 'Optimized' is empty")
    if any(not 0 < z < len(SYMBOLS) for z, *_ in atoms):
        return Geometry(error="unknown atomic number in the geometry")
    return Geometry(atoms=atoms)


def note_number(note):
    """The number a column C note starts with ("12. si" -> 12, "11 SI." -> 11), or None."""
    m = _NUMBER.match(note) if isinstance(note, str) else None
    return int(m.group(1)) if m else None


@dataclass
class Structure:
    row: int
    name: str
    number: int                                  # column C's number, or None (it doesn't decide the order)
    red: bool = False
    log: str = None
    geometry: object = None                      # orca_input.Geometry (atoms only)
    values: dict = field(default_factory=dict)   # gaussian_parser fields: ele, zpe, h0k, h298k, g298k
    thermo: list = field(default_factory=list)   # [(label, value text)]: the log's 8 thermochemistry lines
    title: str = ""                              # the sheet's description (column B), else the file name
    error: str = None                            # why it can't go into the SI
    warning: str = None                          # in the SI, highlighted: what is wrong with its log (numbers kept)

    @property
    def usable(self):
        return not self.red and self.error is None

    def atoms(self):
        """[(element symbol, x, y, z as text from the log)] of the optimized geometry."""
        return [(SYMBOLS[z], x, y, c) for z, x, y, c in self.geometry.atoms]


@dataclass
class SiSelection:
    structures: list = field(default_factory=list)   # in the sheet's row order


def select(names, notes, red_rows):
    """Every si row, in the sheet's row order (the reference rule; column C's numbers don't decide the order).
    names: [(row, file name)] in row order; notes: row -> column C value; red_rows: rows whose file name is red (kept,
    marked, so the report can list them)."""
    selection = SiSelection()
    for row, name in names:
        if is_empty(name) or not isinstance(name, str) or row_marker(notes.get(row)) != "si":
            continue
        selection.structures.append(Structure(row, name.strip(), note_number(notes.get(row)), red=row in red_rows))
    return selection


def collect(selection, logs, store=None, progress=None, start=0.0, end=1.0):
    """Fills in each usable structure's log, geometry and energies (or its error). logs: (index, duplicates) from
    log_index.build_file_index; store: an optional log_cache.LogCache; progress: an optional fill.Progress, moved
    from start to end over the three steps (geometries, energies, thermochemistry)."""
    index, duplicates = logs
    third = (end - start) / 3
    steps = [progress.part(text, start + k * third, start + (k + 1) * third) if progress else None
             for k, text in enumerate(("reading the geometries", "reading the energies", "reading the thermochemistry"))]
    todo = []
    for done, s in enumerate(selection.structures):
        if steps[0]:
            steps[0](done, len(selection.structures))
        if s.red:
            continue
        s.log, reason = find_log_file(s.name, index, duplicates)
        if s.log is None:
            s.error = reason
            continue
        s.geometry = read_optimized_geometry(s.log)
        if s.geometry.error:
            s.error = s.geometry.error
            continue
        todo.append(s)
    parsed = parse_all([s.log for s in todo], store=store, progress=steps[1])
    for done, s in enumerate(todo):
        if steps[2]:
            steps[2](done, len(todo))
        result = parsed[s.log]
        s.values = result.values
        s.thermo, thermo_error = read_thermo(s.log)
        if result.error and thermo_error:
            s.error = result.error                    # nothing to print (e.g. a scan: no frequency calculation)
        elif result.error:
            s.warning = result.error                  # e.g. stopped after the thermochemistry: kept, highlighted
        else:
            s.error = thermo_error
    return selection
