import re
from dataclasses import dataclass

HEADER_ROWS_TO_SCAN = 10

# Headers are compared after normalize(): lowercase, no spaces, no parentheses.
HEADER_ALIASES = {
    "file": ["file name", "filename", "file", "dft file name", "log file"],
    "ele": ["ele", "electronic energy", "ee", "scf", "scf energy"],
    "zpe": ["zpe", "zero-point", "zero point", "zpe correction", "zero-point correction"],
    "h0k": ["ele+zpe=h(0k)", "h(0k)", "h0k", "h (0 k)"],
    "h298k": ["h (298k)", "h(298k)", "h298k", "h (298 k)"],
    "g298k": ["g (298k)", "g(298k)", "g298k", "g (298 k)"],
    "scaled_h0k": ["scaled h(0k)", "scaled h0k"],
    "scaled_h298k": ["scaled h(298k)", "scaled h298k"],
    "scaled_zpe": ["scaled zpe"],
    "scaled_thermal": ["scaled thermal correction", "scaled thermal corr"],
    # DFT reaction enthalpies in eV, relative to the reactant rows the user names (only filled when they do)
    "dh0k": ["dh (0 k)"],
    "dh298k": ["dh (298 k)"],
    # DLPNO-CCSD(T) single points from ORCA (the *_orca.out files) and what the sheet computes from them.
    "orca_file": ["dlpno ccsd(t) file name", "dlpno ccsd(t) file"],
    "ccsd_ele": ["ccsd ele"],
    "ccsd_h0k": ["ccsd h(0k)", "ccsd h(0 k)"],
    "ccsd_h298k": ["ccsd h(298k)", "ccsd h(298 k)"],
    "ccsd_dh0k": ["dh (0 k,ev)", "dh (0 k, ev)"],
    "ccsd_dh298k": ["dh (298 k,ev)", "dh (298 k, ev)"],
}
SCALING_LABEL = "scaling factor"

# Column C holds the review notes; only rows whose note says "si" or "energy" are filled (fixed column, as the lab
# asked; fill.MARKERS).
NOTE_COLUMN = 3

# <S**2> columns: a cell mentioning S**2 (e.g. "final <S**2>") with "Before"/"After" headers at or just below it
# and to its right, or headers that say it directly (e.g. "S**2 before"). A plain "Before"/"After" elsewhere is ignored.
S2_LABEL = "s**2"
S2_SEARCH_ROWS = 3
S2_SEARCH_COLS = 4


@dataclass
class Column:
    letter: str
    index: int
    header_row: int


@dataclass
class Layout:
    columns: dict
    data_start_row: int


def normalize(text):
    return re.sub(r"[\s()]", "", str(text).lower())


def column_letter(index):
    letters = ""
    while index > 0:
        index, remainder = divmod(index - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


_ALIASES = {field: {normalize(a) for a in aliases} for field, aliases in HEADER_ALIASES.items()}


def _matches(field, text):
    if field == "file":
        return text in _ALIASES["file"] or text.startswith("filename")
    return text in _ALIASES[field]


def find_columns(rows):
    """rows: list of row lists for the top of the sheet; rows[0] is sheet row 1."""
    columns = {}
    for field in HEADER_ALIASES:
        for r, row in enumerate(rows[:HEADER_ROWS_TO_SCAN], start=1):
            for c, value in enumerate(row, start=1):
                if value is None or not isinstance(value, str):
                    continue
                if _matches(field, normalize(value)):
                    columns[field] = Column(column_letter(c), c, r)
                    break
            if field in columns:
                break
    columns.update(_find_s2_columns(rows[:HEADER_ROWS_TO_SCAN]))
    if not columns:
        return Layout(columns, 1)
    return Layout(columns, max(col.header_row for col in columns.values()) + 1)


def _find_s2_columns(rows):
    found, labels = {}, []
    for r, row in enumerate(rows, start=1):
        for c, value in enumerate(row, start=1):
            if not isinstance(value, str) or S2_LABEL not in value.lower():
                continue
            text = normalize(value)
            if "before" in text:
                found.setdefault("s2_before", Column(column_letter(c), c, r))
            elif "after" in text:
                found.setdefault("s2_after", Column(column_letter(c), c, r))
            else:
                labels.append((r, c))
    for r0, c0 in labels:
        for r in range(r0, min(r0 + S2_SEARCH_ROWS, len(rows) + 1)):
            row = rows[r - 1]
            for c in range(c0, min(c0 + S2_SEARCH_COLS, len(row) + 1)):
                text = normalize(row[c - 1]) if isinstance(row[c - 1], str) else ""
                if text == "before":
                    found.setdefault("s2_before", Column(column_letter(c), c, r))
                elif text == "after":
                    found.setdefault("s2_after", Column(column_letter(c), c, r))
    return found


def inspect_sheet(rows):
    """Returns (layout, scale_cell, scale_value, error); error says why a sheet can't be filled, else None."""
    layout = find_columns(rows)
    scale_cell, scale_value = find_scaling_cell(rows)
    return layout, scale_cell, scale_value, validate_layout(layout, scale_cell)


def validate_layout(layout, scale_cell):
    """Returns an error message, or None when the sheet can be filled."""
    if "file" not in layout.columns:
        return f"Could not find a 'File Name' column in the first {HEADER_ROWS_TO_SCAN} rows."
    energy = [f for f in layout.columns if f != "file"]
    if not energy:
        return "Could not find any energy columns (ELE, ZPE, H(0K), H(298K), G(298K)...)."
    if any(f.startswith("scaled_") for f in energy) and scale_cell is None:
        return "Found scaled columns but no 'Scaling factor' cell (label with the number in the cell to its right)."
    return None


def find_scaling_cell(rows):
    """Returns (absolute address of the cell right of the label, its value) or (None, None)."""
    for r, row in enumerate(rows[:HEADER_ROWS_TO_SCAN], start=1):
        for c, value in enumerate(row, start=1):
            if isinstance(value, str) and normalize(value).startswith(normalize(SCALING_LABEL)):
                number = row[c] if c < len(row) else None
                return f"${column_letter(c + 1)}${r}", number
    return None, None
