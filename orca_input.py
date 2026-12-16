"""Writes the DLPNO-CCSD(T) input file (<name>_orca.inp) for a finished Gaussian optimization.

The lab's inputs are a fixed header plus "* xyz <charge> <multiplicity>" and the optimized geometry, one atom per line
labelled element symbol + atom number ("C1", "H10"). Checked against 305 existing reference inputs: the geometry
is always the last orientation block in the log ("Standard orientation", or "Input orientation" for nosymm jobs) and
the charge/multiplicity those of the last job step.

Logs can be hundreds of MB, so only the end is read: the last orientation is always within ~650 KB of the end, and the
charge,multiplicity is in the summary ("archive") block Gaussian prints at the very end of a successful job.
"""
import os
import re

from orca_parser import orca_name

INPUT_SUFFIX = "_orca.inp"
ORCA_FOLDER, OUTPUT_FOLDER = "Orca", "Output"   # <log folder>\Orca\*.inp and <log folder>\Orca\Output\*.out
METHOD_LINE = "! dlpno-ccsd(t) aug-cc-pvqz aug-cc-pVQZ/C tightscf"
DEFAULT_NPROCS, DEFAULT_MAXCORE = 50, 8000   # processors and memory per core (MB); the user can choose others


def header_lines(nprocs=DEFAULT_NPROCS, maxcore=DEFAULT_MAXCORE):
    return (METHOD_LINE, f"%pal nprocs {nprocs} end", f"%maxcore {maxcore}")


def positive_whole_number(text, what):
    """(number, None) or (None, plain error message) for a user-typed processor count or memory size."""
    try:
        value = int(str(text).strip())
    except ValueError:
        return None, f"{what} must be a whole number like 50, not '{text}'."
    if value <= 0:
        return None, f"{what} must be greater than 0, not {value}."
    return value, None

SYMBOLS = (
    "X H He Li Be B C N O F Ne Na Mg Al Si P S Cl Ar K Ca Sc Ti V Cr Mn Fe Co Ni Cu Zn Ga Ge As Se Br Kr "
    "Rb Sr Y Zr Nb Mo Tc Ru Rh Pd Ag Cd In Sn Sb Te I Xe Cs Ba La Ce Pr Nd Pm Sm Eu Gd Tb Dy Ho Er Tm Yb Lu "
    "Hf Ta W Re Os Ir Pt Au Hg Tl Pb Bi Po At Rn Fr Ra Ac Th Pa U Np Pu Am Cm Bk Cf Es Fm Md No Lr "
    "Rf Db Sg Bh Hs Mt Ds Rg Cn Nh Fl Mc Lv Ts Og"
).split()

TAIL_BYTES = 1 << 20          # first read; doubled until the last orientation (and a little before it) is inside
MARGIN = 64 * 1024            # bytes before the orientation that must be read too (the "Stationary point" line)
_ORIENTATIONS = (b"Standard orientation:", b"Input orientation:")
_CHARGE = re.compile(rb"Charge =\s*(-?\d+) Multiplicity =\s*(\d+)")
_ATOM = re.compile(rb"^\s*\d+\s+(\d+)\s+-?\d+\s+(-?\d+\.\d+)\s+(-?\d+\.\d+)\s+(-?\d+\.\d+)\s*$")


class Geometry:
    def __init__(self, charge=None, multiplicity=None, atoms=None, error=None):
        self.charge, self.multiplicity = charge, multiplicity
        self.atoms = atoms or []          # (atomic number, x, y, z as text from the log)
        self.error = error


def _read_tail(fh, size, nbytes):
    fh.seek(max(0, size - nbytes))
    return fh.read()


def _last_orientation(data):
    """(position, atoms) of the last orientation block in `data`, or (-1, None)."""
    pos = max(data.rfind(o) for o in _ORIENTATIONS)
    if pos < 0:
        return -1, None
    lines = data[pos:pos + 200 * 1024].splitlines()
    atoms = []
    # title, dashes, two header lines, dashes, then one line per atom until the closing dashes
    for line in lines[5:]:
        m = _ATOM.match(line)
        if not m:
            break
        atoms.append((int(m.group(1)), *(g.decode() for g in m.group(2, 3, 4))))
    return pos, atoms or None


def _archive_charge(data):
    """(charge, multiplicity) from the last archive block (" 1\\1\\GINC...\\\\route\\\\title\\\\0,1\\C,..."), or None."""
    start = data.rfind(b"\n 1\\1\\")
    if start < 0:
        return None
    end = data.find(b"@", start)
    block = b"".join(line.strip() for line in data[start:end if end > 0 else None].splitlines())
    parts = block.split(b"\\\\")
    m = re.match(rb"(-?\d+),(\d+)", parts[3]) if len(parts) > 3 else None
    return (int(m.group(1)), int(m.group(2))) if m else None


def _last_charge_line(fh, size):
    """(charge, multiplicity) of the last "Charge = x Multiplicity = y" line, read backwards in blocks."""
    block, end, carry = 4 << 20, size, b""
    while end > 0:
        start = max(0, end - block)
        fh.seek(start)
        data = fh.read(end - start) + carry
        found = list(_CHARGE.finditer(data))
        if found:
            return int(found[-1].group(1)), int(found[-1].group(2))
        carry, end = data[:200], start
    return None


def read_geometry(path):
    """The optimized geometry and charge/multiplicity of a Gaussian log, or Geometry(error=reason)."""
    try:
        size = os.path.getsize(path)
        with open(path, "rb") as fh:
            nbytes = TAIL_BYTES
            while True:
                data = _read_tail(fh, size, nbytes)
                pos, atoms = _last_orientation(data)
                if nbytes >= size or (pos >= MARGIN and atoms):
                    break
                nbytes *= 2
            last_line = data.rstrip().rsplit(b"\n", 1)[-1].strip()
            if not last_line.startswith(b"Normal termination"):
                return Geometry(error="job did not finish normally (no Normal termination)")
            if not atoms:
                return Geometry(error="no geometry (orientation block) found")
            after = data[max(0, pos - MARGIN):]
            if b"Stationary point found" not in after and b"Frequencies --" not in after:
                return Geometry(error="not an optimized geometry (no 'Stationary point found' or frequencies)")
            cm = _archive_charge(data) or _last_charge_line(fh, size)
    except OSError:
        return Geometry(error="file unreadable")
    if cm is None:
        return Geometry(error="no charge/multiplicity found")
    if any(not 0 < z < len(SYMBOLS) for z, *_ in atoms):
        return Geometry(error="unknown atomic number in the geometry")
    return Geometry(cm[0], cm[1], atoms)


def input_text(geometry, nprocs=DEFAULT_NPROCS, maxcore=DEFAULT_MAXCORE):
    """The full input file text (Windows line ends, as in the lab's files)."""
    lines = [*header_lines(nprocs, maxcore), "", f"* xyz {geometry.charge} {geometry.multiplicity}"]
    for i, (z, x, y, zc) in enumerate(geometry.atoms, 1):
        label = f"{SYMBOLS[z]}{i}"
        lines.append(f"{label:<12}{float(x):11.8f}{float(y):15.8f}{float(zc):15.8f}")
    lines.append("*")
    return "\r\n".join(lines) + "\r\n"


def input_path(log_path, log_root=None, dest_root=None):
    """Where the input for a log goes, always in the reference layout <folder of the log>\\Orca\\<name>_orca.inp.

    By default that is next to the log itself. With dest_root (a folder chosen for the inputs) the log's subfolders
    below log_root are recreated there: logs\\SET_A_by_C2\\x.log -> <dest_root>\\SET_A_by_C2\\Orca\\x_orca.inp.
    """
    stem = os.path.splitext(os.path.basename(log_path))[0]
    folder = os.path.dirname(log_path)
    if dest_root:
        sub = os.path.relpath(folder, log_root) if log_root else "."
        folder = os.path.normpath(os.path.join(dest_root, sub))
    return os.path.join(folder, ORCA_FOLDER, orca_name(stem) + ".inp")
