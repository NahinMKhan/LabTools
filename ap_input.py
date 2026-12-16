"""The Gaussian input (<name>_1_3.gjf) for the triplet single point of approximate spin projection (AP).

A biradical (broken-symmetry singlet) structure's energy is corrected with the energy and <S**2> of the triplet at the
same geometry. The sheet has a yellow row "<name>_1_3" under the structure's row (and an "AP" row under that); its
input is the structure's optimized geometry with the structure's charge and multiplicity 3. Matches the lab's 126
inputs in AP_5_21_26 byte for byte: a fixed header, "charge 3", one atom per line (element, x, y, z with 6 decimals),
a blank line at the end, Windows line ends.
"""
import re

from orca_input import SYMBOLS

TRIPLET_SUFFIX = "_1_3"
INPUT_EXTENSION = ".gjf"
METHOD_LINE = "# uwb97xd/6-31+g(d,p) sp"
TITLE = "Title Card Required"
DEFAULT_NPROCS, DEFAULT_MEMORY = 60, "60GB"
_MEMORY = re.compile(r"(\d+)\s*([KMGT]?[BW])?", re.IGNORECASE)


def structure_name(triplet_name):
    """'1-CH3NH[MOL-H+HN2]_2_1_3' -> '1-CH3NH[MOL-H+HN2]_2' (the row whose log has the geometry), or None."""
    name = str(triplet_name).strip()
    if name.lower().endswith(TRIPLET_SUFFIX) and len(name) > len(TRIPLET_SUFFIX):
        return name[:-len(TRIPLET_SUFFIX)]
    return None


def needs_ap(s2_before):
    """AP is only done for structures with spin contamination: S**2 before annihilation not 0 and not blank."""
    try:
        return float(s2_before) != 0
    except (TypeError, ValueError):
        return False


def memory_text(text):
    """(%mem value like '60GB', None) or (None, plain error message) for what the user typed."""
    m = _MEMORY.fullmatch(str(text).strip())
    if not m or int(m.group(1)) <= 0:
        return None, f"The memory (%mem) must look like 60GB, not '{text}'."
    return f"{int(m.group(1))}{(m.group(2) or 'GB').upper()}", None


def input_text(geometry, nprocs=DEFAULT_NPROCS, memory=DEFAULT_MEMORY):
    """The full .gjf text for a structure's orca_input.Geometry (its charge, multiplicity 3)."""
    lines = [f"%nprocshared={nprocs}", f"%mem={memory}", METHOD_LINE, "", TITLE, "", f"{geometry.charge} 3"]
    for z, x, y, c in geometry.atoms:
        lines.append(f"{SYMBOLS[z]}{float(x):17.6f}{float(y):16.6f}{float(c):16.6f}")
    return "\r\n".join(lines) + "\r\n\r\n"
