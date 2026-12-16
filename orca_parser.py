"""Reads the DLPNO-CCSD(T) single-point energy from an ORCA output file (<name>_orca.out).

ORCA prints the result as "FINAL SINGLE POINT ENERGY  -500.052442167851" and ends a finished job with
"****ORCA TERMINATED NORMALLY****". Like the Gaussian reader, a job that did not finish is never used.
"""
import re

from gaussian_parser import ParseResult

ORCA_SUFFIX = "_orca.out"
_ENERGY = re.compile(rb"FINAL SINGLE POINT ENERGY\s+(-?\d+\.\d+)")
_NORMAL_END = b"ORCA TERMINATED NORMALLY"


def orca_name(gaussian_name):
    """The ORCA file name the lab uses for a Gaussian file name: no [ ] and "_orca" added.

    "TS_3N-CH2NH2[MOL-H+Hn1]_frPES_2" -> "TS_3N-CH2NH2MOL-H+Hn1_frPES_2_orca"
    """
    name = str(gaussian_name).strip()
    if name.lower().endswith(".log"):
        name = name[:-4]
    return name.replace("[", "").replace("]", "") + "_orca"


def parse_orca(path):
    """{"ccsd_ele": energy} from the last FINAL SINGLE POINT ENERGY line, or the reason it can't be used.

    The files are small (~130 KB), so the whole file is read.
    """
    try:
        with open(path, "rb") as fh:
            data = fh.read()
    except OSError:
        return ParseResult(error="file unreadable")
    last = None
    for last in _ENERGY.finditer(data):
        pass
    if last is None:
        return ParseResult(error="no FINAL SINGLE POINT ENERGY line")
    if _NORMAL_END not in data[last.end():]:
        return ParseResult(error="ORCA did not terminate normally")
    return ParseResult(values={"ccsd_ele": float(last.group(1))})
