import os
import re
from dataclasses import dataclass, field

LABELS = {
    "zpe": "Zero-point correction",
    "h0k": "Sum of electronic and zero-point Energies",
    "h298k": "Sum of electronic and thermal Enthalpies",
    "g298k": "Sum of electronic and thermal Free Energies",
}
VALUE_FIELDS = ("ele", "zpe", "h0k", "h298k", "g298k")
S2_FIELDS = ("s2_before", "s2_after")
ALL_FIELDS = VALUE_FIELDS + S2_FIELDS

FIRST_CHUNK = 128 * 1024
CHUNK_SIZE = 1 << 20
HEADER_BYTES = 64 * 1024

# --- bottom-up reader (line by line from the end of the file) ---
_NUMBER = r"\s*=\s*([-+]?\d*\.\d+)"
_PATTERNS = {key: re.compile(re.escape(label) + _NUMBER) for key, label in LABELS.items()}
_SCF = re.compile(r"SCF Done.*?=\s*([-+]?\d*\.\d+)")
_S2 = re.compile(r"S\*\*2 before annihilation\s+([-+]?\d*\.\d+),\s*after\s+([-+]?\d*\.\d+)")
_MARKERS = ("SCF Done", "Zero-point correction", "Sum of electronic")

# --- top-down reader (whole file, forward, written separately on purpose) ---
_TOP_DOWN = {
    "ele": re.compile(rb"SCF Done:\s+E\([^)\r\n]*\)\s*=\s*(-?\d+\.\d+)"),
    "zpe": re.compile(rb"Zero-point correction=\s*(-?\d+\.\d+)"),
    "h0k": re.compile(rb"Sum of electronic and zero-point Energies=\s*(-?\d+\.\d+)"),
    "h298k": re.compile(rb"Sum of electronic and thermal Enthalpies=\s*(-?\d+\.\d+)"),
    "g298k": re.compile(rb"Sum of electronic and thermal Free Energies=\s*(-?\d+\.\d+)"),
}
_TOP_DOWN_S2 = re.compile(rb"S\*\*2 before annihilation\s+(-?\d+\.\d+),\s*after\s+(-?\d+\.\d+)")


@dataclass
class ParseResult:
    values: dict = field(default_factory=dict)
    error: str | None = None


@dataclass
class BottomUp:
    values: dict = field(default_factory=dict)
    terminated_normally: bool = False
    no_freq_shortcut: bool = False


def _scan_line(line, values):
    if "S**2 before annihilation" in line:
        if "s2_before" not in values:
            match = _S2.search(line)
            if match:
                values["s2_before"] = float(match.group(1))
                values["s2_after"] = float(match.group(2))
        return
    if "=" not in line or not any(marker in line for marker in _MARKERS):
        return
    if "SCF Done" in line:
        if "ele" not in values:
            match = _SCF.search(line)
            if match:
                values["ele"] = float(match.group(1))
        return
    for key, pattern in _PATTERNS.items():
        if key in values:
            continue
        match = pattern.search(line)
        if match:
            values[key] = float(match.group(1))
            return


def _header_asks_for_no_freq(f):
    """True when the job setup ("route") lines at the top of the log never mention a frequency calculation."""
    f.seek(0)
    routes, current = [], None
    for line in f.read(HEADER_BYTES).decode("utf-8", "ignore").splitlines():
        if current is None:
            if line.startswith(" #"):
                current = [line]
        elif line.startswith(" ---"):
            routes.append(" ".join(current))
            current = None
        else:
            current.append(line)
    if current:
        routes.append(" ".join(current))
    return bool(routes) and not any("freq" in route.lower() for route in routes)


def parse_bottom_up(path):
    """Reads the log from the end and stops once every value is found (first hit = last occurrence).

    Also records whether the last non-blank line is Gaussian's "Normal termination" line. If the top of the log
    shows that no frequency calculation was requested and the end has no thermochemistry, reading stops early.
    Raises OSError if the file can't be read.
    """
    result = BottomUp()
    values = result.values
    last_line = None
    with open(path, "rb") as f:
        no_freq_requested = _header_asks_for_no_freq(f)
        pos = f.seek(0, os.SEEK_END)
        carry = b""
        size = min(FIRST_CHUNK, CHUNK_SIZE)
        while pos > 0 and len(values) < len(ALL_FIELDS):
            start = max(0, pos - size)
            f.seek(start)
            lines = (f.read(pos - start) + carry).split(b"\n")
            pos = start
            size = min(size * 2, CHUNK_SIZE)
            if pos > 0:
                carry, lines = lines[0], lines[1:]
            else:
                carry = b""
            for raw in reversed(lines):
                line = raw.decode("utf-8", "ignore")
                if last_line is None and line.strip():
                    last_line = line.strip()
                _scan_line(line, values)
                if len(values) == len(ALL_FIELDS):
                    break
            if no_freq_requested and any(key not in values for key in LABELS):
                result.no_freq_shortcut = True
                break
    result.terminated_normally = bool(last_line) and last_line.startswith("Normal termination")
    return result


def parse_top_down(path):
    """Reads the whole log from the top and keeps the last occurrence of each value. Raises OSError."""
    with open(path, "rb") as f:
        data = f.read()
    values = {}
    for key, pattern in _TOP_DOWN.items():
        last = None
        for last in pattern.finditer(data):
            pass
        if last:
            values[key] = float(last.group(1))
    last = None
    for last in _TOP_DOWN_S2.finditer(data):
        pass
    if last:
        values["s2_before"] = float(last.group(1))
        values["s2_after"] = float(last.group(2))
    return values


def parse_single_point(path):
    """Energy and <S**2> of a single-point job (no frequencies), e.g. the triplet for approximate spin projection:
    values ele, s2_before, s2_after (last occurrences), or the reason it can't be used. These logs are small (~70 KB),
    so the whole file is read once."""
    try:
        top = parse_top_down(path)
        with open(path, "rb") as f:
            f.seek(max(0, os.path.getsize(path) - 4096))
            tail = f.read().decode("utf-8", "ignore").strip().splitlines()
    except OSError:
        return ParseResult(error="file unreadable")
    values = {k: top[k] for k in ("ele", "s2_before", "s2_after") if k in top}
    if "ele" not in values:
        return ParseResult(error="no SCF Done line")
    if "s2_before" not in values:
        return ParseResult(values=values, error="no S**2 values (a restricted job?)")
    if not tail or not tail[-1].strip().startswith("Normal termination"):
        return ParseResult(values=values, error="did not terminate normally")
    return ParseResult(values=values)


def _disagreement(bottom, top):
    diffs = [f"{key} {bottom.get(key, 'missing')} vs {top.get(key, 'missing')}"
             for key in ALL_FIELDS if bottom.get(key) != top.get(key)]
    return "top-down and bottom-up disagree: " + "; ".join(diffs) if diffs else None


def parse_log(path):
    """Values from one log, or the reason the row must stay blank.

    Order: cheap bottom-up read of the tail -> frequency data present -> job ended with Normal termination ->
    full top-down read -> both reads must give identical values.
    """
    try:
        bottom = parse_bottom_up(path)
    except OSError:
        return ParseResult(error="file unreadable")
    values = bottom.values

    if bottom.no_freq_shortcut:
        return ParseResult(error="no frequency calculation")
    if "ele" not in values:
        return ParseResult(error="no SCF Done line")
    if any(key not in values for key in LABELS):
        return ParseResult(values=values, error="no frequency calculation")
    if not bottom.terminated_normally:
        return ParseResult(values=values, error="did not terminate normally")

    try:
        top = parse_top_down(path)
    except OSError:
        return ParseResult(error="file unreadable")
    disagreement = _disagreement(values, top)
    if disagreement:
        return ParseResult(values=values, error=disagreement)
    return ParseResult(values=values)
