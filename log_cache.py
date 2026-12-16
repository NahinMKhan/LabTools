"""Remembers parse results per log file so unchanged logs are not read again.

A result is reused only when the log's path, size and last-modified time are all unchanged, so a replaced or
re-run log is always read again. The cache is discarded whenever gaussian_parser.py or orca_parser.py changes.
It holds both Gaussian logs and ORCA outputs (keyed by path, so they never mix).
"""
import datetime
import hashlib
import json
import os
import threading

from gaussian_parser import ParseResult

MAX_ENTRIES = 50_000
_PARSER_FILES = [os.path.join(os.path.dirname(os.path.abspath(__file__)), name)
                 for name in ("gaussian_parser.py", "orca_parser.py")]
_NOT_CACHED = ("file unreadable",)


def default_cache_path():
    base = os.environ.get("LOCALAPPDATA")
    return os.path.join(base, "LabTools", "parse_cache.json") if base else None


def parser_fingerprint():
    digest = hashlib.sha256()
    for path in _PARSER_FILES:
        with open(path, "rb") as fh:
            digest.update(fh.read())
    return digest.hexdigest()


class LogCache:
    def __init__(self, path):
        self.path = path
        self.fingerprint = parser_fingerprint()
        self.entries = {}
        self.reused = 0
        self.parsed = 0
        self.problem = None
        self._lock = threading.Lock()
        self._today = datetime.date.today().isoformat()
        self._load()

    def _load(self):
        try:
            with open(self.path, "r", encoding="utf-8") as fh:
                data = json.load(fh)
        except FileNotFoundError:
            return
        except (OSError, ValueError) as exc:
            self.problem = f"old cache could not be read ({exc.__class__.__name__}), starting fresh"
            return
        if isinstance(data, dict) and data.get("parser") == self.fingerprint and isinstance(data.get("logs"), dict):
            self.entries = data["logs"]

    @staticmethod
    def key(path):
        return os.path.normcase(os.path.abspath(path))

    def get_or_parse(self, path, parse):
        """Returns the cached result if the file is unchanged, otherwise parse(path) (and remembers it)."""
        try:
            st = os.stat(path)
        except OSError:
            return parse(path)
        key = self.key(path)
        with self._lock:
            entry = self.entries.get(key)
        if entry and entry.get("size") == st.st_size and entry.get("mtime_ns") == st.st_mtime_ns:
            with self._lock:
                entry["used"] = self._today
                self.reused += 1
            return ParseResult(values=dict(entry.get("values") or {}), error=entry.get("error"))

        result = parse(path)
        with self._lock:
            self.parsed += 1
            if result.error not in _NOT_CACHED:
                self.entries[key] = {"size": st.st_size, "mtime_ns": st.st_mtime_ns, "values": result.values,
                                     "error": result.error, "used": self._today}
        return result

    def save(self):
        entries = self.entries
        if len(entries) > MAX_ENTRIES:
            keep = sorted(entries.items(), key=lambda kv: kv[1].get("used", ""), reverse=True)[:MAX_ENTRIES]
            entries = dict(keep)
        try:
            os.makedirs(os.path.dirname(self.path), exist_ok=True)
            tmp = f"{self.path}.{os.getpid()}.tmp"
            with open(tmp, "w", encoding="utf-8") as fh:
                json.dump({"parser": self.fingerprint, "logs": entries}, fh)
            os.replace(tmp, self.path)
        except OSError as exc:
            self.problem = f"cache could not be saved ({exc.__class__.__name__})"

    def summary(self):
        text = f"Log files: {self.parsed} read, {self.reused} reused from cache (unchanged)"
        return text + (f"; note: {self.problem}" if self.problem else "")


def finish_cache(store, note, report):
    """Saves the cache and puts its one-line summary into the workbook report."""
    if store:
        store.save()
        report.cache_line = store.summary()
    else:
        report.cache_line = note


def open_cache(path, disabled):
    """Returns (LogCache or None, note for the report)."""
    if disabled:
        return None, "Log files: cache off (--no-cache)"
    path = path or default_cache_path()
    if not path:
        return None, "Log files: cache off (no LOCALAPPDATA folder)"
    return LogCache(path), None
