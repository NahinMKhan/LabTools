import os


def build_file_index(root_dir, suffixes=(".log",)):
    """One walk of the folder for several kinds of files. Returns {suffix: (index, duplicates)}.

    index: lowercase file name -> path. duplicates: names found more than once -> every path.
    """
    found = {suffix: ({}, {}) for suffix in suffixes}
    for dirpath, _, filenames in os.walk(root_dir):
        for fname in filenames:
            key = fname.lower()
            suffix = next((s for s in suffixes if key.endswith(s)), None)
            if suffix is None:
                continue
            index, duplicates = found[suffix]
            path = os.path.join(dirpath, fname)
            if key in index:
                duplicates.setdefault(key, [index[key]]).append(path)
            else:
                index[key] = path
    return found


def merge_indexes(first, second):
    """One (index, duplicates) from two, e.g. ORCA outputs under the log folder and under the ORCA folder.
    The same file found by both (one folder inside the other) is counted once."""
    index, duplicates = {}, {}
    for idx, dups in (first, second):
        for key, path in [(k, p) for k, ps in dups.items() for p in ps] + list(idx.items()):
            paths = duplicates.get(key) or ([index[key]] if key in index else [])
            if any(os.path.normcase(os.path.abspath(p)) == os.path.normcase(os.path.abspath(path)) for p in paths):
                continue
            if paths:
                duplicates[key] = paths + [path]
            else:
                index[key] = path
    for key, paths in duplicates.items():
        index[key] = paths[0]
    return index, duplicates


def find_inputs(log_folder, orca_suffix, orca_folder=None):
    """(.log index, ORCA output index) for Extract Data: logs from the log folder; ORCA outputs from the log folder
    and, when given, the ORCA folder chosen for "Make ORCA Inputs" (where their Output folder is)."""
    found = build_file_index(log_folder, (".log", orca_suffix))
    orca = found[orca_suffix]
    if orca_folder and os.path.isdir(orca_folder):
        orca = merge_indexes(orca, build_file_index(orca_folder, (orca_suffix,))[orca_suffix])
    return found[".log"], orca


def with_folder(logs, folder):
    """(index, duplicates) of .log files plus those under folder (e.g. the AP folder with the _1_3.log results)."""
    if not folder or not os.path.isdir(folder):
        return logs
    return merge_indexes(logs, build_file_index(folder)[".log"])


def build_log_index(root_dir):
    return build_file_index(root_dir)[".log"]


def lookup_key(cell_value, suffix=".log"):
    name = str(cell_value).strip().lower()
    return name if name.endswith(suffix) else name + suffix


def find_log_file(cell_value, index, duplicates, suffix=".log"):
    key = lookup_key(cell_value, suffix)
    if key in duplicates:
        return None, "duplicate file name: " + " | ".join(duplicates[key])
    if key in index:
        return index[key], None
    return None, f"no matching {suffix} file"
