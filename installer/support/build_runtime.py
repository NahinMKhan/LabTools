"""Builds a portable Python for Lab Tools in runtime/python (no install needed on the lab computers).

    python build_runtime.py [--out runtime\\python]

Uses python.org's "embeddable" zip for the same version as the Python running this script, adds only the packages
the Excel button needs (xlwings, pywin32, openpyxl), and checks that the result works without any other Python.
The folder can be copied anywhere; install_labtools.bat copies it to each computer.
"""
import argparse
import datetime
import hashlib
import os
import shutil
import subprocess
import sys
import tempfile
import urllib.request
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_OUT = os.path.join(HERE, "runtime", "python")
PACKAGES = ["xlwings", "pywin32", "openpyxl"]
# SHA-256 of python.org's embeddable zips, pinned the first time each was downloaded over HTTPS from python.org
# A later download that differs is refused. Add a line when moving to a new Python version.
KNOWN_HASHES = {
    "3.14.7": "d297e5ff019966817ad8502465176139f2d3d840fa4ed84b13bed399a6ab1f15",
}
PRUNE_DIRS = {"__pycache__", "tests", "test"}
PRUNE_PACKAGES = ("pip", "setuptools", "_distutils_hack", "pkg_resources")


def version():
    v = sys.version_info
    return f"{v.major}.{v.minor}.{v.micro}", f"{v.major}{v.minor}"


def download(full, cache_dir):
    name = f"python-{full}-embed-amd64.zip"
    url = f"https://www.python.org/ftp/python/{full}/{name}"
    path = os.path.join(cache_dir, name)
    if not os.path.exists(path):
        print(f"Downloading {url}")
        try:
            urllib.request.urlretrieve(url, path + ".part")
        except Exception as exc:
            raise SystemExit(f"Could not download {url}: {exc}\n"
                             "The embeddable zip must match this Python's version exactly.") from None
        os.replace(path + ".part", path)
    digest = hashlib.sha256(open(path, "rb").read()).hexdigest()
    expected = KNOWN_HASHES.get(full)
    if expected and digest != expected:
        os.remove(path)
        raise SystemExit(f"SHA-256 mismatch for {name}: got {digest}, expected {expected}")
    print(f"{name} SHA-256 {digest}" + (" (matches pinned value)" if expected else " (not pinned yet)"))
    return path


def write_pth(out, short):
    lines = [f"python{short}.zip", ".", r"Lib\site-packages", r"Lib\site-packages\win32",
             r"Lib\site-packages\win32\lib", r"Lib\site-packages\Pythonwin", "import site"]
    with open(os.path.join(out, f"python{short}._pth"), "w", encoding="ascii") as fh:
        fh.write("\n".join(lines) + "\n")


def prune(site):
    for name in os.listdir(site):
        if name.startswith(PRUNE_PACKAGES):
            path = os.path.join(site, name)
            shutil.rmtree(path) if os.path.isdir(path) else os.remove(path)
    for root, dirs, files in os.walk(site, topdown=True):
        for d in [d for d in dirs if d in PRUNE_DIRS]:
            shutil.rmtree(os.path.join(root, d))
            dirs.remove(d)
        for f in files:
            if f.endswith((".pyc", ".pyo")):
                os.remove(os.path.join(root, f))


def folder_mb(path):
    return sum(os.path.getsize(os.path.join(r, f)) for r, _, fs in os.walk(path) for f in fs) / 1e6


def isolated_env():
    env = {k: v for k, v in os.environ.items() if k.upper() not in ("PYTHONHOME", "PYTHONPATH", "PATH")}
    windir = os.environ.get("SystemRoot", r"C:\Windows")
    env["PATH"] = f"{windir}\\System32;{windir}"
    return env


def smoke_test(out):
    code = ("import sys, xlwings, win32com.client, pythoncom, openpyxl; "
            "print(sys.prefix); print(xlwings.__file__); print(openpyxl.__file__); print(pythoncom.__file__)")
    result = subprocess.run([os.path.join(out, "python.exe"), "-c", code], capture_output=True, text=True,
                            env=isolated_env(), cwd=out)
    print(result.stdout.strip())
    if result.returncode != 0:
        raise SystemExit("Smoke test FAILED:\n" + result.stderr)
    root = os.path.normcase(os.path.abspath(out))
    outside = [p for p in result.stdout.splitlines() if p.strip() and not os.path.normcase(os.path.abspath(p)).startswith(root)]
    if outside:
        raise SystemExit(f"Smoke test FAILED: modules loaded from outside the runtime: {outside}")
    print("Smoke test passed: everything loads from the runtime folder.")


def build(out):
    full, short = version()
    if os.path.isdir(out):
        shutil.rmtree(out)
    os.makedirs(out)
    cache = os.path.join(tempfile.gettempdir(), "labtools_runtime_cache")
    os.makedirs(cache, exist_ok=True)

    with zipfile.ZipFile(download(full, cache)) as z:
        z.extractall(out)
    site = os.path.join(out, "Lib", "site-packages")
    os.makedirs(site)

    print("Installing " + ", ".join(PACKAGES))
    subprocess.run([sys.executable, "-m", "pip", "install", "--no-cache-dir", "--disable-pip-version-check",
                    "--quiet", "--target", site, *PACKAGES], check=True)

    dll_dir = os.path.join(site, "pywin32_system32")
    for dll in os.listdir(dll_dir):
        if dll.lower().endswith(".dll"):
            shutil.copy2(os.path.join(dll_dir, dll), out)

    write_pth(out, short)
    prune(site)

    packages = subprocess.run([sys.executable, "-m", "pip", "list", "--path", site, "--format", "freeze",
                               "--disable-pip-version-check"], capture_output=True, text=True).stdout.split()
    with open(os.path.join(out, "runtime_version.txt"), "w", encoding="ascii") as fh:
        fh.write(f"python {full}\n" + "\n".join(sorted(packages)) + f"\nbuilt {datetime.date.today()}\n")

    smoke_test(out)
    print(f"Built {out} ({folder_mb(out):.0f} MB)")


def main(argv=None):
    parser = argparse.ArgumentParser()
    parser.add_argument("--out", default=DEFAULT_OUT)
    build(parser.parse_args(argv).out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
