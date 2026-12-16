"""Builds LabTools.xlam from addin/LabTools.bas, addin/LabToolsEvents.cls (GaussView mode), addin/LabToolsAsk.vba
(the pop-up form) and addin/customUI14.xml, and writes config.json.

    python build_addin.py             -> writes dist/LabTools.xlam and dist/config.json
    python build_addin.py --install   -> also copies both files to Excel's AddIns folder and enables the add-in

Needs Excel with "Trust access to the VBA project object model" turned on
(File > Options > Trust Center > Trust Center Settings > Macro Settings). It can be turned off again afterwards.
"""
import argparse
import json
import os
import shutil
import sys
import tempfile
import zipfile

import win32com.client

HERE = os.path.dirname(os.path.abspath(__file__))
ADDIN_DIR = os.path.join(HERE, "addin")
DIST_DIR = os.path.join(HERE, "dist")
XL_OPENXML_ADDIN = 55
VBEXT_CT_MSFORM = 3
FORM_CONTROLS = (("Forms.Label.1", "lblMessage"), ("Forms.CommandButton.1", "btnFirst"),
                 ("Forms.CommandButton.1", "btnSecond"), ("Forms.CommandButton.1", "btnCancel"))
RIBBON_REL = ('<Relationship Id="labToolsRibbon" '
              'Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" '
              'Target="customUI/customUI14.xml"/>')
TRUST_MESSAGE = """Excel refused access to the VBA project, so the add-in cannot be built.
Turn on: File > Options > Trust Center > Trust Center Settings > Macro Settings >
"Trust access to the VBA project object model", then run this script again."""


def excel():
    app = win32com.client.DispatchEx("Excel.Application")
    app.Visible = False
    app.DisplayAlerts = False
    return app


def build(out_dir):
    os.makedirs(out_dir, exist_ok=True)
    xlam = os.path.join(out_dir, "LabTools.xlam")
    # Excel cannot save to paths containing [ or ], so build in a temp folder and move the result.
    with tempfile.TemporaryDirectory() as tmp:
        tmp_xlam = os.path.join(tmp, "LabTools.xlam")
        app = excel()
        try:
            wb = app.Workbooks.Add()
            try:
                wb.VBProject.VBComponents.Import(os.path.join(ADDIN_DIR, "LabTools.bas"))
            except Exception as exc:
                if "not trusted" in str(exc):
                    raise SystemExit(TRUST_MESSAGE) from None
                raise
            wb.VBProject.VBComponents.Import(os.path.join(ADDIN_DIR, "LabToolsEvents.cls"))
            add_form(wb.VBProject)
            wb.BuiltinDocumentProperties("Title").Value = "Lab Tools"
            wb.BuiltinDocumentProperties("Comments").Value = "Extract Gaussian energies into the active sheet."
            wb.IsAddin = True
            wb.SaveAs(tmp_xlam, XL_OPENXML_ADDIN)
            wb.Close(False)
        finally:
            app.Quit()
        add_ribbon(tmp_xlam)
        shutil.move(tmp_xlam, xlam)

    write_config(out_dir)
    return xlam


def add_form(project):
    """Creates the LabToolsAsk pop-up form: its controls here, its code from addin/LabToolsAsk.vba.
    (A form exported as .frm needs a binary .frx beside it; building it keeps everything in plain text.)"""
    form = project.VBComponents.Add(VBEXT_CT_MSFORM)
    form.Name = "LabToolsAsk"
    form.Properties("StartUpPosition").Value = 1   # centered on Excel
    for prog_id, name in FORM_CONTROLS:
        form.Designer.Controls.Add(prog_id, name)
    code = form.CodeModule
    if code.CountOfLines:
        code.DeleteLines(1, code.CountOfLines)   # e.g. an automatic "Option Explicit"
    with open(os.path.join(ADDIN_DIR, "LabToolsAsk.vba"), encoding="utf-8") as fh:
        code.AddFromString(fh.read())


def add_ribbon(xlam):
    tmp = xlam + ".tmp"
    with zipfile.ZipFile(xlam) as src, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == "_rels/.rels":
                data = data.replace(b"</Relationships>", RIBBON_REL.encode() + b"</Relationships>")
            elif item.filename == "[Content_Types].xml" and b'Extension="xml"' not in data:
                data = data.replace(b"<Default ", b'<Default Extension="xml" ContentType="application/xml"/><Default ', 1)
            dst.writestr(item, data)
        dst.write(os.path.join(ADDIN_DIR, "customUI14.xml"), "customUI/customUI14.xml")
    os.replace(tmp, xlam)


def write_config(out_dir):
    python = sys.executable.replace("pythonw.exe", "python.exe")
    config = {"python_path": python, "script_folder": HERE}
    with open(os.path.join(out_dir, "config.json"), "w", encoding="utf-8") as fh:
        json.dump(config, fh, indent=2)
    return config


def install(out_dir):
    app = excel()
    try:
        target_dir = app.UserLibraryPath
        for name in ("LabTools.xlam", "config.json"):
            try:
                shutil.copy2(os.path.join(out_dir, name), os.path.join(target_dir, name))
            except PermissionError:
                raise SystemExit(f"{name} is in use. Close Excel, then run the install again.") from None
        app.Workbooks.Add()  # AddIns.Add needs an open workbook
        addin = app.AddIns.Add(os.path.join(target_dir, "LabTools.xlam"), False)
        addin.Installed = True
    finally:
        app.Quit()
    return target_dir


def main(argv=None):
    parser = argparse.ArgumentParser()
    parser.add_argument("--out", default=DIST_DIR)
    parser.add_argument("--install", action="store_true")
    args = parser.parse_args(argv)

    xlam = build(args.out)
    print(f"Built {xlam}")
    print(f"Wrote {os.path.join(args.out, 'config.json')}")
    if args.install:
        print(f"Installed to {install(args.out)}  (restart Excel to see the Lab Tools tab)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
