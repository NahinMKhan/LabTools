r"""Writes the Supporting Information of one sheet as a Word file (button "Make SI Tables"), in the lab's format
(the SI template): two columns, Times New Roman, "S<page>" at the top right, and for each structure

    1. MOL-H+                                       bold, 10 pt; charges and radical dots raised, CH3 lowered
    N1      1.951089    -0.354606    -0.005142       the optimized geometry, 10 pt
    ...
                                                     (blank)
    Zero-point correction= 0.146470                  the log's 8 thermochemistry lines, 8 pt
    ...
                                                     (two blank lines)

Which structures, and in which order, is si_tables.py's job: every si row, in the sheet's row order; here they are
numbered 1..N. The title is the row's description in column B as typed, else its file name. Rows whose log
can't be used (red name, no log, didn't finish, ...) are left out and listed in the report.

    python make_si_tables.py --workbook X.xlsx --sheet NAME --logs <folder> [--out FILE.docx | --into FILE.docx]
                             [--report FILE]

A new Word file goes next to the workbook as <sheet>_SI.docx (_SI_2.docx, ... if it exists: never replaced). With
--into the structures are added at the end of an existing .docx instead, numbered from 1 (insert_docx): as a two-column
part of their own when the document's last part isn't two columns already. The file is rewritten through a temporary
copy that replaces it only when complete, so a failure leaves it as it was.
Exit codes: 0 ok, 1 sheet has no File Name column, 2 log folder missing, 3 workbook or sheet not found, 4 error,
6 the Word file to add to is open (in Word) or missing.
"""
import argparse
import os
import random
import re
import sys
import traceback
import zipfile
from dataclasses import dataclass, field
from datetime import datetime
from xml.sax.saxutils import escape

# The portable runtime doesn't put this script's folder on sys.path, and the shared folder may not be writable.
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.dont_write_bytecode = True

from fill import count_lines, is_empty  # noqa: E402
from log_cache import open_cache  # noqa: E402
from log_index import build_file_index  # noqa: E402
from make_orca_inputs import open_book, rows_from_excel, rows_from_file  # noqa: E402
from sheet_layout import HEADER_ROWS_TO_SCAN  # noqa: E402
from si_tables import collect, select  # noqa: E402

if hasattr(sys.stdout, "reconfigure"):   # stdout is None under pythonw.exe (the button)
    sys.stdout.reconfigure(encoding="utf-8")

TITLE_COLUMN = 2          # column B: the structure's description, used as its SI title as typed


# ---- titles -------------------------------------------------------------------------------------------------------

_H_AT = re.compile(r"(?<=H)[CNO]\d+")              # HN7, HC2, HO8: the hydrogen on that atom (inside [ ] only)
_OS = re.compile(r"(?<![\d,])1,OS")                   # open-shell singlet, at the start or after "TS_"
_OS_SPACE = re.compile(r"(?<![\d,])1,OS ")
_SYNC = re.compile(r"a?sync", re.IGNORECASE)          # (a)synchronous: raised and italic wherever it is
_END_CHARGE = re.compile(r"[•+\-−]+$")                # +, -, radical, radical+, radical- at the end of the title
SYMBOL_CHARS = {"•": "F0B7", "-": "F02D", "−": "F02D"}  # written with the Symbol font, as in the lab's template


def title_runs(text):
    """[(text, None | "superscript" | "subscript", None | "italic" | "symbol")] for a title.
    Raised: the charge at the end (+, -, a radical dot, dot+, dot-), "1,OS" at the start (open-shell singlet; joined
    to what follows), "async"/"sync" anywhere (also italic), any radical dot, and a "+" outside [ ] that isn't
    written between spaces ("···+CH2NH2", "]+_2"). A "+" inside [ ] or between spaces is a plus sign.
    Lowered: the digits of a group count, after an H that follows C, N or O (CH3, NH2) and after NO/CO (NO2), and,
    inside [ ], the position after an H ("HN7": the hydrogen on N7; reviewer corrections). Other positions (N2-, O6,
    N1-C6, MOL) stay as they are.
    Symbol font (the SI template): the radical dot and the minus signs, i.e. the
    charge "-" at the end and a "-" inside [ ] with a space next to it ("[MOL - HN7 + HN1]"); a hyphen inside a name
    (N2-NHCH3, 1-O-9MG) stays a hyphen."""
    text = _OS_SPACE.sub("1,OS", text.strip())
    lowered, italic = set(), set()
    for m in _H_AT.finditer(text):
        if text[:m.start()].count("[") > text[:m.start()].count("]"):
            lowered.update(range(m.start(), m.end()))
    raised = {i for m in _OS.finditer(text) for i in range(m.start(), m.end())}
    for m in _SYNC.finditer(text):
        raised.update(range(m.start(), m.end()))
        italic.update(range(m.start(), m.end()))
    end = _END_CHARGE.search(text)
    charge_at_end = set(range(end.start(), end.end())) if end else set()
    raised |= charge_at_end
    pieces, depth = [], 0
    for i, ch in enumerate(text):
        before, after = text[i - 1:i], text[i + 1:i + 2]
        depth += (ch == "[") - (ch == "]")
        if i in raised or ch == "•" or (ch == "+" and depth == 0 and not (before == " " and after == " ")):
            vert = "superscript"
        elif i in lowered:
            vert = "subscript"
        elif ch.isdigit():
            j = i
            while j > 0 and text[j - 1].isdigit():
                j -= 1
            group = text[max(0, j - 2):j]
            counts = len(group) == 2 and ((group[1] == "H" and group[0] in "CNO") or (group == "NO" or group == "CO"))
            vert = "subscript" if counts else None
        else:
            vert = None
        minus = ch in "-−" and (i in charge_at_end or (depth > 0 and " " in (before, after)))
        kind = "symbol" if ch == "•" or minus else "italic" if i in italic else None
        pieces.append((ch, vert, kind))
    runs = []
    for ch, vert, kind in pieces:
        if runs and runs[-1][1:] == (vert, kind) and kind != "symbol":
            runs[-1] = (runs[-1][0] + ch, vert, kind)
        else:
            runs.append((ch, vert, kind))
    return runs


def atom_line(label, x, y, z):
    """'N1      1.951089    -0.354606    -0.005142', spaced like the lab's SI."""
    return f"{label:<4}{x:>12}{y:>13}{z:>13}"


# ---- the Word file ------------------------------------------------------------------------------------------------

W_NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')
FONT = '<w:rFonts w:ascii="Times New Roman" w:eastAsia="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'
SPACING = '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>'


HIGHLIGHT = "yellow"      # entries whose log has a problem but whose numbers are kept: the team checks them


def _props(size, bold=False, vert=None, italic=False, highlight=False):
    """Run properties, in the order Word's schema wants them."""
    props = FONT + ("<w:b/><w:bCs/>" if bold else "") + ("<w:i/><w:iCs/>" if italic else "")
    props += f'<w:color w:val="000000"/><w:sz w:val="{size}"/><w:szCs w:val="{size}"/>'
    props += f'<w:highlight w:val="{HIGHLIGHT}"/>' if highlight else ""
    return props + (f'<w:vertAlign w:val="{vert}"/>' if vert else "")


def _run(text, size, bold=False, vert=None, kind=None, highlight=False):
    """One run; kind "symbol": each character as a Symbol-font character (radical dot, minus), "italic": italic."""
    props = _props(size, bold, vert, kind == "italic", highlight)
    if kind == "symbol":
        return "".join(f'<w:r><w:rPr>{props}</w:rPr><w:sym w:font="Symbol" w:char="{SYMBOL_CHARS[ch]}"/></w:r>'
                       for ch in text)
    return f'<w:r><w:rPr>{props}</w:rPr><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def _paragraph(runs="", size=None, bold=False, keep_next=False, highlight=False):
    mark = FONT + ("<w:b/><w:bCs/>" if bold else "") + (f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/>' if size else "")
    mark += f'<w:highlight w:val="{HIGHLIGHT}"/>' if highlight else ""
    keep = "<w:keepNext/>" if keep_next else ""
    return f"<w:p><w:pPr>{keep}{SPACING}<w:rPr>{mark}</w:rPr></w:pPr>{runs}</w:p>"


def structure_paragraphs(number, structure, bookmark=None):
    """The paragraphs of one structure. Its title is kept with the next line (Word's "keep with next"), so a title
    never sits alone at the bottom of a column or page. An entry with a warning (its log has a problem, its numbers
    are kept) is highlighted; bookmark: (id, name) of a hidden bookmark on its title, to find its page afterwards."""
    hl = bool(structure.warning)
    title = _run(f"{number}. ", 20, bold=True, highlight=hl)
    title += "".join(_run(t, 20, True, v, k, hl) for t, v, k in title_runs(structure.title))
    if bookmark:
        title = (f'<w:bookmarkStart w:id="{bookmark[0]}" w:name="{bookmark[1]}"/>' + title +
                 f'<w:bookmarkEnd w:id="{bookmark[0]}"/>')
    out = [_paragraph(title, 20, bold=True, keep_next=True, highlight=hl)]
    out += [_paragraph(_run(atom_line(f"{sym}{i}", x, y, z), 20, highlight=hl), 20, highlight=hl)
            for i, (sym, x, y, z) in enumerate(structure.atoms(), 1)]
    out.append(_paragraph(size=20))
    out += [_paragraph(_run(f"{label}= {value}", 16, highlight=hl), highlight=hl) for label, value in structure.thermo]
    out += [_paragraph(), _paragraph()]
    return out


def bookmarks_for(structures, tag=None):
    """{index in structures: (bookmark id, hidden bookmark name)} for the entries with a warning. tag (1000-200000):
    different for every run, so ids and names never clash with an earlier run's in a file added to more than once."""
    tag = tag or random.randint(1000, 200000)
    return {k: (tag * 10000 + k, f"_LabToolsSI_{tag}_{k + 1}") for k, s in enumerate(structures) if s.warning}


def body_xml(structures, bookmarks):
    return "".join(p for k, s in enumerate(structures) for p in structure_paragraphs(k + 1, s, bookmarks.get(k)))


DOCUMENT = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document {ns}><w:body>{body}'
            '<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:type w:val="continuous"/>'
            '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
            'w:header="720" w:footer="288" w:gutter="0"/><w:cols w:num="2" w:space="720"/></w:sectPr>'
            '</w:body></w:document>')
_CALIBRI = ('<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="24"/><w:szCs w:val="24"/>'
            '</w:rPr>')                                     # the page number, as the SI template's Header style: Calibri 12
HEADER = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:hdr {ns}><w:p><w:pPr><w:jc w:val="right"/>'
          f'</w:pPr><w:r>{_CALIBRI}<w:t>S</w:t></w:r><w:r>{_CALIBRI}<w:fldChar w:fldCharType="begin"/></w:r><w:r>'
          f'{_CALIBRI}<w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r>{_CALIBRI}<w:fldChar '
          f'w:fldCharType="separate"/></w:r><w:r>{_CALIBRI}<w:t>1</w:t></w:r><w:r>{_CALIBRI}<w:fldChar '
          'w:fldCharType="end"/></w:r></w:p></w:hdr>')
STYLES = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:styles {ns}><w:docDefaults><w:rPrDefault>'
          '<w:rPr>' + FONT + '<w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>'
          '<w:pPrDefault><w:pPr>' + SPACING + '</w:pPr></w:pPrDefault></w:docDefaults>'
          '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
          '</w:styles>')
CONTENT_TYPES = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                 '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                 '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                 '<Default Extension="xml" ContentType="application/xml"/>'
                 '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.'
                 'wordprocessingml.document.main+xml"/>'
                 '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.'
                 'wordprocessingml.styles+xml"/>'
                 '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.'
                 'wordprocessingml.header+xml"/></Types>')
PACKAGE_RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
                'officeDocument" Target="word/document.xml"/></Relationships>')
DOCUMENT_RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                 '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                 '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
                 'styles" Target="styles.xml"/>'
                 '<Relationship Id="rIdHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
                 'header" Target="header1.xml"/></Relationships>')


def write_docx(path, structures, bookmarks=None):
    """Writes the SI of structures (in order, numbered from 1) to a new .docx; never replaces a file."""
    body = body_xml(structures, bookmarks or {})
    with open(path, "xb") as fh, zipfile.ZipFile(fh, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CONTENT_TYPES)
        z.writestr("_rels/.rels", PACKAGE_RELS)
        z.writestr("word/_rels/document.xml.rels", DOCUMENT_RELS)
        z.writestr("word/document.xml", DOCUMENT.format(ns=W_NS, body=body))
        z.writestr("word/styles.xml", STYLES.format(ns=W_NS))
        z.writestr("word/header1.xml", HEADER.format(ns=W_NS))


_W_MAIN = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
_LAST_SECTION = re.compile(r"(<w:sectPr\b(?:(?!<w:sectPr\b).)*?</w:sectPr>)\s*</w:body>", re.S)
# Elements that must come after w:type / w:cols inside w:sectPr (Word's schema order).
_AFTER_TYPE = ("pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols", "formProt", "vAlign",
               "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange")
_AFTER_COLS = _AFTER_TYPE[_AFTER_TYPE.index("cols") + 1:]


def _put(sect, element, followers):
    """sect with element inserted before the first of followers it has (else at the end)."""
    m = re.search(r"<w:(?:%s)\b" % "|".join(followers), sect)
    pos = m.start() if m else sect.rindex("</w:sectPr>")
    return sect[:pos] + element + sect[pos:]


def add_at_end(document_xml, body):
    """document.xml with body (paragraphs) added at the end of the document. When the last section isn't two columns,
    that section is closed first (its layout kept) and the added part becomes a continuous two-column section."""
    m = _LAST_SECTION.search(document_xml)
    if m is None:
        return document_xml.replace("</w:body>", body + "</w:body>")
    sect = m.group(1)
    if re.search(r'<w:cols\b[^>]*w:num="2"', sect):
        return document_xml[:m.start()] + body + document_xml[m.start():]
    close_old = f"<w:p><w:pPr>{sect}</w:pPr></w:p>"
    new = re.sub(r"<w:cols\b[^>]*/>|<w:cols\b.*?</w:cols>", "", sect, flags=re.S)
    new = re.sub(r"<w:type\b[^>]*/>", "", new)
    new = _put(new, '<w:type w:val="continuous"/>', _AFTER_TYPE)
    new = _put(new, '<w:cols w:num="2" w:space="720"/>', _AFTER_COLS)
    return document_xml[:m.start()] + close_old + body + new + document_xml[m.end() - len("</w:body>"):]


class WordFileBusy(Exception):
    """The Word file to add to can't be changed (open in Word, missing, or not a .docx)."""


def insert_docx(path, structures, bookmarks=None):
    """Adds the SI of structures (numbered from 1) at the end of the existing .docx at path. The new file is written
    next to it and replaces it only when complete."""
    problem = check_word_file(path)      # Word keeps the documents it has open locked against writing
    if problem:
        raise WordFileBusy(problem)
    body = body_xml(structures, bookmarks or {})
    tmp = path + ".si_tmp"
    try:
        with zipfile.ZipFile(path) as zin:
            xml = zin.read("word/document.xml").decode("utf-8")
            if _W_MAIN not in xml[:4000]:
                raise WordFileBusy(f"{os.path.basename(path)} is not a Word document this tool can add to")
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    data = add_at_end(xml, body).encode("utf-8") if item.filename == "word/document.xml" \
                        else zin.read(item)
                    zout.writestr(item, data)
        os.replace(tmp, path)
    except zipfile.BadZipFile:
        raise WordFileBusy(f"{os.path.basename(path)} is not a .docx file") from None
    except PermissionError:
        raise WordFileBusy(f"{os.path.basename(path)} is open (in Word?). Close it there and try again.") from None
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


def free_path(path):
    """path, or path with _2, _3, ... before the extension when it exists."""
    stem, ext = os.path.splitext(path)
    n = 1
    while os.path.exists(path):
        n += 1
        path = f"{stem}_{n}{ext}"
    return path


# ---- the run ------------------------------------------------------------------------------------------------------

@dataclass
class SiReport:
    sheet: str = ""
    out: str = ""
    written: list = field(default_factory=list)       # (number in the SI, row, name)
    left_out: list = field(default_factory=list)      # (row, name, why)
    no_title: list = field(default_factory=list)      # (row, name): column B empty, the file name is the title
    flagged: list = field(default_factory=list)       # (SI number, row, name, why, page or None): highlighted
    pages_note: str = ""                              # why the pages of the flagged entries couldn't be counted
    added_to: bool = False                            # True: out is an existing file the structures were added to
    first_title: str = ""

    def popup_lines(self):
        lines = [f"Sheet: {self.sheet}", "", f"SI tables (the si rows in the sheet's order, numbered "
                                             f"1-{len(self.written)})"]
        lines += count_lines([
            (len(self.written), "structures written"),
            (len(self.flagged), "of them HIGHLIGHTED in Word - their log has a problem but its numbers were kept; "
                                "check them (pages in the report)"),
            (len(self.left_out), "left out - red name or no numbers in the log (see the report)"),
            (len(self.no_title), "without a description in column B (the file name is the title)"),
        ])
        if self.flagged:
            pages = sorted({p for *_, p in self.flagged if p})
            if pages:
                lines.append("Highlighted entries on page" + ("s " if len(pages) > 1 else " ") +
                             ", ".join(map(str, pages)) + " of the Word file")
            elif self.pages_note:
                lines.append(f"Pages of the highlighted entries: {self.pages_note}")
        if self.out and self.added_to:
            first = f' (they start at "1. {self.first_title}")' if self.first_title else ""
            lines += ["", f"Added at the end of the Word file{first}; to take them out again, delete from there to "
                          "the end.", f"Word file: {self.out}"]
        elif self.out:
            lines += ["", f"Word file: {self.out}"]
        return lines

    def to_text(self, workbook, log_folder):
        out = [*self.popup_lines(), "", "--- Details ---", "Make SI Tables report",
               f"Date: {datetime.now():%Y-%m-%d %H:%M}", f"Workbook: {workbook}", f"Log folder: {log_folder}", ""]
        sections = (
            ("HIGHLIGHTED in the Word file, check these (the log has a problem, its numbers were kept):",
             [f"  {k}. row {r}: {n}  ({why})  -  " + (f"page {p}" if p else "page not counted")
              for k, r, n, why, p in self.flagged]),
            ("Left out of the SI:", [f"  row {r}: {n}  ({why})" for r, n, why in self.left_out]),
            ("No description in column B, the file name is the title:", [f"  row {r}: {n}" for r, n in self.no_title]),
            ("Written (SI number: row, file name):", [f"  {k}. row {r}: {n}" for k, r, n in self.written]),
        )
        for title, body in sections:
            if body:
                out += [title, *body, ""]
        return "\n".join(out)


def titles_from_excel(book, sheet_name, rows):
    sheet = book.sheets[sheet_name]
    if not rows:
        return {}
    values = sheet.range((min(rows), TITLE_COLUMN), (max(rows), TITLE_COLUMN)).value
    values = values if isinstance(values, list) else [values]
    return {min(rows) + i: v for i, v in enumerate(values)}


WD_ADJUSTED_PAGE = 1      # Range.Information(wdActiveEndAdjustedPageNumber): the page number as printed


def word_pages(path, names):
    """({bookmark name: page number}, None) as Word lays the file out, or ({}, why not). Word runs hidden in its own
    instance (the user's open Word isn't touched) and opens the file read-only; only the pages of the given hidden
    bookmarks (the highlighted entries' titles) are looked up. Page numbers need Word: the .docx itself has none."""
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        return {}, "not counted (pywin32 is missing)"
    pythoncom.CoInitialize()
    word = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(os.path.abspath(path), ReadOnly=True, AddToRecentFiles=False, Visible=False)
        try:
            doc.Bookmarks.ShowHidden = True
            doc.Repaginate()
            return {n: doc.Bookmarks(n).Range.Information(WD_ADJUSTED_PAGE) for n in names
                    if doc.Bookmarks.Exists(n)}, ""
        finally:
            doc.Close(False)
    except Exception as exc:                          # no Word on this computer, Word busy, ...
        return {}, f"not counted (Word: {str(exc)[:120]})"
    finally:
        if word is not None:
            try:
                word.Quit(False)
            except Exception:
                pass


def check_word_file(path):
    """None when the existing Word file can be added to, else why not."""
    if not os.path.isfile(path):
        return f"Word file not found: {path}"
    try:
        with open(path, "r+b"):
            return None
    except OSError:
        return f"{os.path.basename(path)} is open (in Word?). Close it there and try again."


def run(args, store=None):
    if not os.path.isdir(args.logs):
        return 2, f"Log folder not found: {args.logs}"
    if args.into:
        problem = check_word_file(args.into)          # before the slow part, so the answer comes at once
        if problem:
            return 6, f"Sheet: {args.sheet}\nNothing was added. {problem}"
    progress = None
    book = open_book(args.workbook)
    if book is not None:
        if args.sheet not in [ws.Name for ws in book.api.Worksheets]:
            return 3, f"Sheet '{args.sheet}' not found in {book.name}"
        from run_from_excel import excel_progress
        progress = excel_progress(book.app)
        progress("reading the sheet (file names and si marks)", 0.0)
        rows = rows_from_excel(book, args.sheet)
    else:
        import openpyxl
        if not os.path.isfile(args.workbook):
            return 3, f"Workbook not found: {args.workbook}"
        wb = openpyxl.load_workbook(args.workbook, data_only=True)
        if args.sheet not in wb.sheetnames:
            return 3, f"Sheet '{args.sheet}' not found in {os.path.basename(args.workbook)}"
        ws = wb[args.sheet]
        rows = rows_from_file(ws)
    if rows is None:
        return 1, f"Sheet: {args.sheet}\nCould not find a 'File Name' column in the first {HEADER_ROWS_TO_SCAN} rows."
    names, notes, red = rows
    report = SiReport(sheet=args.sheet)
    selection = select(names, notes, red)
    rows_needed = [s.row for s in selection.structures]
    titles = (titles_from_excel(book, args.sheet, rows_needed) if book is not None
              else {r: ws.cell(r, TITLE_COLUMN).value for r in rows_needed})
    if progress:
        progress("finding .log files", 0.05)
    collect(selection, build_file_index(args.logs)[".log"], store=store, progress=progress, start=0.1, end=0.9)
    usable = []
    for s in selection.structures:
        if not s.usable:
            report.left_out.append((s.row, s.name, "file name in red" if s.red else s.error))
            continue
        title = titles.get(s.row)
        if is_empty(title) or not str(title).strip():
            report.no_title.append((s.row, s.name))
            title = s.name
        s.title = str(title).strip()
        usable.append(s)
    report.written = [(k, s.row, s.name) for k, s in enumerate(usable, 1)]
    if usable:
        if progress:
            progress("writing the Word file", 0.93)
        bookmarks = bookmarks_for(usable)
        if args.into:
            try:
                insert_docx(args.into, usable, bookmarks)
            except WordFileBusy as exc:
                return 6, f"Sheet: {args.sheet}\nNothing was added. {exc}"
            report.out, report.added_to, report.first_title = args.into, True, usable[0].title
        else:
            default = os.path.join(os.path.dirname(os.path.abspath(args.workbook)), f"{file_part(args.sheet)}_SI.docx")
            report.out = free_path(args.out or default)
            write_docx(report.out, usable, bookmarks)
        pages = {}
        if bookmarks and args.page_numbers:
            if progress:
                progress("counting pages in Word (for the highlighted entries)", 0.96)
            pages, report.pages_note = word_pages(report.out, [name for _, name in bookmarks.values()])
        elif bookmarks:
            report.pages_note = "not counted (--no-page-numbers)"
        report.flagged = [(k + 1, usable[k].row, usable[k].name, usable[k].warning, (pages or {}).get(name))
                          for k, (_, name) in sorted(bookmarks.items())]
    if progress:
        progress("done", 1.0)
    return 0, report


def file_part(sheet):
    """The sheet name with the characters Windows file names can't hold replaced (as the add-in does)."""
    return "".join("_" if ch in '"<>|' else ch for ch in sheet)


def default_report_path(workbook, sheet):
    return os.path.join(os.path.dirname(os.path.abspath(workbook)), f"{file_part(sheet)}_si_report.txt")


def parse_args(argv):
    parser = argparse.ArgumentParser(description="Write the Supporting Information of one sheet as a Word file.")
    parser.add_argument("--workbook", required=True)
    parser.add_argument("--sheet", required=True)
    parser.add_argument("--logs", required=True, help="folder that contains the structures' .log files")
    parser.add_argument("--out", default=None, help="Word file (default: <sheet>_SI.docx next to the workbook)")
    parser.add_argument("--into", default=None, help="an existing .docx: add the structures at its end instead")
    parser.add_argument("--no-page-numbers", dest="page_numbers", action="store_false",
                        help="don't open Word to find the pages of the highlighted entries")
    parser.add_argument("--report", default=None, help="report file (default: <sheet>_si_report.txt)")
    parser.add_argument("--cache", default=None, help="parse cache file (default: the one Extract Data uses)")
    parser.add_argument("--no-cache", action="store_true", help="read every log again, ignore the cache")
    return parser.parse_args(argv)


def main(argv=None):
    args = parse_args(argv)
    report_path = args.report or default_report_path(args.workbook, args.sheet)
    try:
        store, _ = open_cache(args.cache, args.no_cache)
        code, result = run(args, store)
        if store:
            store.save()
        text = result if isinstance(result, str) else result.to_text(args.workbook, args.logs)
    except Exception:
        code, text = 4, "Make SI Tables failed:\n---\n" + traceback.format_exc()
    with open(report_path, "w", encoding="utf-8") as fh:
        fh.write(text + "\n")
    # Only the short summary: the add-in's output pipe is never read (see make_orca_inputs.py).
    print(text.split("\n---")[0])
    return code


if __name__ == "__main__":
    sys.exit(main())
