import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from fill import Report, count_lines, dh_reference_row, summed_rows, is_red, is_marked, plan_fill, range_addresses, row_marker, select_rows  # noqa: E402
from gaussian_parser import parse_log  # noqa: E402
from log_index import build_file_index, build_log_index, find_log_file  # noqa: E402
from orca_parser import orca_name, parse_orca  # noqa: E402
from sheet_layout import Layout, find_columns, find_scaling_cell, validate_layout  # noqa: E402
from thermo import ccsd_formulas, scaled_formulas  # noqa: E402


TEMPLATE_ROWS = [
    ["File Name", None, "Note", None, "uwB97XD/6-31+G(d,p)", None, None, None, "Scaling factor ", 0.975, None, None],
    ["x", None, None, "ELE", "ZPE", "ELE+ZPE=H(0K)", "H (298K)", "G (298K)", "scaled H(0K)", "scaled H(298K)", "Scaled ZPE", "scaled thermal correction"],
    [None] * 12,
]


SYNTHETIC_LOG = (
    " SCF Done:  E(UwB97XD) =  -100.100000000     A.U. after   10 cycles\n"
    " Annihilation of the first spin contaminant:\n"
    " S**2 before annihilation     0.7700,   after     0.7511\n"
    " Some other line with = signs 1.5\n"
    " SCF Done:  E(UwB97XD) =  -100.200000000     A.U. after    9 cycles\n"
    " S**2 before annihilation     0.7605,   after     0.7501\n"
    " Zero-point correction=                           0.100000 (Hartree/Particle)\n"
    " Sum of electronic and zero-point Energies=           -100.100000\n"
    " Sum of electronic and thermal Enthalpies=            -100.090000\n"
    " Sum of electronic and thermal Free Energies=         -100.130000\n"
    " Normal termination of Gaussian 16\n"
)


class BackwardReaderTests(unittest.TestCase):
    def write(self, text, newline="\n"):
        import tempfile
        handle = tempfile.NamedTemporaryFile("w", suffix=".log", delete=False, newline=newline)
        handle.write(text)
        handle.close()
        self.addCleanup(os.remove, handle.name)
        return handle.name

    def test_last_occurrence_wins_at_any_chunk_size(self):
        import gaussian_parser
        path = self.write(SYNTHETIC_LOG)
        original = gaussian_parser.CHUNK_SIZE
        self.addCleanup(setattr, gaussian_parser, "CHUNK_SIZE", original)
        for size in (1, 7, 40, 97, 1 << 20):
            gaussian_parser.CHUNK_SIZE = size
            result = parse_log(path)
            self.assertIsNone(result.error, size)
            self.assertEqual(result.values, {"ele": -100.2, "zpe": 0.1, "h0k": -100.1,
                                             "h298k": -100.09, "g298k": -100.13,
                                             "s2_before": 0.7605, "s2_after": 0.7501}, size)

    def test_windows_line_endings(self):
        self.assertIsNone(parse_log(self.write(SYNTHETIC_LOG, newline="\r\n")).error)

    def test_route_without_freq_skips_the_rest_of_the_file(self):
        import gaussian_parser
        header = " #p opt=(calcfc) wB97XD/6-31+G(d,p)\n ----------\n" + "filler line\n" * 5000
        no_freq = self.write(" ----------\n" + header + SYNTHETIC_LOG.splitlines(True)[0])
        original = gaussian_parser.FIRST_CHUNK, gaussian_parser.CHUNK_SIZE
        self.addCleanup(lambda: setattr(gaussian_parser, "FIRST_CHUNK", original[0]) or setattr(gaussian_parser, "CHUNK_SIZE", original[1]))
        gaussian_parser.FIRST_CHUNK = gaussian_parser.CHUNK_SIZE = 100
        self.assertEqual(parse_log(no_freq).error, "no frequency calculation")

    def test_route_with_freq_is_read_fully(self):
        header = " ----------\n #p opt freq wB97XD/6-31+G(d,p)\n ----------\n" + "filler line\n" * 5000
        result = parse_log(self.write(header + SYNTHETIC_LOG))
        self.assertIsNone(result.error)
        self.assertEqual(result.values["ele"], -100.2)

    def test_multi_line_route_and_freq_at_the_end_of_a_no_freq_first_job(self):
        header = " ----------\n #p opt=(calcfc,\n tight) wB97XD\n ----------\n" + "filler line\n" * 5000
        result = parse_log(self.write(header + SYNTHETIC_LOG))
        self.assertIsNone(result.error, "thermochemistry found at the end must still be used")

    def test_only_normal_termination_is_accepted(self):
        body = SYNTHETIC_LOG.replace(" Normal termination of Gaussian 16\n", "")
        error_end = body + (" Error termination via Lnk1e in /opt/g09/l9999.exe at Tue Feb 17 2026.\n"
                            " Job cpu time:  1 days  2 hours.\n File lengths (MBytes):  RWF= 605\n")
        self.assertEqual(parse_log(self.write(error_end)).error, "did not terminate normally")
        self.assertEqual(parse_log(self.write(body)).error, "did not terminate normally")
        normal_then_error = SYNTHETIC_LOG + " Error termination via Lnk1e in l9999.exe\n"
        self.assertEqual(parse_log(self.write(normal_then_error)).error, "did not terminate normally")
        self.assertIsNone(parse_log(self.write(SYNTHETIC_LOG + "\n\n   \n")).error)

    def test_top_down_reads_the_whole_file_independently(self):
        from gaussian_parser import parse_top_down
        values = parse_top_down(self.write(SYNTHETIC_LOG))
        self.assertEqual(values, {"ele": -100.2, "zpe": 0.1, "h0k": -100.1, "h298k": -100.09,
                                  "g298k": -100.13, "s2_before": 0.7605, "s2_after": 0.7501})

    def test_disagreement_leaves_the_row_blank(self):
        import gaussian_parser
        original = gaussian_parser.parse_top_down
        self.addCleanup(setattr, gaussian_parser, "parse_top_down", original)
        gaussian_parser.parse_top_down = lambda path: dict(original(path), ele=-99.0, s2_after=0.9)
        result = parse_log(self.write(SYNTHETIC_LOG))
        self.assertTrue(result.error.startswith("top-down and bottom-up disagree"), result.error)
        self.assertIn("ele -100.2 vs -99.0", result.error)
        self.assertIn("s2_after 0.7501 vs 0.9", result.error)

    def test_restricted_job_without_s2_still_fills_energies(self):
        no_s2 = "".join(l for l in SYNTHETIC_LOG.splitlines(True) if "S**2" not in l)
        result = parse_log(self.write(no_s2))
        self.assertIsNone(result.error)
        self.assertNotIn("s2_before", result.values)
        self.assertEqual(result.values["ele"], -100.2)

    def test_missing_pieces(self):
        no_freq = "".join(SYNTHETIC_LOG.splitlines(True)[:3])
        self.assertEqual(parse_log(self.write(no_freq)).error, "no frequency calculation")
        self.assertEqual(parse_log(self.write("nothing here\n")).error, "no SCF Done line")
        self.assertEqual(parse_log(self.write("")).error, "no SCF Done line")


class LogIndexTests(unittest.TestCase):
    def test_lookup_with_and_without_extension(self):
        index = {"abc.log": r"C:\x\abc.log"}
        self.assertEqual(find_log_file("ABC", index, {})[0], r"C:\x\abc.log")
        self.assertEqual(find_log_file("abc.log ", index, {})[0], r"C:\x\abc.log")
        self.assertEqual(find_log_file("zzz", index, {}), (None, "no matching .log file"))

    def test_duplicates_are_refused(self):
        path, reason = find_log_file("dup", {"dup.log": "a"}, {"dup.log": ["a", "b"]})
        self.assertIsNone(path)
        self.assertTrue(reason.startswith("duplicate file name"))

class FormulaTests(unittest.TestCase):
    def test_template_formulas(self):
        letters = {"ele": "D", "zpe": "E", "h0k": "F", "h298k": "G", "scaled_h0k": "I",
                   "scaled_h298k": "J", "scaled_zpe": "K", "scaled_thermal": "L"}
        f = scaled_formulas(letters, 14, "$J$1")
        self.assertEqual(f["scaled_h0k"], "=F14-E14+E14*$J$1")
        self.assertEqual(f["scaled_h298k"], "=G14-E14+E14*$J$1")
        self.assertEqual(f["scaled_zpe"], "=E14*$J$1")
        self.assertEqual(f["scaled_thermal"], "=J14-D14")

    def test_missing_inputs_skip_formula(self):
        f = scaled_formulas({"ele": "A", "scaled_thermal": "B", "scaled_zpe": "C"}, 5, "$Z$1")
        self.assertEqual(f, {})


class LayoutTests(unittest.TestCase):
    def test_template(self):
        layout = find_columns(TEMPLATE_ROWS)
        letters = {k: c.letter for k, c in layout.columns.items()}
        self.assertEqual(letters, {"file": "A", "ele": "D", "zpe": "E", "h0k": "F", "h298k": "G", "g298k": "H",
                                   "scaled_h0k": "I", "scaled_h298k": "J", "scaled_zpe": "K", "scaled_thermal": "L"})
        self.assertEqual(layout.data_start_row, 3)
        self.assertEqual(find_scaling_cell(TEMPLATE_ROWS), ("$J$1", 0.975))
        self.assertIsNone(validate_layout(layout, "$J$1"))

    def test_rearranged_and_partial(self):
        rows = [["ZPE", "Filename", "H (298K)", "ele", "Scaling factor", 0.98]]
        layout = find_columns(rows)
        letters = {k: c.letter for k, c in layout.columns.items()}
        self.assertEqual(letters, {"file": "B", "ele": "D", "zpe": "A", "h298k": "C"})
        self.assertEqual(layout.data_start_row, 2)
        self.assertEqual(find_scaling_cell(rows), ("$F$1", 0.98))

    def test_errors(self):
        self.assertIn("File Name", validate_layout(find_columns([["ELE", "ZPE"]]), None))
        self.assertIn("energy columns", validate_layout(find_columns([["File Name", "Note"]]), None))
        scaled = find_columns([["File Name", "ELE", "ZPE", "scaled ZPE"]])
        self.assertIn("Scaling factor", validate_layout(scaled, None))
        self.assertIsNone(validate_layout(scaled, "$Z$1"))

    def test_s2_columns_under_their_label(self):
        rows = [row + [None] * 6 for row in TEMPLATE_ROWS]
        rows[0][14] = "final <S**2>"
        rows[1][14], rows[1][15] = "Before", "After"
        letters = {k: c.letter for k, c in find_columns(rows).columns.items()}
        self.assertEqual((letters["s2_before"], letters["s2_after"]), ("O", "P"))
        self.assertEqual(find_columns(rows).data_start_row, 3)

    def test_plain_before_after_without_s2_label_is_ignored(self):
        rows = [["File Name", "ELE", "Before", "After"]]
        self.assertNotIn("s2_before", find_columns(rows).columns)
        self.assertNotIn("s2_after", find_columns(rows).columns)

    def test_s2_headers_that_say_it_directly(self):
        rows = [["File Name", "ELE", "<S**2> before", "S**2 after"]]
        letters = {k: c.letter for k, c in find_columns(rows).columns.items()}
        self.assertEqual((letters["s2_before"], letters["s2_after"]), ("C", "D"))


def synthetic_log(ele, zpe, h0k, h298k, g298k, s2=("0.7605", "0.7501"), ending=" Normal termination of Gaussian 16\n"):
    return (
        f" SCF Done:  E(UwB97XD) =  {ele}     A.U. after    9 cycles\n"
        f" S**2 before annihilation     {s2[0]},   after     {s2[1]}\n"
        f" Zero-point correction=                           {zpe} (Hartree/Particle)\n"
        f" Sum of electronic and zero-point Energies=           {h0k}\n"
        f" Sum of electronic and thermal Enthalpies=            {h298k}\n"
        f" Sum of electronic and thermal Free Energies=         {g298k}\n"
        + ending
    )


class MultiSheetTests(unittest.TestCase):
    def setUp(self):
        import tempfile
        import openpyxl
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        logs = os.path.join(self.tmp.name, "logs", "sub")
        os.makedirs(logs)
        with open(os.path.join(logs, "a.log"), "w") as f:
            f.write(synthetic_log("-100.5", "0.100000", "-100.4", "-100.39", "-100.43"))
        with open(os.path.join(logs, "B.log"), "w") as f:
            f.write(synthetic_log("-200.5", "0.200000", "-200.3", "-200.29", "-200.33", s2=("0.0000", "0.0000")))
        with open(os.path.join(logs, "c.log"), "w") as f:
            f.write(synthetic_log("-300.5", "0.300000", "-300.3", "-300.29", "-300.33",
                                  ending=" Error termination via Lnk1e in l9999.exe\n Job cpu time: 1 days\n"))
        self.logs = os.path.join(self.tmp.name, "logs")

        wb = openpyxl.Workbook()
        one = wb.active
        one.title = "Data1"
        one.append(["File Name", None, None, None, None, None, None, None, "Scaling factor ", 0.975,
                    None, None, "final <S**2>"])
        one.append([None, None, None, "ELE", "ZPE", "ELE+ZPE=H(0K)", "H (298K)", "G (298K)",
                    "scaled H(0K)", "scaled H(298K)", "Scaled ZPE", "scaled thermal correction", "Before", "After"])
        one.append(["a", None, "1. si. biradical"])
        one.append(["Reactants"])
        one.append(["b.log", None, "2,. Si. TS"])
        one.append(["c", None, "3. si"])
        one.append(["a", None, "dup"])
        one.append(["b", None, "4. si"])
        one.cell(8, 1).font = openpyxl.styles.Font(color="FFFF0000")
        one.append([None, None, '=COUNTIF(C1:C8, "*si*")'])
        two = wb.create_sheet("Data2")
        two.append(["ZPE", "File Name", "Note", "Scaled ZPE", "H (298K)", "ELE", "Scaling factor", 0.98])
        two.append([None, "b", "si"])
        two.append([None, "a", "10. TS. Si."])
        two.append([None, "missing", "si"])
        notake = wb.create_sheet("NoTake")
        notake.append(["File Name", "ELE"])
        notake.append(["a", None, "dup"])
        notes = wb.create_sheet("Notes")
        notes.append(["remember to check the totals"])
        noscale = wb.create_sheet("NoScale")
        noscale.append(["File Name", "ELE", "ZPE", "Scaled ZPE"])
        noscale.append(["a"])
        self.book = os.path.join(self.tmp.name, "book.xlsx")
        wb.save(self.book)
        self.out = os.path.join(self.tmp.name, "out.xlsx")

    def run_cli(self, *extra):
        import contextlib
        import io
        import extract_data
        with contextlib.redirect_stdout(io.StringIO()):
            code = extract_data.main(["--workbook", self.book, "--logs", self.logs, "--out", self.out,
                                      "--cache", os.path.join(self.tmp.name, "cache.json"), *extra])
        return code

    def test_every_sheet_is_filled_with_its_own_layout(self):
        import openpyxl
        self.assertEqual(self.run_cli(), 0)
        wb = openpyxl.load_workbook(self.out)
        one, two = wb["Data1"], wb["Data2"]
        self.assertEqual([one.cell(3, c).value for c in range(4, 13)],
                         [-100.5, 0.1, -100.4, -100.39, -100.43,
                          "=F3-E3+E3*$J$1", "=G3-E3+E3*$J$1", "=E3*$J$1", "=J3-D3"])
        self.assertEqual([one.cell(3, c).value for c in (13, 14)], [0.7605, 0.7501])
        self.assertIsNone(one.cell(4, 4).value)
        self.assertEqual(one.cell(5, 4).value, -200.5)
        self.assertEqual([one.cell(5, c).value for c in (13, 14)], [0.0, 0.0])
        self.assertEqual([one.cell(6, c).value for c in range(4, 15)], [None] * 11, "not Normal termination -> blank")
        self.assertEqual([one.cell(7, c).value for c in range(4, 15)], [None] * 11, "not marked si -> blank")
        self.assertEqual([one.cell(8, c).value for c in range(4, 15)], [None] * 11, "red file name -> blank")
        self.assertEqual([two.cell(2, c).value for c in (1, 2, 4, 5, 6)], [0.2, "b", "=A2*$H$1", -200.29, -200.5])
        self.assertEqual([two.cell(3, c).value for c in (1, 4, 5, 6)], [0.1, "=A3*$H$1", -100.39, -100.5])
        self.assertIsNone(two.cell(4, 1).value)
        self.assertIsNone(wb["NoTake"]["B2"].value)
        self.assertEqual(wb["Notes"]["A1"].value, "remember to check the totals")
        self.assertIsNone(wb["NoScale"]["B2"].value)

    def test_report_lists_processed_and_skipped_sheets(self):
        self.run_cli()
        with open(os.path.join(self.tmp.name, "out_extract_report.txt"), encoding="utf-8") as fh:
            text = fh.read()
        popup, summary = text.split("\n---", 1)        # the add-in's pop-up shows the part before the first "---"
        figure = chr(0x2007)
        self.assertTrue(popup.startswith("Sheet: Data1   (4 rows marked si)\n\nDFT energies (Gaussian .log)\n"), popup)
        self.assertIn("   2  filled\n   1  skipped - file name in red\n   1  blank - job did not finish normally", popup)
        self.assertIn("Sheet: NoTake\nNo rows marked 'si' (or 'energy') in column C", popup)
        self.assertIn("Sheet 'Notes' not filled: Could not find a 'File Name' column", popup)
        self.assertNotIn("0  ", popup.replace(figure, ""), "zero counts are left out")
        self.assertNotIn("Log folder", popup, "paths and settings stay in the details")
        self.assertEqual(count_lines([(0, "filled"), (282, "already filled"), (0, "blank")]),
                         [f"   {figure * 2}0  filled", "   282  already filled"], "a run that filled nothing says 0 filled")
        self.assertIn("Sheets processed: 3 of 5", summary)
        self.assertIn("Sheet 'Data1': 4 rows marked si, 2 rows filled, 1 skipped (file name in red)", summary)
        self.assertIn("row 8: b", text.split("Skipped, file name in red:")[1])
        self.assertIn("Sheet 'NoTake': no rows marked 'si' (or 'energy') in column C, nothing filled", summary)
        self.assertIn("1 blank (not Normal termination)", summary)
        self.assertIn("0 blank (top-down/bottom-up disagree)", summary)
        self.assertIn("row 6: c  (did not terminate normally)", text)
        self.assertIn("Sheet 'Data2': 3 rows marked si, 2 rows filled", summary)
        self.assertIn("Skipped sheet 'Notes'", summary)
        self.assertIn("Skipped sheet 'NoScale'", summary)
        self.assertIn("Scaling factor", summary)
        self.assertIn("row 4: missing", text)

    def test_single_sheet_option(self):
        import openpyxl
        self.assertEqual(self.run_cli("--sheet", "Data2"), 0)
        wb = openpyxl.load_workbook(self.out)
        self.assertIsNone(wb["Data1"]["D3"].value)
        self.assertEqual(wb["Data2"]["F3"].value, -100.5)

    def test_written_cells_are_green_and_others_are_not(self):
        import openpyxl
        self.run_cli()
        one = openpyxl.load_workbook(self.out)["Data1"]
        green = lambda cell: (cell.fill.fill_type, cell.fill.fgColor.type, cell.fill.fgColor.theme,
                               round(cell.fill.fgColor.tint, 3)) == ("solid", "theme", 9, 0.8)
        self.assertTrue(all(green(one.cell(3, c)) for c in range(4, 15)))
        self.assertFalse(any(green(one.cell(r, c)) for r in (4, 6, 7, 8) for c in range(1, 15)))
        self.assertFalse(green(one.cell(3, 1)), "the file name itself is not colored")

    def test_unknown_sheet_and_no_usable_sheet(self):
        self.assertEqual(self.run_cli("--sheet", "Nope"), 3)
        self.assertEqual(self.run_cli("--sheet", "Notes"), 1)
        self.assertFalse(os.path.exists(self.out))

    def test_a_log_used_on_several_sheets_is_read_once(self):
        import fill
        calls = []
        original = fill.parse_log
        fill.parse_log = lambda path: calls.append(path) or original(path)
        self.addCleanup(setattr, fill, "parse_log", original)
        self.run_cli()
        self.assertEqual(len(calls), 3, calls)  # a, b and c: a and b are on both sheets but read once


class CacheTests(unittest.TestCase):
    def setUp(self):
        import tempfile
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.log = os.path.join(self.tmp.name, "a.log")
        with open(self.log, "w") as f:
            f.write(synthetic_log("-100.5", "0.100000", "-100.4", "-100.39", "-100.43"))
        self.cache_file = os.path.join(self.tmp.name, "cache", "parse_cache.json")
        import fill
        self.calls = []
        original = fill.parse_log
        fill.parse_log = lambda path: self.calls.append(path) or original(path)
        self.addCleanup(setattr, fill, "parse_log", original)

    def run_once(self):
        from fill import parse_all
        from log_cache import LogCache
        store = LogCache(self.cache_file)
        result = parse_all([self.log], None, store)[self.log]
        store.save()
        return result, store

    def test_unchanged_log_is_reused(self):
        first, store1 = self.run_once()
        second, store2 = self.run_once()
        self.assertEqual(len(self.calls), 1)
        self.assertEqual((store1.parsed, store1.reused, store2.parsed, store2.reused), (1, 0, 0, 1))
        self.assertEqual(first.values, second.values)
        self.assertIsNone(second.error)

    def test_replaced_log_is_read_again(self):
        self.run_once()
        with open(self.log, "w") as f:
            f.write(synthetic_log("-100.6", "0.100000", "-100.5", "-100.49", "-100.53"))
        result, _ = self.run_once()
        self.assertEqual(len(self.calls), 2)
        self.assertEqual(result.values["ele"], -100.6)

    def test_same_size_but_new_timestamp_is_read_again(self):
        self.run_once()
        st = os.stat(self.log)
        os.utime(self.log, ns=(st.st_atime_ns, st.st_mtime_ns + 5_000_000_000))
        self.run_once()
        self.assertEqual(len(self.calls), 2)

    def test_cache_is_dropped_when_the_parser_changes(self):
        import log_cache
        self.run_once()
        original = log_cache.parser_fingerprint
        self.addCleanup(setattr, log_cache, "parser_fingerprint", original)
        log_cache.parser_fingerprint = lambda: "different parser code"
        self.run_once()
        self.assertEqual(len(self.calls), 2)

    def test_corrupt_cache_file_is_ignored(self):
        os.makedirs(os.path.dirname(self.cache_file))
        with open(self.cache_file, "w") as f:
            f.write("{not json")
        result, store = self.run_once()
        self.assertIsNone(result.error)
        self.assertIn("could not be read", store.summary())
        self.run_once()
        self.assertEqual(len(self.calls), 1, "the rebuilt cache works on the next run")

    def test_rejected_logs_are_remembered_but_unreadable_ones_are_not(self):
        from fill import parse_all
        from log_cache import LogCache
        bad = os.path.join(self.tmp.name, "b.log")
        with open(bad, "w") as f:
            f.write(synthetic_log("-1.0", "0.1", "-0.9", "-0.8", "-0.7", ending=" Error termination\n"))
        missing = os.path.join(self.tmp.name, "gone.log")
        for _ in range(2):
            store = LogCache(self.cache_file)
            results = parse_all([bad, missing], None, store)
            store.save()
        self.assertEqual(results[bad].error, "did not terminate normally")
        self.assertEqual(results[missing].error, "file unreadable")
        self.assertEqual(self.calls.count(bad), 1)
        self.assertEqual(self.calls.count(missing), 2)

    def test_no_cache_option(self):
        from log_cache import open_cache
        store, note = open_cache(self.cache_file, disabled=True)
        self.assertIsNone(store)
        self.assertIn("cache off", note)


class OutOfDateTests(unittest.TestCase):
    def setUp(self):
        import tempfile
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        with open(os.path.join(self.tmp.name, "a.log"), "w") as f:
            f.write(synthetic_log("-100.5", "0.100000", "-100.4", "-100.39", "-100.43"))
        self.index, self.dups = build_log_index(self.tmp.name)
        self.layout = find_columns([["File Name", "ELE", "ZPE", "final <S**2>"], [None, None, None, "Before", "After"]])

    def plan(self, existing, overwrite):
        report = Report()
        report.marked_rows = 1
        writes = plan_fill([(3, "a")], existing, self.layout, None, self.index, self.dups, overwrite, report)
        return writes, report

    def test_changed_value_is_reported_and_kept(self):
        writes, report = self.plan({(3, "ele"): -100.4, (3, "zpe"): 0.1}, overwrite=False)
        self.assertNotIn("ele", writes)
        self.assertEqual(report.out_of_date, [(3, "a", [("ele", -100.4, -100.5)])])
        self.assertIn("OUT OF DATE", report.summary_line())
        self.assertIn("ELE -100.4 in sheet vs -100.5 in log", report.details_text())

    def test_matching_values_are_not_reported(self):
        existing = {(3, "ele"): -100.5, (3, "zpe"): "0.100000", (3, "s2_before"): 0.7605, (3, "s2_after"): 0.7501}
        _, report = self.plan(existing, overwrite=False)
        self.assertEqual(report.out_of_date, [])

    def test_text_in_a_value_cell_counts_as_different(self):
        _, report = self.plan({(3, "zpe"): "N/A"}, overwrite=False)
        self.assertEqual([f for f, _, _ in report.out_of_date[0][2]], ["zpe"])

    def test_yes_replaces_instead_of_reporting(self):
        writes, report = self.plan({(3, "ele"): -100.4}, overwrite=True)
        self.assertEqual(writes["ele"][3], -100.5)
        self.assertEqual(report.out_of_date, [])


class RowSelectionTests(unittest.TestCase):
    def test_marker_notes(self):
        for note in ("14. si", "2,. Si. TS", "si8-9 Ring open", "10. TS. SI.", "11 si.", "12. si. si.", " si "):
            self.assertEqual(row_marker(note), "si", note)
        for note in ("3. energy", "Energy.", "4. ENERGY, low"):
            self.assertEqual(row_marker(note), "energy", note)
        self.assertEqual(row_marker("1. si. low energy HA complex"), "si", "a comment saying 'energy' on an si row")
        for note in (None, "", "dup", "basis", "single", "TS_sio", "similar", "energetic", "take", "14. take",
                     '=COUNTIF(C1:C70, "*si*")', 3):
            self.assertIsNone(row_marker(note), note)
            self.assertFalse(is_marked(note), note)

    def test_red(self):
        self.assertTrue(is_red((255, 0, 0)))
        self.assertTrue(is_red((192, 0, 0)))
        for rgb in (None, (0, 0, 0), (0, 97, 0), (255, 192, 0), (255, 255, 255)):
            self.assertFalse(is_red(rgb), rgb)

    def test_select_rows(self):
        report = Report()
        names = [(5, "a"), (6, "b"), (7, None), (8, "c"), (9, "d")]
        notes = {5: "1. si", 6: "dup", 7: "si", 8: "2. si", 9: None}
        asked = []
        chosen = select_rows(names, notes, lambda r: asked.append(r) or r == 8, report)
        self.assertEqual(chosen, [(5, "a")])
        self.assertEqual(report.marked_rows, 2)
        self.assertEqual(report.red_skipped, [(8, "c")])
        self.assertEqual(asked, [5, 8], "the font color is only read for si rows with a name")

    def test_range_addresses(self):
        self.assertEqual(range_addresses("D", [5, 6, 7, 9, 12, 13]), ["D5:D7,D9,D12:D13"])
        self.assertEqual(range_addresses("D", []), [])
        rows = list(range(1, 3000, 2))
        groups = range_addresses("AB", rows)
        self.assertTrue(all(len(g) <= 255 for g in groups))
        self.assertEqual(sum(len(g.split(",")) for g in groups), len(rows))


def synthetic_orca(*energies, finished=True):
    lines = [f"FINAL SINGLE POINT ENERGY      {e}\n" for e in energies]
    return "".join(lines) + ("                             ****ORCA TERMINATED NORMALLY****\n" if finished else "")


class OrcaTests(unittest.TestCase):
    def setUp(self):
        import tempfile
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)

    def write(self, name, text):
        path = os.path.join(self.tmp.name, name)
        with open(path, "w") as fh:
            fh.write(text)
        return path

    def test_orca_name_from_gaussian_name(self):
        self.assertEqual(orca_name("TS_3N-CH2NH2[MOL-H+Hn1]_frPES_2_precursor"), "TS_3N-CH2NH2MOL-H+Hn1_frPES_2_precursor_orca")
        self.assertEqual(orca_name(" NHCH3 "), "NHCH3_orca")
        self.assertEqual(orca_name("b.log"), "b_orca")

    def test_last_energy_of_a_finished_job(self):
        result = parse_orca(self.write("x_orca.out", synthetic_orca("-1.5", "-499.932442167851")))
        self.assertIsNone(result.error)
        self.assertEqual(result.values, {"ccsd_ele": -499.932442167851})

    def test_rejected_files(self):
        self.assertEqual(parse_orca(self.write("a_orca.out", synthetic_orca("-1.5", finished=False))).error,
                         "ORCA did not terminate normally")
        self.assertEqual(parse_orca(self.write("b_orca.out", synthetic_orca())).error, "no FINAL SINGLE POINT ENERGY line")
        self.assertEqual(parse_orca(os.path.join(self.tmp.name, "missing_orca.out")).error, "file unreadable")

    def test_one_walk_finds_logs_and_orca_outputs(self):
        os.makedirs(os.path.join(self.tmp.name, "A", "Orca", "Output"))
        os.makedirs(os.path.join(self.tmp.name, "B", "orca", "Output"))
        self.write(os.path.join("A", "x.log"), "")
        self.write(os.path.join("A", "Orca", "x_orca.inp"), "")
        self.write(os.path.join("A", "Orca", "Output", "x_orca.out"), "")
        self.write(os.path.join("B", "orca", "Output", "X_orca.out"), "")
        found = build_file_index(self.tmp.name, (".log", "_orca.out"))
        self.assertEqual(list(found[".log"][0]), ["x.log"])
        index, dups = found["_orca.out"]
        self.assertEqual(list(index), ["x_orca.out"])
        self.assertEqual(len(dups["x_orca.out"]), 2, "same name in two folders is a duplicate")
        path, reason = find_log_file("x_orca.out", index, dups, "_orca.out")
        self.assertIsNone(path)
        self.assertTrue(reason.startswith("duplicate"))

    def test_ccsd_columns_found_by_header_in_both_lab_layouts(self):
        direct_add = [["File Name"], [None] * 16 + ["DLPNO CCSD(T) file name", "CCSD ELE", "CCSD H(0K)", "CCSD H(298K)",
                                                    "DH (0 K,eV)", "DH (298 K, eV)", "DE (eV)"]]
        ha_sheet = [["File Name"], [None] * 17 + ["DLPNO CCSD(T) file", "CCSD ELE", "CCSD H(0K)", "CCSD H(298K)",
                                                  "DH (0 K,eV)", "DH (298 K, eV)", "DE (eV)"]]
        fields = ("orca_file", "ccsd_ele", "ccsd_h0k", "ccsd_h298k", "ccsd_dh0k", "ccsd_dh298k")
        self.assertEqual([find_columns(direct_add).columns[f].letter for f in fields], list("QRSTUV"))
        self.assertEqual([find_columns(ha_sheet).columns[f].letter for f in fields], list("RSTUVW"))

    def test_ccsd_formulas_match_the_lab_workbook(self):
        letters = {"scaled_zpe": "K", "scaled_thermal": "L", "ccsd_ele": "S", "ccsd_h0k": "T", "ccsd_h298k": "U",
                   "ccsd_dh0k": "V", "ccsd_dh298k": "W"}
        self.assertEqual(ccsd_formulas(letters, 13, 11), {
            "ccsd_h0k": "=S13+K13", "ccsd_h298k": "=S13+L13",
            "ccsd_dh0k": "=(T13-T$11)*27.2116", "ccsd_dh298k": "=(U13-U$11)*27.2116"})
        self.assertEqual(set(ccsd_formulas(letters, 13, None)), {"ccsd_h0k", "ccsd_h298k"}, "no reference row -> no DH")

    def test_reference_row(self):
        formulas = {(13, "ccsd_dh0k"): "=(T13-T$11)*27.2116", (14, "ccsd_dh298k"): "=(U14-U$11)*27.2116"}
        self.assertEqual(dh_reference_row(formulas)[0], 11)
        self.assertEqual(dh_reference_row({**formulas, (15, "ccsd_dh0k"): "=(T15-T$24)*27.2116"})[0], None)
        self.assertEqual(dh_reference_row({(9, "orca_file"): "x_orca", (11, "orca_file"): " Sum "})[0], 11)
        row, why = dh_reference_row({(9, "orca_file"): "x_orca"})
        self.assertIsNone(row)
        self.assertIn("no row labelled 'sum'", why)


class CcsdFillTests(unittest.TestCase):
    """The CCSD(T) columns end to end through the command line, on a small workbook in the lab's layout."""

    def setUp(self):
        import tempfile
        import openpyxl
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        logs = os.path.join(self.tmp.name, "logs")
        orca = os.path.join(logs, "Orca", "Output")
        os.makedirs(orca)
        good = synthetic_log("-100.5", "0.100000", "-100.4", "-100.39", "-100.43")
        for name in ("a", "b[MOL]", "d", "e"):
            with open(os.path.join(logs, name + ".log"), "w") as fh:
                fh.write(good)
        with open(os.path.join(logs, "c.log"), "w") as fh:
            fh.write(synthetic_log("-1", "0.1", "-0.9", "-0.8", "-0.7", ending=" Error termination\n"))
        for name, text in (("a_orca", synthetic_orca("-1.0", "-100.123456789012")),
                           ("bMOL_orca", synthetic_orca("-200.5")),
                           ("c_orca", synthetic_orca("-300.5")),
                           ("d_orca", synthetic_orca("-400.5", finished=False))):
            with open(os.path.join(orca, name + ".out"), "w") as fh:
                fh.write(text)
        self.logs = logs

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "HA"
        ws.append(["File Name"] + [None] * 18 + ["Scaling factor", 0.975])
        ws.append([None, None, "Note", "ELE", "ZPE", "ELE+ZPE=H(0K)", "H (298K)", "G (298K)", "scaled H(0K)",
                   "scaled H(298K)", "Scaled ZPE", "scaled thermal correction", "DLPNO CCSD(T) file", "CCSD ELE",
                   "CCSD H(0K)", "CCSD H(298K)", "DH (0 K,eV)", "DH (298 K, eV)"])
        ws.append([None] * 12 + ["sum"])                                  # row 3: the reactants' sum row
        for name, note in (("a", "1. si"), ("b[MOL]", "si"), ("c", "si"), ("d", "si"), ("e", "si"),
                           ("a", "dup")):
            ws.append([name, None, note])                                 # rows 4-9
        self.ws = ws
        self.wb = wb
        self.book = os.path.join(self.tmp.name, "book.xlsx")
        self.out = os.path.join(self.tmp.name, "out.xlsx")

    def run_cli(self, *extra):
        import contextlib
        import io
        import extract_data
        import openpyxl
        self.wb.save(self.book)
        with contextlib.redirect_stdout(io.StringIO()):
            code = extract_data.main(["--workbook", self.book, "--logs", self.logs, "--out", self.out, "--no-cache", *extra])
        self.assertEqual(code, 0)
        with open(os.path.join(self.tmp.name, "out_extract_report.txt"), encoding="utf-8") as fh:
            return openpyxl.load_workbook(self.out)["HA"], fh.read()

    def test_fills_name_energy_and_formulas(self):
        ws, report = self.run_cli()
        self.assertEqual([ws.cell(4, c).value for c in range(13, 19)],
                         ["a_orca", -100.123456789012, "=N4+K4", "=N4+L4", "=(O4-O$3)*27.2116", "=(P4-P$3)*27.2116"])
        self.assertEqual([ws.cell(5, c).value for c in (13, 14)], ["bMOL_orca", -200.5], "[ ] removed from the name")
        self.assertEqual([ws.cell(6, c).value for c in range(13, 19)], ["c_orca", -300.5, None, None, None, None],
                         "energy filled, but no H/DH without the row's DFT values")
        self.assertEqual([ws.cell(r, 14).value for r in (7, 8, 9)], [None, None, None], "rejected, missing, not si")
        self.assertIn("CCSD(T) from ORCA: 3 rows filled, 1 blank (no matching _orca.out file), "
                      "1 blank (ORCA file rejected), 1 without CCSD H/DH formulas", report)
        self.assertIn("reference row: row 3 (first row labelled 'sum')", report)
        self.assertIn("row 8: e  (looked for e_orca.out)", report)
        self.assertIn("row 7: d  (ORCA did not terminate normally)", report)
        self.assertEqual((ws.cell(4, 14).fill.fgColor.theme, round(ws.cell(4, 14).fill.fgColor.tint, 1)), (9, 0.8))

    def test_pieces_of_a_sum_row_get_no_dh(self):
        self.ws.append([None] * 12 + ["sum", "=N4+N5", "=N10+K10", "=N10+L10", "=(O10-O$3)*27.2116"])   # row 10
        ws, report = self.run_cli()
        self.assertEqual([ws.cell(4, c).value for c in range(14, 19)],
                         [-100.123456789012, "=N4+K4", "=N4+L4", None, None], "energy and H yes, DH no")
        self.assertEqual([ws.cell(5, c).value for c in (17, 18)], [None, None])
        self.assertIn("2 pieces of a 'sum' row (no DH, as in the sheet)", report)
        popup = report.split("\n---")[0]
        self.assertIn("CCSD(T) energies (ORCA _orca.out)\n   3  filled\n   2  no DH - one part of a 'sum' row", popup)

    def test_same_orca_name_in_two_folders(self):
        import shutil
        other = os.path.join(self.logs, "Other", "Orca", "Output")
        os.makedirs(other)
        shutil.copy(os.path.join(self.logs, "Orca", "Output", "a_orca.out"), other)        # same energy -> used
        with open(os.path.join(other, "bMOL_orca.out"), "w") as fh:                       # different -> blank
            fh.write(synthetic_orca("-999.5"))
        ws, report = self.run_cli()
        self.assertEqual((ws["N4"].value, ws["N5"].value), (-100.123456789012, None))
        self.assertIn("row 4: a  (2 copies)", report)
        self.assertIn("row 5: b[MOL]  (", report)
        self.assertIn("= -999.5", report)
        popup = report.split("\n---")[0]
        self.assertIn("blank - same ORCA file in several folders, energies differ", popup)
        self.assertIn("found in several folders, all copies agree (used)", popup)
        self.assertEqual(summed_rows({(10, "ccsd_ele"): "=S6+S10+AS7", (11, "ccsd_ele"): -1.0, (10, "x"): "=S8"}, "S"), {6})

    def test_existing_values_are_kept_and_checked(self):
        self.ws["N4"] = -1.0                       # differs from the ORCA file
        self.ws["N5"] = -200.5                     # matches
        self.ws["Q5"] = "=(O5-O$3)*27.2116"
        ws, report = self.run_cli()
        self.assertEqual((ws["N4"].value, ws["N5"].value), (-1.0, -200.5))
        self.assertIn("row 4: a  CCSD ELE -1 in sheet vs -100.123456789012 in log", report)
        self.assertNotIn("row 5: b[MOL]  CCSD ELE", report)
        ws, _ = self.run_cli("--overwrite")
        self.assertEqual(ws["N4"].value, -100.123456789012)

    def test_energy_row_gets_gaussian_values_and_nothing_from_orca(self):
        self.ws["C4"] = "1. energy"                       # a_orca.out exists, but an energy row must not use it
        ws, report = self.run_cli()
        self.assertEqual(ws["D4"].value, -100.5, "Gaussian ELE filled")
        self.assertEqual(ws["I4"].value, "=F4-E4+E4*$U$1", "scaled formulas filled")
        self.assertEqual([ws.cell(4, c).value for c in range(13, 19)], [None] * 6, "no CCSD(T) part")
        self.assertIsNotNone(ws["N5"].value, "the si rows still get CCSD(T)")
        popup = report.split("\n---")[0].replace(chr(0x2007), " ")
        self.assertIn("(5 rows marked: 4 si, 1 energy)", popup)
        self.assertIn("   1  energy-only rows, no ORCA", popup)
        self.assertNotIn("a_orca.out", report.split("no matching _orca.out")[-1], "not counted as missing ORCA")
        self.assertIn("row 4: a", report.split("Energy-only rows")[1])

    def test_overwrite_lists_exactly_the_changed_cells(self):
        import openpyxl
        self.run_cli()
        filled = openpyxl.load_workbook(self.out)
        ws = filled["HA"]
        ws["D4"] = -100.0                                 # corrupt a typed number, a formula and a CCSD energy
        ws["I5"] = "=F5-E5+E5*0.9"
        ws["N5"] = -200.4
        ws["D6"] = -1.0000000001                          # c.log is rejected, so this cell is not rewritten at all
        self.wb = filled
        _, report = self.run_cli("--overwrite")
        popup, details = report.split("\n---", 1)
        self.assertIn("Overwrite changed 3 of ", popup)
        changed = [line for line in details.splitlines() if line.startswith("  row ") and " -> " in line]
        self.assertEqual(len(changed), 3, changed)
        self.assertIn("row 4, column D (ELE), from a.log: -100 (typed number) -> -100.5 (typed number); "
                      "difference -0.5", changed[0])
        self.assertIn("row 5, column I (scaled H(0K)), from b[MOL].log: =F5-E5+E5*0.9 (formula) -> =F5-E5+E5*$U$1 "
                      "(formula); difference: not computed", changed[1])
        self.assertIn("row 5, column N (CCSD ELE), from bMOL_orca.out: -200.4 (typed number) -> -200.5", changed[2])
        self.assertIn("difference -0.1", changed[2])

    def test_overwrite_with_nothing_different_says_so(self):
        import openpyxl
        self.run_cli()
        self.wb = openpyxl.load_workbook(self.out)
        _, report = self.run_cli("--overwrite")
        self.assertRegex(report.split("\n---")[0], r"none of the \d+ rewritten cells changed")


class ReactantDhTests(unittest.TestCase):
    """DH (0 K) / DH (298 K) relative to the reactant rows the user names; the CCSD(T) DH (eV) follows the same rows.
    Same small workbook as CcsdFillTests, plus the two DFT DH columns (S, T). Rows 4 (a) and 5 (b) are the reactants."""

    run_cli = CcsdFillTests.run_cli

    def setUp(self):
        CcsdFillTests.setUp(self)
        self.ws["S2"], self.ws["T2"] = "DH (0 K)", "DH (298 K)"
        with open(os.path.join(self.logs, "Orca", "Output", "e_orca.out"), "w") as fh:
            fh.write(synthetic_orca("-500.5"))                          # so row 8 (e) gets a CCSD H too

    def popup(self, report):
        return report.split("\n---")[0].replace(chr(0x2007), " ")

    def test_dh_relative_to_the_reactant_rows(self):
        ws, report = self.run_cli("--reactants", "4,5")
        self.assertEqual((ws["S7"].value, ws["T7"].value), ("=(I7-($I$4+$I$5))*27.2116", "=(J7-($J$4+$J$5))*27.2116"))
        self.assertEqual(ws["S8"].value, "=(I8-($I$4+$I$5))*27.2116")
        self.assertEqual([ws[c].value for c in ("S4", "T4", "S5", "S6")], [None] * 4, "reactants and the failed log: none")
        self.assertEqual((ws["Q8"].value, ws["R8"].value), ("=(O8-(O$4+O$5))*27.2116", "=(P8-(P$4+P$5))*27.2116"),
                         "the CCSD(T) DH uses the same reactants instead of the 'sum' label in row 3")
        self.assertEqual((ws["Q4"].value, ws["Q5"].value), (None, None))
        self.assertEqual((ws["S7"].fill.fgColor.theme, round(ws["S7"].fill.fgColor.tint, 1)), (9, 0.8))
        self.assertIn("DH (0 K) / DH (298 K): 2 rows, relative to reactant rows 4 + 5", self.popup(report))
        self.assertIn("DH relative to reactant rows 4 + 5", self.popup(report))

    def test_a_sum_row_of_exactly_the_reactants_is_used_like_the_lab_does(self):
        self.ws.append([None, "sum", None, "=D4+D5", None, None, None, None, "=I4+I5", "=J4+J5", None, None,
                        "sum", "=N4+N5", "=N10+K10", "=N10+L10"])                # row 10
        ws, report = self.run_cli("--reactants", "5 4")
        self.assertEqual((ws["S7"].value, ws["T7"].value), ("=(I7-$I$10)*27.2116", "=(J7-$J$10)*27.2116"))
        self.assertEqual(ws["Q8"].value, "=(O8-O$10)*27.2116")
        self.assertIsNone(ws["S10"].value, "the reference row itself gets no DH")
        self.assertIn("relative to reactant rows 5 + 4 (through their 'sum' row 10)", self.popup(report))

    def test_pieces_get_none_and_their_sum_row_gets_the_dh(self):
        self.ws.append([None, "sum", None, "=D7+D8", None, None, None, None, "=F10-E10+E10*$U$1", "=G10-E10+E10*$U$1"])
        ws, report = self.run_cli("--reactants", "4,5")
        self.assertEqual((ws["S7"].value, ws["S8"].value), (None, None), "rows 7 and 8 are pieces of row 10")
        self.assertEqual(ws["S10"].value, "=(I10-($I$4+$I$5))*27.2116")
        self.assertIn("(2 pieces of a 'sum' row get none, as in the sheet)", self.popup(report))

    def test_reactant_rows_are_filled_even_when_not_marked(self):
        self.ws["C4"], self.ws["C5"] = "dup.", None              # like the lab's rows 6 and 10
        ws, report = self.run_cli("--reactants", "4,5")
        self.assertEqual((ws["D4"].value, ws["D5"].value), (-100.5, -100.5), "the reactants' energies are filled")
        self.assertEqual(ws["N4"].value, -100.123456789012, "and their CCSD(T) energy, like an si row")
        self.assertEqual(ws["S7"].value, "=(I7-($I$4+$I$5))*27.2116")
        self.assertIn("reactant rows 4, 5 filled too (not marked si, but DH needs them)", self.popup(report))
        ws, report = self.run_cli()
        self.assertIsNone(ws["D4"].value, "without --reactants an unmarked row stays unfilled")

    def test_a_sum_written_only_in_the_ccsd_column_still_marks_the_pieces(self):
        self.ws.append([None, "sum"] + [None] * 10 + ["sum", "=N7+N8"])    # row 10: no DFT sum yet (as in v3_si)
        ws, report = self.run_cli("--reactants", "4,5")
        self.assertEqual((ws["S7"].value, ws["S8"].value), (None, None), "rows 7 and 8 are halves of a pair")
        self.assertIn("(2 pieces of a 'sum' row get none, as in the sheet)", self.popup(report))

    def test_a_reactant_without_a_log_is_not_counted_as_blank(self):
        self.ws.append(["zz", None, "dup.", None, None, None, None, None, -1.0, -1.0])     # row 10, values typed in
        ws, report = self.run_cli("--reactants", "4,10")
        self.assertEqual(ws["S7"].value, "=(I7-($I$4+$I$10))*27.2116", "its typed values are enough")
        self.assertNotIn("no matching .log", self.popup(report))
        self.ws["I10"], self.ws["J10"] = None, None                                        # nothing typed in
        ws, report = self.run_cli("--reactants", "4,10")
        self.assertIsNone(ws["S7"].value)
        self.assertIn("reactant row 10 has no scaled H(0K) / H(298K) value (no log in the log folder for row 10: "
                      "zz.log)", self.popup(report))

    def test_a_reactant_without_values_fills_no_dh_and_says_why(self):
        ws, report = self.run_cli("--reactants", "4,12")
        self.assertEqual((ws["S7"].value, ws["Q8"].value), (None, None))
        popup = self.popup(report)
        self.assertIn("DH (0 K) / DH (298 K) not filled: reactant row 12 has no scaled H(0K) / H(298K) value", popup)
        self.assertIn("DH not filled: reactant row 12 has no CCSD(T) H value", popup)
        self.assertEqual(ws["D4"].value, -100.5, "everything else is still filled")

    def test_existing_dh_is_kept_unless_replacing(self):
        self.ws["S7"] = "=(I7-$I$99)*27.2116"
        ws, _ = self.run_cli("--reactants", "4,5")
        self.assertEqual(ws["S7"].value, "=(I7-$I$99)*27.2116")
        ws, report = self.run_cli("--reactants", "4,5", "--overwrite")
        self.assertEqual(ws["S7"].value, "=(I7-($I$4+$I$5))*27.2116")
        self.assertIn("row 7, column S (DH (0 K)), from d.log: =(I7-$I$99)*27.2116 (formula) -> "
                      "=(I7-($I$4+$I$5))*27.2116 (formula)", report)

    def test_without_reactants_the_dh_columns_are_left_alone(self):
        ws, report = self.run_cli()
        self.assertEqual((ws["S7"].value, ws["T8"].value), (None, None))
        self.assertEqual(ws["Q8"].value, "=(O8-O$3)*27.2116", "CCSD(T) DH: the sheet's own reference row, as before")
        self.assertNotIn("DH (0 K) / DH (298 K)", report)
        ws, report = self.run_cli("--reactants", "0")
        self.assertEqual((ws["S7"].value, ws["Q8"].value), (None, None))
        self.assertIn("DH (0 K) / DH (298 K): not filled (no reactant rows given)", self.popup(report))

    def test_reactant_rows_that_are_not_row_numbers_are_refused(self):
        import contextlib
        import io
        import extract_data
        self.wb.save(self.book)
        for bad in ("4,x", "4,-5", "4,4", "4.5"):
            out = io.StringIO()
            with contextlib.redirect_stdout(out):
                code = extract_data.main(["--workbook", self.book, "--logs", self.logs, "--out", self.out,
                                          "--no-cache", "--reactants", bad])
            self.assertEqual(code, 5, bad)
            self.assertIn("eactant row", out.getvalue())
        self.assertFalse(os.path.exists(self.out), "nothing saved")

    def test_parse_reactants_and_formula_shapes(self):
        from fill import parse_reactants
        from thermo import dft_dh_formulas, relative_energy
        self.assertEqual(parse_reactants(" 6, 10 "), [6, 10])
        self.assertEqual(parse_reactants("6+10+12"), [6, 10, 12])
        self.assertEqual((parse_reactants(""), parse_reactants("0"), parse_reactants("none")), ([], [], []))
        self.assertEqual(relative_energy("T", 13, 11), "=(T13-T$11)*27.2116")
        self.assertEqual(relative_energy("I", 13, (6,), absolute_column=True), "=(I13-$I$6)*27.2116")
        self.assertEqual(dft_dh_formulas({"scaled_h0k": "I", "scaled_h298k": "J", "dh0k": "M", "dh298k": "N"}, 13, 11),
                         {"dh0k": "=(I13-$I$11)*27.2116", "dh298k": "=(J13-$J$11)*27.2116"}, "the lab's own formulas")


def orientation(title, atoms):
    rows = "".join(f"      {i}          {z}           0       {x:>10}  {y:>10}  {c:>10}\n"
                   for i, (z, x, y, c) in enumerate(atoms, 1))
    dashes = " " + "-" * 69 + "\n"
    return (f"                         {title}:\n{dashes} Center     Atomic      Atomic             Coordinates (Angstroms)\n"
            f" Number     Number       Type             X           Y           Z\n{dashes}{rows}{dashes}")


START = [(6, "0.100000", "0.200000", "0.300000"), (1, "1.000000", "0.000000", "0.000000")]
FINAL = [(6, "-0.588737", "1.268541", "0.024540"), (8, "1.000000", "-2.000000", "0.500000"),
         (1, "12.345678", "0.000001", "-0.100000")]


def synthetic_opt_log(final=FINAL, charge=" Charge =  0 Multiplicity = 2\n", archive=" 1\\1\\GINC\\FOpt\\UwB97XD\\\\#opt\\\\title\\\\1,1\\C,0.1\\@\n",
                      marker=" Optimization completed.\n    -- Stationary point found.\n", title="Standard orientation",
                      ending=" Normal termination of Gaussian 16\n", padding=""):
    return (" #p opt freq uwb97xd/6-31+g(d,p)\n" + charge + orientation(title, START) + padding + marker
            + orientation(title, final) + " Frequencies --  100.0  200.0  300.0\n" + archive + ending)


class ProgressTests(unittest.TestCase):
    def test_bar_text(self):
        from fill import progress_text
        self.assertEqual(progress_text("reading", 0.5, width=10), "Lab Tools: reading  █████░░░░░  50%")
        self.assertEqual(progress_text("done", 1.2, width=4), "Lab Tools: done  ████  100%")

    def test_only_changes_reach_excel_and_parse_all_reports_every_file(self):
        from fill import Progress, parse_all
        shown = []
        progress = Progress(shown.append)
        cache = parse_all(["a", "b", "c", "d"], parse=lambda p: p.upper(), progress=progress.part("reading", 0.0, 0.5))
        self.assertEqual(cache, {"a": "A", "b": "B", "c": "C", "d": "D"})
        self.assertEqual([t.rsplit(" ", 1)[1] for t in shown], ["12%", "25%", "37%", "50%"], "the last call is not repeated")


class OrcaInputTests(unittest.TestCase):
    """ORCA DLPNO-CCSD(T) inputs made from Gaussian logs (orca_input.py, make_orca_inputs.py)."""

    def setUp(self):
        import tempfile
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)

    def write(self, name, text):
        path = os.path.join(self.tmp.name, name)
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path, "w") as fh:
            fh.write(text)
        return path

    def test_input_text_has_the_lab_format(self):
        from orca_input import input_text, read_geometry
        g = read_geometry(self.write("a.log", synthetic_opt_log()))
        self.assertIsNone(g.error)
        self.assertEqual(input_text(g), "\r\n".join([
            "! dlpno-ccsd(t) aug-cc-pvqz aug-cc-pVQZ/C tightscf", "%pal nprocs 50 end", "%maxcore 8000", "",
            "* xyz 1 1",                                   # the archive (last job step) wins over the Charge line
            "C1          -0.58873700     1.26854100     0.02454000",
            "O2           1.00000000    -2.00000000     0.50000000",
            "H3          12.34567800     0.00000100    -0.10000000",
            "*", ""]))

    def test_charge_line_when_there_is_no_archive(self):
        from orca_input import read_geometry
        g = read_geometry(self.write("a.log", synthetic_opt_log(archive="", charge=" Charge = -1 Multiplicity = 3\n")))
        self.assertEqual((g.charge, g.multiplicity), (-1, 3))

    def test_last_geometry_found_far_from_the_end_and_nosymm(self):
        import orca_input
        from unittest import mock
        text = synthetic_opt_log(title="Input orientation", padding="x" * 5000 + "\n")
        with mock.patch.object(orca_input, "TAIL_BYTES", 64), mock.patch.object(orca_input, "MARGIN", 32):
            g = orca_input.read_geometry(self.write("a.log", text))
        self.assertEqual([a[0] for a in g.atoms], [6, 8, 1])

    def test_rejected_logs(self):
        from orca_input import read_geometry
        self.assertIn("did not finish normally", read_geometry(self.write("a.log", synthetic_opt_log(ending=" Error termination\n"))).error)
        scan_end = synthetic_opt_log(marker=" -- Number of steps exceeded\n").replace(" Frequencies --  100.0  200.0  300.0\n", "")
        self.assertIn("not an optimized geometry", read_geometry(self.write("b.log", scan_end)).error)
        self.assertEqual(read_geometry(os.path.join(self.tmp.name, "missing.log")).error, "file unreadable")

    def test_input_path_is_the_orca_folder_next_to_the_log(self):
        from orca_input import input_path
        self.assertEqual(input_path(os.path.join("x", "by_C2", "TS_1[MOL-H+HC2].log")),
                         os.path.join("x", "by_C2", "Orca", "TS_1MOL-H+HC2_orca.inp"))

    def test_si_rows_end_to_end_never_replacing_inputs(self):
        import contextlib
        import io
        import openpyxl
        from openpyxl.styles import Font
        import make_orca_inputs
        logs = os.path.join(self.tmp.name, "logs")
        for name in ("a[MOL]", "b", "red", "notake"):
            self.write(os.path.join("logs", "sub", name + ".log"), synthetic_opt_log())
        self.write(os.path.join("logs", "bad.log"), synthetic_opt_log(ending=" Error termination\n"))
        existing = self.write(os.path.join("logs", "elsewhere", "b_orca.inp"), "made by hand")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "HA"
        ws.append(["File Name", None, "Note", "ELE"])
        for name, note in (("a[MOL]", "1. si"), ("b", "si"), ("red", "si"), ("notake", "dup"),
                           ("bad", "si"), ("missing", "si")):
            ws.append([name, None, note])
        ws["A4"].font = Font(color="FFFF0000")
        book = os.path.join(self.tmp.name, "book.xlsx")
        wb.save(book)
        report = os.path.join(self.tmp.name, "r.txt")
        args = ["--workbook", book, "--sheet", "HA", "--logs", logs, "--report", report]
        with contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(make_orca_inputs.main(args), 0)
        made = os.path.join(logs, "sub", "Orca", "aMOL_orca.inp")
        self.assertTrue(os.path.isfile(made))
        self.assertTrue(os.path.isdir(os.path.join(logs, "sub", "Orca", "Output")), "ORCA's outputs go in Orca\\Output")
        self.assertEqual(os.listdir(os.path.join(logs, "sub", "Orca", "Output")), [])
        self.assertFalse(os.path.exists(os.path.join(logs, "sub", "Orca", "b_orca.inp")), "b already has an input elsewhere")
        self.assertFalse(os.path.exists(os.path.join(logs, "sub", "Orca", "notake_orca.inp")))
        self.assertFalse(os.path.exists(os.path.join(logs, "sub", "Orca", "red_orca.inp")))
        with open(existing) as fh:
            self.assertEqual(fh.read(), "made by hand")
        with open(report, encoding="utf-8") as fh:
            text = fh.read()
        popup = text.split("\n---")[0]
        titles = [line for line in text.split("\n---")[1].splitlines() if line.endswith(":") and not line.startswith(" ")]
        self.assertEqual(titles, ["Not written, the Gaussian job can't be used:", "Not written, no matching .log file:",
                                  "Skipped, file name in red:", "Already exist (left unchanged):", "Written:"],
                         "problems first, the long lists last")
        figure = chr(0x2007)
        self.assertEqual(popup.replace(figure, " ").splitlines()[2:], [
            "ORCA inputs (_orca.inp)", "   1  written", "   1  already exist (left unchanged)",
            "   1  skipped - file name in red", "   1  skipped - no matching .log file (or several)",
            "   1  skipped - job did not finish normally (no Normal termination)", "",
            "Inputs folder: an Orca folder next to each log",
            "ORCA settings: 50 processors (nprocs), 8000 MB per processor (maxcore)"])
        with contextlib.redirect_stdout(io.StringIO()):
            make_orca_inputs.main(args)
        with open(report, encoding="utf-8") as fh:
            self.assertIn("0  written", fh.read().replace(figure, ""), "a second run writes nothing")

    def make_book(self, *rows):
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "HA"
        ws.append(["File Name", None, "Note", "ELE"])
        for row in rows:
            ws.append(row)
        path = os.path.join(self.tmp.name, "book.xlsx")
        wb.save(path)
        return path

    def run_inputs(self, *args):
        import contextlib
        import io
        import make_orca_inputs
        report = os.path.join(self.tmp.name, "r.txt")
        with contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(make_orca_inputs.main([*args, "--report", report]), 0)
        with open(report, encoding="utf-8") as fh:
            return fh.read()

    def test_chosen_orca_folder_gets_the_log_folders_layout(self):
        logs = os.path.join(self.tmp.name, "logs")
        for sub, name in (("by_C2", "a[MOL]"), ("by_N1", "b"), ("by_N1", "c"), (".", "d")):
            self.write(os.path.join("logs", sub, name + ".log"), synthetic_opt_log())
        self.write(os.path.join("logs", "by_N1", "Orca", "b_orca.inp"), "the reference")   # not where inputs go now
        chosen = os.path.join(self.tmp.name, "upload")
        self.write(os.path.join("upload", "by_N1", "Orca", "c_orca.inp"), "made earlier")
        book = self.make_book(["a[MOL]", None, "si"], ["b", None, "si"], ["c", None, "si"], ["d", None, "si"])
        report = self.run_inputs("--workbook", book, "--sheet", "HA", "--logs", logs, "--orca-folder", chosen)
        self.assertEqual(sorted(os.listdir(os.path.join(chosen, "by_C2", "Orca"))), ["Output", "aMOL_orca.inp"])
        self.assertEqual(sorted(os.listdir(os.path.join(chosen, "by_N1", "Orca"))), ["Output", "b_orca.inp", "c_orca.inp"])
        self.assertEqual(sorted(os.listdir(os.path.join(chosen, "Orca"))), ["Output", "d_orca.inp"], "a log at the top")
        self.assertEqual(os.listdir(os.path.join(chosen, "by_C2", "Orca", "Output")), [])
        with open(os.path.join(chosen, "by_N1", "Orca", "c_orca.inp")) as fh:
            self.assertEqual(fh.read(), "made earlier", "an input already in the chosen folder is never replaced")
        self.assertFalse(os.path.exists(os.path.join(logs, "by_C2", "Orca")), "nothing is written next to the logs")
        popup = report.split("\n---")[0].replace(chr(0x2007), " ")
        self.assertIn("   3  written\n   1  already exist (left unchanged)", popup)
        self.assertIn(f"Inputs folder: {chosen} (the log folder's subfolders", popup)

    def test_choosing_the_log_folder_itself_is_the_default(self):
        logs = os.path.join(self.tmp.name, "logs")
        self.write(os.path.join("logs", "by_C2", "a.log"), synthetic_opt_log())
        book = self.make_book(["a", None, "si"])
        report = self.run_inputs("--workbook", book, "--sheet", "HA", "--logs", logs, "--orca-folder", logs + os.sep)
        self.assertTrue(os.path.isfile(os.path.join(logs, "by_C2", "Orca", "a_orca.inp")))
        self.assertIn("Inputs folder: an Orca folder next to each log", report)

    def test_energy_rows_get_no_orca_input(self):
        logs = os.path.join(self.tmp.name, "logs")
        for name in ("a", "b"):
            self.write(os.path.join("logs", name + ".log"), synthetic_opt_log())
        book = self.make_book(["a", None, "1. si"], ["b", None, "2. energy"])
        report = self.run_inputs("--workbook", book, "--sheet", "HA", "--logs", logs)
        self.assertTrue(os.path.isfile(os.path.join(logs, "Orca", "a_orca.inp")))
        self.assertFalse(os.path.exists(os.path.join(logs, "Orca", "b_orca.inp")), "energy rows never get an input")
        popup = report.split("\n---")[0].replace(chr(0x2007), " ")
        self.assertIn("(2 rows marked: 1 si, 1 energy)", popup)
        self.assertIn("   1  skipped - energy-only row (no ORCA)", popup)

    def test_custom_nprocs_and_maxcore_only_change_the_header(self):
        from orca_input import input_text, read_geometry
        g = read_geometry(self.write("a.log", synthetic_opt_log()))
        default, custom = input_text(g), input_text(g, 16, 4000)
        self.assertEqual(default, input_text(g, 50, 8000), "the defaults are the old fixed values")
        self.assertEqual(custom.split("\r\n")[1:3], ["%pal nprocs 16 end", "%maxcore 4000"])
        self.assertEqual(custom.split("* xyz")[1], default.split("* xyz")[1], "everything from '* xyz' on is the same")
        logs = os.path.join(self.tmp.name, "logs")
        self.write(os.path.join("logs", "a.log"), synthetic_opt_log())
        book = self.make_book(["a", None, "si"])
        report = self.run_inputs("--workbook", book, "--sheet", "HA", "--logs", logs, "--nprocs", "24", "--maxcore", "4096")
        with open(os.path.join(logs, "Orca", "a_orca.inp")) as fh:
            self.assertEqual(fh.read().splitlines()[1:3], ["%pal nprocs 24 end", "%maxcore 4096"])
        self.assertIn("ORCA settings: 24 processors (nprocs), 4096 MB per processor (maxcore)", report)

    def test_invalid_nprocs_or_maxcore_is_refused_with_a_plain_message(self):
        import contextlib
        import io
        import make_orca_inputs
        logs = os.path.join(self.tmp.name, "logs")
        self.write(os.path.join("logs", "a.log"), synthetic_opt_log())
        book = self.make_book(["a", None, "si"])
        report = os.path.join(self.tmp.name, "r.txt")
        for flag, value, words in (("--nprocs", "0", "greater than 0"), ("--nprocs", "abc", "whole number"),
                                   ("--maxcore", "-5", "greater than 0"), ("--maxcore", "4.5", "whole number")):
            with contextlib.redirect_stdout(io.StringIO()):
                code = make_orca_inputs.main(["--workbook", book, "--sheet", "HA", "--logs", logs, flag, value,
                                              "--report", report])
            self.assertEqual(code, 5, (flag, value))
            with open(report, encoding="utf-8") as fh:
                self.assertIn(words, fh.read(), (flag, value))
        self.assertFalse(os.path.exists(os.path.join(logs, "Orca")), "nothing is written")

    def test_input_path_in_a_chosen_folder(self):
        from orca_input import input_path
        log = os.path.join("logs", "by_C2", "TS_1[MOL].log")
        self.assertEqual(input_path(log, "logs", "upload"), os.path.join("upload", "by_C2", "Orca", "TS_1MOL_orca.inp"))
        self.assertEqual(input_path(log), os.path.join("logs", "by_C2", "Orca", "TS_1MOL_orca.inp"))

    def test_extract_data_reads_orca_results_from_the_orca_folder(self):
        from log_index import find_inputs, merge_indexes
        logs = os.path.join(self.tmp.name, "logs")
        self.write(os.path.join("logs", "a.log"), "x")
        self.write(os.path.join("logs", "Orca", "Output", "a_orca.out"), "x")
        self.write(os.path.join("upload", "Orca", "Output", "b_orca.out"), "x")
        self.write(os.path.join("upload", "Orca", "Output", "a_orca.out"), "x")
        (index, _), (orca, dups) = find_inputs(logs, "_orca.out", os.path.join(self.tmp.name, "upload", "Orca"))
        self.assertEqual(sorted(index), ["a.log"])
        self.assertEqual(sorted(orca), ["a_orca.out", "b_orca.out"])
        self.assertEqual(sorted(dups), ["a_orca.out"], "a copy in each folder: used only if they agree")
        # the ORCA folder inside the log folder: the same files are not counted twice
        inside = build_file_index(logs, ("_orca.out",))["_orca.out"]
        self.assertEqual(merge_indexes(inside, inside), (inside[0], {}))
        (_, _), (orca, dups) = find_inputs(logs, "_orca.out", os.path.join(logs, "Orca"))
        self.assertEqual((sorted(orca), dups), (["a_orca.out"], {}))


def synthetic_si_log(ele="-500.643616", zpe="0.205985", h0k="-500.437631", ending=" Normal termination of Gaussian 16\n"):
    """An optimization + frequency log with both the final geometry and the energy block."""
    energies = synthetic_log(ele, zpe, h0k, "-500.42", "-500.48", ending="")
    return synthetic_opt_log(ending=ending).replace(" 1\\1\\GINC", energies + " 1\\1\\GINC")


class SiTablesTests(unittest.TestCase):
    """The structures for the paper's Supporting Information (si_tables.py)."""

    def setUp(self):
        import tempfile
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)

    def write(self, name, text):
        path = os.path.join(self.tmp.name, name)
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path, "w") as fh:
            fh.write(text)
        return path

    def test_note_numbers(self):
        from si_tables import note_number
        self.assertEqual([note_number(n) for n in ("12. si. ring open", "11 SI.", " 3) si", "1.SI", "si", "dup.", None, 5)],
                         [12, 11, 3, 1, None, None, None, None])

    def test_si_rows_in_the_sheets_order(self):
        from si_tables import select
        rows = [(5, "head", None), (6, "r1", "1. si"), (7, "r3", "3. si"), (8, "r2", "2 SI. late"), (9, "x", "dup."),
                (10, "e", "4. energy"), (11, "nonum", "si. no number"), (20, "s1", "1. si"), (21, "s2", "2. si"),
                (22, "typo", "1x")]
        names = [(r, n) for r, n, _ in rows]
        notes = {r: c for r, _, c in rows}
        sel = select(names, notes, red_rows={21})
        self.assertEqual([s.name for s in sel.structures], ["r1", "r3", "r2", "nonum", "s1", "s2"],
                         "row order, not column C's numbers; energy, dup. and unmarked rows left out")
        self.assertEqual([s.number for s in sel.structures], [1, 3, 2, None, 1, 2])
        self.assertTrue(sel.structures[5].red, "a red row is kept, marked")

    def test_coordinates_follow_the_reference_rule(self):
        from si_tables import read_optimized_geometry
        other = [(6, "9.000000", "9.000000", "9.000000")]
        # the optimized geometry, then another orientation later in the file (e.g. a second job step)
        text = synthetic_opt_log().replace(" Frequencies --", orientation("Standard orientation", other) + " Frequencies --")
        g = read_optimized_geometry(self.write("a.log", text))
        self.assertIsNone(g.error)
        self.assertEqual(g.atoms[0][1:], ("-0.588737", "1.268541", "0.024540"),
                         "the first Standard orientation after 'Optimized', not the last one in the file")
        self.assertIn("no 'Optimized'", read_optimized_geometry(self.write("b.log", synthetic_opt_log(marker=""))).error)
        nosymm = read_optimized_geometry(self.write("c.log", synthetic_opt_log(title="Input orientation")))
        self.assertEqual(nosymm.atoms[0][1:], ("-0.588737", "1.268541", "0.024540"), "Input orientation when no Standard")

    def test_collect_reads_geometry_and_energies(self):
        from log_index import build_file_index
        from si_tables import collect, select
        logs = os.path.join(self.tmp.name, "logs")
        self.write(os.path.join("logs", "by_N1", "a[MOL].log"), self.full_log())
        self.write(os.path.join("logs", "b.log"), self.full_log(ending=" Error termination\n"))
        names = [(1, "a[MOL]"), (2, "b"), (3, "gone"), (4, "red")]
        sel = collect(select(names, {1: "1. si", 2: "2. si", 3: "3. si", 4: "4. si"}, {4}),
                      build_file_index(logs)[".log"])
        a, b, gone, red = sel.structures
        self.assertTrue(a.usable)
        self.assertEqual(a.atoms(), [("C", "-0.588737", "1.268541", "0.024540"), ("O", "1.000000", "-2.000000", "0.500000"),
                                     ("H", "12.345678", "0.000001", "-0.100000")])
        self.assertEqual((a.values["ele"], a.values["zpe"], a.values["h0k"]), (-500.643616, 0.205985, -500.437631))
        self.assertEqual(len(a.thermo), 8)
        self.assertTrue(b.usable, "didn't finish normally, but the coordinates and thermochemistry are there")
        self.assertIn("did not terminate normally", b.warning)
        self.assertEqual(gone.error, "no matching .log file")
        self.assertFalse(red.usable)
        self.assertIsNone(red.log, "red rows are not read")

    @staticmethod
    def full_log(**kw):
        """synthetic_si_log with Gaussian's whole 8-line thermochemistry block."""
        text = synthetic_si_log(**kw)
        zpe = next(line for line in text.splitlines() if "Zero-point correction" in line)
        h0k = next(line for line in text.splitlines() if "zero-point Energies" in line)
        text = text.replace(zpe, zpe + "\n Thermal correction to Energy=                    0.222673"
                                       "\n Thermal correction to Enthalpy=                  0.223617"
                                       "\n Thermal correction to Gibbs Free Energy=         0.167219")
        return text.replace(h0k, h0k + "\n Sum of electronic and thermal Energies=              -500.468442")

    def test_thermochemistry_lines_as_printed(self):
        from si_tables import read_thermo
        lines, error = read_thermo(self.write("a.log", self.full_log()))
        self.assertIsNone(error)
        self.assertEqual(lines[0], ("Zero-point correction", "0.205985"))
        self.assertEqual(lines[3], ("Thermal correction to Gibbs Free Energy", "0.167219"))
        self.assertEqual([v for _, v in lines[4:]], ["-500.437631", "-500.468442", "-500.42", "-500.48"])
        self.assertEqual(read_thermo(self.write("b.log", synthetic_si_log()))[1], "the thermochemistry block is incomplete")
        self.assertIn("no thermochemistry", read_thermo(self.write("c.log", synthetic_opt_log()))[1])

    @staticmethod
    def markup(runs):
        """A title's runs as text: _{x} lowered, ^{x} raised, *x* italic, {S:x} a Symbol-font character."""
        out = ""
        for text, vert, kind in runs:
            s = "".join("{S:%s}" % ch for ch in text) if kind == "symbol" else ("*%s*" % text if kind == "italic" else text)
            out += "_{%s}" % s if vert == "subscript" else "^{%s}" % s if vert == "superscript" else s
        return out

    def test_titles_raise_charges_and_lower_group_counts(self):
        from make_si_tables import atom_line, title_runs
        cases = {
            "•NHCH3": "^{{S:•}}NHCH_{3}",
            " C5-NHCH3[MOL - H + HN9]+_2 ": "C5-NHCH_{3}[MOL {S:-} H + H_{N9}]^{+}_2",
            "[MOL- HN7 + HO6]···+CH2NH2": "[MOL{S:-} H_{N7} + H_{O6}]···^{+}CH_{2}NH_{2}",
            "TS_[MOL - HN7 + HC2]•+···•NO2": "TS_[MOL {S:-} H_{N7} + H_{C2}]^{{S:•}}^{+}···^{{S:•}}NO_{2}",
            # SET_A row 687: a + inside [ ] is a plus sign, also unspaced; 1,OS raised and joined
            "1,OS C2-NHCH3[MOL - HN7 +HC6]+": "^{1,OS}C2-NHCH_{3}[MOL {S:-} H_{N7} +H_{C6}]^{+}",
            "TS_1,OS C4-NHCH3[MOL - HN7 + HC5]+": "TS_^{1,OS}C4-NHCH_{3}[MOL {S:-} H_{N7} + H_{C5}]^{+}",
            # 2026-12-14 rules: the charge at the end (+, -, dot, dot+, dot-) raised, minus and dot in the Symbol font;
            # a hyphen inside a name stays; async/sync raised and italic anywhere
            "[1-O-9MG_1···NO]•-": "[1-O-9MG_1···NO]^{{S:•}}^{{S:-}}",
            "N2-NHCH3-": "N2-NHCH_{3}^{{S:-}}",
            "CH2NH2+": "CH_{2}NH_{2}^{+}",
            "MOL•": "MOL^{{S:•}}",
            "TSasync N2-NHCH3[MOL - HN7 + HN1]+": "TS^{*async*} N2-NHCH_{3}[MOL {S:-} H_{N7} + H_{N1}]^{+}",
            "TS_sync C4-NHCH3": "TS_^{*sync*} C4-NHCH_{3}",
        }
        for column_b, word in cases.items():
            self.assertEqual(self.markup(title_runs(column_b)), word, column_b)
        # reviewer corrections on page 1 of a generated document, now with the template's Symbol characters
        corrections = {"[MOL - HN7 + HN1]•+": "[MOL {S:-} H_{N7} + H_{N1}]^{{S:•}}^{+}",
                 "TS_[MOL - HN7 + HN1]···+CH2NH2": "TS_[MOL {S:-} H_{N7} + H_{N1}]···^{+}CH_{2}NH_{2}",
                 "1,OS [MOL - HN7 + HN1]···+CH2NH2": "^{1,OS}[MOL {S:-} H_{N7} + H_{N1}]···^{+}CH_{2}NH_{2}"}
        for column_b, word in corrections.items():
            self.assertEqual(self.markup(title_runs(column_b)), word)
        for line in ("N1      1.951089    -0.354606    -0.005142", "H10    -1.998213    -3.043644    -0.004027",
                     "C13     2.813092    -1.534798     0.008441"):    # from the lab's the SI template
            self.assertEqual(atom_line(*line.split()), line)

    def si_args(self):
        """A workbook (sheet HA: two sections, a failed log, a red name, energy and unnumbered rows) with its logs;
        returns make_si_tables.main's arguments."""
        import openpyxl
        from openpyxl.styles import Font
        logs = os.path.join(self.tmp.name, "logs")
        for name in ("p", "q", "r", "t"):
            self.write(os.path.join("logs", name + ".log"), self.full_log())
        self.write(os.path.join("logs", "bad.log"), self.full_log(ending=" Error termination\n"))
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "HA"
        for r, row in enumerate(TEMPLATE_ROWS, 1):
            for c, v in enumerate(row, 1):
                ws.cell(r, c, v)
        rows = [("p", "•NHCH3", "1. si"), ("bad", "x", "3. si"), ("q", "second CH3+", "2. si"), ("red", "y", "4. si"),
                ("e", "z", "5. energy"), ("nonum", "w", "si"), ("t", None, "1. si"), ("r", "[MOL]+", "2. si")]
        for r, (name, title, note) in enumerate(rows, 4):
            ws.cell(r, 1, name), ws.cell(r, 2, title), ws.cell(r, 3, note)
        ws["A7"].font = Font(color="FFFF0000")
        book = os.path.join(self.tmp.name, "w.xlsx")
        wb.save(book)
        return ["--workbook", book, "--sheet", "HA", "--logs", logs, "--no-cache", "--no-page-numbers",
                "--report", os.path.join(self.tmp.name, "r.txt")]

    @staticmethod
    def word_paragraphs(path):
        import re
        import zipfile
        with zipfile.ZipFile(path) as z:
            xml = z.read("word/document.xml").decode("utf-8")
        return xml, ["".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", p)) for p in re.findall(r"<w:p>.*?</w:p>", xml)]

    def test_adding_to_an_existing_word_file(self):
        import contextlib
        import ctypes
        import io
        import re
        import zipfile
        import make_si_tables as m
        args = self.si_args()
        existing = os.path.join(self.tmp.name, "paper SI.docx")
        one_column = m.DOCUMENT.replace('<w:cols w:num="2" w:space="720"/>', "").replace('<w:type w:val="continuous"/>', "")
        intro = '<w:p><w:r><w:t>Intro text</w:t></w:r></w:p>'
        with zipfile.ZipFile(existing, "w") as z:
            z.writestr("[Content_Types].xml", m.CONTENT_TYPES)
            z.writestr("_rels/.rels", m.PACKAGE_RELS)
            z.writestr("word/_rels/document.xml.rels", m.DOCUMENT_RELS)
            z.writestr("word/document.xml", one_column.format(ns=m.W_NS, body=intro))
            z.writestr("word/styles.xml", m.STYLES.format(ns=m.W_NS))
            z.writestr("word/header1.xml", "<w:hdr " + m.W_NS + "><w:p><w:r><w:t>their header</w:t></w:r></w:p></w:hdr>")
        with contextlib.redirect_stdout(io.StringIO()) as shown:
            self.assertEqual(m.main(args + ["--into", existing]), 0)
        self.assertIn('Added at the end of the Word file (they start at "1. •NHCH3")', shown.getvalue())
        xml, paragraphs = self.word_paragraphs(existing)
        titles = [p for p in paragraphs if p[:1].isdigit()]
        self.assertEqual(paragraphs[0], "Intro text")
        self.assertEqual(titles, ["1. NHCH3", "2. x", "3. second CH3+", "4. t", "5. [MOL]+"])
        old_section, new_section = xml.split("<w:sectPr")[1:]
        self.assertNotIn("w:cols", old_section, "the document's own part keeps its one column")
        self.assertRegex(new_section, r'<w:headerReference[^>]*/><w:type w:val="continuous"/><w:pgSz.*<w:cols w:num="2"',
                         "the SI part: continuous, two columns, in Word's element order, same header")
        with zipfile.ZipFile(existing) as z:
            self.assertEqual(z.read("word/header1.xml").decode(), "<w:hdr " + m.W_NS +
                             "><w:p><w:r><w:t>their header</w:t></w:r></w:p></w:hdr>", "other parts copied unchanged")
        with contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(m.main(args + ["--into", existing]), 0)
        xml, paragraphs = self.word_paragraphs(existing)
        self.assertEqual([p for p in paragraphs if p[:1].isdigit()][5:], ["1. NHCH3", "2. x", "3. second CH3+", "4. t", "5. [MOL]+"],
                         "numbered from 1 again")
        self.assertEqual(xml.count("<w:sectPr"), 2, "already two columns at the end: no new section")
        ids = re.findall(r'<w:bookmarkStart w:id="(\d+)" w:name="([^"]+)"', xml)
        self.assertEqual(len(ids), 2, "one hidden bookmark per run on the highlighted entry")
        self.assertEqual(len({i for i, _ in ids}), 2, "added twice: bookmark ids never clash")
        self.assertEqual(len({n for _, n in ids}), 2)

        with contextlib.redirect_stdout(io.StringIO()) as shown:
            self.assertEqual(m.main(args + ["--into", os.path.join(self.tmp.name, "gone.docx")]), 6)
        self.assertIn("Nothing was added. Word file not found", shown.getvalue())
        if os.name == "nt":                          # held without sharing, as Word holds an open document
            with open(existing, "rb") as fh:
                before = fh.read()
            k32 = ctypes.windll.kernel32
            k32.CreateFileW.restype = ctypes.c_void_p
            handle = k32.CreateFileW(existing, 0x80000000, 1, None, 3, 0, None)   # read, share read only
            try:
                with contextlib.redirect_stdout(io.StringIO()) as shown:
                    self.assertEqual(m.main(args + ["--into", existing]), 6)
            finally:
                k32.CloseHandle(ctypes.c_void_p(handle))
            self.assertIn("paper SI.docx is open (in Word?)", shown.getvalue())
            with open(existing, "rb") as fh:
                self.assertEqual(fh.read(), before, "left exactly as it was")
            self.assertFalse(os.path.exists(existing + ".si_tmp"))

    def test_word_file_end_to_end(self):
        import contextlib
        import io
        import re
        import zipfile
        import openpyxl
        from openpyxl.styles import Font
        import make_si_tables
        logs = os.path.join(self.tmp.name, "logs")
        for name in ("p", "q", "r", "t"):
            self.write(os.path.join("logs", name + ".log"), self.full_log())
        self.write(os.path.join("logs", "bad.log"), self.full_log(ending=" Error termination\n"))
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "HA"
        for r, row in enumerate(TEMPLATE_ROWS, 1):
            for c, v in enumerate(row, 1):
                ws.cell(r, c, v)
        rows = [("p", "•NHCH3", "1. si"), ("bad", "x", "3. si"), ("q", "second CH3+", "2. si"), ("red", "y", "4. si"),
                ("e", "z", "5. energy"), ("nonum", "w", "si"), ("t", None, "1. si"), ("r", "[MOL]+", "2. si")]
        for r, (name, title, note) in enumerate(rows, 4):
            ws.cell(r, 1, name), ws.cell(r, 2, title), ws.cell(r, 3, note)
        ws["A7"].font = Font(color="FFFF0000")
        book = os.path.join(self.tmp.name, "w.xlsx")
        wb.save(book)
        args = ["--workbook", book, "--sheet", "HA", "--logs", logs, "--no-cache", "--no-page-numbers",
                "--report", os.path.join(self.tmp.name, "r.txt")]
        with contextlib.redirect_stdout(io.StringIO()) as shown:
            self.assertEqual(make_si_tables.main(args), 0)
            self.assertEqual(make_si_tables.main(args), 0)
        out = os.path.join(self.tmp.name, "HA_SI.docx")
        self.assertTrue(os.path.exists(os.path.join(self.tmp.name, "HA_SI_2.docx")), "an existing file is never replaced")
        with zipfile.ZipFile(out) as z:
            xml = z.read("word/document.xml").decode("utf-8")
            self.assertIn('w:num="2"', xml)
            self.assertIn(">S<", z.read("word/header1.xml").decode("utf-8"))
        paragraphs = ["".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", p)) for p in re.findall(r"<w:p>.*?</w:p>", xml)]
        titles = [p for p in paragraphs if re.match(r"\d+\. ", p)]
        self.assertEqual(titles, ["1. NHCH3", "2. x", "3. second CH3+", "4. t", "5. [MOL]+"],
                         "row order, numbered 1..N; red, energy and log-less rows left out (the dot is a Symbol "
                         "character, not text)")
        self.assertIn('<w:sym w:font="Symbol" w:char="F0B7"/>', xml)
        entries = re.split(r"(?=<w:p><w:pPr><w:keepNext/>)", xml)[1:]
        self.assertEqual(len(entries), 5, "every title is kept with its next line")
        self.assertEqual(["w:highlight" in e for e in entries], [False, True, False, False, False],
                         "bad.log didn't finish normally but has its numbers: kept and highlighted")
        self.assertEqual(entries[1].count('<w:highlight w:val="yellow"/>'), entries[1].count("<w:r>") +
                         entries[1].count("<w:pPr>") - 3, "the whole entry is highlighted, not the blank lines")
        self.assertIn('w:name="_LabToolsSI_', entries[1])
        self.assertEqual(paragraphs[1:4], ["C1     -0.588737     1.268541     0.024540",
                                           "O2      1.000000    -2.000000     0.500000",
                                           "H3     12.345678     0.000001    -0.100000"])
        self.assertEqual(paragraphs[4:6], ["", "Zero-point correction= 0.205985"])
        self.assertIn('<w:vertAlign w:val="subscript"/></w:rPr><w:t xml:space="preserve">3</w:t>', xml)
        popup = shown.getvalue().replace(chr(0x2007), " ")
        for line in ("   5  structures written", "   1  of them HIGHLIGHTED in Word", "   2  left out - red name",
                     "   1  without a description in column B", "Pages of the highlighted entries: not counted"):
            self.assertIn(line, popup)
        with open(os.path.join(self.tmp.name, "r.txt"), encoding="utf-8") as fh:
            text = fh.read()
        self.assertIn("  2. row 5: bad  (did not terminate normally)  -  page not counted", text)
        self.assertIn("row 7: red  (file name in red)", text)
        self.assertIn("row 9: nonum  (no matching .log file)", text, "an si row without a number is in, like any other")
        self.assertIn("  4. row 10: t", text)


class ApInputTests(unittest.TestCase):
    """Triplet inputs for approximate spin projection (ap_input.py, make_ap_inputs.py)."""

    def setUp(self):
        import tempfile
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)

    def write(self, name, text):
        path = os.path.join(self.tmp.name, name)
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path, "w") as fh:
            fh.write(text)
        return path

    def test_input_text_has_the_lab_format(self):
        from ap_input import input_text
        from orca_input import read_geometry
        g = read_geometry(self.write("a.log", synthetic_opt_log()))
        self.assertEqual(input_text(g), "\r\n".join([
            "%nprocshared=60", "%mem=60GB", "# uwb97xd/6-31+g(d,p) sp", "", "Title Card Required", "",
            "1 3",                                          # the structure's charge, multiplicity 3
            "C        -0.588737        1.268541        0.024540",
            "O         1.000000       -2.000000        0.500000",
            "H        12.345678        0.000001       -0.100000",
            "", ""]))
        self.assertTrue(input_text(g, 24, "8GB").startswith("%nprocshared=24\r\n%mem=8GB\r\n"))

    def test_names_and_memory(self):
        from ap_input import memory_text, structure_name
        self.assertEqual(structure_name(" 1-CH3NH[MOL-H+HN2]_2_1_3 "), "1-CH3NH[MOL-H+HN2]_2")
        self.assertEqual((structure_name("x_1_2"), structure_name("_1_3"), structure_name("AP")), (None, None, None))
        self.assertEqual([memory_text(t)[0] for t in ("60GB", "60", " 32 gb", "4000MB")], ["60GB", "60GB", "32GB", "4000MB"])
        self.assertIsNone(memory_text("lots")[0])
        self.assertIsNone(memory_text("0GB")[0])

    def test_ap_rows_end_to_end_never_replacing_inputs(self):
        import contextlib
        import io
        import openpyxl
        import make_ap_inputs
        logs = os.path.join(self.tmp.name, "logs")
        self.write(os.path.join("logs", "by_N1", "a[MOL].log"), synthetic_opt_log())
        self.write(os.path.join("logs", "b.log"), synthetic_opt_log())
        self.write(os.path.join("logs", "doublet.log"), synthetic_opt_log(archive=" 1\\1\\GINC\\FOpt\\\\#opt\\\\t\\\\0,2\\C,0\\@\n"))
        self.write(os.path.join("logs", "bad.log"), synthetic_opt_log(ending=" Error termination\n"))
        out = os.path.join(self.tmp.name, "AP_1_1_26")
        kept = self.write(os.path.join("AP_1_1_26", "b_1_3.gjf"), "made by hand")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "HA"
        for r, row in enumerate(TEMPLATE_ROWS, 1):
            for c, v in enumerate(row, 1):
                ws.cell(r, c, v)
        ws["M1"], ws["M2"], ws["N2"] = "final <S**2>", "Before", "After"
        rows = [("a[MOL]", 0.7), ("a[MOL]_1_3", None), ("AP", None), ("b", 0.6), ("b_1_3", None),
                ("doublet", 0.76), ("doublet_1_3", None), ("bad", 0.5), ("bad_1_3", None), ("gone", 0.5),
                ("gone_1_3", None), ("closed", 0), ("closed_1_3", None), ("blank", None), ("blank_1_3", None),
                ("a[MOL]_1_3", None), ("orphan_1_3", None),
                ("rule", 0.6, "3. si"), ("radical", 0.754, "4. si"), ("closed_si", 0, "5. si"), ("dup", 0.8, "dup.")]
        for r, (name, s2, *note) in enumerate(rows, 4):
            ws.cell(r, 1, name)
            ws.cell(r, 13, s2)
            ws.cell(r, 3, note[0] if note else None)
        for name in ("closed", "blank", "rule", "closed_si", "dup"):
            self.write(os.path.join("logs", name + ".log"), synthetic_opt_log())
        self.write(os.path.join("logs", "radical.log"), synthetic_opt_log(archive=" 1\\1\\GINC\\FOpt\\\\#opt\\\\t\\\\0,2\\C,0\\@\n"))
        book = os.path.join(self.tmp.name, "w.xlsx")
        wb.save(book)
        report = os.path.join(self.tmp.name, "r.txt")
        with contextlib.redirect_stdout(io.StringIO()) as shown:
            code = make_ap_inputs.main(["--workbook", book, "--sheet", "HA", "--logs", logs, "--ap-folder", out,
                                        "--report", report, "--nprocs", "24", "--mem", "8gb"])
        self.assertEqual(code, 0)
        self.assertEqual(sorted(os.listdir(out)), ["a[MOL]_1_3.gjf", "b_1_3.gjf", "rule_1_3.gjf"],
                         "rule: si + S**2 > 0 + singlet, no _1_3 row needed; not the doublet, S**2 0 or a dup. row")
        with open(os.path.join(out, "a[MOL]_1_3.gjf"), "rb") as fh:
            self.assertTrue(fh.read().startswith(b"%nprocshared=24\r\n%mem=8GB\r\n"))
        with open(kept) as fh:
            self.assertEqual(fh.read(), "made by hand", "an existing input is never replaced")
        with open(report, encoding="utf-8") as fh:
            text = fh.read()
        popup = shown.getvalue().replace(chr(0x2007), " ")
        self.assertIn("(11 structures: 9 with a _1_3 row, 2 si rows with S**2 before > 0 without one)", popup)
        self.assertIn("row 22: radical_1_3  ->  multiplicity 2", text)
        for line in ("   2  written", "   1  already exist (left unchanged)",
                     "   1  not needed - not a singlet (e.g. a doublet radical)",
                     "   2  not needed - the structure's S**2 before is 0 or blank",
                     "   1  skipped - the same name is on an earlier row",
                     "   1  skipped - no matching structure .log file (or several)",
                     "   1  skipped - job did not finish normally (no Normal termination)"):
            self.assertIn(line, popup)
        self.assertIn("row 10: doublet_1_3  ->  the structure is not a singlet (multiplicity 2)", text)
        self.assertIn("row 16: closed_1_3  ->  S**2 before on row 15 is 0", text)
        self.assertIn("row 18: blank_1_3  ->  S**2 before on row 17 is blank", text)
        self.assertIn("row 19: a[MOL]_1_3  ->  same name as row 5", text)
        self.assertIn("row 14: gone_1_3  ->  gone.log: no matching .log file", text)
        self.assertIn("row 20: orphan_1_3  ->  no row named orphan above it", text)

    def test_single_point_reader(self):
        from gaussian_parser import parse_single_point
        sp = (" #p uwb97xd/6-31+g(d,p) sp\n SCF Done:  E(UwB97XD) =  -500.620585028     A.U. after   23 cycles\n"
              " S**2 before annihilation     2.0260,   after     2.0003\n")
        ok = parse_single_point(self.write("t.log", sp + " Normal termination of Gaussian 16\n"))
        self.assertEqual((ok.error, ok.values), (None, {"ele": -500.620585028, "s2_before": 2.026, "s2_after": 2.0003}))
        self.assertEqual(parse_single_point(self.write("u.log", sp + " Error termination\n")).error, "did not terminate normally")
        self.assertIn("no S**2", parse_single_point(self.write("v.log", sp.split(" S**2")[0] + "\n Normal termination\n")).error)

    SP = (" SCF Done:  E(UwB97XD) =  -500.620585028     A.U.\n S**2 before annihilation     2.0260,   after     2.0003\n"
          " Normal termination of Gaussian 16\n")
    LETTERS = {"ele": "D", "scaled_h298k": "J", "scaled_thermal": "L", "dh298k": "N", "s2_before": "O", "s2_after": "P"}

    def test_triplet_and_ap_rows_are_filled_like_the_lab_does(self):
        from ap_fill import ApReport, plan_ap
        from log_index import build_file_index
        for name in ("s", "u", "q"):
            self.write(os.path.join("ap", name + "_1_3.log"), self.SP)
        names = [(255, "s"), (256, "s_1_3"), (257, "AP"), (260, "u"), (261, "u_1_3"), (262, "x"), (263, "w_1_3"),
                 (264, "AP"), (269, "v"), (270, "v_1_3"), (280, "closed"), (281, "closed_1_3"),
                 (290, "q"), (291, "q_1_3"), (292, "AP_SET_B_N1_precursor")]
        existing = {(255, "s2_before"): 0.6993, (260, "s2_before"): 0.7, (269, "s2_before"): 0.5,
                    (280, "s2_before"): 0, (290, "s2_before"): 0.6}
        report = ApReport()
        writes = plan_ap(names, existing, self.LETTERS, build_file_index(os.path.join(self.tmp.name, "ap"))[".log"],
                         False, report, ref=11)
        self.assertEqual({f: writes[f].get(256) for f in writes},
                         {"ele": -500.620585, "s2_before": 2.026, "s2_after": 2.0003, "scaled_h298k": "=D256+L255",
                          "dh298k": None})
        self.assertEqual(writes["ele"][257], "=((O256-0)/(O256-O255))*D255-((O255-0)/(O256-O255))*D256")
        self.assertEqual(writes["scaled_h298k"][257], "=((O256-0)/(O256-O255))*J255-((O255-0)/(O256-O255))*J256")
        self.assertEqual(writes["dh298k"][257], "=(J257-$J$11)*27.2116")
        self.assertEqual(writes["ele"][292], "=((O291-0)/(O291-O290))*D290-((O290-0)/(O291-O290))*D291",
                         "an AP row named AP_<label> (SET_B) counts")
        self.assertEqual(report.no_ap_row, [(261, "u_1_3")])
        self.assertEqual(report.failed, [(263, "w_1_3", "no row named w above it")])
        self.assertEqual(report.waiting, [(270, "v_1_3")], "no _1_3.log yet")
        self.assertEqual(report.not_needed, [(281, "closed_1_3")], "S**2 before is 0: no AP")
        self.assertEqual((report.triplets, report.filled), (6, 3))

    def test_rewrite_fixes_wrong_formulas_and_keeps_more_precise_energies(self):
        from ap_fill import ApReport, plan_ap
        from log_index import build_file_index
        self.write(os.path.join("ap", "s_1_3.log"), self.SP)
        names = [(391, "s"), (392, "s_1_3"), (393, "AP")]
        wrong = "=((O393-0)/(O393-O392))*D391-((O392-0)/(O393-O392))*D392"         # the formula, one row off
        existing = {(391, "s2_before"): 0.6958, (392, "ele"): -500.6205845, (392, "s2_before"): 2.026,
                    (392, "s2_after"): 2.0003, (392, "scaled_h298k"): "=D392+L391", (393, "ele"): wrong}
        logs = build_file_index(os.path.join(self.tmp.name, "ap"))[".log"]
        report = ApReport()
        self.assertEqual(plan_ap(names, existing, self.LETTERS, logs, False, report).get("ele", {}), {},
                         "only empty cells: the wrong formula is kept")
        self.assertEqual(report.out_of_date, [], "-500.6205845 typed vs -500.620585 from the log: the same energy")
        report = ApReport(overwrite=True)
        writes = plan_ap(names, existing, self.LETTERS, logs, True, report)
        self.assertEqual(writes["ele"], {393: "=((O392-0)/(O392-O391))*D391-((O391-0)/(O392-O391))*D392"},
                         "the 7-decimal energy is not rewritten")
        self.assertEqual([(c["row"], c["letter"]) for c in report.overwrite_changes], [(393, "D")])

    def test_rows_are_added_for_si_singlets_with_spin_contamination(self):
        from ap_fill import ApReport, rows_to_add
        from log_index import build_file_index
        logs = os.path.join(self.tmp.name, "logs")
        for name in ("need", "has", "zero", "red", "notsi"):
            self.write(os.path.join("logs", name + ".log"), synthetic_opt_log())
        self.write(os.path.join("logs", "radical.log"), synthetic_opt_log(archive=" 1\\1\\GINC\\FOpt\\\\#opt\\\\t\\\\0,2\\C,0\\@\n"))
        names = [(10, "need"), (11, "has"), (12, "has_1_3"), (13, "AP"), (14, "zero"), (15, "radical"), (16, "red"),
                 (17, "notsi"), (18, "nolog")]
        notes = {r: "1. si" for r, _ in names}
        notes[17] = "dup."
        s2 = {10: 0.7, 11: 0.7, 14: 0, 15: 0.754, 16: 0.7, 17: 0.7, 18: 0.7}
        report = ApReport()
        added = rows_to_add(names, notes, {16}, s2, build_file_index(logs)[".log"], report)
        self.assertEqual(added, [(10, "need")], "not: already has rows, S**2 0, a doublet, red, not si, no log")
        self.assertEqual(report.not_inserted, [(18, "nolog", "nolog.log: no matching .log file")])

    def test_triplet_rows_without_an_ap_row_below_are_found(self):
        from ap_fill import missing_ap_rows
        names = [(52, "s"), (53, "s_1_3"), (54, None), (55, "t"), (56, " t_1_3 "), (57, "AP"), (58, "u"),
                 (59, "u_1_3"), (60, "next"), (61, "q"), (62, "q_1_3"), (63, "AP_SET_B_N1_precursor"), (64, "w_1_3")]
        self.assertEqual(missing_ap_rows(names), [(53, "s_1_3"), (59, "u_1_3"), (64, "w_1_3")],
                         "label cleared, a structure right below, the sheet's last row; AP_<label> counts as AP")

    def test_missing_ap_row_needs_the_workbook_open_in_excel(self):
        import contextlib
        import io
        import openpyxl
        import make_ap_inputs
        logs = os.path.join(self.tmp.name, "logs")
        self.write(os.path.join("logs", "s.log"), synthetic_opt_log())
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "HA"
        for r, row in enumerate(TEMPLATE_ROWS, 1):
            for c, v in enumerate(row, 1):
                ws.cell(r, c, v)
        ws["M1"], ws["M2"], ws["N2"] = "final <S**2>", "Before", "After"
        ws["A4"], ws["C4"], ws["M4"], ws["A5"] = "s", "1. si", 0.7, "s_1_3"     # no AP row under row 5
        book = os.path.join(self.tmp.name, "w.xlsx")
        wb.save(book)
        with contextlib.redirect_stdout(io.StringIO()) as shown:
            code = make_ap_inputs.main(["--workbook", book, "--sheet", "HA", "--logs", logs, "--add-rows", "true",
                                        "--ap-folder", os.path.join(self.tmp.name, "AP"),
                                        "--report", os.path.join(self.tmp.name, "r.txt")])
        self.assertEqual(code, 0)
        self.assertIn("Yellow rows NOT added: the workbook isn't open in Excel", shown.getvalue())

if __name__ == "__main__":
    unittest.main(verbosity=2)
