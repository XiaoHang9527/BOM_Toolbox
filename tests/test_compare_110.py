"""BOM comparison options, placement rules and refreshed previews."""
import contextlib
import io
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

import openpyxl

from bom_toolbox_core.bom_comparer import BOMComparer, BOMComparerGUI


class AssemblyComparisonTests(unittest.TestCase):
    def setUp(self):
        self.enterContext(contextlib.redirect_stdout(io.StringIO()))
        self.folder = Path(self.enterContext(tempfile.TemporaryDirectory()))
        self.path = self.folder / "两种装配.xlsx"
        self.header = ["Item", "PN", "Ref", "Qty", "贴装状态", "Description", "MPN"]
        self.comparer = BOMComparer()

    def write(self, a, b):
        book = openpyxl.Workbook()
        book.active.title = "A"
        book.create_sheet("B")
        for name, rows in (("A", a), ("B", b)):
            book[name].append(self.header)
            for row in rows:
                book[name].append(row)
        book.save(self.path)
        book.close()

    def compare(self):
        a, b = [self.comparer.load_bom(self.path, options={"sheet": name}) for name in ("A", "B")]
        report = self.comparer.compare(a, b, is_dataframe=True)
        return a, b, report

    def test_separate_status_and_counts(self):
        self.write([[1, "A", "R01-R03", 3], [2, "B", "C1", 0, "DNP"], [3, "A", "R04", 99, "不贴装"]],
                   [[1, "A", "R01,R02", 2], [2, "B", "C1", 1], [3, "A", "R03,R04", 0, "DNI"]])
        a, b, result = self.compare()
        self.assertEqual(a["Reference"].tolist(), ["R01,R02,R03", "C1", "R04"])
        self.assertEqual(a.attrs["dnp_rows"], [3, 4])
        self.assertEqual(b.attrs["dnp_rows"], [4])
        self.assertIn("工作表「A」", result)
        self.assertIn("工作表「B」", result)
        self.assertIn("基准BOM(A)位号数: 3", result)
        self.assertIn("对比BOM(B)位号数: 3", result)
        self.assertIn("A  填报数量 3 → 2", result)
        self.assertIn("R03  A  贴装 → 不贴装", result)
        self.assertIn("C1  B  不贴装 → 贴装", result)
        n = next(i for i, text in enumerate(result.splitlines(), 1) if "R03  A  贴装" in text)
        self.assertEqual(self.comparer.report_targets[n], "A")

    def test_dnp_only_changes_reference_and_part_number(self):
        self.write([[1, "A", "R1", 0, "DNP"], [2, "B", "C1", 0, "DNP"]],
                   [[1, "C", "R1", 0, "DNP"], [2, "B", "C2", 0, "DNP"]])
        _, _, report = self.compare()
        self.assertIn("基准BOM(A)位号数: 0", report)
        self.assertIn("对比BOM(B)物料数: 0", report)
        self.assertIn("R1  A  不贴装 → 无记录", report)
        self.assertIn("R1  C  无记录 → 不贴装", report)
        self.assertIn("C1  B  不贴装 → 无记录", report)
        self.assertIn("C2  B  无记录 → 不贴装", report)

    def test_same_dnp_and_missing_pn_with_repeated_header(self):
        rows = [[], self.header, [1, "", "", "", "", "说明"], [2, None, "J1", 0, "DNP"]]
        self.write(rows, rows)
        a, _, report = self.compare()
        self.assertEqual(a.attrs["source_rows"], [5])
        self.assertEqual(a.attrs["dnp_rows"], [5])
        self.assertIn("无不贴装差异", report)

    def test_dnp_not_an_alternative(self):
        rows = [["1.1", "A", "C1", 1, "NC"], ["1.2", "B", "C1", 1, "DNP"]]
        self.write(rows, rows[::-1])
        a, _, report = self.compare()
        self.assertEqual(self.comparer.alternative_map, {})
        self.assertEqual(a.attrs["dnp_rows"], [3])
        self.assertIn("基准BOM(A)物料数: 1", report)
        self.assertIn("无不贴装差异", report)

    def test_custom_columns_rules_and_range_opt_out(self):
        self.header = ["业务号", "定位", "状态"]
        self.write([["001", "R1-R3", "NC"]], [["002", "R4-R5", "NC"]])
        options = {"sheet": "B", "header": 1, "columns": {"pn": 0, "reference": 1},
                   "dnp_column": 2, "dnp_tokens": ["NC"], "expand_ranges": False}
        b = self.comparer.load_bom(self.path, options=options)
        self.assertEqual(b["P/N"].tolist(), ["002"])
        self.assertEqual(b["Reference"].tolist(), ["R4-R5"])
        self.assertEqual(b.attrs["dnp_rows"], [2])
        options["dnp_tokens"].clear()
        self.assertEqual(b.attrs["import_options"]["dnp_tokens"], ["NC"])

    def test_dnp_attribute_changes_hide_mpn_on_request(self):
        self.comparer.show_mpn_in_report = False
        self.write([[1, "A", "", 1, "DNP", "1K", "test-123"]],
                   [[1, "A", "", 2, "DNP", "10K", "test-456"]])
        _, _, report = self.compare()
        self.assertIn("不贴装填报数量 1 → 2", report)
        self.assertIn("不贴装描述 1K → 10K", report)
        self.assertIn("按设置隐藏", report)
        self.assertNotIn("test-", report)

    def gui(self):
        app = BOMComparerGUI.__new__(BOMComparerGUI)
        app.comparer, app.root, app.compare_thread = self.comparer, Mock(), None
        app.last_dir = str(self.folder)
        app.update_progress = app.sync_column_widths = Mock()
        app.show_error = self.fail
        app._clear_report = Mock()
        app.bom_a_tree, app.bom_b_tree = Mock(), Mock()
        app.bom_a_tree.get_children.return_value = app.bom_b_tree.get_children.return_value = ()
        app.file_a_entry, app.file_b_entry = Mock(), Mock()
        self.comparer.optimize_column_widths = Mock()
        self.enterContext(patch("bom_toolbox_core.bom_comparer.tk_font.Font",
                                return_value=Mock(measure=lambda text: len(text) * 10)))
        return app

    def test_gui_separate_sides_reuse_only_for_same_file(self):
        app = self.gui()
        self.write([[1, "A", "C1", 1]], [[1, "B", "R1", 0, "DNP"]])
        app._load_preview("a", self.path, {"sheet": "A"})
        app._load_preview("b", self.path, {"sheet": "B"})
        self.assertEqual(app.bom_b_tree.insert.call_args.kwargs["values"][0], "不贴装")
        self.write([[1, "X", "C2", 1]], [[1, "Y", "R2", 0, "DNP"]])
        a, b = app._refresh_previews(self.path, self.path)
        self.assertEqual((a.iloc[0]["P/N"], b.iloc[0]["P/N"]), ("X", "Y"))
        next_file = self.folder / "替换.csv"
        next_file.write_text("PN,Ref\n新料,C4\n", encoding="utf-8")
        a, b = app._refresh_previews(self.path, next_file)
        self.assertEqual(b["P/N"].tolist(), ["新料"])
        self.assertIsNone(b.attrs["import_options"])
        self.assertEqual(a.attrs["import_options"], {"sheet": "A"})

    def test_gui_cancel_keeps_previous_preview(self):
        app = self.gui()
        self.write([[1, "A", "C1", 1]], [[1, "B", "R1", 0, "DNP"]])
        with patch("bom_toolbox_core.bom_comparer.filedialog.askopenfilename", return_value=str(self.path)), \
             patch("bom_toolbox_core.import_preview.choose_options", side_effect=[{"sheet": "A"}, None]) as options:
            app.select_file_a()
            original = app.comparer.bom_a
            app.select_file_a()
            self.assertIs(app.comparer.bom_a, original)
            self.assertEqual(app._clear_report.call_count, 1)
            self.assertIn("pn", options.call_args.args[2])


    def test_changed_header_old_mapping_fails_before_replacing_preview(self):
        app = self.gui()
        self.write([[1, "A", "R1", 1]], [[1, "B", "R2", 1]])
        app._load_preview("a", self.path, {"sheet": "A", "header": 1, "labels": list(self.header),
                                          "columns": {"pn": 1, "reference": 2}, "dnp_column": 4})
        before = self.comparer.bom_a
        self.header = ["Item", "Ref", "PN", "Qty", "贴装状态", "Description", "MPN"]
        self.write([[1, "C1", "C", 1]], [[1, "C2", "D", 1]])
        with self.assertRaisesRegex(ValueError, "重新选择"):
            app._load_preview("a", self.path)
        self.assertIs(before, self.comparer.bom_a)
        self.assertEqual(app._clear_report.call_count, 1)
