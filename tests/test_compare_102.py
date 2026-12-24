"""Comparison regression tests using disposable local files only."""
import contextlib
import io
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch

import openpyxl

from bom_toolbox_core.bom_comparer import BOMComparer, BOMComparerGUI


class ComparisonTests(unittest.TestCase):
    def setUp(self):
        self.root = Path(self.enterContext(tempfile.TemporaryDirectory()))
        self.enterContext(contextlib.redirect_stdout(io.StringIO()))
        self.comparer = BOMComparer()
        self.paths = [self.root / name for name in ("基准.xlsx", "对比.xlsx")]

    def excel(self, side, rows, header=("Item", "PN", "位号", "数量", "描述", "MPN")):
        book = openpyxl.Workbook()
        book.active.append(header)
        for row in rows:
            book.active.append(row)
        book.save(self.paths[side])
        book.close()

    def compare(self, rows_a, rows_b):
        self.excel(0, rows_a)
        self.excel(1, rows_b)
        return self.comparer.compare(*self.paths)

    def test_single_field_changes(self):
        base = [1, "A", "C1", 1, "100pF", "test"]
        for i, new, label in ((3, 8, "填报数量"), (4, "10pF", "描述"), (5, "test-1", "厂商料号")):
            with self.subTest(field=label):
                edited = base.copy()
                edited[i] = new
                report = self.compare([base], [edited])
                self.assertIn("变更物料: 1个", report)
                self.assertIn("变更位号: 0个", report)
                self.assertIn(label, report)
                self.assertIn(f"{base[i]} → {new}", report)

    def test_hidden_mpn(self):
        self.comparer.show_mpn_in_report = False
        report = self.compare([[1, "A", "C1", 1, "cap", "X-123"]],
                              [[1, "A", "C1", 1, "cap", "X-124"]])
        self.assertNotIn("X-12", report)
        self.assertIn("厂商料号已变更", report)

    def test_consumables_added_removed_and_changed(self):
        report = self.compare([[1, "胶", "", 5], [2, "螺母", "", 10]],
                              [[1, "胶", "", 3], [3, "泡棉", "", 2]])
        self.assertIn("胶  填报数量 5 → 3", report)
        self.assertIn("螺母  无位号  填报数量 10", report)
        self.assertIn("泡棉  无位号  填报数量 2", report)
        self.assertIn("基准BOM(A)位号数: 0", report)
        self.assertIn("新增物料: 1个", report)
        self.assertIn("移除物料: 1个", report)

    def test_alternatives_order_and_set_change(self):
        rows = [["1.1", "A", "R1", 1], ["1.2", "B", "R1", 1]]
        report = self.compare(rows, rows[::-1])
        self.assertIn("变更位号: 0个", report)
        self.assertNotIn("[常规替换]", report)
        self.assertEqual(self.comparer.alternative_map, {"A": ["B"], "B": ["A"]})
        report = self.compare(rows, [rows[0], ["1.2", "C", "R1", 1]])
        self.assertIn("变更位号: 1个", report)
        self.assertIn("A / B → A / C", report)

    def test_ordinary_item_and_distinct_references_are_not_alternatives(self):
        for item1, item2, ref2 in (("1", "1", "R1"), ("1.1", "1.1", "R1"),
                                   ("1.1", "1.2", "R2"), ("A.1", "A.2", "R1"), ("", "", "R1")):
            with self.subTest(item1=item1, item2=item2, ref=ref2):
                rows = [[item1, "A", "R1", 1], [item2, "B", ref2, 1]]
                self.compare(rows, rows[::-1])
                self.assertFalse(self.comparer.alternative_map)

    def test_same_total_transposed_fields(self):
        a = [[1, "A", "C1", 1, "red", "M1"], [2, "A", "C2", 2, "blue", "M2"]]
        b = [[1, "A", "C1", 2, "blue", "M2"], [2, "A", "C2", 1, "red", "M1"]]
        report = self.compare(a, b)
        self.assertIn("A [C1]  填报数量 1 → 2", report)
        self.assertIn("A [C2]  描述 blue → red", report)
        self.assertIn("M1 → M2", report)
        self.assertIn("变更物料: 1个", report)

    def test_counts_separate_and_duplicate_rows_retained(self):
        rows = [[1, "A", "R1", "1.00"]]
        report = self.compare(rows, rows + rows)
        self.assertIn("填报数量 1 → 2", report)
        self.assertIn("变更位号: 0个", report)
        report = self.compare(rows, [[1, "A", "R1;R2", 1]])
        self.assertIn("位号数量 1 → 2", report)
        self.assertNotIn("填报数量 1 → 2", report)
        report = self.compare([[1, "A", "", "0.1"], [2, "A", "", "0.2"]], [[1, "A", "", "0.300"]])
        self.assertIn("变更物料: 0个", report)

    def test_same_name_edit_refreshes_one_side_even_with_same_size_and_time(self):
        paths = [self.root / file for file in ["a.csv", "b.csv"]]
        for path in paths:
            path.write_text("PN,Ref,Qty\nA,R1,1\n", encoding="utf-8")
        gui = BOMComparerGUI.__new__(BOMComparerGUI)
        gui.comparer = self.comparer
        gui.comparer.bom_a, gui.comparer.bom_b = map(gui.comparer.load_bom, paths)
        def load(side, path):
            setattr(gui.comparer, f"bom_{side}", gui.comparer.load_bom(path))
        gui._load_preview = Mock(side_effect=load)
        gui._refresh_previews(*paths)
        gui._load_preview.assert_not_called()
        path = paths[1]
        stat = path.stat()
        path.write_text("PN,Ref,Qty\nA,R1,4\n", encoding="utf-8")
        os.utime(path, ns=(stat.st_atime_ns, stat.st_mtime_ns))
        frames = gui._refresh_previews(*paths)
        gui._load_preview.assert_called_once_with("b", path)
        self.assertIn("填报数量 1 → 4", gui.comparer.compare(*frames, is_dataframe=True))
        path.write_bytes(b"")
        with self.assertRaisesRegex(ValueError, "文件为空"):
            gui._refresh_previews(*paths)

    def test_report_targets_and_excel(self):
        report = self.compare([[1, "PN-001", "C1", 1]], [[1, "PN-001", "C1", 2]])
        line = next(i for i, text in enumerate(report.splitlines(), 1) if "1 → 2" in text)
        self.assertEqual(self.comparer.report_targets[line], "PN-001")
        gui = BOMComparerGUI.__new__(BOMComparerGUI)
        gui.status_var = Mock()
        output = self.root / "差异.xlsx"
        with patch("bom_toolbox_core.bom_comparer.messagebox") as boxes:
            boxes.askyesno.return_value = False
            gui.save_as_excel(str(output), report)
            boxes.showerror.assert_not_called()
        with contextlib.closing(openpyxl.load_workbook(output)) as saved:
            self.assertTrue(any("PN-001  填报数量 1 → 2" in str(row[0]) for row in saved.active.values))


    def test_excel_retains_long_report_and_literal_text(self):
        gui = BOMComparerGUI.__new__(BOMComparerGUI)
        gui.status_var = Mock()
        output = self.root / "超长报告.xlsx"
        payload = "描述" * 19000 + "END"
        with patch("bom_toolbox_core.bom_comparer.messagebox") as boxes:
            boxes.askyesno.return_value = False
            gui.save_as_excel(str(output), "=literal\n\n" + payload)
            boxes.showerror.assert_not_called()
        with contextlib.closing(openpyxl.load_workbook(output)) as saved:
            self.assertEqual(saved.active["A2"].data_type, "s")
            self.assertEqual("".join(r[0] for r in list(saved.active.values)[3:]), payload)

    def test_missing_pn_uses_original_row(self):
        self.excel(0, [[1, "AA", "R1", 1], [], [2, None, "R2", 1]])
        with self.assertRaisesRegex(ValueError, "第 4 行"):
            self.comparer.load_bom(self.paths[0])
