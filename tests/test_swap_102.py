"""End-to-end replacement and merge tests. The GUI variables are the only stubs."""
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch

import openpyxl

from bom_toolbox_core import BOMSwap as swap


class SwapTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.folder = Path(tmp.name)
        self.bom = self.folder / "测试.xlsx"
        self.sub = self.folder / "关系表.xlsx"

    def write(self, rows, *, relation=False):
        book = openpyxl.Workbook()
        for row in rows:
            book.active.append(row)
        book.save(self.sub if relation else self.bom)

    def process(self, *, merge=True, error=None):
        self.messages = Mock()
        self.status = Mock()
        failed = Mock()
        source = self.bom.read_bytes()
        with patch.multiple(
            swap, create=True,
            progress={}, bom_var=Mock(get=Mock(return_value=str(self.bom))),
            sub_var=Mock(get=Mock(return_value=str(self.sub))),
            merge_only_var=Mock(get=Mock(return_value=merge)),
            load_config=swap.get_builtin_default_config, update_status=self.status,
            update_progress=Mock(), show_custom_error=failed, set_output_action_buttons_state=Mock(),
        ), patch.object(swap.tkinter, "messagebox", self.messages), patch.object(swap.logging, "error"):
            swap.process_files()
        self.assertEqual(self.bom.read_bytes(), source)
        if error:
            self.assertTrue(failed.called)
            self.assertIn(error, failed.call_args.args[1])
            self.assertIsNone(swap.last_output_path)
            return
        self.assertFalse(failed.called, failed.call_args)
        if not swap.last_output_path:
            return
        book = openpyxl.load_workbook(swap.last_output_path)
        try:
            rows = book.active.values
            columns = next(rows)
            return [dict(zip(columns, row)) for row in rows]
        finally:
            book.close()

    def test_keep_non_reference_items_and_quantities_separate(self):
        self.write([["PN", "Reference", "Quantity"], ["A", "R1,R2", 2], ["A", "R2,R3", 2],
                    ["胶水", None, 5], ["胶水", None, 0.75], ["A", None, 9]])
        rows = self.process()
        self.assertEqual([r["Quantity"] for r in rows], [3, 5, 0.75, 9])
        self.assertEqual(rows[0]["Reference"], "R1,R2,R3")
        self.assertIn("合并后总物料行数: 4行", self.status.call_args.args[0])
        self.assertIn("3 行没有位号", self.status.call_args.args[0])

    def test_no_reference_no_implicit_substitution(self):
        self.write([["PN", "Reference", "Quantity"], ["A", None, 5]])
        self.write([["PN", "attribute"], ["A", "g"], ["B", "g"]], relation=True)
        rows = self.process(merge=False)
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["Quantity"], 5)
        self.assertIsNone(rows[0]["Reference"])

    def test_two_primary_pns_in_one_group_are_distinct_assemblies(self):
        self.write([["PN", "Reference", "ManufacturerPN"], ["A", "R1", "M-A"],
                    ["B", "R2", "M-B"], ["A", "R3", "M-A"]])
        self.write([["PN", "attribute"], ["A", "g"], ["B", "g"]], relation=True)
        rows = self.process(merge=False)
        self.assertEqual([(r["Item"], r["PN"], r["Reference"], r["Quantity"], r["操作类型"]) for r in rows],
                         [("1.1", "A", "R1,R3", 2, "保留"), ("1.2", "B", "R1,R3", 2, "替代插入"),
                          ("2.1", "B", "R2", 1, "保留"), ("2.2", "A", "R2", 1, "替代插入")])
        self.assertEqual(rows[0]["ManufacturerPN"], "M-A")
        self.assertEqual(rows[2]["ManufacturerPN"], "M-B")

    def test_existing_alternative_sets_survive_other_merges(self):
        self.write([["Item", "PN", "Reference", "Quantity"], ["3.1", "A", "R1", 1], ["3.2", "B", "R1", 1],
                    ["4.1", "A", "C1", 1], ["4.2", "C", "C1", 1], [5, "D", "D1", 1], [6, "D", "D2", 1]])
        rows = self.process()
        self.assertEqual([(r["Item"], r["PN"], r["Reference"]) for r in rows],
                         [("1.1", "A", "R1"), ("1.2", "B", "R1"), ("2.1", "A", "C1"),
                          ("2.2", "C", "C1"), ("3", "D", "D1,D2")])

    def test_conflicting_source_metadata_warns_with_physical_rows(self):
        self.write([["Item", "PN", "Reference", "MPN"], [2, "A", "R1", "X"], [], [1, "A", "R2", "Y"]])
        self.assertIsNone(self.process())
        warning = self.messages.showwarning.call_args.args[1]
        for text in ("属性不同", "4", "2", "A"):
            self.assertIn(text, warning)

    def test_merge_only_matching_variants(self):
        self.write([["PN", "Reference", "MPN"], ["A", "R1", "X"], ["A", "R2", "Y"], ["A", "R3", "X"]])
        rows = self.process()
        self.assertEqual([(r["Reference"], r["MPN"]) for r in rows], [("R1,R3", "X"), ("R2", "Y")])
        self.assertIn("属性不同", self.status.call_args.args[0])

    def test_conflicting_relation_table_does_not_silently_choose_first(self):
        self.write([["PN", "Reference"], ["A", "R1"]])
        self.write([["PN", "attribute", "MPN"], ["A", "g", "X"], ["B", "g", "Y"], ["B", "g", "Z"]],
                   relation=True)
        self.process(merge=False, error="不同物料属性")

    def test_too_many_refs_blocks_before_save_and_keeps_existing_file(self):
        self.write([["PN", "Reference"], ["A", ",".join(f"R{i}" for i in range(3000))],
                    ["A", ",".join(f"R{i}" for i in range(3000, 6000))]])
        target = self.folder / "测试_合并.xlsx"
        target.write_bytes(b"previous output")
        with patch.object(openpyxl.Workbook, "save") as save:
            self.process(error="32767")
            save.assert_not_called()
        self.assertEqual(target.read_bytes(), b"previous output")

    def test_corrupted_export_is_not_published(self):
        self.write([["PN", "Reference", "Quantity", "MPN"], ["0012", "R1", 1, "M1"]])
        self.write([["PN", "attribute", "MPN"], ["0012", "g", "M1"], ["0003", "g", "M2"]], relation=True)
        target = self.folder / "测试_替代料.xlsx"
        target.write_bytes(b"previous output")
        save = openpyxl.Workbook.save
        for name in ("PN", "Reference", "Quantity", "MPN", "Item", "操作类型", "attribute"):
            with self.subTest(name=name):
                def damage(book, path):
                    col = [cell.value for cell in book.active[1]].index(name) + 1
                    book.active.cell(3, col).value = "损坏"
                    save(book, path)

                with patch.object(openpyxl.Workbook, "save", damage):
                    self.process(merge=False, error="回读校验失败")
                self.assertEqual(target.read_bytes(), b"previous output")
                self.assertEqual(set(self.folder.iterdir()), {target, self.bom, self.sub})

