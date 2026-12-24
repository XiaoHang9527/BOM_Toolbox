"""Integration coverage for BOM and relationship previews, ranges and DNP handling."""
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch

import openpyxl

from bom_toolbox_core import BOMSwap as swap


class SwapPreviewTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.bom = Path(tmp.name) / "BOM.xlsx"
        self.sub = Path(tmp.name) / "替代关系.xlsx"
        self.bom_var = Mock(get=Mock(return_value=str(self.bom)))
        self.sub_var = Mock(get=Mock(return_value=str(self.sub)))
        self.preview = Mock()
        self.status = Mock()
        self.error = Mock()
        self.save = Mock()
        self.dialog = Mock()
        self.config = swap.get_builtin_default_config()
        self.merge = Mock(get=Mock(return_value=False))
        self.enterContext(patch.multiple(
            swap, create=True, root=Mock(), _import_selections={},
            progress={}, bom_var=self.bom_var, sub_var=self.sub_var, merge_only_var=self.merge,
            load_config=Mock(return_value=self.config), save_config=self.save,
            update_progress=Mock(), update_status=self.status,
            choose_options=self.preview, show_custom_error=self.error,
            set_output_action_buttons_state=Mock(),
        ))
        self.enterContext(patch.object(swap.filedialog, "askopenfilename", self.dialog))
        self.enterContext(patch.object(swap.tkinter, "messagebox"))

    @staticmethod
    def write(path, rows):
        book = openpyxl.Workbook()
        for row in rows:
            book.active.append(row)
        book.save(path)

    def process(self):
        self.preview.reset_mock()
        swap.process_files()
        self.preview.assert_not_called()
        self.assertFalse(self.error.called, self.error.call_args)
        if swap.last_output_path is None:
            return None
        book = openpyxl.load_workbook(swap.last_output_path)
        try:
            rows = book.active.values
            header = next(rows)
            return [dict(zip(header, row)) for row in rows]
        finally:
            book.close()

    def test_slots_confirm_and_cancel_independently(self):
        old_bom = {"header": 3}
        old_sub = {"header": 9}
        self.dialog.side_effect = [str(self.bom), str(self.sub), str(self.sub), str(self.bom)]
        self.preview.side_effect = [old_bom, old_sub, None, None]
        for _ in range(2):
            swap.select_file(self.bom_var, "xlsx")
            swap.select_file(self.sub_var, "xlsx", is_sub_file=True)
        self.bom_var.set.assert_called_once_with(str(self.bom))
        self.sub_var.set.assert_called_once_with(str(self.sub))
        self.assertEqual(self.config["default_sub_path"], str(self.sub))
        self.assertEqual(self.save.call_count, 2)
        self.assertEqual(self.preview.call_args_list[0].kwargs["required"], ("pn", "reference"))
        self.assertEqual(self.preview.call_args_list[1].kwargs["required"], ("pn", "attribute"))
        self.assertEqual(swap._options_for("bom", self.bom), old_bom)
        self.assertEqual(swap._options_for("sub", self.sub), old_sub)
        self.assertIsNone(swap._options_for("bom", self.sub))
        self.assertIsNone(swap._options_for("sub", self.bom))

    def test_selected_indices_reach_processing_without_second_preview(self):
        self.write(self.bom, [["内部编码", "放置位置"], ["A", "C1-C3"]])
        self.write(self.sub, [["关系编号", "编码"], ["G", "A"], ["G", "B"]])
        self.dialog.side_effect = [str(self.bom), str(self.sub)]
        self.preview.side_effect = [
            {"sheet": "Sheet", "header": 1, "columns": {"pn": 0, "reference": 1}},
            {"sheet": "Sheet", "header": 1, "columns": {"pn": 1, "attribute": 0}},
        ]
        swap.select_file(self.bom_var, "xlsx")
        swap.select_file(self.sub_var, "xlsx", is_sub_file=True)
        rows = self.process()
        self.assertEqual([r["内部编码"] for r in rows], ["A", "B"])
        self.assertEqual([r["Quantity"] for r in rows], [3, 3])
        self.assertTrue(all(row["放置位置"] == "C1,C2,C3" for row in rows))

    def test_dnp_original_row_numbers_survive_sorting_and_merging(self):
        self.write(self.bom, [["Item", "PN", "Reference", "Quantity", "贴装状态"],
                              [3, "A", "R4", 1, ""], [], [1, "A", "R8-R9", 0, "DNP"],
                              [2, "A", "R1-R3", 3, ""], [4, "A", "R5", 8, "不贴装"]])
        self.write(self.sub, [["PN", "attribute"], ["A", "G"], ["B", "G"]])
        rows = self.process()
        self.assertEqual([(r["PN"], r["Reference"], r["Quantity"], r["贴装状态"]) for r in rows],
                         [("A", "R8,R9", 0, "DNP"), ("A", "R1,R2,R3,R4", 4, None),
                          ("B", "R1,R2,R3,R4", 4, None), ("A", "R5", 8, "不贴装")])
        status = self.status.call_args.args[0]
        self.assertIn("不贴装 2 行，共 3 个位号", status)
        self.assertIn("处理后装配位号数: 4个", status)

    def test_custom_nc_only_excluded_when_explicitly_selected(self):
        self.write(self.bom, [["PN", "Reference", "Quantity", "说明"],
                              ["A", "R1", 0, "NC"], ["A", "R2", 0, "NC"]])
        self.merge.get.return_value = True
        self.assertEqual(self.process()[0]["Quantity"], 2)
        self.dialog.return_value = str(self.bom)
        self.preview.return_value = {"sheet": "Sheet", "header": 1, "dnp_column": 3, "dnp_tokens": ["NC"]}
        swap.select_file(self.bom_var, "xlsx")
        self.assertIsNone(self.process())
        self.assertIn("不贴装 2 行", self.status.call_args.args[0])

    def test_all_dnp_rows_remain_intact_without_replacements(self):
        self.write(self.bom, [["PN", "Reference", "Quantity", "装配状态"],
                              ["0012", "D1", 0, "DNI"], ["0012", "D2", 9, "DNI"]])
        self.write(self.sub, [["PN", "attribute"], ["0012", "G"], ["B", "G"]])
        rows = self.process()
        self.assertEqual([r["PN"] for r in rows], ["0012", "0012"])
        self.assertEqual([r["Quantity"] for r in rows], [0, 9])
        self.assertEqual([r["装配状态"] for r in rows], ["DNI", "DNI"])
        self.assertIn("处理后装配位号数: 0个", self.status.call_args.args[0])


    def test_ignored_fields_are_not_reused_for_output(self):
        self.write(self.bom, [["PN", "Reference", "Quantity"], ["A", "C1-C2", 77]])
        self.write(self.sub, [["PN", "attribute", "ManufacturerPN"], ["A", "G", "x"], ["B", "G", "y"]])
        self.dialog.side_effect = [str(self.bom), str(self.sub)]
        self.preview.side_effect = [
            {"sheet": "Sheet", "header": 1, "columns": {"pn": 0, "reference": 1}},
            {"sheet": "Sheet", "header": 1, "columns": {"pn": 0, "attribute": 1}},
        ]
        swap.select_file(self.bom_var, "xlsx")
        swap.select_file(self.sub_var, "xlsx", is_sub_file=True)
        rows = self.process()
        self.assertIn(77, rows[0].values())
        self.assertEqual([row["Quantity"] for row in rows], [2, 2])
        self.assertNotIn("y", rows[1].values())

    def test_manual_path_override_does_not_reuse_browsed_sheet(self):
        previous = self.bom.with_name("其他项目.xlsx")
        self.dialog.return_value = str(previous)
        self.preview.return_value = {"sheet": "其他工作表", "header": 8}
        swap.select_file(self.bom_var, "xlsx")
        # The mocked entry now returns a different, manually entered path.
        self.write(self.bom, [["PN", "Reference"], ["A", "R2~R3"], ["A", "R4"]])
        self.merge.get.return_value = True
        rows = self.process()
        self.assertEqual(rows[0]["Reference"], "R2,R3,R4")
        self.assertEqual(rows[0]["Quantity"], 3)

    def test_preview_read_error_leaves_old_selection_intact(self):
        self.dialog.side_effect = [str(self.bom), str(self.sub)]
        self.preview.side_effect = [{"header": 3}, ValueError("文件无效")]
        swap.select_file(self.bom_var, "xlsx")
        swap.select_file(self.bom_var, "xlsx")
        self.assertIn("文件无效", self.error.call_args.args[1])
        self.bom_var.set.assert_called_once_with(str(self.bom))
        self.assertEqual(swap._options_for("bom", self.bom), {"header": 3})
        self.assertIsNone(swap._options_for("bom", self.sub))
