"""Run with python -m unittest discover -s tests -v. All workbooks are synthetic."""
import contextlib
import io
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch
from zipfile import ZipFile

import openpyxl
from bom_toolbox_core import BOMSwap as swap
from bom_toolbox_core.BOM_Checker import BOMCheckerApp
from bom_toolbox_core.bom_comparer import BOMComparer
from bom_toolbox_core.bom_excel_compat import read_table


class ImportTests(unittest.TestCase):
    def setUp(self):
        stack = contextlib.ExitStack()
        self.addCleanup(stack.close)
        self.folder = Path(stack.enter_context(tempfile.TemporaryDirectory()))
        stack.enter_context(contextlib.redirect_stdout(io.StringIO()))
        self.path = self.folder / "混合 BOM.xlsx"

    def write(self, rows, cover=False):
        book = openpyxl.Workbook()
        if cover:
            book.active.title = "项目说明"
            book.active["A1"] = "说明"
            sheet = book.create_sheet("物料清单")
        else:
            sheet = book.active
        for row in rows:
            sheet.append(row)
        book.save(self.path)
        return book, sheet

    def process(self, sub=None, config=None):
        def variable(value):
            obj = Mock()
            obj.get.return_value = value
            return obj
        error = Mock()
        with patch.multiple(swap, create=True, progress={}, bom_var=variable(str(self.path)),
                            sub_var=variable(str(sub or "")), merge_only_var=variable(sub is None),
                            update_progress=Mock(), update_status=Mock(), show_custom_error=error,
                            load_config=Mock(return_value=config or swap.get_builtin_default_config()),
                            set_output_action_buttons_state=Mock()), patch.object(swap.tkinter, "messagebox"):
            swap.process_files()
            self.assertFalse(error.called, error.call_args)
            return swap.last_output_path

    def test_second_sheet_title_and_extra_column(self):
        self.write([["项目标题"], [], ["制造商料号", " P／N ", "Ref\nDes", 2024],
                    ["009", "0012", "R1，R2；R3", 5]], cover=True)
        data = BOMComparer().load_bom(self.path)
        self.assertEqual(data.loc[0, "P/N"], "0012")
        self.assertEqual(data.loc[0, "MPN"], "009")
        self.assertEqual(data.loc[0, "Reference"], "R1,R2,R3")
        self.assertEqual(data.attrs["location"], "工作表「物料清单」第 3 行")

    def test_active_sheet_and_preserved_cover(self):
        book, sheet = self.write([["标题"], ["Item", "PN", "Reference"], ["A.1", "0012", "R1"],
                                  ["A.2", "0012", "R2"]], cover=True)
        sheet.merge_cells("A1:C1")
        book.active = sheet
        book.save(self.path)
        before = self.path.read_bytes()
        result = openpyxl.load_workbook(self.process())
        self.assertEqual(result["项目说明"]["A1"].value, "说明")
        self.assertEqual(result.active.title, "物料清单")
        self.assertIn("A1:C1", result.active.merged_cells)
        self.assertEqual(list(result.active.values)[2], ("1", "0012", "R1,R2", 2))
        result.close()
        self.assertEqual(self.path.read_bytes(), before)

    def test_ambiguous_sheets_and_active(self):
        book, sheet = self.write([["PN", "Ref"], ["A", "C1"]], cover=True)
        other = book.copy_worksheet(sheet)
        other["A2"] = "B"
        book.save(self.path)
        with self.assertRaisesRegex(ValueError, "多张表"):
            read_table(self.path, {})
        book.active = other
        book.save(self.path)
        self.assertEqual(read_table(self.path, {}).data.iloc[0, 0], "B")

    def test_empty_pn_never_merges(self):
        self.write([["PN", "位号"], ["", "X1"], ["", "X2"], ["001", "C1"], ["1", "C2"]])
        self.assertIsNone(self.process())
        self.assertFalse(list(self.folder.glob("*合并.xlsx")))

    def test_different_relation_headers_and_blank_groups(self):
        self.write([["PN", "位号"], [123, "C1；C2"], ["B", "R1"]])
        sub = self.folder / "关系表.csv"
        sub.write_text("替代关系表\n内部编码,分组,制造商料号\n123,A,001\n0002,A,002\nB,,B1\nD,,D1\n",
                       encoding="gbk")
        config = swap.get_builtin_default_config()
        config["sub_header_mapping"].update(pn="内部编码", attribute="分组")
        result = read_table(self.process(sub, config), {})
        self.assertEqual(result.data["PN"].tolist(), ["123", "0002", "B"])
        self.assertEqual(result.data["ManufacturerPN"].tolist()[1], "002")
        self.assertEqual(result.data["Quantity"].tolist(), [2, 2, 1])
        self.assertEqual(config["bom_header_mapping"]["reference"], "Reference")

    def test_checker_annotation_uses_mapped_sheet(self):
        self.write([["说明"], ["厂商料号", "物料编码(P/N)", "位号", "数量"],
                    ["M1", "001", "C1、C2", 3]], cover=True)
        checker = BOMCheckerApp.__new__(BOMCheckerApp)
        checker._BOMCheckerApp__init_default_mapping()
        checker.bom_path = str(self.path)
        checker._update_status = checker._update_result_text = checker._display_validation_results = Mock()
        checker._show_error = self.fail
        self.assertTrue(checker.parse_bom())
        self.assertEqual(set(checker.ref_list), {"C1", "C2"})
        self.assertEqual(checker._annotation_info()["C2"]["MfrPN"], "M1")
        self.assertEqual(checker._annotation_info()["C2"]["PN"], "001")
        self.assertEqual(len(checker.validation_results["quantity_mismatch"]), 1)

    def test_csv_encodings_and_separator(self):
        file = self.folder / "表.csv"
        for encoding in ("utf-8-sig", "gbk", "utf-16"):
            for sep in (",", ";", "\t", "|"):
                with self.subTest(encoding=encoding, sep=sep):
                    file.write_text(f'项目\n物料编号{sep}位号\nNA{sep}"R1,R2,R3"\n0001{sep}C1',
                                    encoding=encoding)
                    table = read_table(file, {})
                    self.assertEqual(table.data["物料编号"].tolist(), ["NA", "0001"])
                    self.assertEqual(table.header, 2)

    def test_bad_csv_not_truncated(self):
        file = self.folder / "表.csv"
        file.write_text("PN,Ref\nA,C1,C2", encoding="utf-8")
        with self.assertRaisesRegex(ValueError, "第 2 条"):
            read_table(file, {})

    def test_error_messages(self):
        for name, raw, expected in [("空.xlsx", b"", "为空"), ("~$test.xlsx", b"x", "临时"),
                                    ("坏.xlsx", b"PKinvalid", "损坏"), ("假.xls", b"<html>", "另存")]:
            with self.subTest(file=name):
                file = self.folder / name
                file.write_bytes(raw)
                with self.assertRaisesRegex(ValueError, expected):
                    BOMComparer().load_bom(file)

    def test_ambiguous_or_missing_column(self):
        for header, reason in [(["PN", "P/N", "Reference"], "重复"),
                               (["Manufacturer P/N", "Ref"], "缺少必需列 PN"),
                               (["PN", "Reference"], "没有数据")]:
            self.write([header])
            with self.assertRaisesRegex(ValueError, reason):
                BOMComparer().load_bom(self.path)

    def test_formula_and_error_cells(self):
        for value, reason in [("=1+2", "重新计算"), ("#REF!", "#REF!")]:
            self.write([["PN", "Reference"], ["A", "C1"], [value, "C2"]])
            with self.assertRaisesRegex(ValueError, "第 3 行.*" + reason):
                read_table(self.path, {})

    def test_formula_cache_and_bad_dimension(self):
        self.write([["PN", "Reference"], ["=1+2", "C2"], ["0004", "C3"]])
        with ZipFile(self.path) as z:
            parts = {name: z.read(name) for name in z.namelist()}
        key = "xl/worksheets/sheet1.xml"
        parts[key] = parts[key].replace(b"<v />", b"<v></v>").replace(b"<v/>", b"<v></v>").replace(b"<v></v>", b"<v>3</v>").replace(b"A1:B3", b"A1:A1")
        with ZipFile(self.path, "w") as z:
            for name, value in parts.items():
                z.writestr(name, value)
        self.assertEqual(read_table(self.path, {}).data["PN"].tolist(), ["3", "0004"])

    def test_zero_mask_and_mislabeled_excel(self):
        book, sheet = self.write([["PN", "Ref"], [12, "U1"], ["0003", "U2"]])
        sheet["A2"].number_format = "0000"
        file = self.folder / "改名.xls"
        book.save(file)
        self.assertEqual(read_table(file, {}).data["PN"].tolist(), ["0012", "0003"])

    def test_old_excel(self):
        try:
            import xlwt
        except ImportError:
            self.skipTest("Install xlwt to generate a real BIFF fixture")
        book = xlwt.Workbook()
        sheet = book.add_sheet("物料")
        for r, row in enumerate([["PN", "位号"], ["0012", "R1"], ["0012", "R2"]]):
            for c, v in enumerate(row):
                sheet.write(r, c, v)
        self.path = self.folder / "老表.xls"
        book.save(str(self.path))
        self.assertEqual(read_table(self.process(), {}).data["位号"].tolist(), ["R1,R2"])

    def test_replacing_bom_drops_inferred_alternatives(self):
        self.write([["Item", "PN", "Reference"], ["1.1", "A", "R1"], ["1.2", "B", "R1"]])
        compare = BOMComparer()
        old = compare.load_bom(self.path)
        self.write([["PN", "Reference"], ["A", "R1"]])
        new = compare.load_bom(self.path)
        compare.compare(old, new, is_dataframe=True)
        self.assertIn("B", compare.alternative_map)
        compare.compare(new, new, is_dataframe=True)
        self.assertEqual(compare.alternative_map, {})


