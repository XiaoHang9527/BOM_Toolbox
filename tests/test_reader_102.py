import tempfile
import unittest
from pathlib import Path
import openpyxl

from bom_toolbox_core.bom_excel_compat import read_table
from bom_toolbox_core.BOM_Checker import BOMCheckerApp
from bom_toolbox_core.BOMSwap import get_builtin_default_config
from bom_toolbox_core.bom_comparer import BOMComparer


class ReaderRegression(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.path = Path(tmp.name) / "试验.xlsx"

    def write(self, *rows):
        book = openpyxl.Workbook()
        for row in rows:
            book.active.append(row)
        book.save(self.path)
        return book

    def test_all_tools_use_same_defaults(self):
        checker = BOMCheckerApp.__new__(BOMCheckerApp)
        checker._BOMCheckerApp__init_default_mapping()
        for col1, col2 in (("PN", "Part Number"), ("Material Code", "型号")):
            with self.subTest(headings=(col1, col2)):
                self.write([col2, col1, "Reference", "Number", "Qty"], ["Model", "0012", "R1", 7, 1])
                for m in (get_builtin_default_config()["bom_header_mapping"], checker.bom_header_mapping):
                    table = read_table(self.path, m)
                    self.assertEqual(table.columns["pn"], col1)
                    self.assertEqual(table.columns["item"], "Number")
                    self.assertEqual(table.columns["quantity"], "Qty")
                self.assertEqual(BOMComparer().load_bom(self.path).iloc[0]["P/N"], "0012")

    def test_custom_alias_has_priority(self):
        self.write(["PN", "内部编码", "Ref"], ["A", "B", "C1"])
        for name in ("内部编码", ["PN", "内部编码"]):
            self.assertEqual(read_table(self.path, {"pn": name}).columns["pn"], "内部编码")

    def test_repeated_and_extended_page(self):
        self.write(["PN", "Ref"], ["A", "R1"], [], ["料号", "位号", "数量"],
                   ["B", "R2", 1], ["PN", "Ref", "Qty"], ["C", "R3", 1])
        table = read_table(self.path, {})
        self.assertEqual(table.header, 1)
        self.assertEqual(table.data["PN"].tolist(), ["A", "B", "C"])
        self.assertEqual(table.data.attrs["source_rows"], [2, 5, 7])
        self.assertEqual(table.data.attrs["repeated_headers"], [4, 6])
        self.assertEqual(table.columns["quantity"], "数量")

    def test_bilingual_page_break(self):
        header = ["物料编码(P/N)", "位号", "数量"]
        self.write(header, ["A", "R1", 1], header, ["C", "R2", 1])
        self.assertEqual(read_table(self.path, {}).data.attrs["source_rows"], [2, 4])

    def test_different_layout_has_row_error(self):
        self.write(["PN", "Ref"], ["A", "R1"], ["Ref", "PN"], ["R2", "B"])
        with self.assertRaisesRegex(ValueError, "第 3 行分页表头"):
            read_table(self.path, {})

    def test_blank_active_template(self):
        book = self.write(["PN", "Ref"])
        data = book.create_sheet("有效数据")
        data.append(["PN", "Ref"])
        data.append(["A", "R1"])
        book.save(self.path)
        self.assertEqual(read_table(self.path, {}).sheet, "有效数据")

    def test_large_paginated_csv(self):
        path = self.path.with_suffix(".csv")
        with path.open("w", encoding="gbk") as stream:
            for i in range(10000):
                if i % 200 == 0:
                    stream.write("料号,位号,数量\n")
                stream.write(f"0{i},R{i},1\n")
        table = read_table(path, {})
        self.assertEqual(table.data.shape, (10000, 3))
        self.assertEqual(table.data.iloc[-1, 0], "09999")
        self.assertEqual(table.data.attrs["source_rows"][-1], 10050)

    def test_sub_table_does_not_create_a_false_group(self):
        self.write(["PN", "attribute"], ["A", "X"], ["PN", "attribute"], ["B", "X"])
        self.assertEqual(read_table(self.path, {}, required=("pn", "attribute")).data.PN.tolist(), ["A", "B"])
