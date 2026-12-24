"""Shared import rules, status classification and portable template behavior."""
import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
import openpyxl

from bom_toolbox_core import shared_config
from bom_toolbox_core.bom_excel_compat import read_table, inspect_tables, standardize
from bom_toolbox_core.import_preview import apply_template, make_template, store_template, _templates
from bom_toolbox_core.import_rules import expand


class ImportRulesTests(unittest.TestCase):
    def setUp(self):
        self.folder = Path(self.enterContext(tempfile.TemporaryDirectory()))
        self.path = self.folder / "选择.xlsx"

    def write(self, *rows):
        book = openpyxl.Workbook()
        for row in rows:
            book.active.append(row)
        book.save(self.path)
        book.close()

    def test_ranges_and_zero_padding(self):
        self.assertEqual(expand("R01-R03 C8 ~ C10；FB1～FB2、U1A,J1-2"),
                         "R01,R02,R03 C8,C9,C10；FB1,FB2、U1A,J1-2")

    def test_invalid_or_excessive_range_reports_origin(self):
        for raw in ["R3-R1", "R1-C2", "R1-R10001", "R1-R02"]:
            with self.subTest(raw=raw):
                self.write(["标题"], ["PN", "Ref"], [], ["a", raw])
                with self.assertRaisesRegex(ValueError, "第 4 行"):
                    read_table(self.path, {})
                table = read_table(self.path, {}, options={"expand_ranges": False})
                self.assertEqual(table.data["Ref"][0], raw)

    def test_no_weak_nc_or_free_text_match(self):
        self.write(["PN", "Ref", "贴装状态", "Description"],
                   ["a", "C1", "NC", "DNP"], ["b", "C2", "dnp - 确认", "不贴装"],
                   ["c", "C3", "ＤｎＰ", ""], ["d", "R1-R2", " DNi ", ""])
        table = read_table(self.path, {})
        self.assertEqual(table.data.attrs["dnp_rows"], [4, 5])
        self.assertEqual(table.data.attrs["expanded_rows"], [5])
        table = read_table(self.path, {}, options={"dnp_column": 2, "dnp_tokens": ["NC"]})
        self.assertEqual(table.data.attrs["dnp_rows"], [2])
        self.assertEqual(read_table(self.path, {}, options={"dnp_column": None}).data.attrs["dnp_rows"], [])

    def test_explicit_binary_headers(self):
        for name, dnp in [("是否贴装", [3]), ("DNP", [2])]:
            self.write(["PN", "Ref", name], ["A", "R1", 1], ["B", "R2", 0])
            self.assertEqual(read_table(self.path, {}).data.attrs["dnp_rows"], dnp)

    def test_status_formula_without_cache_fails_closed(self):
        self.write(["PN", "Ref", "DNP"], ["001", "C1", "=1+1"])
        with self.assertRaisesRegex(ValueError, "贴装状态"):
            read_table(self.path, {})

    def test_relation_not_treated_as_assembly(self):
        self.write(["PN", "attribute", "Ref", "贴装"], ["a", "A", "C3-C1", "DNP"])
        table = read_table(self.path, {}, ("pn", "attribute"))
        self.assertNotIn("dnp_rows", table.data.attrs)
        self.assertEqual(table.data["Ref"][0], "C3-C1")

    def test_selected_repeated_fields_and_optional_ignore(self):
        self.write(["PN", "PN", "Reference", "Quantity"], ["bad", "good", "R1", 70])
        options = {"sheet": "Sheet", "header": 1, "columns": {"pn": 1, "reference": 2}}
        raw = read_table(self.path, {}, options=options)
        frame = standardize(raw, {"pn": "PN", "reference": "Reference", "quantity": "Quantity"})
        self.assertEqual(frame.iloc[0]["PN"], "good")
        self.assertNotIn("Quantity", frame)
        self.assertIn(70, frame.iloc[0].to_list())
        self.assertIn("bad", frame.iloc[0].to_list())

    def test_sheet_renamed_or_columns_moved(self):
        self.write(["Ref", "PN"], ["R1", "A"])
        options = {"sheet": "Sheet", "header": 1, "labels": ["PN", "Ref"], "columns": {"pn": 0, "reference": 1}}
        with self.assertRaisesRegex(ValueError, "表头已经变化"):
            read_table(self.path, {}, options=options)
        options["sheet"] = "No sheet"
        with self.assertRaisesRegex(ValueError, "找不到可见工作表"):
            read_table(self.path, {}, options=options)

    def test_template_roundtrip_resolves_names_not_position(self):
        config = self.folder / "settings.json"
        config.write_text('{"checker": {"custom": 123}}', encoding="utf8")
        opt = {"labels": ["公司编码", "位置", "状态"], "header": 4, "sheet": "测试项目",
               "columns": {"pn": 0, "reference": 1}, "expand_ranges": False,
               "dnp_column": 2, "dnp_tokens": ["选贴", "NC"]}
        with patch.object(shared_config, "get_config_path", return_value=str(config)):
            store_template("bom", "客户 A", make_template(opt))
            store_template("sub", "客户 A", {"columns": {"pn": "料号", "attribute": "替代组"}})
            self.assertNotIn("测试项目", config.read_text(encoding="utf8"))
            got = apply_template(_templates()["bom"]["客户 A"], ["状态", "位置", "公司编码"])
            self.assertEqual(got["columns"], {"pn": 2, "reference": 1})
            self.assertEqual(got["dnp_column"], 0)
            self.assertFalse(got["expand_ranges"])
            self.write(["状态", "位置", "公司编码"], ["NC", "R1-R2", "0001"])
            read = read_table(self.path, {}, options={**got, "header": 1})
            self.assertEqual(read.data.attrs["dnp_rows"], [2])
            self.assertEqual(read.data["位置"].iloc[0], "R1-R2")
            store_template("bom", "客户 A", None)
            self.assertNotIn("客户 A", _templates()["bom"])
            self.assertIn("客户 A", _templates()["sub"])
            self.assertEqual(json.loads(config.read_text(encoding="utf8"))["checker"]["custom"], 123)

    def test_duplicate_or_missing_template_column(self):
        for labels in (["物料", "PN", "P/N"], ["料号", "位号"]):
            with self.assertRaisesRegex(ValueError, "缺失或重名"):
                apply_template({"columns": {"pn": "PN"}}, labels)
        with self.assertRaisesRegex(ValueError, "重复"):
            make_template({"columns": {"pn": 0}, "labels": ["PN", "P/N"]})

    def test_preview_sheet_bounds(self):
        book = openpyxl.Workbook()
        book.active.title = "列表"
        for i in range(150):
            book.active.append([i, "R1"])
        book.create_sheet("隐藏").sheet_state = "hidden"
        book.save(self.path)
        samples, active = inspect_tables(self.path, {})
        self.assertEqual(list(samples), ["列表"])
        self.assertEqual(active, "列表")
        self.assertEqual(len(samples[active]), 112)
