"""Checker regression cases. Use generated files so no project data enters the suite."""
import queue
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

import fitz
import openpyxl
import pandas as pd

from bom_toolbox_core import BOM_Checker as checker


class CheckerTests(unittest.TestCase):
    def setUp(self):
        self.app = checker.BOMCheckerApp.__new__(checker.BOMCheckerApp)
        self.app._BOMCheckerApp__init_default_mapping()
        self.app.message_queue = queue.Queue()
        self.app._update_status = Mock()
        self.app._show_error = self.fail
        self.app.save_results_button = Mock()
        self.app.success_color = self.app.primary_color = "green"
        self.app.warning_color = "orange"
        self.app.output_pdf_path = None
        self.app._generate_default_filename = Mock(return_value="检查结果")
        self.app.save_as_excel_var = Mock()
        self.app.result_text = Mock()
        self.app.result_text.get.side_effect = lambda *_: self.report
        self.app._update_result_text = self.write_report
        self.report = ""
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name)

    def write_report(self, message, clear=False, tag=None):
        self.report = ("" if clear else self.report) + message

    def validate(self, rows, lines=None):
        frame = pd.DataFrame(rows, columns=["Item", "PN", "Reference", "Quantity"])
        if lines:
            frame.attrs["source_rows"] = lines
        self.app.bom_df = frame
        checks, refs = self.app._validate_bom_data(frame)
        self.app.validation_results = checks
        self.app.ref_list = refs
        return checks

    def save(self, excel):
        path = self.folder / ("检查.xlsx" if excel else "检查.txt")
        self.app.save_as_excel_var.get.return_value = excel
        with patch.object(checker.filedialog, "asksaveasfilename", return_value=str(path)), \
             patch.object(checker.messagebox, "askyesno", return_value=False), \
             patch.object(checker.messagebox, "showerror") as error:
            self.app.save_results()
            error.assert_not_called()
        if not excel:
            return path.read_text(encoding="utf8")
        wb = openpyxl.load_workbook(path)
        try:
            self.assertFalse(any(c.data_type == "f" for row in wb.active for c in row))
            return "\n".join(str(cell.value) for row in wb.active for cell in row)
        finally:
            wb.close()

    def test_invalid_quantities_and_stable_source_rows(self):
        bad = ["", 0, -1, 1.9, "bad", "inf", "-Infinity", "NaN", True, "1_0"]
        rows = [[i, f"PN{i}", f"R{i}", n] for i, n in enumerate(bad + [1, "1.00"], 1)]
        checks = self.validate(rows, list(range(19, 19 + len(rows))))
        self.assertEqual([r["line"] for r in checks["invalid_quantity"]], list(range(19, 29)))
        self.assertNotIn("验证通过", self.app._validation_text(checks))
        self.assertIn("第 19 行", self.app._validation_text(checks))

    def test_missing_fields_retained_and_reported(self):
        checks = self.validate([["", "", "R1", 1], ["", "胶水", "", 0.5], ["", "泡棉", "", 5]])
        self.assertEqual(len(checks["missing_pn"]), 1)
        self.assertEqual(len(checks["missing_reference"]), 2)
        self.assertFalse(checks["invalid_quantity"])
        self.assertEqual(self.app.ref_list, ["R1"])
        self.app._show_results({"mode": "bom_only", "total_refs": 1})
        self.assertNotIn("验证通过", self.report)
        for output in (self.report, self.save(False), self.save(True)):
            for text in ("缺少料号", "无位号物料待复核", "胶水", "原数量 0.5", "原数量 5"):
                self.assertIn(text, output)

    def test_only_supplies_can_save_results_without_pdf(self):
        path = self.folder / "辅料.csv"
        path.write_text("PN,Ref,Qty\n胶水,,5\n", encoding="utf8")
        self.app.bom_path = str(path)
        self.app.pdf_path = "unused.pdf"
        self.app.process_pdf = Mock()
        self.app._run_in_thread()
        self.app.process_pdf.assert_not_called()
        results = [msg[1] for msg in self.app.message_queue.queue if msg[0] == "show_results"]
        self.assertTrue(results[0]["pdf_skipped"])
        self.app._show_results(results[0])
        self.assertIn("胶水", self.report)
        self.assertIn("已跳过 PDF", self.save(True))

    def test_alternative_only_when_all_rows_match(self):
        for second, duplicate in [
            (["1.2", "B", "R1", 1], False),
            (["2", "B", "R1", 1], True),
            (["1.1", "B", "R1", 1], True),
            (["2.2", "B", "R1", 1], True),
            (["1.2", "A", "R1", 1], True),
            (["", "A", "R1", 1], True),
        ]:
            with self.subTest(second=second):
                checks = self.validate([["1.1", "A", "R1", 1], second])
                self.assertEqual(bool(checks["duplicate_refs"]), duplicate)
        checks = self.validate([["1.1", "A", "R1", 1], ["1.2", "B", "R1", 1], ["", "C", "R1", 1]])
        self.assertEqual(checks["duplicate_refs"][0]["rows"], [2, 3, 4])

    def test_repeated_reference_in_a_row_and_missing_quantity_column(self):
        checks = self.validate([[1, "A", "R1,R1", 2]])
        self.assertEqual(checks["quantity_mismatch"][0]["actual"], 1)
        self.assertEqual(checks["duplicate_refs"][0]["count"], 2)
        frame = pd.DataFrame([{"PN": "A", "Reference": "C2"}])
        checks, _ = self.app._validate_bom_data(frame)
        self.assertIn("未核对数量", self.app._validation_text(checks))
        self.assertNotIn("验证通过", self.app._validation_text(checks))

    def test_number_is_not_quantity_and_report_cites_line(self):
        path = self.folder / "原始明细.csv"
        path.write_text("项目\nNumber,PN,RefDes,Qty\n1,A,R1,1\n\n6,=B,C1,4\n", encoding="utf8")
        self.app.bom_path = str(path)
        self.assertTrue(self.app.parse_bom())
        self.assertEqual(self.app.bom_df["Item"].tolist(), ["1", "6"])
        self.app._show_results({"mode": "bom_only", "total_refs": 2})
        self.assertIn("第 5 行", self.report)
        self.assertIn("位号数量不匹配", self.save(True))

    def pdf(self, rows, pages):
        self.validate(rows)
        path = self.folder / "测试.PDF"
        with fitz.open() as doc:
            for text in pages:
                doc.new_page().insert_text((70, 80), text, fontsize=13)
            doc.save(path)
        original = path.read_bytes()
        result = queue.Queue()
        checker.pdf_processing_worker(str(path), self.app.ref_list, 1, (1, 0.65, 0), result,
                                      queue.Queue(), True, self.app._annotation_info())
        self.assertEqual(original, path.read_bytes())
        return result.get_nowait()

    def test_multi_part_notes_and_suffixes(self):
        rows = [["1.2", "ALT", "R1", 1], ["1.1", "MAIN", "R1", 1], ["2", "OTHER", "U1", 1]]
        result = self.pdf(rows, ["R1   U1A   U1B   FB3"])
        self.assertEqual(result["found"], 2)
        self.assertFalse(result["failed_pages"])
        notes = self.app._annotation_info()
        self.validate(rows[::-1])
        self.assertEqual(notes, self.app._annotation_info())
        with fitz.open(result["output_pdf"]) as pdf:
            page = pdf[0]
            comments = [a.info["content"] for a in page.annots() if a.info["content"]]
            self.assertTrue(any("MAIN" in c and "ALT" in c and "同组替代料" in c for c in comments))
            self.assertEqual(len([c for c in comments if "OTHER" in c]), 2)

    def test_pdf_failure_is_not_missing_and_reports_include_pending(self):
        process = checker._process_page

        def fail_second_page(data):
            if data[0] == 2:
                raise RuntimeError("模拟第二页处理失败")
            return process(data)

        with patch.object(checker, "_process_page", side_effect=fail_second_page):
            result = self.pdf([[1, "PART", "R1,R2", 2]], ["R1", "R2"])
        self.assertEqual(result["found"], 1)
        self.assertEqual(result["failed_pages"], [2])
        self.assertEqual(result["pending"], ["R2"])
        self.assertFalse(result["not_found"])
        self.app._show_results(result)
        for report in [self.report, self.save(False), self.save(True)]:
            self.assertIn("待核实位号", report)
            self.assertIn("R2", report)
            self.assertIn("第 2 页", report)
            self.assertNotIn("在PDF中未找到", report)

    def test_report_cannot_overwrite_input_or_save_truncated_output(self):
        source = self.folder / "source.xlsx"
        source.write_bytes(b"original")
        self.app.bom_path = str(source)
        self.validate([[1, "EX", "C1", 0]])
        self.app._show_results({"mode": "bom_only", "total_refs": 1})
        self.app.save_as_excel_var.get.return_value = True
        target = self.folder / "report.xlsx"
        target.write_bytes(b"previous")
        with patch.object(checker.filedialog, "asksaveasfilename", side_effect=[str(source), str(target)]), \
             patch.object(checker.messagebox, "showerror") as error, \
             patch.object(checker.messagebox, "askyesno", return_value=False):
            self.app.save_results()
            self.validate([[1, "A" * 33000, "C1", 0]])
            self.app.save_results()
            self.assertEqual(error.call_count, 2)
        self.assertEqual(source.read_bytes(), b"original")
        self.assertEqual(target.read_bytes(), b"previous")

    def test_real_pdf_subprocess(self):
        self.validate([[1, "001", "R3", 1], [2, "002", "R4", 1]])
        self.app.pdf_path = str(self.folder / "电路图.PDF")
        self.app.highlight_color = (1, 0.65, 0)
        self.app.add_annotation_var = Mock()
        self.app.add_annotation_var.get.return_value = True
        with fitz.open() as doc:
            doc.new_page().insert_text((70, 80), "R3")
            doc.new_page().insert_text((70, 80), "R4")
            doc.save(self.app.pdf_path)
        result = self.app.process_pdf(self.app.ref_list)
        self.assertEqual(result.get("found"), 2, result)
        with fitz.open(result["output_pdf"]) as doc:
            for i, pn in enumerate(("001", "002")):
                page = doc[i]
                self.assertTrue(any(pn in a.info["content"] for a in page.annots()))

    def test_no_match_is_distinct_from_failure(self):
        result = self.pdf([[1, "PART", "B3", 1]], ["FB3"])
        self.assertEqual(result["not_found"], ["B3"])
        self.assertFalse(result["pending"])
        self.assertFalse(result["failed_pages"])


if __name__ == "__main__":
    unittest.main()
