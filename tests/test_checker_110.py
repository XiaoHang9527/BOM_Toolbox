"""Offline coverage for preview choices, range expansion and fitted-only checks."""
from pathlib import Path
from queue import Queue
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock, patch

import fitz
import openpyxl
import pandas as pd

from bom_toolbox_core import BOM_Checker as checker


class CheckerPreviewTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.path = self.root / "样例.xlsx"
        self.app = checker.BOMCheckerApp.__new__(checker.BOMCheckerApp)
        self.app._BOMCheckerApp__init_default_mapping()
        self.app.master = Mock()
        self.app.processing = False
        self.app.bom_label = Mock()
        self.app.message_queue = Queue()
        self.app.success_color = self.app.primary_color = "green"
        self.app.warning_color = "orange"
        self.app.output_pdf_path = None
        self.app.pdf_path = ""
        self.app._show_error = self.fail
        self.app._update_status = Mock()
        self.app.save_results_button = Mock()
        self.app._update_result_text = self.output
        self.app.result_text = Mock()
        self.app.result_text.get.side_effect = lambda *_: self.report
        self.app.save_as_excel_var = Mock()
        self.report = ""

    def output(self, text, clear=False, tag=None):
        self.report = ("" if clear else self.report) + text

    def choose(self, options):
        with patch.object(checker.filedialog, "askopenfilename", return_value=str(self.path)), \
             patch("bom_toolbox_core.import_preview.choose_options", return_value=options) as select:
            self.app.select_bom()
            select.assert_called_once_with(self.app.master, str(self.path), self.app.bom_header_mapping)

    def exports(self):
        for excel in (False, True):
            path = self.root / ("报告.xlsx" if excel else "报告.txt")
            self.app.save_as_excel_var.get.return_value = excel
            with patch.object(checker.filedialog, "asksaveasfilename", return_value=str(path)), \
                 patch.object(checker.messagebox, "askyesno", return_value=False), \
                 patch.object(checker.messagebox, "showerror") as error:
                self.app.save_results()
                error.assert_not_called()
            if excel:
                book = openpyxl.load_workbook(path, read_only=True)
                try:
                    yield "\n".join(" ".join(str(v) for v in row) for row in book.active.values)
                finally:
                    book.close()
            else:
                yield path.read_text(encoding="utf8")

    def test_cancel_preview_preserves_active_file_and_report(self):
        self.app.bom_path = "原表.csv"
        self.app._import_options = {"原表.csv": {"expand_ranges": False}}
        self.app.current_results = {"total": 7}
        self.report = "已完成"
        self.choose(None)
        self.assertEqual(self.app.bom_path, "原表.csv")
        self.assertEqual(self.app.current_results, {"total": 7})
        self.assertEqual(self.report, "已完成")
        self.assertFalse(self.app._import_options["原表.csv"]["expand_ranges"])
        self.app.bom_label.config.assert_not_called()
        self.app.save_results_button.config.assert_not_called()

    def test_preview_selection_scoped_to_path_and_loaded(self):
        wb = openpyxl.Workbook()
        wb.active.append(["PN", "Reference"])
        wb.active.append(["OLD", "C1"])
        sheet = wb.create_sheet("清单")
        sheet.append(["项目标题"])
        sheet.append(["自编", "元件", "数量", "贴片选项"])
        sheet.append(["MAIN", "R1-R3", 3, "Y"])
        sheet.append([])
        sheet.append(["SKIP", "R1,R4", 10, "SKIP"])
        wb.save(self.path)
        options = {"sheet": "清单", "header": 2, "columns": {"pn": 0, "reference": 1, "quantity": 2},
                   "expand_ranges": True, "dnp_column": 3, "dnp_tokens": ["SKIP"]}
        self.choose(options)
        self.assertTrue(self.app.parse_bom())
        self.assertEqual(set(self.app.ref_list), {"R1", "R2", "R3"})
        self.assertEqual(self.app._annotation_info()["R1"]["PN"], "MAIN")
        self.assertNotIn("R4", self.app._annotation_info())
        checks = self.app.validation_results
        self.assertFalse(checks["issues"])
        self.assertEqual(checks["dnp_rows"][0]["line"], 5)
        self.app._show_results({"mode": "bom_only", "total_refs": 3})
        for report in self.exports():
            for token in ("第 5 行", "SKIP", "R4", "原数量", "10", "不贴装物料", "应装位号总数"):
                self.assertIn(token, report)
        alternate = self.root / "其他.csv"
        alternate.write_text("PN,Ref,Qty\nOTHER,C2,1\n", encoding="utf8")
        self.app.bom_path = str(alternate)
        self.assertTrue(self.app.parse_bom())
        self.assertEqual(self.app.ref_list, ["C2"])

    def test_all_dnp_skip_pdf_and_keep_missing_fields(self):
        path = self.root / "全部不贴.csv"
        path.write_text("PN,Ref,Qty,贴装状态\nA,C1,0,DNP\n,C2,0,不贴\nB,,0,DNI\n", encoding="utf8")
        self.app.bom_path = str(path)
        self.app.pdf_path = "unused.pdf"
        self.app.process_pdf = Mock()
        self.app._run_in_thread()
        self.app.process_pdf.assert_not_called()
        checks = self.app.validation_results
        self.assertTrue(checks["all_dnp"])
        self.assertFalse(checks["invalid_quantity"])
        self.assertFalse(checks["quantity_mismatch"])
        self.assertEqual(len(checks["missing_pn"]), 1)
        self.assertEqual(len(checks["missing_reference"]), 1)
        self.assertEqual(self.app._annotation_info(), {})
        result = next(msg[1] for msg in self.app.message_queue.queue if msg[0] == "show_results")
        self.app._show_results(result)
        for report in self.exports():
            self.assertIn("全部物料均不贴装", report)
            self.assertIn("已跳过 PDF", report)
            self.assertIn("缺少料号", report)
            self.assertNotIn("验证通过", report)

    def test_no_dnp_false_positive_or_duplicate(self):
        path = self.root / "默认规则.csv"
        path.write_text("PN,Ref,Qty,贴装状态,Description\nA,R1,1,NC,DNP\nA,R1,0,DNP,\n", encoding="utf8")
        self.app.bom_path = str(path)
        self.assertTrue(self.app.parse_bom())
        self.assertEqual(self.app.ref_list, ["R1"])
        self.assertFalse(self.app.validation_results["issues"])
        self.assertEqual(self.app._annotation_info()["R1"]["Description"], "DNP")

    def test_dnp_is_excluded_from_real_pdf_notes(self):
        path = self.root / "核对.csv"
        path.write_text("PN,Ref,Qty,贴装状态\nA,R1-R2,2,装配\nB,R1,0,DNP\nC,R3,0,DNP", encoding="utf8")
        self.app.bom_path = str(path)
        self.assertTrue(self.app.parse_bom())
        pdf = self.root / "原理图.pdf"
        with fitz.open() as doc:
            doc.new_page().insert_text((100, 80), "R1    R2    R3", fontsize=14)
            doc.save(pdf)
        out = Queue()
        checker.pdf_processing_worker(str(pdf), self.app.ref_list, 1, (1, 0.65, 0),
                                      out, Queue(), True, self.app._annotation_info())
        result = out.get_nowait()
        self.assertEqual((result["found"], result["total"]), (2, 2))
        with fitz.open(result["output_pdf"]) as doc:
            page = doc[0]
            notes = [a.info["content"] for a in page.annots() if a.info["content"]]
            self.assertEqual(len(notes), 2)
            self.assertTrue(all("料号: A" in note and "R3" not in note and "料号: B" not in note
                                for note in notes))

    def test_user_choice_wins_over_unselected_standard_names(self):
        path = self.root / "双料号.csv"
        path.write_text("PN,客户编码,Reference,Quantity\nOLD,NEW,R1,7\n", encoding="utf8")
        self.app.bom_path = str(path)
        self.app._import_options = {str(path): {"columns": {"pn": 1, "reference": 2}, "header": 1}}
        self.assertTrue(self.app.parse_bom())
        self.assertEqual(self.app.bom_df["PN"].tolist(), ["NEW"])
        self.assertFalse(self.app.validation_results["has_quantity"])

    def test_dnp_rows_require_matching_physical_lines(self):
        frame = pd.DataFrame([{"PN": "A", "Reference": "R1"}])
        frame.attrs.update(source_rows=[4], dnp_rows=[2])
        with self.assertRaisesRegex(ValueError, "不贴装行"):
            self.app._validate_bom_data(frame)


if __name__ == "__main__":
    unittest.main()
