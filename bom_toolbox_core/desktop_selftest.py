"""Offline integration check for both the source entry point and the packaged EXE."""
import os
import sys
import tempfile
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox

import fitz
import openpyxl

from bom_toolbox_core import shared_config


def run(app_class):
    """Use an isolated config and generated samples only. Returns to main only on success."""
    unraisable = []
    hook = sys.unraisablehook
    previous = Path.cwd()
    with tempfile.TemporaryDirectory(prefix="bom_check_") as folder:
        work = Path(folder)
        os.chdir(work)
        try:
            shared_config.get_app_dir = lambda: work
            shared_config._legacy_paths = lambda names: iter(())
            from bom_toolbox_core import BOMSwap
            BOMSwap.load_default_config = lambda: BOMSwap.get_builtin_default_config()
            sys.unraisablehook = lambda event: unraisable.append(str(event.exc_value))
            _exercise(app_class, work)
            if unraisable:
                raise RuntimeError(unraisable)
        finally:
            sys.unraisablehook = hook
            os.chdir(previous)


def _exercise(app_class, work):
    def require(condition, hint):
        if not condition:
            raise AssertionError(hint)

    a, b, pdf = work / "原始.xlsx", work / "变更.csv", work / "验证.PDF"
    book = openpyxl.Workbook()
    book.active.title = "封面"
    sheet = book.create_sheet("BOM")
    sheet.append(["项目"])
    header = ["Item", "PN", "Reference", "Quantity", "Description", "ManufacturerPN"]
    sheet.append(header)
    sheet.append([1, "0012", "R1", 1, "1K", "X"])
    sheet.append(header)
    sheet.append([2, "0012", "R2", 1, "1K", "X"])
    sheet.append([3, "GLUE", "", 5, "胶水", ""])
    book.save(a)
    original = a.read_bytes()
    b.write_text("料号,位号,数量,描述,厂商料号,贴装状态\n0012,R1-R2,2,1K,X,装\n999,C1,0,保留,Z,DNP\n", encoding="gbk")
    with fitz.open() as doc:
        doc.new_page().insert_text((80, 120), "R1     R2")
        doc.save(pdf)
    root = tk.Tk()
    root.withdraw()
    errors = []

    def fail(*args, **kwargs):
        errors.append(str(args))
        root.quit()

    messagebox.showerror = messagebox.showwarning = fail
    messagebox.askyesno = messagebox.showinfo = lambda *args, **kwargs: False
    root.report_callback_exception = fail
    app = app_class(root)
    for tool in ("swap", "checker", "comparer"):
        app.show_tool(tool)
        require(tool in app.tool_instances, errors)
    swap, checker, compare = (app.tool_instances[t] for t in ("swap", "checker", "comparer"))
    swap.show_custom_error = compare.show_error = fail
    # Drive the real preview and template UI in the isolated configuration.
    from bom_toolbox_core import import_preview
    from tkinter import simpledialog
    previewed = []
    class TestDialog(import_preview.ImportDialog):
        def __init__(self, *args, **kwargs):
            super().__init__(*args, **kwargs)
            self.attributes("-alpha", 0)
            self.after(10, self.test_accept)

        def test_accept(self):
            try:
                require(not self.confirm.instate(["disabled"]), self.note.get())
                require(self.tree.get_children(), "无预览")
                if not previewed:
                    simpledialog.askstring = lambda *args, **kwargs: "自检模板"
                    self.save()
                    require(self.tpl.get() == "自检模板", self.note.get())
                elif self.sheet.get() == "BOM":
                    self.tpl.set("自检模板")
                    self.select_template()
                    require(not self.confirm.instate(["disabled"]), self.note.get())
                if self.sheet.get() == "文本":
                    require("不贴装 1 行" in self.note.get() and "展开 1 行" in self.note.get(), self.note.get())
                previewed.append(self.sheet.get())
                self.accept()
            except Exception as exc:
                self.destroy()
                fail(exc)

    import_preview.ImportDialog = TestDialog
    filedialog.askopenfilename = lambda **kw: str(a)
    swap.select_file(swap.bom_var, "xlsx")
    swap.merge_only_var.set(True)
    swap.process_files()
    require(swap.last_output_path, errors)
    result = openpyxl.load_workbook(swap.last_output_path)
    rows = list(result["BOM"].values)
    require(len(rows) == 4 and rows[2][1:4] == ("0012", "R1,R2", 2) and rows[3][3] == 5, rows)
    result.close()
    inputs = iter(map(str, (a, b, b)))
    filedialog.askopenfilename = lambda **kw: next(inputs)
    compare.select_file_a()
    compare.select_file_b()
    require(len(compare.bom_a_tree.get_children()) == 3, "比对预览行数异常")
    checker.select_bom()
    require(previewed == ["BOM","BOM","文本","文本"], (previewed,errors))
    b.write_text("料号,位号,数量,描述,厂商料号,贴装状态\n0012,R1-R2,8,10K,Y,装\n999,C1,0,保留,Z,DNP\n", encoding="gbk")
    checker.pdf_path = ""
    checker.add_annotation_var.set(True)
    done = []

    def launch():
        compare.start_compare()
        checker.run_check()
        root.after(100, poll)

    def export(name, callback, tokens):
        for ext in ("txt", "xlsx"):
            target = work / f"{name}.{ext}"
            filedialog.asksaveasfilename = lambda **kw: str(target)
            checker.save_as_excel_var.set(ext == "xlsx")
            callback()
            if ext == "xlsx":
                out = openpyxl.load_workbook(target, read_only=True)
                text = "\n".join(str(row) for ws in out for row in ws.values)
                out.close()
            else:
                text = target.read_text(encoding="utf8")
            for token in tokens:
                require(token in text, (name, ext, token))

    def poll():
        if errors:
            root.quit()
        elif (checker.processing or str(checker.run_button["state"]) == "disabled"
              or str(compare.compare_button["state"]) == "disabled"):
            root.after(80, poll)
        elif not done:
            require(set(checker.ref_list) == {"R1", "R2"}, "BOM 位号读取错误")
            require(checker.validation_results["quantity_mismatch"], "未提示数量不符")
            export("检查", checker.save_results, ["0012","不贴装","999"])
            detail = compare.detail
            require(len(detail.items) >= 4, detail.items)
            detail.search("10k")
            require(len(detail.matches) == 1, detail.matches)
            detail.tree.selection_set("0")
            detail.select()
            require(compare.sources["a"].marked == {3, 5} and compare.sources["b"].marked == {2},
                    "源行联动错误")
            compare.tabs.select(1)
            compare._report_tab()
            require("填报数量" in compare.result_text.get("1.0", "end"), "完整报告加载失败")
            compare.tabs.select(0)
            export("比对", compare.save_result, ["10K", "GLUE", "填报数量", "Y"])
            with open(work / "比对.xlsx", "rb") as stream:
                check = openpyxl.load_workbook(stream, read_only=True)
                records = list(check["差异明细"].values)
                check.close()
                require(len(records) == 1 + len(detail.items), "筛选导致导出不完整")
            compare.file_b_entry.delete(0, "end")
            require(not compare.report_content and str(compare.save_button["state"]) == "disabled",
                    "路径变更未清除过期报告")
            done.append("reports")
            checker.pdf_path = str(pdf)
            checker.run_check()
            root.after(150, poll)
        else:
            require(checker.current_results["found"] == 2, checker.current_results)
            with fitz.open(checker.output_pdf_path) as doc:
                page = doc[0]
                comments = "\n".join(annot.info["content"] for annot in page.annots())
                require("0012" in comments and "Y" in comments, comments)
            require(a.read_bytes() == original, "原始 BOM 已变化")
            done.append("pdf")
            root.quit()

    root.after(1, launch)
    root.after(60000, root.quit)
    try:
        root.mainloop()
    finally:
        root.destroy()
    require(not errors and done == ["reports", "pdf"], (done, errors))
    print("Desktop self-test passed")
