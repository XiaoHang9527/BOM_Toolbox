import multiprocessing as mp
import os
import sys
import threading
import tkinter as tk
import webbrowser
from multiprocessing import freeze_support
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk



APP_TITLE = "BOM 工具箱"
APP_VERSION = "1.2.0"
UNIFIED_UPDATE_REPO = "XiaoHang9527/BOM_Toolbox"
UNIFIED_UPDATE_API_URL = f"https://api.github.com/repos/{UNIFIED_UPDATE_REPO}/releases/latest"


TOOLS = {
    "swap": {
        "title": "BOM 替代料",
        "description": "根据替代料表处理 BOM 文件",
        "accent": "#2563EB",
    },
    "checker": {
        "title": "BOM 检查",
        "description": "检查 BOM 与 PDF 位号并输出标注结果",
        "accent": "#059669",
    },
    "comparer": {
        "title": "BOM 比对",
        "description": "筛选差异、定位源行并导出报告",
        "accent": "#C2410C",
    },
}

TOOL_VERSIONS = {
    "swap": "2.5",
    "checker": "1.8",
    "comparer": "1.4",
}


def app_dir():
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def resource_path(name):
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS) / name
    return app_dir() / name


class EmbeddedToolFrame(tk.Frame):
    """A frame that accepts the root-window methods used by the old tools."""

    def __init__(self, master, app_root, *args, **kwargs):
        super().__init__(master, *args, **kwargs)
        self.app_root = app_root
        self.close_callback = None
        self.active_menu = None
        self.embedded = True

    def title(self, value=None):
        if value:
            self.app_root.title(f"{APP_TITLE} - {value}")
        return self.app_root.title()

    def geometry(self, value=None):
        return self.app_root.geometry() if value is None else None

    def minsize(self, width=None, height=None):
        return None

    def resizable(self, width=None, height=None):
        return None

    def iconbitmap(self, *args, **kwargs):
        return None

    def attributes(self, *args, **kwargs):
        return None

    def lift(self, *args, **kwargs):
        self.tkraise()
        return None

    def focus_force(self):
        try:
            self.focus_set()
        except tk.TclError:
            pass
        return None

    def state(self, value=None):
        return self.app_root.state() if value is None else None

    def maxsize(self, width=None, height=None):
        return None

    def option_add(self, *args, **kwargs):
        return self.app_root.option_add(*args, **kwargs)

    def protocol(self, name=None, callback=None):
        if name == "WM_DELETE_WINDOW":
            self.close_callback = callback
        return None

    def withdraw(self):
        return None

    def deiconify(self):
        return None

    def quit(self):
        self.app_root.quit()

    def config(self, cnf=None, **kwargs):
        menu = kwargs.pop("menu", None)
        if cnf and isinstance(cnf, dict):
            menu = cnf.get("menu", menu)
            cnf = {key: value for key, value in cnf.items() if key != "menu"}
        if menu is not None:
            self.active_menu = menu
            self.app_root.config(menu=menu)
        return super().config(cnf, **kwargs)

    configure = config


class UnifiedSwapPage(ttk.Frame):
    def __init__(self, master):
        super().__init__(master, style="Content.TFrame", padding=(18, 14))
        self.bom_path = tk.StringVar()
        self.sub_path = tk.StringVar()
        self.running = False
        self.last_dir = os.path.expanduser("~")
        self.build_ui()

    def build_ui(self):
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)

        title_row = ttk.Frame(self, style="Content.TFrame")
        title_row.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        ttk.Label(title_row, text="BOM 替代料", style="PageTitle.TLabel").pack(anchor="w")
        ttk.Label(title_row, text="选择 BOM 与替代料表，生成带替代料信息的新 BOM", style="PageSub.TLabel").pack(anchor="w", pady=(4, 0))

        file_panel = ttk.Frame(self, padding=(14, 12))
        file_panel.grid(row=1, column=0, sticky="ew", pady=(0, 12))
        file_panel.columnconfigure(1, weight=1)

        ttk.Label(file_panel, text="BOM 文件").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=(0, 8))
        ttk.Entry(file_panel, textvariable=self.bom_path).grid(row=0, column=1, sticky="ew", padx=(0, 8), pady=(0, 8))
        ttk.Button(file_panel, text="浏览", command=lambda: self.select_file(self.bom_path)).grid(row=0, column=2, sticky="ew", pady=(0, 8))

        ttk.Label(file_panel, text="替代料表").grid(row=1, column=0, sticky="w", padx=(0, 8))
        ttk.Entry(file_panel, textvariable=self.sub_path).grid(row=1, column=1, sticky="ew", padx=(0, 8))
        ttk.Button(file_panel, text="浏览", command=lambda: self.select_file(self.sub_path)).grid(row=1, column=2, sticky="ew")

        log_panel = ttk.Frame(self, padding=8)
        log_panel.grid(row=2, column=0, sticky="nsew")
        log_panel.rowconfigure(0, weight=1)
        log_panel.columnconfigure(0, weight=1)
        self.log_text = scrolledtext.ScrolledText(log_panel, wrap=tk.WORD, font=("Microsoft YaHei UI", 10), borderwidth=0)
        self.log_text.grid(row=0, column=0, sticky="nsew")

        footer = ttk.Frame(self, style="Content.TFrame")
        footer.grid(row=3, column=0, sticky="ew", pady=(12, 0))
        self.run_button = ttk.Button(footer, text="开始处理", command=self.start_process)
        self.run_button.grid(row=0, column=0, sticky="w")
        self.progress_var = tk.DoubleVar(value=0)
        self.progress = ttk.Progressbar(footer, variable=self.progress_var, maximum=100)
        self.progress.grid(row=0, column=1, sticky="ew", padx=(12, 8))
        footer.columnconfigure(1, weight=1)
        self.status_var = tk.StringVar(value="就绪")
        ttk.Label(footer, textvariable=self.status_var, width=28).grid(row=0, column=2, sticky="e")

        self.append_log("请选择 BOM 文件和替代料表。输出文件会保存在 BOM 文件同目录。")

    def select_file(self, var):
        path = filedialog.askopenfilename(
            title="选择 Excel 文件",
            filetypes=[("Excel 文件", "*.xlsx;*.xls"), ("所有文件", "*.*")],
            initialdir=self.last_dir,
        )
        if path:
            var.set(path)
            self.last_dir = os.path.dirname(path)

    def start_process(self):
        if self.running:
            return
        if not self.bom_path.get() or not self.sub_path.get():
            messagebox.showinfo("提示", "请先选择 BOM 文件和替代料表。")
            return

        self.running = True
        self.run_button.configure(state="disabled")
        self.progress_var.set(0)
        self.log_text.delete("1.0", tk.END)
        threading.Thread(target=self.run_process, daemon=True).start()

    def run_process(self):
        try:
            from bom_toolbox_core import BOMSwap

            if hasattr(BOMSwap, "setup_logging"):
                BOMSwap.setup_logging()
            BOMSwap.bom_var = self.bom_path
            BOMSwap.sub_var = self.sub_path
            BOMSwap.root = self
            BOMSwap.progress = self.progress
            BOMSwap.progress_percent = None
            BOMSwap.update_status = self.update_status
            BOMSwap.update_progress = self.update_progress
            BOMSwap.process_files()
        except Exception as exc:
            self.after(0, lambda: messagebox.showerror("处理失败", str(exc)))
            self.update_status(f"处理失败：{exc}")
        finally:
            self.after(0, self.finish_process)

    def finish_process(self):
        self.running = False
        self.run_button.configure(state="normal")

    def update_progress(self, value):
        if threading.current_thread() is not threading.main_thread():
            self.after(0, lambda: self.update_progress(value))
            return
        self.progress_var.set(value)
        self.update_idletasks()

    def update_status(self, message, color=None):
        if threading.current_thread() is not threading.main_thread():
            self.after(0, lambda: self.update_status(message, color))
            return
        self.status_var.set(str(message))
        self.append_log(str(message))

    def append_log(self, message):
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)


class UnifiedComparePage(ttk.Frame):
    def __init__(self, master):
        super().__init__(master, style="Content.TFrame", padding=(18, 14))
        from bom_toolbox_core import bom_comparer

        self.comparer = bom_comparer.BOMComparer(parent_window=self)
        self.comparer.set_progress_callback(self.update_progress)
        self.file_a = tk.StringVar()
        self.file_b = tk.StringVar()
        self.last_dir = os.path.expanduser("~")
        self.result_content = ""
        self.running = False

        self.build_ui()

    def build_ui(self):
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)

        title_row = ttk.Frame(self, style="Content.TFrame")
        title_row.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        title_row.columnconfigure(0, weight=1)
        ttk.Label(title_row, text="BOM 比对", style="PageTitle.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(title_row, text="选择两份 BOM，加载预览后生成差异报告", style="PageSub.TLabel").grid(row=1, column=0, sticky="w", pady=(4, 0))

        file_panel = ttk.Frame(self, padding=(14, 12))
        file_panel.grid(row=1, column=0, sticky="ew", pady=(0, 12))
        file_panel.columnconfigure(1, weight=1)
        file_panel.columnconfigure(4, weight=1)

        ttk.Label(file_panel, text="基准 BOM(A)").grid(row=0, column=0, sticky="w", padx=(0, 8))
        ttk.Entry(file_panel, textvariable=self.file_a).grid(row=0, column=1, sticky="ew", padx=(0, 8))
        ttk.Button(file_panel, text="浏览", command=lambda: self.select_file("a")).grid(row=0, column=2, sticky="ew", padx=(0, 18))

        ttk.Label(file_panel, text="对比 BOM(B)").grid(row=0, column=3, sticky="w", padx=(0, 8))
        ttk.Entry(file_panel, textvariable=self.file_b).grid(row=0, column=4, sticky="ew", padx=(0, 8))
        ttk.Button(file_panel, text="浏览", command=lambda: self.select_file("b")).grid(row=0, column=5, sticky="ew")

        self.notebook = ttk.Notebook(self)
        self.notebook.grid(row=2, column=0, sticky="nsew")

        self.preview_a = self.create_preview_tab("基准 BOM(A)")
        self.preview_b = self.create_preview_tab("对比 BOM(B)")

        report_frame = ttk.Frame(self.notebook, padding=8)
        report_frame.rowconfigure(0, weight=1)
        report_frame.columnconfigure(0, weight=1)
        self.report_text = scrolledtext.ScrolledText(report_frame, wrap=tk.WORD, font=("Consolas", 10), borderwidth=0)
        self.report_text.grid(row=0, column=0, sticky="nsew")
        self.notebook.add(report_frame, text="差异报告")

        footer = ttk.Frame(self, style="Content.TFrame")
        footer.grid(row=3, column=0, sticky="ew", pady=(12, 0))
        footer.columnconfigure(1, weight=1)
        self.compare_button = ttk.Button(footer, text="开始对比", command=self.start_compare)
        self.compare_button.grid(row=0, column=0, sticky="w")
        self.save_button = ttk.Button(footer, text="保存结果", command=self.save_result, state="disabled")
        self.save_button.grid(row=0, column=1, sticky="w", padx=(8, 0))

        self.progress_var = tk.DoubleVar(value=0)
        self.progress = ttk.Progressbar(footer, variable=self.progress_var, maximum=100)
        self.progress.grid(row=0, column=2, sticky="ew", padx=(12, 8))
        footer.columnconfigure(2, weight=1)
        self.status_var = tk.StringVar(value="就绪")
        ttk.Label(footer, textvariable=self.status_var, width=24).grid(row=0, column=3, sticky="e")

    def create_preview_tab(self, title):
        frame = ttk.Frame(self.notebook, padding=8)
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        tree = ttk.Treeview(frame, show="headings")
        tree.grid(row=0, column=0, sticky="nsew")
        y_scroll = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        x_scroll = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")
        self.notebook.add(frame, text=title)
        return tree

    def select_file(self, side):
        file_path = filedialog.askopenfilename(
            title="选择 BOM 文件",
            filetypes=[("Excel 文件", "*.xlsx;*.xls"), ("所有文件", "*.*")],
            initialdir=self.last_dir,
        )
        if not file_path:
            return

        self.last_dir = os.path.dirname(file_path)
        if side == "a":
            self.file_a.set(file_path)
            tree = self.preview_a
            attr_name = "bom_a"
            status = "正在加载基准 BOM..."
        else:
            self.file_b.set(file_path)
            tree = self.preview_b
            attr_name = "bom_b"
            status = "正在加载对比 BOM..."

        try:
            self.update_progress(0, status)
            data = self.comparer.load_bom(file_path)
            setattr(self.comparer, attr_name, data)
            self.populate_tree(tree, data)
            self.update_progress(100, f"{Path(file_path).name} 加载完成")
        except Exception as exc:
            self.update_progress(0, "加载失败")
            messagebox.showerror("加载失败", f"无法加载 BOM 文件：\n{exc}")

    def populate_tree(self, tree, data):
        tree.delete(*tree.get_children())
        columns = list(data.columns)
        tree.configure(columns=columns)
        for column in columns:
            tree.heading(column, text=str(column))
            width = 90 if column in ("Item", "Quantity") else 170
            tree.column(column, width=width, minwidth=70, anchor="center", stretch=True)

        for _, row in data.head(500).iterrows():
            values = ["" if row.get(column) is None else str(row.get(column, "")) for column in columns]
            tree.insert("", "end", values=values)

    def start_compare(self):
        if self.running:
            return
        if not self.file_a.get() or not self.file_b.get():
            messagebox.showinfo("提示", "请先选择基准 BOM(A) 和对比 BOM(B)。")
            return

        self.running = True
        self.compare_button.configure(state="disabled")
        self.save_button.configure(state="disabled")
        self.report_text.delete("1.0", tk.END)
        threading.Thread(target=self.run_compare, daemon=True).start()

    def run_compare(self):
        try:
            self.after(0, lambda: self.update_progress(5, "正在对比..."))
            result = self.comparer.compare(self.file_a.get(), self.file_b.get(), is_dataframe=False)
            self.result_content = result
            self.after(0, lambda: self.show_result(result))
        except Exception as exc:
            self.after(0, lambda: messagebox.showerror("对比失败", str(exc)))
            self.after(0, lambda: self.update_progress(0, "对比失败"))
        finally:
            self.after(0, self.finish_compare)

    def show_result(self, result):
        self.report_text.delete("1.0", tk.END)
        self.report_text.insert("1.0", result)
        self.notebook.select(2)
        self.update_progress(100, "对比完成")

    def finish_compare(self):
        self.running = False
        self.compare_button.configure(state="normal")
        if self.result_content.strip():
            self.save_button.configure(state="normal")

    def save_result(self):
        if not self.result_content.strip():
            messagebox.showinfo("提示", "没有可保存的结果。")
            return
        file_path = filedialog.asksaveasfilename(
            initialdir=self.last_dir,
            initialfile="BOM对比结果.txt",
            defaultextension=".txt",
            filetypes=[("文本文件", "*.txt"), ("所有文件", "*.*")],
        )
        if not file_path:
            return
        try:
            with open(file_path, "w", encoding="utf-8") as handle:
                handle.write(self.result_content)
            self.update_progress(100, f"结果已保存：{file_path}")
            messagebox.showinfo("保存成功", "对比结果已保存。")
        except Exception as exc:
            messagebox.showerror("保存失败", str(exc))

    def update_progress(self, value, message=""):
        if threading.current_thread() is not threading.main_thread():
            self.after(0, lambda: self.update_progress(value, message))
            return
        self.progress_var.set(value)
        if message:
            self.status_var.set(message)
        self.update_idletasks()


class UnifiedCheckerPage(ttk.Frame):
    def __init__(self, master, app_root):
        super().__init__(master, style="Content.TFrame", padding=(18, 14))
        self.app_root = app_root
        self.bom_path = tk.StringVar()
        self.pdf_path = tk.StringVar()
        self.save_as_excel = tk.BooleanVar(value=False)
        self.add_annotation = tk.BooleanVar(value=False)
        self.last_dir = os.path.expanduser("~")
        self.engine = None
        self.polling = False

        self.build_ui()
        self.create_engine()

    def build_ui(self):
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)

        title_row = ttk.Frame(self, style="Content.TFrame")
        title_row.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        ttk.Label(title_row, text="BOM 检查", style="PageTitle.TLabel").pack(anchor="w")
        ttk.Label(title_row, text="检查 BOM 位号，可选 PDF 原理图标注输出", style="PageSub.TLabel").pack(anchor="w", pady=(4, 0))

        file_panel = ttk.Frame(self, padding=(14, 12))
        file_panel.grid(row=1, column=0, sticky="ew", pady=(0, 12))
        file_panel.columnconfigure(1, weight=1)

        ttk.Label(file_panel, text="BOM 文件").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=(0, 8))
        ttk.Entry(file_panel, textvariable=self.bom_path).grid(row=0, column=1, sticky="ew", padx=(0, 8), pady=(0, 8))
        ttk.Button(file_panel, text="浏览", command=self.select_bom).grid(row=0, column=2, sticky="ew", pady=(0, 8))

        ttk.Label(file_panel, text="PDF 原理图").grid(row=1, column=0, sticky="w", padx=(0, 8))
        ttk.Entry(file_panel, textvariable=self.pdf_path).grid(row=1, column=1, sticky="ew", padx=(0, 8))
        ttk.Button(file_panel, text="浏览", command=self.select_pdf).grid(row=1, column=2, sticky="ew")

        option_row = ttk.Frame(file_panel)
        option_row.grid(row=2, column=1, sticky="w", pady=(10, 0))
        ttk.Checkbutton(option_row, text="保存为 Excel", variable=self.save_as_excel).pack(side="left")
        ttk.Checkbutton(option_row, text="PDF 添加注解", variable=self.add_annotation).pack(side="left", padx=(16, 0))

        result_panel = ttk.Frame(self, padding=8)
        result_panel.grid(row=2, column=0, sticky="nsew")
        result_panel.rowconfigure(0, weight=1)
        result_panel.columnconfigure(0, weight=1)
        self.result_text = scrolledtext.ScrolledText(result_panel, wrap=tk.WORD, font=("Microsoft YaHei UI", 10), borderwidth=0)
        self.result_text.grid(row=0, column=0, sticky="nsew")

        footer = ttk.Frame(self, style="Content.TFrame")
        footer.grid(row=3, column=0, sticky="ew", pady=(12, 0))
        self.run_button = ttk.Button(footer, text="开始检查", command=self.start_check)
        self.run_button.grid(row=0, column=0, sticky="w")
        self.save_button = ttk.Button(footer, text="保存结果", command=self.save_results, state="disabled")
        self.save_button.grid(row=0, column=1, sticky="w", padx=(8, 0))
        self.progress_var = tk.DoubleVar(value=0)
        self.progress = ttk.Progressbar(footer, variable=self.progress_var, maximum=100)
        self.progress.grid(row=0, column=2, sticky="ew", padx=(12, 8))
        footer.columnconfigure(2, weight=1)
        self.status_var = tk.StringVar(value="就绪")
        ttk.Label(footer, textvariable=self.status_var, width=28).grid(row=0, column=3, sticky="e")

        self.result_text.insert("1.0", "请选择 BOM 文件。PDF 原理图为可选项；不选择 PDF 时仅执行 BOM 数据检查。\n")

    def create_engine(self):
        try:
            from bom_toolbox_core import BOM_Checker

            host = EmbeddedToolFrame(self, self.app_root)
            self.engine = BOM_Checker.BOMCheckerApp(host)
            self.engine.result_text = self.result_text
            self.engine.progress_var = self.progress_var
            self.engine.status_label = ttk.Label(self)
            self.engine.save_results_button = self.save_button
            self.engine.run_button = self.run_button
        except Exception as exc:
            messagebox.showerror("加载失败", f"BOM 检查处理引擎加载失败：\n{exc}")

    def select_bom(self):
        path = filedialog.askopenfilename(
            title="选择 BOM 文件",
            filetypes=[("Excel/CSV 文件", "*.xlsx;*.xls;*.csv"), ("所有文件", "*.*")],
            initialdir=self.last_dir,
        )
        if path:
            self.bom_path.set(path)
            self.last_dir = os.path.dirname(path)

    def select_pdf(self):
        path = filedialog.askopenfilename(
            title="选择 PDF 原理图",
            filetypes=[("PDF 文件", "*.pdf"), ("所有文件", "*.*")],
            initialdir=self.last_dir,
        )
        if path:
            self.pdf_path.set(path)
            self.last_dir = os.path.dirname(path)

    def start_check(self):
        if self.engine is None:
            messagebox.showerror("无法运行", "BOM 检查处理引擎未加载。")
            return
        if not self.bom_path.get():
            messagebox.showinfo("提示", "请先选择 BOM 文件。")
            return

        self.engine.bom_path = self.bom_path.get()
        self.engine.pdf_path = self.pdf_path.get()
        self.engine.save_as_excel_var.set(self.save_as_excel.get())
        self.engine.add_annotation_var.set(self.add_annotation.get())
        self.result_text.config(state="normal")
        self.result_text.delete("1.0", tk.END)
        self.progress_var.set(0)
        self.status_var.set("正在检查...")
        self.run_button.configure(state="disabled")
        self.save_button.configure(state="disabled")
        self.engine.run_check()
        self.polling = True
        self.poll_engine()

    def poll_engine(self):
        if not self.polling or self.engine is None:
            return
        try:
            self.progress_var.set(self.engine.progress_var.get())
            self.status_var.set(self.engine.status_label.cget("text"))
            if not self.engine.processing:
                self.polling = False
                self.run_button.configure(state="normal")
                self.save_button.configure(state="normal")
                return
        except Exception:
            pass
        self.after(300, self.poll_engine)

    def save_results(self):
        if self.engine is None:
            return
        self.engine.save_as_excel_var.set(self.save_as_excel.get())
        self.engine.save_results()


class BOMToolboxApp:
    def __init__(self, root):
        self.root = root
        self.current_tool_id = None
        self.pages = {}
        self.nav_buttons = {}
        self.tool_instances = {}

        self.setup_window()
        self.setup_styles()
        self.build_shell()
        self.show_welcome()

    def setup_window(self):
        self.root.title(f"{APP_TITLE} v{APP_VERSION}")
        self.root.configure(bg="#EEF2F7")
        self.root.minsize(1040, 640)

        width = 1240
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        height = min(740, max(640, screen_height - 140))
        x = max(0, (screen_width - width) // 2)
        y = max(0, (screen_height - height) // 2)
        self.root.geometry(f"{width}x{height}+{x}+{y}")

        for icon_path in (resource_path("DSC01_multi.ico"), resource_path("DSC01.ico"), app_dir() / "icon.ico"):
            if icon_path.exists():
                try:
                    self.root.iconbitmap(str(icon_path))
                    break
                except tk.TclError:
                    pass

        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    def center_dialog(self, dialog, width, height):
        self.root.update_idletasks()
        root_x = self.root.winfo_rootx()
        root_y = self.root.winfo_rooty()
        root_width = max(self.root.winfo_width(), 1)
        root_height = max(self.root.winfo_height(), 1)

        x = root_x + max(0, (root_width - width) // 2)
        y = root_y + max(0, (root_height - height) // 2)

        screen_width = dialog.winfo_screenwidth()
        screen_height = dialog.winfo_screenheight()
        x = min(max(0, x), max(0, screen_width - width))
        y = min(max(0, y), max(0, screen_height - height))
        dialog.geometry(f"{width}x{height}+{x}+{y}")

    def setup_styles(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure(".", font=("Microsoft YaHei UI", 10))
        self.apply_embedded_tool_styles(style)
        style.configure("Shell.TFrame", background="#EEF2F7")
        style.configure("Side.TFrame", background="#111827")
        style.configure("Content.TFrame", background="#FFFFFF")
        style.configure("Brand.TLabel", background="#111827", foreground="#FFFFFF", font=("Microsoft YaHei UI", 18, "bold"))
        style.configure("BrandSub.TLabel", background="#111827", foreground="#CBD5E1", font=("Microsoft YaHei UI", 9))
        style.configure("SideHint.TLabel", background="#111827", foreground="#9CA3AF", font=("Microsoft YaHei UI", 9))
        style.configure("PageTitle.TLabel", background="#FFFFFF", foreground="#111827", font=("Microsoft YaHei UI", 16, "bold"))
        style.configure("PageSub.TLabel", background="#FFFFFF", foreground="#6B7280", font=("Microsoft YaHei UI", 10))
        style.configure("Nav.TButton", padding=(14, 12), anchor="w", font=("Microsoft YaHei UI", 10, "bold"))
        style.configure("NavActive.TButton", padding=(14, 12), anchor="w", font=("Microsoft YaHei UI", 10, "bold"),
                        background="#2563EB", foreground="#FFFFFF")
        style.map("NavActive.TButton",
                  background=[("active", "#1D4ED8"), ("!disabled", "#2563EB")],
                  foreground=[("!disabled", "#FFFFFF")])

    def apply_embedded_tool_styles(self, style=None):
        style = style or ttk.Style()
        button_bg = "#F3F4F6"
        button_border = "#9CA3AF"
        button_active = "#E5E7EB"
        primary_bg = "#2563EB"
        style.configure("TFrame", background="#FFFFFF")
        style.configure("TLabel", background="#FFFFFF")
        style.configure("TLabelframe", background="#FFFFFF")
        style.configure("TLabelframe.Label", background="#FFFFFF")
        style.configure("TCheckbutton", background="#FFFFFF")
        style.configure("TRadiobutton", background="#FFFFFF")
        style.configure(
            "TButton",
            background=button_bg,
            foreground="#111827",
            bordercolor=button_border,
            lightcolor=button_border,
            darkcolor=button_border,
            borderwidth=1,
            relief="raised",
            padding=(10, 5),
        )
        style.map(
            "TButton",
            background=[("disabled", "#F3F4F6"), ("pressed", "#D1D5DB"), ("active", button_active)],
            foreground=[("disabled", "#9CA3AF"), ("!disabled", "#111827")],
            bordercolor=[("focus", "#2563EB"), ("active", "#6B7280"), ("!disabled", button_border)],
            relief=[("pressed", "sunken"), ("!pressed", "raised")],
        )
        style.configure(
            "Primary.TButton",
            background=primary_bg,
            foreground="#FFFFFF",
            bordercolor="#1D4ED8",
            lightcolor="#1D4ED8",
            darkcolor="#1D4ED8",
            borderwidth=1,
            relief="raised",
            padding=(10, 5),
        )
        style.map(
            "Primary.TButton",
            background=[("disabled", "#93C5FD"), ("pressed", "#1E40AF"), ("active", "#1D4ED8")],
            foreground=[("disabled", "#E5E7EB"), ("!disabled", "#FFFFFF")],
            bordercolor=[("!disabled", "#1E40AF")],
            relief=[("pressed", "sunken"), ("!pressed", "raised")],
        )

    def build_shell(self):
        shell = ttk.Frame(self.root, style="Shell.TFrame")
        shell.pack(fill="both", expand=True)
        shell.columnconfigure(1, weight=1)
        shell.rowconfigure(0, weight=1)

        sidebar = ttk.Frame(shell, style="Side.TFrame", width=230, padding=(18, 22))
        sidebar.grid(row=0, column=0, sticky="ns")
        sidebar.grid_propagate(False)

        ttk.Label(sidebar, text="BOM 工具箱", style="Brand.TLabel").pack(anchor="w")
        ttk.Label(sidebar, text=f"V{APP_VERSION} | 小航 2026.12.24", style="BrandSub.TLabel").pack(anchor="w", pady=(8, 24))

        for tool_id, tool in TOOLS.items():
            button = tk.Button(
                sidebar,
                text=tool["title"],
                command=lambda item=tool_id: self.show_tool(item),
                anchor="w",
                font=("Microsoft YaHei UI", 10, "bold"),
                bg="#FFFFFF",
                fg="#111827",
                activebackground="#E5E7EB",
                activeforeground="#111827",
                relief="flat",
                bd=0,
                padx=14,
                pady=12,
            )
            button.pack(fill="x", pady=(0, 10))
            self.nav_buttons[tool_id] = button

        ttk.Label(
            sidebar,
            text="技术支持: XiaoHang_Sky",
            style="SideHint.TLabel",
            wraplength=180,
            justify="left",
        ).pack(side="bottom", anchor="w")

        main = ttk.Frame(shell, style="Content.TFrame")
        main.grid(row=0, column=1, sticky="nsew", padx=(1, 0))
        main.rowconfigure(1, weight=1)
        main.columnconfigure(0, weight=1)

        self.header = ttk.Frame(main, style="Content.TFrame", padding=(24, 20, 24, 12))
        self.header.grid(row=0, column=0, sticky="ew")
        self.page_title = ttk.Label(self.header, text="", style="PageTitle.TLabel")
        self.page_title.pack(anchor="w")
        self.page_subtitle = ttk.Label(self.header, text="", style="PageSub.TLabel")
        self.page_subtitle.pack(anchor="w", pady=(6, 0))

        self.content = ttk.Frame(main, style="Content.TFrame", padding=(6, 6, 6, 6))
        self.content.grid(row=1, column=0, sticky="nsew")
        self.content.rowconfigure(0, weight=1)
        self.content.columnconfigure(0, weight=1)
        self.build_welcome_page()

    def build_welcome_page(self):
        self.welcome_page = ttk.Frame(self.content, style="Content.TFrame", padding=(12, 10))
        self.welcome_page.columnconfigure(0, weight=1)

        for row, (tool_id, tool) in enumerate(TOOLS.items()):
            card = ttk.Frame(self.welcome_page, padding=(18, 14))
            card.grid(row=row, column=0, sticky="ew", pady=(0, 12))
            card.columnconfigure(1, weight=1)
            marker = tk.Canvas(card, width=34, height=34, bg="#FFFFFF", highlightthickness=0)
            marker.grid(row=0, column=0, rowspan=2, padx=(0, 12), sticky="n")
            marker.create_oval(4, 4, 30, 30, fill=tool["accent"], outline="")
            ttk.Label(card, text=tool["title"], font=("Microsoft YaHei UI", 12, "bold")).grid(row=0, column=1, sticky="w")
            ttk.Label(card, text=tool["description"], foreground="#6B7280").grid(row=1, column=1, sticky="w", pady=(4, 0))
            ttk.Button(card, text="进入", command=lambda item=tool_id: self.show_tool(item)).grid(row=0, column=2, rowspan=2, padx=(12, 0))

        info_card = ttk.Frame(self.welcome_page, padding=(18, 14))
        info_card.grid(row=len(TOOLS), column=0, sticky="ew", pady=(6, 0))
        info_card.columnconfigure(0, weight=1)
        ttk.Label(info_card, text="统一更新", font=("Microsoft YaHei UI", 12, "bold")).grid(row=0, column=0, sticky="w")
        ttk.Label(
            info_card,
            text="子工具不单独更新，新版本以 BOM 工具箱整体程序发布。",
            foreground="#6B7280",
        ).grid(row=1, column=0, sticky="w", pady=(4, 0))
        action_row = ttk.Frame(info_card)
        action_row.grid(row=0, column=1, rowspan=2, sticky="e", padx=(16, 0))
        ttk.Button(action_row, text="功能介绍", command=self.show_feature_intro).pack(side="left", padx=(0, 8))
        ttk.Button(action_row, text="检查更新", command=self.show_update_options).pack(side="left")

    def show_welcome(self):
        for page in self.pages.values():
            page.grid_remove()
        self.welcome_page.grid(row=0, column=0, sticky="nsew")
        self.header.grid()
        self.current_tool_id = None
        self.page_title.configure(text="BOM 工具箱")
        self.page_subtitle.configure(text="将 BOM 替代料、BOM 检查和 BOM 比对整合到同一个窗口内，配置与更新统一管理。")
        self.root.title(f"{APP_TITLE} v{APP_VERSION}")
        try:
            self.root.config(menu="")
        except tk.TclError:
            pass
        for button in self.nav_buttons.values():
            button.configure(bg="#FFFFFF", fg="#111827", activebackground="#E5E7EB", activeforeground="#111827")

    def show_feature_intro(self):
        dialog = tk.Toplevel(self.root)
        dialog.title("功能介绍")
        self.center_dialog(dialog, 620, 430)
        dialog.minsize(540, 400)
        dialog.transient(self.root)
        dialog.configure(bg="#FFFFFF")

        container = ttk.Frame(dialog, padding=(24, 20))
        container.pack(fill="both", expand=True)
        container.columnconfigure(0, weight=1)

        ttk.Label(container, text="BOM 工具箱功能介绍", style="PageTitle.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(
            container,
            text="三个工具在同一程序内切换使用，配置与更新由主程序统一管理。",
            foreground="#6B7280",
            wraplength=540,
        ).grid(row=1, column=0, sticky="w", pady=(6, 18))

        intro_items = [
            ("BOM 替代料", "根据替代料关系表处理 BOM，生成带替代料信息的新 BOM；也可单独合并相同物料位号。"),
            ("BOM 检查", "检查 BOM 数据一致性；可选 PDF 原理图，生成位号标注 PDF 和检查报告。"),
            ("BOM 比对", "按类型、位号或料号筛选差异，联动定位两份 BOM 的源行，导出完整报告及 Excel 明细。"),
        ]

        for row, (title, desc) in enumerate(intro_items, start=2):
            item = ttk.Frame(container, padding=(0, 6))
            item.grid(row=row, column=0, sticky="ew", pady=(0, 6))
            item.columnconfigure(1, weight=1)
            marker = tk.Canvas(item, width=18, height=18, bg="#FFFFFF", highlightthickness=0)
            marker.grid(row=0, column=0, rowspan=2, sticky="n", padx=(0, 10), pady=(2, 0))
            marker.create_oval(3, 3, 15, 15, fill=TOOLS[list(TOOLS.keys())[row - 2]]["accent"], outline="")
            ttk.Label(item, text=title, font=("Microsoft YaHei UI", 11, "bold")).grid(row=0, column=1, sticky="w")
            ttk.Label(item, text=desc, foreground="#4B5563", wraplength=500).grid(row=1, column=1, sticky="w", pady=(3, 0))

        button_row = ttk.Frame(container)
        button_row.grid(row=5, column=0, sticky="e", pady=(16, 0))
        ttk.Button(button_row, text="关闭", command=dialog.destroy).pack(side="left")

    def show_tool(self, tool_id):
        if tool_id == self.current_tool_id:
            return

        self.header.grid_remove()
        self.welcome_page.grid_remove()
        for page in self.pages.values():
            page.grid_remove()

        page = self.pages.get(tool_id)
        if page is None:
            self.apply_embedded_tool_styles()
            page = EmbeddedToolFrame(self.content, self.root, bg="#FFFFFF")
            page.grid(row=0, column=0, sticky="nsew")
            self.pages[tool_id] = page
            self.show_loading(page, tool_id)
            self.root.update_idletasks()
            for child in page.winfo_children():
                child.destroy()
            self.load_tool(tool_id, page)
            self.apply_embedded_tool_styles()
        else:
            self.apply_embedded_tool_styles()
            page.grid(row=0, column=0, sticky="nsew")
            page.update_idletasks()

        try:
            self.root.config(menu=page.active_menu if page.active_menu is not None else "")
        except tk.TclError:
            pass

        self.current_tool_id = tool_id
        self.page_title.configure(text=TOOLS[tool_id]["title"])
        self.page_subtitle.configure(text=TOOLS[tool_id]["description"])
        self.root.title(f"{APP_TITLE} - {TOOLS[tool_id]['title']}")

        for key, button in self.nav_buttons.items():
            if key == tool_id:
                button.configure(bg="#2563EB", fg="#FFFFFF", activebackground="#1D4ED8", activeforeground="#FFFFFF")
            else:
                button.configure(bg="#FFFFFF", fg="#111827", activebackground="#E5E7EB", activeforeground="#111827")

    def show_loading(self, page, tool_id):
        loading = ttk.Frame(page, padding=28)
        loading.pack(fill="both", expand=True)
        ttk.Label(
            loading,
            text=f"正在加载 {TOOLS[tool_id]['title']}...",
            font=("Microsoft YaHei UI", 13, "bold"),
        ).pack(anchor="w")
        ttk.Label(
            loading,
            text="首次进入会导入数据处理库，请稍候。",
            foreground="#6B7280",
        ).pack(anchor="w", pady=(8, 0))

    def load_tool(self, tool_id, page):
        try:
            if tool_id == "swap":
                from bom_toolbox_core import BOMSwap

                if hasattr(BOMSwap, "setup_logging"):
                    BOMSwap.setup_logging()
                BOMSwap.create_gui(parent=page, embedded=True)
                self.tool_instances[tool_id] = BOMSwap
                return

            if tool_id == "checker":
                from bom_toolbox_core import BOM_Checker

                self.tool_instances[tool_id] = BOM_Checker.BOMCheckerApp(page)
                return

            if tool_id == "comparer":
                from bom_toolbox_core import bom_comparer

                self.tool_instances[tool_id] = bom_comparer.BOMComparerGUI(page)
                return

        except Exception as exc:
            for child in page.winfo_children():
                child.destroy()
            error_box = ttk.Frame(page, padding=24)
            error_box.pack(fill="both", expand=True)
            ttk.Label(error_box, text="功能界面加载失败", font=("Microsoft YaHei UI", 13, "bold")).pack(anchor="w")
            ttk.Label(error_box, text=str(exc), wraplength=720, foreground="#B91C1C").pack(anchor="w", pady=(10, 0))
            messagebox.showerror("加载失败", f"{TOOLS[tool_id]['title']} 加载失败：\n{exc}")

    def show_update_options(self):
        dialog = tk.Toplevel(self.root)
        dialog.title("统一更新")
        self.center_dialog(dialog, 640, 420)
        dialog.minsize(560, 360)
        dialog.transient(self.root)
        dialog.configure(bg="#FFFFFF")

        container = ttk.Frame(dialog, padding=(24, 20))
        container.pack(fill="both", expand=True)
        container.columnconfigure(0, weight=1)
        container.rowconfigure(3, weight=1)

        status_var = tk.StringVar(value="正在检查 BOM 工具箱统一更新...")
        ttk.Label(container, text="BOM 工具箱统一更新", style="PageTitle.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(
            container,
            text="子工具不再单独更新；新版本会以 BOM 工具箱整体程序发布。",
            foreground="#6B7280",
        ).grid(row=1, column=0, sticky="w", pady=(6, 14))
        ttk.Label(container, textvariable=status_var, foreground="#2563EB").grid(row=2, column=0, sticky="w")

        detail_text = scrolledtext.ScrolledText(container, height=10, wrap=tk.WORD, font=("Microsoft YaHei UI", 9))
        detail_text.grid(row=3, column=0, sticky="nsew", pady=(10, 12))
        detail_text.insert(tk.END, f"当前版本：V{APP_VERSION}\n更新源：{UNIFIED_UPDATE_REPO}\n\n正在连接更新服务，请稍候...")
        detail_text.configure(state="disabled")

        button_row = ttk.Frame(container)
        button_row.grid(row=4, column=0, sticky="e")
        open_button = ttk.Button(button_row, text="打开下载页面", state="disabled")
        open_button.pack(side="left", padx=(0, 8))
        ttk.Button(button_row, text="关闭", command=dialog.destroy).pack(side="left")

        def set_detail(text):
            detail_text.configure(state="normal")
            detail_text.delete("1.0", tk.END)
            detail_text.insert(tk.END, text)
            detail_text.configure(state="disabled")

        def finish(result):
            if not dialog.winfo_exists():
                return

            if result["error"]:
                status_var.set("检查更新失败")
                set_detail(result["error"])
                return

            if result["has_update"]:
                status_var.set(f"发现新版本 V{result['latest_version']}")
                detail = (
                    f"当前版本：V{APP_VERSION}\n"
                    f"最新版本：V{result['latest_version']}\n"
                    f"更新方式：统一更新 BOM 工具箱整体程序\n\n"
                    f"更新内容：\n{result['changelog'] or '无更新说明'}"
                )
                set_detail(detail)
                open_button.configure(state="normal", command=lambda: webbrowser.open(result["download_url"]))
            else:
                status_var.set("当前已是最新版本")
                set_detail(
                    f"当前版本：V{APP_VERSION}\n"
                    f"最新版本：V{result['latest_version']}\n\n"
                    "BOM 工具箱当前无需更新。"
                )

        def worker():
            result = self.check_unified_update()
            self.root.after(0, lambda: finish(result))

        threading.Thread(target=worker, daemon=True).start()

    def check_unified_update(self):
        try:
            try:
                import requests as http_requests
            except ImportError:
                from bom_toolbox_core.optional_dependency_compat import requests as http_requests
            try:
                from packaging import version as version_parser
            except ImportError:
                from bom_toolbox_core.optional_dependency_compat import version as version_parser

            response = http_requests.get(
                UNIFIED_UPDATE_API_URL,
                headers={"User-Agent": "BOM-Toolbox-Update-Checker"},
                timeout=15,
            )
            if response.status_code != 200:
                return {
                    "error": f"无法获取更新信息，HTTP 状态码：{response.status_code}\n\n请确认更新源是否可访问：\n{UNIFIED_UPDATE_REPO}",
                    "has_update": False,
                    "latest_version": APP_VERSION,
                    "download_url": "",
                    "changelog": "",
                }

            data = response.json()
            latest_version = str(data.get("tag_name", APP_VERSION)).lstrip("vV")
            download_url = data.get("html_url", "")
            for asset in data.get("assets", []):
                name = asset.get("name", "").lower()
                if name.endswith(".exe") or name.endswith(".zip"):
                    download_url = asset.get("browser_download_url", download_url)
                    break

            return {
                "error": "",
                "has_update": version_parser.parse(latest_version) > version_parser.parse(APP_VERSION),
                "latest_version": latest_version,
                "download_url": download_url or f"https://github.com/{UNIFIED_UPDATE_REPO}/releases/latest",
                "changelog": data.get("body", ""),
            }
        except Exception as exc:
            return {
                "error": f"检查更新时出错：{exc}\n\n请检查网络连接，或稍后再试。",
                "has_update": False,
                "latest_version": APP_VERSION,
                "download_url": "",
                "changelog": "",
            }

    def on_close(self):
        if messagebox.askokcancel("退出", "确定退出 BOM 工具箱？"):
            self.root.destroy()


def main():
    freeze_support()
    if sys.platform == "win32":
        try:
            mp.set_start_method("spawn")
        except RuntimeError:
            pass

    if sys.argv[1:] == ["--self-test"]:
        from bom_toolbox_core.desktop_selftest import run
        try:
            run(BOMToolboxApp)
        except Exception:
            if sys.stderr is not None:
                import traceback
                traceback.print_exc()
            raise SystemExit(1)
        return
    os.chdir(app_dir())
    root = tk.Tk()
    BOMToolboxApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()

