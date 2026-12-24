"""The shared Windows import dialog. Saved templates contain only column names and rules."""
import re
import tkinter as tk
from tkinter import messagebox, simpledialog, ttk
from pathlib import Path

from openpyxl.utils import get_column_letter

from bom_toolbox_core import shared_config
from bom_toolbox_core.bom_excel_compat import (
    HEADER_LIMIT, _key, _labels, guess_columns, guess_header, inspect_tables
)
from bom_toolbox_core.import_rules import default_status, default_tokens, expand, normalized

FIELDS = {"pn": "料号", "reference": "位号", "quantity": "数量", "item": "序号",
          "part": "零件", "description": "描述", "mfr_pn": "厂商料号", "manufacturer": "制造商",
          "attribute": "替代属性"}
AUTO = "自动识别"
EMPTY = "不使用"


def _templates():
    data = shared_config._read_json(shared_config.get_config_path()).get("import_templates", {})
    return data if isinstance(data, dict) else {}


def store_template(kind, name, template):
    """Replace or delete one named mapping without replacing the other tool settings."""
    data = _templates()
    records = data.setdefault(kind, {})
    if template is None:
        records.pop(name, None)
    else:
        records[name] = template
    shared_config.save_section("import_templates", data)


def make_template(options):
    labels = options["labels"]

    def identify(i):
        label = labels[i]
        if not _key(label):
            raise ValueError("模板不能保存无名列，请先给该列添加表头。")
        if sum(_key(x) == _key(label) for x in labels) > 1:
            raise ValueError(f"列名「{label}」有重复，可按列号单次导入，保存模板前请先区分列名。")
        return label

    item = {"columns": {key: identify(i) for key, i in options["columns"].items()}}
    if "expand_ranges" in options:
        status = options.get("dnp_column")
        item.update(expand_ranges=options["expand_ranges"], dnp_tokens=options["dnp_tokens"],
                    dnp_column=identify(status) if status is not None else None)
    return item


def apply_template(item, labels):
    """Resolve by header, not by column order. Never silently reuse a missing status field."""
    def locate(name):
        choices = [i for i, label in enumerate(labels) if _key(label) == _key(name)]
        if len(choices) != 1:
            raise ValueError(f"模板中的「{name}」缺失或重名，请重新选择表头或使用自动识别。")
        return choices[0]

    cols = {field: locate(name) for field, name in item["columns"].items()}
    status = item.get("dnp_column")
    return {**item, "columns": cols, "dnp_column": locate(status) if status else None}


def choose_options(parent, path, mapping, required=("pn", "reference")):
    try:
        from .desktop_jobs import run_job
        samples, active = run_job(parent, "正在读取工作表和表头…", lambda: inspect_tables(path, mapping, required))
        if not samples:
            raise ValueError("文件没有可见的工作表。")
        dialog = ImportDialog(parent, path, mapping, required, samples, active)
        parent.wait_window(dialog)
        return dialog.result
    except Exception as exc:
        messagebox.showerror("无法预览", str(exc), parent=parent.winfo_toplevel())
        return None


class ImportDialog(tk.Toplevel):
    def __init__(self, parent, path, mapping, required, samples, active):
        super().__init__(parent)
        self.withdraw()
        self.result = None
        self.mapping, self.required, self.samples = mapping, required, samples
        self.kind = "sub" if "attribute" in required else "bom"
        self.fields = list(required) + [k for k in FIELDS if k not in required and
                         (k != "attribute" if self.kind == "bom" else k not in ("reference", "quantity", "item"))]
        self.title("导入预览 · " + Path(path).name)
        owner = parent.winfo_toplevel()
        if owner.winfo_viewable():
            self.transient(owner)
        self.protocol("WM_DELETE_WINDOW", self.destroy)
        self.bind("<Escape>", lambda _: self.destroy())
        self.columnconfigure(0, weight=1)
        self.rowconfigure(3, weight=1)
        self.sheet = tk.StringVar(self)
        self.header = tk.StringVar(self)
        self.tpl = tk.StringVar(self, AUTO)
        self.expand = tk.BooleanVar(self, True)
        self.tokens = tk.StringVar(self)
        self.note = tk.StringVar(self)
        self.blocked = ""
        self._building = False
        self.controls = {}
        self.default_rows = {name: guess_header(rows, mapping, required) for name, rows in samples.items()}

        def rank(name):
            n = self.default_rows[name]
            rows = samples[name]
            detected, _ = guess_columns(_labels(rows[n-1]), mapping) if len(rows) >= n else ({}, [])
            return (sum(k in detected for k in required), any(_labels(r) for r in rows[n:]),
                    name == active, len(detected))
        self.sheet.set(max(samples, key=rank))
        top = ttk.Frame(self, padding=(16, 12, 16, 4))
        top.grid(row=0, column=0, sticky="ew")
        top.columnconfigure(1, weight=1)
        top.columnconfigure(5, weight=1)
        ttk.Label(top, text="工作表").grid(row=0, column=0, sticky="w")
        sheets = ttk.Combobox(top, state="readonly", textvariable=self.sheet, values=list(samples), width=16)
        sheets.grid(row=0, column=1, sticky="ew", padx=(6, 14))
        sheets.bind("<<ComboboxSelected>>", self.select_sheet)
        ttk.Label(top, text="表头行").grid(row=0, column=2)
        self.numbers = ttk.Combobox(top, state="readonly", textvariable=self.header, width=5)
        self.numbers.grid(row=0, column=3, padx=(6, 14))
        self.numbers.bind("<<ComboboxSelected>>", self.select_header)
        ttk.Label(top, text="模板").grid(row=0, column=4)
        self.templates = ttk.Combobox(top, state="readonly", textvariable=self.tpl, width=16)
        self.templates.grid(row=0, column=5, sticky="ew", padx=6)
        self.templates.bind("<<ComboboxSelected>>", self.select_template)
        self.save_button = ttk.Button(top, text="另存模板", command=self.save, width=10)
        self.save_button.grid(row=0, column=6, padx=3)
        self.remove = ttk.Button(top, text="删除", command=self.delete, width=6)
        self.remove.grid(row=0, column=7, padx=(3, 0))
        self.load_templates()
        fields = ttk.LabelFrame(self, text="列映射   * 为必选", padding=(10, 6))
        fields.grid(row=1, column=0, padx=16, pady=5, sticky="ew")
        for i, key in enumerate(self.fields):
            row, col = divmod(i, 3)
            fields.columnconfigure(col*2+1, weight=1)
            label = FIELDS[key] + (" *" if key in self.required else "")
            ttk.Label(fields, text=label).grid(row=row, column=col*2, sticky="e", pady=3, padx=(6, 3))
            box = ttk.Combobox(fields, state="readonly", width=16)
            box.grid(row=row, column=col*2+1, sticky="ew", padx=(3, 8), pady=3)
            box.bind("<<ComboboxSelected>>", self.refresh)
            self.controls[key] = box
        if self.kind == "bom":
            rules = ttk.Frame(self, padding=(16, 4))
            rules.grid(row=2, column=0, sticky="ew")
            rules.columnconfigure(4, weight=1)
            ttk.Checkbutton(rules, text="展开位号范围", variable=self.expand, command=self.refresh).grid(row=0, column=0)
            ttk.Label(rules, text="贴装状态列").grid(row=0, column=1, padx=(14, 5))
            self.status = ttk.Combobox(rules, state="readonly", width=15)
            self.status.grid(row=0, column=2)
            self.status.bind("<<ComboboxSelected>>", self.select_status)
            ttk.Label(rules, text="不贴装值").grid(row=0, column=3, padx=(14, 5))
            self.entry = ttk.Entry(rules, textvariable=self.tokens, width=24)
            self.entry.grid(row=0, column=4, sticky="ew")
            self.tokens.trace_add("write", self.refresh)
            ttk.Label(rules, text="仅展开 R1-R3、C01~C03 等同前缀范围。状态按整格匹配，多个值用逗号分隔，可自行添加 NC 或选贴。",
                      foreground="#56657B").grid(row=1, column=0, columnspan=5, sticky="w", pady=(5, 0))
        preview = ttk.LabelFrame(self, text="数据预览 · 表头后 12 行", padding=6)
        preview.grid(row=3, column=0, sticky="nsew", padx=16, pady=6)
        preview.columnconfigure(0, weight=1)
        preview.rowconfigure(0, weight=1)
        self.tree = ttk.Treeview(preview, show="headings", height=9)
        self.tree.tag_configure("dnp", background="#FFF3CF", foreground="#704B00")
        self.tree.grid(row=0, column=0, sticky="nsew")
        y = ttk.Scrollbar(preview, command=self.tree.yview)
        y.grid(row=0, column=1, sticky="ns")
        x = ttk.Scrollbar(preview, orient="horizontal", command=self.tree.xview)
        x.grid(row=1, column=0, sticky="ew")
        self.tree.configure(xscrollcommand=x.set, yscrollcommand=y.set)
        footer = ttk.Frame(self, padding=(16, 4, 16, 12))
        footer.grid(row=4, column=0, sticky="ew")
        footer.columnconfigure(0, weight=1)
        self.info = ttk.Label(footer, textvariable=self.note, foreground="#215A83", wraplength=575)
        self.info.grid(row=0, column=0, sticky="w")
        ttk.Button(footer, text="取消", command=self.destroy, width=9).grid(row=0, column=1, padx=8)
        self.confirm = ttk.Button(footer, text="确认导入", command=self.accept, width=12)
        self.confirm.grid(row=0, column=2)
        self.select_sheet()
        w, h = min(1000, self.winfo_screenwidth()-40), min(680, self.winfo_screenheight()-85)
        self.geometry(f"{w}x{h}+{(self.winfo_screenwidth()-w)//2}+{(self.winfo_screenheight()-h)//2}")
        self.minsize(min(830, w), min(520, h))
        self.deiconify()
        self.grab_set()
        self.focus_set()

    def load_templates(self):
        self.records = _templates().get(self.kind, {})
        self.templates.configure(values=[AUTO, *sorted(self.records)])

    def select_sheet(self, *_):
        name = self.sheet.get()
        self.numbers.configure(values=list(range(1, max(1, min(HEADER_LIMIT, len(self.samples[name])))+1)))
        self.header.set(str(self.default_rows[name]))
        self.select_template()

    def select_template(self, *_):
        # The same supplier may prepend a different number of title rows.
        name = self.tpl.get()
        if name in self.records:
            rows = self.samples[self.sheet.get()]
            for n, row in enumerate(rows[:HEADER_LIMIT], 1):
                try:
                    apply_template(self.records[name], _labels(row))
                except (ValueError, KeyError, TypeError):
                    continue
                self.header.set(str(n))
                break
        self.select_header()

    def select_header(self, *_):
        self._building = True
        self.blocked = ""
        rows, n = self.samples[self.sheet.get()], int(self.header.get())
        self.labels = _labels(rows[n-1]) if n <= len(rows) else []
        self.choices = [EMPTY] + [f"{get_column_letter(i+1)} · {name or '无名列'}" for i, name in enumerate(self.labels)]
        cols, conflicts = guess_columns(self.labels, self.mapping)
        status = default_status(self.labels)
        opt = {}
        if self.tpl.get() != AUTO:
            try:
                opt = apply_template(self.records[self.tpl.get()], self.labels)
                cols, status = opt["columns"], opt["dnp_column"]
            except (ValueError, KeyError, TypeError) as exc:
                self.blocked = str(exc)
        elif conflicts:
            cols = {k: i for k, i in cols.items() if self.labels[i] not in conflicts}
        self.remove.configure(state="disabled" if self.tpl.get() == AUTO else "normal")
        for key, box in self.controls.items():
            box.configure(values=self.choices)
            box.current(cols.get(key, -1)+1)
        if self.kind == "bom":
            self.status.configure(values=self.choices)
            self.status.current(0 if status is None else status+1)
            self.expand.set(opt.get("expand_ranges", True))
            self.select_status()
            if "dnp_tokens" in opt:
                self.tokens.set(", ".join(opt["dnp_tokens"]))
        self._building = False
        self.refresh()

    def select_status(self, *_):
        i = self.status.current()-1
        self.entry.configure(state="normal" if i >= 0 else "disabled")
        self.tokens.set(", ".join(default_tokens(self.labels[i])) if i >= 0 else "")

    def options(self):
        columns = {k: b.current()-1 for k, b in self.controls.items() if b.current() > 0}
        result = dict(sheet=self.sheet.get(), header=int(self.header.get()), labels=self.labels, columns=columns)
        if self.kind == "bom":
            index = self.status.current()-1
            tokens = [x.strip() for x in re.split("[,，;；、]", self.tokens.get()) if x.strip()]
            result.update(expand_ranges=self.expand.get(), dnp_column=index if index >= 0 else None,
                          dnp_tokens=tokens)
        return result

    def refresh(self, *_):
        if self._building:
            return
        opt = self.options()
        cols, status = opt["columns"], opt.get("dnp_column")
        tokens = {normalized(t) for t in opt.get("dnp_tokens", [])}
        missing = [FIELDS[k] for k in self.required if k not in cols]
        problem = self.blocked
        if not problem:
            if missing:
                problem = "请指定" + "、".join(missing) + "列，重名表头按列号选择。"
            elif len(set(cols.values())) != len(cols):
                problem = "不同字段不能使用同一列。"
            elif status is not None and not tokens:
                problem = "请填写不贴装值，或将贴装状态列改为“不使用”。"
        self.tree.delete(*self.tree.get_children())
        preview = [("行号", 56), ("判定", 88)]
        order = list(dict.fromkeys([*cols.values(), *([] if status is None else [status]),
                                    *range(len(self.labels))]))
        # Make projected keys visible first even when they are far to the right.
        for i in order[:60]:
            name = self.choices[i+1]
            preview.append((name, 240 if i == cols.get("reference") else 146))
        ids = [f"c{i}" for i in range(len(preview))]
        self.tree.configure(columns=ids)
        for id_, (name, width) in zip(ids, preview):
            self.tree.heading(id_, text=name)
            self.tree.column(id_, width=width, stretch=False, anchor="w")
        header = opt["header"]
        expanded = excluded = count = 0
        for n, row in enumerate(self.samples[opt["sheet"]][header:header+12], header+1):
            if not _labels(row) or _labels(row) == self.labels:
                continue
            values = ["" if x is None else str(x) for x in row]
            values += [""] * max(0, len(self.labels)-len(values))
            dnp = status is not None and normalized(values[status]) in tokens
            excluded += int(dnp)
            if "reference" in cols and opt.get("expand_ranges"):
                i = cols["reference"]
                try:
                    result = expand(values[i])
                    expanded += int(result != values[i])
                    values[i] = result
                except ValueError as exc:
                    problem = f"第 {n} 行，{exc}"
            count += 1
            mark = "关系表" if self.kind == "sub" else ("不贴装" if dnp else "保留")
            self.tree.insert("", "end", values=[n, mark] + [values[i][:500] for i in order[:60]],
                             tags=("dnp",) if dnp else ())
        summary = f"预览 {count} 行"
        if self.kind == "bom":
            summary += f"    展开 {expanded} 行    不贴装 {excluded} 行"
        if not count and not problem:
            summary += "    未见数据，请核对表头行"
        if len(order) > 60:
            summary += "    仅显示前 60 列"
        self.note.set(problem or summary + "    导入时处理整张表")
        self.info.configure(foreground="#B42318" if problem else "#215A83")
        self.confirm.configure(state="disabled" if problem else "normal")
        self.save_button.configure(state="disabled" if problem else "normal")

    def save(self):
        if self.confirm.instate(["disabled"]):
            return
        name = simpledialog.askstring("另存模板", "模板名称", parent=self)
        if name is None:
            return
        name = name.strip()
        if not name or name == AUTO:
            messagebox.showwarning("模板", "请填写其他名称。", parent=self)
            return
        if name in self.records and not messagebox.askyesno("更新模板", f"覆盖「{name}」？", parent=self):
            return
        try:
            store_template(self.kind, name, make_template(self.options()))
            self.load_templates()
            self.tpl.set(name)
            self.remove.configure(state="normal")
            self.note.set(f"已保存模板「{name}」。")
        except (ValueError, OSError) as exc:
            messagebox.showerror("模板未保存", str(exc), parent=self)

    def delete(self):
        name = self.tpl.get()
        if name in self.records and messagebox.askyesno("删除模板", f"删除「{name}」？", parent=self):
            try:
                store_template(self.kind, name, None)
            except OSError as exc:
                messagebox.showerror("删除失败", str(exc), parent=self)
                return
            self.load_templates()
            self.tpl.set(AUTO)
            self.select_header()

    def accept(self):
        if not self.confirm.instate(["disabled"]):
            self.result = self.options()
            self.destroy()
