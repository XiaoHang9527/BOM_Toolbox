"""Paged source previews and a filterable, read-only view of a comparison."""
from collections import Counter
from tkinter import ttk, scrolledtext
import tkinter as tk

from .differences import ALL, COLUMNS, filtered

SIZE = 200


class Pager:
    def __init__(self, parent, render):
        self.render = render
        self.page = 0
        self.count = 0
        self.bar = ttk.Frame(parent)
        self.prev = ttk.Button(self.bar, text="上页", width=5, command=lambda: self.show(self.page-1))
        self.prev.pack(side="left")
        self.label = ttk.Label(self.bar, text="0 / 0", anchor="center")
        self.label.pack(side="left", padx=5)
        self.next = ttk.Button(self.bar, text="下页", width=5, command=lambda: self.show(self.page+1))
        self.next.pack(side="left")
        self.show(0, 0)

    def show(self, page, count=None):
        if count is not None:
            self.count = count
        pages = (self.count + SIZE - 1) // SIZE
        self.page = max(0, min(page, pages-1))
        self.label.config(text=f"{self.page+1 if pages else 0} / {pages}")
        self.prev.config(state="normal" if self.page else "disabled")
        self.next.config(state="normal" if self.page+1 < pages else "disabled")
        self.render(self.page*SIZE, min(self.count, (self.page+1)*SIZE))


class SourceView:
    def __init__(self, parent, tree, search):
        self.tree = tree
        self.rows = {}
        self.marked = set()
        self.tree.tag_configure("linked", background="#FFEBB5", foreground="#6C4000")
        self.tree.tag_configure("evenrow", background="#F3F7FB")
        self.tree.tag_configure("dnp", foreground="#9A4A08")
        self.tree.configure(show="tree headings")
        self.tree.heading("#0", text="源行")
        self.tree.column("#0", width=59, minwidth=48, anchor="center", stretch=False)
        self.tree.bind("<Double-1>", lambda event: self._search(event, search))
        bar = ttk.Frame(parent)
        bar.pack(side="bottom", fill="x", padx=3, pady=1, before=parent.winfo_children()[0])
        self.pager = Pager(bar, self.render)
        self.pager.bar.pack(side="right")
        self.info = ttk.Label(bar, text="尚未导入", foreground="#4B6279")
        self.info.pack(side="left", fill="x", expand=True)

    def _search(self, event, search):
        item = self.tree.identify_row(event.y)
        if item:
            search(self.tree.set(item, "P/N"))
        return "break"

    def set_data(self, preview, flags, numbers):
        self.data = preview.to_numpy(copy=False)
        self.flags, self.numbers = flags, numbers
        self.rows = {n: i for i, n in enumerate(numbers)}
        self.marked = set()
        self.info.config(text=f"共 {len(numbers):,} 行")
        self.pager.show(0, len(numbers))

    def render(self, start, stop):
        tree = self.tree
        tree.delete(*tree.get_children())
        for i in range(start, stop):
            n = self.numbers[i]
            tag = "linked" if n in self.marked else self._tag(i)
            tree.insert("", "end", iid=str(n), text=str(n),
                        values=[str(v) for v in self.data[i]], tags=(tag,))
        tree.yview_moveto(0)

    def _tag(self, i):
        return "dnp" if self.flags[i] else ("oddrow" if i % 2 else "evenrow")

    def locate(self, lines, clear=False):
        if not self.rows:
            return
        tree = self.tree
        tree.selection_remove(*tree.selection())
        old = self.marked
        self.marked = {n for n in lines if n in self.rows}
        first = next((n for n in lines if n in self.marked), None)
        page = self.rows[first] // SIZE if first is not None else self.pager.page
        if page != self.pager.page:
            self.pager.show(page)
        else:
            for n in old ^ self.marked:
                if tree.exists(str(n)):
                    tag = "linked" if n in self.marked else self._tag(self.rows[n])
                    tree.item(str(n), tags=(tag,))
        if first is not None:
            tree.see(str(first))
        note = f"关联 {len(self.marked)} 行" if self.marked else "无对应行"
        self.info.config(text=f"共 {len(self.rows):,} 行" + ("" if clear else f"  ·  {note}"))


class DifferenceView(ttk.Frame):
    def __init__(self, parent, locate):
        super().__init__(parent, padding=(5, 4))
        self.locate = locate
        self.pending = None
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)
        controls = ttk.Frame(self)
        controls.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 4))
        self.kind = tk.StringVar(self, ALL)
        self.query = tk.StringVar(self)
        self.box = ttk.Combobox(controls, width=14, state="readonly", textvariable=self.kind)
        self.box.pack(side="left")
        self.box.bind("<<ComboboxSelected>>", self.refresh)
        ttk.Label(controls, text="查找").pack(side="left", padx=(10, 5))
        entry = ttk.Entry(controls, textvariable=self.query, width=16)
        entry.pack(side="left", fill="x", expand=True)
        entry.bind("<Return>", self.refresh)
        ttk.Button(controls, text="重置", width=5, command=lambda: self.search("")).pack(side="left", padx=4)
        self.count = ttk.Label(controls, foreground="#1D5489")
        self.count.pack(side="left", padx=5)
        self.tree = ttk.Treeview(self, show="headings", columns=COLUMNS, selectmode="browse", height=4)
        for name, width in zip(COLUMNS, (112, 86, 118, 166, 166, 72, 72)):
            self.tree.heading(name, text=name)
            self.tree.column(name, width=width, minwidth=56, anchor="w")
        for tag, bg, fg in (("新增", "#E9F8EF", "#105F3A"), ("移除", "#FEF0EE", "#982E28"),
                            ("修改", "#FFF6E5", "#794000"), ("装配", "#F3F0FC", "#503D89")):
            self.tree.tag_configure(tag, background=bg, foreground=fg)
        self.tree.grid(row=1, column=0, sticky="nsew")
        for orient, row, col, sticky, axis in (("vertical", 1, 1, "ns", "y"), ("horizontal", 2, 0, "ew", "x")):
            scroll = ttk.Scrollbar(self, orient=orient, command=getattr(self.tree, axis+"view"))
            scroll.grid(row=row, column=col, sticky=sticky)
            self.tree.configure(**{axis+"scrollcommand": scroll.set})
        self.pager = Pager(controls, self.render)
        self.pager.bar.pack(side="right")
        self.tree.bind("<<TreeviewSelect>>", self.select)
        self.tree.bind("<Double-1>", self.detail)
        self.tree.bind("<Return>", self.detail)
        self.tree.bind("<Control-c>", self.copy)
        self.query.trace_add("write", self.schedule)
        self.set_data(None)

    def set_data(self, items):
        self.items = items
        counts = Counter(d.kind for d in items or ())
        self.box.config(values=(ALL, *sorted(counts)))
        self.search("")

    def schedule(self, *_):
        if self.pending:
            self.after_cancel(self.pending)
        self.pending = self.after(200, self.refresh)

    def search(self, text):
        self.kind.set(ALL)
        self.query.set(text)
        self.refresh()

    def refresh(self, *_):
        if self.pending:
            self.after_cancel(self.pending)
            self.pending = None
        self.matches = filtered(self.items or [], self.kind.get(), self.query.get())
        self.locate(None)
        self.pager.show(0, len(self.matches))
        note = f"{len(self.matches):,} / {len(self.items or []):,} 条"
        if self.items is None:
            note = "等待比对"
        elif not self.items:
            note = "未发现差异"
        elif not self.matches:
            note = "无匹配项"
        self.count.config(text=note)

    def render(self, start, stop):
        self.tree.delete(*self.tree.get_children())
        for i in range(start, stop):
            change = self.matches[i]
            tag = change.kind[:2]
            if tag not in ("新增", "移除"):
                tag = "装配" if "贴装" in change.kind else "修改"
            self.tree.insert("", "end", iid=str(i), tags=(tag,), values=change.values())
        self.tree.yview_moveto(0)

    def current(self):
        selected = self.tree.selection()
        if selected:
            return self.matches[int(selected[0])]

    def select(self, *_):
        self.locate(self.current())

    def copy(self, *_):
        change = self.current()
        if change:
            self.clipboard_clear()
            self.clipboard_append("\t".join(change.values()))
        return "break"

    def detail(self, event):
        if event.keysym != "Return" and not self.tree.identify_row(event.y):
            return
        change = self.current()
        if not change:
            return
        win = tk.Toplevel(self)
        win.title("差异详情")
        win.transient(self.winfo_toplevel())
        text = scrolledtext.ScrolledText(win, width=68, height=18, wrap="word", padx=15, pady=12)
        text.pack(expand=True, fill="both")
        text.insert("end", "\n\n".join(f"{k}    {v or '—'}" for k, v in zip(COLUMNS, change.values())))
        text.config(state="disabled")
        win.bind("<Escape>", lambda _: win.destroy())
        return "break"

