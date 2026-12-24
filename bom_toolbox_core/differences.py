"""Structured comparison output. Lines are physical Excel rows or CSV record numbers."""
from dataclasses import dataclass
from itertools import zip_longest
from pathlib import Path
import os
import tempfile

import openpyxl
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

COLUMNS = ("差异类型", "位号", "料号", "基准 A", "对比 B", "A 源行", "B 源行")
ALL = "全部类型"


@dataclass(frozen=True, slots=True)
class Difference:
    kind: str
    ref: str
    pn: str
    before: str
    after: str
    left: tuple
    right: tuple

    def values(self):
        return (self.kind, self.ref, self.pn, self.before, self.after,
                ", ".join(map(str, self.left)), ", ".join(map(str, self.right)))

    def matches(self, term):
        return any(term in s.casefold() for s in (self.pn, self.ref, self.before, self.after, self.kind))


def filtered(items, kind=ALL, text=""):
    term = text.strip().casefold()
    if kind == ALL and not term:
        return items
    return [d for d in items if (kind == ALL or d.kind == kind) and (not term or d.matches(term))]


def _report_rows(content):
    yield ("内容",)
    for line in content.rstrip("\n").split("\n"):
        for i in range(0, max(1, len(line)), 16000):
            yield (line[i:i+16000],)


def _details(items):
    yield COLUMNS
    for item in items:
        yield item.values()


def write_report(path, content, items):
    """Stream both sheets and verify every cell before replacing any existing report."""
    path = Path(path)
    if len(items) >= 1048576 or sum(1 for _ in _report_rows(content)) > 1048576:
        raise ValueError("报告超出 Excel 单表行数，请改存 TXT。")
    for item in items:
        if any(len(s.encode("utf-16-le")) > 65534 for s in item.values()):
            raise ValueError("差异明细超出 Excel 单元格长度限制，请改存 TXT。")
    with tempfile.NamedTemporaryFile(dir=path.parent, suffix=".xlsx", delete=False) as out:
        temp = Path(out.name)
    try:
        book = openpyxl.Workbook(write_only=True)
        sheets = [("BOM对比结果", lambda: _report_rows(content), (106,)),
                  ("差异明细", lambda: _details(items), (22, 22, 25, 42, 42, 18, 18))]
        for name, generate, widths in sheets:
            sheet = book.create_sheet(name)
            sheet.freeze_panes = "A2"
            if len(widths) > 1:
                sheet.auto_filter.ref = f"A1:G{len(items)+1}"
            for i, width in enumerate(widths, 1):
                sheet.column_dimensions[get_column_letter(i)].width = width
            for n, row in enumerate(generate()):
                cells = []
                for value in row:
                    cell = WriteOnlyCell(sheet, value=value)
                    cell.data_type = "s"
                    if n == 0:
                        cell.font = Font(bold=True, color="FFFFFF")
                        cell.fill = PatternFill("solid", fgColor="254565")
                    cells.append(cell)
                sheet.append(cells)
        book.save(temp)
        verify = openpyxl.load_workbook(temp, read_only=True)
        try:
            for name, generate, widths in sheets:
                for expected, actual in zip_longest(generate(), verify[name].values):
                    if actual is None or expected != tuple(v or "" for v in actual):
                        raise ValueError(f"{name} 导出校验失败，原文件已保留。")
        finally:
            verify.close()
        os.replace(temp, path)
    finally:
        temp.unlink(missing_ok=True)


def write_text_report(path, content):
    """Do not truncate a previous report when a drive runs out of space."""
    path = Path(path)
    with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as out:
        temp = Path(out.name)
    try:
        temp.write_text(content, encoding="utf-8")
        if temp.read_bytes() != content.replace("\n", os.linesep).encode("utf-8"):
            raise ValueError("文本导出校验失败，原文件已保留。")
        os.replace(temp, path)
    finally:
        temp.unlink(missing_ok=True)
