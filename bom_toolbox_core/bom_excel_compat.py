"""Shared, local BOM readers. Keep source identifiers as text, never launch Excel."""
import csv
from contextlib import ExitStack
from xml.etree.ElementTree import ParseError
import io
import re
import unicodedata
from dataclasses import dataclass
from itertools import islice
from pathlib import Path
from zipfile import BadZipFile

import openpyxl
import pandas as pd
import xlrd

from bom_toolbox_core.import_rules import apply_rules, default_status

FILE_TYPES = [("BOM 表格", "*.xlsx;*.xls;*.xlsm;*.csv;*.tsv"), ("所有文件", "*.*")]
HEADER_LIMIT = 100
ALIASES = {
    "pn": (
        "PN", "P/N", "M2M_P/N", "料号", "物料编码", "物料编号", "物料号", "料件编号", "Part Number", "Part No", "Material",
        "Material No", "Material Number", "Material Code", "型号", "PartNumber",
    ),
    "reference": (
        "Reference", "References", "Ref", "RefDes", "Reference Designator", "Reference Designators",
        "Designator", "Designators", "Location", "Locations", "Position", "Positions", "位号", "元件位号",
        "器件位号", "元件编号", "参考标识符",
    ),
    "item": (
        "Item", "Item No", "Item Number", "序号", "项次", "行号", "No", "Number",
    ),
    "quantity": (
        "Quantity", "Qty", "数量", "用量", "元件数量", "Count", "Amount", "QTY", "元件用量",
    ),
    "part": (
        "Part", "Value", "Type", "零件", "元件类型", "器件类型", "组件类型", "类型",
    ),
    "description": (
        "Description", "Desc", "描述", "物料描述", "说明", "规格", "Comment", "Note", "备注", "注释",
    ),
    "mfr_pn": (
        "ManufacturerPN", "Manufacturer Part Number", "Manufacturer Part No", "Mfr PN", "Mfr Part Number", "MPN", "Mfg PN", "厂商料号", "厂家料号", "制造商料号", "生产商料号", "制造商型号", "厂商型号", "供应商料号",
        "ManuFacturer P/N", "MFR PN", "MfrPN", "MFR_PN", "MFR-PN", "Manufacturer PN", "Mfg Part Number", "Supplier PN", "Vendor PN", "Factory PN", "Original PN", "OEM PN", "Component PN",
        "Device PN", "Chip PN", "Supplier Part Number", "Vendor Part Number", "Factory Part Number",
        "Original Part Number", "OEM Part Number", "Component Part Number", "Device Part Number",
        "Chip Part Number", "M/P/N", "M-P-N", "MPNumber", "Manufacturer P/N", "Manuf P/N", "Mfr P/N", "Mfg P/N", "制造商零件编号", "厂家型号", "供应商型号", "原厂料号", "原厂型号", "厂商编号", "厂家编号", "制造商编号",
        "供应商编号", "原厂编号", "厂商物料号", "厂家物料号", "制造商物料号", "供应商物料号", "原厂物料号", "器件料号", "器件型号", "芯片料号",
        "芯片型号", "元件料号", "元件型号", "零件料号", "零件型号", "厂商料", "厂商编码", "制造商料", "制造商编码",
    ),
    "manufacturer": (
        "Manufacturer", "Manufacturer Name", "Mfr", "制造商", "厂商", "厂家", "品牌", "Mfr Name", "Vendor",
        "Vendor Name", "Supplier", "Supplier Name", "Factory", "Factory Name", "Producer", "Producer Name", "Maker", "Maker Name", "Brand", "Brand Name", "制造商名称", "厂商名称", "厂家名称", "供应商名称",
        "生产商名称", "制造厂商", "生产厂商", "供应商", "生产商", "品牌名称",
    ),
    "attribute": (
        "attribute", "属性", "替代属性", "替代料属性", "替代组", "替代料组",
    ),
}


@dataclass
class Table:
    data: pd.DataFrame
    columns: dict
    sheet: str
    header: int
    workbook: object = None
    values_only: bool = False

    @property
    def location(self):
        return f"工作表「{self.sheet}」第 {self.header} 行"


def split_refs(value):
    return [r for r in re.split(r"[,;，；、\s]+", str(value).strip()) if r]


def _key(value):
    return re.sub(r"[\s./_\-\ufeff\u200b]+", "", unicodedata.normalize("NFKC", value).casefold())


def _aliases(mapping):
    """The same built-in names always resolve in the same order on all three pages."""
    names, assigned = {}, {}
    for field, defaults in ALIASES.items():
        configured = mapping.get(field) or ()
        if isinstance(configured, str):
            configured = (configured,)
        keys = [_key(x) for x in configured if isinstance(x, str) and x.strip()]
        standard = [_key(x) for x in defaults]
        # Older checker settings listed Number as a quantity alias. It is an item
        # number unless explicitly selected as the sole quantity heading.
        if field == "quantity" and len(keys) > 1:
            keys = [x for x in keys if x != "number"]
        extra = [x for x in keys if x not in standard or len(keys) == 1]
        assigned[field] = set(extra)
        names[field] = list(dict.fromkeys([*extra, *standard]))
    claimed = set().union(*assigned.values())
    return {field: [k for k in order if k and (k not in claimed or k in assigned[field])]
            for field, order in names.items()}


def _match(row, aliases):
    """Prefer whole headers. Never infer PN from a substring of a manufacturer's PN."""
    positions = {}
    for i, name in enumerate(row):
        key = _key(name)
        if key:
            positions.setdefault(key, []).append(i)
            # Accept bilingual headers such as 物料编码(P/N).
            bilingual = re.fullmatch(r"([^()]+)\(([^()]+)\)", key)
            if bilingual and key not in aliases.get("mfr_pn", ()):
                parts = bilingual.groups()
                if _key(parts[0]) in aliases["mfr_pn"]:
                    continue
                for part in parts:
                    positions.setdefault(part, []).append(i)
    matched = {}
    conflicts = []
    for field, names in aliases.items():
        for name in names:
            if name in positions:
                choices = set(positions[name])
                index = min(choices)
                if len(choices) > 1 or index in matched.values():
                    conflicts.append(row[index])
                matched[field] = index
                break
    return matched, conflicts


def _labels(row):
    labels = [str(x).strip() if x is not None else "" for x in row]
    while labels and not labels[-1]:
        labels.pop()
    return labels


def _choose(sheets, active, aliases, required):
    candidates = []
    for name, rows in sheets.items():
        best = None
        for number, row in enumerate(islice(rows(), HEADER_LIMIT), 1):
            labels = _labels(row)
            if not labels:
                continue
            found, conflicts = _match(labels, aliases)
            if sum(bool(x) for x in labels) < 2 and not found:
                continue
            score = (sum(k in found for k in required), len(found))
            if best is None or score > best[0]:
                best = (score, name, number, labels, found, conflicts)
            # A later page may repeat the headers with extra optional fields.
            # Never promote such a row and silently drop earlier records.
            if score[0] == len(required):
                break
        if best:
            candidates.append(best)
    if not candidates:
        raise ValueError(f"前 {HEADER_LIMIT} 行未找到表头，请检查工作表、分隔符和文件内容。")
    complete = [c for c in candidates if c[0][0] == len(required)]
    if len(complete) > 1:
        populated = []
        for candidate in complete:
            _, name, number, _, found, _ = candidate
            if any(any(i < len(row) and row[i] is not None and str(row[i]).strip()
                       for i in (found[k] for k in required))
                   for row in islice(sheets[name](), number, None)):
                populated.append(candidate)
        complete = populated or complete
        if len(complete) > 1 and not any(c[1] == active for c in complete):
            names = "、".join(c[1] for c in complete)
            raise ValueError(f"多张表都符合要求（{names}），请选中目标表保存，或单独另存后导入。")
    _, name, number, labels, found, conflicts = max(
        complete or candidates, key=lambda c: (c[0][0], c[1] == active if complete else False, c[0][1]))
    if conflicts:
        raise ValueError(f"工作表「{name}」第 {number} 行表头重复或映射冲突：{'、'.join(conflicts)}。请检查列名。")
    return name, number, labels, found


def _page_header(row, aliases, required, labels, found, name, r):
    """Skip repeated headers only when the page still uses the same column layout."""
    if len(row) < len(required):
        return False
    if not all(k in found for k in required):
        return _labels(row) == labels
    # Keep bilingual headers such as 物料编码(P/N) eligible for the same matcher.
    if not any(_key(x) in aliases[required[0]] or "(" in x or "（" in x
               for x in row if isinstance(x, str)):
        return False
    fields = _labels(row)
    repeated, conflicts = _match(fields, aliases)
    if not all(k in repeated for k in required):
        return False
    shared = found.keys() & repeated.keys()
    stable = {found[k] for k in shared if found[k] == repeated[k]}
    changed = any(i not in stable and _key(a) != _key(b)
                  for i, (a, b) in enumerate(zip(labels, fields)))
    if conflicts or len(stable) != len(shared) or changed:
        raise ValueError(f"工作表「{name}」第 {r} 行分页表头列序或含义改变，请拆分或统一后再导入。")
    if len(fields) > len(labels):
        labels.extend(fields[len(labels):])
        found.update(repeated)
    return True


def _text_rows(raw, mapping, required):
    encodings = ("utf-16",) if raw.startswith((b"\xff\xfe", b"\xfe\xff")) else ("utf-8-sig", "gb18030")
    for encoding in encodings:
        try:
            text = raw.decode(encoding)
            break
        except UnicodeError:
            continue
    else:
        raise ValueError("无法识别文本编码，请另存为 UTF-8 CSV。")
    if "\0" in text or text.lstrip().lower().startswith(("<html", "<table", "<!doctype", "<?xml")):
        raise ValueError("文件内容不是分隔文本，请用表格软件另存为标准 .xlsx。")
    delimiters = (",", "\t", ";", "|")
    if text[:4].lower() == "sep=" and text[4:5] in delimiters:
        delimiter = text[4]
        text = text.split("\n", 1)[-1]
    else:
        # A title may precede the header. Score how often each separator makes a table.
        aliases = _aliases(mapping)
        sample = io.StringIO(text, newline="")
        def score(delimiter):
            sample.seek(0)
            rows = csv.reader(sample, delimiter=delimiter)
            sizes = []
            matches = 0
            for row in islice(rows, HEADER_LIMIT):
                if len(row) > 1:
                    sizes.append(len(row))
                    fields, _ = _match(row, aliases)
                    matches = max(matches, sum(k in fields for k in required))
            return matches, len(sizes), max(sizes, default=0)
        delimiter = max(delimiters, key=score)
    # A preview consumes only 112 records. Re-open the iterator for full validation or export.
    return lambda: csv.reader(io.StringIO(text, newline=""), delimiter=delimiter, strict=True)


def _cell(value, fmt):
    if isinstance(value, (float, int)) and not isinstance(value, bool):
        if int(value) == value:
            value = int(value)
            if re.fullmatch(r"0{2,}", fmt or ""):
                return str(value).zfill(len(fmt))
    return value


def _xlsx_rows(sheet, issues, stream, stack):
    # Some exporters declare A1:A1 or an entire sheet regardless of actual data.
    sheet.reset_dimensions()
    cached = None
    for number, row in enumerate(sheet.iter_rows(), 1):
        if cached is None and any(cell.data_type == "f" for cell in row):
            # Read computed results only when needed. An unevaluated formula
            # must not silently turn into a blank identifier.
            values_book = openpyxl.load_workbook(stream, read_only=True, data_only=True, keep_links=False)
            stack.callback(values_book.close)
            values_sheet = values_book[sheet.title]
            values_sheet.reset_dimensions()
            cached = values_sheet.iter_rows(min_row=number)
        results = next(cached, ()) if cached is not None else ()
        values = []
        for i, cell in enumerate(row):
            if cell.data_type == "f":
                if i >= len(results) or results[i].value is None:
                    issues[number, i] = "公式无缓存值，请在 Excel 中重新计算并保存"
                    values.append(None)
                    continue
                cell = results[i]
            if cell.data_type == "e":
                issues[number, i] = str(cell.value)
            values.append(_cell(cell.value, cell.number_format))
        yield values


def _legacy_rows(book, sheet, issues):
    for r in range(sheet.nrows):
        values = []
        for i, cell in enumerate(sheet.row(r)):
            value = cell.value
            if cell.ctype == xlrd.XL_CELL_ERROR:
                issues[r + 1, i] = xlrd.error_text_from_code.get(value, "Excel 错误")
            elif cell.ctype == xlrd.XL_CELL_DATE:
                value = xlrd.xldate_as_datetime(value, book.datemode)
            elif cell.ctype == xlrd.XL_CELL_NUMBER:
                fmt = book.format_map[book.xf_list[cell.xf_index].format_key].format_str
                value = _cell(value, fmt)
            values.append(value)
        yield values


def _values_workbook(sheets):
    book = openpyxl.Workbook()
    book.remove(book.active)
    for name, rows in sheets.items():
        ws = book.create_sheet(name)
        for no, row in enumerate(rows(), 1):
            for i, value in enumerate(row, 1):
                if value is not None and value != "":
                    cell = ws.cell(no, i, value)
                    if isinstance(value, str):
                        cell.data_type = "s"
    return book


def inspect_tables(path, mapping, required=("pn", "reference")):
    """Read a bounded sample of each visible sheet with the normal decoder."""
    return read_table(path, mapping, required, _preview=True)


def guess_header(rows, mapping, required):
    try:
        _, _, header, _, _, _ = _choose({"预览": lambda: iter(rows)}, None, _aliases(mapping), required)
        return header
    except ValueError:
        # Even duplicate columns can be disambiguated with a manual index.
        best = (0, 0, -1)
        aliases = _aliases(mapping)
        for n, row in enumerate(rows[:HEADER_LIMIT], 1):
            found, _ = _match(_labels(row), aliases)
            best = max(best, (sum(k in found for k in required), len(found), -n))
        return -best[-1]


def guess_columns(labels, mapping):
    fields, conflicts = _match(labels, _aliases(mapping))
    return fields, conflicts


def _parse(sheets, active, mapping, required, issues, manual, options, preview, source=None):
    if preview:
        return {name: list(islice(rows(), HEADER_LIMIT + 12)) for name, rows in sheets.items()}, active
    aliases = _aliases(mapping)
    selected = options.get("sheet")
    if selected is not None:
        if selected not in sheets:
            raise ValueError(f"找不到可见工作表「{selected}」，请重新选择文件。")
        sheets = {selected: sheets[selected]}
    if "header" in options:
        name = selected or (active if active in sheets else next(iter(sheets), None))
        number = options["header"]
        if name is None or not isinstance(number, int) or number < 1:
            raise ValueError("请选择有效工作表和表头行。")
        labels = _labels(next(islice(sheets[name](), number - 1, number), ()))
        if not labels:
            raise ValueError(f"工作表「{name}」第 {number} 行没有可用表头。")
        found, conflicts = _match(labels, aliases)
        if conflicts and "columns" not in options:
            raise ValueError("表头重复，请在预览中明确选择列。")
    else:
        name, number, labels, found = _choose(sheets, active, aliases, required)
    if "labels" in options and options["labels"] != labels:
        raise ValueError(f"工作表「{name}」表头已经变化，请重新选择文件并确认列映射。")
    if "columns" in options:
        found = dict(options["columns"])
        if any(k not in ALIASES or not isinstance(i, int) or not 0 <= i < len(labels)
               for k, i in found.items()) or len(set(found.values())) != len(found):
            raise ValueError("列号越界或重复，请重新选择列映射。")
        manual = False
        # Include custom labels when detecting page breaks.
        aliases = _aliases({k: labels[i] for k, i in found.items()})
    status = options.get("dnp_column", default_status(labels)) if "reference" in required else None
    location = f"工作表「{name}」第 {number} 行"
    missing = [ALIASES[k][0] for k in required if k not in found]
    if missing and not manual:
        raise ValueError(f"{location} 缺少必需列 {'、'.join(missing)}，请检查表头映射。")
    explicit = "columns" in options
    selected_fields = set(found)
    data, source_rows, header_rows = [], [], []
    width = len(labels)
    for r, row in enumerate(islice(sheets[name](), number, None), number + 1):
        if (explicit and _labels(row) == labels) or _page_header(
                row, aliases, required, labels, found, name, r):
            header_rows.append(r)
            if explicit:
                # A later page must never re-enable a field disabled in the preview.
                found = {key: index for key, index in found.items() if key in selected_fields}
            width = len(_labels(row))
            continue
        if source is None and len(row) < width and any(str(x).strip() for x in row):
            raise ValueError(f"第 {r} 条记录缺少列，请检查文本分隔符。")
        if any(x is not None and str(x).strip() for x in row[len(labels):]):
            # Excel may omit unnamed trailing header cells.
            if source is None:
                raise ValueError(f"第 {r} 条记录列数超过表头，请检查分隔符，含分隔符的位号要加双引号。")
            last = max(i for i, v in enumerate(row) if v is not None and str(v).strip())
            labels.extend([""] * (last + 1 - len(labels)))
        if status is not None and (r, status) in issues.get(name, {}):
            raise ValueError(f"工作表「{name}」第 {r} 行贴装状态计算失败，请核实后再导入。")
        for key, index in found.items():
            error = issues.get(name, {}).get((r, index))
            if error:
                raise ValueError(f"工作表「{name}」第 {r} 行 {labels[index]} 有错误值 {error}，请修正后重试。")
        if any(v is not None and str(v).strip() for v in row):
            data.append(row if len(row) <= len(labels) else row[:len(labels)])
            source_rows.append(r)
    if not data:
        raise ValueError(f"{location} 之后没有数据。请检查表头或重新计算公式并保存。")
    columns, used = [], set()
    for i, label in enumerate(labels):
        base = label or f"未命名列 {i+1}"
        if base.isdecimal() or base.startswith("#"):
            base = f"列 {base}"
        unique = base
        suffix = 2
        while unique in used:
            unique = f"{base} ({suffix})"
            suffix += 1
        columns.append(unique)
        used.add(unique)
    mapped = {key: columns[index] for key, index in found.items()}
    # Keep trailing header columns even when the exporter omits every blank cell.
    data[0] = list(data[0]) + [None] * (len(columns) - len(data[0]))
    frame = pd.DataFrame(data, columns=columns, dtype=object).fillna("")
    for key in ("pn", "mfr_pn", "reference", "item", "attribute"):
        if key in mapped:
            col = mapped[key]
            frame[col] = frame[col].map(lambda v: str(v).strip())
    frame.attrs.update(source_rows=source_rows, repeated_headers=header_rows, sheet=name, header=number)
    if "reference" in required:
        apply_rules(frame, mapped, options)
    return Table(frame, mapped, name, number)


def standardize(table, names):
    rename = {table.columns[key]: target for key, target in names.items() if key in table.columns}
    # A manually unselected column may have exactly the target name. Retain it
    # under a different heading instead of interpreting it as a selected field.
    reserved = set(names.values())
    used = reserved.union(table.data.columns)
    for column in table.data:
        if column in reserved and column not in rename:
            original = f"{column}（未映射）"
            while original in used:
                original += "_"
            rename[column] = original
            used.add(original)
    frame = table.data.rename(columns=rename)
    if not frame.columns.is_unique:
        raise ValueError(f"{table.location} 列名映射后重复，请检查自定义表头。")
    return frame


def read_table(path, mapping, required=("pn", "reference"), *, manual=False, preserve=False, options=None, _preview=False):
    options = options or {}
    path = Path(path)
    if path.name.startswith("~$"):
        raise ValueError("选中了 Office 临时锁定文件，请选择不带 ~$ 的原文件。")
    try:
        with path.open("rb") as stream:
            signature = stream.read(8)
            if not signature:
                raise ValueError("文件为空。")
            stream.seek(0)
            issues = {}
            if signature.startswith((b"PK\x03\x04", b"PK\x05\x06")):
                with ExitStack() as stack:
                    book = openpyxl.load_workbook(stream, read_only=True, keep_links=False)
                    stack.callback(book.close)
                    sheets = {s.title: lambda s=s: _xlsx_rows(s, issues.setdefault(s.title, {}), stream, stack)
                              for s in book.worksheets if s.sheet_state == "visible"}
                    table = _parse(sheets, getattr(book.active, "title", None), mapping, required,
                                   issues, manual, options, _preview, source=book)
                if preserve:
                    stream.seek(0)
                    table.workbook = openpyxl.load_workbook(stream)
                return table
            if signature == bytes.fromhex("D0CF11E0A1B11AE1") or signature[:2] in (
                    b"\x09\x08", b"\x09\x04", b"\x09\x02", b"\x09\x00"):
                book = xlrd.open_workbook(file_contents=stream.read(), formatting_info=True)
                try:
                    all_sheets = {s.name: lambda s=s: _legacy_rows(book, s, issues.setdefault(s.name, {}))
                                  for s in book.sheets()}
                    sheets = {s.name: all_sheets[s.name] for s in book.sheets() if not s.visibility}
                    active = next((s.name for s in book.sheets() if s.sheet_visible), None)
                    table = _parse(sheets, active, mapping, required, issues, manual, options, _preview, source=book)
                    if preserve:
                        table.workbook = _values_workbook(all_sheets)
                        for sheet in book.sheets():
                            if sheet.visibility:
                                table.workbook[sheet.name].sheet_state = "hidden"
                        table.values_only = True
                    return table
                finally:
                    book.release_resources()
            if path.suffix.lower() not in (".csv", ".tsv", ".txt", ".xls"):
                raise ValueError("内容不符合 Excel 格式，可能损坏或扩展名有误，请另存为标准 .xlsx。")
            rows = _text_rows(stream.read(), mapping, required)
            sheets = {"文本": rows}
            table = _parse(sheets, None, mapping, required, issues, manual, options, _preview)
            if preserve:
                table.workbook = _values_workbook(sheets)
            return table
    except PermissionError as exc:
        raise ValueError(f"无法读取 {path.name}，请检查访问权限或文件占用。") from exc
    except FileNotFoundError as exc:
        raise ValueError(f"找不到文件 {path.name}，请重新选择。") from exc
    except (BadZipFile, xlrd.XLRDError, xlrd.compdoc.CompDocError, ParseError, KeyError, EOFError, IndexError) as exc:
        raise ValueError(f"{path.name} 无法打开，可能已损坏、加密或格式不符，请另存为未加密的 .xlsx。") from exc
    except OSError as exc:
        raise ValueError(f"{path.name} 读取失败，请检查文件是否完整或另存为 .xlsx。{exc}") from exc
    except csv.Error as exc:
        raise ValueError(f"{path.name} 分隔文本格式错误，请检查引号和分隔符。") from exc
    except ValueError as exc:
        raise ValueError(f"{path.name}：{exc}") from exc
