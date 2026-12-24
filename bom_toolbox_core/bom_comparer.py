if __name__ == "__main__":
    print("BOM 比对已整合到 BOM_Toolbox，请从 BOM_Toolbox.py 启动。")
    raise SystemExit(0)

import os
import sys
import json
from collections import defaultdict
from copy import deepcopy
from decimal import Decimal, InvalidOperation
from hashlib import file_digest
from pathlib import Path
import openpyxl
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext, font as tk_font
from tkinter.font import Font
import pandas as pd
import datetime
import re  # 添加re模块导入
import traceback
from datetime import datetime
import random
import time
import threading  # 添加threading模块导入
import difflib
# 添加更新功能所需的库
try:
    import requests
except ImportError:
    from bom_toolbox_core.optional_dependency_compat import requests
import tempfile
import shutil
import zipfile
import subprocess
import platform
try:
    from packaging import version as pkg_version
except ImportError:
    from bom_toolbox_core.optional_dependency_compat import version as pkg_version
from bom_toolbox_core.bom_excel_compat import FILE_TYPES, read_table, split_refs, standardize
from bom_toolbox_core.shared_config import load_section, save_section

# 定义版本信息和更新相关常量
APP_VERSION = "1.4"
GITHUB_REPO = "XiaoHang9527/BOMCompare"
GITHUB_API_URL = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
UPDATE_CHECK_INTERVAL = 7  # 天

# 定义下载重试次数和超时时间
DOWNLOAD_MAX_RETRIES = 3  # 最大重试次数
DOWNLOAD_TIMEOUT = 30     # 下载超时时间(秒)
DOWNLOAD_CHUNK_SIZE = 8192  # 下载块大小

# 避免Windows上打包后的UTF-8编码问题
if sys.platform.startswith('win'):
    import locale
    locale.setlocale(locale.LC_ALL, 'C')

from bom_toolbox_core.differences import Difference, write_report, write_text_report
from bom_toolbox_core.desktop_jobs import run_job
from bom_toolbox_core.comparison_view import DifferenceView, SourceView


def _file_digest(path):
    """Detect same-name saves even when size and modification time do not change."""
    with open(path, "rb") as stream:
        return file_digest(stream, "sha256").digest()


def _text(value):
    if isinstance(value, str):
        return value.strip()
    return "" if pd.isna(value) else str(value).strip()


def _quantity(values):
    """Sum numeric quantities, retaining explicit blanks and non-numeric values."""
    if not values:
        return "无数量列"
    numbers = []
    other = []
    for value in values:
        try:
            number = Decimal(value)
            if number.is_finite() and abs(number.adjusted()) <= 308:
                numbers.append(number)
                continue
        except InvalidOperation:
            pass
        other.append(value or "空白")
    result = []
    if numbers:
        total = format(sum(numbers), "f")
        result.append(total.rstrip("0").rstrip(".") if "." in total else total)
    return " + ".join(result + sorted(other))


def _list_values(values):
    return " / ".join(v or "空白" for v in sorted(values))


def _dnp_flags(frame):
    """Read row flags by physical source number, including after filtering blank lines."""
    source = frame.attrs.get("source_rows", range(1, len(frame) + 1))
    if len(source) != len(frame):
        raise ValueError("预览数据行数与源行索引不符，请重新选择文件。")
    dnp = set(frame.attrs.get("dnp_rows", ()))
    return [number in dnp for number in source]


class _BOMIndex:
    """Compare complete sets of material options at each designator, independent of row order."""

    def __init__(self, frame):
        self.by_ref = defaultdict(set)
        self.refs = defaultdict(set)
        quantities = defaultdict(list)
        self.values = {key: defaultdict(set) for key in ("Description", "MPN")}
        self.by_position = defaultdict(list)
        self.unplaced = set()
        self.dnp = defaultdict(set)
        self.dnp_rows = defaultdict(list)
        self.pn_lines = defaultdict(list)
        self.ref_lines = defaultdict(list)
        self.excluded_lines = defaultdict(list)
        self.dnp_by_ref = defaultdict(list)
        self.positions = {}
        source = frame.attrs.get("source_rows", range(1, len(frame) + 1))
        # Skip unused supplier fields and avoid copying DataFrame metadata for each row.
        names = ("P/N", "Reference", "Quantity", "Description", "MPN")
        indices = [(name, frame.columns.get_loc(name)) for name in names if name in frame]
        for raw, excluded, line in zip(frame.to_numpy(copy=False), _dnp_flags(frame), source):
            row = {name: raw[i] for name, i in indices}
            pn = _text(row["P/N"])
            refs = tuple(sorted(set(split_refs(_text(row["Reference"])))))
            self.positions[line] = (pn, refs, excluded)
            if excluded:
                self.excluded_lines[pn].append(line)
                for ref in refs or ("",):
                    self.dnp[ref].add(pn)
                    self.dnp_by_ref[ref].append(line)
                self.dnp_rows[pn].append((_text(row.get("Quantity")), _text(row.get("Description")),
                                          _text(row.get("MPN"))))
                continue
            if not pn:
                if refs:
                    raise ValueError("有位号对应的料号为空，请补全后再比对。")
                continue
            self.pn_lines[pn].append(line)
            self.refs[pn].update(refs)
            for ref in refs:
                self.by_ref[ref].add(pn)
                self.ref_lines[ref].append(line)
            if not refs:
                self.unplaced.add(pn)
                self.ref_lines[""].append(line)
            qty = _text(row.get("Quantity"))
            if "Quantity" in row:
                quantities[pn].append(qty)
            for key in self.values:
                self.values[key][pn].add(_text(row.get(key)))
            self.by_position[pn, refs].append((qty, _text(row.get("Description")), _text(row.get("MPN"))))

        self.quantities = {pn: _quantity(values) for pn, values in quantities.items()}

    def lines(self, pn, refs=None, mode="active"):
        if mode == "ref":
            return tuple(self.ref_lines.get(refs[0], ()))
        if mode == "dnp":
            return tuple(self.excluded_lines.get(pn, ()))
        rows = self.pn_lines.get(pn, ())
        if mode == "state":
            rows = (*self.ref_lines.get(refs[0], ()), *self.dnp_by_ref.get(refs[0], ()))
            return tuple(sorted(n for n in rows if self.positions[n][0] == pn))
        if refs is None:
            return tuple(rows)
        candidates = self.ref_lines.get(refs[0] if refs else "", ())
        return tuple(n for n in (candidates if len(candidates) < len(rows) else rows)
                     if self.positions[n][:2] == (pn, refs))

    def assembly_state(self, ref, pn):
        active = pn in self.by_ref.get(ref, ()) if ref else pn in self.unplaced
        excluded = pn in self.dnp.get(ref, ())
        if active and excluded:
            return "贴装及不贴装并存"
        if active:
            return "贴装"
        return "不贴装" if excluded else "无记录"

    def quantity(self, pn):
        return self.quantities.get(pn, "无数量列")

    def options(self, ref, show_mpn):
        def label(pn):
            mpns = self.values["MPN"][pn]
            if show_mpn and mpns != {""}:
                return f"{pn} (MPN: {_list_values(mpns)})"
            return pn
        return " ".join(" / ".join(label(pn) for pn in sorted(self.by_ref[ref])).splitlines())


class BOMComparer:
    def __init__(self, parent_window=None):
        """初始化BOM比较器

        Args:
            parent_window: 父窗口，用于显示弹出对话框
        """
        # 设置父窗口引用
        self.parent_window = parent_window

        # 设置默认的字段映射
        self.field_mappings = {
            'Item': ['Item', 'item', '序号', 'Number'],
            'P/N': ['P/N', '料号', '物料编码', '物料编号', 'Part Number', '型号'],
            'Reference': ['Reference', 'Ref', 'ref', '位号'],
            'Quantity': ['Quantity', 'QTY', '数量', '用量'],
            'Description': ['Description', '描述', '物料描述'],
            'MPN': ['Manufacturer P/N', 'MPN', '制造商料号', '厂家料号', '生产商料号']
        }

        # 报告显示设置
        self.show_mpn_in_report = True  # 默认显示MPN信息

        # 替代料映射字典 - 可以由用户配置
        self.alternative_map = {}
        self.configured_alternatives = {}
        self.mapping_changed = False
        self.report_targets = {}
        self.differences = []

        # 进度回调函数
        self.progress_callback = None

        # 存储单个BOM文件的全局变量
        self.bom_a = None
        self.bom_b = None

        # 用于记录处理时间
        self.start_time = None
        self.end_time = None  # 结束时间

        # 错误信息映射字典
        self.error_messages = {
            'FileNotFoundError': '文件不存在，请检查文件路径是否正确',
            'PermissionError': '无法访问文件，请检查文件是否被其他程序占用',
            'EmptyDataError': '文件内容为空，请检查文件是否有数据',
            'XLRDError': '不支持的文件格式，请使用Excel文件(.xlsx或.xls)',
            'HeaderError': '无法识别表头，请检查文件格式是否正确',
            'MissingFields': '缺少必要的字段，请检查文件是否包含所需的列',
            'InvalidFormat': '文件格式不正确，请使用标准的BOM表格式',
            'ProcessingError': '处理过程中出错，请检查文件内容是否符合要求',
            'EncodingError': '文件编码错误，请使用UTF-8编码保存文件',
            'MemoryError': '文件过大，内存不足，请尝试减小文件大小',
            'DependencyError': '缺少必要的依赖库，请安装所需的Python库',
            'default': '发生未知错误，请检查文件格式和内容是否正确'
        }

    def set_progress_callback(self, callback):
        """设置进度回调函数"""
        self.progress_callback = callback

    def set_field_mappings(self, field_mappings):
        """设置字段映射字典

        Args:
            field_mappings (dict): 字段映射字典，格式为 {标准字段名: [可能的别名列表]}
        """
        # 确保必要的字段存在
        required_fields = ['Item', 'P/N', 'Reference', 'Quantity', 'Description', 'MPN']
        for field in required_fields:
            if field not in field_mappings:
                field_mappings[field] = self.field_mappings.get(field, [])

        self.field_mappings = field_mappings

    def update_progress(self, progress, message=""):
        """更新进度信息"""
        if self.progress_callback:
            self.progress_callback(progress, message)

    def optimize_column_widths(self, tree, data, columns, sample_size=50):
        """智能优化列宽度

        Args:
            tree: 表格树控件
            data: 数据DataFrame
            columns: 列名列表
            sample_size: 用于检查的数据行数
        """
        if len(data) == 0:
            return

        # 字体实例用于计算文本宽度
        font = tk_font.Font()

        # 为特定列设置最大宽度限制
        column_max_widths = {
            'Item': 80,       # Item列宽度限制为80像素
            'Quantity': 80    # Quantity列宽度限制为80像素
        }

        # Deterministic sampling, without iloc repeatedly copying source_rows metadata.
        rows = data.to_numpy(copy=False)
        step = max(1, len(rows) // sample_size)
        sample = rows[::step][:sample_size]
        for i, col in enumerate(columns):
            width = max([80, font.measure(str(col)) + 20] +
                        [font.measure(str(row[i])[:80]) + 20 for row in sample])
            tree.column(col, width=min(column_max_widths.get(col, 300), width))

    COLUMN_NAMES = {"quantity": "Quantity", "pn": "P/N", "reference": "Reference",
                    "description": "Description", "mfr_pn": "MPN", "item": "Item"}

    def import_mapping(self):
        return {key: list(self.field_mappings.get(field, [])) for key, field in self.COLUMN_NAMES.items()}

    def load_bom(self, file_path, options=None):
        """加载BOM文件并处理"""
        try:
            print(f"\n=== 加载文件: {os.path.basename(file_path)} ===")

            signature = _file_digest(file_path)
            names = self.COLUMN_NAMES
            table = read_table(file_path, self.import_mapping(), manual=self.parent_window is not None,
                               options=options)
            missing_fields = [names[key] for key in ("pn", "reference") if key not in table.columns]

            # 如果有必要字段缺失，尝试弹出对话框让用户选择
            if missing_fields and self.parent_window is not None:
                for missing_field in missing_fields[:]:  # 使用切片创建副本，避免在循环中修改
                    # 构建提示信息
                    if missing_field == 'Reference':
                        title = "选择位号列"
                        message = "未能自动识别位号列，请手动选择:"
                    elif missing_field == 'P/N':
                        title = "选择物料编号列"
                        message = "未能自动识别物料编号列，请手动选择:"
                    else:
                        title = f"选择{missing_field}列"
                        message = f"未能自动识别{missing_field}列，请手动选择:"

                    candidates = [c for c in table.data if c not in table.columns.values()]
                    if not candidates:
                        raise ValueError(f"{table.location} 缺少 {missing_field} 列，请检查表头映射。")
                    dialog = FieldMappingDialog(
                        self.parent_window,
                        title,
                        message,
                        candidates,
                        field_type=missing_field
                    )

                    # 如果用户选择了字段
                    if dialog.result:
                        selected_column = dialog.result['field']
                        remember = dialog.result['remember']

                        # 更新映射
                        table.columns["pn" if missing_field == "P/N" else "reference"] = selected_column
                        missing_fields.remove(missing_field)

                        # 如果用户选择记住选择，更新字段映射
                        if remember:
                            self.field_mappings[missing_field].insert(0, selected_column)
                            self.mapping_changed = True
                    else:
                        # 用户取消了选择，中断处理
                        raise ValueError(f"用户取消了{missing_field}列的选择")

            # 如果仍有缺失字段，报错
            if missing_fields:
                missing_fields_str = '、'.join(missing_fields)
                raise ValueError(f"BOM文件缺少必要字段: {missing_fields_str}，请检查文件格式")

            df_renamed = standardize(table, names)
            for field in ("Description", "MPN"):
                if field not in df_renamed:
                    df_renamed[field] = ""
            if "Item" not in df_renamed:
                df_renamed["Item"] = range(1, len(df_renamed) + 1)
            df_renamed["Reference"] = df_renamed["Reference"].map(lambda v: ",".join(split_refs(v)))
            df_renamed["P/N"] = df_renamed["P/N"].astype(str).str.strip()
            # Keep consumables and identical lines. An empty reference does not imply zero quantity.
            source_rows = table.data.attrs.get("source_rows", range(table.header + 1, table.header + 1 + len(table.data)))
            excluded_rows = set(table.data.attrs.get("dnp_rows", ()))
            dnp_mask = pd.Series([n in excluded_rows for n in source_rows], index=df_renamed.index, dtype=bool)
            missing = (df_renamed["P/N"] == "") & (df_renamed["Reference"] != "") & ~dnp_mask
            if missing.any():
                number = source_rows[missing.to_numpy().nonzero()[0][0]]
                raise ValueError(f"工作表「{table.sheet}」第 {number} 行有位号对应的料号为空，请补全后再比对。")
            included = (df_renamed["P/N"] != "") | dnp_mask
            df_renamed = df_renamed[included].reset_index(drop=True)
            kept_rows = [n for n, keep in zip(source_rows, included) if keep]
            df_renamed.attrs.update(source_rows=kept_rows, dnp_rows=[n for n in kept_rows if n in excluded_rows],
                                    import_options=deepcopy(options))
            if df_renamed.empty:
                raise ValueError(f"{table.location} 下没有有效料号。")

            # Infer alternatives only within a numbered group and at a shared reference.
            groups = defaultdict(dict)
            for number, item, pn, refs in zip(kept_rows, df_renamed["Item"], df_renamed["P/N"], df_renamed["Reference"]):
                if number in excluded_rows:
                    continue
                match = re.fullmatch(r"([0-9]+)\.([0-9]+)", str(item).strip())
                if match:
                    for ref in split_refs(refs):
                        group = groups[match[1], ref]
                        previous = group.setdefault(match[2], pn)
                        if previous != pn:
                            group[match[2]] = None  # repeated sub-item with conflicting PNs
            alternatives = defaultdict(set)
            for group in groups.values():
                if len(group) > 1 and None not in group.values():
                    pns = set(group.values())
                    if len(pns) > 1:
                        for pn in pns:
                            alternatives[pn].update(pns - {pn})
            if _file_digest(file_path) != signature:
                raise ValueError("文件在读取期间已被修改，请重新选择。")
            df_renamed.attrs.update(
                alternatives={pn: sorted(group) for pn, group in alternatives.items()},
                source=os.path.abspath(file_path), digest=signature, location=table.location,
                mapping=json.dumps(self.field_mappings, ensure_ascii=False, sort_keys=True),
            )
            return df_renamed

        except Exception as exc:
            message = self.error_messages.get(type(exc).__name__, str(exc))
            self.update_progress(0, message)
            raise ValueError(message) from exc

    def set_alternative_map(self, alt_map):
        self.configured_alternatives = alt_map
        self.alternative_map = alt_map

    def get_material_key(self, pn):
        """获取物料主料号（处理替代料关系）"""
        for main_pn, alt_pns in self.alternative_map.items():
            if pn in alt_pns or pn == main_pn:
                return main_pn
        return pn

    def preview_is_current(self, frame, path):
        return (frame is not None
                and frame.attrs.get("source") == os.path.abspath(path)
                and frame.attrs.get("mapping") == json.dumps(self.field_mappings, ensure_ascii=False, sort_keys=True)
                and frame.attrs.get("digest") == _file_digest(path))

    def compare(self, bom_a, bom_b, is_dataframe=False):
        """Compare the two input snapshots. Errors must not appear as successful reports."""
        self.start_time = datetime.now()
        self.report_targets = {}
        self.report_links = {}
        self.differences = []
        self.update_progress(5, "准备数据...")
        if not is_dataframe:
            bom_a = self.load_bom(bom_a)
            self.update_progress(20, "基准BOM加载完成")
            bom_b = self.load_bom(bom_b)
        self.update_progress(40, "分析BOM数据...")
        self.alternative_map = {k: list(v) for k, v in self.configured_alternatives.items()}
        for frame in (bom_a, bom_b):
            for pn, items in frame.attrs.get("alternatives", {}).items():
                group = self.alternative_map.setdefault(pn, [])
                group.extend(item for item in items if item not in group)

        a, b = _BOMIndex(bom_a), _BOMIndex(bom_b)
        added = b.refs.keys() - a.refs.keys()
        removed = a.refs.keys() - b.refs.keys()
        common = a.refs.keys() & b.refs.keys()
        added_refs = b.by_ref.keys() - a.by_ref.keys()
        removed_refs = a.by_ref.keys() - b.by_ref.keys()
        changed_refs = {r for r in a.by_ref.keys() & b.by_ref.keys() if a.by_ref[r] != b.by_ref[r]}
        changed_pns = {pn for pn in common if a.refs[pn] != b.refs[pn]}
        self.update_progress(60, "核对数量、描述和厂商料号...")

        # The number entered in the workbook and the number of designators are independent.
        changes = []
        differences = []
        def record(kind, pn, before, after, refs=None, mode="active", hide=False):
            if hide:
                before = after = "已隐藏"
            left, right = a.lines(pn, refs, mode), b.lines(pn, refs, mode)
            if refs is None and mode == "active":
                # Keep material-level records searchable by any associated designator.
                refs = sorted(a.refs.get(pn, set()) | b.refs.get(pn, set()))
            if mode == "dnp":
                refs = sorted({ref for index, rows in ((a, left), (b, right))
                               for number in rows for ref in index.positions[number][1]})
            ref = (", ".join(refs) if refs else "") or "无位号"
            differences.append(Difference(kind, ref, pn, before, after,
                                          left, right))

        def field_change(pn, key, before, after, positions=None):
            if before == after:
                return
            changed_pns.add(pn)
            where = ""
            if positions is not None:
                where = f" [{', '.join(positions) or '无位号'}]"
            if key == "MPN" and not self.show_mpn_in_report:
                detail = "厂商料号已变更（按设置隐藏）"
            else:
                label = {"MPN": "厂商料号 (MPN)", "Description": "描述", "Quantity": "填报数量"}[key]
                detail = f"{label} {before} → {after}"
            record({"Quantity": "数量变化", "Description": "描述变化", "MPN": "厂商料号变化"}[key],
                   pn, before, after, positions, hide=key == "MPN" and not self.show_mpn_in_report)
            changes.append((pn, f"{pn}{where}  {detail}"))

        for pn in sorted(common):
            field_change(pn, "Quantity", a.quantity(pn), b.quantity(pn))
            for key in ("Description", "MPN"):
                field_change(pn, key, _list_values(a.values[key][pn]), _list_values(b.values[key][pn]))
            if (pn in a.unplaced) != (pn in b.unplaced):
                changed_pns.add(pn)
                action = "新增" if pn in b.unplaced else "移除"
                record(action+"无位号记录", pn, "有" if pn in a.unplaced else "无",
                       "有" if pn in b.unplaced else "无", ())
                changes.append((pn, f"{pn}  {action}无位号记录"))

        # Equal totals or equal global sets may conceal swaps between two rows of the same PN.
        for pn, refs in sorted(a.by_position.keys() & b.by_position.keys()):
            left, right = a.by_position[pn, refs], b.by_position[pn, refs]
            if sorted(left) == sorted(right):
                continue
            if a.quantity(pn) == b.quantity(pn) and "Quantity" in bom_a and "Quantity" in bom_b:
                field_change(pn, "Quantity", _quantity([v[0] for v in left]),
                             _quantity([v[0] for v in right]), refs)
            for i, key in enumerate(("Description", "MPN"), 1):
                if a.values[key][pn] == b.values[key][pn]:
                    field_change(pn, key, _list_values({v[i] for v in left}),
                                 _list_values({v[i] for v in right}), refs)

        self.update_progress(80, "生成报告...")
        lines = [
            "=== BOM对比报告 ===", "", "1. 基本信息",
            f"基准BOM(A)物料数: {len(a.refs)}", f"基准BOM(A)位号数: {len(a.by_ref)}",
            f"对比BOM(B)物料数: {len(b.refs)}", f"对比BOM(B)位号数: {len(b.by_ref)}",
            "", "2. 物料变更汇总", f"新增物料: {len(added)}个", f"移除物料: {len(removed)}个",
            f"变更物料: {len(changed_pns)}个", "", "3. 位号变更汇总",
            f"新增位号: {len(added_refs)}个", f"移除位号: {len(removed_refs)}个",
            f"变更位号: {len(changed_refs)}个", "", "4. 位号变动",
        ]
        sources = []
        for side, frame in (("A", bom_a), ("B", bom_b)):
            if frame.attrs.get("location"):
                filename = os.path.basename(frame.attrs.get("source", ""))
                location = " ".join(frame.attrs["location"].splitlines())
                sources.append(f"BOM {side} 来源  {filename}  {location}")
        if a.dnp or b.dnp:
            sources.append("装配统计不含不贴装行，详见第 8 节。")
        lines[2:2] = sources
        targets, links, by_ref = {}, {}, {}
        def add_detail(text, pn, change=None):
            # Store an exact row target for double-clicks, including short or punctuated PNs.
            lines.append("    " + " ".join(text.splitlines()))
            targets[len(lines)] = pn
            links[len(lines)] = change or differences[-1]

        categories = defaultdict(list)
        for ref in sorted(changed_refs):
            old, new = a.by_ref[ref], b.by_ref[ref]
            if len(old) > 1 or len(new) > 1:
                category = "同位号物料集合变更"
            elif new <= added:
                category = "新物料引入"
            elif old <= removed:
                category = "物料整合"
            else:
                category = "常规替换"
            categories[category].append(ref)
        counter = 1
        for category in ("常规替换", "新物料引入", "物料整合", "同位号物料集合变更"):
            if not categories[category]:
                continue
            lines.append(f"    位号变更[{category}]:")
            for ref in categories[category]:
                old = a.options(ref, self.show_mpn_in_report)
                new = b.options(ref, self.show_mpn_in_report)
                record("位号换料", "", old, new, (ref,), "ref")
                lines.append(f"    {counter}.{ref} : {old} → {new}")
                links[len(lines)] = by_ref[ref] = differences[-1]
                counter += 1
        for label, refs, index in (("新增", added_refs, b), ("移除", removed_refs, a)):
            if refs:
                lines.append(f"    {label}位号:")
                for ref in sorted(refs):
                    value = index.options(ref, self.show_mpn_in_report)
                    record(label+"位号", "", value if index is a else "", value if index is b else "",
                           (ref,), "ref")
                    lines.append(f"    {counter}.{ref} : {value}")
                    links[len(lines)] = by_ref[ref] = differences[-1]
                    counter += 1
        if counter == 1:
            lines.append("    位号无变动")

        lines.extend(["", "5. 物料变动"])
        for label, pns, index in (("新增", added, b), ("移除", removed, a)):
            if pns:
                lines.append(f"    {label}物料:")
                for pn in sorted(pns):
                    suffix = "无位号" if not index.refs[pn] else f"{len(index.refs[pn])} 个位号"
                    desc = _list_values(index.values["Description"][pn])
                    mpns = _list_values(index.values["MPN"][pn])
                    detail = f"{pn}  {suffix}  填报数量 {index.quantity(pn)}"
                    if desc != "空白":
                        detail += f"  描述 {desc}"
                    if self.show_mpn_in_report and mpns != "空白":
                        detail += f"  MPN {mpns}"
                    record(label+"物料", pn, detail if index is a else "", detail if index is b else "")
                    add_detail(detail, pn)
        if not added and not removed:
            lines.append("    无新增或移除物料")

        lines.extend(["", "6. 物料数量变更与属性差异"])
        for (pn, text), change in zip(changes, differences):
            add_detail(text, pn, change)
        if not changes:
            lines.append("    共有物料的填报数量、描述和厂商料号无变更")
        lines.extend(["", "7. 各料号位号数量与分配变化"])
        for pn in sorted(added | removed | changed_pns):
            old_refs, new_refs = a.refs.get(pn, set()), b.refs.get(pn, set())
            if old_refs == new_refs:
                continue
            link = Difference("位号分配", "", pn, "", "", a.lines(pn), b.lines(pn))
            add_detail(f"{pn}  位号数量 {len(old_refs)} → {len(new_refs)}", pn, link)
            for action, refs in (("移除", old_refs - new_refs), ("新增", new_refs - old_refs)):
                for ref in sorted(refs):
                    lines.append(f"        {action}位号: {ref} → {pn}")
                    links[len(lines)] = by_ref[ref]
        if not added_refs and not removed_refs and not changed_refs:
            lines.append("    位号分配无变更")

        if a.dnp or b.dnp:
            lines.extend(["", "8. 不贴装（DNP）与装配状态变更"])
            for side, index in (("A", a), ("B", b)):
                row_count = sum(len(group) for group in index.dnp_rows.values())
                ref_count = sum(bool(r) for r in index.dnp)
                lines.append(f"BOM {side} 不贴装行数: {row_count}，不贴装位号数: {ref_count}")
            initial = len(lines)
            for ref in sorted(a.dnp.keys() | b.dnp.keys()):
                materials = a.dnp.get(ref, set()) | b.dnp.get(ref, set())
                # Include the actual replacement when a different PN is fitted at the same reference.
                if ref:
                    materials |= a.by_ref.get(ref, set()) | b.by_ref.get(ref, set())
                for pn in sorted(materials):
                    before, after = a.assembly_state(ref, pn), b.assembly_state(ref, pn)
                    if before != after:
                        record("贴装状态", pn, before, after, (ref,), "state")
                        add_detail(f"{ref or '无位号'}  {pn or '料号空白'}  {before} → {after}", pn)
            for pn in sorted(a.dnp_rows.keys() & b.dnp_rows.keys()):
                left, right = a.dnp_rows[pn], b.dnp_rows[pn]
                for i, label in enumerate(("填报数量", "描述", "厂商料号 (MPN)")):
                    if i == 0:
                        before, after = (_quantity([row[i] for row in group]) for group in (left, right))
                    else:
                        before, after = (_list_values({row[i] for row in group}) for group in (left, right))
                    if before != after:
                        record("不贴装"+("数量", "描述", "厂商料号")[i], pn, before, after,
                               mode="dnp", hide=i == 2 and not self.show_mpn_in_report)
                        change = f"{before} → {after}" if i != 2 or self.show_mpn_in_report else "已变更（按设置隐藏）"
                        add_detail(f"{pn or '料号空白'}  不贴装{label} {change}", pn)
            if len(lines) == initial:
                lines.append("    无不贴装差异")

        self.differences = differences
        self.end_time = datetime.now()
        elapsed = (self.end_time - self.start_time).total_seconds()
        timing = ["=== 处理时间统计 ===", f"开始时间: {self.start_time:%Y-%m-%d %H:%M:%S}",
                  f"结束时间: {self.end_time:%Y-%m-%d %H:%M:%S}", f"总耗时: {elapsed:.2f}秒", ""]
        self.report_links = {n + len(timing): link for n, link in links.items()}
        self.report_targets = {n + len(timing): pn for n, pn in targets.items()}
        self.update_progress(100, "处理完成")
        return "\n".join(timing + lines)


class BOMComparerGUI:
    def __init__(self, root):
        """初始化GUI"""
        self.root = root
        if not getattr(self.root, 'embedded', False):
            self.root.title("BOM比对工具 V1.4")

        # 设置窗口图标
        try:
            self.root.iconbitmap("icon.ico")
        except:
            pass  # 如果没有找到图标文件，则使用默认图标

        # 设置窗口大小 - 根据屏幕尺寸自适应
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()

        # 根据屏幕大小调整窗口尺寸
        # 对于小屏幕设备（如笔记本），使用较小的窗口尺寸
        if screen_width <= 1366 or screen_height <= 768:  # 常见的笔记本分辨率
            window_width = min(1000, int(screen_width * 0.85))  # 屏幕宽度的85%
            window_height = min(700, int(screen_height * 0.85))  # 屏幕高度的85%
            min_width = 800  # 较小的最小宽度
            min_height = 600  # 较小的最小高度
        else:  # 对于大屏幕设备，使用较大的窗口尺寸
            window_width = min(1200, int(screen_width * 0.75))  # 屏幕宽度的75%
            window_height = min(900, int(screen_height * 0.75))  # 屏幕高度的75%
            min_width = 1000  # 原来的最小宽度
            min_height = 750  # 原来的最小高度

        # 调整窗口大小，适应小屏幕
        if screen_height <= 900:  # 对于小屏幕，进一步减小窗口高度
            window_height = min(window_height, int(screen_height * 0.85))  # 最多使用屏幕高度的85%
            window_width = min(window_width, int(screen_width * 0.85))  # 最多使用屏幕宽度的85%

        # 计算窗口位置 - 使用固定偏移而不是百分比
        x = (screen_width - window_width) // 2  # 水平居中

        # 对于窗口高度，使用固定的上边距
        y = 20  # 固定距离屏幕顶部20像素

        # 确保坐标不为负
        x = max(0, x)
        y = max(0, y)

        # 设置窗口位置和大小
        self.root.geometry(f"{window_width}x{window_height}+{x}+{y}")
        self.root.minsize(min_width, min_height)  # 根据屏幕大小设置最小尺寸

        # 确保窗口居中并显示
        self.root.update_idletasks()  # 处理所有待处理的窗口事件，确保几何管理器已完成布局计算

        # 打印调试信息
        print(f"屏幕尺寸: {screen_width}x{screen_height}")
        print(f"窗口尺寸: {window_width}x{window_height}")
        print(f"窗口位置: +{x}+{y}")

        # 将窗口置于前台
        self.root.lift()
        self.root.attributes('-topmost', True)
        self.root.after_idle(lambda: self.root.attributes('-topmost', False))

        # 创建BOM比较器实例，传入root作为父窗口
        self.comparer = BOMComparer(parent_window=self.root)
        self.compare_thread = None
        self.sources = {}
        self.report_content = ""

        # 设置进度回调
        self.comparer.set_progress_callback(self.update_progress)

        # 进度变量
        self.progress_var = tk.DoubleVar()
        self.progress_var.set(0)

        # 文件选择的路径（两个文件选择共享一个路径）
        self.last_dir = os.path.expanduser("~")  # 默认为用户主目录

        # 清理配置文件中的无效字段
        self.clean_config_files()

        # 从配置文件加载设置
        self.load_config_from_file()

        # 检查更新相关方法
        self.check_updates_manually = self._check_updates_manually
        self.check_updates_on_startup = self._check_updates_on_startup

        # 设置界面样式
        self.setup_styles()

        # 设置UI组件
        self.setup_ui()

        # 窗口关闭前保存配置
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    def _check_updates_manually(self):
        """手动检查更新"""
        self.update_progress(0, "正在检查更新...")
        threading.Thread(target=self._check_updates, args=(True,), daemon=True).start()

    def _check_updates_on_startup(self):
        """启动时自动检查更新"""
        # 等待一些时间再检查，避免影响程序启动速度
        time.sleep(2)
        self._check_updates(False)

    def _check_updates(self, is_manual_check=False):
        """检查更新的实际实现"""
        try:
            # 检查更新
            has_update, latest_version, download_url, changelog, is_exe_update = check_for_updates(APP_VERSION)

            # 如果是手动检查，更新进度条
            if is_manual_check:
                self.update_progress(100, "检查更新完成")

            # 如果有更新，显示更新通知
            if has_update:
                # 在主线程中显示更新通知
                self.root.after(0, lambda: self._show_update_dialog(latest_version, download_url, changelog, is_exe_update))
            elif is_manual_check:
                # 如果是手动检查且没有更新，显示提示
                self.root.after(0, lambda: messagebox.showinfo("检查更新",
                                                            f"当前版本 {APP_VERSION} 已是最新版本。"))
        except Exception as e:
            print(f"检查更新时出错: {str(e)}")
            if is_manual_check:
                self.update_progress(100, "检查更新失败")
                self.root.after(0, lambda: messagebox.showerror("检查更新失败",
                                                             f"检查更新时出错: {str(e)}"))

    def _show_update_dialog(self, latest_version, download_url, changelog, is_exe_update):
        """显示更新对话框"""
        # 显示更新通知对话框
        if show_update_notification(self.root, APP_VERSION, latest_version, changelog, download_url, is_exe_update):
            # 用户选择更新，开始下载
            self._download_update(latest_version, download_url, is_exe_update)

    def _download_update(self, latest_version, download_url, is_exe_update):
        """下载更新"""
        try:
            # 获取屏幕尺寸
            screen_width = self.root.winfo_screenwidth()
            screen_height = self.root.winfo_screenheight()

            # 根据屏幕大小调整对话框尺寸
            if screen_width <= 1366 or screen_height <= 768:  # 小屏幕设备
                width = min(350, int(screen_width * 0.5))
                height = min(140, int(screen_height * 0.3))
            else:  # 大屏幕设备
                width = 400
                height = 150

            # 计算居中位置
            x = (screen_width - width) // 2
            y = (screen_height - height) // 2

            # 创建下载进度对话框
            progress_dialog = tk.Toplevel(self.root)
            progress_dialog.title("下载更新")
            progress_dialog.transient(self.root)  # 设置为父窗口的临时窗口

            # 先设置位置和大小，再显示窗口
            progress_dialog.geometry(f"{width}x{height}+{x}+{y}")
            progress_dialog.resizable(False, False)
            progress_dialog.withdraw()  # 先隐藏窗口

            # 设置为模态对话框
            progress_dialog.grab_set()  # 模态对话框

            # 创建内容框架
            frame = ttk.Frame(progress_dialog, padding=10)
            frame.pack(fill="both", expand=True)

            # 标题
            title_label = ttk.Label(frame, text=f"正在下载版本 {latest_version}", font=("微软雅黑", 10, "bold"))
            title_label.pack(pady=(0, 10))

            # 进度条 - 根据对话框宽度调整长度
            progress_var = tk.DoubleVar()
            progress_bar_length = width - 50  # 根据对话框宽度调整进度条长度
            progress_bar = ttk.Progressbar(frame, variable=progress_var, maximum=100, length=progress_bar_length)
            progress_bar.pack(pady=5)

            # 进度文本
            status_var = tk.StringVar()
            status_var.set("准备下载...")
            status_label = ttk.Label(frame, textvariable=status_var)
            status_label.pack(pady=5)

            # 进度百分比
            percent_var = tk.StringVar()
            percent_var.set("0%")
            percent_label = ttk.Label(frame, textvariable=percent_var)
            percent_label.pack()

            # 取消按钮
            cancel_button = ttk.Button(frame, text="取消", command=progress_dialog.destroy)
            cancel_button.pack(pady=10)

            # 准备下载路径
            if is_exe_update:
                # 获取当前程序路径
                current_exe = sys.executable
                # 如果是打包后的程序，使用当前程序路径
                if current_exe.endswith('.exe'):
                    # 生成新的文件名，保留原文件名的格式
                    new_exe = _get_updated_filename(os.path.basename(current_exe), latest_version)
                    download_path = os.path.join(os.path.dirname(current_exe), new_exe)
                else:
                    # 如果不是.exe，使用临时目录
                    download_path = os.path.join(tempfile.gettempdir(), f"BOM_Comparer_v{latest_version}.exe")
            else:
                # 如果是源代码包，使用临时目录
                download_path = os.path.join(tempfile.gettempdir(), f"BOM_Comparer_v{latest_version}.zip")

            # 进度回调函数
            def update_progress_callback(downloaded, total, progress):
                progress_var.set(progress * 100)
                percent_var.set(f"{progress * 100:.1f}%")
                status_var.set(f"已下载: {downloaded / 1024 / 1024:.2f} MB / {total / 1024 / 1024:.2f} MB")

            # 状态回调函数
            def status_callback(message):
                status_var.set(message)

            # 在新线程中下载
            def download_thread():
                try:
                    # 下载文件
                    success = download_with_resume(download_url, download_path,
                                                 update_progress_callback, status_callback)

                    # 如果下载成功
                    if success:
                        # 关闭进度对话框
                        progress_dialog.destroy()

                        # 显示下载完成对话框
                        if is_exe_update:
                            # 如果是可执行文件，询问用户是否关闭当前程序并运行新版本
                            if messagebox.askyesno("更新完成",
                                                f"新版本 {latest_version} 已下载完成。\n\n"
                                                f"是否关闭当前程序并运行新版本？"):
                                # 启动新版本并关闭当前程序
                                subprocess.Popen([download_path])
                                self.root.quit()
                                self.root.destroy()
                                sys.exit(0)
                        else:
                            # 如果是源代码包，提示用户下载完成
                            messagebox.showinfo("下载完成",
                                             f"新版本 {latest_version} 已下载到:\n{download_path}")
                    else:
                        # 如果下载失败，显示错误消息
                        messagebox.showerror("下载失败",
                                         f"下载新版本 {latest_version} 失败。\n"
                                         f"请稍后重试或访问官方网站手动下载。")
                except Exception as e:
                    # 如果发生异常，显示错误消息
                    messagebox.showerror("下载错误",
                                     f"下载过程中发生错误: {str(e)}")

            # 所有内容创建完成后再显示对话框
            progress_dialog.update_idletasks()  # 确保所有内容已经布局完成
            progress_dialog.deiconify()  # 显示对话框

            # 启动下载线程
            threading.Thread(target=download_thread, daemon=True).start()

        except Exception as e:
            messagebox.showerror("更新错误", f"准备更新时发生错误: {str(e)}")

    def setup_styles(self):
        """设置自定义样式，模拟macOS/Figma风格"""
        # 定义字体
        self.default_font = Font(family="Arial", size=10)
        self.title_font = Font(family="Arial", size=12, weight="bold")
        self.heading_font = Font(family="Arial", size=14, weight="bold")

        # 获取适合的等宽字体
        try:
            available_fonts = list(tk_font.families())
            code_font_name = "Consolas"
            if code_font_name not in available_fonts:
                for font in ["Courier New", "Courier", "Monospace", "DejaVu Sans Mono"]:
                    if font in available_fonts:
                        code_font_name = font
                        break
                else:
                    code_font_name = "TkFixedFont"  # tkinter的默认等宽字体
        except:
            code_font_name = "Consolas"

        self.code_font = Font(family=code_font_name, size=10)

        style = ttk.Style()

        # 配置基础样式
        style.configure("TFrame", background="#f5f5f7")
        style.configure("TLabel", background="#f5f5f7", font=self.default_font)
        style.configure("TButton",
                        font=self.default_font,
                        padding=6,
                        background="#f3f4f6",
                        foreground="#1d1d1f",
                        bordercolor="#9ca3af",
                        lightcolor="#9ca3af",
                        darkcolor="#9ca3af",
                        borderwidth=1,
                        relief="raised")
        style.map("TButton",
                  background=[('active', '#e5e7eb'), ('pressed', '#d1d5db')],
                  bordercolor=[('active', '#6b7280'), ('pressed', '#4b5563')],
                  relief=[('pressed', 'sunken'), ('!pressed', 'raised')])

        # 标题标签样式
        style.configure("Title.TLabel", font=self.heading_font, foreground="#1d1d1f", background="#f5f5f7")

        # 现代按钮样式
        style.configure("Modern.TButton",
                        font=self.default_font,
                        background="#0071e3",
                        foreground="white",
                        bordercolor="#005bbd",
                        lightcolor="#005bbd",
                        darkcolor="#005bbd",
                        borderwidth=1,
                        padding=(12, 6),
                        relief="raised")
        style.map("Modern.TButton",
                  background=[('active', '#0077ed'), ('pressed', '#005bbd')],
                  relief=[('pressed', 'sunken'), ('!pressed', 'raised')])

        # 次要按钮样式
        style.configure("Secondary.TButton",
                        font=self.default_font,
                        background="#e6e6e6",
                        foreground="#1d1d1f",
                        bordercolor="#9ca3af",
                        lightcolor="#9ca3af",
                        darkcolor="#9ca3af",
                        borderwidth=1,
                        padding=(12, 6),
                        relief="raised")
        style.map("Secondary.TButton",
                  background=[('active', '#d9d9d9'), ('pressed', '#cccccc')],
                  relief=[('pressed', 'sunken'), ('!pressed', 'raised')])

        # 进度条样式
        style.configure("Modern.Horizontal.TProgressbar",
                        background="#0071e3",
                        troughcolor="#e6e6e6",
                        borderwidth=0,
                        thickness=6)

        # 自定义LabelFrame样式
        style.configure("Card.TLabelframe",
                        background="white",
                        relief="flat",
                        borderwidth=0,
                        padding=15)
        style.configure("Card.TLabelframe.Label",
                        font=self.title_font,
                        background="white",
                        foreground="#1d1d1f")

    def create_rounded_frame(self, parent, **kwargs):
        """创建圆角边框的框架"""
        frame = ttk.Frame(parent, style="Card.TFrame", **kwargs)
        return frame

    def setup_ui(self):
        """设置UI组件"""
        embedded_mode = getattr(self.root, 'embedded', False)
        outer_pad = 0 if embedded_mode else 15

        main_container = ttk.Frame(self.root)
        main_container.pack(fill="both", expand=True, padx=outer_pad, pady=outer_pad)
        main_container.configure(style="TFrame")

        # 应用标题
        header_frame = ttk.Frame(main_container)
        if not embedded_mode:
            header_frame.pack(fill="x", pady=(0, 8))  # 减小标题下方的间距

        if not embedded_mode:
            title_label = ttk.Label(header_frame, text="BOM 对比工具", font=self.heading_font, foreground="#1d1d1f")
            title_label.pack(side="left")
            version_label = ttk.Label(header_frame, text="V1.4 | 小航 2025.4", foreground="#888888")
            version_label.pack(side="right", padx=(0, 3))  # 右侧添加小间距

        if not embedded_mode:
            # 添加设置按钮
            self.settings_button = tk.Button(header_frame, text="设置", command=self.show_settings,
                                          bg="#e6e6e6", fg="#1d1d1f", font=self.default_font,
                                          relief="raised", bd=1, padx=6, pady=1,  # 减小按钮内边距
                                          activebackground="#d9d9d9", activeforeground="#1d1d1f")
            self.settings_button.pack(side="right", padx=3)  # 减小按钮间距

            # 添加帮助按钮
            self.help_button = tk.Button(header_frame, text="帮助", command=self.show_help,
                                       bg="#e6e6e6", fg="#1d1d1f", font=self.default_font,
                                       relief="raised", bd=1, padx=6, pady=1,  # 使用与设置按钮一致的内边距
                                       activebackground="#d9d9d9", activeforeground="#1d1d1f")
            self.help_button.pack(side="right", padx=3)  # 使用与设置按钮一致的外边距

            # 添加关于按钮
            self.about_button = tk.Button(header_frame, text="关于", command=self.show_about,
                                        bg="#e6e6e6", fg="#1d1d1f", font=self.default_font,
                                        relief="raised", bd=1, padx=6, pady=1,  # 使用与设置按钮一致的内边距
                                        activebackground="#d9d9d9", activeforeground="#1d1d1f")
            self.about_button.pack(side="right", padx=3)  # 使用与设置按钮一致的外边距

        # 文件选择区域的卡片
        if embedded_mode:
            file_header = ttk.Frame(main_container)
            file_header.pack(fill="x", pady=(0, 2))
            ttk.Label(file_header, text="文件选择", font=self.default_font).pack(side="left")
            self.settings_button = tk.Button(file_header, text="设置", command=self.show_settings,
                                          bg="#e6e6e6", fg="#1d1d1f", font=self.default_font,
                                          relief="raised", bd=1, padx=6, pady=1,
                                          activebackground="#d9d9d9", activeforeground="#1d1d1f")
            self.settings_button.pack(side="right", padx=3)
            file_select_card = ttk.Frame(main_container, relief="groove", borderwidth=1)
        else:
            file_select_card = ttk.LabelFrame(main_container, text="文件选择")
        file_select_card.pack(fill="x", pady=2)  # 减小外边距
        file_select_card.configure(padding=3)  # 设置更小的内边距

        # 创建网格布局容器
        file_grid = ttk.Frame(file_select_card)
        file_grid.pack(fill="x", padx=5, pady=3)  # 减小内边距

        # 修改为水平布局：基准BOM(A)和对比BOM(B)并排显示
        # 基准BOM文件选择 - 左半部分
        ttk.Label(file_grid, text="基准BOM(A):", width=10, anchor="e").grid(row=0, column=0, padx=(0, 2), pady=2, sticky="e")
        self.file_a_entry = ttk.Entry(file_grid)
        self.file_a_entry.grid(row=0, column=1, padx=1, pady=2, sticky="ew")

        self.browse_a = browse_a_button = ttk.Button(file_grid, text="浏览", command=self.select_file_a, width=5)
        browse_a_button.grid(row=0, column=2, padx=(1, 10), pady=2)

        # 对比BOM文件选择 - 右半部分
        ttk.Label(file_grid, text="对比BOM(B):", width=10, anchor="e").grid(row=0, column=3, padx=(10, 2), pady=2, sticky="e")
        self.file_b_entry = ttk.Entry(file_grid)
        self.file_b_entry.grid(row=0, column=4, padx=1, pady=2, sticky="ew")

        self.browse_b = browse_b_button = ttk.Button(file_grid, text="浏览", command=self.select_file_b, width=5)
        browse_b_button.grid(row=0, column=5, padx=(1, 0), pady=2)

        # 使列可伸缩 - 两个输入框都可以伸缩
        file_grid.columnconfigure(1, weight=1)
        file_grid.columnconfigure(4, weight=1)

        # 添加BOM数据显示区域 - 增加高度
        data_card = ttk.Frame(main_container)
        data_card.pack(fill="both", expand=True, pady=1)  # 从2减小到1
        data_card.configure(padding=1)  # 从2减小到1

        # 创建一个垂直分隔区域，上部显示BOM数据，下部显示对比结果
        main_paned = ttk.PanedWindow(data_card, orient=tk.VERTICAL)
        main_paned.pack(fill="both", expand=True, padx=2, pady=2)  # 从3减小到2
        self.main_paned = main_paned

        # 上部区域 - BOM数据
        top_frame = ttk.Frame(main_paned)

        # 创建垂直分栏
        self.paned_window = ttk.PanedWindow(top_frame, orient=tk.HORIZONTAL)
        self.paned_window.pack(fill="both", expand=True)

        # BOM A 数据显示区域
        self.bom_a_frame = ttk.LabelFrame(self.paned_window, text="基准BOM(A)数据")
        self.paned_window.add(self.bom_a_frame, weight=1)

        # BOM B 数据显示区域
        self.bom_b_frame = ttk.LabelFrame(self.paned_window, text="对比BOM(B)数据")
        self.paned_window.add(self.bom_b_frame, weight=1)

        # 创建BOM A的表格
        self.create_bom_table(self.bom_a_frame, is_bom_a=True)

        # 创建BOM B的表格
        self.create_bom_table(self.bom_b_frame, is_bom_a=False)

        # 添加详细比较区域和结果区域到主分隔窗口
        main_paned.add(top_frame, weight=3)

        # 下部区域 - 详细比较和结果
        bottom_frame = ttk.Frame(main_paned)

        # 设置表格同步滚动
        self.sources = {side: SourceView(getattr(self, f"bom_{side}_frame"),
                                         getattr(self, f"bom_{side}_tree"), self._find_part)
                        for side in ("a", "b")}

        # 操作按钮框架
        button_card = ttk.Frame(bottom_frame)
        button_card.pack(fill="x", pady=2)  # 减小外部间距

        # 操作按钮区
        actions_frame = ttk.Frame(button_card)
        actions_frame.pack(fill="x", pady=0)  # 减小内部间距

        # 左侧主要操作按钮
        left_buttons = ttk.Frame(actions_frame)
        left_buttons.pack(side="left")

        # 使用标准样式但自定义外观
        self.compare_button = tk.Button(left_buttons, text="开始对比", command=self.start_compare,
                                      bg="#0071e3", fg="white", font=self.default_font,
                                      relief="raised", bd=1, padx=8, pady=3,  # 减小按钮内部间距
                                      activebackground="#0077ed", activeforeground="white")
        self.compare_button.pack(side="left", padx=(0, 6))  # 减小按钮间距

        self.save_button = tk.Button(left_buttons, text="保存结果", command=self.save_result,
                                    bg="#e6e6e6", fg="#1d1d1f", font=self.default_font,
                                    relief="raised", bd=1, padx=8, pady=3,  # 减小按钮内部间距
                                    activebackground="#d9d9d9", activeforeground="#1d1d1f")
        self.save_button.pack(side="left")

        # 右侧辅助按钮
        right_buttons = ttk.Frame(actions_frame)
        right_buttons.pack(side="right")
        self.save_button.configure(state="disabled")
        self.sync_scroll = tk.BooleanVar(self.root, True)
        ttk.Checkbutton(right_buttons, text="同步滚动", variable=self.sync_scroll).pack(side="left", padx=8)
        self._sync_sources()
        ttk.Label(right_buttons, text="单击定位源行  ·  双击看详情  ·  Ctrl+C 复制", foreground="#536980").pack(side="right")

        # 结果显示区域
        self.tabs = ttk.Notebook(bottom_frame)
        self.tabs.pack(fill="both", expand=True, pady=2)
        self.detail = DifferenceView(self.tabs, self._locate)
        self.tabs.add(self.detail, text="  差异明细  ")
        result_inner = ttk.Frame(self.tabs)
        self.tabs.add(result_inner, text="  完整报告  ")
        self.tabs.bind("<<NotebookTabChanged>>", self._report_tab)

        # 使用ScrolledText显示结果，设置现代感的外观
        self.result_text = scrolledtext.ScrolledText(
            result_inner,
            wrap=tk.WORD,
            height=35,  # 从30增加到35
            font=self.code_font,
            background="white",
            foreground="#333333",
            borderwidth=0,
            padx=8,  # 减小水平内边距
            pady=8   # 减小垂直内边距
        )
        self.result_text.pack(fill="both", expand=True)

        # 结果文本框样式设置
        self.result_text.tag_configure("clickable", foreground="#0066cc", underline=True)
        self.result_text.bind("<Double-Button-1>", self.on_result_double_click)

        # 添加到主分隔窗口
        main_paned.add(bottom_frame, weight=7)
        if getattr(self.root, 'embedded', False):
            self.root.after(250, self._set_embedded_compare_sash)

        # 添加欢迎文本
        welcome_text = """欢迎使用BOM对比工具！

使用步骤:
1. 使用"浏览"按钮选择基准BOM和对比BOM文件
2. 点击"开始对比"按钮开始分析
3. 分析结果会显示在此区域
4. 单击差异定位源行，双击查看详情。保存结果可选择 TXT 或 Excel。

祝您使用愉快！
"""
        self.result_text.insert(tk.END, welcome_text)
        self.result_text.config(state="disabled")

        # 添加文本标签的悬停效果
        hover_buttons = [self.compare_button, self.save_button, self.settings_button]
        for optional_button in ('help_button', 'about_button', 'update_button'):
            if hasattr(self, optional_button):
                hover_buttons.append(getattr(self, optional_button))
        for button in hover_buttons:
            button.bind("<Enter>", self.on_button_hover)
            button.bind("<Leave>", self.on_button_leave)

        footer = ttk.Frame(main_container)
        footer.pack(fill="x", pady=3, before=data_card, side="bottom")
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(footer, variable=self.progress_var, maximum=100, length=120)
        self.progress_bar.pack(side="right", padx=4)
        self.progress_percent = ttk.Label(footer, text="0%")
        self.progress_percent.pack(side="right", padx=4)
        self.status_var = tk.StringVar(value="选择 A 和 B，确认预览后开始对比")
        self.progress_text = ttk.Label(footer, textvariable=self.status_var, foreground="#405C76")
        self.progress_text.pack(side="left", fill="x", expand=True)
        for entry in (self.file_a_entry, self.file_b_entry):
            var = tk.StringVar(entry)
            entry.configure(textvariable=var)
            entry.path_var = var
            var.trace_add("write", self._path_changed)

    def _path_changed(self, *_):
        if self.report_content:
            self._clear_report()
            self.status_var.set("路径已变更，请重新对比")

    def _locate(self, change):
        for side, source in self.sources.items():
            lines = () if change is None else (change.left if side == "a" else change.right)
            source.locate(lines, clear=change is None)

    def _find_part(self, pn):
        if self.report_content:
            self.tabs.select(self.detail)
            self.detail.search(pn)

    def _report_tab(self, *_):
        if self.tabs.index("current") == 1 and self.report_content and not self.result_text.get("1.0", "1.1"):
            self.result_text.config(state="normal")
            self.result_text.insert("1.0", self.report_content)
            if len(self.report_content) < 80000:
                self.highlight_text()
            self.result_text.config(state="disabled")
            self.result_text.see("1.0")

    def _set_embedded_compare_sash(self):
        try:
            total_height = self.main_paned.winfo_height()
            if total_height > 200:
                self.main_paned.sashpos(0, int(total_height * 0.40))
        except Exception:
            pass

    def on_button_hover(self, event):
        """鼠标悬停在按钮上的效果"""
        event.widget.configure(cursor="hand2")
        # 为tk.Button添加高亮效果
        if isinstance(event.widget, tk.Button):
            if event.widget.cget("bg") == "#0071e3":  # 主按钮
                event.widget.configure(bg="#0077ed")
            else:  # 次要按钮
                event.widget.configure(bg="#d9d9d9")

    def on_button_leave(self, event):
        """鼠标离开按钮的效果"""
        event.widget.configure(cursor="")
        # 恢复tk.Button的原始颜色
        if isinstance(event.widget, tk.Button):
            if event.widget.cget("fg") == "white":  # 主按钮
                event.widget.configure(bg="#0071e3")
            else:  # 次要按钮
                event.widget.configure(bg="#e6e6e6")

    def select_file_a(self):
        self._select_file("a")

    def select_file_b(self):
        self._select_file("b")

    def _clear_report(self):
        self.report_content = ""
        self.detail.set_data(None)
        self.tabs.select(self.detail)
        self.comparer.differences = []
        self.result_text.config(state="normal")
        self.result_text.delete(1.0, tk.END)
        self.result_text.config(state="disabled")
        self.save_button.config(state="disabled")
        self.comparer.report_targets = {}
        self.comparer.report_links = {}
        self.progress_var.set(0)
        self.progress_percent.config(text="0%")

    def _select_file(self, side):
        if self.compare_thread and self.compare_thread.is_alive():
            return
        path = filedialog.askopenfilename(
            title="选择基准BOM文件" if side == "a" else "选择对比BOM文件",
            filetypes=FILE_TYPES, initialdir=self.last_dir,
        )
        if not path:
            return
        try:
            from bom_toolbox_core.import_preview import choose_options
            options = choose_options(self.root, path, self.comparer.import_mapping())
            if options is None:
                return
            self._load_preview(side, path, options)
            self.last_dir = os.path.dirname(path)
        except Exception as exc:
            if "用户取消了" in str(exc):
                self.update_progress(0, "用户取消了操作")
            else:
                self.update_progress(0)
                self.show_error(f"加载BOM {side.upper()}文件失败: {exc}")

    def _load_preview(self, side, path, options=None):
        """Read successfully before replacing either the prior path or the preview."""
        self.update_progress(0, f"加载BOM {side.upper()}文件...")
        # Selections live on each accepted snapshot. Refreshes can reuse that side's
        # choices for the same file only, even if both sides refer to one workbook.
        previous = getattr(self.comparer, f"bom_{side}")
        if options is None and previous is not None and previous.attrs.get("source") == os.path.abspath(path):
            options = deepcopy(previous.attrs.get("import_options"))
        if options is not None and "columns" in options and hasattr(self, "sources"):
            # Confirmed mappings need no Tk dialog. The worker receives plain data only.
            reader = BOMComparer()
            reader.field_mappings = deepcopy(self.comparer.field_mappings)
            frame = run_job(self.root, f"正在载入 BOM {side.upper()}…",
                            lambda: reader.load_bom(path, options=options))
        else:
            frame = self.comparer.load_bom(path, options=options)
        tree = getattr(self, f"bom_{side}_tree")
        entry = getattr(self, f"file_{side}_entry")
        self._clear_report()
        tree.delete(*tree.get_children())
        flags = _dnp_flags(frame)
        preview = frame
        if any(flags):
            # Keep the original row and status text. The derived label is for preview only.
            label = "装配判定"
            while label in frame:
                label += "*"
            preview = frame.copy(deep=False)
            preview.insert(0, label, ["不贴装" if flag else "贴装" for flag in flags])
            tree.tag_configure("dnp", foreground="#9A4A08")
        columns = list(preview.columns)
        tree.configure(displaycolumns="#all")
        tree.configure(columns=columns)
        # Bring identifying columns into view even on compact displays.
        primary = [c for c in ("P/N", "Reference", "Quantity") if c in columns]
        tree.configure(displaycolumns=primary + [c for c in columns if c not in primary])
        font = tk_font.Font()
        for name in columns:
            width = 80 if name in ("Item", "Quantity") else max(100, font.measure(name) + 20)
            tree.heading(name, text=name)
            tree.column(name, width=width, anchor="center", stretch=True, minwidth=80)
        if hasattr(self, "sources"):
            self.sources[side].set_data(preview, flags, frame.attrs["source_rows"])
            title = ("基准 A" if side == "a" else "对比 B") + "  ·  " + frame.attrs["sheet"]
            getattr(self, f"bom_{side}_frame").configure(text=title)
        else:
            for i, row in enumerate(preview.itertuples(index=False, name=None)):
                tree.insert("", "end", values=[str(v) for v in row])
        self.comparer.optimize_column_widths(tree, preview, columns)
        setattr(self.comparer, f"bom_{side}", frame)
        if self.comparer.mapping_changed and self.save_config_to_file():
            self.comparer.mapping_changed = False
        entry.delete(0, tk.END)
        entry.insert(0, path)
        if self.comparer.bom_a is not None and self.comparer.bom_b is not None:
            self.sync_column_widths()
        extra = f"，不贴装 {sum(flags)} 行" if any(flags) else ""
        self.update_progress(100, f"BOM {side.upper()} 已读取{frame.attrs['location']}{extra}")

    def _refresh_previews(self, file_a, file_b):
        # Mapping dialogs must run in the Tk thread. Pass immutable snapshots to the worker.
        for side, path in (("a", file_a), ("b", file_b)):
            frame = getattr(self.comparer, f"bom_{side}")
            if not run_job(getattr(self, "root", None), "正在核对文件是否变化…",
                           lambda: self.comparer.preview_is_current(frame, path)):
                self._load_preview(side, path)
        return self.comparer.bom_a, self.comparer.bom_b

    def sync_column_widths(self):
        """同步两个BOM表格的列宽，以便更好地对比"""
        # 确保两个表都已加载
        if not hasattr(self, 'bom_a_tree') or not hasattr(self, 'bom_b_tree'):
            return

        # 获取两个表的列
        a_columns = self.bom_a_tree["columns"]
        b_columns = self.bom_b_tree["columns"]

        # 没有列则返回
        if not a_columns or not b_columns:
            return

        # 为特定列设置最大宽度限制
        column_max_widths = {
            'Item': 80,       # Item列宽度限制为80像素
            'Quantity': 80    # Quantity列宽度限制为80像素
        }

        # 处理两个表格共有的列
        common_columns = set()
        for col in a_columns:
            if col in b_columns:
                common_columns.add(col)

        # 遍历共有列，设置相同的宽度
        for col in common_columns:
            # 如果是Item或Quantity列，使用固定宽度
            if col in column_max_widths:
                fixed_width = column_max_widths[col]
                self.bom_a_tree.column(col, width=fixed_width)
                self.bom_b_tree.column(col, width=fixed_width)
            else:
                # 其他列使用最大宽度
                a_width = self.bom_a_tree.column(col, "width")
                b_width = self.bom_b_tree.column(col, "width")
                max_width = max(a_width, b_width)
                self.bom_a_tree.column(col, width=max_width)
                self.bom_b_tree.column(col, width=max_width)

    def update_progress(self, progress, message=""):
        """更新进度显示"""
        if threading.current_thread() is not threading.main_thread():
            self.root.after(0, self.update_progress, progress, message)
            return
        self.progress_var.set(progress)
        self.progress_percent.config(text=f"{int(progress)}%")

        if message:
            self.status_var.set(message)
        self.root.update_idletasks()

    def start_compare(self):
        """开始比较两个BOM文件"""
        if self.compare_thread and self.compare_thread.is_alive():
            return
        self._clear_report()
        file_a = self.file_a_entry.get().strip()
        file_b = self.file_b_entry.get().strip()

        if not file_a or not file_b:
            self.show_error("请先选择两个BOM文件")
            return

        if not os.path.exists(file_a) or not os.path.exists(file_b):
            self.show_error("文件不存在")
            return

        # 禁用按钮，防止重复点击
        self.compare_button["state"] = "disabled"

        try:
            snapshots = self._refresh_previews(file_a, file_b)
        except Exception as exc:
            self.compare_button.config(state="normal")
            if "用户取消了" in str(exc):
                self.update_progress(0, "用户取消了操作")
            else:
                self.show_error(f"刷新预览失败，已停止比对：{exc}")
            return
        for button in (self.browse_a, self.browse_b, self.settings_button):
            button.config(state="disabled")
        self.update_progress(0, "比较中...")
        self.file_a_entry.configure(state="readonly")
        self.file_b_entry.configure(state="readonly")
        self.compare_thread = threading.Thread(target=self.run_compare, args=snapshots, daemon=True)
        self.compare_thread.start()

    def _finish_compare(self):
        for button in (self.browse_a, self.browse_b, self.settings_button):
            button.config(state="normal")
        self.file_a_entry.configure(state="normal")
        self.file_b_entry.configure(state="normal")
        self.compare_button.config(state="normal")

    def run_compare(self, bom_a, bom_b):
        """Compare the exact snapshots displayed in the preview."""
        try:
            result = self.comparer.compare(bom_a, bom_b, is_dataframe=True)
            # 检查结果是否为空
            if not result or len(result.strip()) == 0:
                error_message = "比较结果为空，请检查BOM文件是否有内容"
                print(error_message)
                self.root.after(0, lambda: self.show_error(error_message))
                return

            print(f"比较完成，结果长度: {len(result)}")


            # 在主线程中显示结果
            self.root.after(0, lambda: self.show_result(result))

        except Exception as e:
            error_message = f"比较过程中出错: {str(e)}"
            print(f"错误详情: {error_message}")
            traceback.print_exc()
            # 在主线程中显示错误
            self.root.after(0, lambda: self.show_error(error_message))
        finally:
            # 恢复按钮状态
            self.root.after(0, self._finish_compare)

    def show_result(self, result):
        self.report_content = result
        self.detail.set_data(self.comparer.differences)
        self.tabs.select(self.detail)
        self.save_button.config(state=tk.NORMAL)
        total = len(self.comparer.differences)
        a, b = len(self.comparer.bom_a), len(self.comparer.bom_b)
        self.update_progress(100, f"已比对 A {a:,} 行、B {b:,} 行  ·  {total:,} 条差异  ·  保存结果包含全部记录")

    def highlight_text(self):
        """为报告中的不同部分应用不同颜色"""
        content = self.result_text.get(1.0, tk.END)

        # 重置文本颜色
        self.result_text.tag_configure("header", foreground="#0066cc", font=self.title_font)
        self.result_text.tag_configure("section", foreground="#333333", font=self.title_font)
        # 新增二级标题样式，使用粗体并稍微增大字号
        self.result_text.tag_configure("subsection", foreground="#555555", font=("Arial", 11, "bold"))
        self.result_text.tag_configure("added", foreground="#008800")
        self.result_text.tag_configure("removed", foreground="#cc0000")
        self.result_text.tag_configure("changed", foreground="#cc6600")
        self.result_text.tag_configure("warning", foreground="#cc6600")
        self.result_text.tag_configure("time", foreground="#666666")
        self.result_text.tag_configure("reference", foreground="#0066cc")

        # 查找并应用样式
        lines = content.split('\n')
        line_index = 1

        for line in lines:
            line_end = f"{line_index}.end"

            # 应用标题样式
            if line.startswith("==="):
                self.result_text.tag_add("header", f"{line_index}.0", line_end)
            # 应用章节样式
            elif re.match(r"^\d+\.\s+", line):
                self.result_text.tag_add("section", f"{line_index}.0", line_end)
            # 应用二级标题样式 - 添加对二级标题的识别，例如"位号变更[常规替换]:"这样的模式
            elif line.strip().startswith("    ") and ":" in line and not line.strip().startswith("    位号:"):
                if any(keyword in line for keyword in ["位号变更", "新增位号", "移除位号", "新增物料", "移除物料", "数量变更"]):
                    self.result_text.tag_add("subsection", f"{line_index}.0", line_end)
            # 应用位号信息样式
            elif "    位号:" in line:
                self.result_text.tag_add("reference", f"{line_index}.0", line_end)
            # 应用新增位号样式
            elif "新增位号:" in line or ("新增" in line and not "物料" in line):
                self.result_text.tag_add("added", f"{line_index}.0", line_end)
            # 应用移除位号样式
            elif "移除位号:" in line or ("移除" in line and not "物料" in line):
                self.result_text.tag_add("removed", f"{line_index}.0", line_end)
            # 应用新增物料样式
            elif "新增物料" in line or "新增:" in line:
                self.result_text.tag_add("added", f"{line_index}.0", line_end)
            # 应用移除物料样式
            elif "移除物料" in line or "移除:" in line:
                self.result_text.tag_add("removed", f"{line_index}.0", line_end)
            # 应用变更项样式
            elif "变更" in line or "→" in line:
                self.result_text.tag_add("changed", f"{line_index}.0", line_end)
            # 应用警告样式
            elif "警告" in line:
                self.result_text.tag_add("warning", f"{line_index}.0", line_end)
            # 应用时间信息样式
            elif "时间" in line:
                self.result_text.tag_add("time", f"{line_index}.0", line_end)

            line_index += 1

    def show_error(self, error_message):
        """显示错误信息"""
        self.status_var.set("对比失败")

        # 使用现代风格的错误对话框
        error_window = tk.Toplevel(self.root)
        error_window.title("错误")

        # 根据屏幕大小调整对话框尺寸
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()

        # 对于小屏幕设备，使用较小的对话框尺寸
        if screen_width <= 1366 or screen_height <= 768:
            dialog_width = min(350, int(screen_width * 0.5))
            dialog_height = min(180, int(screen_height * 0.3))
            min_width = 300
            min_height = 150
        else:
            dialog_width = 400
            dialog_height = 200
            min_width = 400
            min_height = 200

        error_window.geometry(f"{dialog_width}x{dialog_height}")
        error_window.minsize(min_width, min_height)
        error_window.configure(bg="white")

        # 设置模态
        error_window.transient(self.root.winfo_toplevel())
        error_window.grab_set()

        # 错误图标和标题
        header_frame = ttk.Frame(error_window)
        header_frame.pack(fill="x", padx=20, pady=15)

        ttk.Label(header_frame, text="处理出错", font=self.heading_font).pack(side="left")

        # 错误详情
        detail_frame = ttk.Frame(error_window)
        detail_frame.pack(fill="both", expand=True, padx=20, pady=(0, 10))

        # 只显示友好的错误信息，不显示技术细节
        error_text = scrolledtext.ScrolledText(detail_frame, wrap="word", height=4)
        error_text.pack(fill="both", expand=True)

        # 提取主要错误信息并进一步处理
        main_error = error_message.split('\n')[0] if '\n' in error_message else error_message

        # 特殊处理某些错误消息
        if "Missing optional dependency" in main_error and "xlrd" in main_error:
            main_error = "缺少读取Excel所需的库，请安装xlrd库:\npip install xlrd>=2.0.1"

        error_text.insert("1.0", main_error)
        error_text.configure(state="disabled")

        # 关闭按钮
        button_frame = ttk.Frame(error_window)
        button_frame.pack(fill="x", padx=20, pady=15)

        close_button = tk.Button(button_frame, text="关闭",
                                command=error_window.destroy,
                                bg="#e6e6e6", fg="#1d1d1f", font=self.default_font,
                                relief="flat", padx=12, pady=6,
                                activebackground="#d9d9d9", activeforeground="#1d1d1f")
        close_button.pack(side="right")

        # 确保窗口获取焦点
        error_window.focus_set()

        # 重新启用按钮
        self.compare_button.config(state=tk.NORMAL)
        self.save_button.config(state=tk.NORMAL if self.result_text.get("1.0", "end").strip() else tk.DISABLED)

    def _generate_default_filename(self):
        """生成默认的保存文件名"""
        # 获取当前日期和时间
        now = datetime.now()
        date_str = now.strftime("%Y%m%d_%H%M%S")

        # 生成简化的默认文件名：BOM对比结果_日期时间.txt
        default_filename = f"BOM对比结果_{date_str}"

        # 移除文件名中的非法字符
        invalid_chars = ['\\', '/', ':', '*', '?', '"', '<', '>', '|']
        for char in invalid_chars:
            default_filename = default_filename.replace(char, '_')

        return default_filename

    def save_result(self):
        """保存对比结果"""
        content = self.report_content
        if not content.strip():
            messagebox.showinfo("提示", "没有可保存的结果")
            return

        # 生成默认文件名
        default_filename = self._generate_default_filename()

        # 使用last_dir作为默认保存路径，这个变量在选择B BOM文件时已更新为B BOM文件所在目录
        file_path = filedialog.asksaveasfilename(
            initialdir=self.last_dir,
            initialfile=default_filename,
            title="保存对比结果",
            defaultextension=".txt",
            filetypes=[("文本文件", "*.txt"), ("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
        )

        if file_path:
            try:
                for frame in (self.comparer.bom_a, self.comparer.bom_b):
                    if frame is not None and frame.attrs.get("source") and Path(file_path).resolve() == Path(frame.attrs["source"]).resolve():
                        raise ValueError("报告不能覆盖输入 BOM，请更换保存文件名。")
                if file_path.lower().endswith('.xlsx'):
                    self.save_as_excel(file_path, content)
                else:
                    run_job(self.root, "正在写入并回读 TXT 报告…",
                            lambda: write_text_report(file_path, content))
                    self.status_var.set(f"结果已保存至: {file_path}")
                    # 现代成功消息
                    messagebox.showinfo("成功", "对比结果已成功保存到文件")
            except Exception as e:
                messagebox.showerror("错误", f"保存文件时出错: {str(e)}")

    def save_as_excel(self, file_path, content):
        """将对比结果保存为Excel文件

        Args:
            file_path (str): 保存文件的路径
            content (str): 对比结果文本内容
        """
        try:
            items = getattr(getattr(self, "comparer", None), "differences", ())
            run_job(getattr(self, "root", None), "正在写入并回读 Excel 报告…",
                    lambda: write_report(file_path, content, items))
            self.status_var.set(f"结果已保存至Excel文件: {file_path}")
            messagebox.showinfo("成功", "对比结果已成功保存为Excel文件")

            # 询问是否打开文件
            if messagebox.askyesno("保存成功", f"结果已保存为Excel文件: {os.path.basename(file_path)}\n\n是否打开文件？"):
                # 尝试打开文件
                if os.name == 'nt':  # Windows
                    os.startfile(file_path)
                elif os.name == 'posix':  # macOS 和 Linux
                    if os.path.exists('/usr/bin/open'):  # macOS
                        subprocess.call(['open', file_path])
                    else:  # Linux
                        subprocess.call(['xdg-open', file_path])

        except Exception as e:
            messagebox.showerror("错误", f"保存Excel文件时出错: {str(e)}")

    def show_about(self):
        """显示关于信息"""
        about_window = tk.Toplevel(self.root)
        about_window.title("关于")

        # 根据屏幕大小调整对话框尺寸
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()

        # 对于小屏幕设备，使用较小的对话框尺寸
        if screen_width <= 1366 or screen_height <= 768:
            dialog_width = min(350, int(screen_width * 0.5))
            dialog_height = min(350, int(screen_height * 0.5))
        else:
            dialog_width = 400
            dialog_height = 400

        about_window.resizable(False, False)
        about_window.configure(bg="white")

        # 设置模态
        about_window.transient(self.root)
        about_window.grab_set()

        # 窗口居中显示
        self.center_window(about_window, dialog_width, dialog_height)

        # 应用标志和名称
        header_frame = ttk.Frame(about_window)
        header_frame.pack(fill="x", padx=30, pady=20)

        title_label = ttk.Label(header_frame, text="BOM对比工具", font=("Arial", 18, "bold"), foreground="#0071e3", background="white")
        title_label.pack()

        version_label = ttk.Label(header_frame, text="版本: 1.4", font=("Arial", 11), background="white")
        version_label.pack(pady=5)

        # 分隔线
        separator = ttk.Separator(about_window, orient="horizontal")
        separator.pack(fill="x", padx=20, pady=10)

        # 信息区域
        info_frame = ttk.Frame(about_window, style="TFrame")
        info_frame.pack(fill="both", expand=True, padx=30, pady=10)

        # 关于文本
        about_text = """BOM对比工具是一个用于比较两个BOM文件差异的专业工具。

功能特点:
• 智能识别和匹配物料
• 详细的差异分析报告
• 位号变更分类显示
• 物料数量变更跟踪
• 优化的报告格式
• 多线程处理，响应流畅

作者: 小航
发布日期: 2025年4月

技术支持联系方式:
微信: XiaoHang_Sky
"""

        text_widget = tk.Text(info_frame, wrap="word", highlightthickness=0,
                             relief="flat", bg="white", height=16, width=40)
        text_widget.pack(fill="both", expand=True)
        text_widget.insert("1.0", about_text)
        text_widget.configure(state="disabled")

    def show_help(self):
        """显示帮助信息"""
        help_window = tk.Toplevel(self.root)
        help_window.title("使用帮助")

        # 根据屏幕大小调整对话框尺寸
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()

        # 对于小屏幕设备，使用较小的对话框尺寸
        if screen_width <= 1366 or screen_height <= 768:
            dialog_width = min(500, int(screen_width * 0.7))
            dialog_height = min(450, int(screen_height * 0.7))
            min_width = 350
            min_height = 250
        else:
            dialog_width = 550
            dialog_height = 500
            min_width = 400
            min_height = 300

        help_window.minsize(min_width, min_height)
        help_window.configure(bg="white")

        # 设置模态
        help_window.transient(self.root.winfo_toplevel())
        help_window.grab_set()

        # 窗口居中显示
        self.center_window(help_window, dialog_width, dialog_height)

        # 标题
        header_frame = ttk.Frame(help_window, style="TFrame")
        header_frame.pack(fill="x", padx=30, pady=20)

        title_label = ttk.Label(header_frame, text="使用指南", font=("Arial", 16, "bold"), foreground="#333333", background="white")
        title_label.pack(anchor="w")

        # 内容区域
        content_frame = ttk.Frame(help_window, style="TFrame")
        content_frame.pack(fill="both", expand=True, padx=30, pady=10)

        help_text = tk.Text(content_frame, wrap="word", highlightthickness=0,
                           relief="flat", bg="white", padx=0, pady=0)
        help_text.pack(fill="both", expand=True)

        # 帮助内容
        text = """BOM对比工具使用指南

基本步骤:
1. 选择基准BOM(A)和对比BOM(B)文件
   - 使用"浏览"按钮选择Excel格式的BOM文件
   - 支持的格式: .xlsx, .xls, .xlsm, .csv, .tsv

2. 点击"开始对比"按钮
   - 系统将自动分析两个文件的差异
   - 进度条显示处理进度

3. 查看对比结果
   - 结果将显示在主窗口中
   - 报告包含以下主要部分:
     • 基本信息 - 文件统计数据和处理时间
     • 物料变更汇总 - 新增、移除和数量变更的物料
     • 位号变动详情 - 新增、移除和变更的位号
     • 位号变更 - 按不同类型分类显示([常规替换]、[新物料替换]、[物料整合])
     • 填报数量、描述及厂商料号变更，含无位号物料
     • 独立统计每个料号对应的位号数量和增减明细
     • 不贴装行在预览中保留，单独报告状态变化，不参与装配计数和替代推断

4. 保存结果(可选)
   - 点击"保存结果"将分析报告保存为文本或 Excel 文件

报告格式说明:
• 使用"→"箭头标识变更前后的状态
• 同一位号对应多个料号时比较整组料号，调整行序不算变更
• 各分类之间添加空行提高可读性
• 同料号的填报数量按表内数值汇总，位号数量按去重后的位号统计

设置选项:
• 在报告中显示物料料号(MPN) - 控制是否在报告中显示制造商料号
• 隐藏厂商料号后仍提示变更，报告不显示其具体值

注意事项:
• 程序支持自动识别BOM文件的表头，但需保证基本字段齐全
• 对于大型BOM文件，处理可能需要一些时间

技术支持联系方式:
微信: XiaoHang_Sky
"""
        help_text.insert("1.0", text)

        # 配置标题样式
        help_text.tag_configure("title", font=("Arial", 12, "bold"), foreground="#0071e3")
        help_text.tag_configure("subtitle", font=("Arial", 11, "bold"), foreground="#333333")
        help_text.tag_configure("step", font=("Arial", 10, "bold"))

        # 应用样式
        help_text.tag_add("title", "1.0", "1.end")

        for line_num, line in enumerate(text.split('\n')):
            line_idx = line_num + 1  # 1-indexed
            if line.endswith(':'):
                help_text.tag_add("subtitle", f"{line_idx}.0", f"{line_idx}.end")
            elif re.match(r"^\d+\.\s+", line):
                help_text.tag_add("step", f"{line_idx}.0", f"{line_idx}.end")

        help_text.configure(state="disabled")  # 设为只读

    def center_window(self, window, width, height):
        """将窗口居中显示在主窗口上"""
        # 获取主窗口的位置和尺寸
        master_x = self.root.winfo_x()
        master_y = self.root.winfo_y()
        master_width = self.root.winfo_width()
        master_height = self.root.winfo_height()

        # 计算弹出窗口应该在的位置
        x = master_x + (master_width - width) // 2
        y = master_y + (master_height - height) // 2

        # 确保窗口位置不为负值
        x = max(0, x)
        y = max(0, y)

        # 设置窗口位置和大小
        window.geometry(f"{width}x{height}+{x}+{y}")

    def show_tooltip(self, event, text):
        """显示工具提示"""
        x, y, _, _ = event.widget.bbox("insert")
        x += event.widget.winfo_rootx() + 25
        y += event.widget.winfo_rooty() + 25

        # 创建带圆角的工具提示
        self.tooltip = tk.Toplevel(event.widget)
        self.tooltip.wm_overrideredirect(True)
        self.tooltip.wm_geometry(f"+{x}+{y}")

        label = ttk.Label(self.tooltip, text=text, background="#f7f7f7", foreground="#333333",
                        relief="solid", borderwidth=1, padx=10, pady=5,
                        font=("Arial", 9))
        label.pack()

    def hide_tooltip(self, event):
        """隐藏工具提示"""
        if hasattr(self, 'tooltip'):
            self.tooltip.destroy()

    def show_settings(self):
        """显示设置对话框"""
        settings_window = tk.Toplevel(self.root)
        settings_window.title("BOM对比工具 - 设置")

        # 根据屏幕大小调整设置窗口尺寸
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()

        # 对于小屏幕设备，使用较小的窗口尺寸
        if screen_width <= 1366 or screen_height <= 768:
            dialog_width = min(500, int(screen_width * 0.7))
            dialog_height = min(450, int(screen_height * 0.7))
        else:
            dialog_width = 550
            dialog_height = 500

        settings_window.resizable(True, True)
        settings_window.transient(self.root.winfo_toplevel())  # 设置为主窗口的子窗口
        settings_window.grab_set()  # 模态窗口

        # 居中显示
        self.center_window(settings_window, dialog_width, dialog_height)

        # 标题
        title_frame = ttk.Frame(settings_window)
        title_frame.pack(fill="x", padx=20, pady=10)

        ttk.Label(title_frame, text="BOM对比工具设置", font=self.title_font).pack(side="left")

        # 创建选项卡控件
        tab_control = ttk.Notebook(settings_window)
        tab_control.pack(fill="both", expand=True, padx=20, pady=10)

        # 表头映射选项卡
        headers_tab = ttk.Frame(tab_control)
        tab_control.add(headers_tab, text="表头映射")

        # 报告设置选项卡
        report_tab = ttk.Frame(tab_control)
        tab_control.add(report_tab, text="报告设置")

        # 表头映射内容
        mapping_frame = ttk.Frame(headers_tab)
        mapping_frame.pack(fill="both", expand=True, padx=10, pady=10)

        # 字段列表容器
        fields_frame = ttk.Frame(mapping_frame)
        fields_frame.pack(fill="both", expand=True)

        # 存储每个字段的Entry控件
        self.field_entries = {}

        # 添加每个标准字段和对应的映射输入框
        row = 0
        for field, aliases in self.comparer.field_mappings.items():
            field_frame = ttk.Frame(fields_frame)
            field_frame.grid(row=row, column=0, sticky="ew", pady=5)

            # 字段标签
            ttk.Label(field_frame, text=f"{field}:", width=10).grid(row=0, column=0, sticky="w")

            # 字段别名输入框
            entry = ttk.Entry(field_frame, width=50)
            entry.grid(row=0, column=1, sticky="ew", padx=5)
            # 将别名列表转换为逗号分隔的字符串并设置为初始值
            entry.insert(0, ', '.join(aliases))

            # 将Entry引用存储在字典中
            self.field_entries[field] = entry

            # 添加说明标签
            if field == 'P/N':
                ttk.Label(field_frame, text="料号", foreground="#777").grid(row=0, column=2, sticky="w")
            elif field == 'Reference':
                ttk.Label(field_frame, text="位号", foreground="#777").grid(row=0, column=2, sticky="w")
            elif field == 'Quantity':
                ttk.Label(field_frame, text="数量", foreground="#777").grid(row=0, column=2, sticky="w")
            elif field == 'Description':
                ttk.Label(field_frame, text="描述", foreground="#777").grid(row=0, column=2, sticky="w")
            elif field == 'MPN':
                ttk.Label(field_frame, text="厂家料号", foreground="#777").grid(row=0, column=2, sticky="w")

            row += 1

        # 添加说明
        help_text = "说明：每个字段可以有多个别名，以逗号分隔。系统将自动匹配表头中的这些关键字。"
        ttk.Label(fields_frame, text=help_text, wraplength=500, foreground="#555", justify="left").grid(row=row, column=0, columnspan=3, sticky="w", pady=10)

        # 报告设置内容
        report_frame = ttk.Frame(report_tab)
        report_frame.pack(fill="both", expand=True, padx=10, pady=10)

        # 显示MPN选项
        self.show_mpn_var = tk.BooleanVar(value=self.comparer.show_mpn_in_report)
        mpn_check = ttk.Checkbutton(report_frame, text="在报告中显示物料料号(MPN)信息", variable=self.show_mpn_var)
        mpn_check.pack(anchor=tk.W, pady=5)

        # 添加MPN显示说明
        mpn_help_text = "说明：取消勾选此项将在报告中隐藏物料料号(MPN)信息，使报告更简洁。"
        ttk.Label(report_frame, text=mpn_help_text, wraplength=500, foreground="#555", justify="left").pack(anchor=tk.W, pady=5)

        # 底部按钮区域
        button_frame = ttk.Frame(settings_window)
        button_frame.pack(fill="x", padx=20, pady=15)

        # 保存按钮
        save_button = tk.Button(button_frame, text="保存设置", command=lambda: self.save_settings(settings_window),
                             bg="#0071e3", fg="white", font=self.default_font,
                             relief="flat", padx=10, pady=4,
                             activebackground="#0077ed", activeforeground="white")
        save_button.pack(side="right", padx=5)

        # 取消按钮
        cancel_button = tk.Button(button_frame, text="取消", command=settings_window.destroy,
                               bg="#e6e6e6", fg="#1d1d1f", font=self.default_font,
                               relief="flat", padx=10, pady=4,
                               activebackground="#d9d9d9", activeforeground="#1d1d1f")
        cancel_button.pack(side="right", padx=5)

        # 恢复默认按钮
        default_button = tk.Button(button_frame, text="恢复默认", command=self.reset_default_mappings,
                                bg="#e6e6e6", fg="#1d1d1f", font=self.default_font,
                                relief="flat", padx=10, pady=4,
                                activebackground="#d9d9d9", activeforeground="#1d1d1f")
        default_button.pack(side="left", padx=5)

    def save_settings(self, window):
        """保存设置并关闭窗口"""
        # 从输入框中获取新的字段映射
        new_field_mappings = {}
        for field, entry in self.field_entries.items():
            # 获取输入框中的文本，将其拆分为别名列表
            aliases_text = entry.get().strip()
            if aliases_text:
                # 根据逗号拆分，并移除每个别名的前后空格
                aliases = [alias.strip() for alias in aliases_text.split(',')]
                # 过滤掉空字符串
                aliases = [alias for alias in aliases if alias]
                new_field_mappings[field] = aliases
            else:
                # 如果输入为空，使用默认值
                default_mappings = {
                    'Item': ['Item', 'item', '序号', 'Number'],
                    'P/N': ['P/N', '料号', '物料编码', '物料编号', 'Part Number', '型号'],
                    'Reference': ['Reference', 'Ref', 'ref', '位号'],
                    'Quantity': ['Quantity', 'QTY', '数量', '用量'],
                    'Description': ['Description', '描述', '物料描述'],
                    'MPN': ['Manufacturer P/N', 'MPN', '制造商料号', '厂家料号', '生产商料号']
                }
                new_field_mappings[field] = default_mappings.get(field, [])

        # 更新比较器的字段映射
        self.comparer.set_field_mappings(new_field_mappings)

        # 保存MPN显示设置
        self.comparer.show_mpn_in_report = self.show_mpn_var.get()
        self._clear_report()
        self.status_var.set("设置已更新，请重新对比")

        # 保存到配置文件
        self.save_config_to_file()

        # 直接关闭窗口，不显示确认对话框
        window.destroy()

    def reset_default_mappings(self):
        """重置为默认的字段映射"""
        default_mappings = {
            'Item': ['Item', 'item', '序号', 'Number'],
            'P/N': ['P/N', '料号', '物料编码', '物料编号', 'Part Number', '型号'],
            'Reference': ['Reference', 'Ref', 'ref', '位号'],
            'Quantity': ['Quantity', 'QTY', '数量', '用量'],
            'Description': ['Description', '描述', '物料描述'],
            'MPN': ['Manufacturer P/N', 'MPN', '制造商料号', '厂家料号', '生产商料号']
        }

        # 重置输入框的内容
        for field, entry in self.field_entries.items():
            entry.delete(0, tk.END)
            entry.insert(0, ', '.join(default_mappings.get(field, [])))

        # 显示消息
        messagebox.showinfo("默认设置已恢复", "表头关键字已重置为默认值，请点击保存以应用更改")

    def save_config_to_file(self):
        """保存配置到文件"""
        try:
            # 更新配置数据
            config_data = {
                "field_mappings": self.comparer.field_mappings,
                "show_mpn_in_report": self.comparer.show_mpn_in_report,
                "last_dir": self.last_dir
            }

            save_section("comparer", config_data)
            print("BOM比对配置已保存到统一配置文件")
            return True
        except Exception as e:
            print(f"保存配置文件失败: {e}")
            return False

    def load_config_from_file(self):
        """从文件加载配置"""
        try:
            defaults = {
                "field_mappings": self.comparer.field_mappings,
                "show_mpn_in_report": self.comparer.show_mpn_in_report,
                "last_dir": self.last_dir,
            }
            config_data = load_section(
                "comparer",
                defaults,
                legacy_filenames=("config.json",),
                legacy_validator=lambda data: "field_mappings" in data or "show_mpn_in_report" in data,
            )
            print("BOM比对配置已从统一配置文件加载")

            # 设置字段映射
            if "field_mappings" in config_data:
                # 定义有效的字段列表
                valid_fields = ['Item', 'P/N', 'Reference', 'Quantity', 'Description', 'MPN']
                new_field_mappings = {}

                # 处理配置文件中的字段映射
                for field, aliases in config_data["field_mappings"].items():
                    # 如果是有效字段，则保留
                    if field in valid_fields:
                        new_field_mappings[field] = aliases

                # 确保所有必要字段都存在
                for field in valid_fields:
                    if field not in new_field_mappings:
                        new_field_mappings[field] = self.comparer.field_mappings.get(field, [])

                # 更新比较器的字段映射
                self.comparer.set_field_mappings(new_field_mappings)

            # 设置MPN显示选项
            if "show_mpn_in_report" in config_data:
                self.comparer.show_mpn_in_report = config_data["show_mpn_in_report"]

            # 设置最后打开的目录
            if "last_dir" in config_data:
                self.last_dir = config_data["last_dir"]

        except Exception as e:
            print(f"加载配置时出错: {str(e)}")
            # 这里不弹出错误消息，因为这不是关键功能

    def on_close(self):
        # 在关闭窗口前保存配置
        self.save_config_to_file()
        self.root.destroy()

    def clean_config_files(self):
        """清理配置文件中的无效字段"""
        return
        try:
            # 获取程序所在目录的绝对路径
            script_dir = os.path.dirname(os.path.abspath(__file__))

            # 配置文件路径
            config_file = os.path.join(script_dir, "config.json")

            # 检查并清理程序目录下的配置文件
            if os.path.exists(config_file):
                self._clean_config_file(config_file)

            # 尝试清理可能存在的用户主目录中的旧配置文件（一次性迁移）
            user_config_file = os.path.join(os.path.expanduser("~"), ".bom_comparer", "config.json")
            if os.path.exists(user_config_file):
                try:
                    # 读取用户目录的配置
                    with open(user_config_file, 'r', encoding='utf-8') as f:
                        user_config = json.load(f)

                    # 清理后保存到程序目录
                    self._clean_config_file(user_config_file)
                    os.remove(user_config_file)
                    print(f"已移除旧配置文件: {user_config_file}")
                except:
                    pass

        except Exception as e:
            print(f"清理配置文件时出错: {str(e)}")

    def _clean_config_file(self, file_path):
        """清理指定的配置文件"""
        try:
            # 读取配置文件
            with open(file_path, 'r', encoding='utf-8') as f:
                config_data = json.load(f)

            # 如果包含字段映射
            if "field_mappings" in config_data:
                # 定义有效的字段列表
                valid_fields = ['Item', 'P/N', 'Reference', 'Quantity', 'Description', 'MPN']
                new_field_mappings = {}

                # 处理配置文件中的字段映射
                for field, aliases in config_data["field_mappings"].items():
                    # 如果是有效字段，则保留
                    if field in valid_fields:
                        new_field_mappings[field] = aliases

                # 更新配置数据
                config_data["field_mappings"] = new_field_mappings

                # 保存更新后的配置
                with open(file_path, 'w', encoding='utf-8') as f:
                    json.dump(config_data, f, ensure_ascii=False, indent=4)

                print(f"已清理配置文件: {file_path}")
        except Exception as e:
            print(f"清理配置文件 {file_path} 时出错: {str(e)}")

    def create_bom_table(self, parent_frame, is_bom_a=True):
        """创建BOM数据显示表格"""
        # 创建表格框架
        table_frame = ttk.Frame(parent_frame)
        table_frame.pack(fill="both", expand=True, padx=3, pady=3)  # 从5减小到3

        # 创建表头 - 初始不指定列，将在加载数据时动态设置
        columns = []

        # 创建Treeview组件
        tree_height = 6 if getattr(self.root, 'embedded', False) else 8
        tree = ttk.Treeview(table_frame, columns=columns, show="headings", selectmode="browse", height=tree_height)  # 设置为browse模式，确保单击选择功能正常

        # 确保树视图的样式设置正确，支持选择高亮
        style = ttk.Style()
        style.configure("Treeview",
                        background="#ffffff",  # 正常背景色
                        fieldbackground="#ffffff",  # 字段背景色
                        foreground="#000000")  # 前景色（文字颜色）

        # 配置选中项的样式
        style.map("Treeview",
                  background=[("selected", "#0078d7")],  # 选中项的背景色
                  foreground=[("selected", "#ffffff")])  # 选中项的文字颜色

        # 创建滚动条
        scrollbar_y = ttk.Scrollbar(table_frame, orient="vertical", command=tree.yview)
        scrollbar_x = ttk.Scrollbar(table_frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=scrollbar_y.set, xscrollcommand=scrollbar_x.set)

        # 放置表格和滚动条
        scrollbar_y.pack(side="right", fill="y")
        scrollbar_x.pack(side="bottom", fill="x")
        tree.pack(side="left", fill="both", expand=True)

        # 保存引用
        if is_bom_a:
            self.bom_a_tree = tree
            self.bom_a_xscroll = scrollbar_x
            self.bom_a_yscroll = scrollbar_y
        else:
            self.bom_b_tree = tree
            self.bom_b_xscroll = scrollbar_x
            self.bom_b_yscroll = scrollbar_y

        return tree

    def on_result_double_click(self, event):
        index = self.result_text.index(f"@{event.x},{event.y}")
        change = self.comparer.report_links.get(int(index.split(".")[0]))
        if change:
            self._locate(change)
            return "break"

    def _sync_sources(self):
        # Only user-initiated scrolling is mirrored. Linked rows can be on different pages.
        def scroll(tree, other, axis, *args):
            getattr(tree, axis)(*args)
            if self.sync_scroll.get():
                getattr(other, axis)(*args)

        def wheel(event, tree, other):
            scroll(tree, other, "yview", "scroll", -2 if event.delta > 0 else 2, "units")
            return "break"

        for side, second in (("a", "b"), ("b", "a")):
            tree, other = self.sources[side].tree, self.sources[second].tree
            for axis in ("x", "y"):
                bar = getattr(self, f"bom_{side}_{axis}scroll")
                bar.configure(command=lambda *args, t=tree, o=other, a=axis: scroll(t, o, a+"view", *args))
            tree.bind("<MouseWheel>", lambda e, t=tree, o=other: wheel(e, t, o))


class FieldMappingDialog:
    """字段映射选择对话框，用于手动选择BOM文件中的字段映射"""

    def __init__(self, parent, title, message, candidates, field_type=None, default_selection=None):
        # default_selection参数用于设置默认选中的项目，当前未使用但保留以便未来扩展
        """
        初始化字段映射对话框

        Args:
            parent: 父窗口
            title: 对话框标题
            message: 提示信息
            candidates: 候选字段列表
            field_type: 字段类型，用于显示不同的提示信息
            default_selection: 默认选中的项
        """
        self.result = None
        self.candidates = candidates
        self.field_type = field_type

        # 创建顶层窗口
        self.dialog = tk.Toplevel(parent)
        self.dialog.title(title)
        self.dialog.transient(parent.winfo_toplevel())
        self.dialog.grab_set()  # 模态对话框
        self.dialog.focus_set()  # 获取焦点

        # 窗口大小和位置
        window_width = 450
        window_height = 450
        screen_width = parent.winfo_screenwidth()
        screen_height = parent.winfo_screenheight()
        x = int((screen_width - window_width) / 2)
        y = int((screen_height - window_height) / 2)
        self.dialog.geometry(f"{window_width}x{window_height}+{x}+{y}")
        self.dialog.resizable(False, False)

        # 设置图标
        try:
            self.dialog.iconbitmap("icon.ico")
        except:
            pass

        # 提示信息标签
        message_frame = ttk.Frame(self.dialog, padding=10)
        message_frame.pack(fill="x")

        message_label = ttk.Label(message_frame, text=message, wraplength=430, justify="left")
        message_label.pack(fill="x")

        # 根据字段类型显示不同的提示信息
        hint_text = ""
        if field_type == "Reference":
            hint_text = "(位号列通常包含如 R1, C2, U3 等器件编号)"
        elif field_type == "P/N":
            hint_text = "(物料编号列通常包含物料的唯一标识符号)"
        elif field_type == "Description":
            hint_text = "(描述列通常包含物料的详细文字说明)"
        elif field_type == "MPN":
            hint_text = "(制造商料号列通常包含厂家的物料编号)"
        elif field_type == "Item":
            hint_text = "(序号列通常包含数字序列，如1, 2, 3...)"

        hint_label = ttk.Label(message_frame, text=hint_text,
                              foreground="gray", wraplength=430, justify="left")
        hint_label.pack(fill="x")

        # 搜索框
        search_frame = ttk.Frame(self.dialog, padding=(10, 5))
        search_frame.pack(fill="x")

        search_label = ttk.Label(search_frame, text="搜索:")
        search_label.pack(side="left")

        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", self.filter_candidates)
        search_entry = ttk.Entry(search_frame, textvariable=self.search_var, width=30)
        search_entry.pack(side="left", padx=(5, 0), fill="x", expand=True)

        # 清除按钮
        clear_button = ttk.Button(search_frame, text="X", width=3, command=self.clear_search)
        clear_button.pack(side="left", padx=(5, 0))

        # 创建列表框
        list_frame = ttk.Frame(self.dialog, padding=10)
        list_frame.pack(fill="both", expand=True)

        self.listbox = tk.Listbox(list_frame, selectmode="single", font=("Consolas", 10))
        self.listbox.pack(side="left", fill="both", expand=True)

        # 添加滚动条
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.listbox.yview)
        scrollbar.pack(side="right", fill="y")
        self.listbox.configure(yscrollcommand=scrollbar.set)

        # 填充候选项并标记可能匹配的项
        self.populate_listbox()

        # 记住设置复选框
        option_frame = ttk.Frame(self.dialog, padding=(10, 5))
        option_frame.pack(fill="x")

        self.remember_var = tk.BooleanVar(value=True)
        remember_checkbox = ttk.Checkbutton(option_frame, text="记住我的选择",
                                           variable=self.remember_var)
        remember_checkbox.pack(anchor="w")

        # 按钮框架
        button_frame = ttk.Frame(self.dialog, padding=10)
        button_frame.pack(fill="x")

        cancel_button = ttk.Button(button_frame, text="取消", command=self.on_cancel)
        cancel_button.pack(side="right", padx=(5, 0))

        ok_button = ttk.Button(button_frame, text="确定", command=self.on_ok)
        ok_button.pack(side="right")

        # 绑定事件
        self.listbox.bind("<Double-1>", lambda _: self.on_ok())
        self.dialog.bind("<Return>", lambda _: self.on_ok())
        self.dialog.bind("<Escape>", lambda _: self.on_cancel())
        search_entry.focus_set()  # 将焦点设置到搜索框

        # 使对话框居中
        self.dialog.update_idletasks()
        self.dialog.deiconify()

        # 等待窗口关闭
        parent.wait_window(self.dialog)

    def populate_listbox(self):
        """填充列表框并高亮可能匹配的项"""
        self.listbox.delete(0, tk.END)  # 清空列表框

        # 获取过滤后的候选项
        filtered_candidates = self.get_filtered_candidates()

        # 确定可能匹配的关键词
        keywords = []
        if self.field_type == "Reference":
            keywords = ["ref", "位号", "reference"]
        elif self.field_type == "P/N":
            keywords = ["p/n", "料号", "物料", "编码", "编号", "part"]
        elif self.field_type == "Description":
            keywords = ["desc", "描述", "specification"]
        elif self.field_type == "MPN":
            keywords = ["mpn", "制造商", "厂家", "manufacturer"]
        elif self.field_type == "Item":
            keywords = ["item", "序号", "number", "序列"]

        # 填充列表框
        for idx, candidate in enumerate(filtered_candidates):
            self.listbox.insert(tk.END, candidate)

            # 检查是否可能匹配
            is_match = False
            candidate_lower = candidate.lower()
            for keyword in keywords:
                if keyword in candidate_lower:
                    is_match = True
                    break

            # 设置背景色以高亮可能匹配的项
            if is_match:
                self.listbox.itemconfig(idx, background="#e6f3ff")

    def get_filtered_candidates(self):
        """根据搜索文本过滤候选项"""
        search_text = self.search_var.get().lower().strip()
        if not search_text:
            return self.candidates

        return [c for c in self.candidates if search_text in c.lower()]

    def filter_candidates(self, *_):
        """当搜索文本变化时过滤候选项"""
        self.populate_listbox()

    def clear_search(self):
        """清除搜索文本"""
        self.search_var.set("")
        self.populate_listbox()

    def on_ok(self):
        """确定按钮回调函数"""
        selection = self.listbox.curselection()
        if selection:
            self.result = {
                'field': self.listbox.get(selection[0]),
                'remember': self.remember_var.get()
            }
            self.dialog.destroy()
        else:
            messagebox.showwarning("提示", "请选择一个字段")

    def on_cancel(self):
        """取消按钮回调函数"""
        self.dialog.destroy()

# 更新检测相关函数
def check_for_updates(current_version):
    """
    检查GitHub上是否有新版本

    Args:
        current_version: 当前版本号

    Returns:
        tuple: (是否有更新, 最新版本, 下载链接, 更新日志, 是否为exe更新)
    """
    try:
        print(f"检查更新，当前版本: {current_version}")

        # 设置请求头，避免API限制
        headers = {
            "User-Agent": "BOM-Comparer-Update-Checker"
        }

        # 添加超时设置，避免长时间等待
        response = requests.get(GITHUB_API_URL, headers=headers, timeout=DOWNLOAD_TIMEOUT)

        if response.status_code == 200:
            data = response.json()
            latest_version = data["tag_name"].lstrip("v")
            print(f"发现版本: {latest_version}")

            # 使用packaging.version进行版本比较
            if pkg_version.parse(latest_version) > pkg_version.parse(current_version):
                print(f"发现新版本: {latest_version}")

                # 查找exe资源文件
                download_url = ""
                is_exe_update = False

                for asset in data.get("assets", []):
                    if asset["name"].endswith(".exe"):
                        download_url = asset["browser_download_url"]
                        is_exe_update = True
                        print(f"找到exe更新: {asset['name']}")
                        break

                # 如果没有资源文件，使用源代码下载链接
                if not download_url:
                    download_url = data["zipball_url"]
                    print("使用源代码链接作为备用")

                # 获取更新日志
                changelog = data["body"] if "body" in data else "无可用的更新日志"

                return True, latest_version, download_url, changelog, is_exe_update

        # 如果没有新版本或请求失败
        return False, current_version, "", "", False
    except Exception as e:
        print(f"检查更新失败: {str(e)}")
        return False, current_version, "", "", False

def download_with_resume(url, dest_file, progress_callback=None, status_callback=None):
    """
    支持断点续传的下载函数

    Args:
        url: 下载链接
        dest_file: 目标文件路径
        progress_callback: 进度回调函数，接收三个参数(已下载大小, 总大小, 进度百分比)
        status_callback: 状态回调函数，接收一个参数(状态消息)

    Returns:
        bool: 下载是否成功
    """
    try:
        # 设置请求头
        headers = {
            "User-Agent": "BOM-Comparer-Updater"
        }

        # 获取文件大小
        response = requests.head(url, headers=headers, timeout=DOWNLOAD_TIMEOUT)
        file_size = int(response.headers.get('content-length', 0))

        # 已下载的大小
        downloaded = 0

        # 检查是否存在部分下载的文件
        if os.path.exists(dest_file):
            downloaded = os.path.getsize(dest_file)

            # 如果文件已经下载完成，直接返回成功
            if downloaded == file_size:
                if status_callback:
                    status_callback("文件已存在，跳过下载")
                return True

            # 如果文件大小不匹配，设置断点续传的请求头
            if downloaded < file_size:
                headers['Range'] = f'bytes={downloaded}-'
                if status_callback:
                    status_callback(f"继续下载，已完成: {downloaded/file_size*100:.1f}%")
            else:
                # 文件大小超过预期，可能是损坏的，重新下载
                downloaded = 0
                if status_callback:
                    status_callback("文件可能损坏，重新下载")

        # 打开文件，如果是断点续传则追加，否则覆盖
        mode = 'ab' if downloaded > 0 else 'wb'

        # 重试计数器
        retries = 0

        while retries < DOWNLOAD_MAX_RETRIES:
            try:
                # 发起请求
                response = requests.get(url, headers=headers, stream=True, timeout=DOWNLOAD_TIMEOUT)

                # 检查响应状态
                if response.status_code not in [200, 206]:
                    raise Exception(f"下载失败，HTTP状态码: {response.status_code}")

                # 获取文件总大小
                if 'content-length' in response.headers:
                    file_size = int(response.headers['content-length']) + downloaded

                # 打开文件并写入
                with open(dest_file, mode) as f:
                    for chunk in response.iter_content(chunk_size=DOWNLOAD_CHUNK_SIZE):
                        if chunk:
                            f.write(chunk)
                            downloaded += len(chunk)

                            # 更新进度
                            if progress_callback and file_size > 0:
                                progress = downloaded / file_size
                                progress_callback(downloaded, file_size, progress)

                # 下载完成
                if status_callback:
                    status_callback("下载完成")
                return True

            except (requests.exceptions.RequestException, IOError) as e:
                retries += 1
                if status_callback:
                    status_callback(f"下载出错，正在重试 ({retries}/{DOWNLOAD_MAX_RETRIES}): {str(e)}")

                # 如果不是最后一次重试，等待一段时间再重试
                if retries < DOWNLOAD_MAX_RETRIES:
                    time.sleep(2 * retries)  # 指数退避

        # 超过最大重试次数
        if status_callback:
            status_callback("下载失败，超过最大重试次数")
        return False

    except Exception as e:
        if status_callback:
            status_callback(f"下载过程中发生错误: {str(e)}")
        print(f"下载错误: {str(e)}")
        return False

def show_update_notification(parent, current_version, latest_version, changelog, download_url, is_exe_update):
    """
    显示更新通知对话框

    Args:
        parent: 父窗口
        current_version: 当前版本
        latest_version: 最新版本
        changelog: 更新日志
        download_url: 下载链接
        is_exe_update: 是否为exe更新

    Returns:
        bool: 用户是否选择更新
    """
    # 获取屏幕尺寸
    screen_width = parent.winfo_screenwidth()
    screen_height = parent.winfo_screenheight()

    # 根据屏幕大小调整对话框尺寸
    if screen_width <= 1366 or screen_height <= 768:  # 小屏幕设备
        width = min(450, int(screen_width * 0.6))
        height = min(350, int(screen_height * 0.6))
    else:  # 大屏幕设备
        width = 500
        height = 400

    # 计算居中位置
    x = (screen_width - width) // 2
    y = (screen_height - height) // 2

    # 创建对话框
    dialog = tk.Toplevel(parent)
    dialog.title("发现新版本")
    dialog.transient(parent)  # 设置为父窗口的临时窗口

    # 先设置位置和大小，再显示窗口
    dialog.geometry(f"{width}x{height}+{x}+{y}")
    dialog.resizable(False, False)
    dialog.withdraw()  # 先隐藏窗口

    # 设置为模态对话框
    dialog.grab_set()  # 模态对话框

    # 创建内容框架
    frame = ttk.Frame(dialog, padding=10)
    frame.pack(fill="both", expand=True)

    # 标题
    title_label = ttk.Label(frame, text=f"发现新版本: {latest_version}", font=("微软雅黑", 12, "bold"))
    title_label.pack(pady=(0, 10))

    # 版本信息
    version_frame = ttk.Frame(frame)
    version_frame.pack(fill="x", pady=5)

    ttk.Label(version_frame, text="当前版本:", width=10).pack(side="left")
    ttk.Label(version_frame, text=current_version).pack(side="left", padx=5)

    ttk.Label(version_frame, text="最新版本:", width=10).pack(side="left", padx=(10, 0))
    ttk.Label(version_frame, text=latest_version, foreground="#0066cc").pack(side="left", padx=5)

    # 更新日志
    ttk.Label(frame, text="更新内容:", anchor="w").pack(fill="x", pady=(10, 5))

    # 创建滚动文本框显示更新日志
    changelog_frame = ttk.Frame(frame)
    changelog_frame.pack(fill="both", expand=True, pady=5)

    changelog_text = scrolledtext.ScrolledText(changelog_frame, wrap="word", height=10)
    changelog_text.pack(fill="both", expand=True)
    changelog_text.insert("1.0", changelog)
    changelog_text.config(state="disabled")  # 设置为只读

    # 更新类型信息
    update_type = "可执行文件(.exe)" if is_exe_update else "源代码包(.zip)"
    ttk.Label(frame, text=f"更新类型: {update_type}", foreground="#666666").pack(anchor="w", pady=5)

    # 按钮区域
    button_frame = ttk.Frame(frame)
    button_frame.pack(fill="x", pady=(10, 0))

    # 用户选择结果
    result = [False]  # 使用列表存储结果，以便在回调中修改

    # 更新按钮
    update_button = ttk.Button(button_frame, text="立即更新",
                             command=lambda: [result.append(True), dialog.destroy()])
    update_button.pack(side="right", padx=5)

    # 取消按钮
    cancel_button = ttk.Button(button_frame, text="稍后提醒",
                             command=dialog.destroy)
    cancel_button.pack(side="right", padx=5)

    # 所有内容创建完成后再显示对话框
    dialog.update_idletasks()  # 确保所有内容已经布局完成
    dialog.deiconify()  # 显示对话框

    # 等待对话框关闭
    parent.wait_window(dialog)

    # 返回用户选择
    return len(result) > 1 and result[1]

def _get_updated_filename(original_filename, new_version):
    """
    智能处理文件名中的版本号

    Args:
        original_filename: 原始文件名
        new_version: 新版本号

    Returns:
        str: 更新后的文件名
    """
    # 常见的版本号模式：
    # 1. BOM_Comparer_v1.2.exe
    # 2. BOM_Comparer-v1.2.exe
    # 3. BOM_Comparer_1.2.exe
    # 4. BOM_Comparer-1.2.exe
    # 5. BOM_Comparer v1.2.exe
    # 6. BOM_Comparer 1.2.exe

    # 定义版本号模式
    version_patterns = [
        r'(_v)([0-9]+\.[0-9]+(?:\.[0-9]+)?)',  # BOM_Comparer_v1.2.exe
        r'(-v)([0-9]+\.[0-9]+(?:\.[0-9]+)?)',  # BOM_Comparer-v1.2.exe
        r'(_)([0-9]+\.[0-9]+(?:\.[0-9]+)?)',    # BOM_Comparer_1.2.exe
        r'(-)([0-9]+\.[0-9]+(?:\.[0-9]+)?)',    # BOM_Comparer-1.2.exe
        r'( v)([0-9]+\.[0-9]+(?:\.[0-9]+)?)',   # BOM_Comparer v1.2.exe
        r'( )([0-9]+\.[0-9]+(?:\.[0-9]+)?)'     # BOM_Comparer 1.2.exe
    ]

    # 尝试匹配每一种模式
    for pattern in version_patterns:
        match = re.search(pattern, original_filename)
        if match:
            # 找到版本号，替换为新版本
            prefix = match.group(1)  # 分隔符（_v, -v, _, -, 等）
            return re.sub(pattern, f"{prefix}{new_version}", original_filename)

    # 如果没有找到版本号模式，返回原始文件名
    return original_filename

def main():
    """主函数"""
    try:
        # 创建主窗口
        root = tk.Tk()

        # 设置应用图标
        try:
            root.iconbitmap("icon.ico")
        except:
            pass  # 图标不存在时忽略

        # 获取屏幕尺寸
        screen_width = root.winfo_screenwidth()
        screen_height = root.winfo_screenheight()

        # 计算居中位置 - 考虑任务栏高度
        taskbar_height = 40  # 估计任务栏高度
        available_height = screen_height - taskbar_height

        # 设置默认窗口尺寸
        default_width = 1200  # 默认宽度
        default_height = 900  # 默认高度

        # 如果窗口高度大于可用高度，调整窗口高度
        if default_height > available_height:
            default_height = available_height

        # 计算位置 - 在可用区域内居中
        x = (screen_width - default_width) // 2
        y = (available_height - default_height) // 2

        # 确保坐标不为负
        x = max(0, x)
        y = max(0, y)

        # 设置初始窗口尺寸和位置
        root.geometry(f"{default_width}x{default_height}+{x}+{y}")

        # 打印调试信息
        print(f"屏幕尺寸: {screen_width}x{screen_height}")
        print(f"任务栏高度: {taskbar_height}")
        print(f"可用高度: {available_height}")
        print(f"窗口尺寸: {default_width}x{default_height}")
        print(f"窗口位置: +{x}+{y}")

        # 创建应用
        app = BOMComparerGUI(root)

        root.mainloop()
    except Exception as e:
        import traceback
        error_msg = f"发生错误: {str(e)}\n\n{traceback.format_exc()}"
        print(error_msg)

        # 尝试写入错误日志
        try:
            with open("error_log.txt", "w", encoding="utf-8") as f:
                f.write(error_msg)
        except:
            pass

if __name__ == "__main__":
    main()
