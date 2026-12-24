if __name__ == "__main__":
    print("BOM 检查已整合到 BOM_Toolbox，请从 BOM_Toolbox.py 启动。")
    raise SystemExit(0)

import tkinter as tk
from tkinter import filedialog, ttk, messagebox, scrolledtext, simpledialog
import threading
import pandas as pd
import fitz  # PyMuPDF
import re
import os
import sys  # 用于系统相关功能
import time  # 用于性能测量和延迟控制
import traceback  # 用于详细错误信息
import queue  # 用于线程间通信
import gc  # 用于垃圾回收控制
import json  # 用于配置文件存储和加载
import logging  # 用于日志记录
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl import Workbook, load_workbook
from pathlib import Path
from collections import defaultdict
from dataclasses import replace
from decimal import Decimal, InvalidOperation
from datetime import datetime  # 用于生成时间戳
# 引入多进程相关库
import multiprocessing as mp
from multiprocessing import Process, Queue, freeze_support
# 引入自动更新相关库
try:
    import requests
except ImportError:
    from bom_toolbox_core.optional_dependency_compat import requests
import tempfile
import shutil
import zipfile
import subprocess
import platform  # 用于获取系统信息
try:
    from packaging import version as pkg_version  # 用于版本比较
except ImportError:
    from bom_toolbox_core.optional_dependency_compat import version as pkg_version
from bom_toolbox_core.bom_excel_compat import FILE_TYPES, read_table, split_refs, standardize
from bom_toolbox_core.shared_config import get_config_path, load_section, save_section

# 定义版本信息和更新相关常量
APP_VERSION = "1.8"
GITHUB_REPO = "XiaoHang9527/BOMChecker"
GITHUB_API_URL = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
UPDATE_CHECK_INTERVAL = 7  # 天

# 统计功能已移除

# 尝试导入chardet库，用于自动检测文件编码
try:
    import chardet
except ImportError:
    chardet = None
    print("提示: chardet库未安装，将使用默认编码读取文件")

# 定义下载重试次数和超时时间
DOWNLOAD_MAX_RETRIES = 3  # 最大重试次数
DOWNLOAD_TIMEOUT = 30     # 下载超时时间(秒)
DOWNLOAD_CHUNK_SIZE = 8192  # 下载块大小

try:
    from PIL import Image, ImageTk  # 用于加载图标
except ImportError:
    pass  # 如果PIL库不存在，忽略

# 尝试导入psutil库，但如果不可用则忽略
try:
    import psutil
except ImportError:
    psutil = None
    print("提示: psutil库未安装，部分性能优化功能将不可用")

# 如果是Windows系统，尝试启用内存优化
if sys.platform == 'win32':
    try:
        import ctypes
        from ctypes import wintypes

        # 正确定义Windows API常量
        PROCESS_SET_INFORMATION = 0x0200

        # Windows 10/11支持的内存优先级参数
        ProcessMemoryPriority = 0  # 正确的ProcessInformationClass值

        # 定义内存优先级结构
        class MEMORY_PRIORITY_INFORMATION(ctypes.Structure):
            _fields_ = [("MemoryPriority", wintypes.ULONG)]

        # 定义优先级级别常量
        MEMORY_PRIORITY_VERY_LOW = 1
        MEMORY_PRIORITY_LOW = 2
        MEMORY_PRIORITY_MEDIUM = 3  # 默认值
        MEMORY_PRIORITY_BELOW_NORMAL = 4
        MEMORY_PRIORITY_NORMAL = 5
        MEMORY_PRIORITY_ABOVE_NORMAL = 6  # 我们将使用这个
        MEMORY_PRIORITY_HIGH = 7
        MEMORY_PRIORITY_VERY_HIGH = 8

        # 获取当前进程句柄
        process_handle = ctypes.windll.kernel32.OpenProcess(PROCESS_SET_INFORMATION, False, os.getpid())

        # 设置为高内存优先级
        if process_handle:
            try:
                # 创建并设置内存优先级信息结构
                priority_info = MEMORY_PRIORITY_INFORMATION()
                priority_info.MemoryPriority = MEMORY_PRIORITY_ABOVE_NORMAL

                # 调用API设置内存优先级
                result = ctypes.windll.kernel32.SetProcessInformation(
                    process_handle,
                    ProcessMemoryPriority,  # 正确的ProcessInformationClass
                    ctypes.byref(priority_info),  # 正确的结构指针
                    ctypes.sizeof(priority_info)  # 正确的结构大小
                )

                if result:
                    print("已成功设置为高内存优先级")
                else:
                    error_code = ctypes.windll.kernel32.GetLastError()
                    # 错误87表示参数错误，可能是当前Windows版本不支持
                    if error_code == 87:
                        print("当前Windows版本可能不支持内存优先级设置")
                    else:
                        print(f"设置内存优先级失败，错误码: {error_code}")

                    # 尝试使用备选方案：工作集大小设置
                    try:
                        kernel32 = ctypes.windll.kernel32
                        c_size_t = ctypes.c_size_t

                        # 获取当前工作集大小
                        min_ws_size = c_size_t()
                        max_ws_size = c_size_t()

                        if kernel32.GetProcessWorkingSetSize(process_handle, ctypes.byref(min_ws_size), ctypes.byref(max_ws_size)):
                            # 增加工作集大小限制，请求更多内存
                            new_min = min_ws_size.value
                            new_max = max(max_ws_size.value * 2, 1024 * 1024 * 256)  # 256MB或当前的2倍

                            if kernel32.SetProcessWorkingSetSize(process_handle, new_min, new_max):
                                print(f"已成功增加内存工作集上限到 {new_max/(1024*1024):.1f} MB")
                            else:
                                print(f"设置工作集大小失败: {kernel32.GetLastError()}")
                    except Exception as ws_error:
                        # 这个错误不应影响程序运行
                        print(f"设置工作集大小错误: {str(ws_error)}")

                # 尝试设置进程CPU优先级（这与内存优先级不同）
                try:
                    # 定义CPU优先级常量
                    NORMAL_PRIORITY_CLASS = 0x0020
                    ABOVE_NORMAL_PRIORITY_CLASS = 0x0008000
                    HIGH_PRIORITY_CLASS = 0x0080

                    # 设置为高于正常优先级，不用最高优先级以避免影响系统稳定性
                    if kernel32.SetPriorityClass(process_handle, ABOVE_NORMAL_PRIORITY_CLASS):
                        print("已设置高优先级进程")
                    else:
                        print(f"设置进程优先级失败: {kernel32.GetLastError()}")
                except Exception as priority_error:
                    print(f"设置进程优先级错误: {str(priority_error)}")
            finally:
                ctypes.windll.kernel32.CloseHandle(process_handle)
    except Exception as e:
        print(f"内存优化初始化失败: {str(e)}")
        # 这个错误不影响核心功能，所以我们只记录而不抛出异常

# 显示系统信息，帮助排查问题
try:
    import platform

    print(f"\n====== 系统信息 ======")
    print(f"操作系统: {sys.platform} ({platform.system()} {platform.release()})")

    # 更复杂的系统位数检测方法
    def get_os_bits():
        # 方法1: 使用platform.machine()
        machine = platform.machine().lower()
        if machine in ('amd64', 'x86_64', 'ia64', 'em64t', 'x64'):
            return 64
        elif machine in ('i386', 'i686', 'x86'):
            return 32

        # 方法2: 使用环境变量 (仅在Windows上)
        if 'PROCESSOR_ARCHITECTURE' in os.environ:
            if os.environ['PROCESSOR_ARCHITECTURE'].lower() == 'amd64' or \
               os.environ.get('PROCESSOR_ARCHITEW6432', '').lower() == 'amd64':
                return 64

        # 方法3: 使用ctypes (仅在Windows上)
        if sys.platform == 'win32':
            try:
                import ctypes
                if hasattr(ctypes, 'windll') and hasattr(ctypes.windll, 'kernel32'):
                    is_wow64 = ctypes.c_bool(False)
                    if ctypes.windll.kernel32.IsWow64Process(
                        ctypes.windll.kernel32.GetCurrentProcess(),
                        ctypes.byref(is_wow64)
                    ):
                        if is_wow64.value:
                            return 64
            except:
                pass

        # 默认尝试platform.architecture()
        try:
            return 64 if platform.architecture()[0] == '64bit' else 32
        except:
            # 最后的猜测: 系统最大整数
            return 64 if sys.maxsize > 2**32 else 32

    # 检测操作系统位数
    os_bits = get_os_bits()
    # 检测Python位数
    is_64bit_python = sys.maxsize > 2**32

    print(f"系统架构: {os_bits}位 Windows")
    print(f"Python架构: {'64位' if is_64bit_python else '32位'}")

    # 如果是64位系统但使用32位Python，发出警告
    if os_bits == 64 and not is_64bit_python:
        print("注意: 您正在64位Windows上使用32位Python，这可能限制可用内存")

    print(f"Python版本: {sys.version}")
    print(f"Pandas版本: {pd.__version__}")
    try:
        import fitz
        print(f"PyMuPDF版本: {fitz.version}")
    except:
        print("PyMuPDF版本: 未知")

    if psutil:
        try:
            mem = psutil.virtual_memory()
            print(f"系统总内存: {mem.total / (1024**3):.2f} GB")
            print(f"可用内存: {mem.available / (1024**3):.2f} GB ({mem.percent}% 已使用)")
            print(f"CPU核心数: {psutil.cpu_count(logical=False) or 'N/A'} 物理核心 / {psutil.cpu_count()} 逻辑核心")
        except:
            pass
    print(f"=========================\n")
except Exception as e:
    print(f"获取系统信息时出错: {str(e)}")

def prepare_regex_patterns(ref_designators):
    """
    为位号列表准备正则表达式模式，将位号分成小块以提高性能
    支持特殊逻辑：当BOM中位号是U401，但PDF中的位号是U401A/U401B等带字母后缀时，也视为匹配
    其他情况需要精确匹配，如B3202不应匹配到FB3202
    """
    # 转换为集合以提高查找效率
    ref_set = set(ref_designators)

    # 确定合适的块大小，平衡内存和性能
    chunk_size = min(50, max(5, len(ref_set) // 100))

    # 将位号分成多个块
    refs = sorted(ref_set)
    ref_chunks = [refs[i:i+chunk_size] for i in range(0, len(refs), chunk_size)]

    # 为每个块创建单独的正则表达式
    # 1. 用于字母后缀匹配的模式（仅用于特殊情况，如U401匹配U401A）
    suffix_patterns = []
    # 2. 用于精确匹配的模式（确保完全精确匹配，如B3201必须精确匹配，不匹配FB3201）
    exact_patterns = []

    for chunk in ref_chunks:
        # 排序使得更长的位号先匹配，避免子串匹配问题
        sorted_chunk = sorted(chunk, key=len, reverse=True)

        # 分离字母开头的位号（如U401, R2, C10等）
        suffix_candidates = []
        for ref in sorted_chunk:
            # 只有字母开头的位号才会有字母后缀匹配
            if ref and ref[0].isalpha():
                suffix_candidates.append(ref)

        # 1. 创建支持字母后缀匹配的模式（仅用于字母开头的位号）
        if suffix_candidates:
            suffix_pattern_parts = []
            for ref in suffix_candidates:
                # 使用前后边界条件确保匹配精确:
                # (?<![A-Za-z0-9]) - 负向后瞻，确保位号前面不是字母或数字
                # (?![A-Za-z0-9]) - 正向前瞻，确保后缀后面不是字母或数字
                pattern = f"(?<![A-Za-z0-9]){re.escape(ref)}[A-Za-z]+(?![A-Za-z0-9])"
                suffix_pattern_parts.append(pattern)

            if suffix_pattern_parts:
                suffix_pattern_str = '|'.join(suffix_pattern_parts)
                suffix_pattern = re.compile(suffix_pattern_str)
                suffix_patterns.append(suffix_pattern)

        # 2. 精确匹配模式 - 使用严格的边界条件
        exact_pattern_parts = []
        for ref in sorted_chunk:
            # 使用前后边界条件确保匹配精确
            pattern = f"(?<![A-Za-z0-9]){re.escape(ref)}(?![A-Za-z0-9])"
            exact_pattern_parts.append(pattern)

        if exact_pattern_parts:
            exact_pattern_str = '|'.join(exact_pattern_parts)
            exact_pattern = re.compile(exact_pattern_str)
            exact_patterns.append(exact_pattern)

    # 将两种模式都返回
    return {'suffix_patterns': suffix_patterns, 'exact_patterns': exact_patterns}

def _highlight_safe_ref(page, ref, highlight_color, text_instances=None):
    """高亮完整位号。搜索、标注异常交由逐页处理逻辑记录。"""
    areas = []
    pattern = re.compile(r"(?<![A-Za-z0-9])" + re.escape(ref) + r"(?![A-Za-z0-9])")
    if text_instances is None:
        text_instances = page.search_for(ref)
    for area in text_instances:
        rect = fitz.Rect(area.x0 - 10, area.y0 - 2, area.x1 + 10, area.y1 + 2)
        if pattern.search(page.get_text("text", clip=rect)):
            annot = page.add_highlight_annot(area)
            annot.set_colors(stroke=highlight_color)
            annot.update()
            areas.append(area)
    return areas


def _annotation_text(ref, match, details):
    lines = [f"位号: {ref}" + (f" (匹配: {match})" if ref != match else "")]
    parts = details.get("parts") or [details]
    if len(parts) > 1:
        lines.append(details["relationship"])
    for part in parts:
        for key, title in (("Item", "Item"), ("PN", "料号"), ("Description", "描述"),
                           ("MfrPN", "厂商料号"), ("Manufacturer", "制造商")):
            if part.get(key):
                lines.append(f"{title}: {part[key]}")
    return "\n".join(lines)


def _process_page(page_data):
    """精确匹配优先于字母后缀。一个 PDF 标识只归属一个 BOM 位号。"""
    page_num, page, ref_set, patterns, highlight_color, add_annotation, bom_info = page_data
    text = page.get_text()
    matches = {m: m for pattern in patterns["exact_patterns"] for m in pattern.findall(text)}
    for pattern in patterns["suffix_patterns"]:
        for match in pattern.findall(text):
            if match in matches:
                continue
            for end in range(len(match)-1, 0, -1):
                if not match[end].isalpha():
                    break
                base = match[:end]
                if base in ref_set and base[0].isalpha():
                    matches[match] = base
                    break
    found = set()
    for match, ref in matches.items():
        areas = _highlight_safe_ref(page, match, highlight_color)
        if areas:
            found.add(ref)
            if add_annotation and ref in bom_info:
                note = _annotation_text(ref, match, bom_info[ref])
                for area in areas:
                    annot = page.add_text_annot(area.br, note, icon="Note")
                    annot.set_open(False)
                    annot.update()
    return page_num, found


def set_windows_process_priority():
    """在Windows系统上设置进程优先级为低于正常"""
    if sys.platform == 'win32':
        try:
            import ctypes
            process_handle = ctypes.windll.kernel32.GetCurrentProcess()
            ctypes.windll.kernel32.SetPriorityClass(process_handle, 0x00004000)  # BELOW_NORMAL_PRIORITY_CLASS
        except Exception as e:
            print(f"设置Windows进程优先级失败: {str(e)}")

def pdf_processing_worker(pdf_path, ref_designators, num_threads, highlight_color, result_queue, progress_queue, add_annotation=False, bom_info=None):
    """
    在单独进程中处理PDF文件，支持BOM数据验证、替代料处理等增强功能
    Args:
        pdf_path: PDF文件路径
        ref_designators: 位号列表
        num_threads: 兼容原调用参数。一个文档在同一子进程内顺序访问。
        highlight_color: 高亮颜色
        result_queue: 结果队列
        progress_queue: 进度队列
        add_annotation: 是否添加注解
        bom_info: 已按本次导入映射解析的位号信息
    """
    # 打印进程信息，帮助调试
    print(f"PDF处理子进程已启动 - PID: {os.getpid()}")

    try:
        # 设置当前进程优先级较低，避免影响UI响应
        try:
            if sys.platform == 'win32':
                set_windows_process_priority()
            elif sys.platform in ['linux', 'linux2']:
                os.nice(10)  # 增加nice值，降低优先级
        except Exception as e:
            print(f"设置进程优先级失败: {str(e)}")

        # 初始化结果字典
        total_refs = len(ref_designators)
        found_refs = set()  # 使用集合存储已找到的位号，避免重复

        bom_info = bom_info or {}

        failed_pages = []
        ref_set = set(ref_designators)
        patterns = prepare_regex_patterns(ref_designators)
        # 在隔离进程内顺序处理各页，避免多个线程同时修改同一 PDF 文档。
        with fitz.open(pdf_path) as doc:
            if doc.needs_pass:
                raise ValueError("PDF 已加密，请先另存为未加密的文件。")
            page_count = len(doc)
            for index in range(page_count):
                try:
                    _, found = _process_page((index + 1, doc[index], ref_set, patterns,
                                              highlight_color, add_annotation, bom_info))
                    found_refs.update(found)
                except Exception as exc:
                    failed_pages.append(index + 1)
                    progress_queue.put(("warning", f"第 {index + 1} 页处理失败，需复核。{exc}"))
                progress_queue.put(("progress", (index + 1) * 100 / page_count))

            output_pdf = None
            if len(failed_pages) < page_count:
                stem = os.path.splitext(pdf_path)[0]
                output_pdf = f"{stem}_标注.pdf"
                if os.path.exists(output_pdf):
                    output_pdf = f"{stem}_标注_{time.time_ns()}.pdf"
                doc.save(output_pdf)

        # 清理内存
        import gc
        gc.collect()

        # 计算未找到的位号
        unmatched = sorted(ref_set - found_refs)
        not_found = [] if failed_pages else unmatched

        # 将结果放入队列
        result = {
            'total': total_refs,
            'found': len(found_refs),
            'not_found': not_found,
            'pending': unmatched if failed_pages else [],
            'failed_pages': failed_pages,
            'output_pdf': output_pdf
        }

        result_queue.put(result)

    except Exception as e:
        # 捕获所有异常，避免进程崩溃
        error_msg = f"PDF处理错误: {str(e)}"

        # 将错误信息转换为中文
        # 由于在子进程中无法访问主程序的_translate_error_to_chinese方法
        # 所以我们在这里直接进行简单的错误翻译
        chinese_error_msg = error_msg
        for eng_error, cn_error in {
            "name 'logging' is not defined": "程序内部错误：日志模块未定义，请联系开发者",
            "name 'chardet' is not defined": "缺少chardet模块，请安装：pip install chardet",
            "No module named": "缺少必要的模块，请安装相应的Python库",
            "Permission denied": "文件权限不足，请以管理员身份运行或检查文件权限",
            "File not found": "找不到指定的文件，请检查文件路径是否正确",
            "Invalid file": "无效的文件，请检查文件格式是否正确",
            "Failed to open": "打开文件失败，请确保文件未被其他程序占用",
            "Memory error": "内存不足，请关闭其他程序或增加系统内存",
            "Disk full": "磁盘空间不足，请清理磁盘空间",
            "Timeout": "操作超时，请检查网络连接或重试",
            "Connection error": "连接错误，请检查网络连接",
            "Invalid format": "无效的格式，请检查文件格式是否正确",
            "Cannot read": "无法读取文件，请检查文件是否损坏或格式不正确",
            "Cannot write": "无法写入文件，请检查文件权限或磁盘空间",
            "PDF file format": "PDF文件格式错误，请确保使用标准的PDF格式",
            "UnicodeDecodeError": "文件编码错误，请使用UTF-8或GBK编码保存文件",
            "KeyError": "程序内部错误：键值错误，请联系开发者",
            "IndexError": "程序内部错误：索引超出范围，请联系开发者",
            "TypeError": "程序内部错误：类型错误，请联系开发者",
            "ValueError": "程序内部错误：值错误，请联系开发者",
            "AttributeError": "程序内部错误：属性错误，请联系开发者",
            "ImportError": "程序内部错误：导入错误，请联系开发者",
            "ModuleNotFoundError": "缺少必要的模块，请安装相应的Python库",
            "OSError": "操作系统错误，请检查文件权限或磁盘空间",
            "FileNotFoundError": "找不到指定的文件，请检查文件路径是否正确",
            "PermissionError": "文件权限不足，请以管理员身份运行或检查文件权限",
            "FileExistsError": "文件已存在，请尝试使用其他文件名",
            "NotImplementedError": "功能尚未实现，请等待后续版本",
            "RuntimeError": "运行时错误，请重新启动程序或联系开发者",
            "Exception": "程序异常，请重新启动程序或联系开发者"
        }.items():
            if eng_error in str(e):
                chinese_error_msg = f"PDF处理错误: {cn_error}"
                break

        progress_queue.put(("warning", chinese_error_msg))

        # 记录详细错误
        import traceback
        traceback.print_exc()

        # 将错误结果放入队列
        result = {
            'error': chinese_error_msg,
            'total': len(ref_designators) if 'ref_designators' in locals() else 0,
            'found': 0,
            'not_found': [],
            'output_pdf': None
        }
        result_queue.put(result)

def verify_regex_patterns():
    """
    验证正则表达式模式是否能正确工作
    测试两个关键场景:
    1. B3201不应该匹配到FB3201
    2. U401应该匹配到U401A
    """
    print("正在验证位号匹配规则...")
    # 测试数据
    test_refs = ["B3201", "U401", "R302"]
    test_text = "FB3201 B3201 U401 U401A R302 R3021"

    # 生成测试模式
    patterns = prepare_regex_patterns(test_refs)

    # 测试精确匹配
    print("测试精确匹配...")
    exact_matches = set()
    for pattern in patterns['exact_patterns']:
        matches = pattern.findall(test_text)
        for match in matches:
            if match in test_refs:
                exact_matches.add(match)

    expected_exact = {"B3201", "U401", "R302"}
    if exact_matches == expected_exact:
        print("✓ 精确匹配正确")
    else:
        print(f"✗ 精确匹配错误! 期望: {expected_exact}, 实际: {exact_matches}")

    # 测试后缀匹配
    print("测试后缀匹配...")
    suffix_matches = {}
    for pattern in patterns['suffix_patterns']:
        suffix_matches_found = pattern.findall(test_text)
        for suffix_match in suffix_matches_found:
            for ref in test_refs:
                if ref and ref[0].isalpha() and suffix_match.startswith(ref):
                    suffix = suffix_match[len(ref):]
                    if suffix and suffix.isalpha():
                        suffix_matches[suffix_match] = ref

    # 检查U401A是否被映射到U401
    if "U401A" in suffix_matches and suffix_matches["U401A"] == "U401":
        print("✓ 后缀匹配正确 (U401 -> U401A)")
    else:
        print(f"✗ 后缀匹配错误! U401A 未正确匹配到 U401")

    # 检查FB3201是否被错误地匹配到B3201
    if any(suffix == "FB3201" for suffix in suffix_matches.keys()):
        mapped_ref = suffix_matches.get("FB3201", "")
        print(f"✗ 错误匹配! FB3201 被错误地匹配到 {mapped_ref}")
    else:
        print("✓ FB3201 未被错误匹配")

    # 检查R3021是否被错误地匹配到R302
    if any(suffix == "R3021" for suffix in suffix_matches.keys()):
        mapped_ref = suffix_matches.get("R3021", "")
        print(f"✗ 错误匹配! R3021 被错误地匹配到 {mapped_ref}")
    else:
        print("✓ R3021 未被错误匹配")

    print("位号匹配规则验证完成!\n")

# 自动更新相关函数
def check_for_updates(current_version):
    """检查是否有新版本可用

    Args:
        current_version: 当前版本号

    Returns:
        tuple: (has_update, latest_version, download_url, changelog, is_exe_update)
    """
    try:
        # 使用GitHub API获取最新版本信息
        print(f"正在检查更新，当前版本: {current_version}")
        print(f"API URL: {GITHUB_API_URL}")

        response = requests.get(GITHUB_API_URL, timeout=5)
        print(f"响应状态码: {response.status_code}")

        if response.status_code == 200:
            data = response.json()
            latest_version = data["tag_name"].replace("v", "")
            print(f"最新版本: {latest_version}")

            # 比较版本号
            if pkg_version.parse(latest_version) > pkg_version.parse(current_version):
                download_url = None
                is_exe_update = False

                # 检查当前是否是单文件exe
                is_frozen = getattr(sys, 'frozen', False)

                # 首先检查是否有任何资源文件
                if "assets" in data and len(data["assets"]) > 0:
                    # 如果是单文件exe，优先查找.exe资源
                    if is_frozen:
                        for asset in data["assets"]:
                            if asset["name"].endswith(".exe"):
                                download_url = asset["browser_download_url"]
                                is_exe_update = True
                                print(f"找到exe更新: {asset['name']}")
                                break

                    # 如果没有找到exe或不是单文件exe，查找.zip资源
                    if not download_url:
                        for asset in data["assets"]:
                            if asset["name"].endswith(".zip"):
                                download_url = asset["browser_download_url"]
                                print(f"找到zip更新: {asset['name']}")
                                break

                    # 如果还是没有找到，使用任何可用的资源
                    if not download_url and len(data["assets"]) > 0:
                        download_url = data["assets"][0]["browser_download_url"]
                        if data["assets"][0]["name"].endswith(".exe"):
                            is_exe_update = True
                        print(f"使用可用资源: {data['assets'][0]['name']}")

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

def download_update(download_url, save_path):
    """下载更新包

    Args:
        download_url: 下载链接
        save_path: 保存路径

    Returns:
        bool: 下载是否成功
    """
    try:
        response = requests.get(download_url, stream=True, timeout=30)
        total_size = int(response.headers.get('content-length', 0))

        with open(save_path, 'wb') as f:
            downloaded = 0
            for chunk in response.iter_content(chunk_size=8192):
                if chunk:
                    f.write(chunk)
                    downloaded += len(chunk)
                    # 可以在这里添加进度回调
        return True
    except Exception as e:
        print(f"下载更新失败: {str(e)}")
        return False

def extract_update(zip_path, extract_path):
    """解压更新包

    Args:
        zip_path: 压缩包路径
        extract_path: 解压目标路径

    Returns:
        bool: 解压是否成功
    """
    try:
        with zipfile.ZipFile(zip_path, 'r') as zip_ref:
            zip_ref.extractall(extract_path)
        return True
    except Exception as e:
        print(f"解压更新包失败: {str(e)}")
        return False

def install_update(extract_path, current_path):
    """安装更新

    Args:
        extract_path: 解压目录
        current_path: 当前程序路径

    Returns:
        bool: 安装是否成功
    """
    try:
        # 查找解压目录中的第一个目录（GitHub压缩包通常有一个根目录）
        root_dirs = [d for d in os.listdir(extract_path) if os.path.isdir(os.path.join(extract_path, d))]
        if root_dirs:
            source_dir = os.path.join(extract_path, root_dirs[0])
        else:
            source_dir = extract_path

        # 复制文件
        for item in os.listdir(source_dir):
            s = os.path.join(source_dir, item)
            d = os.path.join(current_path, item)

            if os.path.isdir(s):
                if os.path.exists(d):
                    shutil.rmtree(d)
                shutil.copytree(s, d)
            else:
                if item.endswith('.py') or item.endswith('.ico') or item.endswith('.txt'):
                    shutil.copy2(s, d)

        return True
    except Exception as e:
        print(f"安装更新失败: {str(e)}")
        return False

# 统计功能已移除

def download_with_resume(url, dest_path, progress_callback=None, status_callback=None):
    """
    支持断点续传的下载函数

    Args:
        url: 下载URL
        dest_path: 保存路径
        progress_callback: 进度回调函数，接收参数(downloaded, total_size, progress_percent)
        status_callback: 状态回调函数，接收参数(status_message)

    Returns:
        bool: 下载是否成功
    """
    # 检查是否存在部分下载的文件
    file_size = 0
    if os.path.exists(dest_path):
        file_size = os.path.getsize(dest_path)
        if status_callback:
            status_callback(f"发现已下载的文件({file_size/1024:.1f}KB)，继续下载...")

    # 设置HTTP头，支持断点续传
    headers = {}
    if file_size > 0:
        headers['Range'] = f'bytes={file_size}-'

    # 打开文件，使用追加模式
    with open(dest_path, 'ab' if file_size > 0 else 'wb') as f:
        # 设置重试次数
        retry_count = 0

        while retry_count < DOWNLOAD_MAX_RETRIES:
            try:
                # 发起请求
                response = requests.get(url, headers=headers, stream=True, timeout=DOWNLOAD_TIMEOUT)

                # 检查响应状态码
                if file_size > 0 and response.status_code == 416:
                    # 范围请求错误，文件可能已经完整下载
                    if status_callback:
                        status_callback("文件已完整下载")
                    return True
                elif file_size > 0 and response.status_code != 206:
                    # 不支持断点续传，重新下载
                    if status_callback:
                        status_callback("服务器不支持断点续传，重新下载...")
                    f.close()
                    os.remove(dest_path)
                    return download_with_resume(url, dest_path, progress_callback, status_callback)
                elif response.status_code not in [200, 206]:
                    # 其他错误
                    raise Exception(f"下载失败，HTTP状态码: {response.status_code}")

                # 获取总大小
                if file_size > 0 and response.status_code == 206:
                    # 断点续传情况
                    content_range = response.headers.get('Content-Range', '')
                    match = re.search(r'bytes\s+\d+-\d+/(\d+)', content_range)
                    total_size = int(match.group(1)) if match else file_size + int(response.headers.get('content-length', 0))
                else:
                    # 普通下载情况
                    total_size = int(response.headers.get('content-length', 0)) + file_size

                # 下载文件
                downloaded = file_size
                for chunk in response.iter_content(chunk_size=DOWNLOAD_CHUNK_SIZE):
                    if chunk:
                        f.write(chunk)
                        downloaded += len(chunk)
                        if progress_callback and total_size > 0:
                            progress_percent = (downloaded / total_size) * 100
                            progress_callback(downloaded, total_size, progress_percent)

                # 下载成功，返回
                return True

            except (requests.exceptions.RequestException, IOError) as e:
                # 网络错误或IO错误
                retry_count += 1
                if retry_count >= DOWNLOAD_MAX_RETRIES:
                    if status_callback:
                        status_callback(f"下载失败，已重试{DOWNLOAD_MAX_RETRIES}次: {str(e)}")
                    raise Exception(f"下载失败，已重试{DOWNLOAD_MAX_RETRIES}次: {str(e)}")

                # 等待一段时间后重试，使用指数退避策略
                wait_time = 2 ** retry_count
                if status_callback:
                    status_callback(f"网络错误，{wait_time}秒后重试({retry_count}/{DOWNLOAD_MAX_RETRIES})...")
                time.sleep(wait_time)

    return False

def create_updater_script(current_exe, temp_dir):
    """创建更新脚本，在当前程序退出后运行

    Args:
        current_exe: 当前程序的可执行文件路径
        temp_dir: 临时目录

    Returns:
        str: 脚本路径
    """
    script_path = os.path.join(temp_dir, "updater.bat")
    with open(script_path, 'w') as f:
        f.write(f"@echo off\n")
        f.write(f"echo 正在更新 BOM Checker...\n")
        f.write(f"timeout /t 2 /nobreak > nul\n")
        f.write(f"start "" \"{current_exe}\"\n")

    return script_path

# 在程序开始时运行自检
try:
    verify_regex_patterns()
except Exception as e:
    print(f"位号匹配规则验证失败: {str(e)}")

class BOMCheckerApp:
    def __init__(self, master):
        """初始化应用程序"""
        self.master = master
        self.version = APP_VERSION
        if not getattr(self.master, 'embedded', False):
            self.master.title(f"BOM Checker v{self.version} | 小航  2025.5.27")

        # 设置主窗口大小和位置
        window_width = 900
        window_height = 600
        screen_width = self.master.winfo_screenwidth()
        screen_height = self.master.winfo_screenheight()
        x = (screen_width - window_width) // 2
        y = (screen_height - window_height) // 2
        self.master.geometry(f"{window_width}x{window_height}+{x}+{y}")
        self.master.minsize(800, 550)  # 设置最小尺寸

        # 配置按钮样式、颜色和图标
        self.setup_styles()

        # 设置变量
        self.bom_path = ""
        self._import_options = {}
        self.pdf_path = ""
        self.output_pdf_path = None

        # 处理标志
        self.processing = False

        # 更新相关变量
        self.update_available = False
        self.latest_version = ""
        self.download_url = ""
        self.update_changelog = ""
        self.is_exe_update = False
        self.new_exe_name = ""  # 智能文件名处理后的新文件名
        self.update_window_open = False  # 更新窗口是否打开

        # 添加注解选项变量
        self.add_annotation_var = tk.BooleanVar(value=False)

        # 初始化保存格式选项变量
        self.save_as_excel_var = tk.BooleanVar(value=False)  # 默认为txt格式

        # 创建消息队列，用于多线程通信
        self.message_queue = queue.Queue()

        # 加载用户设置
        self.load_settings()

        # 初始化默认表头映射
        self.load_header_mapping()

        # 创建界面组件
        self.create_widgets()

        # 子工具不再单独自动更新，由 BOM 工具箱主界面统一检查更新

    def create_menu(self):
        """创建菜单栏"""
        menubar = tk.Menu(self.master)
        self.master.config(menu=menubar)

        # 文件菜单
        file_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="文件", menu=file_menu)
        file_menu.add_command(label="选择BOM文件", command=self.select_bom)
        file_menu.add_command(label="选择PDF文件", command=self.select_pdf)
        file_menu.add_separator()
        file_menu.add_command(label="退出", command=self.on_closing)

        # 工具菜单
        tools_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="工具", menu=tools_menu)
        tools_menu.add_command(label="设置", command=self.show_settings)
        tools_menu.add_command(label="表头映射编辑器", command=self.show_mapping_settings)

        # 帮助菜单
        help_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="帮助", menu=help_menu)
        help_menu.add_command(label="使用帮助", command=self.show_help)
        help_menu.add_separator()
        help_menu.add_command(label="关于", command=self.show_about)

    def check_updates_on_startup(self):
        """程序启动时检查更新"""
        # 延迟几秒，让主界面先加载完成
        time.sleep(2)

        # 检查上次更新时间，如果距离上次检查时间不足UPDATE_CHECK_INTERVAL天，则不检查
        config = self._load_config()
        last_check = config.get('last_update_check', 0)
        now = time.time()

        if now - last_check < UPDATE_CHECK_INTERVAL * 24 * 60 * 60:
            return

        # 检查更新
        has_update, latest_version, download_url, changelog, is_exe_update = check_for_updates(self.version)

        # 更新最后检查时间
        config['last_update_check'] = now
        self._save_config(config)

        if has_update:
            # 保存更新信息
            self.update_available = True
            self.latest_version = latest_version
            self.download_url = download_url
            self.update_changelog = changelog
            self.is_exe_update = is_exe_update

            # 显示更新提示
            self.master.after(0, self.show_update_notification)

    def check_updates_manually(self):
        """手动检查更新"""
        # 如果更新窗口已经打开，则返回
        if self.update_window_open:
            return

        # 显示正在检查的提示
        self._update_status("正在检查更新...", self.info_color)

        # 在单独的线程中检查更新
        threading.Thread(target=self._check_updates_thread, daemon=True).start()

    def _check_updates_thread(self):
        """在单独线程中检查更新"""
        try:
            has_update, latest_version, download_url, changelog, is_exe_update = check_for_updates(self.version)

            # 更新最后检查时间
            config = self._load_config()
            config['last_update_check'] = time.time()
            self._save_config(config)

            if has_update:
                # 保存更新信息
                self.update_available = True
                self.latest_version = latest_version
                self.download_url = download_url
                self.update_changelog = changelog
                self.is_exe_update = is_exe_update

                # 显示更新对话框
                self.master.after(0, self.show_update_dialog)
            else:
                # 显示无更新的提示
                self.master.after(0, lambda: messagebox.showinfo("检查更新", f"当前版本 {self.version} 已是最新版本"))
                self.master.after(0, lambda: self._update_status("当前已是最新版本", self.success_color))
                # 2秒后恢复状态栏
                self.master.after(2000, lambda: self._update_status("就绪", self.text_color))
        except Exception as e:
            # 显示错误提示
            self.master.after(0, lambda: messagebox.showerror("检查更新失败", f"检查更新时出错：{str(e)}"))
            self.master.after(0, lambda: self._update_status("检查更新失败", self.error_color))
            # 2秒后恢复状态栏
            self.master.after(2000, lambda: self._update_status("就绪", self.text_color))

    def show_update_notification(self):
        """显示更新通知"""
        # 如果更新窗口已经打开，则返回
        if self.update_window_open:
            return

        if messagebox.askyesno("发现新版本",
                            f"发现新版本 v{self.latest_version}，当前版本 v{self.version}。\n\n是否查看更新内容并更新？"):
            self.show_update_dialog()

    def show_update_dialog(self):
        """显示更新对话框"""
        # 如果更新窗口已经打开，则返回
        if self.update_window_open:
            return

        # 设置窗口打开标志
        self.update_window_open = True

        update_window = tk.Toplevel(self.master)
        update_window.title("发现新版本")
        update_window.geometry("500x500")
        update_window.transient(self.master)  # 设置为主窗口的子窗口
        update_window.grab_set()  # 模态对话框
        update_window.withdraw()  # 先隐藏窗口，等配置完成后再显示

        # 添加窗口关闭事件处理
        def on_window_close():
            self.update_window_open = False
            # 更新状态栏，清除"正在检查更新..."的提示
            self._update_status("就绪", self.text_color)
            update_window.destroy()

        update_window.protocol("WM_DELETE_WINDOW", on_window_close)

        # 添加内边距
        main_frame = ttk.Frame(update_window, padding=(20, 15))
        main_frame.pack(fill='both', expand=True)

        # 标题
        ttk.Label(main_frame, text=f"发现新版本: v{self.latest_version}",
                font=('\u5fae\u8f6f\u96c5\u9ed1', 12, 'bold')).pack(pady=(0, 10))

        # 版本信息
        version_frame = ttk.Frame(main_frame)
        version_frame.pack(fill='x', pady=(0, 10))

        ttk.Label(version_frame, text=f"当前版本: v{self.version}",
                font=('\u5fae\u8f6f\u96c5\u9ed1', 10)).pack(side='left')
        ttk.Label(version_frame, text=f"最新版本: v{self.latest_version}",
                font=('\u5fae\u8f6f\u96c5\u9ed1', 10, 'bold')).pack(side='right')

        # 更新日志
        ttk.Label(main_frame, text="更新内容:",
                font=('\u5fae\u8f6f\u96c5\u9ed1', 10, 'bold')).pack(anchor='w', pady=(10, 5))

        # 更新日志文本框
        changelog_frame = ttk.Frame(main_frame)
        changelog_frame.pack(fill='both', expand=True, pady=(0, 10))

        changelog_text = scrolledtext.ScrolledText(changelog_frame, wrap=tk.WORD, height=10)
        changelog_text.pack(fill='both', expand=True)
        changelog_text.insert(tk.END, self.update_changelog)
        changelog_text.config(state=tk.DISABLED)  # 设置为只读

        # 按钮区域
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(fill='x', pady=(10, 0))

        ttk.Button(button_frame, text="稍后提醒", command=update_window.destroy).pack(side='left')

        # 下载并安装按钮
        update_button = ttk.Button(button_frame, text="下载并安装",
                                command=lambda: self.download_and_install_update(update_window))
        update_button.pack(side='right')

        # 居中窗口
        update_window.update_idletasks()
        width = update_window.winfo_width()
        height = update_window.winfo_height()
        x = (update_window.winfo_screenwidth() // 2) - (width // 2)
        y = (update_window.winfo_screenheight() // 2) - (height // 2)
        update_window.geometry(f"+{x}+{y}")

        # 显示窗口
        update_window.deiconify()

    def download_and_install_update(self, update_window=None):
        """下载并安装更新"""
        if update_window:
            self.update_window_open = False  # 重置窗口状态
            # 更新状态栏，清除"正在检查更新..."的提示
            self._update_status("就绪", self.text_color)
            update_window.destroy()

        # 创建进度对话框
        progress_window = tk.Toplevel(self.master)
        progress_window.title("正在更新")
        progress_window.geometry("400x150")
        progress_window.transient(self.master)  # 设置为主窗口的子窗口
        progress_window.grab_set()  # 模态对话框
        progress_window.withdraw()  # 先隐藏窗口，等配置完成后再显示

        # 添加内边距
        main_frame = ttk.Frame(progress_window, padding=(20, 15))
        main_frame.pack(fill='both', expand=True)

        # 标题
        ttk.Label(main_frame, text="正在下载更新...",
                font=('\u5fae\u8f6f\u96c5\u9ed1', 10, 'bold')).pack(pady=(0, 10))

        # 进度条
        progress_var = tk.DoubleVar()
        progress_bar = ttk.Progressbar(main_frame, variable=progress_var, maximum=100)
        progress_bar.pack(fill='x', pady=(0, 10))

        # 状态标签
        status_var = tk.StringVar(value="正在准备下载...")
        status_label = ttk.Label(main_frame, textvariable=status_var)
        status_label.pack(pady=(0, 10))

        # 居中窗口
        progress_window.update_idletasks()
        width = progress_window.winfo_width()
        height = progress_window.winfo_height()
        x = (progress_window.winfo_screenwidth() // 2) - (width // 2)
        y = (progress_window.winfo_screenheight() // 2) - (height // 2)
        progress_window.geometry(f"+{x}+{y}")

        # 显示窗口
        progress_window.deiconify()

        # 在单独的线程中下载和安装更新
        threading.Thread(target=self._download_and_install_thread,
                        args=(progress_var, status_var, progress_window),
                        daemon=True).start()

    def _download_and_install_thread(self, progress_var, status_var, progress_window):
        """在单独线程中下载和安装更新"""
        try:
            # 创建临时目录
            temp_dir = tempfile.mkdtemp()

            # 检查是否是单文件exe更新
            if self.is_exe_update and getattr(sys, 'frozen', False):
                # 单文件exe的更新方式
                exe_name = os.path.basename(sys.executable)

                # 智能文件名处理逻辑
                new_exe_name = self._get_updated_filename(exe_name, self.latest_version)
                print(f"原始文件名: {exe_name}, 新文件名: {new_exe_name}")

                # 保存新文件名供后续使用
                self.new_exe_name = new_exe_name

                download_path = os.path.join(temp_dir, f"BOM_Checker_new_{self.latest_version}.exe")

                # 更新状态
                self.master.after(0, lambda: status_var.set("正在下载更新..."))

                # 使用支持断点续传的下载函数
                def update_progress(downloaded, total_size, progress_percent):
                    # 下载占总进度的90%
                    progress = progress_percent * 0.9
                    self.master.after(0, lambda p=progress: progress_var.set(p))

                def update_status(status_message):
                    self.master.after(0, lambda msg=status_message: status_var.set(msg))

                # 执行下载
                try:
                    download_success = download_with_resume(
                        self.download_url,
                        download_path,
                        progress_callback=update_progress,
                        status_callback=update_status
                    )

                    if not download_success:
                        raise Exception("下载失败")
                except Exception as e:
                    raise Exception(f"下载更新失败: {str(e)}")

                # 更新状态
                self.master.after(0, lambda: status_var.set("准备安装更新..."))
                self.master.after(0, lambda: progress_var.set(95))

                # 创建更新批处理脚本
                updater_script = os.path.join(temp_dir, "updater.bat")
                current_exe = sys.executable
                install_dir = os.path.dirname(current_exe)

                # 打印调试信息
                print(f"当前程序路径: {current_exe}")
                print(f"下载的更新文件: {download_path}")

                # 创建更简单的更新脚本，使用管理员权限运行
                with open(updater_script, 'w', encoding='gbk') as f:
                    f.write('@echo off\n')
                    f.write('echo 正在更新 BOM Checker...\n')
                    f.write('echo 请关闭原程序后更新将自动继续...\n')

                    # 等待原程序退出的循环
                    f.write(':wait_loop\n')
                    f.write(f'tasklist /FI "IMAGENAME eq {os.path.basename(sys.executable)}" /NH | find "{os.path.basename(sys.executable)}" >nul\n')
                    f.write('if %ERRORLEVEL% EQU 0 (\n')
                    f.write('    timeout /t 1 /nobreak >nul\n')
                    f.write('    goto wait_loop\n')
                    f.write(')\n')
                    f.write('echo 原程序已关闭，继续更新...\n')
                    f.write('timeout /t 2 /nobreak >nul\n')

                    # 创建管理员权限脚本
                    admin_script = os.path.join(temp_dir, "admin_update.bat")
                    f.write(f'echo @echo off > "{admin_script}"\n')
                    f.write(f'echo cd /d "%~dp0" >> "{admin_script}"\n')

                    # 复制新文件
                    target_path = os.path.join(os.path.dirname(current_exe), self.new_exe_name)
                    f.write(f'echo copy /Y "{download_path}" "{target_path}" >> "{admin_script}"\n')

                    # 清理临时文件
                    f.write(f'echo timeout /t 2 /nobreak >nul >> "{admin_script}"\n')
                    f.write(f'echo rmdir /S /Q "{temp_dir}" >> "{admin_script}"\n')

                    # 启动新版本
                    f.write(f'echo start "" "{target_path}" >> "{admin_script}"\n')

                    # 使用管理员权限运行更新脚本
                    f.write(f'powershell -Command "Start-Process -FilePath \'{admin_script}\' -Verb RunAs"\n')

                # 关闭进度窗口
                self.master.after(0, progress_window.destroy)

                # 显示提示并退出
                def show_info_and_quit():
                    result = messagebox.showinfo("更新就绪",
                        "更新已下载完成。\n点击确定后程序将自动关闭，更新将自动继续。")
                    # 在消息框关闭后自动退出程序
                    self.master.quit()

                self.master.after(0, show_info_and_quit)

                # 启动更新脚本
                subprocess.Popen(updater_script, shell=True)
                # 不再强制退出程序，等待用户手动关闭
            else:
                # 非单文件exe的更新方式（使用zip包）
                zip_path = os.path.join(temp_dir, "update.zip")
                extract_path = os.path.join(temp_dir, "extract")
                os.makedirs(extract_path, exist_ok=True)

                # 更新状态
                self.master.after(0, lambda: status_var.set("正在下载更新..."))

                # 使用支持断点续传的下载函数
                def update_progress(downloaded, total_size, progress_percent):
                    # 下载占总进度的50%
                    progress = progress_percent * 0.5
                    self.master.after(0, lambda p=progress: progress_var.set(p))

                def update_status(status_message):
                    self.master.after(0, lambda msg=status_message: status_var.set(msg))

                # 执行下载
                try:
                    download_success = download_with_resume(
                        self.download_url,
                        zip_path,
                        progress_callback=update_progress,
                        status_callback=update_status
                    )

                    if not download_success:
                        raise Exception("下载失败")
                except Exception as e:
                    raise Exception(f"下载更新失败: {str(e)}")

                # 更新状态
                self.master.after(0, lambda: status_var.set("正在解压更新包..."))
                self.master.after(0, lambda: progress_var.set(60))  # 解压占总进度的10%

                # 解压更新包
                with zipfile.ZipFile(zip_path, 'r') as zip_ref:
                    zip_ref.extractall(extract_path)

                # 更新状态
                self.master.after(0, lambda: status_var.set("正在安装更新..."))
                self.master.after(0, lambda: progress_var.set(80))  # 安装占总进度的20%

                # 获取当前程序路径
                current_path = os.path.dirname(os.path.abspath(__file__))

                # 查找解压目录中的第一个目录（GitHub压缩包通常有一个根目录）
                root_dirs = [d for d in os.listdir(extract_path) if os.path.isdir(os.path.join(extract_path, d))]
                if root_dirs:
                    source_dir = os.path.join(extract_path, root_dirs[0])
                else:
                    source_dir = extract_path

                # 创建更新脚本
                if getattr(sys, 'frozen', False) and not self.is_exe_update:
                    # 如果是打包后的可执行文件（非单文件exe）
                    current_exe = sys.executable
                    updater_script = create_updater_script(current_exe, temp_dir)

                    # 关闭进度窗口
                    self.master.after(0, progress_window.destroy)

                    # 显示成功提示
                    def show_info_and_quit():
                        result = messagebox.showinfo("更新就绪",
                            "更新已下载完成，点击确定后程序将自动关闭并重启以完成安装。")
                        # 在消息框关闭后自动退出程序
                        self.master.quit()

                    self.master.after(0, show_info_and_quit)

                    # 运行更新脚本
                    subprocess.Popen([updater_script], shell=True)
                    # 不需要再次调用quit，因为在show_info_and_quit中已经处理了
                else:
                    # 如果是源代码运行，直接复制文件
                    for item in os.listdir(source_dir):
                        s = os.path.join(source_dir, item)
                        d = os.path.join(current_path, item)

                        if os.path.isdir(s):
                            if os.path.exists(d):
                                shutil.rmtree(d)
                            shutil.copytree(s, d)
                        else:
                            if item.endswith('.py') or item.endswith('.ico') or item.endswith('.txt'):
                                shutil.copy2(s, d)

                    # 更新状态
                    self.master.after(0, lambda: progress_var.set(100))
                    self.master.after(0, lambda: status_var.set("更新完成！"))

                    # 关闭进度窗口
                    self.master.after(2000, progress_window.destroy)

                    # 显示成功提示
                    self.master.after(2100, lambda: messagebox.showinfo("更新成功",
                                                            "更新已安装完成，请重启程序以应用更新。"))
        except Exception as e:
            # 关闭进度窗口
            self.master.after(0, progress_window.destroy)

            # 显示错误提示
            self.master.after(0, lambda: messagebox.showerror("更新失败",
                                                    f"下载或安装更新时出错：{str(e)}"))

    def __init_default_mapping(self):
        """初始化默认的BOM表头映射 - 增强版本"""
        self.bom_header_mapping = {
            'reference': ['Reference', 'Ref', '位号', '元件位号', '器件位号', '元件编号', '参考标识符'],
            'pn': ['Part Number', 'PartNumber', 'PN', 'P/N', '料号', '物料编码', '物料编号', '型号'],
            'part': ['Type', 'Value', '元件类型', '器件类型', '组件类型', '类型'],
            'quantity': ['Quantity', 'QTY', 'Qty', '数量', '用量', '元件数量', '元件用量'],
            'description': ['Description', 'Desc', 'Note', '描述', '说明', '备注', '注释', '规格'],
            'mfr_pn': [
                # 英文别名 - 精确匹配
                'ManuFacturer P/N', 'Manufacturer Part Number', 'MFR PN', 'MfrPN', 'MFR_PN', 'MFR-PN',
                'Manufacturer PN', 'Mfr Part Number', 'Mfg Part Number', 'Supplier PN', 'Vendor PN',
                'Factory PN', 'Original PN', 'OEM PN', 'Component PN', 'Device PN', 'Chip PN',
                'Supplier Part Number', 'Vendor Part Number', 'Factory Part Number', 'Original Part Number',
                'OEM Part Number', 'Component Part Number', 'Device Part Number', 'Chip Part Number',
                'MPN', 'M/P/N', 'M-P-N', 'MPNumber', 'Manufacturer P/N', 'Manuf P/N', 'Mfr P/N', 'Mfg P/N',
                # 中文别名
                '制造商零件编号', '厂商料号', '厂商型号', '厂家料号', '厂家型号', '制造商料号', '制造商型号',
                '供应商料号', '供应商型号', '原厂料号', '原厂型号', '厂商编号', '厂家编号', '制造商编号',
                '供应商编号', '原厂编号', '厂商物料号', '厂家物料号', '制造商物料号', '供应商物料号',
                '原厂物料号', '器件料号', '器件型号', '芯片料号', '芯片型号', '元件料号', '元件型号',
                '零件料号', '零件型号', '厂商料', '厂商编码', '制造商料', '制造商编码'
            ],
            'manufacturer': [
                'Manufacturer', 'Manufacturer Name', 'Mfr', 'Mfr Name', 'Vendor', 'Vendor Name',
                'Supplier', 'Supplier Name', 'Factory', 'Factory Name', 'Producer', 'Producer Name',
                'Maker', 'Maker Name', 'Brand', 'Brand Name',
                '制造商名称', '厂商名称', '厂家名称', '供应商名称', '生产商名称', '制造厂商', '生产厂商',
                '制造商', '厂商', '厂家', '供应商', '生产商', '品牌', '品牌名称'
            ]
        }

    def load_header_mapping(self):
        """从配置文件加载BOM表头映射"""
        # 先初始化默认映射
        self.__init_default_mapping()

        # 使用统一的配置文件和路径处理
        config = self._load_config()

        if 'header_mapping' in config:
            try:
                saved_mapping = config['header_mapping']

                # 合并已保存的映射和默认映射
                for key, values in saved_mapping.items():
                    if key in self.bom_header_mapping:
                        # 确保没有重复
                        for val in values:
                            if val not in self.bom_header_mapping[key]:
                                self.bom_header_mapping[key].append(val)
                    else:
                        self.bom_header_mapping[key] = values

                print(f"已加载自定义表头映射：{len(saved_mapping)}个字段")
                # 输出详细的映射信息，特别关注厂商料号
                if 'mfr_pn' in saved_mapping:
                    print(f"  厂商料号列映射: {saved_mapping['mfr_pn']}")
            except Exception as e:
                print(f"加载表头映射出错: {str(e)}")
        else:
            print("未找到自定义表头映射，使用默认映射")

        # 输出最终的表头映射状态
        print(f"最终表头映射状态:")
        for key, values in self.bom_header_mapping.items():
            print(f"  {key}: {values[:3]}{'...' if len(values) > 3 else ''} (共{len(values)}个)")

    def save_header_mapping(self):
        """保存BOM表头映射到配置文件"""
        try:
            # 先读取现有配置
            config = self._load_config()

            # 更新表头映射部分
            config['header_mapping'] = self.bom_header_mapping

            # 保存配置
            self._save_config(config)
            print("已保存表头映射配置")
        except Exception as e:
            print(f"保存表头映射出错: {str(e)}")

    def _get_config_path(self):
        """获取配置文件路径，适配exe运行环境"""
        config_file = get_config_path()
        print(f"统一配置文件路径: {config_file}")
        return config_file

    def _get_updated_filename(self, original_filename, new_version):
        """智能处理文件名中的版本号

        Args:
            original_filename: 原始文件名
            new_version: 新版本号

        Returns:
            更新后的文件名
        """
        import re

        # 常见的版本号模式：
        # 1. BOM_Checker_v1.6.exe
        # 2. BOM_Checker-v1.6.exe
        # 3. BOM_Checker_1.6.exe
        # 4. BOM_Checker-1.6.exe
        # 5. BOM_Checker v1.6.exe
        # 6. BOM_Checker 1.6.exe

        # 定义版本号模式
        version_patterns = [
            r'(_v)([0-9]+\.[0-9]+(?:\.[0-9]+)?)',  # BOM_Checker_v1.6.exe
            r'(-v)([0-9]+\.[0-9]+(?:\.[0-9]+)?)',  # BOM_Checker-v1.6.exe
            r'(_)([0-9]+\.[0-9]+(?:\.[0-9]+)?)',    # BOM_Checker_1.6.exe
            r'(-)([0-9]+\.[0-9]+(?:\.[0-9]+)?)',    # BOM_Checker-1.6.exe
            r'( v)([0-9]+\.[0-9]+(?:\.[0-9]+)?)',   # BOM_Checker v1.6.exe
            r'( )([0-9]+\.[0-9]+(?:\.[0-9]+)?)'     # BOM_Checker 1.6.exe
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

    def _load_config(self):
        """加载统一配置文件"""
        config_file = self._get_config_path()

        # 默认配置
        config = {
            'header_mapping': {},
            'highlight_color': "橙色",
            'add_annotation': False,
            'last_save_format': 'xlsx'  # 添加默认保存格式设置
        }

        try:
            return load_section(
                "checker",
                config,
                legacy_filenames=("bom_checker_config.json",),
                legacy_validator=lambda data: (
                    "header_mapping" in data
                    or "highlight_color" in data
                    or "add_annotation" in data
                    or "last_save_format" in data
                ),
            )
        except Exception as e:
            print(f"加载统一配置出错: {str(e)}")
            return config

    def _save_config(self, config):
        """保存统一配置文件，增强可靠性"""
        config_file = self._get_config_path()

        try:
            save_section("checker", config)
            print(f"已保存配置到统一配置文件: {config_file}")

        except Exception as e:
            print(f"保存配置出错: {str(e)}")

    def setup_styles(self):
        """设置GUI样式"""
        # 设置主题颜色
        self.primary_color = "#4a86e8"
        self.secondary_color = "#f1f3f4"
        self.text_color = "#202124"
        self.success_color = "#34a853"
        self.warning_color = "#fbbc05"
        self.error_color = "#ea4335"
        self.info_color = "#4a86e8"  # 信息颜色，使用主色调

        # 高亮颜色设置
        self.color_var = tk.StringVar()
        self.color_choices = {
            "黄色": (1, 1, 0),
            "红色": (1, 0, 0),
            "绿色": (0, 1, 0),
            "蓝色": (0, 0, 1),
            "粉色": (1, 0.5, 0.5),
            "橙色": (1, 0.65, 0),
            "紫色": (0.5, 0, 0.5)
        }
        self.color_var.set("橙色")  # 默认选择橙色
        self.highlight_color = (1, 0.65, 0)  # 默认橙色 (RGB格式，值范围0-1)

        # 初始化颜色预览属性
        self.color_preview = None

        # 添加注解选项
        self.add_annotation_var = tk.BooleanVar(value=False)

        # 设置ttk样式
        self.style = ttk.Style()
        self.style.configure('TButton', font=('微软雅黑', 9))
        self.style.configure('TLabel', font=('微软雅黑', 9))
        self.style.configure('TCheckbutton', font=('微软雅黑', 9))
        self.style.configure('TRadiobutton', font=('微软雅黑', 9))

        # 设置窗口关闭事件处理
        self.master.protocol("WM_DELETE_WINDOW", self.on_closing)

        # 尝试设置图标
        try:
            self.master.iconbitmap("icon.ico")
        except:
            pass  # 如果图标不存在，忽略错误

    def create_widgets(self):
        # 创建菜单栏
        embedded_mode = getattr(self.master, 'embedded', False)
        if not embedded_mode:
            self.create_menu()

        # 主容器，使用更好的内边距
        main_container = ttk.Frame(self.master, padding=(20, 15, 20, 15))
        main_container.pack(fill='both', expand=True)

        # 顶部标题
        header_frame = ttk.Frame(main_container)
        if not embedded_mode:
            header_frame.pack(fill='x', pady=(0, 15))

        if not embedded_mode:
            ttk.Label(header_frame, text="BOM与原理图位号检查工具",
                    style='Header.TLabel').pack(side='left')

        if not embedded_mode:
            # 设置按钮
            self.settings_button = ttk.Button(header_frame, text="设置",
                                         command=self.show_settings)
            self.settings_button.pack(side='right', padx=5)

        # 文件选择区域 - 使用更好的布局
        if embedded_mode:
            file_title_row = ttk.Frame(main_container)
            file_title_row.pack(fill='x', pady=(0, 4))
            ttk.Label(file_title_row, text="文件选择", font=('微软雅黑', 10, 'bold')).pack(side='left')
            self.settings_button = ttk.Button(file_title_row, text="设置", command=self.show_settings)
            self.settings_button.pack(side='right', padx=5)
            file_frame = ttk.Frame(main_container, padding=(10, 5), relief='groove', borderwidth=1)
        else:
            file_frame = ttk.LabelFrame(main_container, text="文件选择", padding=(10, 5))
        file_frame.pack(fill='x', pady=(0, 15))

        # BOM文件选择
        bom_frame = ttk.Frame(file_frame)
        bom_frame.pack(fill='x', pady=5)

        ttk.Button(bom_frame, text="选择BOM文件",
                  command=self.select_bom, width=15).pack(side='left', padx=(0, 10))

        ttk.Button(bom_frame, text="清空",
                  command=self.clear_bom_file, width=8).pack(side='right', padx=(8, 0))

        self.bom_label = ttk.Label(bom_frame, text="未选择文件", style='FileInfo.TLabel')
        self.bom_label.pack(side='left', fill='x', expand=True)

        # PDF文件选择
        pdf_frame = ttk.Frame(file_frame)
        pdf_frame.pack(fill='x', pady=5)

        ttk.Button(pdf_frame, text="选择PDF原理图",
                  command=self.select_pdf, width=15).pack(side='left', padx=(0, 10))

        ttk.Button(pdf_frame, text="清空",
                  command=self.clear_pdf_file, width=8).pack(side='right', padx=(8, 0))

        self.pdf_label = ttk.Label(pdf_frame, text="未选择文件", style='FileInfo.TLabel')
        self.pdf_label.pack(side='left', fill='x', expand=True)

        # 进度显示和执行按钮
        progress_frame = ttk.LabelFrame(main_container, text="执行控制", padding=(10, 5))
        progress_frame.pack(fill='x', pady=(0, 15))

        # 保存进度框架的引用
        self.progress_frame = progress_frame

        # 进度条和百分比在一行
        progress_row = ttk.Frame(progress_frame)
        progress_row.pack(fill='x', pady=5)

        # 创建进度变量并设置初始值
        self.progress_var = tk.DoubleVar()
        self.progress_var.set(0)

        self.progress = ttk.Progressbar(progress_row, orient='horizontal', mode='determinate', variable=self.progress_var)
        self.progress.pack(fill='x', side='left', expand=True, padx=(0, 10))

        self.progress_label = ttk.Label(progress_row, text="0%", width=5)
        self.progress_label.pack(side='left')

        # 运行按钮
        button_row = ttk.Frame(progress_frame)
        button_row.pack(fill='x', pady=(5, 0))

        self.status_label = ttk.Label(button_row, text="就绪", foreground=self.success_color)
        self.status_label.pack(side='left')

        self.run_button = ttk.Button(button_row, text="开始检查",
                                  command=self.run_check,
                                  style='Primary.TButton')
        self.run_button.pack(side='right')

        # 结果展示区域 - 自定义标题栏
        result_frame = ttk.Frame(main_container)
        result_frame.pack(fill='both', expand=True)

        # 创建结果标题栏
        title_frame = ttk.Frame(result_frame)
        title_frame.pack(fill='x', side='top')
        title_frame.columnconfigure(0, weight=1)
        title_frame.columnconfigure(1, weight=0)
        title_frame.columnconfigure(2, weight=0)

        ttk.Label(title_frame, text="检查结果", font=('微软雅黑', 9, 'bold')).grid(
            row=0, column=0, sticky='w', padx=5, pady=(2, 4)
        )

        # 保存PDF按钮区域的容器引用，和保存控件保持在同一行
        self.pdf_buttons_frame = ttk.Frame(title_frame)
        self.pdf_buttons_frame.grid(row=0, column=1, sticky='e', padx=(5, 10), pady=(0, 4))
        ttk.Label(self.pdf_buttons_frame, text="PDF文件:").pack(side='left', padx=(0, 6))
        self.open_pdf_button = ttk.Button(self.pdf_buttons_frame, text="打开文件",
                                        command=self._open_output_pdf, width=9)
        self.open_pdf_button.pack(side='left', padx=(0, 6))
        self.open_pdf_folder_button = ttk.Button(self.pdf_buttons_frame, text="打开文件夹",
                                               command=self._open_output_folder, width=10)
        self.open_pdf_folder_button.pack(side='left')
        self._set_pdf_result_buttons_state(False)

        result_actions_frame = ttk.Frame(title_frame)
        result_actions_frame.grid(row=0, column=2, sticky='e', padx=5, pady=(0, 4))

        # 保存结果按钮
        self.save_results_button = ttk.Button(result_actions_frame, text="保存结果", command=self.save_results, width=10)
        self.save_results_button.pack(side='right')
        self.save_results_button.config(state='disabled')  # 初始状态为禁用

        # 添加保存格式选择
        # 使用已初始化的self.save_as_excel_var变量，不再重新创建
        save_format_frame = ttk.LabelFrame(result_actions_frame, text="保存格式")
        save_format_frame.pack(side='right', padx=(0, 10))

        # 创建单选按钮组
        ttk.Radiobutton(save_format_frame, text="TXT", variable=self.save_as_excel_var, value=False).pack(side='left', padx=5)
        ttk.Radiobutton(save_format_frame, text="Excel", variable=self.save_as_excel_var, value=True).pack(side='left', padx=5)

        # 结果内容区域
        content_frame = ttk.Frame(result_frame, relief='groove', borderwidth=1)
        content_frame.pack(fill='both', expand=True, padx=5, pady=(0, 5))

        # 结果文本框和滚动条
        result_container = ttk.Frame(content_frame)
        result_container.pack(fill='both', expand=True, padx=5, pady=5)

        # 使用更大的字体
        self.result_text = tk.Text(result_container, height=10, wrap='word',
                                font=('微软雅黑', 10))
        self.result_text.pack(side='left', fill='both', expand=True)

        # 配置文本标签样式
        self.result_text.tag_configure('header', foreground='#0066CC', font=('微软雅黑', 12, 'bold'))
        self.result_text.tag_configure('subheader', foreground='#006633', font=('微软雅黑', 11, 'bold'))
        self.result_text.tag_configure('warning', foreground='#CC3300', font=('微软雅黑', 10, 'bold'))
        self.result_text.tag_configure('success', foreground='#009900', font=('微软雅黑', 10, 'bold'))
        self.result_text.tag_configure('info', foreground='#333333', font=('微软雅黑', 10))
        self.result_text.tag_configure('emphasis', foreground='#0000FF', font=('微软雅黑', 10, 'bold'))

        scroll = ttk.Scrollbar(result_container, command=self.result_text.yview)
        scroll.pack(side='right', fill='y')
        self.result_text.config(yscrollcommand=scroll.set)

        # 保存结果框架的引用
        self.result_frame = result_frame
        self.title_frame = title_frame
        self.result_container = result_container

        # 设置初始说明文本
        self.result_text.insert('end', """欢迎使用BOM检查工具！

使用步骤：
1. 选择 BOM，预览工作表和列映射。
2. 确认位号范围及不贴装规则。无须核对原理图时可跳过 PDF。
3. 按需选择 PDF 和高亮颜色。
4. 点击“开始检查”。

不贴装物料单独列出，PDF 只核对应装位号。""", 'info')
        self.result_text.config(state='disabled')  # 初始设为只读

    def _invalidate_results(self):
        self.output_pdf_path = None
        self.current_results = None
        self._set_pdf_result_buttons_state(False)
        self.save_results_button.config(state="disabled")
        self._update_result_text("", True)

    def select_bom(self):
        if self.processing:
            return
        filepath = filedialog.askopenfilename(filetypes=FILE_TYPES)
        if filepath:
            from bom_toolbox_core.import_preview import choose_options
            try:
                options = choose_options(self.master, filepath, self.bom_header_mapping)
            except Exception as exc:
                messagebox.showerror("BOM 导入预览失败", str(exc), parent=self.master.winfo_toplevel())
                return
            if options is None:
                return
            self._invalidate_results()
            self._import_options = {os.path.abspath(filepath): options}
            self.bom_path = filepath
            self.bom_label.config(text=filepath)  # 显示完整路径
            self._update_status("已选择BOM文件", self.success_color)

    def clear_bom_file(self):
        if self.processing:
            return
        self._invalidate_results()
        self.bom_path = ""
        self._import_options = {}
        self.bom_label.config(text="未选择文件")
        self._update_status("已清空BOM文件", self.text_color)

    def show_help(self):
        help_window = tk.Toplevel(self.master)
        help_window.title("使用帮助")
        help_window.geometry("800x620")
        help_window.minsize(700, 550)

        # 先隐藏窗口，直到所有内容都加载完成
        help_window.withdraw()

        # 设置图标
        try:
            help_window.iconbitmap("BOM_Checker/icon.ico")
        except:
            pass  # 如果图标文件不存在，则忽略

        # 设置主窗口为模态，禁止操作主窗口
        help_window.transient(self.master)
        help_window.grab_set()

        # 添加滚动条和文本框
        help_container = ttk.Frame(help_window, padding=20)
        help_container.pack(fill='both', expand=True)

        # 标题区域
        header_frame = ttk.Frame(help_container)
        header_frame.pack(fill='x', pady=(0, 15))

        # 尝试加载并显示图标
        try:
            from PIL import Image, ImageTk
            icon_img = Image.open("BOM_Checker/icon.ico")
            icon_img = icon_img.resize((48, 48))  # 增大图标尺寸
            icon_photo = ImageTk.PhotoImage(icon_img)
            icon_label = ttk.Label(header_frame, image=icon_photo)
            icon_label.image = icon_photo  # 防止被垃圾回收
            icon_label.pack(side='left', padx=(0, 15))
        except:
            pass  # 如果加载失败，则不显示图标

        # 标题信息
        title_info = ttk.Frame(header_frame)
        title_info.pack(side='left', fill='y', expand=True)

        # 标题
        ttk.Label(title_info, text="BOM检查工具使用说明",
               font=('微软雅黑', 16, 'bold'),
               foreground=self.primary_color).pack(anchor='w')

        # 版本信息
        ttk.Label(header_frame, text="V1.8",
               font=('微软雅黑', 11, 'bold')).pack(side='right')

        # 分隔线
        separator = ttk.Separator(help_container, orient='horizontal')
        separator.pack(fill='x', pady=5)

        # 使用选项卡组织内容
        notebook = ttk.Notebook(help_container)
        notebook.pack(fill='both', expand=True, padx=5)

        # 设置选项卡样式
        style = ttk.Style()
        # 直接配置样式，不检查layout_names
        style.configure('TNotebook.Tab', padding=(10, 5), font=('微软雅黑', 10))

        # 快速入门选项卡
        quick_start_frame = ttk.Frame(notebook, padding=15)
        notebook.add(quick_start_frame, text=" 快速入门 ")

        # 详细说明选项卡
        detailed_frame = ttk.Frame(notebook, padding=15)
        notebook.add(detailed_frame, text=" 详细说明 ")

        # 常见问题选项卡
        faq_frame = ttk.Frame(notebook, padding=15)
        notebook.add(faq_frame, text=" 常见问题 ")

        # 更新说明选项卡
        update_frame = ttk.Frame(notebook, padding=15)
        notebook.add(update_frame, text=" 更新说明 ")

        # 快速入门内容
        quick_start_container = ttk.Frame(quick_start_frame)
        quick_start_container.pack(fill='both', expand=True)

        quick_start_text = tk.Text(quick_start_container, wrap=tk.WORD, font=('微软雅黑', 10),
                                highlightthickness=0, borderwidth=0)
        quick_start_text.pack(side='left', fill='both', expand=True)

        quick_scroll = ttk.Scrollbar(quick_start_container, command=quick_start_text.yview)
        quick_scroll.pack(side='right', fill='y')
        quick_start_text.config(yscrollcommand=quick_scroll.set)

        # 设置标签样式
        quick_start_text.tag_configure('title', font=('微软雅黑', 12, 'bold'), foreground=self.primary_color)
        quick_start_text.tag_configure('subtitle', font=('微软雅黑', 11, 'bold'))
        quick_start_text.tag_configure('normal', font=('微软雅黑', 10))
        quick_start_text.tag_configure('highlight', font=('微软雅黑', 10, 'bold'), foreground='#0066CC')

        quick_content = """✨ BOM检查工具 V1.8 ✨

🛠️ 核心功能
══════════════════════════════════════════
BOM检查工具是一款高效的PCB原理图校验解决方案，能够：
✅ 自动对比BOM与原理图中的元器件位号
✅ 高亮标注原理图中的所有位号
✅ 识别并处理替代料组关系
✅ 检测BOM数据一致性问题
✅ 生成详细的检查报告

🚀 快速上手
══════════════════════════════════════════
1️⃣ 准备文件
   • BOM表格 (Excel格式，包含位号列)
   • 原理图 (文本可选择的PDF格式，可选)

2️⃣ 基本操作
   • 【选择BOM文件】上传Excel文件
   • 【选择PDF原理图】上传PDF文件 (可选)
   • 【设置】调整高亮颜色和注解选项
   • 【开始检查】执行位号匹配/BOM检查

3️⃣ 检查结果
   • 查看BOM验证结果和详细信息
   • 生成标注好的PDF输出文件
   • 一键打开结果文件或所在文件夹

🔍 高级提示
══════════════════════════════════════════
💡 能够自动识别替代料组关系
💡 支持BOM表头自定义映射
💡 BOM验证功能可检测多种数据问题
💡 可仅验证BOM，无需提供PDF文件
"""

        quick_start_text.insert(tk.END, quick_content)
        quick_start_text.config(state=tk.DISABLED)  # 设置为只读模式

        # 详细说明内容
        detailed_container = ttk.Frame(detailed_frame)
        detailed_container.pack(fill='both', expand=True)

        detailed_text = tk.Text(detailed_container, wrap=tk.WORD, font=('微软雅黑', 10),
                              highlightthickness=0, borderwidth=0)
        detailed_text.pack(side='left', fill='both', expand=True)

        detailed_scroll = ttk.Scrollbar(detailed_container, command=detailed_text.yview)
        detailed_scroll.pack(side='right', fill='y')
        detailed_text.config(yscrollcommand=detailed_scroll.set)

        # 设置标签样式
        detailed_text.tag_configure('title', font=('微软雅黑', 12, 'bold'), foreground=self.primary_color)
        detailed_text.tag_configure('subtitle', font=('微软雅黑', 11, 'bold'))
        detailed_text.tag_configure('normal', font=('微软雅黑', 10))
        detailed_text.tag_configure('highlight', font=('微软雅黑', 10, 'bold'), foreground='#0066CC')

        detailed_content = """✨ BOM检查工具 ✨
开发者：小航
════════════════════════════════════════

📁 文件规范与数据要求
────────────────────────────────────────

【BOM文件要求】
• 格式：支持 .xlsx、.xls、.xlsm、.csv 和 .tsv
• 必需列：位号列（Reference Designator）
• 推荐列：料号、厂商料号、数量、描述
• 数据处理：
  ▶ 自动识别表头位置（可跳过项目信息行）
  ▶ 自动处理多位号格式（支持逗号、分号、空格分隔）
  ▶ 智能识别替代料组关系（通过料号项编号）

【原理图要求】
• 格式：仅支持PDF文件
• 文本层：需包含可选择文本的PDF（非图像扫描版）
• 质量：从EDA软件直接导出的PDF效果最佳

────────────────────────────────────────
🛠️ 功能详解
────────────────────────────────────────

1️⃣ BOM数据验证（新增功能）
   • 自动检测替代料组关系
   • 识别重复位号和重复料号
   • 检查位号数量与标称数量是否一致
   • 处理同一替代料组内的位号分配
   • 支持仅BOM检查模式，无需PDF文件

2️⃣ PDF处理增强
   • 智能匹配算法支持多种位号格式
   • 可选添加物料注解（料号、描述等）
   • 生成带标记的PDF便于审阅

3️⃣ 表头映射管理
   • 自定义BOM表头识别规则
   • 记住并应用表头映射设置
   • 支持批量添加表头关键字
   • 灵活应用于各种BOM格式

────────────────────────────────────────
⚙️ 性能优化
────────────────────────────────────────

⚡ 内存使用：优化大型PDF文件处理
⚡ 用户界面：处理过程中保持界面响应
⚡ 结果展示：优化报告格式，提高可读性
"""

        detailed_text.insert(tk.END, detailed_content)
        detailed_text.config(state=tk.DISABLED)  # 设置为只读模式

        # 常见问题内容
        faq_container = ttk.Frame(faq_frame)
        faq_container.pack(fill='both', expand=True)

        faq_text = tk.Text(faq_container, wrap=tk.WORD, font=('微软雅黑', 10),
                         highlightthickness=0, borderwidth=0)
        faq_text.pack(side='left', fill='both', expand=True)

        faq_scroll = ttk.Scrollbar(faq_container, command=faq_text.yview)
        faq_scroll.pack(side='right', fill='y')
        faq_text.config(yscrollcommand=faq_scroll.set)

        # 设置标签样式
        faq_text.tag_configure('title', font=('微软雅黑', 12, 'bold'), foreground=self.primary_color)
        faq_text.tag_configure('subtitle', font=('微软雅黑', 11, 'bold'))
        faq_text.tag_configure('normal', font=('微软雅黑', 10))
        faq_text.tag_configure('highlight', font=('微软雅黑', 10, 'bold'), foreground='#0066CC')

        faq_content = """⚠️ 常见问题与解答
════════════════════════════════════════

❓ BOM验证提示大量重复位号，但实际无重复
────────────────────────────────────────
✅ 可能是替代料组识别问题。替代料使用相同位号是正常的，系统会自动识别替代料
   关系。如果料号编号格式为"基础编号.子编号"（如"1.1"、"1.2"），
   系统会将其视为替代料组。

❓ PDF中大量位号未找到或高亮显示偏移
────────────────────────────────────────
✅ 常见原因：
   • PDF不是文本可选择版本，而是扫描图像
   • 导出PDF时启用了字体替代选项，导致文本层偏移
   • 原理图使用了特殊字体，影响文本识别

   解决方案：从EDA软件重新导出PDF，禁用字体替代选项。

❓ 如何处理分块位号（如U1A/U1B/U1C）？
────────────────────────────────────────
✅ 系统可以识别多种格式的分块位号：
   • 正常连写形式：U1A, U1B, U1C
   • 如BOM中只有U1，但原理图有U1A/U1B，建议在BOM中也使用分块形式。

❓ 位号注解功能使用技巧？
────────────────────────────────────────
✅ 位号注解默认隐藏，在PDF阅读器中点击高亮区域可显示。注解包含：
   • 位号、料号、描述
   • 厂商料号、制造商（如有）
   • 在"设置"中可开启/关闭此功能

❓ BOM表头无法自动识别怎么办？
────────────────────────────────────────
✅ 使用表头映射功能：
   1. 点击"设置" → "编辑BOM表头映射"
   2. 添加您使用的表头关键字
   3. 保存设置后再次运行检查
   系统会记住您的设置，下次自动应用。

❓ 如何最大化提升处理速度？
────────────────────────────────────────
✅ 对于大型PDF文件处理：
   • 确保计算机有足够内存（建议8GB以上）
   • 关闭其他内存密集型应用
   • 性能优先的环境下，可以禁用注解功能

❓ 如何使用仅BOM检查模式？
────────────────────────────────────────
✅ 如果您只需要验证BOM数据而不需检查与原理图的一致性：
   1. 只选择BOM文件，不选择PDF文件
   2. 点击"开始检查"按钮
   3. 系统将自动进入仅BOM检查模式
   4. 检查结果将包含物料清单验证信息，如：
      • 重复料号/厂商料号警告
      • 替代料组识别结果
      • 位号数量与标称不符的警告

════════════════════════════════════════
📞 技术支持：微信 XiaoHang_Sky
"""


        faq_text.insert(tk.END, faq_content)
        faq_text.config(state=tk.DISABLED)  # 设置为只读模式

        # 更新说明内容
        update_container = ttk.Frame(update_frame)
        update_container.pack(fill='both', expand=True)

        update_text = tk.Text(update_container, wrap=tk.WORD, font=('微软雅黑', 10),
                            highlightthickness=0, borderwidth=0)
        update_text.pack(side='left', fill='both', expand=True)

        update_scroll = ttk.Scrollbar(update_container, command=update_text.yview)
        update_scroll.pack(side='right', fill='y')
        update_text.config(yscrollcommand=update_scroll.set)

        # 设置标签样式
        update_text.tag_configure('title', font=('微软雅黑', 12, 'bold'), foreground=self.primary_color)
        update_text.tag_configure('subtitle', font=('微软雅黑', 11, 'bold'))
        update_text.tag_configure('normal', font=('微软雅黑', 10))
        update_text.tag_configure('highlight', font=('微软雅黑', 10, 'bold'), foreground='#0066CC')

        update_content = """✨ BOM检查工具功能更新历史 ✨
════════════════════════════════════════
▶ 版本 V1.8 ◀
发布日期：2025年5月27日

🐞 问题修复
• 优化当位号间隔用中文逗号时，无法正确计算位号数量的问题。
• 优化检查位号数量失效的问题
• 优化厂商物料重复检测失效的问题
────────────────────────────────────────

"""

        update_text.insert(tk.END, update_content)
        update_text.config(state=tk.DISABLED)  # 设置为只读模式

        # 底部按钮区域 - 使用更现代的设计
        button_container = ttk.Frame(help_container)
        button_container.pack(pady=(15, 0))

        # 添加阴影效果的按钮样式
        style = ttk.Style()
        # 直接配置样式，不检查theme_names
        style.configure('AccentButton.TButton',
                      font=('微软雅黑', 10, 'bold'),
                      background=self.primary_color,
                      foreground='white')

        close_btn = ttk.Button(button_container, text="关闭",
                             command=help_window.destroy,
                             style='Primary.TButton',
                             width=10)
        close_btn.pack(pady=5)

        # 居中窗口
        help_window.update_idletasks()
        width = help_window.winfo_width()
        height = help_window.winfo_height()
        x = (help_window.winfo_screenwidth() // 2) - (width // 2)
        y = (help_window.winfo_screenheight() // 2) - (height // 2)
        help_window.geometry(f"+{x}+{y}")

        # 打开时默认选中第一个选项卡
        notebook.select(0)

        # 所有内容加载完成后，显示窗口
        help_window.deiconify()

    # 统计功能已移除

    def select_pdf(self):
        if self.processing:
            return
        filepath = filedialog.askopenfilename(filetypes=[("PDF文件", "*.pdf")])
        if filepath:
            self._invalidate_results()
            self.pdf_path = filepath
            self.pdf_label.config(text=filepath)  # 显示完整路径
            self._update_status("已选择PDF文件", self.success_color)

    def clear_pdf_file(self):
        if self.processing:
            return
        self._invalidate_results()
        self.pdf_path = ""
        self.pdf_label.config(text="未选择文件")
        self._set_pdf_result_buttons_state(False)
        self._update_status("已清空PDF文件", self.text_color)

    def _set_pdf_result_buttons_state(self, enabled):
        state = 'normal' if enabled else 'disabled'
        for button_name in ('open_pdf_button', 'open_pdf_folder_button'):
            if hasattr(self, button_name):
                getattr(self, button_name).config(state=state)

    def parse_bom(self):
        """解析BOM文件，提取位号信息"""

        # 检查路径是否有效
        if not self.bom_path or not os.path.exists(self.bom_path):
            self._show_error("请先选择有效的BOM文件")
            return False

        # 先显示正在解析的消息
        self._update_result_text("正在解析BOM文件...\n", True)

        # 尝试解析BOM文件
        try:
            # 记录开始时间
            t0 = time.time()

            # 状态更新
            self._update_status("解析BOM文件...")

            options = getattr(self, "_import_options", {}).get(os.path.abspath(self.bom_path))
            table = read_table(self.bom_path, self.bom_header_mapping, manual=True, options=options)
            self._update_result_text(f"已识别{table.location}\n", False, 'info')
            names = {"pn": "PN", "reference": "Reference", "item": "Item", "quantity": "Quantity",
                     "mfr_pn": "MfrPN", "description": "Description", "manufacturer": "Manufacturer"}
            for key in ("pn", "reference"):
                if key in table.columns:
                    continue
                candidates = [c for c in table.data if c not in table.columns.values()]
                if not candidates:
                    raise ValueError(f"{table.location} 缺少 {names[key]} 列，请检查表头映射。")
                selected, remember = self.ask_user_for_column(candidates, key)
                if not selected:
                    self._update_status("已取消列选择")
                    return False
                table.columns[key] = selected
                if remember:
                    self.bom_header_mapping.setdefault(key, []).insert(0, selected)
                    self.save_header_mapping()
            self.original_columns = {name: table.columns[k] for k, name in names.items() if k in table.columns}
            self.bom_location = table.location
            # 只将确认的列用于检查。忽略的列即使同名也不能覆盖用户选择。
            selected_data = table.data.loc[:, list(self.original_columns.values())]
            df = standardize(replace(table, data=selected_data), names)

            # 验证BOM数据
            self.validation_results, self.ref_list = self._validate_bom_data(df)

            # 保存处理后的DataFrame和位号到料号的映射
            self.bom_df = df

            # 更新解析状态
            parsing_time = time.time() - t0
            self._update_status(f"BOM解析完成，用时 {parsing_time:.2f}秒")

            # 保存解析结果
            self._update_result_text(f"✓ BOM解析完成，处理了 {len(df)} 行数据，用时 {parsing_time:.2f}秒\n", False, 'success')
            self._update_result_text(f"  提取到 {len(self.ref_list)} 个唯一位号\n", False, 'info')

            # 显示验证结果
            self._display_validation_results(self.validation_results)

            return True

        except Exception as e:
            error_msg = str(e)
            self._show_error(f"解析BOM文件时出错: {error_msg}")
            # 记录详细错误到日志
            logging.error(f"解析BOM出错: {error_msg}", exc_info=True)
            return False

    @staticmethod
    def _bom_records(frame):
        """检查、PDF 使用同一源行与贴装状态，避免空行或重复表头造成错位。"""
        source_rows = frame.attrs.get("source_rows")
        dnp = set(frame.attrs.get("dnp_rows", ()))
        if source_rows is None or len(source_rows) != len(frame):
            if dnp:
                raise ValueError("不贴装行与原始行号未对齐，请重新导入。")
            source_rows = range(2, len(frame) + 2)
        if dnp and not dnp.issubset(source_rows):
            raise ValueError("未找到指定的不贴装行，请重新导入。")
        for line, row in zip(source_rows, frame.fillna("").to_dict("records")):
            yield line, row, line in dnp

    def _validate_bom_data(self, bom_data):
        """按源行核对数量与位号。替代关系只对同一位号的实际出现行生效。"""

        checks = {
            "duplicate_pns": [], "duplicate_mfrpns": [], "duplicate_mfrpns_detailed": [],
            "duplicate_refs": [], "quantity_mismatch": [], "invalid_quantity": [],
            "missing_pn": [], "missing_reference": [], "alternative_parts": {},
            "has_quantity": "Quantity" in bom_data, "issues": {},
            "dnp_rows": [], "all_dnp": False,
        }
        by_pn, by_mfr, by_ref = defaultdict(list), defaultdict(list), defaultdict(list)
        base_groups = defaultdict(list)

        def issue(title, records, target, detail):
            # UI、TXT 和 Excel 共用问题明细，保留源行，避免展示上限影响导出。
            lines = "、".join(dict.fromkeys(str(rec["line"]) for rec in records))
            items = "、".join(dict.fromkeys(rec["item"] for rec in records if rec["item"]))
            checks["issues"].setdefault(title, []).append((lines, items, target, detail))

        for line, row, dnp in self._bom_records(bom_data):
            pn = str(row.get("PN", "")).strip()
            item = str(row.get("Item", "")).strip()
            mfr = str(row.get("MfrPN", "")).strip()
            refs = split_refs(row.get("Reference", ""))
            qty = str(row.get("Quantity", "")).strip()
            rec = dict(line=line, pn=pn, item=item, refs=refs, quantity=qty)
            if not pn:
                checks["missing_pn"].append(rec)
                issue("缺少料号", [rec], "、".join(refs), "请补全料号")
            if not refs:
                checks["missing_reference"].append(rec)
                if dnp:
                    issue("不贴装物料缺少位号", [rec], pn, "请核实不贴装的位号")
                else:
                    issue("无位号物料待复核", [rec], pn, f"原数量 {qty or '空'}，请确认是否为辅料或漏填位号")
            if dnp:
                checks["dnp_rows"].append(rec)
                continue
            if pn:
                by_pn[pn].append(rec)
            if mfr.casefold() not in {"", "none", "nan", "-", "n/a"}:
                by_mfr[mfr].append(rec)
            for ref in refs:
                by_ref[ref].append(rec)

            match = re.fullmatch(r"([0-9]+)\.([0-9]+)", item)
            if match and pn:
                rec["base"], rec["sub"] = match.groups()
                base_groups[rec["base"]].append(rec)

            if checks["has_quantity"]:
                # 比较十进制值，不把 1.9 截成 1，也不将非有限值传给 int。
                try:
                    number = Decimal(qty) if "_" not in qty else Decimal("NaN")
                except InvalidOperation:
                    number = Decimal("NaN")
                if not number.is_finite() or number <= 0 or (refs and number != number.to_integral_value()):
                    checks["invalid_quantity"].append(rec)
                    need = "正整数" if refs else "正数"
                    issue("数量异常", [rec], pn, f"原数量 {qty or '空'}，请核实，预期为{need}")
                elif refs and number != len(set(refs)):
                    count = len(set(refs))
                    expected = int(number) if number.adjusted() < 16 else qty
                    checks["quantity_mismatch"].append(dict(rec, expected=expected, actual=count))
                    issue("位号数量不匹配", [rec], pn, f"BOM中数量 {qty}，唯一位号数 {count}")

        def valid_group(records):
            # 不能用 PN 回查最后一个 Item。同一行内重复、相同子项或混入普通行都不豁免。
            if len(records) < 2 or not all("base" in rec for rec in records):
                return False
            return (len({rec["base"] for rec in records}) == 1 and
                    len({rec["sub"] for rec in records}) == len(records) and
                    len({rec["pn"] for rec in records}) == len(records))

        checks["all_dnp"] = bool(checks["dnp_rows"]) and len(checks["dnp_rows"]) == len(bom_data)
        checks["alternative_parts"] = {
            base: [rec["item"] for rec in records]
            for base, records in base_groups.items() if valid_group(records)
        }
        self.pn_to_item_map = {pn: records[0]["item"] for pn, records in by_pn.items()}
        for pn, records in by_pn.items():
            if len(records) > 1:
                checks["duplicate_pns"].append(pn)
                issue("重复料号", records, pn, f"出现 {len(records)} 次")
        for mfr, records in by_mfr.items():
            if len(records) < 2:
                continue
            alt = valid_group(records)
            pns = list(dict.fromkeys(rec["pn"] or "未填料号" for rec in records))
            checks["duplicate_mfrpns"].append(mfr)
            checks["duplicate_mfrpns_detailed"].append({
                "mfrpn": mfr, "count": len(records), "related_pns": pns,
                "related_items": [rec["item"] for rec in records],
                "related_refs": sorted({ref for rec in records for ref in rec["refs"]}),
                "is_alternative": alt,
            })
            issue("重复厂商料号", records, mfr, ("同组替代料 " if alt else "涉及料号 ") + "、".join(pns))
        for ref, records in by_ref.items():
            if len(records) < 2 or valid_group(records):
                continue
            pns = list(dict.fromkeys(rec["pn"] or "未填料号" for rec in records))
            checks["duplicate_refs"].append({
                "ref": ref, "pns": pns, "pn": pns[0], "count": len(records), "same_part": len(pns) == 1,
                "items": [rec["item"] for rec in records], "rows": [rec["line"] for rec in records],
            })
            issue("重复位号", records, ref, f"出现 {len(records)} 次，涉及料号 {'、'.join(pns)}")
        return checks, list(by_ref)

    @staticmethod
    def _validation_notice(checks):
        if checks["all_dnp"]:
            return "全部物料均不贴装，已跳过装配数量及应装位号核对。"
        if not checks["has_quantity"]:
            return "未识别数量列，未核对数量。"
        if not checks["issues"]:
            return "应装物料检查通过，未发现问题" if checks["dnp_rows"] else "BOM验证通过，未发现问题"
        return ""

    @classmethod
    def _validation_text(cls, checks):
        lines = []
        notice = cls._validation_notice(checks)
        if notice:
            lines.append(notice)
        if checks["dnp_rows"]:
            lines.append(f"不贴装物料（{len(checks['dnp_rows'])} 行，不计入应装数量及 PDF 核对）")
            for rec in checks["dnp_rows"]:
                item = f"，Item {rec['item']}" if rec["item"] else ""
                lines.append(f"  第 {rec['line']} 行{item}  料号 {rec['pn'] or '空'}  "
                             f"位号 {','.join(rec['refs']) or '空'}  原数量 {rec['quantity'] or '空'}")
        for title, issues in checks["issues"].items():
            lines.append(f"{title}（{len(issues)} 项）")
            for rows, items, target, detail in issues:
                item = f"，Item {items}" if items else ""
                lines.append(f"  第 {rows} 行{item}  {target}  {detail}")
        return "\n".join(lines) + "\n"

    def _display_validation_results(self, validation_results):
        self.message_queue.put(("text", self._validation_text(validation_results), False))

    def _run_in_thread(self):
        """优化的后台处理线程，支持BOM数据验证和替代料处理"""
        total_start_time = time.time()
        stats = {}

        try:
            import traceback

            # 输出开始信息、当前时间和内存使用
            print(f"\n====== 开始处理 ======")
            print(f"时间: {time.strftime('%Y-%m-%d %H:%M:%S', time.localtime())}")

            # 记录当前进程的内存使用情况
            try:
                if psutil:
                    process = psutil.Process(os.getpid())
                    memory_info = process.memory_info()
                    print(f"内存使用: {memory_info.rss / 1024 / 1024:.2f} MB")
            except Exception as e:
                print(f"获取内存信息出错: {str(e)}")

            self.processing = True

            # 将UI更新任务放入队列
            self.message_queue.put(("status", "正在处理中...", self.primary_color))

            # 计时：BOM解析开始
            bom_start_time = time.time()
            parse_success = self.parse_bom()  # 现在返回布尔值表示成功或失败
            # 计时：BOM解析结束
            bom_end_time = time.time()
            stats['bom_time'] = bom_end_time - bom_start_time

            if not parse_success:
                return
            # 使用self.ref_list代替之前的ref_designators
            ref_designators = self.ref_list

            # 检查是否存在PDF文件
            if not self.pdf_path or not ref_designators:
                # 无位号时仍可查看、导出完整的异常和辅料明细。
                self.message_queue.put(("text", "【仅BOM检查模式】\n", False))
                self.message_queue.put(("text", f"从BOM中提取了 {len(ref_designators)} 个唯一位号\n", False))

                # 计时：总处理结束
                total_end_time = time.time()
                stats['total_time'] = total_end_time - total_start_time

                # 创建一个仅包含BOM分析结果的字典
                result = {
                    'total_refs': len(ref_designators),
                    'found_refs': [],
                    'not_found_refs': [],
                    'bom_time': stats['bom_time'],
                    'total_time': stats['total_time'],
                    'mode': 'bom_only',
                    'pdf_skipped': bool(self.pdf_path and not ref_designators)
                }

                # 输出统计信息
                print(f"\n====== 仅BOM处理完成 ======")
                print(f"BOM解析时间: {stats['bom_time']:.2f}秒")
                print(f"总处理时间: {stats['total_time']:.2f}秒")

                # 显示结果
                self.message_queue.put(("show_results", result))
                return

            # 执行PDF处理
            pdf_start_time = time.time()

            # 使用单独进程处理PDF
            try:
                result = self.process_pdf(ref_designators)
                if result.get("error"):
                    self.message_queue.put(("show_error", result["error"]))
                    return
                # 计时：PDF处理结束
                pdf_end_time = time.time()
                stats['pdf_time'] = pdf_end_time - pdf_start_time

                # 计时：总处理结束 - 移到这里确保在PDF处理后计算
                total_end_time = time.time()
                stats['total_time'] = total_end_time - total_start_time

                # 输出统计信息
                print(f"\n====== 处理完成 ======")
                print(f"BOM解析时间: {stats['bom_time']:.2f}秒")
                print(f"PDF处理时间: {stats['pdf_time']:.2f}秒")
                print(f"总处理时间: {stats['total_time']:.2f}秒")

                # 如果成功处理，保存输出PDF路径
                if 'output_pdf' in result and result['output_pdf']:
                    self.output_pdf_path = result['output_pdf']

                # 添加时间统计到结果字典
                for k, v in stats.items():
                    result[k] = v

                # 显示结果
                self.message_queue.put(("show_results", result))
            except Exception as e:
                # 处理PDF过程中的错误
                error_msg = f"PDF处理错误: {str(e)}"
                print(error_msg)
                traceback.print_exc()
                # 将错误信息发送到主线程进行处理
                # 在主线程中会调用_show_error方法，该方法会将错误信息转换为中文
                self.message_queue.put(("show_error", error_msg))

        except Exception as e:
            # 捕获所有异常
            error_msg = f"处理过程发生异常: {str(e)}"
            print(error_msg)
            traceback.print_exc()
            # 将错误信息发送到主线程进行处理
            # 在主线程中会调用_show_error方法，该方法会将错误信息转换为中文
            self.message_queue.put(("show_error", error_msg))

        finally:
            # 恢复界面状态
            self.message_queue.put(("update_button", {"state": 'normal'}))
            self.processing = False

    def _update_result_text(self, text, clear=False, tag=None):
        """更新结果文本框，使用after方法确保在主线程中执行UI更新"""
        # 使用after(0...)确保UI更新在主线程的空闲时间执行，避免阻塞
        # 使用lambda避免在调用时就执行函数
        self.master.after(0, lambda t=text, c=clear, tg=tag: self._do_update_result_text(t, c, tg))

    def _do_update_result_text(self, text, clear=False, tag=None):
        """实际执行文本更新的函数"""
        try:
            self.result_text.config(state='normal')
            if clear:
                self.result_text.delete(1.0, 'end')
            # 如果指定了标签，则应用该标签
            if tag:
                self.result_text.insert('end', text, tag)
            else:
                self.result_text.insert('end', text)
            self.result_text.see('1.0')  # 滚动到顶部
            self.result_text.config(state='disabled')
        except Exception as e:
            print(f"更新结果文本出错: {str(e)}")

    def _show_results(self, results):
        """显示处理结果"""
        if 'error' in results and results['error']:
            # 显示错误信息
            self._show_error(results['error'])
            return

        # 获取统计数据
        stats = {}
        for key in ['bom_time', 'pdf_time', 'total_time']:
            stats[key] = results.get(key, 0)

        # 计算时间
        pdf_minutes = int(stats.get('pdf_time', 0) / 60)
        pdf_seconds = stats.get('pdf_time', 0) % 60
        total_minutes = int(stats.get('total_time', 0) / 60)
        total_seconds = stats.get('total_time', 0) % 60
        bom_seconds = int(stats.get('bom_time', 0))
        bom_ms = int((stats.get('bom_time', 0) - bom_seconds) * 1000)

        # 保存输出PDF路径
        if 'output_pdf' in results and results['output_pdf']:
            self.output_pdf_path = results['output_pdf']

        # 检查是否为仅BOM检查模式
        is_bom_only_mode = results.get('mode') == 'bom_only'
        has_output_pdf = (
            not is_bom_only_mode
            and hasattr(self, 'output_pdf_path')
            and self.output_pdf_path
            and os.path.exists(self.output_pdf_path)
        )
        self._set_pdf_result_buttons_state(has_output_pdf)

        # 清空之前的所有文本
        self._update_result_text("", True)

        # ===== 1. 标题和总结部分 =====
        header = (
            f"{'='*50}\n"
        )

        if is_bom_only_mode:
            header += f"📋  BOM检查结果报告 (仅BOM模式)\n"
        else:
            header += f"📋  BOM检查结果报告\n"

        header += f"{'='*50}\n\n"
        self._update_result_text(header, False, 'header')

        # ===== 2. 基本统计部分 =====
        stats_header = f"【基本统计】\n{'-'*30}\n"
        self._update_result_text(stats_header, False, 'subheader')

        # 根据模式显示不同的基本统计信息
        checks = self.validation_results
        ref_title = "应装位号总数" if checks["dnp_rows"] else "BOM中位号总数"
        if is_bom_only_mode:
            basic_stats = (
                f"• {ref_title}: {results['total_refs']}\n\n"
            )
        else:
            found_percent = int((results['found'] / results['total']) * 100) if results['total'] > 0 else 0

            basic_stats = (
                f"• {ref_title}: {results['total']}\n"
                f"• 在PDF中找到: {results['found']} ({found_percent}%)\n"
                + (f"• 待核实位号: {len(results['pending'])}\n\n" if results.get("failed_pages")
                   else f"• 在PDF中未找到: {len(results['not_found'])}\n\n")
            )

        self._update_result_text(basic_stats, False, 'info')

        has_validation_issues = bool(checks["issues"]) or not checks["has_quantity"] or checks["all_dnp"]
        location = getattr(self, "bom_location", "")
        self._update_result_text(f"【BOM验证结果】 {location}\n{'-'*30}\n", False, 'subheader')
        self._update_result_text(self._validation_text(checks), False,
                                 'warning' if has_validation_issues else 'success')
        if results.get("pdf_skipped"):
            self._update_result_text("没有应装位号，已跳过 PDF 核对。\n", False, "warning")
        if results.get("failed_pages"):
            pages = "、".join(str(p) for p in results["failed_pages"])
            pending = "、".join(results["pending"]) or "无"
            self._update_result_text(f"PDF 核对不完整，第 {pages} 页处理失败。\n待核实位号  {pending}\n",
                                     False, "warning")

        # ===== 4. 未找到的位号部分 =====
        if not is_bom_only_mode and results['not_found']:
            not_found_header = f"【未找到的位号】\n{'-'*30}\n"
            self._update_result_text(not_found_header, False, 'subheader')

            # 每行最多显示8个位号，提高可读性
            not_found_refs = results['not_found']
            MAX_REFS_PER_LINE = 8
            display_refs = not_found_refs
            self._update_result_text(f"未找到的位号 (共 {len(not_found_refs)} 个)\n", False, 'info')

            # 分组显示位号
            for i in range(0, len(display_refs), MAX_REFS_PER_LINE):
                chunk = display_refs[i:i+MAX_REFS_PER_LINE]
                self._update_result_text(", ".join(chunk) + "\n", False, 'info')

            # 如果未匹配的位号很多，添加提示
            if len(not_found_refs) > 50:
                self._update_result_text("\n⚠️ 提示: 未匹配位号数量较多，请检查:\n", False, 'warning')
                self._update_result_text("1. PDF文件是否为文本可选择格式（非扫描版）\n", False, 'info')
                self._update_result_text("2. BOM中位号格式是否与原理图一致\n", False, 'info')
                self._update_result_text("3. 原理图中是否使用了特殊字体\n\n", False, 'info')

            self._update_result_text("\n", False, 'info')

        # ===== 5. 性能统计部分 =====
        performance_header = f"【性能统计】\n{'-'*30}\n"
        self._update_result_text(performance_header, False, 'subheader')

        # 根据模式显示不同的性能统计
        if is_bom_only_mode:
            time_stats = (
                f"• BOM解析耗时: {bom_seconds}.{bom_ms:03d}秒\n"
                f"• 总处理耗时: {int(total_minutes)}分{int(total_seconds)}秒\n"
            )
        else:
            time_stats = (
                f"• BOM解析耗时: {bom_seconds}.{bom_ms:03d}秒\n"
                f"• PDF处理耗时: {int(pdf_minutes)}分{int(pdf_seconds)}秒\n"
                f"• 总处理耗时: {int(total_minutes)}分{int(total_seconds)}秒\n"
            )

            # 添加输出文件信息
            if self.output_pdf_path:
                time_stats += f"\n标注后的原理图已保存为:\n{self.output_pdf_path}\n"

        self._update_result_text(time_stats, False, 'info')

        # 更新状态栏
        if checks["all_dnp"]:
            self._update_status("全部物料均不贴装，已跳过应装核对", self.warning_color)
        elif results.get("failed_pages") or results.get("pdf_skipped"):
            self._update_status("PDF 核对不完整，请复核报告", self.warning_color)
        elif has_validation_issues:
            self._update_status("BOM 检查有待复核项，请查看报告", self.warning_color)
        elif not is_bom_only_mode and results.get('found') == results.get('total'):
            self._update_status("检查完成！所有位号已找到", self.success_color)
        elif is_bom_only_mode:
            self._update_status("BOM检查完成！", self.success_color)
        else:
            missing_count = len(results.get('not_found', []))
            self._update_status(f"检查完成！{missing_count} 个位号未找到", self.warning_color)

        # 启用保存结果按钮
        self.save_results_button.config(state='normal')

        # 保存当前结果以供导出使用
        self.current_results = results
        # 添加模式标记，便于导出时判断
        self.current_results['mode'] = 'bom_only' if is_bom_only_mode else 'full'

    def _open_output_pdf(self):
        """打开生成的PDF文件"""
        if hasattr(self, 'output_pdf_path') and os.path.exists(self.output_pdf_path):
            try:
                import subprocess
                import platform

                if platform.system() == 'Windows':
                    os.startfile(self.output_pdf_path)
                elif platform.system() == 'Darwin':  # macOS
                    subprocess.call(('open', self.output_pdf_path))
                else:  # Linux
                    subprocess.call(('xdg-open', self.output_pdf_path))

                self._update_status(f"已打开文件: {os.path.basename(self.output_pdf_path)}")
            except Exception as e:
                self._update_status(f"无法打开文件: {str(e)}", "red")
        else:
            self._update_status("找不到输出文件", "red")

    def _open_output_folder(self):
        """打开包含生成的PDF文件的文件夹"""
        if hasattr(self, 'output_pdf_path') and os.path.exists(self.output_pdf_path):
            folder_path = os.path.dirname(self.output_pdf_path)
            try:
                import subprocess
                import platform

                if platform.system() == 'Windows':
                    os.startfile(folder_path)
                elif platform.system() == 'Darwin':  # macOS
                    subprocess.call(('open', folder_path))
                else:  # Linux
                    subprocess.call(('xdg-open', folder_path))

                self._update_status(f"已打开文件夹: {folder_path}")
            except Exception as e:
                self._update_status(f"无法打开文件夹: {str(e)}", "red")
        else:
            self._update_status("找不到输出文件夹", "red")

    def _excel_rows(self):
        """与文本报告共用检查明细，数值、位号和源行均可追溯。"""
        result = self.current_results
        yield "标题", "BOM检查结果报告"
        yield "分类标题", "基本信息"
        yield "列标题", "检查项目", "数值"
        checks = self.validation_results
        ref_title = "应装位号总数" if checks["dnp_rows"] else "BOM中位号总数"
        yield "数据", ref_title, result.get("total_refs", result.get("total", 0))
        if result.get("mode") != "bom_only":
            yield "数据", "在PDF中找到", result["found"]
            if result.get("failed_pages"):
                yield "数据", "待核实位号", len(result["pending"])
            else:
                yield "数据", "在PDF中未找到", len(result["not_found"])
        if getattr(self, "bom_location", ""):
            yield "分类标题", self.bom_location
        notice = self._validation_notice(checks)
        if notice:
            yield "分类标题", notice
        if checks["dnp_rows"]:
            yield "分类标题", f"不贴装物料（{len(checks['dnp_rows'])} 行，不计入应装数量及 PDF 核对）"
            yield "列标题", "原始行号 / Item", "料号", "位号", "原数量"
            for rec in checks["dnp_rows"]:
                item = f" / {rec['item']}" if rec["item"] else ""
                yield ("数据", f"第 {rec['line']} 行{item}", rec["pn"] or "空",
                       ",".join(rec["refs"]) or "空", rec["quantity"] or "空")
        for title, issues in checks["issues"].items():
            yield "分类标题", title
            yield "列标题", "原始行号", "Item", "料号或位号", "检查说明"
            for record in issues:
                yield "数据", *record
        if result.get("pdf_skipped"):
            yield "分类标题", "没有应装位号，已跳过 PDF 核对。"
        if result.get("failed_pages"):
            yield "分类标题", "PDF 核对不完整"
            for page in result["failed_pages"]:
                yield "数据", "处理失败", f"第 {page} 页"
            for ref in result["pending"]:
                yield "数据", "待核实位号", ref
        if result.get("not_found"):
            yield "分类标题", "未找到的位号"
            for ref in result["not_found"]:
                yield "数据", ref

    def _write_excel(self, target):
        book = Workbook()
        sheet = book.active
        sheet.title = "BOM检查结果"
        for col, width in zip("ABCDE", (12, 25, 25, 28, 55)):
            sheet.column_dimensions[col].width = width
        colors = {"标题": "4472C4", "分类标题": "8EA9DB", "列标题": "D9E1F2"}
        side = Side(style="thin", color="CFD8E3")
        border = Border(left=side, right=side, top=side, bottom=side)
        for r, values in enumerate(self._excel_rows(), 1):
            kind = values[0]
            font = Font(name="Microsoft YaHei", size=12 if kind == "标题" else 10,
                        bold=kind in colors, color="FFFFFF" if kind == "标题" else "172033")
            for c, value in enumerate(values, 1):
                if isinstance(value, str) and len(value) > 32767:
                    raise ValueError(f"报告第 {r} 行超出 Excel 单元格长度限制，请保存为 TXT。")
                cell = sheet.cell(r, c, value)
                if isinstance(value, str):
                    cell.data_type = "s"
                cell.font = font
                if kind in colors:
                    cell.fill = PatternFill("solid", fgColor=colors[kind])
                cell.border = border
                cell.alignment = Alignment(horizontal="left" if kind == "数据" else "center",
                                           vertical="center", wrap_text=True)
            if kind in ("标题", "分类标题"):
                sheet.merge_cells(start_row=r, end_row=r, start_column=2, end_column=5)
        book.save(target)
        # 不将截断或无法回读的文件替换到目标位置。
        saved = load_workbook(target, read_only=True)
        try:
            for expected, actual in zip(self._excel_rows(), saved.active.values, strict=True):
                if tuple(v if v != "" else None for v in expected) != actual[:len(expected)]:
                    raise ValueError("Excel 检查报告回读不一致，请保存为 TXT。")
        finally:
            saved.close()

    def save_results(self):
        if not getattr(self, "current_results", None):
            messagebox.showinfo("无可保存的结果", "当前没有可保存的检查结果。")
            return
        excel = self.save_as_excel_var.get()
        ext = ".xlsx" if excel else ".txt"
        label = "Excel" if excel else "文本"
        path = filedialog.asksaveasfilename(defaultextension=ext, filetypes=[(label, "*" + ext)],
                                            title=f"保存检查结果为{label}文件",
                                            initialfile=self._generate_default_filename(excel))
        if not path:
            return
        target = Path(path)
        try:
            for field in ("bom_path", "pdf_path", "output_pdf_path"):
                src = getattr(self, field, None)
                if src and target.resolve() == Path(src).resolve():
                    raise ValueError("报告不能覆盖原始 BOM 或原理图，请更换文件名。")
            with tempfile.NamedTemporaryFile(dir=target.parent, suffix=ext, delete=False) as temp:
                tmp = Path(temp.name)
            try:
                if excel:
                    self._write_excel(tmp)
                else:
                    tmp.write_text(self.result_text.get(1.0, tk.END), encoding="utf-8")
                os.replace(tmp, target)
            finally:
                tmp.unlink(missing_ok=True)
        except Exception as exc:
            messagebox.showerror("保存错误", f"保存{label}文件时出错：{exc}")
            return
        self._update_status(f"结果已保存为{label}文件：{target.name}", self.success_color)
        if messagebox.askyesno("保存成功", f"已保存 {target.name}\n\n是否打开文件？"):
            self._open_file(path)

    def _generate_default_filename(self, is_excel=False):
        """生成默认文件名

        Args:
            is_excel (bool): 是否为Excel文件

        Returns:
            str: 默认文件名
        """
        # 获取当前日期时间
        current_time = datetime.now().strftime("%Y%m%d_%H%M%S")

        # 基本文件名
        base_filename = "BOM检查结果"

        # 如果有BOM文件，使用BOM文件名作为基础
        if hasattr(self, 'bom_path') and self.bom_path:
            bom_filename = os.path.basename(self.bom_path)
            # 去除扩展名
            bom_basename = os.path.splitext(bom_filename)[0]
            base_filename = f"{bom_basename}_检查结果"

        # 添加日期时间
        filename = f"{base_filename}_{current_time}"

        # 添加扩展名
        if is_excel:
            filename += ".xlsx"
        else:
            filename += ".txt"

        return filename

    def _open_file(self, file_path):
        """打开指定文件"""
        if os.path.exists(file_path):
            try:
                import subprocess
                import platform

                if platform.system() == 'Windows':
                    os.startfile(file_path)
                elif platform.system() == 'Darwin':  # macOS
                    subprocess.call(('open', file_path))
                else:  # Linux
                    subprocess.call(('xdg-open', file_path))

                self._update_status(f"已打开文件: {os.path.basename(file_path)}")
            except Exception as e:
                self._update_status(f"无法打开文件: {str(e)}", "red")
        else:
            self._update_status(f"找不到文件: {file_path}", "red")

    def _show_error(self, error, show_dialog=True):
        """显示错误信息，可选择是否弹出对话框"""
        if threading.current_thread() is not threading.main_thread():
            self.master.after(0, lambda: self._show_error(error, show_dialog))
            return
        chinese_error = self._translate_error_to_chinese(error)

        self._update_result_text("", True)  # 清空文本
        self._update_result_text(f"❌ 发生错误:\n\n{chinese_error}")
        self._update_status("处理出错", self.error_color)

        # 禁用保存结果按钮
        self.save_results_button.config(state='disabled')
        self._set_pdf_result_buttons_state(False)

        # 记录到日志
        logging.error(f"错误: {error}")

        # 可选择是否显示错误对话框
        if show_dialog:
            # 处理Traceback信息，只显示简洁的错误消息
            short_error = chinese_error.split('Traceback')[0] if 'Traceback' in chinese_error else chinese_error
            messagebox.showerror("处理错误", f"处理过程中发生错误:\n{short_error}")

        # 不需要返回值，让调用者决定是否继续

    def _translate_error_to_chinese(self, error):
        """将英文错误信息转换为中文错误信息"""
        # 常见错误信息的中英文映射
        error_mapping = {
            "name 'logging' is not defined": "程序内部错误：日志模块未定义，请联系开发者",
            "name 'chardet' is not defined": "缺少chardet模块，请安装：pip install chardet",
            "No module named": "缺少必要的模块，请安装相应的Python库",
            "Permission denied": "文件权限不足，请以管理员身份运行或检查文件权限",
            "File not found": "找不到指定的文件，请检查文件路径是否正确",
            "Invalid file": "无效的文件，请检查文件格式是否正确",
            "Failed to open": "打开文件失败，请确保文件未被其他程序占用",
            "Memory error": "内存不足，请关闭其他程序或增加系统内存",
            "Disk full": "磁盘空间不足，请清理磁盘空间",
            "Timeout": "操作超时，请检查网络连接或重试",
            "Connection error": "连接错误，请检查网络连接",
            "Invalid format": "无效的格式，请检查文件格式是否正确",
            "Cannot read": "无法读取文件，请检查文件是否损坏或格式不正确",
            "Cannot write": "无法写入文件，请检查文件权限或磁盘空间",
            "Excel file format": "Excel文件格式错误，请使用标准的Excel格式(.xlsx或.xls)",
            "CSV file format": "CSV文件格式错误，请检查CSV文件的编码和格式",
            "PDF file format": "PDF文件格式错误，请确保使用标准的PDF格式",
            "UnicodeDecodeError": "文件编码错误，请使用UTF-8或GBK编码保存文件",
            "KeyError": "程序内部错误：键值错误，请联系开发者",
            "IndexError": "程序内部错误：索引超出范围，请联系开发者",
            "TypeError": "程序内部错误：类型错误，请联系开发者",
            "ValueError": "程序内部错误：值错误，请联系开发者",
            "AttributeError": "程序内部错误：属性错误，请联系开发者",
            "ImportError": "程序内部错误：导入错误，请联系开发者",
            "ModuleNotFoundError": "缺少必要的模块，请安装相应的Python库",
            "OSError": "操作系统错误，请检查文件权限或磁盘空间",
            "FileNotFoundError": "找不到指定的文件，请检查文件路径是否正确",
            "PermissionError": "文件权限不足，请以管理员身份运行或检查文件权限",
            "FileExistsError": "文件已存在，请尝试使用其他文件名",
            "NotImplementedError": "功能尚未实现，请等待后续版本",
            "RuntimeError": "运行时错误，请重新启动程序或联系开发者",
            "Exception": "程序异常，请重新启动程序或联系开发者"
        }

        # 检查错误信息是否包含已知的错误模式
        for eng_error, cn_error in error_mapping.items():
            if eng_error in str(error):
                return cn_error

        # 如果没有匹配到已知错误，返回原始错误信息
        return str(error)

    def run_check(self):
        """开始检查流程"""
        if self.processing:
            messagebox.showinfo("处理中", "当前正在处理中，请等待完成...")
            return

        if not self.bom_path:
            messagebox.showwarning("文件缺失", "请先选择BOM文件！")
            return

        # 移除PDF文件检查的要求
        # if not self.pdf_path:
        #     messagebox.showwarning("文件缺失", "请先选择PDF原理图文件！")
        #     return

        self.run_button.config(state='disabled')
        self.save_results_button.config(state='disabled')  # 禁用保存结果按钮
        self.output_pdf_path = None
        self.current_results = None
        self._set_pdf_result_buttons_state(False)
        self.progress['value'] = 0
        self.progress_label.config(text="0%")

        self._update_result_text("", True)
        self._update_result_text("正在处理中，请稍候...\n")

        # 清空消息队列
        while not self.message_queue.empty():
            try:
                self.message_queue.get_nowait()
            except queue.Empty:
                break

        # 重置UI更新标志
        self.stop_ui_update = False
        self.processing = True

        # 启动后台线程处理
        threading.Thread(target=self._run_in_thread, daemon=True).start()

        # 启动UI更新线程
        threading.Thread(target=self._update_ui_from_queue, daemon=True).start()

    def _update_ui_from_queue(self):
        """从队列中获取消息并更新UI"""
        last_activity_time = time.time()

        while not self.stop_ui_update:
            try:
                # 非阻塞方式获取消息，超时后继续循环检查停止标志
                try:
                    message = self.message_queue.get(timeout=0.1)
                    # 更新活动时间
                    last_activity_time = time.time()
                except queue.Empty:
                    # 检查UI更新线程是否长时间没有活动，如果超过30秒则记录警告
                    if time.time() - last_activity_time > 30 and self.processing:
                        print(f"警告: UI更新线程长时间无活动 ({time.time() - last_activity_time:.1f}秒)")
                        # 发送一个心跳消息到队列
                        try:
                            self.message_queue.put(("status", "处理中...", self.primary_color))
                            last_activity_time = time.time()
                        except:
                            pass
                    continue

                # 处理不同类型的消息
                msg_type = message[0]

                try:
                    if msg_type == "status":
                        _, msg, color = message
                        self.master.after(0, lambda m=msg, c=color: self._update_status(m, c))

                    elif msg_type == "text":
                        _, text, clear = message
                        self.master.after(0, lambda t=text, c=clear: self._do_update_result_text(t, c))

                    elif msg_type == "progress":
                        _, value = message
                        self.master.after(0, lambda v=value: self._update_progress(v))

                    elif msg_type == "show_results":
                        _, results = message
                        self.master.after(0, lambda r=results: self._show_results(r))

                    elif msg_type == "show_error":
                        _, error = message
                        # 将错误信息转换为中文后再显示
                        self.master.after(0, lambda e=error: self._show_error(e))

                    elif msg_type == "update_button":
                        _, config = message
                        self.master.after(0, lambda c=config: self.run_button.config(**c))
                        self.message_queue.task_done()
                        return
                except Exception as e:
                    print(f"处理消息 {msg_type} 时出错: {str(e)}")

                # 标记任务完成
                self.message_queue.task_done()

            except Exception as e:
                print(f"UI更新错误: {str(e)}")
                # 短暂暂停，避免因持续错误导致CPU占用过高
                time.sleep(0.5)

        print("UI更新线程退出")

    def show_about(self):
        """显示关于窗口"""
        about_window = tk.Toplevel(self.master)
        about_window.title("关于本软件")
        about_window.withdraw()  # 先隐藏窗口
        about_window.minsize(550, 500)  # 增加窗口最小尺寸
        about_window.resizable(False, False)

        # 设置模态窗口
        about_window.transient(self.master)
        about_window.grab_set()

        # 主容器
        about_container = ttk.Frame(about_window, padding=20)
        about_container.pack(fill='both', expand=True)

        # 顶部标题区域
        header_frame = ttk.Frame(about_container)
        header_frame.pack(fill='x', pady=(0, 5))

        # 尝试添加软件图标
        try:
            if 'Image' in globals():  # 检查PIL是否可用
                # 使用PIL加载ico文件
                icon_path = "icon.ico"
                if os.path.exists(icon_path):
                    pil_img = Image.open(icon_path)
                    pil_img = pil_img.resize((64, 64), Image.LANCZOS)  # 调整大小
                    logo_img = ImageTk.PhotoImage(pil_img)
                    logo_label = ttk.Label(header_frame, image=logo_img)
                    logo_label.image = logo_img  # 保持引用防止被垃圾回收
                    logo_label.pack(side='left', padx=(0, 15))
        except Exception as e:
            print(f"加载图标出错: {e}")
            pass  # 忽略任何错误

        # 标题和版本信息
        title_info = ttk.Frame(header_frame)
        title_info.pack(side='left', fill='y', expand=True)

        title_label = ttk.Label(title_info, text="BOM检查工具",
                             font=('微软雅黑', 18, 'bold'),
                             foreground=self.primary_color)
        title_label.pack(anchor='w')

        version_label = ttk.Label(title_info, text="            V1.8",
                              font=('微软雅黑', 12, 'bold'))
        version_label.pack(anchor='w')

        # 分隔线
        separator = ttk.Separator(about_container, orient='horizontal')
        separator.pack(fill='x', pady=10)

        # 添加程序简介
        intro_frame = ttk.Frame(about_container)
        intro_frame.pack(fill='x', pady=(0, 10))

        intro_text = ttk.Label(intro_frame,
                            text="BOM检查工具是一款专为电子工程师设计的软件，能够快速对比BOM与原理图中的位号一致性，支持替代料识别、重复位号检测及物料信息注解，大幅提升元器件核对效率。",
                            font=('微软雅黑', 9),
                            wraplength=500,
                            justify='left')
        intro_text.pack(fill='x')

        # 核心功能展示（使用多列布局）
        features_frame = ttk.LabelFrame(about_container, text="✨ 核心功能", padding=(15, 10))
        features_frame.pack(fill='x', pady=(0, 10))

        # 创建两列功能列表
        features_grid = ttk.Frame(features_frame)
        features_grid.pack(fill='both', expand=True)

        # 使用grid布局而不是pack来更精确控制对齐
        features_grid.columnconfigure(0, weight=1)  # 第一列
        features_grid.columnconfigure(1, weight=1)  # 第二列

        # 第一列功能 - 使用grid
        ttk.Label(features_grid, text="📊 BOM检查", font=('微软雅黑', 10, 'bold')).grid(row=0, column=0, sticky='w', pady=(0, 5))
        ttk.Label(features_grid, text="• 自动对比位号一致性\n• 识别替代料组关系\n• 检测重复位号问题",
                 font=('微软雅黑', 9)).grid(row=1, column=0, sticky='w')

        ttk.Label(features_grid, text="🔍 PDF处理", font=('微软雅黑', 10, 'bold')).grid(row=2, column=0, sticky='w', pady=(10, 5))
        ttk.Label(features_grid, text="• 智能高亮标注位号\n• 支持多种位号格式\n• 可添加物料信息注解",
                 font=('微软雅黑', 9)).grid(row=3, column=0, sticky='w')

        # 第二列功能 - 使用grid确保标题对齐
        ttk.Label(features_grid, text="⚡ 性能优化", font=('微软雅黑', 10, 'bold')).grid(row=0, column=1, sticky='w', pady=(0, 5))
        ttk.Label(features_grid, text="• 优化大文件处理效率",
                 font=('微软雅黑', 9)).grid(row=1, column=1, sticky='w')

        ttk.Label(features_grid, text="🔧 实用工具", font=('微软雅黑', 10, 'bold')).grid(row=2, column=1, sticky='w', pady=(10, 5))
        ttk.Label(features_grid, text="• 自定义表头映射\n• 可定制高亮颜色\n• 详细的校验报告",
                 font=('微软雅黑', 9)).grid(row=3, column=1, sticky='w')

        # 技术支持联系方式
        highlight_frame = ttk.LabelFrame(about_container, text="📞 技术支持联系方式", padding=(15, 10))
        highlight_frame.pack(fill='x', pady=(0, 10))

        highlights = (
            "• 微信：XiaoHang_Sky\n"
        )

        # 增加文本框高度以显示所有内容
        highlight_text = tk.Text(highlight_frame, wrap='word', font=('微软雅黑', 9),
                               height=5, width=50, bg=self.secondary_color)
        highlight_text.insert('1.0', highlights)
        highlight_text.config(state='disabled')  # 设为只读
        highlight_text.pack(fill='both', expand=True, pady=5)

        # 底部信息部分
        info_frame = ttk.Frame(about_container)
        info_frame.pack(fill='x', pady=(5, 10))

        # 左侧开发者信息
        dev_frame = ttk.Frame(info_frame)
        dev_frame.pack(side='left', fill='y')

        ttk.Label(dev_frame, text="开发者：小航", font=('微软雅黑', 9, 'bold')).pack(anchor='w')
        ttk.Label(dev_frame, text=f"版权所有 © 2025", font=('微软雅黑', 9)).pack(anchor='w')
        ttk.Label(dev_frame, text=f"最近更新：2025年4月1日", font=('微软雅黑', 9)).pack(anchor='w')

        # 右侧技术支持信息
        support_frame = ttk.Frame(info_frame)
        support_frame.pack(side='right', fill='y')

        ttk.Label(support_frame, text="📞 技术支持", font=('微软雅黑', 9, 'bold')).pack(anchor='e')
        ttk.Label(support_frame, text="微信：XiaoHang_Sky", font=('微软雅黑', 9)).pack(anchor='e')
        ttk.Label(support_frame, text="工作时间：周一至周五 9:00-18:00", font=('微软雅黑', 9)).pack(anchor='e')

        # 底部按钮
        button_frame = ttk.Frame(about_container)
        button_frame.pack(pady=(10, 0))

        close_btn = ttk.Button(button_frame, text="关闭",
                           command=about_window.destroy,
                           style='Primary.TButton',
                           width=10)
        close_btn.pack()

        # 使用特殊方法确保窗口居中显示
        about_window.update_idletasks()
        self.center_window(about_window, 550, 500)  # 调整窗口大小
        about_window.deiconify()  # 准备好后再显示窗口

    def show_settings(self):
        """显示设置对话框"""
        settings_window = tk.Toplevel(self.master)
        settings_window.title("设置")
        settings_window.withdraw()  # 先隐藏窗口
        settings_window.minsize(520, 560)
        settings_window.transient(self.master)
        settings_window.grab_set()

        # 设置字体样式
        title_font = ('微软雅黑', 13, 'bold')
        label_font = ('微软雅黑', 10)
        note_font = ('微软雅黑', 9)

        # 设置容器
        container = ttk.Frame(settings_window, padding=15)
        container.pack(fill='both', expand=True)

        # 标题
        ttk.Label(container, text="应用设置",
                font=title_font).pack(pady=(0, 15))

        # 创建选项网格布局框架
        options_frame = ttk.LabelFrame(container, text="PDF处理选项", padding=10)
        options_frame.pack(fill='x', pady=(0, 10))

        # 创建两列网格布局
        options_grid = ttk.Frame(options_frame)
        options_grid.pack(fill='x', expand=True)
        options_grid.columnconfigure(0, weight=1)  # 左侧栏
        options_grid.columnconfigure(1, weight=1)  # 右侧栏

        # 左侧：高亮颜色选择
        color_frame = ttk.LabelFrame(options_grid, text="高亮颜色")
        color_frame.grid(row=0, column=0, sticky='nsew', padx=(0, 5), pady=5)

        color_selection_frame = ttk.Frame(color_frame)
        color_selection_frame.pack(fill='both', expand=True, pady=5, padx=5)

        # 添加下拉菜单
        color_combobox = ttk.Combobox(color_selection_frame, textvariable=self.color_var,
                                     values=list(self.color_choices.keys()), state="readonly",
                                     width=15, font=label_font)
        color_combobox.pack(side='top', fill='x', pady=(0, 5))

        # 添加颜色预览画布
        preview_frame = ttk.LabelFrame(color_selection_frame, text="颜色预览")
        preview_frame.pack(side='top', fill='x', expand=True)

        self.color_preview = tk.Canvas(preview_frame, width=100, height=25, highlightthickness=1)
        self.color_preview.pack(padx=5, pady=5, fill='x', expand=True)

        # 初始更新颜色预览
        self._update_color_preview()

        # 绑定颜色变更事件
        color_combobox.bind('<<ComboboxSelected>>', lambda e: self._update_color_preview())

        # 右侧：添加注解选项
        annot_frame = ttk.LabelFrame(options_grid, text="PDF注解设置")
        annot_frame.grid(row=0, column=1, sticky='nsew', padx=(5, 0), pady=5)

        annot_content = ttk.Frame(annot_frame)
        annot_content.pack(fill='both', expand=True, pady=5, padx=5)

        annot_check = ttk.Checkbutton(annot_content, text="添加物料信息注解",
                                    variable=self.add_annotation_var,
                                    style='Large.TCheckbutton',
                                    command=self.save_settings)
        annot_check.pack(fill='x', pady=(5, 0))

        ttk.Label(annot_content, text="(注解默认隐藏)\n\n启用此选项将在高亮位号的\n同时添加该位号对应的物料\n信息作为注解",
                font=note_font, justify='left').pack(fill='x', pady=(5, 0))

        # 添加BOM表头映射设置按钮
        mapping_frame = ttk.LabelFrame(container, text="BOM表头映射", padding=10)
        mapping_frame.pack(fill='x', pady=(0, 10))

        ttk.Button(mapping_frame, text="编辑BOM表头映射",
                command=self.show_mapping_settings, style='Large.TButton').pack(fill='x', pady=5)

        ttk.Label(mapping_frame, text="自定义BOM文件中的表头与程序识别之间的映射关系",
                font=note_font).pack(fill='x', pady=(5, 0))

        # 按钮区域 - 增加空间
        button_frame = ttk.Frame(container)
        button_frame.pack(fill='x', pady=(8, 0))

        # 使用普通的tk.Button替代ttk.Button，更容易控制样式
        save_button = tk.Button(button_frame, text="确定",
                            command=lambda: [self.save_settings(), settings_window.destroy()],
                            width=12, height=2, font=('微软雅黑', 11, 'bold'),
                            bg='#4a6da7', fg='white', relief='raised')
        save_button.pack(side='right', padx=10, pady=(4, 0))

        # 添加悬停效果
        def on_enter(e):
            save_button['bg'] = '#3a5d97'  # 稍深色

        def on_leave(e):
            save_button['bg'] = '#4a6da7'  # 恢复原色

        save_button.bind("<Enter>", on_enter)
        save_button.bind("<Leave>", on_leave)

        # 设置自定义样式
        style = ttk.Style()
        style.configure('Large.TButton', font=label_font, padding=(5, 3))
        style.configure('Large.TCheckbutton', font=label_font)
        style.configure('TLabelframe.Label', font=label_font)

        # 防止窗口大小被改变，确保UI布局一致
        settings_window.resizable(False, False)

        # 使用特殊方法确保窗口居中显示并平滑显示
        self.center_window(settings_window, 520, 560)
        settings_window.deiconify()  # 准备好后再显示窗口

    def show_mapping_settings(self):
        """显示并编辑表头映射设置"""
        settings_window = tk.Toplevel(self.master)
        settings_window.title("BOM表头映射设置")
        settings_window.withdraw()  # 先隐藏窗口
        settings_window.minsize(800, 600)
        settings_window.transient(self.master)
        settings_window.grab_set()

        # 设置全局样式和变量
        style = ttk.Style()
        style.configure("Header.TLabel", font=('微软雅黑', 12, 'bold'))
        style.configure("Category.TLabel", font=('微软雅黑', 10, 'bold'))
        style.configure("Help.TLabel", font=('微软雅黑', 9), foreground="#666666")

        # 创建主容器
        main_frame = ttk.Frame(settings_window, padding=20)
        main_frame.pack(fill='both', expand=True)

        # 页面标题
        header_frame = ttk.Frame(main_frame)
        header_frame.pack(fill='x', pady=(0, 20))

        ttk.Label(header_frame, text="BOM表头映射配置", style="Header.TLabel").pack(side='left')
        ttk.Label(header_frame,
                 text="配置不同BOM文件中各字段的可能表头名称，系统将自动识别匹配",
                 style="Help.TLabel").pack(side='left', padx=(15, 0))

        # 创建选项卡控件
        notebook = ttk.Notebook(main_frame)
        notebook.pack(fill='both', expand=True, pady=(0, 15))

        # 字段类型说明和标签
        field_labels = {
            'reference': {'title': '位号列', 'description': '元件在PCB上的位置标识，如R1, C2等'},
            'pn': {'title': '料号列', 'description': '元件的唯一识别编号'},
            'part': {'title': '元件类型列', 'description': '元件的类型，如电阻、电容等'},
            'quantity': {'title': '数量列', 'description': '元件在PCB上的使用数量'},
            'description': {'title': '描述列', 'description': '元件的详细描述信息'},
            'mfr_pn': {'title': '厂商料号列', 'description': '制造商的零件编号'},
            'manufacturer': {'title': '制造商列', 'description': '元件的生产厂商名称'}
        }

        # 存储所有选项卡中的列表控件
        self.mapping_listboxes = {}

        for field, info in field_labels.items():
            # 创建选项卡页面
            tab = ttk.Frame(notebook, padding=15)
            notebook.add(tab, text=info['title'])

            # 标题和说明区域
            ttk.Label(tab, text=info['title'], style="Category.TLabel").pack(anchor='w')
            ttk.Label(tab, text=info['description'], style="Help.TLabel").pack(anchor='w', pady=(0, 15))

            # 工具栏区域
            toolbar = ttk.Frame(tab)
            toolbar.pack(fill='x', pady=(0, 10))

            # 搜索框
            search_var = tk.StringVar()
            search_frame = ttk.Frame(toolbar)
            search_frame.pack(side='left')

            ttk.Label(search_frame, text="搜索:").pack(side='left', padx=(0, 5))
            search_entry = ttk.Entry(search_frame, width=20, textvariable=search_var)
            search_entry.pack(side='left')

            # 添加新项按钮
            btn_frame = ttk.Frame(toolbar)
            btn_frame.pack(side='right')

            add_var = tk.StringVar()
            ttk.Entry(btn_frame, width=20, textvariable=add_var).pack(side='left', padx=(0, 5))

            # 列表框和滚动条
            list_frame = ttk.Frame(tab)
            list_frame.pack(fill='both', expand=True)

            # 使用Listbox+Scrollbar替代Text
            listbox = tk.Listbox(list_frame, font=('微软雅黑', 10), selectmode=tk.EXTENDED, activestyle='none')
            listbox.pack(side='left', fill='both', expand=True)

            scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=listbox.yview)
            scrollbar.pack(side='right', fill='y')
            listbox.config(yscrollcommand=scrollbar.set)

            # 添加已有映射到列表框
            if field in self.bom_header_mapping:
                for item in self.bom_header_mapping[field]:
                    listbox.insert(tk.END, item)

            # 保存列表框引用
            self.mapping_listboxes[field] = listbox

            # 为添加按钮创建函数
            def add_item_factory(lb, entry_var):
                def add_item():
                    value = entry_var.get().strip()
                    if value and value not in lb.get(0, tk.END):
                        lb.insert(tk.END, value)
                        entry_var.set('')  # 清空输入框
                    elif value in lb.get(0, tk.END):
                        messagebox.showinfo("提示", f"'{value}'已存在，不能重复添加", parent=settings_window)
                    lb.see(tk.END)  # 滚动到最后
                return add_item

            add_btn = ttk.Button(btn_frame, text="添加",
                               command=add_item_factory(listbox, add_var))
            add_btn.pack(side='left')

            # 为删除按钮创建函数
            def delete_selected_factory(lb):
                def delete_selected():
                    selected = lb.curselection()
                    if selected:
                        # 从后往前删除，避免索引变化
                        for index in sorted(selected, reverse=True):
                            lb.delete(index)
                return delete_selected

            del_btn = ttk.Button(toolbar, text="删除所选",
                               command=delete_selected_factory(listbox))
            del_btn.pack(side='right', padx=5)

            # 为搜索框绑定事件
            def filter_list(event=None):
                search_text = search_var.get().lower()
                listbox.delete(0, tk.END)
                if field in self.bom_header_mapping:
                    for item in self.bom_header_mapping[field]:
                        if search_text in item.lower() or not search_text:
                            listbox.insert(tk.END, item)

            search_entry.bind('<KeyRelease>', filter_list)

            # 右键菜单
            context_menu = tk.Menu(listbox, tearoff=0)

            def show_context_menu(event):
                if listbox.size() > 0:
                    # 确保在点击的位置选中项目
                    clicked_index = listbox.nearest(event.y)
                    if clicked_index >= 0:
                        # 如果按住Ctrl，不清除已选择的项目
                        if not (event.state & 0x0004):  # 0x0004是Ctrl键的状态
                            listbox.selection_clear(0, tk.END)
                        listbox.selection_set(clicked_index)
                        context_menu.post(event.x_root, event.y_root)

            listbox.bind('<Button-3>', show_context_menu)

            context_menu.add_command(label="删除",
                                    command=delete_selected_factory(listbox))
            context_menu.add_command(label="复制",
                                    command=lambda: self.master.clipboard_append(
                                        listbox.get(listbox.curselection()[0]) if listbox.curselection() else ""))

            # 双击编辑功能
            def on_double_click(event):
                if listbox.curselection():
                    index = listbox.curselection()[0]
                    value = listbox.get(index)

                    # 创建编辑对话框
                    edit_dialog = tk.Toplevel(settings_window)
                    edit_dialog.title("编辑条目")
                    edit_dialog.transient(settings_window)
                    edit_dialog.grab_set()

                    dialog_frame = ttk.Frame(edit_dialog, padding=15)
                    dialog_frame.pack(fill='both', expand=True)

                    ttk.Label(dialog_frame, text="编辑值:").pack(anchor='w', pady=(0, 5))

                    edit_var = tk.StringVar(value=value)
                    entry = ttk.Entry(dialog_frame, width=40, textvariable=edit_var)
                    entry.pack(fill='x', pady=(0, 15))
                    entry.select_range(0, tk.END)
                    entry.focus_set()

                    btn_frame = ttk.Frame(dialog_frame)
                    btn_frame.pack(fill='x')

                    def save_edit():
                        new_value = edit_var.get().strip()
                        if new_value and new_value not in listbox.get(0, tk.END):
                            listbox.delete(index)
                            listbox.insert(index, new_value)
                            listbox.selection_set(index)
                            edit_dialog.destroy()
                        elif new_value in listbox.get(0, tk.END) and new_value != value:
                            messagebox.showinfo("提示", f"'{new_value}'已存在，不能重复添加", parent=edit_dialog)
                        else:
                            edit_dialog.destroy()

                    ttk.Button(btn_frame, text="保存", command=save_edit).pack(side='right', padx=5)
                    ttk.Button(btn_frame, text="取消", command=edit_dialog.destroy).pack(side='right')

                    # 响应回车键
                    entry.bind('<Return>', lambda e: save_edit())

                    # 居中显示对话框
                    edit_dialog.update_idletasks()
                    x = settings_window.winfo_rootx() + (settings_window.winfo_width() // 2) - (edit_dialog.winfo_width() // 2)
                    y = settings_window.winfo_rooty() + (settings_window.winfo_height() // 2) - (edit_dialog.winfo_height() // 2)
                    edit_dialog.geometry(f"+{x}+{y}")

            listbox.bind('<Double-1>', on_double_click)

        # 底部按钮区域
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(fill='x', pady=(15, 0))

        def save_mappings():
            # 保存所有列表框中的内容到映射字典
            for field, listbox in self.mapping_listboxes.items():
                values = list(listbox.get(0, tk.END))
                if values:
                    self.bom_header_mapping[field] = values

            # 保存到配置文件
            self.save_header_mapping()
            settings_window.destroy()
            messagebox.showinfo("保存成功", "BOM表头映射配置已保存！", parent=self.master)

        def reset_defaults():
            if messagebox.askyesno("重置确认", "确定要重置为默认映射吗？这将覆盖您的自定义设置。",
                                parent=settings_window):
                # 重新初始化默认映射
                self.__init_default_mapping()

                # 更新列表框内容
                for field, listbox in self.mapping_listboxes.items():
                    listbox.delete(0, tk.END)
                    if field in self.bom_header_mapping:
                        for item in self.bom_header_mapping[field]:
                            listbox.insert(tk.END, item)

        # 帮助文本
        help_text = "提示：双击列表项可以编辑，右键点击可显示更多操作菜单"
        ttk.Label(button_frame, text=help_text, style="Help.TLabel").pack(side='left')

        # 操作按钮
        ttk.Button(button_frame, text="保存设置", command=save_mappings,
                  style="Accent.TButton" if hasattr(style, 'map') and 'Accent.TButton' in style.theme_names() else '').pack(side='right', padx=5)
        ttk.Button(button_frame, text="重置默认", command=reset_defaults).pack(side='right', padx=5)
        ttk.Button(button_frame, text="取消", command=settings_window.destroy).pack(side='right', padx=5)

        # 使用特殊方法确保窗口居中显示
        settings_window.update_idletasks()
        self.center_window(settings_window, 800, 600)
        settings_window.deiconify()  # 准备好后再显示窗口

    def _update_color_preview(self):
        """更新颜色预览"""
        selected_color = self.color_var.get()
        rgb_color = self.color_choices[selected_color]

        # 将 0-1 的RGB值转换为十六进制颜色
        hex_color = "#{:02x}{:02x}{:02x}".format(
            int(rgb_color[0] * 255),
            int(rgb_color[1] * 255),
            int(rgb_color[2] * 255)
        )

        self.color_preview.delete("all")
        self.color_preview.create_rectangle(0, 0, 100, 30, fill=hex_color, outline="")

    def on_closing(self):
        """处理窗口关闭事件"""
        # 先保存当前设置
        try:
            self.save_settings()
            print("程序关闭前已保存设置")
        except Exception as e:
            print(f"关闭时保存设置失败: {str(e)}")

        if self.processing:
            if messagebox.askyesno("确认退出", "处理正在进行中，确定要退出吗？"):
                # 设置停止标志
                self.stop_ui_update = True

                # 等待消息队列处理完成
                try:
                    self.message_queue.join(timeout=1.0)
                except:
                    pass

                # 强制执行垃圾回收，确保资源释放
                gc.collect()

                # 销毁窗口
                self.master.destroy()
        else:
            # 设置停止标志并销毁窗口
            self.stop_ui_update = True

            # 执行最终清理
            try:
                # 清空消息队列
                while not self.message_queue.empty():
                    try:
                        self.message_queue.get_nowait()
                        self.message_queue.task_done()
                    except:
                        break
                # 强制垃圾回收
                gc.collect()
            except:
                pass

            self.master.destroy()

    def _update_status(self, message, color=None):
        """更新状态栏信息"""
        if color is None:
            color = self.text_color
        self.status_label.config(text=message, foreground=color)

    def ask_user_for_column(self, column_names, column_type='reference'):
        """
        弹出对话框，让用户选择表头列并选择是否记住选择

        Args:
            column_names: 列名列表
            column_type: 列类型，可以是 'reference'(位号列), 'pn'(料号列),
                        'description'(描述列), 'manufacturer'(制造商列), 'mfr_pn'(厂商料号列)等
        """
        if threading.current_thread() is not threading.main_thread():
            # Tk dialogs, including wait_window, must run on the UI thread.
            from concurrent.futures import Future
            result = Future()

            def choose():
                try:
                    result.set_result(self.ask_user_for_column(column_names, column_type))
                except Exception as exc:
                    result.set_exception(exc)

            self.master.after(0, choose)
            return result.result()

        # 根据列类型设置窗口标题和提示文本
        titles = {
            'reference': "选择位号列",
            'pn': "选择料号列",
            'description': "选择描述列",
            'manufacturer': "选择制造商列",
            'mfr_pn': "选择厂商料号列",
            'part': "选择元件类型列",
            'quantity': "选择数量列"
        }

        prompts = {
            'reference': "未能自动识别位号列，请手动选择:",
            'pn': "未能自动识别料号列，请手动选择:",
            'description': "未能自动识别描述列，请手动选择:",
            'manufacturer': "未能自动识别制造商列，请手动选择:",
            'mfr_pn': "未能自动识别厂商料号列，请手动选择:",
            'part': "未能自动识别元件类型列，请手动选择:",
            'quantity': "未能自动识别数量列，请手动选择:"
        }

        hints = {
            'reference': "(位号列通常包含如 R1, C2, U3 等器件编号)",
            'pn': "(料号列通常包含物料的唯一识别编号)",
            'description': "(描述列通常包含物料的详细描述信息)",
            'manufacturer': "(制造商列通常包含物料的生产厂商名称)",
            'mfr_pn': "(厂商料号列通常包含制造商的零件编号)",
            'part': "(元件类型列通常包含如电阻、电容等类型信息)",
            'quantity': "(数量列通常包含物料的使用数量)"
        }

        # 获取对应的标题和提示文本，如果没有则使用默认值
        title = titles.get(column_type, f"选择{column_type}列")
        prompt = prompts.get(column_type, f"未能自动识别{column_type}列，请手动选择:")
        hint = hints.get(column_type, "")

        # 创建对话框窗口但不立即显示
        root = tk.Toplevel(self.master)
        root.title(title)
        root.withdraw()  # 先隐藏窗口
        root.transient(self.master.winfo_toplevel())
        root.grab_set()

        frame = ttk.Frame(root, padding=10)
        frame.pack(fill='both', expand=True)

        ttk.Label(frame, text=prompt,
                font=('微软雅黑', 10, 'bold')).pack(pady=(0, 5))

        if hint:
            ttk.Label(frame, text=hint,
                    font=('微软雅黑', 9)).pack(pady=(0, 10))

        # 创建列表框和滚动条
        list_frame = ttk.Frame(frame)
        list_frame.pack(fill='both', expand=True, pady=5)

        listbox = tk.Listbox(list_frame, font=('微软雅黑', 9), selectmode=tk.SINGLE)
        listbox.pack(side='left', fill='both', expand=True)

        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=listbox.yview)
        scrollbar.pack(side='right', fill='y')
        listbox.config(yscrollcommand=scrollbar.set)

        # 在列表中添加列名
        for col in column_names:
            listbox.insert(tk.END, col)

        # 添加双击选择功能
        def on_double_click(event):
            on_ok()
        listbox.bind('<Double-1>', on_double_click)

        # 添加"记住我的选择"复选框
        remember_var = tk.BooleanVar(value=True)
        remember_check = ttk.Checkbutton(frame, text="记住我的选择", variable=remember_var)
        remember_check.pack(anchor='w', pady=(10, 0))

        # 结果变量
        result = [None, False]  # [选择的列名, 是否记住]

        # 添加按钮
        btn_frame = ttk.Frame(frame)
        btn_frame.pack(fill='x', pady=(10, 0))

        def on_ok():
            selected_idx = listbox.curselection()
            if selected_idx:
                result[0] = column_names[selected_idx[0]]
                result[1] = remember_var.get()
                root.destroy()
            else:
                messagebox.showinfo("提示", "请选择一个列名", parent=root)

        def on_cancel():
            root.destroy()

        ttk.Button(btn_frame, text="确定", command=on_ok).pack(side='right', padx=5)
        ttk.Button(btn_frame, text="取消", command=on_cancel).pack(side='right', padx=5)

        # 使用特殊方法确保窗口居中显示
        self.center_window(root, 450, 350)
        root.deiconify()  # 显示窗口

        # 使窗口模态
        root.focus_set()
        root.wait_window(root)
        return result[0], result[1]

    def load_settings(self):
        """从统一配置文件加载用户设置，增强可靠性"""
        try:
            # 使用统一配置文件加载
            config = self._load_config()

            # 加载高亮颜色设置
            if 'highlight_color' in config:
                color_name = config['highlight_color']
                if color_name in self.color_choices:
                    self.color_var.set(color_name)
                    self.highlight_color = self.color_choices[color_name]
                    print(f"已加载颜色设置: {color_name}")

            # 加载注解设置
            if 'add_annotation' in config:
                self.add_annotation_var.set(config['add_annotation'])
                print(f"已加载注解设置: {self.add_annotation_var.get()}")

            # 加载保存格式设置
            if 'last_save_format' in config and hasattr(self, 'save_as_excel_var'):
                save_format = config['last_save_format']
                # 设置保存格式选项
                self.save_as_excel_var.set(save_format == 'xlsx')
                print(f"已加载保存格式设置: {save_format}")

            print("已从统一配置文件加载用户设置")

            # 尝试加载备用位置的配置文件
            config_file = self._get_config_path()
            if not os.path.exists(config_file):
                # 尝试从当前目录加载
                current_config = os.path.join(os.getcwd(), "bom_checker_config.json")
                if os.path.exists(current_config):
                    try:
                        with open(current_config, 'r', encoding='utf-8') as f:
                            backup_config = json.load(f)
                            # 应用配置
                            if 'highlight_color' in backup_config:
                                color_name = backup_config['highlight_color']
                                if color_name in self.color_choices:
                                    self.color_var.set(color_name)
                                    self.highlight_color = self.color_choices[color_name]
                            if 'add_annotation' in backup_config:
                                self.add_annotation_var.set(backup_config['add_annotation'])
                            if 'last_save_format' in backup_config and hasattr(self, 'save_as_excel_var'):
                                save_format = backup_config['last_save_format']
                                self.save_as_excel_var.set(save_format == 'xlsx')
                            print(f"已从备用位置加载配置: {current_config}")
                            # 保存到标准位置
                            self.save_settings()
                    except Exception as e:
                        print(f"加载备用配置失败: {str(e)}")

                # 尝试从用户目录加载
                user_config = os.path.join(os.path.expanduser("~"), "bom_checker_config.json")
                if os.path.exists(user_config):
                    try:
                        with open(user_config, 'r', encoding='utf-8') as f:
                            user_backup_config = json.load(f)
                            # 应用配置
                            if 'highlight_color' in user_backup_config:
                                color_name = user_backup_config['highlight_color']
                                if color_name in self.color_choices:
                                    self.color_var.set(color_name)
                                    self.highlight_color = self.color_choices[color_name]
                            if 'add_annotation' in user_backup_config:
                                self.add_annotation_var.set(user_backup_config['add_annotation'])
                            if 'last_save_format' in user_backup_config and hasattr(self, 'save_as_excel_var'):
                                save_format = user_backup_config['last_save_format']
                                self.save_as_excel_var.set(save_format == 'xlsx')
                            print(f"已从用户目录加载配置: {user_config}")
                            # 保存到标准位置
                            self.save_settings()
                    except Exception as e:
                        print(f"加载用户目录配置失败: {str(e)}")

            # 检查旧的配置文件并提示
            old_settings_file = "user_settings.json"
            old_mapping_file = "bom_header_mapping.json"

            if os.path.exists(old_settings_file) or os.path.exists(old_mapping_file):
                print("发现旧的配置文件，程序将使用新的统一配置文件")

        except Exception as e:
            print(f"加载设置出错: {str(e)}")
            # 出错时仍然尝试保存当前默认设置
            try:
                self.save_settings()
                print("已保存默认设置")
            except:
                pass

    def save_settings(self):
        """保存用户设置到统一配置文件"""
        try:
            # 先读取现有配置
            config = self._load_config()

            # 更新配置
            config.update({
                'highlight_color': self.color_var.get(),
                'add_annotation': self.add_annotation_var.get(),
                'last_save_format': 'xlsx' if self.save_as_excel_var.get() else 'txt'  # 保存当前选择的保存格式
            })

            # 保存配置
            self._save_config(config)

            print("已保存用户设置到统一配置文件")

            # 尝试删除旧的配置文件
            try:
                old_files = ["user_settings.json", "bom_header_mapping.json"]
                for old_file in old_files:
                    if os.path.exists(old_file):
                        os.remove(old_file)
                        print(f"已删除旧配置文件: {old_file}")
            except Exception as e:
                print(f"删除旧配置文件出错: {str(e)}")

        except Exception as e:
            print(f"保存设置出错: {str(e)}")

    def _annotation_info(self):
        """位号下保留每个物料及其对应的制造商信息，不随 BOM 行顺序改变。"""
        fields = ("Item", "PN", "Description", "MfrPN", "Manufacturer")
        rows = defaultdict(set)
        for _, row, dnp in self._bom_records(self.bom_df):
            if dnp:
                continue
            part = tuple(str(row.get(key, "")).strip() for key in fields)
            for ref in split_refs(row.get("Reference", "")):
                rows[ref].add(part)
        checks = getattr(self, "validation_results", {})
        duplicates = {item["ref"] for item in checks.get("duplicate_refs", ())}
        info = {}
        for ref, records in rows.items():
            parts = [dict(zip(fields, part)) for part in sorted(records)]
            if len(parts) == 1:
                info[ref] = parts[0]
            else:
                relation = "重复位号，需复核" if ref in duplicates or not checks else "同组替代料"
                info[ref] = {"parts": parts, "relationship": relation}
        return info

    def process_pdf(self, ref_designators):
        """子进程处理 PDF，实时回传进度。"""
        # 确保ref_designators不为None且是列表
        if not ref_designators or not isinstance(ref_designators, list):
            raise ValueError("参数 ref_designators 必须是非空列表")

        # 创建进程间通信队列
        result_queue = Queue()
        progress_queue = Queue()

        add_annotation = self.add_annotation_var.get()
        bom_info = self._annotation_info() if add_annotation else {}

        # 创建新进程处理PDF，避免UI卡顿
        pdf_process = Process(
            target=pdf_processing_worker,
            args=(
                self.pdf_path,                # PDF文件路径
                ref_designators,              # 位号列表
                1,                            # 单文档顺序处理
                self.highlight_color,         # 高亮颜色
                result_queue,                 # 结果队列
                progress_queue,               # 进度队列
                add_annotation,
                bom_info
            ),
            daemon=True,  # 设置为后台进程，主进程退出时自动终止
            name="PDF_Processor"  # 设置进程名称，便于调试
        )

        # 开始处理
        self.message_queue.put(("status", "在后台进程中处理PDF...", self.primary_color))
        pdf_process.start()

        # 监控处理进度和结果
        last_progress = 0
        result = None

        # 不依赖 multiprocessing.Queue.empty()，子进程退出后再尝试读取最终结果。
        while True:
            while True:
                try:
                    msg = progress_queue.get_nowait()
                except queue.Empty:
                    break
                if msg[0] == "progress" and msg[1] > last_progress:
                    last_progress = msg[1]
                    self.message_queue.put(("progress", last_progress))
                elif msg[0] == "warning":
                    self.message_queue.put(("text", f"警告: {msg[1]}\n", False))
            if result is None:
                try:
                    result = result_queue.get(timeout=0.1)
                except queue.Empty:
                    pass
            if result is not None:
                pdf_process.join(timeout=0.1)
            if not pdf_process.is_alive():
                if result is None:
                    try:
                        result = result_queue.get(timeout=0.2)
                    except queue.Empty:
                        pass
                break
        pdf_process.join()
        result_queue.close()
        progress_queue.close()

        # 如果没有获取到结果，创建一个错误结果
        if result is None:
            result = {
                'error': "未能从PDF处理进程获取结果",
                'total': len(ref_designators),
                'found': 0,
                'not_found': [],
                'pending': ref_designators,
                'output_pdf': None
            }

        return result

    def _update_progress(self, value):
        """更新进度条，确保在主线程中执行。"""
        if hasattr(self, 'progress_var'):
            self.progress_var.set(value)
            self.progress_label.config(text=f"{int(value)}%")
            self.master.update_idletasks()

    def center_window(self, window, width=None, height=None):
        """将窗口居中显示在屏幕上，避免闪烁和抖动"""
        # 若窗口已可见，先隐藏
        was_visible = window.winfo_viewable()
        if was_visible:
            window.withdraw()

        # 如果没有指定宽高，使用窗口当前大小
        if width is None:
            width = max(window.winfo_reqwidth(), 100)
        if height is None:
            height = max(window.winfo_reqheight(), 100)

        # 确保窗口大小合理
        if width < 100: width = 450
        if height < 100: height = 480

        # 计算居中位置
        x = (window.winfo_screenwidth() // 2) - (width // 2)
        y = (window.winfo_screenheight() // 2) - (height // 2)

        # 一次性设置窗口位置和大小
        window.geometry(f"{width}x{height}+{x}+{y}")

        # 确保几何设置已应用
        window.update_idletasks()

        # 如果之前窗口是可见的，重新显示
        if was_visible:
            window.deiconify()

if __name__ == "__main__":
    # 在Windows系统上启用多进程支持
    freeze_support()

    # 在Windows系统上，确保设置正确的多进程启动方法
    if sys.platform == 'win32':
        # 设置多进程启动方法为spawn，这在Windows上是默认值，但明确设置可以避免打包问题
        try:
            mp.set_start_method('spawn')
        except RuntimeError:
            # 可能已经设置了启动方法
            print("多进程启动方法已设置")

    root = tk.Tk()
    app = BOMCheckerApp(root)
    root.mainloop()
