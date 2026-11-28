import os
import subprocess
import sys
import tempfile
from pathlib import Path

import pandas as pd


_PANDAS_READ_EXCEL = pd.read_excel
_PANDAS_EXCEL_FILE = pd.ExcelFile


def _needs_xls_fallback(file_path, error):
    message = str(error).lower()
    return (
        Path(file_path).suffix.lower() == ".xls"
        and (
            "xlrd" in message
            or "excel file format cannot be determined" in message
            or "unsupported format" in message
        )
    )


def _convert_xls_to_xlsx_with_excel(file_path):
    if not sys.platform.startswith("win"):
        raise RuntimeError("当前系统不支持自动转换 .xls，请安装 xlrd 后重试。")

    source = str(Path(file_path).resolve())
    target = str(Path(tempfile.gettempdir()) / f"bom_xls_{os.getpid()}_{abs(hash(source))}.xlsx")
    ps_source = source.replace("'", "''")
    ps_target = target.replace("'", "''")

    script = (
        "$ErrorActionPreference = 'Stop';"
        "$excel = New-Object -ComObject Excel.Application;"
        "$excel.Visible = $false;"
        "$excel.DisplayAlerts = $false;"
        "try {"
        f"$workbook = $excel.Workbooks.Open('{ps_source}');"
        f"$workbook.SaveAs('{ps_target}', 51);"
        "$workbook.Close($false);"
        "} finally {"
        "$excel.Quit();"
        "[System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null;"
        "}"
    )

    subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", script],
        check=True,
        capture_output=True,
        text=True,
    )
    return target


def ensure_xlsx_for_openpyxl(file_path):
    if Path(file_path).suffix.lower() != ".xls":
        return file_path
    return _convert_xls_to_xlsx_with_excel(file_path)


def read_excel(file_path, *args, **kwargs):
    try:
        return _PANDAS_READ_EXCEL(file_path, *args, **kwargs)
    except Exception as error:
        if not _needs_xls_fallback(file_path, error):
            raise

        try:
            converted_path = _convert_xls_to_xlsx_with_excel(file_path)
            fallback_kwargs = dict(kwargs)
            fallback_kwargs.pop("engine", None)
            return _PANDAS_READ_EXCEL(converted_path, *args, engine="openpyxl", **fallback_kwargs)
        except Exception as fallback_error:
            raise RuntimeError(
                "读取 .xls 文件失败。请安装 xlrd，或将文件另存为 .xlsx 后重试。\n"
                "安装命令：pip install xlrd>=2.0.1\n"
                f"原始错误：{error}\n"
                f"自动转换错误：{fallback_error}"
            ) from fallback_error


def ExcelFile(file_path, *args, **kwargs):
    try:
        return _PANDAS_EXCEL_FILE(file_path, *args, **kwargs)
    except Exception as error:
        if not _needs_xls_fallback(file_path, error):
            raise

        try:
            converted_path = _convert_xls_to_xlsx_with_excel(file_path)
            fallback_kwargs = dict(kwargs)
            fallback_kwargs.pop("engine", None)
            return _PANDAS_EXCEL_FILE(converted_path, *args, engine="openpyxl", **fallback_kwargs)
        except Exception as fallback_error:
            raise RuntimeError(
                "读取 .xls 工作表失败。请安装 xlrd，或将文件另存为 .xlsx 后重试。\n"
                "安装命令：pip install xlrd>=2.0.1\n"
                f"原始错误：{error}\n"
                f"自动转换错误：{fallback_error}"
            ) from fallback_error


def install_pandas_read_excel_patch():
    if pd.read_excel is not read_excel:
        pd.read_excel = read_excel
    if pd.ExcelFile is not ExcelFile:
        pd.ExcelFile = ExcelFile
