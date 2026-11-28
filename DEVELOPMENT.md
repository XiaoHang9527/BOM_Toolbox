# 开发指南

## 从源码运行

在 Windows 上安装带 Tcl/Tk 的 64 位 Python 3.12。在 PowerShell 中进入仓库根目录，执行：

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements-build.txt
.\.venv\Scripts\python.exe BOM_Toolbox.py
```

这些命令无需运行虚拟环境激活脚本。若缺少 `py`，用同版本 Python 的完整路径执行第一条命令。若出现 Tk 加载错误，可运行 `.\.venv\Scripts\python.exe -m tkinter` 检查 Python 是否装齐 Tcl/Tk。

## 代码结构

| 文件 | 职责 |
| --- | --- |
| `BOM_Toolbox.py` | 唯一的桌面入口；主窗口、工具切换、功能介绍及统一更新。`load_tool()` 在首次进入相应页面时加载工具。 |
| `bom_toolbox_core/BOMSwap.py` | 替代料处理、同料号合并、结果工作簿及打开结果。 |
| `bom_toolbox_core/BOM_Checker.py` | BOM 数据校验、可选 PDF 位号检查及报告导出。 |
| `bom_toolbox_core/bom_comparer.py` | 两份 BOM 的读取、预览、比对及报告导出。 |
| `bom_toolbox_core/shared_config.py` | 统一配置的读写与旧配置迁移。三个工具分别使用 `swap`、`checker`、`comparer` 节。 |
| `bom_toolbox_core/bom_excel_compat.py` | Excel 文件读取兼容和 Windows 下的 `.xls` 转换。 |
| `bom_toolbox_core/optional_dependency_compat.py` | 部分可选依赖缺失时的兼容实现。 |
| `BOM_Toolbox.spec`、`DSC01*.ico` | PyInstaller 打包定义、程序和窗口图标资源。 |

维护界面时，以 `load_tool()` 实际挂载的三个页面为准。发布和运行时只使用主入口，不分别运行子模块。源码模式的统一配置文件生成在项目根目录，EXE 模式则生成在程序旁边；不要提交该文件、日志、带业务数据的工作簿或原理图。

## 打包 Windows EXE

在仓库根目录执行：

```powershell
.\.venv\Scripts\python.exe -m PyInstaller --clean --noconfirm BOM_Toolbox.spec
```

输出为 `dist\BOM_Toolbox.exe`。使用仓库里的 `.spec` 可保留按需导入的工具及依赖、图标资源和无控制台的单文件设置。上面的直接命令不依赖 PowerShell 脚本执行策略。也可在允许脚本执行的环境运行 `.\build_exe.ps1 -Python .\.venv\Scripts\python.exe`。

建议在干净的可写目录启动新 EXE，验证三个页面能在同一窗口内打开。使用脱敏样例检查：

1. 替代料：同组的数字料号与文本料号能匹配；仅合并有变更时生成文件，无变更时不生成；可打开输出文件和目录。
2. 检查：分别运行仅 BOM 检查和带 PDF 的检查，验证报告导出以及 PDF 的打开入口。
3. 比对：用有已知差异的两份 BOM 核对结果，并分别导出 TXT 与 Excel。
4. 主界面：确认「功能介绍」居中且关闭按钮完整，统一更新能读取 GitHub Release。

## 发布新版本

1. 更新 `BOM_Toolbox.py` 中的 `APP_VERSION`，并同步调整侧边栏中显示的发布日期。提交源码后，从该提交重新打包和验证。
2. 在 [GitHub Releases](https://github.com/XiaoHang9527/BOM_Toolbox/releases) 为源码提交创建递增的版本标签（例如 `v1.0.1`）及正式 Release，填写更新说明并附上 `BOM_Toolbox.exe`。已有标签和已发布的安装文件保持不动。
3. 将新版本设为 Latest，从旧版工具箱点击「检查更新」，确认版本、说明及下载链接正确。

更新检查读取仓库的 `/releases/latest` 接口，比较 Release 标签和 `APP_VERSION`，优先打开 Release 中第一个 `.exe` 或 `.zip` 附件的下载链接，不会自动替换正在运行的程序。仅提交 `main` 或仅创建标签不会触发用户端的新版本提示。
