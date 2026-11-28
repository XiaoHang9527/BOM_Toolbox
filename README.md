# BOM 工具箱

BOM 工具箱是一个 Windows 桌面程序，提供 BOM 替代料、BOM 检查和 BOM 比对。三个工具在同一窗口内切换，共用配置文件和更新入口。

## 下载使用

在 [GitHub Releases](https://github.com/XiaoHang9527/BOM_Toolbox/releases/latest) 下载 `BOM_Toolbox.exe`。把它放在有写入权限的目录后双击运行，无需另外安装 Python。主界面的「检查更新」用于查看工具箱的新版本。

| 工具 | 功能 |
| --- | --- |
| BOM 替代料 | 根据替代料关系表补充替代料并合并位号；也可以只选择一份 BOM，合并其中相同物料的位号。如果仅合并且没有变更，则不生成新文件。 |
| BOM 检查 | 检查 BOM 中的重复位号、数量等问题。可选 PDF 原理图，核对位号并生成标注后的 PDF。报告可保存为 TXT 或 Excel。 |
| BOM 比对 | 预览基准 BOM 和对比 BOM，检查物料、位号、数量和描述等差异。结果可保存为 TXT 或 Excel。 |

日常使用推荐 `.xlsx`。旧版 `.xls` 的部分处理流程（例如替代料工具的 BOM 输入）需要安装 Microsoft Excel 以便自动转换，也可以先另存为 `.xlsx`。表头与默认字段不一致时，可在相应工具的设置中调整映射。

## 配置与反馈

工具设置保存在 `BOM_Toolbox.exe` 同目录的 `bom_toolbox_config.json`。更换 EXE 时可以保留它。反馈问题时，请说明工具箱版本、所用工具、输入格式、操作步骤和报错；需要示例时，请使用脱敏数据。

本仓库主分支用于维护源码和说明，已打包版本见 Releases。要从源码运行、重建 EXE 或发布后续版本，请参阅[开发指南](DEVELOPMENT.md)。
