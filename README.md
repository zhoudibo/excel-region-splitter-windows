# Excel 多 Sheet 通用拆分工具

[![Windows 11](https://img.shields.io/badge/Windows-10%20%7C%2011-0078D4?logo=windows)](https://www.microsoft.com/windows/)
[![macOS](https://img.shields.io/badge/macOS-Intel%20%7C%20Apple%20Silicon-111111?logo=apple)](https://www.apple.com/macos/)
[![Python](https://img.shields.io/badge/Python-3.10--3.12-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

跨 Windows 11 与 macOS 的本地 Excel 单列拆分工具。每个 Sheet 只需选择一个拆分列，列中的地区、经理、部门、门店等实际值会直接成为输出文件标识，不需要主字段、辅助字段或对应关系映射。工具通过本机 Excel/WPS 处理完整副本，最大化保留字体、颜色、背景、边框、公式、合并单元格、图片、图表和打印设置。

> [English README](README_EN.md)

## 适用场景

- 各 Sheet 的表头行数和拆分列不同；每个 Sheet 只能选一个拆分列；
- 一个 Sheet 中纵向存在多张独立表格；
- 一条记录包含多个负责人，例如 `经理甲/经理乙`，需要同时进入两个目标文件；
- 某些 Sheet 参与拆分，某些完整保留，某些不输出；
- 目标无数据时，可保留仅含结构/表头的空表或删除整个 Sheet；
- 拆分后不能出现筛选产生的空白数据行。

## 为什么格式保真度更高

工具不会用 Python 重新创建单元格，而是：

```mermaid
flowchart LR
    A["完整复制源工作簿"] --> B["本机 Excel/WPS 打开副本"]
    B --> C["识别 Sheet 内每张表"]
    C --> D["从下往上删除不匹配行"]
    D --> E["原位保存目标文件与日志"]
```

保留数据行不被重写。因此字体、填充、边框、数字格式、条件格式、数据验证、批注、图片、图表、形状、行高、列宽、冻结窗格与页面设置均由 Office 自身保存。删除整行会让下方内容上移，这是消除拆分空行所必需的。

## 功能

| 功能 | 说明 |
|---|---|
| 跨平台 | Windows 10/11；macOS Intel 与 Apple Silicon |
| Office 后端 | Windows：Microsoft Excel，失败后尝试 WPS；macOS：Microsoft Excel for Mac |
| 文件选择 | 图形界面选择或拖拽 `.xlsx`、`.xlsm`、`.xls` |
| Sheet 三种模式 | 拆分、保留、不保留 |
| 单列直拆 | 每个拆分 Sheet 只选择一列，列值直接作为输出目标 |
| 多表识别 | 自动识别同一 Sheet 内多组表头，也可手动配置多张表 |
| 重叠关系 | 支持 `/`、`、`、逗号、分号、竖线、`+` 等分隔符 |
| 空表策略 | 每个 Sheet 可选保留空表或删除 Sheet |
| 文件名模板 | 支持 `{value}`；例如 `华北.xlsx` |
| 配置模板 | 规则可导入/导出 JSON，下次复用 |
| 自动输出 | 源文件旁创建 `拆分结果_时间戳` |
| 运行日志 | 生成拆分值、Sheet、模式、表格数和行数统计 |
| 完整预检 | 检查列范围、表格识别、空值比例及跨 Sheet 拆分值覆盖 |
| 安全容错 | 自动兼容空格、全角/半角、英文大小写及数字文本差异；不擅自模糊合并 |

## 输入规则

读取文件后，为每个需要处理的 Sheet 选择：处理方式、唯一拆分列、表头行（可选）和无数据策略。程序直接读取所选列的数据，例如选择 A 列后，`华北`、`华东` 会生成 `华北.xlsx`、`华东.xlsx`。不再读取或要求“对应关系”Sheet。

同一 Sheet 有多张特殊表时，可在手动配置栏填写：

```text
拆分列：A
表头行：1-3;10;20-22
```

分号分隔的表头范围分别对应三张纵向表，三张表都使用该 Sheet 唯一选择的 A 列拆分。
可直接复制并修改 [通用 JSON 规则示例](examples/general-template.json)。

## 使用方式

### Windows 11

推荐从 GitHub Actions/Release 下载 Windows x64 EXE，双击运行。源码方式可双击 `run_portable.bat`；首次运行会准备 Python 环境并安装依赖。构建 EXE 使用 `build_exe.bat`。

要求安装 Microsoft Excel 桌面版，或带 COM/VBA 组件的 WPS 表格完整版。运行前先关闭源工作簿。

### macOS

下载与芯片匹配的应用：Intel 或 Apple Silicon。首次打开未签名的本地构建时，可在 Finder 中右键应用并选择“打开”。首次读取 Excel 时，在“系统设置 → 隐私与安全性 → 自动化”中允许本工具控制 Microsoft Excel。

源码构建：

```bash
chmod +x build_macos.sh
./build_macos.sh
```

macOS 必须安装 Microsoft Excel for Mac；WPS for Mac 不提供本工具所需的等价自动化能力。

若出现 `-1743`，表示 macOS 自动化权限被拒绝。V2.2.1 会一键打开“隐私与安全性 → 自动化”；新安装包使用固定 Bundle ID `com.zhoudibo.excelmultisheetsplitter`，更新版本后权限识别更稳定。

## 输出

```text
源文件所在目录/
├─ 部门整体数据.xlsx
└─ 拆分结果_20260815_153000/
   ├─ 华北一区.xlsx
   ├─ 华北二区.xlsx
   ├─ 华东一区.xlsx
   └─ 拆分日志.xlsx
```

源文件只读打开，程序始终修改副本，不覆盖源文件。

## 验证

仓库包含匿名工作簿 `tests/fixtures/anonymous_multi_sheet.xlsx`，覆盖：多行表头、单 Sheet 多表、重叠经理、单目标空表策略、保留含图表 Sheet、公式及多种样式。

```bash
python -m unittest discover -s tests -v
python -m compileall -q region_split
```

当前测试还会验证单列多表识别、多值重复进入多个输出、旧版规则迁移及删除计划。GitHub Actions 在 Windows 和 macOS、Python 3.11/3.12 上运行测试，并可构建 Windows x64、macOS Intel、macOS Apple Silicon 三种便携包。

## 限制与安全

- 加密、工作簿结构保护、外部系统强制占用的文件需先解除限制；
- Excel/WPS 对删除行时公式、合并区域和图表引用的调整规则仍以桌面软件本身为准，重要文件请先备份；
- Mac 与 Windows 便携包需分别构建，不能用同一个二进制跨系统运行；
- 所有数据仅在本机处理，不上传网络；错误日志位于系统临时目录。

## 开发、贡献与许可证

从源码运行需要 Python 3.10–3.12：

```bash
python -m venv .venv
python -m pip install -r requirements.txt
python main.py
```

贡献前请阅读 [CONTRIBUTING.md](CONTRIBUTING.md)。项目使用 [MIT License](LICENSE)。

SEO keywords: Excel split tool, Excel splitter, split Excel by column, Excel format preservation, Excel COM automation, WPS automation, macOS Excel automation, Excel 批量拆分, Excel 按地区拆分, Excel 按经理拆分, Excel 保留格式拆分, 多 Sheet 拆分, 单 Sheet 多表格筛选, WPS 表格拆分工具。
