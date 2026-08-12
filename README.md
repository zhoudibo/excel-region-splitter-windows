# Excel 地区拆分工具｜Excel Region Splitter for Windows

[![Windows 11](https://img.shields.io/badge/Windows-10%20%7C%2011-0078D4?logo=windows)](https://www.microsoft.com/windows/)
[![Python](https://img.shields.io/badge/Python-3.10--3.12-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![Excel](https://img.shields.io/badge/Microsoft%20Excel-COM-217346?logo=microsoftexcel&logoColor=white)](https://www.microsoft.com/microsoft-365/excel)
[![WPS](https://img.shields.io/badge/WPS%20Spreadsheet-Compatible-D32F2F)](https://www.wps.com/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

一款面向 Windows 10/11 的开源 Excel 文件拆分工具：按照地区、区域经理或两者映射关系，将一个包含多个 Sheet、甚至单个 Sheet 内多个表格的工作簿，批量拆分为多个 Excel 文件，并最大程度保留原始字体、颜色、背景、边框、合并单元格、条件格式、图片、图表与打印设置。

> English documentation: [README_EN.md](README_EN.md)

## 为什么使用它

常见 Python Excel 库会重新创建单元格，复杂报表拆分后容易丢失格式。本工具采用 Windows COM 自动化：先完整复制原工作簿，再调用本机 Microsoft Excel 或 WPS 表格删除不匹配的数据行。保留的数据单元格不会被重建。

适合这些场景：

- 销售报表按地区、区域、分公司或经理拆分；
- 人事、医院、渠道、门店、客户明细按组织归属批量导出；
- 一个 Excel 有多个 Sheet，每个 Sheet 的表头和拆分列不同；
- 一个 Sheet 内纵向排列多张表，每张表均需独立筛选；
- 一条记录包含多个经理，例如 `经理甲/经理乙`，需要同时进入多个输出文件；
- 拆分后必须保留 Excel/WPS 原始格式和对象。

## 核心功能

| 功能 | 说明 |
|---|---|
| 图形界面 | 选择或拖拽 `.xlsx`、`.xlsm`、`.xls` 文件 |
| 自动映射 | 读取 `对应关系` Sheet：A 列地区，B 列经理 |
| 三种 Sheet 模式 | `拆分`、`保留`、`不保留` |
| 多表格识别 | 自动识别同一 Sheet 中多组“地区/地区经理”表头 |
| 多经理重叠 | 支持 `/`、`、`、逗号、分号等分隔符 |
| 删除空行 | 从下往上删除不匹配的数据行，避免输出空白行 |
| 空表策略 | 无目标地区数据时可保留空表或删除整个 Sheet |
| 高保真 | 复制整个工作簿后原位处理，不用 openpyxl 重建单元格 |
| 自动输出 | 输出到源文件目录下的 `拆分结果_时间戳` 文件夹 |
| 拆分日志 | 生成地区、经理、Sheet、保留/移除行数统计 |
| Excel/WPS 回退 | Excel 无法打开时自动尝试 WPS COM |

## 快速开始

### 方法一：便携启动（推荐）

1. 下载或克隆仓库。
2. 双击 `run_portable.bat`。
3. 若 Win11 未安装 Python，脚本会通过 `winget` 安装 Python 3.12。
4. 工具打开后拖入 Excel，确认每个 Sheet 的模式，然后点击“一键开始拆分”。

首次运行需要联网安装依赖；以后可离线使用。Excel 数据不会上传到服务器。

### 方法二：构建单文件 EXE

双击：

```bat
build_exe.bat
```

完成后运行：

```text
dist\Excel地区拆分工具.exe
```

## Excel 文件要求

工作簿必须包含名为 `对应关系` 的 Sheet：

| A 列：地区 | B 列：地区经理 |
|---|---|
| 华北一区 | 经理甲 |
| 华北二区 | 经理乙 |
| 华东一区 | 经理丙 |

业务 Sheet 的表头可使用：`地区`、`区域`、`大区`、`所属地区`、`地区经理`、`经理`、`负责人` 等。界面可为每个 Sheet 选择自动识别、按地区、按经理或地区+经理。

## 输出示例

```text
源文件所在目录/
├─ 部门整体数据.xlsx
└─ 拆分结果_20260812_153000/
   ├─ 华北一区_经理甲.xlsx
   ├─ 华北二区_经理乙.xlsx
   ├─ 华东一区_经理丙.xlsx
   └─ 拆分日志.xlsx
```

## 格式保留原理

```mermaid
flowchart LR
    A[原始 Excel] --> B[完整复制工作簿]
    B --> C[Excel/WPS COM 打开副本]
    C --> D[识别每个 Sheet 和表格]
    D --> E[从下往上删除不匹配数据行]
    E --> F[保存地区文件与拆分日志]
```

保留的数据行不会被重写，因此可最大程度保留：

- 字体、字号、字体颜色、背景填充、边框、对齐与数字格式；
- 合并单元格、行高、列宽、隐藏、分组、冻结窗格；
- 条件格式、数据验证、图片、图表、形状、打印区域与页面设置。

删除整行会让下方内容上移，这是消除拆分空行所必需的。标题、说明、合计等无法归类的结构行默认保留。

## 环境要求

- Windows 10/11 64 位；
- Microsoft Excel 桌面版，或支持 COM/VBA 的 WPS 表格桌面版；
- 源文件未加密、未启用工作簿结构保护，并在运行前关闭；
- 从源码运行需要 Python 3.10–3.12。

macOS、网页版 Excel 和网页版 WPS 不支持 Windows COM 高保真拆分。

## 本地开发与测试

```powershell
py -3.12 -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python -m unittest discover -s tests -v
python main.py
```

## 隐私与安全

- 工具完全在本机运行，不上传 Excel 数据；
- 仓库不包含任何真实业务工作簿或客户数据；
- 错误日志位于 `%TEMP%\Excel地区拆分工具.log`，分享日志前请检查文件路径信息；
- 建议先备份原始文件。程序始终处理副本，不覆盖源工作簿。

## 常见问题

### 提示 Python was not found

使用 `run_portable.bat`，它会优先通过 Win11 的 `winget` 自动安装 Python 3.12。单位电脑若限制安装，请联系管理员。

### 读取失败或只安装了 WPS

工具会先尝试 `Excel.Application`，失败后尝试 WPS 的 `ket.Application`。WPS 精简版可能不含 COM/VBA，需要安装完整版本或相关组件。

### 输出仍有空白行

保持勾选“删除拆分产生的空白数据行”。工具只删除已识别为其他地区的数据行，不删除原表本身已有的标题间隔或说明行。

## 贡献

欢迎提交 Issue 和 Pull Request。请先阅读 [CONTRIBUTING.md](CONTRIBUTING.md)。

## 许可证

[MIT License](LICENSE)

---

SEO keywords: Excel split tool, Excel splitter, split Excel by column, split workbook by region, WPS Excel automation, Windows Excel COM, Excel 批量拆分, Excel 按地区拆分, Excel 按经理拆分, Excel 保留格式拆分, WPS 表格拆分工具, 多 Sheet 拆分, 多表格筛选。

