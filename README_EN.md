# Excel Region Splitter for Windows

Excel Region Splitter is an open-source Windows desktop tool that splits multi-sheet Excel workbooks by region, manager, or a region-manager mapping while preserving the original workbook formatting and embedded objects as closely as possible.

Unlike tools that rebuild spreadsheets cell by cell, this project copies the complete workbook and automates Microsoft Excel or WPS Spreadsheet through Windows COM. It then removes non-matching data rows from each copy.

## Features

- Desktop GUI with file picker and drag-and-drop.
- Reads region-manager mappings from a `对应关系` worksheet.
- Per-sheet modes: Split, Keep, or Exclude.
- Detects multiple tables inside one worksheet.
- Supports overlapping managers such as `Manager A/Manager B`.
- Deletes filtered rows bottom-up to avoid blank output rows.
- Keeps or removes empty worksheets by configuration.
- Preserves fonts, colors, fills, borders, number formats, merged cells, conditional formatting, images, charts, and print settings through native Office automation.
- Creates timestamped output folders and a split log workbook.
- Tries Microsoft Excel first and falls back to WPS Spreadsheet COM.

## Requirements

- 64-bit Windows 10 or Windows 11.
- Microsoft Excel desktop or a WPS Spreadsheet edition with COM/VBA support.
- Python 3.10–3.12 when running from source.

## Quick Start

Double-click `run_portable.bat`. On Windows 11, it can install Python 3.12 through `winget` when Python is missing. Then drag an Excel file into the application, configure each worksheet, and start the split.

To build a standalone executable, run `build_exe.bat`. The output is `dist\Excel地区拆分工具.exe`.

## Mapping Worksheet

The workbook must contain a worksheet named `对应关系`. Column A contains regions; column B contains managers.

## Privacy

All processing happens locally. Workbook data is never uploaded. The repository contains no customer workbooks or production data.

## License

MIT License.

