# Cross-platform Excel Multi-Sheet Splitter

A local desktop tool for Windows 10/11 and macOS that splits complex Excel workbooks by one selected column per worksheet. Values in that column become output identifiers directly, with no primary field, auxiliary field, or mapping sheet required. It copies the complete workbook and lets desktop Excel/WPS delete non-matching rows, preserving existing cells and workbook objects instead of rebuilding them.

## Highlights

- File picker and drag-and-drop for `.xlsx`, `.xlsm`, and `.xls`.
- Per-sheet modes: Split, Keep, or Exclude.
- Exactly one split column per worksheet; direct value discovery with no mapping.
- Automatic or manual detection of multiple tables in one worksheet.
- Multi-value rows such as `Manager A/Manager B` are included in both outputs.
- Per-sheet empty-output policy: keep the formatted empty sheet or remove it.
- Reusable JSON rule templates and a `{value}` filename template.
- Timestamped output folder and detailed split log.
- Full preflight for column bounds, table detection, blank split cells, and value coverage across worksheets.
- Safe tolerance for whitespace, full-width/half-width forms, ASCII case, and numeric text; no unsafe fuzzy merging.
- Windows uses Microsoft Excel COM and falls back to WPS COM; macOS uses Microsoft Excel for Mac through xlwings/appscript.

## Formatting strategy

The source workbook is copied byte-for-byte for every target. Native Office automation then deletes non-matching rows bottom-up. Kept cells are never recreated, so fonts, fills, borders, number formats, formulas, merged cells, conditional formatting, validation, comments, images, charts, shapes, dimensions, freeze panes, and print settings remain under Office's native save behavior.

## Requirements

- Windows 10/11 with desktop Microsoft Excel or a WPS edition that exposes COM/VBA; or
- macOS Intel/Apple Silicon with Microsoft Excel for Mac and Automation permission;
- Python 3.10–3.12 only when running from source.

## Build and test

Windows: run `build_exe.bat`. macOS: run `./build_macos.sh`.

```bash
python -m unittest discover -s tests -v
python -m compileall -q region_split
```

The anonymized fixture covers multi-row headers, multiple tables per sheet, overlapping managers, empty-sheet handling, formulas, styles, and a preserved chart sheet. GitHub Actions tests Windows/macOS and can build Windows x64, macOS Intel, and macOS Apple Silicon artifacts.

## Privacy

Processing is fully local. Source workbooks are opened read-only and never overwritten. No workbook data is uploaded.

## License

MIT License.
