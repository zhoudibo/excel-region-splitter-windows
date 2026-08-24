#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"

PYTHON_BIN="${PYTHON_BIN:-python3}"
VENV_DIR="${VENV_DIR:-.venv}"
"$PYTHON_BIN" -m venv "$VENV_DIR"
source "$VENV_DIR/bin/activate"
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m PyInstaller --noconfirm --clean --windowed --name "Excel多Sheet拆分工具" \
  --osx-bundle-identifier "com.zhoudibo.excelmultisheetsplitter" \
  --collect-all tkinterdnd2 \
  --hidden-import appscript \
  main.py

/usr/libexec/PlistBuddy -c "Add :NSAppleEventsUsageDescription string 需要控制 Microsoft Excel 以复制工作簿并按列拆分数据。" \
  "dist/Excel多Sheet拆分工具.app/Contents/Info.plist" 2>/dev/null || \
/usr/libexec/PlistBuddy -c "Set :NSAppleEventsUsageDescription 需要控制 Microsoft Excel 以复制工作簿并按列拆分数据。" \
  "dist/Excel多Sheet拆分工具.app/Contents/Info.plist"
codesign --force --deep --sign - "dist/Excel多Sheet拆分工具.app"

echo "Build completed: dist/Excel多Sheet拆分工具.app"
