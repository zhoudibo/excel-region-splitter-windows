@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"
title Excel Region Split Tool - Build EXE

if not exist ".venv\Scripts\python.exe" (
  echo [INFO] Preparing the runtime first. The application will open once; close it to continue building.
  call run_portable.bat
  if errorlevel 1 exit /b 1
  timeout /t 3 >nul
)

".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto failed
".venv\Scripts\python.exe" -m PyInstaller --noconfirm --clean --onefile --windowed ^
  --name "Excel地区拆分工具" ^
  --collect-all tkinterdnd2 ^
  --hidden-import win32timezone ^
  main.py
if errorlevel 1 goto failed
echo.
echo Build completed: dist\Excel地区拆分工具.exe
pause
exit /b 0

:failed
echo [ERROR] Build failed. Check the messages above.
pause
exit /b 1
