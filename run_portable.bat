@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"
title Excel Region Split Tool - Setup and Run

call :find_python
if defined PY_EXE goto python_ready

echo [INFO] Python was not found on this Windows 11 computer.
echo [INFO] The tool will now install Python 3.12 for the current user.
where winget.exe >nul 2>nul
if errorlevel 1 goto no_winget

winget install --id Python.Python.3.12 -e --scope user --silent --accept-package-agreements --accept-source-agreements
if errorlevel 1 goto install_failed

call :find_python
if not defined PY_EXE goto install_failed

:python_ready
echo [INFO] Python: %PY_EXE% %PY_ARGS%
if not exist ".venv\Scripts\python.exe" (
  echo [1/3] Creating private runtime...
  "%PY_EXE%" %PY_ARGS% -m venv .venv
  if errorlevel 1 goto venv_failed
  echo [2/3] Installing dependencies. Internet is required only this first time...
  ".venv\Scripts\python.exe" -m pip install --upgrade pip
  ".venv\Scripts\python.exe" -m pip install -r requirements.txt
  if errorlevel 1 goto dependency_failed
)
echo [3/3] Starting Excel region split tool...
start "" ".venv\Scripts\pythonw.exe" main.py
exit /b 0

:find_python
set "PY_EXE="
set "PY_ARGS="
where py.exe >nul 2>nul
if not errorlevel 1 (
  py -3.12 -c "import sys" >nul 2>nul
  if not errorlevel 1 (
    set "PY_EXE=py"
    set "PY_ARGS=-3.12"
    exit /b 0
  )
  py -3 -c "import sys" >nul 2>nul
  if not errorlevel 1 (
    set "PY_EXE=py"
    set "PY_ARGS=-3"
    exit /b 0
  )
)
for %%P in (
  "%LocalAppData%\Programs\Python\Python312\python.exe"
  "%LocalAppData%\Programs\Python\Python311\python.exe"
  "%ProgramFiles%\Python312\python.exe"
  "%ProgramFiles%\Python311\python.exe"
) do if exist "%%~P" (
  set "PY_EXE=%%~P"
  exit /b 0
)
exit /b 0

:no_winget
echo.
echo [ERROR] winget is unavailable. Install "App Installer" from Microsoft Store,
echo then run this file again. Alternatively install 64-bit Python 3.12 from python.org.
goto failed

:install_failed
echo.
echo [ERROR] Automatic Python installation failed.
echo Install 64-bit Python 3.12 from https://www.python.org/downloads/windows/
echo Select "Add python.exe to PATH", then run this file again.
goto failed

:venv_failed
echo.
echo [ERROR] Could not create the private Python environment.
goto failed

:dependency_failed
echo.
echo [ERROR] Dependency installation failed. Check the Internet connection and retry.
goto failed

:failed
echo.
pause
exit /b 1
