@echo off
setlocal
for %%I in ("%~dp0..") do set "BASE_DIR=%%~fI\"
pushd "%BASE_DIR%" >nul 2>&1 || cd /d "%BASE_DIR%"
title X Auto DM Tool - Setup
set "X_AUTO_DM_BASE_DIR=%BASE_DIR%"

set "PY="
if exist "%BASE_DIR%.venv\Scripts\python.exe" set "PY=%BASE_DIR%.venv\Scripts\python.exe"
if not defined PY if exist "%BASE_DIR%venv\Scripts\python.exe" set "PY=%BASE_DIR%venv\Scripts\python.exe"
if not defined PY where py >nul 2>&1 && set "PY=py"
if not defined PY where python >nul 2>&1 && set "PY=python"
if not defined PY if exist "%LocalAppData%\Programs\Python\Python313\python.exe" set "PY=%LocalAppData%\Programs\Python\Python313\python.exe"
if not defined PY if exist "%LocalAppData%\Programs\Python\Python312\python.exe" set "PY=%LocalAppData%\Programs\Python\Python312\python.exe"
if not defined PY if exist "%LocalAppData%\Programs\Python\Python311\python.exe" set "PY=%LocalAppData%\Programs\Python\Python311\python.exe"
if not defined PY if exist "%LocalAppData%\Programs\Python\Python310\python.exe" set "PY=%LocalAppData%\Programs\Python\Python310\python.exe"
if not defined PY if exist "C:\Python312\python.exe" set "PY=C:\Python312\python.exe"
if not defined PY if exist "C:\Python311\python.exe" set "PY=C:\Python311\python.exe"

if not defined PY goto :NoPython

set "REQ_FILE=%BASE_DIR%python\requirements.txt"
if not exist "%REQ_FILE%" set "REQ_FILE=%BASE_DIR%requirements.txt"

echo ========================================================
echo   Installing packages and Playwright Chromium...
echo ========================================================
"%PY%" -m pip install -r "%REQ_FILE%"
"%PY%" -m playwright install --force chromium
echo.
echo [Setup completed] Starting application...
set "ENTRY_PY=%BASE_DIR%python\gui_launcher.py"
if not exist "%ENTRY_PY%" set "ENTRY_PY=%BASE_DIR%gui_launcher.py"
start "" /D "%BASE_DIR%" "%PY%" "%ENTRY_PY%"
popd >nul 2>&1
exit /b 0

:NoPython
echo ========================================================
echo  [ERROR] Python is not installed.
echo  Opening Microsoft Store to install Python 3.12...
echo ========================================================
start ms-windows-store://pdp/?productid=9NCVDN91XZQP
popd >nul 2>&1
pause
exit /b 1
