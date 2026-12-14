@echo off
setlocal
for %%I in ("%~dp0..") do set "BASE_DIR=%%~fI\"
pushd "%BASE_DIR%" >nul 2>&1 || cd /d "%BASE_DIR%"
set "X_AUTO_DM_BASE_DIR=%BASE_DIR%"
title X Auto DM Diagnostics

set "PY="
if exist "%BASE_DIR%.venv\Scripts\python.exe" set "PY=%BASE_DIR%.venv\Scripts\python.exe"
if not defined PY if exist "%BASE_DIR%venv\Scripts\python.exe" set "PY=%BASE_DIR%venv\Scripts\python.exe"
if not defined PY where py >nul 2>&1 && set "PY=py"
if not defined PY where python >nul 2>&1 && set "PY=python"
if not defined PY (
    if exist "%LocalAppData%\Programs\Python\Python313\python.exe" set "PY=%LocalAppData%\Programs\Python\Python313\python.exe"
    if exist "%LocalAppData%\Programs\Python\Python312\python.exe" set "PY=%LocalAppData%\Programs\Python\Python312\python.exe"
    if exist "%LocalAppData%\Programs\Python\Python311\python.exe" set "PY=%LocalAppData%\Programs\Python\Python311\python.exe"
    if exist "%LocalAppData%\Programs\Python\Python310\python.exe" set "PY=%LocalAppData%\Programs\Python\Python310\python.exe"
    if exist "C:\Python312\python.exe" set "PY=C:\Python312\python.exe"
    if exist "C:\Python311\python.exe" set "PY=C:\Python311\python.exe"
)

if not defined PY (
    echo ========================================================
    echo  [ERROR] Python is not installed.
    echo  Opening Microsoft Store...
    echo ========================================================
    start ms-windows-store://pdp/?productid=9NCVDN91XZQP
    popd >nul 2>&1
    pause
    exit /b 1
)

set "DIAG_PY=%BASE_DIR%python\diagnose.py"
if not exist "%DIAG_PY%" set "DIAG_PY=%BASE_DIR%diagnose.py"
"%PY%" "%DIAG_PY%"
popd >nul 2>&1
pause
