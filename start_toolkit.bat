@echo off
title Ultimate Toolkit - Om Patel
cd /d "%~dp0"

if exist "Antigravity_Enterprise_Toolkit.exe" (
    start "" "Antigravity_Enterprise_Toolkit.exe"
    exit
)

if exist "dist\Antigravity_Enterprise_Toolkit\Antigravity_Enterprise_Toolkit.exe" (
    start "" "dist\Antigravity_Enterprise_Toolkit\Antigravity_Enterprise_Toolkit.exe"
    exit
)

where pythonw >nul 2>nul
if %ERRORLEVEL% EQU 0 (
    start "" pythonw run_toolkit.py
    exit
)

python run_toolkit.py
if %ERRORLEVEL% NEQ 0 (
    py -3 run_toolkit.py
)
