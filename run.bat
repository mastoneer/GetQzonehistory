@echo off
chcp 65001 >nul
cd /d "%~dp0"

if exist ".venv\Scripts\python.exe" (
    set "PY=.venv\Scripts\python.exe"
) else (
    where python >nul 2>nul
    if errorlevel 1 (
        set "PY=py -3"
    ) else (
        set "PY=python"
    )
)

%PY% main.py %*
if errorlevel 1 pause
