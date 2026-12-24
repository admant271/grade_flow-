@echo off
setlocal
cd /d "%~dp0"
title GradeFlow
set "PYTHONUTF8=1"
if exist ".venv\Scripts\python.exe" goto check
if exist ".venv\bin\python.exe" goto check
echo Creating an isolated Python environment...
python -m venv .venv
if errorlevel 1 goto failed
:check
set "PY=.venv\Scripts\python.exe"
if not exist "%PY%" set "PY=.venv\bin\python.exe"
"%PY%" -c "import flask, openpyxl, pypdf; from importlib.metadata import version; from pathlib import Path; assert all(version(p)==v for p,v in (line.strip().split('==') for line in Path('requirements.txt').read_text().splitlines() if line.strip()))" >nul 2>&1
if not errorlevel 1 goto launch
echo Installing dependencies...
"%PY%" -m pip install -r requirements.txt
if errorlevel 1 goto failed
:launch
"%PY%" app.py --open
if errorlevel 1 goto failed
exit /b 0
:failed
echo Check Python 3.12, the dependency installation and the local port.
pause
exit /b 1
