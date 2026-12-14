@echo off
setlocal
cd /d "%~dp0"
set "DEKANAT_PYTHON=.venv\Scripts\python.exe"
if not exist "%DEKANAT_PYTHON%" (
  python -m venv .venv || goto fail
)
"%DEKANAT_PYTHON%" -c "import flask, docx" >nul 2>&1
if errorlevel 1 "%DEKANAT_PYTHON%" -m pip install -r requirements.txt || goto fail
"%DEKANAT_PYTHON%" -B app.py
if not errorlevel 1 exit /b
:fail
pause
