@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"
set "PYTHONUTF8=1"
if not exist ".venv\Scripts\python.exe" py -3 -m venv .venv
if errorlevel 1 goto fail
set "PY=.venv\Scripts\python.exe"
"%PY%" -m pip install -r requirements.txt
if errorlevel 1 goto fail
set "RUNID=%RANDOM%"
"%PY%" scripts\layout.py "thesis.docx" "mac.pdf" --out "audit-%RUNID%"
if errorlevel 1 goto fail
type "audit-%RUNID%\review.txt"
choice /M "Check the report first. Try paragraph pagination and spacing on a COPY"
if errorlevel 2 goto end
"%PY%" scripts\layout.py "thesis.docx" "mac.pdf" --repair --out "repair-%RUNID%"
if errorlevel 1 goto fail
type "repair-%RUNID%\result.txt"
goto end
:fail
echo Failed. Check Python, Word, thesis.docx and mac.pdf.
:end
pause
