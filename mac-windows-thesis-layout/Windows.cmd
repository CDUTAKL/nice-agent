@echo off
setlocal
cd /d "%~dp0"
set "PYTHONUTF8=1"
if not exist ".venv\Scripts\python.exe" py -3 -m venv .venv
if errorlevel 1 goto fail
set "PY=.venv\Scripts\python.exe"
"%PY%" -m pip install -r requirements.txt
if errorlevel 1 goto fail
"%PY%" scripts\layout.py "thesis.docx" "mac.pdf" --out "audit-%RANDOM%"
if errorlevel 1 goto fail
choice /M "Check the report first. Try local character spacing on a COPY"
if errorlevel 2 goto end
"%PY%" scripts\layout.py "thesis.docx" "mac.pdf" --repair --out "repair-%RANDOM%"
if errorlevel 1 goto fail
goto end
:fail
echo Failed. Check Python, Word, thesis.docx and mac.pdf.
:end
pause
