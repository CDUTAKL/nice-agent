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
set "GOAL="
if exist "target-pages.txt" set /p "GOAL="<"target-pages.txt"
if not defined GOAL set /p "GOAL=Target page count (Enter for 96): "
if not defined GOAL set "GOAL=96"
"%PY%" -c "import os,sys; s=os.environ['GOAL']; sys.exit(0 if s.isascii() and s.isdecimal() and 0<int(s)<10000 else 1)"
if errorlevel 1 goto fail
"%PY%" scripts\layout.py "thesis.docx" "mac.pdf" --expected-pages "%GOAL%" --strict --out "audit-%RUNID%"
set "RESULT=%ERRORLEVEL%"
if not "%RESULT%"=="0" if not "%RESULT%"=="2" if not "%RESULT%"=="3" goto fail
if not exist "audit-%RUNID%\review.txt" goto fail
type "audit-%RUNID%\review.txt"
choice /M "Check the report first. Try paragraph pagination and spacing on a COPY"
if errorlevel 2 goto end
"%PY%" scripts\layout.py "thesis.docx" "mac.pdf" --repair --expected-pages "%GOAL%" --strict --out "repair-%RUNID%"
set "RESULT=%ERRORLEVEL%"
if not "%RESULT%"=="0" if not "%RESULT%"=="2" if not "%RESULT%"=="3" goto fail
if not exist "repair-%RUNID%\result.txt" goto fail
type "repair-%RUNID%\result.txt"
goto end
:fail
set "RESULT=1"
echo Failed. Check Python, Word, thesis.docx and mac.pdf.
:end
pause
exit /b %RESULT%
