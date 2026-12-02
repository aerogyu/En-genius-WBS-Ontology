@echo off
rem Turn an OLD-structure WBS Excel (Lv3 = Tollgate / development phase) into the NEW structure (v0.8):
rem   Lv3 phase rows removed, Lv4 becomes Lv3 (SAS) and same-name SAS under one Lv2 are merged, Lv5 -> Lv4, Lv6 -> Lv5.
rem   Dates, durations, Man Hours, deliverables stay as they are; links on removed rows are moved down. The original is never changed.
rem   Drag the OLD WBS .xlsx onto this file -> <original>_(new structure).xlsx next to it (next free _v02 ...).
rem   Then drag that new file onto import.bat (server) or build.bat (viewer HTML). The 5-level names are picked automatically.
rem   Keep the phases as 0-day rows (Tollgate milestones):  scripts\reshape.bat <file.xlsx> --tollgate
rem   or: scripts\reshape.bat <file.xlsx> [--out FILE] [--tollgate] [--no-phase-tag] [--sheet NAME]
rem This .bat is ASCII-only on purpose: cmd reads .bat files as cp949 on Korean Windows.
setlocal
cd /d "%~dp0.."
call "%~dp0env.bat"
if not exist "%PY%" goto :no_py
if "%~1"=="" goto :no_file
"%PY%" -m engenius_wbs reshape %*
set RC=%errorlevel%
echo.
if "%RC%"=="0" echo [reshape] RESULT: OK  (rc=0) - the new Excel is printed above
if not "%RC%"=="0" echo [reshape] RESULT: rc=%RC%
pause
exit /b %RC%

:no_file
echo [NG] Drag the OLD WBS .xlsx file onto reshape.bat
pause
exit /b 2

:no_py
echo [NG] Python not found: %PY%
echo      Set TOOL_ONTO_DIR in scripts\env.bat to the Tool ontology folder (it has .venv).
pause
exit /b 2
