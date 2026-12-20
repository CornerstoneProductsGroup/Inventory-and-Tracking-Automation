@echo off
cd /d "%~dp0Inventory Submissions"
set "PY=%~dp0Inventory Submissions\.venv\Scripts\python.exe"
if not exist "%PY%" set "PY=python"
:MENU
echo.
echo ============================================================
echo   Run History
echo ============================================================
echo   1  Last 15 runs
echo   2  Failure rate per step (last 30 days)
echo   3  Details of one run
echo   4  Where is the database?
echo   Q  Quit
echo.
choice /C 1234Q /N /M "Press 1, 2, 3, 4 or Q: "
if errorlevel 5 goto :EOF
if errorlevel 4 ( "%PY%" -m automation.run_history --where & goto MENU )
if errorlevel 3 goto SHOW
if errorlevel 2 ( "%PY%" -m automation.run_history --stats 30 & goto MENU )
"%PY%" -m automation.run_history --last 15
goto MENU
:SHOW
set /p "RID=Run id (first few characters are enough): "
"%PY%" -m automation.run_history --show "%RID%"
goto MENU
