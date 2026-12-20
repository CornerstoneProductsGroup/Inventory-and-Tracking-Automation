@echo off
cd /d "%~dp0"
set "PY=%~dp0Inventory Submissions\.venv\Scripts\python.exe"
if not exist "%PY%" set "PY=python"
echo.
echo Reconciliation INSPECT - shows which files and PO columns were found. Writes nothing.
echo.
"%PY%" "Reconciliation\reconcile.py" --inspect
echo.
pause
