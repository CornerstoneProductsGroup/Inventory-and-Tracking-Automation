@echo off
cd /d "%~dp0"
set "PY=%~dp0Inventory Submissions\.venv\Scripts\python.exe"
if not exist "%PY%" set "PY=python"
echo.
echo Order Reconciliation - orders vs tracking vs invoices (read-only)
echo.
"%PY%" "Reconciliation\reconcile.py" %*
echo.
pause
