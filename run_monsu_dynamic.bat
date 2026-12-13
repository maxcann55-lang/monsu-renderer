@echo off
setlocal
rem Headless batch run (no UI).  For the template dropdown use run_monsu.bat
rem or run_monsu_full_ui.bat instead.
cd /d "%~dp0"
echo === Monsu AI headless batch (all banks) ===
python "%~dp0generate_transactions.py"
if %ERRORLEVEL% neq 0 goto fail
python "%~dp0render_statements.py"
if %ERRORLEVEL% neq 0 goto fail
echo DONE
pause
exit /b 0
:fail
echo FAILED
pause
exit /b %ERRORLEVEL%
endlocal
