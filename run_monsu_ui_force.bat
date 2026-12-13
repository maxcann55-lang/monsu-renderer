@echo off
rem Previously killed every python.exe before launching, which could destroy
rem a statement mid-write.  This now just opens the full UI like the other
rem launchers.  Close any existing Monsu window first if you need a restart.
cd /d "%~dp0"
python monsufull.py
pause
