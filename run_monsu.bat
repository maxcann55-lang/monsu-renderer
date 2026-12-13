@echo off
rem Primary launcher: full UI with the template dropdown (root / V2 / V3 /
rem sicknote / payslip layouts).  Select "All templates (bulk)" to generate
rem every bank, or pick one template to pin that layout for the whole run.
cd /d "%~dp0"
python monsufull.py
pause
