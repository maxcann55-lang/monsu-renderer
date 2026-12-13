@echo off
rem Full UI launcher (same app as run_monsu.bat): template dropdown,
rem live output log and bulk generation.
rem
rem Do NOT taskkill python.exe here: a full generate+render run takes 15+
rem minutes, and killing every Python process silently destroyed statements
rem mid-write. Close the window instead if the UI needs restarting.
cd /d "%~dp0"
python monsufull.py
pause
