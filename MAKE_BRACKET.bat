@echo off
rem Double-click, describe the part, approve the form.
cd /d "%~dp0"
where py >nul 2>nul && (py -3 tools\make_bracket.py %*) || (python tools\make_bracket.py %*)
pause
