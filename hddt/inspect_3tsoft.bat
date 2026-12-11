@echo off
cd /d %~dp0
where py >nul 2>nul && (set PY=py) || (set PY=python)
%PY% -m pip install pywinauto
%PY% inspect_3tsoft.py
pause
