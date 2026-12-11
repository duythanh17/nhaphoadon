@echo off
cd /d %~dp0
set PY=
for %%V in (3.13 3.12 3.14) do (
  if not defined PY (
    py -%%V --version >nul 2>nul && set PY=py -%%V
  )
)
if not defined PY (
  echo Chua co Python 3.13 hoac 3.12. Chay: py install 3.13
  exit /b 1
)
%PY% auto_weekly.py >> tuan_chay.log 2>&1
