@echo off
cd /d %~dp0
set PY=
for %%V in (3.13 3.12 3.14) do (
  if not defined PY (
    py -%%V --version >nul 2>nul && set PY=py -%%V
  )
)
if not defined PY (
  echo Chua co Python 3.13 hoac 3.12. Hay mo Command Prompt va chay lenh: py install 3.13
  echo Sau do bam lai run.bat
  pause
  exit /b 1
)
echo Dang dung: %PY%
%PY% -m pip install -r requirements.txt
%PY% -m streamlit run app.py
pause
