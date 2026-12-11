@echo off
rem Cai dat chay tu dong moi tuan. Sua NGAY (MON TUE WED THU FRI SAT SUN) va GIO neu muon.
set NGAY=MON
set GIO=08:00
schtasks /Create /TN "HoaDon3tsoft" /TR "\"%~dp0tuan_chay.bat\"" /SC WEEKLY /D %NGAY% /ST %GIO% /F
if errorlevel 1 (echo Cai dat KHONG thanh cong. Thu chuot phai - Run as administrator.) else (echo Da cai dat: moi tuan vao %NGAY% luc %GIO%.)
pause
