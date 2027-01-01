@echo off
cd /d "%~dp0"
set PY=python
py -3 --version >nul 2>nul && set PY=py -3
%PY% -m pip install --user -r requirements.txt pyinstaller
if errorlevel 1 goto loi
%PY% dong_goi.py
if errorlevel 1 goto loi
echo Xong. File nam tai dist\TongHopPCGD.exe
pause
exit /b 0
:loi
echo Dong goi khong thanh cong, xem thong bao o tren.
pause
exit /b 1
