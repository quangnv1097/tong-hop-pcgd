@echo off
cd /d "%~dp0"
if not exist app.py (
  echo Hay giai nen file zip truoc, roi chay lai file nay trong thu muc da giai nen.
  pause
  exit /b 1
)
set PY=
py -3 -c "import tkinter" >nul 2>nul && set PY=py -3
if not defined PY (python -c "import tkinter" >nul 2>nul && set PY=python)
if not defined PY (
  echo May chua cai Python. Tai tai https://www.python.org/downloads/
  echo Khi cai nho danh dau o "Add python.exe to PATH", sau do chay lai file nay.
  pause
  exit /b 1
)
%PY% -c "import openpyxl, xlsxwriter, certifi" >nul 2>nul
if errorlevel 1 (
  echo Lan dau chay: dang cai thu vien doc ghi Excel, can co mang...
  %PY% -m pip install --user -r requirements.txt
)
%PY% app.py
if errorlevel 1 pause
