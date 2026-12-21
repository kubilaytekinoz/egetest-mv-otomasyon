@echo off
chcp 65001 >nul
cd /d "%~dp0"
where py >nul 2>nul && (set PY=py) || (set PY=python)
%PY% -c "import openpyxl, lxml, msoffcrypto" 2>nul || (
  echo Gerekli paketler kuruluyor...
  %PY% -m pip install -r requirements.txt
)
%PY% mv_otomasyon.py
if errorlevel 1 pause
