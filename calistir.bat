@echo off
REM Uygulamayi Python ile calistirir (gelistirme icin). Gerekirse paketleri kurar.
chcp 65001 >nul
cd /d "%~dp0"
python -c "import PySide6, openpyxl, lxml, msoffcrypto" 2>nul || python -m pip install -r requirements.txt
start "" pythonw uygulama.py
