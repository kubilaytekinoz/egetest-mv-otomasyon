@echo off
REM ------------------------------------------------------------
REM EXE OLUSTURUR
REM Normalde gerekmez: SURUM.txt degisip GitHub a gidince exe orada uretilir (Releases).
REM Sonuc: dist\Egetest MV.exe  (tek dosya, Python kurulu olmayan bilgisayarda da calisir)
REM ------------------------------------------------------------
chcp 65001 >nul
cd /d "%~dp0"
python -m pip install -r requirements.txt pyinstaller
python -m PyInstaller --noconfirm --onefile --windowed --icon "varlik\uygulama.ico" --name "Egetest MV" --add-data "alanlar;alanlar" --add-data "veriler;veriler" --add-data "varlik;varlik" uygulama.py
echo.
echo Bitti. Exe dosyasi: dist\Egetest MV.exe
pause
