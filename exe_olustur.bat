@echo off
REM ------------------------------------------------------------
REM EXE OLUSTURUR
REM Normalde gerekmez: SURUM.txt degisip GitHub a gidince exe orada uretilir (Releases).
REM Sonuc: dist\EgetestMV.exe  (tek dosya, Python kurulu olmayan bilgisayarda da calisir)
REM ------------------------------------------------------------
chcp 65001 >nul
cd /d "%~dp0"
python -m pip install -r requirements.txt pyinstaller
python -m PyInstaller --noconfirm exe.spec
echo.
echo Bitti. Exe dosyasi: dist\EgetestMV.exe
pause
