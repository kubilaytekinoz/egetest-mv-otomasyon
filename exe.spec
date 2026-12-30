# -*- mode: python ; coding: utf-8 -*-
# PyInstaller tarifi (exe.yml ve exe_olustur.bat kullanır).
# Tek dosyalık exe her açılışta kendini geçici klasöre açar; ne kadar küçükse o kadar çabuk açılır.
# Bu yüzden programın kullanmadığı Qt parçaları (3B, web, PDF, ekran klavyesi, yazılımla OpenGL) konmaz.
import re

ATILAN = re.compile(r"opengl32sw|Qt6(Pdf|Qml|Quick|VirtualKeyboard|OpenGL|Designer|ShaderTools|3D|WebEngine)|qpdf|qtvirtualkeyboard|"
                    r"[\\\\/]qml[\\\\/]|(generic|networkinformation|platforminputcontexts)[\\\\/]q", re.I)
CEVIRI = re.compile(r"translations[\\\\/](?!qt(base)?_tr)", re.I)

a = Analysis(["uygulama.py"], datas=[(k, k) for k in ("alanlar", "veriler", "varlik")],
             excludes=["tkinter", "unittest", "pydoc", "numpy", "PIL", "pandas", "setuptools", "pip"])
a.binaries = [x for x in a.binaries if not ATILAN.search(x[0])]
a.datas = [x for x in a.datas if not ATILAN.search(x[0]) and not CEVIRI.search(x[0])]
exe = EXE(PYZ(a.pure), a.scripts, a.binaries, a.datas, name="EgetestMV", console=False, icon="varlik/uygulama.ico", upx=False)
