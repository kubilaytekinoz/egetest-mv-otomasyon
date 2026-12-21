# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# UYGULAMANIN BAŞLANGIÇ NOKTASI
#   VS Code'dan:  F5  ya da terminalde  python uygulama.py
#   .exe yapmak:  exe_olustur.bat
# ---------------------------------------------------------------------------
import os
import sys

# Programın klasörünü Python'un arama yoluna ekle (motor, cekirdek, arayuz klasörleri bulunsun)
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from PySide6.QtWidgets import QApplication  # noqa: E402
from PySide6.QtCore import QLocale  # noqa: E402
from PySide6.QtGui import QFont  # noqa: E402

from cekirdek.ayarlar import Ayarlar  # noqa: E402
from arayuz.ana_pencere import AnaPencere  # noqa: E402
from arayuz.parcalar import fontlari_yukle  # noqa: E402
from arayuz.stil import QSS  # noqa: E402


def main():
    app = QApplication(sys.argv)
    app.setApplicationName("Egetest Metot Validasyon")
    app.setStyle("Fusion")          # her Windows sürümünde aynı görünsün
    QLocale.setDefault(QLocale(QLocale.Turkish, QLocale.Turkey))   # takvimde aylar Türkçe
    fontlari_yukle()
    app.setFont(QFont("IBM Plex Sans", 10))
    app.setStyleSheet(QSS)

    pencere = AnaPencere(Ayarlar())
    pencere.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
