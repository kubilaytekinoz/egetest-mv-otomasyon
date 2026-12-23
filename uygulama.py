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


def main():
    from PySide6.QtWidgets import QApplication
    from PySide6.QtCore import QLocale
    from PySide6.QtGui import QFont

    from cekirdek.ayarlar import Ayarlar
    from arayuz import pencere as pn
    from arayuz.ana_pencere import AnaPencere, SURUM
    from arayuz.parcalar import fontlari_yukle
    from arayuz.stil import QSS

    pn.hatalari_yakala(SURUM)
    app = QApplication(sys.argv)
    app.setApplicationName("Egetest Metot Validasyon")
    if pn.zaten_acik():             # ikinci kez açılmaz, açık pencere öne gelir
        return 0
    app.setStyle("Fusion")          # her Windows sürümünde aynı görünsün
    QLocale.setDefault(QLocale(QLocale.Turkish, QLocale.Turkey))   # takvimde aylar Türkçe
    pn.turkce_yazilar(app)
    pn.simge(app)
    fontlari_yukle()
    app.setFont(QFont("IBM Plex Sans", 10))
    app.setStyleSheet(QSS)
    tekerlek = pn.TekerlekSuzgeci(app)
    app.installEventFilter(tekerlek)

    ayarlar = Ayarlar()
    pencere = AnaPencere(ayarlar)
    pn.yerlestir(pencere, ayarlar["pencere"])
    pn.dinle(pencere)
    return app.exec()


if __name__ == "__main__":
    try:
        sonuc = main()
    except Exception as h:          # açılışta hata: konsol olmadığı için Windows penceresiyle söyle
        try:
            from cekirdek.gunluk import hata_yaz
            hata_yaz(type(h), h, h.__traceback__)
        except Exception:
            pass
        if sys.platform.startswith("win"):
            import ctypes
            ek = "\n\nEksik paket olabilir; calistir.bat ile açmayı deneyin." if isinstance(h, ImportError) else ""
            ctypes.windll.user32.MessageBoxW(None, "%s: %s%s" % (type(h).__name__, h, ek), "Egetest MV açılamadı", 0x10)
        raise
    sys.exit(sonuc)
