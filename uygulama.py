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
    from PySide6.QtCore import QLocale, QTimer
    from PySide6.QtGui import QFont

    from cekirdek import guncelleme as gn
    from cekirdek.ayarlar import Ayarlar
    from arayuz import pencere as pn
    from arayuz.ana_pencere import AnaPencere, SURUM
    from arayuz.parcalar import fontlari_yukle
    from arayuz.stil import QSS

    pn.hatalari_yakala(SURUM)
    app = QApplication(sys.argv)
    app.setApplicationName("Egetest Metot Validasyon")
    if "--guncellendi" in sys.argv:
        pn.eskisi_kapansin()        # güncelleme: eski program tam kapanana kadar bekle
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
    sunucu = pn.dinle(pencere)
    if gn.paketli():
        QTimer.singleShot(1500, pencere.guncellemeye_bak)
        QTimer.singleShot(8000, gn.artiklari_sil)       # önceki güncellemeden kalan eski exe
    if os.environ.get("EGETEST_MV_DENEME"):
        import time
        QTimer.singleShot(0, lambda: pencere.setProperty("acildi", time.time()))
        QTimer.singleShot(3000, lambda: _deneme(pencere, gn))
    kod = app.exec()
    if pencere._bakici is not None:
        pencere._bakici.wait(3000)
    if pencere.yeniden_baslat:
        sunucu.close()
        gn.yeniden_baslat()
    return kod


def _deneme(pencere, gn):
    """GitHub'da exe üretilince araclar/exe_dene.py kullanır: gerçek exe'yi açıp güncelleme adımlarını denetir."""
    import json
    from PySide6.QtGui import QFontDatabase
    guncellendi = "--guncellendi" in sys.argv
    sonuc = {"tamam": False}
    try:
        sonuc = {"gorunur": pencere.isVisible(), "font": "IBM Plex Sans" in QFontDatabase.families(),
                 "simge": not pencere.windowIcon().isNull(), "acildi": pencere.property("acildi")}
        if sys.platform.startswith("win"):        # canlı Excel'in kullandığı COM bağlantısı exe'nin içinde çalışıyor mu
            from win32com.client.dynamic import Dispatch
            d = Dispatch("Scripting.Dictionary")
            d.Add("a", 1.5)
            sonuc["com"] = d.Count == 1
        if guncellendi:
            sonuc["artik_silindi"] = gn.artiklari_sil()
        else:
            yol = gn.indir(gn.son_surum())
            gn.yerine_koy(yol)
            pencere.yeniden_baslat = True
        sonuc["tamam"] = True
    except Exception as h:
        sonuc["hata"] = "%s: %s" % (type(h).__name__, h)
    with open(os.path.join(os.environ["EGETEST_MV_DENEME"], "2.json" if guncellendi else "1.json"), "w", encoding="utf-8") as f:
        json.dump(sonuc, f)
    pencere.close()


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
