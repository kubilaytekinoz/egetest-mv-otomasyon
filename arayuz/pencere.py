# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# PENCERE DAVRANIŞI
#   - pencere her zaman ana ekranda (Windows'ta "birincil ekran") açılır, son boyutu hatırlanır
#   - program iki kez açılmaz: ikinci tıklama açık olan pencereyi öne getirir
#   - fare tekerleği tarih / liste / sayı kutularının değerini değiştirmez, sayfayı kaydırır
#   - beklenmeyen hata olursa program sessizce kapanmaz: günlüğe yazılır, Türkçe pencere çıkar
# ---------------------------------------------------------------------------
import hashlib
import os
import sys
import time

from PySide6.QtCore import Qt, QObject, QEvent, QTranslator, QLibraryInfo, QRect
from PySide6.QtGui import QGuiApplication, QIcon
from PySide6.QtNetwork import QLocalServer, QLocalSocket
from PySide6.QtWidgets import QApplication, QComboBox, QAbstractSpinBox

from cekirdek.ayarlar import program_klasoru, veri_klasoru
from cekirdek.gunluk import hata_yaz

EN_AZ_G, EN_AZ_Y = 1066, 640       # rahat çalışılan en küçük boyut
BASLIK_PAYI = 40                   # Windows başlık çubuğu + kenarlık


# ---------------------------------------------------------------------------
# Yer ve boyut
# ---------------------------------------------------------------------------
def acilis_yeri(ekran, kayitli=None):
    """ekran: ana ekranın kullanılabilir alanı (görev çubuğu hariç, QRect).
    kayitli: {"g", "y", "tam"} ya da None. Döner: (QRect, tam ekran mı)"""
    en_g, en_y = ekran.width(), ekran.height() - BASLIK_PAYI
    k = kayitli if isinstance(kayitli, dict) else {}
    try:
        g, y = int(k["g"]), int(k["y"])
    except (KeyError, TypeError, ValueError):
        g, y = min(1480, round(en_g * .84)), min(940, round(en_y * .9))
    g = min(max(g, min(EN_AZ_G, en_g)), en_g)
    y = min(max(y, min(EN_AZ_Y, en_y)), en_y)
    tam = bool(k.get("tam", en_g < 1500))          # ilk açılışta küçük ekranı (dizüstü) tamamen kullan
    return QRect(ekran.x() + (en_g - g) // 2, ekran.y() + BASLIK_PAYI - 8 + (en_y - y) // 2, g, y), tam


def yerlestir(pencere, kayitli=None):
    """Pencereyi ana ekranın ortasına koyup gösterir."""
    ekran = QGuiApplication.primaryScreen()
    alan = ekran.availableGeometry()
    pencere.setMinimumSize(min(EN_AZ_G, alan.width()), min(EN_AZ_Y, alan.height() - BASLIK_PAYI))
    yer, tam = acilis_yeri(alan, kayitli)
    pencere.setScreen(ekran)
    pencere.setGeometry(yer)
    if tam:
        pencere.showMaximized()
    else:
        pencere.show()
    one_getir(pencere)


def boyut_bilgisi(pencere):
    n = pencere.normalGeometry() if pencere.isMaximized() or pencere.isMinimized() else pencere.geometry()
    return {"g": n.width(), "y": n.height(), "tam": pencere.isMaximized()}


def one_getir(pencere):
    if pencere.isHidden():                    # saatin yanında bekliyordu
        pencere.show()
    if pencere.isMinimized():
        pencere.setWindowState(pencere.windowState() & ~Qt.WindowMinimized)
    pencere.raise_()
    pencere.activateWindow()


def sigan_satir(ust, istenen, satir_yuksekligi, diger=310):
    """Açılır penceredeki tabloda kaydırmadan en çok kaç satır gösterilsin (küçük ekranda taşmasın)."""
    ekran = (ust.screen() if ust is not None else None) or QGuiApplication.primaryScreen()
    return max(4, min(istenen, (ekran.availableGeometry().height() - diger) // satir_yuksekligi))


# ---------------------------------------------------------------------------
# Tek pencere
# ---------------------------------------------------------------------------
def _kanal():
    return "EgetestMV-" + hashlib.md5(os.path.abspath(veri_klasoru()).lower().encode("utf-8")).hexdigest()[:12]


def zaten_acik():
    """Program açıksa ona 'öne gel' der ve True döner."""
    s = QLocalSocket()
    s.connectToServer(_kanal())
    if not s.waitForConnected(300):
        return False
    if sys.platform.startswith("win"):
        try:
            import ctypes
            ctypes.windll.user32.AllowSetForegroundWindow(-1)    # açık pencerenin öne gelmesine izin ver
        except Exception:
            pass
    s.write(b"ac")
    s.waitForBytesWritten(500)
    s.disconnectFromServer()
    return True


def eskisi_kapansin(sure=20):
    """Güncellemeden sonra açılan program, eskisinin kapanmasını bekler (en çok 'sure' saniye)."""
    son = time.monotonic() + sure
    while time.monotonic() < son:
        s = QLocalSocket()
        s.connectToServer(_kanal())
        if not s.waitForConnected(200):
            return
        s.abort()
        time.sleep(.3)


def dinle(pencere):
    sunucu = QLocalServer(pencere)
    QLocalServer.removeServer(_kanal())      # çökme sonrası kalmış olabilir
    sunucu.listen(_kanal())

    def geldi():
        while sunucu.hasPendingConnections():
            sunucu.nextPendingConnection().deleteLater()
        one_getir(pencere)
    sunucu.newConnection.connect(geldi)
    return sunucu


# ---------------------------------------------------------------------------
# Fare tekerleği
# ---------------------------------------------------------------------------
class TekerlekSuzgeci(QObject):
    """Sayfayı kaydırırken imleç bir kutunun üstüne gelince değer değişmesin; olay sayfaya geçsin."""

    def eventFilter(self, w, e):
        if e.type() == QEvent.Wheel and isinstance(w, (QComboBox, QAbstractSpinBox)):
            e.ignore()
            return True
        return False


# ---------------------------------------------------------------------------
# Uygulama hazırlığı
# ---------------------------------------------------------------------------
def turkce_yazilar(app):
    """Qt'nin kendi yazıları (sağ tık menüsündeki Kes / Kopyala / Yapıştır gibi) Türkçe olsun."""
    t = QTranslator(app)
    if t.load("qtbase_tr", QLibraryInfo.path(QLibraryInfo.TranslationsPath)):
        app.installTranslator(t)


def simge(app):
    app.setWindowIcon(QIcon(os.path.join(program_klasoru(), "varlik", "uygulama.ico")))
    if sys.platform.startswith("win"):
        try:                                 # görev çubuğunda Python'un değil programın simgesi çıksın
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("Egetest.MetotValidasyon")
        except Exception:
            pass


def hatalari_yakala(surum):
    son = {"yazi": None, "an": 0.0, "acik": False}

    def yakala(tur, hata, iz):
        if issubclass(tur, KeyboardInterrupt):
            sys.__excepthook__(tur, hata, iz)
            return
        yol = hata_yaz(tur, hata, iz, surum)
        if sys.stderr is not None:
            sys.__excepthook__(tur, hata, iz)
        yazi = "%s: %s" % (tur.__name__, hata)
        # aynı hata art arda gelirse pencere yağmuru olmasın
        if son["acik"] or (yazi == son["yazi"] and time.monotonic() - son["an"] < 10):
            return
        son.update(yazi=yazi, acik=True)
        try:
            if QApplication.instance() is not None:
                from .parcalar import uyar
                uyar(QApplication.activeWindow(), "Beklenmeyen bir sorun oldu",
                     "Son yaptığınız işlem tamamlanmamış olabilir. Ekrandaki değerleri kontrol edip Kaydet'i deneyin.\n\n"
                     "%s%s" % (yazi[:300], "\n\nAyrıntı bu dosyada: %s" % yol if yol else ""))
        finally:
            son.update(acik=False, an=time.monotonic())
    sys.excepthook = yakala
