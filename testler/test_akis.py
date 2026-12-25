# -*- coding: utf-8 -*-
# Akış testi: pencere, kısayol, dosya güvenliği.  MV_SABLON=<M.V. Excel'i> python testler/test_akis.py
import os, sys, shutil, tempfile, time
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
G = tempfile.mkdtemp()
os.environ["EGETEST_MV_VERI"] = os.path.join(G, "veri")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from PySide6.QtCore import Qt, QObject, QEvent, QRect, QPoint, QPointF
from PySide6.QtGui import QWheelEvent
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QComboBox, QDateEdit, QSpinBox, QWidget, QMainWindow
from arayuz import pencere as pn, metot_sayfasi as ms, ayarlar_ekrani as ae, parcalar
from arayuz.ana_pencere import AnaPencere, YeniMetotPenceresi
from arayuz.ara_kesinlik_ekrani import AnalistPenceresi
from arayuz.veri_ekrani import sayi_oku
from arayuz.stil import QSS
from cekirdek import metotlar as M
from cekirdek.ayarlar import Ayarlar
from cekirdek.personel import personel_ekle, personel_listesi
from motor.xlsx_paket import XlsxPaket
from motor.excel_hesap import Hesaplayici

SABLON = os.environ["MV_SABLON"]
app = QApplication([])
app.setStyle("Fusion")
app.setStyleSheet(QSS)
suz = pn.TekerlekSuzgeci(app)
app.installEventFilter(suz)
hatalar = []


class PencereSayaci(QObject):
    """Yerine konmadan gösterilen parçalar bir an ayrı pencere olarak parlar; hiç olmamalı."""
    kacak = []

    def eventFilter(self, o, e):
        if e.type() == QEvent.Show and isinstance(o, QWidget) and o.windowType() == Qt.Window and not isinstance(o, QMainWindow):
            self.kacak.append("%s %s" % (type(o).__name__, o.text() if hasattr(o, "text") else ""))
        return False


sayac = PencereSayaci(app)
app.installEventFilter(sayac)
sys.excepthook = lambda *a: (hatalar.append(a), sys.__excepthook__(*a))
sonuc = []


def kontrol(ad, ok, ek=""):
    sonuc.append(bool(ok))
    print("TAMAM" if ok else "HATA ", ad, ek)


def bekle(n=6):
    for _ in range(n):
        app.processEvents()
        time.sleep(.03)


def oku(yol, hucre="D4"):
    return Hesaplayici(XlsxPaket(yol).zip_bytes()).deger("loq", hucre)


# ---- açılış yeri ----
for ad, e in (("1920x1080", QRect(0, 0, 1920, 1040)), ("1366 %125", QRect(0, 0, 1093, 574)), ("ikinci ekran solda", QRect(0, 0, 1536, 824)),
              ("4K", QRect(0, 0, 3840, 2100))):
    for k in (None, {"g": 5000, "y": 5000, "tam": False}, {"g": 10, "y": "x"}, {"g": 1200, "y": 700, "tam": False}, "bozuk"):
        r, tam = pn.acilis_yeri(e, k)
        if not e.contains(r):
            kontrol("pencere ekrana sığıyor: %s %s" % (ad, k), False, r)
kontrol("pencere her ekrana sığıyor", pn.acilis_yeri(QRect(0, 0, 1093, 574))[1] and not pn.acilis_yeri(QRect(0, 0, 1920, 1040))[1])

# ---- hazırlık ----
ay = Ayarlar()
ay["kayit_klasoru"] = os.path.join(G, "kayit")
for p in ("Şule Can", "Çınar Al", "Cem Öz", "İpek Su", "Zeki Er"):
    personel_ekle(ay, p)
kontrol("Türkçe sıralama", [p["ad"][0] for p in personel_listesi(ay)] == list("CÇİŞZ"), [p["ad"] for p in personel_listesi(ay)])
flor = M.metot_olustur("Florür", None, "Su")
akm = M.metot_olustur("AKM", None, "Atıksu", "KMVO70_AKM.json")
akm.sablon_yukle("mv", SABLON)
ay["son_metot"] = akm.kod
ay["sunucusuz"] = True          # giriş ekranı ayrı denenir: test_sunucu.py
w = AnaPencere(ay)
pn.yerlestir(w, ay["pencere"])
bekle()
s = w.sayfalar[akm.kod]
L = s.veri_ekranlari
kontrol("son çalışılan metodun Özet'iyle açılıyor", w._aktif_sayfa() is s and s.yigin.currentWidget() is s.ozet)

# ---- yazarken Ctrl+S ----
s._goster(L[0]); bekle()
t, c = L[0].tablo, L[0].giris_sutunlari[0]
t.setCurrentCell(0, c); t.editItem(t.item(0, c)); bekle()
QTest.keyClicks(app.focusWidget(), "11,7")
kontrol("yazmaya başlayınca Kaydet açılıyor", s.kaydet_dugme.isEnabled())
QTest.keyClick(app.focusWidget(), Qt.Key_S, Qt.ControlModifier); bekle()
yol = s.belgeler["mv"].calisma_dosyasi_yolu()
kontrol("Ctrl+S yazılmakta olan hücreyi de kaydediyor", os.path.exists(yol) and oku(yol) == 11.7 and not s.degisiklik_var)
kontrol("geçici dosya kalmadı", not [f for f in os.listdir(os.path.dirname(yol)) if f.endswith(".tmp")])

# ---- tekerlek ----
bozulan = 0
for e in L:
    s._goster(e); bekle(2)
    for k in e.findChildren(QComboBox) + e.findChildren(QDateEdit) + e.findChildren(QSpinBox):
        o = k.currentIndex() if isinstance(k, QComboBox) else k.text()
        k.setFocus()
        p = QPointF(8, 8)
        app.sendEvent(k, QWheelEvent(p, QPointF(k.mapToGlobal(QPoint(8, 8))), QPoint(), QPoint(0, -120), Qt.NoButton, Qt.NoModifier, Qt.NoScrollPhase, False))
        bozulan += o != (k.currentIndex() if isinstance(k, QComboBox) else k.text())
s._goster(L[0]); L[0]._kaydir.verticalScrollBar().setValue(0); bekle()
k = L[0].findChildren(QDateEdit)[0]
QTest.wheelEvent(w.windowHandle(), QPointF(k.mapTo(w, QPoint(8, 8))), QPoint(0, -120)); bekle()
kontrol("tekerlek değer değiştirmiyor, sayfayı kaydırıyor", bozulan == 0 and not s.degisiklik_var and L[0]._kaydir.verticalScrollBar().value() > 0, bozulan)


def sayi_mi(x):
    try:
        sayi_oku(x)
        return True
    except ValueError:
        return False


kontrol("nan / inf / 1_0 sayı sayılmıyor", not any(map(sayi_mi, ("nan", "inf", "1_0", "-", ".", "1,2,3"))) and all(map(sayi_mi, ("10,4", "10.4", "1.234,5", "-3", "1e-3", ",5", ""))))

# ---- Excel'de değişen dosya ----
def disarida_yaz(v):
    pk = XlsxPaket(yol); pk.yaz("loq", "D4", v); pk.kaydet(yol)
    os.utime(yol, ns=(time.time_ns() + 10**9, time.time_ns() + 10**9))
disarida_yaz(12.3)
s.disaridan_yenile(); bekle()
kontrol("Excel'de değişen dosya kendiliğinden okunuyor", t.item(0, c).text() == "12,3" and not s.degisiklik_var, s.durum.text())
os.utime(yol, ns=(time.time_ns() + 10**10, time.time_ns() + 10**10))
kontrol("sadece tarihi değişen dosya değişmiş sayılmıyor", not s.belgeler["mv"].disarida_degisti())
sorulan = []
ms.secenek_sor = lambda u, b, m, x: (sorulan.append(b), cevap)[1]
disarida_yaz(13.1)
t.item(0, c).setText("14"); bekle()
cevap = None
s.kaydet()
kontrol("vazgeçince Excel'deki korunuyor", oku(yol) == 13.1 and s.degisiklik_var and len(sorulan) == 1)
cevap = "yaz"
s.kaydet()
kontrol("üzerine yaz", oku(yol) == 14 and not s.degisiklik_var)

# ---- kayıt klasörüne yazılamazsa ----
t.item(0, c).setText("15"); bekle()
k0 = ay["kayit_klasoru"]
open(os.path.join(G, "dosya"), "w").close()
ay.veri["kayit_klasoru"] = os.path.join(G, "dosya")
s.kaydet()
kontrol("klasöre ulaşılamayınca Türkçe uyarı, veri duruyor", "ulaşılamıyor" in s.durum.text() and s.degisiklik_var, s.durum.text())
ay.veri["kayit_klasoru"] = k0
s.kaydet()
kontrol("sonra yeniden kaydedilebiliyor", oku(yol) == 15)

# ---- ad değişince kayıtlar ----
ms.uyar = lambda u, b, m: sorulan.append(b)
ms.metin_iste = lambda *a, **k: "FLORÜR"
s._yeniden_adlandir()
kontrol("aynı ad verilemiyor", s.metot.ad == "AKM" and sorulan[-1] == "Bu ad kullanılıyor")
ms.metin_iste = lambda *a, **k: "KMVÖ70 / AKM"
s._yeniden_adlandir()
yeni_yol = s.belgeler["mv"].calisma_dosyasi_yolu()
kontrol("ad değişince kayıt da taşınıyor", not os.path.exists(yol) and oku(yeni_yol) == 15, os.path.basename(os.path.dirname(yeni_yol)))
s.ekranlari_kur(); bekle()
kontrol("kaldığı yerden devam ediyor", s.veri_ekranlari[0].tablo.item(0, c).text() == "15")
yol = yeni_yol
p = YeniMetotPenceresi(w)
p.ad.setText("florür")
kontrol("yeni metotta aynı ad uyarısı", not p.tamam.isEnabled() and not p.ad_uyari.isHidden())

# ---- kayıt klasörü değişince ----
class Sec:
    getExistingDirectory = staticmethod(lambda *a: hedef)
ae.QFileDialog = Sec
ae.uyar = ms.uyar
hedef = os.path.join(G, "yeni yer"); os.makedirs(hedef)
ae.secenek_sor = lambda *a: "tasi"
w.ayarlar_ekrani._klasor_sec(); bekle()
kontrol("kayıtlar yeni klasöre taşındı", not os.path.exists(yol) and oku(s.belgeler["mv"].kaynak) == 15 and s.belgeler["mv"].kaynak.startswith(hedef))
yol = s.belgeler["mv"].kaynak
hedef = os.path.dirname(yol)
w.ayarlar_ekrani._klasor_sec()
kontrol("kaydın kendi içine taşınmıyor", sorulan[-1] == "Klasör değiştirilemedi" and os.path.exists(yol))

# ---- yeniden yükleme ----
D = s.dosyalar
class Ac:
    getOpenFileName = staticmethod(lambda *a: (secilen, ""))
ms.dosya_sec = lambda *a: (Ac.getOpenFileName()[0], None)
secilen = SABLON
cevap = "devam"
D._yukle("mv"); bekle()
kontrol("devam: kayıtlı çalışma açık", s.veri_ekranlari[0].tablo.item(0, c).text() == "15")
cevap = "yeni"
D._yukle("mv"); bekle()
eski = [f for f in os.listdir(os.path.dirname(yol)) if "öncesi" in f]
kontrol("baştan: şablon açık, eski kayıt saklandı", s.veri_ekranlari[0].tablo.item(0, c).text() == "10,4" and len(eski) == 1 and oku(os.path.join(os.path.dirname(yol), eski[0])) == 15, eski)
# yüklenen dosya kayıt klasörünün içindeyse
secilen = yol
shutil.copy(SABLON, yol)
once = open(yol, "rb").read()
D._yukle("mv"); bekle()
s.veri_ekranlari[0].tablo.item(0, c).setText("9,1"); bekle(); s.kaydet()
kontrol("kayıt klasöründeki asıl dosya ezilmiyor", open(yol, "rb").read() == once and oku(s.belgeler["mv"].kaynak) == 9.1, os.path.basename(s.belgeler["mv"].kaynak))

# ---- rastgele seçim boş satır almaz ----
e = s.veri_ekranlari[0]
for r in range(3, 10):
    e.tablo.item(r, c).setText("")
bekle(); e.secilenler = None; e.rastgele_sec()
kontrol("5'ten az ölçümle seçim yapılmıyor", e.secilenler is None and "en az 5" in e.secim_uyari.text(), e.secim_uyari.text())
for r in range(3, 7):
    e.tablo.item(r, c).setText("10")
bekle()
kontrol("boş satır seçilmiyor", all(max((e.rastgele_sec(), e.secilenler)[1]) <= 6 for _ in range(30)))
s.geri_al(); bekle()

# ---- pencereler küçük ekrana sığıyor mu ----
tu = s.veri_ekranlari[3]
tu.gun.setValue(31); bekle()
p = AnalistPenceresi(tu, 0, 0, w)
p.adjustSize()
kontrol("31 günlük pencere ekrana sığıyor", p.height() + 40 <= w.screen().availableGeometry().height(), "%d / %d" % (p.height(), w.screen().availableGeometry().height()))
s.geri_al()

# ---- tek pencere ----
sn = pn.dinle(w)
import subprocess
r = subprocess.run([sys.executable, "-c", "import sys;sys.path.insert(0,%r)\nfrom PySide6.QtWidgets import QApplication\na=QApplication([])\nfrom arayuz.pencere import zaten_acik\nprint(zaten_acik())" % os.path.dirname(os.path.dirname(os.path.abspath(__file__)))],
                   capture_output=True, text=True, env=dict(os.environ))
bekle()
kontrol("ikinci açılış açık pencereyi buluyor", r.stdout.strip() == "True", r.stdout + r.stderr[-200:])

# ---- beklenmeyen hata ----
gorulen = []
parcalar.uyar = lambda u, b, m: gorulen.append(m)
pn.hatalari_yakala("test")
stderr, sys.stderr = sys.stderr, None
for _ in range(3):
    try:
        1 / 0
    except ZeroDivisionError:
        sys.excepthook(*sys.exc_info())
sys.stderr = stderr
kontrol("hata günlüğe yazılıyor, pencere bir kez çıkıyor", len(gorulen) == 1 and "ZeroDivisionError" in open(os.path.join(G, "veri", "hata_gunlugu.txt"), encoding="utf-8").read())

w.showNormal(); w.resize(1200, 700); bekle()
w.close()
kontrol("boyut hatırlanıyor", (Ayarlar()["pencere"] or {}).get("g") == w.normalGeometry().width() or (Ayarlar()["pencere"] or {}).get("g") == 1200, Ayarlar()["pencere"])
with open(ay.yol, "w") as f:
    f.write("{bozuk")
a2 = Ayarlar()
kontrol("bozuk ayar dosyası saklanıyor", a2["kayit_sekli"] == "uzerine_yaz" and os.path.exists(ay.yol + ".bozuk"))
kontrol("kendiliğinden açılıp kapanan pencere yok", not sayac.kacak, sayac.kacak[:5])
kontrol("çalışırken beklenmeyen hata yok", not hatalar)
print("\nSONUÇ:", "hepsi tamam" if all(sonuc) else "%d HATA" % sonuc.count(False))
