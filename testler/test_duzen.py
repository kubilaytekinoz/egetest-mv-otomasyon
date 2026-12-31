# -*- coding: utf-8 -*-
# Her metot kendi Excel'iyle: düzen tanıma, boşaltma, yeni metot penceresi.  MV_SABLON=<M.V. Excel'i> python testler/test_duzen.py
import os, re, sys, tempfile, time
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
G = tempfile.mkdtemp()
os.environ["EGETEST_MV_VERI"] = os.path.join(G, "veri")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from PySide6.QtWidgets import QApplication, QDialog
from arayuz import ana_pencere as ap, metot_sayfasi as ms, matris_ekrani as me
from arayuz.stil import QSS
from cekirdek import metotlar as M, duzen
from cekirdek.ayarlar import Ayarlar
from cekirdek.personel import personel_ekle
from motor.xlsx_paket import XlsxPaket
from motor.excel_hesap import Hesaplayici

SABLON = os.environ["MV_SABLON"]
app = QApplication([])
app.setStyle("Fusion")
app.setStyleSheet(QSS)
hatalar, sonuc = [], []
sys.excepthook = lambda *a: (hatalar.append(a), sys.__excepthook__(*a))


def kontrol(ad, ok, ek=""):
    sonuc.append(bool(ok))
    print("TAMAM" if ok else "HATA ", ad, ek)


def bekle(n=8):
    for _ in range(n):
        app.processEvents()
        time.sleep(.03)


def hs(yol):
    return Hesaplayici(XlsxPaket(yol).zip_bytes())


def baska_derisim(hedef, d):
    """Şablonun derişim başlıkları değişmiş kopyası: başka bir metodun kendi Excel'i yerine geçer"""
    p = XlsxPaket(SABLON); duzen.derisimleri_yaz(p, d); p.kaydet(hedef)
    return hedef


ay = Ayarlar()
ay["kayit_klasoru"] = os.path.join(G, "kayit")
for p in ("Ali Can", "Banu Er", "Cem Öz"):
    personel_ekle(ay, p)
orj = hs(SABLON)

# ---- AKM yüklü; dosyası hiç yüklenmemiş 'Florür' duruyor ----
akm = M.metot_olustur("AKM", None, "Atıksu", "KMVO70_AKM.json")
akm.sablon_yukle("mv", SABLON)
M.metot_olustur("Florür", None, "Su")
akm_once = open(akm.sablon_yolu("mv"), "rb").read()
ay["sunucusuz"] = True          # giriş ekranı ayrı denenir: test_sunucu.py
w = ap.AnaPencere(ay)
w.resize(1366, 768)
w.show()
bekle()
# ---- düzen tanıma ----
kontrol("AKM düzeni tanındı", duzen.duzen_bul(XlsxPaket(SABLON)) == ("KMVO70_AKM.json", []))
p = XlsxPaket(SABLON); p.yaz("TÜ", "B25", "ORTALAMA"); bozuk = os.path.join(G, "bozuk.xlsx"); p.kaydet(bozuk)
kontrol("sayfa adları aynı, yerleşimi farklı Excel tanınmıyor", duzen.duzen_bul(XlsxPaket(bozuk)) == (None, ["TÜ"]), duzen.duzen_bul(XlsxPaket(bozuk)))
f0 = next(m for m in M.metotlari_listele() if m.ad == "Florür")
try:
    f0.sablon_yukle("mv", bozuk); kontrol("tanınmayan Excel alınmıyor", False)
except ValueError as h:
    kontrol("tanınmayan Excel alınmıyor", "tanınamadı" in str(h) and "TÜ" in str(h) and not f0.sablon_yolu("mv"))

# ---- yeni metot: kendi Excel'iyle, ölçümler boşaltılarak ----
KLR = baska_derisim(os.path.join(G, "klorur.xlsx"), [.5, 5, 20])
klr_once = open(KLR, "rb").read()


class Sahte(ap.YeniMetotPenceresi):
    def exec(self):
        self.ad.setText("Klorür")
        self.kategori.setCurrentText("Su")
        bekle(2)
        Sahte.kapali = not self.tamam.isEnabled()
        self.dosya_koy("mv", KLR)
        self.bosalsin.setChecked(True)
        self.show(); bekle(2)
        self.grab().save(os.path.join(G, "yeni.png"))
        Sahte.acik = self.tamam.isEnabled()
        return QDialog.Accepted


ap.YeniMetotPenceresi = Sahte
w.yeni_metot()
bekle()
s = w._aktif_sayfa()
kontrol("yeni metot kendi Excel'iyle 8 adımla açıldı", s.metot.ad == "Klorür" and len(s.veri_ekranlari) == 8 and s.metot.gorunen_ad("mv") == "klorur.xlsx")
kontrol("Excel seçilmeden oluşturulamıyor", Sahte.acik and Sahte.kapali)
kontrol("seçilen dosya değişmedi", open(KLR, "rb").read() == klr_once)
yol0 = s.metot.sablon_yolu("mv")
h = hs(yol0)
kontrol("formüller birebir aynı", h.formuller == orj.formuller, len(h.formuller))
kontrol("derişim başlıkları", s.veri_ekranlari[2].seviye_adlari == ["0,5 mg/L", "5 mg/L", "20 mg/L"] == s.veri_ekranlari[3].seviye_adlari
        and [h.deger("TA-ANOVA", c) for c in ("C2", "H13", "H29", "H45")] == ["0,5 mg/L", "0,5 mg/L", "5 mg/L", "20 mg/L"])

# başka metodun verisi kalmış mı: sabit sayılardan hangileri duruyor?
kalan = {}
for (sf, c), v in h.sabitler.items():
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        kalan.setdefault(sf, set()).add(re.sub(r"\d", "", c))
print("      kalan sabit sayılar:", {k: sorted(v) for k, v in kalan.items()})
metin = [(k, v) for k, v in h.sabitler.items() if isinstance(v, str) and ("AKM" in v or re.search(r"\d\.\d{2}\.20\d\d", v))]
kontrol("tarih yazısı kalmadı", not [x for x in metin if "AKM" not in x[1]], metin[:5])
kontrol("ölçümler boş", all(h.sabitler.get(k) is None for k in [("loq", "D4"), ("loq", "C4"), ("loq", "D23"), ("TA1", "B6"), ("TA1", "J12"), ("TA1", "G4"),
        ("TÜ", "C4"), ("TÜ", "B24"), ("GERİ KAZANIM", "G4"), ("GERİ KAZANIM", "D4"), ("GERİ KAZANIM", "F9"), ("TA1", "V5"), ("TÜ", "Q9"), ("hacim belirsizliği", "D4"), ("TA-ANOVA", "C24")]))
kontrol("sınırlar duruyor", h.deger("TA1", "B18") == 2.02 and h.deger("TÜ", "C30") == 2.51 and h.deger("loq doğrulaması", "C11") == 3)
d = [e.durum()[0] for e in s.veri_ekranlari]
kontrol("bütün adımlar boş görünüyor", d == ["bos", "bos", "bos", "bos", "bos", "bos", "bos", "bos"], [e.durum() for e in s.veri_ekranlari])
for e in s.veri_ekranlari:
    s._goster(e); bekle(2)
w.grab().save(os.path.join(G, "toplam.png"))
s._goster(s.ozet); bekle(); w.grab().save(os.path.join(G, "ozet.png"))
s._goster(s.veri_ekranlari[0]); bekle(); w.grab().save(os.path.join(G, "loq.png"))
s._goster(s.veri_ekranlari[4]); bekle(); w.grab().save(os.path.join(G, "gk.png"))

# ---- AKM'nin değerleri elle girilse Excel birebir aynı sonuca varmalı ----
a = w.sayfalar.get(akm.kod)
if a is None:
    w._sec(akm.kod); bekle(); a = w.sayfalar[akm.kod]; w._sec(s.metot.kod); bekle()
for x, y in zip(a.veri_ekranlari, s.veri_ekranlari):
    if hasattr(x, "veri") and hasattr(x, "analistler"):
        for k in list(y.analistler):            # yeni metot analistsiz açılır; AKM'deki kişiler aynı sırayla eklenir
            y._kisi_cikar(0)
        for k in x.analistler:
            y._kisi_ekle(k)
        y.veri = {k: list(v) for k, v in x.veri.items()}
        if hasattr(x, "numune"):
            y.numune.setText(x.numune.text()); y.spike.setText(x.spike.text())
        y._yeniden_diz(); y._degisti()
    elif hasattr(x, "kayitlar"):
        y.kayitlar = [dict(k) for k in x.kayitlar]; y._listeyi_kur(); y._degisti()
    elif hasattr(x, "tablo"):
        for k, al in getattr(x, "bilgi_alanlari", {}).items():
            if al.metaObject().className() == "QLineEdit":
                y.bilgi_alanlari[k].setText(al.text()); y.bilgi_alanlari[k].textEdited.emit(al.text())
        for r in range(x.tablo.rowCount()):
            for c in x.giris_sutunlari:
                y.tablo.item(r, c).setText(x.tablo.item(r, c).text())
bekle()
s.veri_ekranlari[0].rastgele_sec(); bekle(); s.kaydet()
yol = s.belgeler["mv"].calisma_dosyasi_yolu()
kontrol("kaydedildi", os.path.exists(yol), s.durum.text() + " " + os.path.basename(yol))
h2 = hs(yol)
fark = [k for k in orj.formuller if k[0] not in ("loq",) and isinstance(orj.deger(*k), (int, float)) and abs(orj.deger(*k) - (h2.deger(*k) if isinstance(h2.deger(*k), (int, float)) else 1e9)) > 1e-9
        and k[0] + k[1][0] not in ("TA1Z", "TÜT", "GERİ KAZANIMV")]
kontrol("aynı değerler girilince bütün sonuçlar AKM ile aynı", not fark, fark[:8])
an = [(k, v, h2.sabitler.get(k)) for k, v in orj.sabitler.items() if k[0] == "TA-ANOVA" and isinstance(v, (int, float)) and int(re.sub("[A-Z]", "", k[1])) > 4
      and k[1] != "B5" and not (isinstance(h2.sabitler.get(k), (int, float)) and abs(h2.sabitler[k] - v) < 1e-6)]
kontrol("ANOVA sayfaları tam dolduruldu", not an and h2.deger("TÜ-ANOVA", "H7") == orj.deger("TÜ", "D20"), an[:5])
kontrol("AKM'nin dosyası değişmedi", open(akm.sablon_yolu("mv"), "rb").read() == akm_once)

# ---- en az iki analist ----
gor = []
me.uyar = lambda u, b, m: gor.append(b)
me.sor = lambda *a, **k: True
ta = s.veri_ekranlari[2]
ta._analist_cikar(2); ta._analist_cikar(1)
kontrol("ikinin altına inmiyor", len(ta.analistler) == 2 and gor == ["En az 2 analist gerekli"])
bekle(); s.kaydet()
kontrol("iki analistle kaydediliyor", not s.degisiklik_var and hs(yol).deger("TA1", "B40") is not None)

# ---- derişim ve ad sonradan değişirse ----
ms.derisim_iste = lambda *a: [1.0, 10.0, 50.0]
b40 = hs(yol).deger("TA1", "B40")
s._derisim_degistir(); bekle()
h3 = hs(yol)
kontrol("derişim sonradan değişti, sonuç aynı", s.veri_ekranlari[2].seviye_adlari == ["1 mg/L", "10 mg/L", "50 mg/L"] == s.veri_ekranlari[3].seviye_adlari
        and h3.deger("TA1", "B40") == b40 and s.veri_ekranlari[2].veri[(0, 0)][0] == 10.4)
ms.metin_iste = lambda *a, **k: "Klorür (KMVÖ12)"
s._yeniden_adlandir(); s.ekranlari_kur(); bekle()
y2 = s.belgeler["mv"].calisma_dosyasi_yolu()
kontrol("ad değişince klasörü taşındı", os.path.exists(y2) and "KMVÖ12" in os.path.dirname(y2) and os.listdir(os.path.dirname(y2)) == [os.path.basename(y2)]
        and s.veri_ekranlari[2].veri[(0, 0)][0] == 10.4, os.path.basename(y2))

# ---- dosyası olmayan metoda sonradan yükleme, dolu Excel'le devam ----
w._sec("florur"); bekle()
f = w._aktif_sayfa(); w.grab().save(os.path.join(G, "florur.png"))
ms.dosya_sec = lambda *a: (SABLON, None)
f.dosyalar._yukle("mv"); bekle()
kontrol("Florür dolu Excel'le açıldı", len(f.veri_ekranlari) == 8 and f.veri_ekranlari[2].analistler == ["ST", "MA", "RA"] and f.veri_ekranlari[2].durum()[0] == "uygun")
uy = []; ms.uyar = lambda _u, b, m: uy.append(m); ms.dosya_sec = lambda *a: (bozuk, None)
f.dosyalar._yukle("mv"); bekle()
kontrol("tanınmayan Excel'le değiştirilemiyor", uy and f.metot.gorunen_ad("mv") == os.path.basename(SABLON))
Sahte.exec = lambda self: (self.ad.setText("Nitrat"), self.dosya_koy("mv", KLR), QDialog.Accepted)[2]
w.yeni_metot(); bekle()
kontrol("ölçümler kalarak açıldı", w._aktif_sayfa().metot.ad == "Nitrat" and w._aktif_sayfa().veri_ekranlari[2].veri[(0, 0)][0] == 10.4)
w.ayar_dugme.click(); bekle(); w.grab().save(os.path.join(G, "ayar.png"))
kontrol("beklenmeyen hata yok", not hatalar)
print("\nSONUÇ:", "hepsi tamam" if all(sonuc) else "%d HATA" % sonuc.count(False))
print("ekranlar:", G)
