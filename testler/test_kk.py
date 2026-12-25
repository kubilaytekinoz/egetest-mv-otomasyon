# -*- coding: utf-8 -*-
# Kalite kontrol kartı testi:  MV_SABLON, MV_KK, MV_KK_SIFRE ortam değişkenleriyle  python testler/test_kk.py
import datetime as dt, os, re, sys, tempfile, time
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
G = tempfile.mkdtemp()
os.environ["EGETEST_MV_VERI"] = os.path.join(G, "veri")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from PySide6.QtWidgets import QApplication, QDialog
from arayuz import ana_pencere as ap, kk_ekrani as kke, metot_sayfasi as ms
from arayuz.parcalar import fontlari_yukle
from arayuz.stil import QSS
from cekirdek import metotlar as M, duzen
from cekirdek.ayarlar import Ayarlar
from cekirdek.personel import personel_ekle
from motor.xlsx_paket import XlsxPaket
from motor.excel_hesap import Hesaplayici

SABLON, KK, SIFRE = os.environ["MV_SABLON"], os.environ["MV_KK"], os.environ["MV_KK_SIFRE"]
app = QApplication([])
app.setStyle("Fusion"); fontlari_yukle(); app.setStyleSheet(QSS)
sonuc, hatalar = [], []
sys.excepthook = lambda *a: (hatalar.append(a), sys.__excepthook__(*a))


def kontrol(ad, ok, ek=""):
    sonuc.append(bool(ok))
    print("TAMAM" if ok else "HATA ", ad, ek)


def bekle(n=8):
    for _ in range(n):
        app.processEvents(); time.sleep(.03)


def paket(yol):
    return XlsxPaket(yol, [SIFRE])


def baska_derisim(hedef, d):
    """Şablonun derişim başlıkları değişmiş kopyası: başka bir metodun kendi Excel'i yerine geçer"""
    p = XlsxPaket(SABLON); duzen.derisimleri_yaz(p, d); p.kaydet(hedef)
    return hedef


def eksen(yol):
    c = paket(yol).parcalar["xl/charts/chart1.xml"].decode()
    return [float(x) for x in re.findall(r'<c:max val="([^"]+)"/><c:min val="([^"]+)"/>', c)[0]] + re.findall(r'"minMax"/><c:max val="(\d+)"/></c:scaling>', c)


ay = Ayarlar(); ay["kayit_klasoru"] = os.path.join(G, "kayit")
for p in ("Selin Tan", "Mert Ak", "Rana Al"):
    personel_ekle(ay, p)
akm = M.metot_olustur("AKM", None, "Atıksu", "KMVO70_AKM.json")
akm.sablon_yukle("mv", SABLON); akm.sablon_yukle("kk", KK, SIFRE)
ay["sunucusuz"] = True          # giriş ekranı ayrı denenir: test_sunucu.py
w = ap.AnaPencere(ay); w.resize(1366, 768); w.show(); bekle()
s = w._aktif_sayfa(); L = s.veri_ekranlari; tu, kk = L[3], L[8]
ork = Hesaplayici(paket(KK).zip_bytes())
kontrol("kart okundu, TÜ ile aynı", len(kk.referans) == 21 and kk.fark is None and not kk.sonraki and kk.durum() == ("uygun", "21 değer, 1 tanesi uyarı bölgesinde"), kk.durum())
s._goster(kk); bekle(); w.grab().save(os.path.join(G, "kart.png"))
kontrol("açınca değişiklik oluşmuyor", not s.degisiklik_var)
kontrol("limitler Excel ile aynı", all(abs(kk.limitler()[a] - ork.deger("veriler", c + "9")) < 1e-12 for a, c in (("AUL", "F"), ("ÜUL", "G"), ("AKL", "H"), ("ÜKL", "I"))))

# ---- değişmeyen kart yazılmaz ----
L[0].tablo.item(0, 1).setText("10,5"); bekle(); s.kaydet()
yol = s.belgeler["kk"].calisma_dosyasi_yolu()
kontrol("kart değişmediyse dosyası oluşmuyor", not os.path.exists(yol) and not s.degisiklik_var, s.durum.text())

# ---- sonraki gözlemler ----
kk._ekle_tikla(); bekle()
kontrol("boş gözlem eksik görünüyor", kk.durum()[0] == "eksik", kk.durum())
kk.tablo.item(0, 1).setText("50,6"); kk._alan(kk.sonraki[0], "kisa", "ST"); kk._alan(kk.sonraki[0], "tarih", dt.date(2026, 4, 1)); kk._alan(kk.sonraki[0], "aciklama", "ara kontrol")
kk.tablo.setCurrentCell(0, 1); kk.tablo.yapistir("50,6\n51,2\n52,4"); bekle()
kontrol("yapıştırınca satır açılıyor", [k["x"] for k in kk.sonraki] == [50.6, 51.2, 52.4])
kontrol("limit denetimi", [kk.tablo.item(i, 5).text() for i in range(3)] == ["Limit içinde", "Uyarı bölgesi", "Kontrol dışı"] and kk.durum()[0] == "degil", kk.durum())
kk.metod.setText("SM 2540 D"); kk.metod.textEdited.emit("")
bekle(); w.grab().save(os.path.join(G, "gozlem.png"))
s.kaydet(); bekle()
h = Hesaplayici(paket(yol).zip_bytes())
v = lambda c: h.deger("veriler", c)      # noqa: E731
kontrol("gözlemler Excel'e yazıldı", [v("B30"), v("B31"), v("B32"), v("L30"), v("N30"), v("D4")] == [50.6, 51.2, 52.4, "ST", "ara kontrol", "SM 2540 D"] and v("M30") == 46113, v("M30"))
kontrol("limitler değişmedi, formüller aynı", h.formuller == ork.formuller and v("D9") == ork.deger("veriler", "D9") and v("N9") == "AUL: alt uyarı limiti")
kontrol("kart şifreli kaldı", open(yol, "rb").read(4) != b"PK\x03\x04")
kontrol("grafik ekseni sığmayan değere göre açıldı", eksen(yol)[0] >= 52.4 and eksen(yol)[1] <= 49.2, eksen(yol))
kontrol("kaydedince ekran aynı", kk.tablo.item(2, 5).text() == "Kontrol dışı" and [k["x"] for k in kk.sonraki] == [50.6, 51.2, 52.4] and not s.degisiklik_var and not kk._dosyadan_farkli())

# ---- sonraki gözlem varken TÜ değişirse limitler kendiliğinden değişmez ----
tu.veri[(1, 0)][0] = 51.4; tu._degisti(); bekle()
s._goster(kk); bekle()
kontrol("TÜ değişince uyarı", kk.fark == "degisti" and not kk.uyari_kart.isHidden() and kk.referans[0]["x"] == 50.4 and kk.durum()[0] == "eksik", kk.durum())
w.grab().save(os.path.join(G, "fark.png"))
kke.sor = lambda *a, **k: True
kk.al_dugme.click(); bekle(); s.kaydet(); bekle()
h = Hesaplayici(paket(yol).zip_bytes())
kontrol("TÜ değerleri alındı, gözlemler durdu", v("B9") == 51.4 and v("B32") == 52.4 and abs(v("D9") - sum(v("B%d" % r) for r in range(9, 30)) / 21) < 1e-12 and kk.fark is None)
# gün azalınca satırlar kayar
ms.sor = lambda *a, **k: True
from arayuz import ara_kesinlik_ekrani as ak
ak.sor = lambda *a, **k: True
tu.gun.setValue(5); bekle(); kk._tu_al(); bekle(); s.kaydet(); bekle()
h = Hesaplayici(paket(yol).zip_bytes())
kontrol("15 değere inince gözlemler yukarı kaydı", h.formuller[("veriler", "D9")].endswith("B9:B23)") and [v("B24"), v("B26"), v("B27"), v("N24"), v("N30")] == [50.6, 52.4, None, "ara kontrol", None]
        and v("N9") == "AUL: alt uyarı limiti", h.formuller[("veriler", "D9")])
s.ekranlari_kur(); bekle(); L = s.veri_ekranlari; tu, kk = L[3], L[8]
kontrol("yeniden açılınca aynı", len(kk.referans) == 15 and [k["x"] for k in kk.sonraki] == [50.6, 51.2, 52.4] and kk.sonraki[0]["aciklama"] == "ara kontrol")
s._goster(kk); kk._sil(2); kk._sil(1); kk._sil(0); bekle(); s.kaydet(); bekle()
h = Hesaplayici(paket(yol).zip_bytes())
kontrol("silinen gözlemler Excel'den de gitti", all(v(c) is None for c in ("B24", "L24", "M24", "N24")) and kk.sonraki == [])
kk.satir_ekle(200)
kontrol("kart 81 satırı aşmıyor", len(kk.sonraki) == 66 and not kk.ekle_dugme.isEnabled() or (bekle(), not kk.ekle_dugme.isEnabled())[1], kk.ipucu.text())
s.geri_al(); bekle()
kk.satir_ekle(1); kk.tablo.item(0, 1).setText("abc"); bekle(); s.kaydet()
kontrol("sayı olmayan gözlem kaydedilmiyor", s.degisiklik_var and "sayı olmayan" in s.durum.text(), s.durum.text())
s.geri_al(); bekle()

# ---- "yeni kopya" ayarında da kart tek dosya ----
ay["kayit_sekli"] = "yeni_kopya"; s.ekranlari_kur(); bekle(); kk = s.veri_ekranlari[8]
kontrol("yeni kopya: kart kaldığı yerden, TÜ şablondan; karta dokunulmadı", len(kk.referans) == 15 and kk.fark == "degisti", kk.durum())
kk.satir_ekle(1); kk.tablo.item(0, 1).setText("50,1"); bekle(); s.kaydet(); bekle()
kartlar = [f for f in os.listdir(os.path.dirname(yol)) if "kalite" in f]
kontrol("tek kart dosyası", kartlar == [os.path.basename(yol)] and Hesaplayici(paket(yol).zip_bytes()).deger("veriler", "B24") == 50.1, kartlar)
ay["kayit_sekli"] = "uzerine_yaz"; s.ekranlari_kur(); bekle()

# ---- yeni metot: boş kart, başka derişim ----
class Sahte(ap.YeniMetotPenceresi):
    def exec(self):
        self.ad.setText("Florür"); self.kategori.setCurrentText("Su")
        self.dosya_koy("mv", baska_derisim(os.path.join(G, "florur.xlsx"), [.1, .5, 2])); self.dosya_koy("kk", KK, SIFRE); self.bosalsin.setChecked(True)
        return QDialog.Accepted
ap.YeniMetotPenceresi = Sahte
w.yeni_metot(); bekle(); s = w._aktif_sayfa(); L = s.veri_ekranlari
kontrol("yeni metot kartıyla geldi", s.metot.ad == "Florür" and len(L) == 9 and L[8].durum()[0] == "bos" and L[8].gercek.text() == "0,5", L[8].durum())
h = Hesaplayici(paket(s.metot.sablon_yolu("kk")).zip_bytes())
kontrol("boş kartta eski veri yok, formüller aynı", h.formuller == ork.formuller and all(h.sabitler.get(("veriler", "%s%d" % (c, r))) is None for c in "BLM" for r in range(9, 90)))
s._goster(L[8]); bekle(); w.grab().save(os.path.join(G, "bos.png"))
tu = L[3]
for k in ("ST", "MA", "RA"):
    tu._analist_ekle(k)
for a in range(3):
    for sv, m in enumerate((.1, .5, 2)):
        tu.veri[(sv, a)] = [m * (1 + ((i * 7 + a * 3) % 5 - 2) / 100) for i in range(7)]
    tu.veri[("tarih", a)] = [dt.date(2026, 5, 4 + i) for i in range(7)]
tu._degisti(); bekle(); s._goster(L[8]); bekle(); w.grab().save(os.path.join(G, "florur.png"))
s.kaydet(); bekle()
y2 = s.belgeler["kk"].calisma_dosyasi_yolu(); h = Hesaplayici(paket(y2).zip_bytes())
kontrol("Florür kartı doldu", len(L[8].referans) == 21 and v("C9") == .5 and v("L9") == tu.analistler[0] and v("M9") == 46146 and L[8].durum()[0] == "uygun", (os.path.basename(y2), L[8].durum(), v("M9")))
kontrol("grafik ekseni 0,5 civarına geldi", eksen(y2)[1] < .49 and .51 < eksen(y2)[0] < .6, eksen(y2))
ms.metin_iste = lambda *a, **k: "Florür (KMVÖ12)"
s._yeniden_adlandir(); s.ekranlari_kur(); bekle()
kontrol("ad değişince iki dosya da taşındı", len(s.veri_ekranlari[8].referans) == 21 and sorted(os.listdir(os.path.join(ay["kayit_klasoru"], "Florür (KMVÖ12)"))) ==
        sorted(["florur.xlsx", os.path.basename(KK)]))

# ---- kart Excel'de açıksa: M.V. kaydedilir, kart bekler ----
b = s.belgeler["kk"]; asil = b.kaydet
def acik(g): raise PermissionError("Kart açık")
b.kaydet = acik
kk = s.veri_ekranlari[8]; kk.satir_ekle(1); kk.tablo.item(0, 1).setText("0,501"); bekle(); s.kaydet()
kontrol("kart yazılamazsa Kaydet açık kalıyor", s.degisiklik_var and "Excel kaydedildi" in s.durum.text(), s.durum.text())
b.kaydet = asil; s.kaydet(); bekle()
kontrol("sonra kaydedildi", not s.degisiklik_var and Hesaplayici(paket(b.calisma_dosyasi_yolu()).zip_bytes()).deger("veriler", "B30") == .501)

# ---- menü: aç / kapa ----
kod = s.metot.kod
gorunen = lambda: sum(not d.isHidden() for _a, d in w.adim_dugmeleri)      # noqa: E731
n = gorunen(); w.dugmeler[kod].click(); bekle(3); a = gorunen()
w.grab().save(os.path.join(G, "kapali.png"))
w.dugmeler[kod].click(); bekle(3)
kontrol("metoda tıklayınca adımlar kapanıp açılıyor", n == 12 and a == 0 and gorunen() == 12 and w._aktif_sayfa() is s, (n, a, gorunen()))
w.dugmeler[kod].click(); w.dugmeler[akm.kod].click(); bekle()
kontrol("başka metoda geçince onunki açılıyor", w._aktif_sayfa().metot.kod == akm.kod and gorunen() == 12)
w.dugmeler[akm.kod].click(); w.ayar_dugme.click(); bekle(3); w.grab().save(os.path.join(G, "ayar.png")); w.dugmeler[akm.kod].click(); bekle()
kontrol("Ayarlar'dan dönünce açık", gorunen() == 12)
kontrol("beklenmeyen hata yok", not hatalar)
print("\nSONUÇ:", "hepsi tamam" if all(sonuc) else "%d HATA" % sonuc.count(False)); print("ekranlar:", G)
