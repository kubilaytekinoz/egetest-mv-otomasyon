# Arayüzü penceresiz çalıştırıp uçtan uca dener: giriş, yapıştırma, geri alma, analist sayısı, kayıt.
# Kullanım:  set MV_SABLON=C:\...\_M.V.EXCEL_2.xlsx  sonra  python testler\test_arayuz.py
import os, sys, glob, tempfile, time
os.environ["QT_QPA_PLATFORM"] = "offscreen"
os.environ["EGETEST_MV_VERI"] = tempfile.mkdtemp()
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
from PySide6.QtWidgets import QApplication
from PySide6.QtCore import Qt
from PySide6.QtTest import QTest
from openpyxl.utils import get_column_letter as L
from cekirdek.ayarlar import Ayarlar
from cekirdek import metotlar as M
from cekirdek.personel import personel_ekle
from motor import yapi
from motor.xlsx_paket import XlsxPaket
from motor.excel_hesap import Hesaplayici
from arayuz import ana_pencere, metot_sayfasi, matris_ekrani, ara_kesinlik_ekrani
from arayuz.stil import QSS

SABLON = os.environ.get("MV_SABLON", "_M.V.EXCEL_2.xlsx")
hata = 0


def kontrol(ad, sart, ek=""):
    global hata
    hata += not sart
    print("TAMAM" if sart else "HATA ", ad, ek)


app = QApplication([])
app.setStyle("Fusion")
app.setStyleSheet(QSS)
ay = Ayarlar()
ay["kayit_klasoru"] = tempfile.mkdtemp()
for x in ["Seda Taşkın Sözeri", "Merve Akarı", "Recep Aydın", "Mehmet Akif Kızılkaya"]:
    personel_ekle(ay, x)
m = M.metot_olustur("AKM", None, "Atıksu", "KMVO70_AKM.json")
m.sablon_yukle("mv", SABLON)
KK = os.environ.get("MV_KK")            # kalite kontrol kartı (isteğe bağlı) ve şifresi
if KK:
    m.sablon_yukle("kk", KK, os.environ.get("MV_KK_SIFRE"))
m2 = M.metot_olustur("Florür", None, "Su", None)
w = ana_pencere.AnaPencere(ay)
w.resize(1366, 768)
w.show()


def bekle():
    for _ in range(8):
        app.processEvents()
        time.sleep(0.03)


bekle()
s = w.sayfalar[m.kod]
loq, dog, ta, tu = s.veri_ekranlari
orj = Hesaplayici(XlsxPaket(SABLON).zip_bytes())
kontrol("ilk açılan sayfa Özet", s.yigin.currentWidget() is s.ozet)
kontrol("menüde altı adım", len(w.adim_dugmeleri) == 6)

# adım gezme
s.gezin(1); kontrol("sonraki adım LOQ tayini", s.yigin.currentWidget() is loq)
loq.sonraki_dugme.click(); kontrol("sayfa sonu düğmesi", s.yigin.currentWidget() is dog)
s._goster(loq); bekle()

# hücre düzenlenirken Excel'den sütun yapıştırma
oku = loq.giris_sutunlari[0]
QApplication.clipboard().setText("10,1\n10,2\n10,3\n9,9\n")
loq.tablo.setCurrentCell(0, oku); loq.tablo.editItem(loq.tablo.item(0, oku)); bekle()
QTest.keyClick(app.focusWidget() or loq.tablo, Qt.Key_V, Qt.ControlModifier); bekle()
kontrol("Ctrl+V alt alta dağıttı", [loq.tablo.item(r, oku).text() for r in range(4)] == ["10,1", "10,2", "10,3", "9,9"],
        [loq.tablo.item(r, oku).text() for r in range(5)])
loq.tablo.setCurrentCell(4, oku); loq.tablo.editItem(loq.tablo.item(4, oku)); bekle()
for yazi in ("9,7", "9,8"):       # yaz + Enter, yaz + Enter
    kutu = app.focusWidget(); kutu.selectAll(); QTest.keyClicks(kutu, yazi); QTest.keyClick(kutu, Qt.Key_Return); bekle()
kontrol("Enter ile alt satıra geçerek yazma", [loq.tablo.item(r, oku).text() for r in (4, 5)] == ["9,7", "9,8"]
        and loq.tablo.currentRow() == 6)
loq.tablo.setCurrentCell(0, oku); QTest.keyClick(loq.tablo, Qt.Key_Delete); bekle()
kontrol("eksik değer durumda görünüyor", loq.durum()[0] == "eksik", loq.durum())
loq.tablo.item(0, oku).setText("abc"); bekle()
kontrol("sayı olmayan hücre yakalandı", loq.durum()[0] == "degil" and s.degisiklik_var)
s.kaydet(); kontrol("hatalıyken kaydetmedi", s.degisiklik_var)

# başka metoda geçerken 'kaydetmeden devam et': ekranda dosyadaki değerler kalmalı
metot_sayfasi.kaydetme_sorusu = lambda *a: "atla"
w._sec(m2.kod); w._sec(m.kod); bekle()
kontrol("atılan değişiklik ekranda kalmadı", loq.tablo.item(0, oku).text() == "10,4" and not s.degisiklik_var)

# analist sayısı + iki kayıt şekli
matris_ekrani.sor = ara_kesinlik_ekrani.sor = lambda *a, **k: True


def dosya_kontrol(ad, yol, n, analistler):
    p = XlsxPaket(yol)
    h = Hesaplayici(p.zip_bytes())
    g = yapi.gruplar(p, "TA1", 3, 2, 3)
    kisa = [h.deger("TA1", "%s5" % L(c)) for c in g[0]]
    deger = all(abs(h.deger("TA1", "%s%d" % (L(g[sv][a]), 6 + r)) - ta.veri[(sv, a)][r]) < 1e-9
                for sv in range(3) for a in range(n) for r in range(7))
    yeni = [k for k, f in h.formuller.items() if "#REF" in f and "#REF" not in orj.formuller.get(k, "")]
    kontrol(ad, [len(x) for x in g] == [n] * 3 and kisa == analistler and deger and not yeni
            and abs(h.deger("BELİRSİZLİK", "D5") - h.deger("TA1", "B40")) < 1e-12, "%s %s" % (kisa, yeni))
    return h


s._goster(ta)
loq.tablo.item(0, oku).setText("10,5"); bekle(); s.kaydet()
yol = s.belgeler["mv"].kaynak
h = dosya_kontrol("3 analist, üzerine yaz", yol, 3, ["ST", "MA", "RA"])
kontrol("formüller aynı", h.formuller == orj.formuller)
kontrol("LOQ değeri yazıldı", h.deger("loq", "D4") == 10.5)

ta._analist_ekle("MAK")
for sv in range(3):
    ta.veri[(sv, 3)] = [x + 0.01 for x in ta.veri[(sv, 0)]]
ta._degisti(); bekle(); s.kaydet()
dosya_kontrol("4 analist, üzerine yaz", yol, 4, ["ST", "MA", "RA", "MAK"])

ay["kayit_sekli"] = "yeni_kopya"
s.ekranlari_kur(); bekle()
loq, dog, ta, tu = s.veri_ekranlari
ta._analist_cikar(1); bekle(); s.kaydet()
time.sleep(1.1)


def son():
    return max(glob.glob(os.path.join(ay["kayit_klasoru"], "**", "*.xlsx"), recursive=True), key=os.path.getmtime)


dosya_kontrol("2 analist, yeni kopya (1. kayıt)", son(), 2, ["ST", "RA"])
ta.veri[(0, 0)][0] = 10.7; ta._degisti(); bekle(); s.kaydet()
dosya_kontrol("2 analist, yeni kopya (2. kayıt)", son(), 2, ["ST", "RA"])

# ---------------- TÜ: analist x gün -----------------
def tu_kontrol(ad, yol, analistler, gun):
    p, n = XlsxPaket(yol), len(analistler)
    h = Hesaplayici(p.zip_bytes())
    son = 3 + n * gun
    ok = [h.deger("TÜ", "A%d" % r) for r in range(4, son + 1)] == [k for k in analistler for _ in range(gun)]
    ok &= h.deger("TÜ", "B%d" % (son + 1)) == "ORT" and h.deger("TÜ", "C%d" % (son + 21)) == n * gun
    ok &= abs(h.deger("TÜ", "C%d" % (son + 6)) - round(ara_kesinlik_ekrani.grubbs_siniri(n * gun), 3)) < 1e-12
    ok &= h.deger("BELİRSİZLİK", "D6") == h.deger("TÜ", "C%d" % (son + 29))
    g = yapi.gruplar(p, "TÜ-ANOVA", 2, 3, 3)
    ok &= [len(x) for x in g] == [n] * 3
    for sv, c in enumerate("CDE"):       # TÜ-ANOVA kopyası TÜ ile birebir
        for a in range(n):
            for r in range(gun):
                ok &= h.deger("TÜ-ANOVA", "%s%d" % (L(g[sv][a]), 5 + r)) == h.deger("TÜ", "%s%d" % (c, 4 + a * gun + r)) is not None
    b = yapi.anova_bloklari(p, "TÜ-ANOVA")
    ok &= all(len(x["ozet"]) == n and h.deger("TÜ-ANOVA", "D%d" % x["toplam"]) == n * gun - 1 for x in b)
    yeni = [k for k, x in h.formuller.items() if "#REF" in x and "#REF" not in orj.formuller.get(k, "")]
    kontrol(ad, ok and not yeni, "TU RSDPOOL %.5f, F %s" % (h.deger("BELİRSİZLİK", "D6"), [round(h.deger("TÜ-ANOVA", "F%d" % x["ara"]), 3) for x in b]))
    return h


def kk_kontrol(ad, yol, h, n):
    k = Hesaplayici(XlsxPaket(yol, [os.environ.get("MV_KK_SIFRE")]).zip_bytes())
    x = [k.deger("veriler", "B%d" % r) for r in range(9, 9 + n)]
    kontrol(ad, x == [h.deger("TÜ", "D%d" % r) for r in range(4, 4 + n)] and k.deger("veriler", "B%d" % (9 + n)) is None
            and abs(k.deger("veriler", "D9") - sum(x) / n) < 1e-9 and k.formuller[("veriler", "D9")].endswith("B%d)" % (8 + n)),
            k.formuller[("veriler", "D9")])


ay["kayit_sekli"] = "uzerine_yaz"
s.ekranlari_kur(); bekle()
loq, dog, ta, tu = s.veri_ekranlari
yol = s.belgeler["mv"].kaynak
s._goster(tu)
kontrol("TÜ dosyadan 3 analist x 7 gün okundu", tu.analistler == ["ST", "MA", "RA"] and tu.tekrar == 7 and tu.durum()[0] == "uygun", tu.durum())
ilk = [[tu._liste(sv, a) for sv in range(3)] for a in range(3)]
tu._degisti(); bekle(); s.kaydet()
h = tu_kontrol("TÜ 3 analist x 7 gün", yol, ["ST", "MA", "RA"], 7)
kontrol("TÜ formülleri ve ölçümleri şablonla aynı", {k: v for k, v in h.formuller.items() if k[0] == "TÜ"} == {k: v for k, v in orj.formuller.items() if k[0] == "TÜ"}
        and all(h.deger("TÜ", "%s%d" % (c, r)) == orj.deger("TÜ", "%s%d" % (c, r)) for c in "ABCDE" for r in range(4, 25)))

tu._analist_ekle("MAK")
kontrol("yeni analist boşken eksik görünüyor", tu.durum()[0] == "eksik", tu.durum())
p = ara_kesinlik_ekrani.AnalistPenceresi(tu, 3)
p.yapistir("\n".join("%02d.12.2026\t10,%d\t50,%d\t100,%d" % (i + 1, i, i, i) for i in range(7)))
p._kabul(); tu._degisti(); bekle()
kontrol("pencereye tarihli blok yapıştırma", tu.veri[(1, 3)] == [50 + i / 10 for i in range(7)] and tu.veri[("tarih", 3)][6].day == 7)
s.kaydet(); h = tu_kontrol("TÜ 4 analist x 7 gün", yol, ["ST", "MA", "RA", "MAK"], 7)
if os.environ.get("MV_CIKTI"):
    import shutil
    shutil.copy(yol, os.environ["MV_CIKTI"] + "_4.xlsx")
if KK:
    kk_yol = [x for x in glob.glob(os.path.join(ay["kayit_klasoru"], "**", "*.xlsx"), recursive=True) if x != yol and "20" not in os.path.basename(x)]
    kk_kontrol("KK kartı 28 gözlem", kk_yol[0], h, 28)
    if os.environ.get("MV_CIKTI"):
        open(os.environ["MV_CIKTI"] + "_kk.xlsx", "wb").write(XlsxPaket(kk_yol[0], [os.environ.get("MV_KK_SIFRE")]).zip_bytes())
tu.gun.setValue(5); bekle(); tu._analist_cikar(1); bekle(); s.kaydet()
h = tu_kontrol("TÜ 3 analist x 5 gün", yol, ["ST", "RA", "MAK"], 5)
if KK:
    kk_kontrol("KK kartı 15 gözlem", kk_yol[0], h, 15)
s.ekranlari_kur(); bekle(); tu = s.veri_ekranlari[3]
kontrol("yeniden açılınca aynı", tu.analistler == ["ST", "RA", "MAK"] and tu.tekrar == 5 and tu.veri[(1, 2)] == [50 + i / 10 for i in range(5)])
tu.gun.setValue(9); bekle(); kontrol("gün artınca kartlar eksik", tu._kart_durumu(0, 0) == "eksik" and tu.tekrar == 9)
s.geri_al(); bekle(); kontrol("geri al 5 güne döndürdü", tu.tekrar == 5 and tu.gun.value() == 5 and tu._uyumlu())
tu._analist_cikar(2); tu._analist_cikar(1); bekle(); s.kaydet()
kontrol("tek analist kaydedildi", not s.degisiklik_var and Hesaplayici(XlsxPaket(yol).zip_bytes()).deger("TÜ", "B9") == "ORT", s.durum.text())
if os.environ.get("MV_CIKTI"):
    shutil.copy(yol, os.environ["MV_CIKTI"] + "_1.xlsx")
print("\nSONUÇ:", "hepsi tamam" if not hata else "%d hata" % hata)
sys.exit(bool(hata))
