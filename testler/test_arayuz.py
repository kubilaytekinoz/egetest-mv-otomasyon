# Arayüzü penceresiz çalıştırıp uçtan uca dener: giriş, yapıştırma, geri alma, analist sayısı, kayıt.
# Kullanım:  set MV_SABLON=C:\...\_M.V.EXCEL_2.xlsx  sonra  python testler\test_arayuz.py
import os, re, sys, glob, tempfile, time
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
for x in ["Sema Tan Sönmez", "Mert Akın", "Recai Ada", "Mehmet Ali Kaya"]:
    personel_ekle(ay, x)
m = M.metot_olustur("AKM", None, "Atıksu", "KMVO70_AKM.json")
m.sablon_yukle("mv", SABLON)
KK = os.environ.get("MV_KK")            # kalite kontrol kartı (isteğe bağlı) ve şifresi
if KK:
    m.sablon_yukle("kk", KK, os.environ.get("MV_KK_SIFRE"))
m2 = M.metot_olustur("Florür", None, "Su", None)
ay["sunucusuz"] = True          # giriş ekranı ayrı denenir: test_sunucu.py
w = ana_pencere.AnaPencere(ay)
w.resize(1366, 768)
w.show()


def bekle():
    for _ in range(8):
        app.processEvents()
        time.sleep(0.03)


bekle()
s = w.sayfalar[m.kod]
loq, dog, ta, tu, gk = s.veri_ekranlari[:5]
orj = Hesaplayici(XlsxPaket(SABLON).zip_bytes())
kontrol("ilk açılan sayfa Özet", s.yigin.currentWidget() is s.ozet)
kontrol("menüde on iki satır", len(w.adim_dugmeleri) == 12)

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
    sp, bicim = XlsxPaket(SABLON), {"ST": "B", "MA": "C", "RA": "D"}
    kontrol(ad + " biçimi", all(yapi.stil_oku(p, "TA1", "%s5" % L(x[a])) == yapi.stil_oku(sp, "TA1", bicim.get(k, "B") + "5")
                               for x in g for a, k in enumerate(analistler)))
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
loq, dog, ta, tu, gk = s.veri_ekranlari[:5]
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
    sp = XlsxPaket(SABLON)
    bicim = {"ST": "4", "MA": "11", "RA": "18"}
    ok_b = all(yapi.stil_oku(p, "TÜ", "A%d" % (4 + a * gun + i)) == yapi.stil_oku(sp, "TÜ", "A" + bicim.get(k, "4"))
               for a, k in enumerate(analistler) for i in range(gun))
    kontrol(ad + " biçimi", ok_b)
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
loq, dog, ta, tu, gk = s.veri_ekranlari[:5]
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
tu._analist_cikar(2); bekle(); s.kaydet()
kontrol("iki analist kaydedildi", not s.degisiklik_var and Hesaplayici(XlsxPaket(yol).zip_bytes()).deger("TÜ", "B14") == "ORT", s.durum.text())
# ---------------- Geri kazanım -----------------
import math
from lxml import etree
from arayuz import geri_kazanim_ekrani
geri_kazanim_ekrani.sor = lambda *a, **k: True
GK = "GERİ KAZANIM"


def resim_satirlari(p):
    k = etree.fromstring(p.parcalar["xl/drawings/drawing3.xml"])
    return [int(x.text) for x in k.xpath("//*[local-name()='from']/*[local-name()='row']")]


def gk_kontrol(ad, etiketler, okuma):
    p = XlsxPaket(yol)
    h, n = Hesaplayici(p.zip_bytes()), len(etiketler) * okuma
    d = lambda c: h.deger(GK, c)
    kay = n - 21
    sp, bicim = XlsxPaket(SABLON), {"MA": 4, "ST": 11, "RA": 18}
    ok_b = True
    for a, k in enumerate(etiketler):
        b0 = bicim.get(k.split("/")[0], 4)
        for i, o in ((0, 0), (1, 1), (okuma - 1, 6)):
            ok_b &= all(yapi.stil_oku(p, GK, "%s%d" % (c, 4 + a * okuma + i)) == yapi.stil_oku(sp, GK, "%s%d" % (c, b0 + o)) for c in "BCDEFGH")
    kontrol(ad + " biçimi", ok_b)
    x = [d("G%d" % r) / d("F%d" % r) for r in range(4, 4 + n)]
    m = sum(x) / n
    sd = math.sqrt(sum((v - m) ** 2 for v in x) / (n - 1))
    bek = math.sqrt(((1 - m) / 2) ** 2 + sd * sd / n) / m
    ok = [d("B%d" % (4 + a * okuma)) for a in range(len(etiketler))] == etiketler
    ok &= yapi.dikey_birlesimler(p, GK, 2, 4, 3 + n) == [(4 + a * okuma, 3 + (a + 1) * okuma) for a in range(len(etiketler))]
    ok &= [d("C%d" % r) for r in range(4, 4 + n)] == [i + 1 for _ in etiketler for i in range(okuma)]
    ok &= abs(d("H%d" % (34 + kay)) - bek) < 1e-12 and d("H%d" % (27 + kay)) == n
    ok &= abs(h.deger("BELİRSİZLİK", "D7") - bek) < 1e-12 and abs(h.deger("ÖRN.BELİRSİZLİK", "D8") - bek) < 1e-12
    ok &= h.formuller[(GK, "N%d" % (54 + kay))] == orj.formuller[(GK, "N54")] and d("H%d" % (56 + kay)) == 20    # dokunulmadı
    ok &= all(h.sabitler.get((GK, "%s%d" % (c, r))) == orj.sabitler.get((GK, "%s%d" % (c, r))) for c in "QRSTU" for r in range(3, 12))
    ok &= all(h.formuller.get((GK, "V%d" % r)) == orj.formuller.get((GK, "V%d" % r)) for r in range(5, 12))
    o = resim_satirlari(XlsxPaket(SABLON))
    ok &= resim_satirlari(p) == [r + kay if r > 24 else r for r in o]
    ok &= not [k for k, v in h.formuller.items() if "#REF" in v and k != (GK, "N%d" % (54 + kay))]
    kontrol(ad, ok, "belirsizlik %.5f, resimler %s" % (h.deger("BELİRSİZLİK", "D7"), resim_satirlari(p)))
    return h


s.ekranlari_kur(); bekle()
gk = s.veri_ekranlari[4]
s._goster(gk)
kontrol("geri kazanım dosyadan okundu", gk.analistler == ["MA", "ST", "RA"] and gk.durum()[0] == "uygun", gk.durum())
gk._degisti(); bekle(); s.kaydet()
h = gk_kontrol("GK 3 analist x 7 okuma", ["MA", "ST", "RA/09.03.2026"], 7)
kontrol("GK hücreleri şablonla birebir aynı", all(h.formuller.get(k) == v for k, v in orj.formuller.items() if k[0] == GK)
        and all(h.sabitler.get(k) == v for k, v in orj.sabitler.items() if k[0] == GK))
gk._analist_ekle("MAK"); bekle()
kontrol("eksikken sonuç gösterilmiyor", gk.durum()[0] == "eksik" and gk.sonuc_etiketleri[0][1].text() == "–" and not gk.uyari.isHidden(), gk.durum())
p = geri_kazanim_ekrani.OkumaPenceresi(gk, 3)
QApplication.clipboard().setText("24,1\n24,2\n24,3\n24,4\n24,5\n24,6\n24,7\n")
p._yapistir(); p._kabul(); gk._degisti(); bekle()
kontrol("okuma yapıştırma", gk.veri[(0, 3)][6] == 24.7 and gk.durum()[0] == "uygun", gk.durum())
s.kaydet(); gk_kontrol("GK 4 analist x 7 okuma", ["MA", "ST", "RA/09.03.2026", "MAK"], 7)
if os.environ.get("MV_CIKTI"):
    shutil.copy(yol, os.environ["MV_CIKTI"] + "_gk4.xlsx")
gk.spike.setText("6"); gk._miktar_degisti(); bekle()
kontrol("spike değişince teorik ve sınır kontrolü", gk.teorik() == 20 and gk.durum()[0] == "degil", gk.durum())
gk.spike.setText("on"); gk._miktar_degisti(); bekle(); s.kaydet()
kontrol("spike sayı değilken kaydetmedi", s.degisiklik_var)
gk.spike.setText("10"); gk._miktar_degisti()
gk._analist_cikar(0); gk.gun.setValue(5); bekle(); s.kaydet()
gk_kontrol("GK 3 analist x 5 okuma", ["ST", "RA/09.03.2026", "MAK"], 5)
s.ekranlari_kur(); bekle(); gk = s.veri_ekranlari[4]
kontrol("GK yeniden açılınca aynı", gk.analistler == ["ST", "RA", "MAK"] and gk.tekrar == 5 and gk.veri[(0, 2)] == [24.1, 24.2, 24.3, 24.4, 24.5])
gk._analist_cikar(2); bekle(); s.kaydet()
gk_kontrol("GK 2 analist x 5 okuma", ["ST", "RA/09.03.2026"], 5)
# ---------------- Hacim, örnekleme, toplam -----------------
from arayuz import ornekleme_ekrani
ornekleme_ekrani.sor = lambda *a, **k: True
OR = "atıksu-örneklemeden gelen"
s.ekranlari_kur(); bekle()
hac, orn, top = s.veri_ekranlari[5:8]
s._goster(hac)
kontrol("terazi sapması 0,0001 görünüyor", hac.tablo.item(2, 3).text() == "0,0001")
hac._degisti() if hasattr(hac, "_degisti") else s._degisti(); bekle(); s.kaydet()
h = Hesaplayici(XlsxPaket(yol).zip_bytes())
kontrol("hacim sayfası aynen kaldı", all(h.sabitler.get(k) == v for k, v in orj.sabitler.items() if k[0] in ("hacim belirsizliği", OR))
        and all(h.formuller.get(k) == v for k, v in orj.formuller.items() if k[0] in ("hacim belirsizliği", OR)),
        [(k, v, h.sabitler.get(k)) for k, v in orj.sabitler.items() if k[0] in ("hacim belirsizliği", OR) and h.sabitler.get(k) != v][:4])
hac.tablo.item(1, 3).setText("0,1234567"); bekle(); s.kaydet()
kontrol("yeni sapma Excel'e yazıldı", abs(Hesaplayici(XlsxPaket(yol).zip_bytes()).deger("hacim belirsizliği", "E5") - 0.123457) < 1e-9)
hac.tablo.item(1, 3).setText("1,5"); bekle()


def orn_kontrol(ad, n):
    h = Hesaplayici(XlsxPaket(yol).zip_bytes())
    d = lambda c: h.deger(OR, c)
    v = [[d("%s%d" % (c, 6 + i)) for c in "FGHI"] for i in range(n)]
    dA = sum(abs(a - b) + abs(c - e) for a, b, c, e in v) / 2 / n
    rT = sum(abs((a + b) / 2 - (c + e) / 2) for a, b, c, e in v) / n
    o = [sum(x) / 4 for x in v]
    m = sum(o) / n
    sd = math.sqrt(sum((x - m) ** 2 for x in o) / (n - 1))
    bek = math.sqrt(abs(sd * sd) - (rT / math.sqrt(2)) ** 2) / m
    k = n - 8
    ok = v == [x["sonuc"] for x in orn.kayitlar] and d("I%d" % (14 + k)) == "ORTALAMA"
    ok &= abs(d("H%d" % (18 + k)) - dA / 1.128 / m * 100) < 1e-9 and abs(h.deger("ÖRN.BELİRSİZLİK", "D7") - bek) < 1e-12
    # 55. satırdan aşağısı ve sağdaki şekiller hiç değişmemeli
    ok &= all(h.formuller.get(x) == f for x, f in orj.formuller.items() if x[0] == OR and int(re.sub("[A-Z]", "", x[1])) > 40)
    ok &= all(h.sabitler.get(x) == f for x, f in orj.sabitler.items() if x[0] == OR and int(re.sub("[A-Z]", "", x[1])) > 40)
    ok &= XlsxPaket(yol).parcalar["xl/drawings/drawing6.xml"] == XlsxPaket(SABLON).parcalar["xl/drawings/drawing6.xml"]
    kontrol(ad, ok, "D7 = %.4f" % h.deger("ÖRN.BELİRSİZLİK", "D7"))


s._goster(orn)
kontrol("örnekleme okundu", len(orn.kayitlar) == 8 and orn.durum()[0] == "uygun", orn.durum())
for i in range(4):
    orn.kayitlar.append({"personel": "DENEME", "tarih": None, "yer": "Yer %d" % i, "metot": "TS ISO 5667-10", "nokta": "AS-%d" % i,
                         "sonuc": [10 + i, 11 + i, 12.5 + i, None]})
orn._listeyi_kur(); orn._degisti(); bekle()
s._goster(top); bekle()
kontrol("eksik adım toplam ekranda uyarılıyor", top.durum()[0] == "eksik" and not top.uyari.isHidden(), top.uyari.text())
p = ornekleme_ekrani.NoktaPenceresi(orn, 8)
p.kutular[3].setText("13,1"); p._kabul()
for i in range(9, 12):
    orn.kayitlar[i]["sonuc"][3] = 13 + i / 10
orn._degisti(); bekle(); s.kaydet(); orn_kontrol("örnekleme 12 nokta", 12)
if os.environ.get("MV_CIKTI"):
    shutil.copy(yol, os.environ["MV_CIKTI"] + "_orn12.xlsx")
for _ in range(7):
    orn._nokta_cikar(0)
bekle(); s.kaydet(); orn_kontrol("örnekleme 5 nokta", 5)

# bir adımdaki kaydedilmemiş değer, başka adım satır ekleyince de toplamda sayılmalı
once = top.belge.deger("BELİRSİZLİK", "D11")
hac.tablo.item(1, 3).setText("30"); bekle()
gk._analist_ekle("MA"); gk.veri[(0, len(gk.analistler) - 1)] = [24.0] * gk.tekrar; gk._degisti(); time.sleep(.2); bekle()
s._goster(top); bekle()
canli = top.belge.deger("BELİRSİZLİK", "D11")
s.kaydet()
kontrol("canlı toplam = kaydedilen toplam", abs(canli - Hesaplayici(XlsxPaket(yol).zip_bytes()).deger("BELİRSİZLİK", "D11")) < 1e-12 and canli > once,
        "%.4f -> %.4f" % (once, canli))

# yeni çalışma: ölçümleri boşalt, geri al, sonra boş kaydet
metot_sayfasi.sor = lambda *a, **k: True
s._olcumleri_bosalt(); bekle()
kontrol("boşaltınca ölçüm adımları boş, cihazlar duruyor", [e.durum()[0] for e in s.veri_ekranlari[:8]] == ["bos", "bos", "bos", "bos", "bos", "uygun", "bos", "bos"],
        [e.durum()[0] for e in s.veri_ekranlari])
e = s.veri_ekranlari
s._goster(e[2]); bekle()
kontrol("boş TA1'de sahte UYGUN yok", not [x.text() for _t, x in e[2].sonuc_etiketleri if "uygun" in x.text() or x.text() == "-9"])
s._goster(e[0]); bekle()
kontrol("boş LOQ'da %0,0 yok", "0,0" not in [e[0].tablo.item(0, c).text() for c in range(e[0].tablo.columnCount()) if e[0].tablo.item(0, c)])
s.geri_al(); bekle()
kontrol("geri al ölçümleri geri getirdi", loq is not None and s.veri_ekranlari[4].durum()[0] == "uygun" and s.veri_ekranlari[0].durum()[0] == "uygun")
s._olcumleri_bosalt(); bekle(); s.kaydet(); s.ekranlari_kur(); bekle()
kontrol("boş çalışma kaydedilip açıldı", not s.degisiklik_var and s.veri_ekranlari[0].durum()[0] == "bos" and s.ozet.devam.text().endswith("LOQ tayini"), s.ozet.cumle.text())
h = Hesaplayici(XlsxPaket(yol).zip_bytes())
kontrol("boş çalışmada formüller duruyor", len(h.formuller) > 400 and not [k for k, v in h.formuller.items() if "#REF" in v and k[0] != GK])
if os.environ.get("MV_CIKTI"):
    shutil.copy(yol, os.environ["MV_CIKTI"] + "_1.xlsx")
print("\nSONUÇ:", "hepsi tamam" if not hata else "%d hata" % hata)
sys.exit(bool(hata))
