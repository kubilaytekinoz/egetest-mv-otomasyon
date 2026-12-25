# -*- coding: utf-8 -*-
# Word raporu testi:  MV_SABLON, MV_KK, MV_KK_SIFRE, MV_WORD, MV_WORD_SIFRE ortam değişkenleriyle  python testler/test_word.py
import io, os, re, sys, tempfile, time, zipfile
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
G = os.environ.get("MV_CIKTI") or tempfile.mkdtemp()
os.environ["EGETEST_MV_VERI"] = os.path.join(tempfile.mkdtemp(), "veri")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from PySide6.QtWidgets import QApplication
from arayuz import ana_pencere as ap, word_ekrani as we, metot_sayfasi as ms
from arayuz.parcalar import fontlari_yukle
from arayuz.stil import QSS
from cekirdek import metotlar as M, rapor
from cekirdek.ayarlar import Ayarlar
from cekirdek.personel import personel_ekle
from motor import word_rapor as wr
from motor.word_guncelle import WordPaket, metin, w as W
from motor.word_tablo import deger_yaz

SABLON, KK, SIFRE = os.environ["MV_SABLON"], os.environ["MV_KK"], os.environ["MV_KK_SIFRE"]
WORD, WSIFRE = os.environ["MV_WORD"], os.environ["MV_WORD_SIFRE"]
app = QApplication([]); app.setStyle("Fusion"); fontlari_yukle(); app.setStyleSheet(QSS)
sonuc, hatalar, uyarilar = [], [], []
sys.excepthook = lambda *a: (hatalar.append(a), sys.__excepthook__(*a))
we.uyar = lambda _u, b, m: uyarilar.append((b, m))
we.sor = lambda *a, **k: True


def kontrol(ad, ok, ek=""):
    sonuc.append(bool(ok)); print("TAMAM" if ok else "HATA ", ad, ek)


def bekle(n=8):
    for _ in range(n):
        app.processEvents(); time.sleep(.03)


def ac(yol):
    return WordPaket(yol, [WSIFRE])


def tablo(wd, kod):
    for t in wd.govde.iter(W + "tbl"):
        k = t.find(W + "tblPr/" + W + "tblCaption")
        if k is not None and k.get(W + "val").startswith("EMV %s " % kod):
            return [[metin(c) for c in r.findall(W + "tc")] for r in t.findall(W + "tr")]


# ---- sayı yazımı (Türkçe Excel gibi) ----
for v, b, y in ((.42804464979978685, "General", "0,42804465"), (104, "General", "104"), (98.00000000000001, "General", "98"), (10.21, "0.000", "10,210"),
                (1.0245, "0.00E+00", "1,02E+00"), (1.09, "0%", "109%"), (5e-05, "General", "5E-05"), (-.0357, "0.00", "-0,04"), (.0001, "General", "0,0001"),
                (45254, "mm-dd-yy", "24.11.2023"), (45254, "dd/mm/yy;@", "24.11.23"), (0.125, "0.00", "0,13"), (-0.0001, "0.00", "0,00")):
    kontrol("yazım %r %s" % (v, b), deger_yaz(v, b) == y, deger_yaz(v, b))

ay = Ayarlar(); ay["kayit_klasoru"] = os.path.join(G, "kayit")
for p in ("Selin Tan", "Mert Ak", "Rana Al", "Ece Naz"):
    personel_ekle(ay, p)
akm = M.metot_olustur("AKM", None, "Atıksu", "KMVO70_AKM.json")
akm.sablon_yukle("mv", SABLON); akm.sablon_yukle("kk", KK, SIFRE)
ay["sunucusuz"] = True          # giriş ekranı ayrı denenir: test_sunucu.py
w = ap.AnaPencere(ay); w.resize(1366, 768); w.show(); bekle()
s = w._aktif_sayfa()
a = next(x for x in s.adimlar if x["ad"] == "Word raporu")
kontrol("Word yüklenmeden de adım görünüyor", not isinstance(a["w"], we.WordEkrani))
bos = os.path.join(G, "bos.docx")
z = zipfile.ZipFile(bos, "w"); z.writestr("word/document.xml", '<w:document xmlns:w="%s"><w:body/></w:document>' % W[1:-1]); z.close()
try:
    s.metot.sablon_yukle("word", bos); kontrol("ilgisiz Word reddediliyor", False)
except ValueError:
    kontrol("ilgisiz Word reddediliyor", True)
s.metot.sablon_yukle("word", WORD, WSIFRE); s.ekranlari_kur(); bekle()
e = next(x["w"] for x in s.adimlar if x["ad"] == "Word raporu")
s._goster(e); bekle(); w.grab().save(os.path.join(G, "word1.png"))
kontrol("ekran açıldı", isinstance(e, we.WordEkrani) and e._son_no == "07" and e.no.text() == "08" and e.durum()[0] == "bos", e.durum())
isa = [k for k, x in e.kutular.items() if x.isChecked()]
kontrol("Excel'de işaretli analist seçili geldi", isa == ["RA", "*orn"], isa)
kontrol("değişiklik oluşmadı", not s.degisiklik_var)

# ---- aynı revizyonla yenile ----
e.hazirla(); bekle(); w.grab().save(os.path.join(G, "word2.png"))
yol = rapor.rapor_yolu(s.metot, ay)
kontrol("rapor yazıldı, uyarı penceresi yok", os.path.exists(yol) and not uyarilar, uyarilar)
kontrol("durum tamam", e.durum()[0] == "uygun", e.durum())
wd = ac(yol)
kontrol("bütün tablolar bulundu", not e._son_ozet["bulunamayan"] and len(e._son_ozet["tablolar"]) == 18, e._son_ozet["bulunamayan"])
kontrol("şifre korundu", wd.sifre == WSIFRE)
t = tablo(wd, "loq")
kontrol("LOQ tablosu", t[0][0] == "LOQ TAYİNİ" and t[-1][1:3] == ["LOQ", "4,28"] and len(t) == 16, t[-1])
t = tablo(wd, "ta1"); kontrol("TA1 RSDPOOL", t[-1][1] == "0,023" and len(t[3]) == 10, t[-1])
t = tablo(wd, "tu"); kontrol("TÜ RSDPOOL", t[-1][2] == "0,030")
kontrol("revizyon eklenmedi", wr.revizyonlar(wd)[-1][0] == "07")
kontrol("eski Excel resimleri dosyadan çıktı", sum(k.endswith(".emf") for k in wd.parcalar) == 1, [k for k in wd.parcalar if k.endswith(".emf")])
ilk = {k: v for k, v in wd.parcalar.items() if k in ("word/document.xml",)}
e.hazirla(); bekle()
kontrol("ikinci kez aynı sonuç", ac(yol).parcalar["word/document.xml"] == ilk["word/document.xml"])

# ---- Word'de elle düzeltme + Excel'de değişiklik ----
wd = ac(yol)
p = next(p for p in wd.govde.iter(W + "p") if "10, 20, ve 100 ppm" in metin(p))
i = metin(p).index("10, 20,"); wr.aralik_yaz(p, i, i + 6, "10, 50", False); wd.kaydet(yol)
loq = s.veri_ekranlari[0]; loq.tablo.item(0, 1).setText("12,5"); bekle(12)
kontrol("kaydedilmemiş değişiklik söyleniyor", e.durum() == ("eksik", "Kaydedilmemiş değişiklikler raporda yok"), e.durum())
s.kaydet(); bekle(12); kontrol("Excel değişince eksik", e.durum()[0] == "eksik", e.durum())
yeni_loq = wr.tr_sayi(s.belgeler["mv"].deger("loq", "D17"), 2)
s._goster(e); e.yeni.setChecked(True); bekle(); w.grab().save(os.path.join(G, "word3.png"))
kontrol("yeni revizyonda seçimler boş", not any(x.isChecked() for x in e.kutular.values()) and not e.neden.toPlainText())
e.ayni.setChecked(True); kontrol("vazgeçince seçimler geri geldi", [k for k, x in e.kutular.items() if x.isChecked()] == ["RA", "*orn"])
e.yeni.setChecked(True); e.kutular["RA"].setChecked(True)
kontrol("açıklama önerildi", e.neden.toPlainText().startswith("Rana AL personeline"), e.neden.toPlainText())
e.hazirla(); kontrol("sayfa no istenir", uyarilar and "sayfa" in uyarilar[-1][1], uyarilar); uyarilar.clear()
e.sayfa_no.setText("04-17"); e.kutular["MA"].setChecked(True); e.kutular["RA"].setChecked(False)
kontrol("öneri seçime uydu", "Mert AK" in e.neden.toPlainText() and "Rana" not in e.neden.toPlainText())
e.neden.setPlainText("LOQ çalışması yenilenmiştir.\nMert AK eklenmiştir."); e.hazirla(); bekle()
wd = ac(yol); r = wr.revizyonlar(wd)[-1]
kontrol("yeni revizyon", r[0] == "08" and r[1] == "04-17" and r[3].count("\n") == 1 and not uyarilar, (r, uyarilar))
bas = metin(wd.x("word/header2.xml")); kontrol("sayfa üstü", "08" in bas and r[2] in bas, bas[-60:])
met = "".join(metin(p) for p in wd.govde if p.tag == W + "p")
kontrol("metindeki LOQ", "değeri (%s)" % yeni_loq in met, yeni_loq)
kontrol("elle düzeltme duruyor", "10, 50, ve 100 ppm" in met)
g = [metin(x) for p in wd.govde if p.tag == W + "p" for x in p.iter(W + "r") if metin(x).strip() and wr._isaretli_run(x)]
kontrol("eski işaretler kalktı, yeniler kondu", yeni_loq in g and "Operatör 3" not in "".join(g) and any("Operatör 2" in x for x in g), g)
kontrol("tekrar yeni revizyon seçili kalmadı", e.ayni.isChecked() and e.no.text() == "09")
e._don(); bekle(); kontrol("önceki hale döndü", wr.revizyonlar(ac(yol))[-1][0] == "07" and e.durum()[0] == "eksik")

# ---- dört analist: tablolar büyür, yine sığar ----
ta = next(x for x in s.veri_ekranlari if x.tanim["id"] == "ta1")
mv, kk = s.excel_icerikleri()
v = wr.Veri(mv, kk); kontrol("veri okuma", v.ta_analist == ["ST", "MA", "RA"] and v.ta_tekrar == [7] * 9 and not v.eksikler() and not v.uygunsuzlar(), v.uygunsuzlar())

# ekrandan iki analist daha: beş kişilik rapor
personel_ekle(ay, "Deniz Bir"); personel_ekle(ay, "Umut Iki")
for kimlik in ("ta1", "tu", "geri_kazanim"):
    x = next(q for q in s.veri_ekranlari if q.tanim["id"] == kimlik)
    for kisa in ("DB", "UI"):
        x._analist_ekle(kisa); n = len(x.analistler) - 1
        for (sv, k) in [q for q in x.veri if q[1] == n]:
            x.veri[(sv, k)] = list(x.veri[(sv, 0)])
    x._yeniden_diz(); x._degisti()
ta = next(q for q in s.veri_ekranlari if q.tanim["id"] == "ta1")
ms_tarih = dict(ta.kisi_tarih); ta._analist_tasi(2, 1); bekle(14); ta._analist_tasi(3, -1); bekle(14)
s.kaydet(); bekle(14)
from motor.xlsx_paket import XlsxPaket
from motor.excel_hesap import Hesaplayici
hb = Hesaplayici(XlsxPaket(s.belgeler["mv"].calisma_dosyasi_yolu()).zip_bytes())
kontrol("kişinin tarihi kendi sütununda", list(ms_tarih) == ["RA"] and [hb.deger("TA1", c + "4") for c in "BCDEFGHIJKLMNOP"] == [None, None, 46090, None, None] * 3
        and [hb.deger("TA-ANOVA", c + "3") for c in "CDEFG"] == [None, None, 46090, None, None], [hb.deger("TA1", c + "4") for c in "BCDEF"])
mv, kk = s.excel_icerikleri(); v = wr.Veri(mv, kk)
kontrol("beş analist okundu", v.ta_analist == x.analistler or len(v.ta_analist) == 5 and len(v.tu_satir) == 5 and len(v.gk_blok) == 5, (v.ta_analist, list(v.tu_satir), v.kk_son))
s._goster(e); e.kutular["DB"].setChecked(True); e.hazirla(); bekle()
wd = ac(yol); t = tablo(wd, "ta1")
kontrol("beş kişilik rapor", not uyarilar and len(t[3]) == 16 and "Umut IKİ (Operatör 5)" in "".join(metin(p) + "|" for p in wd.govde.iter(W + "p")), (uyarilar, len(t[3])))
kontrol("operatör sayısı 5", sum(d[2] == "5" for d in e._son_ozet["degisen"]) == 4, e._son_ozet["degisen"])
wd.sifre = None; wd.kaydet(os.path.join(G, "bes.docx"))
# ---- eksik Excel ----
yeni = M.metot_olustur("Boş", None, "Atıksu"); yeni.sablon_yukle("mv", SABLON); yeni.olcumleri_bosalt(); yeni.sablon_yukle("word", WORD, WSIFRE)
s2 = ms.MetotSayfasi(yeni, ay); s2.resize(1200, 700); s2.show(); bekle()
e2 = next(x["w"] for x in s2.adimlar if x["ad"] == "Word raporu"); e2.hazirla()
kontrol("boş Excel'le rapor hazırlanmaz", uyarilar and "hesaplanmamış" in uyarilar[-1][1] and not os.path.exists(rapor.rapor_yolu(yeni, ay)), uyarilar[-1:])
kontrol("beklenmeyen hata yok", not hatalar)
print("görüntüler:", G)
print("hepsi tamam" if all(sonuc) else "SORUN VAR"); os._exit(0 if all(sonuc) else 1)
