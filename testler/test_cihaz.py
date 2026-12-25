# -*- coding: utf-8 -*-
# Cihaz dosyalarından alma (LOQ, TA1, TÜ).  MV_BAKIR=<Excel> python testler/test_cihaz.py     Cihaz dosyaları burada üretilir.
import datetime as dt, os, random, sys, tempfile, time
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
G = tempfile.mkdtemp()
os.environ["EGETEST_MV_VERI"] = os.path.join(G, "veri")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from PySide6.QtWidgets import QApplication
from PySide6.QtCore import QDate
from arayuz import cihaz_penceresi as cp, metot_sayfasi as ms
from arayuz.parcalar import fontlari_yukle
from arayuz.stil import QSS
from cekirdek import cihaz, metotlar as M
from cekirdek.ayarlar import Ayarlar
from cekirdek.personel import personel_ekle
from motor.xlsx_paket import XlsxPaket
from motor.excel_hesap import Hesaplayici

app = QApplication([]); app.setStyle("Fusion"); fontlari_yukle(); app.setStyleSheet(QSS)
sonuc, hatalar, uyarilar = [], [], []
sys.excepthook = lambda *a: (hatalar.append(a), sys.__excepthook__(*a))
cp.uyar = lambda _u, b, m: uyarilar.append(m)


def kontrol(ad, ok, ek=""):
    sonuc.append(bool(ok)); print("TAMAM" if ok else "HATA ", ad, ek)


def bekle(n=8):
    for _ in range(n):
        app.processEvents(); time.sleep(.03)


def csv(ad, satirlar, kod="utf-16"):
    y = os.path.join(G, ad)
    with open(y, "w", encoding=kod, newline="") as f:
        f.write("\r\n".join(["Sample name\tA484\tConcentration"] + ["%s\t%s\t%s" % s for s in satirlar]) + "\r\n")
    return y


LOQ = csv("BakirXLOQ_7_9_2026_1_31_42_PM.csv", [("X_LOQ  %d" % (i + 1), "0.081", "%.3f" % (.096 + i * .001)) for i in range(5)])
TA = csv("Bakir_X_TA_7_10_2026_1_36_28_PM.csv", [("X_TA_%sppm %d" % (d, i + 1), "0.2", "%.3f" % (float(d) * (1 + i * .004))) for d in ("0.3", "1 ", "2.5") for i in range(7)])
TU = [csv("BakirXTU%d_7_%d_2026_1_32_31_PM.csv" % (g, 12 + g), [("X_TÜ%d %sppm %d" % (g, d, i + 1), "185.510", "%.3f" % (float(d) * (1 + g * .01 + i * .02)))
      for d in ("0.3", "1 ", "2.5") for i in range(2)]) for g in (2, 1)]
d = cihaz.oku(TA)
kontrol("dosya okundu", d["tur"] == "ta" and d["tarih"] == dt.date(2026, 7, 10) and len(d["okumalar"]) == 21 and d["okumalar"][8]["derisim"] == 1.0, (d["tur"], d["tarih"]))
d = cihaz.oku(TU[0]); kontrol("TÜ günü ve tarih, absorbans kullanılmıyor", (d["tur"], d["gun"], d["tarih"]) == ("tu", 2, dt.date(2026, 7, 14)) and d["okumalar"][4]["sonuc"] == 2.55)
kontrol("tarih sırası", cihaz.dosya_tarihi("a_13_7_2026_1_2_3_PM.csv") == dt.date(2026, 7, 13) and cihaz.dosya_tarihi("a.csv") is None)
v = csv("virgul.csv", [("Y LOQ 1", "0,1", "0,098"), ("Y LOQ 2", "0,1", "-----")], "utf-8"); d = cihaz.oku(v)
kontrol("virgüllü ve okunamayan satır", d["okumalar"][0]["sonuc"] == .098 and d["atlanan"] == ["Y LOQ 2"])

# ---- LOQ dağıtımı: her tohumda kurallara uyuyor ----
t = lambda g: dt.date(2026, 1, g)
BAG = [(1, 0, False), (2, 1, False), (3, 2, False), (5, 6, True)]
havuz = [{"x": i, "kisa": k, "tarih": t(g)} for i, (k, g) in enumerate([("A", 1)] * 4 + [("B", 2)] * 3 + [("C", 3)] * 3 + [("D", 4)] * 5)]
ok = True
for s in range(40):
    x = cihaz.loq_dagit(havuz, 10, BAG, rastgele=random.Random(s))
    say = {k: sum(q["kisa"] == k for q in x) for k in "ABCD"}
    ok &= min(say.values()) >= 1 and sum(say.values()) == 10 and len({q["x"] for q in x}) == 10 and len({q["tarih"] for q in x[:4]}) == 1 and x[5]["tarih"] == x[6]["tarih"] and [q["tarih"] for q in x] == sorted(q["tarih"] for q in x)
kontrol("LOQ dağıtımı: herkesten en az 1, tarih sırasında, bağlı satırlar aynı gün", ok, say)

ay = Ayarlar(); ay["kayit_klasoru"] = os.path.join(G, "kayit")
for ad, k in (("Yeni Biri", "YB"), ("Diğer Kişi", "DK")):
    personel_ekle(ay, ad, k)
m = M.metot_olustur("Bakır", None, "Su"); m.sablon_yukle("mv", os.environ["MV_BAKIR"])
s = ms.MetotSayfasi(m, ay); s.resize(1366, 860); s.show(); bekle()
E = {x.tanim["id"]: x for x in s.veri_ekranlari}
loq, ta, tu = E["loq"], E["ta1"], E["tu"]
f0 = dict(s.belgeler["mv"].hesap.formuller)


def al(ekran, tur, yollar, kisi, resim=None):
    s._goster(ekran); bekle(2)
    ds = [cihaz.oku(y) for y in yollar]
    ds.sort(key=lambda d: (d["gun"] or 0, d["tarih"]))
    p = {"loq": cp.LoqPenceresi, "ta": cp.TaPenceresi, "tu": cp.TuPenceresi}[tur](ekran, ds)
    ilk = p.tamam.isEnabled()
    p.kisi.setCurrentIndex(p.kisi.findData(kisi)); p.hazirla()
    ara = p.tamam.isEnabled()
    p.show(); bekle(3)
    if resim:
        p.grab().save(os.path.join(G, resim))
    p.close()
    if p.tamam.isEnabled():
        p.yerlestir(); bekle()
    return p, ilk, ara


cp.dosyalari_sec = lambda _u: [TA]
cp.cihazdan_al(loq, "loq"); kontrol("yanlış adımın dosyası alınmıyor", uyarilar and "TA1" in uyarilar[-1], uyarilar[-1:])

eski = loq.olcum_kayitlari()
kontrol("Excel'deki bağlı satırlar bulundu", loq.baglar() == BAG, loq.baglar())
p, ilk, _ = al(loq, "loq", [LOQ], "YB", resim="p_loq.png")
kontrol("kişi seçilmeden yerleştirilmiyor", not ilk)
yeni = loq.olcum_kayitlari(); kisi = {k["kisa"] for k in yeni}
kaynak = [(k["x"], k["tarih"], k["kisa"]) for k in eski] + [(round(.096 + i * .001, 3), dt.date(2026, 7, 9), "YB") for i in range(5)]
kontrol("LOQ: eski ve yeni karışık, dört kişi de var", len(kisi) == 4 and all((k["x"], k["tarih"], k["kisa"]) in kaynak for k in yeni), {k: sum(q["kisa"] == k for q in yeni) for k in kisi})
tey = {yeni[i]["kisa"] for i in loq.secilenler}
kontrol("teyitte herkesten en az bir", len(tey) == 4 and len(set(loq.secilenler)) == 5, loq.secilenler)
s.grab().save(os.path.join(G, "loq.png"))
p, _, _ = al(loq, "loq", [LOQ], "YB")
son = [(k["x"], k["tarih"], k["kisa"]) for k in loq.olcum_kayitlari()]
havuz = [(k["x"], k["tarih"], k["kisa"]) for k in yeni] + [q for q in kaynak[len(eski):] if q not in [(k["x"], k["tarih"], k["kisa"]) for k in yeni]]
kontrol("aynı dosya yeniden: ölçümler çoğalmıyor", len(son) == 10 and all(son.count(q) <= havuz.count(q) for q in son))

n0 = {k: list(v) for k, v in ta.veri.items()}
al(ta, "ta", [TA], "YB", resim="p_ta.png")
kontrol("TA1: yeni kişi eklendi, değerler yerinde, eskiler aynı", ta.analistler[-1] == "YB" and ta.veri[(0, 3)][1] == round(.3 * 1.004, 3) and ta.veri[(2, 3)][6] == round(2.5 * 1.024, 3)
        and all(ta.veri[k] == v for k, v in n0.items()) and ta.tarih.text() == "11.06.2024 - 10.07.2026", ta.tarih.text())
eski_tu = {k: list(v) for k, v in tu.veri.items()}
# ---- geri kazanım ----
gk = E["geri_kazanim"]
GK = csv("BakirXGK_7_20_2026_1_31_14_PM.csv", [("XGK 1 ppm sp %d" % (i + 1) if i != 2 else "", "0.76", "%.3f" % (.99 + i * .004)) for i in range(7)])
d = cihaz.oku(GK); kontrol("geri kazanım dosyası okundu, adı boş satır atlanmadı", d["tur"] == "gk" and len(d["okumalar"]) == 7 and d["okumalar"][2]["ad"] == "")
kontrol("addan numune no", cihaz.numune_no("26/HS-001-2 1 ppm sp 1") == "26/HS-001-2" and cihaz.numune_no("XGK 1 ppm") == "")
gk0, k0 = {k: list(v) for k, v in gk.veri.items()}, {k: dict(v) for k, v in gk.kisi.items()}
s._goster(gk); bekle(2); p = cp.GkPenceresi(gk, [d]); p.show(); bekle(3)
kontrol("GK: kişi seçilmeden yerleştirilmiyor", not p.tamam.isEnabled())
p.kisi.setCurrentIndex(p.kisi.findData("YB")); p.hazirla(); p.no.setText("26/HS-001"); p.numune.setText("abc")
kontrol("GK: hatalı numune", not p.tamam.isEnabled())
p.numune.setText("0,007"); p.tablo.item(2, p.AD).setText("XGK 2 ppm sp 3")
kontrol("GK: elle yazılan addan spiked teorik", p.tablo.item(2, p.SPIKE).text() == "2" and p.tablo.item(0, p.GK).text() == "%98,3", p.tablo.item(0, p.GK).text())
p.tablo.item(2, p.AD).setText("XGK 1 ppm sp 3"); bekle(2); p.grab().save(os.path.join(G, "p_gk.png")); p.close(); p.yerlestir(); bekle()
a = gk.analistler.index("YB")
kontrol("GK: değerler, tarih, numune yerinde; eskiler aynı", gk.veri[(0, a)] == [round(.99 + i * .004, 3) for i in range(7)] and gk.kisi["YB"]["no"] == "26/HS-001" and gk.kisi["YB"]["numune"] == .007
        and gk.kisi["YB"]["satir"] == {} and gk.kisi_tarih["YB"] == dt.date(2026, 7, 20) and all(gk.veri[k] == v for k, v in gk0.items()) and all(gk.kisi[k] == v for k, v in k0.items()))
s._goster(gk); bekle(3); s.grab().save(os.path.join(G, "gk.png"))
uyarilar.clear(); cp.dosyalari_sec = lambda _u: [GK]; cp.cihazdan_al(loq, "loq"); kontrol("GK dosyası LOQ'ya alınmıyor", "Geri kazanım" in uyarilar[-1])

p, _, ara = al(tu, "tu", TU, "YB", resim="p_tu.png")
a = tu.analistler.index("YB")
g1, g2 = dt.date(2026, 7, 13), dt.date(2026, 7, 14)
kontrol("TÜ: iki dosyadaki dört okumanın hepsi, tarih sırasıyla", tu.veri[(1, a)] == [1.01, 1.03, 1.02, 1.04, None, None, None] and tu.veri[("tarih", a)][:5] == [g1, g1, g2, g2, None]
        and all(tu.veri[k] == v for k, v in eski_tu.items()), tu.veri[(1, a)])
p, _, _ = al(tu, "tu", TU[:1], "YB")
kontrol("TÜ: aynı dosya ikinci kez yazılmıyor", not p.tamam.isEnabled() and tu.veri[(1, a)][4] is None)
# "pp" yazılmış adlar, yanlış gün no'su, anlaşılamayan ad
PP = [csv("BakirXTU2_7_14_2026_1_31_28_PM.csv", [("X_TU1 0.3pp 1", "1", "0.318"), ("X_TU1 1pp 1", "1", "1.027"), ("X_TU1 2.5pp 1", "1", "2.451")]),
      csv("BakirXTU5_7_17_2026_1_33_30_PM.csv", [("XTU5 0.3 pp 1", "1", "0.314"), ("XTU5 0.3 pp 2", "1", "0.323"), ("XTU5 1 pp 1", "1", "0.995"), ("XTU5 1 pp 2", "1", "0.964"),
                                                ("XTU5 2.5 pp 1", "1", "2.302"), ("XTU5 1", "1", "2.353")])]
kontrol("pp de ppm sayılıyor, ppb sayılmıyor", [cihaz.derisim(x) for x in ("X 0.3pp 1", "X 2.5 PPM 1", "X 1 mg/L 2", "X 300 ppb 1", "X 1")] == [.3, 2.5, 1, None, None])
p = cp.TuPenceresi(tu, [cihaz.oku(y) for y in PP]); p.kisi.setCurrentIndex(p.kisi.findData("DK")); p.hazirla(); p.show(); bekle(3)
kontrol("anlaşılamayan okuma atlanmıyor, soruluyor", len(p.eslesmeyen) == 1 and not p.tamam.isEnabled()); p.grab().save(os.path.join(G, "p_pp.png"))
p._derisim_secildi(p.eslesmeyen[0], 2.5)
kontrol("üç satırın hepsi dolu", p.tamam.isEnabled() and [x for _t, x in p.satirlar] == [[.318, 1.027, 2.451], [.314, .995, 2.302], [.323, .964, 2.353]], p.satirlar); p.close()
tu._analist_ekle("DK"); b = tu.analistler.index("DK")          # eski sürümde yarım alınmış satır: yeniden alınca tamamlanır, çoğalmaz
tu.veri[("tarih", b)] = [g2] + [None] * 6; tu.veri[(1, b)] = [1.027] + [None] * 6
p = cp.TuPenceresi(tu, [cihaz.oku(PP[0])]); p.kisi.setCurrentIndex(p.kisi.findData("DK")); p.hazirla()
kontrol("yarım satır tamamlanıyor", p.tamam.isEnabled() and p.satirlar == [(g2, [.318, 1.027, 2.451])], p.satirlar)
tu._kisi_cikar(b)
TU3 = [csv("BakirXTU%d_7_%d_2026_1_32_31_PM.csv" % (g, 12 + g), [("X_TÜ%d %sppm %d" % (g, d, i + 1), "1", "%.3f" % (float(d) * (1 + g * .01 + i * .002))) for d in ("0.3", "1 ", "2.5") for i in range(2)]) for g in (3, 4)]
s._goster(tu); p = cp.TuPenceresi(tu, [cihaz.oku(y) for y in TU3]); p.kisi.setCurrentIndex(p.kisi.findData("YB")); p.hazirla(); p.show(); bekle(3)
kontrol("TÜ: sığmayınca soruyor", not p.tamam.isEnabled() and p.sigma.isVisible())
p.sigma.setCurrentIndex(p.sigma.findData("ilk")); p.hazirla(); kontrol("TÜ: ilk 7 seçilebiliyor", len(p.satirlar) == 7 and p.tamam.isEnabled())
p.sigma.setCurrentIndex(p.sigma.findData("artir")); p.hazirla(); bekle(2); p.grab().save(os.path.join(G, "p_tu8.png")); p.close(); p.yerlestir(); bekle()
kontrol("TÜ: 8 satıra çıktı, 8 okumanın hepsi var", tu.tekrar == 8 and None not in tu.veri[(2, a)] and tu.veri[(0, 0)] == eski_tu[(0, 0)] + [None])
s._goster(tu); bekle(3); s.grab().save(os.path.join(G, "tu.png"))

# ---- LOQ kişileri: çıkar, geri ekle ----
hepsi = lambda: sorted((k["x"], str(k["tarih"]), k["kisa"]) for k in loq.olcum_kayitlari() + loq.yedek if k["x"] is not None)
h0 = hepsi(); kontrol("hiçbir ölçüm kaybolmadı", len(h0) == 15, len(h0))


def kisiler(isaretler, resim=None):
    s._goster(loq); p = cp.LoqPenceresi(loq)
    ilk = p.tamam.isEnabled()
    for k, v in isaretler.items():
        p.kutular[k][0].setChecked(v)
    p.show(); bekle(3)
    if resim:
        p.grab().save(os.path.join(G, resim))
    ok = p.tamam.isEnabled(); p.close()
    if ok:
        p.yerlestir(); bekle()
    return p, ilk, ok


cikan = [k for k in dict.fromkeys(x["kisa"] for x in eski)]
p, ilk, ok = kisiler({"YB": False}, "p_kisi.png")
kontrol("kişi çıkarıldı, yerine eldekiler geldi", not ilk and ok and "YB" not in {k["kisa"] for k in loq.olcum_kayitlari()} and hepsi() == h0
        and len(loq.secilenler) == 5 and all(k["x"] is not None for k in loq.olcum_kayitlari()))
p, _, ok = kisiler({cikan[0]: False}, "p_kisi2.png")
son = loq.olcum_kayitlari()
kontrol("dört ölçümlü kişi de çıkıyor, boş satırlar sonda", ok and cikan[0] not in {k["kisa"] for k in son} and [k["x"] is not None for k in son] == [True] * 6 + [False] * 4
        and hepsi() == h0, [k["kisa"] for k in son])
s.grab().save(os.path.join(G, "loq2.png"))
s.kaydet(); bekle(); h = Hesaplayici(XlsxPaket(s.belgeler["mv"].calisma_dosyasi_yolu()).zip_bytes())
bosluk = [r for r, k in enumerate(son) if k["x"] is None and ("LOQ", "F%d" % (5 + r)) not in f0]
kontrol("boş satırda kişi ve tarih kalmıyor, ortalama doğru", all(h.deger("LOQ", c + str(5 + r)) is None for r in bosluk for c in "DFG")
        and abs(h.deger("LOQ", "D16") - sum(k["x"] for k in son if k["x"] is not None) / 6) < 1e-9)
s.geri_al(); bekle(); E = {x.tanim["id"]: x for x in s.veri_ekranlari}; loq, ta, tu = E["loq"], E["ta1"], E["tu"]
kontrol("kaydedip açınca çıkarılanlar duruyor", hepsi() == h0 and len(loq.yedek) == 9, len(loq.yedek))
kisiler({cikan[0]: True, "YB": True})
kontrol("çıkarılan kişiler geri geldi", {k["kisa"] for k in loq.olcum_kayitlari()} == {"YB", *cikan} and hepsi() == h0)
s.kaydet(); bekle()
h = Hesaplayici(XlsxPaket(s.belgeler["mv"].calisma_dosyasi_yolu()).zip_bytes())
BAGLI = {"F6", "F7", "F8", "F23", "F24", "F25", "G25"}
fark = {k[1] for k in f0 if k[0] == "LOQ" and h.formuller.get(k) != f0[k]}
sirali = [k["tarih"] for k in loq.olcum_kayitlari()]
kontrol("LOQ tarihe göre sıralı", sirali == sorted(sirali), sirali)
kontrol("Excel'e yazıldı, sadece tarih / kişi bağları çözülmüş olabilir", fark <= BAGLI and h.deger("TA1", "F6") == .3
        and all(h.deger("LOQ", "D%d" % (5 + r)) == k["x"] and h.deger("LOQ", "G%d" % (5 + r)) == k["kisa"] and h.deger("LOQ", "F%d" % (5 + r)) == (k["tarih"] - dt.date(1899, 12, 30)).days for r, k in enumerate(loq.olcum_kayitlari())))
kontrol("GK: Excel'e yazıldı, formüller duruyor", [h.deger("GERİ KAZANIM", c + "25") for c in "DEF"] == [1, .007, .99] and h.deger("GERİ KAZANIM", "B25") == "YB\n26/HS-001"
        and abs(h.deger("GERİ KAZANIM", "G25") - .983) < 1e-9 and h.formuller[("GERİ KAZANIM", "G25")].replace("$", "") == "=(F25-E25)/D25" and h.deger("GERİ KAZANIM", "G34") == 28, h.deger("GERİ KAZANIM", "G34"))
kontrol("teyit satırları ölçümlerle aynı", all(h.deger("LOQ", "%s%d" % (c, 23 + i)) == h.deger("LOQ", "%s%d" % (c, 5 + k)) for i, k in enumerate(loq.secilenler) for c in "DFG"))

# ---- bağlı tarihler elle değişiyor ----
m2 = M.metot_olustur("Tarih", None, "Su"); m2.sablon_yukle("mv", os.environ["MV_BAKIR"]); s3 = ms.MetotSayfasi(m2, ay); s3.resize(1366, 940); s3.show(); bekle(); l3 = s3.veri_ekranlari[0]
tc = l3._tarih_sutunu(); hucre = lambda r: l3.tablo.cellWidget(r, tc)
QD = lambda *a: QDate(*a)
kontrol("bütün tarihler açık", all(hucre(r).isEnabled() for r in range(10)) and not l3.bag_notu.isVisibleTo(l3))
hucre(0).setDate(QD(2024, 6, 12)); bekle(5)
kontrol("ilk satır değişince bağlı üç satır da değişti", [hucre(r).date() for r in range(4)] == [QD(2024, 6, 12)] * 4 and not l3.bag_notu.isVisibleTo(l3))
s3.kaydet(); bekle(); y3 = s3.belgeler["mv"].calisma_dosyasi_yolu(); h = Hesaplayici(XlsxPaket(y3).zip_bytes())
kontrol("bağa uyan tarihte formüller duruyor", h.formuller == f0)
hucre(2).setDate(QD(2024, 1, 5)); bekle(5)
kontrol("tek satır değişti, ötekiler kaldı, not görünüyor", [hucre(r).date() for r in (1, 2, 3)] == [QD(2024, 6, 12), QD(2024, 1, 5), QD(2024, 6, 12)] and l3.bag_notu.isVisibleTo(l3), l3.bag_notu.text())
s3._goster(l3); bekle(3); s3.grab().save(os.path.join(G, "loq_bag.png"))
from cekirdek.rapor import excel_hali
w = Hesaplayici(excel_hali(s3.belgeler["mv"], l3.girisler())); gun = lambda *a: (dt.date(*a) - dt.date(1899, 12, 30)).days
kontrol("Word için hazırlanan Excel'de de aynı", w.deger("LOQ", "F7") == gun(2024, 1, 5))
s3.kaydet(); bekle(); pk = XlsxPaket(y3); h = Hesaplayici(pk.zip_bytes())
kontrol("sadece o hücreler düz tarih oldu, başka formül değişmedi", {k for k in f0 if h.formuller.get(k) != f0[k]} == {("LOQ", "F7"), ("LOQ", "F8"), ("LOQ", "F24")} and h.deger("LOQ", "F24") == gun(2024, 1, 5) and set(h.formuller) <= set(f0)
        and [h.deger("LOQ", "F%d" % r) for r in (5, 6, 7, 8)] == [gun(2024, 6, 12), gun(2024, 6, 12), gun(2024, 1, 5), gun(2024, 6, 12)] and "xl/calcChain.xml" not in pk.parcalar,
        {k for k in f0 if h.formuller.get(k) != f0[k]})
hucre(2).setDate(QD(2024, 6, 12)); bekle(5); s3.kaydet(); bekle(); kontrol("sonradan geri değiştirilen tarih de yazılıyor", Hesaplayici(XlsxPaket(y3).zip_bytes()).deger("LOQ", "F7") == gun(2024, 6, 12))
hucre(8).setDate(QD(2023, 5, 1)); bekle(5); ilk = l3.olcum_kayitlari()[8]; l3.tarihe_gore_sirala(); bekle(5); k3 = l3.olcum_kayitlari()
kontrol("Tarihe göre sırala: ölçüm, tarih, kişi birlikte taşındı", k3[0] == ilk and [k["tarih"] for k in k3] == sorted(k["tarih"] for k in k3) and len(set(l3.secilenler)) == 5)
s3.kaydet(); bekle(); h = Hesaplayici(XlsxPaket(y3).zip_bytes())
kontrol("sıralanan kaydedildi, teyit doğru", all(h.deger("LOQ", "F%d" % (5 + r)) == gun(*k["tarih"].timetuple()[:3]) and h.deger("LOQ", "G%d" % (5 + r)) == k["kisa"] for r, k in enumerate(k3))
        and all(h.deger("LOQ", "%s%d" % (c, 23 + i)) == h.deger("LOQ", "%s%d" % (c, 5 + k)) for i, k in enumerate(l3.secilenler) for c in "DFG"))
s3._goster(l3); bekle(3); s3.grab().save(os.path.join(G, "loq_sirali.png"))
b = M.metot_olustur("Boş", None, "Su"); b.sablon_yukle("mv", os.environ["MV_BAKIR"]); b.olcumleri_bosalt()
s2 = ms.MetotSayfasi(b, ay); s2.show(); bekle(); lb = s2.veri_ekranlari[0]; s = s2
al(lb, "loq", [LOQ], "DK")
kontrol("boş LOQ: 5 ölçüm ilk satırlara", [k["x"] is not None for k in lb.olcum_kayitlari()] == [True] * 5 + [False] * 5 and lb.durum()[0] == "eksik", lb.durum())
kontrol("beklenmeyen hata yok", not hatalar)
print("\nSONUÇ:", "hepsi tamam" if all(sonuc) else "%d HATA" % sonuc.count(False)); print("ekranlar:", G)
