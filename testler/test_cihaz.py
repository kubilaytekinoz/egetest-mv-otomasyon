# -*- coding: utf-8 -*-
# Cihaz dosyalarından alma (LOQ, TA1, TÜ).  MV_BAKIR=<Excel> python testler/test_cihaz.py     Cihaz dosyaları burada üretilir.
import datetime as dt, os, random, sys, tempfile, time
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
G = tempfile.mkdtemp()
os.environ["EGETEST_MV_VERI"] = os.path.join(G, "veri")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from PySide6.QtWidgets import QApplication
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
havuz = [{"x": i, "kisa": k, "tarih": t(g)} for i, (k, g) in enumerate([("A", 1)] * 4 + [("B", 2)] * 3 + [("C", 3)] * 3 + [("D", 4)] * 5)]
ok = True
for s in range(40):
    x = cihaz.loq_dagit(havuz, 10, [[0, 1, 2, 3], [5, 6]], random.Random(s))
    say = {k: sum(q["kisa"] == k for q in x) for k in "ABCD"}
    ok &= min(say.values()) >= 1 and sum(say.values()) == 10 and len({q["x"] for q in x}) == 10 and len({q["tarih"] for q in x[:4]}) == 1 and x[5]["tarih"] == x[6]["tarih"] and max(say.values()) == 4
kontrol("LOQ dağıtımı: herkesten en az 1, bağlı satırlar aynı gün", ok, say)

ay = Ayarlar(); ay["kayit_klasoru"] = os.path.join(G, "kayit")
for ad, k in (("Yeni Biri", "YB"), ("Diğer Kişi", "DK")):
    personel_ekle(ay, ad, k)
m = M.metot_olustur("Bakır", None, "Su"); m.sablon_yukle("mv", os.environ["MV_BAKIR"])
s = ms.MetotSayfasi(m, ay); s.resize(1366, 860); s.show(); bekle()
E = {x.tanim["id"]: x for x in s.veri_ekranlari}
loq, ta, tu = E["loq"], E["ta1"], E["tu"]
f0 = dict(s.belgeler["mv"].hesap.formuller)


def al(ekran, tur, yollar, kisi, hangi=None, resim=None):
    s._goster(ekran); bekle(2)
    ds = [cihaz.oku(y) for y in yollar]
    ds.sort(key=lambda d: (d["gun"] or 0, d["tarih"]))
    p = {"loq": cp.LoqPenceresi, "ta": cp.TaPenceresi, "tu": cp.TuPenceresi}[tur](ekran, ds)
    ilk = p.tamam.isEnabled()
    p.kisi.setCurrentIndex(p.kisi.findData(kisi)); p.hazirla()
    ara = p.tamam.isEnabled()
    if hangi is not None:
        p.hangi.setCurrentIndex(p.hangi.findData(hangi)); p.hazirla()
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
kontrol("Excel'deki bağlı satırlar bulundu", loq.bagli_satirlar() == [[0, 1, 2, 3], [5, 6]], loq.bagli_satirlar())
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
p, _, ara = al(tu, "tu", TU, "YB", 0, resim="p_tu.png")
kontrol("TÜ: okuma seçilmeden yerleştirilmiyor", not ara)
a = tu.analistler.index("YB")
kontrol("TÜ: günler sırasında, 1. okuma", tu.veri[(1, a)][:3] == [1.01, 1.02, None] and tu.veri[("tarih", a)][:3] == [dt.date(2026, 7, 13), dt.date(2026, 7, 14), None], tu.veri[(1, a)])
al(tu, "tu", TU[1:], "YB", "ort")
kontrol("TÜ: ortalama, sadece o gün değişti", tu.veri[(1, a)][:2] == [1.02, 1.02] and tu.veri[(2, a)][1] == 2.55 and m.veri["cihaz_okuma"] == "ort", tu.veri[(1, a)][:2])
s.kaydet(); bekle()
h = Hesaplayici(XlsxPaket(s.belgeler["mv"].calisma_dosyasi_yolu()).zip_bytes())
kontrol("Excel'e yazıldı, LOQ formülleri aynı", {k: v for k, v in h.formuller.items() if k[0] == "LOQ"} == {k: v for k, v in f0.items() if k[0] == "LOQ"} and h.deger("TA1", "F6") == .3
        and all(h.deger("LOQ", "D%d" % (5 + r)) == k["x"] and h.deger("LOQ", "G%d" % (5 + r)) == k["kisa"] and h.deger("LOQ", "F%d" % (5 + r)) == (k["tarih"] - dt.date(1899, 12, 30)).days for r, k in enumerate(loq.olcum_kayitlari())))
kontrol("teyit satırları ölçümlerle aynı", all(h.deger("LOQ", "%s%d" % (c, 23 + i)) == h.deger("LOQ", "%s%d" % (c, 5 + k)) for i, k in enumerate(loq.secilenler) for c in "DFG"))
b = M.metot_olustur("Boş", None, "Su"); b.sablon_yukle("mv", os.environ["MV_BAKIR"]); b.olcumleri_bosalt()
s2 = ms.MetotSayfasi(b, ay); s2.show(); bekle(); lb = s2.veri_ekranlari[0]; s = s2
al(lb, "loq", [LOQ], "DK")
kontrol("boş LOQ: 5 ölçüm ilk satırlara", [k["x"] is not None for k in lb.olcum_kayitlari()] == [True] * 5 + [False] * 5 and lb.durum()[0] == "eksik", lb.durum())
kontrol("beklenmeyen hata yok", not hatalar)
print("\nSONUÇ:", "hepsi tamam" if all(sonuc) else "%d HATA" % sonuc.count(False)); print("ekranlar:", G)
