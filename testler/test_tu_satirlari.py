# TÜ sayfasında analist x gün kadar satır açma/silmeyi doğrular.
# Kullanım:  set MV_SABLON=C:\...\_M.V.EXCEL_2.xlsx  sonra  python testler\test_tu_satirlari.py
import os, sys, math, random
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
from motor.xlsx_paket import XlsxPaket
from motor.excel_hesap import Hesaplayici
from motor import yapi
from motor.anova import grubbs_siniri
KAYNAK = os.environ.get("MV_SABLON", "_M.V.EXCEL_2.xlsx")
CIKTI = os.environ.get("MV_CIKTI")
o = Hesaplayici(XlsxPaket(KAYNAK).zip_bytes())
hata = 0
f = [n for n in range(3, 30) for r in range(4, 37) if o.deger("TÜ", "K%d" % r) == n
     and abs(grubbs_siniri(n) - o.deger("TÜ", "L%d" % r) / 1000) > 0.0011]
print("Grubbs hesabı tabloyla", "aynı" if not f else "FARKLI %s" % f); hata += bool(f)
random.seed(2)
for M in (2, 7, 14, 20, 21, 28, 35, 40):
    p = XlsxPaket(KAYNAK)
    yapi.satirlari_ayarla(p, "TÜ", 4, 24, M, bant=(1, 5))
    son = 3 + M
    ort = yapi.metin_satiri(p, "TÜ", "B", "ORT", 4)
    v = {c: [round(m * (1 + random.gauss(0, .02)), 3) for _ in range(M)] for c, m in (("C", 10), ("D", 50), ("E", 100))}
    for c in v:
        for i, x in enumerate(v[c]):
            p.yaz("TÜ", "%s%d" % (c, 4 + i), x)
    h = Hesaplayici(p.zip_bytes())
    ok = ort == son + 1
    rsd = {}
    for c, x in v.items():
        m = sum(x) / M; sd = math.sqrt(sum((a - m) ** 2 for a in x) / (M - 1)); rsd[c] = sd / m
        for of, b in ((0, m), (1, sd), (2, min(x)), (3, max(x)), (4, (m - min(x)) / sd), (7, (max(x) - m) / sd), (20, M), (14, m / 10000)):
            ok &= abs(h.deger("TÜ", "%s%d" % (c, ort + of)) - b) < 1e-9
    tu = math.sqrt((rsd["C"] ** 2 + rsd["D"] ** 2) / 2)
    ok &= abs(h.deger("TÜ", "C%d" % (ort + 28)) - tu) < 1e-12 and abs(h.deger("BELİRSİZLİK", "D6") - tu) < 1e-12
    ok &= abs(h.deger("ÖRN.BELİRSİZLİK", "D6") - tu) < 1e-12
    # yan tablolar (G:T) yerinde ve aynı; yeni #REF yok; diğer sayfalar aynı
    ok &= all(h.sabitler.get(k) == w for k, w in o.sabitler.items() if k[0] == "TÜ" and k[1].rstrip("0123456789") > "F" and len(k[1].rstrip("0123456789")) == 1)
    ok &= all(h.formuller.get(k) == w for k, w in o.formuller.items() if k[0] == "TÜ" and k[1][0] == "T")
    ok &= not [k for k, w in h.formuller.items() if "#REF" in w and "#REF" not in o.formuller.get(k, "")]
    ok &= all(h.formuller.get(k) == w for k, w in o.formuller.items() if k[0] not in ("TÜ", "BELİRSİZLİK", "ÖRN.BELİRSİZLİK"))
    print("%2d satır: %s  %s  %s" % (M, h.formuller[("TÜ", "C%d" % ort)], h.formuller[("BELİRSİZLİK", "D6")], "TAMAM" if ok else "HATA")); hata += not ok
    if CIKTI:
        p.kaydet(os.path.join(CIKTI, "tu_%d.xlsx" % M))
p = XlsxPaket(KAYNAK)
n = 21
for M in (28, 7, 35, 14, 21):
    yapi.satirlari_ayarla(p, "TÜ", 4, 3 + n, M, bant=(1, 5)); n = M
ok = Hesaplayici(p.zip_bytes()).formuller == o.formuller
print("28 → 7 → 35 → 14 → 21 sonrası formüller şablonla aynı:", ok); hata += not ok
print("SONUÇ:", "hepsi tamam" if not hata else "%d hata" % hata)
sys.exit(bool(hata))
