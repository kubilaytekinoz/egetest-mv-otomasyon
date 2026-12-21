# Analist sayısı 1-5 için TA1 sütun ekleme/çıkarmayı doğrular.
# Kullanım:  set MV_SABLON=C:\...\_M.V.EXCEL_2.xlsx  sonra  python testler\test_analist_sutunlari.py
import os, sys, math, random, io
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
from motor.xlsx_paket import XlsxPaket
from motor.excel_hesap import Hesaplayici
from motor import yapi
from openpyxl.utils import get_column_letter as L
KAYNAK = os.environ.get("MV_SABLON", "_M.V.EXCEL_2.xlsx")
o = Hesaplayici(XlsxPaket(KAYNAK).zip_bytes())
random.seed(1)
for N in [1, 2, 3, 4, 5]:
    p = XlsxPaket(KAYNAK)
    yapi.gruplari_ayarla(p, "TA1", 3, 2, 3, N, bant=(3, 10000), kopya_bandi=(3, 36))
    yapi.gruplari_ayarla(p, "TA-ANOVA", 2, 3, 3, N, bant=(2, 12), kopya_bandi=(2, 12))
    g = yapi.gruplar(p, "TA1", 3, 2, 3)
    veri = {}
    for si, cols in enumerate(g):
        for a, c in enumerate(cols):
            vals = [round(10 ** (si + 1) * (1 + random.gauss(0, 0.02)), 3) for _ in range(7)]
            veri[(si, a)] = vals
            p.yaz("TA1", "%s5" % L(c), "X%d" % a)
            for r, v in enumerate(vals):
                p.yaz("TA1", "%s%d" % (L(c), 6 + r), v)
    h = Hesaplayici(p.zip_bytes())
    hatalar = [k for k, f in h.formuller.items() if "#REF" in f and "#REF" not in o.formuller.get(k, "")]   # sadece yeni oluşanlar
    # beklenen
    rsd = {}
    ok = True
    for (si, a), vals in veri.items():
        c = L(g[si][a]); n = 7; m = sum(vals) / n; sd = math.sqrt(sum((x - m) ** 2 for x in vals) / (n - 1))
        rsd[(si, a)] = sd / m
        for satir, bek in ((13, m), (14, sd), (24, sd / m), (25, sd / m * 100), (33, 7), (34, 6)):
            v = h.deger("TA1", "%s%d" % (c, satir))
            if not isinstance(v, (int, float)) or abs(v - bek) > 1e-9 * max(1, abs(bek)):
                ok = False; print("  HATA", N, c, satir, v, bek)
        for satir in (18, 21, 23, 31):   # kopyalanan sabitler
            if h.deger("TA1", "%s%d" % (c, satir)) not in (2.02, 2.8):
                ok = False; print("  sabit yok", c, satir, h.deger("TA1", "%s%d" % (c, satir)))
        if h.deger("TA1", "%s27" % c) is None or abs(h.deger("TA1", "%s27" % c) - m / 10000) > 1e-12:
            ok = False; print("  D1 başvurusu bozuk", c, h.formuller.get(("TA1", "%s27" % c)))
    pooled = math.sqrt(sum(r ** 2 * 6 for r in rsd.values()) / (6 * len(rsd)))
    worst = max(rsd[k] for k in rsd if k[0] in (0, 1))
    b37, b40, b41 = h.deger("TA1", "B37"), h.deger("TA1", "B40"), h.deger("TA1", "B41")
    bel = h.deger("BELİRSİZLİK", "D5")
    print("N=%d gruplar=%s | B37=%s (bek %d) B40=%.6f (bek %.6f) B41=%.6f (bek %.6f) BELİRSİZLİK.D5=%.6f | #REF=%d | birim D1=%s | %s"
          % (N, [[L(c) for c in x] for x in g], b37, 6 * 3 * N, b40, pooled, b41, worst, bel, len(hatalar),
             h.deger("TA1", "D1"), "TAMAM" if ok and abs(b40 - pooled) < 1e-12 and abs(b41 - worst) < 1e-12 and b37 == 18 * N and abs(bel - b40) < 1e-15 and not hatalar else "SORUN"))
    print("   B37/B41 formül:", h.formuller[("TA1", "B37")], h.formuller[("TA1", "B41")], "| birleşik:", [x for x in yapi.birlesik_alanlar(p, "TA1") if x[1] == 3])
    print("   ANOVA sayfa grupları:", [[L(c) for c in x] for x in yapi.gruplar(p, "TA-ANOVA", 2, 3, 3)])
    # diğer sayfaların değerleri değişmemeli (TA1'e bağlı olmayanlar)
    fark = [k for k in o.formuller if k[0] not in ("TA1", "BELİRSİZLİK", "ÖRN.BELİRSİZLİK") and isinstance(o.deger(*k), float)
            and abs((h.deger(*k) or 0) - o.deger(*k)) > 1e-9]
    print("   diğer sayfalarda değişen:", fark[:5])
