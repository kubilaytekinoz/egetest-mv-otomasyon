# -*- coding: utf-8 -*-
# Hızlı okuyucu openpyxl ile aynı şeyi okuyor mu:  python testler/test_hizli_okuma.py dosya1.xlsx dosya2.xlsx ...   (şifreler MV_KK_SIFRE, MV_SIFRE)
import os, sys, time
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from motor.excel_hesap import Hesaplayici, HataDeger
from motor.xlsx_paket import XlsxPaket
hata = 0
for yol in sys.argv[1:]:
    p = XlsxPaket(yol, [x for x in (os.environ.get("MV_KK_SIFRE"), os.environ.get("MV_SIFRE")) if x])
    t0 = time.time(); a = Hesaplayici(p.zip_bytes()); t1 = time.time(); b = Hesaplayici(p); t2 = time.time()
    f = {k for k in a.formuller.keys() | b.formuller.keys() if a.formuller.get(k) != b.formuller.get(k)}
    def ayni(x, y):
        s = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)
        return abs(x - y) < 1e-6 * max(1, abs(x)) if s(x) and s(y) else type(x) is type(y) and x == y
    v = {k for k in a.sabitler.keys() | b.sabitler.keys() if not ayni(a.sabitler.get(k), b.sabitler.get(k))}
    ra, rb = a.hepsini_hesapla(), b.hepsini_hesapla()
    r = {k for k in ra.keys() | rb.keys() if not ayni(ra.get(k), rb.get(k))}
    hata += bool(f or v or r)
    print("%s formül %d, sabit %d, farklı: %d / %d / sonuç %d   eski %.0f ms, yeni %.0f ms" % ("TAMAM" if not (f or v or r) else "HATA ", len(b.formuller), len(b.sabitler), len(f), len(v), len(r), (t1 - t0) * 1e3, (t2 - t1) * 1e3))
    for k in list(f)[:5]: print("   ", k, a.formuller.get(k), b.formuller.get(k))
    for k in list(v)[:8]: print("   ", k, repr(a.sabitler.get(k)), repr(b.sabitler.get(k)))
    for k in list(r)[:5]: print("   ", k, ra.get(k), rb.get(k))
print("\nSONUÇ:", "hepsi tamam" if not hata else "%d HATA" % hata)
