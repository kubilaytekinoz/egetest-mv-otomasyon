# -*- coding: utf-8 -*-
# Havuz suyu bakır düzeni (MVÖ39-01): kalite kontrol kartı.  MV_BAKIR=<Excel> MV_BAKIR_KK=<kart> [MV_BAKIR_KK_SIFRE] python testler/test_bakir_kart.py
import os, re, shutil, sys, tempfile, time
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
G = tempfile.mkdtemp()
os.environ["EGETEST_MV_VERI"] = os.path.join(G, "veri")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from PySide6.QtWidgets import QApplication, QDialog
from arayuz import metot_sayfasi as ms, matris_ekrani as me, geri_kazanim_ekrani as gkm, ara_kesinlik_ekrani as akm
from arayuz.stil import QSS
from cekirdek import metotlar as M, duzen
from cekirdek.ayarlar import Ayarlar
from cekirdek.personel import personel_ekle
from motor.xlsx_paket import XlsxPaket
from motor.excel_hesap import Hesaplayici

BAKIR = os.environ["MV_BAKIR"]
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


KART, SIFRE = os.environ["MV_BAKIR_KK"], os.environ.get("MV_BAKIR_KK_SIFRE")
import datetime as dt, statistics as st
from motor import yapi
ay = Ayarlar()
ay["kayit_klasoru"] = os.path.join(G, "kayit")
from arayuz import kk_ekrani as kke
kke.sor = me.sor = gkm.sor = akm.sor = ms.sor = lambda *a, **k: True
kkp = lambda y: XlsxPaket(y, [SIFRE] if SIFRE else None)
ork = Hesaplayici(kkp(KART).zip_bytes())
ham = open(KART, "rb").read()


def ac(ad, bosalt=False):
    m = M.metot_olustur(ad, None, "Su")
    m.sablon_yukle("mv", BAKIR); m.sablon_yukle("kk", KART, SIFRE)
    if bosalt:
        m.olcumleri_bosalt()
    s = ms.MetotSayfasi(m, ay)
    s.resize(1366, 860); s.show(); bekle()
    e = {x.tanim["id"]: x for x in s.veri_ekranlari}
    return s, e["tu"], e["kk"]


def birlesik(y):
    return yapi.dikey_birlesimler(kkp(y), "veriler", 12, 9, 99)


s, tu, kk = ac("Bakır")
s._goster(kk); bekle(); kk._ref_ac_kapa(); bekle(); s.grab().save(os.path.join(G, "kk.png"))
kontrol("kart okundu, TÜ ile aynı", len(kk.referans) == 21 and kk.fark is None and kk.durum()[0] == "uygun" and not s.degisiklik_var, kk.durum())
kontrol("limitler Excel ile aynı", all(abs(kk.limitler()[a] - ork.deger("veriler", c + "9")) < 1e-12 for a, c in (("Xort", "D"), ("AUL", "F"), ("ÜUL", "G"), ("AKL", "H"), ("ÜKL", "I"))), kk.limitler())
kk.satir_ekle(2); kk.sonraki[0].update(x=.98, kisa="K1", tarih=dt.date(2026, 2, 1), aciklama="ara kontrol"); kk.sonraki[1].update(x=1.2, kisa="K1", tarih=dt.date(2026, 3, 1))
kk._tablolari_kur(); kk._degisti(); bekle(); s.kaydet(); bekle()
yol = s.belgeler["kk"].calisma_dosyasi_yolu(); h = Hesaplayici(kkp(yol).zip_bytes()); v = lambda c: h.deger("veriler", c)
kontrol("gözlem eklendi, formüller ve ilk değerler aynı", h.formuller == ork.formuller and v("B30") == .98 and v("L30") == "K1" and v("L31") == "K1" and v("D9") == ork.deger("veriler", "D9"))
kontrol("ilk personel hücreleri birleşik kaldı", birlesik(yol) == [(9, 15), (16, 22), (23, 29)] and v("L9") == ork.deger("veriler", "L9") and v("L10") is None)
kontrol("limit dışı yakalandı", kk.durum()[0] == "degil", kk.durum())
# TÜ 4 kişi 5 gün: 20 değer, sonraki gözlemler yukarı kayar
tu.gun.setValue(5); bekle(); tu._kisi_ekle("K4")
for sv in range(3):
    tu.veri[(sv, 3)] = [(.3, 1, 2.5)[sv] * (1 + .01 * i) for i in range(5)]
tu.veri[("tarih", 3)] = [dt.date(2026, 1, 5 + i) for i in range(5)]
tu._yeniden_diz(); tu._degisti(); bekle(); kk._tu_al(); bekle(); s.kaydet(); bekle()
h = Hesaplayici(kkp(yol).zip_bytes()); x = [q for a in range(4) for q in tu._liste(1, a)]
kontrol("TÜ değişince kart: birleşikler, aralık, limitler", birlesik(yol) == [(9, 13), (14, 18), (19, 23), (24, 28)] and h.formuller[("veriler", "D9")].endswith("B9:B28)")
        and abs(v("D9") - st.mean(x)) < 1e-12 and abs(v("I9") - st.mean(x) - 3 * st.stdev(x)) < 1e-12 and v("L24") == "K4" and v("B29") == .98 and v("L29") == "K1" and v("B31") is None, birlesik(yol))
s2 = ms.MetotSayfasi(s.metot, ay); k2 = next(e for e in s2.veri_ekranlari if e.tanim["id"] == "kk")
kontrol("yeniden açılınca aynı", k2.referans == kk.referans and [q["x"] for q in k2.sonraki] == [.98, 1.2] and not s2.degisiklik_var)
shutil.copy(yol, os.path.join(G, "kart.xlsx"))
# boş metot
b, tb, kb = ac("Boş", True)
h = Hesaplayici(kkp(b.metot.sablon_yolu("kk")).zip_bytes())
kontrol("boş kart: veri yok, formüller aynı", h.formuller == ork.formuller and all(h.sabitler.get(("veriler", "%s%d" % (c, r))) is None for c in "BLM" for r in range(9, 100)) and kb.durum()[0] == "bos", kb.durum())
for k in ("K1", "K2"):
    tb._kisi_ekle(k)
for a in range(2):
    for sv in range(3):
        tb.veri[(sv, a)] = [round((.3, 1, 2.5)[sv] * (1 + .01 * ((i * 3 + a) % 5 - 2)), 4) for i in range(7)]
    tb.veri[("tarih", a)] = [dt.date(2026, 1 + a, 5 + i) for i in range(7)]
tb._yeniden_diz(); tb._degisti(); bekle(); b.kaydet(); bekle(); b._goster(kb); bekle(); b.grab().save(os.path.join(G, "kkbos.png"))
y = b.belgeler["kk"].calisma_dosyasi_yolu(); h = Hesaplayici(kkp(y).zip_bytes())
kontrol("boş karttan başlayınca doldu", v("B9") == tb.veri[(1, 0)][0] and v("C9") == 1 and birlesik(y) == [(9, 15), (16, 22)] and v("L16") == "K2" and kb.durum()[0] == "uygun", (kb.durum(), birlesik(y)))
kontrol("asıl kart değişmedi", open(KART, "rb").read() == ham)
kontrol("beklenmeyen hata yok", not hatalar)
print("\nSONUÇ:", "hepsi tamam" if all(sonuc) else "%d HATA" % sonuc.count(False))
print("ekranlar:", G)
