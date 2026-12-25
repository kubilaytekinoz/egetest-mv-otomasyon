# -*- coding: utf-8 -*-
# Yeni metot analistsiz açılır; sadece eklenen kişiler gelir.  MV_SABLON, MV_KK, MV_KK_SIFRE ile  python testler/test_analist.py
import json, os, sys, tempfile, time
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
G = os.environ.get("MV_CIKTI") or tempfile.mkdtemp()
os.environ["EGETEST_MV_VERI"] = os.path.join(tempfile.mkdtemp(), "veri")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from PySide6.QtWidgets import QApplication
from arayuz import ana_pencere as ap, matris_ekrani as me, metot_sayfasi as ms
from arayuz.parcalar import fontlari_yukle
from arayuz.stil import QSS
from cekirdek import metotlar as M, ortak
from cekirdek.ayarlar import Ayarlar
from cekirdek.personel import personel_ekle
from motor.excel_hesap import Hesaplayici
from motor.word_tablo import ExcelGorunum
from motor.xlsx_paket import XlsxPaket

app = QApplication([]); app.setStyle("Fusion"); fontlari_yukle(); app.setStyleSheet(QSS)
sonuc, hatalar, uyari = [], [], []
sys.excepthook = lambda *a: (hatalar.append(a), sys.__excepthook__(*a))
me.uyar = lambda _u, b, m: uyari.append(b)
me.sor = lambda *a, **k: True


def kontrol(ad, ok, ek=""):
    sonuc.append(bool(ok)); print("TAMAM" if ok else "HATA ", ad, ek)


def bekle(n=12):
    for _ in range(n):
        app.processEvents(); time.sleep(.03)


def adim(s, k): return next(e for e in s.veri_ekranlari if e.tanim["id"] == k)
def uclu(s): return [adim(s, k) for k in ("ta1", "tu", "geri_kazanim")]
def bytes_(b): return XlsxPaket(b.calisma_dosyasi_yolu(), [b.metot.sifre(b.rol)] if b.metot.sifre(b.rol) else None).zip_bytes()


ESKI = {"ST", "MA", "RA"}


def izler(veri):
    h = Hesaplayici(veri)
    return [(k, v) for k, v in h.sabitler.items() if k[0] in ("TA1", "TÜ", "TA-ANOVA", "TÜ-ANOVA", "GERİ KAZANIM", "loq", "veriler")
            and isinstance(v, str) and v.split("/")[0].strip() in ESKI]


ay = Ayarlar(); ay["kayit_klasoru"] = os.path.join(G, "kayit")
for p in ("Deniz Bir", "Umut Iki", "Can Uc"):
    personel_ekle(ay, p)
akm = M.metot_olustur("AKM", None, "Atıksu", "KMVO70_AKM.json")
akm.sablon_yukle("mv", os.environ["MV_SABLON"]); akm.sablon_yukle("kk", os.environ["MV_KK"], os.environ["MV_KK_SIFRE"])
ortak.ortak_yoksa_benimse(ay, [akm])
# 3.8.0'da açılmış, kaydedilmemiş metot: şablonunda kısaltmalar duruyor
asil, ortak.analistleri_bosalt = ortak.analistleri_bosalt, lambda p: None
eski = M.metot_olustur("Eski", None, "Atıksu"); eski.ortaktan_basla(ay, [10, 50, 100])
eski.veri["sablonlar"]["mv"].pop("analistsiz"); eski.kaydet(); ortak.analistleri_bosalt = asil
kontrol("hazırlık: eski şablonda kısaltmalar var", izler(XlsxPaket(eski.sablon_yolu("mv")).zip_bytes()))
w = ap.AnaPencere(ay); w.resize(1366, 768); w.show(); bekle()
w._sec(akm.kod); bekle(); a0 = w._aktif_sayfa()
kontrol("AKM'ye dokunulmadı", all(sorted(e.analistler) == ["MA", "RA", "ST"] for e in uclu(a0)), [e.analistler for e in uclu(a0)])
w._sec(eski.kod); bekle()
kontrol("eski boş metot da analistsiz açılıyor", all(e.analistler == [] for e in uclu(w._aktif_sayfa())) and not izler(XlsxPaket(eski.sablon_yolu("mv")).zip_bytes()))

y = M.metot_olustur("Yeni", None, "Atıksu"); y.ortaktan_basla(ay, [10, 50, 100]); y.ortak_kartla_basla(ay)
f0, f1 = Hesaplayici(XlsxPaket(akm.sablon_yolu("mv")).zip_bytes()).formuller, Hesaplayici(XlsxPaket(y.sablon_yolu("mv")).zip_bytes()).formuller
kontrol("formüller aynı", f0 == f1)
w.listeyi_kur(secilecek=y.kod); bekle(); s = w._aktif_sayfa(); T1, TU, GK = uclu(s)
kontrol("yeni metot analistsiz", not (T1.analistler or TU.analistler or GK.analistler) and not s.degisiklik_var, T1.durum())
s._goster(T1); bekle(); w.grab().save(os.path.join(G, "bos.png"))
loq = s.veri_ekranlari[0]; loq.tablo.item(0, 1).setText("10,1"); bekle(); s.kaydet(); bekle()
kontrol("analist yokken LOQ kaydedilebiliyor", not s.degisiklik_var and not izler(bytes_(s.belgeler["mv"])), s.durum.text() if hasattr(s, "durum") and hasattr(s.durum, "text") else "")
T1._analist_ekle("CU"); bekle()
kontrol("eklenen kişi boş adımlara da geldi", all(e.analistler == ["CU"] for e in (T1, TU, GK)))
s.kaydet(); bekle()
kontrol("tek kişiyle ara kayıt", not s.degisiklik_var and T1.durum()[0] == "bos")
T1._analist_ekle("DB"); T1._analist_ekle("UI"); bekle()
T1._analist_cikar(0); bekle()
kontrol("yanlış eklenen kişi çıkıyor", all(e.analistler == ["DB", "UI"] for e in (T1, TU, GK)) and not uyari, uyari)
s._goster(T1); bekle(); w.grab().save(os.path.join(G, "iki.png"))
# AKM'nin ilk iki kişisinin değerleri girilir
for e, o in zip((T1, TU, GK), uclu(a0)):
    if e is GK:
        e.numune.setText(o.numune.text()); e.spike.setText(o.spike.text()); e._miktar_degisti()
    for (sv, a), x in o.veri.items():
        if a < 2:
            e.veri[(sv, a)] = list(x)
    e._yeniden_diz(); e._degisti()
bekle(20); s.kaydet(); bekle(20)
kontrol("iki kişiyle tamam", [e.durum()[0] for e in (T1, TU, GK)] == ["uygun"] * 3 and not s.degisiklik_var, [e.durum() for e in (T1, TU, GK)])
GK._analist_ekle("CU"); bekle()
kontrol("ölçüm girilmiş adıma kişi kendiliğinden eklenmiyor", T1.analistler == ["DB", "UI"] and GK.analistler[-1] == "CU")
GK._analist_cikar(2); bekle(); T1._analist_cikar(0); kontrol("dolu iki kişinin altına inmiyor", len(T1.analistler) == 2 and uyari == ["En az 2 analist gerekli"]); s.kaydet(); bekle()
v = bytes_(s.belgeler["mv"]); h = Hesaplayici(v)
kontrol("Excel'de sadece eklenenler var", not izler(v) and [h.deger("TA1", c + "5") for c in "BCDEFG"] == ["DB", "UI"] * 3 and [h.deger("TÜ", "A%d" % r) for r in (4, 10, 11, 17)] == ["DB", "DB", "UI", "UI"]
        and [h.deger("TA-ANOVA", c + "4") for c in "CD"] == ["DB", "UI"], [h.deger("TÜ", "A%d" % r) for r in range(4, 19)])
g = ExcelGorunum(v)
isa = [(x, c, r) for x, cs, rs in (("TA1", "BCDEFG", (5,)), ("TÜ", "AB", range(4, 18)), ("GERİ KAZANIM", "BCDEFGH", range(4, 18))) for c in cs for r in rs if g.isaretli(x, "%s%d" % (c, r))]
kontrol("eski kişinin işareti kalmadı", not isa, isa)
kk = adim(s, "kk"); gk = ExcelGorunum(bytes_(s.belgeler["kk"]))
kontrol("kart da yeni kişilerle", [gk.deger("veriler", "L%d" % r) for r in (9, 15, 16, 22)] == ["DB", "DB", "UI", "UI"] and not izler(bytes_(s.belgeler["kk"]))
        and not any(gk.isaretli("veriler", "%s%d" % (c, r)) for c in "BLM" for r in range(9, 30)) and kk.durum()[0] == "uygun", kk.durum())
open(os.path.join(G, "yeni.xlsx"), "wb").write(v)
s2 = ms.MetotSayfasi(y, ay); kontrol("yeniden açılınca aynı", all(e.analistler == ["DB", "UI"] for e in uclu(s2)))
# herkes çıkarılırsa Excel'de ad kalmaz
z = M.metot_olustur("Zz", None, "Atıksu"); z.ortaktan_basla(ay, [10, 50, 100]); s3 = ms.MetotSayfasi(z, ay); e = uclu(s3)
e[0]._analist_ekle("DB"); bekle(); s3.kaydet(); e[0]._analist_cikar(0); bekle(); s3.kaydet(); bekle()
hz = Hesaplayici(bytes_(s3.belgeler["mv"]))
kontrol("kişi çıkarılınca Excel'den de siliniyor", not any(v == "DB" for v in hz.sabitler.values()) and all(x.analistler == [] for x in uclu(ms.MetotSayfasi(z, ay))))
kontrol("beklenmeyen hata yok", not hatalar)
print("SONUÇ:", "hepsi tamam" if all(sonuc) else "SORUN VAR"); os._exit(0 if all(sonuc) else 1)
