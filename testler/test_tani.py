# -*- coding: utf-8 -*-
# Hazır tanımı olmayan Excel'lerin tanınması (alüminyum, nitrat düzeni).
#   MV_AL, MV_NO3: M.V. Excel'leri   MV_AL_KK, MV_NO3_KK: kartlar (şifreleri MV_KK_SIFRE, virgülle)   python testler/test_tani.py
import os, re, statistics as st, sys, tempfile, time
import datetime as dt
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
G = tempfile.mkdtemp()
os.environ["EGETEST_MV_VERI"] = os.path.join(G, "veri")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from PySide6.QtWidgets import QApplication
from arayuz import metot_sayfasi as ms, matris_ekrani as me, geri_kazanim_ekrani as gkm, ara_kesinlik_ekrani as akm, kk_ekrani as kke
from arayuz.stil import QSS
from arayuz.tanima_penceresi import TanimaPenceresi
from cekirdek import metotlar as M, tani, denetim
from cekirdek.ayarlar import Ayarlar
from cekirdek.personel import personel_ekle
from motor import yapi
from motor.anova import tek_etken
from motor.excel_hesap import Hesaplayici, HataDeger
from motor.xlsx_paket import XlsxPaket

app = QApplication([])
app.setStyle("Fusion")
app.setStyleSheet(QSS)
hatalar, sonuc = [], []
sys.excepthook = lambda *a: (hatalar.append(a), sys.__excepthook__(*a))
kke.sor = me.sor = gkm.sor = akm.sor = ms.sor = lambda *a, **k: True
SIFRELER = [x for x in os.environ.get("MV_KK_SIFRE", "").split(",") if x]


def kontrol(ad, ok, ek=""):
    sonuc.append(bool(ok))
    print("TAMAM" if ok else "HATA ", ad, "" if ok else ek)


def bekle(n=6):
    for _ in range(n):
        app.processEvents()
        time.sleep(.02)


def ac_paket(y):
    return XlsxPaket(y, SIFRELER or None)


def hs(y):
    return Hesaplayici(ac_paket(y).zip_bytes())


def yakin(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) <= 1e-9 * max(1, abs(a))
    return (a or None) == (b or None)


ay = Ayarlar()
ay["kayit_klasoru"] = os.path.join(G, "kayit")
for k in ("DK", "D2", "D3"):
    personel_ekle(ay, "Deneme " + k, k)


def ac(ad, mv, kk, onay=None, bosalt=False):
    m = M.metot_olustur(ad, None, "Su")
    m.sablon_yukle("mv", mv, onay=onay)
    m.sablon_yukle("kk", kk, next((s for s in SIFRELER if _acar(kk, s)), None))
    if bosalt:
        m.olcumleri_bosalt()
    s = ms.MetotSayfasi(m, ay)
    s.resize(1366, 860)
    s.show()
    bekle()
    return s, {e.tanim["id"]: e for e in s.veri_ekranlari}


def _acar(y, s):
    try:
        XlsxPaket(y, [s])
        return True
    except Exception:
        return False


def kaydet(s):
    s._degisti()
    bekle()
    s.kaydet()
    bekle()
    return hs(s.belgeler["mv"].calisma_dosyasi_yolu())


def c0(c, g):
    """Elle yazılmış yüzdelerin yerine formül gelmesi dışındakiler"""
    return [x for x in c if not (x[0] != "yeni" and x[0][0] == g.sayfa and x[2] is None and isinstance(x[1], float))]


def fark(orj, h):
    f = [(k, v, h.formuller.get(k)) for k, v in orj.formuller.items() if h.formuller.get(k) != v] + [("yeni", k) for k in h.formuller if k not in orj.formuller]
    c = [(k, v, h.sabitler.get(k)) for k, v in orj.sabitler.items() if not yakin(v, h.sabitler.get(k))] + [("yeni", k, v) for k, v in h.sabitler.items() if k not in orj.sabitler and v not in (None, "")]
    # TA1'deki tarih yazısının kopyaları kaydederken TA1 ile aynı yapılır; dosyada eski kalmış olabiliyor
    t = {v.strip() for (s_, r_), v in h.sabitler.items() if s_ == "TA1" and isinstance(v, str)}
    c = [x for x in c if not (x[0] != "yeni" and isinstance(x[2], str) and (x[2].strip() in t or x[2].strip() == str(x[1]).strip()) and re.search(r"\d\.\d\d\.", x[2]))]
    return f, c


def dene(ad, mv, kk, gk_sayisi, orn_sayisi):
    print("\n=====", ad)
    ham, orj = open(mv, "rb").read(), hs(mv)
    s, E = ac(ad, mv, kk)
    kontrol("tanındı", s.metot.veri["tanim"] == tani.OTOMATIK and len([k for k in E if k.startswith("geri_kazanim")]) == gk_sayisi
            and len([k for k in E if k.startswith("ornekleme")]) == orn_sayisi, list(E))
    for i, e in enumerate(s.veri_ekranlari):
        s._goster(e); bekle(3); s.grab().save(os.path.join(G, "%s_%02d_%s.png" % (ad, i, e.tanim["id"])))
        print("     ", e.baslik if isinstance(getattr(e, "baslik", None), str) else e.tanim["baslik"], e.durum())
    # hiçbir şey değiştirmeden kaydet
    h = kaydet(s)
    f, c = fark(orj, h)
    kontrol("değiştirmeden kaydet: formüller birebir aynı", not f, f[:5])
    kontrol("değiştirmeden kaydet: değerler birebir aynı", not c, (len(c), c[:12]))
    gk = [e for k, e in E.items() if k.startswith("geri_kazanim")]
    ta, tu = E["ta1"], E["tu"]

    # bir geri kazanım tablosuna kişi: yanındaki tablo yerinden oynamaz
    for n, g in enumerate(gk):
        once = {x: hs(s.belgeler["mv"].calisma_dosyasi_yolu()) for x in (0,)}[0]
        dig = gk[1 - n]
        d_once = {k: once.deger(*k) for k in list(once.formuller) + list(once.sabitler) if k[0] == g.sayfa and k[1][0] in dig.BICIM_SUTUNLARI}
        eski_n = len(g.analistler)
        g._kisi_ekle("DK")
        g.kisi["DK"].update(no="26/NO-1", numune=.01)
        t = g.teorik()
        g.veri[(0, eski_n)] = [round(.01 + t * (1 + .01 * ((i * 3) % 5 - 2)), 5) for i in range(g.tekrar)]
        g.kisi_tarih["DK"] = dt.date(2026, 1, 15)
        g._yeniden_diz()
        h = kaydet(s)
        b = [g.gk_oku(a, v, r) for a in range(eski_n + 1) for r, v in enumerate(g._liste(0, a))]
        col = g.sut["gk"]
        x = [h.deger(g.sayfa, "%s%d" % (col, r)) for r in range(g.ilk, g.ort)]
        kontrol("%s: kişi eklendi, son okumalar doğru" % g.tanim["baslik"], g.ort - g.ilk == (eski_n + 1) * g.tekrar and all(yakin(p, q) for p, q in zip(x[-g.tekrar:], b[-g.tekrar:])), (x[-3:], b[-3:]))
        d_son = {k: h.deger(*k) for k in d_once}
        kontrol("   yanındaki tablo aynı", all(yakin(v, d_son[k]) or isinstance(v, HataDeger) for k, v in d_once.items()), [(k, v, d_son[k]) for k, v in d_once.items() if not yakin(v, d_son[k])][:5])
        kontrol("   #REF yok", not [k for k, v in h.formuller.items() if "#REF" in v])
        s2 = ms.MetotSayfasi(s.metot, ay)
        y = next(e for e in s2.veri_ekranlari if e.tanim["id"] == g.tanim["id"])
        kontrol("   yeniden açılınca aynı", {k: (v["no"], v["numune"], v["satir"]) for k, v in y.kisi.items()} == {k: (v["no"], v["numune"], v["satir"]) for k, v in g.kisi.items()} and y.veri == g.veri and y.kisi_tarih == g.kisi_tarih, (y.kisi, g.kisi))
        s2.deleteLater()
        s._goster(g); bekle(3); s.grab().save(os.path.join(G, "%s_ekli_%d.png" % (ad, n)))
        g._kisi_cikar(eski_n)
        g._yeniden_diz()
        h = kaydet(s)
        f, c = fark(orj, h)
        kontrol("   çıkarınca Excel eski haline döndü", not c0(c, g) and not [x for x in f if not (x[0] == "yeni" and x[1][0] == g.sayfa and re.sub(r"\d", "", x[1][1]) in {q.sut["gk"] for q in gk})], (f[:4], c[:6]))

    # TA1 ve TÜ: kişi ekle / çıkar
    n = len(ta.analistler)
    ta._kisi_ekle("DK")
    for sv in range(3):
        ta.veri[(sv, n)] = [round(x * 1.01, 6) for x in ta.veri[(sv, 0)]]
    ta._yeniden_diz()
    h = kaydet(s)
    pk = ac_paket(s.belgeler["mv"].calisma_dosyasi_yolu())
    a = ta.tanim["anova"]
    ok = []
    for i, c in enumerate(a["blok_sutunlari"]):
        r, bl = tek_etken([ta.veri[(i, k)] for k in range(n + 1)]), yapi.anova_bloklari(pk, a["sayfa"], _kay(c, i, ta, a))
        ok.append(len(bl) == 1 and len(bl[0]["ozet"]) == n + 1)
    kontrol("TA1: kişi eklendi, ANOVA blokları büyüdü", all(ok), ok)
    m = len(tu.analistler)
    tu._kisi_ekle("DK") if "DK" not in tu.analistler else None
    for sv in range(3):
        tu.veri[(sv, m)] = [round(v * 1.02, 6) for v in tu.veri[(sv, 0)]]
    tu.veri[("tarih", m)] = [dt.date(2026, 1, 1 + i) for i in range(tu.tekrar)]
    tu._yeniden_diz()
    h = kaydet(s)
    pk = ac_paket(s.belgeler["mv"].calisma_dosyasi_yolu())
    x = [[v for a_ in range(m + 1) for v in tu._liste(sv, a_)] for sv in range(3)]
    sut = tu.tanim["yapi"]["sutunlar"]
    print("      TÜ ort formülü", h.formuller[(tu.sayfa, "%s%d" % (sut[0], tu.ort))])
    kontrol("TÜ: kişi eklendi, ölçümler yerinde", [h.deger(tu.sayfa, "%s%d" % (sut[0], tu.ilk + i)) for i in range(len(x[0]))] == x[0])
    kontrol("#REF yok", not [k for k, v in h.formuller.items() if "#REF" in v])
    s.grab().save(os.path.join(G, ad + "_tu_ekli.png"))
    s2 = ms.MetotSayfasi(s.metot, ay)
    y = {e.tanim["id"]: e for e in s2.veri_ekranlari}
    kontrol("yeniden açılınca TA1 ve TÜ aynı", y["ta1"].veri == ta.veri and y["tu"].veri == tu.veri and y["tu"]._uyumlu())
    s2.deleteLater()

    # onaylanan düzeltmelerle
    p = TanimaPenceresi(ac_paket(mv))
    p.show(); bekle()
    p.grab().save(os.path.join(G, ad + "_tanima1.png"))
    kontrol("tanıma penceresi: hiçbir düzeltme kendiliğinden işaretli değil", not p.onay()["duzeltmeler"] and p.tamam.text() == "Onayla")
    p._hepsini_sec(); bekle()
    p.alan.verticalScrollBar().setValue(p.alan.verticalScrollBar().maximum() // 2); bekle()
    p.grab().save(os.path.join(G, ad + "_tanima2.png"))
    p.alan.verticalScrollBar().setValue(p.alan.verticalScrollBar().maximum()); bekle()
    p.grab().save(os.path.join(G, ad + "_tanima3.png"))
    onay = p.onay()
    p.close()
    s3, E3 = ac(ad + " düzeltilmiş", mv, kk, onay)
    h = kaydet(s3)
    bek = {(q[0], q[1]): q[2] for b in onay["duzeltmeler"] for q in b["duzelt"]}
    kontrol("düzeltmeler uygulandı", all((h.formuller.get(k) == v) if isinstance(v, str) else yakin(h.sabitler.get(k), v) for k, v in bek.items()), [(k, v, h.formuller.get(k)) for k, v in bek.items() if h.formuller.get(k) != v and not yakin(h.sabitler.get(k), v)][:6])
    f, c = fark(orj, h)
    kontrol("düzeltilenlerden başka değişen yok", not [x for x in f + c if (x[1] if x[0] == "yeni" else x[0]) not in bek], [x for x in f + c if (x[1] if x[0] == "yeni" else x[0]) not in bek][:6])
    kalan = [b["id"] for b in denetim.denetle(ac_paket(s3.belgeler["mv"].calisma_dosyasi_yolu())) if b["duzelt"]]
    kontrol("düzeltilince düzeltilecek yer kalmadı", not kalan, kalan)

    # düzeltilmişte kişi eklenince sonuçlar baştan sona doğru
    g = next(e for k, e in E3.items() if k == "geri_kazanim_2")
    q = len(g.analistler)
    g._kisi_ekle("DK"); g.kisi["DK"].update(no="26/NO-1", numune=0.0)
    g.veri[(0, q)] = [round(g.teorik() * (1 + .01 * ((i * 3) % 5 - 2)), 5) for i in range(g.tekrar)]
    g._yeniden_diz()
    h = kaydet(s3)
    b = [g.gk_oku(a, v, r) for a in range(q + 1) for r, v in enumerate(g._liste(0, a))]
    hepsi = [h.deger(*k) for k, v in h.formuller.items() if k[0] == g.sayfa and g.ort <= int(re.sub(r"\D", "", k[1])) <= g.ort + 12 and re.sub(r"\d", "", k[1]) in g.BICIM_SUTUNLARI]
    sayi = [v for v in hepsi if isinstance(v, (int, float))]
    kontrol("düzeltilmiş + kişi: ortalama, SD, n hepsini kapsıyor", any(yakin(v, st.mean(b)) for v in sayi) and any(yakin(v, st.stdev(b)) for v in sayi) and any(yakin(v, len(b)) for v in sayi), (st.mean(b), st.stdev(b), len(b), hepsi))

    # kart
    k = E["kk"]
    kontrol("kart okundu", k.durum()[0] != "bos", k.durum())
    once = Hesaplayici(ac_paket(kk).zip_bytes())
    k._tu_al(); bekle()
    kaydet(s)
    hk = hs(s.belgeler["kk"].calisma_dosyasi_yolu())
    x = [v for a_ in range(len(tu.analistler)) for v in tu._liste(1, a_)]
    gor = [hk.deger(k.sayfa, "B%d" % (k.ilk + i)) for i in range(len(x))]
    kontrol("kart TÜ ile dolduruldu ve kaydedildi", gor == x and not s.degisiklik_var, (gor[:4], x[:4], s.degisiklik_var))
    fk = [q for q in once.formuller if q not in hk.formuller]
    kontrol("kart: formüller duruyor, ortalama ve SD bütün değerlerden", not fk and yakin(hk.deger(k.sayfa, "D%d" % k.ilk), st.mean(x)) and yakin(hk.deger(k.sayfa, "E%d" % k.ilk), st.stdev(x)), (fk[:4], hk.formuller.get((k.sayfa, "D%d" % k.ilk))))
    # boş metot
    b, B = ac(ad + " boş", mv, kk, onay, True)
    h = hs(b.metot.sablon_yolu("mv"))
    for i, e in enumerate(b.veri_ekranlari):
        b._goster(e); bekle(2); b.grab().save(os.path.join(G, "%s_bos_%02d.png" % (ad, i)))
    print("      boş durum", {k: e.durum()[0] for k, e in B.items()})
    kisiler = set(ta.analistler) - {"DK"}
    kal = [(k, v) for k, v in h.sabitler.items() if isinstance(v, str) and (v.strip() in kisiler or any(re.match(re.escape(x) + r"[\s/]+\d", v) for x in kisiler) or re.search(r"\d\.\d\d\.20\d\d|\d\d/[A-ZÇĞİÖŞÜ]{2}-\d", v))]
    kontrol("boş: kişi, numune, tarih kalmadı", not kal, (len(kal), kal[:15]))
    for x in ("DK", "D2"):
        B["ta1"]._analist_ekle(x)
    bekle()
    kontrol("boş: eklenen kişiler bütün adımlara geldi", all(B[i].analistler == ["DK", "D2"] for i in ["tu"] + [i for i in B if i.startswith("geri_kazanim")]), [B[i].analistler for i in B if hasattr(B[i], "analistler")])
    for sv in range(3):
        for a_ in range(2):
            B["ta1"].veri[(sv, a_)] = [round((.1, .5, 1)[sv] * (1 + .01 * ((i * 3 + a_) % 5 - 2)), 5) for i in range(B["ta1"].tekrar)]
            B["tu"].veri[(sv, a_)] = [round((.1, .5, 1)[sv] * (1 + .01 * ((i * 2 + a_) % 5 - 2)), 5) for i in range(B["tu"].tekrar)]
    for i in ("ta1", "tu"):
        B[i]._yeniden_diz()
    h = kaydet(b)
    kontrol("boş: kart da kaydedildi", not b.degisiklik_var and hs(b.belgeler["kk"].calisma_dosyasi_yolu()).deger("veriler", "B9") == B["tu"].veri[(1, 0)][0])
    kontrol("boş: iki kişiyle kaydedildi, #REF yok", not [k for k, v in h.formuller.items() if "#REF" in v] and h.deger(B["ta1"].sayfa, "C6") == B["ta1"].veri[(0, 0)][0])
    # derişim değiştir
    b.metot.derisimleri_degistir([.2, .6, 1.2])
    h = hs(b.metot.sablon_yolu("mv"))
    yer = sorted({v.strip() for v in h.sabitler.values() if isinstance(v, str) and re.match(r"\s*\d+(,\d+)?\s*mg/l", v, re.I)})
    print("      derişim yazıları", yer)
    kontrol("asıl Excel hiç değişmedi", open(mv, "rb").read() == ham)


def _kay(c, i, ta, a):
    """Kişi eklenince sağdaki bloklar kayar; kayan yeri ekran kendisi hesaplar"""
    return ta._blok_sutunu(i) if hasattr(ta, "_blok_sutunu") else c


dene("AL", os.environ["MV_AL"], os.environ["MV_AL_KK"], 2, 2)
dene("NO3", os.environ["MV_NO3"], os.environ["MV_NO3_KK"], 2, 4)
# yeni metot penceresinden seçince tanıma penceresi açılıyor; vazgeçilirse dosya alınmıyor
from arayuz import ana_pencere as ap, tanima_penceresi as tp
ap.dosya_sec = lambda *a: (os.environ["MV_AL"], None)
y = ap.YeniMetotPenceresi() if ap.YeniMetotPenceresi.__init__.__code__.co_argcount == 1 else ap.YeniMetotPenceresi(None, ay["kayit_klasoru"])
tp.TanimaPenceresi.exec = lambda self: tp.QDialog.Rejected
y._sec("mv")
kontrol("vazgeçince Excel seçilmemiş kalıyor", "mv" not in y.dosyalar)


def onayla(self):
    self.adlar["geri_kazanim_2"][0].setText("Geri kazanım: deneme")
    self._hepsini_sec()
    return tp.QDialog.Accepted


tp.TanimaPenceresi.exec = onayla
y._sec("mv")
kontrol("onaylayınca seçildi", "mv" in y.dosyalar and y.onay["basliklar"] == {"geri_kazanim_2": "Geri kazanım: deneme"} and len(y.onay["duzeltmeler"]) == 8)
m = M.metot_olustur("Onaylı", None, "Su")
m.sablon_yukle("mv", *y.dosyalar["mv"], onay=y.onay)
m.sablon_yukle("kk", os.environ["MV_AL_KK"], next((s for s in SIFRELER if _acar(os.environ["MV_AL_KK"], s)), None))
e = lambda k: next(x for x in m.ekranlar if x["id"] == k)
ilk = e("kk")["son_satir"]
m.sablon_yukle("mv", *y.dosyalar["mv"], onay=y.onay)
kontrol("adım adı değişti, yeniden yükleyince kart satırları korunuyor", e("geri_kazanim_2")["baslik"] == "Geri kazanım: deneme" and e("kk")["son_satir"] == ilk, (ilk, e("kk")["son_satir"]))
kontrol("beklenmeyen hata yok", not hatalar)
print("\nSONUÇ:", "hepsi tamam" if all(sonuc) else "%d HATA" % sonuc.count(False))
print("ekranlar:", G)
