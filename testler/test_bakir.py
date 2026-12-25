# -*- coding: utf-8 -*-
# Havuz suyu bakır düzeni (MVÖ39-01): TÜ dışındaki bütün Excel adımları.  MV_BAKIR=<bakır Excel'i> python testler/test_bakir.py
import os, re, shutil, sys, tempfile, time
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
G = tempfile.mkdtemp()
os.environ["EGETEST_MV_VERI"] = os.path.join(G, "veri")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from PySide6.QtWidgets import QApplication, QDialog
from arayuz import metot_sayfasi as ms, matris_ekrani as me, geri_kazanim_ekrani as gkm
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


ay = Ayarlar()
ay["kayit_klasoru"] = os.path.join(G, "kayit")
ham = open(BAKIR, "rb").read()
orj = hs(BAKIR)


def yakin(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) <= 1e-9 * max(1, abs(a))
    return (a or None) == (b or None)


def ac(ad, bosalt=False):
    m = M.metot_olustur(ad, None, "Su")
    m.sablon_yukle("mv", BAKIR)
    if bosalt:
        m.olcumleri_bosalt()
    s = ms.MetotSayfasi(m, ay)
    s.resize(1366, 860); s.show(); bekle()
    return s


def resim(s, ad):
    for i, e in enumerate(s.veri_ekranlari):
        s._goster(e); bekle(4); s.grab().save(os.path.join(G, "%s%d.png" % (ad, i)))


kontrol("düzen tanındı", duzen.duzen_bul(XlsxPaket(BAKIR)) == ("MVO39_BAKIR.json", []), duzen.duzen_bul(XlsxPaket(BAKIR)))
s = ac("Bakır")
E = {e.tanim["id"]: e for e in s.veri_ekranlari}
loq, ta, gk, hacim, ref, kal, orn, top = (E[x] for x in ("loq", "ta1", "geri_kazanim", "hacim", "referans", "kalibrasyon", "ornekleme", "toplam"))
for k in sorted({v for k, v in orj.sabitler.items() if k[0] == "LOQ" and k[1][0] == "G" and isinstance(v, str) and len(v) <= 4}):
    personel_ekle(ay, "Kişi " + k, k)
resim(s, "dolu")
kontrol("derişimler ve analistler okundu", ta.seviye_adlari == ["0,3 mg/l", "1 mg/l", "2,5 mg/l"] and len(ta.analistler) == 3 and ta.tekrar == 7, ta.seviye_adlari)
kontrol("bütün adımlar tamam", [e.durum()[0] for e in s.veri_ekranlari] == ["uygun"] * 9, [e.durum() for e in s.veri_ekranlari])
kontrol("%RSD sınırı Excel formülünden", ta.rsd_limiti() == 11)

# ---- hiçbir şey değiştirmeden kaydet: Excel aynı kalmalı ----
s._degisti(); s.kaydet(); bekle()
yol = s.belgeler["mv"].calisma_dosyasi_yolu()
h = hs(yol)
kontrol("kayıt ayrı klasörde", os.path.abspath(yol) != os.path.abspath(BAKIR) and yol.startswith(G), os.path.relpath(yol, G))
kontrol("formüller birebir aynı", h.formuller == orj.formuller, len(h.formuller))
f = [(k, v, h.sabitler.get(k)) for k, v in orj.sabitler.items() if not yakin(v, h.sabitler.get(k))] + [k for k in h.sabitler if k not in orj.sabitler]
kontrol("sabitler birebir aynı (ANOVA dahil)", not f, f[:6])


def onbellek(y):
    import openpyxl, io
    wb = openpyxl.load_workbook(io.BytesIO(XlsxPaket(y).zip_bytes()), data_only=True)
    return {(w.title, c.coordinate): c.value for w in wb for r in w.iter_rows() for c in r if c.value is not None}


a, b = onbellek(BAKIR), onbellek(yol)
f = [(k, a[k], b.get(k)) for k in a if not yakin(a[k], b.get(k))]
kontrol("görünen bütün sonuçlar aynı (TÜ'deki döngüsel formüller dahil)", not f, f[:6])

kontrol("döngüsel formüllü dosyada açılışta zorla hesap yok", b"fullCalcOnLoad" not in XlsxPaket(yol).parcalar["xl/workbook.xml"])

# ---- LOQ: değer değişsin, seçim formüllere uysun ----
loq.tablo.item(0, 1).setText("0,09"); bekle(5)
for _ in range(20):
    loq.rastgele_sec()
    if loq.secilenler is None or loq.secilenler[2] != 5 or len(set(loq.secilenler)) != 5:
        break
kontrol("rastgele seçim formüllü satırlara uyuyor", loq.secilenler and loq.secilenler[2] == 5 and len(set(loq.secilenler)) == 5, loq.secilenler)
loq.bilgi_alanlari["gercek"].setText("0,2"); loq.bilgi_alanlari["gercek"].textEdited.emit("0,2"); bekle(5)
loq.tarih_hepsi.setChecked(True); bekle(3)
s.kaydet(); bekle(); h = hs(yol)
kontrol("gerçek değer bütün satırlarda", all(yakin(h.deger("LOQ", "C%d" % r), .2) for r in list(range(5, 15)) + list(range(23, 28))))
kontrol("teyit satırları ölçümlerle aynı", all(yakin(h.deger("LOQ", "%s%d" % (c, 23 + i)), h.deger("LOQ", "%s%d" % (c, 5 + k)))
                                             for i, k in enumerate(loq.secilenler) for c in "DFG"))
kontrol("LOQ formülleri aynı", h.formuller == orj.formuller)

# ---- TA1: sınırı aşan değer yakalanıyor (Excel'deki Grubb High kararı başka hücreye bakıyor) ----
eski = ta.veri[(0, 0)][0]
ta.veri[(0, 0)][0] = .9; ta.sonuclari_yenile(); bekle(2)
kontrol("uç değer 'uygun' sayılmıyor", ta._kart_durumu(0, 0) == "degil" and ta._asiyor("C", next(i for i in ta.istatistikler if i["ad"] == "Grubb High")))
ta.veri[(0, 0)][0] = eski

# ---- analist sayısı: 4, sonra 2 ----
me.sor = gkm.sor = ms.sor = lambda *a, **k: True
ta0 = {k: list(v) for k, v in ta.veri.items()}
personel_ekle(ay, "Deneme Kişi", "DK")
ta._kisi_ekle("DK")
for sv in range(3):
    ta.veri[(sv, 3)] = [x * 1.01 for x in ta.veri[(sv, 0)]]
ta._yeniden_diz(); ta._degisti(); bekle(); s.kaydet(); bekle()
h = hs(yol)
shutil.copy(yol, os.path.join(G, "dort.xlsx"))
import statistics as st
bek = lambda n: (sum(6 * (st.stdev(ta.veri[(v, a)]) / st.mean(ta.veri[(v, a)])) ** 2 for v in range(3) for a in range(n)) / (18 * n)) ** .5
kontrol("4 analist: RSDPOOL doğru", yakin(h.deger("TA1", "C40"), bek(4)), h.deger("TA1", "C40"))
from motor import yapi
from motor.anova import tek_etken
pk = XlsxPaket(yol)
for i, c in enumerate("BJR"):
    b = yapi.anova_bloklari(pk, "TA-ANOVA", c)
    r = tek_etken([ta.veri[(i, a)] for a in range(4)])
    F = h.deger("TA-ANOVA", "%s%d" % (chr(ord(c) + 4), b[0]["ara"]))
    kontrol("4 analist: ANOVA %s bloğu" % c, len(b) == 1 and len(b[0]["ozet"]) == 4 and yakin(F, r["F"]) and h.deger("TA-ANOVA", "%s%d" % (c, b[0]["ozet"][3])) == "Sütun 4", F)
ham4 = [h.deger("HAM VERİLER", x) for x in ("C3", "F3", "F4", "N3", "Q3", "Q10", "Q17", "S23")]
kontrol("4 analist: HAM VERİLER kopyası ve yanındaki TÜ kopyası", ham4[1] == "DK" and yakin(ham4[2], ta.veri[(0, 3)][0]) and ham4[4] == orj.deger("HAM VERİLER", "N3")
        and ham4[6] == orj.deger("HAM VERİLER", "N17") and ham4[7] == orj.deger("HAM VERİLER", "P23"), [x for x in ham4 if not isinstance(x, str)])
kontrol("D2 çarpanı yerinde", h.formuller[("TA1", "D2")] == orj.formuller[("TA1", "D2")] and all(h.formuller[("TA1", c + "27")].replace("$", "") == "=%s13/D2" % c for c in "CDEFGHIJKLMN"))
kontrol("geri kazanımda kimse kendiliğinden eklenmedi (ölçümü var)", len(gk.analistler) == 3)
kontrol("belirsizlik sayfaları TA1 sonucunu alıyor", all(yakin(h.deger(x, "D6"), h.deger("TA1", "C40")) for x in ("BELİRSİZLİK", "BELİRSİZLİK-ÖRN YOK")))
resim(s, "dort")
ta._kisi_cikar(3); ta._kisi_cikar(1); ta._yeniden_diz(); ta._degisti(); bekle(); s.kaydet(); bekle()
h = hs(yol); shutil.copy(yol, os.path.join(G, "iki.xlsx"))
kontrol("2 analist: RSDPOOL ve ANOVA", yakin(h.deger("TA1", "C40"), bek(2)) and len(yapi.anova_bloklari(XlsxPaket(yol), "TA-ANOVA", "R")[0]["ozet"]) == 2)
kontrol("2 analist: doğru kişi kaldı", ta.veri[(1, 1)] == ta0[(1, 2)] and h.deger("HAM VERİLER", "D3") == ta.analistler[1])

# ---- geri kazanım: kişi ekle, okuma sayısı, sıra, değiştir ----
import datetime as dt
p0 = {k: dict(v) for k, v in gk.kisi.items()}
ilk3 = list(gk.analistler)
kontrol("geri kazanım: numune no, sonuç, tarih okundu", all(p0[k]["no"] and gk.kisi_tarih.get(k) for k in ilk3) and p0[ilk3[2]]["numune"] == .007, [p0[k]["numune"] for k in ilk3])


def pencere_doldur(p, no, num, tarih, deger):
    p.no.setText(no); p.numune.setText(num); from_ = tarih; p.tarih.setDate(from_)
    for r, v in enumerate(deger):
        p.tablo.item(r, 1).setText(v)
    p._kabul()


gk._kisi_ekle("DK")
from arayuz.geri_kazanim_kisi import KisiOkumaPenceresi
from PySide6.QtCore import QDate
p = KisiOkumaPenceresi(gk, 3, gk)
p.numune.setText("abc")
kontrol("hatalı numune kaydedilemiyor", not p.tamam.isEnabled())
pencere_doldur(p, "26/HS-09", "0,01", QDate(2026, 1, 15), ["1,01", "0,99", "1,02", "0,98", "1", "1,03", "0,97"])
p2 = KisiOkumaPenceresi(gk, 0, gk); p2.show(); bekle(4); p2.grab().save(os.path.join(G, "gkpencere.png")); p2.close()
gk._degisti(); bekle(); s.kaydet(); bekle(); h = hs(yol); shutil.copy(yol, os.path.join(G, "gk4.xlsx"))
bek_gk = lambda: [(v - gk.kisi[k]["numune"]) / gk.teorik() for a, k in enumerate(gk.analistler) for v in gk._liste(0, a)]
sat = lambda c, o: h.deger("GERİ KAZANIM", "%s%d" % (c, gk.ort + o))
kontrol("geri kazanım 4 kişi", gk.ort == 32 and yakin(sat("F", 5), st.mean(bek_gk())) and sat("G", 2) == 28 and yakin(sat("G", 1), st.stdev(bek_gk())), (gk.ort, sat("F", 5)))
kontrol("geri kazanım 4 kişi: etiket, tarih, numune", h.deger("GERİ KAZANIM", "B25") == "DK\n26/HS-09" and h.deger("GERİ KAZANIM", "E31") == .01
        and h.deger("GERİ KAZANIM", "H25") == (dt.date(2026, 1, 15) - dt.date(1899, 12, 30)).days and h.deger("GERİ KAZANIM", "H26") is None
        and h.deger("GERİ KAZANIM", "E3") == orj.deger("GERİ KAZANIM", "E3") and h.deger("GERİ KAZANIM", "B11") == orj.deger("GERİ KAZANIM", "B11"))
kontrol("bütçe geri kazanımı izliyor", yakin(h.deger("BELİRSİZLİK", "D11"), sat("F", 11)) and yakin(h.deger("BELİRSİZLİK-ÖRN YOK", "D10"), sat("F", 11)))
gk._analist_tasi(0, 1); gk._kisi_cikar(3); gk.gun.setValue(5); bekle(); s.kaydet(); bekle(); h = hs(yol); shutil.copy(yol, os.path.join(G, "gk3.xlsx"))
kontrol("sıra değişince numune no'lar kişiyle gidiyor", h.deger("GERİ KAZANIM", "E3") == p0[ilk3[1]]["no"] and h.deger("GERİ KAZANIM", "B4") == ilk3[1]
        and h.deger("GERİ KAZANIM", "B9") == "%s\n%s" % (ilk3[0], p0[ilk3[0]]["no"]) and gk.ort == 19 and yakin(sat("F", 5), st.mean(bek_gk())))
gk._kisi_degistir(ilk3[1], "DK", True)
kontrol("yerine başkası, boşaltarak", gk.kisi["DK"]["no"] == "" and "DK" not in gk.kisi_tarih and gk._kart_durumu(0, 0) == "bos")
s.geri_al(); bekle()
E = {e.tanim["id"]: e for e in s.veri_ekranlari}
loq, ta, gk, hacim, ref, kal, orn, top = (E[x] for x in ("loq", "ta1", "geri_kazanim", "hacim", "referans", "kalibrasyon", "ornekleme", "toplam"))

# ---- hacim, referans, kalibrasyon, örnekleme ----
hacim.tablo.item(0, 3).setText("0,01"); ref.tablo.item(0, 3).setText("5"); kal.tablo.item(7, 0).setText("4"); kal.tablo.item(7, 1).setText("3")
kal.bilgi_alanlari["co"].setText("2"); kal.bilgi_alanlari["co"].textEdited.emit("2"); bekle()
orn.kayitlar[0]["sonuc"][0] = .33
orn.kayitlar.append(dict(orn.kayitlar[1], nokta="YENİ-1", sonuc=[.31, .3, .29, .3])); orn._listeyi_kur(); orn._degisti(); bekle()
s.kaydet(); bekle(); h = hs(yol); shutil.copy(yol, os.path.join(G, "hepsi.xlsx"))
kontrol("hacim ve referans", yakin(h.deger("hacim belirsizliği", "G4"), .01 / 3 ** .5) and yakin(h.deger("Referans Bel.", "H6"), 5 / 3 ** .5 / 1000))
xs = [.1, .3, .5, 1, 1.5, 2, 2.5, 4]; ys = [orj.deger("KAL. BEL.", "C%d" % r) for r in range(5, 12)] + [3]
b1, a1 = st.linear_regression(xs, ys); S = (sum((y - a1 - b1 * x) ** 2 for x, y in zip(xs, ys)) / 6) ** .5
u = S / b1 * (1 + 1 / 8 + (2 - st.mean(xs)) ** 2 / sum((x - st.mean(xs)) ** 2 for x in xs)) ** .5
kontrol("kalibrasyon: kopya ve sonuç", h.deger("KAL. BEL.", "C26") == 4 and yakin(h.deger("KAL. BEL.", "G58"), u / 2), h.deger("KAL. BEL.", "G58"))
m = [sum(k["sonuc"]) / 4 for k in orn.kayitlar]
kontrol("örnekleme 9 nokta", orn.ort == 15 and yakin(h.deger("havuz örn. gelen", "M16"), st.stdev(m)) and h.deger("havuz örn. gelen", "E59") == "A" and yakin(h.deger("BELİRSİZLİK", "D10"), h.deger("havuz örn. gelen", "H26")))
D = [h.deger("BELİRSİZLİK", "D%d" % r) for r in range(6, 13)]
kontrol("toplam belirsizlik", yakin(h.deger("BELİRSİZLİK", "D15"), 2 * sum(x * x for x in D) ** .5) and top.durum()[0] == "uygun", top.durum())
kontrol("hata değeri yok", not [k for k in h.formuller if "#REF" in h.formuller[k]])
resim(s, "son")
s2 = ms.MetotSayfasi(s.metot, ay); bekle()
kontrol("yeniden açılınca hepsi aynı", all(yakin(v, s2_v) for (_k, v), (_k2, s2_v) in zip(sorted(s.belgeler["mv"].hesap.sabitler.items(), key=str), sorted(s2.belgeler["mv"].hesap.sabitler.items(), key=str)))
        and s2.veri_ekranlari[3].kisi == gk.kisi)
kontrol("yeniden açılınca aynı", s2.veri_ekranlari[2].analistler == ta.analistler and s2.veri_ekranlari[2].veri == ta.veri)

# ---- ölçümler boşaltılarak ----
b = ac("Bakır boş", True)
resim(b, "bos")
h = hs(b.metot.sablon_yolu("mv"))
kontrol("boş: formüller aynı", h.formuller == orj.formuller)
kisiler = {v for k, v in orj.sabitler.items() if k[0] == "LOQ" and k[1][0] == "G" and isinstance(v, str) and len(v) <= 4}
kisiler |= {v for k, v in orj.sabitler.items() if k[0].startswith("havuz") and k[1][0] in "AC" and k[1][1:].isdigit() and 6 <= int(k[1][1:]) <= 13}
kal = [k for k, v in h.sabitler.items() if isinstance(v, str) and (v in kisiler or re.search(r"\d\.\d\d\.20\d\d|HS-\d", v))]
kontrol("boş: kişi, tarih, numune, tesis adı kalmadı", not kal, kal)
kontrol("boş: ölçüm kalmadı", not [k for k in h.sabitler if k[0] in ("HAM VERİLER", "TA-ANOVA") and isinstance(h.sabitler[k], (int, float))]
        and all(h.sabitler.get(k) is None for k in [("TÜ", "D6"), ("TÜ", "F26"), ("GERİ KAZANIM", "F24"), ("KAL. BEL.", "C5"), ("LOQ", "D5"), ("TA1", "K12")]))
kontrol("boş: sınırlar duruyor", h.deger("TA1", "C18") == 2.02 and h.deger("TÜ", "D32") == 2.734 and h.deger("TÜ", "D47") == 21 and h.deger("hacim belirsizliği", "D5") == 250)
B = {e.tanim["id"]: e for e in b.veri_ekranlari}
kontrol("boş: adımlar boş", {k: e.durum()[0] for k, e in B.items()} == {"loq": "bos", "loq_dogrulama": "bos", "ta1": "bos", "geri_kazanim": "bos", "hacim": "uygun",
        "referans": "uygun", "kalibrasyon": "eksik", "ornekleme": "bos", "toplam": B["toplam"].durum()[0]} and B["ta1"].analistler == B["geri_kazanim"].analistler == [], [e.durum() for e in b.veri_ekranlari])
B["ta1"]._analist_ekle("DK"); B["ta1"]._analist_ekle(ilk3[0]); bekle()
kontrol("boş: eklenen kişi geri kazanıma da geldi", B["geri_kazanim"].analistler == ["DK", ilk3[0]])
b.kaydet(); bekle(); resim(b, "yeni")
hb = hs(b.belgeler["mv"].calisma_dosyasi_yolu())
kontrol("boş: iki kişiyle kaydedildi", hb.deger("GERİ KAZANIM", "B4") == "DK" and hb.deger("TA1", "C5") == "DK" and hb.deger("GERİ KAZANIM", "E18") == "ORT")

kontrol("asıl Excel hiç değişmedi", open(BAKIR, "rb").read() == ham)
kontrol("beklenmeyen hata yok", not hatalar)
print("\nSONUÇ:", "hepsi tamam" if all(sonuc) else "%d HATA" % sonuc.count(False))
print("ekranlar:", G)
