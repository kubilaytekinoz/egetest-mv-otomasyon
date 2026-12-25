# -*- coding: utf-8 -*-
# Havuz suyu bakır düzeni (MVÖ39-01): bütün Excel adımları.  MV_BAKIR=<bakır Excel'i> python testler/test_bakir.py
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


ay = Ayarlar()
ay["kayit_klasoru"] = os.path.join(G, "kayit")
ham = open(BAKIR, "rb").read()
orj = hs(BAKIR)
# kullanıcının onayladığı düzeltmeler: ORT..Max son ölçüm satırında biter, elle yazılmış toplam formül olur
DUZELEN = {("TÜ", "%s%d" % (c, 27 + i)): "=%s(%s6:%s26)" % (f, c, c) for c in "DEF" for i, f in enumerate(("AVERAGE", "STDEV", "MIN", "MAX"))}
DUZELEN[("TÜ", "D53")] = "=SUM(D50:F50)"
DUZELEN[("hacim belirsizliği", "G7")] = "=SQRT((G4^2)+(G5^2)+(G6^2))"
DUZELEN.update({("KAL. BEL.", "E%d" % r): "=(D%d-$C$14)/$C$15" % r for r in range(19, 27)})
DUZELEN.update({("TA1", c + "22"): '=IF(%s20<%s21,"UYGUN","UYGUN DEĞİL")' % (c, c) for c in "CDEFGHIJK"})
BEKLENEN = {**orj.formuller, **DUZELEN}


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
loq, ta, tu, gk, hacim, ref, kal, orn, top = (E[x] for x in ("loq", "ta1", "tu", "geri_kazanim", "hacim", "referans", "kalibrasyon", "ornekleme", "toplam"))
for k in sorted({v for k, v in orj.sabitler.items() if k[0] == "LOQ" and k[1][0] == "G" and isinstance(v, str) and len(v) <= 4}):
    personel_ekle(ay, "Kişi " + k, k)
resim(s, "dolu")
kontrol("derişimler ve analistler okundu", ta.seviye_adlari == ["0,3 mg/l", "1 mg/l", "2,5 mg/l"] and len(ta.analistler) == 3 and ta.tekrar == 7, ta.seviye_adlari)
kontrol("bütün adımlar tamam", [e.durum()[0] for e in s.veri_ekranlari] == ["uygun"] * 10, [e.durum() for e in s.veri_ekranlari])
kontrol("%RSD sınırı Excel formülünden", ta.rsd_limiti() == 11)

# ---- hiçbir şey değiştirmeden kaydet: Excel aynı kalmalı ----
s._degisti(); s.kaydet(); bekle()
yol = s.belgeler["mv"].calisma_dosyasi_yolu()
h = hs(yol)
kontrol("kayıt ayrı klasörde", os.path.abspath(yol) != os.path.abspath(BAKIR) and yol.startswith(G), os.path.relpath(yol, G))
kontrol("formüller birebir aynı", h.formuller == BEKLENEN, len(h.formuller))
f = [(k, v, h.sabitler.get(k)) for k, v in orj.sabitler.items() if not yakin(v, h.sabitler.get(k))] + [k for k in h.sabitler if k not in orj.sabitler]
f = [x for x in f if x[0] != ("TÜ", "D53") and not (x[0][0] == "TA1" and x[0][1][1:] == "23" and x[2] == 2.02)]
kontrol("sabitler birebir aynı (ANOVA dahil)", not f, f[:6])


def onbellek(y):
    import openpyxl, io
    wb = openpyxl.load_workbook(io.BytesIO(XlsxPaket(y).zip_bytes()), data_only=True)
    return {(w.title, c.coordinate): c.value for w in wb for r in w.iter_rows() for c in r if c.value is not None}


a, b = onbellek(BAKIR), onbellek(yol)
f = {k: (a[k], b.get(k)) for k in a if not yakin(a[k], b.get(k))}
kontrol("kalibrasyonda x(ci) konsantrasyona yakın çıkıyor", all(abs(b[("KAL. BEL.", "E%d" % r)] - b[("KAL. BEL.", "C%d" % r)]) < .05 for r in range(19, 27)))
kontrol("hacim sonucu pratikte aynı", abs(b[("hacim belirsizliği", "G7")] - a[("hacim belirsizliği", "G7")]) < 1e-7)
f = {k: v for k, v in f.items() if k[0] not in ("KAL. BEL.", "hacim belirsizliği") and k not in (("BELİRSİZLİK", "D12"), ("BELİRSİZLİK-ÖRN YOK", "D11")) and not (k[0] == "TA1" and k[1][1:] == "23")}
# Dosyadaki D50:F50 eski kalmış (28 ölçümlük n-1 = 27 ile); formüller yeniden hesaplanınca TU RSDPOOL %5,82 yerine %5,00 olur
kontrol("sadece TU RSDPOOL ve ona bağlı sonuçlar değişti", set(f) == {("TÜ", x) for x in ("D50", "E50", "F50", "D53", "D54", "D55", "D56")} | {("BELİRSİZLİK", x) for x in ("D7", "D14", "D15")}
        | {("BELİRSİZLİK-ÖRN YOK", x) for x in ("D7", "D13", "D14")} and abs(f[("TÜ", "D55")][1] - .0500094) < 1e-6, sorted(f))

kontrol("döngü kalmadı, Excel açılışta kendisi hesaplar", b"fullCalcOnLoad" in XlsxPaket(yol).parcalar["xl/workbook.xml"])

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
kontrol("LOQ formülleri aynı", h.formuller == BEKLENEN)

# ---- TA1: sınırı aşan değer yakalanıyor (Excel'deki Grubb High kararı başka hücreye bakıyor) ----
eski = ta.veri[(0, 0)][0]
ta.veri[(0, 0)][0] = .9; ta.sonuclari_yenile(); bekle(2)
kontrol("uç değer 'uygun' sayılmıyor", ta._kart_durumu(0, 0) == "degil" and "DEĞİL" in s.belgeler["mv"].deger("TA1", "C22"))
ta.veri[(0, 0)][0] = eski

# ---- analist sayısı: 4, sonra 2 ----
me.sor = gkm.sor = akm.sor = ms.sor = lambda *a, **k: True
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
import openpyxl
wo = [openpyxl.load_workbook(x) for x in (BAKIR, yol)]
isa = lambda w, s, c: bool(w[s][c].font.i and w[s][c].font.u)
kontrol("kalın-italik işaret kişiyle birlikte: işaretli kişi aynı, eklenen değil", all(isa(wo[0], s_, "E%d" % r) == isa(wo[1], s_, "E%d" % r) and not isa(wo[1], s_, "F%d" % r)
        for s_, a_ in (("TA1", 6), ("TA-ANOVA", 4), ("HAM VERİLER", 4)) for r in range(a_, a_ + 7)) and isa(wo[1], "TA1", "E8"))
kontrol("ANOVA özetinin alt çizgisi sadece son satırda", [wo[1]["TA-ANOVA"]["B%d" % r].border.bottom.style for r in range(19, 23)] == [None, None, None, "medium"])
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
    p.no.setText(no); p.tarih.setDate(tarih)
    p.tablo.item(0, p.NUMUNE).setText(num)                 # ilk satır hepsine geçer
    for r, v in enumerate(deger):
        p.tablo.item(r, p.OKUNAN).setText(v)
    p._kabul()


gk._kisi_ekle("DK")
from arayuz.geri_kazanim_kisi import KisiOkumaPenceresi
from PySide6.QtCore import QDate
from PySide6.QtGui import QGuiApplication
p = KisiOkumaPenceresi(gk, 3, gk)
p.tablo.item(0, p.NUMUNE).setText("abc")
kontrol("hatalı numune kaydedilemiyor", not p.tamam.isEnabled())
kontrol("pencerede Excel'deki sütunlar: spiked teorik, numune, okunan", [p.tablo.horizontalHeaderItem(c).text() for c in range(5)]
        == ["Okuma", "Spiked teorik (mg/L)", "Numune (mg/L)", "Spiked okunan (mg/L)", "Geri kazanım"] and p.tablo.item(6, p.SPIKE).text() == "1")
pencere_doldur(p, '"DK 26/HS-09"', "0,01", QDate(2026, 1, 15), ["1,01", "0,99", "1,02", "0,98", "1", "1,03", "0,97"])
p2 = KisiOkumaPenceresi(gk, 0, gk); p2.show(); bekle(4); p2.grab().save(os.path.join(G, "gkpencere.png")); p2.close()
gk._degisti(); bekle(); s.kaydet(); bekle(); h = hs(yol); shutil.copy(yol, os.path.join(G, "gk4.xlsx"))
bek_gk = lambda: [(v - gk.kisi[k]["numune"]) / gk.teorik() for a, k in enumerate(gk.analistler) for v in gk._liste(0, a)]
sat = lambda c, o: h.deger("GERİ KAZANIM", "%s%d" % (c, gk.ort + o))
kontrol("geri kazanım 4 kişi", gk.ort == 32 and yakin(sat("F", 5), st.mean(bek_gk())) and sat("G", 2) == 28 and yakin(sat("G", 1), st.stdev(bek_gk())), (gk.ort, sat("F", 5)))
kontrol("geri kazanım 4 kişi: etiket, tarih, numune", h.deger("GERİ KAZANIM", "B25") == "DK\n26/HS-09" and h.deger("GERİ KAZANIM", "E31") == .01
        and h.deger("GERİ KAZANIM", "H25") == (dt.date(2026, 1, 15) - dt.date(1899, 12, 30)).days and h.deger("GERİ KAZANIM", "H26") is None
        and h.deger("GERİ KAZANIM", "E3") == orj.deger("GERİ KAZANIM", "E3") and h.deger("GERİ KAZANIM", "B11") == orj.deger("GERİ KAZANIM", "B11"))
kontrol("bütçe geri kazanımı izliyor", yakin(h.deger("BELİRSİZLİK", "D11"), sat("F", 11)) and yakin(h.deger("BELİRSİZLİK-ÖRN YOK", "D10"), sat("F", 11)))
# satır satır farklı spike ve numune: Excel'e o satıra yazılır, ötekiler değişmez, geri okununca aynı
p = KisiOkumaPenceresi(gk, 3, gk)
p.tablo.item(2, p.SPIKE).setText("2"); p.tablo.item(4, p.NUMUNE).setText("0,07"); p._kabul()
gk._degisti(); bekle(); s.kaydet(); bekle(); h = hs(yol)
kontrol("satıra özel spike ve numune", [h.deger("GERİ KAZANIM", "D%d" % r) for r in range(25, 32)] == [1, 1, 2, 1, 1, 1, 1]
        and [h.deger("GERİ KAZANIM", "E%d" % r) for r in range(25, 32)] == [.01] * 4 + [.07] + [.01] * 2 and yakin(h.deger("GERİ KAZANIM", "G27"), (1.02 - .01) / 2)
        and yakin(gk.gk_oku(3, 1, 4), .93), [h.deger("GERİ KAZANIM", "E%d" % r) for r in range(25, 32)])
sat0 = dict(gk.kisi["DK"]["satir"]); gk.yukle(); bekle()
kontrol("satıra özel değerler geri okundu", gk.kisi["DK"]["satir"] == sat0 == {2: {"spike": 2}, 4: {"numune": .07}} and not gk._farkli, gk.kisi["DK"]["satir"])
QGuiApplication.clipboard().setText("\n".join("1\t0,01\t%s" % v for v in ("1,01", "0,99", "1,02", "0,98", "1", "1,03", "0,97")))
p = KisiOkumaPenceresi(gk, 3, gk); p._yapistir(); p._kabul()
kontrol("Excel'den üç sütun yapıştırıldı", gk.kisi["DK"]["satir"] == {} and gk.kisi["DK"]["numune"] == .01 and gk._liste(0, 3)[6] == .97)
gk._analist_tasi(0, 1); gk._kisi_cikar(3); gk.gun.setValue(5); bekle(); s.kaydet(); bekle(); h = hs(yol); shutil.copy(yol, os.path.join(G, "gk3.xlsx"))
kontrol("sıra değişince numune no'lar kişiyle gidiyor", h.deger("GERİ KAZANIM", "E3") == p0[ilk3[1]]["no"] and h.deger("GERİ KAZANIM", "B4") == ilk3[1]
        and h.deger("GERİ KAZANIM", "B9") == "%s\n%s" % (ilk3[0], p0[ilk3[0]]["no"]) and gk.ort == 19 and yakin(sat("F", 5), st.mean(bek_gk())))
gk._kisi_degistir(ilk3[1], "DK", True)
kontrol("yerine başkası, boşaltarak", gk.kisi["DK"]["no"] == "" and "DK" not in gk.kisi_tarih and gk._kart_durumu(0, 0) == "bos")
s.geri_al(); bekle()
E = {e.tanim["id"]: e for e in s.veri_ekranlari}
loq, ta, tu, gk, hacim, ref, kal, orn, top = (E[x] for x in ("loq", "ta1", "tu", "geri_kazanim", "hacim", "referans", "kalibrasyon", "ornekleme", "toplam"))

# ---- TÜ: 4 kişi, sonra 2 kişi 5 gün, sonra 5 kişi 9 gün ----
kontrol("TÜ okundu", len(tu.analistler) == 3 and tu.tekrar == 7 and tu._sinir(tu.istatistikler[2]) == "< 11", tu._sinir(tu.istatistikler[2]))
for k in ("K4", "K5"):
    personel_ekle(ay, "Kişi " + k, k)


def tu_dene(ad, dosya):
    tu._yeniden_diz(); tu._degisti(); bekle(); s.kaydet(); bekle(); h = hs(yol); shutil.copy(yol, os.path.join(G, dosya)); pk = XlsxPaket(yol)
    n, g = len(tu.analistler), tu.tekrar; N = n * g; o = 6 + N
    x = [[v for a in range(n) for v in tu._liste(sv, a)] for sv in range(3)]
    kontrol(ad + ": aralık son ölçümde bitiyor", [h.formuller[("TÜ", "%s%d" % (c, o + i))] for c in "DEF" for i in range(4)] ==
            ["=%s(%s6:%s%d)" % (f, c, c, o - 1) for c in "DEF" for f in ("AVERAGE", "STDEV", "MIN", "MAX")], h.formuller[("TÜ", "D%d" % o)])
    rsd = (sum((st.stdev(v) / st.mean(v)) ** 2 for v in x) / 3) ** .5
    kontrol(ad + ": sonuçlar", all(yakin(h.deger("TÜ", "%s%d" % (c, o)), st.mean(v)) for c, v in zip("DEF", x)) and yakin(h.deger("TÜ", "D%d" % (o + 28)), rsd)
            and yakin(h.deger("BELİRSİZLİK", "D7"), rsd) and h.deger("TÜ", "D%d" % (o + 20)) == N and h.formuller[("TÜ", "D%d" % (o + 26))] == "=SUM(D%d:F%d)" % (o + 23, o + 23), rsd)
    kontrol(ad + ": yan tablolar yerinde", all(h.deger("TÜ", c) == orj.deger("TÜ", c) for c in ("H7", "I25", "H43", "H57", "J45")))
    ham_c = next(c for c in range(10, 60) if h.deger("HAM VERİLER", "%s2" % yapi.get_column_letter(c)) == "PERSONEL") if hasattr(yapi, "get_column_letter") else tu.tu_kopyalari[1][1]
    from openpyxl.utils import get_column_letter as L
    kop = all(h.deger("TÜ", "%s%d" % (L(2 + c), 6 + i)) == h.deger("HAM VERİLER", "%s%d" % (L(ham_c + c), 3 + i)) == h.deger("TÜ-ANOVA", "%s%d" % (L(2 + c), 3 + i))
              for c in range(5) for i in range(N))
    kontrol(ad + ": HAM VERİLER ve TÜ-ANOVA kopyaları", kop and h.deger("HAM VERİLER", "C4") == h.deger("TA1", "C6"))
    ok = True
    for sv, c in enumerate("IQY"):
        b = yapi.anova_bloklari(pk, "TÜ-ANOVA", c)
        r = tek_etken([tu._liste(sv, a) for a in range(n)])
        ok &= len(b) == 1 and len(b[0]["ozet"]) == n and yakin(h.deger("TÜ-ANOVA", "%s%d" % (L(yapi._ayir(c + "1")[0] + 4), b[0]["ara"])), r["F"])
        ok &= all(h.deger("TÜ-ANOVA", "%s%d" % (L(9 + sv * (n + 1) + a), 3 + i)) == tu._liste(sv, a)[i] for a in range(n) for i in range(g))
    kontrol(ad + ": TÜ-ANOVA", ok)
    k2 = ms.MetotSayfasi(s.metot, ay); y = next(e for e in k2.veri_ekranlari if e.tanim["id"] == "tu")
    kontrol(ad + ": yeniden açılınca aynı", y.analistler == tu.analistler and y.veri == tu.veri and y._uyumlu())


tu._kisi_ekle("K4")
for sv in range(3):
    tu.veri[(sv, 3)] = [round(v * 1.02, 4) for v in tu.veri[(sv, 0)]]
tu.veri[("tarih", 3)] = list(tu.veri[("tarih", 2)])
tu_dene("TÜ 4 kişi 7 gün", "tu47.xlsx")
tu._kisi_cikar(3); tu._kisi_cikar(1); tu.gun.setValue(5); bekle()
tu_dene("TÜ 2 kişi 5 gün", "tu25.xlsx")
tu.gun.setValue(9)
for a, k in enumerate([*tu.analistler, "K3x", "K4", "K5"]):
    if a >= 2:
        tu._kisi_ekle(k)
    for sv in range(3):
        tu.veri[(sv, a)] = [round((.3, 1, 2.5)[sv] * (1 + .01 * ((i * 7 + a * 3) % 5 - 2)), 4) for i in range(9)]
    tu.veri[("tarih", a)] = [dt.date(2026, 1 + a, 1 + i) for i in range(9)]
tu_dene("TÜ 5 kişi 9 gün", "tu59.xlsx")
s._goster(tu); bekle(); s.grab().save(os.path.join(G, "tu59.png"))
tu.veri[(0, 0)][0] = None; tu.sonuclari_yenile()
kontrol("TÜ: eksik değer ortalamaya 0 girmiyor", yakin(s.belgeler["mv"].deger("TÜ", "D%d" % tu.ort), st.mean([v for a in range(5) for v in tu._liste(0, a) if v is not None])))
s.geri_al(); bekle()
E = {e.tanim["id"]: e for e in s.veri_ekranlari}
loq, ta, tu, gk, hacim, ref, kal, orn, top = (E[x] for x in ("loq", "ta1", "tu", "geri_kazanim", "hacim", "referans", "kalibrasyon", "ornekleme", "toplam"))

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
        and s2.veri_ekranlari[4].kisi == gk.kisi)
kontrol("yeniden açılınca aynı", s2.veri_ekranlari[2].analistler == ta.analistler and s2.veri_ekranlari[2].veri == ta.veri)

# ---- ölçümler boşaltılarak ----
b = ac("Bakır boş", True)
resim(b, "bos")
h = hs(b.metot.sablon_yolu("mv"))
kontrol("boş: formüller aynı (düzeltme açılırken yapılır)", h.formuller == orj.formuller and b.belgeler["mv"].hesap.formuller == BEKLENEN)
kisiler = {v for k, v in orj.sabitler.items() if k[0] == "LOQ" and k[1][0] == "G" and isinstance(v, str) and len(v) <= 4}
kisiler |= {v for k, v in orj.sabitler.items() if k[0].startswith("havuz") and k[1][0] in "AC" and k[1][1:].isdigit() and 6 <= int(k[1][1:]) <= 13}
kal = [k for k, v in h.sabitler.items() if isinstance(v, str) and (v in kisiler or re.search(r"\d\.\d\d\.20\d\d|HS-\d", v))]
kontrol("boş: kişi, tarih, numune, tesis adı kalmadı", not kal, kal)
kontrol("boş: ölçüm kalmadı", not [k for k in h.sabitler if k[0] in ("HAM VERİLER", "TA-ANOVA") and isinstance(h.sabitler[k], (int, float))]
        and all(h.sabitler.get(k) is None for k in [("TÜ", "D6"), ("TÜ", "F26"), ("GERİ KAZANIM", "F24"), ("KAL. BEL.", "C5"), ("LOQ", "D5"), ("TA1", "K12")]))
kontrol("boş: sınırlar duruyor", h.deger("TA1", "C18") == 2.02 and h.deger("TÜ", "D32") == 2.734 and h.deger("TÜ", "D47") == 21 and h.deger("hacim belirsizliği", "D5") == 250)
B = {e.tanim["id"]: e for e in b.veri_ekranlari}
kontrol("boş: adımlar boş", {k: e.durum()[0] for k, e in B.items()} == {"loq": "bos", "loq_dogrulama": "bos", "ta1": "bos", "tu": "bos", "geri_kazanim": "bos", "hacim": "uygun",
        "referans": "uygun", "kalibrasyon": "eksik", "ornekleme": "bos", "toplam": B["toplam"].durum()[0]} and B["ta1"].analistler == B["tu"].analistler == B["geri_kazanim"].analistler == [], [e.durum() for e in b.veri_ekranlari])
B["ta1"]._analist_ekle("DK"); B["ta1"]._analist_ekle(ilk3[0]); bekle()
kontrol("boş: eklenen kişi TÜ ve geri kazanıma da geldi", B["tu"].analistler == B["geri_kazanim"].analistler == ["DK", ilk3[0]])
b.kaydet(); bekle(); resim(b, "yeni")
hb = hs(b.belgeler["mv"].calisma_dosyasi_yolu())
kontrol("boş: iki kişiyle kaydedildi", hb.deger("GERİ KAZANIM", "B4") == "DK" and hb.deger("TA1", "C5") == "DK" and hb.deger("GERİ KAZANIM", "E18") == "ORT")

kontrol("asıl Excel hiç değişmedi", open(BAKIR, "rb").read() == ham)
kontrol("beklenmeyen hata yok", not hatalar)
print("\nSONUÇ:", "hepsi tamam" if all(sonuc) else "%d HATA" % sonuc.count(False))
print("ekranlar:", G)
