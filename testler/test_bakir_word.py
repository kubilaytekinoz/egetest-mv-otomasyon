# -*- coding: utf-8 -*-
# Havuz suyu bakır Word raporu.  MV_BAKIR, MV_BAKIR_KK, MV_BAKIR_WORD (gerekirse MV_BAKIR_KK_SIFRE, MV_BAKIR_WORD_SIFRE) ile  python testler/test_bakir_word.py
import os, re, sys, tempfile, time
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
G = os.environ.get("MV_CIKTI") or tempfile.mkdtemp()
os.environ["EGETEST_MV_VERI"] = os.path.join(tempfile.mkdtemp(), "veri")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from PySide6.QtWidgets import QApplication
from arayuz import word_ekrani as we, metot_sayfasi as ms
from arayuz.parcalar import fontlari_yukle
from arayuz.stil import QSS
from cekirdek import metotlar as M, rapor
from cekirdek.ayarlar import Ayarlar
from cekirdek.personel import personel_ekle
from motor import word_bakir as wb, word_rapor as wr
from motor.word_guncelle import WordPaket, metin, w as W

BAKIR, KK, WORD = os.environ["MV_BAKIR"], os.environ["MV_BAKIR_KK"], os.environ["MV_BAKIR_WORD"]
KS, WS = os.environ.get("MV_BAKIR_KK_SIFRE"), os.environ.get("MV_BAKIR_WORD_SIFRE")
app = QApplication([]); app.setStyle("Fusion"); fontlari_yukle(); app.setStyleSheet(QSS)
sonuc, hatalar, uyarilar = [], [], []
sys.excepthook = lambda *a: (hatalar.append(a), sys.__excepthook__(*a))
we.uyar = lambda _u, b, m: uyarilar.append((b, m))
we.sor = ms.sor = lambda *a, **k: True


def kontrol(ad, ok, ek=""):
    sonuc.append(bool(ok)); print("TAMAM" if ok else "HATA ", ad, ek)


def bekle(n=8):
    for _ in range(n):
        app.processEvents(); time.sleep(.03)


ac = lambda y: WordPaket(y, [WS] if WS else None)


def tablo(wd, kod):
    for t in wd.govde.iter(W + "tbl"):
        if wb._kod(t) == kod:
            return [[metin(c) for c in r.findall(W + "tc")] for r in t.findall(W + "tr")]


ay = Ayarlar(); ay["kayit_klasoru"] = os.path.join(G, "kayit")
ham = open(WORD, "rb").read()
m = M.metot_olustur("Bakır", None, "Su")
m.sablon_yukle("mv", BAKIR); m.sablon_yukle("kk", KK, KS); m.sablon_yukle("word", WORD, WS)
s = ms.MetotSayfasi(m, ay); s.resize(1366, 860); s.show(); bekle()
E = {x.tanim["id"]: x for x in s.veri_ekranlari}
e = E["word"]
s._goster(e); bekle()
kontrol("ekran açıldı", e._son_no == "06" and e.no.text() == "07" and e.durum()[0] == "bos" and not s.degisiklik_var, e.durum())
e.hazirla(); bekle(); s.grab().save(os.path.join(G, "word.png"))
yol = rapor.rapor_yolu(m, ay)
kontrol("rapor hazırlandı", os.path.exists(yol) and not uyarilar and e.durum()[0] == "uygun", uyarilar)
o = e._son_ozet
kontrol("bütün yerler bulundu", not o["bulunamayan"] and len(o["tablolar"]) == 19 and o["icindekiler"] == 31, (o["bulunamayan"], o["uyarilar"]))
kontrol("metinde sadece TU RSDPOOL değişti", [d[1:] for d in o["degisen"]] == [("0,058", "0,050")], o["degisen"])
wd = ac(yol)
kontrol("tablo değerleri", tablo(wd, "tu")[-1][2] == "0,050" and tablo(wd, "ta1")[-2][1] == "0,040" and tablo(wd, "loq")[-1][2] == "0,06096"
        and tablo(wd, "bel")[-1][2] == "0,14" and tablo(wd, "kal")[-1][-1] == "0,0216", (tablo(wd, "tu")[-1], tablo(wd, "bel")[-1], tablo(wd, "kal")[-1]))
kontrol("tablolar gerçek, grafikler Word grafiği", len([k for k in wd.parcalar if re.match(r"word/charts/chart\d+\.xml$", k)]) == 4)
bir = re.sub(rb"<w:t[^>]*></w:t>|<w:t[^>]*/>", b"", wd.parcalar["word/document.xml"])
e.hazirla(); bekle(); wd = ac(yol)
kontrol("ikinci kez aynı sonuç, grafik çoğalmadı", re.sub(rb"<w:t[^>]*></w:t>|<w:t[^>]*/>", b"", wd.parcalar["word/document.xml"]) == bir
        and len([k for k in wd.parcalar if re.match(r"word/charts/chart\d+\.xml$", k)]) == 4)

# ---- dördüncü analist ve yeni revizyon ----
personel_ekle(ay, "Deniz Bir", "DB")
for k in ("ta1", "tu", "geri_kazanim"):
    x = E[k]; x._kisi_ekle("DB"); n = len(x.analistler) - 1
    for q in [q for q in x.veri if q[1] == n]:
        x.veri[q] = list(x.veri[(q[0], 0)])
    if k == "geri_kazanim":
        x.kisi["DB"].update(no="26/YENI-1", numune=0, yazi="0")
    x._yeniden_diz(); x._degisti()
bekle(); s.kaydet(); bekle()
kontrol("Excel değişince rapor eski görünüyor", e.durum()[0] == "eksik", e.durum())
s._goster(e); e.yeni.setChecked(True); bekle(); e.kutular["DB"].setChecked(True); e.sayfa_no.setText("05-17")
kontrol("açıklama önerildi", "Deniz BİR" in e.neden.toPlainText(), e.neden.toPlainText())
e.hazirla(); bekle(); wd = ac(yol); o = e._son_ozet
r = wr.revizyonlar(wd)[-1]
kontrol("revizyon 07 eklendi", r[0] == "07" and r[1] == "05-17" and any("07" in metin(wd.x(k)) and r[2] in metin(wd.x(k)) for k in wd.parcalar if re.match(r"word/header\d+\.xml", k)), (r, uyarilar))
kontrol("dört kişilik tablolar", len(tablo(wd, "ta1")[2]) == 13 and any("DB" in c for sat in tablo(wd, "tu") for c in sat) and any("26/YENI-1" in c for sat in tablo(wd, "gk") for c in sat))
kontrol("operatör sayısı 4", sum(d[2] == "4" for d in o["degisen"]) == 2, o["degisen"])
kontrol("anlatımda olmayan numune uyarıldı", any("26/YENI-1" in u for u in o["uyarilar"]), o["uyarilar"])
kat = [metin(p) for p in wd.govde.iter(W + "p") if re.search(r"\(OPERATÖR \d\)", metin(p))]
kontrol("katılanlar", len(kat) == 4 and kat[3] == "DENİZ BİR (OPERATÖR 4)", len(kat))
wd.sifre = None; wd.kaydet(os.path.join(G, "dort.docx"))
e._don(); bekle()
kontrol("önceki hale döndü", wr.revizyonlar(ac(yol))[-1][0] == "06")
kontrol("asıl Word değişmedi", open(WORD, "rb").read() == ham)
kontrol("beklenmeyen hata yok", not hatalar)
print("\nSONUÇ:", "hepsi tamam" if all(sonuc) else "%d HATA" % sonuc.count(False)); print("ekranlar:", G)
