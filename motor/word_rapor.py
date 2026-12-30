# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# WORD RAPORU
# Laboratuvarın Word raporunu, Excel'deki güncel değerlerle yeniler:
#   1) Excel'den resim olarak yapıştırılmış tabloların yerine aynı görünümde gerçek Word tablosu koyar
#   2) belirsizlik grafiklerini ve kalite kontrol grafiğini Word grafiği olarak yeniler
#   3) metindeki sayıları (LOQ, RSDPOOL, operatör ve paralel sayısı), çalışmaya katılanları yazar
#   4) istenirse yeni revizyon satırı ekler, sayfa üstündeki revizyon no ve tarihi değiştirir
#   5) son revizyonda değişenleri kalın + italik + altı çizili işaretler
#   6) İçindekiler'deki sayfa numaralarını başlıklara bağlar (Word kendisi sayar)
# Hangi tablo nereye: başlıklara bakılır (7.1 LOQ, 7.2.1 Tekrarlanabilirlik ...). Bizim koyduğumuz tabloların
# "başlık" özelliğinde EMV yazar; rapor ikinci kez yenilenince yine onlar bulunur.
# ---------------------------------------------------------------------------
import copy
import difflib
import io
import re

import openpyxl
from lxml import etree
from openpyxl.utils import get_column_letter as harf

from . import word_tablo as wt
from .word_guncelle import WordPaket, metin, paragraf_metni_yaz, paragraf_aralik_degistir, grafik_onbellek_guncelle, tr_sayi, w
from .xlsx_paket import XlsxPaket

WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
CNS, RNS = C[1:-1], R[1:-1]
IMZA = "EMV "                       # bizim tabloların tanıtım yazısı bununla başlar

_BUYUK = str.maketrans({"i": "İ", "ı": "I"})


def sade(t):
    """'7.1.1. LOQ TEYİT ÖLÇÜMLERİ' -> 'LOQTEYİTÖLÇÜMLERİ'  (başlık karşılaştırmak için)"""
    t = re.sub(r"[\W_]+", "", t.translate(_BUYUK).upper())
    return re.sub(r"^\d+", "", t)


# Bölümler sırayla aranır: (kod, başlık bu mu?)
BOLUMLER = [
    ("loq", lambda s: s.endswith("TAYİNÖLÇÜMLİMİTİ") or s.endswith("TAYİNVEÖLÇÜMLİMİTİ") or s.endswith("ÖLÇÜMLİMİTİ")),
    ("teyit", lambda s: s.startswith("LOQTEYİT")),
    ("ara", lambda s: s == "RAPORLAMALİMİTİ"),
    ("ta", lambda s: s in ("TEKRARLANABİLİRLİK", "TEKRARLANABİLİRLİKTA")),
    ("tu", lambda s: s.startswith("ARAKESİNLİK") or s == "TEKRARÜRETİLEBİLİRLİK"),
    ("dogruluk", lambda s: s == "DOĞRULUK"),
    ("gk", lambda s: s == "GERİKAZANIM"),
    ("kk", lambda s: s.startswith("KALİTEKONTROLÇALIŞMA")),
    ("bilesen", lambda s: s == "BELİRSİZLİKBİLEŞENLERİ"),
    ("hacim", lambda s: s.startswith("HACİMVECİHAZBELİRSİZLİĞİ") or s == "HACİMBELİRSİZLİĞİ"),
    ("orn", lambda s: s.startswith("ÖRNEKLEMEDENGELENBELİRSİZLİK")),
    ("toplam", lambda s: s == "TOPLAMBELİRSİZLİK"),
    ("son", lambda s: s == "RAPORLAMA"),
]
TABLO_ADLARI = {
    "loq": "LOQ tayini", "teyit": "LOQ teyit", "dogrulama": "LOQ doğrulaması", "ta1": "Tekrarlanabilirlik (TA1)",
    "ta_anova": "TA-ANOVA", "tu": "Tekrarüretilebilirlik (TÜ)", "tu_anova": "TÜ-ANOVA", "gk": "Geri kazanım",
    "kk": "Kalite kontrol kartı", "kk_grafik": "Kalite kontrol grafiği", "hacim": "Hacim ve cihaz belirsizliği",
    "orn": "Örnekleme belirsizliği", "orn_bel": "Toplam belirsizlik (örnekleme dahil)", "bel": "Toplam belirsizlik (analiz)",
}


# ---------------------------------------------------------------------------
# Excel'den: hangi alan, kaç analist, hangi değer
# ---------------------------------------------------------------------------
class Veri:
    def __init__(self, mv_bytes, kk_bytes=None):
        self.g = wt.ExcelGorunum(mv_bytes)
        self.mv = XlsxPaket.bytes_ile(mv_bytes)
        self.kk = wt.ExcelGorunum(kk_bytes) if kk_bytes else None
        self.kk_bytes = kk_bytes
        self._oku()

    def satir(self, sayfa, sutun, yazi, ilk=1):
        """Sütunda yazısı 'yazi' olan ilk satır"""
        for r in range(ilk, min(self.g.wb[sayfa].max_row, 400) + 1):
            if str(self.g.deger(sayfa, "%s%d" % (sutun, r)) or "").strip() == yazi:
                return r
        raise ValueError("%s sayfasında '%s' satırı bulunamadı." % (sayfa, yazi))

    def _oku(self):
        d = lambda s, ref: self.g.deger(s, ref)
        # TA1: 3. satırdaki derişim grupları, 5. satırdaki analistler
        s = self.g.wb["TA1"]
        genis = {(m.min_row, m.min_col): m.max_col - m.min_col + 1 for m in s.merged_cells.ranges}
        self.ta_grup, c = [], 2
        for _ in range(3):
            n = genis.get((3, c), 1)
            self.ta_grup.append(list(range(c, c + n)))
            c += n
        self.derisimler = [str(d("TA1", "%s3" % harf(k[0])) or "").strip() for k in self.ta_grup]
        self.ta_son = self.satir("TA1", "A", "TU RSDPOOL")
        ort = self.satir("TA1", "A", "ORT")
        self.ta_analist = [str(d("TA1", "%s5" % harf(c)) or "").strip() for c in self.ta_grup[0]]
        self.ta_tekrar = [sum(isinstance(d("TA1", "%s%d" % (harf(c), r)), (int, float)) for r in range(6, ort)) for g in self.ta_grup for c in g]
        self.ta_rsdpool = d("TA1", "B%d" % self.ta_son)
        # TÜ
        self.tu_ort, self.tu_son = self.satir("TÜ", "B", "ORT"), self.satir("TÜ", "B", "TU RSDPOOL")
        self.tu_satir = {}
        for r in range(4, self.tu_ort):
            self.tu_satir.setdefault(str(d("TÜ", "A%d" % r) or "").strip(), []).append(r)
        self.tu_rsdpool = d("TÜ", "C%d" % self.tu_son)
        # Geri kazanım: analist blokları (B sütununda birleşik)
        s = self.g.wb["GERİ KAZANIM"]
        self.gk_ort, self.gk_son = self.satir("GERİ KAZANIM", "F", "ORT"), self.satir("GERİ KAZANIM", "F", "Relatif belirsizlik")
        dikey = {m.min_row: m.max_row for m in s.merged_cells.ranges if m.min_col == 2 == m.max_col}
        self.gk_blok, r = [], 4
        while r < self.gk_ort:
            son = min(dikey.get(r, r), self.gk_ort - 1)
            self.gk_blok.append((str(d("GERİ KAZANIM", "B%d" % r) or "").split("/")[0].strip(), r, son))
            r = son + 1
        self.orn_ort = self.satir("atıksu-örneklemeden gelen", "I", "ORTALAMA")
        self.loq = d("loq", "D17")
        # Kart: ilk değerlerin son satırı D9'daki formülden (=AVERAGE(B9:B29))
        self.kk_son = None
        if self.kk:
            f = openpyxl.load_workbook(io.BytesIO(self.kk_bytes))["veriler"]["D9"].value
            m = re.search(r"B\$?9:\$?B\$?(\d+)", str(f).upper())
            dolu = [r for r in range(9, 90) if self.kk.deger("veriler", "B%d" % r) is not None]
            if dolu:
                self.kk_son = min(int(m.group(1)) if m else 89, max(dolu))

    def eksikler(self):
        """Rapora girecek ama Excel'de henüz boş olan değerler"""
        e = [ad for ad, v in (("LOQ", self.loq), ("TA1 RSDPOOL", self.ta_rsdpool), ("TÜ RSDPOOL", self.tu_rsdpool),
                              ("Geri kazanım", self.g.deger("GERİ KAZANIM", "H%d" % self.gk_son)),
                              ("Toplam belirsizlik", self.g.deger("BELİRSİZLİK", "D11")),
                              ("Örnekleme dahil belirsizlik", self.g.deger("ÖRN.BELİRSİZLİK", "D12")))
             if not isinstance(v, (int, float)) or v == 0]
        return e

    def analistler(self):
        return [a for a in self.ta_analist if a]

    def isaretli_analistler(self):
        """Excel'de kalın+italik+altı çizili yazılmış (son revizyonda eklenen) analistler"""
        return [a for a, rs in self.tu_satir.items() if a and self.g.isaretli("TÜ", "A%d" % rs[0])]

    def ornekleme_isaretli(self):
        return self.g.isaretli("atıksu-örneklemeden gelen", "A6")

    def anova(self, sayfa):
        """[(ilk satır, son satır, son sütun)]: her derişimin ANOVA bloğu"""
        s, out, ilk = self.g.wb[sayfa], [], None
        for r in range(1, s.max_row + 1):
            t = str(s.cell(r, 2).value or "").strip()
            if t.startswith("Anova"):
                ilk = r
            elif t == "Toplam" and ilk:
                out.append((ilk, r, 8))
                ilk = None
        return out

    def uygunsuzlar(self):
        """Excel'de UYGUN DEĞİL çıkan ya da ANOVA'da F ölçütünü aşan yerler; rapor metni 'uygun' dediği için uyarılır."""
        out = []
        for sayfa, ad in (("loq doğrulaması", "LOQ doğrulaması"), ("TA1", "TA1"), ("TÜ", "TÜ")):
            if any("DEĞİL" in str(h.value or "").upper() for sat in self.g.wb[sayfa].iter_rows(max_row=60, max_col=60) for h in sat):
                out.append("%s sonuçlarında UYGUN DEĞİL var; rapordaki 'uygun' cümlelerine bakın." % ad)
        for sayfa in ("TA-ANOVA", "TÜ-ANOVA"):
            for i, (a, b, _c) in enumerate(self.anova(sayfa)):
                for r in range(a, b):
                    if str(self.g.deger(sayfa, "B%d" % r) or "").strip() == "Gruplar Arasında":
                        f, o = self.g.deger(sayfa, "F%d" % r), self.g.deger(sayfa, "H%d" % r)
                        if isinstance(f, (int, float)) and isinstance(o, (int, float)) and f > o:
                            out.append("%s %s: F, F ölçütünden büyük; rapordaki ANOVA cümlesine bakın." % (sayfa, self.derisimler[i] if i < 3 else ""))
        return out


ISARET_SAYFALARI = ("TÜ", "atıksu-örneklemeden gelen")          # varsayilan_isaret bunlara bakar


def varsayilan_isaret(g):
    """Excel'de işaretli (kalın, italik, altı çizili) analistler ve örnekleme"""
    s = g.wb["TÜ"]
    return ({str(s.cell(i, 1).value).strip() for i in range(4, 80) if s.cell(i, 1).value and g.isaretli("TÜ", "A%d" % i)},
            g.isaretli("atıksu-örneklemeden gelen", "A6"))


# ---------------------------------------------------------------------------
# Word'deki yerler
# ---------------------------------------------------------------------------
def _resim_mi(e):
    return e.tag == WP + "inline" and b"drawingml/2006/picture" in etree.tostring(e)


def _grafik_mi(e):
    return e.tag == WP + "inline" and e.find(".//" + C + "chart") is not None


def _bizim(e):
    k = e.find(w + "tblPr/" + w + "tblCaption") if e.tag == w + "tbl" else None
    return k is not None and (k.get(w + "val") or "").startswith(IMZA)


def bolum_yerleri(wd):
    """{'loq': [eleman, ...], ...}: her bölümdeki resimler, grafikler ve bizim tablolar, sırasıyla"""
    yer, su_an, k = {}, None, -1
    basliklar = {}
    for e in wd.govde:
        if e.tag == w + "p":
            t = metin(e)
            if t.strip() and len(t) < 90:
                s = sade(t)
                st = e.find(w + "pPr/" + w + "pStyle")
                liste = st is not None and "List" in (st.get(w + "val") or "")
                for i in range(k + 1, len(BOLUMLER)):
                    if BOLUMLER[i][1](s) and not (liste and (i > k + 1 or BOLUMLER[i][0] in ("hacim", "orn"))):
                        k, su_an = i, BOLUMLER[i][0]
                        basliklar[su_an] = e
                        break
        if su_an:
            for x in e.iter(WP + "inline", w + "tbl"):
                if _resim_mi(x) or _grafik_mi(x) or _bizim(x):
                    yer.setdefault(su_an, []).append(x)
    return yer, basliklar


def tablo_yerleri(wd):
    """{'loq': eleman, 'ta_anova': [3 eleman] ...} ve bulunamayanların adları"""
    b, _ = bolum_yerleri(wd)
    out = {}

    def al(kod, liste, i):
        if -len(liste) <= i < len(liste):
            out[kod] = liste[i]
    al("loq", b.get("loq", []), 0)
    al("teyit", b.get("teyit", []), 0)
    al("dogrulama", b.get("teyit", []), 1)
    for bol, t, a in (("ta", "ta1", "ta_anova"), ("tu", "tu", "tu_anova")):
        l = b.get(bol, [])
        al(t, l, 0)
        if len(l) >= 4:
            out[a] = l[-3:]
    al("gk", b.get("gk", []), 0)
    al("kk", [x for x in b.get("kk", []) if not _grafik_mi(x)], 0)
    al("kk_grafik", [x for x in b.get("kk", []) if _grafik_mi(x)], 0)
    al("hacim", b.get("hacim", []), 0)
    al("orn", b.get("orn", []), 0)
    l = b.get("toplam", [])
    if len(l) == 4:
        out["orn_bel"], out["orn_grafik"], out["bel"], out["bel_grafik"] = l
    return out, [ad for kod, ad in TABLO_ADLARI.items() if kod not in out]


def _olcu(e):
    """Yerdeki resmin ya da daha önce koyduğumuz tablonun ölçüsü: (genişlik cm, yükseklik cm)"""
    if e.tag == w + "tbl":
        m = re.search(r"([\d.]+)x([\d.]+)", e.find(w + "tblPr/" + w + "tblCaption").get(w + "val"))
        return float(m.group(1)), float(m.group(2))
    x = e.find(WP + "extent")
    return round(int(x.get("cx")) / 360000, 2), round(int(x.get("cy")) / 360000, 2)


def _paragraf(e):
    while e.tag != w + "p":
        e = e.getparent()
    return e


def _yere_koy(yer, tablo):
    """Resmin (ya da eski tablomuzun) yerine tabloyu koyar. Arkasında ince bir boş satır kalır;
    Word, arada paragraf olmayan iki tabloyu birleştiriyor."""
    if yer.tag == w + "tbl":
        yer.getparent().replace(yer, tablo)
        return
    p = _paragraf(yer)
    once = p.getprevious()
    while once is not None and once.tag not in (w + "p", w + "tbl"):      # aradaki yer imi tabloları ayırmaz
        once = once.getprevious()
    if once is not None and once.tag == w + "tbl":
        p.addprevious(wt.el("p", [wt.el("pPr", [wt.el("spacing", before=0, after=0, line=200, lineRule="exact")])]))
    p.addprevious(tablo)
    for r in list(p.iter(w + "r")):
        if r.find(".//" + WP + "inline") is yer:
            r.getparent().remove(r)
    if not metin(p).strip():
        for x in list(p):
            if x.tag != w + "pPr":
                p.remove(x)
        pp = p.find(w + "pPr")
        if pp is None:
            pp = wt.el("pPr")
            p.insert(0, pp)
        for ad in ("spacing", "rPr", "ind"):
            for x in pp.findall(w + ad):
                pp.remove(x)
        ara = wt.el("spacing", before=0, after=0, line=200, lineRule="exact")
        once = [x for x in pp if x.tag[len(w):] in ("pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
                                                   "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens")]
        pp.insert(len(once), ara)
        pp.append(wt.el("rPr", [wt.el("sz", val=12), wt.el("szCs", val=12)]))


# ---------------------------------------------------------------------------
# İşaretler (kalın + italik + altı çizili = son revizyonda değişti)
# ---------------------------------------------------------------------------
def _acik(rp, ad):
    x = rp.find(w + ad) if rp is not None else None
    return x is not None and x.get(w + "val") not in ("0", "false", "none")


def _isaretli_run(r):
    rp = r.find(w + "rPr")
    return _acik(rp, "i") and _acik(rp, "u")


def _ozellik(rp, ad, ac):
    for x in rp.findall(w + ad):
        rp.remove(x)
    if not ac:
        return
    sira = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss",
            "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs",
            "highlight", "u"]
    x = wt.el(ad, val="single") if ad == "u" else wt.el(ad)
    n = sum(1 for y in rp if isinstance(y.tag, str) and y.tag[len(w):] in sira[:sira.index(ad)])
    rp.insert(n, x)


def isaretle(r, ac, kalin=None):
    """Run'a işareti koyar ya da kaldırır. kalin: işaret kalkınca kalın kalsın mı"""
    rp = r.find(w + "rPr")
    if rp is None:
        rp = wt.el("rPr")
        r.insert(0, rp)
    for ad in ("i", "iCs", "u"):
        _ozellik(rp, ad, ac)
    k = True if ac else kalin
    if k is not None:
        for ad in ("b", "bCs"):
            _ozellik(rp, ad, k)


def eski_isaretleri_kaldir(wd):
    """Metindeki eski revizyon işaretlerini kaldırır. Döner: kaç yerde kaldırıldı"""
    n = 0
    for p in wd.govde.iter(w + "p"):
        if any(_bizim(a) for a in p.iterancestors(w + "tbl")):
            continue
        rs = [r for r in p.iter(w + "r") if metin(r)]
        isaretli = [r for r in rs if _isaretli_run(r)]
        if not isaretli:
            continue
        duz = [r for r in rs if r not in isaretli and metin(r).strip()]
        for r in isaretli:
            # cümle içindeki işaretli kelime çevresi gibi olur; bütün satır işaretliyse (başlık) kalın kalır
            isaretle(r, False, _acik(duz[0].find(w + "rPr"), "b") if duz else None)
        n += 1
        pr = p.find(w + "pPr/" + w + "rPr")
        if pr is not None:
            for ad in ("i", "iCs", "u"):
                _ozellik(pr, ad, False)
    return n


def _run_bol(p, konum):
    """Paragrafı düz metindeki konumdan ikiye bölünebilir yapar: o konumda bir run sınırı oluşturur."""
    n = 0
    for r in p.iter(w + "r"):
        t = r.findall(w + "t")
        u = sum(len(x.text or "") for x in t)
        if n < konum < n + u and len(t) == 1:
            y = copy.deepcopy(r)
            for x in list(y):
                if x.tag not in (w + "rPr", w + "t"):
                    y.remove(x)
            s = t[0].text
            for x, m in ((t[0], s[:konum - n]), (y.find(w + "t"), s[konum - n:])):
                x.text = m
                x.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            r.addnext(y)
            return
        n += u


def aralik_yaz(p, bas, son, yeni, isaret):
    """Metnin [bas, son) aralığını değiştirir. isaret True ise değişen yer işaretlenir."""
    _run_bol(p, son)
    _run_bol(p, bas)
    paragraf_aralik_degistir(p, bas, son, yeni)
    if isaret:
        n = 0
        for r in p.iter(w + "r"):
            u = len(metin(r))
            if u and bas <= n < bas + len(yeni):
                isaretle(r, True)
            n += u


# ---------------------------------------------------------------------------
# Tablolar
# ---------------------------------------------------------------------------
def tablolari_yaz(wd, v, isaretli, ornekleme_isaretli, isaretleri_sil):
    """isaretli: işaretlenecek analistlerin kısaltmaları. Döner: (yazılan kodlar, bulunamayan adlar)"""
    yer, yok = tablo_yerleri(wd)
    g, yazilan = v.g, []

    def koy(kod, e, gor, sayfa, alan, **k):
        gen, yuk = _olcu(e)
        if e.tag != w + "tbl":
            ind = _paragraf(e).find(w + "pPr/" + w + "ind")
            k["girinti"] = max(-200, int(ind.get(w + "left") or 0)) if ind is not None else 0
        else:
            x = e.find(w + "tblPr/" + w + "tblInd")
            k["girinti"] = int(x.get(w + "w")) - wt.KENAR if x is not None else 0
        kimlik = "%s%s %.2fx%.2f" % (IMZA, kod, gen, yuk)
        _yere_koy(e, wt.tablo_yap(gor, sayfa, alan, min(gen, 16.0), yuk, kimlik, **k))
        yazilan.append(kod)

    def kisi(satirlar, sutunlar, an, kardes_yeri=None):
        """Bir analistin hücreleri: seçildiyse işaretle, seçilmediyse Excel'deki işareti kaldır."""
        for r in satirlar:
            for c in sutunlar:
                isa[(r, c)] = an in isaretli
                if kardes_yeri:
                    kar[(r, c)] = kardes_yeri(r, c)

    # LOQ tayini ve teyit
    for kod, ilk, son in (("loq", 2, 17), ("teyit", 21, 29)):
        if kod in yer:
            isa, kar = {}, {}
            for r in range(ilk + 2, son):
                a = str(g.deger("loq", "G%d" % r) or "").strip()
                if a in isaretli:
                    kisi([r], range(4, 8), a)
            koy(kod, yer[kod], g, "loq", (2, ilk, 7, son), isaret=isa, isaretleri_sil=isaretleri_sil)
    if "dogrulama" in yer:
        koy("dogrulama", yer["dogrulama"], g, "loq doğrulaması", (3, 1, 4, 18), denklem={(12, 3, 14, 3): wt.loq_denklemi()},
            isaretleri_sil=isaretleri_sil)
    # TA1: analist başlığı ve üstündeki tarih
    if "ta1" in yer:
        isa, kar = {}, {}
        duz = next((i for i, c in enumerate(v.ta_grup[0]) if not g.isaretli("TA1", "%s5" % harf(c))), 0)
        for k in v.ta_grup:
            for i, c in enumerate(k):
                kisi((4, 5), [c], v.ta_analist[i], lambda r, c, k=k: (r, k[duz]))
        koy("ta1", yer["ta1"], g, "TA1", (1, 2, v.ta_grup[-1][-1], v.ta_son), isaret=isa, kardes=kar, isaretleri_sil=isaretleri_sil,
            sutun_ayarla=len(v.ta_analist) > 3, en_kucuk=5.5 if len(v.ta_analist) < 4 else 5)
    if "tu" in yer:
        isa, kar = {}, {}
        duz = next((rs[0] for a, rs in v.tu_satir.items() if not g.isaretli("TÜ", "A%d" % rs[0])), 4)
        for a, rs in v.tu_satir.items():
            kisi(rs, (1, 2), a, lambda r, c: (duz, c))
        koy("tu", yer["tu"], g, "TÜ", (1, 2, 5, v.tu_son), isaret=isa, kardes=kar, isaretleri_sil=isaretleri_sil, uzayabilir=True)
    for kod, sayfa in (("ta_anova", "TA-ANOVA"), ("tu_anova", "TÜ-ANOVA")):
        for i, (e, b) in enumerate(zip(yer.get(kod, []), v.anova(sayfa))):
            koy("%s%d" % (kod, i + 1), e, g, sayfa, (2, b[0], b[2], b[1]), isaretleri_sil=isaretleri_sil)
    if "gk" in yer:
        isa, kar = {}, {}
        duz = next((b[1] for b in v.gk_blok if not g.isaretli("GERİ KAZANIM", "C%d" % b[1])), 4)
        for a, r1, r2 in v.gk_blok:
            kisi(range(r1, r2 + 1), range(2, 9), a, lambda r, c: (duz, c))
        koy("gk", yer["gk"], g, "GERİ KAZANIM", (1, 2, 8, v.gk_son), isaret=isa, kardes=kar, isaretleri_sil=isaretleri_sil, uzayabilir=True)
    if "hacim" in yer:
        koy("hacim", yer["hacim"], g, "hacim belirsizliği", (1, 3, 7, 7), isaretleri_sil=isaretleri_sil)
    if "orn" in yer:
        s, isa = "atıksu-örneklemeden gelen", {}
        for r in range(6, v.orn_ort):
            isa[(r, 1)] = ornekleme_isaretli
        # 13 sütun: resimde yazılar 4 puntoya iniyordu; dar sütunlara yer açılır, uzun adresler alt satıra iner
        koy("orn", yer["orn"], g, s, (1, 1, 13, v.orn_ort + 11), isaret=isa, isaretleri_sil=not ornekleme_isaretli,
            sutun_ayarla=True)
    for kod, sayfa, son in (("orn_bel", "ÖRN.BELİRSİZLİK", 13), ("bel", "BELİRSİZLİK", 12)):
        if kod in yer:
            koy(kod, yer[kod], g, sayfa, (1, 3, 5, son), isaretleri_sil=isaretleri_sil)
    for kod, sayfa in (("orn_grafik", "ÖRN.BELİRSİZLİK"), ("bel_grafik", "BELİRSİZLİK")):
        if kod in yer:
            belirsizlik_grafigi(wd, v, yer[kod], sayfa)
    # Kalite kontrol kartı: ilk (validasyondan gelen) değerler
    if v.kk_son:
        if "kk" in yer:
            isa, kar = {}, {}
            kg = v.kk
            duz = next((r for r in range(9, v.kk_son + 1) if not kg.isaretli("veriler", "L%d" % r)), 9)
            for r in range(9, v.kk_son + 1):
                kisi([r], (2, 12, 13), str(kg.deger("veriler", "L%d" % r) or "").strip(), lambda r, c: (duz, c))
            koy("kk", yer["kk"], kg, "veriler", (1, 7, 14, v.kk_son), isaret=isa, kardes=kar, isaretleri_sil=isaretleri_sil,
                klavuz=False, uzayabilir=True)
        if "kk_grafik" in yer:
            kk_grafigi(wd, v, yer["kk_grafik"])
            yazilan.append("kk_grafik")
    return yazilan, yok


# ---------------------------------------------------------------------------
# Grafikler
# ---------------------------------------------------------------------------
def _grafik_parcasi(wd, e):
    return wd.rel_bul(e.find(".//" + C + "chart").get(R + "id"))


def _grafik_ici_excel(wd, parca, veri):
    """Grafiğe çift tıklanınca açılan küçük Excel"""
    kok = wd.x(parca)
    dis = kok.find(C + "externalData")
    hedef = wd.rel_bul(dis.get(R + "id"), parca) if dis is not None else None
    if hedef and hedef in wd.parcalar:
        wd.parcalar[hedef] = veri
        return
    n = 1
    while "word/embeddings/grafik%d.xlsx" % n in wd.parcalar:
        n += 1
    ad = "word/embeddings/grafik%d.xlsx" % n
    wd.parcalar[ad] = veri
    wd.tur_yaz("xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", uzanti=True)
    kimlik = wd.rel_ekle("package", "../embeddings/grafik%d.xlsx" % n, parca)
    if dis is None:
        dis = etree.Element(C + "externalData")
        once = kok.find(C + "userShapes")
        if once is not None:
            once.addprevious(dis)
        else:
            kok.append(dis)
        etree.SubElement(dis, C + "autoUpdate", val="0")
    dis.set(R + "id", kimlik)


def grafigi_koy(wd, e, kaynak, ic_excel):
    """kaynak: Excel'den alınan grafik (XML). e bir grafikse yenilenir, resimse yerine grafik gelir."""
    for x in kaynak.findall(C + "externalData") + kaynak.findall(C + "printSettings") + list(kaynak.iter(C + "extLst")):
        x.getparent().remove(x)              # Excel'deki sayfaya ait ek bilgiler Word'de işe yaramaz
    if _grafik_mi(e):
        parca = _grafik_parcasi(wd, e)
        dis = wd.x(parca).find(C + "externalData")
        if dis is not None:
            kaynak.append(copy.deepcopy(dis))
        wd.agac[parca] = kaynak
    else:
        i = 1
        while "word/charts/chart%d.xml" % i in wd.parcalar:
            i += 1
        parca = "word/charts/chart%d.xml" % i
        wd.parcalar[parca] = b""
        wd.agac[parca] = kaynak
        wd.tur_yaz(parca, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml")
        kimlik = wd.rel_ekle("chart", "charts/chart%d.xml" % i)
        gd = e.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}graphicData")
        for x in list(gd):
            gd.remove(x)
        gd.set("uri", CNS)
        ch = etree.SubElement(gd, C + "chart", nsmap={"c": CNS, "r": RNS})
        ch.set(R + "id", kimlik)
        kilit = e.find(WP + "cNvGraphicFramePr")
        for x in list(kilit) if kilit is not None else []:
            kilit.remove(x)
    _grafik_ici_excel(wd, parca, ic_excel)


def belirsizlik_grafigi(wd, v, e, sayfa):
    """Excel'deki çubuk grafiği, Word'ün kendi grafiği olarak yerine koyar."""
    kaynak = None
    for ad in v.mv.parcalar:
        if re.match(r"xl/charts/chart\d+\.xml$", ad):
            k = etree.fromstring(v.mv.parcalar[ad])
            f = k.find(".//" + C + "ser/" + C + "val//" + C + "f")
            if f is not None and f.text.lstrip("(").split("!")[0].strip("'") == sayfa:
                kaynak = k
    if kaynak is None:
        return
    # veriler: grafiğin baktığı hücreler tek sütunda toplanır (küçük Excel'de A: ad, B: değer)
    ser = kaynak.find(".//" + C + "ser")

    def oku(etiket):
        out = []
        for a in ser.find(C + etiket).find(".//" + C + "f").text.strip("()").split(","):
            m = re.match(r"\$?([A-Z]+)\$?(\d+)(?::\$?[A-Z]+\$?(\d+))?$", a.split("!")[1])
            out += [v.g.deger(sayfa, "%s%d" % (m.group(1), r)) for r in range(int(m.group(2)), int(m.group(3) or m.group(2)) + 1)]
        return out
    adlar, degerler = oku("cat"), oku("val")
    while adlar and adlar[-1] is None and degerler[-1] is None:
        adlar.pop(), degerler.pop()
    basf = ser.find(C + "tx//" + C + "f")
    bas = v.g.deger(sayfa, basf.text.split("!")[1].replace("$", "")) if basf is not None else ""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Veri"
    ws.append([None, bas])
    for a, d in zip(adlar, degerler):
        ws.append([a, d])
    ws.column_dimensions["A"].width = 34
    yaz = io.BytesIO()
    wb.save(yaz)
    n = len(adlar)
    for etiket, alan in (("tx", "$B$1"), ("cat", "$A$2:$A$%d" % (n + 1)), ("val", "$B$2:$B$%d" % (n + 1))):
        f = ser.find(C + etiket + "//" + C + "f")
        if f is not None:
            f.text = "Veri!" + alan
    grafik_onbellek_guncelle(kaynak, lambda _s, a: [bas] if a == "B1" else adlar if a[0] == "A" else degerler)
    grafigi_koy(wd, e, kaynak, yaz.getvalue())


def kk_grafigi(wd, v, e):
    parca = _grafik_parcasi(wd, e)
    kok = wd.x(parca)

    def deger(_s, alan):
        m = re.match(r"([A-Z]+)(\d+)(?::[A-Z]+(\d+))?$", alan)
        c, a, b = m.group(1), int(m.group(2)), int(m.group(3) or m.group(2))
        # limit çizgileri boydan boya, gözlemler sadece rapordaki tabloda görünen satırlar
        return [v.kk.deger("veriler", "%s%d" % (c, r)) if c != "B" or r <= v.kk_son else None for r in range(a, b + 1)]
    grafik_onbellek_guncelle(kok, deger)
    # dikey eksen karttakiyle aynı olsun (başka derişimde program karttaki ekseni ayarlıyor)
    pk = XlsxPaket.bytes_ile(v.kk_bytes)
    kart = next((etree.fromstring(pk.parcalar[a]) for a in pk.parcalar if re.match(r"xl/charts/chart\d+\.xml$", a)), None)
    if kart is not None:
        for a, b in zip(kok.iter(C + "valAx"), kart.iter(C + "valAx")):
            for ad in ("scaling", "majorUnit"):
                x, y = a.find(C + ad), b.find(C + ad)
                if x is not None and y is not None:
                    a.replace(x, copy.deepcopy(y))
    _grafik_ici_excel(wd, parca, v.kk_bytes)


# ---------------------------------------------------------------------------
# Metin
# ---------------------------------------------------------------------------
def _bolum_paragraflari(wd):
    """[(bölüm kodu, paragraf)]: bizim tablolar ve İçindekiler dışındaki paragraflar"""
    _, bas = bolum_yerleri(wd)
    ters, su_an, out = {id(e): k for k, e in bas.items()}, None, []
    for e in wd.govde:
        su_an = ters.get(id(e), su_an)
        if e.tag == w + "p" and su_an:
            out.append((su_an, e))
    return out


def metni_yaz(wd, v, isaret):
    """Metindeki sayıları günceller. Döner: [(ne, eski, yeni)] sadece değişenler; bulunamayanlar için uyarılar"""
    ortak = lambda l: l[0] if l and len(set(l)) == 1 and l[0] else None
    tu_gun = ortak([len(r) for a, r in v.tu_satir.items() if a])
    gk_n = ortak([b[2] - b[1] + 1 for b in v.gk_blok])
    n = len(v.analistler())
    isler = [
        ("teyit", r"hesaplanan LOQ değeri \((\d+(?:[.,]\d+)?)\)", "Metindeki LOQ", v.loq if v.loq is None else tr_sayi(v.loq, 2)),
        ("ta", r"RSD\s*POOL\s*=\s*(\d+[.,]\d+)", "Tekrarlanabilirlik RSDPOOL", v.ta_rsdpool and tr_sayi(v.ta_rsdpool, 3)),
        ("tu", r"RSD\s*POOL\s*=\s*(\d+[.,]\d+)", "Tekrarüretilebilirlik RSDPOOL", v.tu_rsdpool and tr_sayi(v.tu_rsdpool, 3)),
        ("ta", r"(\d+)\s+Sorumlu operat", "Tekrarlanabilirlik operatör sayısı", n and str(n)),
        ("tu", r"(\d+)\s+Sorumlu operat", "Tekrarüretilebilirlik operatör sayısı", n and str(n)),
        ("ta", r"Tablo\s*\d+\.\s*(\d+)\s+Operat", "Tablo 1 başlığındaki operatör sayısı", n and str(n)),
        ("tu", r"Tablo\s*\d+\.\s*(\d+)\s+Operat", "Tablo 2 başlığındaki operatör sayısı", n and str(n)),
        ("ta", r"(\d+)\s+paralel analiz", "Tekrarlanabilirlik paralel sayısı", ortak(v.ta_tekrar) and str(ortak(v.ta_tekrar))),
        ("tu", r"(\d+)\s+paralel analiz", "Tekrarüretilebilirlik paralel sayısı", tu_gun and str(tu_gun)),
        ("gk", r"(\d+)\s+adet ölçüm", "Geri kazanım ölçüm sayısı", gk_n and str(gk_n)),
    ]
    ps, degisen, uyari = _bolum_paragraflari(wd), [], []
    for bolum, desen, ad, yeni in isler:
        bul = next(((p, m) for b, p in ps if b == bolum for m in [re.search(desen, metin(p))] if m), None)
        if bul is None:
            uyari.append("%s metinde bulunamadı." % ad)
        elif yeni and bul[1].group(1) != yeni:
            aralik_yaz(bul[0], bul[1].start(1), bul[1].end(1), yeni, isaret)
            degisen.append((ad, bul[1].group(1), yeni))
    # derişimler metinde elle yazılmış; Excel'dekiyle değiştirilir, değiştirilemeyen kalırsa söylenir
    olan = [re.match(r"[\d.,]+", d).group(0) for d in v.derisimler if re.match(r"[\d.,]+", d)]
    degisen += derisim_metni(wd, [p for b, p in ps if b == "ta"], olan, isaret)
    for b, p in ps:
        m = re.search(r"(\d+(?:,\d+)?),\s+(\d+(?:,\d+)?),?\s+(?:ve\s+)?(\d+(?:,\d+)?)\s*(?:ppm|mg/l)", metin(p), re.I)
        if m and len(olan) == 3 and list(m.groups()) != olan:
            uyari.append("%s bölümünde \"%s\" yazıyor, Excel'deki derişimler %s." % (
                {"ta": "Tekrarlanabilirlik", "tu": "Ara kesinlik"}.get(b, "Bir"), m.group(0), ", ".join(olan)))
    return degisen, uyari


# ---------------------------------------------------------------------------
# CRM (referans malzeme): "... CRM olarak MERCK marka (Lot numarası: HC...) kullanılmıştır" raporda birkaç yerde geçer
# ---------------------------------------------------------------------------
_CRM = re.compile(r"CRM\s+olarak\s+(\S.*?)\s+marka\s*\(\s*Lot\s*(?:numarası|no)\s*:\s*([^)]*?)\s*\)", re.I)


_UCLU = re.compile(r"(\d+(?:,\d+)?),\s+(\d+(?:,\d+)?),?\s+(?:ve\s+)?(\d+(?:,\d+)?)\s*(?:ppm|mg/l)", re.I)


def derisim_metni(wd, ta_paragraflari, olan, isaret):
    """Anlatımdaki '0,3, 1 ve 2,5 mg/l', çalışma aralığı '0,3-2,5 mg/l' ve kontrol kartındaki '1 ppm' Excel'deki derişimlerle yazılır.
    Eski derişimler tekrarlanabilirlik cümlesinden okunur; başka üçlülere dokunulmaz. Döner: [(ne, eski, yeni)]"""
    eski = next((list(m.groups()) for p in ta_paragraflari for m in [_UCLU.search(metin(p))] if m), None)
    if eski is None or len(olan) != 3 or eski == olan:
        return []
    for p in wd.govde.findall(w + "p"):
        t, yer = metin(p), []
        for m in _UCLU.finditer(t):
            if list(m.groups()) == eski:
                yer += [(m.span(i + 1), olan[i]) for i in range(3)]
        m = re.search(r"(?<![\d,])%s\s*-\s*%s\s*(?:ppm|mg/l)" % ("(%s)" % re.escape(eski[0]), "(%s)" % re.escape(eski[2])), t, re.I)
        if m and "çalışma aralığı" in t:
            yer += [(m.span(1), olan[0]), (m.span(2), olan[2])]
        m = re.search(r"elde edilen\s+(%s)\s*(?:ppm|mg/l)" % re.escape(eski[1]), t, re.I)
        if m and "kontrol kart" in t.lower():
            yer.append((m.span(1), olan[1]))
        for (a, b), yeni in sorted(yer, reverse=True):
            if t[a:b] != yeni:
                aralik_yaz(p, a, b, yeni, isaret)
    yaz = lambda d: "%s, %s ve %s" % tuple(d)      # noqa: E731
    return [("Metindeki derişimler", yaz(eski), yaz(olan))]


def crm_yerleri(wd):
    """[(paragraf, marka, lot)] raporda geçtiği sırayla"""
    return [(p, m.group(1), m.group(2)) for p in wd.govde.findall(w + "p") for m in [_CRM.search(metin(p))] if m]


def crm_yaz(wd, marka, lot, isaret):
    """Marka ve lot numarasını geçtiği her yerde değiştirir. 6.3 Referans materyal'deki 'MERCK marka 1000 mg/l ...' cümlesinde de marka
    değişir (eski marka aynıysa). Döner: [(ne, eski, yeni)]"""
    yer, degisen = crm_yerleri(wd), []
    eskiler = {m for _p, m, _l in yer}
    for p, _m, _l in yer:
        m = _CRM.search(metin(p))
        for i, yeni in ((2, lot), (1, marka)):                    # sondan başa ki yerler kaymasın
            if yeni and m.group(i) != yeni:
                aralik_yaz(p, m.start(i), m.end(i), yeni, isaret)
        ad = "CRM lot numarası" if m.group(1) == marka else "CRM"
        eski, son = (m.group(2), lot) if m.group(1) == marka else ("%s (%s)" % m.groups(), "%s (%s)" % (marka, lot))
        if eski != son and (ad, eski, son) not in degisen:
            degisen.append((ad, eski, son))
    for p in wd.govde.findall(w + "p"):
        m = re.match(r"\s*(\S+(?:\s\S+)?)\s+marka\s.*Standart", metin(p))
        if m and m.group(1) in eskiler and m.group(1) != marka:
            aralik_yaz(p, m.start(1), m.end(1), marka, isaret)
            degisen.append(("Referans materyal markası", m.group(1), marka))
    return degisen


def vurguyu_kaldir(p):
    """'Burası değişecek' diye maviye boyanmış yazının boyasını kaldırır (sadece programın yazdığı yerlerde çağrılır)"""
    for rp in p.iter(w + "rPr"):
        for h in rp.findall(w + "highlight"):
            if h.get(w + "val") == "cyan":
                rp.remove(h)


# ---------------------------------------------------------------------------
# Kişi adları
# ---------------------------------------------------------------------------
_KATILAN = re.compile(r"^\s*(.+?)\s*\(Operatör\s*\d+\)\s*$", re.I)


def katilan_adlari(wd):
    """'Çalışmaya katılanlar'da yazan adlar"""
    return [_KATILAN.match(metin(p)).group(1) for p in wd.govde.iter(w + "p") if _KATILAN.match(metin(p))]


def bas_harfler(ad):
    return "".join(k[0] for k in ad.translate(_BUYUK).upper().split())


def ad_esle(kisa, ad, adlar):
    """adlar içinde bu kişinin yazılışı: önce ad soyad, yoksa baş harfler; bulunamazsa None"""
    return next((x for x in adlar if ad and sade(x) == sade(ad)), None) or next((x for x in adlar if bas_harfler(x).startswith(kisa)), None)


def ad_bicimle(ad):
    """'MERT ALİ KAYA' / 'mert ali kaya' -> 'Mert Ali KAYA'"""
    k = ad.split()
    kucuk = lambda x: x[:1].translate(_BUYUK).upper() + x[1:].replace("I", "ı").replace("İ", "i").lower()     # noqa: E731
    return " ".join([kucuk(x) for x in k[:-1]] + [x.translate(_BUYUK).upper() for x in k[-1:]])


def katilanlari_yaz(wd, kisiler, isaretli):   # "Ad SOYAD (Operatör 1)" ya da "AD SOYAD (OPERATÖR 1)"
    """kisiler: [(kısaltma, ad soyad ya da None)], Excel'deki sırayla. Word'de yazılı ad korunur."""
    rx = re.compile(r"^\s*(.+?)\s*\(Operatör\s*\d+\)\s*$", re.I)
    var = [(p, rx.match(metin(p)).group(1)) for p in wd.govde.iter(w + "p") if rx.match(metin(p))]
    if not var:
        return ["Çalışmaya katılanlar bölümünde '(Operatör 1)' satırları bulunamadı."]
    uyari, satirlar = [], []
    bas = lambda ad: "".join(k[0] for k in ad.translate(_BUYUK).upper().split())
    kalan = list(var)
    for k, ad in kisiler:
        x = next((y for y in kalan if ad and sade(y[1]) == sade(ad)), None) or next((y for y in kalan if bas(y[1]).startswith(k)), None)
        if x:
            kalan.remove(x)
            satirlar.append((k, x[1]))
        else:
            if not ad:
                uyari.append("%s kısaltmasının adı Personel listesinde yok; Çalışmaya katılanlar'a kısaltma yazıldı." % k)
            parca = (ad or k).split()
            satirlar.append((k, " ".join(parca[:-1] + [parca[-1].translate(_BUYUK).upper()]) if ad else k))
    sablon = copy.deepcopy(next((p for p, _ in var if not any(_isaretli_run(r) for r in p.iter(w + "r"))), var[0][0]))
    ilk = var[0][0]
    ust = ilk.getprevious()                          # 'ÇALIŞMAYA KATILANLAR' başlığı da maviye boyanmış olabilir
    while ust is not None and ust.tag == w + "p":
        vurguyu_kaldir(ust)
        if metin(ust).strip():
            break
        ust = ust.getprevious()
    for i, (k, ad) in enumerate(satirlar, 1):
        p = copy.deepcopy(sablon)
        yeni = "%s (Operatör %d)" % (ad, i)
        paragraf_metni_yaz(p, yeni.translate(_BUYUK).upper() if "OPERATÖR" in metin(sablon) else yeni)
        for r in p.iter(w + "r"):
            if metin(r):
                isaretle(r, k in isaretli, _acik(r.find(w + "rPr"), "b") and not _isaretli_run(r))
        vurguyu_kaldir(p)
        ilk.addprevious(p)
    for p, _ in var:
        p.getparent().remove(p)
    return uyari


# ---------------------------------------------------------------------------
# Revizyon
# ---------------------------------------------------------------------------
def _revizyon_tablosu(wd):
    for i, t in enumerate(wd.govde.findall(w + "tbl")):
        s = t.find(w + "tr")
        if s is not None and "REVNO" in sade(metin(s)) and "TARİH" in sade(metin(s)):
            return i, t
    return None, None


def revizyonlar(wd):
    """[(no, sayfa, tarih, açıklama)]"""
    _, t = _revizyon_tablosu(wd)
    out = []
    for tr in t.findall(w + "tr")[1:] if t is not None else []:
        h = tr.findall(w + "tc")
        if len(h) >= 4 and metin(h[0]).strip():
            out.append((metin(h[0]).strip(), metin(h[1]).strip(), metin(h[2]).strip(),
                        "\n".join(metin(p).strip() for p in h[3].findall(w + "p") if metin(p).strip())))
    return out


def aciklama_degistir(wd, no, satirlar):
    """Var olan revizyonun açıklamasını değiştirir; hücrenin yazı biçimi kalır"""
    _, t = _revizyon_tablosu(wd)
    for tr in t.findall(w + "tr")[1:] if t is not None else []:
        h = tr.findall(w + "tc")
        if len(h) >= 4 and metin(h[0]).strip() == no:
            ps = h[3].findall(w + "p")
            sablon = copy.deepcopy(next((p for p in ps if metin(p).strip()), ps[0]))
            for i, a in enumerate(satirlar):
                p = copy.deepcopy(sablon)
                paragraf_metni_yaz(p, a)
                ps[0].addprevious(p)
            for p in ps:
                h[3].remove(p)
            return True
    return False


def ekleri_yaz(wd, ek, revizyon):
    """Word ekranında elle girilenler: CRM markası / lotu ve son revizyonun açıklaması. Döner: (değişenler, notlar)"""
    ek, degisen, notlar = ek or {}, [], []
    if ek.get("crm"):
        degisen += crm_yaz(wd, *ek["crm"], isaret=bool(revizyon))
    for p, _m, _l in crm_yerleri(wd):
        vurguyu_kaldir(p)
    if ek.get("aciklama"):
        no, satirlar = ek["aciklama"]
        if aciklama_degistir(wd, no, satirlar):
            notlar.append("Rev. %s açıklaması değişti." % no)
    return degisen, notlar


def sonraki_revizyon(wd):
    n = [int(r[0]) for r in revizyonlar(wd) if r[0].isdigit()]
    return "%02d" % (max(n) + 1 if n else 0)


# ---------------------------------------------------------------------------
# İçindekiler
# ---------------------------------------------------------------------------
def icindekileri_bagla(wd):
    """İçindekiler'deki elle yazılmış sayfa numaralarını başlıklara bağlar (PAGEREF). Word dosyayı açınca /
    yazdırırken gerçek sayfayı yazar. Döner: bağlanan satır sayısı"""
    ic = next((t for t in wd.govde.findall(w + "tbl") if t.find(w + "tr") is not None
               and "SAYFANO" in sade(metin(t.find(w + "tr"))) and "AÇIKLAMA" in sade(metin(t.find(w + "tr")))), None)
    if ic is None:
        return 0
    govde = list(wd.govde)
    adaylar = [e for e in govde if e.tag == w + "p" and 3 < len(metin(e).strip()) < 90]
    esit = lambda a, b: difflib.SequenceMatcher(None, a, b, autojunk=False).ratio()
    say, sira, no = 0, 0, 0
    kullanilan = [int(b.get(w + "id")) for b in wd.govde.iter(w + "bookmarkStart") if (b.get(w + "id") or "").isdigit()]
    kimlik = max(kullanilan, default=0) + 1
    for tr in ic.findall(w + "tr")[1:]:
        h = tr.findall(w + "tc")
        ad = sade(metin(h[1])) if len(h) == 3 else ""
        if not ad:
            continue
        no += 1
        puan = [(esit(ad, sade(metin(p))), -i, i) for i, p in enumerate(adaylar) if i >= sira]
        en = max(puan, default=(0, 0, 0))
        if en[0] < .72:
            continue
        p, sira = adaylar[en[2]], en[2] + 1
        yer = "_emv_%d" % no
        if not any(b.get(w + "name") == yer for b in p.iter(w + "bookmarkStart")):
            for b in list(wd.govde.iter(w + "bookmarkStart")):          # başka yerde kalmış eski yer imi
                if b.get(w + "name") == yer:
                    b.set(w + "name", yer + "_eski%d" % kimlik)
            pp = p.find(w + "pPr")
            a = wt.el("bookmarkStart", id=kimlik, name=yer)
            pp.addnext(a) if pp is not None else p.insert(0, a)
            p.append(wt.el("bookmarkEnd", id=kimlik))
            kimlik += 1
        q = h[2].find(w + "p")
        if any("PAGEREF" in (x.text or "") for x in q.iter(w + "instrText")):
            say += 1
            continue
        eski = metin(q).strip()
        r0 = next((r for r in q.iter(w + "r") if metin(r)), None)
        rp = r0.find(w + "rPr") if r0 is not None else None
        for x in list(q):
            if x.tag != w + "pPr":
                q.remove(x)
        bas = wt.el("fldChar", fldCharType="begin", dirty="true")
        kod = wt.el("instrText")
        kod.text = " PAGEREF %s \\h " % yer
        kod.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t = wt.el("t")
        t.text = eski or "1"
        for x in (bas, kod, wt.el("fldChar", fldCharType="separate"), t, wt.el("fldChar", fldCharType="end")):
            q.append(wt.el("r", [copy.deepcopy(rp) if rp is not None else None, x]))
        say += 1
    return say


def toplami_yeni_sayfaya_al(wd):
    """'10.3 Toplam Belirsizlik' başlığı, sayfaya itilmek için boş satırlarla doldurulmuş; tablo boyu değişince kayar.
    Boş satırlar yerine 'yeni sayfada başla' özelliği konur."""
    b = bolum_yerleri(wd)[1].get("toplam")
    if b is None:
        return
    bos, e = [], b.getprevious()
    while e is not None and e.tag == w + "p" and not metin(e).strip() and e.find(".//" + w + "drawing") is None \
            and e.find(".//" + w + "sectPr") is None:
        bos.append(e)
        e = e.getprevious()
    if len(bos) < 4:
        return
    for e in bos:
        e.getparent().remove(e)
    pp = b.find(w + "pPr")
    if pp is None:
        pp = wt.el("pPr")
        b.insert(0, pp)
    if pp.find(w + "pageBreakBefore") is None:
        pp.insert(sum(1 for x in pp if x.tag[len(w):] in ("pStyle", "keepNext", "keepLines")), wt.el("pageBreakBefore"))


# ---------------------------------------------------------------------------
# Hepsi
# ---------------------------------------------------------------------------
def rapor_yenile(wd, v, kisiler, isaretli=(), ornekleme_isaretli=False, revizyon=None, eski_isaretler_kalksin=False, ek=None):
    """wd: WordPaket (açık rapor), v: Veri. revizyon: None ya da {'no','sayfa','tarih','aciklama': [satır, ...]}
    Döner: {'tablolar': [...], 'bulunamayan': [...], 'degisen': [...], 'uyarilar': [...], 'kaldirilan': n, 'icindekiler': n}"""
    isaretli = set(isaretli)
    if revizyon:
        _, t = _revizyon_tablosu(wd)
        if t is None:
            raise ValueError("Word'de revizyon tablosu bulunamadı.")
        if any(r[0] == revizyon["no"] for r in revizyonlar(wd)):
            raise ValueError("Revizyon %s zaten tabloda var." % revizyon["no"])
    kaldirilan = eski_isaretleri_kaldir(wd) if eski_isaretler_kalksin else 0
    yazilan, yok = tablolari_yaz(wd, v, isaretli, ornekleme_isaretli, eski_isaretler_kalksin)
    degisen, uyari = metni_yaz(wd, v, isaret=bool(revizyon))
    ek_degisen, notlar = ekleri_yaz(wd, ek, revizyon)
    degisen += ek_degisen
    uyari += katilanlari_yaz(wd, kisiler, isaretli)
    if revizyon:
        i, t = _revizyon_tablosu(wd)
        wd.revizyon_ekle(i, revizyon["no"], revizyon["sayfa"], revizyon["tarih"], revizyon["aciklama"] or [""])
        wd.baslik_revizyon(revizyon["no"], revizyon["tarih"])
    toplami_yeni_sayfaya_al(wd)
    ic = icindekileri_bagla(wd)
    wd.kullanilmayan_resimleri_at()
    if not v.kk_son:
        uyari.append("Kalite kontrol kartı boş ya da yüklenmemiş; Word'deki kart tablosu ve grafiği olduğu gibi bırakıldı.")
        yok = [x for x in yok if x not in (TABLO_ADLARI["kk"], TABLO_ADLARI["kk_grafik"])]
    uyari += v.uygunsuzlar()
    return {"tablolar": yazilan, "bulunamayan": yok, "degisen": degisen, "uyarilar": uyari, "kaldirilan": kaldirilan, "icindekiler": ic, "notlar": notlar}
