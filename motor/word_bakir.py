# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# WORD RAPORU, HAVUZ SUYU BAKIR (MVÖ39-01)
# word_rapor.py'deki araçları kullanır; sadece Excel'deki yerler ve Word'deki bölümler farklıdır:
#   - üç ANOVA tek resimdeydi: yan yana tek tablo olarak konur
#   - belirsizlik bütçesi ile grafiği tek resimdeydi: tablo ve altında Word grafiği
#   - referans ve kalibrasyon belirsizliği bölümleri var
# Elle yazılmış açıklamalara (cam malzeme, numune anlatımı ...) dokunulmaz; tutmayan numune no'su uyarılır.
# ---------------------------------------------------------------------------
import copy
import io
import re

import openpyxl
from lxml import etree
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter as harf

from . import word_rapor as wr, word_tablo as wt
from .word_guncelle import metin, tr_sayi, w
from .word_rapor import C, IMZA, WP, sade
from .xlsx_paket import XlsxPaket

LOQ, DOG, HACIM, REF, KAL, ORN, GK = ("LOQ", "LOQ TEYİT HESABI", "hacim belirsizliği", "Referans Bel.", "KAL. BEL.", "havuz örn. gelen", "GERİ KAZANIM")
BEL, BEL2 = "BELİRSİZLİK", "BELİRSİZLİK-ÖRN YOK"

# (kod, başlık bu mu?, bölümdeki resimlerin sırası; None: olduğu gibi kalacak resim)
BOLUMLER = [
    ("loq", lambda s: s.endswith("ÖLÇÜMLİMİTİ"), ["loq"]),
    ("teyit", lambda s: s.startswith("LOQTEYİT"), ["teyit", "dogrulama"]),
    ("ara", lambda s: s == "RAPORLAMALİMİTİ", []),
    ("ta", lambda s: s == "TEKRARLANABİLİRLİK", ["ta1", None, "ta_anova"]),
    ("tu", lambda s: s.startswith("ARAKESİNLİK"), ["tu", None, "tu_anova"]),
    ("gk", lambda s: s == "GERİKAZANIM", ["gk", None]),
    ("kk", lambda s: s.startswith("KALİTEKONTROLÇALIŞMA"), ["kk", "kk_grafik"]),
    ("bilesik", lambda s: s.startswith("BİLEŞİKBELİRSİZLİK"), []),
    ("hacim", lambda s: s == "HACİMBELİRSİZLİĞİ", ["hacim"]),
    ("ref", lambda s: s.startswith("STANDARTÇÖZELTİ"), ["ref"]),
    ("orn", lambda s: s.startswith("ÖRNEKLEMEDENGELEN"), ["orn"]),
    ("kal", lambda s: s.startswith("KALİBRASYON") and "BELİRSİZLİK" in s, ["kal"]),
    ("toplam", lambda s: s == "TOPLAMBELİRSİZLİK", ["bel", "bel2"]),
    ("son", lambda s: s == "RAPORLAMA", []),
]
ADLAR = {"loq": "LOQ tayini", "teyit": "LOQ teyit", "dogrulama": "LOQ doğrulaması", "ta1": "Tekrarlanabilirlik (TA1)", "ta_anova": "TA-ANOVA",
         "tu": "Tekrarüretilebilirlik (TÜ)", "tu_anova": "TÜ-ANOVA", "gk": "Geri kazanım", "kk": "Kalite kontrol kartı",
         "kk_grafik": "Kalite kontrol grafiği", "hacim": "Hacim belirsizliği", "ref": "Referans belirsizliği", "orn": "Örnekleme belirsizliği",
         "kal": "Kalibrasyon belirsizliği", "bel": "Toplam belirsizlik (örnekleme dahil)", "bel2": "Toplam belirsizlik (örnekleme hariç)"}


# ---------------------------------------------------------------------------
# Excel
# ---------------------------------------------------------------------------
class Veri(wr.Veri):
    def _oku(self):
        d = self.g.deger
        # Mor zemin sadece Excel'de "burayı biz giriyoruz" işaretidir; rapordaki tablolarda yok (örnekleme hariç)
        for s in self.g.wb.worksheets:
            for h in (h for sat in s.iter_rows(max_row=100, max_col=40) for h in sat if s.title != ORN):
                if h.fill.fill_type == "solid" and h.fill.fgColor.type == "theme" and h.fill.fgColor.theme == 7:
                    h.fill = PatternFill()
        s = self.g.wb["TA1"]
        genis = {(m.min_row, m.min_col): m.max_col - m.min_col + 1 for m in s.merged_cells.ranges}
        self.ta_grup, c = [], 3
        for _ in range(3):
            n = genis.get((4, c), 1)
            self.ta_grup.append(list(range(c, c + n)))
            c += n
        self.derisimler = [str(d("TA1", "%s4" % harf(k[0])) or "").strip() for k in self.ta_grup]
        ort, rsd = self.satir("TA1", "B", "ORT"), self.satir("TA1", "B", "TU RSDPOOL")
        self.ta_ort, self.ta_son = ort, rsd + 1                       # altındaki 'En kötü durum' da resimdeydi
        self.ta_analist = [str(d("TA1", "%s5" % harf(c)) or "").strip() for c in self.ta_grup[0]]
        self.ta_tekrar = [sum(isinstance(d("TA1", "%s%d" % (harf(c), r)), (int, float)) for r in range(6, ort)) for g in self.ta_grup for c in g]
        self.ta_rsdpool = d("TA1", "C%d" % rsd)
        self.tu_ort, self.tu_son = self.satir("TÜ", "C", "ORT"), self.satir("TÜ", "C", "TU RSDPOOL")
        self.tu_satir = {a: list(range(r1, r2 + 1)) for a, r1, r2 in self._bloklar("TÜ", 6, self.tu_ort)}
        self.tu_rsdpool = d("TÜ", "D%d" % self.tu_son)
        self.gk_ort, self.gk_son = self.satir(GK, "E", "ORT"), self.satir(GK, "D", "Relatif belirsizlik")
        self.gk_blok = self._bloklar(GK, 4, self.gk_ort)
        nolar = [str(d(GK, "E3") or "").strip()] + [(str(d(GK, "B%d" % r1) or "").split(None, 1) + [""])[1].strip() for _a, r1, _r2 in self.gk_blok[1:]]
        self.gk_numune = [n for n in nolar if n]
        self.orn_ort = self.satir(ORN, "I", "ORTALAMA")
        self.loq = d(LOQ, "D18")
        self.kk_son = None
        if self.kk:
            f = openpyxl.load_workbook(io.BytesIO(self.kk_bytes))["veriler"]["D9"].value
            m = re.search(r"B\$?9:\$?B\$?(\d+)", str(f).upper())
            dolu = [r for r in range(9, 100) if self.kk.deger("veriler", "B%d" % r) is not None]
            if dolu:
                self.kk_son = min(int(m.group(1)) if m else 99, max(dolu))

    def _bloklar(self, sayfa, ilk, ort):
        """B sütunundaki birleşik analist hücreleri: [(kısaltma, ilk satır, son satır)]"""
        dikey = {m.min_row: m.max_row for m in self.g.wb[sayfa].merged_cells.ranges if m.min_col == 2 == m.max_col}
        out, r = [], ilk
        while r < ort:
            son = min(dikey.get(r, r), ort - 1)
            out.append(((str(self.g.deger(sayfa, "B%d" % r) or "").split() or [""])[0], r, son))
            r = son + 1
        return out

    def eksikler(self):
        d = self.g.deger
        return [ad for ad, v in (("LOQ", self.loq), ("TA1 RSDPOOL", self.ta_rsdpool), ("TÜ RSDPOOL", self.tu_rsdpool),
                                 ("Geri kazanım", d(GK, "F%d" % self.gk_son)), ("Kalibrasyon belirsizliği", d(KAL, "G58")),
                                 ("Toplam belirsizlik", d(BEL, "D15")), ("Örnekleme hariç belirsizlik", d(BEL2, "D14")))
                if not isinstance(v, (int, float)) or v == 0]

    def anova_satirlari(self, sayfa, sutun):
        """'Anova: Tek Etken' ... 'Toplam' satırları"""
        return self.satir(sayfa, sutun, "Anova: Tek Etken"), self.satir(sayfa, sutun, "Toplam", self.satir(sayfa, sutun, "Gruplar İçinde"))

    def uygunsuzlar(self):
        out = []
        for sayfa, ad in ((DOG, "LOQ doğrulaması"), ("TA1", "TA1"), ("TÜ", "TÜ")):
            if any("DEĞİL" in str(h.value or "").upper() for sat in self.g.wb[sayfa].iter_rows(max_row=100, max_col=60) for h in sat):
                out.append("%s sonuçlarında UYGUN DEĞİL var; rapordaki 'uygun' cümlelerine bakın." % ad)
        for sayfa, sutunlar in (("TA-ANOVA", "BJR"), ("TÜ-ANOVA", "IQY")):
            for i, c in enumerate(sutunlar):
                n = openpyxl.utils.column_index_from_string(c)
                r = self.satir(sayfa, c, "Gruplar Arasında")
                f, o = self.g.deger(sayfa, "%s%d" % (harf(n + 4), r)), self.g.deger(sayfa, "%s%d" % (harf(n + 6), r))
                if isinstance(f, (int, float)) and isinstance(o, (int, float)) and f > o:
                    out.append("%s %s: F, F ölçütünden büyük; rapordaki ANOVA cümlesine bakın." % (sayfa, self.derisimler[i]))
        return out


ISARET_SAYFALARI = ("TÜ", ORN)          # varsayilan_isaret bunlara bakar


def varsayilan_isaret(g):
    """Excel'de işaretli (kalın, italik, altı çizili) analistler ve örnekleme"""
    s = g.wb["TÜ"]
    ort = next(r for r in range(6, 400) if s.cell(r, 3).value == "ORT")
    return {str(s.cell(r, 2).value).split()[0] for r in range(6, ort) if s.cell(r, 2).value and g.isaretli("TÜ", "B%d" % r)}, g.isaretli(ORN, "A6")


# ---------------------------------------------------------------------------
# Word'deki yerler
# ---------------------------------------------------------------------------
def _resim(e):
    return e.tag in (WP + "inline", WP + "anchor") and b"drawingml/2006/picture" in etree.tostring(e)


def _kod(e):
    """Bizim koyduğumuz tablo ya da grafiğin kodu; değilse None"""
    if e.tag == w + "tbl":
        k = e.find(w + "tblPr/" + w + "tblCaption")
        t = k.get(w + "val") if k is not None else ""
    else:
        p = e.find(WP + "docPr")
        t = p.get("name") if p is not None else ""
    return t.split()[1] if (t or "").startswith(IMZA) else None


def bolumler(wd):
    """[(bölüm kodu, paragraf ya da tablo)] ve {bölüm: başlık paragrafı}"""
    out, bas, k = [], {}, -1
    adlar = [b[0] for b in BOLUMLER]
    for e in wd.govde:
        if e.tag == w + "p" and 0 < len(metin(e).strip()) < 90:
            s = sade(metin(e))
            for i in range(k + 1, len(BOLUMLER)):
                # 9. bölümdeki madde listesi 10.x başlıklarına benziyor; onlar ancak 10. bölüm başlayınca aranır
                if i > adlar.index("bilesik") > k:
                    break
                if BOLUMLER[i][1](s):
                    k = i
                    bas[adlar[i]] = e
                    break
        if k >= 0:
            out.append((adlar[k], e))
    return out, bas


def yerler(wd):
    """{kod: eleman} ve bulunamayanların adları"""
    parca, _ = bolumler(wd)
    out = {}
    for bolum, _f, sira in BOLUMLER:
        icinde = [x for b, e in parca if b == bolum for x in e.iter(WP + "inline", WP + "anchor", w + "tbl")]
        bizim = {_kod(x): x for x in icinde if _kod(x)}
        out.update(bizim)
        if not bizim:
            for kod, x in zip(sira, [x for x in icinde if _resim(x)]):
                if kod:
                    out[kod] = x
    return out, [ad for k, ad in ADLAR.items() if k not in out]


# ---------------------------------------------------------------------------
# Tablolar ve grafikler
# ---------------------------------------------------------------------------
def _tasiyici(e, gen, yuk, kod):
    """Resmin paragrafının kopyası: içine Word grafiği konacak, gen x yuk cm"""
    p = wr._paragraf(e)
    y = wt.el("p", [wt.el("pPr", [wt.el("spacing", before=60, after=60), wt.el("jc", val="center")])])
    r = copy.deepcopy(next(r for r in p.iter(w + "r") if any(x is e for x in r.iter())))
    y.append(r)
    ic = next(r.iter(WP + "inline", WP + "anchor"))
    x = ic.find(WP + "extent")
    x.set("cx", str(round(gen * 360000)))
    x.set("cy", str(round(yuk * 360000)))
    d = ic.find(WP + "docPr")
    d.set("name", IMZA + kod)
    d.set("id", str(9000 + sum(map(ord, kod))))
    return y, ic


def _yan_yana(e, grafik_p, sol_cm, sag_cm):
    """Resmin yerine kenarlıksız iki hücre: solda tablo, sağda grafik (eski resimdeki gibi). Soldaki hücrenin paragrafını döner."""
    p = wr._paragraf(e)
    hucre = lambda cm, icerik: wt.el("tc", [wt.el("tcPr", [wt.el("tcW", w=round(cm * wt.TWIP_CM), type="dxa"), wt.el("vAlign", val="center")])] + icerik)
    ust = round((16.0 - sol_cm - sag_cm) / 2 * wt.TWIP_CM)
    t = wt.el("tbl", [wt.el("tblPr", [wt.el("tblW", w=round((sol_cm + sag_cm) * wt.TWIP_CM), type="dxa"), wt.el("tblInd", w=ust, type="dxa"),
                                      wt.el("tblLayout", type="fixed"), wt.el("tblCellMar", [wt.el("left", w=0, type="dxa"), wt.el("right", w=0, type="dxa")]),
                                      wt.el("tblLook", val="0000")]),
                      wt.el("tblGrid", [wt.el("gridCol", w=round(c * wt.TWIP_CM)) for c in (sol_cm, sag_cm)]),
                      wt.el("tr", [wt.el("trPr", [wt.el("cantSplit")]), hucre(sol_cm, []), hucre(sag_cm, [grafik_p])])])
    p.addprevious(t)
    t.find(".//" + w + "tc").append(p)


def _yere_koy(yer, tablo):
    if yer.tag != WP + "anchor":
        return wr._yere_koy(yer, tablo)
    # metnin yanına tutturulmuş resim (hacim): tablo paragrafın altına gelir
    p = wr._paragraf(yer)
    r = next(r for r in p.iter(w + "r") if any(x is yer for x in r.iter()))
    r.getparent().remove(r)
    ara = wt.el("p", [wt.el("pPr", [wt.el("spacing", before=0, after=0, line=200, lineRule="exact")])])
    p.addnext(ara)
    p.addnext(tablo)


def _kaynak_grafik(paket, sayfa):
    """Excel'de verisi 'sayfa'dan gelen grafik"""
    for ad in sorted(paket.parcalar):
        if re.match(r"xl/charts/chart\d+\.xml$", ad):
            k = etree.fromstring(paket.parcalar[ad])
            f = next((x for x in k.iter(C + "f")), None)
            if f is not None and f.text.lstrip("(").split("!")[0].strip("'") == sayfa:
                return k
    return None


def _kalibrasyon_grafigi(wd, v, e):
    k = _kaynak_grafik(v.mv, KAL)
    if k is None:
        return False
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Veri"
    ws.append(["Konsantrasyon mg/L", "Absorbans"])
    for r in range(5, 13):
        ws.append([v.g.deger(KAL, "B%d" % r), v.g.deger(KAL, "C%d" % r)])
    for f in k.iter(C + "f"):
        f.text = "Veri!" + re.sub(r"\$?([A-Z]+)\$?(\d+)", lambda m: "$%s$%d" % ("A" if m.group(1) == "B" else "B", int(m.group(2)) - 3),
                                  f.text.split("!", 1)[1])

    def oku(_s, alan):
        return [h.value for sat in ws[alan] for h in sat] if ":" in alan else [ws[alan].value]
    wr.grafik_onbellek_guncelle(k, oku)
    yaz = io.BytesIO()
    wb.save(yaz)
    wr.grafigi_koy(wd, e, k, yaz.getvalue())
    return True


def _butce_grafigi(wd, v, e, sayfa):
    """Belirsizlik bileşenlerinin çubuk grafiği. Excel'dekinde adların yanında dağılım (Normal, Dikdörtgen) da yazıyor ve adlar
    küçük boyda okunmuyor; raporda sadece bileşen adı kalır, tek serilik grafiğin 'Seri1' açıklaması kalkar."""
    k = _kaynak_grafik(v.mv, sayfa)
    if k is None:
        return
    ser = k.find(".//" + C + "ser")
    r1, r2 = [int(x) for x in re.findall(r"\$?D\$?(\d+)", ser.find(C + "val//" + C + "f").text)[:2]]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Veri"
    ws.append([None, "u(X)/x"])
    for r in range(r1, r2 + 1):
        ad = str(v.g.deger(sayfa, "B%d" % r) or "")
        ws.append([ad[:1].translate(wr._BUYUK).upper() + ad[1:], v.g.deger(sayfa, "D%d" % r)])
    ws.column_dimensions["A"].width = 34
    n = r2 - r1 + 2
    cat = ser.find(C + "cat")
    for x in list(cat):
        cat.remove(x)
    sr = etree.SubElement(cat, C + "strRef")
    etree.SubElement(sr, C + "f").text = "Veri!$A$2:$A$%d" % n
    etree.SubElement(sr, C + "strCache")
    ser.find(C + "val//" + C + "f").text = "Veri!$B$2:$B$%d" % n
    wr.grafik_onbellek_guncelle(k, lambda _s, a: [h.value for sat in ws[a] for h in sat])
    for x in list(k.iter(C + "legend")):
        x.getparent().remove(x)
    if k.find(C + "txPr") is not None:
        k.remove(k.find(C + "txPr"))
    A = "http://schemas.openxmlformats.org/drawingml/2006/main"
    yazi = etree.fromstring('<c:txPr xmlns:c="%s" xmlns:a="%s"><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="700"/></a:pPr><a:endParaRPr lang="tr-TR"/></a:p></c:txPr>' % (C[1:-1], A))
    sp = k.find(C + "spPr")
    (sp if sp is not None else k.find(C + "chart")).addnext(yazi)
    yaz = io.BytesIO()
    wb.save(yaz)
    wr.grafigi_koy(wd, e, k, yaz.getvalue())


def _kart_grafigi(wd, v, e):
    """Kartın kendi grafiği (resim yerine Word grafiği)"""
    pk = XlsxPaket.bytes_ile(v.kk_bytes)
    k = _kaynak_grafik(pk, "veriler")
    if k is None:
        return False
    for x in list(k.iter(C + "dPt")):          # tek noktaya elle verilmiş farklı işaret
        x.getparent().remove(x)

    def oku(_s, alan):
        m = re.match(r"([A-Z]+)(\d+)(?::[A-Z]+(\d+))?$", alan)
        c, a, b = m.group(1), int(m.group(2)), int(m.group(3) or m.group(2))
        return [v.kk.deger("veriler", "%s%d" % (c, r)) if c != "B" or r <= v.kk_son else None for r in range(a, b + 1)]
    wr.grafik_onbellek_guncelle(k, oku)
    # karttaki grafik tam sayfa; rapordaki yere küçülünce yazılar da küçülmeli, elle verilmiş yerleşim kalkmalı
    for x in k.iter():
        if isinstance(x.tag, str) and x.get("sz") and x.tag.endswith(("}defRPr", "}rPr")):
            x.set("sz", str(max(600, round(int(x.get("sz")) * .62 / 50) * 50)))
    for ad in ("title", "legend", "plotArea"):
        for x in k.iter(C + ad):
            for y in x.findall(C + "layout"):
                x.remove(y)
    e.find(WP + "docPr").set("name", IMZA + "kk_grafik")
    wr.grafigi_koy(wd, e, k, v.kk_bytes)
    return True


def tablolari_yaz(wd, v, isaretli, orn_isaretli, sil):
    yer, yok = yerler(wd)
    g, yazilan = v.g, []

    def koy(kod, sayfa, alan, gen=None, yuk=None, gor=None, sol=None, **k):
        """gen/yuk: istenen ölçü (cm); verilmezse eski resminki. sol: tablonun soldan girintisi (twip)"""
        e = yer[kod]
        a, b = wr._olcu(e)
        gen, yuk = gen or min(a, 16.0), yuk or b
        if e.tag == w + "tbl":
            x = e.find(w + "tblPr/" + w + "tblInd")
            sol = int(x.get(w + "w")) - wt.KENAR if x is not None else 0
        _tablo = wt.tablo_yap(gor or g, sayfa, alan, gen, yuk, "%s%s %.2fx%.2f" % (IMZA, kod, gen, yuk), girinti=sol or 0,
                              isaretleri_sil=k.pop("sil", sil), **k)
        _yere_koy(e, _tablo)
        yazilan.append(kod)
        return _tablo

    def orta(gen):
        """16 cm'lik yazı alanında ortala (geniş tablo iki yandan eşit taşar)"""
        return round((16.0 - gen) / 2 * wt.TWIP_CM)

    def isaretler(satirlar, sutunlar, an, isa, kar, ornek):
        for r in satirlar:
            for c in sutunlar:
                isa[(r, c)] = an in isaretli
                kar[(r, c)] = ornek(r, c)

    for kod, ilk, son in (("loq", 3, 18), ("teyit", 21, 29)):
        if kod in yer:
            isa = {(r, c): True for r in range(ilk + 2, son) for c in range(4, 8) if str(g.deger(LOQ, "G%d" % r) or "").strip() in isaretli}
            koy(kod, LOQ, (2, ilk, 7, son), isaret=isa, sol=orta(wr._olcu(yer[kod])[0]))
    if "dogrulama" in yer:
        koy("dogrulama", DOG, (3, 4, 4, 18), denklem={(12, 3, 14, 3): wt.loq_denklemi()}, sol=orta(wr._olcu(yer["dogrulama"])[0]))
    if "ta1" in yer:
        isa, kar = {}, {}
        duz = next((i for i, c in enumerate(v.ta_grup[0]) if not g.isaretli("TA1", "%s5" % harf(c))), 0)
        for k in v.ta_grup:
            for i, c in enumerate(k):
                isaretler(range(5, v.ta_ort), [c], v.ta_analist[i], isa, kar, lambda r, c, k=k: (r, k[duz]))
        koy("ta1", "TA1", (2, 4, v.ta_grup[-1][-1], v.ta_son), gen=17.0, sol=orta(17.0), isaret=isa, kardes=kar,
            sutun_ayarla=len(v.ta_analist) > 3, en_kucuk=5.5 if len(v.ta_analist) < 4 else 5, uzayabilir=True)
    if "tu" in yer:
        isa, kar = {}, {}
        duz = next((rs[0] for rs in v.tu_satir.values() if not g.isaretli("TÜ", "B%d" % rs[0])), 6)
        for a, rs in v.tu_satir.items():
            isaretler(rs, range(2, 7), a, isa, kar, lambda r, c: (duz, c))
        koy("tu", "TÜ", (2, 5, 6, v.tu_son), isaret=isa, kardes=kar, uzayabilir=True, sol=orta(wr._olcu(yer["tu"])[0]))
    for kod, sayfa, c1, c2 in (("ta_anova", "TA-ANOVA", "B", 24), ("tu_anova", "TÜ-ANOVA", "I", 31)):
        if kod in yer:
            a, b = v.anova_satirlari(sayfa, c1)
            koy(kod, sayfa, (openpyxl.utils.column_index_from_string(c1), a, c2, b), gen=18.6, yuk=6.0, sol=orta(18.6), sutun_ayarla=True, en_kucuk=5)
    if "gk" in yer:
        isa, kar = {}, {}
        duz = next((b[1] for b in v.gk_blok if not g.isaretli(GK, "C%d" % b[1])), 4)
        for a, r1, r2 in v.gk_blok:
            isaretler(range(r1, r2 + 1), range(2, 9), a, isa, kar, lambda r, c: (duz, c))
        koy("gk", GK, (2, 2, 8, v.gk_son), isaret=isa, kardes=kar, uzayabilir=True, sol=orta(wr._olcu(yer["gk"])[0]))
    if "hacim" in yer:
        koy("hacim", HACIM, (1, 1, 7, 7))
    if "ref" in yer:
        koy("ref", REF, (2, 3, 8, 6))
    if "orn" in yer:
        koy("orn", ORN, (1, 1, 13, v.orn_ort + 11), gen=18.6, sol=orta(18.6), isaret={(r, 1): orn_isaretli for r in range(6, v.orn_ort)},
            sil=not orn_isaretli, sutun_ayarla=True)
    # tablo + grafik: resimde ikisi birlikteydi
    for kod, sayfa, alan, tg, ty, gg, gy in (("kal", KAL, (2, 4, 7, 58), 13.5, 16.0, 10.0, 5.0), ("bel", BEL, (2, 3, 6, 15), 9.4, 5.6, 7.8, 5.8),
                                            ("bel2", BEL2, (2, 3, 6, 14), 9.4, 5.2, 7.8, 5.4)):
        if kod not in yer:
            continue
        gkod, e = kod + "_grafik", yer[kod]
        ic = yer.get(gkod)
        if ic is None and e.tag != w + "tbl":
            p, ic = _tasiyici(e, gg, gy, gkod)
            if kod == "kal":
                wr._paragraf(e).addprevious(p)
            else:
                _yan_yana(e, p, tg + .3, gg)
        koy(kod, sayfa, alan, gen=tg, yuk=ty, sol=orta(tg) if kod == "kal" else 0, sutun_ayarla=kod != "kal")
        if ic is not None:
            if kod == "kal":
                _kalibrasyon_grafigi(wd, v, ic)
            else:
                _butce_grafigi(wd, v, ic, sayfa)
            yazilan.append(gkod)
    if v.kk_son:
        if "kk" in yer:
            isa, kar, kg = {}, {}, v.kk
            duz = next((r for r in range(9, v.kk_son + 1) if not kg.isaretli("veriler", "B%d" % r)), 9)
            kisi = None
            for r in range(9, v.kk_son + 1):
                kisi = str(kg.deger("veriler", "L%d" % r) or "").strip() or kisi
                isaretler([r], [2, 12, 13], kisi, isa, kar, lambda r, c: (duz, c))
            koy("kk", "veriler", (1, 7, 14, v.kk_son), gor=kg, isaret=isa, kardes=kar, klavuz=False, uzayabilir=True)
        if "kk_grafik" in yer and _kart_grafigi(wd, v, yer["kk_grafik"]):
            yazilan.append("kk_grafik")
    return yazilan, yok


# ---------------------------------------------------------------------------
# Metin
# ---------------------------------------------------------------------------
def metni_yaz(wd, v, isaret):
    ps = [(b, e) for b, e in bolumler(wd)[0] if e.tag == w + "p"]
    ortak = lambda l: l[0] if l and len(set(l)) == 1 and l[0] else None
    n = len(v.analistler())
    gun, gk_n = ortak([len(r) for r in v.tu_satir.values()]), ortak([b - a + 1 for _k, a, b in v.gk_blok])
    ta_n = ortak(v.ta_tekrar)
    isler = [("teyit", r"hesaplanan LOQ değeri \((\d+(?:[.,]\d+)?)\)", "Metindeki LOQ", tr_sayi(v.loq, 5)),
             ("ta", r"RSD\s*POOL\s*=\s*(\d+[.,]\d+)", "Tekrarlanabilirlik RSDPOOL", tr_sayi(v.ta_rsdpool, 3)),
             ("tu", r"RSD\s*POOL\s*=\s*(\d+[.,]\d+)", "Ara kesinlik RSDPOOL", tr_sayi(v.tu_rsdpool, 3)),
             ("ta", r"(\d+)\s+operatörün", "Tekrarlanabilirlik operatör sayısı", str(n)),
             ("tu", r"(\d+)\s+operatörün", "Ara kesinlik operatör sayısı", str(n)),
             ("ta", r"(\d+)\s+paralel analiz", "Tekrarlanabilirlik paralel sayısı", ta_n and str(ta_n)),
             ("tu", r"(\d+)\s+paralel analiz", "Ara kesinlik paralel sayısı", gun and str(gun)),
             ("gk", r"(\d+)\s+adet ölçüm", "Geri kazanım ölçüm sayısı", gk_n and str(gk_n))]
    degisen, uyari = [], []
    for bolum, desen, ad, yeni in isler:
        var = False
        for b, p in ps:
            if b != bolum:
                continue
            for m in reversed(list(re.finditer(desen, metin(p)))):       # aynı sayı birden çok geçebilir; sondan başa ki yerler kaymasın
                var = True
                if yeni and m.group(1) != yeni:
                    wr.aralik_yaz(p, m.start(1), m.end(1), yeni, isaret)
                    degisen.append((ad, m.group(1), yeni))
        if not var:
            uyari.append("%s metinde bulunamadı." % ad)
    gk = "".join(metin(p) for b, p in ps if b == "gk")
    eksik = [x for x in v.gk_numune if x not in gk]
    if eksik:
        uyari.append("Geri kazanım anlatımında geçmeyen numuneler var: %s. Bu paragrafı Word'de elle düzeltin." % ", ".join(eksik))
    olan = [re.match(r"[\d.,]+", d).group(0) for d in v.derisimler if re.match(r"[\d.,]+", d)]
    degisen += wr.derisim_metni(wd, [p for b, p in ps if b == "ta"], olan, isaret)
    for kod, ad in (("ta", "Tekrarlanabilirlik"), ("tu", "Ara kesinlik")):
        for b, p in ps:
            m = re.search(r"(\d+(?:,\d+)?),\s+(\d+(?:,\d+)?)\s+ve\s+(\d+(?:,\d+)?)\s*(?:ppm|mg/l)", metin(p), re.I) if b == kod else None
            if m and len(olan) == 3 and list(m.groups()) != olan:
                uyari.append('%s bölümünde "%s" yazıyor, Excel\'deki derişimler %s.' % (ad, m.group(0), ", ".join(olan)))
                break
    return degisen, uyari


# "NO numunesinin ... spike yapılarak AD, NO ... AD personelleri tarafından 7 adet ölçüm yapılmıştır."
_GK_CUMLE = re.compile(r"^\s*.*?spike yapılarak.*?personel\w*\s+tarafından\s+\d+\s+adet ölçüm yapılmıştır\.", re.S)
# "AD personeli sonucu 1 mg/L olarak bulunan NO numunesine 7 adet ölçüm yapmıştır."  (elle yazılmış ayrı cümle)
_GK_OZEL = re.compile(r"\s*[^.]*?\s+personeli sonucu\s+[\d.,]+\s*mg/L\s+olarak bulunan\s+(\S+)\s+numunesine\s+\d+\s+adet ölçüm yapmıştır\.", re.I)


def gk_cumlesi(wd, v, kisiler, isaret):
    """Geri kazanım anlatımının ilk cümlesini Excel'deki kişi, numune no, spike ve okuma sayısıyla yazar. Numunesi hâlâ Excel'de olan elle
    yazılmış 'personeli sonucu ... olarak bulunan' cümlesi olduğu gibi kalır; kişi çıkarıldıysa silinir. Döner: (notlar, uyarılar)"""
    p, m = next(((p, m) for b, p in bolumler(wd)[0] if b == "gk" and p.tag == w + "p" for m in [_GK_CUMLE.match(metin(p))] if m), (None, None))
    if p is None:
        return [], ["Geri kazanım anlatımındaki 'spike yapılarak ... personelleri tarafından' cümlesi bulunamadı; kişileri ve numuneleri elle düzeltin."]
    metni, d = metin(p), v.g.deger
    ozel = _GK_OZEL.match(metni, m.end())
    kalan_ozel = ozel and ozel.group(1) in v.gk_numune
    eski_adlar = re.findall(r"spike yapılarak\s+(.+?)(?=,\s|\s+personel)", m.group(0))
    ad_listesi, katilan, uyari, nosuz, parca = dict(kisiler), wr.katilan_adlari(wd), [], [], []
    for i, (k, r1, _r2) in enumerate(v.gk_blok):
        no = str(d(GK, "E3") or "").strip() if i == 0 else (str(d(GK, "B%d" % r1) or "").split(None, 1) + [""])[1].strip()
        if kalan_ozel and no == ozel.group(1):
            continue
        ad = ad_listesi.get(k)
        yazi = wr.ad_esle(k, ad, eski_adlar) or wr.ad_bicimle(ad or wr.ad_esle(k, None, katilan) or k)
        spike = d(GK, "D%d" % r1)
        if not no:
            nosuz.append(k)
        parca.append("%s numunesinin bilinen hedef değeri üzerine %s ppm spike yapılarak %s" % (
            no or "Havuz suyu", ("%g" % spike).replace(".", ",") if isinstance(spike, (int, float)) else "1", yazi))
    sayi = {r2 - r1 + 1 for _k, r1, r2 in v.gk_blok}
    yeni = "%s %s tarafından %d adet ölçüm yapılmıştır." % (", ".join(parca), "personelleri" if len(parca) > 1 else "personeli", max(sayi)) if parca else ""
    son = ozel.end() if ozel and not kalan_ozel else m.end()
    if nosuz:
        uyari.append("Geri kazanımda numune no yazılmamış: %s. Geri kazanım adımında kişinin kartına girip yazın, raporu yeniden hazırlayın." % ", ".join(nosuz))
    eski, notlar = metni[:son], []
    if eski.strip() != yeni:
        # sadece değişen kısım yazılır ki değişmeyen yerlerin biçimi kalsın, işaret bütün cümleye yayılmasın
        a = 0
        while a < min(len(eski), len(yeni)) and eski[a] == yeni[a]:
            a += 1
        while a and not eski[a - 1].isspace():
            a -= 1
        b = 0
        while b < min(len(eski), len(yeni)) - a and eski[-1 - b] == yeni[-1 - b]:
            b += 1
        while b and not eski[len(eski) - b].isspace():
            b -= 1
        wr.aralik_yaz(p, a, len(eski) - b, yeni[a:len(yeni) - b], isaret)
        notlar.append("Geri kazanım cümlesindeki kişiler ve numuneler Excel'e göre yazıldı.")
    wr.vurguyu_kaldir(p)
    return notlar, uyari


def basliklari_birlikte_tut(wd):
    """Bölüm başlığı ve tablo üstündeki açıklama sayfanın sonunda tek başına kalmasın (Word'ün 'sonrakiyle birlikte tut' özelliği)"""
    def tut(p):
        pp = p.find(w + "pPr")
        if pp is None:
            pp = wt.el("pPr")
            p.insert(0, pp)
        if pp.find(w + "keepNext") is None:
            pp.insert(1 if len(pp) and pp[0].tag == w + "pStyle" else 0, wt.el("keepNext"))
    for b in bolumler(wd)[1].values():
        o = b.getprevious()
        if o is not None and o.tag == w + "p" and re.match(r"\d+\.\d", metin(o).strip()) and len(metin(o)) < 60:      # 7.2.KESİNLİK + 7.2.1
            tut(o)
        e, n = b, 0
        while e is not None and e.tag == w + "p" and n < 5 and (n == 0 or not metin(e).strip()):
            tut(e)
            e, n = e.getnext(), n + 1
    for t in [t for t in wd.govde.findall(w + "tbl") if _kod(t)]:
        e, n = t.getprevious(), 0
        while e is not None and n < 4 and e.tag == w + "p" and len(metin(e)) < 90:
            tut(e)
            if metin(e).strip():
                break
            e, n = e.getprevious(), n + 1


# ---------------------------------------------------------------------------
def rapor_yenile(wd, v, kisiler, isaretli=(), ornekleme_isaretli=False, revizyon=None, eski_isaretler_kalksin=False, ek=None):
    isaretli = set(isaretli)
    if revizyon:
        if wr._revizyon_tablosu(wd)[1] is None:
            raise ValueError("Word'de revizyon tablosu bulunamadı.")
        if any(r[0] == revizyon["no"] for r in wr.revizyonlar(wd)):
            raise ValueError("Revizyon %s zaten tabloda var." % revizyon["no"])
    kaldirilan = wr.eski_isaretleri_kaldir(wd) if eski_isaretler_kalksin else 0
    yazilan, yok = tablolari_yaz(wd, v, isaretli, ornekleme_isaretli, eski_isaretler_kalksin)
    gk_not, gk_uyari = gk_cumlesi(wd, v, kisiler, isaret=bool(revizyon))
    degisen, uyari = metni_yaz(wd, v, isaret=bool(revizyon))
    ek_degisen, notlar = wr.ekleri_yaz(wd, ek, revizyon)
    degisen, notlar, uyari = degisen + ek_degisen, notlar + gk_not, gk_uyari + uyari
    uyari += wr.katilanlari_yaz(wd, kisiler, isaretli)
    if revizyon:
        wd.revizyon_ekle(wr._revizyon_tablosu(wd)[0], revizyon["no"], revizyon["sayfa"], revizyon["tarih"], revizyon["aciklama"] or [""])
        wd.baslik_revizyon(revizyon["no"], revizyon["tarih"])
    basliklari_birlikte_tut(wd)
    ic = wr.icindekileri_bagla(wd)
    wd.kullanilmayan_resimleri_at()
    if not v.kk_son:
        uyari.append("Kalite kontrol kartı boş ya da yüklenmemiş; Word'deki kart tablosu ve grafiği olduğu gibi bırakıldı.")
    uyari += v.uygunsuzlar()
    return {"tablolar": yazilan, "bulunamayan": yok, "degisen": degisen, "uyarilar": uyari, "kaldirilan": kaldirilan, "icindekiler": ic, "notlar": notlar}
