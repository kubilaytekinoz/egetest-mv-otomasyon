# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# EXCEL ALANI -> GERÇEK WORD TABLOSU
# Bir Excel alanını (ör. loq!B2:G17) aynı görünümde Word tablosuna çevirir:
#   yazı tipi, kalın/italik/altı çizili, renk, dolgu, kenarlık, birleşik hücre, hizalama, sayı biçimi.
# Değerler Excel'in hesapladığı sonuçlardır; burada hiçbir şey yeniden hesaplanmaz.
# Tablo, Word'deki eski resmin genişliğine göre küçültülür; sığmayan yazı kesilmez, biraz küçülür.
# ---------------------------------------------------------------------------
import colorsys
import datetime as dt
import io
import re
import zipfile

import openpyxl
from lxml import etree
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.styles.colors import COLOR_INDEX
from openpyxl.utils import get_column_letter

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
w = "{%s}" % W
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
TWIP_CM = 567.0                  # 1 cm = 567 twip (Word'ün ölçü birimi)
KENAR = 34                       # hücre içi yan boşluk (twip)
EN_KUCUK = 5.5                   # yazı bundan küçük olmaz (punto)
_KALINLIK = {"hair": 2, "thin": 4, "dotted": 4, "dashed": 4, "dashDot": 4, "medium": 8, "mediumDashed": 8, "thick": 12, "double": 4}
KLAVUZ = ("single", 2, "D0D0D0")  # Excel'in açık gri kılavuz çizgisi


def el(ad, _alt=(), **oz):
    e = etree.Element(w + ad)
    for k, v in oz.items():
        e.set(w + k, str(v))
    for a in _alt:
        if a is not None:
            e.append(a)
    return e


# ---------------------------------------------------------------------------
# Yazı genişliği ölçümü (punto). Programda Qt zaten açık; yoksa yaklaşık hesap yapılır.
# ---------------------------------------------------------------------------
_olculer = {}


def yazi_genisligi(yazi, font, punto, kalin=False):
    k = (font, kalin)
    if k not in _olculer:
        try:
            from PySide6.QtGui import QFont, QFontMetricsF, QGuiApplication
            if QGuiApplication.instance() is None:
                raise RuntimeError
            f = QFont(font)
            f.setPixelSize(100)
            f.setBold(bool(kalin))
            _olculer[k] = QFontMetricsF(f)
        except Exception:
            return len(yazi) * punto * .56
    return _olculer[k].horizontalAdvance(yazi) * punto / 100


# ---------------------------------------------------------------------------
# Sayı yazımı: Excel hücrede ne gösteriyorsa o
# ---------------------------------------------------------------------------
def _virgul(s):
    return s.replace(".", ",")


def genel_yaz(v, sigar=lambda s: True):
    """'General' biçimi: en çok 10-11 karakter; sütuna sığmıyorsa Excel gibi ondalıkları yuvarlar."""
    if float(v) == int(v) and abs(v) < 1e11:
        return str(int(v))
    if 0 < abs(v) < 1e-4:
        for n in range(5, -1, -1):
            s = "%.*E" % (n, v)
            m, u = s.split("E")
            s = _virgul((m.rstrip("0").rstrip(".") if "." in m else m) + "E" + u)
            if n == 0 or (len(s) <= 11 and sigar(s)):
                return s
    tam = len(str(int(abs(v))))
    for n in range(max(0, 10 - tam), -1, -1):
        s = "%.*f" % (n, v)
        s = _virgul(s.rstrip("0").rstrip(".") if "." in s else s)
        if n == 0 or sigar(s):
            return s


def deger_yaz(v, bicim, sigar=lambda s: True):
    """Hücre değeri -> Türkçe Excel'de görünen yazı."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "DOĞRU" if v else "YANLIŞ"
    b = re.sub(r'\[[^\]]*\]|"[^"]*"|\\.|_.|\*.', "", (bicim or "General").split(";")[0])
    if isinstance(v, (int, float)) and re.search(r"[ydYD]", b) and not re.search(r"[0#]", b):
        v = dt.datetime(1899, 12, 30) + dt.timedelta(days=float(v))
    if isinstance(v, (dt.datetime, dt.date)):
        if b.lower().startswith("dd/mm/yy") and "yyyy" not in b.lower():
            return v.strftime("%d.%m.%y")
        return "%d.%02d.%d" % (v.day, v.month, v.year)       # Türkçe Windows'ta kısa tarih
    if isinstance(v, (int, float)):
        yuzde = "%" in b
        if yuzde:
            v = v * 100
        if "E" in b:
            m = re.search(r"\.(0+)E", b)
            return _virgul("%.*E" % (len(m.group(1)) if m else 0, v))
        if not re.search(r"[0#]", b):
            return genel_yaz(v, sigar)
        m = re.search(r"\.([0#]+)", b)
        n = len(m.group(1)) if m else 0
        v = float(v)
        s = "%.*f" % (n, v + (1e-9 if v > 0 else -1e-9 if v < 0 else 0))     # Excel gibi: yarım yukarı yuvarlanır
        if float(s) == 0:
            s = s.lstrip("-")
        return _virgul(s) + ("%" if yuzde else "")
    return str(v)


# ---------------------------------------------------------------------------
# Excel'in görünümünü okuyan sınıf (sadece okur; dosyaya yazmaz)
# ---------------------------------------------------------------------------
def sadece_sayfalar(paket, adlar):
    """Excel içeriği, adlar dışındaki sayfalar boş: birkaç hücrenin biçimine bakılacaksa bütün dosya okunmasın"""
    birak = {yol for ad, yol in paket.sayfalar.items() if ad in adlar}
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as z:
        for ad, veri in paket.parcalar.items():
            if ad.startswith("xl/worksheets/_rels/"):
                continue                       # grafik ve resimler okunmasın
            if ad in paket.sayfalar.values():
                kok = etree.fromstring(etree.tostring(paket._xml(ad)))
                for x in list(kok):
                    if x.tag.rsplit("}", 1)[-1] not in ("sheetData", "cols", "mergeCells"):
                        kok.remove(x)
                    elif ad not in birak:
                        x.clear() if x.tag.endswith("}sheetData") else kok.remove(x)
                veri = etree.tostring(kok)
            z.writestr(ad, veri)
    return out.getvalue()


class ExcelGorunum:
    def __init__(self, xlsx_bytes):
        # biri hesaplanmış değerler, diğeri zengin metin (X LOQ gibi alt simgeli başlıklar) için
        self.wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True, rich_text=True)
        self.tema = ["FFFFFF", "000000", "EEECE1", "1F497D", "4F81BD", "C0504D", "9BBB59", "8064A2", "4BACC6", "F79646"]
        if self.wb.loaded_theme:
            kok = etree.fromstring(self.wb.loaded_theme)
            s = next((x for x in kok.iter() if isinstance(x.tag, str) and x.tag.endswith("}clrScheme")), None)
            if s is not None:
                r = [(x[0].get("lastClr") or x[0].get("val")) for x in s]
                self.tema = [r[1], r[0], r[3], r[2]] + r[4:]

    def renk(self, c):
        """'RRGGBB' ya da None (otomatik)"""
        if c is None:
            return None
        if c.type == "rgb" and isinstance(c.rgb, str):
            t = c.rgb[-6:]
        elif c.type == "indexed" and c.indexed < 64:
            t = COLOR_INDEX[c.indexed][-6:]
        elif c.type == "theme" and c.theme is not None and c.theme < len(self.tema):
            t = self.tema[c.theme]
        else:
            return None
        if c.tint:
            h, l, s = colorsys.rgb_to_hls(*(int(t[i:i + 2], 16) / 255 for i in (0, 2, 4)))
            l = l * (1 + c.tint) if c.tint < 0 else l * (1 - c.tint) + c.tint
            t = "".join("%02X" % round(x * 255) for x in colorsys.hls_to_rgb(h, l, s))
        return t.upper()

    def deger(self, sayfa, ref):
        v = self.wb[sayfa][ref].value
        return str(v) if isinstance(v, CellRichText) else v

    def sutun_px(self, sayfa, c):
        s = self.wb[sayfa]
        for k, d in s.column_dimensions.items():
            if (d.min or 0) <= c <= (d.max or 0):
                return 0 if d.hidden else round(d.width * 7) if d.width else 64
        return round((s.sheet_format.defaultColWidth or 9.140625) * 7)

    def satir_pt(self, sayfa, r):
        s = self.wb[sayfa]
        d = s.row_dimensions[r] if r in s.row_dimensions else None
        if d is not None and d.hidden:
            return 0
        return (d.height if d is not None and d.height else None) or s.sheet_format.defaultRowHeight or 15

    def isaretli(self, sayfa, ref):
        """Laboratuvarın 'son revizyonda değişti' işareti: italik + altı çizili."""
        f = self.wb[sayfa][ref].font
        return bool(f and f.i and f.u)


def _font_adi(ad):
    return re.sub(r" (Tur|CE|TUR)$", "", ad or "Calibri")


def _sutunlari_ayarla(g, sayfa, S, R, twip, pt):
    """Her sütun en uzun kelimesine / sayısına yetsin; gereken yer, bol yeri olan sütunlardan alınır."""
    s = g.wb[sayfa]
    ic = {(r, c) for m in s.merged_cells.ranges if m.max_col > m.min_col for r in range(m.min_row, m.max_row + 1)
          for c in range(m.min_col, m.max_col + 1)}
    gerek = []
    for c in S:
        en = 0
        for r in R:
            x = s.cell(r, c)
            if x.value is None or (r, c) in ic:
                continue
            for k in str(deger_yaz(x.value, x.number_format, lambda q: len(q) <= 7)).split():
                en = max(en, yazi_genisligi(k, _font_adi(x.font.name), pt, x.font.b) * 20 * 1.04 + 2 * KENAR + 10)
        gerek.append(en)
    acik = sum(max(0, a - t) for a, t in zip(gerek, twip))
    bol = sum(max(0, t - a) for a, t in zip(gerek, twip))
    if not acik or bol <= acik:
        return twip
    yeni = [round(a if a > t else t - (t - a) * acik / bol) for a, t in zip(gerek, twip)]
    yeni[-1] += sum(twip) - sum(yeni)
    return yeni


def tablo_yap(g, sayfa, alan, genislik, yukseklik=None, kimlik="", girinti=0, isaret=None, kardes=None,
              isaretleri_sil=False, klavuz=True, en_kucuk=EN_KUCUK, denklem=None, sutun_ayarla=False, uzayabilir=False, en_cok=21.0):
    """alan: (ilk sütun, ilk satır, son sütun, son satır). genislik/yukseklik: cm (eski resmin ölçüsü).
    isaret: {(satır, sütun): True/False} -> kalın+italik+altı çizili yap / kaldır
    kardes: {(satır, sütun): (satır, sütun)} -> işareti kalkan hücre hangi hücre gibi görünsün
    denklem: {(satır, sütun, satır2, sütun2): OMML elemanı} -> hücre alanına denklem koyar
    sutun_ayarla: çok sütunlu tabloda kelime ve tarihler bölünmesin diye dar sütunlar biraz genişletilir
    uzayabilir: satır sayısı artabilen tablo; gerekirse eski resimden uzun olur
    Döner: <w:tbl>"""
    s = g.wb[sayfa]
    c1, r1, c2, r2 = alan
    isaret, kardes, denklem = isaret or {}, kardes or {}, denklem or {}
    S = [c for c in range(c1, c2 + 1) if g.sutun_px(sayfa, c)]
    R = [r for r in range(r1, r2 + 1) if g.satir_pt(sayfa, r)]
    px = [g.sutun_px(sayfa, c) for c in S]
    dogal_pt = [g.satir_pt(sayfa, r) for r in R]
    top = genislik * TWIP_CM
    twip = [round(x * top / sum(px)) for x in px]
    twip[-1] += round(top) - sum(twip)
    if sutun_ayarla:
        twip = _sutunlari_ayarla(g, sayfa, S, R, twip, en_kucuk)
    kx = top / 15 / sum(px)                        # 1 px = 15 twip
    ky = kx
    if yukseklik:
        ky = min(kx, yukseklik * 28.35 / sum(dogal_pt))
        # satırlar arttıysa (4-5 analist) tabloyu eski resmin boyuna sıkıştırma; okunacak kadar uzasın
        if uzayabilir:
            ky = max(ky, min(.75 * kx, 19.5 * 28.35 / sum(dogal_pt)))
    ky = min(ky, en_cok * 28.35 / sum(dogal_pt))

    # ---- birleşik hücreler: (r,c) -> (r son, c son)   ve içeride kalanlar ----
    bas, ic = {}, {}

    def birlestir(a, b, c, d):                     # satır a..c, sütun b..d
        rr, cc = [x for x in R if a <= x <= c], [x for x in S if b <= x <= d]
        if not rr or not cc:
            return
        bas[(rr[0], cc[0])] = (rr[-1], cc[-1], (a, b))
        for x in rr:
            for y in cc:
                if (x, y) != (rr[0], cc[0]):
                    ic[(x, y)] = (rr[0], cc[0])
    for m in s.merged_cells.ranges:
        if m.min_row <= r2 and m.max_row >= r1 and m.min_col <= c2 and m.max_col >= c1:
            birlestir(m.min_row, m.min_col, m.max_row, m.max_col)
    for (a, b, c, d) in denklem:
        birlestir(a, b, c, d)

    def kaynak(r, c):
        """Birleşik alanın değeri sol üst hücrededir (alanın dışında kalsa bile)."""
        return bas[(r, c)][2] if (r, c) in bas else (r, c)

    def dolgu(r, c):
        f = s.cell(r, c).fill
        return g.renk(f.fgColor) if f is not None and f.fill_type == "solid" else None

    def bos(r, c):
        return s.cell(r, c).value is None and (r, c) not in ic and (r, c) not in bas

    # ---- yazı küçültme oranı: satır yüksekliğine de sığsın ----
    kf = kx
    for r, h in zip(R, dogal_pt):
        for c in S:
            x = s.cell(r, c)
            if x.value is not None and not x.alignment.wrap_text and (r, c) not in bas and x.font.sz and h >= x.font.sz * 1.2:
                kf = min(kf, h * ky / (1.23 * x.font.sz))

    def font(r, c):
        x = s.cell(*kaynak(r, c)).font
        d = {"ad": _font_adi(x.name), "sz": x.sz or 11, "b": bool(x.b), "i": bool(x.i),
             "u": bool(x.u) and x.u != "none", "renk": g.renk(x.color)}
        eski = d["i"] and d["u"]
        ist = isaret.get((r, c))
        if ist:
            d["b"] = d["i"] = d["u"] = True
        elif eski and (ist is False or isaretleri_sil):
            d["i"] = d["u"] = False
            k = kardes.get((r, c))
            d["b"] = bool(s.cell(*k).font.b) if k else False
        return d

    def genislikte(c, son):
        return sum(t for t, x in zip(twip, S) if c <= x <= son)

    # ---- hücre içerikleri ----
    icerik = {}
    for r in R:
        for c in S:
            if (r, c) in ic:
                continue
            x = s.cell(*kaynak(r, c))
            v = x.value
            if v is None or v == "":
                continue
            f = font(r, c)
            son = bas[(r, c)][1] if (r, c) in bas else c
            sutun_son = son
            al = x.alignment.horizontal
            sayi = isinstance(v, (int, float, dt.datetime, dt.date)) and not isinstance(v, bool)
            if al in (None, "general"):
                al = "right" if sayi else "left"
            if al == "centerContinuous":               # Excel: seçim boyunca ortala
                al = "center"
                while sutun_son < c2 and bos(r, sutun_son + 1) and s.cell(r, sutun_son + 1).alignment.horizontal == "centerContinuous":
                    sutun_son += 1
            donuk = x.alignment.textRotation == 90
            pt = max(en_kucuk, round(f["sz"] * kf * 2) / 2)
            yer = lambda b: (genislikte(c, b) - 2 * KENAR) / 20.0
            olc = lambda t, p: yazi_genisligi(t, f["ad"], p, f["b"])
            if sayi:
                t = deger_yaz(v, x.number_format, lambda q: olc(q, pt) <= yer(sutun_son))
            else:
                t = str(v)
            if not donuk:
                if x.alignment.wrap_text:
                    ihtiyac = max((olc(k, pt) for k in t.split()), default=0)      # en uzun kelime bölünmesin
                else:
                    ihtiyac = olc(t, pt)
                    if not sayi and al in ("left", "center"):       # Excel'de uzun yazı boş komşu hücrelere taşar
                        while ihtiyac > yer(sutun_son) and sutun_son < c2 and (r, c) not in bas and bos(r, sutun_son + 1) \
                                and not s.cell(r, sutun_son).border.right.style and not s.cell(r, sutun_son + 1).border.left.style:
                            sutun_son += 1
                if ihtiyac > yer(sutun_son) > 0:
                    pt = max(min(pt, 4.5 if sayi else en_kucuk), int(pt * yer(sutun_son) / ihtiyac * 2) / 2.0)
            if sutun_son > son and (r, c) not in bas:
                birlestir(r, c, r, sutun_son)
            icerik[(r, c)] = (v, t, f, pt, al, donuk)

    # ---- kenarlıklar: komşu iki hücreden kalın olan geçerli ----
    def cizgi(a, b, dolu):
        en = None
        for x in (a, b):
            if x is not None and x.style:
                k = ("double" if x.style == "double" else "single", _KALINLIK.get(x.style, 4), g.renk(x.color) or "000000")
                if en is None or k[1] > en[1]:
                    en = k
        if en:
            return en
        return KLAVUZ if klavuz and not dolu else None

    def kenar(r, c, yon):
        rr, cc = {"ust": (r - 1, c), "alt": (r + 1, c), "sol": (r, c - 1), "sag": (r, c + 1)}[yon]
        if (rr, cc) != (r, c) and (ic.get((rr, cc), (rr, cc)) == ic.get((r, c), (r, c))) and r1 <= rr <= r2 and c1 <= cc <= c2:
            return None                                # birleşik alanın içi
        a = getattr(s.cell(r, c).border, {"ust": "top", "alt": "bottom", "sol": "left", "sag": "right"}[yon])
        b, d2 = None, None
        if rr >= 1 and cc >= 1:
            b = getattr(s.cell(rr, cc).border, {"ust": "bottom", "alt": "top", "sol": "right", "sag": "left"}[yon])
            d2 = dolgu(rr, cc)
        return cizgi(a, b, dolgu(r, c) or d2)

    satirlar = []
    uzunluk = sum(dogal_pt) * ky / 28.35
    birlikte = uzunluk <= en_cok + .1                  # sayfaya sığan tablo, resim gibi bölünmeden dursun
    for ri, (r, h) in enumerate(zip(R, dogal_pt)):
        tr = el("tr", [el("trPr", [el("cantSplit"), el("trHeight", val=round(h * ky * 20), hRule="atLeast")])])
        for c in S:
            sahip = ic.get((r, c), (r, c))
            if sahip[1] != c:
                continue                               # yatay birleşimin devamı
            ust = sahip[0] == r
            son_r, son_c = (bas[sahip][0], bas[sahip][1]) if sahip in bas else (r, c)
            cs = [x for x in S if c <= x <= son_c]
            pr = el("tcPr", [el("tcW", w=genislikte(c, son_c), type="dxa")])
            if len(cs) > 1:
                pr.append(el("gridSpan", val=len(cs)))
            if son_r > sahip[0]:
                pr.append(el("vMerge", val="restart") if ust else el("vMerge"))
            kn = el("tcBorders")
            for ad, yon, hucre in (("top", "ust", (r, c)), ("left", "sol", (r, c)), ("bottom", "alt", (r, c)), ("right", "sag", (r, son_c))):
                k = kenar(*hucre, yon)
                kn.append(el(ad, val=k[0], sz=k[1], space=0, color=k[2]) if k else el(ad, val="nil"))
            pr.append(kn)
            d = dolgu(*kaynak(*sahip)) if sahip in bas else dolgu(r, c)
            if d:
                pr.append(el("shd", val="clear", color="auto", fill=d))
            x = s.cell(*kaynak(*sahip))
            ick = icerik.get(sahip) if ust else None
            if icerik.get(sahip, [0] * 6)[5]:
                pr.append(el("textDirection", val="btLr"))
                pr.append(el("vAlign", val="center"))
            else:
                pr.append(el("vAlign", val={"center": "center", "top": "top", "distributed": "center", "justify": "center"}.get(x.alignment.vertical, "bottom")))
            pp = el("pPr")
            if birlikte and ri < len(R) - 1:
                pp.append(el("keepNext"))
            pp.append(el("spacing", before=0, after=0, line=240, lineRule="auto"))
            pp.append(el("ind", left=0, right=0, firstLine=0))
            pp.append(el("jc", val=ick[4] if ick else "left"))
            p = el("p", [pp])
            om = next((v for k, v in denklem.items() if (k[0], k[1]) == sahip), None) if ust else None
            if om is not None:
                pp.find(w + "jc").set(w + "val", "center")
                p.append(om)
            elif ick:
                v, t, f, pt, _al, _d = ick
                if isinstance(v, CellRichText):        # X LOQ gibi parça parça biçimli yazı
                    for pa in v:
                        if isinstance(pa, TextBlock):
                            q = pa.font
                            p.append(_run(pa.text, dict(f, ad=_font_adi(q.rFont) if q.rFont else f["ad"], b=bool(q.b), i=bool(q.i) or f["i"]),
                                          pt * (q.sz or f["sz"]) / f["sz"], q.vertAlign))
                        else:
                            p.append(_run(str(pa), f, pt))
                else:
                    p.append(_run(t, f, pt))
            else:
                p.append(el("r", [el("rPr", [el("sz", val=8), el("szCs", val=8)])]))
                pp.append(el("rPr", [el("sz", val=8), el("szCs", val=8)]))
            tr.append(el("tc", [pr, p]))
        satirlar.append(tr)
    if not birlikte and len(satirlar) > 3:             # sayfaya sığmayan tabloda ilk satır her sayfada tekrarlanır
        satirlar[0].find(w + "trPr").append(el("tblHeader"))
    tp = el("tblPr", [el("tblW", w=round(top), type="dxa"), el("tblInd", w=girinti + KENAR, type="dxa"), el("tblLayout", type="fixed"),
                      el("tblCellMar", [el("left", w=KENAR, type="dxa"), el("right", w=KENAR, type="dxa")]),
                      el("tblLook", val="0000"), el("tblCaption", val=kimlik) if kimlik else None])
    return el("tbl", [tp, el("tblGrid", [el("gridCol", w=t) for t in twip])] + satirlar)


def _run(t, f, pt, simge=None):
    rp = el("rPr", [el("rFonts", ascii=f["ad"], hAnsi=f["ad"], eastAsia=f["ad"], cs=f["ad"])])
    for k in ("b", "i"):
        if f[k]:
            rp.append(el(k))
            rp.append(el(k + "Cs"))
    if f["renk"] and f["renk"] != "000000":
        rp.append(el("color", val=f["renk"]))
    n = max(8, round(pt * 2))
    rp.append(el("sz", val=n))
    rp.append(el("szCs", val=n))
    if f["u"]:
        rp.append(el("u", val="single"))
    if simge in ("subscript", "superscript"):
        rp.append(el("vertAlign", val=simge))
    r = el("r", [rp])
    for i, parca in enumerate(re.split(r"\r?\n", t)):
        if i:
            r.append(el("br"))
        x = el("t")
        x.text = parca
        x.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        r.append(x)
    return r


def loq_denklemi(punto=8):
    """s = X_LQ · √n / (3 · t_f;α)   (Word'ün kendi denklemi; resimdeki formülün aynısı)"""
    rp = ('<w:rPr xmlns:w="%s"><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:i/><w:sz w:val="%d"/></w:rPr>' % (W, round(punto * 2)))
    r = lambda t: "<m:r>%s<m:t>%s</m:t></m:r>" % (rp, t)
    alt = lambda a, b: "<m:sSub><m:e>%s</m:e><m:sub>%s</m:sub></m:sSub>" % (r(a), r(b))
    return etree.fromstring('<m:oMath xmlns:m="%s">%s<m:f><m:num>%s%s<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>%s</m:e></m:rad></m:num>'
                            '<m:den>%s%s</m:den></m:f></m:oMath>' % (M, r("s = "), alt("X", "LQ"), r(" × "), r("n"), r("3 × "), alt("t", "f;α")))


def sutun_harfi(c):
    return get_column_letter(c)
