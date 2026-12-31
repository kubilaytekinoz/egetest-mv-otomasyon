# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# EXCEL'E SÜTUN / SATIR EKLEME - ÇIKARMA  (Excel'in "Ekle" / "Sil" komutu gibi)
#
# Neden lazım? Analist sayısı her validasyonda farklı olabilir (1, 2, 3, 4 ...).
# Şablondaki tabloyu o sayıya göre genişletip daraltırız; formüller bozulmaz:
#   - kaydırılan hücrelere başvuran BÜTÜN formüller (başka sayfalardakiler de) güncellenir
#   - aralıklar Excel'deki gibi genişler / daralır:  SUM(B34:J34) -> SUM(B34:M34)
#   - silinen hücreye tek başına başvuran formül #REF! olur (Excel ne yaparsa o)
#   - birleştirilmiş hücreler (B3:D3), sütun genişlikleri de kayar
#
# "Bant": işlem sadece belli satırlarda yapılır (Excel'de "hücreleri ekle, sağa kaydır").
# Böylece tablonun üstündeki D1 gibi ayrı hücreler yerinde kalır.
#
# Yeni eklenen sütun, yanındaki bir analist sütununun kopyasıdır (biçim + sabitler + formüller).
# Kopyalanan formülde sadece KENDİ SÜTUNUNA olan başvurular yeni sütuna taşınır
# (AVERAGE(C6:C12) -> AVERAGE(D6:D12)); D1 gibi ortak hücrelere olan başvurular aynen kalır.
# ---------------------------------------------------------------------------
import copy
import re

from lxml import etree
from openpyxl.formula.tokenizer import Tokenizer, Token
from openpyxl.formula.translate import Translator
from openpyxl.utils import column_index_from_string as sutun_no, get_column_letter as sutun_harf

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
N = "{%s}" % NS
REF_HATA = "#REF!"

# 'Sayfa adı'!$A$1:B2  ->  sayfa, adres
_SAYFALI = re.compile(r"^(?:(?:'((?:[^']|'')+)'|([^'!:]+))!)?(.+)$")
_HUCRE = re.compile(r"^(\$?)([A-Z]{1,3})(\$?)(\d+)$")
_SUTUNLAR = re.compile(r"^(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3})$")
_SATIRLAR = re.compile(r"^(\$?)(\d+):(\$?)(\d+)$")


# ---------------------------------------------------------------------------
# Kaydırma kuralı (tek boyutta)
# ---------------------------------------------------------------------------
class Islem:
    """eksen: 'sutun' ya da 'satir'.  p: işlemin başladığı sütun/satır (1'den başlar).
    k > 0: p'den itibaren k tane EKLE (p ve sonrası k kayar).
    k < 0: p, p+1, ... p+|k|-1 SİL (sonrakiler geri kayar).
    bant: (ilk, son) diğer eksende hangi satırlar/sütunlar etkilenir; None = hepsi.
    uzat: ekleme bir aralığın hemen SONUNA yapılıyorsa (p = son + 1) bu aralık da genişlesin:
          aralığın sonu 'uzat' olan ve en az iki sütunluk aralıklar (tek sütunlu grup büyütülürken)."""

    def __init__(self, eksen, p, k, bant=None, uzat=None):
        self.eksen, self.p, self.k, self.bant, self.uzat = eksen, p, k, bant, uzat

    def bantta(self, a, b):
        """Diğer eksendeki [a, b] aralığı bandın tamamen içinde mi? (None = sonsuz)"""
        if self.bant is None:
            return True
        if a is None or b is None:
            return False
        return self.bant[0] <= a and b <= self.bant[1]

    def bant_disinda(self, a, b):
        if self.bant is None or a is None or b is None:
            return False
        return b < self.bant[0] or a > self.bant[1]

    def tek(self, x):
        """Tek bir hücrenin yeni konumu; silindiyse None."""
        p, k = self.p, self.k
        if k > 0:
            return x + k if x >= p else x
        d = -k
        if x < p:
            return x
        if x <= p + d - 1:
            return None
        return x - d

    def aralik(self, a, b):
        """[a, b] aralığının yeni hali; tamamen silindiyse None."""
        p, k = self.p, self.k
        if k > 0:
            a2 = a + k if a >= p else a
            b2 = b + k if b >= p else b
            if self.uzat is not None and b == self.uzat and a < b and p == b + 1:
                b2 = b + k
            return a2, b2
        d = -k
        son = p + d - 1
        a2 = a if a < p else (p if a <= son else a - d)
        b2 = b if b < p else (p - 1 if b <= son else b - d)
        if b2 < a2:
            return None
        return a2, b2


def _adres_donustur(adres, isl):
    """'B6:B12', '$D$1', 'B:B' ... için yeni adres (ya da '#REF!')."""
    sutun = isl.eksen == "sutun"
    m = _HUCRE.match(adres)
    if m:
        c, r = sutun_no(m.group(2)), int(m.group(4))
        ana, diger = (c, r) if sutun else (r, c)
        if not isl.bantta(diger, diger):
            return adres
        y = isl.tek(ana)
        if y is None:
            return REF_HATA
        c, r = (y, r) if sutun else (c, y)
        return "%s%s%s%d" % (m.group(1), sutun_harf(c), m.group(3), r)
    if ":" in adres:
        s1, s2 = adres.split(":", 1)
        m1, m2 = _HUCRE.match(s1), _HUCRE.match(s2)
        if m1 and m2:
            c1, r1, c2, r2 = sutun_no(m1.group(2)), int(m1.group(4)), sutun_no(m2.group(2)), int(m2.group(4))
            if sutun:
                ana, diger = (c1, c2), (r1, r2)
            else:
                ana, diger = (r1, r2), (c1, c2)
            if not isl.bantta(*diger):
                return adres      # bandın dışı (ya da bandı aşan aralık): dokunulmaz
            y = isl.aralik(*ana)
            if y is None:
                return REF_HATA
            if sutun:
                c1, c2 = y
            else:
                r1, r2 = y
            return "%s%s%s%d:%s%s%s%d" % (m1.group(1), sutun_harf(c1), m1.group(3), r1,
                                          m2.group(1), sutun_harf(c2), m2.group(3), r2)
        ms = _SUTUNLAR.match(adres)
        if ms and sutun and isl.bant is None:
            y = isl.aralik(sutun_no(ms.group(2)), sutun_no(ms.group(4)))
            if y is None:
                return REF_HATA
            return "%s%s:%s%s" % (ms.group(1), sutun_harf(y[0]), ms.group(3), sutun_harf(y[1]))
        mr = _SATIRLAR.match(adres)
        if mr and not sutun and isl.bant is None:
            y = isl.aralik(int(mr.group(2)), int(mr.group(4)))
            if y is None:
                return REF_HATA
            return "%s%d:%s%d" % (mr.group(1), y[0], mr.group(3), y[1])
    return adres


def formul_donustur(formul, formulun_sayfasi, hedef_sayfa, isl):
    """Formüldeki hedef sayfaya ait başvuruları kaydırır. formul '=' ile ya da '=' olmadan."""
    esit = formul.startswith("=")
    tok = Tokenizer(formul if esit else "=" + formul)
    degisti = False
    for t in tok.items:
        if t.type != Token.OPERAND or t.subtype != Token.RANGE:
            continue
        m = _SAYFALI.match(t.value)
        if not m:
            continue
        sayfa = (m.group(1) or "").replace("''", "'") or m.group(2)
        if (sayfa or formulun_sayfasi) != hedef_sayfa:
            continue
        adres = m.group(3)
        yeni = _adres_donustur(adres, isl)
        if yeni != adres:
            degisti = True
            on = t.value[: len(t.value) - len(adres)]
            t.value = REF_HATA if yeni == REF_HATA else on + yeni
    if not degisti:
        return formul
    out = "".join(t.value for t in tok.items)
    return ("=" + out) if esit else out


def _kendi_sutununa_tasi(formul, kaynak, hedef, eksen, bant=None):
    """Kopyalanan formülde kaynak sütuna (satıra) olan göreli başvuruları hedefe taşır, diğerleri kalır.
    bant: sadece bu satırlardaki (sütunlardaki) başvurular taşınır; tablonun dışındaki D1 gibi ortak
    hücreler kaynakla aynı sütunda olsa bile yerinde kalır."""
    tok = Tokenizer("=" + formul)
    for t in tok.items:
        if t.type != Token.OPERAND or t.subtype != Token.RANGE or "!" in t.value:
            continue

        def tasi(parca):
            m = _HUCRE.match(parca)
            if not m:
                return parca
            if bant and not (bant[0] <= (int(m.group(4)) if eksen == "sutun" else sutun_no(m.group(2))) <= bant[1]):
                return parca
            if eksen == "sutun" and not m.group(1) and sutun_no(m.group(2)) == kaynak:
                return "%s%s%d" % (sutun_harf(hedef), m.group(3), int(m.group(4)))
            if eksen == "satir" and not m.group(3) and int(m.group(4)) == kaynak:
                return "%s%s%s%d" % (m.group(1), m.group(2), m.group(3), hedef)
            return parca
        parcalar = t.value.split(":")
        if eksen == "sutun" and len(parcalar) == 2:
            m1, m2 = _HUCRE.match(parcalar[0]), _HUCRE.match(parcalar[1])
            # sadece tek sütunluk aralıklar (B6:B12) taşınır; B24:G24 gibi geniş aralıklar kalır
            if not (m1 and m2 and m1.group(2) == m2.group(2)):
                continue
        if eksen == "satir" and len(parcalar) == 2:
            m1, m2 = _HUCRE.match(parcalar[0]), _HUCRE.match(parcalar[1])
            if not (m1 and m2 and m1.group(4) == m2.group(4)):
                continue
        t.value = ":".join(tasi(x) for x in parcalar)
    return "".join(t.value for t in tok.items)


# ---------------------------------------------------------------------------
# Paket üzerinde işlemler
# ---------------------------------------------------------------------------
def _ref(c, r):
    return "%s%d" % (sutun_harf(c), r)


def _ayir(ref):
    m = re.match(r"([A-Z]+)(\d+)", ref)
    return sutun_no(m.group(1)), int(m.group(2))


def paylasimli_formulleri_ac(paket, sayfa):
    """Paylaşımlı formülleri (t="shared") her hücreye ayrı ayrı yazar; kaydırma ancak böyle güvenli."""
    kok = paket._xml(paket.sayfalar[sayfa])
    ana = {}
    for f in kok.iter(N + "f"):
        if f.get("t") == "shared" and f.get("ref") and f.text:
            ana[f.get("si")] = (f.text, f.getparent().get("r"))
    for f in list(kok.iter(N + "f")):
        if f.get("t") != "shared":
            continue
        si = f.get("si")
        if si in ana:
            metin, koken = ana[si]
            hucre = f.getparent().get("r")
            f.text = Translator("=" + metin, origin=koken).translate_formula(hucre)[1:]
        for a in ("t", "ref", "si"):
            if a in f.attrib:
                del f.attrib[a]
    paket.degisen.add(paket.sayfalar[sayfa])


def _calcchain_kaldir(paket):
    """calcChain.xml hücre listesi tutar; kayan hücrelerde Excel 'onarım' ister. Silinir, Excel yeniden kurar."""
    yol = "xl/calcChain.xml"
    if yol not in paket.parcalar:
        return
    del paket.parcalar[yol]
    paket._agaclar.pop(yol, None)
    paket.sira = [i for i in paket.sira if i.filename != yol]
    for parca, ad in (("xl/_rels/workbook.xml.rels", "calcChain"), ("[Content_Types].xml", "calcChain")):
        k = etree.fromstring(paket.parcalar[parca])
        for e in list(k):
            if ad in (e.get("Target", "") + e.get("PartName", "")):
                k.remove(e)
        paket.parca_yaz(parca, etree.tostring(k, xml_declaration=True, encoding="UTF-8", standalone=True))


def kaydir(paket, sayfa, isl, kaynak=None, kopya_bandi=None):
    """Bir sayfada sütun/satır ekler ya da siler; bütün formülleri ve yapıları günceller.
    kaynak: eklenen sütunlar hangi sütunun kopyası olsun (yeni koordinatlarda). kopya_bandi: hangi satırlar kopyalansın."""
    sutun = isl.eksen == "sutun"
    _calcchain_kaldir(paket)
    for ad in paket.sayfalar:
        paylasimli_formulleri_ac(paket, ad)

    # 1) bütün sayfalardaki formüller
    for ad, yol in paket.sayfalar.items():
        kok = paket._xml(yol)
        for f in kok.iter(N + "f"):
            if f.text:
                yeni = formul_donustur(f.text, ad, sayfa, isl)
                if yeni != f.text:
                    f.text = yeni
                    paket.degisen.add(yol)
    wb = paket._xml("xl/workbook.xml")
    for dn in wb.iter(N + "definedName"):
        if dn.text:
            yeni = formul_donustur(dn.text, None, sayfa, isl)
            if yeni != dn.text:
                dn.text = yeni
                paket.degisen.add("xl/workbook.xml")

    # 2) hücreleri taşı
    yol = paket.sayfalar[sayfa]
    kok = paket._xml(yol)
    sd = kok.find(N + "sheetData")
    if sutun:
        for row in sd.iterchildren(N + "row"):
            r = int(row.get("r"))
            if not isl.bantta(r, r):
                continue
            for c in list(row.iterchildren(N + "c")):
                cn, _ = _ayir(c.get("r"))
                y = isl.tek(cn)
                if y is None:
                    row.remove(c)
                else:
                    c.set("r", _ref(y, r))
            if "spans" in row.attrib:
                del row.attrib["spans"]
    elif isl.bant is not None:
        # sadece banttaki sütunlar (ör. A:E) kayar; aynı satırlardaki yan tablolar yerinde kalır
        tasinan = []
        for row in list(sd.iterchildren(N + "row")):
            r = int(row.get("r"))
            if r < isl.p:
                continue
            for c in list(row.iterchildren(N + "c")):
                cn, _ = _ayir(c.get("r"))
                if isl.bant[0] <= cn <= isl.bant[1]:
                    row.remove(c)
                    y = isl.tek(r)
                    if y is not None:
                        tasinan.append((y, cn, c))
        for y, cn, c in tasinan:
            c.set("r", _ref(cn, y))
            _hucreyi_yerlestir(_satiri_bul(sd, y), c)
    else:
        for row in list(sd.iterchildren(N + "row")):
            r = int(row.get("r"))
            y = isl.tek(r)
            if y is None:
                sd.remove(row)
                continue
            row.set("r", str(y))
            for c in row.iterchildren(N + "c"):
                cn, _ = _ayir(c.get("r"))
                c.set("r", _ref(cn, y))

    # 3) eklenen yerleri kaynağın kopyasıyla doldur
    if isl.k > 0 and kaynak is not None:
        yeni_yerler = range(isl.p, isl.p + isl.k)
        if sutun:
            for row in sd.iterchildren(N + "row"):
                r = int(row.get("r"))
                if kopya_bandi and not (kopya_bandi[0] <= r <= kopya_bandi[1]):
                    continue
                if not isl.bantta(r, r):
                    continue
                kc = next((c for c in row.iterchildren(N + "c") if _ayir(c.get("r"))[0] == kaynak), None)
                if kc is None:
                    continue
                for hedef in yeni_yerler:
                    yc = copy.deepcopy(kc)
                    yc.set("r", _ref(hedef, r))
                    f = yc.find(N + "f")
                    if f is not None and f.text:
                        f.text = _kendi_sutununa_tasi(f.text, kaynak, hedef, "sutun", kopya_bandi or isl.bant)
                        v = yc.find(N + "v")
                        if v is not None:
                            yc.remove(v)
                    _hucreyi_yerlestir(row, yc)
        else:
            kaynak_row = next((x for x in sd.iterchildren(N + "row") if int(x.get("r")) == kaynak), None)
            if kaynak_row is not None and isl.bant is not None:
                for kc in [c for c in kaynak_row.iterchildren(N + "c")
                           if isl.bant[0] <= _ayir(c.get("r"))[0] <= isl.bant[1]]:
                    for hedef in yeni_yerler:
                        yc = copy.deepcopy(kc)
                        yc.set("r", _ref(_ayir(kc.get("r"))[0], hedef))
                        f = yc.find(N + "f")
                        if f is not None and f.text:
                            f.text = _kendi_sutununa_tasi(f.text, kaynak, hedef, "satir", isl.bant)
                        _hucreyi_yerlestir(_satiri_bul(sd, hedef), yc)
            elif kaynak_row is not None:
                for hedef in yeni_yerler:
                    yr = copy.deepcopy(kaynak_row)
                    yr.set("r", str(hedef))
                    for c in yr.iterchildren(N + "c"):
                        cn, _ = _ayir(c.get("r"))
                        c.set("r", _ref(cn, hedef))
                        f = c.find(N + "f")
                        if f is not None and f.text:
                            f.text = _kendi_sutununa_tasi(f.text, kaynak, hedef, "satir")
                    _satiri_yerlestir(sd, yr)

    # 4) birleştirilmiş hücreler
    mc = kok.find(N + "mergeCells")
    if mc is not None:
        for m in list(mc):
            yeni = _adres_donustur(m.get("ref"), isl)
            if yeni == REF_HATA or ":" not in yeni or yeni.split(":")[0] == yeni.split(":")[1]:
                mc.remove(m)
            else:
                m.set("ref", yeni)
        mc.set("count", str(len(mc)))
        if not len(mc):
            kok.remove(mc)

    # 4b) kayan satırlardaki resimler (ör. formül resmi) yazılarla birlikte kaysın
    if not sutun:
        _resimleri_kaydir(paket, yol, isl)

    # 5) sütun genişlikleri
    if sutun:
        _genislikleri_kaydir(kok, isl, kaynak)

    # 6) seçim / boyut bilgisi (geçersiz kalmasın)
    for sel in kok.iter(N + "selection"):
        sel.set("activeCell", "A1")
        sel.set("sqref", "A1")
    for sv in kok.iter(N + "sheetView"):
        if "topLeftCell" in sv.attrib:
            del sv.attrib["topLeftCell"]
    dim = kok.find(N + "dimension")
    if dim is not None:
        _boyutu_guncelle(sd, dim)
    paket.degisen.add(yol)


def _hucreyi_yerlestir(row, yeni):
    cn, _ = _ayir(yeni.get("r"))
    for c in row.iterchildren(N + "c"):
        if _ayir(c.get("r"))[0] > cn:
            c.addprevious(yeni)
            return
    row.append(yeni)


def _satiri_yerlestir(sd, yeni):
    r = int(yeni.get("r"))
    for x in sd.iterchildren(N + "row"):
        if int(x.get("r")) > r:
            x.addprevious(yeni)
            return
    sd.append(yeni)


def _resimleri_kaydir(paket, sayfa_yolu, isl):
    """Üst köşesi kayan bölgede olan resimleri de aynı sayıda satır kaydırır."""
    rels = sayfa_yolu.replace("worksheets/", "worksheets/_rels/") + ".rels"
    if rels not in paket.parcalar:
        return
    XDR = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
    for r in etree.fromstring(paket.parcalar[rels]):
        if not r.get("Type", "").endswith("/drawing"):
            continue
        yol = "xl/drawings/" + r.get("Target").split("/")[-1]
        kok, degisti = etree.fromstring(paket.parcalar[yol]), False
        for a in kok:
            bas = a.find(XDR + "from")
            if bas is None:
                continue
            c, s = int(bas.find(XDR + "col").text) + 1, int(bas.find(XDR + "row").text) + 1
            if s < isl.p or not isl.bantta(c, c):
                continue
            y = isl.tek(s)
            fark = (y if y is not None else isl.p) - s
            for uc in (bas, a.find(XDR + "to")):
                if uc is not None:
                    e = uc.find(XDR + "row")
                    e.text = str(int(e.text) + fark)
            degisti = True
        if degisti:
            paket.parca_yaz(yol, etree.tostring(kok, xml_declaration=True, encoding="UTF-8", standalone=True))


def dikey_birlesimler(paket, sayfa, sutun, ilk, son):
    """Bir sütunda alt alta birleştirilmiş hücreler (ör. analist adı): [(ilk satır, son satır), ...]"""
    return sorted((r1, r2) for c1, r1, c2, r2 in birlesik_alanlar(paket, sayfa)
                  if c1 == c2 == sutun and ilk <= r1 and r2 <= son)


def dikey_birlestir(paket, sayfa, sutun, ilk, son, bloklar):
    """Sütundaki [ilk, son] birleştirmelerini 'bloklar' ile değiştirir."""
    mc = paket._xml(paket.sayfalar[sayfa]).find(N + "mergeCells")
    if mc is None:
        raise ValueError("%s sayfasında birleştirilmiş hücre yok; dosya beklenen şablonda değil." % sayfa)
    for m in list(mc):
        (c1, r1), (c2, r2) = [_ayir(x) for x in m.get("ref").split(":")]
        if c1 == c2 == sutun and r1 <= son and r2 >= ilk:
            mc.remove(m)
    for r1, r2 in bloklar:
        if r2 > r1:
            etree.SubElement(mc, N + "mergeCell").set("ref", "%s:%s" % (_ref(sutun, r1), _ref(sutun, r2)))
    mc.set("count", str(len(mc)))
    paket.degisen.add(paket.sayfalar[sayfa])


def _satiri_bul(sd, r):
    """r numaralı satır; yoksa doğru yere boş satır açar."""
    for x in sd.iterchildren(N + "row"):
        n = int(x.get("r"))
        if n == r:
            if "spans" in x.attrib:
                del x.attrib["spans"]
            return x
        if n > r:
            break
    yeni = etree.Element(N + "row")
    yeni.set("r", str(r))
    _satiri_yerlestir(sd, yeni)
    return yeni


def _genislikleri_kaydir(kok, isl, kaynak):
    cols = kok.find(N + "cols")
    if cols is None:
        return
    # her sütunu ayrı ayrı aç, kaydır, yeniden topla
    tek = {}
    for col in cols:
        for i in range(int(col.get("min")), int(col.get("max")) + 1):
            tek[i] = dict(col.attrib)
    yeni = {}
    for i, at in tek.items():
        y = isl.tek(i)
        if y is not None:
            yeni[y] = at
    if isl.k > 0 and kaynak is not None and kaynak in yeni:
        for i in range(isl.p, isl.p + isl.k):
            yeni[i] = dict(yeni[kaynak])
    for col in list(cols):
        cols.remove(col)
    for i in sorted(yeni):
        e = etree.SubElement(cols, N + "col")
        for a, v in yeni[i].items():
            e.set(a, v)
        e.set("min", str(i))
        e.set("max", str(i))


def _boyutu_guncelle(sd, dim):
    cmax, rmax = 1, 1
    for row in sd.iterchildren(N + "row"):
        rmax = max(rmax, int(row.get("r")))
        for c in row.iterchildren(N + "c"):
            cmax = max(cmax, _ayir(c.get("r"))[0])
    dim.set("ref", "A1:%s" % _ref(cmax, rmax))


def birlesik_alanlar(paket, sayfa):
    """Sayfadaki birleştirilmiş hücreler: [(c1, r1, c2, r2), ...]"""
    kok = paket._xml(paket.sayfalar[sayfa])
    out = []
    mc = kok.find(N + "mergeCells")
    for m in (mc if mc is not None else []):
        a, b = m.get("ref").split(":")
        (c1, r1), (c2, r2) = _ayir(a), _ayir(b)
        out.append((c1, r1, c2, r2))
    return out


# ---------------------------------------------------------------------------
# Gruplu tablo: derişim başlıkları birleştirilmiş hücre (B3:D3, E3:G3, H3:J3); her biri analist sütunları
# ---------------------------------------------------------------------------
def gruplar(paket, sayfa, baslik_satiri, ilk_sutun, adet):
    """Başlık satırındaki birleştirilmiş hücrelerden grupların sütunları: [[2,3,4],[5,6,7],[8,9,10]].
    Tek sütunlu grupta birleştirme olmaz; o zaman başlık hücresi tek başına sayılır."""
    alanlar = sorted((c1, c2) for c1, r1, c2, r2 in birlesik_alanlar(paket, sayfa) if r1 == baslik_satiri == r2)
    out, c = [], ilk_sutun
    while len(out) < adet:
        alan = next(((a, b) for a, b in alanlar if a == c), None)
        a, b = alan if alan else (c, c)
        out.append(list(range(a, b + 1)))
        c = b + 1
    return out


def gruplari_ayarla(paket, sayfa, baslik_satiri, ilk_sutun, adet, hedef, bant, kopya_bandi=None):
    """Her grubu 'hedef' sütuna getirir (ekler ya da siler). Sağdaki gruptan başlar ki sol taraf kaymasın."""
    gs = gruplar(paket, sayfa, baslik_satiri, ilk_sutun, adet)
    for g in reversed(gs):
        n = len(g)
        if n == hedef:
            continue
        if hedef > n:
            k = hedef - n
            if n >= 2:
                # son sütunun önüne ekle: aralıklar Excel'deki gibi kendiliğinden genişler
                isl = Islem("sutun", g[-1], k, bant)
                kaynak = g[-2]
            else:
                # tek sütunlu grup: arkasına ekle, bu grupta biten çok sütunlu aralıklar da uzasın
                isl = Islem("sutun", g[-1] + 1, k, bant, uzat=g[-1])
                kaynak = g[-1]
            kaydir(paket, sayfa, isl, kaynak=kaynak, kopya_bandi=kopya_bandi)
            if n == 1:
                _birlestir(paket, sayfa, baslik_satiri, g[0], g[0] + k)
        else:
            # ortadaki sütunları sil: ilk sütun (özet hücreleri) ve son sütun (tarih vb.) mümkün oldukça kalsın
            d = n - hedef
            p = g[1] if n >= 2 else g[0]
            if hedef == 1:
                p, d = g[1], n - 1
            kaydir(paket, sayfa, Islem("sutun", p, -d, bant))


def _birlestir(paket, sayfa, satir, c1, c2):
    kok = paket._xml(paket.sayfalar[sayfa])
    mc = kok.find(N + "mergeCells")
    if mc is None:
        mc = etree.SubElement(kok, N + "mergeCells")
        # mergeCells, sheetData'dan hemen sonra gelmeli (Excel sırası önemli)
        sd = kok.find(N + "sheetData")
        kok.remove(mc)
        sonraki = sd.getnext()
        while sonraki is not None and etree.QName(sonraki).localname in ("sheetCalcPr", "sheetProtection", "protectedRanges",
                                                                          "scenarios", "autoFilter", "sortState",
                                                                          "dataConsolidate", "customSheetViews"):
            sonraki = sonraki.getnext()
        if sonraki is not None:
            sonraki.addprevious(mc)
        else:
            kok.append(mc)
    e = etree.SubElement(mc, N + "mergeCell")
    e.set("ref", "%s:%s" % (_ref(c1, satir), _ref(c2, satir)))
    mc.set("count", str(len(mc)))


# ---------------------------------------------------------------------------
# ANOVA sayfası: "Anova: Tek Etken" çıktısındaki 'Sütun 1, Sütun 2 ...' satırları analist sayısı kadar olmalı
# ---------------------------------------------------------------------------
def hucre_metni(paket, sayfa, ref):
    """Bir hücrenin yazı / sayı değeri (formül değil, dosyada duran hali)."""
    c, _ = paket._hucre(sayfa, ref, olustur=False)
    if c is None:
        return None
    t = c.get("t")
    if t == "inlineStr":
        return "".join(x.text or "" for x in c.iter(N + "t"))
    v = c.find(N + "v")
    if v is None or v.text is None:
        return None
    if t == "s":
        ss = paket._xml("xl/sharedStrings.xml")
        si = list(ss.iterchildren(N + "si"))[int(v.text)]
        return "".join(x.text or "" for x in si.iter(N + "t"))
    return v.text


def anova_bloklari(paket, sayfa, sutun="B"):
    """Sayfadaki her ANOVA bloğunun satırları:
    {'gruplar': 'Gruplar' başlık satırı, 'ozet': [Sütun 1.. satırları], 'ara': 'Gruplar Arasında', 'ic': 'Gruplar İçinde', 'toplam': 'Toplam'}"""
    kok = paket._xml(paket.sayfalar[sayfa])
    sd = kok.find(N + "sheetData")
    satirlar = sorted(int(r.get("r")) for r in sd.iterchildren(N + "row"))
    metin = {r: (hucre_metni(paket, sayfa, "%s%d" % (sutun, r)) or "").strip() for r in satirlar}
    bloklar, b = [], None
    for r in satirlar:
        m = metin[r]
        if m == "Gruplar":
            b = {"gruplar": r, "ozet": [], "sutun": sutun}
            bloklar.append(b)
        elif b is not None and m.startswith("Sütun") and "ara" not in b:
            b["ozet"].append(r)
        elif b is not None and m == "Gruplar Arasında":
            b["ara"] = r
        elif b is not None and m == "Gruplar İçinde":
            b["ic"] = r
        elif b is not None and m == "Toplam" and "ara" in b:
            b["toplam"] = r
    return bloklar


def anova_bloklarini_ayarla(paket, sayfa, hedef, sutunlar=("B",), bant=None):
    """Her bloktaki 'Sütun i' satırlarını hedef sayıya getirir (satır ekler / siler). Alttan başlar."""
    # tablonun alt çizgisi son 'Sütun' satırındadır; satır eklenip silinince yine en altta kalsın
    harfler = {s: [sutun_harf(sutun_no(s) + i) for i in range(7)] for s in sutunlar}
    bicim = {(s, i): [[stil_oku(paket, sayfa, "%s%d" % (c, r)) for c in harfler[s]] for r in (b["ozet"][0], b["ozet"][-1])]
             for s in sutunlar for i, b in enumerate(anova_bloklari(paket, sayfa, s)) if len(b["ozet"]) > 1 and len(b["ozet"]) != hedef}
    # yan yana duran bloklar aynı satırları kullanır, bir kez açılır; alttaki blok (nitrat: üçüncü derişim) ayrıca açılır
    farkli = {tuple(b["ozet"]): b for s in sutunlar for b in anova_bloklari(paket, sayfa, s)}
    for b in sorted(farkli.values(), key=lambda b: -b["gruplar"]):
        n = len(b["ozet"])
        if n == hedef or n == 0:
            continue
        son = b["ozet"][-1]
        if hedef > n:
            kaydir(paket, sayfa, Islem("satir", son + 1, hedef - n, bant), kaynak=son)
        else:
            kaydir(paket, sayfa, Islem("satir", b["ozet"][hedef], -(n - hedef), bant))
    for sutun in sutunlar:
        for no, b in enumerate(anova_bloklari(paket, sayfa, sutun)):
            for i, r in enumerate(b["ozet"]):
                paket.yaz(sayfa, "%s%d" % (sutun, r), "Sütun %d" % (i + 1))
                if (sutun, no) in bicim:
                    stil_yaz(paket, sayfa, {"%s%d" % (c, r): s for c, s in zip(harfler[sutun], bicim[(sutun, no)][i == len(b["ozet"]) - 1])})


# ---------------------------------------------------------------------------
# Satır havuzu: ölçümler alt alta (TÜ: her satır bir analistin bir günü). Satır sayısı = analist x gün
# ---------------------------------------------------------------------------
def satirlari_ayarla(paket, sayfa, ilk, son, hedef, bant=None):
    """[ilk, son] satırlarındaki veri tablosunu 'hedef' satıra getirir. Ekleme de silme de son satırın önünde
    yapılır; AVERAGE(C4:C24) gibi aralıklar Excel'deki gibi genişler / daralır, eklenip çıkarılınca eski haline döner.
    Hücrelerin değerleri sonra baştan yazılır; burada sadece yer açılır."""
    n = son - ilk + 1
    if hedef < 2:
        raise ValueError("En az 2 satır olmalı.")
    if hedef > n:
        kaydir(paket, sayfa, Islem("satir", son, hedef - n, bant), kaynak=ilk)
    elif hedef < n:
        kaydir(paket, sayfa, Islem("satir", son - (n - hedef), -(n - hedef), bant))


def aralik_disi(hesap, sayfa, sutunlar, ilk, ort):
    """Tablonun altındaki ortalama / SD formüllerinin (ilk 4 satır) almadığı ölçüm sayısı; hepsi alınıyorsa 0"""
    en = 0
    for c in sutunlar:
        for r in range(ort, ort + 4):
            m = re.match(r"=[A-ZÇĞİÖŞÜ.]+\(\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)\)$", hesap.formuller.get((sayfa, "%s%d" % (c, r)), ""))
            if m and m.group(1) == m.group(3):
                en = max(en, sum(not int(m.group(2)) <= x <= int(m.group(4)) for x in range(ilk, ort)))
    return en


ARALIK_UYARISI = ("Excel'deki ortalama ya da standart sapma formülü %d ölçümü hesaba katmıyor. Formül olduğu gibi bırakıldı; "
                  "Dosyalar'dan Excel'i yeniden yükleyip bu düzeltmeyi işaretleyebilirsiniz.")


def metin_satiri(paket, sayfa, sutun, metin, ilk=1, son=400):
    """Sütunda 'metin' yazan ilk satır (ör. TÜ'de B sütununda 'ORT'); yoksa None."""
    for r in range(ilk, son):
        if str(hucre_metni(paket, sayfa, "%s%d" % (sutun, r)) or "").strip() == metin:
            return r
    return None


# ---------------------------------------------------------------------------
# Hücre biçimi (kalın, çizgi, renk): satır/sütun kopyalanınca biçim yanlış analistte kalmasın
# ---------------------------------------------------------------------------
def stil_oku(paket, sayfa, ref):
    c, _ = paket._hucre(sayfa, ref, olustur=False)
    return None if c is None else c.get("s")


def stil_yaz(paket, sayfa, stiller):
    """stiller: {hücre: stil no}. Stil no'su stil_oku'dan gelir; None olanlara dokunulmaz."""
    for ref, s in stiller.items():
        if s is not None:
            paket._hucre(sayfa, ref, olustur=True)[0].set("s", s)
    paket.degisen.add(paket.sayfalar[sayfa])
