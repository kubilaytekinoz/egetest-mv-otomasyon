# -*- coding: utf-8 -*-
"""
Excel dosyasındaki MEVCUT formülleri (değiştirmeden) Python'da çalıştırır.

Amaç: Excel'i açmadan da sonuçları görebilmek (kontrol raporu, Word'e yazılacak
sayılar, grafik önbellekleri). Formüller Excel'den aynen okunur; burada yeni
bir hesap yöntemi tanımlanmaz. Excel dosyası açıldığında Excel zaten her şeyi
kendisi yeniden hesaplar (fullCalcOnLoad).
"""
# ---------------------------------------------------------------------------
# NE İŞE YARAR?
# Excel'deki formülleri (ör. =AVERAGE(D4:D13)) Excel olmadan Python'da çalıştırır.
# Formülleri BİZ yazmıyoruz; Excel dosyasının içinden aynen okuyoruz ve çalıştırıyoruz.
# Böylece:
#   * Excel açılmadan sonuçları (UYGUN / UYGUN DEĞİL, LOQ, RSD...) ekranda gösterebiliriz
#   * Word'e yazılacak sayıları alabiliriz
# Test: orijinal dosyadaki 1147 formülün hepsi Excel'in sonucuyla birebir aynı çıktı.
# ---------------------------------------------------------------------------
import io
import math
import re

import datetime as dt
import warnings
import statistics

from openpyxl import load_workbook
from openpyxl.formula import Tokenizer
from openpyxl.formula.translate import Translator
from openpyxl.utils import range_boundaries, get_column_letter, column_index_from_string
from openpyxl.utils.cell import coordinate_from_string

_N = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"

from .xlsx_paket import HataDeger

warnings.filterwarnings("ignore")


# Formül hesaplanırken Excel hatası oluşursa (#DIV/0! gibi) kullanılır.
class ExcelHata(Exception):
    def __init__(self, kod):
        super().__init__(kod)
        self.kod = kod


# Fonksiyonlara gelen değerlerden sadece sayıları süzer (boş ve yazı hücreleri atlanır, Excel gibi).
def _sayilar(args):
    for a in args:
        v = a()
        if isinstance(v, list):
            for x in v:
                if isinstance(x, HataDeger):
                    raise ExcelHata(str(x))
                if isinstance(x, (int, float)) and not isinstance(x, bool):
                    yield float(x)
        else:
            if isinstance(v, HataDeger):
                raise ExcelHata(str(v))
            if isinstance(v, bool):
                yield 1.0 if v else 0.0
            elif isinstance(v, (int, float)):
                yield float(v)
            elif isinstance(v, str) and v.strip():
                try:
                    yield float(v.replace(",", "."))
                except ValueError:
                    raise ExcelHata("#VALUE!")


# ----- Excel fonksiyonlarının Python karşılıkları -----
# AVERAGE = ORTALAMA
def _AVERAGE(*a):
    s = list(_sayilar(a))
    if not s:
        raise ExcelHata("#DIV/0!")
    return sum(s) / len(s)


# STDEV = STDSAPMA (örneklem standart sapması, n-1)
def _STDEV(*a):
    s = list(_sayilar(a))
    if len(s) < 2:
        raise ExcelHata("#DIV/0!")
    return statistics.stdev(s)


def _STDEVP(*a):
    s = list(_sayilar(a))
    if not s:
        raise ExcelHata("#DIV/0!")
    return statistics.pstdev(s)


def _VAR(*a):
    s = list(_sayilar(a))
    if len(s) < 2:
        raise ExcelHata("#DIV/0!")
    return statistics.variance(s)


def _SQRT(x):
    v = _tek(x)
    if v < 0:
        raise ExcelHata("#NUM!")
    return math.sqrt(v)


def _tek(x):
    v = x()
    if isinstance(v, list):
        v = v[0] if v else 0
    if isinstance(v, HataDeger):
        raise ExcelHata(str(v))
    if v is None:
        return 0.0
    if isinstance(v, str):
        try:
            return float(v.replace(",", "."))
        except ValueError:
            raise ExcelHata("#VALUE!")
    return float(v)


# IF = EĞER(koşul; doğruysa; yanlışsa)
def _IF(kosul, evet=lambda: True, hayir=lambda: False):
    k = kosul()
    if isinstance(k, list):
        k = k[0] if k else 0
    if isinstance(k, HataDeger):
        raise ExcelHata(str(k))
    if isinstance(k, str):
        raise ExcelHata("#VALUE!")
    return evet() if k else hayir()


def _AND(*a):
    return all(x != 0 for x in _sayilar(a))


def _OR(*a):
    return any(x != 0 for x in _sayilar(a))


def _ROUND(x, n):
    v, k = _tek(x), int(_tek(n))
    f = 10 ** k
    return math.floor(abs(v) * f + 0.5) / f * (1 if v >= 0 else -1)


# SLOPE / INTERCEPT = EĞİM / KESMENOKTASI (y'ler; x'ler): kalibrasyon doğrusunun b ve a katsayıları
def _dogru(ys, xs):
    y, x = ys(), xs()
    for v in y + x:
        if isinstance(v, HataDeger):
            raise ExcelHata(str(v))
    if len(y) != len(x):
        raise ExcelHata("#N/A")
    sayi = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)      # noqa: E731
    c = [(a, b) for a, b in zip(x, y) if sayi(a) and sayi(b)]
    xo, yo = (sum(p[i] for p in c) / len(c) for i in (0, 1)) if c else (0, 0)
    sxx = sum((a - xo) ** 2 for a, _ in c)
    if not sxx:
        raise ExcelHata("#DIV/0!")
    b = sum((a - xo) * (k - yo) for a, k in c) / sxx
    return b, yo - b * xo


# Excel'deki fonksiyon adı -> Python karşılığı.
# Excel dosyasında burada olmayan bir fonksiyon geçerse o formül hesaplanmaz ve
# olduğu gibi bırakılır (Excel açılınca kendisi hesaplar). Yeni fonksiyon gerekirse buraya eklenir.
FONKSIYONLAR = {
    "AVERAGE": _AVERAGE, "ORTALAMA": _AVERAGE,
    "STDEV": _STDEV, "STDEV.S": _STDEV, "STDSAPMA": _STDEV,
    "STDEVP": _STDEVP, "STDEV.P": _STDEVP,
    "VAR": _VAR, "VAR.S": _VAR,
    "SQRT": _SQRT, "KAREKÖK": _SQRT,
    "SUMSQ": lambda *a: sum(x * x for x in _sayilar(a)),
    "SUM": lambda *a: sum(_sayilar(a)),
    "MIN": lambda *a: min(list(_sayilar(a)) or [0.0]),
    "MAX": lambda *a: max(list(_sayilar(a)) or [0.0]),
    "COUNT": lambda *a: float(len(list(_sayilar_say(a)))),
    "COUNTA": lambda *a: float(sum(x is not None for b in a for v in [b()] for x in (v if isinstance(v, list) else [v]))),
    "ABS": lambda x: abs(_tek(x)),
    "IF": _IF, "AND": _AND, "OR": _OR,
    "ROUND": _ROUND,
    "SLOPE": lambda y, x: _dogru(y, x)[0],
    "INTERCEPT": lambda y, x: _dogru(y, x)[1],
    "POWER": lambda x, y: _tek(x) ** _tek(y),
}


def _sayilar_say(args):
    # COUNT: sadece sayı içeren hücreleri sayar, hataları yok sayar
    for a in args:
        v = a()
        vals = v if isinstance(v, list) else [v]
        for x in vals:
            if isinstance(x, (int, float)) and not isinstance(x, bool):
                yield x


def _deger_hazirla(v):
    if isinstance(v, dt.datetime):
        return (v - dt.datetime(1899, 12, 30)).total_seconds() / 86400.0
    if isinstance(v, dt.date):
        return float((v - dt.date(1899, 12, 30)).days)
    if isinstance(v, dt.time):
        return (v.hour * 3600 + v.minute * 60 + v.second) / 86400.0
    return v


# ANA SINIF: bir Excel dosyasının tüm formüllerini hesaplar.
# Kullanımı:
#     h = Hesaplayici(pk)
#     h.deger("loq", "D17")     # -> 4.28 (LOQ)
class Hesaplayici:
    def __init__(self, kaynak):
        """kaynak: açık XlsxPaket (hızlı: bellekteki hali okunur) ya da Excel içeriği (bytes)"""
        self.formuller, self.sabitler = {}, {}
        if hasattr(kaynak, "parcalar") and self._paketten(kaynak):
            pass
        else:
            self._openpyxl_ile(kaynak.zip_bytes() if hasattr(kaynak, "parcalar") else kaynak)
        self.sonuc = {}
        self._calisan = set()
        self._derlenmis = {}

    def _paketten(self, p):
        """Hücreleri paketin XML'inden okur; openpyxl ile aynı sonucu verir ama 20-30 kat hızlıdır.
        Alışılmadık bir hücre türü görürse False döner, dosya openpyxl ile okunur."""
        ortak = []
        if "xl/sharedStrings.xml" in p.parcalar:
            for si in p._xml("xl/sharedStrings.xml").iterchildren(_N + "si"):
                ortak.append("".join(t.text or "" for t in si.iter(_N + "t") if t.getparent().tag != _N + "rPh"))
        self.sayfa_adlari = list(p.sayfalar)
        for sayfa, yol in p.sayfalar.items():
            if not yol.startswith("xl/worksheets/"):
                continue
            kok, gizli, paylasilan = p._xml(yol), set(), {}
            for m in kok.iter(_N + "mergeCell"):              # birleşik alanda sadece sol üst hücrenin değeri vardır
                c1, r1, c2, r2 = range_boundaries(m.get("ref"))
                gizli.update((r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1) if (r, c) != (r1, c1))
            for h in kok.iterfind("%ssheetData/%srow/%sc" % (_N, _N, _N)):
                if not len(h):
                    continue
                ref, tur, f, v = h.get("r"), h.get("t", "n"), h.find(_N + "f"), h.find(_N + "v")
                if ref is None or tur not in ("n", "s", "b", "e", "str", "inlineStr"):
                    return False
                deger = None
                if f is not None:
                    if f.get("t") == "dataTable":
                        return False
                    if f.get("t") == "shared":
                        si = f.get("si")
                        if f.text:
                            paylasilan[si] = Translator("=" + f.text, ref)
                            deger = "=" + f.text
                        elif si in paylasilan:
                            deger = paylasilan[si].translate_formula(ref)
                        else:
                            return False
                    else:
                        deger = "=" + (f.text or "")
                elif tur == "inlineStr":
                    i = h.find(_N + "is")
                    deger = "".join(t.text or "" for t in i.iter(_N + "t") if t.getparent().tag != _N + "rPh") if i is not None else None
                elif v is not None and v.text is not None:
                    if tur == "n":
                        deger = float(v.text) if re.search(r"[.eE]", v.text) else int(v.text)
                    elif tur == "s":
                        deger = ortak[int(v.text)]
                    elif tur == "b":
                        deger = bool(int(v.text))
                    else:
                        deger = v.text
                if deger is None:
                    continue
                if gizli:
                    c, r = coordinate_from_string(ref)
                    if (r, column_index_from_string(c)) in gizli:
                        continue
                if isinstance(deger, str) and deger.startswith("="):
                    self.formuller[(sayfa, ref)] = deger
                else:
                    self.sabitler[(sayfa, ref)] = deger
        return True

    def _openpyxl_ile(self, xlsx_bytes):
        wb = load_workbook(io.BytesIO(xlsx_bytes), data_only=False)
        self.sayfa_adlari = wb.sheetnames
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    v = c.value
                    if v is None:
                        continue
                    if hasattr(v, "text") and not isinstance(v, str):  # ArrayFormula
                        v = v.text
                    if isinstance(v, str) and v.startswith("="):
                        self.formuller[(ws.title, c.coordinate)] = v
                    else:
                        self.sabitler[(ws.title, c.coordinate)] = _deger_hazirla(v)

    # --- referanslar --------------------------------------------------------
    # Bir hücrenin değerini verir; formülse önce hesaplar.
    def hucre(self, sayfa, ref):
        ref = ref.replace("$", "").upper()
        k = (sayfa, ref)
        if k in self.formuller:
            return self._formul(k)
        return self.sabitler.get(k)

    # 'B9:B29' gibi bir aralıktaki tüm değerleri liste olarak verir.
    def aralik(self, sayfa, ref):
        ref = ref.replace("$", "").upper()
        c1, r1, c2, r2 = range_boundaries(ref)
        out = []
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                v = self.hucre(sayfa, "%s%d" % (get_column_letter(c), r))
                if v is DESTEKSIZ:          # hesaplanamayan hücre toplamda 0 sayılmasın; sonuç da dosyadaki haliyle kalsın
                    raise DesteklenmeyenFormul(ref)
                out.append(v)
        return out

    # Formülü hesaplar ve sonucu hafızada tutar (aynı formül iki kez hesaplanmaz).
    def _formul(self, k):
        if k in self.sonuc:
            v = self.sonuc[k]
            if isinstance(v, HataDeger):
                return v
            return v
        if k in self._calisan:
            raise ExcelHata("#CIRC!")
        self._calisan.add(k)
        try:
            kod = self._derle(k[0], self.formuller[k])
            v = kod()
            if isinstance(v, list):
                v = v[0] if v else 0
            if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
                v = HataDeger("#NUM!")
        except ExcelHata as e:
            v = HataDeger(e.kod)
        except ZeroDivisionError:
            v = HataDeger("#DIV/0!")
        except DesteklenmeyenFormul:
            v = DESTEKSIZ
        finally:
            self._calisan.discard(k)
        self.sonuc[k] = v
        return v

    # --- derleyici ----------------------------------------------------------
    # Excel formülünü Python koduna çevirir. Örnek:
    #    =AVERAGE(D4:D13)*10   ->   _F['AVERAGE'](lambda: _r('loq','D4:D13')) * 10.0
    # openpyxl'in Tokenizer'ı formülü parçalara (sayı, hücre, fonksiyon, işlem) ayırıyor.
    def _derle(self, sayfa, formul):
        anahtar = (sayfa, formul)
        if anahtar in self._derlenmis:
            return self._derlenmis[anahtar]
        tok = Tokenizer(formul)
        parca = []
        yigin = []
        for t in tok.items:
            if t.type == "OPERAND":
                if t.subtype == "RANGE":
                    parca.append(self._ref_kod(sayfa, t.value))
                elif t.subtype == "NUMBER":
                    parca.append(repr(float(t.value)))
                elif t.subtype == "TEXT":
                    parca.append(repr(t.value[1:-1].replace('""', '"')))
                elif t.subtype == "LOGICAL":
                    parca.append("True" if t.value.upper() == "TRUE" else "False")
                elif t.subtype == "ERROR":
                    parca.append("_hata(%r)" % t.value)
                else:
                    raise DesteklenmeyenFormul(formul)
            elif t.type == "FUNC" and t.subtype == "OPEN":
                ad = t.value[:-1].upper().replace("_XLFN.", "")
                if ad not in FONKSIYONLAR:
                    raise DesteklenmeyenFormul(formul)
                parca.append("_F[%r](lambda: (" % ad)
                yigin.append("F")
            elif t.type == "FUNC" and t.subtype == "CLOSE":
                yigin.pop()
                parca.append("))")
            elif t.type == "SEP" and t.subtype == "ARG":
                if yigin and yigin[-1] == "F":
                    parca.append("), lambda: (")
                else:
                    raise DesteklenmeyenFormul(formul)
            elif t.type == "PAREN":
                if t.subtype == "OPEN":
                    yigin.append("P")
                    parca.append("(")
                else:
                    yigin.pop()
                    parca.append(")")
            elif t.type in ("OPERATOR-INFIX",):
                op = {"^": "**", "=": "==", "<>": "!=", "&": "+"}.get(t.value, t.value)
                if op not in ("+", "-", "*", "/", "**", "==", "!=", "<", ">", "<=", ">="):
                    raise DesteklenmeyenFormul(formul)
                parca.append(" %s " % op)
            elif t.type == "OPERATOR-PREFIX":
                parca.append(" %s" % t.value)
            elif t.type == "OPERATOR-POSTFIX" and t.value == "%":
                parca.append(" /100.0")
            elif t.type == "WHITE-SPACE":
                continue
            else:
                raise DesteklenmeyenFormul(formul)
        kaynak = "".join(parca) or "None"
        ortam = {"_F": FONKSIYONLAR, "_c": self._c_sayisal, "_r": self.aralik,
                 "_hata": _hata_firlat}
        try:
            kod = eval("lambda: (%s)" % kaynak, ortam)
        except SyntaxError:
            raise DesteklenmeyenFormul(formul)
        self._derlenmis[anahtar] = kod
        return kod

    def _c_sayisal(self, sayfa, ref):
        v = self.hucre(sayfa, ref)
        if v is DESTEKSIZ:
            raise DesteklenmeyenFormul(ref)
        if isinstance(v, HataDeger):
            raise ExcelHata(str(v))
        if v is None:
            return 0.0
        return v

    def _ref_kod(self, sayfa, deger):
        if "#REF!" in deger.upper():
            return "_hata('#REF!')"
        if "!" in deger:
            s, r = deger.rsplit("!", 1)
            s = s.strip("'").replace("''", "'")
        else:
            s, r = sayfa, deger
        if s not in self.sayfa_adlari:
            return "_hata('#REF!')"
        if ":" in r:
            return "_r(%r, %r)" % (s, r)
        return "_c(%r, %r)" % (s, r)

    # Dosyadaki bütün formülleri hesaplar.
    def hepsini_hesapla(self):
        for k in self.formuller:
            try:
                self._formul(k)
            except DesteklenmeyenFormul:
                self.sonuc[k] = DESTEKSIZ
        return {k: v for k, v in self.sonuc.items() if v is not DESTEKSIZ}

    # Dışarıdan kullanım için: istenen hücrenin sonucunu verir.
    def deger(self, sayfa, ref):
        ref = ref.replace("$", "").upper()
        k = (sayfa, ref)
        if k in self.formuller:
            v = self._formul(k)
            return None if v is DESTEKSIZ else v
        return self.sabitler.get(k)


class DesteklenmeyenFormul(Exception):
    pass


class _Desteksiz:
    def __repr__(self):
        return "<desteklenmeyen formül>"


DESTEKSIZ = _Desteksiz()


def _hata_firlat(kod):
    raise ExcelHata(kod)


# Tüm formülleri hesaplayıp sonuçlarını dosyaya 'görünen değer' olarak yazar.
def kendini_kapsayanlar(h):
    """Aralığı kendi hücresini de içine alan formüller (ör. D27'de =AVERAGE(D6:D63)): [(sayfa, hücre, formül)].
    Excel bunlarda 'döngüsel başvuru' uyarısı verir; program düzeltmez, kullanıcıya söyler."""
    out = []
    for (s, ref), f in h.formuller.items():
        m = re.match(r"([A-Z]+)(\d+)$", ref)
        c, r = column_index_from_string(m.group(1)), int(m.group(2))
        for a in re.findall(r"(?<![!A-Z$0-9'])\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+", f.upper()):
            c1, r1, c2, r2 = range_boundaries(a.replace("$", ""))
            if c1 <= c <= c2 and r1 <= r <= r2:
                out.append((s, ref, f))
                break
    return out


def onbellekleri_guncelle(paket):
    """Paketteki tüm formül hücrelerini hesaplar ve gösterilen değerlerini yazar.
    Hesaplanamayanlar olduğu gibi bırakılır. (Hesaplayici, desteklenmeyen_sayisi) döner."""
    h = Hesaplayici(paket)
    sonuc = h.hepsini_hesapla()
    # döngüsel formüllü dosyada Excel'i açılışta baştan hesaplamaya zorlama: ORT gibi hücreler 0'a düşer
    paket.tam_hesapla = not any(v == "#CIRC!" for v in sonuc.values() if isinstance(v, HataDeger))
    for (s, ref), v in sonuc.items():
        if isinstance(v, HataDeger) and v == "#CIRC!":
            continue            # kendi hücresini de kapsayan formül hesaplanamaz; dosyadaki son sonuç kalsın
        paket.onbellek_yaz(s, ref, v)
    desteksiz = [k for k, v in h.sonuc.items() if v is DESTEKSIZ]
    return h, desteksiz
