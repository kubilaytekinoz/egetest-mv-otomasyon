# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# EXCEL'İ TANIMA
# alanlar/*.json'da hazır tanımı olmayan bir M.V. Excel'i yüklenince tabloların yerini Excel'in kendisinden bulur:
#   - yazılar   : 'Okunan Değer', 'ORT', 'Relatif belirsizlik' ...
#   - formüller : =SLOPE(C5:C9,B5:B9) kalibrasyon noktalarını, =AVERAGE(...) ölçümlerin sütunlarını söyler
#   - birleşik hücreler : derişim başlıkları ve analistler
# Sonuç, alanlar/*.json ile aynı biçimde bir tanımdır; ekranlar ondan kurulur. Metodun metot.json'unda saklanır.
# Metinler (başlık, açıklama) bakırın tanımından alınır, sadece hücreler değişir.
# Emin olunamayan yerde tahmin edilmez: tablo 'bulunamadı' sayılır ve kullanıcıya söylenir.
# ---------------------------------------------------------------------------
import copy
import re

from openpyxl.utils import get_column_letter as harf, column_index_from_string as no

from motor import yapi
from motor.excel_hesap import Hesaplayici

OTOMATIK = "OTOMATIK"                 # metot.json'daki 'tanim' değeri: tanım dosyada değil, metodun kendisinde
KALIP = "MVO39_BAKIR.json"            # başlık ve açıklamaların alındığı tanım
KISI_BASLIGI = ("personel", "kişiler", "kişi")


class Taninmadi(ValueError):
    """Excel'de olması şart olan tablolar bulunamadı."""


def sade(v):
    """Karşılaştırma için: küçük harf, tek boşluk (Türkçe İ / I dahil)"""
    t = str(v if v is not None else "").replace("İ", "i").replace("I", "ı").lower().replace("i̇", "i")
    return re.sub(r"\s+", " ", t).strip()


def sayi_mi(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


class Sayfa:
    """Bir sayfanın hücreleri: d[(satır, sütun)] = sabit değer ya da '=formül'"""

    def __init__(self, ad, d, birlesik):
        self.ad, self.d, self.birlesik = ad, d, birlesik
        self.yazi = {k: sade(v) for k, v in d.items() if isinstance(v, str) and not v.startswith("=")}
        self.son = max((r for r, _c in d), default=0)

    def formul(self, r, c):
        v = self.d.get((r, c))
        return v if isinstance(v, str) and v.startswith("=") else ""

    def sayi(self, r, c):
        return sayi_mi(self.d.get((r, c)))

    def bul(self, sart, ilk=1, son=10 ** 6, sutun=None):
        """Yazısı 'sart'a uyan hücreler (sıralı). sart: tam yazı ya da fonksiyon"""
        f = sart if callable(sart) else (lambda t: t == sart)
        return sorted(k for k, t in self.yazi.items() if ilk <= k[0] <= son and (sutun is None or k[1] == sutun) and f(t))

    def sagdaki(self, r, c, en_cok=8):
        """Yazının sağındaki ilk dolu hücre (değeri)"""
        return next((x for x in range(c + 1, c + 1 + en_cok) if self.d.get((r, x)) is not None and (r, x) not in self.yazi), None)

    def son_sayi(self, r, c):
        """(r, c)'den aşağı kesintisiz sayıların son satırı"""
        while self.sayi(r + 1, c):
            r += 1
        return r


def sayfalari_oku(paket, h=None):
    h = h or Hesaplayici(paket)
    d = {s: {} for s in paket.sayfalar}
    for kaynak in (h.sabitler, h.formuller):
        for (s, ref), v in kaynak.items():
            m = re.match(r"([A-Z]+)(\d+)$", ref)
            if m and v is not None and s in d:
                d[s][(int(m.group(2)), no(m.group(1)))] = v
    return {s: Sayfa(s, x, yapi.birlesik_alanlar(paket, s)) for s, x in d.items()}


def ref(r, c):
    return "%s%d" % (harf(c), r)


DERISIM = re.compile(r"^\s*(\d+(?:[.,]\d+)?)\s*(?:mg/l|ppm)\b", re.I)


# ---------------------------------------------------------------------------
# Tabloları bulanlar. Her biri bulduğu yerleri sözlük olarak döner; bulamazsa None.
# ---------------------------------------------------------------------------
def _loq(s):
    bas = s.bul(lambda t: t.startswith("okunan değer"))
    loq = s.bul("loq")
    if not bas or not loq:
        return None
    r0, c = bas[0]
    ilk = r0 + 1
    if not s.sayi(ilk, c) or loq[0][0] <= ilk:
        return None
    son = s.son_sayi(ilk, c)
    baslik = {t: k[1] for k, t in s.yazi.items() if k[0] == r0}
    sut = {"no": min(baslik.values()), "okunan": c}
    for ad, f in (("gercek", "gerçek"), ("gk", "gk"), ("tarih", "tarih"), ("kisi", "personel")):
        x = next((v for t, v in baslik.items() if f in t), None)
        if x is None:
            return None
        sut[ad] = x
    sonuc, ec = {}, loq[0][1]
    for ad, f in (("sd", "std sapma"), ("ort", "ortalama"), ("lod", "lod"), ("loq", "loq")):
        k = s.bul(f, son, loq[0][0], ec)
        if not k or not s.formul(k[0][0], ec + 1):
            return None
        sonuc[ad] = ref(k[0][0], ec + 1)
    out = {"sayfa": s.ad, "ilk": ilk, "son": son, "sut": sut, "sonuc": sonuc, "teyit": None}
    if len(bas) > 1:
        a = bas[1][0] + 1
        b = a
        dolu = lambda r: s.sayi(r, bas[1][1]) or re.match(r"=\$?[A-Z]+\$?\d+$", s.formul(r, bas[1][1]))      # noqa: E731
        while dolu(b + 1):
            b += 1
        if dolu(a) and bas[1][1] == c:
            o, sd = (s.bul(x, b, b + 6) for x in ("ortalama", "std sapma"))
            out["teyit"] = {"ilk": a, "son": b, "ort": ref(o[0][0], o[0][1] + 1) if o else None, "sd": ref(sd[0][0], sd[0][1] + 1) if sd else None}
    return out


def _dogrulama(s):
    n, k = s.bul("n"), s.bul(lambda t: t.startswith("tf;"))
    t = s.bul(lambda x: x.startswith("t tablo değeri"))
    kar = [p for p in sorted(s.d) if "UYGUN" in s.formul(*p)]
    if not n or not k or not t or not kar:
        return None
    r, c = n[0][0], n[0][1] + 1
    x = {"sayfa": s.ad, "n": ref(r, c), "xloq": ref(r - 1, c), "kok": ref(r + 1, c), "t": ref(r + 2, c), "karar": ref(*kar[0])}
    m = re.match(r"=\$?([A-Z]+)\$?(\d+)$", s.formul(r + 2, c))              # =C5: t değeri başka hücrede duruyor
    s_ = [p for p in sorted(s.d) if p[1] == c and "*" in s.formul(*p) and "/" in s.formul(*p)]
    m2 = re.search(r"/\(\$?([A-Z]+)\$?(\d+)\*", s.formul(*s_[0])) if s_ else None
    sl = s.bul(lambda q: q.startswith("std sapma(loq çalışması)"))
    if not m or not m2 or not sl or not s.sayi(r, c):
        return None
    x.update(t_deger=m.group(1) + m.group(2), S=ref(*s_[0]), k=m2.group(1) + m2.group(2), s=ref(sl[0][0], sl[0][1] + 1))
    return x


def _ist_satirlari(s, ort, c):
    """ORT'tan aşağı, yazı sütunundaki satırlar: {ad: satır}. 'Uygunluk' satırı bir üstündeki kontrolündür."""
    out, son = {}, None
    ADLAR = (("ort", "ort"), ("sd", "sd"), ("grubb low", "low"), ("grubb high", "high"), ("grubbs tablo değeri", "tablo"), ("%rsd", "rsd"),
             ("horrat r", "horrat"), ("n", "n"), ("rsd2x(n-1)", "carpim"), ("toplam(n-1)", "toplam_n"), ("en kötü durum", "en_kotu"))
    for r in range(ort, ort + 45):
        t = s.yazi.get((r, c), "")
        ad = next((b for a, b in ADLAR if t == a), None)
        if ad is None and "rsdpool" in t:
            ad = "pool"
        if ad is None and "standart sapması (r)" in t:
            ad = "r"
        if ad and ad not in out:
            out[ad] = r
            son = ad if ad in ("low", "high", "rsd", "horrat") else son
        elif t.startswith("uygunluk") and son:
            out["karar_" + son] = r
            son = None
        if ad == "en_kotu":
            break
    return out


GEREKEN_IST = {"ort", "sd", "low", "high", "rsd", "horrat", "r", "carpim", "toplam_n", "pool", "en_kotu", "karar_low", "karar_high", "karar_rsd", "karar_horrat"}


def _ta(s):
    """Tekrarlanabilirlik: derişim başlıkları birleşik, altında yan yana analistler"""
    for r, c in s.bul("ort"):
        if not s.formul(r + 1, c + 1).startswith("=STDEV"):
            continue
        ist = _ist_satirlari(s, r, c)
        if not GEREKEN_IST <= set(ist):
            continue
        ilk = r - 1
        while ilk > 1 and s.sayi(ilk - 1, c + 1):
            ilk -= 1
        bas = ilk - 2
        g = _gruplar(s, bas, c + 1)
        if len(g) >= 2 and len(g[0]) >= 2 and all(len(x) == len(g[0]) for x in g):
            return {"sayfa": s.ad, "ilk": ilk, "son": r - 1, "baslik": bas, "kisi": ilk - 1, "c0": c + 1, "gruplar": g, "tarih": ref(ilk, c), "ist": ist}
    return None


def _gruplar(s, satir, c):
    """Başlık satırındaki derişimler ve altlarındaki sütunlar: [[3, 4, 5], [6, 7, 8], ...]"""
    out = []
    while DERISIM.match(str(s.d.get((satir, c)) or "")):
        b = next((c2 for c1, r1, c2, r2 in s.birlesik if r1 == r2 == satir and c1 == c), c)
        out.append(list(range(c, b + 1)))
        c = b + 1
    return out


def _tu(s):
    """Tekrarüretilebilirlik: analist (birleşik) | tarih | derişimler; ölçümler alt alta"""
    for r, c in s.bul("ort"):
        if c < 2 or not s.formul(r + 1, c + 1).startswith("=STDEV"):
            continue
        ist = _ist_satirlari(s, r, c)
        ilk = r - 1
        while ilk > 1 and s.sayi(ilk - 1, c + 1):
            ilk -= 1
        n = 0
        while DERISIM.match(str(s.d.get((ilk - 1, c + 1 + n)) or "")):
            n += 1
        if GEREKEN_IST <= set(ist) and n >= 2 and s.yazi.get((ilk - 1, c)) == "tarih" and any(c1 == c2 == c - 1 for c1, r1, c2, _r in s.birlesik if r1 == ilk):
            return {"sayfa": s.ad, "ilk": ilk, "ort": r, "c": c, "n": n, "ist": ist}
    return None


def _gk(s):
    """Geri kazanım tabloları. Numune türü başına bir tane; yan yana durabilirler."""
    out = []
    for r0, c0 in s.bul("okuma no"):
        bas = {}
        c = c0 + 1
        while (r0, c) in s.yazi and c < c0 + 9:
            bas[c] = s.yazi[(r0, c)]
            c += 1
        gk = next((k for k, t in bas.items() if t.startswith("geri kazanım")), None)
        okunan = next((k for k, t in bas.items() if "okunan" in t), None)
        tarih = next((k for k, t in bas.items() if "tarih" in t), None)
        ilk = r0 + 1
        if None in (gk, okunan, tarih) or not s.formul(ilk, gk):
            continue
        # hangi sütun ne: ilk satırın formülünden.  =(F-D)/E : fark / spike   |   =G/F : okunan / (numune + spike)
        f = s.formul(ilk, gk).replace("$", "")
        a = re.match(r"=\(([A-Z]+)%d-([A-Z]+)%d\)/([A-Z]+)%d$" % ((ilk,) * 3), f)
        b = re.match(r"=([A-Z]+)%d/([A-Z]+)%d$" % (ilk, ilk), f)
        if a and no(a.group(1)) == okunan:
            sut, bicim = {"numune": a.group(2), "spike": a.group(3), "teorik": None}, "fark"
        elif b and no(b.group(1)) == okunan and no(b.group(2)) - 2 > c0:
            t = no(b.group(2))
            sut, bicim = {"numune": harf(t - 2), "spike": harf(t - 1), "teorik": harf(t)}, "teorik"
        else:
            continue
        son = s.son_sayi(ilk, okunan)
        ort = [k for k in s.bul("ort", son + 1, son + 1) if c0 <= k[1] <= tarih]
        rel = s.bul("relatif belirsizlik", son + 1, son + 20)
        rel = [k for k in rel if c0 - 1 <= k[1] <= tarih]
        if not ort or not rel:
            continue
        def yer(yazi, en_son=None):
            k = [x for x in s.bul(yazi, son + 1, son + 20) if c0 - 1 <= x[1] <= tarih]
            v = next((x for x in range(tarih, k[0][1], -1) if s.d.get((k[0][0], x)) is not None and (k[0][0], x) not in s.yazi), None) if k else None
            return (k[0][0] - ort[0][0], harf(v)) if v else None
        yerler = {"gk": yer("geri kazanım"), "sd": yer("sd"), "n": yer("n"), "u": yer("u(x)"), "rel": yer("relatif belirsizlik")}
        if not all(yerler.values()):
            continue
        ust = [s.d[k] for k in s.bul(lambda t: "su" in t.split() or t.endswith("suyu") or len(t) > 2, 1, r0 - 1) if c0 - 1 <= k[1] <= tarih]
        sut.update(kisi=harf(c0 - 1), no=harf(c0), okunan=harf(okunan), gk=harf(gk), tarih=harf(tarih))
        out.append({"sayfa": s.ad, "ilk": ilk, "ort": ort[0][0], "capa": harf(ort[0][1]), "sut": sut, "formul": bicim, "yer": yerler,
                    "ad": " ".join(str(ust[-1]).split()) if ust else "", "numune_no": ref(r0, no(sut["numune"]))})
    return out


def _belirsizlik_tablosu(s):
    """Hacim ve referans: bileşen | dağılım | faktör | değer | sapma | u(x) | ux/x"""
    b = s.bul(lambda t: t.startswith("belirsizlik bileşeni"))
    if not b:
        return None
    r0, c = b[0]
    bas = {t: k[1] for k, t in s.yazi.items() if k[0] == r0}
    x = {ad: next((v for t, v in bas.items() if t.startswith(f)), None)
         for ad, f in (("faktor", "faktör"), ("deger", "değer"), ("sapma", "sapma"), ("u", "standart belirsizlik"), ("rel", "relatif standart"))}
    if None in x.values() or not s.sayi(r0 + 1, x["deger"]):
        return None
    son = s.son_sayi(r0 + 1, x["deger"])
    bir = next((r for r in range(son + 1, son + 6) if s.formul(r, x["rel"])), None)
    return dict(x, sayfa=s.ad, ilk=r0 + 1, son=son, ad=c, sonuc=ref(bir if bir else son, x["rel"]), referans="referans saf" in " ".join(s.yazi.values()))


def _kalibrasyon(s):
    for (r, c), v in sorted(s.d.items()):
        m = re.match(r"=SLOPE\(\$?([A-Z]+)\$?(\d+):\$?[A-Z]+\$?(\d+),\$?([A-Z]+)\$?(\d+):", str(v))
        if not m or m.group(2) != m.group(5):
            continue
        y, x, ilk, son = no(m.group(1)), no(m.group(4)), int(m.group(2)), int(m.group(3))

        def deg(sart):
            k = s.bul(sart, son)
            c_ = s.sagdaki(*k[-1]) if k else None
            return ref(k[-1][0], c_) if c_ else None
        out = {"sayfa": s.ad, "ilk": ilk, "son": son, "x": harf(x), "y": harf(y), "egim": ref(r, c), "kesim": deg("a="), "n": deg("n="), "S": deg("s"),
               "co": deg("co"), "p": deg("p"), "u": deg("u(co)"), "rsd": deg("rsd u(co)"), "kopya": None}
        d = s.bul("a+b.xi", son)
        if None in (out["co"], out["p"], out["rsd"], out["u"], out["kesim"], out["n"]) or not d:
            return None
        ks = [q for q in s.bul("s", son) if s.sagdaki(*q)]              # 'S' iki yerde geçer; ilki hesaplandığı yer
        out["S"] = ref(ks[0][0], s.sagdaki(*ks[0])) if ks else None
        out["dogru"] = (harf(d[0][1]), d[0][0] + 1 - ilk)
        deger = [s.d.get((q, x)) for q in range(ilk, son + 1)]          # konsantrasyonların formülsüz ikinci kopyası var mı?
        k = next((q for q in sorted(s.d) if q[0] > son and all(s.sayi(q[0] + i, q[1]) and s.d[(q[0] + i, q[1])] == v for i, v in enumerate(deger))), None)
        if k:
            out["kopya"] = {"sutun": harf(k[1]), "satir_farki": k[0] - ilk}
        return out
    return None


def _ayir(h):
    m = re.match(r"([A-Z]+)(\d+)$", h)
    return int(m.group(2)), no(m.group(1))


def _ornekleme(s):
    k = s.bul("r(s+a)")
    if not k:
        return None
    r0, c = k[0]
    ilk = next((r for r in range(r0 + 1, r0 + 5) if "ABS" in s.formul(r, c)), None)
    if not ilk:
        return None
    son = ilk
    while "ABS" in s.formul(son + 1, c):
        son += 1
    ort = son + 1

    def deg(f):
        x = s.bul(lambda t: t == f, ort, ort + 14)
        c_ = s.sagdaki(*x[-1]) if x else None
        return ref(x[-1][0], c_) if c_ else None
    out = {"sayfa": s.ad, "ilk": ilk, "son": son, "ort": ort, "c": c, "sonuc": deg("rsd betweent arg et"), "rsda": deg("rsd(a)%"), "rsds": deg("rsd(s)%"),
           "ortalama": ref(ort, c + 1), "sd": deg("standart sapma")}
    if not out["sonuc"] or not all(s.sayi(ilk, x) for x in range(c - 6, c - 2)):
        return None
    # AKM ve bakırdaki düzen: A personel, B tarih, C yer, D metot, E nokta, F:I sonuçlar. Başkaysa sade tablo.
    # altta ayrı duran numune listesi (tarih, yer, personel, numune no) ve üstteki numune alan adları: boşaltırken silinir
    out["liste"] = next(((r + 1, sorted(k for (q, k), t in s.yazi.items() if q == r and k <= c and "metot" not in t)) for r, _c in s.bul("numune alınan yer") if r > ort), None)
    out["alanlar"] = [ref(r - 1, k) for r, k in s.bul("analistler", 1, r0) if isinstance(s.d.get((r - 1, k)), str) and k > 3]
    out["tam"] = c == 12 and s.yazi.get((r0, 5), "").startswith("örnekleme noktası") and "tarih" in s.yazi.get((r0, 2), "")
    return out


def _butceler(s):
    out = []
    for r, c in s.bul(lambda t: t.startswith("genişletilmiş bel")):
        b = [k for k in s.bul(lambda t: t.startswith("belirsizlik bileşenleri"), 1, r, c)]
        if not b or not s.formul(r, c + 2):
            continue
        ilk = b[-1][0] + 1
        son = max([x for x in range(ilk, r) if s.formul(x, c + 2) and "SUMSQ" not in s.formul(x, c + 2)] or [0])
        bir = next((x for x in range(son, r) if "SUMSQ" in s.formul(x, c + 2)), None)
        ust = [s.d[k] for k in s.bul(lambda t: t and not t.startswith("toplam"), ilk - 5, ilk - 2, c) if k[0] > 1]
        if son and bir and c == 2:
            out.append({"sayfa": s.ad, "ad": " ".join(str(ust[-1]).split()) if ust else "", "satirlar": [ilk, son], "birlesik": ref(bir, 4), "genis": ref(r, 4),
                        "ornekleme": any("örnekleme" in s.yazi.get((x, c), "") for x in range(ilk, son + 1)),
                        "formuller": [s.formul(x, 4) for x in range(ilk, son + 1)]})
    return out


def _anova(s):
    """ANOVA çıktılarının sütunları (derişim sırasıyla): önce üstteki satırdakiler soldan sağa, sonra alttakiler"""
    k = sorted(s.bul("gruplar"))
    out = []
    for _r, c in k:
        if harf(c) not in out:
            out.append(harf(c))
    return (out, len(k)) if k else None


def _yan_yana(s, n_grup, n_kisi):
    """TA1 ölçümlerinin formülsüz kopyası (TA-ANOVA, HAM VERİLER): birleşik derişim başlıkları"""
    for c1, r1, c2, r2 in sorted(s.birlesik, key=lambda x: (x[1], x[0])):
        g = _gruplar(s, r1, c1) if r1 == r2 else []
        if len(g) == n_grup and len(g[0]) == n_kisi and s.sayi(r1 + 2, c1):
            return {"sayfa": s.ad, "baslik_satiri": r1, "ilk_sutun": harf(c1), "analist_satiri": r1 + 1, "veri_ilk_satir": r1 + 2, "tarih": ref(r1 + 2, c1 - 1)}
    return None


def _tu_kopyasi(s, n):
    """TÜ tablosunun formülsüz kopyası: 'PERSONEL' ya da 'KİŞİLER' | TARİH | derişimler"""
    for r, c in s.bul(lambda t: t in KISI_BASLIGI):
        if s.yazi.get((r, c + 1)) == "tarih" and all(DERISIM.match(str(s.d.get((r, c + 2 + i)) or "")) for i in range(n)):
            return {"sayfa": s.ad, "baslik_satiri": r, "sutun": c}
    return None


def _tu_anova(s, bloklar, n_der, n_kisi, tekrar):
    """TÜ-ANOVA'nın sağındaki yan yana sütunlar"""
    kop = _tu_kopyasi(s, n_der)
    bas = s.bul("anova: tek etken")
    if not kop or not bas:
        return None
    sol = next(c for r, c in s.bul(lambda t: t in KISI_BASLIGI)) + 2 + n_der
    for r in range(1, bas[0][0]):
        c = next((x for x in range(sol, sol + 8) if s.sayi(r, x)), None)
        if c is None:
            continue
        ara = 0
        while not s.sayi(r, c + n_kisi + ara) and ara < 6:
            ara += 1
        tamam = all(s.sayi(r + i, c + g * (n_kisi + ara) + a) for i in range(tekrar) for g in range(n_der) for a in range(n_kisi))
        b0 = next(k[0] for k in bas if k[1] == no(bloklar[0]))
        if tamam and ara and b0 - tekrar - r >= 0:
            return {"sayfa": s.ad, "ilk_sutun": harf(c), "ara": ara, "bant": [min([c - 1] + [no(b) for b in bloklar]), 60], "veri_ilk_satir": r,
                    "bosluk": b0 - tekrar - r, "blok_sutunlari": bloklar}
        return None
    return None


# ---------------------------------------------------------------------------
# Tanımı kur
# ---------------------------------------------------------------------------
def bul(sf):
    """Sayfalardaki bütün tablolar"""
    x = {"gk": [], "ornekleme": [], "butceler": [], "kopyalar": [], "tu_kopyalari": []}
    for s in sf.values():
        for ad, f in (("loq", _loq), ("dogrulama", _dogrulama), ("ta", _ta), ("tu", _tu), ("kalibrasyon", _kalibrasyon)):
            if ad not in x:
                y = f(s)
                if y:
                    x[ad] = y
        x["gk"] += _gk(s)
        x["butceler"] += _butceler(s)
        o = _ornekleme(s)
        if o:
            x["ornekleme"].append(o)
        b = _belirsizlik_tablosu(s)
        if b:
            x.setdefault("referans" if b["referans"] else "hacim", b)
    ta, tu = x.get("ta"), x.get("tu")
    if ta:
        for s in sf.values():
            k = _yan_yana(s, len(ta["gruplar"]), len(ta["gruplar"][0])) if s.ad != ta["sayfa"] else None
            a = _anova(s)
            if k and a and "ta_anova" not in x and a[1] == len(ta["gruplar"]):
                x["ta_anova"] = dict(k, blok_sutunlari=a[0], bant=[k["baslik_satiri"], k["veri_ilk_satir"] + ta["son"] - ta["ilk"]])
            elif k and not a:
                x["kopyalar"].append(dict(k, bant=[1, 100000]))
    if tu:
        kisi = [(a, b) for c1, a, c2, b in _birlesik_sutun(sf[tu["sayfa"]], tu["c"] - 1) if tu["ilk"] <= a < tu["ort"]]
        x["tu"]["tekrar"] = kisi[0][1] - kisi[0][0] + 1
        x["tu"]["kisi_sayisi"] = len(kisi)
        for s in sf.values():
            if s.ad == tu["sayfa"]:
                continue
            a = _anova(s)
            y = _tu_anova(s, a[0], tu["n"], len(kisi), x["tu"]["tekrar"]) if a and a[1] == tu["n"] else None
            if y:
                x["tu_anova"] = y
            if _tu_kopyasi(s, tu["n"]) and (y or not a):
                x["tu_kopyalari"].append(_tu_kopyasi(s, tu["n"]))
    return x


def _birlesik_sutun(s, c):
    return sorted((c1, r1, c2, r2) for c1, r1, c2, r2 in s.birlesik if c1 == c2 == c)


GEREKLI = (("loq", "LOQ tayini"), ("dogrulama", "LOQ doğrulaması"), ("ta", "Tekrarlanabilirlik (TA1)"), ("ta_anova", "TA-ANOVA"),
           ("tu", "Tekrarüretilebilirlik (TÜ)"), ("tu_anova", "TÜ-ANOVA"), ("gk", "Geri kazanım"), ("butceler", "Toplam belirsizlik"))


def tani(paket, kalip, h=None):
    """Yüklenen Excel'in tanımı (alanlar/*.json biçiminde). Şart olan tablo yoksa Taninmadi.
    kalip: bakırın tanımı; başlık ve açıklamalar oradan gelir."""
    sf = sayfalari_oku(paket, h)
    x = bul(sf)
    eksik = [ad for k, ad in GEREKLI if not x.get(k)]
    if eksik:
        raise Taninmadi("Bu Excel tanınamadı, o yüzden yüklenmedi. Bulunamayan tablolar: %s.\n\n"
                        "Bu dosyayı gönderirseniz düzeni programa eklenir." % ", ".join(eksik))
    ek = {e["id"]: copy.deepcopy(e) for e in kalip["ekranlar"]}
    E = [_e_loq(ek["loq"], x), _e_dogrulama(ek["loq_dogrulama"], x["dogrulama"]), _e_ta(ek["ta1"], x), _e_tu(ek["tu"], x, sf)]
    E += _e_gk(ek["geri_kazanim"], x["gk"])
    for ad, f in (("hacim", _e_bel), ("referans", _e_bel), ("kalibrasyon", _e_kal)):
        if x.get(ad):
            E.append(f(ek[ad], x[ad]))
    E += _e_orn(ek["ornekleme"], x, sf)
    E.append(_e_toplam(ek["toplam"], x, E))
    E.append(ek["kk"])
    bulunmayan = [ad for k, ad in (("hacim", "Hacim ve cihaz belirsizliği"), ("referans", "Referans belirsizliği"),
                                   ("kalibrasyon", "Kalibrasyon belirsizliği"), ("ornekleme", "Örnekleme belirsizliği")) if not x.get(k)]
    return {"otomatik": 1, "ekranlar": E, "bosalt": _bosalt(x), "bulunmayan": bulunmayan, "kullanilmayan": _kullanilmayan(sf, x),
            "derisim_sayfalari": list(dict.fromkeys([x["ta"]["sayfa"], x["tu"]["sayfa"], x["ta_anova"]["sayfa"], x["tu_anova"]["sayfa"]]
                                                    + [k["sayfa"] for k in x["kopyalar"]])),
            "bulunan": _ozet(E, x),
            "not": "Bu Excel'in düzeni kendiliğinden tanındı. Word raporu bu düzende henüz hazır değil."}


def _kullanilmayan(sf, x):
    """Hiçbir adıma girmeyen, sayı içeren sayfalar (kullanıcı bilsin)"""
    var = {y["sayfa"] for v in x.values() for y in (v if isinstance(v, list) else [v]) if isinstance(y, dict)}
    return [s.ad for s in sf.values() if s.ad not in var and any(sayi_mi(v) for v in s.d.values())]


def baslik_yaz(t):
    """'KULLANIM SUYU' -> 'kullanım suyu'"""
    return " ".join(str(t).replace("İ", "i").replace("I", "ı").lower().split())


def _not(e, yazi):
    e["sonuclar"] = [s for s in e["sonuclar"] if s.get("tur") != "not"] + ([{"tur": "not", "ad": yazi}] if yazi else [])
    return e


def _e_loq(e, x):
    y, d = x["loq"], x["dogrulama"]
    s, sut = y["sayfa"], y["sut"]
    e.update(sayfa=s, ilk_satir=y["ilk"], son_satir=y["son"])
    e["sutunlar"] = [dict(k, sutun=harf(sut[a])) for k, a in zip(e["sutunlar"], ("no", "okunan", "gk", "tarih", "kisi"))]
    yer = {"Ortalama": (s, y["sonuc"]["ort"]), "Standart sapma": (s, y["sonuc"]["sd"]), "LOD": (s, y["sonuc"]["lod"]), "LOQ": (s, y["sonuc"]["loq"]),
           "LOQ doğrulaması": (d["sayfa"], d["karar"])}
    t = y["teyit"]
    if t:
        yer.update({"Teyit ortalaması": (s, t["ort"]), "Teyit standart sapması": (s, t["sd"])})
        e["secim"].update(ilk_satir=t["ilk"], son_satir=t["son"], hedef_sutun=harf(sut["okunan"]), kaynak_sutun=harf(sut["okunan"]),
                          aciklama="Yukarıdaki %d ölçümden rastgele seçilen %d ölçüm." % (y["son"] - y["ilk"] + 1, t["son"] - t["ilk"] + 1))
        for k, a in zip(e["secim"]["sutunlar"], ("no", None, "okunan", "gk", "tarih", "kisi")):
            if a:
                k["sutun"] = harf(sut[a])
    else:
        e.pop("secim")
    e["sonuclar"] = [dict(k, sayfa=yer[k["ad"]][0], hucre=yer[k["ad"]][1]) for k in e["sonuclar"] if k["ad"] in yer and yer[k["ad"]][1]]
    g = harf(sut["gercek"])
    e["bilgiler"][0]["hucreler"] = ["%s%d:%s%d" % (g, y["ilk"], g, y["son"])] + (["%s%d:%s%d" % (g, t["ilk"], g, t["son"])] if t else [])
    e["bilgiler"][1]["satir_sutunu"], e["bilgiler"][2]["satir_sutunu"] = harf(sut["tarih"]), harf(sut["kisi"])
    e["aciklama"] = "Gerçek değer, tarih ve analizi yapan bir kez girilir." + (" LOQ teyit için ölçümlerden rastgele seçilir." if t else "")
    return e


def _e_dogrulama(e, d):
    e["sayfa"] = d["sayfa"]
    for a, k in zip(e["alanlar"], ("n", "t_deger", "k")):
        a["hucre"] = d[k]
    for s, k in zip(e["sonuclar"], ("xloq", "kok", "S", "s", "karar")):
        s.update(sayfa=d["sayfa"], hucre=d[k])
    e["formul_hucreleri"] = [d["xloq"], d["kok"], d["k"], d["t"], d["S"]]
    return e


def _e_ta(e, x):
    y = x["ta"]
    s, i, c = y["sayfa"], y["ist"], harf(y["c0"])
    e.update(sayfa=s, ilk_satir=y["ilk"], son_satir=y["son"])
    e["tarih"]["hucre"], e["analist"]["satir"] = y["tarih"], y["kisi"]
    for k, a in zip(e["istatistikler"], ("ort", "sd", "rsd", "low", "high", "horrat", "r")):
        k["satir"] = i[a]
        if "karar_satiri" in k:
            k["karar_satiri"] = i["karar_" + a]
        if "limit_hucresi" in k:
            k["limit_hucresi"] = "%s%d" % (c, i[a] + 1)
    for k in e["sonuclar"]:
        a = {"TU RSDPOOL": "pool", "En kötü durum": "en_kotu", "Toplam(n-1)": "toplam_n"}.get(k.get("ad"))
        if a:
            k.update(sayfa=s, hucre="%s%d" % (c, i[a]))
        if k.get("satirlar"):
            k["satirlar"] = [i["karar_" + a] for a in ("low", "high", "rsd", "horrat")]
    e["yapi"].update(baslik_satiri=y["baslik"], ilk_sutun=c, seviye_sayisi=len(y["gruplar"]), tablo_son_satir=i["carpim"], bant_ilk=y["baslik"])
    e["anova"], e["kopyalar"] = x["ta_anova"], x["kopyalar"]
    ad = [x["ta_anova"]["sayfa"]] + [k["sayfa"] for k in x["kopyalar"]]
    notlar = [k for k in e["sonuclar"] if k.get("tur") == "not"]
    notlar[0]["ad"], notlar[1]["ad"] = "TU RSDPOOL toplam belirsizliğe gider.", "Kaydedince %s sayfasına yazılır." % " ve ".join(ad)
    return e


def _e_tu(e, x, sf):
    y, o, s = x["tu"], x["tu"]["ist"], sf[x["tu"]["sayfa"]]
    of = lambda a: o[a] - y["ort"]                # noqa: E731
    c, ilk = y["c"], harf(y["c"] + 1)
    sabit = lambda a, k=c + 1: s.sayi(o["ort"] + a, k)      # noqa: E731
    e.update(sayfa=y["sayfa"], ilk_satir=y["ilk"], kisi_sutunu=harf(c - 1))
    e["yapi"].update(seviye_sayisi=y["n"], baslik_satiri=y["ilk"] - 1, sutunlar=[harf(c + 1 + i) for i in range(y["n"])], capa_sutunu=harf(c), bant=[c - 1, c + y["n"]])
    lim = [of("low") + 1, of("high") + 1] + ([of("tablo")] if "tablo" in o else [])
    e["grubbs"] = {"ofsetler": [a for a in lim if sabit(a)], "n_ofsetleri": [a for a in ([of("n")] if "n" in o else []) if sabit(a)],
                   "n_etiketleri": [a for a in lim[:2] if sabit(a, c)]}
    for k, a in zip(e["istatistikler"], ("ort", "sd", "rsd", "low", "high", "horrat", "r")):
        k["ofset"] = of(a)
        if "karar" in k:
            k["karar"] = of("karar_" + a)
        if "limit_ofset" in k:
            k["limit_ofset"] = of(a) + 1
    for k in e["sonuclar"]:
        a = {"TU RSDPOOL": "pool", "En kötü durum": "en_kotu", "Toplam(n-1)": "toplam_n"}.get(k.get("ad"))
        if a:
            k.update(sayfa=y["sayfa"], sutun=ilk, ofset=of(a))
    e["anova"], e["tablo_kopyalari"] = x["tu_anova"], x["tu_kopyalari"]
    notlar = [k for k in e["sonuclar"] if k.get("tur") == "not"]
    notlar[0]["ad"] = "TU RSDPOOL toplam belirsizliğe gider."
    notlar[1]["ad"] = "Kaydedince %s sayfasına, kart yüklüyse orta derişimin değerleri karta da yazılır." % " ve ".join(k["sayfa"] for k in x["tu_kopyalari"])
    return e


def _e_gk(kalip, liste):
    out = []
    for i, y in enumerate(liste):
        e, s = copy.deepcopy(kalip), y["sayfa"]
        ad = baslik_yaz(y["ad"]) if len(liste) > 1 else ""
        e.update(id="geri_kazanim" + ("_%d" % (i + 1) if i else ""), sayfa=s, ilk_satir=y["ilk"], ilk_numune_hucresi=y["numune_no"], sutun=y["sut"], formul=y["formul"],
                 baslik="Geri kazanım" + (": " + ad if ad else ""), numune_turu=ad,
                 aciklama="Bilinen miktarda madde eklenmiş (spike) %s okunur. Her analistin numunesi, tarihi ve okumaları girilir; gerisini Excel hesaplar." % (ad or "numune"))
        e["yapi"].update(capa_sutunu=y["capa"], bant=[no(y["sut"]["kisi"]), no(y["sut"]["tarih"])])
        for k in e["sonuclar"]:
            a = {"Geri kazanım (ORT)": "gk", "SD": "sd", "n": "n", "U(x)": "u", "Relatif belirsizlik": "rel"}.get(k.get("ad"))
            if a:
                k.update(sayfa=s, sutun=y["yer"][a][1], ofset=y["yer"][a][0])
        out.append(_not(e, "Relatif belirsizlik toplam belirsizliğe gider."))
    return out


def _e_bel(e, y):
    e.update(sayfa=y["sayfa"], ilk_satir=y["ilk"], son_satir=y["son"])
    for k, a in zip(e["sutunlar"], ("ad", "faktor", "deger", "sapma", "u", "rel")):
        k["sutun"] = harf(y[a])
    e["sonuclar"][0].update(sayfa=y["sayfa"], hucre=y["sonuc"])
    if e["id"] == "hacim":
        e["aciklama"] = "Cam malzemenin ve cihazların değer ve sapmaları kalibrasyon sertifikalarından girilir. Adlarını da değiştirebilirsiniz."
    return _not(e, "Toplam belirsizliğe gider.")


def _e_kal(e, y):
    s = y["sayfa"]
    e.update(sayfa=s, ilk_satir=y["ilk"], son_satir=y["son"])
    e["bilgiler"][0]["hucreler"], e["bilgiler"][1]["hucreler"] = [y["co"]], [y["p"]]
    a, b, d, f = e["sutunlar"]
    a["sutun"], b["sutun"] = y["x"], y["y"]
    a.pop("kopya", None)
    if y["kopya"]:
        a["kopya"] = y["kopya"]
    d.update(sutun=y["dogru"][0], satir_farki=y["dogru"][1])
    f.update(sutun=harf(no(y["dogru"][0]) + 1), satir_farki=y["dogru"][1])
    yer = {"Kalibrasyon belirsizliği": "rsd", "U(Co)": "u", "a (kesim)": "kesim", "b (eğim)": "egim", "S": "S", "n": "n"}
    e["sonuclar"] = [dict(k, sayfa=s, hucre=y[yer[k["ad"]]]) for k in e["sonuclar"] if k.get("ad") in yer and y[yer[k["ad"]]]]
    return _not(e, "Toplam belirsizliğe gider.")


def _bagli_butce(x, sayfa):
    """Bu sayfayı kullanan belirsizlik bütçesinin adı ('SU-NEHİR'); örnekleme sayfasının numune türü oradan anlaşılır"""
    return next((b["ad"] for b in x["butceler"] if any(sayfa + "'!" in f or sayfa + "!" in f for f in b["formuller"])), "")


def _e_orn(kalip, x, sf):
    out = []
    for i, y in enumerate(x["ornekleme"]):
        s = y["sayfa"]
        tur = baslik_yaz(_bagli_butce(x, s)) if len(x["ornekleme"]) > 1 else ""
        ortak = dict(id="ornekleme" + ("_%d" % (i + 1) if i else ""), baslik="Örnekleme belirsizliği" + (": " + (tur or baslik_yaz(s)) if len(x["ornekleme"]) > 1 else ""),
                     sayfa=s, ilk_satir=y["ilk"], numune_turu=tur)
        yer = {"Örneklemeden gelen (H25)": y["sonuc"], "RSD(A)": y["rsda"], "RSD(S)": y["rsds"], "ORTALAMA": y["ortalama"], "STANDART SAPMA": y["sd"]}
        e = copy.deepcopy(kalip)
        e["sonuclar"] = [dict(k) for k in e["sonuclar"] if yer.get(k.get("ad"))]
        for k in e["sonuclar"]:
            h = yer[k["ad"]]
            k["sayfa"] = s
            if k.get("vurgu"):
                k["ad"] = "Örneklemeden gelen (%s)" % h
            if y["tam"]:
                k.update(sutun=re.match("[A-Z]+", h).group(0), ofset=_ayir(h)[0] - y["ort"])
            else:
                k.pop("sutun", None), k.pop("ofset", None)
                k["hucre"] = h
        _not(e, "Toplam belirsizliğe %s gider: hedefler arası (between target) fark." % y["sonuc"])
        if y["tam"]:
            e.update(ortak)
            e["yapi"].update(capa_formul="J")
        else:                                      # sütunları başka olan düzen: sabit satırlı sade tablo
            c = y["c"] - 6
            adlar = [k for k in range(1, c) if isinstance(sf[s].d.get((y["ilk"], k)), str)]
            sut = [{"baslik": "%d. nokta no" % (n + 1) if len(adlar) > 1 else "Nokta no", "sutun": harf(k), "tur": "yazi", "genislik": 128} for n, k in enumerate(adlar)]
            sut += [{"baslik": b, "sutun": harf(c + k), "tur": "giris", "genislik": 112}
                    for k, b in enumerate(("1. örnek (1)", "1. örnek (2)", "2. örnek (1)", "2. örnek (2)"))]
            sut += [{"baslik": "Ortalama", "sutun": harf(y["c"] + 1), "tur": "hesap", "ondalik": 4, "genislik": 92}]
            e = dict(ortak, dosya="mv", son_satir=y["son"], tablo_baslik="Numune alma noktaları", sutunlar=sut, sonuclar=e["sonuclar"],
                     aciklama="Her noktadan iki örnek alınır, her örnek iki kez analiz edilir.")
        out.append(e)
    return out


def _e_toplam(e, x, ekranlar):
    e["butceler"], e["sonuclar"], ad0 = [], [], len({sade(b["ad"]) for b in x["butceler"]}) > 1
    ilk = True
    for b in x["butceler"]:
        ek = "örnekleme dahil" if b["ornekleme"] else "örnekleme hariç"
        tur = baslik_yaz(b["ad"]) if ad0 else ""
        bas = "%s, %s" % (tur, ek) if tur else ek
        bas = {"i": "İ", "ı": "I"}.get(bas[0], bas[0].upper()) + bas[1:]
        e["butceler"].append({"baslik": bas, "sayfa": b["sayfa"], "satirlar": b["satirlar"], "birlesik": b["birlesik"], "genisletilmis": b["genis"]})
        e["sonuclar"].append({"ad": bas, "kisa_ad": "Genişletilmiş belirsizlik", "sayfa": b["sayfa"], "hucre": b["genis"], "yuzde": True, "ondalik": 1, **({"vurgu": True} if ilk else {})})
        ilk = False
    e["sayfa"] = x["butceler"][0]["sayfa"]
    e["sonuclar"].append({"tur": "not", "ad": "Genişletilmiş belirsizlikler. k = 2, %95 güven aralığında."})
    e["adimlar"] = {k["sayfa"]: k["id"] for k in reversed(ekranlar) if k["id"] not in ("loq", "loq_dogrulama")}
    for k, y in zip([k for k in ekranlar if k["id"].startswith("geri_kazanim")], x["gk"]):       # aynı sayfada iki tablo: hücresine göre
        e["adimlar"]["%s!%s" % (y["sayfa"], y["yer"]["rel"][1])] = k["id"]
    return e


def _bosalt(x):
    """'Ölçümler boşaltılsın' denince silinenler (duzen.temiz_kopya); LOQ ve TA1 orada kendi kurallarıyla boşaltılır"""
    t, a = x["tu"], x["tu_anova"]
    capa = harf(t["c"])
    out = [{"sayfa": t["sayfa"], "ilk": t["ilk"], "son_yazi": [capa, "ORT"], "sutunlar": [harf(c) for c in range(t["c"] - 1, t["c"] + 1 + t["n"])]},
           {"sayfa": a["sayfa"], "ilk": a["veri_ilk_satir"], "sadece_sayi": True}]
    out += [{"sayfa": k["sayfa"], "ilk": k["baslik_satiri"] + 1} for k in x["tu_kopyalari"] if k["sayfa"] != a["sayfa"]]
    out += [{"sayfa": k["sayfa"], "ilk": k["baslik_satiri"] + 1, "son": k["baslik_satiri"] + t["ort"] - t["ilk"], "sutunlar": [harf(k["sutun"]), harf(k["sutun"] + 1)]}
            for k in x["tu_kopyalari"] if k["sayfa"] == a["sayfa"]]
    out += [{"sayfa": k["sayfa"], "ilk": k["analist_satiri"]} for k in x["kopyalar"]]
    for g in x["gk"]:
        s = g["sut"]
        out.append({"sayfa": g["sayfa"], "ilk": g["ilk"], "son_yazi": [g["capa"], "ORT"], "sutunlar": [s[k] for k in ("kisi", "numune", "spike", "teorik", "okunan", "tarih") if s[k]]})
        r, c = _ayir(g["numune_no"])
        out.append({"sayfa": g["sayfa"], "ilk": r, "son": r, "sutunlar": [harf(c)]})
    if x.get("kalibrasyon"):
        k = x["kalibrasyon"]
        out.append({"sayfa": k["sayfa"], "ilk": k["ilk"], "son": k["son"], "sutunlar": [k["y"]]})
    for o in x["ornekleme"]:
        c = o["c"] - 6
        out.append({"sayfa": o["sayfa"], "ilk": o["ilk"], "son": o["son"], "sutunlar": list("ABCEFGHI") if o["tam"] else [harf(k) for k in range(1, c + 4)]})
        if o["liste"] and not o["tam"]:
            out.append({"sayfa": o["sayfa"], "ilk": o["liste"][0], "sutunlar": [harf(k) for k in o["liste"][1]], "kalsin": "BİRİM"})
        for h in o["alanlar"]:
            r, k = _ayir(h)
            out.append({"sayfa": o["sayfa"], "ilk": r, "son": r, "sutunlar": [harf(k)]})
    return out


def _ozet(ekranlar, x):
    """Onay penceresinde gösterilenler: [ekran id, başlık, sayfa, yer]"""
    t, u = x["ta"], x["tu"]
    son = t["gruplar"][-1][-1]
    yer = {"loq": "%d ölçüm" % (x["loq"]["son"] - x["loq"]["ilk"] + 1), "loq_dogrulama": "n: %s, sonuç: %s" % (x["dogrulama"]["n"], x["dogrulama"]["karar"]),
           "ta1": "%s:%s, %d analist, %d derişim, %d tekrar" % (ref(t["ilk"], t["c0"]), ref(t["son"], son), len(t["gruplar"][0]), len(t["gruplar"]), t["son"] - t["ilk"] + 1),
           "tu": "%s:%s, %d analist, %d ölçüm" % (ref(u["ilk"], u["c"] + 1), ref(u["ort"] - 1, u["c"] + u["n"]), u["kisi_sayisi"], u["ort"] - u["ilk"])}
    out = []
    g, o = iter(x["gk"]), iter(x["ornekleme"])
    for e in ekranlar:
        if e["id"] == "kk":
            continue
        a = yer.get(e["id"])
        if e["id"].startswith("geri_kazanim"):
            y = next(g)
            a = "%s%d:%s%d, %d okuma" % (y["sut"]["kisi"], y["ilk"], y["sut"]["tarih"], y["ort"] - 1, y["ort"] - y["ilk"])
        elif e["id"].startswith("ornekleme"):
            y = next(o)
            a = "%d nokta" % (y["son"] - y["ilk"] + 1)
        elif e["id"] == "kalibrasyon":
            a = "%d nokta" % (e["son_satir"] - e["ilk_satir"] + 1)
        elif e["id"] in ("hacim", "referans"):
            a = "%d satır" % (e["son_satir"] - e["ilk_satir"] + 1)
        elif e["id"] == "toplam":
            a = "%d bütçe" % len(e["butceler"])
        out.append([e["id"], e["baslik"], e["sayfa"], a or ""])
    return out


def kart_araligi(paket, ekran):
    """Kalite kontrol kartındaki gözlem satırları ve birleşik personel hücresi karttan okunur (satır sayısı karttan karta değişir)"""
    s = sayfalari_oku(paket)[ekran["sayfa"]]
    r = ekran["ilk_satir"]
    if not s.formul(r, 4):
        return
    while s.formul(r + 1, 4):
        r += 1
    ekran["son_satir"] = r
    ekran["birlesik_personel"] = any(c1 <= 12 <= c2 and r1 == ekran["ilk_satir"] and r2 > r1 for c1, r1, c2, r2 in s.birlesik)
