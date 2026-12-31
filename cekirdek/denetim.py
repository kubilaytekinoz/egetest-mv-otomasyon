# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# FORMÜL KONTROLÜ
# Tanınan Excel'deki şüpheli yerleri listeler: eksik aralık, sürüklenince artmış sınır, elle yazılmış sonuç ...
# Program kendiliğinden HİÇBİR formülü değiştirmez. Her bulgunun yanında önerilen düzeltme durur; sadece
# kullanıcının işaretledikleri, sadece programın kopyasında uygulanır. Önerisi olmayanlar yalnızca bilgidir.
#
# Bulgu: {"id", "baslik", "aciklama", "yerler": ["TA1 E13"], "duzelt": [(sayfa, hücre, "formül" | sayı)]}
# ---------------------------------------------------------------------------
import re
import statistics

from openpyxl.formula.translate import Translator
from openpyxl.utils import column_index_from_string as no

from motor.excel_hesap import Hesaplayici, HataDeger

from .tani import sayfalari_oku, sayi_mi, ref, _ayir, bul, baslik_yaz


def _tasi(f, a, b):
    """a hücresindeki formülün b hücresine kopyalanmış hali"""
    return Translator(f, origin=a).translate_formula(b)


def _aralik(f):
    m = re.search(r"\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)", f)
    return (m, int(m.group(2)), int(m.group(4))) if m else (None, 0, 0)


def _aralik_yaz(f, ilk, son):
    return re.sub(r"(\$?[A-Z]+\$?)\d+:(\$?[A-Z]+\$?)\d+", lambda m: "%s%d:%s%d" % (m.group(1), ilk, m.group(2), son), f, count=1)


class Denetim:
    def __init__(self, paket):
        self.h = Hesaplayici(paket)
        self.sf = sayfalari_oku(paket, self.h)
        self.x = bul(self.sf)
        self.out = []

    def ekle(self, kimlik, baslik, aciklama, yerler, duzelt=()):
        if yerler:
            self.out.append({"id": kimlik, "baslik": baslik, "aciklama": aciklama, "yerler": yerler, "duzelt": [tuple(d) for d in duzelt]})

    def calis(self):
        for f in (self._ta, self._araliklar, self._loq, self._gk, self._butce, self._ornekleme, self._kalibrasyon):
            f()
        return self.out

    # ------------------------------------------------------------------
    def _ta(self):
        t = self.x["ta"]
        s, sut = self.sf[t["sayfa"]], [c for g in t["gruplar"] for c in g]
        # komşularından farklı formül (E13'te ortalama yerine =F16 gibi) ya da formül yerine sayı
        yer, duz = [], []
        for r in range(t["son"] + 1, t["ist"]["carpim"] + 1):
            f = {c: s.formul(r, c) for c in sut}
            ayni = {}
            for c, v in f.items():
                if v:
                    ayni.setdefault(_tasi(v, ref(r, c), ref(r, 600)).replace("$", ""), []).append(c)
            if not ayni:
                continue
            # D27 =D13/D2 ve D27 =D13/$D$2 aynı yeri gösterir: sonucu aynı olan farklı yazım hata değildir
            cok = max(ayni.values(), key=len)
            if len(cok) * 2 <= len(sut):
                continue
            for c in sut:
                if c in cok:
                    continue
                yeni = _tasi(f[cok[0]], ref(r, cok[0]), ref(r, c))
                a, b = self.h.deger(s.ad, ref(r, c)), self._dene(s.ad, ref(r, c), yeni)
                if sayi_mi(a) and sayi_mi(b) and abs(a - b) <= 1e-9 * max(1, abs(b)):
                    continue
                if f[c] and re.search(r"\$?[A-Z]+\$?2\b", f[c]):
                    continue
                yer.append("%s %s" % (s.ad, ref(r, c)))
                duz.append((s.ad, ref(r, c), yeni))
        self.ekle("ta_formul", "Yanındaki sütunlardan farklı formül", "Aynı satırdaki diğer analistlerle aynı hesap yapılmıyor.", yer, duz)
        # sürüklenince artmış sınırlar: 2,02 / 3,02 / 4,02 ...
        yer, duz = [], []
        for r in range(t["son"] + 1, t["ist"]["carpim"] + 1):
            v = [s.d.get((r, c)) for c in sut]
            if all(sayi_mi(q) for q in v) and len(set(v)) > 1 and abs(v[1] - v[0] - 1) < 1e-9:
                yer.append("%s %s:%s" % (s.ad, ref(r, sut[0]), ref(r, sut[-1])))
                duz += [(s.ad, ref(r, c), v[0]) for c in sut[1:]]
        self.ekle("ta_sinir", "Sürüklenince artmış sınır ya da katsayı", "Bütün sütunlarda aynı olması gereken sayı 2,02, 3,02, 4,02 diye artmış. Geniş sınır, uygun olmayanı UYGUN gösterebilir.", yer, duz)
        # Grubb High kendi satırına bakmalı
        for ad, z, sutunlar in (("TA1", t, sut), ("TÜ", self.x["tu"], [self.x["tu"]["c"] + 1 + i for i in range(self.x["tu"]["n"])])):
            q, i = self.sf[z["sayfa"]], z["ist"]
            yer, duz = [], []
            for c in sutunlar:
                f = q.formul(i["karar_high"], c)
                m = re.match(r"=IF\((.+?)<(\$?[A-Z]+\$?\d+),", f)
                if m and m.group(1).replace("$", "") != ref(i["high"], c):
                    yer.append("%s %s" % (q.ad, ref(i["karar_high"], c)))
                    duz.append((q.ad, ref(i["karar_high"], c), f.replace("(" + m.group(1) + "<", "(" + ref(i["high"], c) + "<", 1)))
            self.ekle("high_" + ad, "%s: Grubb High kontrolü başka hücreye bakıyor" % ad, "Grubb High yerine Grubb low'dan 9 çıkarılıp karşılaştırılıyor; neredeyse her zaman UYGUN çıkar.", yer, duz)

    def _dene(self, sayfa, hucre, yeni):
        """Hücredeki formül 'yeni' olsaydı sonucu ne olurdu?"""
        h, k = self.h, (sayfa, hucre)
        ef, es = h.formuller.get(k), h.sabitler.pop(k, None)
        h.formuller[k] = yeni
        h.sonuc.clear()
        v = h.deger(sayfa, hucre)
        if ef is None:
            h.formuller.pop(k)
        else:
            h.formuller[k] = ef
        if es is not None:
            h.sabitler[k] = es
        h.sonuc.clear()
        return v

    # ------------------------------------------------------------------
    def _aralik_bak(self, s, hucreler, ilk, son):
        """Aralığı ölçümlerin hepsini kapsamayan formüller"""
        yer, duz = [], []
        for r, c in hucreler:
            f = s.formul(r, c)
            m, a, b = _aralik(f)
            if m and m.group(1) == m.group(3) and (a, b) != (ilk, son):
                yer.append("%s %s" % (s.ad, ref(r, c)))
                duz.append((s.ad, ref(r, c), _aralik_yaz(f, ilk, son)))
        return yer, duz

    def _araliklar(self):
        u = self.x["tu"]
        s, i = self.sf[u["sayfa"]], u["ist"]
        sut = range(u["c"] + 1, u["c"] + 1 + u["n"])
        yer, duz = self._aralik_bak(s, [(r, c) for r in range(u["ort"], i["low"]) for c in sut] + ([(i["n"], c) for c in sut] if "n" in i else [])
                                    + [(i["low"] + 1, u["c"]), (i["high"] + 1, u["c"])], u["ilk"], u["ort"] - 1)
        kac = self._disarida(s, u["ort"], u["c"] + 1, u["ilk"], u["ort"] - 1)
        self.ekle("tu_aralik", "TÜ: hesap bütün ölçümleri almıyor", "Ölçümler %d - %d. satırlarda. %s" % (u["ilk"], u["ort"] - 1, kac), yer, duz)

    def _disarida(self, s, r, c, ilk, son):
        _m, a, b = _aralik(s.formul(r, c))
        d = [k for k in range(ilk, son + 1) if not a <= k <= b]
        return "%d - %d. satırlardaki %d ölçüm hesaba katılmıyor." % (d[0], d[-1], len(d)) if d else "Aralık boş satırlara ya da kendisine taşıyor."

    def _loq(self):
        q = self.x["loq"]
        s = self.sf[q["sayfa"]]
        yer, duz = self._aralik_bak(s, [_ayir(q["sonuc"][k]) for k in ("sd", "ort")], q["ilk"], q["son"])
        if yer:
            self.ekle("loq_aralik", "LOQ: hesap bütün ölçümleri almıyor", self._disarida(s, *_ayir(q["sonuc"]["sd"]), q["ilk"], q["son"]), yer, duz)
        yer, duz, c, o, g = [], [], q["sut"]["gk"], q["sut"]["okunan"], q["sut"]["gercek"]
        satir = list(range(q["ilk"], q["son"] + 1)) + (list(range(q["teyit"]["ilk"], q["teyit"]["son"] + 1)) if q["teyit"] else [])
        for r in satir:
            a, b = self.h.deger(s.ad, ref(r, o)), self.h.deger(s.ad, ref(r, g))
            if s.sayi(r, c) and sayi_mi(a) and sayi_mi(b) and b and abs(s.d[(r, c)] - a / b) > 5e-4:
                yer.append("%s %s" % (s.ad, ref(r, c)))
                duz.append((s.ad, ref(r, c), "=%s/%s" % (ref(r, o), ref(r, g))))
        self.ekle("loq_gk", "LOQ: elle yazılmış geri kazanım, hesapla tutmuyor", "Formül yerine sayı yazılmış ve okunan / gerçek değerden farklı.", yer, duz)

    # ------------------------------------------------------------------
    def _gk(self):
        for n, g in enumerate(self.x["gk"]):
            s, ilk, son, c = self.sf[g["sayfa"]], g["ilk"], g["ort"] - 1, no(g["sut"]["gk"])
            ad = "Geri kazanım" + (" (%s)" % baslik_yaz(g["ad"]) if len(self.x["gk"]) > 1 else "")
            f0 = s.formul(ilk, c)
            yer, duz, farkli, kisi = [], [], 0, None
            for r in range(ilk, son + 1):
                if s.sayi(r, c):
                    yeni = _tasi(f0, ref(ilk, c), ref(r, c))
                    v = self._dene(s.ad, ref(r, c), yeni)
                    farkli += sayi_mi(v) and abs(v - s.d[(r, c)]) > 5e-4
                    kisi = kisi or r
                    yer.append("%s %s" % (s.ad, ref(r, c)))
                    duz.append((s.ad, ref(r, c), yeni))
            if yer:
                a = "%d okumanın yüzdesi formül değil, elle yazılmış" % len(yer)
                a += "; %d tanesi hesapla tutmuyor (ör. %s: %s yazıyor, hesap %s)." % self._ornek(s, duz, farkli) if farkli else ". Şu an doğru, ama okuma değişirse güncellenmez."
                self.ekle("gk_elle_%d" % n, ad + ": elle yazılmış sonuçlar", a, yer, duz)
            alt = []
            for r in range(son + 1, son + 5):
                for k in range(no(g["sut"]["kisi"]), no(g["sut"]["tarih"]) + 1):
                    if _aralik(s.formul(r, k))[0]:
                        alt.append((r, k))
            yer, duz = self._aralik_bak(s, alt, ilk, son)
            nr, nc = g["ort"] + g["yer"]["n"][0], no(g["yer"]["n"][1])
            if s.sayi(nr, nc) and s.d[(nr, nc)] != son - ilk + 1:
                yer.append("%s %s" % (s.ad, ref(nr, nc)))
                duz.append((s.ad, ref(nr, nc), "=COUNT(%s:%s)" % (ref(ilk, c), ref(son, c))))
            self.ekle("gk_aralik_%d" % n, ad + ": hesap bütün okumaları almıyor",
                      "Okumalar %d - %d. satırlarda; ortalama, SD ya da n bunların bir kısmıyla hesaplanıyor." % (ilk, son), yer, duz)

    def _ornek(self, s, duz, farkli):
        for syf, h, f in duz:
            v, e = self._dene(syf, h, f), s.d[_ayir(h)]
            if abs(v - e) > 5e-4:
                return farkli, h, _yaz(round(e, 3)), _yaz(round(v, 3))

    # ------------------------------------------------------------------
    def _butce(self):
        """Örnekleme sonucu sayfasında zaten 100'e bölünmüşken bütçede bir daha bölünmesi"""
        yer, duz = [], []
        for b in self.x["butceler"]:
            s = self.sf[b["sayfa"]]
            for r in range(b["satirlar"][0], b["satirlar"][1] + 1):
                m = re.match(r"^=(?:'([^']+)'|([^!']+))!\$?([A-Z]+)\$?(\d+)/100$", s.formul(r, 4))
                if m and re.search(r"/100$", self.h.formuller.get((m.group(1) or m.group(2), m.group(3) + m.group(4)), "")):
                    yer.append("%s %s" % (s.ad, ref(r, 4)))
                    duz.append((s.ad, ref(r, 4), s.formul(r, 4)[:-4]))
        self.ekle("iki_kez", "Örnekleme belirsizliği iki kez 100'e bölünmüş",
                  "Değer kendi sayfasında 100'e bölünmüş, burada bir daha bölünüyor. Toplam belirsizliğe olması gerekenin yüzde biri giriyor.", yer, duz)

    def _ornekleme(self):
        uc, kok = [], []
        for o in self.x["ornekleme"]:
            s, c = self.sf[o["sayfa"]], o["c"] - 6
            for r in range(o["ilk"], o["son"] + 1):
                v = [s.d.get((r, c + i)) for i in range(4)]
                if all(sayi_mi(q) and q > 0 for q in v):
                    m = statistics.median(v)
                    uc += ["%s %s: %s (yanındakiler %s)" % (s.ad.strip(), ref(r, c + i), _yaz(q), ", ".join(_yaz(z) for j, z in enumerate(v) if j != i))
                           for i, q in enumerate(v) if q > 5 * m or q < m / 5]
            h = _ayir(o["sonuc"])[0]
            for r in range(o["ort"], h + 1):
                for k in range(1, 14):
                    if re.match(r"^=SQRT\((?:ABS\()?[A-Z]+\d+\*[A-Z]+\d+\)\)?-\(", s.formul(r, k)):
                        kok.append("%s %s" % (s.ad.strip(), ref(r, k)))
        self.ekle("uc_deger", "Yanındakilerden çok farklı okuma", "Virgül kaymış olabilir. " + "; ".join(uc) + ". Doğruysa bırakın, değilse örnekleme ekranında düzeltin.", [u.split(":")[0] for u in uc])
        self.ekle("karekok", "Karekök parantezi erken kapanıyor", "=SQRT(M15*M15)-(M18*M18) yazılmış; fark karekökün dışında kalıyor. Hangisinin doğru olduğuna kalite sorumlunuz karar vermeli, program değiştirmez.", kok)

    def _kalibrasyon(self):
        k = self.x.get("kalibrasyon")
        if not k:
            return
        co = self.h.deger(k["sayfa"], k["co"])
        x = [self.h.deger(k["sayfa"], "%s%d" % (k["x"], r)) for r in range(k["ilk"], k["son"] + 1)]
        if sayi_mi(co) and all(sayi_mi(v) for v in x) and not min(x) <= co <= max(x):
            self.ekle("co", "Kalibrasyonda Co, doğrunun dışında", "Numunede okunan ortalama (Co) %s, kalibrasyon noktaları %s ile %s arasında. Kalibrasyon ekranında düzeltebilirsiniz." % (_yaz(co), _yaz(min(x)), _yaz(max(x))),
                      ["%s %s" % (k["sayfa"], k["co"])])


def _yaz(v):
    return ("%.6g" % v).replace(".", ",")


def denetle(paket):
    return Denetim(paket).calis()


def uygula(paket, bulgular):
    """Kullanıcının işaretlediği düzeltmeleri programın kopyasına yazar. Biçim aynı kalır."""
    from motor import yapi
    duz = [d for b in bulgular for d in b["duzelt"]]
    for s in {d[0] for d in duz}:
        yapi.paylasimli_formulleri_ac(paket, s)
    for s, h, v in duz:
        if isinstance(v, str):
            paket.formul_yaz(s, h, v.lstrip("="))
        else:
            paket.yaz(s, h, v)
    return len(duz)


def sonuclar(paket, ekranlar, bulgular=()):
    """İşaretlenen düzeltmelerle ana sonuçlar: [(ad, değer, yüzde mi, birim)]. Paket değişmez, sadece hesap denenir."""
    h = Hesaplayici(paket)
    for b in bulgular:
        for s, r, v in b["duzelt"]:
            h.sabitler.pop((s, r), None)
            h.formuller.pop((s, r), None)
            (h.formuller if isinstance(v, str) else h.sabitler)[(s, r)] = v
    out = []
    for e in ekranlar:
        for s in e.get("sonuclar", []):
            if s.get("hucre") and (s.get("vurgu") and e["id"] in ("loq", "ta1") or e["id"] == "toplam"):
                out.append((e["baslik"] if e["id"] != "toplam" else s["ad"], s))
            elif s.get("vurgu") and e["id"] == "tu":
                out.append((e["baslik"], dict(s, hucre="%s%d" % (s["sutun"], _ort_satiri(h, e) + s["ofset"]))))
    d = []
    for ad, s in out:
        v = h.deger(s["sayfa"], s["hucre"])
        d.append((ad, None if isinstance(v, HataDeger) or not sayi_mi(v) else v, bool(s.get("yuzde")), s.get("birim", "")))
    return d


def _ort_satiri(h, e):
    y = e["yapi"]
    return next(r for r in range(e["ilk_satir"], 500) if h.sabitler.get((e["sayfa"], "%s%d" % (y["capa_sutunu"], r))) == y["capa"])
