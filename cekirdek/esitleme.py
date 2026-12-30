# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# METOTLARI EŞİTLEME  (adminin bilgisayarları arasında, sunucu üzerinden)
#
# Her metot bir bütün olarak gider gelir: programdaki kopyalar (Excel, kart, Word, metot.json) ve kayıt klasöründeki çalışma dosyaları.
# Program hep bu bilgisayardaki dosyalarla çalışır; sunucu yoksa hiçbir şey değişmez, bağlanınca kaldığı yerden eşitlenir.
#
# Karar üç hale bakarak verilir:  burada şu an ne var / en son eşitlendiğinde ne vardı / sunucuda ne var
#   sadece burası değişmişse   -> gönderilir
#   sadece sunucu değişmişse   -> alınır
#   ikisi de değişmişse        -> kullanıcıya sorulur; seçilmeyen hal kayıt klasöründe "Yedek" içinde kalır
#
# Her metodun değişmeyen bir kimliği vardır (metodun klasöründe kimlik.txt): adı ya da klasörü değişse de aynı metot olduğu bilinir.
# Burada arayüz ve ağ yoktur; dosyalara dokunan her şey ana iş parçacığında çalışır (Windows'ta aynı dosyayı iki yer birden açmasın).
# ---------------------------------------------------------------------------
import datetime as dt
import hashlib
import json
import os
import re
import shutil
import uuid

from .ayarlar import json_yaz, veri_klasoru
from .belge import kayitlari_yeni_ada_tasi, metot_adini_degistir, metot_kayit_klasoru
from .metotlar import Metot, metotlar_klasoru, metotlari_listele, metot_sil, _kod_uret
from .personel import tr_buyuk

KIMLIK = "kimlik.txt"
ROLLER = ("mv", "kk", "word")


class Ertelendi(Exception):
    """Şimdi yapılamadı (dosya açık, klasöre ulaşılamıyor); sonra yeniden denenir"""


def _ad_anahtari(ad):
    from .belge import guvenli_klasor_adi
    return tr_buyuk(guvenli_klasor_adi(ad))


def kimlik(metot):
    """Metodun kimliği; yoksa verilir"""
    yol = os.path.join(metot.klasor, KIMLIK)
    try:
        with open(yol, encoding="ascii") as f:
            k = f.read().strip()
        if re.fullmatch(r"[0-9a-f]{32}", k):
            return k
    except (OSError, ValueError):
        pass
    k = uuid.uuid4().hex
    kimlik_yaz(metot, k)
    return k


def kimlik_yaz(metot, k):
    yol = os.path.join(metot.klasor, KIMLIK)
    with open(yol + ".tmp", "w", encoding="ascii") as f:
        f.write(k)
    os.replace(yol + ".tmp", yol)


class Yerel:
    """Bir metodun bu bilgisayardaki hali. dosyalar: {'metot/mv__a.xlsx': {'sha','boy','mt'}}, yerler: aynı anahtar -> dosya yolu"""

    def __init__(self, metot, k, dosyalar, yerler, sablonlar):
        self.metot, self.kimlik, self.dosyalar, self.yerler, self.sablonlar = metot, k, dosyalar, yerler, sablonlar
        self.eksik = set()                 # çalışma dosyası bu bilgisayarda kaybolmuş: sunucudan geri getirilecek
        self.ozet = {y: d["sha"] for y, d in dosyalar.items()}


class Esitleme:
    def __init__(self, ayarlar, sunucu_izi):
        self.ayarlar, self.yol = ayarlar, os.path.join(veri_klasoru(), "esitleme.json")
        self._izler = {}                   # dosya yolu -> (tarih, boy, parmak izi): değişmeyen dosya yeniden okunmasın
        self.durum = {"sunucu": sunucu_izi, "metotlar": {}, "silinecek": {}}
        try:
            with open(self.yol, encoding="utf-8") as f:
                d = json.load(f)
            if d.get("sunucu") == sunucu_izi:          # başka sunucuya geçildiyse eski notlar geçersiz
                self.durum.update(d)
        except (OSError, ValueError):
            pass

    def _sakla(self):
        json_yaz(self.yol, self.durum)

    # ---- bu bilgisayardaki hal ------------------------------------------------
    def _iz(self, yol):
        s = os.stat(yol)
        eski = self._izler.get(yol)
        if eski is None or eski[:2] != (s.st_mtime_ns, s.st_size):
            with open(yol, "rb") as f:
                eski = self._izler[yol] = (s.st_mtime_ns, s.st_size, hashlib.sha256(f.read()).hexdigest())
        return {"sha": eski[2], "boy": eski[1], "mt": eski[0]}

    def kopyalar(self, metot):
        """'Her kayıtta yeni kopya' ayarında kaydedilen tarihli Excel'lerin en yenisi"""
        ad = metot.kayit_adi("mv")
        if not ad:
            return []
        govde, uzanti = os.path.splitext(ad)
        d = re.compile(re.escape(govde) + r"_\d{4}-\d\d-\d\d_\d{6}" + re.escape(uzanti) + "$")
        k = metot_kayit_klasoru(self.ayarlar, metot.ad)
        return sorted(x for x in (os.listdir(k) if os.path.isdir(k) else []) if d.match(x))[-1:]

    def _yerler(self, metot):
        """Metodun eşitlenen dosyaları: {anahtar: yol}"""
        out, k = {}, metot_kayit_klasoru(self.ayarlar, metot.ad)
        for ad in os.listdir(metot.klasor):
            yol = os.path.join(metot.klasor, ad)
            if ad != KIMLIK and not ad.endswith(".tmp") and os.path.isfile(yol):
                out["metot/" + ad] = yol
        for rol in ROLLER:
            ad = metot.kayit_adi(rol)
            if ad and os.path.isfile(os.path.join(k, ad)):
                out["kayit/" + rol] = os.path.join(k, ad)
        for ad in self.kopyalar(metot):
            out["kopya/" + ad] = os.path.join(k, ad)
        return out

    def yerel(self, metot):
        """Metodun şu anki hali; dosyalardan biri okunamıyorsa Ertelendi"""
        k, yerler = kimlik(metot), self._yerler(metot)
        try:
            y = Yerel(metot, k, {a: self._iz(p) for a, p in yerler.items()}, yerler,
                      {rol: "%s|%s" % (s.get("dosya"), s.get("yuklenme")) for rol, s in (metot.veri.get("sablonlar") or {}).items()})
        except OSError:
            raise Ertelendi("%s: dosyalardan biri okunamadı, başka bir programda açık olabilir." % metot.ad)
        # Çalışma dosyası yok olmuşsa (kayıt klasörü değişti, elle silindi) boş hal gönderilip diğer bilgisayardaki iş silinmesin.
        # Yeni bir Excel yüklenip baştan başlandıysa (şablon değişmiş) yokluğu doğrudur.
        eski = self.durum["metotlar"].get(k)
        if eski:
            for rol in ROLLER:
                a = "kayit/" + rol
                if a in eski["ozet"] and a not in y.ozet and eski.get("sablonlar", {}).get(rol) == y.sablonlar.get(rol) is not None:
                    y.ozet[a] = eski["ozet"][a]
                    y.eksik.add(a)
        return y

    def imza(self):
        """Bu bilgisayarda bir şey değişti mi diye hızlıca bakmak için (dosyalar okunmaz)"""
        out = []
        for m in metotlari_listele():
            try:
                for a, yol in sorted(self._yerler(m).items()):
                    s = os.stat(yol)
                    out.append((m.kod, a, s.st_mtime_ns, s.st_size))
            except OSError:
                out.append((m.kod, None, 0, 0))
        return out, sorted(self.durum["silinecek"])

    # ---- karar -------------------------------------------------------------------
    def silindi(self, metot):
        """Kullanıcı metodu bu bilgisayarda sildi; sunucudan da silinsin (metot_sil'den önce çağrılır)"""
        k = kimlik(metot)
        d = self.durum["metotlar"].pop(k, None)
        if d:
            self.durum["silinecek"][k] = d["rev"]
            self._sakla()

    def kararlar(self, sunucudakiler):
        """[(iş, sunucudaki, Yerel ya da None)] ve ertelenen metotların açıklamaları.
        iş: 'gonder' | 'al' | 'geri_getir' | 'sil_burada' | 'sil_sunucuda' | 'sor'"""
        sunucu = {m["kimlik"]: m for m in sunucudakiler}
        isler, ertelenen, burada, degisti = [], [], {}, False
        metotlar = metotlari_listele()
        adlar = {_ad_anahtari(m["ad"]): m["kimlik"] for m in sunucudakiler if not m["silindi"]}
        varolan = {kimlik(m) for m in metotlar}
        for m in metotlar:
            k = kimlik(m)
            es = adlar.get(_ad_anahtari(m.ad))
            if k not in sunucu and k not in self.durum["metotlar"] and es and es not in varolan and es not in self.durum["silinecek"]:
                kimlik_yaz(m, es)          # aynı metot iki bilgisayarda ayrı ayrı eklenmiş: tek metot sayılır
                varolan.add(es)
                k = es
            burada[k] = m
        for k, m in burada.items():
            s, eski = sunucu.get(k), self.durum["metotlar"].get(k)
            try:
                y = self.yerel(m)
            except Ertelendi as h:
                ertelenen.append(str(h))
                continue
            degisen = eski is None or y.ozet != eski["ozet"]
            if s is None:
                isler.append(("gonder", None, y))
            elif s["silindi"]:
                isler.append(("gonder", s, y) if degisen else ("sil_burada", s, y))      # silindikten sonra burada çalışılmışsa iş kaybolmaz
            elif y.ozet == {a: d["sha"] for a, d in s["dosyalar"].items()}:
                if y.eksik:
                    isler.append(("geri_getir", s, y))
                if eski is None or eski["rev"] != s["rev"]:
                    self._not_al(y, s["rev"])
                    degisti = True
            elif eski is not None and s["rev"] <= eski["rev"]:
                isler.append(("gonder", s, y))
            elif not degisen:
                isler.append(("al", s, y))
            else:
                isler.append(("sor", s, y))
        for k, s in sunucu.items():
            if k in burada:
                continue
            if k in self.durum["silinecek"]:
                if not s["silindi"] and s["rev"] == self.durum["silinecek"][k]:
                    isler.append(("sil_sunucuda", s, None))
                    continue
                del self.durum["silinecek"][k]             # zaten silinmiş ya da bu arada diğer bilgisayarda çalışılmış: geri gelir
                degisti = True
            if not s["silindi"]:
                isler.append(("al", s, None))
        if degisti:
            self._sakla()
        return isler, ertelenen

    # ---- sonuçları işleme ------------------------------------------------------------
    def _not_al(self, y, rev):
        self.durum["metotlar"][y.kimlik] = {"rev": rev, "ozet": dict(y.ozet), "sablonlar": dict(y.sablonlar)}

    def gonderildi(self, y, rev):
        self._not_al(y, rev)
        self._sakla()

    def sunucudan_silindi(self, k):
        self.durum["silinecek"].pop(k, None)
        self._sakla()

    @staticmethod
    def gidecek(s, y):
        """Sunucuya yazılacak dosya listesi; burada kaybolan çalışma dosyaları sunucudaki haliyle kalır"""
        return dict(y.dosyalar, **({a: s["dosyalar"][a] for a in y.eksik if a in s["dosyalar"]} if s else {}))

    def icerik(self, y):
        """{parmak izi: dosyanın içeriği}: gönderilecekler. Okurken değişmişse Ertelendi."""
        out = {}
        for a, yol in y.yerler.items():
            try:
                with open(yol, "rb") as f:
                    g = f.read()
            except OSError:
                raise Ertelendi("%s: dosyalardan biri okunamadı." % y.metot.ad)
            if hashlib.sha256(g).hexdigest() != y.dosyalar[a]["sha"]:
                raise Ertelendi("%s: dosyalar kaydediliyor." % y.metot.ad)
            out[y.dosyalar[a]["sha"]] = g
        return out

    def ayni_mi(self, y):
        """Karar verildiğinden beri bu bilgisayarda bir şey değişmedi mi"""
        try:
            return self.yerel(Metot(y.metot.kod)).ozet == y.ozet
        except (OSError, ValueError, Ertelendi):
            return False

    def gereken(self, s, y):
        """Alınacak dosyaların parmak izleri; bu bilgisayarda aynısı olanlar indirilmez"""
        var = {d["sha"] for d in y.dosyalar.values()} if y else set()
        return sorted({d["sha"] for d in s["dosyalar"].values()} - var)

    def burada_kalsin(self, y, s):
        """İki yerde de değişmiş, buradaki seçildi: sunucudaki görülmüş sayılır, sonraki turda buradaki gönderilir"""
        self.durum["metotlar"][y.kimlik] = {"rev": s["rev"], "ozet": {a: d["sha"] for a, d in s["dosyalar"].items()}, "sablonlar": {}}
        self._sakla()

    def ayri_eklenmis(self, y):
        """Hiç eşitlenmemiş: aynı ad iki bilgisayarda ayrı ayrı verilmiş, belki farklı metotlar"""
        return y.kimlik not in self.durum["metotlar"]

    @staticmethod
    def bos_ad(ad, sunucudaki_adlar):
        """'Bakır' -> 'Bakır (2)': burada da sunucuda da kullanılmayan ilk ad"""
        dolu = {_ad_anahtari(x) for x in sunucudaki_adlar} | {_ad_anahtari(m.ad) for m in metotlari_listele()}
        return next(x for x in ("%s (%d)" % (ad, i) for i in range(2, 1000)) if _ad_anahtari(x) not in dolu)

    def ikisi_kalsin(self, y, yeni_ad):
        """Buradaki yeni adıyla ayrı bir metot olur; sunucudaki kendi adıyla iner"""
        m = Metot(y.metot.kod)
        try:
            metot_adini_degistir(m, self.ayarlar, yeni_ad)
        except ValueError as h:
            raise Ertelendi("%s: %s" % (m.ad, h))
        kimlik_yaz(m, uuid.uuid4().hex)

    def yedekle(self, ad, kimin, dosyalar):
        """Seçilmeyen hali kayıt klasörüne koyar. dosyalar: {anahtar: içerik}. Döner: klasör"""
        k = os.path.join(metot_kayit_klasoru(self.ayarlar, ad), "Yedek", "%s %s" % (dt.datetime.now().strftime("%Y-%m-%d %H.%M.%S"), kimin))
        try:
            veri = json.loads(dosyalar["metot/metot.json"])
            sablon = {rol: x["dosya"] for rol, x in (veri.get("sablonlar") or {}).items()}
            os.makedirs(k, exist_ok=True)
            for rol, dosya in sablon.items():
                g = dosyalar.get("kayit/" + rol, dosyalar.get("metot/" + dosya))       # çalışma dosyası yoksa yüklenen
                if g is not None:
                    with open(os.path.join(k, _dosya_adi(dosya.split("__", 1)[-1])), "wb") as f:
                        f.write(g)
            for a, g in dosyalar.items():
                if a.startswith("kopya/"):
                    with open(os.path.join(k, _dosya_adi(a[6:])), "wb") as f:
                        f.write(g)
        except (OSError, KeyError, ValueError):
            raise Ertelendi("%s: yedek alınamadı, kayıt klasörüne yazılamıyor." % ad)
        return k

    def al(self, s, y, icerikler):
        """Sunucudaki hali bu bilgisayara yerleştirir. icerikler: {parmak izi: içerik}. Hepsi olur ya da hiçbiri olmaz.
        Döner: metodun kodu"""
        dosyalar, elde = s["dosyalar"], dict(icerikler)
        if y is not None:
            elde.update(self.icerik(y))
        veri = json.loads(elde[dosyalar["metot/metot.json"]["sha"]])
        if any(_ad_anahtari(m.ad) == _ad_anahtari(veri["ad"]) and kimlik(m) != s["kimlik"] for m in metotlari_listele()):
            raise Ertelendi("Bu bilgisayarda %s adında başka bir metot var. Birinin adını değiştirin." % veri["ad"])
        yeni, tasindi, bizim = y is None, False, {d["sha"] for d in y.dosyalar.values()} if y else set()
        if yeni:
            kod = s["kod"] if re.fullmatch(r"[a-z0-9-]{1,120}", s["kod"]) and not os.path.exists(os.path.join(metotlar_klasoru(), s["kod"])) else _kod_uret(veri["ad"])
            klasor = os.path.join(metotlar_klasoru(), kod)
        else:
            kod, klasor = y.metot.kod, y.metot.klasor
            tasindi = veri["ad"] != y.metot.ad
            if tasindi:                                  # diğer bilgisayarda adı değişmiş: kayıt klasörü de yeni adı alsın
                try:
                    kayitlari_yeni_ada_tasi(self.ayarlar, y.metot.ad, veri["ad"])
                except ValueError as h:
                    raise Ertelendi("%s: %s" % (veri["ad"], h))
        k = metot_kayit_klasoru(self.ayarlar, veri["ad"])
        hedef = {}
        for a, d in dosyalar.items():
            tur, ad = a.split("/", 1)
            if tur == "kayit":
                b = (veri.get("sablonlar") or {}).get(ad)
                if ad not in ROLLER or not b:
                    continue
                hedef[os.path.join(k, _dosya_adi(b.get("kayit_adi") or b["dosya"].split("__", 1)[-1]))] = d
            else:
                hedef[os.path.join(klasor if tur == "metot" else k, _dosya_adi(ad))] = d
        # önce kayıt klasörü (Excel'de açık olabilir), metot.json en son: yarıda kalırsa metot eski haliyle açılabilsin
        json_yolu = os.path.join(klasor, "metot.json")
        sira = sorted(hedef, key=lambda p: (p == json_yolu, p.startswith(klasor + os.sep), p))
        fazla = [] if yeni else [p for a, p in y.yerler.items() if a.startswith("metot/") and p not in hedef]
        eskimis = [] if yeni else [os.path.join(k, _dosya_adi(b.get("kayit_adi") or b["dosya"].split("__", 1)[-1]))
                                   for rol, b in (veri.get("sablonlar") or {}).items() if "kayit/" + rol not in dosyalar]
        geri, adlar = [], []                              # [(yol, eski içerik ya da None, eski tarih)], [(eski ad, yeni ad)]

        def kenara_al(yol):                               # buradaki dosya silinmez, adına tarih eklenir
            govde, uzanti = os.path.splitext(yol)
            yeni_ad = "%s (%s öncesi)%s" % (govde, dt.datetime.now().strftime("%Y-%m-%d %H.%M.%S"), uzanti)
            os.rename(yol, yeni_ad)
            adlar.append((yol, yeni_ad))
        try:
            for x in (klasor, k):
                os.makedirs(x, exist_ok=True)
            for yol in eskimis:                           # diğer bilgisayarda baştan başlanmış
                if os.path.exists(yol) and yol not in hedef:
                    kenara_al(yol)
            for yol in sira:
                d = hedef[yol]
                eski = (None, None)
                if os.path.exists(yol):
                    with open(yol, "rb") as f:
                        eski = f.read(), os.stat(yol).st_mtime_ns
                    izi = hashlib.sha256(eski[0]).hexdigest()
                    if izi != d["sha"] and izi not in bizim and not yol.startswith(klasor + os.sep):
                        kenara_al(yol)                    # programın bilmediği eski bir kayıt
                        eski = (None, None)
                if eski[0] is None or hashlib.sha256(eski[0]).hexdigest() != d["sha"]:
                    _yaz(yol, elde[d["sha"]])
                    geri.append((yol,) + eski)
                os.utime(yol, ns=(d["mt"], d["mt"]))      # rapor "Excel sonradan değişti" sanmasın
        except OSError:
            for yol, g, t in reversed(geri):
                try:
                    if g is None:
                        os.remove(yol)
                    else:
                        _yaz(yol, g)
                        os.utime(yol, ns=(t, t))
                except OSError:
                    pass
            for eski_ad, yeni_ad in reversed(adlar):
                try:
                    os.rename(yeni_ad, eski_ad)
                except OSError:
                    pass
            if tasindi:
                try:
                    kayitlari_yeni_ada_tasi(self.ayarlar, veri["ad"], y.metot.ad)
                except ValueError:
                    pass
            if yeni:
                shutil.rmtree(klasor, ignore_errors=True)
            raise Ertelendi("%s güncellenemedi: dosyalarından biri Excel'de ya da Word'de açık. Kapatınca kendiliğinden güncellenir." % veri["ad"])
        for yol in fazla:
            try:
                os.remove(yol)
            except OSError:
                pass
        m = Metot(kod)
        kimlik_yaz(m, s["kimlik"])
        self.durum["metotlar"].pop(s["kimlik"], None)
        self.durum["silinecek"].pop(s["kimlik"], None)
        z = self.yerel(m)
        z.ozet = {a: d["sha"] for a, d in dosyalar.items()}
        self._not_al(z, s["rev"])
        self._sakla()
        return kod

    def geri_getir(self, s, y, icerikler):
        """Bu bilgisayarda kaybolan çalışma dosyalarını yerine koyar"""
        k = metot_kayit_klasoru(self.ayarlar, y.metot.ad)
        try:
            os.makedirs(k, exist_ok=True)
            for a in y.eksik:
                yol, d = os.path.join(k, y.metot.kayit_adi(a[6:])), s["dosyalar"][a]
                if not os.path.exists(yol):
                    _yaz(yol, icerikler[d["sha"]])
                    os.utime(yol, ns=(d["mt"], d["mt"]))
        except OSError:
            raise Ertelendi("%s: kayıt klasörüne yazılamıyor." % y.metot.ad)

    def burada_sil(self, y):
        """Diğer bilgisayarda silinmiş. Kayıt klasöründeki dosyalar durur."""
        metot_sil(y.metot)
        self.durum["metotlar"].pop(y.kimlik, None)
        self._sakla()


def _dosya_adi(ad):
    """Sunucudan gelen ad sadece dosya adı olabilir, klasör gösteremez"""
    if not ad or ad in (".", "..") or re.search(r'[/\\:\x00-\x1f]', ad):
        raise ValueError("Geçersiz dosya adı")
    return ad


def _yaz(yol, icerik):
    gecici = yol + ".tmp"
    try:
        with open(gecici, "wb") as f:
            f.write(icerik)
            f.flush()
            os.fsync(f.fileno())
        os.replace(gecici, yol)
    except OSError:
        if os.path.exists(gecici):
            os.remove(gecici)
        raise


# ---------------------------------------------------------------------------
def personel_birlestir(burada, sunucuda, onceki):
    """Personel listesi iki bilgisayarda da değişebilir. Listeler: [{'ad','kisa'}]. onceki: son eşitlenen liste.
    Döner: (yeni liste, sunucuya yazılacaklar, sunucudan silinecek kısaltmalar)"""
    b, s, o = ({p["kisa"]: p["ad"] for p in x} for x in (burada, sunucuda, onceki))
    yeni = {}
    for k in list(b) + [k for k in s if k not in b]:
        if k in b and k in s:
            yeni[k] = s[k] if b[k] == o.get(k) else b[k]           # adı burada değişmediyse sunucudaki geçerli
        elif k in b and (k not in o or o[k] != b[k]):              # burada eklenmiş
            yeni[k] = b[k]
        elif k in s and k not in o:                                # diğer bilgisayarda eklenmiş
            yeni[k] = s[k]
    return ([{"ad": a, "kisa": k} for k, a in yeni.items()], [{"ad": a, "kisa": k} for k, a in yeni.items() if s.get(k) != a],
            sorted(k for k in s if k not in yeni))
