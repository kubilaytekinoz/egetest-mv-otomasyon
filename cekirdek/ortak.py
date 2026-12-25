# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# ORTAK KLASÖR  (OneDrive gibi, herkesin bilgisayarına eşitlenen bir klasör)
#
# Admin görev açar, analist ölçümünü gönderir, admin alır ya da geri gönderir. Bilgisayarlar birbirini görmez;
# her şey seçilen klasörün içindeki tek bir "EgetestMV" klasöründen geçer:
#
#   EgetestMV\
#       kisiler.json                       kişiler, kullanıcı adları, admin mi      (admin yazar)
#       gorevler\<görev no>\
#           gorev.json                     metot, adım, kişi, son tarih, not        (admin, bir kez)
#           gonderim-<zaman>.json          ölçümler ve not                          (analist, bir kez)
#           cihaz\<zaman>\...csv           cihazın verdiği asıl dosyalar            (analist, bir kez)
#           karar-<zaman>.json             o gönderim alındı / geri gönderildi      (admin, bir kez)
#           iptal.json                     görevden vazgeçildi                      (admin, bir kez)
#
# Kurallar: "EgetestMV" dışındaki hiçbir dosyaya bakılmaz ve yazılmaz. Yazılan dosya sonradan değiştirilmez, silinmez;
# iki kişi aynı dosyaya yazmadığı için eşitleme çakışması olmaz. Yarım inmiş dosya o tur atlanır, sonraki turda okunur.
# ---------------------------------------------------------------------------
import datetime as dt
import hashlib
import hmac
import json
import os
import re
import shutil
import uuid

from .ayarlar import json_yaz
from .personel import tr_sira

AD = "EgetestMV"
ADIMLAR = {"loq": "LOQ"}                   # görev verilebilen adımlar; ekran id'si -> görünen ad
BEKLIYOR, GELDI, GERI, TAMAM, IPTAL = "bekliyor", "geldi", "geri", "tamam", "iptal"


def _oku(yol):
    """JSON içeriği; dosya yoksa ya da eşitleme bitmediği için yarımsa None"""
    try:
        with open(yol, encoding="utf-8") as f:
            v = json.load(f)
        return v if isinstance(v, dict) else None
    except (OSError, ValueError):
        return None


def _damga():
    return dt.datetime.now().strftime("%Y%m%d-%H%M%S-%f")[:-3]


def zaman_yazisi(z):
    try:
        return dt.datetime.fromisoformat(z).strftime("%d.%m.%Y %H:%M")
    except (TypeError, ValueError):
        return ""


def tarih(z):
    try:
        return dt.date.fromisoformat(z)
    except (TypeError, ValueError):
        return None


def yeri(secilen):
    """Seçilen klasördeki EgetestMV klasörünün yolu (klasörün kendisi seçildiyse o)"""
    secilen = os.path.normpath(secilen)
    return secilen if os.path.basename(secilen) == AD else os.path.join(secilen, AD)


def kurulu(yol):
    return os.path.isfile(os.path.join(yol, "kisiler.json"))


# ---------------------------------------------------------------------------
# Giriş. Şifrenin kendisi saklanmaz, özeti saklanır. Bu sade bir giriştir: kimin ne gönderdiği belli olsun diye. Klasörü açabilen
# biri dosyaları yine görebilir; asıl koruma OneDrive'daki paylaşım iznidir.
# ---------------------------------------------------------------------------
def sade_ad(ad):
    """'Çağrı ' ile 'cagri' aynı kullanıcı adı sayılır"""
    return ad.strip().replace("İ", "i").replace("I", "ı").lower().translate(str.maketrans("çğıöşü", "cgiosu")).replace(" ", "")


def sifre_ozeti(sifre, tuz=None):
    tuz = tuz or os.urandom(12).hex()
    return "%s$%s" % (tuz, hashlib.pbkdf2_hmac("sha256", sifre.encode("utf-8"), bytes.fromhex(tuz), 200000).hex())


def sifre_dogru(sifre, ozet):
    return bool(ozet) and hmac.compare_digest(sifre_ozeti(sifre, ozet.split("$")[0]), ozet)


class Ortak:
    def __init__(self, yol):
        self.yol = yol                                  # ...\EgetestMV
        self.gorev_kok = os.path.join(yol, "gorevler")

    # ---- kişiler ---------------------------------------------------------
    def kisiler(self):
        """[{'ad','kisa','admin'}] ada göre; okunamıyorsa None"""
        v = _oku(os.path.join(self.yol, "kisiler.json"))
        return None if v is None else sorted(v.get("kisiler", []), key=lambda k: tr_sira(k["ad"]))

    def kisi(self, kisa):
        return next((k for k in self.kisiler() or [] if k["kisa"] == kisa), None)

    def kisileri_yaz(self, kisiler):
        os.makedirs(self.gorev_kok, exist_ok=True)
        json_yaz(os.path.join(self.yol, "kisiler.json"), {"surum": 1, "kisiler": kisiler})

    def giris(self, kullanici, sifre):
        """Doğruysa kişi, değilse None. Klasör okunamıyorsa OSError."""
        kisiler = self.kisiler()
        if kisiler is None:
            raise OSError("Ortak klasöre ulaşılamıyor")
        k = next((k for k in kisiler if k.get("kullanici") and k["kullanici"] == sade_ad(kullanici)), None)
        return k if k and sifre_dogru(sifre, k.get("sifre")) else None

    def giris_ver(self, kisa, kullanici, sifre, admin):
        """Kişinin kullanıcı adı, şifresi (boşsa eskisi kalır) ve adminliği. Olmazsa ValueError."""
        kisiler, ad = self.kisiler(), sade_ad(kullanici)
        k = next((k for k in kisiler or [] if k["kisa"] == kisa), None)
        if k is None:
            raise ValueError("Kişi ortak listede bulunamadı. OneDrive'ın açık olduğuna bakıp yeniden deneyin.")
        if not ad:
            raise ValueError("Kullanıcı adını yazın.")
        if any(x.get("kullanici") == ad and x is not k for x in kisiler):
            raise ValueError("%s kullanıcı adı başka birinde var." % ad)
        if len(sifre) < 4 and (sifre or not k.get("sifre")):
            raise ValueError("Şifre en az 4 karakter olmalı.")
        if not admin and not any(x.get("admin") and x.get("sifre") for x in kisiler if x is not k):
            raise ValueError("En az bir admin kalmalı.")
        k.update(kullanici=ad, admin=bool(admin))
        if sifre:
            k["sifre"] = sifre_ozeti(sifre)
        self.kisileri_yaz(kisiler)
        return k

    def personeli_aktar(self, personel, silinen=()):
        """Adminin Personel listesindeki değişiklik herkese gitsin. Kimse kendiliğinden silinmez; admin işareti korunur."""
        eski = self.kisiler()
        if eski is None:
            return                                      # klasöre şu an ulaşılamıyor; üstüne boş liste yazılmasın
        yeni = {k["kisa"]: dict(k) for k in eski if k["kisa"] not in silinen or k.get("admin")}
        for p in personel:
            yeni[p["kisa"]] = {"admin": False, **yeni.get(p["kisa"], {}), "ad": p["ad"], "kisa": p["kisa"]}      # giriş bilgisi korunur
        yeni = sorted(yeni.values(), key=lambda k: tr_sira(k["ad"]))
        if yeni != eski:
            self.kisileri_yaz(yeni)

    # ---- görevler --------------------------------------------------------
    def gorev_ac(self, metot, kod, adim, kisa, son_tarih, not_, acan):
        no = "%s-%s" % (_damga(), uuid.uuid4().hex[:4])
        k = os.path.join(self.gorev_kok, no)
        os.makedirs(k)
        json_yaz(os.path.join(k, "gorev.json"), {
            "metot": metot, "metot_kod": kod, "adim": adim, "kisa": kisa, "son_tarih": son_tarih.isoformat() if son_tarih else None,
            "not": not_, "acan": acan, "zaman": dt.datetime.now().isoformat(timespec="seconds")})
        return no

    def gorevler(self):
        """Bütün görevler, yeniden eskiye. Klasöre ulaşılamıyorsa OSError."""
        out = []
        for no in sorted(os.listdir(self.gorev_kok), reverse=True):
            k = os.path.join(self.gorev_kok, no)
            g = _oku(os.path.join(k, "gorev.json"))
            if g is None:
                continue
            gonderim, karar, iptal = {}, {}, False
            for ad in os.listdir(k):
                m = re.match(r"(gonderim|karar)-(\d{8}-\d{6}-\d{3})\.json$", ad)
                if m:
                    v = _oku(os.path.join(k, ad))
                    if v is not None:
                        (gonderim if m.group(1) == "gonderim" else karar)[m.group(2)] = v
                iptal = iptal or ad == "iptal.json"
            son = max(gonderim, default=None)
            s = karar.get(son)
            g.update(no=no, klasor=k, son_no=son, gonderim=gonderim.get(son), karar=s, durum=(
                IPTAL if iptal else BEKLIYOR if son is None else GELDI if s is None else TAMAM if s["alindi"] else GERI))
            out.append(g)
        return out

    def gonder(self, gorev, satirlar, dosyalar, not_):
        """satirlar: [{'ad','x','tarih','dosya' (elle girildiyse None)}]
        dosyalar: [{'ad','kaynak' (bilgisayardaki yol) ya da 'yer' (önceki gönderimdeki kopya),'sayi'}]"""
        damga, kayit = _damga(), []
        for d in dosyalar:
            if d.get("yer"):
                kayit.append({a: d[a] for a in ("ad", "yer", "sayi", "sha")})
                continue
            hedef = os.path.join(gorev["klasor"], "cihaz", damga)
            os.makedirs(hedef, exist_ok=True)
            shutil.copyfile(d["kaynak"], os.path.join(hedef, d["ad"]))
            with open(d["kaynak"], "rb") as f:
                sha = hashlib.sha256(f.read()).hexdigest()
            kayit.append({"ad": d["ad"], "yer": "cihaz/%s/%s" % (damga, d["ad"]), "sayi": d["sayi"], "sha": sha})
        # ölçümler en son yazılır: karşı tarafta görev "geldi" görünüyorsa gönderim tamamdır
        json_yaz(os.path.join(gorev["klasor"], "gonderim-%s.json" % damga), {
            "satirlar": [dict(s, tarih=s["tarih"].isoformat()) for s in satirlar], "dosyalar": kayit, "not": not_,
            "zaman": dt.datetime.now().isoformat(timespec="seconds")})

    def karar_ver(self, gorev, alindi, not_, kim):
        """gorev: ekranda incelenen hali; karar o gönderim için yazılır, bu arada gelen yeni gönderim etkilenmez"""
        json_yaz(os.path.join(gorev["klasor"], "karar-%s.json" % gorev["son_no"]), {
            "alindi": bool(alindi), "not": not_, "kim": kim, "zaman": dt.datetime.now().isoformat(timespec="seconds")})

    def iptal_et(self, gorev, kim):
        json_yaz(os.path.join(gorev["klasor"], "iptal.json"), {"kim": kim, "zaman": dt.datetime.now().isoformat(timespec="seconds")})


# ---------------------------------------------------------------------------
def is_adi(g):
    return "%s, %s" % (g["metot"], ADIMLAR.get(g["adim"], g["adim"]))


def cihaz_dosyalari(gonderim):
    """Gönderimdeki satırlar -> cihaz penceresinin beklediği dosya biçimi (cihaz.oku ile aynı); her tarih bir dosya gibi"""
    out = {}
    for s in gonderim["satirlar"]:
        t = tarih(s["tarih"])
        d = out.setdefault(t, {"dosya": "", "tarih": t, "tur": "loq", "gun": None, "okumalar": [], "atlanan": []})
        d["dosya"] = d["dosya"] or s.get("dosya") or "Elle girilen"
        d["okumalar"].append({"ad": s["ad"], "derisim": None, "no": None, "sonuc": s["x"]})
    return [out[t] for t in sorted(out)]


def olaylar(gorevler, kisa, admin, ad):
    """Bu kişiyi ilgilendiren gelişmeler: [(anahtar, bildirim yazısı)]. ad: kısaltma -> ad soyad"""
    out = []
    for g in reversed(gorevler):
        if admin and g["durum"] == GELDI:
            out.append(("geldi:%s:%s" % (g["no"], g["son_no"]), "%s gönderdi: %s" % (ad(g["kisa"]), is_adi(g))))
        if g["kisa"] == kisa:
            if g["durum"] == BEKLIYOR:
                out.append(("gorev:%s" % g["no"], "Yeni görev: %s" % is_adi(g)))
            elif g["durum"] == GERI:
                out.append(("geri:%s:%s" % (g["no"], g["son_no"]), "Geri gönderildi: %s" % is_adi(g)))
            elif g["durum"] == TAMAM and not admin:
                out.append(("alindi:%s" % g["no"], "Ölçümünüz alındı: %s" % is_adi(g)))
    return out
