# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# SUNUCUYA BAĞLANTI  (karşı taraf: sunucu/egetest_sunucu.py)
#
# Bağlantı kodu ("EGT1-..."), sunucunun adresini, portunu, sertifikasının parmak izini ve giriş anahtarını taşır. Program sunucuyu
# parmak izinden tanır: araya giren başka bir bilgisayara hiçbir şey gönderilmez. Kod depoya yazılmaz, her bilgisayara bir kez girilir.
# ---------------------------------------------------------------------------
import base64
import binascii
import datetime as dt
import hashlib
import http.client
import json
import ssl

ADIMLAR = {"loq": "LOQ"}                   # görev verilebilen adımlar; ekran id'si -> görünen ad
BEKLIYOR, GELDI, GERI, TAMAM, IPTAL = "bekliyor", "geldi", "geri", "tamam", "iptal"


class SunucuHatasi(Exception):
    """Sunucunun kullanıcıya söylediği (yanlış kod, iş zaten gönderilmiş ...)"""

    def __init__(self, yazi, kod=400):
        super().__init__(yazi)
        self.kod = kod


class BaglantiYok(SunucuHatasi):
    def __init__(self, yazi="Sunucuya bağlanılamadı. İnternet bağlantınıza bakın; düzelmezse sunucu kapalı olabilir."):
        super().__init__(yazi, 0)


def kodu_coz(kod):
    """'EGT1-...' -> {'a': adres, 'p': port, 's': parmak izi, 'k': anahtar}; bozuksa ValueError"""
    kod = "".join(str(kod).split())
    try:
        if not kod.startswith("EGT1-"):
            raise ValueError
        g = kod[5:]
        v = json.loads(base64.urlsafe_b64decode(g + "=" * (-len(g) % 4)))
        v["p"] = int(v["p"])
        if not (v["a"] and v["k"] and len(v["s"]) == 64):
            raise ValueError
        return v
    except (ValueError, KeyError, TypeError, binascii.Error):
        raise ValueError("Bağlantı kodu eksik ya da yanlış. Kodun tamamını kopyalayıp yapıştırın.")


class Sunucu:
    def __init__(self, kod):
        self.ayar, self._baglanti, self._kesildi = kodu_coz(kod), None, False

    def iste(self, istek, jeton=None, sure=12, **veri):
        """Sunucudan bir şey ister, cevabı döner. Olmazsa SunucuHatasi / BaglantiYok."""
        g = json.dumps({"is": istek, "veri": veri}, ensure_ascii=False).encode("utf-8")
        return self._cevap(*self._gonder("/", g, {"Content-Type": "application/json"}, jeton, sure))

    def dosya_gonder(self, jeton, sha, icerik):
        self._cevap(*self._gonder("/yukle", icerik, {"X-Sha": sha}, jeton, 60))

    def dosya_al(self, jeton, sha):
        durum, g = self._gonder("/indir", b"", {"X-Sha": sha}, jeton, 60)
        if durum != 200:
            self._cevap(durum, g)
        if hashlib.sha256(g).hexdigest() != sha:
            raise BaglantiYok("Dosya sunucudan eksik geldi.")
        return g

    @staticmethod
    def _cevap(durum, g):
        try:
            v = json.loads(g)
        except ValueError:
            raise BaglantiYok()
        if durum != 200:
            if v.get("hata") == "Yok":
                raise BaglantiYok("Sunucu bu bağlantı kodunu tanımadı. Kodu yeniden alın.")
            raise SunucuHatasi(v.get("hata") or "Sunucuda bir sorun oldu.", durum)
        return v

    def _gonder(self, yol, govde, basliklar, jeton, sure):
        """(durum kodu, cevabın içeriği)"""
        b = ssl.create_default_context()
        b.check_hostname, b.verify_mode = False, ssl.CERT_NONE           # tanıma parmak iziyle, aşağıda
        c = self._baglanti = http.client.HTTPSConnection(self.ayar["a"], self.ayar["p"], timeout=sure, context=b)
        try:
            if self._kesildi:
                raise BaglantiYok()
            c.connect()
            if hashlib.sha256(c.sock.getpeercert(binary_form=True)).hexdigest() != self.ayar["s"]:
                raise BaglantiYok("Bu adresteki sunucu bizim sunucumuz değil. Bağlantı kodunu yeniden alın.")
            basliklar = dict(basliklar, **{"X-Anahtar": self.ayar["k"]})
            if jeton:
                basliklar["X-Oturum"] = jeton
            c.request("POST", yol, govde, basliklar)
            y = c.getresponse()
            return y.status, y.read()
        except (OSError, http.client.HTTPException, ValueError, AttributeError):
            raise BaglantiYok()
        finally:
            c.close()

    def kes(self):
        """Bekleyen isteği hemen bitirir (program kapanırken)"""
        self._kesildi = True
        try:
            self._baglanti.sock.shutdown(2)
        except (OSError, AttributeError):
            pass


# ---------------------------------------------------------------------------
def parmak_izi(kod):
    """Bağlantı kodundaki sunucunun parmak izi: hangi sunucuyla eşitlendiğini bilmek için"""
    return kodu_coz(kod)["s"]


def zaman_yazisi(z):
    """Sunucu saati (UTC) -> bu bilgisayarın saatiyle '25.12.2026 17:31'"""
    try:
        return dt.datetime.fromisoformat(z).astimezone().strftime("%d.%m.%Y %H:%M")
    except (TypeError, ValueError):
        return ""


def tarih(z):
    try:
        return dt.date.fromisoformat(z)
    except (TypeError, ValueError):
        return None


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


def olaylar(gorevler, admin, ad):
    """Bildirilecek gelişmeler: [(anahtar, yazı)]. ad: kısaltma -> ad soyad"""
    out = []
    for g in reversed(gorevler):
        if admin and g["durum"] == GELDI:
            out.append(("geldi:%s:%s" % (g["id"], g["son_no"]), "%s gönderdi: %s" % (ad(g["kisa"]), is_adi(g))))
        elif not admin and g["durum"] == BEKLIYOR:
            out.append(("gorev:%s" % g["id"], "Yeni iş, %s: %s" % (ad(g["kisa"]), is_adi(g))))
        elif not admin and g["durum"] == GERI:
            out.append(("geri:%s:%s" % (g["id"], g["son_no"]), "Geri gönderildi, %s: %s" % (ad(g["kisa"]), is_adi(g))))
    return out
