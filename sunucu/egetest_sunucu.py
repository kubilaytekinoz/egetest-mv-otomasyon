# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# EGETEST MV SUNUCUSU  (görevler, gelen ölçümler, metotların eşitlenmesi)
#
# Programlar buraya bağlanır. Tek dosyadır, Python'un kendisinden başka hiçbir şey istemez (Ubuntu'da hazır gelir).
# Bilgiler tek bir veritabanı dosyasındadır (sqlite): kişiler, görevler, gönderilen değerler. Cihaz dosyası gelmez, sadece
# adı ve parmak izi (sha256) saklanır.
#
# Metotlar (Excel, kart, rapor) adminin bilgisayarları arasında eşitlenir; laboratuvar hesabı bunlara erişemez. Dosyalar parmak izi
# adıyla dosyalar/ içinde durur, aynı dosya bir kez saklanır. Her metodun son halleri tutulur, eskiler kendiliğinden silinir.
#
#   python3 egetest_sunucu.py <veri klasörü>        çalıştırır (kurulum: kur.sh)
#   python3 egetest_sunucu.py <veri klasörü> kod    programlara yapıştırılacak bağlantı kodunu yazar
#
# Veri klasöründe: ayar.json (adres, port, anahtar), sertifika.pem, ozel.pem, veri.db, yedek/, dosyalar/
#
# Güvenlik: bağlantı şifrelidir; program sunucuyu sertifikasının parmak izinden tanır. Her istekte bağlantı kodundaki anahtar
# aranır: kodu olmayan, kullanıcı adı ve şifreyi bilse bile hiçbir şey soramaz.
# ---------------------------------------------------------------------------
import base64
import datetime as dt
import hashlib
import hmac
import json
import os
import re
import secrets
import shutil
import socket
import sqlite3
import ssl
import sys
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

SURUM = 2                               # 2: metot eşitleme
# İlk kurulumda açılan hesaplar; şifreler programdan (Ayarlar > Sunucu) değiştirilebilir
HAZIR_HESAPLAR = [("tugce", "1234", "admin", "Tuğçe"), ("lab", "1234", "lab", "Laboratuvar")]
EN_BUYUK = 300 * 1024                   # bir isteğin en büyük boyu
BEKLEME = 25                            # "bir şey değişince söyle" isteği en çok bu kadar bekler (saniye)
OTURUM_GUN = 90
EN_BUYUK_DOSYA = 50 * 1024 * 1024       # bir Excel / Word dosyası
DOSYA_TOPLAM = 5 * 1024 ** 3            # bütün dosyaların en çok kaplayacağı yer
BOS_KALSIN = 1024 ** 3                  # diskte en az bu kadar boş yer kalsın: diğer uygulamalar etkilenmesin
SON_HAL, GUNLUK = 10, 14                # her metodun saklanan son halleri; ayrıca son 14 günün her birinden bir hal
SILINEN_GUN, ARTIK_GUN = 90, 15         # silinen metodun dosyaları; hiçbir hale ait olmayan dosyalar kaç gün durur
DENEME, KILIT = 6, 300                  # üst üste yanlış sayısı, kilit süresi (saniye)
BEKLIYOR, GELDI, GERI, TAMAM, IPTAL = "bekliyor", "geldi", "geri", "tamam", "iptal"


class Hata(Exception):
    """Kullanıcıya gösterilecek hata. kod: 401 = yeniden giriş gerekir"""

    def __init__(self, yazi, kod=400):
        super().__init__(yazi)
        self.kod = kod


def simdi():
    return dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds")


def sade_ad(ad):
    return str(ad).strip().replace("İ", "i").replace("I", "ı").lower().translate(str.maketrans("çğıöşü", "cgiosu")).replace(" ", "")


def ozet(sifre, tuz=None):
    tuz = tuz or secrets.token_hex(12)
    return "%s$%s" % (tuz, hashlib.pbkdf2_hmac("sha256", str(sifre).encode("utf-8"), bytes.fromhex(tuz), 120000).hex())


def dogru(sifre, ozeti):
    return bool(ozeti) and hmac.compare_digest(ozet(sifre, ozeti.split("$")[0]), ozeti)


def metot_adi(ad):
    """Aynı ad sayılanlar: Windows klasör adı ve Türkçe büyük harfle aynı olanlar (programdaki ad_kullaniliyor ile aynı)"""
    return re.sub(r'[<>:"/\\|?*]+', " ", str(ad)).strip().rstrip(". ").replace("i", "İ").replace("ı", "I").upper()


def sha_mi(x):
    return isinstance(x, str) and re.fullmatch(r"[0-9a-f]{64}", x) is not None


def yazi(v, ad, en_cok, bos=False):
    if not isinstance(v, str) or len(v) > en_cok or not (bos or v.strip()):
        raise Hata("%s eksik ya da çok uzun." % ad)
    return v.strip()


class Servis:
    """Bütün iş burada; ağ kısmı sadece isteği buraya getirir. Her metot adı bir istektir."""
    ACIK = {"giris"}                                                     # oturum istemeyen
    ADMIN = {"kisiler_yaz", "kod_ver", "gorev_ac", "gonderim", "al", "geri", "iptal", "sifre_degistir",
             "metotlar", "metot_koy", "metot_sil"}
    ORTAK = {"liste", "bekle", "cikis", "gonder", "onceki"}

    def __init__(self, klasor):
        self.klasor, self.kilit, self.degisti = klasor, threading.RLock(), threading.Condition()
        self.dosyalar = os.path.join(klasor, "dosyalar")
        os.makedirs(self.dosyalar, exist_ok=True)
        self.db = sqlite3.connect(os.path.join(klasor, "veri.db"), check_same_thread=False, isolation_level=None)
        self.db.row_factory = sqlite3.Row
        self.db.executescript("""
            PRAGMA journal_mode=WAL;
            PRAGMA foreign_keys=ON;
            CREATE TABLE IF NOT EXISTS hesap(kullanici TEXT PRIMARY KEY, sifre TEXT NOT NULL, rol TEXT NOT NULL, ad TEXT NOT NULL);
            CREATE TABLE IF NOT EXISTS oturum(ozet TEXT PRIMARY KEY, kullanici TEXT NOT NULL, bitis REAL NOT NULL);
            CREATE TABLE IF NOT EXISTS kisi(kisa TEXT PRIMARY KEY, ad TEXT NOT NULL, kod TEXT, aktif INTEGER NOT NULL DEFAULT 1);
            CREATE TABLE IF NOT EXISTS gorev(id INTEGER PRIMARY KEY AUTOINCREMENT, metot TEXT NOT NULL, metot_kod TEXT NOT NULL, adim TEXT NOT NULL,
                kisa TEXT NOT NULL, son_tarih TEXT, yazi TEXT NOT NULL, durum TEXT NOT NULL, zaman TEXT NOT NULL, bitti TEXT);
            CREATE TABLE IF NOT EXISTS gonderim(id INTEGER PRIMARY KEY AUTOINCREMENT, gorev INTEGER NOT NULL REFERENCES gorev(id), satirlar TEXT NOT NULL,
                dosyalar TEXT NOT NULL, yazi TEXT NOT NULL, zaman TEXT NOT NULL, alindi INTEGER, neden TEXT, karar_zamani TEXT);
            CREATE TABLE IF NOT EXISTS metot(kimlik TEXT PRIMARY KEY, ad TEXT NOT NULL, kod TEXT NOT NULL, rev INTEGER NOT NULL,
                silindi INTEGER NOT NULL DEFAULT 0, zaman TEXT NOT NULL);
            CREATE TABLE IF NOT EXISTS hal(kimlik TEXT NOT NULL REFERENCES metot(kimlik), rev INTEGER NOT NULL, dosyalar TEXT NOT NULL,
                bilgisayar TEXT NOT NULL, zaman TEXT NOT NULL, PRIMARY KEY(kimlik, rev));
        """)
        for k, s, rol, ad in HAZIR_HESAPLAR:
            if not self.db.execute("SELECT 1 FROM hesap WHERE kullanici=?", (k,)).fetchone():
                self.db.execute("INSERT INTO hesap VALUES(?,?,?,?)", (k, ozet(s), rol, ad))
        self.surum = secrets.randbelow(10 ** 9) * 1000        # her açılışta farklı: programlar listeyi yeniden okusun
        self.yanlislar = {}                                   # "hesap:lab" / "kod:YB" -> (yanlış sayısı, kilidin biteceği an)

    # ---- istek kapısı ------------------------------------------------------
    def yap(self, istek, veri, jeton):
        if istek in self.ACIK:
            return getattr(self, istek)(**veri)
        if istek not in self.ADMIN | self.ORTAK:
            raise Hata("Bilinmeyen istek. Program ve sunucu sürümleri uymuyor olabilir.", 404)
        self.yetki(jeton, istek in self.ADMIN)
        if istek == "bekle":
            return self.bekle(**veri)
        if istek in ("cikis", "sifre_degistir"):
            veri = dict(veri, jeton=jeton)
        with self.kilit:                                      # istekler sırayla; yarıda kalan geri alınır
            self.db.execute("BEGIN IMMEDIATE")
            try:
                sonuc = getattr(self, istek)(**veri)
                self.db.execute("COMMIT")
            except BaseException:
                self.db.execute("ROLLBACK")
                raise
        if istek not in ("liste", "gonderim", "onceki", "cikis", "metotlar") and not sonuc.get("eksik"):
            with self.degisti:
                self.surum += 1
                self.degisti.notify_all()
        return sonuc

    def yetki(self, jeton, admin):
        with self.kilit:
            o = self.db.execute("SELECT h.* FROM oturum o JOIN hesap h USING(kullanici) WHERE o.ozet=? AND o.bitis>?",
                                (self._jeton(jeton or ""), time.time())).fetchone()
        if o is None:
            raise Hata("Oturum kapanmış, yeniden giriş yapın.", 401)
        if admin and o["rol"] != "admin":
            raise Hata("Bu işlem için yetkiniz yok.", 403)

    @staticmethod
    def _jeton(j):
        return hashlib.sha256(j.encode("utf-8")).hexdigest()

    def _dene(self, kim, sifre, ozeti, mesaj):
        """Şifre / kod doğru mu; üst üste yanlışta bir süre kilitler"""
        n, bitis = self.yanlislar.get(kim, (0, 0))
        if bitis > time.time():
            raise Hata("Çok fazla yanlış deneme. %d dakika sonra yeniden deneyin." % max(1, round((bitis - time.time()) / 60)), 429)
        if dogru(sifre, ozeti):
            self.yanlislar.pop(kim, None)
            return
        n += 1
        self.yanlislar[kim] = (0, time.time() + KILIT) if n >= DENEME else (n, 0)
        raise Hata(mesaj, 403)

    # ---- giriş ---------------------------------------------------------------
    def giris(self, kullanici, sifre):
        k = sade_ad(kullanici)
        with self.kilit:
            h = self.db.execute("SELECT * FROM hesap WHERE kullanici=?", (k,)).fetchone()
            if h is None:
                raise Hata("Kullanıcı adı ya da şifre yanlış.", 403)
            self._dene("hesap:" + k, sifre, h["sifre"], "Kullanıcı adı ya da şifre yanlış.")
            j = secrets.token_urlsafe(32)
            self.db.execute("DELETE FROM oturum WHERE bitis<?", (time.time(),))
            self.db.execute("INSERT INTO oturum VALUES(?,?,?)", (self._jeton(j), k, time.time() + OTURUM_GUN * 86400))
        return {"jeton": j, "kullanici": k, "rol": h["rol"], "ad": h["ad"], "surum": SURUM}

    def cikis(self, jeton):
        self.db.execute("DELETE FROM oturum WHERE ozet=?", (self._jeton(jeton),))
        return {}

    def sifre_degistir(self, kullanici, sifre, jeton):
        if len(yazi(sifre, "Şifre", 100)) < 4:
            raise Hata("Şifre en az 4 karakter olmalı.")
        if not self.db.execute("UPDATE hesap SET sifre=? WHERE kullanici=?", (ozet(sifre.strip()), kullanici)).rowcount:
            raise Hata("Böyle bir hesap yok.")
        # o hesapla açık olan diğer bilgisayarlar yeniden giriş yapsın; şifreyi değiştiren kalsın
        self.db.execute("DELETE FROM oturum WHERE kullanici=? AND ozet<>?", (kullanici, self._jeton(jeton)))
        return {}

    # ---- kişiler ----------------------------------------------------------------
    def kisiler_yaz(self, kisiler, silinen=()):
        """Adminin Personel listesi. Silinen kişinin eski işleri durur, yeni görev verilemez."""
        for p in kisiler[:500]:
            self.db.execute("INSERT INTO kisi(kisa,ad) VALUES(?,?) ON CONFLICT(kisa) DO UPDATE SET ad=excluded.ad, aktif=1",
                            (yazi(p["kisa"], "Kısaltma", 20), yazi(p["ad"], "Ad", 100)))
        for k in silinen[:500]:
            self.db.execute("UPDATE kisi SET aktif=0, kod=NULL WHERE kisa=?", (str(k),))
        return {}

    def kod_ver(self, kisa, kod):
        if not (isinstance(kod, str) and kod.isdigit() and 4 <= len(kod) <= 8):
            raise Hata("Kod 4 ile 8 rakam arası olmalı.")
        if not self.db.execute("UPDATE kisi SET kod=? WHERE kisa=? AND aktif=1", (ozet(kod), kisa)).rowcount:
            raise Hata("Kişi sunucuda bulunamadı.")
        self.yanlislar.pop("kod:" + kisa, None)
        return {}

    # ---- görevler ------------------------------------------------------------------
    def liste(self):
        surum = self.surum                                     # okurken değişirse bir daha okunsun diye önce alınır
        kisiler = [{"kisa": k["kisa"], "ad": k["ad"], "kod_var": bool(k["kod"]), "aktif": bool(k["aktif"])} for k in self.db.execute("SELECT * FROM kisi")]
        out = []
        for g in self.db.execute("SELECT * FROM gorev WHERE durum NOT IN ('tamam','iptal') UNION ALL "
                                 "SELECT * FROM (SELECT * FROM gorev WHERE durum='tamam' ORDER BY bitti DESC LIMIT 50) ORDER BY id DESC"):
            s = self.db.execute("SELECT id, zaman, neden, json_array_length(satirlar) n FROM gonderim WHERE gorev=? ORDER BY id DESC LIMIT 1", (g["id"],)).fetchone()
            out.append(dict(g, son_no=s["id"] if s else None, gonderim_zamani=s["zaman"] if s else None, sayi=s["n"] if s else 0,
                            neden=(s["neden"] or "") if s else ""))
        m = self.db.execute("SELECT COALESCE(SUM(rev),0) FROM metot").fetchone()[0]      # değiştiyse program metotlara da bakar
        return {"surum": surum, "gorevler": out, "kisiler": kisiler, "metot_surum": m}

    def bekle(self, surum):
        """Sunucuda bir şey değişene kadar bekler: yeni iş karşı tarafa hemen düşsün"""
        son = time.monotonic() + BEKLEME
        with self.degisti:
            while self.surum == surum and time.monotonic() < son:
                self.degisti.wait(son - time.monotonic())
        return {"surum": self.surum}

    def _gorev(self, no, *durumlar):
        g = self.db.execute("SELECT * FROM gorev WHERE id=?", (no,)).fetchone()
        if g is None:
            raise Hata("Görev bulunamadı.")
        if durumlar and g["durum"] not in durumlar:
            raise Hata({BEKLIYOR: "Bu iş için henüz ölçüm gelmedi.", GELDI: "Bu iş zaten gönderilmiş.", GERI: "Bu iş geri gönderilmiş.",
                        TAMAM: "Bu iş tamamlanmış.", IPTAL: "Bu görev iptal edilmiş."}[g["durum"]])
        return g

    def gorev_ac(self, metot, metot_kod, adim, kisalar, son_tarih, yazi_):
        if son_tarih is not None:
            dt.date.fromisoformat(son_tarih)
        for k in kisalar[:100]:
            if not self.db.execute("SELECT 1 FROM kisi WHERE kisa=? AND aktif=1", (k,)).fetchone():
                raise Hata("%s sunucudaki kişiler arasında yok." % k)
            self.db.execute("INSERT INTO gorev(metot,metot_kod,adim,kisa,son_tarih,yazi,durum,zaman) VALUES(?,?,?,?,?,?,?,?)",
                            (yazi(metot, "Metot", 200), yazi(metot_kod, "Metot", 200), yazi(adim, "İş", 30), k, son_tarih,
                             yazi(yazi_, "Not", 1000, bos=True), BEKLIYOR, simdi()))
        return {}

    def iptal(self, gorev):
        self._gorev(gorev, BEKLIYOR, GERI)
        self.db.execute("UPDATE gorev SET durum=?, bitti=? WHERE id=?", (IPTAL, simdi(), gorev))
        return {}

    def _kod_bak(self, g, kod):
        k = self.db.execute("SELECT * FROM kisi WHERE kisa=?", (g["kisa"],)).fetchone()
        if not k["kod"]:
            raise Hata("%s için kod verilmemiş. Kodu admin, Personel sayfasından verir." % k["ad"])
        self._dene("kod:" + g["kisa"], kod, k["kod"], "Kod yanlış. %s kendi kodunu yazmalı." % k["ad"])

    def onceki(self, gorev, kod):
        """Geri gönderilen işin önceki değerleri; sadece kendi koduyla"""
        self._kod_bak(self._gorev(gorev, GERI), kod)
        return self._icerik(gorev)

    def gonder(self, gorev, kod, satirlar, dosyalar, yazi_):
        g = self._gorev(gorev, BEKLIYOR, GERI)
        if not isinstance(satirlar, list) or not 0 < len(satirlar) <= 1000:
            raise Hata("Gönderilecek ölçüm yok.")
        temiz = []
        for s in satirlar:
            if isinstance(s["x"], bool) or not isinstance(s["x"], (int, float)) or s["x"] != s["x"] or abs(s["x"]) > 1e12:
                raise Hata("Sayı olmayan ölçüm var.")
            dt.date.fromisoformat(s["tarih"])
            temiz.append({"ad": yazi(s["ad"], "Sample name", 200, bos=True), "x": s["x"], "tarih": s["tarih"],
                          "dosya": None if s["dosya"] is None else yazi(s["dosya"], "Dosya adı", 260)})
        dosya = [{"ad": yazi(d["ad"], "Dosya adı", 260), "sayi": int(d["sayi"]), "sha": yazi(d["sha"], "Parmak izi", 64)} for d in dosyalar[:50]]
        self._kod_bak(g, kod)
        self.db.execute("INSERT INTO gonderim(gorev,satirlar,dosyalar,yazi,zaman) VALUES(?,?,?,?,?)",
                        (gorev, json.dumps(temiz, ensure_ascii=False), json.dumps(dosya, ensure_ascii=False), yazi(yazi_, "Not", 2000, bos=True), simdi()))
        self.db.execute("UPDATE gorev SET durum=? WHERE id=?", (GELDI, gorev))
        return {}

    def _icerik(self, gorev):
        s = self.db.execute("SELECT * FROM gonderim WHERE gorev=? ORDER BY id DESC LIMIT 1", (gorev,)).fetchone()
        if s is None:
            raise Hata("Bu iş için ölçüm gelmemiş.")
        return {"id": s["id"], "satirlar": json.loads(s["satirlar"]), "dosyalar": json.loads(s["dosyalar"]), "not": s["yazi"], "zaman": s["zaman"]}

    def gonderim(self, gorev):
        return self._icerik(gorev)

    def _karar(self, gorev, gonderim, alindi, neden):
        self._gorev(gorev, GELDI)
        if self._icerik(gorev)["id"] != gonderim:              # incelenirken yenisi geldiyse eskisine karar verilmesin
            raise Hata("Bu arada yeni ölçüm geldi, yeniden inceleyin.")
        self.db.execute("UPDATE gonderim SET alindi=?, neden=?, karar_zamani=? WHERE id=?", (alindi, neden, simdi(), gonderim))
        self.db.execute("UPDATE gorev SET durum=?, bitti=? WHERE id=?", (TAMAM if alindi else GERI, simdi() if alindi else None, gorev))
        return {}

    def al(self, gorev, gonderim):
        return self._karar(gorev, gonderim, 1, "")

    def geri(self, gorev, gonderim, neden):
        return self._karar(gorev, gonderim, 0, yazi(neden, "Neden", 1000))

    # ---- metotlar ---------------------------------------------------------------------
    def metotlar(self):
        """Her metodun son hali. Silinenler de döner: diğer bilgisayarlar silindiğini böyle öğrenir."""
        return {"metotlar": [dict(m, dosyalar=json.loads(m["dosyalar"]) if m["dosyalar"] else {}, bilgisayar=m["bilgisayar"] or "") for m in self.db.execute(
            "SELECT m.*, h.dosyalar, h.bilgisayar FROM metot m LEFT JOIN hal h ON h.kimlik=m.kimlik AND h.rev=m.rev")]}

    def metot_koy(self, kimlik, ad, kod, onceki_rev, dosyalar, bilgisayar):
        """Metodun yeni hali. Sunucuda olmayan dosyalar varsa {'eksik': [...]} döner; program onları gönderip yeniden dener.
        onceki_rev sunucudakiyle aynı değilse başka bilgisayar araya girmiştir: üzerine yazılmaz."""
        ad, kod, kimlik = yazi(ad, "Metot adı", 200), yazi(kod, "Metot", 200), yazi(kimlik, "Metot", 64)
        if not isinstance(dosyalar, dict) or not 0 < len(dosyalar) <= 60:
            raise Hata("Metodun dosyaları anlaşılamadı.")
        temiz = {}
        for yol, d in dosyalar.items():
            if not re.fullmatch(r"(metot|kayit|kopya)/[^/\\\x00-\x1f]{1,255}", yol) or not sha_mi(d["sha"]) or not isinstance(d["mt"], int):
                raise Hata("Metodun dosyaları anlaşılamadı.")
            temiz[yol] = {"sha": d["sha"], "boy": int(d["boy"]), "mt": d["mt"]}
        m = self.db.execute("SELECT * FROM metot WHERE kimlik=?", (kimlik,)).fetchone()
        if (m["rev"] if m else 0) != onceki_rev:
            raise Hata("Metot bu arada başka bilgisayarda değişmiş.", 409)
        for x in self.db.execute("SELECT ad FROM metot WHERE silindi=0 AND kimlik<>?", (kimlik,)):
            if metot_adi(x["ad"]) == metot_adi(ad):
                raise Hata("Sunucuda %s adında başka bir metot var. Birinin adını değiştirin." % ad, 422)
        eksik = sorted({d["sha"] for d in temiz.values() if not os.path.exists(self._yol(d["sha"]))})
        if eksik:
            boy = sum({d["sha"]: d["boy"] for d in temiz.values() if d["sha"] in eksik}.values())
            if shutil.disk_usage(self.dosyalar).free - boy < BOS_KALSIN or self.dosya_boyu() + boy > DOSYA_TOPLAM:
                raise Hata("Sunucuda metotlar için ayrılan yer doldu.", 507)
            return {"eksik": eksik}
        rev, z = onceki_rev + 1, simdi()
        self.db.execute("INSERT INTO metot(kimlik,ad,kod,rev,zaman) VALUES(?,?,?,?,?) ON CONFLICT(kimlik) DO UPDATE SET "
                        "ad=excluded.ad, rev=excluded.rev, silindi=0, zaman=excluded.zaman", (kimlik, ad, kod, rev, z))
        self.db.execute("INSERT INTO hal VALUES(?,?,?,?,?)", (kimlik, rev, json.dumps(temiz, ensure_ascii=False), yazi(bilgisayar, "Bilgisayar", 100, bos=True), z))
        self._eskileri_at(kimlik)
        return {"rev": rev}

    def metot_sil(self, kimlik, onceki_rev):
        m = self.db.execute("SELECT * FROM metot WHERE kimlik=?", (kimlik,)).fetchone()
        if m is None or m["silindi"]:
            return {}
        if m["rev"] != onceki_rev:
            raise Hata("Metot bu arada başka bilgisayarda değişmiş.", 409)
        self.db.execute("UPDATE metot SET silindi=1, rev=rev+1, zaman=? WHERE kimlik=?", (simdi(), kimlik))
        return {}

    def _eskileri_at(self, kimlik):
        """Son haller ve son günlerin birer hali kalır"""
        gunler, sinir = set(), (dt.datetime.now(dt.timezone.utc) - dt.timedelta(days=GUNLUK)).isoformat()
        for i, h in enumerate(self.db.execute("SELECT * FROM hal WHERE kimlik=? ORDER BY rev DESC", (kimlik,)).fetchall()):
            gun = h["zaman"][:10]
            if i >= SON_HAL and (h["zaman"] < sinir or gun in gunler):
                self._hali_sil(h)
            gunler.add(gun)

    def _hali_sil(self, h):
        self.db.execute("DELETE FROM hal WHERE kimlik=? AND rev=?", (h["kimlik"], h["rev"]))
        for d in json.loads(h["dosyalar"]).values():            # dosya hemen silinmez: günlük yedekten dönülürse yerinde olsun
            try:
                os.utime(self._yol(d["sha"]))
            except OSError:
                pass

    def temizle(self):
        """Çoktan silinmiş metotların halleri ve artık hiçbir hale ait olmayan dosyalar"""
        with self.kilit:
            sinir = (dt.datetime.now(dt.timezone.utc) - dt.timedelta(days=SILINEN_GUN)).isoformat()
            for h in self.db.execute("SELECT h.* FROM hal h JOIN metot m USING(kimlik) WHERE m.silindi=1 AND m.zaman<?", (sinir,)).fetchall():
                self._hali_sil(h)
            kalan = {d["sha"] for h in self.db.execute("SELECT dosyalar FROM hal") for d in json.loads(h["dosyalar"]).values()}
            for ad in os.listdir(self.dosyalar):
                yol = os.path.join(self.dosyalar, ad)
                if ad not in kalan and os.path.getmtime(yol) < time.time() - (ARTIK_GUN * 86400 if sha_mi(ad) else 3600):
                    os.remove(yol)

    def _yol(self, sha):
        return os.path.join(self.dosyalar, sha)

    def dosya_boyu(self):
        return sum(e.stat().st_size for e in os.scandir(self.dosyalar))

    def dosya_yaz(self, sha, boy, oku):
        """Gelen dosyayı parça parça yazar; parmak izi tutmazsa saklamaz"""
        if not sha_mi(sha) or not 0 < boy <= EN_BUYUK_DOSYA:
            raise Hata("Dosya çok büyük ya da bozuk.")
        if shutil.disk_usage(self.dosyalar).free - boy < BOS_KALSIN or self.dosya_boyu() + boy > DOSYA_TOPLAM:
            raise Hata("Sunucuda metotlar için ayrılan yer doldu.", 507)
        gecici, o = os.path.join(self.dosyalar, "gelen-" + secrets.token_hex(8)), hashlib.sha256()
        try:
            with open(gecici, "wb") as f:
                while boy:
                    p = oku(min(boy, 65536))
                    if not p:
                        raise Hata("Dosya yarım geldi.")
                    o.update(p)
                    f.write(p)
                    boy -= len(p)
                f.flush()
                os.fsync(f.fileno())
            if o.hexdigest() != sha:
                raise Hata("Dosya yolda bozulmuş.")
            os.replace(gecici, self._yol(sha))
        finally:
            if os.path.exists(gecici):
                os.remove(gecici)
        return {}

    def dosya_ac(self, sha):
        try:
            return open(self._yol(sha if sha_mi(sha) else "-"), "rb")
        except OSError:
            raise Hata("Dosya sunucuda bulunamadı.", 404)

    # ---- yedek ----------------------------------------------------------------------
    def yedekle(self, kac=14):
        k = os.path.join(self.klasor, "yedek")
        os.makedirs(k, exist_ok=True)
        yol = os.path.join(k, "veri-%s.db" % dt.date.today().isoformat())
        if not os.path.exists(yol):
            with self.kilit:
                h = sqlite3.connect(yol + ".tmp")
                self.db.backup(h)
                h.close()
            os.replace(yol + ".tmp", yol)
        for ad in sorted(a for a in os.listdir(k) if a.startswith("veri-") and a.endswith(".db"))[:-kac]:
            os.remove(os.path.join(k, ad))


# ---------------------------------------------------------------------------
# Ağ
# ---------------------------------------------------------------------------
class Istek(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.0"
    timeout = 20
    servis, anahtar = None, ""

    def setup(self):
        self.request.settimeout(self.timeout)
        self.request.do_handshake()                 # her bağlantı kendi iş parçacığında; yavaş biri diğerlerini bekletmez
        super().setup()

    def version_string(self):
        return "sunucu"

    def log_message(self, *a):
        pass

    def _yaz(self, kod, veri):
        g = json.dumps(veri, ensure_ascii=False).encode("utf-8")
        self.send_response(kod)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(g)))
        self.end_headers()
        self.wfile.write(g)

    def do_POST(self):
        if not hmac.compare_digest((self.headers.get("X-Anahtar") or "").encode("utf-8"), self.anahtar.encode("utf-8")):
            return self._yaz(404, {"hata": "Yok"})
        try:
            n = int(self.headers.get("Content-Length") or 0)
            if self.path in ("/yukle", "/indir"):
                self.servis.yetki(self.headers.get("X-Oturum"), admin=True)
                sha = self.headers.get("X-Sha")
                return self._yaz(200, self.servis.dosya_yaz(sha, n, self.rfile.read)) if self.path == "/yukle" else self._gonder(sha)
            if not 0 < n <= EN_BUYUK:
                raise Hata("İstek çok büyük.")
            v = json.loads(self.rfile.read(n))
            self._yaz(200, self.servis.yap(v["is"], v.get("veri") or {}, self.headers.get("X-Oturum")))
        except Hata as h:
            self._yaz(h.kod, {"hata": str(h)})
        except (ValueError, KeyError, TypeError, AttributeError) as h:
            print("Bozuk istek: %s: %s" % (type(h).__name__, h), flush=True)
            self._yaz(400, {"hata": "İstek anlaşılamadı. Program ve sunucu sürümleri uymuyor olabilir."})
        except OSError:
            raise
        except Exception as h:
            print("HATA %s: %s" % (type(h).__name__, h), flush=True)
            self._yaz(500, {"hata": "Sunucuda bir sorun oldu."})

    def _gonder(self, sha):
        with self.servis.dosya_ac(sha) as f:
            self.send_response(200)
            self.send_header("Content-Type", "application/octet-stream")
            self.send_header("Content-Length", str(os.fstat(f.fileno()).st_size))
            self.end_headers()
            shutil.copyfileobj(f, self.wfile)

    def do_GET(self):
        self._yaz(404, {"hata": "Yok"})


class Ag(ThreadingHTTPServer):
    daemon_threads = True
    request_queue_size = 64

    def __init__(self, adres, istek, baglam):
        self.baglam, self.yer = baglam, threading.BoundedSemaphore(200)
        super().__init__(adres, istek)

    def get_request(self):
        s, a = super().get_request()
        s.settimeout(20)
        return self.baglam.wrap_socket(s, server_side=True, do_handshake_on_connect=False), a

    def process_request(self, s, a):
        if not self.yer.acquire(blocking=False):    # aşırı bağlantı: sunucudaki diğer işler etkilenmesin
            self.shutdown_request(s)
            return
        super().process_request(s, a)

    def process_request_thread(self, s, a):
        try:
            super().process_request_thread(s, a)
        finally:
            self.yer.release()

    def handle_error(self, _s, _a):
        h = sys.exc_info()[1]
        if not isinstance(h, (OSError, ssl.SSLError)):
            print("Bağlantı hatası %s: %s" % (type(h).__name__, h), flush=True)


def ayar_oku(klasor):
    with open(os.path.join(klasor, "ayar.json"), encoding="utf-8") as f:
        return json.load(f)


def baglanti_kodu(klasor):
    a = ayar_oku(klasor)
    with open(os.path.join(klasor, "sertifika.pem"), encoding="ascii") as f:
        iz = hashlib.sha256(ssl.PEM_cert_to_DER_cert(f.read())).hexdigest()
    v = json.dumps({"a": a["adres"], "p": a["port"], "s": iz, "k": a["anahtar"]}, separators=(",", ":"))
    return "EGT1-" + base64.urlsafe_b64encode(v.encode("utf-8")).decode("ascii").rstrip("=")


def sunucu_kur(klasor, dinle="0.0.0.0"):
    a = ayar_oku(klasor)
    b = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
    b.minimum_version = ssl.TLSVersion.TLSv1_2
    b.load_cert_chain(os.path.join(klasor, "sertifika.pem"), os.path.join(klasor, "ozel.pem"))
    servis = Servis(klasor)
    ag = Ag((dinle, a["port"]), type("BuIstek", (Istek,), {"servis": servis, "anahtar": a["anahtar"]}), b)
    return ag, servis


def main():
    klasor = sys.argv[1]
    if sys.argv[2:] == ["kod"]:
        print(baglanti_kodu(klasor))
        return
    socket.setdefaulttimeout(None)
    ag, servis = sunucu_kur(klasor)

    def yedekci():
        while True:
            try:
                servis.yedekle()
                servis.temizle()
            except Exception as h:
                print("Yedek alınamadı: %s" % h, flush=True)
            time.sleep(6 * 3600)
    threading.Thread(target=yedekci, daemon=True).start()
    print("Çalışıyor, port %d" % ag.server_address[1], flush=True)
    ag.serve_forever()


if __name__ == "__main__":
    main()
