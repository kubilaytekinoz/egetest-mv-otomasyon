# -*- coding: utf-8 -*-
"""
Tarayıcıda açılan yerel arayüz. İnternet gerekmez; sadece bu bilgisayarda (127.0.0.1) çalışır.
"""
import base64
import datetime as dt
import json
import os
import shutil
import socket
import subprocess
import sys
import threading
import time
import traceback
import uuid
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, quote, urlparse

KOK = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, KOK)

import guncelleyici  # noqa: E402
import mv_otomasyon as mv  # noqa: E402
from motor.xlsx_paket import XlsxPaket  # noqa: E402

CIKTI = os.path.join(KOK, "cikti")
YUKLEME = os.path.join(CIKTI, "_yuklenen")
PORT = 8765

ROL_ADLARI = {"giris": "Veri giriş dosyası", "mv": "Metot validasyon Excel'i",
              "kk": "Kalite kontrol kartı", "word": "Word raporu"}
YUKLENEN = {}  # id -> {"yol", "ad", "rol"}


def profiller():
    d = os.path.join(KOK, "profiller")
    out = []
    for f in sorted(os.listdir(d)):
        if f.endswith(".json"):
            try:
                out.append({"dosya": f, "ad": json.load(open(os.path.join(d, f), encoding="utf-8"))["ad"]})
            except Exception:
                pass
    return out


def profil_yukle(dosya):
    return json.load(open(os.path.join(KOK, "profiller", os.path.basename(dosya)), encoding="utf-8"))


def rol_bul(yol, ad, profil):
    if ad.lower().endswith((".docx", ".docm")):
        return "word"
    tum = []
    for k in ("mv", "kk", "word"):
        tum += mv.sifreler(profil, k)
    try:
        pk = XlsxPaket(yol, tum)
    except Exception:
        return None
    sayfalar = set(pk.sayfalar)
    if "GENEL" in sayfalar:
        return "giris"
    hedefler = {}
    for s in list(profil.get("olcum_setleri", {}).values()) + list(profil.get("tablolar", {}).values()):
        hedefler.setdefault(s["hedef"], set()).add(s["sayfa"])
        kk = s.get("kalite_kontrol")
        if kk:
            hedefler.setdefault(kk["hedef"], set()).add(kk["sayfa"])
    en, puan = None, 0
    for rol, ss in hedefler.items():
        p = len(ss & sayfalar)
        if p > puan:
            en, puan = rol, p
    return en


def _guvenli_ad(ad):
    ad = os.path.basename(ad.replace("\\", "/"))
    return "".join(c for c in ad if c not in '<>:"/\\|?*') or "dosya"


class Isleyici(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def _json(self, veri, kod=200):
        b = json.dumps(veri, ensure_ascii=False, default=str).encode("utf-8")
        self.send_response(kod)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(b)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(b)

    def _govde(self):
        n = int(self.headers.get("Content-Length") or 0)
        return json.loads(self.rfile.read(n) or b"{}")

    def do_GET(self):
        u = urlparse(self.path)
        if u.path in ("/", "/index.html"):
            b = open(os.path.join(KOK, "web", "arayuz.html"), "rb").read()
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(b)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(b)
        elif u.path == "/api/durum":
            ayar = guncelleyici.yerel_ayarlar()
            self._json({"surum": guncelleyici.mevcut_surum(), "profiller": profiller(),
                        "token_var": bool((ayar.get("github") or {}).get("token"))})
        elif u.path == "/api/indir":
            q = parse_qs(u.query)
            yol = os.path.normpath(os.path.join(CIKTI, q.get("f", [""])[0]))
            if not yol.startswith(CIKTI) or not os.path.isfile(yol):
                return self._json({"hata": "Dosya bulunamadı."}, 404)
            b = open(yol, "rb").read()
            self.send_response(200)
            self.send_header("Content-Type", "application/octet-stream")
            self.send_header("Content-Disposition", "attachment; filename*=UTF-8''%s" % quote(os.path.basename(yol)))
            self.send_header("Content-Length", str(len(b)))
            self.end_headers()
            self.wfile.write(b)
        else:
            self.send_error(404)

    def do_POST(self):
        u = urlparse(self.path)
        try:
            g = self._govde()
            if u.path == "/api/yukle":
                return self._json(self.yukle(g))
            if u.path == "/api/calistir":
                return self._json(self.calistir(g))
            if u.path == "/api/sablon":
                return self._json(self.sablon(g))
            if u.path == "/api/klasor_ac":
                return self._json(self.klasor_ac(g))
            if u.path == "/api/guncelle":
                return self._json(self.guncelle(g))
            self.send_error(404)
        except Exception as e:
            self._json({"ok": False, "hata": str(e), "ayrinti": traceback.format_exc()}, 500)

    # -------------------------------------------------------------
    def yukle(self, g):
        os.makedirs(YUKLEME, exist_ok=True)
        i = uuid.uuid4().hex[:10]
        klasor = os.path.join(YUKLEME, i)
        os.makedirs(klasor)
        ad = _guvenli_ad(g["ad"])
        yol = os.path.join(klasor, ad)
        with open(yol, "wb") as f:
            f.write(base64.b64decode(g["veri"]))
        rol = rol_bul(yol, ad, profil_yukle(g["profil"]))
        YUKLENEN[i] = {"yol": yol, "ad": ad, "rol": rol}
        return {"id": i, "ad": ad, "rol": rol, "rol_ad": ROL_ADLARI.get(rol)}

    def _dosyalar(self, g):
        out = {}
        for rol, i in (g.get("dosyalar") or {}).items():
            if i and i in YUKLENEN:
                out[rol] = YUKLENEN[i]["yol"]
        return out

    def calistir(self, g):
        dosyalar = self._dosyalar(g)
        if "giris" not in dosyalar:
            return {"ok": False, "hata": "Veri giriş dosyası eklenmedi."}
        if "mv" not in dosyalar:
            return {"ok": False, "hata": "Metot validasyon Excel'i eklenmedi."}
        log = []
        giris = dosyalar.pop("giris")
        o = mv.Otomasyon(os.path.join(KOK, "profiller", os.path.basename(g["profil"])), giris,
                         dosyalar, CIKTI, log=log.append)
        try:
            klasor, yollar, uygunsuz = o.calistir()
        except mv.GirisHatasi as e:
            return {"ok": False, "hata": str(e), "giris_hatasi": True, "log": log}
        ozet = o.ozet()
        return {"ok": True, "ozet": ozet, "klasor": klasor,
                "cikti": [{"ad": os.path.basename(y), "f": os.path.relpath(y, CIKTI).replace("\\", "/")} for y in yollar]}

    def sablon(self, g):
        import giris_sablonu
        dosyalar = self._dosyalar(g)
        if "mv" not in dosyalar:
            return {"ok": False, "hata": "Önce metot validasyon Excel'ini ekleyin; giriş dosyası onun içindeki verilerle doldurulur."}
        klasor = os.path.join(CIKTI, "giris_" + dt.datetime.now().strftime("%Y%m%d_%H%M%S"))
        os.makedirs(klasor, exist_ok=True)
        prof = profil_yukle(g["profil"])
        ad = "VERI_GIRIS_" + os.path.splitext(os.path.basename(g["profil"]))[0] + ".xlsx"
        yol = os.path.join(klasor, ad)
        giris_sablonu.olustur(prof, yol, dosyalar.get("mv"), dosyalar.get("kk"), word=dosyalar.get("word"))
        return {"ok": True, "ad": ad, "f": os.path.relpath(yol, CIKTI).replace("\\", "/"), "klasor": klasor}

    def klasor_ac(self, g):
        k = os.path.normpath(g.get("klasor") or CIKTI)
        if not k.startswith(CIKTI) or not os.path.isdir(k):
            k = CIKTI
        if sys.platform.startswith("win"):
            os.startfile(k)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", k])
        else:
            subprocess.Popen(["xdg-open", k])
        return {"ok": True}

    def guncelle(self, g):
        ayar = guncelleyici.yerel_ayarlar()
        gh = ayar.setdefault("github", {})
        if g.get("token"):
            gh["token"] = g["token"].strip()
            guncelleyici.yerel_ayar_kaydet(ayar)
        if not gh.get("token"):
            return {"oldu": False, "token_gerekli": True,
                    "mesaj": "Güncellemek için bir kez GitHub erişim anahtarı girmeniz gerekiyor."}
        oldu, mesaj = guncelleyici.guncelle(log=lambda s: None)
        if oldu:
            threading.Thread(target=_yeniden_baslat, daemon=True).start()
        return {"oldu": oldu, "mesaj": mesaj}


SUNUCU = None


def _yeniden_baslat():
    time.sleep(0.8)
    SUNUCU.shutdown()
    SUNUCU.server_close()
    os.execv(sys.executable, [sys.executable, os.path.join(KOK, "mv_otomasyon.py"), "--yeniden"])


def _port_dolu(p):
    with socket.socket() as s:
        return s.connect_ex(("127.0.0.1", p)) == 0


def baslat(tarayici_ac=True):
    global SUNUCU
    os.makedirs(CIKTI, exist_ok=True)
    shutil.rmtree(YUKLEME, ignore_errors=True)
    if _port_dolu(PORT) and "--yeniden" not in sys.argv:
        webbrowser.open("http://127.0.0.1:%d/" % PORT)
        print("Program zaten açık; tarayıcıda gösterildi.")
        return
    for _ in range(20):
        try:
            SUNUCU = ThreadingHTTPServer(("127.0.0.1", PORT), Isleyici)
            break
        except OSError:
            time.sleep(0.5)
    url = "http://127.0.0.1:%d/" % PORT
    print("EGETEST Metot Validasyon programı açık: %s" % url)
    print("Kapatmak için bu pencereyi kapatın.")
    if tarayici_ac and "--yeniden" not in sys.argv:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    SUNUCU.serve_forever()


if __name__ == "__main__":
    baslat()
