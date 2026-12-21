# -*- coding: utf-8 -*-
"""
GitHub'dan son sürümü indirip programın üzerine kurar.
Yerel dosyalara (ayarlar_yerel.json, veri giriş dosyaları, çıktılar) dokunmaz.
Ek kütüphane gerektirmez.
"""
import io
import json
import os
import shutil
import sys
import urllib.request
import zipfile

KOK = os.path.dirname(os.path.abspath(__file__))
YEREL_AYAR = os.path.join(KOK, "ayarlar_yerel.json")
ORNEK_AYAR = os.path.join(KOK, "ayarlar_yerel.ornek.json")

# Güncellemede asla üzerine yazılmayacak / silinmeyecek yollar
KORUNAN = ("ayarlar_yerel.json", "cikti", "yedek", ".git")


def yerel_ayarlar():
    if not os.path.exists(YEREL_AYAR) and os.path.exists(ORNEK_AYAR):
        shutil.copy(ORNEK_AYAR, YEREL_AYAR)
    if os.path.exists(YEREL_AYAR):
        with open(YEREL_AYAR, encoding="utf-8") as f:
            return json.load(f)
    return {}


def yerel_ayar_kaydet(ayar):
    with open(YEREL_AYAR, "w", encoding="utf-8") as f:
        json.dump(ayar, f, ensure_ascii=False, indent=2)


def mevcut_surum():
    try:
        with open(os.path.join(KOK, "SURUM.txt"), encoding="utf-8") as f:
            return f.read().strip()
    except OSError:
        return "0"


def _istek(url, token, ham=False):
    req = urllib.request.Request(url)
    req.add_header("User-Agent", "egetest-mv-otomasyon")
    if token:
        req.add_header("Authorization", "Bearer " + token)
    req.add_header("Accept", "application/vnd.github.raw" if ham else "application/vnd.github+json")
    with urllib.request.urlopen(req, timeout=60) as r:
        return r.read()


def uzak_surum(gh):
    url = "https://api.github.com/repos/%s/contents/SURUM.txt?ref=%s" % (gh["depo"], gh.get("dal", "main"))
    return _istek(url, gh.get("token"), ham=True).decode("utf-8").strip()


def _korunan_mu(goreli):
    ilk = goreli.replace("\\", "/").split("/")[0]
    if ilk in KORUNAN:
        return True
    ad = os.path.basename(goreli)
    return ad.startswith("VERI_GIRIS") and ad != "VERI_GIRIS_BOS_SABLON.xlsx"


def guncelle(log=print):
    """(guncellendi_mi, mesaj) döner."""
    ayar = yerel_ayarlar()
    gh = ayar.get("github") or {}
    if not gh.get("depo"):
        return False, "ayarlar_yerel.json içinde GitHub deposu tanımlı değil."
    if not gh.get("token"):
        return False, "GitHub erişim anahtarı (token) girilmemiş."
    eski = mevcut_surum()
    try:
        yeni = uzak_surum(gh)
    except Exception as e:  # noqa: BLE001
        return False, "GitHub'a bağlanılamadı: %s" % e
    if yeni == eski:
        return False, "Program zaten güncel (sürüm %s)." % eski
    log("Yeni sürüm bulundu: %s -> %s, indiriliyor..." % (eski, yeni))
    url = "https://api.github.com/repos/%s/zipball/%s" % (gh["depo"], gh.get("dal", "main"))
    veri = _istek(url, gh["token"])
    z = zipfile.ZipFile(io.BytesIO(veri))
    # yedek
    yedek = os.path.join(KOK, "yedek", "surum_" + eski)
    if not os.path.exists(yedek):
        for kok, dizinler, dosyalar in os.walk(KOK):
            goreli_kok = os.path.relpath(kok, KOK)
            if goreli_kok != "." and _korunan_mu(goreli_kok):
                dizinler[:] = []
                continue
            dizinler[:] = [d for d in dizinler if d != "__pycache__"]
            for d in dosyalar:
                g = os.path.normpath(os.path.join(goreli_kok, d))
                if _korunan_mu(g):
                    continue
                hedef = os.path.join(yedek, g)
                os.makedirs(os.path.dirname(hedef), exist_ok=True)
                shutil.copy2(os.path.join(kok, d), hedef)
    # kur
    on_ek = z.namelist()[0].split("/")[0] + "/"
    adet = 0
    for ad in z.namelist():
        if ad.endswith("/") or not ad.startswith(on_ek):
            continue
        goreli = ad[len(on_ek):]
        if not goreli or _korunan_mu(goreli):
            continue
        hedef = os.path.normpath(os.path.join(KOK, goreli))
        if not hedef.startswith(KOK):
            continue
        os.makedirs(os.path.dirname(hedef), exist_ok=True)
        with open(hedef, "wb") as f:
            f.write(z.read(ad))
        adet += 1
    return True, "Sürüm %s kuruldu (%d dosya). Eski sürüm yedek klasöründe." % (yeni, adet)


def yeniden_baslat():
    os.execv(sys.executable, [sys.executable] + sys.argv)


if __name__ == "__main__":
    print(guncelle()[1])
