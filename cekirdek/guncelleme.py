# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# KENDİNİ GÜNCELLEME  (sadece .exe olarak çalışırken)
#   1) GitHub'daki son yayının surum.json dosyasına bakılır (sürüm, boyut, sha256, yenilikler)
#   2) yeni exe, çalışan exe'nin yanına indirilir; boyutu ve sha256'sı tutmuyorsa kullanılmaz
#   3) çalışan exe "... .eski" adını alır (Windows çalışan dosyayı sildirmez ama adını değiştirtir),
#      yenisi onun yerine geçer, program yeniden açılır; .eski dosyası sonraki açılışta silinir
# Personel, ayarlar, metotlar ve Excel kayıtları exe'nin içinde değildir; güncellemeden etkilenmez.
# ---------------------------------------------------------------------------
import hashlib
import json
import os
import re
import subprocess
import sys
import urllib.error
import urllib.request

ADRES = "https://github.com/kubilaytekinoz/egetest-mv-otomasyon/releases/latest/download/"
EN_BUYUK = 500 * 1024 * 1024


class GuncellemeHatasi(Exception):
    """Kullanıcıya gösterilecek Türkçe açıklama."""


def paketli():
    return bool(getattr(sys, "frozen", False))


def _adres():
    # deneme için başka adres verilebilir (araclar/exe_dene.py)
    return os.environ.get("EGETEST_MV_GUNCELLEME") or ADRES


def _parcala(surum):
    return tuple(int(x) for x in re.findall(r"\d+", surum)[:3])


def yeni_mi(uzak, yerel):
    return _parcala(uzak) > _parcala(yerel)


def _ac(yol, sure):
    return urllib.request.urlopen(urllib.request.Request(_adres() + yol, headers={
        "User-Agent": "EgetestMV", "Cache-Control": "no-cache"}), timeout=sure)


def son_surum():
    """Yayındaki son sürümün bilgileri: {"surum", "dosya", "boyut", "sha256", "notlar"}"""
    try:
        with _ac("surum.json", 10) as r:
            b = json.loads(r.read(200_000).decode("utf-8"))
        if not (re.fullmatch(r"\d+\.\d+\.\d+", b["surum"]) and re.fullmatch(r"[0-9a-f]{64}", b["sha256"])
                and re.fullmatch(r"[\w.-]+\.exe", b["dosya"]) and 0 < int(b["boyut"]) < EN_BUYUK):
            raise ValueError
        b["notlar"] = [str(x)[:300] for x in b.get("notlar") or []][:12]
        return b
    except urllib.error.HTTPError as h:
        raise GuncellemeHatasi("Yayınlanmış sürüm bulunamadı." if h.code == 404 else "GitHub yanıt vermedi (%d)." % h.code)
    except OSError:
        raise GuncellemeHatasi("GitHub'a ulaşılamadı. İnternet bağlantısını kontrol edin.")
    except (ValueError, KeyError, TypeError):
        raise GuncellemeHatasi("Sürüm bilgisi okunamadı.")


def indir(bilgi, ilerleme=lambda oran: True):
    """Yeni exe'yi çalışan exe'nin yanına indirip doğrular; yolunu döner. ilerleme(oran) False dönerse vazgeçer (None)."""
    hedef = sys.executable + ".yeni"
    try:
        o, n = hashlib.sha256(), 0
        with _ac(bilgi["dosya"], 30) as r, open(hedef, "wb") as f:
            while True:
                p = r.read(256 * 1024)
                if not p:
                    break
                n += len(p)
                if n > bilgi["boyut"]:
                    break
                f.write(p)
                o.update(p)
                if ilerleme(n / bilgi["boyut"]) is False:
                    f.close()
                    os.remove(hedef)
                    return None
        if n != bilgi["boyut"] or o.hexdigest() != bilgi["sha256"]:
            _sil(hedef)
            raise GuncellemeHatasi("İndirilen dosya eksik ya da bozuk. Yeniden deneyin.")
        os.chmod(hedef, os.stat(sys.executable).st_mode)
        return hedef
    except PermissionError:
        _sil(hedef)
        raise GuncellemeHatasi("Programın bulunduğu klasöre yazılamıyor. Exe'yi Masaüstü ya da Belgeler gibi "
                               "yazma izniniz olan bir klasöre taşıyıp yeniden deneyin.")
    except OSError:
        _sil(hedef)
        raise GuncellemeHatasi("İndirme yarıda kaldı. İnternet bağlantısını kontrol edip yeniden deneyin.")


def yerine_koy(yeni):
    """Yeni exe'yi çalışanın yerine koyar. Olmazsa her şey eski halinde kalır."""
    exe, eski = sys.executable, sys.executable + ".eski"
    try:
        _sil(eski)
        os.rename(exe, eski)
        try:
            os.rename(yeni, exe)
        except OSError:
            os.rename(eski, exe)
            raise
    except OSError:
        _sil(yeni)
        raise GuncellemeHatasi("Yeni sürüm yerine konamadı. Program kapatılıp açıldıktan sonra yeniden deneyin.")


def yeniden_baslat():
    """Yeni exe'yi açar; hemen ardından bu program kapanmalıdır."""
    ortam = dict(os.environ, PYINSTALLER_RESET_ENVIRONMENT="1")     # yeni exe eskisinin geçici klasörünü kullanmasın
    subprocess.Popen([sys.executable, "--guncellendi"], env=ortam, close_fds=True, cwd=os.path.dirname(sys.executable))


def artiklari_sil():
    """Önceki güncellemeden kalan dosyalar. Eski program tam kapanmadıysa silinemez, sonra yeniden denenir."""
    if not paketli():
        return True
    return all([_sil(sys.executable + ".eski"), _sil(sys.executable + ".yeni")])


def _sil(yol):
    try:
        os.remove(yol)
    except FileNotFoundError:
        pass
    except OSError:
        return False
    return True
