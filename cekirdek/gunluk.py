# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# HATA GÜNLÜĞÜ
# .exe'de konsol olmadığı için beklenmeyen hatalar görünmeden kaybolurdu. Burada
#   AppData\Roaming\EgetestMV\hata_gunlugu.txt   dosyasına yazılır.
# ---------------------------------------------------------------------------
import datetime as dt
import os
import platform
import traceback

from .ayarlar import veri_klasoru

EN_BUYUK = 300_000      # dosya bundan büyükse baştan başlar


def gunluk_yolu():
    return os.path.join(veri_klasoru(), "hata_gunlugu.txt")


def hata_yaz(tur, hata, iz, surum=""):
    """Hatayı günlüğe ekler; dosyanın yolunu döner (yazılamazsa None)."""
    try:
        yol = gunluk_yolu()
        kip = "w" if os.path.exists(yol) and os.path.getsize(yol) > EN_BUYUK else "a"
        with open(yol, kip, encoding="utf-8") as f:
            f.write("\n===== %s | sürüm %s | %s =====\n" % (dt.datetime.now().strftime("%d.%m.%Y %H:%M:%S"),
                                                            surum, platform.platform()))
            f.write("".join(traceback.format_exception(tur, hata, iz)))
        return yol
    except OSError:
        return None
