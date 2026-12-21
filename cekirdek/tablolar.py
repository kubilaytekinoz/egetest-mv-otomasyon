# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# İSTATİSTİK TABLOLARI
# Excel'de görsel olarak duran tablolar (ör. t testi tablosu) burada veri olarak tutulur:
#   veriler/t_tablosu.json
# Excel'de elle bakılıp yazılan değerler (ör. 'loq doğrulaması'!C2 = 2,776) program
# tarafından bu tablodan bulunup aynı hücreye yazılır.
# ---------------------------------------------------------------------------
import json
import os

from .ayarlar import program_klasoru

_ONBELLEK = {}


def tablo(ad):
    """veriler/<ad>.json dosyasını okur (bir kez okunur, sonra hafızadan gelir)."""
    if ad not in _ONBELLEK:
        with open(os.path.join(program_klasoru(), "veriler", ad + ".json"), encoding="utf-8") as f:
            _ONBELLEK[ad] = json.load(f)
    return _ONBELLEK[ad]


def tablo_degeri(ad, satir, sutun):
    """Tablodan bir değer: tablo_degeri('t_tablosu', 4, '97.5%') -> 2.776
    Tabloda olmayan satır/sütun istenirse None döner."""
    return tablo(ad)["degerler"].get(str(satir), {}).get(sutun)


def tablo_satirlari(ad):
    """Tablodaki satır numaraları (ör. t tablosu için serbestlik dereceleri 1..21)."""
    return sorted(int(k) for k in tablo(ad)["degerler"])
