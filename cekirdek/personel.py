# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# PERSONEL
# Personel listesi Ayarlar'daki gibi bilgisayarda saklanır (ayarlar.json -> "personel").
# Excel'e adın kendisi değil, kısaltması yazılır:
#     Merve Akarı            -> MA
#     Mehmet Akif Kızılkaya  -> MAK
# ---------------------------------------------------------------------------

# Türkçe büyük harf: i -> İ, ı -> I  (Python'un upper() fonksiyonu 'i'yi 'I' yapar, yanlış olur)
_BUYUK = str.maketrans({"i": "İ", "ı": "I"})


def tr_buyuk(metin):
    return metin.translate(_BUYUK).upper()


_SIRA = {h: i for i, h in enumerate("ABCÇDEFGĞHIİJKLMNOÖPQRSŞTUÜVWXYZ")}


def tr_sira(metin):
    """Türk alfabesine göre sıralama anahtarı: Ç, C'den sonra; Ş, S'den sonra."""
    return [_SIRA.get(h, ord(h) + 100 if h.isalpha() else -200 + ord(h) % 100) for h in tr_buyuk(metin)]


def kisaltma_uret(ad_soyad):
    """Her kelimenin ilk harfi, büyük harfle: 'Mehmet Akif Kızılkaya' -> 'MAK'"""
    return "".join(tr_buyuk(k[0]) for k in ad_soyad.split() if k)


def personel_listesi(ayarlar):
    """[{'ad': 'Merve Akarı', 'kisa': 'MA'}, ...]  (ada göre sıralı)"""
    return sorted(ayarlar["personel"] or [], key=lambda p: tr_sira(p["ad"]))


def personel_ekle(ayarlar, ad, kisa=None):
    ad = " ".join(ad.split())
    if not ad:
        raise ValueError("Ad soyad boş olamaz.")
    kisa = (kisa or kisaltma_uret(ad)).strip()
    liste = list(ayarlar["personel"] or [])
    if any(tr_buyuk(p["ad"]) == tr_buyuk(ad) for p in liste):
        raise ValueError("%s zaten listede." % ad)
    if any(p["kisa"] == kisa for p in liste):
        raise ValueError("%s kısaltması başka birinde var. Kısaltmayı elle değiştirin." % kisa)
    liste.append({"ad": ad, "kisa": kisa})
    ayarlar["personel"] = liste


def personel_sil(ayarlar, kisa):
    ayarlar["personel"] = [p for p in (ayarlar["personel"] or []) if p["kisa"] != kisa]


def ad_bul(ayarlar, kisa):
    """Kısaltmadan adı bulur; listede yoksa None."""
    return next((p["ad"] for p in (ayarlar["personel"] or []) if p["kisa"] == kisa), None)
