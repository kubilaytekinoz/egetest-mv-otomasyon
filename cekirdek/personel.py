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


def kisaltma_uret(ad_soyad):
    """Her kelimenin ilk harfi, büyük harfle: 'Mehmet Akif Kızılkaya' -> 'MAK'"""
    return "".join(tr_buyuk(k[0]) for k in ad_soyad.split() if k)


def personel_listesi(ayarlar):
    """[{'ad': 'Merve Akarı', 'kisa': 'MA'}, ...]  (ada göre sıralı)"""
    return sorted(ayarlar["personel"] or [], key=lambda p: p["ad"].lower())


def personel_ekle(ayarlar, ad, kisa=None):
    ad = " ".join(ad.split())
    if not ad:
        raise ValueError("Ad soyad boş olamaz.")
    kisa = (kisa or kisaltma_uret(ad)).strip()
    liste = list(ayarlar["personel"] or [])
    if any(p["ad"].lower() == ad.lower() for p in liste):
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
