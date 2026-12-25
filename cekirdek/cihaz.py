# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# CİHAZ DOSYALARI  (spektrofotometrenin verdiği .csv)
# Her satır bir okuma:  Sample name | A484 | Concentration      ör. "X_TA_0.3ppm 4   0.23290   0.299"
#   - değer olarak Concentration alınır; absorbans kullanılmaz (bazı dosyalarda ondalığı kaymış: 185.510)
#   - derişim ve okuma no numune adından, çalışma (LOQ, TA, TÜ, GK) addan, tarih dosya adından anlaşılır:
#     ..._7_13_2026_1_32_31_PM.csv = 13.07.2026 (ay önce)
# Dosyaya hiçbir şey yazılmaz.
# ---------------------------------------------------------------------------
import datetime as dt
import os
import random
import re

ADLAR = {"loq": "LOQ", "ta": "TA1", "tu": "TÜ", "gk": "Geri kazanım"}


def _metin(ham):
    if ham[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return ham.decode("utf-16")
    for k in ("utf-8-sig", "cp1254"):
        try:
            return ham.decode(k)
        except UnicodeDecodeError:
            pass
    return ham.decode("latin-1")


def _sayi(t):
    t = t.strip().strip('"').replace(",", ".")
    return float(t) if re.fullmatch(r"-?\d+(\.\d+)?", t) else None


def dosya_tarihi(ad):
    """Dosya adındaki '_7_13_2026_1_32_31_PM' -> 13.07.2026; yoksa None"""
    m = re.search(r"_(\d{1,2})_(\d{1,2})_(\d{4})(?:_\d{1,2}){3}_?(?:AM|PM)?", ad, re.I)
    if not m:
        return None
    ay, gun, yil = (int(x) for x in m.groups())
    if ay > 12:
        ay, gun = gun, ay
    try:
        return dt.date(yil, ay, gun)
    except ValueError:
        return None


def derisim(ad):
    """Numune adındaki derişim: 'X_TA_0.3ppm 4' -> 0.3; yoksa None. Analist 'ppm'i 'pp' diye de yazabiliyor; 'ppb' ayrı birimdir, alınmaz."""
    d = re.search(r"(\d+(?:[.,]\d+)?)\s*(?:pp(?!b)|mg\s*/\s*l)", ad, re.I)
    return float(d.group(1).replace(",", ".")) if d else None


def numune_no(ad):
    """Numune adında '26/HS-001' gibi bir no geçiyorsa o; yoksa boş"""
    m = re.search(r"\d{2}/[^\W\d]{1,6}-\d+(?:-\d+)?", ad)
    return m.group(0) if m else ""


def _calisma(ad):
    """Numune ya da dosya adından: ('tu', 1) gibi; anlaşılmazsa (None, None)"""
    a = ad.replace("ü", "Ü").upper()
    if "LOQ" in a:
        return "loq", None
    m = re.search(r"T[ÜU]\s*_?(\d*)(?=[\s_]|$)", a)
    if m:
        return "tu", int(m.group(1)) if m.group(1) else None
    if re.search(r"GK\d*(?=[\s_]|$)", a):
        return "gk", None
    if re.search(r"TA\d*(?=[\s_]|$)", a):
        return "ta", None
    return None, None


def oku(yol):
    """{'dosya', 'tarih', 'tur', 'gun', 'okumalar': [{'ad','derisim','no','sonuc'}], 'atlanan': [ad, ...]}  Okunamazsa ValueError."""
    with open(yol, "rb") as f:
        satirlar = [s for s in _metin(f.read()).splitlines() if s.strip()]
    dosya = os.path.basename(yol)
    bas = next((i for i, s in enumerate(satirlar) if "concentration" in s.lower()), None)
    if bas is None:
        raise ValueError("%s cihaz dosyasına benzemiyor: 'Concentration' sütunu yok." % dosya)
    ayrac = next((a for a in ("\t", ";", ",") if a in satirlar[bas]), "\t")
    baslik = [h.strip().strip('"').lower() for h in satirlar[bas].split(ayrac)]
    ks = next(i for i, h in enumerate(baslik) if h.startswith("concentration"))
    out = {"dosya": dosya, "tarih": dosya_tarihi(dosya), "tur": None, "gun": None, "okumalar": [], "atlanan": []}
    for s in satirlar[bas + 1:]:
        h = s.split(ayrac)
        ad = h[0].strip().strip('"')
        v = _sayi(h[ks]) if ks < len(h) else None
        if v is None:
            out["atlanan"].append(ad)
            continue
        n = re.search(r"\s(\d+)\s*$", ad)
        out["okumalar"].append({"ad": ad, "derisim": derisim(ad), "no": int(n.group(1)) if n else None, "sonuc": v})
        if out["tur"] is None:
            out["tur"], out["gun"] = _calisma(ad)
    if out["tur"] is None:
        out["tur"], out["gun"] = _calisma(re.sub(r"_\d{1,2}_\d{1,2}_\d{4}.*$", "", os.path.splitext(dosya)[0]))
    if not out["okumalar"]:
        raise ValueError("%s içinde okunabilir sonuç yok." % dosya)
    return out


def seviye_sayilari(seviyeler):
    """['0,3 mg/l', '1 mg/l'] -> [0.3, 1.0]"""
    m = [re.match(r"\s*(\d+(?:[.,]\d+)?)", x) for x in seviyeler]
    return [float(x.group(1).replace(",", ".")) if x else None for x in m]


def derisim_esle(dosyalar, seviyeler):
    """Okumaları ekrandaki derişimlere dağıtır. seviyeler: ['0,3 mg/l', ...]
    Döner: ([[okuma, ...], ...] her derişim için dosyadaki sırayla, yeri bulunamayan okumalar)"""
    s = seviye_sayilari(seviyeler)
    out, yok = [[] for _ in s], []
    for d in dosyalar:
        for o in d["okumalar"]:
            i = next((i for i, x in enumerate(s) if x is not None and o["derisim"] is not None and abs(x - o["derisim"]) < 1e-9), None)
            if i is None:
                yok.append(o)
            else:
                out[i].append(o)
    return out, yok


# ---------------------------------------------------------------------------
# LOQ: eldeki ve yeni ölçümlerden satırları rastgele doldurma
# ---------------------------------------------------------------------------
def loq_dagit(havuz, satir_sayisi, baglar=(), koru=False, rastgele=random):
    """havuz: [{'x','tarih','kisa', ...}]. Ölçümlerden rastgele seçip satırlara tarih sırasıyla dizer.
    baglar: [(satır, satır, kişi de aynı mı)]  Excel'de formülle birbirine bağlı satırlar; olabildiğince aynı güne denk getirilir.
    koru:   ekranda duranlar ("ekranda": True) önce alınır; kişi çıkarırken kalanlar boşuna değişmesin diye.
    Olabildiğince çok satır dolar, herkesten en az bir ölçüm olur, kişi sayıları birbirine yakındır.
    Döner: satır sırasıyla kayıtlar (boş satırlar sonda, None) ya da None (herkese yer yok)."""
    if not havuz:
        return [None] * satir_sayisi
    gruplar = {}
    for i, k in enumerate(havuz):
        gruplar.setdefault((k["tarih"], k["kisa"]), []).append(i)
    sirali = sorted(gruplar, key=sira_anahtari)
    kisiler = {k for _t, k in gruplar}
    n = min(satir_sayisi, len(havuz))
    if len(kisiler) > n:
        return None
    en, en_puan = None, None
    for _ in range(3000):
        sayi = dict.fromkeys(sirali, 0)
        for k in kisiler:                                   # önce herkesten bir ölçüm
            sayi[rastgele.choice([g for g in sirali if g[1] == k])] += 1
        for _i in range(n - len(kisiler)):
            sayi[rastgele.choice([g for g in sirali if sayi[g] < len(gruplar[g])])] += 1
        dizi = [g for g in sirali for _i in range(sayi[g])] + [None] * (satir_sayisi - n)
        kopuk = sum(dizi[a] is not None and (dizi[b] is None or dizi[a][0] != dizi[b][0] or kisi and dizi[a] != dizi[b]) for a, b, kisi in baglar)
        say = {k: sum(m for g, m in sayi.items() if g[1] == k) for k in kisiler}
        puan = (kopuk, max(say.values()) - min(say.values()), rastgele.random())
        if en_puan is None or puan < en_puan:
            en, en_puan = sayi, puan
    out = []
    for g in sirali:
        x = rastgele.sample(gruplar[g], len(gruplar[g]))
        if koru:
            x.sort(key=lambda i: not havuz[i].get("ekranda"))
        out += [havuz[i] for i in sorted(x[:en[g]])]
    return out + [None] * (satir_sayisi - n)


def sira_anahtari(g):
    """(tarih, kişi) için sıra: önce eski tarih; tarihi olmayan sonda"""
    return g[0] is None, g[0] or dt.date.min, g[1] or ""
