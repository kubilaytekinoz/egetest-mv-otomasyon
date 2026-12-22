# -*- coding: utf-8 -*-
"""
Excel 'Veri Çözümleme > Anova: Tek Etken' aracının çıktısını üretir.
(Excel'de bu tablolar formül değil, aracın yapıştırdığı sabit sayılardır.)
Ek kütüphane gerektirmez.
"""
# ---------------------------------------------------------------------------
# NE İŞE YARAR?
# Excel'deki TA-ANOVA ve TÜ-ANOVA sayfalarındaki tablolar formül DEĞİL;
# 'Veri > Veri Çözümleme > Anova: Tek Etken' aracının yapıştırdığı sabit sayılar.
# Veri değişince kendiliğinden güncellenmezler. Bu dosya aynı hesabı yapar
# ve sonuçları aynı hücrelere yazmamızı sağlar.
# Test: Excel'in çıktısıyla birebir aynı (F=0,3294 / p=0,7236 / F ölçütü=3,5546).
# ---------------------------------------------------------------------------
import math


# Aşağıdaki iki fonksiyon F dağılımının matematiği (p değeri için). Değiştirmeye gerek yok.
def _betacf(a, b, x):
    MAXIT, EPS, FPMIN = 300, 3e-16, 1e-300
    qab, qap, qam = a + b, a + 1.0, a - 1.0
    c, d = 1.0, 1.0 - qab * x / qap
    if abs(d) < FPMIN:
        d = FPMIN
    d = 1.0 / d
    h = d
    for m in range(1, MAXIT + 1):
        m2 = 2 * m
        aa = m * (b - m) * x / ((qam + m2) * (a + m2))
        d = 1.0 + aa * d
        if abs(d) < FPMIN:
            d = FPMIN
        c = 1.0 + aa / c
        if abs(c) < FPMIN:
            c = FPMIN
        d = 1.0 / d
        h *= d * c
        aa = -(a + m) * (qab + m) * x / ((a + m2) * (qap + m2))
        d = 1.0 + aa * d
        if abs(d) < FPMIN:
            d = FPMIN
        c = 1.0 + aa / c
        if abs(c) < FPMIN:
            c = FPMIN
        d = 1.0 / d
        de = d * c
        h *= de
        if abs(de - 1.0) < EPS:
            break
    return h


def betai(a, b, x):
    if x <= 0:
        return 0.0
    if x >= 1:
        return 1.0
    lbt = math.lgamma(a + b) - math.lgamma(a) - math.lgamma(b) + a * math.log(x) + b * math.log(1 - x)
    bt = math.exp(lbt)
    if x < (a + 1) / (a + b + 2):
        return bt * _betacf(a, b, x) / a
    return 1.0 - bt * _betacf(b, a, 1 - x) / b


# p değeri: Excel'deki F.DAĞ.SAĞK fonksiyonu
def f_sag_kuyruk(F, d1, d2):
    """F.DIST.RT"""
    if F <= 0:
        return 1.0
    x = d2 / (d2 + d1 * F)
    return betai(d2 / 2.0, d1 / 2.0, x)


# F ölçütü: Excel'deki F.TERS.SAĞK(0,05; ...) fonksiyonu
def f_kritik(alfa, d1, d2):
    """F.INV.RT"""
    lo, hi = 0.0, 1.0
    while f_sag_kuyruk(hi, d1, d2) > alfa:
        hi *= 2
    for _ in range(200):
        mid = (lo + hi) / 2
        if f_sag_kuyruk(mid, d1, d2) > alfa:
            lo = mid
        else:
            hi = mid
    return (lo + hi) / 2


# ASIL HESAP. gruplar = her personelin ölçümleri, ör:
#    [[10.4, 10.6, ...],   # ST
#     [10.3,  9.8, ...],   # MA
#     [10.45, 10.85, ...]] # RA
# Sonuç: Excel tablosundaki her sayı (Say, Toplam, Ortalama, Varyans, SS, df, MS, F, P, F ölçütü).
# F < F ölçütü ise personeller arasında anlamlı fark yok -> UYGUN.
def tek_etken(gruplar, alfa=0.05):
    """gruplar: [[x,...], ...]  -> dict (Excel çıktısındaki tüm sayılar)"""
    ozet = []
    tum = []
    for g in gruplar:
        n = len(g)
        top = sum(g)
        ort = top / n
        var = sum((x - ort) ** 2 for x in g) / (n - 1)
        ozet.append({"say": n, "toplam": top, "ortalama": ort, "varyans": var})
        tum.extend(g)
    genel = sum(tum) / len(tum)
    ss_ara = sum(o["say"] * (o["ortalama"] - genel) ** 2 for o in ozet)
    ss_ic = sum(sum((x - o["ortalama"]) ** 2 for x in g) for g, o in zip(gruplar, ozet))
    df_ara = len(gruplar) - 1
    df_ic = len(tum) - len(gruplar)
    ms_ara = ss_ara / df_ara
    ms_ic = ss_ic / df_ic
    F = ms_ara / ms_ic if ms_ic else float("inf")
    return {
        "ozet": ozet,
        "ss_ara": ss_ara, "df_ara": df_ara, "ms_ara": ms_ara,
        "F": F, "p": f_sag_kuyruk(F, df_ara, df_ic), "F_kritik": f_kritik(alfa, df_ara, df_ic),
        "ss_ic": ss_ic, "df_ic": df_ic, "ms_ic": ms_ic,
        "ss_top": ss_ara + ss_ic, "df_top": df_ara + df_ic,
    }


def grubbs_siniri(n, alfa=0.05):
    """Grubbs tablo değeri: G(0.05, n), iki yönlü. TÜ sayfasındaki K:M tablosuyla aynı değerleri verir
    (n=7 -> 2,020; n=14 -> 2,507; n=21 -> 2,734) ama n için üst sınır yoktur."""
    if n < 3:
        return None
    t2 = f_kritik(alfa / n, 1, n - 2)        # t^2 (iki yönlü alfa/n) = F(1, n-2)
    return (n - 1) / math.sqrt(n) * math.sqrt(t2 / (n - 2 + t2))
