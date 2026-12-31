# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# EXCEL DÜZENLERİ
# Her metodun M.V. Excel'i kendine özeldir. Programın bildiği düzenler alanlar/*.json dosyalarındadır;
# yüklenen Excel hangisine uyuyorsa metot o veri giriş ekranlarıyla açılır (duzen_bul).
# Yeni metot, istenirse yüklenen Excel'in ölçümleri boşaltılmış haliyle başlar (temiz_kopya, temiz_kart):
#   - ölçümler, tarihler, tartımlar, LOQ'daki personel, cihaz değerleri ve analistlerin kısaltmaları silinir
#   - formüllere, sınır değerlerine (7,3 ; 2,02 ...) ve biçime DOKUNULMAZ
# ---------------------------------------------------------------------------
import json
import os
import re

from openpyxl.utils import get_column_letter, column_index_from_string

from motor import yapi
from motor.excel_hesap import Hesaplayici
from motor.xlsx_paket import XlsxPaket

from .ayarlar import program_klasoru

STANDART_TANIM = "KMVO70_AKM.json"        # AKM'nin düzeni
VARSAYILAN_DERISIM = [10, 50, 100]        # mg/L


def standart_ekranlar():
    with open(os.path.join(program_klasoru(), "alanlar", STANDART_TANIM), encoding="utf-8") as f:
        return json.load(f)["ekranlar"]


def tanim_dosyalari():
    k = os.path.join(program_klasoru(), "alanlar")
    return sorted(x for x in os.listdir(k) if x.endswith(".json"))


def tanim_oku(tanim):
    with open(os.path.join(program_klasoru(), "alanlar", tanim), encoding="utf-8") as f:
        return json.load(f)


def _uymayan(paket, h, tanim):
    """Düzene uymayan sayfalar. Sayfa adı yetmez: programın okuduğu sonuç hücreleri formül, aradığı satırlar yerinde olmalı."""
    out, ekranlar = [], tanim.get("ekranlar", [])
    for s, sutun, yazi in (tanim.get("imza") or {}).get("yazilar", []):      # ekranı olmayan sayfalar da tanıdık mı?
        if s not in out and (not paket.sayfa_var(s) or yapi.metin_satiri(paket, s, sutun, yazi) is None):
            out.append(s)
    for e in ekranlar:
        s = e.get("sayfa")
        if e.get("dosya") != "mv" or not s or s in out:
            continue
        if not paket.sayfa_var(s):
            out.append(s)
            continue
        y = e.get("yapi") or {}
        if y.get("capa") and yapi.metin_satiri(paket, s, y["capa_sutunu"], y["capa"], e.get("ilk_satir", 1)) is None:
            out.append(s)
            continue
        if any(r.get("hucre") and "ofset" not in r and paket.sayfa_var(r.get("sayfa", s))
               and (r.get("sayfa", s), r["hucre"]) not in h.formuller for r in e.get("sonuclar", [])):
            out.append(s)
    return out


def duzen_bul(paket):
    """(tanım dosyası, []) ya da hiçbirine uymuyorsa (None, en yakın düzene göre uymayan sayfalar)"""
    h, en_yakin = Hesaplayici(paket), None
    for t in tanim_dosyalari():
        x = _uymayan(paket, h, tanim_oku(t))
        if not x:
            return t, []
        en_yakin = x if en_yakin is None or len(x) < len(en_yakin) else en_yakin
    return None, en_yakin or []


def _kart_tanimi():
    return next(e for e in standart_ekranlar() if e["id"] == "kk")


def temiz_kart(kaynak, sifre, hedef, tanim=None):
    """Yüklenen kalite kontrol kartının boşaltılmış halini üretir. Formüller ve limit hesabı aynı kalır."""
    t = next((e for e in (tanim or {}).get("ekranlar", []) if e["id"] == "kk"), None) or _kart_tanimi()
    p = XlsxPaket(kaynak, [sifre] if sifre else None)
    for r in range(t["ilk_satir"], t["son_satir"] + 1):
        for c in "BLM":
            p.yaz(t["sayfa"], "%s%d" % (c, r), None)
        if r - t["ilk_satir"] >= 21:           # ilk satırlardaki kısaltma açıklamaları (AUL: alt uyarı limiti ...) kalsın
            p.yaz(t["sayfa"], "N%d" % r, None)
    # son revizyonda eklenen kişinin kalın-italik işareti yeni karta geçmesin: ilk 21 satır 2. satır gibi görünür
    yapi.stil_yaz(p, t["sayfa"], {"%s%d" % (c, r): yapi.stil_oku(p, t["sayfa"], "%s%d" % (c, t["ilk_satir"] + 1))
                                  for c in "BLM" for r in range(t["ilk_satir"] + 2, t["ilk_satir"] + 21)})
    _onbellegi_yenile(p)
    p.kaydet(hedef)


# ---------------------------------------------------------------------------
# Ölçümleri boşaltılmış kopya
# ---------------------------------------------------------------------------
def derisim_yazisi(x):
    """0.5 -> '0,5 mg/L' (şablondaki '10 mg/L' ile aynı yazım)"""
    return ("%.6f" % x).rstrip("0").rstrip(".").replace(".", ",") + " mg/L"


def _hucreler(h, sayfa):
    """Sayfadaki sabitler: (sütun no, satır, adres, değer)"""
    for (s, ref), v in h.sabitler.items():
        if s == sayfa and v is not None:
            m = re.match(r"([A-Z]+)(\d+)$", ref)
            yield column_index_from_string(m.group(1)), int(m.group(2)), ref, v


def _aralik(a):
    m = re.match(r"([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$", a)
    c1, r1 = column_index_from_string(m.group(1)), int(m.group(2))
    c2, r2 = (column_index_from_string(m.group(3)), int(m.group(4))) if m.group(3) else (c1, r1)
    return ["%s%d" % (get_column_letter(c), r) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]


def _sayi(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


# ---------------------------------------------------------------------------
# Onaylı formül düzeltmeleri: JSON'daki 'duzeltmeler'. Sadece programın kopyasında yapılır, asıl Excel'e dokunulmaz.
# Buraya kullanıcının açıkça onaylamadığı hiçbir formül eklenmez.
# ---------------------------------------------------------------------------
def duzelt(p, tanim):
    """Düzeltilen hücreleri döner. Zaten doğruysa hiçbir şey yapmaz."""
    out = []
    for d in tanim.get("duzeltmeler", []):
        s = d["sayfa"]
        if not p.sayfa_var(s):
            continue
        if d["tur"] == "yazim":                        # formüldeki yazım hatası: 'desen' bulunursa 'yeni' ile değişir
            yapi.paylasimli_formulleri_ac(p, s)
            for (syf, ref), f in Hesaplayici(p).formuller.items():
                yeni = re.sub(d["desen"], d["yeni"], f) if syf == s else f
                if yeni != f:
                    p.formul_yaz(s, ref, yeni)
                    out.append((s, ref))
            continue
        if d["tur"] == "satir_kopyala":                # sabit satır başka sabit satırla aynı olmalı (sadece üstü formüllü sütunlar; yandaki tablolar değil)
            h = Hesaplayici(p)
            for (syf, ref), v in list(h.sabitler.items()):
                m = re.match(r"([A-Z]+)%d$" % d["kaynak_satir"], ref)
                hedef = "%s%d" % (m.group(1), d["hedef_satir"]) if m else None
                if m and syf == s and p.formul_mu(s, "%s%d" % (m.group(1), d["kaynak_satir"] - 1)) and _sayi(v) and _sayi(h.sabitler.get((s, hedef))) and h.sabitler[(s, hedef)] != v:
                    p.yaz(s, hedef, v)
                    out.append((s, hedef))
            continue
        ort = yapi.metin_satiri(p, s, d["capa"][0], d["capa"][1], d["ilk"])
        if ort is None:
            continue
        h = None
        for c in d["sutunlar"]:
            for of in d["ofsetler"]:
                ref = "%s%d" % (c, ort + of)
                if d["tur"] == "aralik_sonu":          # =AVERAGE(D6:D63) -> =AVERAGE(D6:D26): son ölçüm satırında bitsin
                    if h is None:
                        yapi.paylasimli_formulleri_ac(p, s)
                        h = Hesaplayici(p)
                    m = re.match(r"=([A-Z.]+)\(%s%d:%s(\d+)\)$" % (c, d["ilk"], c), h.formuller.get((s, ref), ""))
                    if m and int(m.group(2)) >= ort:
                        p.formul_yaz(s, ref, "%s(%s%d:%s%d)" % (m.group(1), c, d["ilk"], c, ort - 1))
                        out.append((s, ref))
                elif d["tur"] == "toplam" and not p.formul_mu(s, ref):      # elle yazılmış 0,203 -> =SUM(D50:F50)
                    r = ort + d["toplanan_ofset"]
                    p.formul_yaz(s, ref, "SUM(%s%d:%s%d)" % (d["aralik"][0], r, d["aralik"][1], r))
                    out.append((s, ref))
    return out


def _paketin_tanimi(paket):
    return tanim_oku(duzen_bul(paket)[0] or STANDART_TANIM)


def derisim_basliklari(paket, tanim=None):
    """TA1'deki derişim başlıkları: ['10 mg/L', '50 mg/L', '100 mg/L']"""
    t = next(e for e in (tanim or _paketin_tanimi(paket))["ekranlar"] if e.get("tur") == "matris")
    y = t["yapi"]
    g = yapi.gruplar(paket, t["sayfa"], y["baslik_satiri"], column_index_from_string(y["ilk_sutun"]), y["seviye_sayisi"])
    return [str(yapi.hucre_metni(paket, t["sayfa"], "%s%d" % (get_column_letter(k[0]), y["baslik_satiri"])) or "").strip() for k in g]


def derisimleri_oku(paket, tanim=None):
    """Başlıklardaki derişimler: [10.0, 50.0, 100.0]; okunamazsa None"""
    d = [re.match(r"\s*(\d+(?:[.,]\d+)?)\s*mg/l", b, re.I) for b in derisim_basliklari(paket, tanim)]
    return [float(m.group(1).replace(",", ".")) for m in d] if len(d) == 3 and all(d) else None


def derisimleri_yaz(paket, derisimler, tanim=None):
    """TA1, TÜ ve ANOVA sayfalarındaki derişim başlıklarını değiştirir. Başlıklar formüllerde kullanılmıyor."""
    tanim = tanim or _paketin_tanimi(paket)
    esle, sayi = {}, dict(zip(derisimleri_oku(paket, tanim) or [], derisimler))
    for eski, d in zip(derisim_basliklari(paket, tanim), derisimler):       # 'mg/l' yazan dosyada yine 'mg/l' yazılır
        esle[eski] = derisim_yazisi(d).replace("mg/L", "mg/l" if "mg/l" in eski else "mg/L")
    h = Hesaplayici(paket)
    for sayfa in tanim.get("derisim_sayfalari", ["TA1", "TÜ", "TA-ANOVA", "TÜ-ANOVA"]):
        for _c, _r, ref, v in list(_hucreler(h, sayfa)):
            if tanim.get("otomatik"):          # yazım sayfadan sayfaya değişebiliyor ('0,1mg/l', '0,1 mg/l NO3-N'): sadece sayı değişir
                m = re.match(r"(\s*)(\d+(?:[.,]\d+)?)(\s*mg/l.*)$", v, re.I | re.S) if isinstance(v, str) else None
                d = sayi.get(float(m.group(2).replace(",", "."))) if m else None
                if d is not None:
                    paket.yaz(sayfa, ref, m.group(1) + derisim_yazisi(d).split()[0] + m.group(3))
            elif isinstance(v, str) and esle.get(v.strip(), v) != v:
                paket.yaz(sayfa, ref, esle[v.strip()])


def analistleri_bosalt(p, ekranlar):
    """Şablondaki analist kısaltmalarını (ST, MA, RA ...) siler; metotta sadece programdan eklenenler görünsün.
    Hücrelerin biçimi ilk analistinki gibi olur: son revizyonda eklenen kişinin kalın-italik işareti yeni metoda geçmesin."""
    e = {x["id"]: x for x in ekranlar}
    harf = get_column_letter

    def ayni_bicim(sayfa, esler):              # {hedef hücre: örnek hücre}
        yapi.stil_yaz(p, sayfa, {h: yapi.stil_oku(p, sayfa, o) for h, o in esler.items()})

    # TA1 ve ANOVA sayfaları: her derişimin altında yan yana sütunlar
    for sayfa, satir, baslik, ilk in [
            (e["ta1"]["sayfa"], e["ta1"]["analist"]["satir"], e["ta1"]["yapi"]["baslik_satiri"], e["ta1"]["yapi"]["ilk_sutun"])] + [
            (a["sayfa"], a["analist_satiri"], a["baslik_satiri"], a["ilk_sutun"])
            for a in [e[x]["anova"] for x in ("ta1", "tu") if x in e] + e["ta1"].get("kopyalar", [])]:
        for g in yapi.gruplar(p, sayfa, baslik, column_index_from_string(ilk), 3):
            ayni_bicim(sayfa, {"%s%d" % (harf(c), satir): "%s%d" % (harf(g[0]), satir) for c in g})
            for c in g:
                p.yaz(sayfa, "%s%d" % (harf(c), satir), None)

    if "tu" not in e:
        return
    # TÜ: analistler alt alta, her satırda kısaltma
    t = e["tu"]
    s, ilk = t["sayfa"], t["ilk_satir"]
    ort = yapi.metin_satiri(p, s, t["yapi"]["capa_sutunu"], t["yapi"]["capa"], ilk)
    ad = [str(yapi.hucre_metni(p, s, "A%d" % r) or "").strip() for r in range(ilk, ort)]
    gun = ad.count(ad[0]) if ad and ad[0] else 0
    if gun and len(ad) % gun == 0:
        ayni_bicim(s, {"%s%d" % (c, r): "%s%d" % (c, ilk + (r - ilk) % gun) for c in "AB" for r in range(ilk + gun, ort)})
    for r in range(ilk, ort):
        p.yaz(s, "A%d" % r, None)

    # Geri kazanım: analist başına birleştirilmiş blok
    t = e["geri_kazanim"]
    s, ilk = t["sayfa"], t["ilk_satir"]
    ort = yapi.metin_satiri(p, s, t["yapi"]["capa_sutunu"], t["yapi"]["capa"], ilk)
    bloklar = yapi.dikey_birlesimler(p, s, 2, ilk, ort - 1)
    if bloklar and bloklar[0][0] == ilk:
        boy = bloklar[0][1] - ilk + 1
        if all(b - a + 1 == boy for a, b in bloklar):
            ayni_bicim(s, {"%s%d" % (c, a + i): "%s%d" % (c, ilk + i) for a, _b in bloklar[1:] for i in range(boy) for c in "BCDEFGH"})
    for r in range(ilk, ort):
        p.yaz(s, "B%d" % r, None)


def temiz_kopya(kaynak, sifre, hedef, tanim=None):
    """Yüklenen M.V. Excel'inin ölçümleri ve analistleri boşaltılmış halini 'hedef'e yazar."""
    p = XlsxPaket(kaynak, [sifre] if sifre else None)
    h = Hesaplayici(p)
    sil, yaz = [], []
    tanim = tanim or _paketin_tanimi(p)
    # 'bosalt' listesi olan düzenlerde LOQ ve TA1 dışındaki sayfalar o listeden, AKM'de kendi kurallarından boşaltılır
    ekranlar = [x for x in tanim["ekranlar"] if "bosalt" not in tanim or x["id"] in ("loq", "ta1")]
    e = {x["id"]: x for x in ekranlar}

    # LOQ: okunanlar, gerçek değer, tarih, personel (teyit satırlarıyla birlikte)
    t = e["loq"]
    for b in [t] + ([t["secim"]] if "secim" in t else []):
        for s in b["sutunlar"]:
            if s.get("tur") in ("giris", "tarih", "personel", "secim", "secim_tarih", "secim_personel"):
                sil += [(t["sayfa"], "%s%d" % (s["sutun"], r)) for r in range(b["ilk_satir"], b["son_satir"] + 1)]
    sil += [(t["sayfa"], x) for b in t["bilgiler"] for a in b.get("hucreler", []) for x in _aralik(a)]

    # TA1: ölçüm bloğundaki bütün sayılar (ölçümler + tarihler)
    t = e["ta1"]
    g = yapi.gruplar(p, t["sayfa"], t["yapi"]["baslik_satiri"], column_index_from_string(t["yapi"]["ilk_sutun"]),
                     t["yapi"]["seviye_sayisi"])
    sil += [(t["sayfa"], ref) for c, r, ref, v in _hucreler(h, t["sayfa"])
            if _sayi(v) and r <= t["son_satir"] and c <= g[-1][-1]]
    sil += [(t["sayfa"], t["tarih"]["hucre"]), (t["anova"]["sayfa"], t["anova"]["tarih"])]
    sil += [(t["anova"]["sayfa"], ref) for _c, _r, ref, v in _hucreler(h, t["anova"]["sayfa"]) if _sayi(v)]
    if "tu" in e:
        yaz = _akm_bosaltilacaklar(p, h, e, sil)
    sil += _tanimdan_bosaltilacaklar(p, h, tanim.get("bosalt", []))

    for sayfa, ref in dict.fromkeys(sil):
        if not p.formul_mu(sayfa, ref):
            p.yaz(sayfa, ref, None)
    for sayfa, ref, v in yaz:
        p.yaz(sayfa, ref, v)
    analistleri_bosalt(p, ekranlar)

    # Formül hücrelerinde eski metodun sonuçları görünmesin
    _onbellegi_yenile(p)
    p.kaydet(hedef)


def _tanimdan_bosaltilacaklar(p, h, bolumler):
    """JSON'daki 'bosalt' listesi: programda henüz ekranı olmayan sayfaların ölçümleri"""
    out = []
    for b in bolumler:
        son = b.get("son", 400)
        if b.get("son_yazi"):
            son = yapi.metin_satiri(p, b["sayfa"], b["son_yazi"][0], b["son_yazi"][1], b["ilk"]) - 1
        out += [(b["sayfa"], ref) for c, r, ref, v in _hucreler(h, b["sayfa"])
                if b["ilk"] <= r <= son and get_column_letter(c) in b.get("sutunlar", get_column_letter(c))
                and (_sayi(v) or not b.get("sadece_sayi")) and v != b.get("kalsin", "")]
    return out


def _akm_bosaltilacaklar(p, h, e, sil):
    """AKM düzenindeki diğer sayfalar. 'sil' listesine ekler; yerine yazılacakları döner."""

    # TÜ: tarihler ve ölçümler; başlığın üstündeki tarih aralığı yazısı
    t = e["tu"]
    ort = yapi.metin_satiri(p, t["sayfa"], t["yapi"]["capa_sutunu"], t["yapi"]["capa"], t["ilk_satir"])
    for c, r, ref, v in _hucreler(h, t["sayfa"]):
        if c <= t["yapi"]["bant"][1] and ((_sayi(v) and t["ilk_satir"] <= r < ort)
                                          or (r < t["ilk_satir"] and isinstance(v, str) and re.search(r"\d\.\d{2}\.\d{4}", v))):
            sil.append((t["sayfa"], ref))

    # TÜ-ANOVA: ölçümlerin kopyası ve sonuçlar (program kaydederken yeniden yazar)
    sil += [(e["tu"]["anova"]["sayfa"], ref) for _c, _r, ref, v in _hucreler(h, e["tu"]["anova"]["sayfa"]) if _sayi(v)]

    # Geri kazanım: tarih, numune, spike, okunan; 'RA/09.03.2026' -> 'RA'
    t, yaz = e["geri_kazanim"], []
    ort = yapi.metin_satiri(p, t["sayfa"], t["yapi"]["capa_sutunu"], t["yapi"]["capa"], t["ilk_satir"])
    sil.append((t["sayfa"], t["tarih"]["hucre"]))
    sil += [(t["sayfa"], "%s%d" % (c, r)) for r in range(t["ilk_satir"], ort) for c in "DEFG"]
    for c, r, ref, v in _hucreler(h, t["sayfa"]):
        if c == 2 and t["ilk_satir"] <= r < ort and isinstance(v, str) and "/" in v:
            yaz.append((t["sayfa"], ref, v.split("/")[0].strip()))

    # Cihazlar: değer ve sapma (metoda göre değişir, sertifikadan girilir)
    t = e["hacim"]
    sil += [(t["sayfa"], "%s%d" % (s["sutun"], r)) for s in t["sutunlar"] if s["tur"] == "giris"
            for r in range(t["ilk_satir"], t["son_satir"] + 1)]

    # Örnekleme: metot (D) dışındaki her şey
    t = e["ornekleme"]
    ort = yapi.metin_satiri(p, t["sayfa"], t["yapi"]["capa_sutunu"], t["yapi"]["capa"], t["ilk_satir"])
    sil.append((t["sayfa"], t["analist_hucresi"]))
    sil += [(t["sayfa"], "%s%d" % (c, r)) for r in range(t["ilk_satir"], ort) for c in "ABCEFGHI"]

    # Yandaki filtre tartım tabloları: ilk ve son tartım silinir
    for sayfa in ("TA1", "TÜ", "GERİ KAZANIM"):
        hepsi = list(_hucreler(h, sayfa))
        for c0, r0, _ref, v in hepsi:
            if isinstance(v, str) and v.strip().lower().startswith("ilk tartım"):
                sil += [(sayfa, ref) for c, r, ref, x in hepsi if _sayi(x) and r > r0 and c in (c0, c0 + 1)]
    return yaz


def _onbellegi_yenile(p):
    h = Hesaplayici(p)
    for sayfa, ref in h.formuller:
        try:
            p.onbellek_yaz(sayfa, ref, h.deger(sayfa, ref))
        except Exception:
            pass                      # Excel açınca zaten yeniden hesaplar
