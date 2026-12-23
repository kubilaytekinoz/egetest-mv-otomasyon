# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# ORTAK METOT VALİDASYON EXCEL'İ
# MVÖ Excel'i bütün metotlarda aynıdır; bir kez yüklenir (Ayarlar), her metot onun TEMİZ bir kopyasıyla başlar:
#   - ölçümler, tarihler, tartımlar, LOQ'daki personel, cihaz değerleri boşaltılır (başka metodun verisi kalmasın)
#   - derişim başlıkları ve tartım tablosundaki metot adı yeni metoda göre yazılır (bunlar sadece yazıdır)
#   - formüllere, sınır değerlerine (7,3 ; 2,02 ...) ve biçime DOKUNULMAZ
# Ortak dosya:  AppData\Roaming\EgetestMV\ortak\<yüklenen dosya>
# Ortak dosyayı sonradan değiştirmek, daha önce başlanmış metotları etkilemez (her birinin kendi kopyası var).
# ---------------------------------------------------------------------------
import datetime as dt
import json
import os
import re

from openpyxl.utils import get_column_letter, column_index_from_string

from motor import yapi
from motor.excel_hesap import Hesaplayici
from motor.xlsx_paket import XlsxPaket, sifre_coz

from .ayarlar import veri_klasoru, program_klasoru
from .personel import tr_buyuk

STANDART_TANIM = "KMVO70_AKM.json"        # ortak Excel'in veri giriş ekranları (AKM'de hazırlandı, hepsinde aynı)
VARSAYILAN_DERISIM = [10, 50, 100]        # mg/L


def standart_ekranlar():
    with open(os.path.join(program_klasoru(), "alanlar", STANDART_TANIM), encoding="utf-8") as f:
        return json.load(f)["ekranlar"]


def eksik_sayfalar(paket):
    """Standart ekranların istediği, dosyada olmayan sayfalar."""
    return sorted({e["sayfa"] for e in standart_ekranlar() if e.get("dosya") == "mv"} - set(paket.sayfalar))


# ---------------------------------------------------------------------------
# Ortak dosyanın saklanması
# ---------------------------------------------------------------------------
def _klasor(rol):
    return os.path.join(veri_klasoru(), "ortak", *([] if rol == "mv" else [rol]))


def ortak_yolu(ayarlar, rol="mv"):
    """rol: 'mv' (metot validasyon Excel'i) ya da 'kk' (kalite kontrol kartı)"""
    b = ayarlar["ortak_" + rol]
    yol = os.path.join(_klasor(rol), b["dosya"]) if b else None
    return yol if yol and os.path.exists(yol) else None


def ortak_kaydet(ayarlar, kaynak_yol, sifre=None, orijinal=None, rol="mv"):
    """Seçilen Excel'i ortak dosya yapar. Şifreliyse ve şifre tutmuyorsa SifreGerekli."""
    from .metotlar import SifreGerekli
    with open(kaynak_yol, "rb") as f:
        ham = f.read()
    try:
        _, kullanilan = sifre_coz(ham, [sifre] if sifre else [])
    except ValueError:
        raise SifreGerekli()
    p = XlsxPaket(kaynak_yol, [kullanilan] if kullanilan else None)
    eksik = eksik_sayfalar(p) if rol == "mv" else [x for x in [_kart_tanimi()["sayfa"]] if not p.sayfa_var(x)]
    if eksik:
        raise ValueError("Bu dosyada şu sayfalar yok: %s. %s olduğundan emin olun." % (
            ", ".join(eksik), "Metot validasyon Excel'i" if rol == "mv" else "Kalite kontrol kartı"))
    klasor = _klasor(rol)
    os.makedirs(klasor, exist_ok=True)
    orijinal = orijinal or kaynak_yol
    ad = re.split(r"[\\/]", orijinal)[-1]
    gecici = os.path.join(klasor, "yukleniyor.tmp")
    with open(gecici, "wb") as f:
        f.write(ham)
    os.replace(gecici, os.path.join(klasor, ad))
    eski = (ayarlar["ortak_" + rol] or {}).get("dosya")
    ayarlar["ortak_" + rol] = {"dosya": ad, "orijinal": orijinal, "sifre": kullanilan,
                           "yuklenme": dt.datetime.now().strftime("%d.%m.%Y %H:%M")}
    if eski and eski != ad and os.path.exists(os.path.join(klasor, eski)):
        os.remove(os.path.join(klasor, eski))


def ortak_yoksa_benimse(ayarlar, metotlar):
    """Daha önce bir metoda yüklenmiş M.V. Excel'i varsa o ortak dosya olur; kullanıcıya yeniden yükletilmez."""
    for rol in ("mv", "kk"):
        if ortak_yolu(ayarlar, rol):
            continue
        for m in metotlar:
            yol = m.sablon_yolu(rol)
            if yol and m.veri.get("tanim") == STANDART_TANIM:
                try:
                    ortak_kaydet(ayarlar, yol, m.sifre(rol), m.sablon_bilgi(rol).get("orijinal"), rol)
                    break
                except Exception:
                    continue              # bu dosya uygun değil; sıradakine bak


def _kart_tanimi():
    return next(e for e in standart_ekranlar() if e["id"] == "kk")


def temiz_kart(kaynak, sifre, hedef, metot_adi, derisim):
    """Ortak kalite kontrol kartından yeni metodun boş kartını üretir. Formüller ve limit hesabı aynı kalır."""
    t = _kart_tanimi()
    p = XlsxPaket(kaynak, [sifre] if sifre else None)
    for r in range(t["ilk_satir"], t["son_satir"] + 1):
        for c in "BLM":
            p.yaz(t["sayfa"], "%s%d" % (c, r), None)
        p.yaz(t["sayfa"], "C%d" % r, derisim)
        if r - t["ilk_satir"] >= 21:           # ilk satırlardaki kısaltma açıklamaları (AUL: alt uyarı limiti ...) kalsın
            p.yaz(t["sayfa"], "N%d" % r, None)
    p.yaz(t["sayfa"], t["basliklar"]["deney"], metot_adi)
    for k in ("metod", "madde"):
        p.yaz(t["sayfa"], t["basliklar"][k], None)
    _onbellegi_yenile(p)
    p.kaydet(hedef)


# ---------------------------------------------------------------------------
# Yeni metot için temiz kopya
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


def derisim_basliklari(paket, tanim=None):
    """TA1'deki derişim başlıkları: ['10 mg/L', '50 mg/L', '100 mg/L']"""
    t = tanim or next(e for e in standart_ekranlar() if e.get("tur") == "matris")
    y = t["yapi"]
    g = yapi.gruplar(paket, t["sayfa"], y["baslik_satiri"], column_index_from_string(y["ilk_sutun"]), y["seviye_sayisi"])
    return [str(yapi.hucre_metni(paket, t["sayfa"], "%s%d" % (get_column_letter(k[0]), y["baslik_satiri"])) or "").strip() for k in g]


def derisimleri_yaz(paket, derisimler):
    """TA1, TÜ ve ANOVA sayfalarındaki derişim başlıklarını değiştirir. Başlıklar formüllerde kullanılmıyor."""
    esle = dict(zip(derisim_basliklari(paket), map(derisim_yazisi, derisimler)))
    h = Hesaplayici(paket.zip_bytes())
    for sayfa in ("TA1", "TÜ", "TA-ANOVA", "TÜ-ANOVA"):
        for _c, _r, ref, v in list(_hucreler(h, sayfa)):
            if isinstance(v, str) and esle.get(v.strip(), v) != v:
                paket.yaz(sayfa, ref, esle[v.strip()])


def temiz_kopya(kaynak, sifre, hedef, metot_adi, kategori, derisimler):
    """Ortak Excel'den yeni metodun şablonunu üretir ve 'hedef'e yazar."""
    p = XlsxPaket(kaynak, [sifre] if sifre else None)
    h = Hesaplayici(p.zip_bytes())
    sil = []
    e = {x["id"]: x for x in standart_ekranlar()}

    # LOQ: okunanlar, gerçek değer, tarih, personel (teyit satırlarıyla birlikte)
    t = e["loq"]
    for b in (t, t["secim"]):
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

    # TÜ: tarihler ve ölçümler; başlığın üstündeki tarih aralığı yazısı
    t = e["tu"]
    ort = yapi.metin_satiri(p, t["sayfa"], t["yapi"]["capa_sutunu"], t["yapi"]["capa"], t["ilk_satir"])
    for c, r, ref, v in _hucreler(h, t["sayfa"]):
        if c <= t["yapi"]["bant"][1] and ((_sayi(v) and t["ilk_satir"] <= r < ort)
                                          or (r < t["ilk_satir"] and isinstance(v, str) and re.search(r"\d\.\d{2}\.\d{4}", v))):
            sil.append((t["sayfa"], ref))

    # ANOVA sayfaları: ölçümlerin kopyası ve sonuçlar (program kaydederken yeniden yazar)
    for sayfa in (e["ta1"]["anova"]["sayfa"], e["tu"]["anova"]["sayfa"]):
        sil += [(sayfa, ref) for _c, _r, ref, v in _hucreler(h, sayfa) if _sayi(v)]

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

    # Yandaki filtre tartım tabloları: ilk ve son tartım silinir, metot adı yazılır
    for sayfa in ("TA1", "TÜ", "GERİ KAZANIM"):
        hepsi = list(_hucreler(h, sayfa))
        for c0, r0, _ref, v in hepsi:
            if isinstance(v, str) and v.strip().lower().startswith("ilk tartım"):
                sil += [(sayfa, ref) for c, r, ref, x in hepsi if _sayi(x) and r > r0 and c in (c0, c0 + 1)]
                yaz += [(sayfa, ref, metot_adi) for c, r, ref, x in hepsi if r == r0 - 1 and c == c0 and isinstance(x, str)]

    # Numune türü yazısı
    k = (kategori or "").strip()
    if k and k.lower() not in ("atıksu", "diğer"):
        yaz += [("BELİRSİZLİK", "A3", k), ("ÖRN.BELİRSİZLİK", "A3", k), ("GERİ KAZANIM", "A3", tr_buyuk(k))]

    for sayfa, ref in dict.fromkeys(sil):
        if not p.formul_mu(sayfa, ref):
            p.yaz(sayfa, ref, None)
    for sayfa, ref, v in yaz:
        p.yaz(sayfa, ref, v)
    derisimleri_yaz(p, derisimler)

    # Formül hücrelerinde eski metodun sonuçları görünmesin
    _onbellegi_yenile(p)
    p.kaydet(hedef)


def _onbellegi_yenile(p):
    h = Hesaplayici(p.zip_bytes())
    for sayfa, ref in h.formuller:
        try:
            p.onbellek_yaz(sayfa, ref, h.deger(sayfa, ref))
        except Exception:
            pass                      # Excel açınca zaten yeniden hesaplar
