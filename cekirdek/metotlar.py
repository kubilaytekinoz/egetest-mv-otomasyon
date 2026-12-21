# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# METOTLAR (AKM, Florür, Klorür ...)
# Her metot validasyonu kendi klasöründe saklanır:
#   AppData\Roaming\EgetestMV\metotlar\<metot-kodu>\
#       metot.json      -> adı, yüklenen dosyalar, şifreler, veri ekranları
#       mv__....xlsx    -> metot validasyon Excel'inin kopyası
#       kk__....xlsx    -> kalite kontrol kartının kopyası
#       word__....docx  -> Word raporunun kopyası
# Bir metot silinince sadece bu klasör silinir; kayıt klasöründeki dosyalarınız durur.
# ---------------------------------------------------------------------------
import datetime as dt
import json
import os
import re
import shutil
import unicodedata

from motor.xlsx_paket import XlsxPaket, sifre_coz

from .ayarlar import veri_klasoru

ROL_ADLARI = {"mv": "Metot validasyon Excel'i", "kk": "Kalite kontrol kartı", "word": "Word raporu"}


class SifreGerekli(Exception):
    """Dosya şifreli ve bilinen şifrelerle açılmadı -> arayüz kullanıcıya şifre sorar."""


def metotlar_klasoru():
    k = os.path.join(veri_klasoru(), "metotlar")
    os.makedirs(k, exist_ok=True)
    return k


def _kod_uret(ad):
    """'Florür (KMVÖ12)' -> 'florur-kmvo12'  (klasör adı olarak güvenli)"""
    t = unicodedata.normalize("NFKD", ad.replace("ı", "i").replace("İ", "I"))
    t = "".join(c for c in t if not unicodedata.combining(c)).lower()
    t = re.sub(r"[^a-z0-9]+", "-", t).strip("-") or "metot"
    kod, i = t, 2
    while os.path.exists(os.path.join(metotlar_klasoru(), kod)):
        kod, i = "%s-%d" % (t, i), i + 1
    return kod


class Metot:
    def __init__(self, kod):
        self.kod = kod
        self.klasor = os.path.join(metotlar_klasoru(), kod)
        self.json_yolu = os.path.join(self.klasor, "metot.json")
        self.yenile()

    def yenile(self):
        """metot.json'u diskten yeniden okur (başka yerde değiştiyse güncel hali gelsin)."""
        with open(self.json_yolu, encoding="utf-8") as f:
            self.veri = json.load(f)

    # --- temel bilgiler ----------------------------------------------------
    @property
    def ad(self):
        return self.veri.get("ad", self.kod)

    @property
    def ekranlar(self):
        """Bu metodun veri giriş ekranlarının tanımları (alanlar/*.json biçiminde)."""
        return self.veri.get("ekranlar") or []

    def kaydet(self):
        with open(self.json_yolu, "w", encoding="utf-8") as f:
            json.dump(self.veri, f, ensure_ascii=False, indent=2)

    def yeniden_adlandir(self, yeni_ad):
        self.veri["ad"] = yeni_ad.strip()
        self.kaydet()

    # --- dosyalar ----------------------------------------------------------
    def sablon_yolu(self, rol):
        s = (self.veri.get("sablonlar") or {}).get(rol)
        if not s:
            return None
        yol = os.path.join(self.klasor, s["dosya"])
        return yol if os.path.exists(yol) else None

    def sablon_bilgi(self, rol):
        return (self.veri.get("sablonlar") or {}).get(rol)

    def gorunen_ad(self, rol):
        """Dosyanın asıl adı (başındaki 'mv__' olmadan)."""
        s = self.sablon_bilgi(rol)
        return s["dosya"].split("__", 1)[-1] if s else None

    def sifre(self, rol):
        return (self.veri.get("sifreler") or {}).get(rol)

    def sablon_yukle(self, rol, kaynak_yol, sifre=None):
        """Seçilen dosyayı bu metodun klasörüne kopyalar. Bir kez yapılır."""
        ham = open(kaynak_yol, "rb").read()
        try:
            _, kullanilan = sifre_coz(ham, [s for s in (sifre, self.sifre(rol)) if s])
        except ValueError:
            raise SifreGerekli()

        # Bu metodun veri ekranları belli sayfaları istiyorsa, dosyada o sayfalar var mı?
        if rol in ("mv", "kk"):
            pk = XlsxPaket(kaynak_yol, [kullanilan] if kullanilan else None)
            gereken = {e["sayfa"] for e in self.ekranlar if e.get("dosya") == rol}
            eksik = gereken - set(pk.sayfalar)
            if eksik:
                raise ValueError("Bu dosyada şu sayfalar yok: %s. %s metodunun dosyası olduğundan emin olun."
                                 % (", ".join(sorted(eksik)), self.ad))

        eski = self.sablon_bilgi(rol)
        if eski and os.path.exists(os.path.join(self.klasor, eski["dosya"])):
            os.remove(os.path.join(self.klasor, eski["dosya"]))
        ad = "%s__%s" % (rol, os.path.basename(kaynak_yol))
        shutil.copy2(kaynak_yol, os.path.join(self.klasor, ad))
        self.veri.setdefault("sablonlar", {})[rol] = {
            "dosya": ad, "orijinal": kaynak_yol,
            "yuklenme": dt.datetime.now().strftime("%d.%m.%Y %H:%M")}
        if kullanilan:
            self.veri.setdefault("sifreler", {})[rol] = kullanilan
        self.kaydet()

    def sablon_kaldir(self, rol):
        s = self.sablon_bilgi(rol)
        if s and os.path.exists(os.path.join(self.klasor, s["dosya"])):
            os.remove(os.path.join(self.klasor, s["dosya"]))
        (self.veri.get("sablonlar") or {}).pop(rol, None)
        self.kaydet()


# ---------------------------------------------------------------------------
# Metot listesi
# ---------------------------------------------------------------------------
def metotlari_listele():
    """Kayıtlı tüm metotlar, eklenme sırasına göre."""
    out = []
    for kod in os.listdir(metotlar_klasoru()):
        if os.path.exists(os.path.join(metotlar_klasoru(), kod, "metot.json")):
            try:
                out.append(Metot(kod))
            except (OSError, ValueError):
                pass
    return sorted(out, key=lambda m: (m.veri.get("olusturma", ""), m.ad.lower()))


def metot_olustur(ad, ekranlar=None):
    kod = _kod_uret(ad)
    klasor = os.path.join(metotlar_klasoru(), kod)
    os.makedirs(klasor)
    veri = {"ad": ad.strip(), "olusturma": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "sablonlar": {}, "sifreler": {}, "ekranlar": ekranlar or []}
    with open(os.path.join(klasor, "metot.json"), "w", encoding="utf-8") as f:
        json.dump(veri, f, ensure_ascii=False, indent=2)
    return Metot(kod)


def metot_sil(metot):
    shutil.rmtree(metot.klasor, ignore_errors=True)


# ---------------------------------------------------------------------------
# Hazır tanımlar (alanlar klasörü) ve eski sürümden taşıma
# ---------------------------------------------------------------------------
def hazir_tanimlar(program_klasoru):
    """alanlar/*.json dosyaları: yeni metot oluştururken seçilebilen hazır veri ekranları."""
    k = os.path.join(program_klasoru, "alanlar")
    out = []
    for f in sorted(os.listdir(k)) if os.path.isdir(k) else []:
        if f.endswith(".json"):
            with open(os.path.join(k, f), encoding="utf-8") as fh:
                d = json.load(fh)
            out.append({"dosya": f, "ad": d.get("metot", f), "ekranlar": d.get("ekranlar", [])})
    return out


def eski_surumden_tasi(ayarlar, program_klasoru):
    """2.0.0 sürümünde şablonlar tek yerdeydi. Varsa onları 'AKM' metoduna taşır (bir kez)."""
    eski = ayarlar["sablonlar"] or {}
    if not eski or metotlari_listele():
        return
    tanim = next((t for t in hazir_tanimlar(program_klasoru) if "AKM" in t["ad"]), None)
    m = metot_olustur(tanim["ad"] if tanim else "AKM", tanim["ekranlar"] if tanim else [])
    eski_klasor = os.path.join(veri_klasoru(), "sablon")
    for rol, bilgi in eski.items():
        kaynak = os.path.join(eski_klasor, bilgi["dosya"])
        if os.path.exists(kaynak):
            shutil.copy2(kaynak, os.path.join(m.klasor, bilgi["dosya"]))
            m.veri["sablonlar"][rol] = bilgi
    m.veri["sifreler"] = dict(ayarlar["sifreler"] or {})
    m.kaydet()
    ayarlar["sablonlar"] = {}
