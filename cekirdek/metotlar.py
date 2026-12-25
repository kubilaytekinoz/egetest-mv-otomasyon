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

from . import ortak
from .ayarlar import veri_klasoru, program_klasoru, json_yaz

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
    def kategori(self):
        """Sol menüdeki grup: Atıksu, Emisyon, Su ... (verilmemişse 'Diğer')"""
        return (self.veri.get("kategori") or "").strip() or "Diğer"

    def kategori_degistir(self, kategori):
        self.veri["kategori"] = kategori.strip()
        self.kaydet()

    @property
    def ekranlar(self):
        """Bu metodun veri giriş ekranlarının tanımları.
        Metot programdaki hazır bir tanıma bağlıysa (alanlar/*.json) her seferinde oradan okunur;
        böylece programa yeni ekran eklendiğinde (git pull) mevcut metotlara da gelir."""
        t = self.veri.get("tanim")
        if t:
            yol = os.path.join(program_klasoru(), "alanlar", t)
            if os.path.exists(yol):
                with open(yol, encoding="utf-8") as f:
                    return self._derisim_yazilari(json.load(f).get("ekranlar", []))
        return self.veri.get("ekranlar") or []

    def _derisim_yazilari(self, ekranlar):
        """Paneldeki '50 mg/L' gibi notlar bu metodun derişimleriyle yazılsın."""
        d = self.veri.get("derisimler")
        if not d or d == ortak.VARSAYILAN_DERISIM:
            return ekranlar
        yeni = {"10 ve 50 mg/L": "%s ve %s" % (ortak.derisim_yazisi(d[0]).replace(" mg/L", ""), ortak.derisim_yazisi(d[1])),
                "100 mg/L": ortak.derisim_yazisi(d[2]), "50 mg/L": ortak.derisim_yazisi(d[1])}
        for e in ekranlar:
            for s in e.get("sonuclar", []):
                for k in ("ad", "aciklama"):
                    if isinstance(s.get(k), str):
                        s[k] = re.sub(r"10 ve 50 mg/L|\b100 mg/L|\b50 mg/L", lambda m: yeni[m.group(0)], s[k])
        return ekranlar

    def kaydet(self):
        json_yaz(self.json_yolu, self.veri)

    def yeniden_adlandir(self, yeni_ad):
        """Adı değiştirir. Ortak Excel'den gelen dosyaların adında metot adı geçtiği için onlar da değişir;
        kayıt klasöründeki dosyalar için [(rol, eski ad, yeni ad)] döner."""
        ciftler = []
        self.veri["ad"] = yeni_ad.strip()
        for rol in ("mv", "kk"):
            s = self.sablon_bilgi(rol)
            if not s or not s.get("ortak"):
                continue
            eski, yeni = s["dosya"], "%s__%s" % (rol, self._ortak_dosya_adi(rol))
            if eski != yeni:
                ciftler.append((rol, self.kayit_adi(rol), self._ortak_dosya_adi(rol)))
                if os.path.exists(os.path.join(self.klasor, eski)):
                    os.replace(os.path.join(self.klasor, eski), os.path.join(self.klasor, yeni))
                s["dosya"] = yeni
        self.kaydet()
        return ciftler

    # --- ortak Excel'ler ---------------------------------------------------
    def _ortak_dosya_adi(self, rol="mv"):
        # Her metodun dosyası ayrı adla: Excel aynı adlı iki dosyayı birlikte açamaz
        from .belge import guvenli_klasor_adi
        return "%s - %s.xlsx" % (guvenli_klasor_adi(self.ad), {"mv": "metot validasyon", "kk": "kalite kontrol kartı"}[rol])

    def ortak_kartla_basla(self, ayarlar):
        """Ortak kalite kontrol kartının boş kopyasını bu metodun kartı yapar."""
        kaynak, b = ortak.ortak_yolu(ayarlar, "kk"), ayarlar["ortak_kk"]
        if not kaynak:
            raise ValueError("Ortak kalite kontrol kartı yüklenmemiş. Ayarlar'dan bir kez yükleyin.")
        ad = "kk__" + self._ortak_dosya_adi("kk")
        d = self.veri.get("derisimler") or ortak.VARSAYILAN_DERISIM
        ortak.temiz_kart(kaynak, b.get("sifre"), os.path.join(self.klasor, ad), self.ad, d[1])
        self.veri.setdefault("sablonlar", {})["kk"] = {
            "dosya": ad, "orijinal": b["orijinal"], "ortak": True, "yuklenme": dt.datetime.now().strftime("%d.%m.%Y %H:%M")}
        if b.get("sifre"):
            self.veri.setdefault("sifreler", {})["kk"] = b["sifre"]
        self.kaydet()

    def ortaktan_basla(self, ayarlar, derisimler=None):
        """Ortak M.V. Excel'inin ölçümleri boşaltılmış kopyasını bu metodun şablonu yapar."""
        kaynak = ortak.ortak_yolu(ayarlar)
        if not kaynak:
            raise ValueError("Ortak metot validasyon Excel'i yüklenmemiş. Ayarlar'dan bir kez yükleyin.")
        b, d = ayarlar["ortak_mv"], list(derisimler or ortak.VARSAYILAN_DERISIM)
        ad = "mv__" + self._ortak_dosya_adi()
        ortak.temiz_kopya(kaynak, b.get("sifre"), os.path.join(self.klasor, ad), self.ad, self.kategori, d)
        eski = self.sablon_bilgi("mv")
        if eski and eski["dosya"] != ad and os.path.exists(os.path.join(self.klasor, eski["dosya"])):
            os.remove(os.path.join(self.klasor, eski["dosya"]))
        self.veri.setdefault("sablonlar", {})["mv"] = {
            "dosya": ad, "orijinal": b["orijinal"], "ortak": True, "analistsiz": True, "yuklenme": dt.datetime.now().strftime("%d.%m.%Y %H:%M")}
        if b.get("sifre"):
            self.veri.setdefault("sifreler", {})["mv"] = b["sifre"]
        self.veri.update(tanim=ortak.STANDART_TANIM, ekranlar=[], derisimler=d)
        self.kaydet()

    def derisimleri_degistir(self, derisimler, calisma_yolu=None):
        """Şablondaki ve varsa çalışma dosyasındaki derişim başlıklarını değiştirir (sadece yazı)."""
        sifre = self.sifre("mv")
        for yol in (calisma_yolu, self.sablon_yolu("mv")):       # önce kullanıcının dosyası: açıksa hiçbir şey değişmesin
            if yol and os.path.exists(yol):
                p = XlsxPaket(yol, [sifre] if sifre else None)
                ortak.derisimleri_yaz(p, derisimler)
                p.kaydet(yol)
        self.veri["derisimler"] = list(derisimler)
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

    def kayit_adi(self, rol):
        """Kaydedilen dosyanın adı. Çoğunlukla yüklenen dosyanın adıyla aynıdır (bkz. asil_dosyayi_koru)."""
        s = self.sablon_bilgi(rol)
        return (s.get("kayit_adi") or self.gorunen_ad(rol)) if s else None

    def asil_dosyayi_koru(self, rol, kayit_yolu):
        """Yüklenen dosya kayıt klasörünün içindeyse üzerine yazılmasın: kayıtlar '... - çalışma.xlsx' adıyla tutulur."""
        s = self.sablon_bilgi(rol)
        ayni = os.path.normcase(os.path.abspath(s["orijinal"])) == os.path.normcase(os.path.abspath(kayit_yolu))
        if ayni:
            ad, uzanti = os.path.splitext(self.gorunen_ad(rol))
            s["kayit_adi"] = "%s - çalışma%s" % (ad, uzanti)
            self.kaydet()
        return ayni

    def sifre(self, rol):
        return (self.veri.get("sifreler") or {}).get(rol)

    def sablon_yukle(self, rol, kaynak_yol, sifre=None):
        """Seçilen dosyayı bu metodun klasörüne kopyalar. Bir kez yapılır."""
        with open(kaynak_yol, "rb") as f:
            ham = f.read()
        try:
            _, kullanilan = sifre_coz(ham, [s for s in (sifre, self.sifre(rol)) if s])
        except ValueError:
            raise SifreGerekli()

        # Ekranı tanımlanmamış metoda ortak M.V. Excel'iyle aynı yapıda dosya yüklendiyse ekranlar da gelsin
        if rol == "mv" and not self.ekranlar:
            if not ortak.eksik_sayfalar(XlsxPaket(kaynak_yol, [kullanilan] if kullanilan else None)):
                self.veri["tanim"], self.veri["ekranlar"] = ortak.STANDART_TANIM, []

        # Bu metodun veri ekranları belli sayfaları istiyorsa, dosyada o sayfalar var mı?
        if rol in ("mv", "kk"):
            pk = XlsxPaket(kaynak_yol, [kullanilan] if kullanilan else None)
            gereken = {e["sayfa"] for e in self.ekranlar if e.get("dosya") == rol}
            eksik = gereken - set(pk.sayfalar)
            if eksik:
                raise ValueError("Bu dosyada şu sayfalar yok: %s. %s metodunun dosyası olduğundan emin olun."
                                 % (", ".join(sorted(eksik)), self.ad))

        if rol == "word":
            from motor.word_guncelle import WordPaket
            from motor.word_rapor import tablo_yerleri
            try:
                yerler, _ = tablo_yerleri(WordPaket(kaynak_yol, [kullanilan] if kullanilan else None))
            except Exception:
                raise ValueError("Bu Word dosyası okunamadı. Word'de açıp .docx olarak kaydedip yeniden deneyin.")
            if not yerler:
                raise ValueError("Bu Word'de rapor başlıkları (7.1 Tayin ve ölçüm limiti, 7.2.1 Tekrarlanabilirlik ...) ve altlarındaki "
                                 "tablolar bulunamadı. Metot validasyon raporu olduğundan emin olun.")
            self.veri.pop("rapor", None)
            onceki = os.path.join(self.klasor, "word_onceki.docx")
            if os.path.exists(onceki):
                os.remove(onceki)

        # önce yeni dosya yazılır, eskisi ancak ondan sonra silinir (kopyalama yarıda kalırsa şablonsuz kalınmasın)
        eski = self.sablon_bilgi(rol)
        ad = "%s__%s" % (rol, os.path.basename(kaynak_yol))
        gecici = os.path.join(self.klasor, "yukleniyor.tmp")
        with open(gecici, "wb") as f:
            f.write(ham)
        os.replace(gecici, os.path.join(self.klasor, ad))
        if eski and eski["dosya"] != ad and os.path.exists(os.path.join(self.klasor, eski["dosya"])):
            os.remove(os.path.join(self.klasor, eski["dosya"]))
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
    _eski_metotlari_bagla(out)
    return sorted(out, key=lambda m: (m.veri.get("olusturma", ""), m.ad.lower()))


VARSAYILAN_KATEGORILER = ["Atıksu", "Emisyon", "Su"]


def kategorileri_listele():
    """Menüde gösterilecek kategoriler: varsayılanlar + metotlarda kullanılanlar (alfabetik, 'Diğer' en sonda)."""
    k = set(VARSAYILAN_KATEGORILER) | {m.kategori for m in metotlari_listele()}
    return sorted(k - {"Diğer"}, key=lambda x: x.lower()) + (["Diğer"] if "Diğer" in k else [])


def ad_kullaniliyor(ad, haric=None):
    """Aynı adlı iki metot aynı kayıt klasörüne yazar ve birbirinin dosyasını ezerdi; buna izin verilmez."""
    from .belge import guvenli_klasor_adi
    from .personel import tr_buyuk
    k = tr_buyuk(guvenli_klasor_adi(ad))
    return any(tr_buyuk(guvenli_klasor_adi(m.ad)) == k for m in metotlari_listele() if m.kod != haric)


def metot_olustur(ad, ekranlar=None, kategori="", tanim=None):
    """tanim: programdaki hazır tanım dosyasının adı (ör. 'KMVO70_AKM.json'); yoksa None."""
    kod = _kod_uret(ad)
    klasor = os.path.join(metotlar_klasoru(), kod)
    os.makedirs(klasor)
    veri = {"ad": ad.strip(), "kategori": (kategori or "").strip(), "olusturma": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "sablonlar": {}, "sifreler": {}, "tanim": tanim, "ekranlar": [] if tanim else (ekranlar or [])}
    json_yaz(os.path.join(klasor, "metot.json"), veri)
    return Metot(kod)


def metot_sil(metot):
    shutil.rmtree(metot.klasor, ignore_errors=True)


def _eski_metotlari_bagla(metotlar):
    """2.1.0'da ekranlar metodun içine kopyalanıyordu. İlk ekran kimliği hazır bir tanımla
    aynıysa metodu o tanıma bağlar (yeni eklenen ekranlar da gelsin diye). Bir kez yapılır."""
    hazir = None
    for m in metotlar:
        if m.veri.get("tanim") or not m.veri.get("ekranlar"):
            continue
        hazir = hazir if hazir is not None else hazir_tanimlar(program_klasoru())
        ilk = m.veri["ekranlar"][0].get("id")
        t = next((t for t in hazir if t["ekranlar"] and t["ekranlar"][0].get("id") == ilk), None)
        if t:
            m.veri["tanim"], m.veri["ekranlar"] = t["dosya"], []
            if not m.veri.get("kategori") and t.get("kategori"):
                m.veri["kategori"] = t["kategori"]
            m.kaydet()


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
            out.append({"dosya": f, "ad": d.get("metot", f), "kategori": d.get("kategori", ""),
                        "ekranlar": d.get("ekranlar", [])})
    return out


def eski_surumden_tasi(ayarlar, program_klasoru):
    """2.0.0 sürümünde şablonlar tek yerdeydi. Varsa onları 'AKM' metoduna taşır (bir kez)."""
    eski = ayarlar["sablonlar"] or {}
    if not eski or metotlari_listele():
        return
    tanim = next((t for t in hazir_tanimlar(program_klasoru) if "AKM" in t["ad"]), None)
    m = metot_olustur(tanim["ad"] if tanim else "AKM", None,
                      tanim["kategori"] if tanim else "Atıksu", tanim["dosya"] if tanim else None)
    eski_klasor = os.path.join(veri_klasoru(), "sablon")
    for rol, bilgi in eski.items():
        kaynak = os.path.join(eski_klasor, bilgi["dosya"])
        if os.path.exists(kaynak):
            shutil.copy2(kaynak, os.path.join(m.klasor, bilgi["dosya"]))
            m.veri["sablonlar"][rol] = bilgi
    m.veri["sifreler"] = dict(ayarlar["sifreler"] or {})
    m.kaydet()
    ayarlar["sablonlar"] = {}
