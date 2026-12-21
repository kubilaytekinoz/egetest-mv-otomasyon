# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# BELGE İŞLERİ
# Şablon yükleme, ekrana gelecek değerleri okuma, girilen değerleri yazıp
# kaydetme. Arayüz (pencereler) bu dosyadaki fonksiyonları çağırır.
#
# Akış:
#   1) Şablon bir kez yüklenir  -> sablon_yukle()
#   2) Ekran açılınca mevcut değerler okunur -> CalismaBelgesi(...)
#   3) Kullanıcı yazdıkça sonuçlar canlı hesaplanır -> .onizle(...)
#   4) Kaydet'e basınca hücrelere yazılır ve dosya kaydedilir -> .kaydet(...)
# ---------------------------------------------------------------------------
import datetime as dt
import json
import os
import shutil
import sys
import warnings

warnings.filterwarnings("ignore")

from motor.xlsx_paket import XlsxPaket, sifre_coz, HataDeger  # noqa: E402
from motor.excel_hesap import Hesaplayici, onbellekleri_guncelle  # noqa: E402

from .ayarlar import sablon_klasoru  # noqa: E402

ROL_ADLARI = {"mv": "Metot validasyon Excel'i", "kk": "Kalite kontrol kartı", "word": "Word raporu"}


def program_klasoru():
    """Programın kendi klasörü (.exe olarak çalışırken de doğru yeri verir)."""
    if getattr(sys, "frozen", False):
        return getattr(sys, "_MEIPASS", os.path.dirname(sys.executable))
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def alan_tanimlari():
    """alanlar/KMVO70_AKM.json dosyasını okur: hangi ekranda hangi hücrelere veri girilecek."""
    yol = os.path.join(program_klasoru(), "alanlar", "KMVO70_AKM.json")
    with open(yol, encoding="utf-8") as f:
        return json.load(f)


# ---------------------------------------------------------------------------
# 1) ŞABLON YÜKLEME
# ---------------------------------------------------------------------------
class SifreGerekli(Exception):
    """Dosya şifreli ve bilinen şifrelerle açılmadı -> arayüz kullanıcıya şifre sorar."""


def dosya_ac_dene(yol, sifreler):
    """Dosyayı verilen şifrelerle açmayı dener. Açılırsa kullanılan şifreyi döner (şifresizse None)."""
    ham = open(yol, "rb").read()
    try:
        _, kullanilan = sifre_coz(ham, [s for s in sifreler if s])
        return kullanilan
    except ValueError:
        raise SifreGerekli()


def sablon_yukle(ayarlar, rol, kaynak_yol, sifre=None):
    """Seçilen dosyayı uygulamanın şablon klasörüne kopyalar ve ayarlara kaydeder.
    Bir kez yapılır; sonra uygulama hep bu kopyayı kullanır."""
    kullanilan = dosya_ac_dene(kaynak_yol, [sifre, ayarlar.sifre(rol)])

    # M.V. Excel'i gerçekten doğru dosya mı? (alan tanımlarındaki sayfalar içinde var mı)
    if rol in ("mv", "kk"):
        pk = XlsxPaket(kaynak_yol, [kullanilan] if kullanilan else None)
        gereken = {e["sayfa"] for e in alan_tanimlari()["ekranlar"] if e["dosya"] == rol}
        eksik = gereken - set(pk.sayfalar)
        if eksik:
            raise ValueError("Bu dosyada şu sayfalar yok: %s. Doğru dosyayı seçtiğinizden emin olun."
                             % ", ".join(sorted(eksik)))

    # Eski şablonu sil, yenisini kopyala (adın başına rolü ekliyoruz ki karışmasın)
    eski = ayarlar.sablon_adi(rol)
    if eski and os.path.exists(os.path.join(sablon_klasoru(), eski)):
        os.remove(os.path.join(sablon_klasoru(), eski))
    ad = "%s__%s" % (rol, os.path.basename(kaynak_yol))
    shutil.copy2(kaynak_yol, os.path.join(sablon_klasoru(), ad))

    s = dict(ayarlar["sablonlar"] or {})
    s[rol] = {"dosya": ad, "orijinal": kaynak_yol, "yuklenme": dt.datetime.now().strftime("%d.%m.%Y %H:%M")}
    ayarlar["sablonlar"] = s
    if kullanilan:
        sf = dict(ayarlar["sifreler"] or {})
        sf[rol] = kullanilan
        ayarlar["sifreler"] = sf


def sablon_kaldir(ayarlar, rol):
    ad = ayarlar.sablon_adi(rol)
    if ad and os.path.exists(os.path.join(sablon_klasoru(), ad)):
        os.remove(os.path.join(sablon_klasoru(), ad))
    s = dict(ayarlar["sablonlar"] or {})
    s.pop(rol, None)
    ayarlar["sablonlar"] = s


def gorunen_ad(ayarlar, rol):
    """Şablonun kullanıcıya gösterilecek adı (başındaki 'mv__' olmadan)."""
    ad = ayarlar.sablon_adi(rol)
    return ad.split("__", 1)[1] if ad and "__" in ad else ad


# ---------------------------------------------------------------------------
# 2-4) ÇALIŞMA BELGESİ: okuma, canlı hesap, kaydetme
# ---------------------------------------------------------------------------
class CalismaBelgesi:
    """Bir rol (ör. 'mv') için o an üzerinde çalışılan Excel dosyası.

    'Üzerine yaz' modunda: kayıt klasöründeki çalışma dosyası varsa o, yoksa şablon açılır.
    'Yeni kopya' modunda: her zaman temiz şablon açılır.
    """

    def __init__(self, ayarlar, rol="mv"):
        self.ayarlar = ayarlar
        self.rol = rol
        self.kaynak = self._kaynak_yol()
        sifre = ayarlar.sifre(rol)
        self.paket = XlsxPaket(self.kaynak, [sifre] if sifre else None)
        # Canlı hesap için formül hesaplayıcısı bir kez kurulur, sonra sadece girilen hücreler değiştirilir
        self.hesap = Hesaplayici(self.paket.zip_bytes())

    def _kaynak_yol(self):
        sablon = self.ayarlar.sablon_yolu(self.rol)
        if not sablon:
            raise FileNotFoundError("%s yüklenmemiş." % ROL_ADLARI[self.rol])
        if self.ayarlar["kayit_sekli"] == "uzerine_yaz":
            calisma = self.calisma_dosyasi_yolu()
            if os.path.exists(calisma):
                return calisma
        return sablon

    def calisma_dosyasi_yolu(self):
        return os.path.join(self.ayarlar["kayit_klasoru"], gorunen_ad(self.ayarlar, self.rol))

    # --- okuma -------------------------------------------------------------
    def deger(self, sayfa, hucre):
        """Hücrenin şu anki değeri (formülse hesaplanmış sonucu)."""
        v = self.hesap.deger(sayfa, hucre)
        return None if isinstance(v, HataDeger) else v

    # --- canlı hesap -------------------------------------------------------
    def onizle(self, girisler):
        """girisler: {(sayfa, hücre): değer}. Dosyaya yazmadan formülleri yeniden hesaplar."""
        for (sayfa, hucre), v in girisler.items():
            self.hesap.sabitler[(sayfa, hucre)] = v
        self.hesap.sonuc.clear()  # eski sonuçları unut, istenince yeniden hesaplansın

    # --- kaydetme ----------------------------------------------------------
    def kaydet(self, girisler):
        """Girilen değerleri hücrelere yazar, formül sonuçlarını günceller ve dosyayı kaydeder.
        Kaydedilen dosyanın yolunu döner."""
        for (sayfa, hucre), v in girisler.items():
            self.paket.yaz(sayfa, hucre, v)  # formüllü hücreye yazmaya kalkarsa hata verir
        onbellekleri_guncelle(self.paket)

        klasor = self.ayarlar["kayit_klasoru"]
        os.makedirs(klasor, exist_ok=True)
        if self.ayarlar["kayit_sekli"] == "uzerine_yaz":
            hedef = self.calisma_dosyasi_yolu()
        else:
            ad, uzanti = os.path.splitext(gorunen_ad(self.ayarlar, self.rol))
            hedef = os.path.join(klasor, "%s_%s%s" % (ad, dt.datetime.now().strftime("%Y-%m-%d_%H%M%S"), uzanti))
        # Dosya Excel'de açıksa Windows yazmaya izin vermez -> anlaşılır hata
        try:
            self.paket.kaydet(hedef)
        except PermissionError:
            raise PermissionError("%s açık olduğu için kaydedilemedi. Excel'de kapatıp yeniden deneyin."
                                  % os.path.basename(hedef))
        return hedef
