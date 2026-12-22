# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# BELGE İŞLERİ
# Bir metodun Excel dosyasını açar, ekrana gelecek değerleri okur, girilen
# değerlerle formülleri canlı hesaplar ve Kaydet'e basınca dosyayı kaydeder.
#
# Akış:
#   1) Ekran açılınca mevcut değerler okunur   -> CalismaBelgesi(...).deger(...)
#   2) Kullanıcı yazdıkça sonuçlar hesaplanır  -> .onizle(...)
#   3) Kaydet'e basınca hücrelere yazılır      -> .kaydet(...)
# ---------------------------------------------------------------------------
import datetime as dt
import os
import re
import warnings

warnings.filterwarnings("ignore")

from motor.xlsx_paket import XlsxPaket, HataDeger  # noqa: E402
from motor.excel_hesap import Hesaplayici, onbellekleri_guncelle  # noqa: E402

from .metotlar import ROL_ADLARI  # noqa: E402


def guvenli_klasor_adi(ad):
    """Windows'ta klasör adında kullanılamayan karakterleri atar: 'AKM / KMVÖ70' -> 'AKM KMVÖ70'"""
    return re.sub(r'[<>:"/\\|?*]+', " ", ad).strip() or "metot"


class CalismaBelgesi:
    """Bir metodun bir dosyası (ör. AKM'nin M.V. Excel'i) üzerinde çalışma.

    'Üzerine yaz' modunda: kayıt klasöründeki çalışma dosyası varsa o, yoksa şablon açılır.
    'Yeni kopya' modunda: her zaman temiz şablon açılır.
    """

    def __init__(self, metot, ayarlar, rol="mv"):
        self.metot = metot
        self.ayarlar = ayarlar
        self.rol = rol
        self.kaynak = self._kaynak_yol()
        sifre = metot.sifre(rol)
        self.paket = XlsxPaket(self.kaynak, [sifre] if sifre else None)
        # Canlı hesap için formül hesaplayıcısı bir kez kurulur; sonra sadece girilen hücreler değişir
        self.hesap = Hesaplayici(self.paket.zip_bytes())

    def _kaynak_yol(self):
        sablon = self.metot.sablon_yolu(self.rol)
        if not sablon:
            raise FileNotFoundError("%s yüklenmemiş." % ROL_ADLARI[self.rol])
        if self.ayarlar["kayit_sekli"] == "uzerine_yaz" and os.path.exists(self.calisma_dosyasi_yolu()):
            return self.calisma_dosyasi_yolu()
        return sablon

    def kayit_klasoru(self):
        """Kayıt klasörü\\<metot adı>  (her metodun kayıtları kendi klasöründe)"""
        return os.path.join(self.ayarlar["kayit_klasoru"], guvenli_klasor_adi(self.metot.ad))

    def calisma_dosyasi_yolu(self):
        return os.path.join(self.kayit_klasoru(), self.metot.gorunen_ad(self.rol))

    # --- okuma -------------------------------------------------------------
    def deger(self, sayfa, hucre):
        """Hücrenin şu anki değeri (formülse hesaplanmış sonucu)."""
        v = self.hesap.deger(sayfa, hucre)
        return None if isinstance(v, HataDeger) else v

    # --- yapı değişikliği (sütun/satır ekleme-çıkarma) ----------------------
    def yapi_degistir(self, islem):
        """islem(paket): Excel'e sütun/satır ekler ya da çıkarır. Sonra hesaplayıcı yeni yapıyla kurulur.
        Dosyaya ancak Kaydet'te yazılır; 'Değişiklikleri geri al' dosyadaki hali geri getirir."""
        islem(self.paket)
        self.hesap = Hesaplayici(self.paket.zip_bytes())
        self.yapi_no = getattr(self, "yapi_no", 0) + 1     # diğer ekranlar önizlemelerini yeniden yazsın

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

        klasor = self.kayit_klasoru()
        os.makedirs(klasor, exist_ok=True)
        if self.ayarlar["kayit_sekli"] == "uzerine_yaz":
            hedef = self.calisma_dosyasi_yolu()
        else:
            ad, uzanti = os.path.splitext(self.metot.gorunen_ad(self.rol))
            hedef = os.path.join(klasor, "%s_%s%s" % (ad, dt.datetime.now().strftime("%Y-%m-%d_%H%M%S"), uzanti))
        try:
            self.paket.kaydet(hedef)
        except PermissionError:
            # Dosya Excel'de açıksa Windows yazmaya izin vermez
            raise PermissionError("%s açık olduğu için kaydedilemedi. Excel'de kapatıp yeniden deneyin."
                                  % os.path.basename(hedef))
        return hedef
