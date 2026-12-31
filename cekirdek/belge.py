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
import hashlib
import io
import os
import re
import shutil
import warnings
import zipfile

warnings.filterwarnings("ignore")

from motor.xlsx_paket import XlsxPaket, HataDeger, sifre_coz  # noqa: E402
from motor import yapi  # noqa: E402
from motor.excel_hesap import Hesaplayici, onbellekleri_guncelle  # noqa: E402

from .metotlar import ROL_ADLARI  # noqa: E402


def guvenli_klasor_adi(ad):
    """Windows'ta klasör adında kullanılamayan karakterleri atar: 'AKM / KMVÖ70' -> 'AKM KMVÖ70'"""
    return re.sub(r'[<>:"/\\|?*]+', " ", ad).strip().rstrip(". ") or "metot"


def metot_kayit_klasoru(ayarlar, ad):
    return os.path.join(ayarlar["kayit_klasoru"], guvenli_klasor_adi(ad))


def kayitlari_yeni_ada_tasi(ayarlar, eski_ad, yeni_ad):
    """Metodun adı değişince kayıt klasörünün adı da değişir; yoksa program eski kayıtları bulamaz."""
    eski, yeni = metot_kayit_klasoru(ayarlar, eski_ad), metot_kayit_klasoru(ayarlar, yeni_ad)
    if eski == yeni or not os.path.isdir(eski):
        return
    if os.path.exists(yeni) and os.path.normcase(eski) != os.path.normcase(yeni):
        raise ValueError("Kayıt klasöründe %s adında bir klasör zaten var. Başka bir ad yazın." % os.path.basename(yeni))
    try:
        os.rename(eski, yeni)
    except OSError:
        raise ValueError("Kayıt klasörü yeniden adlandırılamadı. İçindeki dosyalar Excel'de ya da klasör "
                         "başka bir pencerede açık olabilir; kapatıp yeniden deneyin.")


def tasinacak_klasorler(ayarlar, adlar, yeni_kok):
    """Kayıt klasörü değişince yeni yere taşınabilecek metot klasörleri: [(eski, yeni)]"""
    out = []
    for ad in adlar:
        eski, yeni = metot_kayit_klasoru(ayarlar, ad), os.path.join(yeni_kok, guvenli_klasor_adi(ad))
        if os.path.isdir(eski) and os.path.abspath(yeni).startswith(os.path.abspath(eski) + os.sep):
            raise ValueError("Bu klasör, taşınacak kayıtların içinde. Başka bir klasör seçin.")
        if os.path.isdir(eski) and not os.path.exists(yeni) and os.path.abspath(eski) != os.path.abspath(yeni):
            out.append((eski, yeni))
    return out


def klasorleri_tasi(ciftler):
    """Hepsini kopyalar, hepsi tamamsa eskileri siler. Yarıda kalırsa kopyalar geri alınır, eskiler yerinde kalır."""
    yapilan = []
    try:
        for eski, yeni in ciftler:
            yapilan.append(yeni)
            shutil.copytree(eski, yeni)
    except (OSError, shutil.Error):
        for y in yapilan:
            shutil.rmtree(y, ignore_errors=True)
        raise ValueError("Kayıtlar taşınamadı. Dosyalar Excel'de açık olabilir ya da klasöre yazma izni yok.")
    for eski, _ in ciftler:
        shutil.rmtree(eski, ignore_errors=True)


def _iz(yol):
    """Dosyanın değişip değişmediğini anlamak için: (değişme zamanı, boyut); yoksa None"""
    try:
        s = os.stat(yol)
        return s.st_mtime_ns, s.st_size
    except OSError:
        return None


def _icerik_ozeti(yol, sifre):
    """Sayfaların içeriğinin özeti. OneDrive gibi programlar dosyanın tarihini / özelliklerini değiştirebiliyor;
    hücreler aynıysa dosya değişmiş sayılmasın."""
    with open(yol, "rb") as f:
        ham, _ = sifre_coz(f.read(), [sifre] if sifre else [])
    o = hashlib.sha1()
    with zipfile.ZipFile(io.BytesIO(ham)) as z:
        for ad in sorted(z.namelist()):
            if ad.startswith("xl/worksheets/") or ad in ("xl/sharedStrings.xml", "xl/workbook.xml"):
                o.update(ad.encode() + z.read(ad))
    return o.digest()


def metot_adini_degistir(metot, ayarlar, ad):
    """Metodun adını, kayıt klasörünü ve adında metot adı geçen dosyaları değiştirir. Klasör taşınamazsa ValueError."""
    kayitlari_yeni_ada_tasi(ayarlar, metot.ad, ad)
    k = metot_kayit_klasoru(ayarlar, ad)
    for rol, eski, yeni in metot.yeniden_adlandir(ad):
        try:
            if os.path.exists(os.path.join(k, eski)):
                os.rename(os.path.join(k, eski), os.path.join(k, yeni))
        except OSError:
            metot.sablon_bilgi(rol)["kayit_adi"] = eski    # dosya açık: kayıt eski adıyla sürsün
            metot.kaydet()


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
        self._izi_al()
        sifre = metot.sifre(rol)
        self.paket = XlsxPaket(self.kaynak, [sifre] if sifre else None)
        if rol == "mv" and metot.veri.get("tanim"):       # onaylı formül düzeltmeleri; dosyaya ancak Kaydet'te geçer
            from . import duzen
            if metot.veri["tanim"] in duzen.tanim_dosyalari():
                duzen.duzelt(self.paket, duzen.tanim_oku(metot.veri["tanim"]))
        # Canlı hesap için formül hesaplayıcısı bir kez kurulur; sonra sadece girilen hücreler değişir
        self.hesap = Hesaplayici(self.paket)

    @property
    def _tek_dosya(self):
        """Kalite kontrol kartı yaşayan bir dosyadır (gözlemler üst üste birikir); ayar ne olursa olsun tek dosya tutulur."""
        return self.rol == "kk" or self.ayarlar["kayit_sekli"] == "uzerine_yaz"

    def _kaynak_yol(self):
        sablon = self.metot.sablon_yolu(self.rol)
        if not sablon:
            raise FileNotFoundError("%s yüklenmemiş." % ROL_ADLARI[self.rol])
        if self._tek_dosya and os.path.exists(self.calisma_dosyasi_yolu()):
            return self.calisma_dosyasi_yolu()
        return sablon

    def kayit_klasoru(self):
        """Kayıt klasörü\\<metot adı>  (her metodun kayıtları kendi klasöründe)"""
        return metot_kayit_klasoru(self.ayarlar, self.metot.ad)

    def calisma_dosyasi_yolu(self):
        return os.path.join(self.kayit_klasoru(), self.metot.kayit_adi(self.rol))

    def disarida_degisti(self):
        """Çalışma dosyası program açıkken başka yerde (Excel'de) değiştirilip kaydedildi mi?"""
        if not self._tek_dosya:
            return False
        yol = self.calisma_dosyasi_yolu()
        simdi = _iz(yol)
        if simdi is None or simdi == self._acilis_izi:
            return False
        try:
            if self._ozet is not None and _icerik_ozeti(yol, self.metot.sifre(self.rol)) == self._ozet:
                self._acilis_izi = simdi
                return False
        except Exception:
            pass                          # okunamıyorsa (şifresi değişmiş vb.) değişmiş say
        return True

    def _izi_al(self):
        """Çalışma dosyasının şu anki halini not eder; Excel'de değiştirilirse anlaşılsın."""
        yol = self.calisma_dosyasi_yolu()
        self._acilis_izi, self._ozet = _iz(yol), None
        if self._acilis_izi and self._tek_dosya:
            try:
                self._ozet = _icerik_ozeti(yol, self.metot.sifre(self.rol))
            except Exception:
                pass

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
        self.hesap = Hesaplayici(self.paket)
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
            if isinstance(v, str) and str(yapi.hucre_metni(self.paket, sayfa, hucre) or "").strip() == v.strip():
                continue                             # yazı aynı (sadece sondaki boşluk farklı): hücreye hiç dokunulmaz
            self.paket.yaz(sayfa, hucre, v)  # formüllü hücreye yazmaya kalkarsa hata verir
            self.hesap.formuller.pop((sayfa, hucre), None)      # bağı çözülen tarih / kişi hücresi artık formül değil
        onbellekleri_guncelle(self.paket)

        klasor = self.kayit_klasoru()
        try:
            os.makedirs(klasor, exist_ok=True)
        except OSError:
            raise OSError("Kayıt klasörüne ulaşılamıyor: %s. Ayarlar'dan başka bir klasör seçin." % klasor)
        if self._tek_dosya:
            hedef = self.calisma_dosyasi_yolu()
        else:
            ad, uzanti = os.path.splitext(self.metot.kayit_adi(self.rol))
            hedef = os.path.join(klasor, "%s_%s%s" % (ad, dt.datetime.now().strftime("%Y-%m-%d_%H%M%S"), uzanti))
        try:
            self.paket.kaydet(hedef)
        except PermissionError:
            # Dosya Excel'de açıksa Windows yazmaya izin vermez
            raise PermissionError("%s açık olduğu için kaydedilemedi. Excel'de kapatıp yeniden deneyin."
                                  % os.path.basename(hedef))
        except OSError as h:
            raise OSError("%s kaydedilemedi (%s). Disk dolu ya da kayıt klasörüne ulaşılamıyor olabilir."
                          % (os.path.basename(hedef), h.strerror or h))
        self._izi_al()
        return hedef
