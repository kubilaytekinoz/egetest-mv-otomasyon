# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# METOT SAYFASI
# Soldaki menüden bir metot seçilince sağda açılan sayfa:
#   üstte tek satır başlık: açık adımın adı, kayıt durumu, Geri al / Kaydet, işlemler menüsü (...)
#   altında seçili adım: Özet, veri giriş ekranları (LOQ tayini ...) ya da Dosyalar
# Adımlar arasında soldaki menüden, sayfa sonundaki düğmelerden ya da Ctrl+PageUp / PageDown ile gezilir.
# ---------------------------------------------------------------------------
import os
import re

from PySide6.QtCore import Qt, Signal, QTimer
from PySide6.QtGui import QKeySequence, QShortcut
from PySide6.QtWidgets import (QWidget, QVBoxLayout, QHBoxLayout, QLabel, QPushButton, QFrame,
                               QStackedWidget, QToolButton, QMenu, QApplication, QLineEdit,
                               QAbstractSpinBox)

import datetime as dt

from cekirdek.belge import CalismaBelgesi, metot_kayit_klasoru, metot_adini_degistir
from cekirdek.canli_excel import CanliExcel, destekli, korumasiz
from cekirdek.gunluk import hata_yaz
from cekirdek.rapor import excel_hali
from motor.xlsx_paket import sifrele
from cekirdek.metotlar import ROL_ADLARI, ad_kullaniliyor
from .veri_ekrani import VeriEkrani, EkranIskeleti, excel_tarihine
from .form_ekrani import FormEkrani
from .matris_ekrani import MatrisEkrani
from .ara_kesinlik_ekrani import AraKesinlikEkrani
from .ara_kesinlik_blok import AraKesinlikBlokEkrani
from .geri_kazanim_ekrani import GeriKazanimEkrani
from .geri_kazanim_kisi import GeriKazanimKisiEkrani
from .ornekleme_ekrani import OrneklemeEkrani
from .toplam_ekrani import ToplamEkrani
from .kk_ekrani import KKEkrani
from .tanima_penceresi import tanit
from .word_ekrani import WordEkrani
from .ozet_ekrani import OzetEkrani
from .parcalar import dosya_sec, ikon, sor, uyar, metin_iste, listeden_iste, derisim_iste, kaydetme_sorusu, secenek_sor, stil_yenile
from cekirdek.duzen import derisim_basliklari
from .ayarlar_ekrani import klasor_ac


def eski_kayit_sor(ust, metot, ayarlar, rol):
    """Kayıt klasöründe aynı adlı çalışma dosyası duruyorsa program onu açar, yeni yüklenen görünmezdi. Sorulur."""
    kayit = os.path.join(metot_kayit_klasoru(ayarlar, metot.ad), metot.kayit_adi(rol))
    if metot.asil_dosyayi_koru(rol, kayit) or (rol == "mv" and ayarlar["kayit_sekli"] != "uzerine_yaz"):
        return
    if not os.path.exists(kayit) or secenek_sor(
            ust, "Kayıtlı bir çalışma var", "%s daha önce kaydedilmiş. Kaldığınız yerden mi devam edeceksiniz, yoksa "
            "şimdi yüklediğiniz dosyayla baştan mı başlayacaksınız? Baştan başlarsanız eski kayıt silinmez, "
            "adına tarih eklenir." % os.path.basename(kayit),
            [("Baştan başla", "yeni"), ("Kaldığım yerden devam et", "devam")]) != "yeni":
        return
    ad, uzanti = os.path.splitext(kayit)
    try:
        os.rename(kayit, "%s (%s öncesi)%s" % (ad, dt.datetime.now().strftime("%Y-%m-%d %H.%M.%S"), uzanti))
    except OSError:
        uyar(ust, "Eski kayıt kullanılıyor", "%s Excel'de açık olduğu için baştan başlanamadı. Excel'i kapatıp "
             "dosyayı yeniden yükleyin." % os.path.basename(kayit))


class DosyalarSekmesi(QWidget):
    """Metodun dosyaları: M.V. Excel'i, KK kartı, Word. Bir kez yüklenir."""
    degisti = Signal()

    ACIKLAMA = {
        "mv": "Zorunlu. Veriler bu dosyaya yazılır.",
        "kk": "İsteğe bağlı. Yüklenince TÜ değerleri karta kendiliğinden yazılır.",
        "word": "İsteğe bağlı. Yüklenince rapordaki tablo, grafik ve sayılar Excel'den yenilenir.",
    }

    def __init__(self, metot, ayarlar, parent=None):
        super().__init__(parent)
        self.metot = metot
        self.ayarlar = ayarlar
        self.once_sor = lambda: True      # metot sayfası verir: kaydedilmemiş iş varsa önce o sorulsun
        kok = QVBoxLayout(self)
        kok.setContentsMargins(32, 20, 32, 28)
        kok.setSpacing(6)
        a = QLabel("Dosyalar bir kez yüklenir. Uygulama kendi kopyasını saklar; orijinal dosyalarınız değişmez.")
        a.setObjectName("aciklama")
        a.setWordWrap(True)
        kok.addWidget(a)
        kok.addSpacing(8)
        kart = QFrame()
        kart.setObjectName("kart")
        kart.setMaximumWidth(860)
        kl = QVBoxLayout(kart)
        kl.setContentsMargins(20, 4, 20, 4)
        kl.setSpacing(0)
        self.satirlar = {}
        for rol in ("mv", "kk", "word"):
            if rol != "mv":
                c = QFrame()
                c.setObjectName("ayiriciInce")
                kl.addWidget(c)
            kl.addWidget(self._satir(rol))
        kok.addWidget(kart)
        kok.addSpacing(14)
        self.ekran_notu = QLabel()
        self.ekran_notu.setObjectName("aciklama")
        self.ekran_notu.setWordWrap(True)
        kok.addWidget(self.ekran_notu)
        kok.addStretch(1)
        self._ekran_notu_yaz()

    def _ekran_notu_yaz(self):
        if not self.metot.ekranlar:
            self.ekran_notu.setText("Metot validasyon Excel'i eklenince veri giriş adımları (LOQ, TA1, TÜ ...) solda açılır.")
        else:
            self.ekran_notu.setText(self.metot.tanim_notu)

    def _satir(self, rol):
        w = QFrame()
        w.setObjectName("satir")
        l = QHBoxLayout(w)
        l.setContentsMargins(0, 14, 0, 14)
        l.setSpacing(8)
        im = QLabel()
        im.setPixmap(ikon("dosya", boy=22).pixmap(22, 22))
        l.addWidget(im)
        l.addSpacing(8)
        sol = QVBoxLayout()
        sol.setSpacing(2)
        ad = QLabel(ROL_ADLARI[rol])
        ad.setObjectName("dosyaAd")
        dosya = QLabel()
        dosya.setWordWrap(True)
        sol.addWidget(ad)
        sol.addWidget(dosya)
        l.addLayout(sol, 1)
        kaldir = QPushButton("Kaldır")
        kaldir.setObjectName("metinDugme")
        kaldir.clicked.connect(lambda _=False, r=rol: self._kaldir(r))
        yukle = QPushButton()
        yukle.setObjectName("ikinciDugme")
        yukle.clicked.connect(lambda _=False, r=rol: self._yukle(r))
        l.addWidget(kaldir)
        l.addWidget(yukle)
        self.satirlar[rol] = (dosya, yukle, kaldir)
        self._satir_guncelle(rol)
        return w

    def _satir_guncelle(self, rol):
        dosya, yukle, kaldir = self.satirlar[rol]
        if self.metot.sablon_yolu(rol):
            b = self.metot.sablon_bilgi(rol)
            dosya.setText("%s, %s tarihinde yüklendi" % (self.metot.gorunen_ad(rol), b.get("yuklenme", "")))
            dosya.setObjectName("aciklama")
            yukle.setText("Değiştir")
            kaldir.setVisible(True)
        else:
            dosya.setText("Yüklenmedi. %s" % self.ACIKLAMA[rol])
            dosya.setObjectName("dosyaYok")
            yukle.setText("Yükle")
            kaldir.setVisible(False)
        dosya.style().unpolish(dosya)
        dosya.style().polish(dosya)

    def _yukle(self, rol):
        if not self.once_sor():
            return
        x = dosya_sec(self, rol, self._ilk_klasor(rol))
        if not x:
            return
        try:
            onay = None
            if rol == "mv" and (self.metot.veri.get("tanim") or not self.metot.ekranlar):
                devam, onay = tanit(self, *x)
                if not devam:
                    return
            self.metot.sablon_yukle(rol, *x, onay=onay)
        except Exception as e:                  # yanlış dosya, tanınmayan düzen vb.
            uyar(self, "Dosya yüklenemedi", str(e))
            return
        eski_kayit_sor(self, self.metot, self.ayarlar, rol)
        self._satir_guncelle(rol)
        self.degisti.emit()

    def _ilk_klasor(self, rol):
        """Dosya seçme penceresi en son dosya alınan klasörde açılsın."""
        for r in (rol, "mv", "kk", "word"):
            k = os.path.dirname((self.metot.sablon_bilgi(r) or {}).get("orijinal", ""))
            if k and os.path.isdir(k):
                return k
        return ""

    def _kaldir(self, rol):
        if not self.once_sor():
            return
        if not sor(self, "Dosyayı kaldır", "%s, %s metodundan kaldırılsın mı? Kayıt klasörünüzdeki dosyalar silinmez."
                   % (ROL_ADLARI[rol], self.metot.ad), "Kaldır", tehlike=True):
            return
        self.metot.sablon_kaldir(rol)
        self._satir_guncelle(rol)
        self.degisti.emit()


def canli_deger(v):
    """Excel'den gelen değer: 5.0 -> 5, '0,31' -> 0.31, boş yazı -> None"""
    if isinstance(v, str):
        v = v.strip()
        if not v:
            return None
        return float(v.replace(",", ".")) if re.fullmatch(r"-?\d+[.,]\d+", v) else v
    return int(v) if isinstance(v, float) and v.is_integer() else v


def canli_ayni(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) <= 1e-12 * max(1, abs(b))
    return (str(a).strip() if a is not None else "") == (str(b).strip() if b is not None else "")


class MetotSayfasi(QWidget):
    CANLI, CANLI_VAR = CanliExcel, destekli()      # canlı Excel sadece Windows'ta; testler sahtesini koyar
    adi_degisti = Signal()
    silindi = Signal()
    kategori_degisti = Signal()
    adimlar_degisti = Signal()     # adım listesi baştan kuruldu (sol menü yeniden çizilsin)
    durum_degisti = Signal()       # adımların durumu ya da açık adım değişti

    def __init__(self, metot, ayarlar, parent=None):
        super().__init__(parent)
        self._gorev_sonrasi = []          # görevden alınan ölçümler: Excel kaydedilince / vazgeçilince yapılacaklar
        self.metot = metot
        self.ayarlar = ayarlar
        self.belgeler = {}       # rol -> CalismaBelgesi
        self.veri_ekranlari = []
        self.adimlar = []        # [{'ad', 'tur': 'ozet' | 'veri' | 'dosyalar', 'w'}] — menüdeki sırayla
        self.ozet = None
        self.degisiklik_var = False

        kok = QVBoxLayout(self)
        kok.setContentsMargins(0, 0, 0, 0)
        kok.setSpacing(0)

        # ---- başlık çubuğu ----
        ust = QFrame()
        ust.setObjectName("ustCubuk")
        ust.setFixedHeight(68)
        ul = QHBoxLayout(ust)
        ul.setContentsMargins(32, 0, 20, 0)
        ul.setSpacing(8)
        bl = QVBoxLayout()
        bl.setSpacing(0)
        bl.addStretch(1)
        self.baslik = QLabel()
        self.baslik.setObjectName("sayfaBaslik")
        self.alt_baslik = QLabel()
        self.alt_baslik.setObjectName("sayfaAlt")
        bl.addWidget(self.baslik)
        bl.addWidget(self.alt_baslik)
        bl.addStretch(1)
        ul.addLayout(bl)
        ul.addSpacing(16)
        self.durum = QLabel()
        self.durum.setObjectName("durum")
        self.durum.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.durum.setWordWrap(True)
        ul.addWidget(self.durum, 1)
        self.klasor_dugme = QPushButton("Klasörü aç")
        self.klasor_dugme.setObjectName("metinDugme")
        self.klasor_dugme.setVisible(False)
        self.klasor_dugme.clicked.connect(self._klasor_ac)
        ul.addWidget(self.klasor_dugme)
        ul.addSpacing(4)
        self.canli_dugme = QPushButton("Excel'de canlı göster")
        self.canli_dugme.setObjectName("ikinciDugme")
        self.canli_dugme.setFixedWidth(172)            # yazısı değişince düğme oynamasın
        self.canli_dugme.setToolTip("Excel yanda açılır; buraya yazdığınız orada, orada değiştirdiğiniz burada görünür.\nKaydetmek buradaki Kaydet düğmesiyle.")
        self.canli_dugme.clicked.connect(self.canli_ac_kapa)
        ul.addWidget(self.canli_dugme)
        self.geri_dugme = QPushButton("Geri al")
        self.geri_dugme.setObjectName("ikinciDugme")
        self.geri_dugme.setToolTip("Kaydedilmemiş değişiklikleri at, dosyadaki son hale dön")
        self.geri_dugme.clicked.connect(self.geri_al)
        ul.addWidget(self.geri_dugme)
        self.kaydet_dugme = QPushButton("Kaydet")
        self.kaydet_dugme.setObjectName("anaDugme")
        self.kaydet_dugme.setToolTip("Excel'e kaydet (Ctrl+S)")
        self.kaydet_dugme.clicked.connect(self.kaydet)
        ul.addWidget(self.kaydet_dugme)
        islem = QToolButton()
        islem.setObjectName("ikonDugme")
        islem.setIcon(ikon("nokta3"))
        islem.setToolTip("Metot işlemleri")
        islem.setPopupMode(QToolButton.InstantPopup)
        m = QMenu(islem)
        m.addAction("Yeniden adlandır", self._yeniden_adlandir)
        m.addAction("Kategorisini değiştir", self._kategori_degistir)
        m.addAction("Derişimleri değiştir", self._derisim_degistir)
        m.addAction("Kayıt klasörünü aç", self._klasor_ac)
        m.addAction("Yeni çalışma için ölçümleri boşalt", self._olcumleri_bosalt)
        m.addSeparator()
        m.addAction("Metodu sil", self._sil)
        islem.setMenu(m)
        ul.addWidget(islem)
        for d in (self.klasor_dugme, self.canli_dugme, self.geri_dugme, self.kaydet_dugme, islem):
            d.setCursor(Qt.PointingHandCursor)
        kok.addWidget(ust)

        self.yigin = QStackedWidget()
        kok.addWidget(self.yigin, 1)

        QShortcut(QKeySequence("Ctrl+S"), self, self._kisayol_kaydet)
        QShortcut(QKeySequence("Ctrl+PgDown"), self, lambda: self.gezin(1))
        QShortcut(QKeySequence("Ctrl+PgUp"), self, lambda: self.gezin(-1))
        # durumlar yazarken her tuşta değil, kısa bir aradan sonra yenilensin
        self._durum_zamani = QTimer(self, singleShot=True, interval=120)
        self._durum_zamani.timeout.connect(self._durumlari_yenile)

        self.canli, self._canli_son = None, {}         # rol -> Excel'de şu an görünen hal
        self._canli_zamani = QTimer(self, singleShot=True, interval=80)
        self._canli_zamani.timeout.connect(self._canli_guncelle)

        self.dosyalar = DosyalarSekmesi(metot, ayarlar)
        self.dosyalar.once_sor = self.kaydedilmemis_sor
        self.dosyalar.degisti.connect(self.ekranlari_kur)
        self.ekranlari_kur(ilk=True)

    # ------------------------------------------------------------------
    def _adim_ekle(self, ad, w, tur):
        self.adimlar.append({"ad": ad, "w": w, "tur": tur})
        self.yigin.addWidget(w)

    def ekranlari_kur(self, ilk=False):
        """Adımları (Özet + veri ekranları + Dosyalar) baştan kurar. Dosya yüklenince/kaldırılınca çağrılır."""
        if self.degisiklik_var and not self.kaydedilmemis_sor():
            return
        eski = None if ilk else self.acik_adim()
        eski_ad = eski["ad"] if eski else None
        self.metot.yenile()
        for rol in self.dosyalar.satirlar:            # Dosyalar'daki satırlar da güncel olsun
            self.dosyalar._satir_guncelle(rol)
        self.dosyalar._ekran_notu_yaz()
        while self.yigin.count():
            w = self.yigin.widget(0)
            self.yigin.removeWidget(w)
            if w is not self.dosyalar:
                w.deleteLater()
        self.veri_ekranlari, self.belgeler, self.adimlar = [], {}, []
        self.degisiklik_var = False

        veri = []
        for tanim in self.metot.ekranlar:
            rol = tanim["dosya"]
            gereken = tanim.get("gereken", rol)            # Word raporu hem Excel'i hem Word'ü ister
            try:
                if not self.metot.sablon_yolu(gereken):
                    rol = gereken
                    raise FileNotFoundError
                if rol not in self.belgeler:
                    self.belgeler[rol] = CalismaBelgesi(self.metot, self.ayarlar, rol)
                sinif = {"form": FormEkrani, "matris": MatrisEkrani,
                         "ara_kesinlik": AraKesinlikEkrani, "ara_kesinlik_blok": AraKesinlikBlokEkrani, "geri_kazanim": GeriKazanimEkrani,
                         "geri_kazanim_kisi": GeriKazanimKisiEkrani,
                         "ornekleme": OrneklemeEkrani, "toplam": ToplamEkrani, "kk": KKEkrani}.get(tanim.get("tur"), VeriEkrani)
                w = WordEkrani(tanim, self.belgeler[rol], self) if tanim.get("tur") == "word" else sinif(tanim, self.belgeler[rol])
                w.degisti.connect(self._degisti)
                w.gezin.connect(self.gezin)
                w.derisim_istendi.connect(self._derisim_degistir)
                self.veri_ekranlari.append(w)
            except FileNotFoundError:
                w = self._bilgi_ekrani("%s yüklenmedi" % self._rol_adi(rol),
                                       "Bu ekranı kullanmak için önce Dosyalar bölümünden %s yükleyin."
                                       % self._rol_adi(rol).lower())
            except Exception as e:  # dosya bozuk, şifre yanlış vb.
                w = self._bilgi_ekrani("Dosya açılamadı", str(e))
            veri.append((tanim["baslik"], w))
        for e in self.veri_ekranlari:                 # sonuç ekranı, önceki adımların durumuna bakar
            if hasattr(e, "onceki_adimlar"):
                e.onceki_adimlar = [x for x in self.veri_ekranlari if x is not e]
        self.ozet = None
        if self.veri_ekranlari:
            self.ozet = OzetEkrani(self.metot, self.veri_ekranlari)
            self.ozet.ac.connect(self._goster)
            self._adim_ekle("Özet", self.ozet, "ozet")
        for ad, w in veri:
            self._adim_ekle(ad, w, "veri")
        self._adim_ekle("Dosyalar", self.dosyalar, "dosyalar")
        for i, a in enumerate(self.adimlar):          # sayfa sonundaki önceki / sonraki düğmeleri
            if isinstance(a["w"], EkranIskeleti):
                sonra = self.adimlar[i + 1] if self.adimlar[i + 1]["tur"] == "veri" else None
                a["w"].gezinme_yaz(self.adimlar[i - 1]["ad"] if i else None, sonra["ad"] if sonra else None)

        self.adimlar_degisti.emit()
        # yeniden kurulunca aynı adımda kal; ilk açılışta Özet (dosya yoksa Dosyalar)
        ayni = next((a["w"] for a in self.adimlar if a["ad"] == eski_ad), None)
        self._goster(ayni or self.ozet or self.dosyalar)
        self._durum_yaz()

    def acik_adim(self):
        w = self.yigin.currentWidget()
        return next((a for a in self.adimlar if a["w"] is w), None)

    def adim_durumu(self, a):
        """Sol menüdeki işaret: 'uygun' | 'degil' | 'eksik' | 'bos' (Özet ve Dosyalar için None)"""
        w = a["w"]
        if a["tur"] != "veri":
            return None
        return w.durum()[0] if isinstance(w, EkranIskeleti) else "bos"

    def _durumlari_yenile(self):
        # Bir adım Excel'in satır/sütun sayısını değiştirdiyse hesap baştan kurulur; diğer adımlardaki
        # kaydedilmemiş değerler de yeniden hesaba katılsın
        no = sum(getattr(b, "yapi_no", 0) for b in self.belgeler.values())
        if no != getattr(self, "_yapi_no", None):
            for e in self.veri_ekranlari:
                e.belge.onizle(e.onizleme_girisleri())
            self._yapi_no = sum(getattr(b, "yapi_no", 0) for b in self.belgeler.values())
            w = self.yigin.currentWidget()
            if isinstance(w, EkranIskeleti):
                w.sonuclari_yenile()
        if self.ozet:
            self.ozet.yenile([e.durum() for e in self.veri_ekranlari])
        self.durum_degisti.emit()
        if self.canli:
            self._canli_zamani.start()

    def gezin(self, yon):
        """Önceki (-1) / sonraki (+1) adıma geçer."""
        a = self.acik_adim()
        i = self.adimlar.index(a) + yon if a else 0
        if 0 <= i < len(self.adimlar):
            self._goster(self.adimlar[i]["w"])

    def _rol_adi(self, rol):
        return ROL_ADLARI.get(rol, rol)

    def _bilgi_ekrani(self, baslik, metin):
        w = QWidget()
        l = QVBoxLayout(w)
        l.setContentsMargins(32, 40, 32, 28)
        b = QLabel(baslik)
        b.setObjectName("bolumBaslik")
        a = QLabel(metin)
        a.setObjectName("aciklama")
        a.setWordWrap(True)
        a.setMaximumWidth(560)
        d = QPushButton("Dosyalara git")
        d.setObjectName("ikinciDugme")
        d.setFixedWidth(200)
        d.clicked.connect(lambda: self._goster(self.dosyalar))
        l.addWidget(b)
        l.addWidget(a)
        l.addSpacing(12)
        l.addWidget(d)
        l.addStretch(1)
        return w

    def _goster(self, w):
        self.girisi_tamamla()
        self.yigin.setCurrentWidget(w)
        if isinstance(w, EkranIskeleti):
            w.sonuclari_yenile()   # başka adımda değişen değerler bu ekranın sonuçlarına da yansısın
        self._baslik_yaz()
        self._durumlari_yenile()
        x = self._canli_yeri()
        if self.canli and x and x[0] in self._canli_son:
            self.canli.git(*x)

    # ------------------------------------------------------------------
    # Canlı Excel (cekirdek/canli_excel.py)
    # ------------------------------------------------------------------
    def canli_ac_kapa(self):
        if self.canli:
            self.canli_kapat()
            return
        self.girisi_tamamla()
        self.canli = self.CANLI()
        self.canli.durum.connect(self._canli_durumu)
        self.canli.yeniden.connect(self._canli_yeniden)
        self.canli.elle.connect(self._canli_elle)
        QApplication.instance().aboutToQuit.connect(self.canli_kapat)
        self._canli_son = {}
        self.canli_dugme.setText("Excel açılıyor...")
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            self._canli_guncelle()
        finally:
            QApplication.restoreOverrideCursor()

    def canli_kapat(self):
        self._canli_zamani.stop()
        c, self.canli, self._canli_son = self.canli, None, {}
        if c:
            c.kapat(bekle=3)
            QApplication.instance().aboutToQuit.disconnect(self.canli_kapat)
        self.canli_dugme.setText("Excel'de canlı göster")

    def _canli_durumu(self, ne, yazi):
        if self.sender() is not self.canli:
            return
        if ne in ("acildi", "hazir"):
            self.canli_dugme.setText("Canlı Excel'i kapat")
        elif ne == "mesgul":
            self.canli_dugme.setText("Excel bekleniyor...")
        elif ne == "okunamiyor":
            self._durum_yaz(yazi, "hata")
        else:                                       # kullanıcı Excel'i kapattı ya da açılamadı
            self.canli_kapat()
            if ne == "hata":
                uyar(self, "Excel'de gösterilemiyor", yazi)

    def _canli_yeniden(self, rol, elle):
        if self.sender() is not self.canli:
            return
        self._canli_son.pop(rol, None)
        self._canli_zamani.start()
        if elle:
            self._canli_soyle("Excel'de satır, sütun ya da formül değişmişti, geri alındı. Kişi eklemek programdan yapılır.")

    def _canli_soyle(self, yazi):
        self._durum_yaz(yazi, "hata")
        self.canli.mesaj(yazi)

    def _canli_elle(self, rol, gelen):
        """Excel'de elle değiştirilen hücreler. Ekran, değerleri dosyadan okur gibi yeniden doldurulur; sonra gerçekten alıp
        almadığına bakılır. Alınmayan (formül, kopya hücre, sayı olmayan yazı) Excel'de eski haline döner."""
        if self.canli is None or self.sender() not in (None, self.canli) or rol not in self.belgeler:
            return
        if QApplication.activeModalWidget() is not None:           # ölçüm penceresi açıkken altındaki ekran değişmesin
            QTimer.singleShot(500, lambda: self._canli_elle(rol, gelen))
            return
        yeni = {h: canli_deger(x[0]) for h, x in gelen.items()}
        alinan, neden = {}, {}
        for e in self.veri_ekranlari:
            if e.tanim["dosya"] != rol or e.tanim.get("tur") == "word":
                continue
            try:
                bunun = {h: v for h, v in yeni.items() if h in e.canli_hucreler()}
            except Exception:
                continue
            for h in [h for h, v in bunun.items() if isinstance(v, str) and e.sayi_hucresi(h[1])]:
                neden[h] = "sayı olmalı"
                del bunun[h]
            if e.hatali and bunun:
                neden.update({h: "programda kırmızı hücre var, önce onu düzeltin" for h in bunun})
            elif bunun:
                a, n = self._canli_al(e, bunun)
                alinan.update(a)
                neden.update(n)
        try:
            deger = self._canli_hal(rol)[1]
        except Exception as h:
            hata_yaz(type(h), h, h.__traceback__)
            deger = {}
        son = self._canli_son.get(rol)
        if son:
            son[0].update({h: alinan[h] for h in alinan})
        geri = {h: deger.get(h, self.belgeler[rol].hesap.sabitler.get(h)) for h, x in gelen.items() if h not in alinan and (h in neden or x[1] or h in deger)}
        if geri:
            self.canli.geri(rol, geri)
        if alinan:                                                     # ör. =D5 yazdıysa yerine sonucu gelsin; aynıysa dokunulmaz
            self.canli.yaz(rol, alinan)
        self._canli_zamani.start()
        diger = [h for h in gelen if h not in alinan and h not in geri]
        if geri:
            h = min(geri, key=lambda x: (x not in neden, x))
            n = neden.get(h) or ("formül" if gelen[h][2] else "programda buradan değiştirilmiyor")
            self._canli_soyle("%s %s geri alındı: %s%s" % (h[0].strip(), h[1], n, ". Toplam %d hücre" % len(geri) if len(geri) > 1 else ""))
        elif diger and not alinan:
            self._canli_soyle("%s %s programda yok, oraya yazılan kaydedilmez" % (diger[0][0].strip(), diger[0][1]))

    def _canli_al(self, e, hucreler):
        """({alınan hücre: değer}, {alınmayan: neden})"""
        b, h = e.belge, e.belge.hesap
        deger = {k: v for x in self.veri_ekranlari if x.belge is b and x.tanim.get("tur") != "word" for k, v in x.canli_hucreler().items()}
        eski_s, eski_f, durum = dict(h.sabitler), dict(h.formuller), e.canli_sakla()

        def doldur(ek):
            h.sabitler.update({**deger, **ek})
            for k in {**deger, **ek}:                                  # bağı çözülmüş hücrede formül değil, ekrandaki değer okunsun
                h.formuller.pop(k, None)
            h.sonuc.clear()
            try:
                e.yukle()
            finally:
                h.formuller.clear()
                h.formuller.update(eski_f)
                h.sonuc.clear()
            e.canli_yerine_koy(durum)
        try:
            doldur(hucreler)
            neden = e.canli_engel(durum)
            simdi = {} if neden else e.canli_hucreler()
        except Exception as x:
            hata_yaz(type(x), x, x.__traceback__)
            neden, simdi = "program bu değeri okuyamadı", {}
        if neden:
            h.sabitler.clear()
            h.sabitler.update(eski_s)
            doldur({})
            e.sonuclari_yenile()
            return {}, {k: neden for k in hucreler}
        alinan = {k: v for k, v in hucreler.items() if k in simdi and canli_ayni(simdi[k], v)}
        for k in hucreler.keys() - alinan.keys():
            h.sabitler[k] = simdi.get(k, eski_s.get(k))
        if alinan:
            e.canli_degisti()
        e.sonuclari_yenile()
        return alinan, {}

    def _canli_yeri(self):
        """Açık adımın Excel'deki yeri: (rol, sayfa). Özet ve Dosyalar'da None."""
        w = self.yigin.currentWidget()
        t = getattr(w, "tanim", None) if w in self.veri_ekranlari else None
        if not t or t.get("tur") == "word":
            return None
        sayfa = t.get("sayfa") or next((b["sayfa"] for b in t.get("butceler", [])), None)
        return (t["dosya"], sayfa) if sayfa else None

    def _canli_hal(self, rol):
        """(yazılacak değerler, formüller): Excel'in ekrandaki değerlerle olması gereken hali"""
        g = {}
        for e in self.veri_ekranlari:
            if e.tanim["dosya"] == rol and e.tanim.get("tur") != "word":
                g.update(e.onizleme_girisleri() if e.hatali else e.girisler())
        f = self.belgeler[rol].hesap.formuller
        deger = {k: excel_tarihine(v) if isinstance(v, dt.date) else (None if v == "" else v) for k, v in g.items()}
        if rol in self._canli_son and any(e.hatali for e in self.veri_ekranlari):      # kırmızı hücre: Excel'de son geçerli değer dursun
            deger = {**self._canli_son[rol][0], **deger}
        return g, deger, {k: v for k, v in f.items() if k not in deger}

    def _canli_guncelle(self):
        """Ekrandaki son hali Excel penceresine gönderir. Sadece değişen hücreler gider; satır / sütun ya da formül
        değiştiyse (kişi eklenmesi gibi) kopya baştan yazılıp aynı yerde yeniden açılır."""
        if not self.canli or not self.belgeler:
            return
        yer = self._canli_yeri()
        for rol in ("mv", "kk"):
            if rol not in self.belgeler or not (rol in self._canli_son or (yer[0] if yer else "mv") == rol):
                continue
            try:
                g, deger, f = self._canli_hal(rol)
                son = self._canli_son.get(rol)
                b = self.belgeler[rol]
                if son is None or son[1] != f or son[0].keys() - deger.keys():
                    ham = sifrele(korumasiz(excel_hali(b, g)), b.paket.sifre)
                    self.canli.ac(rol, "%s %s" % (self.metot.ad, ROL_ADLARI[rol]) if rol == "kk" else self.metot.ad, ham, b.paket.sifre,
                                  yer[1] if yer and yer[0] == rol else None, sorted({k[0] for k in deger} | {k[0] for k in f}))
                else:
                    fark = {k: v for k, v in deger.items() if k not in son[0] or son[0][k] != v}
                    if not fark:
                        continue
                    self.canli.yaz(rol, fark, next((k for k in fark if yer == (rol, k[0])), None))
                self._canli_son[rol] = (deger, f)
            except Exception as h:
                hata_yaz(type(h), h, h.__traceback__)     # yarım girişte hesaplanamadıysa sonraki değişiklikte yeniden denenir

    def _baslik_yaz(self):
        a = self.acik_adim()
        ozet = a is not None and a["tur"] == "ozet"
        self.baslik.setText(self.metot.ad if ozet or not a else a["ad"])
        self.alt_baslik.setText(self.metot.kategori if ozet or not a else self.metot.ad)

    # ------------------------------------------------------------------
    def _degisti(self):
        self.degisiklik_var = True
        self._durum_yaz()
        self._durum_zamani.start()

    def _durum_yaz(self, mesaj=None, tur=None):
        ad = "durum"
        if mesaj:
            self.durum.setText(mesaj)
            ad = {"hata": "durumHata", "tamam": "durumTamam"}.get(tur, "durum")
        elif self.degisiklik_var:
            self.durum.setText("Kaydedilmedi")
            ad = "durumDegisti"
        else:
            b = self.belgeler.get("mv")
            self.durum.setText("")
            self.durum.setToolTip("Açık dosya: %s" % b.kaynak if b else "")
        stil_yenile(self.durum, ad=ad)
        if self.degisiklik_var:
            self.klasor_dugme.setVisible(False)
        self.geri_dugme.setVisible(self.degisiklik_var)
        self.kaydet_dugme.setEnabled(self.degisiklik_var)
        self.kaydet_dugme.setVisible(bool(self.veri_ekranlari))
        self.canli_dugme.setVisible(self.CANLI_VAR and bool(self.veri_ekranlari))

    def girisi_tamamla(self):
        """Yazılmakta olan hücre / kutu varsa yazılanı kabul eder (Enter'a basılmamış olsa da)."""
        w = QApplication.focusWidget()
        if isinstance(w, (QLineEdit, QAbstractSpinBox)) and self.isAncestorOf(w):
            w.clearFocus()

    def _kisayol_kaydet(self):
        self.girisi_tamamla()
        if self.degisiklik_var:
            self.kaydet()

    def disaridan_yenile(self):
        """Çalışma dosyası Excel'de değiştirilip kaydedildiyse ve burada kaydedilmemiş iş yoksa yeniden okur."""
        if not self.isVisible() or not self.veri_ekranlari or QApplication.activeModalWidget() is not None:
            return
        if not any(b.disarida_degisti() for b in self.belgeler.values()):
            return
        self.girisi_tamamla()
        if self.degisiklik_var:
            return                       # kaydederken sorulacak
        try:
            self.geri_al()
        except PermissionError:
            return                       # Excel o anda yazıyor; bir sonraki geçişte okunur
        except Exception:
            self.ekranlari_kur()         # dosyanın yapısı değişmiş: ekranlar baştan kurulsun, sorun varsa yazsın
            return
        self._durum_yaz("Dosya Excel'de değişmiş, yeni hali okundu")

    def kaydet(self):
        self.girisi_tamamla()
        if any(b.disarida_degisti() for b in self.belgeler.values()):
            c = secenek_sor(self, "Dosya başka yerde değişmiş", "Siz burada çalışırken Excel dosyası da değiştirilip "
                            "kaydedilmiş. Üzerine yazarsanız Excel'de yapılan o değişiklikler kaybolur.",
                            [("Vazgeç", None), ("Excel'dekini aç, buradakileri at", "oku"), ("Üzerine yaz", "yaz")])
            if c == "oku":
                self.geri_al()
            if c != "yaz":
                return
        for e in self.veri_ekranlari:
            if e.hatali:
                self._goster(e)
                self._durum_yaz("%s: sayı olmayan hücre var, kırmızı hücreleri düzeltin"
                                % e.tanim["baslik"], "hata")
                return
        for e in self.veri_ekranlari:
            engel = getattr(e, "kaydetme_engeli", lambda: None)()
            if engel:
                self._goster(e)
                self._durum_yaz("Kaydedilemedi: %s" % engel, "hata")
                return
        # aynı dosyaya giden girişler tek seferde yazılır
        girisler = {}
        for e in self.veri_ekranlari:
            girisler.setdefault(e.tanim["dosya"], {}).update(e.girisler())
        kaydedilen, kart = {}, girisler.pop("kk", None)
        try:
            for rol, g in girisler.items():
                kaydedilen[rol] = self.belgeler[rol].kaydet(g)
        except Exception as e:
            self._durum_yaz(str(e), "hata")
            return
        # Kalite kontrol kartı en son yazılır; değişmediyse dosyasına dokunulmaz
        kk_mesaj, kk_hata = None, False
        if kart:
            try:
                kaydedilen["kk"] = self.belgeler["kk"].kaydet(kart)
                kk_mesaj = "Kalite kontrol kartı da güncellendi"
            except Exception as h:              # M.V. Excel'i kaydedildi; sadece kart yazılamadı
                kk_mesaj, kk_hata = "Kart yazılamadı: %s" % h, True
        self.degisiklik_var = kk_hata       # kart yazılamadıysa Kaydet açık kalsın, kapatınca yeniden denenebilsin
        self._son_klasor = os.path.dirname(next(iter(kaydedilen.values()))) if kaydedilen else None
        # rastgele seçilen satırları (LOQ teyit) hatırla; açılışta aynı satırlar gösterilsin
        secimler = {e.tanim.get("id"): e.secilenler for e in self.veri_ekranlari if e.secim and e.secilenler}
        if secimler:
            self.metot.veri.setdefault("secimler", {}).update(secimler)
            self.metot.kaydet()
        # LOQ'da tabloya sığmayan / çıkarılan kişilere ait ölçümler (Kişiler düğmesi) bu bilgisayarda saklanır
        yedek = {e.tanim["id"]: e.yedek_sakla() for e in self.veri_ekranlari if getattr(e, "yedek", None)}
        if yedek != (self.metot.veri.get("loq_yedek") or {}):
            self.metot.veri["loq_yedek"] = yedek
            self.metot.kaydet()
        self._durum_yaz(("Excel kaydedildi. " if kk_hata else "Kaydedildi. ") + kk_mesaj if kk_mesaj else "Kaydedildi",
                        "hata" if kk_hata else "tamam")
        self.durum.setToolTip("\n".join(kaydedilen.values()))
        self.klasor_dugme.setVisible(True)
        for rol, yol in kaydedilen.items():
            if rol == "kk":
                self._belgeyi_yenile(rol)         # kart hep tek dosya; ekran kaydedilen halini okusun
            elif self.ayarlar["kayit_sekli"] == "yeni_kopya":
                # bir sonraki kayıt yine temiz şablondan başlasın; ekrandaki değerler aynen kalır
                self._belgeyi_yenile(rol, ekrani_yukle=False)
            else:
                self.belgeler[rol].kaynak = yol   # artık çalışma dosyası açık
        self._durumlari_yenile()
        self._gorevleri_bitir(True)

    def excel_icerikleri(self):
        """(M.V. Excel'i, kalite kontrol kartı): ekrandaki değerlerle hesaplanmış içerikler (Word raporu için)"""
        out = {}
        for rol, b in self.belgeler.items():
            g = {}
            for e in self.veri_ekranlari:
                if e.tanim["dosya"] == rol:
                    g.update(e.girisler())
            out[rol] = excel_hali(b, g)
        return out["mv"], out.get("kk")

    def _klasor_ac(self):
        k = getattr(self, "_son_klasor", None)
        metodun = metot_kayit_klasoru(self.ayarlar, self.metot.ad)
        klasor_ac(next((x for x in (k, metodun) if x and os.path.isdir(x)), self.ayarlar["kayit_klasoru"]))

    def _belgeyi_yenile(self, rol, ekrani_yukle=True):
        self.belgeler[rol] = CalismaBelgesi(self.metot, self.ayarlar, rol)
        for e in self.veri_ekranlari:
            if e.tanim["dosya"] == rol:
                e.belge = self.belgeler[rol]
                if ekrani_yukle:
                    e.yukle()
                else:
                    e.sonuclari_yenile()

    def gorevden_al(self, gorev, bitince, vazgecilince):
        """Analistin gönderdiği ölçümleri ilgili adıma yerleştirir. bitince: Excel kaydedilince; vazgecilince: Geri al'da çağrılır.
        Döner: yerleştirildi mi"""
        from cekirdek.sunucu import cihaz_dosyalari
        from .cihaz_penceresi import LoqPenceresi
        e = next((x for x in self.veri_ekranlari if x.tanim.get("id") == gorev["adim"]), None)
        if e is None:
            uyar(self, "Adım açılamadı", "Bu metotta LOQ adımı açık değil. Dosyalar bölümünden M.V. Excel'ini yükleyin.")
            return False
        self._goster(e)
        p = LoqPenceresi(e, cihaz_dosyalari(gorev["gonderim"]), kisi=gorev["kisa"])
        p.exec()
        if not p.secilen:
            return False
        p.yerlestir()
        self._gorev_sonrasi.append((bitince, vazgecilince))
        return True

    def _gorevleri_bitir(self, kaydedildi):
        bekleyen, self._gorev_sonrasi = self._gorev_sonrasi, []
        for bitince, vazgecilince in bekleyen:
            (bitince if kaydedildi else vazgecilince)()

    def geri_al(self):
        """Kaydedilmemiş değişiklikleri atar, dosyadaki son hali geri getirir."""
        self._gorevleri_bitir(False)
        for rol in list(self.belgeler):
            self._belgeyi_yenile(rol)
        self.degisiklik_var = False
        self._durum_yaz()
        self._durumlari_yenile()

    def kaydedilmemis_sor(self):
        """Kaydedilmemiş değişiklik varsa sorar. Devam edilebilirse True döner."""
        if self.isVisible():
            self.girisi_tamamla()
        if not self.degisiklik_var:
            return True
        c = kaydetme_sorusu(self, "%s için kaydedilmemiş değişiklikler var." % self.metot.ad)
        if c == "kaydet":
            self.kaydet()
            return not self.degisiklik_var
        if c == "atla":
            self.geri_al()      # ekranda da dosyadaki değerler dursun; yoksa geri dönünce kaydedilmiş sanılır
            return True
        return False

    # ------------------------------------------------------------------
    def _olcumleri_bosalt(self):
        if not self.veri_ekranlari or not sor(
                self, "Ölçümleri boşalt", "Bütün adımlardaki ölçümler silinir; analistler, gerçek değerler ve cihaz "
                "bilgileri kalır. Kaydet'e basana kadar Geri al ile dönebilirsiniz.", "Boşalt", tehlike=True):
            return
        for e in self.veri_ekranlari:
            e.temizle()
        self._degisti()
        self._goster(self.ozet)

    def _yeniden_adlandir(self):
        ad = metin_iste(self, "Yeniden adlandır", "", self.metot.ad, onay="Kaydet")
        ad = (ad or "").strip()
        if ad and ad != self.metot.ad:
            if ad_kullaniliyor(ad, haric=self.metot.kod):
                uyar(self, "Bu ad kullanılıyor", "%s adında bir metot var. Başka bir ad yazın." % ad)
                return
            try:
                metot_adini_degistir(self.metot, self.ayarlar, ad)
            except ValueError as h:
                uyar(self, "Ad değiştirilemedi", str(h))
                return
            self._son_klasor = None
            self._baslik_yaz()
            self.adi_degisti.emit()

    def _derisim_degistir(self):
        b = self.belgeler.get("mv")
        if b is None:
            uyar(self, "Derişimleri değiştir", "Önce Dosyalar bölümünden metot validasyon Excel'ini ekleyin.")
            return
        if not self.kaydedilmemis_sor():
            return
        simdi = []
        for x in derisim_basliklari(b.paket):
            m = re.match(r"\s*(\d+(?:[.,]\d+)?)\s*mg/L\s*$", x, re.I)
            simdi.append(float(m.group(1).replace(",", ".")) if m else None)
        if None in simdi or len(simdi) != 3:
            uyar(self, "Derişimleri değiştir", "Excel'deki derişim başlıkları '10 mg/L' gibi yazılmamış; Excel'den değiştirin.")
            return
        d = derisim_iste(self, "Derişimleri değiştir", "TA1, TÜ ve ANOVA sayfalarındaki başlıklar değişir; rapordaki cümleler de Word raporu "
                         "hazırlanınca değişir. Ölçümler ve formüller aynı kalır: Excel'deki %RSD uygunluk sınırı da kendiliğinden değişmez.",
                         simdi, "Değiştir")
        if not d or d == simdi:
            return
        try:
            self.metot.derisimleri_degistir(d, b.calisma_dosyasi_yolu() if self.ayarlar["kayit_sekli"] == "uzerine_yaz" else None)
        except OSError:
            uyar(self, "Derişimler değiştirilemedi", "Dosya Excel'de açık. Excel'i kapatıp yeniden deneyin.")
            return
        ac = getattr(self.sender(), "tanim", {}).get("id")          # TA1 / TÜ'den basıldıysa yine o adım açılsın
        self.ekranlari_kur()
        kk = next((e for e in self.veri_ekranlari if e.tanim.get("tur") == "kk"), None)
        if kk is not None and kk.derisim_degisti(simdi[1], d[1]):        # karttaki gerçek değer orta derişimdir; Kaydet'te yazılır
            self._degisti()
        w = next((e for e in self.veri_ekranlari if e.tanim.get("id") == ac), None)
        if w is not None:
            self._goster(w)

    def _kategori_degistir(self):
        from cekirdek.metotlar import kategorileri_listele
        kat = listeden_iste(self, "Kategorisini değiştir", "Listeden seçin ya da yeni bir ad yazın.",
                            kategorileri_listele(), self.metot.kategori)
        if kat and kat.strip():
            self.metot.kategori_degistir(kat)
            self._baslik_yaz()
            self.kategori_degisti.emit()

    def _sil(self):
        if not sor(self, "Metodu sil", "%s silinsin mi? Uygulamadaki kopyaları ve ayarları silinir. Kayıt "
                   "klasörünüzdeki dosyalar ve orijinal dosyalarınız silinmez.%s" % (
                       self.metot.ad, " Eşitlenen diğer bilgisayarlardan da kalkar." if self.ayarlar["esitleme"] else ""), "Sil", tehlike=True):
            return
        self.degisiklik_var = False
        self.silindi.emit()
