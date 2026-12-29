# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# AYARLAR EKRANI  (bütün metotlar için ortak ayarlar)
#   0) Ortak M.V. Excel'i: bir kez yüklenir, bütün yeni metotlar onunla başlar
#   1) Kaydetme şekli: üzerine yaz / her kayıtta yeni kopya
#   2) Kayıt klasörü: her metodun kayıtları burada kendi adını taşıyan alt klasöre gider
# Metotların dosyaları her metodun kendi sayfasındaki "Dosyalar" sekmesinden yüklenir.
# ---------------------------------------------------------------------------
import os
import subprocess
import sys

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (QCheckBox, QWidget, QVBoxLayout, QHBoxLayout, QLabel, QPushButton, QFileDialog,
                               QRadioButton, QButtonGroup, QScrollArea, QFrame)


from cekirdek.belge import tasinacak_klasorler, klasorleri_tasi
from cekirdek.metotlar import metotlari_listele
from cekirdek.sunucu import kodu_coz
from .parcalar import secenek_sor, sor, uyar


def klasor_ac(yol):
    """Windows Gezgini'nde klasörü açar."""
    os.makedirs(yol, exist_ok=True)
    if sys.platform.startswith("win"):
        os.startfile(yol)
    elif sys.platform == "darwin":
        subprocess.Popen(["open", yol])
    else:
        subprocess.Popen(["xdg-open", yol])


class AyarlarEkrani(QWidget):
    ayar_degisti = Signal()
    guncelleme_iste = Signal()
    sunucu_degisti = Signal()              # kod girildi / kaldırıldı
    giris_istendi = Signal()
    esitleme_istendi = Signal(bool)
    sifre_istendi = Signal(str, str)       # hesap, başlık

    def __init__(self, ayarlar, parent=None):
        super().__init__(parent)
        self.ayarlar = ayarlar

        dis = QVBoxLayout(self)
        dis.setContentsMargins(0, 0, 0, 0)
        kaydir = QScrollArea()
        kaydir.setWidgetResizable(True)
        dis.addWidget(kaydir)
        ic = QWidget()
        ic.setObjectName("kaydirIc")
        kaydir.setWidget(ic)

        kok = QVBoxLayout(ic)
        kok.setContentsMargins(32, 22, 32, 28)
        kok.setSpacing(6)
        dis_kok = kok
        kok.setSizeConstraint(QVBoxLayout.SetMinimumSize)
        b = QLabel("Ayarlar")
        b.setObjectName("sayfaBaslik")
        kok.addWidget(b)
        kok.addSpacing(12)
        kok = self._kart(dis_kok)

        # ---- 1) Kaydetme şekli ----
        kok.addWidget(self._baslik("Kaydetme şekli", "Kaydet'e bastığınızda dosyalar nasıl kaydedilsin?"))
        self.grup = QButtonGroup(self)
        for kod, ad, acik in (
            ("uzerine_yaz", "Çalışma dosyasının üzerine yaz",
             "Kayıt klasöründe tek bir güncel dosya olur. Uygulama açılınca en son girdiğiniz değerler gelir."),
            ("yeni_kopya", "Her kayıtta yeni kopya oluştur",
             "Şablon hep temiz kalır. Her kayıtta tarih ve saat eklenmiş yeni bir dosya oluşur."),
        ):
            rb = QRadioButton(ad)
            rb.setProperty("kod", kod)
            rb.setChecked(ayarlar["kayit_sekli"] == kod)
            self.grup.addButton(rb)
            kok.addWidget(rb)
            a = QLabel(acik)
            a.setObjectName("aciklama")
            a.setWordWrap(True)
            a.setContentsMargins(26, 0, 0, 8)
            kok.addWidget(a)
        self.grup.buttonToggled.connect(self._kayit_sekli)
        dis_kok.addSpacing(10)
        kok = self._kart(dis_kok)

        # ---- 2) Kayıt klasörü ----
        kok.addWidget(self._baslik("Kayıt klasörü",
                                   "Kaydedilen dosyalar buraya yazılır. Her metot kendi adını taşıyan bir alt klasöre kaydedilir."))
        satir = QHBoxLayout()
        self.klasor_etiket = QLabel(ayarlar["kayit_klasoru"])
        self.klasor_etiket.setTextInteractionFlags(Qt.TextSelectableByMouse)
        self.klasor_etiket.setWordWrap(True)
        satir.addWidget(self.klasor_etiket, 1)
        d1 = QPushButton("Değiştir")
        d1.setObjectName("ikinciDugme")
        d1.clicked.connect(self._klasor_sec)
        d2 = QPushButton("Klasörü aç")
        d2.setObjectName("ikinciDugme")
        d2.clicked.connect(lambda: klasor_ac(self.ayarlar["kayit_klasoru"]))
        satir.addWidget(d1)
        satir.addWidget(d2)
        kok.addLayout(satir)
        dis_kok.addSpacing(10)
        kok = self._kart(dis_kok)

        # ---- 3) Güncelleme ----
        kok.addWidget(self._baslik("Güncelleme", "Program her açılışta yeni sürüm olup olmadığına kendisi bakar."))
        satir = QHBoxLayout()
        self.surum_etiket = QLabel()
        self.surum_etiket.setWordWrap(True)
        satir.addWidget(self.surum_etiket, 1)
        self.surum_dugme = QPushButton("Şimdi bak")
        self.surum_dugme.setObjectName("ikinciDugme")
        self.surum_dugme.clicked.connect(self.guncelleme_iste)
        satir.addWidget(self.surum_dugme)
        kok.addLayout(satir)
        dis_kok.addSpacing(10)

        # ---- 4) Sunucu ----
        kok = self._kart(dis_kok)
        kok.addWidget(self._baslik("Sunucu", "Admin görev açar, laboratuvar ölçümü gönderir. Bağlantı kodunu sunucu kurulunca alırsınız."))
        self.sunucu_ic = QVBoxLayout()
        self.sunucu_ic.setSpacing(8)
        kok.addLayout(self.sunucu_ic)
        dis_kok.addStretch(1)
        self.oturum = None                      # ana pencere yazar: girişliyse sunucunun giriş cevabı
        self.sunucuyu_ciz()

    # ------------------------------------------------------------------
    # Sunucu
    # ------------------------------------------------------------------
    def sunucuyu_ciz(self):
        while self.sunucu_ic.count():
            w = self.sunucu_ic.takeAt(0).widget()
            if w is not None:
                w.hide()
                w.deleteLater()
        ic = QWidget()
        k = QVBoxLayout(ic)
        k.setContentsMargins(0, 0, 0, 0)
        k.setSpacing(8)
        self.sunucu_ic.addWidget(ic)

        def dugme(yazi, islem, tur="ikinciDugme"):
            d = QPushButton(yazi)
            d.setObjectName(tur)
            d.clicked.connect(lambda: islem())
            return d
        kod, satir = self.ayarlar["sunucu_kodu"], QHBoxLayout()
        k.addLayout(satir)
        if not kod:
            satir.addWidget(QLabel("Kullanılmıyor."), 1)
            satir.addWidget(dugme("Bağlantı kodunu gir", self._kod_gir))
            return
        try:
            a = kodu_coz(kod)
            satir.addWidget(QLabel("Adres: %s, port %d" % (a["a"], a["p"])), 1)
        except ValueError:
            satir.addWidget(QLabel("Bağlantı kodu bozuk."), 1)
        satir.addWidget(dugme("Kodu değiştir", self._kod_gir))
        satir.addWidget(dugme("Kaldır", self._kod_kaldir, "metinDugmeTehlike"))
        satir = QHBoxLayout()
        k.addLayout(satir)
        if self.oturum is None:
            satir.addWidget(QLabel("Giriş yapılmadı, program sunucusuz çalışıyor."), 1)
            satir.addWidget(dugme("Giriş yap", self.giris_istendi.emit))
            return
        satir.addWidget(QLabel("Giriş yapan: %s" % self.oturum["ad"]), 1)
        a = QCheckBox("Pencereyi kapatınca saatin yanında açık kalsın, bildirimler gelsin")
        a.setChecked(self.ayarlar["arka_plan"])
        a.toggled.connect(self._arka_plan)
        k.addWidget(a)
        if self.oturum["rol"] == "admin":
            e = QCheckBox("Metotları sunucuyla eşitle: her bilgisayarda kaldığınız yerden devam edin")
            e.setChecked(bool(self.ayarlar["esitleme"]))
            e.toggled.connect(self.esitleme_istendi.emit)
            k.addWidget(e)
            satir = QHBoxLayout()
            satir.addWidget(QLabel("Hesap şifreleri"), 1)
            satir.addWidget(dugme("Kendi şifrem", lambda: self.sifre_istendi.emit(self.oturum["kullanici"], "Kendi şifreniz")))
            satir.addWidget(dugme("Lab şifresi", lambda: self.sifre_istendi.emit("lab", "Laboratuvar şifresi")))
            k.addLayout(satir)

    def _arka_plan(self, acik):
        self.ayarlar["arka_plan"] = acik

    def _kod_yaz(self, kod):
        self.ayarlar.veri.update(sunucu_kodu=kod, sunucu_oturum=None, sunucu_gorulen=[], sunucusuz=not kod)
        self.ayarlar.kaydet()
        self.sunucu_degisti.emit()

    def _kod_gir(self):
        from .giris_ekrani import BaglantiKodu
        p = BaglantiKodu(self, lambda kod: (kodu_coz(kod), kod)[1])
        p.exec()
        if p.secilen:
            self._kod_yaz(p.sonuc)

    def _kod_kaldir(self):
        if sor(self, "Sunucuyu kaldır", "Bu bilgisayarda görevler görünmez olur, metotlarınız ve kayıtlarınız durur. "
               "Sunucudaki bilgiler silinmez.", "Kaldır", tehlike=True):
            self._kod_yaz("")

    def guncelleme_yaz(self, metin, var=False, mesgul=False):
        self.surum_etiket.setText(metin)
        self.surum_dugme.setText("Güncelle" if var else "Şimdi bak")
        self.surum_dugme.setEnabled(not mesgul)

    @staticmethod
    def _kart(dis):
        """Ayar grubu için beyaz kart; içine eklenecek yerleşimi döner."""
        k = QFrame()
        k.setObjectName("kart")
        k.setMaximumWidth(760)
        l = QVBoxLayout(k)
        l.setContentsMargins(20, 16, 20, 18)
        l.setSpacing(6)
        dis.addWidget(k)
        return l

    # ------------------------------------------------------------------
    def _baslik(self, metin, aciklama):
        w = QWidget()
        l = QVBoxLayout(w)
        l.setContentsMargins(0, 0, 0, 8)
        l.setSpacing(2)
        b = QLabel(metin)
        b.setObjectName("bolumBaslik")
        a = QLabel(aciklama)
        a.setObjectName("aciklama")
        a.setWordWrap(True)
        l.addWidget(b)
        l.addWidget(a)
        return w

    def _kayit_sekli(self, dugme, secili):
        if secili:
            self.ayarlar["kayit_sekli"] = dugme.property("kod")
            self.ayar_degisti.emit()

    def _klasor_sec(self):
        k = QFileDialog.getExistingDirectory(self, "Kayıt klasörünü seçin", self.ayarlar["kayit_klasoru"])
        k = os.path.normpath(k) if k else ""
        if k and k != os.path.normpath(self.ayarlar["kayit_klasoru"]):
            # eski kayıtlar da yeni yere gelsin; yoksa program orada dosya bulamaz ve şablondan başlar
            try:
                cift = tasinacak_klasorler(self.ayarlar, [m.ad for m in metotlari_listele()], k)
                if cift:
                    c = secenek_sor(self, "Kayıtlar taşınsın mı?", "Eski klasörde %d metodun kayıtları var. Taşırsanız "
                                    "kaldığınız yerden devam edersiniz. Taşımazsanız program yüklediğiniz ilk Excel'den "
                                    "başlar, eski kayıtlar yerinde durur." % len(cift),
                                    [("Vazgeç", None), ("Taşımadan değiştir", "birak"), ("Taşı", "tasi")])
                    if c is None:
                        return
                    if c == "tasi":
                        klasorleri_tasi(cift)
            except ValueError as h:
                uyar(self, "Klasör değiştirilemedi", str(h))
                return
            self.ayarlar["kayit_klasoru"] = k
            self.klasor_etiket.setText(k)
            self.ayar_degisti.emit()
