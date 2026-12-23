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
from PySide6.QtWidgets import (QWidget, QVBoxLayout, QHBoxLayout, QLabel, QPushButton, QFileDialog,
                               QRadioButton, QButtonGroup, QScrollArea, QFrame)


from cekirdek.belge import tasinacak_klasorler, klasorleri_tasi
from cekirdek.metotlar import metotlari_listele, ROL_ADLARI
from cekirdek.ortak import ortak_yolu
from .parcalar import secenek_sor, uyar, ortak_yukle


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
    ortak_degisti = Signal()
    guncelleme_iste = Signal()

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

        # ---- 0) Ortak Excel ----
        kok.addWidget(self._baslik("Ortak Excel'ler",
                                   "Bir kez yüklenir. Yeni metotlar bunların ölçümleri boş kopyalarıyla başlar. "
                                   "Değiştirirseniz başlanmış metotlar etkilenmez."))
        self.ortaklar = {}
        for rol in ("mv", "kk"):
            satir = QHBoxLayout()
            sol = QVBoxLayout()
            sol.setSpacing(1)
            ad = QLabel(ROL_ADLARI[rol])
            ad.setObjectName("dosyaAd")
            et = QLabel()
            et.setObjectName("aciklama")
            et.setWordWrap(True)
            sol.addWidget(ad)
            sol.addWidget(et)
            satir.addLayout(sol, 1)
            dg = QPushButton()
            dg.setObjectName("ikinciDugme")
            dg.clicked.connect(lambda _=False, r=rol: self._ortak_yukle(r))
            satir.addWidget(dg)
            kok.addLayout(satir)
            if rol == "mv":
                kok.addSpacing(8)
            self.ortaklar[rol] = (et, dg)
        self.ortak_yaz()
        dis_kok.addSpacing(10)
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
        dis_kok.addStretch(1)

    def guncelleme_yaz(self, metin, var=False, mesgul=False):
        self.surum_etiket.setText(metin)
        self.surum_dugme.setText("Güncelle" if var else "Şimdi bak")
        self.surum_dugme.setEnabled(not mesgul)

    def showEvent(self, e):
        super().showEvent(e)
        self.ortak_yaz()

    def ortak_yaz(self):
        for rol, (et, dg) in self.ortaklar.items():
            var = ortak_yolu(self.ayarlar, rol) is not None
            b = self.ayarlar["ortak_" + rol] or {}
            et.setText("%s, %s tarihinde yüklendi" % (b["dosya"], b["yuklenme"]) if var else "Henüz yüklenmedi.")
            dg.setText("Değiştir" if var else "Yükle")

    def _ortak_yukle(self, rol):
        if ortak_yukle(self, self.ayarlar, rol):
            self.ortak_yaz()
            self.ortak_degisti.emit()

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
