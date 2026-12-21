# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# AYARLAR EKRANI
#   1) Şablon dosyaları: bir kez yüklenir, sonra hep bunlar kullanılır
#   2) Kaydetme şekli: üzerine yaz / her kayıtta yeni kopya
#   3) Kayıt klasörü
# ---------------------------------------------------------------------------
import os
import subprocess
import sys

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (QWidget, QVBoxLayout, QHBoxLayout, QLabel, QPushButton, QFileDialog,
                               QRadioButton, QButtonGroup, QFrame, QInputDialog, QLineEdit,
                               QMessageBox, QScrollArea)

from cekirdek.belge import (ROL_ADLARI, SifreGerekli, sablon_yukle, sablon_kaldir, gorunen_ad)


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
    sablon_degisti = Signal()   # şablon yüklenince/kaldırılınca veri ekranları yeniden kurulur
    ayar_degisti = Signal()

    ACIKLAMA = {
        "mv": "Zorunlu. Veriler bu dosyaya yazılır.",
        "kk": "İsteğe bağlı. İlgili ekranlar eklendiğinde kullanılacak.",
        "word": "İsteğe bağlı. İlgili ekranlar eklendiğinde kullanılacak.",
    }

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
        kok.setContentsMargins(36, 30, 36, 30)
        kok.setSpacing(6)
        b = QLabel("Ayarlar")
        b.setObjectName("sayfaBaslik")
        kok.addWidget(b)
        kok.addSpacing(16)

        # ---- 1) Şablon dosyaları ----
        kok.addWidget(self._baslik("Şablon dosyaları",
                                   "Dosyaları bir kez yükleyin; uygulama kendi kopyasını saklar ve hep onu kullanır. "
                                   "Orijinal dosyalarınız değişmez."))
        self.satirlar = {}
        for rol in ("mv", "kk", "word"):
            kok.addWidget(self._sablon_satiri(rol))
        kok.addSpacing(28)

        # ---- 2) Kaydetme şekli ----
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
            a.setContentsMargins(28, 0, 0, 10)
            kok.addWidget(a)
        self.grup.buttonToggled.connect(self._kayit_sekli)
        kok.addSpacing(18)

        # ---- 3) Kayıt klasörü ----
        kok.addWidget(self._baslik("Kayıt klasörü", "Kaydedilen dosyalar buraya yazılır."))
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
        kok.addStretch(1)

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

    def _sablon_satiri(self, rol):
        w = QFrame()
        w.setObjectName("satir")
        l = QHBoxLayout(w)
        l.setContentsMargins(0, 12, 0, 12)
        sol = QVBoxLayout()
        sol.setSpacing(2)
        ad = QLabel(ROL_ADLARI[rol])
        ad.setObjectName("dosyaAd")
        dosya = QLabel()
        dosya.setWordWrap(True)
        sol.addWidget(ad)
        sol.addWidget(dosya)
        l.addLayout(sol, 1)
        yukle = QPushButton()
        yukle.setObjectName("ikinciDugme")
        yukle.clicked.connect(lambda _=False, r=rol: self._yukle(r))
        kaldir = QPushButton("Kaldır")
        kaldir.setObjectName("metinDugme")
        kaldir.clicked.connect(lambda _=False, r=rol: self._kaldir(r))
        l.addWidget(kaldir)
        l.addSpacing(10)
        l.addWidget(yukle)
        self.satirlar[rol] = (dosya, yukle, kaldir)
        self._satir_guncelle(rol)
        return w

    def _satir_guncelle(self, rol):
        dosya, yukle, kaldir = self.satirlar[rol]
        ad = gorunen_ad(self.ayarlar, rol) if self.ayarlar.sablon_yolu(rol) else None
        if ad:
            bilgi = (self.ayarlar["sablonlar"] or {}).get(rol, {})
            dosya.setText("%s   ·   %s tarihinde yüklendi" % (ad, bilgi.get("yuklenme", "")))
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
        filtre = "Word (*.docx)" if rol == "word" else "Excel (*.xlsx *.xlsm)"
        yol, _ = QFileDialog.getOpenFileName(self, ROL_ADLARI[rol] + " seçin", "", filtre)
        if not yol:
            return
        sifre = None
        while True:
            try:
                sablon_yukle(self.ayarlar, rol, yol, sifre)
                break
            except SifreGerekli:
                sifre, tamam = QInputDialog.getText(
                    self, "Şifreli dosya",
                    "%s şifreli. Dosyanın şifresini girin.\nŞifre bu bilgisayarda saklanır, bir daha sorulmaz." % os.path.basename(yol),
                    QLineEdit.Password)
                if not tamam:
                    return
            except Exception as e:  # yanlış dosya vb.
                QMessageBox.warning(self, "Yüklenemedi", str(e))
                return
        self._satir_guncelle(rol)
        self.sablon_degisti.emit()

    def _kaldir(self, rol):
        if QMessageBox.question(self, "Şablonu kaldır",
                                "%s şablonu kaldırılsın mı? Kayıt klasörünüzdeki dosyalar silinmez." % ROL_ADLARI[rol]
                                ) != QMessageBox.Yes:
            return
        sablon_kaldir(self.ayarlar, rol)
        self._satir_guncelle(rol)
        self.sablon_degisti.emit()

    def _kayit_sekli(self, dugme, secili):
        if secili:
            self.ayarlar["kayit_sekli"] = dugme.property("kod")
            self.ayar_degisti.emit()

    def _klasor_sec(self):
        k = QFileDialog.getExistingDirectory(self, "Kayıt klasörünü seçin", self.ayarlar["kayit_klasoru"])
        if k:
            self.ayarlar["kayit_klasoru"] = k
            self.klasor_etiket.setText(k)
            self.ayar_degisti.emit()
