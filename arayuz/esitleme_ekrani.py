# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# EŞİTLE VE GÜNCELLE
#   Üst kart: metotların sunucuyla eşitlenmesi. Durum, "Şimdi eşitle" düğmesi ve her metodun durumu.
#   Alt kart: programın sürümü, "Güncellemeye bak" / "Güncelle".
# İkisi de kendiliğinden çalışır; burası ne durumda olduğunu görmek ve elle başlatmak içindir.
# ---------------------------------------------------------------------------
import time

from PySide6.QtCore import QSize, Qt, Signal
from PySide6.QtWidgets import QFrame, QHBoxLayout, QLabel, QPushButton, QScrollArea, QVBoxLayout, QWidget

from .parcalar import durum_ikonu, stil_yenile


class EsitlemeEkrani(QWidget):
    esitle_istendi = Signal()
    ac_istendi = Signal()                    # eşitleme kapalı, açılsın
    giris_istendi = Signal()
    guncelleme_iste = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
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
        kok.setSizeConstraint(QVBoxLayout.SetMinimumSize)
        b = QLabel("Eşitle ve güncelle")
        b.setObjectName("sayfaBaslik")
        kok.addWidget(b)
        kok.addSpacing(12)
        k, self.durum, self.aciklama, self.esit_dugme = self._kart(kok, "Metotları eşitle", "anaDugme")
        self.esit_dugme.clicked.connect(self._bas)
        self.metotlar = QVBoxLayout()
        self.metotlar.setSpacing(0)
        k.addLayout(self.metotlar)
        kok.addSpacing(10)
        _k, self.surum_etiket, self.surum_alt, self.surum_dugme = self._kart(kok, "Programı güncelle", "ikinciDugme")
        self.surum_alt.setText("Program her açılışta yeni sürüme kendisi de bakar.")
        self.surum_dugme.clicked.connect(self.guncelleme_iste)
        kok.addStretch(1)
        self._is, self._imza = None, None

    @staticmethod
    def _kart(yer, baslik, tur):
        """Solda başlık, durum ve açıklama; sağda düğme"""
        kart = QFrame()
        kart.setObjectName("kart")
        kart.setMaximumWidth(760)
        k = QVBoxLayout(kart)
        k.setContentsMargins(20, 16, 20, 18)
        k.setSpacing(8)
        satir = QHBoxLayout()
        satir.setSpacing(16)
        sol = QVBoxLayout()
        sol.setSpacing(3)
        b = QLabel(baslik)
        b.setObjectName("bolumBaslik")
        durum, alt = QLabel(), QLabel()
        alt.setObjectName("aciklama")
        for x in (durum, alt):
            x.setWordWrap(True)
        for x in (b, durum, alt):
            sol.addWidget(x)
        satir.addLayout(sol, 1)
        d = QPushButton()
        d.setObjectName(tur)
        d.setCursor(Qt.PointingHandCursor)
        d.setMinimumWidth(170)
        satir.addWidget(d, 0, Qt.AlignVCenter)
        k.addLayout(satir)
        yer.addWidget(kart)
        return k, durum, alt, d

    def _bas(self):
        if self._is is not None:
            self._is.emit()

    def esitleme_yaz(self, girisli, lab, esitleyici):
        """Eşitleme kartını şimdiki duruma göre yazar"""
        ad, liste = "durum", []
        if not girisli:
            durum, alt, dugme, self._is = "Sunucuya giriş yapılmadı", "Metotları bilgisayarlar arasında eşitlemek için admin olarak girin.", "Giriş yap", self.giris_istendi
        elif lab:
            durum, alt, dugme, self._is = "Bu hesapta gerek yok", "İş panosu kendiliğinden yenilenir. Metotları sadece admin eşitler.", None, None
        elif esitleyici is None:
            durum, alt, dugme, self._is = "Eşitleme kapalı", "Açarsanız metotlar girdiğiniz her bilgisayarda aynı olur.", "Eşitlemeyi aç", self.ac_istendi
        else:
            e, self._is = esitleyici, self.esitle_istendi
            durum, alt, dikkat = e.yazi()
            ad = "uyariYazi" if dikkat else "durum" if e.calisiyor or not e.son else "durumTamam"
            if ad == "durumTamam":
                alt = "Son eşitleme %s. Kaydettikçe kendiliğinden gider." % time.strftime("%d.%m.%Y %H:%M:%S", e.son)
            elif e.calisiyor and not dikkat:
                alt = "Program açık kalsın, çalışmaya devam edebilirsiniz."
            dugme = "Karar ver" if e.sorulacak else "Şimdi eşitle"
            liste = e.metot_durumlari()
        self.durum.setText(durum)
        stil_yenile(self.durum, ad=ad)
        self.aciklama.setText(alt)
        self.esit_dugme.setVisible(dugme is not None)
        self.esit_dugme.setText(dugme or "")
        self.esit_dugme.setEnabled(not (esitleyici is not None and esitleyici.calisiyor))
        self._listeyi_yaz(liste)

    def _listeyi_yaz(self, liste):
        if liste == self._imza:
            return
        self._imza = liste
        while self.metotlar.count():
            w = self.metotlar.takeAt(0).widget()
            w.hide()
            w.deleteLater()
        for ad, yazi, simge in liste:
            w = QWidget()
            s = QHBoxLayout(w)
            s.setContentsMargins(0, 7, 0, 7)
            s.setSpacing(10)
            i = QLabel()
            i.setPixmap(durum_ikonu(simge).pixmap(QSize(16, 16)))
            s.addWidget(i)
            s.addWidget(QLabel(ad), 1)
            y = QLabel(yazi)
            y.setObjectName("aciklama")
            s.addWidget(y)
            c = QFrame()
            c.setObjectName("ayiriciInce")
            self.metotlar.addWidget(c)
            self.metotlar.addWidget(w)

    def guncelleme_yaz(self, metin, var=False, mesgul=False):
        self.surum_etiket.setText(metin)
        self.surum_dugme.setText("Güncelle" if var else "Güncellemeye bak")
        stil_yenile(self.surum_dugme, ad="anaDugme" if var else "ikinciDugme")
        self.surum_dugme.setEnabled(not mesgul)
