# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# ÖZET EKRANI
# Bir metoda girince ilk açılan sayfa: bütün adımlar (LOQ tayini, LOQ doğrulaması, TA1 ...) tek listede,
# her birinin durumu ve en önemli sonucuyla. Satıra tıklayınca o adım açılır.
# ---------------------------------------------------------------------------
from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (QWidget, QVBoxLayout, QHBoxLayout, QLabel, QFrame, QScrollArea,
                               QProgressBar, QPushButton)

from .parcalar import durum_ikonu, ikon, stil_yenile

GENISLIK = 860


class OzetSatiri(QFrame):
    tiklandi = Signal()

    def __init__(self, ad, parent=None):
        super().__init__(parent)
        self.setObjectName("ozetSatir")
        self.setCursor(Qt.PointingHandCursor)
        self.setFocusPolicy(Qt.StrongFocus)      # Tab ile gezilir, Enter ile açılır
        l = QHBoxLayout(self)
        l.setContentsMargins(20, 14, 16, 14)
        l.setSpacing(16)
        self.im = QLabel()
        self.im.setFixedSize(22, 22)
        l.addWidget(self.im)
        y = QVBoxLayout()
        y.setSpacing(1)
        a = QLabel(ad)
        a.setObjectName("ozetAd")
        self.durum = QLabel()
        self.durum.setObjectName("ozetDurum")
        y.addWidget(a)
        y.addWidget(self.durum)
        l.addLayout(y, 1)
        s = QVBoxLayout()
        s.setSpacing(0)
        self.sonuc_ad = QLabel()
        self.sonuc_ad.setObjectName("ipucu")
        self.sonuc_ad.setAlignment(Qt.AlignRight)
        self.sonuc = QLabel()
        self.sonuc.setObjectName("ozetDeger")
        self.sonuc.setAlignment(Qt.AlignRight)
        s.addWidget(self.sonuc_ad)
        s.addWidget(self.sonuc)
        l.addLayout(s)
        ok = QLabel()
        ok.setPixmap(ikon("sag").pixmap(16, 16))
        l.addWidget(ok)

    def yaz(self, durum, metin, sonuc):
        self.im.setPixmap(durum_ikonu(durum, 22).pixmap(22, 22))
        self.durum.setText(metin)
        stil_yenile(self.durum, durum=durum)
        self.sonuc_ad.setText(sonuc[0] if sonuc else "")
        self.sonuc.setText(sonuc[1] if sonuc else "")

    def mouseReleaseEvent(self, e):
        if e.button() == Qt.LeftButton and self.rect().contains(e.position().toPoint()):
            self.tiklandi.emit()

    def keyPressEvent(self, e):
        if e.key() in (Qt.Key_Return, Qt.Key_Enter, Qt.Key_Space):
            self.tiklandi.emit()
        else:
            super().keyPressEvent(e)


class OzetEkrani(QWidget):
    """ekranlar: [veri ekranı, ...];  ac(ekran) ile adım açılır."""
    ac = Signal(object)

    def __init__(self, metot, ekranlar, parent=None):
        super().__init__(parent)
        self.ekranlar = ekranlar
        dis = QVBoxLayout(self)
        dis.setContentsMargins(0, 0, 0, 0)
        kaydir = QScrollArea()
        kaydir.setWidgetResizable(True)
        dis.addWidget(kaydir)
        ic = QWidget()
        ic.setObjectName("kaydirIc")
        kaydir.setWidget(ic)
        ik = QHBoxLayout(ic)
        ik.setContentsMargins(32, 28, 32, 28)
        g = QWidget()
        g.setMaximumWidth(GENISLIK)
        ik.addWidget(g, 1)
        ik.addStretch(0)
        kok = QVBoxLayout(g)
        kok.setContentsMargins(0, 0, 0, 0)
        kok.setSpacing(10)

        ust = QHBoxLayout()
        ust.setSpacing(20)
        sol = QVBoxLayout()
        sol.setSpacing(10)
        self.cumle = QLabel()
        self.cumle.setObjectName("bolumBaslik")
        self.cubuk = QProgressBar()
        self.cubuk.setObjectName("ilerleme")
        self.cubuk.setTextVisible(False)
        self.cubuk.setRange(0, max(1, len(ekranlar)))
        sol.addWidget(self.cumle)
        sol.addWidget(self.cubuk)
        ust.addLayout(sol, 1)
        self.devam = QPushButton()
        self.devam.setObjectName("ikinciDugme")
        self.devam.setCursor(Qt.PointingHandCursor)
        self.devam.clicked.connect(lambda: self.ac.emit(self._siradaki))
        ust.addWidget(self.devam, 0, Qt.AlignBottom)
        kok.addLayout(ust)
        kok.addSpacing(12)

        kart = QFrame()
        kart.setObjectName("kart")
        kl = QVBoxLayout(kart)
        kl.setContentsMargins(1, 6, 1, 6)
        kl.setSpacing(0)
        self.satirlar = []
        for i, e in enumerate(ekranlar):
            if i:
                c = QFrame()
                c.setObjectName("ayiriciInce")
                kl.addWidget(c)
            s = OzetSatiri(e.tanim["baslik"])
            s.tiklandi.connect(lambda x=e: self.ac.emit(x))
            kl.addWidget(s)
            self.satirlar.append(s)
        kok.addWidget(kart)
        kok.addStretch(1)
        self._siradaki = ekranlar[0] if ekranlar else None

    def yenile(self, durumlar):
        """durumlar: her ekran için (durum, metin)"""
        tamam = sum(d == "uygun" for d, _ in durumlar)
        kotu = sum(d == "degil" for d, _ in durumlar)
        n = len(durumlar)
        if tamam == n:
            self.cumle.setText("Bütün adımlar tamam")
        elif kotu:
            self.cumle.setText("%d adımın %d tanesi tamam, %d adım kontrol istiyor" % (n, tamam, kotu))
        else:
            self.cumle.setText("%d adımın %d tanesi tamam" % (n, tamam))
        self.cubuk.setValue(tamam)
        for s, e, (d, m) in zip(self.satirlar, self.ekranlar, durumlar):
            s.yaz(d, m, e.ana_sonuc() if d in ("uygun", "degil") else None)
        kalan = [e for e, (d, _) in zip(self.ekranlar, durumlar) if d != "uygun"]
        self._siradaki = kalan[0] if kalan else None
        self.devam.setVisible(bool(kalan))
        if kalan:
            self.devam.setText("Devam et: %s" % kalan[0].tanim["baslik"])
