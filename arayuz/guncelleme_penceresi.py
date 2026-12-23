# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# GÜNCELLEME ARAYÜZÜ: arka planda bakar, indirirken ilerlemeyi gösterir. Asıl iş cekirdek/guncelleme.py
# ---------------------------------------------------------------------------
from PySide6.QtCore import QThread, Signal, Qt
from PySide6.QtWidgets import QDialog, QVBoxLayout, QHBoxLayout, QLabel, QPushButton, QProgressBar

from cekirdek import guncelleme as gn


class Bakici(QThread):
    """Yeni sürüm var mı? Pencereyi dondurmadan sorar."""
    bulundu = Signal(object)      # surum.json içeriği
    olmadi = Signal(str)

    def run(self):
        try:
            self.bulundu.emit(gn.son_surum())
        except gn.GuncellemeHatasi as h:
            self.olmadi.emit(str(h))


class _Indirici(QThread):
    ilerledi = Signal(int)
    bitti = Signal(object, str)   # indirilen yol (vazgeçildiyse None), hata

    def __init__(self, bilgi, parent=None):
        super().__init__(parent)
        self.bilgi, self.vazgec = bilgi, False

    def run(self):
        son = [-1]

        def ilerleme(oran):
            y = int(oran * 100)
            if y != son[0]:
                son[0] = y
                self.ilerledi.emit(y)
            return not self.vazgec
        try:
            self.bitti.emit(gn.indir(self.bilgi, ilerleme), "")
        except gn.GuncellemeHatasi as h:
            self.bitti.emit(None, str(h))


class GuncellemePenceresi(QDialog):
    """Yenilikler, 'Güncelle' düğmesi ve indirme çubuğu. Kabul edilirse yeni exe yerine konmuştur."""

    def __init__(self, bilgi, surum, once, parent=None):
        super().__init__(parent)
        self.bilgi, self.once, self.indirici = bilgi, once, None
        self.setWindowTitle("Güncelleme")
        self.setMinimumWidth(460)
        l = QVBoxLayout(self)
        l.setContentsMargins(24, 22, 24, 20)
        l.setSpacing(8)
        b = QLabel("Sürüm %s hazır" % bilgi["surum"])
        b.setObjectName("bolumBaslik")
        l.addWidget(b)
        a = QLabel("Kullandığınız sürüm %s. İndirme %d MB. Güncellenince program kendiliğinden yeniden açılır; "
                   "kayıtlarınız ve ayarlarınız olduğu gibi kalır." % (surum, max(1, round(bilgi["boyut"] / 1048576))))
        a.setObjectName("aciklama")
        a.setWordWrap(True)
        l.addWidget(a)
        if bilgi["notlar"]:
            l.addSpacing(6)
            n = QLabel("\n".join("•  " + x for x in bilgi["notlar"]))
            n.setTextFormat(Qt.PlainText)
            n.setWordWrap(True)
            l.addWidget(n)
        l.addSpacing(8)
        self.cubuk = QProgressBar()
        self.cubuk.setObjectName("payCubugu")
        self.cubuk.setRange(0, 100)
        self.cubuk.setTextVisible(False)
        self.durum = QLabel()
        self.durum.setObjectName("ipucu")
        self.durum.setWordWrap(True)
        l.addWidget(self.cubuk)
        l.addWidget(self.durum)
        self.cubuk.setVisible(False)
        self.durum.setVisible(False)
        s = QHBoxLayout()
        s.setSpacing(8)
        s.addStretch(1)
        self.vaz = QPushButton("Daha sonra", self)
        self.vaz.setObjectName("ikinciDugme")
        self.vaz.setAutoDefault(False)
        self.vaz.clicked.connect(self.reject)
        self.tamam = QPushButton("Güncelle", self)
        self.tamam.setObjectName("anaDugme")
        self.tamam.setDefault(True)
        self.tamam.clicked.connect(self._basla)
        for d in (self.vaz, self.tamam):
            d.setCursor(Qt.PointingHandCursor)
            s.addWidget(d)
        l.addLayout(s)

    def _basla(self):
        if not self.once():               # kaydedilmemiş iş varsa önce o sorulur
            return
        self.tamam.setEnabled(False)
        self.vaz.setText("Vazgeç")
        self.cubuk.setValue(0)
        self.cubuk.setVisible(True)
        self._yaz("İndiriliyor")
        self.indirici = _Indirici(self.bilgi, self)
        self.indirici.ilerledi.connect(self._ilerledi)
        self.indirici.bitti.connect(self._bitti)
        self.indirici.start()

    def _yaz(self, metin):
        self.durum.setText(metin)
        self.durum.setVisible(True)

    def _ilerledi(self, y):
        self.cubuk.setValue(y)
        self._yaz("İndiriliyor, %%%d" % y)

    def _bitti(self, yol, hata):
        self.indirici.wait()
        self.indirici = None
        if yol and not hata:
            try:
                gn.yerine_koy(yol)
                self.accept()
                return
            except gn.GuncellemeHatasi as h:
                hata = str(h)
        if not hata:                      # vazgeçildi
            super().reject()
            return
        self.cubuk.setVisible(False)
        self._yaz(hata)
        self.vaz.setText("Kapat")
        self.tamam.setText("Yeniden dene")
        self.tamam.setEnabled(True)

    def reject(self):
        if self.indirici is not None:
            self.indirici.vazgec = True
            self._yaz("Durduruluyor")
            return
        super().reject()
