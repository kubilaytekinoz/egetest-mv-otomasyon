# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# PERSONEL EKRANI
# Analizi yapan kişiler burada bir kez eklenir; veri ekranlarında listeden seçilir.
# Ad soyad yazılınca kısaltma kendiliğinden oluşur (Mert Akın -> MA),
# istenirse elle değiştirilebilir (ör. Sema Tan Sönmez -> ST).
# ---------------------------------------------------------------------------
from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (QWidget, QVBoxLayout, QHBoxLayout, QLabel, QPushButton, QLineEdit,
                               QFrame, QScrollArea)

from cekirdek.personel import kisaltma_uret, personel_listesi, personel_ekle, personel_sil
from .parcalar import sor


class PersonelEkrani(QWidget):
    degisti = Signal()   # liste değişince veri ekranlarındaki seçim kutuları yenilensin

    def __init__(self, ayarlar, parent=None):
        super().__init__(parent)
        self.ayarlar = ayarlar
        self.girisler = lambda: None       # ana pencere verir: ortak çalışmada {kısaltma: kişi}, yoksa None
        self.giris_ver = None              # admin "Giriş bilgisi" deyince çağrılır
        self._kisa_elle = False   # kullanıcı kısaltmayı elle değiştirdi mi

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

        b = QLabel("Personel")
        b.setObjectName("sayfaBaslik")
        kok.addWidget(b)
        a = QLabel("Analizi yapan kişileri bir kez ekleyin; veri ekranlarında listeden seçilir. "
                   "Excel'e adın kısaltması yazılır.")
        a.setObjectName("aciklama")
        a.setWordWrap(True)
        a.setMaximumWidth(640)
        kok.addWidget(a)
        kok.addSpacing(18)

        # ---- ekleme kartı ----
        kart = QFrame()
        kart.setObjectName("bilgiKart")
        kart.setMaximumWidth(640)
        kl = QHBoxLayout(kart)
        kl.setContentsMargins(20, 14, 20, 16)
        kl.setSpacing(16)
        k1 = QVBoxLayout()
        e1 = QLabel("Ad soyad")
        e1.setObjectName("alanEtiket")
        self.ad = QLineEdit()
        self.ad.setPlaceholderText("ör. Mehmet Ali Kaya")
        self.ad.textEdited.connect(self._ad_yaziliyor)
        self.ad.returnPressed.connect(self._ekle)
        k1.addWidget(e1)
        k1.addWidget(self.ad)
        kl.addLayout(k1, 1)
        k2 = QVBoxLayout()
        e2 = QLabel("Kısaltma")
        e2.setObjectName("alanEtiket")
        self.kisa = QLineEdit()
        self.kisa.setFixedWidth(90)
        self.kisa.textEdited.connect(lambda _t: setattr(self, "_kisa_elle", True))
        self.kisa.returnPressed.connect(self._ekle)
        k2.addWidget(e2)
        k2.addWidget(self.kisa)
        kl.addLayout(k2)
        k3 = QVBoxLayout()
        k3.addStretch(1)
        ekle = QPushButton("Ekle")
        ekle.setObjectName("anaDugme")
        ekle.clicked.connect(self._ekle)
        k3.addWidget(ekle)
        kl.addLayout(k3)
        kok.addWidget(kart)
        self.hata = QLabel()
        self.hata.setObjectName("durumHata")
        self.hata.setVisible(False)
        kok.addWidget(self.hata)
        kok.addSpacing(20)

        # ---- liste ----
        self.liste_baslik = QLabel()
        self.liste_baslik.setObjectName("bolumBaslik")
        kok.addWidget(self.liste_baslik)
        kok.addSpacing(6)
        self.liste = QVBoxLayout()
        self.liste.setSpacing(0)
        self.liste.setContentsMargins(20, 4, 12, 4)
        lw = QFrame()
        lw.setObjectName("kart")
        lw.setLayout(self.liste)
        lw.setMaximumWidth(640)
        kok.addWidget(lw)
        kok.addStretch(1)
        self.listeyi_ciz()

    def _ad_yaziliyor(self, metin):
        # kullanıcı kısaltmaya elle dokunmadıysa addan otomatik üret
        if not self._kisa_elle:
            self.kisa.setText(kisaltma_uret(metin))

    def _ekle(self):
        try:
            personel_ekle(self.ayarlar, self.ad.text(), self.kisa.text().strip() or None)
        except ValueError as e:
            self.hata.setText(str(e))
            self.hata.setVisible(True)
            return
        self.hata.setVisible(False)
        self.ad.clear()
        self.kisa.clear()
        self._kisa_elle = False
        self.ad.setFocus()
        self.listeyi_ciz()
        self.degisti.emit()

    def _sil(self, p):
        if not sor(self, "Personeli sil", "%s (%s) listeden silinsin mi? Excel dosyalarındaki kayıtlar değişmez."
                   % (p["ad"], p["kisa"]), "Sil", tehlike=True):
            return
        personel_sil(self.ayarlar, p["kisa"])
        self.listeyi_ciz()
        self.degisti.emit()

    def listeyi_ciz(self):
        while self.liste.count():
            w = self.liste.takeAt(0).widget()
            if w is not None:
                w.setParent(None)
                w.deleteLater()
        kisiler = personel_listesi(self.ayarlar)
        self.liste_baslik.setText("Kayıtlı personel (%d)" % len(kisiler))
        if not kisiler:
            bos = QLabel("Henüz personel eklenmedi.")
            bos.setObjectName("dosyaYok")
            bos.setContentsMargins(0, 12, 0, 12)
            self.liste.addWidget(bos)
            return
        girisler = self.girisler()               # admin ise kişilerin kullanıcı adları da görünür
        for i, p in enumerate(kisiler):
            if i:
                c = QFrame()
                c.setObjectName("ayiriciInce")
                self.liste.addWidget(c)
            satir = QFrame()
            l = QHBoxLayout(satir)
            l.setContentsMargins(0, 10, 0, 10)
            kisa = QLabel(p["kisa"])
            kisa.setObjectName("kisaltmaRozet")
            kisa.setFixedSize(56, 28)
            kisa.setAlignment(Qt.AlignCenter)
            l.addWidget(kisa)
            l.addSpacing(10)
            l.addWidget(QLabel(p["ad"]), 1)
            k = (girisler or {}).get(p["kisa"])
            if k is not None:
                e = QLabel("%s%s" % (k["kullanici"], ", admin" if k.get("admin") else "") if k.get("sifre") else "Şifresi yok")
                e.setObjectName("ipucu" if k.get("sifre") else "uyariYazi")
                l.addWidget(e)
                l.addSpacing(8)
                d = QPushButton("Giriş bilgisi" if k.get("sifre") else "Şifre ver")
                d.setObjectName("metinDugme")
                d.clicked.connect(lambda _=False, x=k: self.giris_ver(x))
                l.addWidget(d)
            sil = QPushButton("Sil")
            sil.setObjectName("metinDugmeTehlike")
            sil.clicked.connect(lambda _=False, x=p: self._sil(x))
            l.addWidget(sil)
            self.liste.addWidget(satir)
