# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# GİRİŞ  (sadece ortak klasör seçiliyse)
#   GirisEkrani     : program bununla açılır; kullanıcı adı ve şifre
#   IlkKurulum      : ortak çalışmayı başlatan admin kendi kullanıcı adını ve şifresini belirler
#   GirisBilgisi    : admin, Personel sayfasından kişilere kullanıcı adı ve şifre verir
# ---------------------------------------------------------------------------
from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import QCheckBox, QComboBox, QFrame, QHBoxLayout, QLabel, QLineEdit, QPushButton, QVBoxLayout, QWidget

from cekirdek import ortak as o
from .parcalar import _Pencere


def _alan(yer, ad, kutu):
    e = QLabel(ad)
    e.setObjectName("alanEtiket")
    yer.addWidget(e)
    yer.addWidget(kutu)
    yer.addSpacing(6)
    return kutu


def _uyari(yer):
    u = QLabel()
    u.setObjectName("durumHata")
    u.setWordWrap(True)
    u.setVisible(False)
    yer.addWidget(u)
    return u


class GirisEkrani(QWidget):
    girildi = Signal(object, bool)          # kişi, oturum açık kalsın mı
    kur_istendi = Signal()                  # hiç admin şifresi yok: ilk kurulum
    kes_istendi = Signal()                  # klasör yok olmuş: bağlantıyı kes

    def __init__(self, ayarlar, parent=None):
        super().__init__(parent)
        self.ayarlar = ayarlar
        self.setObjectName("icerik")
        self.setAttribute(Qt.WA_StyledBackground, True)
        dis = QVBoxLayout(self)
        dis.addStretch(2)
        yatay = QHBoxLayout()
        kart = QFrame()
        kart.setObjectName("kart")
        kart.setFixedWidth(360)
        k = QVBoxLayout(kart)
        k.setContentsMargins(28, 26, 28, 24)
        k.setSpacing(4)
        b = QLabel("Egetest")
        b.setObjectName("sayfaBaslik")
        k.addWidget(b)
        a = QLabel("Metot validasyon")
        a.setObjectName("sayfaAlt")
        k.addWidget(a)
        k.addSpacing(16)
        self.kullanici = _alan(k, "Kullanıcı adı", QLineEdit())
        self.sifre = _alan(k, "Şifre", QLineEdit())
        self.sifre.setEchoMode(QLineEdit.Password)
        self.hatirla = QCheckBox("Bu bilgisayarda oturumum açık kalsın")
        k.addWidget(self.hatirla)
        k.addSpacing(8)
        self.uyari = _uyari(k)
        self.gir_dugme = QPushButton("Giriş yap")
        self.gir_dugme.setObjectName("anaDugme")
        self.gir_dugme.setCursor(Qt.PointingHandCursor)
        self.gir_dugme.clicked.connect(self.gir)
        k.addWidget(self.gir_dugme)
        self.ek_dugme = QPushButton()
        self.ek_dugme.setObjectName("metinDugme")
        self.ek_dugme.setCursor(Qt.PointingHandCursor)
        self.ek_dugme.clicked.connect(self._ek)
        k.addWidget(self.ek_dugme)
        yatay.addStretch(1)
        yatay.addWidget(kart)
        yatay.addStretch(1)
        dis.addLayout(yatay)
        dis.addStretch(3)
        self.kullanici.returnPressed.connect(self.sifre.setFocus)
        self.sifre.returnPressed.connect(self.gir)

    def ac(self, mesaj=""):
        """Ekranı temiz açar; klasörün durumuna göre ek düğmeyi gösterir"""
        self.sifre.clear()
        self.hatirla.setChecked(False)
        self._ek_is = None
        kisiler = o.Ortak(self.ayarlar["ortak_klasor"]).kisiler()
        if kisiler is None:
            mesaj, self._ek_is = "Ortak klasöre ulaşılamıyor. OneDrive'ın açık olduğuna bakın.", self.kes_istendi
            self.ek_dugme.setText("Ortak çalışmadan çık")
        elif not any(k.get("admin") and k.get("sifre") for k in kisiler):
            mesaj, self._ek_is = "Henüz admin şifresi belirlenmemiş.", self.kur_istendi
            self.ek_dugme.setText("Admin şifresini belirle")
        self.ek_dugme.setVisible(self._ek_is is not None)
        self._yaz(mesaj)
        (self.sifre if self.kullanici.text() else self.kullanici).setFocus()

    def _ek(self):
        self._ek_is.emit()

    def _yaz(self, mesaj):
        self.uyari.setText(mesaj)
        self.uyari.setVisible(bool(mesaj))

    def gir(self):
        if not self.kullanici.text().strip() or not self.sifre.text():
            self._yaz("Kullanıcı adını ve şifreyi yazın.")
            return
        try:
            k = o.Ortak(self.ayarlar["ortak_klasor"]).giris(self.kullanici.text(), self.sifre.text())
        except OSError:
            self.ac()
            return
        if k is None:
            self._yaz("Kullanıcı adı ya da şifre yanlış.")
            self.sifre.selectAll()
            self.sifre.setFocus()
            return
        self._yaz("")
        self.sifre.clear()
        self.girildi.emit(k, self.hatirla.isChecked())


class _Form(_Pencere):
    """Kaydet'e basınca 'islem' denenir; olmazsa neden pencerede yazar, pencere kapanmaz"""

    def bitir(self, onay, islem):
        self.uyari = _uyari(self.kok)
        self.tamam = self.dugmeler([("Vazgeç", None, "ikinciDugme"), (onay, True, "anaDugme")])
        self.tamam.clicked.disconnect()
        self.tamam.clicked.connect(lambda: self._dene(islem))
        self.setFixedWidth(420)

    def _boyutla(self):
        """Satıra bölünen yazılar kesilmesin"""
        self.kok.invalidate()
        self.kok.activate()
        self.setFixedHeight(self.kok.totalHeightForWidth(420))

    def showEvent(self, e):
        super().showEvent(e)
        self._boyutla()

    def _dene(self, islem):
        try:
            self.sonuc = islem()
        except (ValueError, OSError) as h:
            self.uyari.setText(str(h) if isinstance(h, ValueError) else "Klasöre yazılamadı, düzenleme izniniz olduğuna bakın. (%s)" % (h.strerror or h))
            self.uyari.setVisible(True)
            self._boyutla()
            return
        self.secilen = True
        self.accept()


class IlkKurulum(_Form):
    """kaydet(ad soyad, kullanıcı adı, şifre) -> kişi"""

    def __init__(self, ust, metin, adlar, yeni_ad, kaydet):
        super().__init__(ust, "Admin girişi", metin)
        self.ad = QComboBox()
        self.ad.setEditable(yeni_ad)
        self.ad.addItems(adlar)
        self.ad.setCurrentIndex(0 if len(adlar) == 1 else -1)
        _alan(self.kok, "Ad soyad", self.ad)
        self.kullanici = _alan(self.kok, "Kullanıcı adı", QLineEdit())
        self.sifre = _alan(self.kok, "Şifre", QLineEdit())
        self.sifre.setPlaceholderText("En az 4 karakter")
        self.ad.currentTextChanged.connect(self._oner)
        self._oner(self.ad.currentText())
        self.bitir("Kaydet", lambda: kaydet(self.ad.currentText().strip(), self.kullanici.text(), self.sifre.text()))

    def _oner(self, ad):
        self.kullanici.setText(o.sade_ad((ad.split() or [""])[0]))


class GirisBilgisi(_Form):
    def __init__(self, ust, ortak, kisi):
        super().__init__(ust, kisi["ad"], None)
        self.kullanici = _alan(self.kok, "Kullanıcı adı", QLineEdit(kisi.get("kullanici") or o.sade_ad(kisi["ad"].split()[0])))
        self.sifre = _alan(self.kok, "Yeni şifre" if kisi.get("sifre") else "Şifre", QLineEdit())
        self.sifre.setPlaceholderText("Değişmeyecekse boş bırakın" if kisi.get("sifre") else "En az 4 karakter")
        self.admin = QCheckBox("Admin (görev açar, gelen ölçümü alır)")
        self.admin.setChecked(bool(kisi.get("admin")))
        self.kok.addWidget(self.admin)
        self.kok.addSpacing(4)
        self.bitir("Kaydet", lambda: ortak.giris_ver(kisi["kisa"], self.kullanici.text(), self.sifre.text(), self.admin.isChecked()))
