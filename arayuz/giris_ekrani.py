# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# GİRİŞ
#   GirisEkrani : program bununla açılır; kullanıcı adı ve şifre. İlk seferde sunucunun bağlantı kodu da sorulur.
#   Form        : "Kaydet"e basınca denenen, olmazsa nedenini içinde yazan küçük pencere
#   KodSorma    : analist gönderirken kendi kodunu yazar
#   KodVerme    : admin, Personel sayfasından kişiye kod verir
#   SifreVerme  : admin, hesapların şifresini değiştirir
#   BaglantiKodu: sunucunun bağlantı kodu
# ---------------------------------------------------------------------------
from PySide6.QtCore import QRegularExpression, Qt, Signal
from PySide6.QtGui import QRegularExpressionValidator
from PySide6.QtWidgets import QApplication, QCheckBox, QFrame, QHBoxLayout, QLabel, QLineEdit, QPushButton, QVBoxLayout, QWidget

from cekirdek.sunucu import Sunucu, SunucuHatasi
from .parcalar import _Pencere


def _alan(yer, ad, kutu):
    """Etiketi üstünde giriş kutusu; ikisi birlikte gizlenebilsin diye tek parçada"""
    w = QWidget()
    k = QVBoxLayout(w)
    k.setContentsMargins(0, 0, 0, 6)
    k.setSpacing(4)
    e = QLabel(ad)
    e.setObjectName("alanEtiket")
    k.addWidget(e)
    k.addWidget(kutu)
    yer.addWidget(w)
    kutu.alan = w
    return kutu


def _uyari(yer):
    u = QLabel()
    u.setObjectName("durumHata")
    u.setWordWrap(True)
    u.setVisible(False)
    yer.addWidget(u)
    return u


def beklet(islem):
    """Sunucu cevap verene kadar bekleme imleci"""
    QApplication.setOverrideCursor(Qt.WaitCursor)
    try:
        return islem()
    finally:
        QApplication.restoreOverrideCursor()


class GirisEkrani(QWidget):
    girildi = Signal(object, bool)          # sunucunun giriş cevabı, oturum açık kalsın mı
    sunucusuz = Signal()                    # bugünkü gibi tek başına çalışsın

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
        kart.setFixedWidth(380)
        k = QVBoxLayout(kart)
        k.setContentsMargins(28, 26, 28, 20)
        k.setSpacing(4)
        b = QLabel("Egetest")
        b.setObjectName("sayfaBaslik")
        k.addWidget(b)
        a = QLabel("Metot validasyon")
        a.setObjectName("sayfaAlt")
        k.addWidget(a)
        k.addSpacing(14)
        self.kod = _alan(k, "Bağlantı kodu (bu bilgisayarda bir kez)", QLineEdit())
        self.kod.setPlaceholderText("EGT1-...")
        self.kullanici = _alan(k, "Kullanıcı adı", QLineEdit())
        self.sifre = _alan(k, "Şifre", QLineEdit())
        self.sifre.setEchoMode(QLineEdit.Password)
        self.hatirla = QCheckBox("Bu bilgisayarda oturum açık kalsın")
        k.addWidget(self.hatirla)
        k.addSpacing(8)
        self.uyari = _uyari(k)
        self.gir_dugme = QPushButton("Giriş yap")
        self.gir_dugme.setObjectName("anaDugme")
        self.gir_dugme.clicked.connect(self.gir)
        k.addWidget(self.gir_dugme)
        self.ek_dugme = QPushButton("Sunucusuz devam et")
        self.ek_dugme.setObjectName("metinDugme")
        self.ek_dugme.setToolTip("Görevler olmadan, sadece bu bilgisayardaki metotlarla çalışır")
        self.ek_dugme.clicked.connect(self.sunucusuz)
        k.addWidget(self.ek_dugme)
        for d in (self.gir_dugme, self.ek_dugme):
            d.setCursor(Qt.PointingHandCursor)
        yatay.addStretch(1)
        yatay.addWidget(kart)
        yatay.addStretch(1)
        dis.addLayout(yatay)
        dis.addStretch(3)
        self.kod.returnPressed.connect(self.kullanici.setFocus)
        self.kullanici.returnPressed.connect(self.sifre.setFocus)
        self.sifre.returnPressed.connect(self.gir)

    def ac(self, mesaj=""):
        self.sifre.clear()
        self.hatirla.setChecked(False)
        self.kod.clear()
        self.kod.alan.setVisible(not self.ayarlar["sunucu_kodu"])
        self._yaz(mesaj)
        (self.kod if not self.ayarlar["sunucu_kodu"] else self.sifre if self.kullanici.text() else self.kullanici).setFocus()

    def _yaz(self, mesaj):
        self.uyari.setText(mesaj)
        self.uyari.setVisible(bool(mesaj))

    def gir(self):
        kod = self.ayarlar["sunucu_kodu"] or "".join(self.kod.text().split())
        if not self.kullanici.text().strip() or not self.sifre.text() or not kod:
            self._yaz("Kullanıcı adını ve şifreyi yazın." if kod else "Bağlantı kodunu, kullanıcı adını ve şifreyi yazın.")
            return
        try:
            c = beklet(lambda: Sunucu(kod).iste("giris", kullanici=self.kullanici.text(), sifre=self.sifre.text()))
        except (ValueError, SunucuHatasi) as h:
            self._yaz(str(h))
            self.sifre.selectAll()
            return
        if not self.ayarlar["sunucu_kodu"]:
            self.ayarlar["sunucu_kodu"] = kod
        self._yaz("")
        self.sifre.clear()
        self.girildi.emit(c, self.hatirla.isChecked())


class Form(_Pencere):
    GENIS = 420

    def bitir(self, onay, islem):
        """Düğmeleri koyar. islem ValueError / SunucuHatasi verirse pencere kapanmaz, nedeni yazar."""
        self.sonuc = None
        self.uyari = _uyari(self.kok)
        self.tamam = self.dugmeler([("Vazgeç", None, "ikinciDugme"), (onay, True, "anaDugme")])
        self.tamam.clicked.disconnect()
        self.tamam.clicked.connect(lambda: self._dene(islem))
        self.setFixedWidth(self.GENIS)

    def _boyutla(self):
        """Satıra bölünen yazılar kesilmesin"""
        self.kok.invalidate()
        self.kok.activate()
        self.setFixedHeight(self.kok.totalHeightForWidth(self.GENIS))

    def showEvent(self, e):
        super().showEvent(e)
        self._boyutla()

    def _dene(self, islem):
        try:
            self.sonuc = beklet(islem)
        except (ValueError, SunucuHatasi) as h:
            self.uyari.setText(str(h))
            self.uyari.setVisible(True)
            self._boyutla()
            return
        self.secilen = True
        self.accept()


def _rakam(kutu):
    kutu.setValidator(QRegularExpressionValidator(QRegularExpression(r"\d{0,8}"), kutu))
    return kutu


class KodSorma(Form):
    """islem(kod) sunucuya gider; kod yanlışsa pencerede söylenir"""

    def __init__(self, ust, ad, metin, onay, islem):
        super().__init__(ust, ad, metin)
        self.kod = _rakam(_alan(self.kok, "%s kodu" % ad, QLineEdit()))
        self.kod.setEchoMode(QLineEdit.Password)
        self.bitir(onay, lambda: islem(self.kod.text()))
        self.kod.setFocus()


class KodVerme(Form):
    def __init__(self, ust, kisi, islem):
        super().__init__(ust, kisi["ad"], "Ölçüm gönderirken bu kodu yazar. Kodu sadece kendisine söyleyin.")
        self.kod = _rakam(_alan(self.kok, "Yeni kod" if kisi.get("kod_var") else "Kod", QLineEdit()))
        self.kod.setPlaceholderText("4 ile 8 rakam arası")
        self.bitir("Kaydet", lambda: islem(self.kod.text()))
        self.kod.setFocus()


class SifreVerme(Form):
    def __init__(self, ust, baslik, islem):
        super().__init__(ust, baslik, "Bu hesapla açık olan diğer bilgisayarlar yeniden giriş ister.")
        self.sifre = _alan(self.kok, "Yeni şifre", QLineEdit())
        self.sifre.setPlaceholderText("En az 4 karakter")
        self.bitir("Kaydet", lambda: islem(self.sifre.text()))
        self.sifre.setFocus()


class BaglantiKodu(Form):
    def __init__(self, ust, islem):
        super().__init__(ust, "Bağlantı kodu", "Sunucu kurulunca verilen kodun tamamını yapıştırın.")
        self.kod = _alan(self.kok, "Bağlantı kodu", QLineEdit())
        self.kod.setPlaceholderText("EGT1-...")
        self.bitir("Kaydet", lambda: islem("".join(self.kod.text().split())))
        self.kod.setFocus()
