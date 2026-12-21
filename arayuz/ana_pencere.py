# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# ANA PENCERE
#   solda: metot validasyonları listesi (AKM, Florür, Klorür ...) + "Yeni metot" + Ayarlar
#   sağda: seçilen metodun sayfası (arayuz/metot_sayfasi.py) ya da Ayarlar
# ---------------------------------------------------------------------------
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QMainWindow, QWidget, QHBoxLayout, QVBoxLayout, QLabel, QPushButton,
                               QStackedWidget, QFrame, QButtonGroup, QDialog, QLineEdit, QComboBox,
                               QDialogButtonBox, QScrollArea)

from cekirdek.belge import program_klasoru
from cekirdek.metotlar import (metotlari_listele, metot_olustur, metot_sil, hazir_tanimlar,
                               eski_surumden_tasi)
from .metot_sayfasi import MetotSayfasi
from .ayarlar_ekrani import AyarlarEkrani

SURUM = "2.1.0"


class YeniMetotPenceresi(QDialog):
    """'Yeni metot' düğmesine basınca açılan küçük pencere: ad + (varsa) hazır veri ekranları."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Yeni metot")
        self.setMinimumWidth(440)
        l = QVBoxLayout(self)
        l.setContentsMargins(24, 22, 24, 18)
        l.setSpacing(6)
        b = QLabel("Yeni metot validasyonu")
        b.setObjectName("bolumBaslik")
        l.addWidget(b)
        a = QLabel("Metodun adını yazın. Dosyalarını bir sonraki adımda metodun kendi sayfasından yüklersiniz.")
        a.setObjectName("aciklama")
        a.setWordWrap(True)
        l.addWidget(a)
        l.addSpacing(12)
        l.addWidget(QLabel("Ad"))
        self.ad = QLineEdit()
        self.ad.setPlaceholderText("ör. Florür (KMVÖ12)")
        l.addWidget(self.ad)
        l.addSpacing(10)
        l.addWidget(QLabel("Hazır veri ekranları"))
        self.tanim = QComboBox()
        self.tanim.addItem("Yok, sonra tanımlanacak", None)
        for t in hazir_tanimlar(program_klasoru()):
            self.tanim.addItem(t["ad"], t)
        l.addWidget(self.tanim)
        l.addSpacing(16)
        dugmeler = QDialogButtonBox()
        self.tamam = dugmeler.addButton("Oluştur", QDialogButtonBox.AcceptRole)
        self.tamam.setObjectName("anaDugme")
        iptal = dugmeler.addButton("Vazgeç", QDialogButtonBox.RejectRole)
        iptal.setObjectName("ikinciDugme")
        dugmeler.accepted.connect(self.accept)
        dugmeler.rejected.connect(self.reject)
        l.addWidget(dugmeler)
        self.tamam.setEnabled(False)
        self.ad.textChanged.connect(lambda t: self.tamam.setEnabled(bool(t.strip())))


class AnaPencere(QMainWindow):
    def __init__(self, ayarlar):
        super().__init__()
        self.ayarlar = ayarlar
        eski_surumden_tasi(ayarlar, program_klasoru())   # 2.0.0'dan gelenler için, bir kez
        self.sayfalar = {}          # metot kodu -> MetotSayfasi
        self.dugmeler = {}          # metot kodu -> soldaki düğme

        self.setWindowTitle("Egetest Metot Validasyon")
        self.resize(1260, 800)
        self.setMinimumSize(1000, 640)

        merkez = QWidget()
        self.setCentralWidget(merkez)
        yatay = QHBoxLayout(merkez)
        yatay.setContentsMargins(0, 0, 0, 0)
        yatay.setSpacing(0)

        # ---------------- sol menü ----------------
        kenar = QFrame()
        kenar.setObjectName("kenarCubugu")
        kenar.setFixedWidth(248)
        m = QVBoxLayout(kenar)
        m.setContentsMargins(16, 22, 16, 18)
        m.setSpacing(2)
        m1 = QLabel("Egetest")
        m1.setObjectName("marka")
        m2 = QLabel("Metot validasyon")
        m2.setObjectName("markaAlt")
        m.addWidget(m1)
        m.addWidget(m2)
        m.addSpacing(26)
        mb = QLabel("Metot validasyonları")
        mb.setObjectName("menuBaslik")
        m.addWidget(mb)
        m.addSpacing(4)

        # metot listesi (çok metot olursa kaydırılabilir)
        liste_kap = QScrollArea()
        liste_kap.setObjectName("menuKaydir")
        liste_kap.setWidgetResizable(True)
        liste_kap.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        liste_ic = QWidget()
        liste_ic.setObjectName("menuIc")
        self.liste = QVBoxLayout(liste_ic)
        self.liste.setContentsMargins(0, 0, 0, 0)
        self.liste.setSpacing(2)
        self.liste.addStretch(1)
        liste_kap.setWidget(liste_ic)
        m.addWidget(liste_kap, 1)

        yeni = QPushButton("+  Yeni metot")
        yeni.setObjectName("yeniMetot")
        yeni.clicked.connect(self.yeni_metot)
        m.addWidget(yeni)
        m.addSpacing(14)
        ayr = QFrame()
        ayr.setObjectName("menuAyirici")
        m.addWidget(ayr)
        m.addSpacing(8)
        self.ayar_dugme = QPushButton("Ayarlar")
        self.ayar_dugme.setCheckable(True)
        m.addWidget(self.ayar_dugme)
        sv = QLabel("Sürüm %s" % SURUM)
        sv.setObjectName("kayitBilgi")
        m.addSpacing(8)
        m.addWidget(sv)
        yatay.addWidget(kenar)

        self.menu_grubu = QButtonGroup(self)
        self.menu_grubu.addButton(self.ayar_dugme)

        # ---------------- sağ taraf ----------------
        self.yigin = QStackedWidget()
        self.yigin.setObjectName("icerik")
        yatay.addWidget(self.yigin, 1)

        self.ayarlar_ekrani = AyarlarEkrani(ayarlar)
        self.ayarlar_ekrani.ayar_degisti.connect(self._ayar_degisti)
        self.yigin.addWidget(self.ayarlar_ekrani)
        self.ayar_dugme.clicked.connect(lambda: self._sec(None))

        self.bos = self._bos_ekran()
        self.yigin.addWidget(self.bos)

        self.listeyi_kur()

    # ------------------------------------------------------------------
    def _bos_ekran(self):
        w = QWidget()
        l = QVBoxLayout(w)
        l.setContentsMargins(36, 90, 36, 30)
        l.setSpacing(10)
        b = QLabel("Henüz metot eklenmedi")
        b.setObjectName("sayfaBaslik")
        a = QLabel("Soldaki Yeni metot düğmesiyle ilk metot validasyonunu ekleyin, "
                   "sonra o metodun Excel dosyasını yükleyin.")
        a.setObjectName("aciklama")
        a.setWordWrap(True)
        a.setMaximumWidth(560)
        d = QPushButton("Yeni metot")
        d.setObjectName("anaDugme")
        d.setFixedWidth(160)
        d.clicked.connect(self.yeni_metot)
        l.addWidget(b)
        l.addWidget(a)
        l.addSpacing(10)
        l.addWidget(d)
        l.addStretch(1)
        return w

    def listeyi_kur(self, secilecek=None):
        """Soldaki metot listesini kayıtlı metotlardan oluşturur."""
        for d in self.dugmeler.values():
            self.menu_grubu.removeButton(d)
            self.liste.removeWidget(d)
            d.setParent(None)
            d.deleteLater()
        self.dugmeler = {}
        metotlar = metotlari_listele()
        for i, mt in enumerate(metotlar):
            d = QPushButton(self._kisalt(mt.ad))
            d.setCheckable(True)
            d.setToolTip(mt.ad)
            d.clicked.connect(lambda _=False, k=mt.kod: self._sec(k))
            self.menu_grubu.addButton(d)
            self.liste.insertWidget(i, d)
            self.dugmeler[mt.kod] = d
        if secilecek and secilecek in self.dugmeler:
            self._sec(secilecek)
        elif metotlar:
            self._sec(metotlar[0].kod)
        else:
            self.yigin.setCurrentWidget(self.bos)

    def _aktif_sayfa(self):
        w = self.yigin.currentWidget()
        return w if isinstance(w, MetotSayfasi) else None

    def _sec(self, kod):
        """kod=None -> Ayarlar; değilse o metodun sayfası."""
        aktif = self._aktif_sayfa()
        if aktif and aktif.metot.kod != kod and not aktif.kaydedilmemis_sor():
            # vazgeçildi: seçimi eski metotta bırak
            self.dugmeler[aktif.metot.kod].setChecked(True)
            return
        if kod is None:
            self.ayar_dugme.setChecked(True)
            self.yigin.setCurrentWidget(self.ayarlar_ekrani)
            return
        if kod not in self.sayfalar:
            mt = next(m for m in metotlari_listele() if m.kod == kod)
            s = MetotSayfasi(mt, self.ayarlar)
            s.adi_degisti.connect(lambda k=kod: self._adi_degisti(k))
            s.silindi.connect(lambda k=kod: self._metot_sil(k))
            self.sayfalar[kod] = s
            self.yigin.addWidget(s)
        self.dugmeler[kod].setChecked(True)
        self.yigin.setCurrentWidget(self.sayfalar[kod])

    def yeni_metot(self):
        p = YeniMetotPenceresi(self)
        if p.exec() != QDialog.Accepted:
            return
        t = p.tanim.currentData()
        mt = metot_olustur(p.ad.text(), t["ekranlar"] if t else [])
        self.listeyi_kur(secilecek=mt.kod)

    def _kisalt(self, ad):
        """Menüye sığmayan uzun adları '…' ile kısaltır (tam adı fareyle üzerine gelince görünür)."""
        return self.fontMetrics().elidedText(ad, Qt.ElideRight, 176)

    def _adi_degisti(self, kod):
        ad = self.sayfalar[kod].metot.ad
        self.dugmeler[kod].setText(self._kisalt(ad))
        self.dugmeler[kod].setToolTip(ad)

    def _metot_sil(self, kod):
        s = self.sayfalar.pop(kod)
        metot_sil(s.metot)
        self.yigin.removeWidget(s)
        s.deleteLater()
        self.listeyi_kur()

    def _ayar_degisti(self):
        """Kayıt şekli/klasörü değişince açık metot sayfalarını yeniden kur (doğru dosya açılsın)."""
        for s in self.sayfalar.values():
            s.ekranlari_kur()

    def closeEvent(self, e):
        for s in self.sayfalar.values():
            if not s.kaydedilmemis_sor():
                e.ignore()
                return
        e.accept()
