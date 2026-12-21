# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# ANA PENCERE
#   solda: metot validasyonları listesi (AKM, Florür, Klorür ...) + "Yeni metot" + Ayarlar
#   sağda: seçilen metodun sayfası (arayuz/metot_sayfasi.py) ya da Ayarlar
# ---------------------------------------------------------------------------
from PySide6.QtCore import Qt, QVariantAnimation, QEasingCurve
from PySide6.QtWidgets import (QMainWindow, QWidget, QHBoxLayout, QVBoxLayout, QLabel, QPushButton,
                               QStackedWidget, QFrame, QButtonGroup, QDialog, QLineEdit, QComboBox,
                               QDialogButtonBox, QScrollArea)

from cekirdek.ayarlar import program_klasoru
from cekirdek.metotlar import (metotlari_listele, metot_olustur, metot_sil, hazir_tanimlar,
                               eski_surumden_tasi, kategorileri_listele)
from .metot_sayfasi import MetotSayfasi
from .ayarlar_ekrani import AyarlarEkrani
from .personel_ekrani import PersonelEkrani

SURUM = "2.10.0"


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
        l.addWidget(QLabel("Kategori"))
        self.kategori = QComboBox()
        self.kategori.setEditable(True)          # listede yoksa yeni kategori yazılabilir
        self.kategori.addItems(kategorileri_listele())
        self.kategori.setCurrentIndex(-1)
        self.kategori.lineEdit().setPlaceholderText("Seçin ya da yeni kategori yazın")
        l.addWidget(self.kategori)
        l.addSpacing(10)
        l.addWidget(QLabel("Hazır veri ekranları"))
        self.tanim = QComboBox()
        self.tanim.addItem("Yok, sonra tanımlanacak", None)
        for t in hazir_tanimlar(program_klasoru()):
            self.tanim.addItem(t["ad"], t)
        # hazır tanım seçilince adı ve kategoriyi (boşlarsa) doldur
        self.tanim.currentIndexChanged.connect(self._tanim_secildi)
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

    def _tanim_secildi(self):
        t = self.tanim.currentData()
        if not t:
            return
        if not self.ad.text().strip():
            self.ad.setText(t["ad"])
        if not self.kategori.currentText().strip() and t.get("kategori"):
            self.kategori.setCurrentText(t["kategori"])


class AnaPencere(QMainWindow):
    GENIS, DAR = 248, 52     # sol menünün açık ve daraltılmış genişliği

    def __init__(self, ayarlar):
        super().__init__()
        self.ayarlar = ayarlar
        eski_surumden_tasi(ayarlar, program_klasoru())   # 2.0.0'dan gelenler için, bir kez
        self.sayfalar = {}          # metot kodu -> MetotSayfasi
        self.dugmeler = {}          # metot kodu -> soldaki düğme
        self.kategori_dugmeleri = {}  # kategori adı -> başlık düğmesi
        self.liste_ogeleri = []     # menüdeki tüm başlık/metot düğmeleri (yeniden kurarken silinir)

        self.setWindowTitle("Egetest Metot Validasyon")
        self.resize(1260, 800)
        self.setMinimumSize(1000, 640)

        merkez = QWidget()
        self.setCentralWidget(merkez)
        yatay = QHBoxLayout(merkez)
        yatay.setContentsMargins(0, 0, 0, 0)
        yatay.setSpacing(0)

        # ---------------- sol menü ----------------
        # Daraltılabilir: üstteki ‹ düğmesiyle ince bir şeride dönüşür, › ile geri açılır.
        self.kenar = QFrame()
        self.kenar.setObjectName("kenarCubugu")
        self.kenar.setFixedWidth(self.GENIS)
        m = QVBoxLayout(self.kenar)
        m.setContentsMargins(16, 18, 16, 18)
        m.setSpacing(2)
        ust = QHBoxLayout()
        ust.setContentsMargins(0, 0, 0, 0)
        self.marka_kutusu = QWidget()
        mk = QVBoxLayout(self.marka_kutusu)
        mk.setContentsMargins(0, 0, 0, 0)
        mk.setSpacing(0)
        m1 = QLabel("Egetest")
        m1.setObjectName("marka")
        m2 = QLabel("Metot validasyon")
        m2.setObjectName("markaAlt")
        mk.addWidget(m1)
        mk.addWidget(m2)
        ust.addWidget(self.marka_kutusu, 1)
        self.daralt_dugme = QPushButton("‹")
        self.daralt_dugme.setObjectName("daralt")
        self.daralt_dugme.setFixedSize(30, 30)
        self.daralt_dugme.setToolTip("Menüyü daralt")
        self.daralt_dugme.clicked.connect(self.menuyu_daralt_ac)
        ust.addWidget(self.daralt_dugme, 0, Qt.AlignTop)
        m.addLayout(ust)

        # dar modda gizlenecek her şey bu kutuda
        self.menu_govde = QWidget()
        mg = QVBoxLayout(self.menu_govde)
        mg.setContentsMargins(0, 0, 0, 0)
        mg.setSpacing(2)
        mg.addSpacing(24)
        mb = QLabel("Metot validasyonları")
        mb.setObjectName("menuBaslik")
        mg.addWidget(mb)
        mg.addSpacing(4)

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
        mg.addWidget(liste_kap, 1)

        yeni = QPushButton("+  Yeni metot")
        yeni.setObjectName("yeniMetot")
        yeni.clicked.connect(self.yeni_metot)
        mg.addWidget(yeni)
        mg.addSpacing(14)
        ayr = QFrame()
        ayr.setObjectName("menuAyirici")
        mg.addWidget(ayr)
        mg.addSpacing(8)
        self.personel_dugme = QPushButton("Personel")
        self.personel_dugme.setCheckable(True)
        mg.addWidget(self.personel_dugme)
        self.ayar_dugme = QPushButton("Ayarlar")
        self.ayar_dugme.setCheckable(True)
        mg.addWidget(self.ayar_dugme)
        sv = QLabel("Sürüm %s" % SURUM)
        sv.setObjectName("kayitBilgi")
        mg.addSpacing(8)
        mg.addWidget(sv)
        m.addWidget(self.menu_govde, 1)
        yatay.addWidget(self.kenar)

        self.menu_grubu = QButtonGroup(self)
        self.menu_grubu.addButton(self.ayar_dugme)
        self.menu_grubu.addButton(self.personel_dugme)

        # ---------------- sağ taraf ----------------
        self.yigin = QStackedWidget()
        self.yigin.setObjectName("icerik")
        yatay.addWidget(self.yigin, 1)

        self.ayarlar_ekrani = AyarlarEkrani(ayarlar)
        self.ayarlar_ekrani.ayar_degisti.connect(self._ayar_degisti)
        self.yigin.addWidget(self.ayarlar_ekrani)
        self.ayar_dugme.clicked.connect(lambda: self._sec(None))

        self.personel_ekrani = PersonelEkrani(ayarlar)
        self.personel_ekrani.degisti.connect(self._personel_degisti)
        self.yigin.addWidget(self.personel_ekrani)
        self.personel_dugme.clicked.connect(lambda: self._sec("__personel__"))

        self.bos = self._bos_ekran()
        self.yigin.addWidget(self.bos)

        self.listeyi_kur()
        if self.ayarlar["menu_dar"]:
            self._menu_genisligi(self.DAR, anim=False)

    # ------------------------------------------------------------------
    # Sol menüyü daraltma / açma
    # ------------------------------------------------------------------
    def menuyu_daralt_ac(self):
        """Kullanıcı ‹ / › düğmesine bastı: tercihi kaydet."""
        dar = self.kenar.width() > self.DAR
        self.ayarlar["menu_dar"] = dar
        self._oto_dar = False
        self._menu_genisligi(self.DAR if dar else self.GENIS)

    OTO_DARALMA = 1240   # pencere bundan darsa menü kendiliğinden daralır (tercih kaydedilmez)

    def resizeEvent(self, e):
        super().resizeEvent(e)
        if self.ayarlar["menu_dar"]:
            return                              # kullanıcı zaten dar istiyor
        dar_olmali = self.width() < self.OTO_DARALMA
        if dar_olmali and self.kenar.width() > self.DAR:
            self._oto_dar = True
            self._menu_genisligi(self.DAR, anim=False)
        elif not dar_olmali and getattr(self, "_oto_dar", False):
            self._oto_dar = False
            self._menu_genisligi(self.GENIS, anim=False)

    def _menu_genisligi(self, hedef, anim=True):
        dar = hedef == self.DAR
        self.daralt_dugme.setText("›" if dar else "‹")
        self.daralt_dugme.setToolTip("Menüyü aç" if dar else "Menüyü daralt")
        self.kenar.layout().setContentsMargins(11 if dar else 16, 18, 11 if dar else 16, 18)
        if dar:   # daralırken içerik hemen gizlensin, açılırken animasyon bitince görünsün
            self.marka_kutusu.setVisible(False)
            self.menu_govde.setVisible(False)

        def bitti():
            if not dar:
                self.marka_kutusu.setVisible(True)
                self.menu_govde.setVisible(True)

        if not anim:
            self.kenar.setFixedWidth(hedef)
            bitti()
            return
        self._anim = QVariantAnimation(self, startValue=self.kenar.width(), endValue=hedef, duration=180)
        self._anim.setEasingCurve(QEasingCurve.OutCubic)
        self._anim.valueChanged.connect(lambda v: self.kenar.setFixedWidth(int(v)))
        self._anim.finished.connect(bitti)
        self._anim.start()

    def _personel_degisti(self):
        """Personel listesi değişince açık veri ekranlarındaki seçim kutuları yenilensin."""
        for s in self.sayfalar.values():
            s.ekranlari_kur()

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
        """Soldaki menüyü kurar: kategori başlıkları ve altlarında metotlar.
        Başlığa tıklayınca o kategori açılır/kapanır (durum ayarlarda saklanır)."""
        for w in self.liste_ogeleri:
            if isinstance(w, QPushButton) and w in self.menu_grubu.buttons():
                self.menu_grubu.removeButton(w)
            self.liste.removeWidget(w)
            w.setParent(None)
            w.deleteLater()
        self.liste_ogeleri, self.dugmeler, self.kategori_dugmeleri = [], {}, {}
        kapali = set(self.ayarlar["kapali_kategoriler"] or [])
        metotlar = metotlari_listele()
        gruplar = {}
        for mt in metotlar:
            gruplar.setdefault(mt.kategori, []).append(mt)
        sira = [k for k in kategorileri_listele() if k in gruplar]
        i = 0
        for kat in sira:
            b = QPushButton()
            b.setObjectName("kategori")
            b.clicked.connect(lambda _=False, k=kat: self._kategori_ac_kapa(k))
            self.liste.insertWidget(i, b)
            self.liste_ogeleri.append(b)
            self.kategori_dugmeleri[kat] = b
            i += 1
            for mt in sorted(gruplar[kat], key=lambda m: m.ad.lower()):
                d = QPushButton(self._kisalt(mt.ad))
                d.setObjectName("metotDugme")
                d.setCheckable(True)
                d.setToolTip(mt.ad)
                d.setProperty("kategori", kat)
                d.clicked.connect(lambda _=False, k=mt.kod: self._sec(k))
                d.setVisible(kat not in kapali)
                self.menu_grubu.addButton(d)
                self.liste.insertWidget(i, d)
                self.liste_ogeleri.append(d)
                self.dugmeler[mt.kod] = d
                i += 1
            self._kategori_yazisi(kat, len(gruplar[kat]), kat not in kapali)
        if secilecek and secilecek in self.dugmeler:
            self._sec(secilecek)
        elif metotlar:
            self._sec(sorted(gruplar[sira[0]], key=lambda m: m.ad.lower())[0].kod)
        else:
            self.yigin.setCurrentWidget(self.bos)

    def _kategori_yazisi(self, kat, adet, acik):
        self.kategori_dugmeleri[kat].setText("%s   %s  (%d)" % ("▾" if acik else "▸", kat, adet))

    def _kategori_ac_kapa(self, kat):
        kapali = set(self.ayarlar["kapali_kategoriler"] or [])
        acik = kat in kapali          # kapalıysa açılacak
        kapali.discard(kat) if acik else kapali.add(kat)
        self.ayarlar["kapali_kategoriler"] = sorted(kapali)
        adet = 0
        for d in self.dugmeler.values():
            if d.property("kategori") == kat:
                d.setVisible(acik)
                adet += 1
        self._kategori_yazisi(kat, adet, acik)

    def _aktif_sayfa(self):
        w = self.yigin.currentWidget()
        return w if isinstance(w, MetotSayfasi) else None

    def _sec(self, kod):
        """kod=None -> Ayarlar; '__personel__' -> Personel; değilse o metodun sayfası."""
        aktif = self._aktif_sayfa()
        if aktif and aktif.metot.kod != kod and not aktif.kaydedilmemis_sor():
            # vazgeçildi: seçimi eski metotta bırak
            self.dugmeler[aktif.metot.kod].setChecked(True)
            return
        if kod is None:
            self.ayar_dugme.setChecked(True)
            self.yigin.setCurrentWidget(self.ayarlar_ekrani)
            return
        if kod == "__personel__":
            self.personel_dugme.setChecked(True)
            self.yigin.setCurrentWidget(self.personel_ekrani)
            return
        if kod not in self.sayfalar:
            mt = next(m for m in metotlari_listele() if m.kod == kod)
            s = MetotSayfasi(mt, self.ayarlar)
            s.adi_degisti.connect(lambda k=kod: self._adi_degisti(k))
            s.silindi.connect(lambda k=kod: self._metot_sil(k))
            s.kategori_degisti.connect(lambda k=kod: self.listeyi_kur(secilecek=k))
            self.sayfalar[kod] = s
            self.yigin.addWidget(s)
        d = self.dugmeler[kod]
        if not d.isVisible() and d.property("kategori") in (self.ayarlar["kapali_kategoriler"] or []):
            self._kategori_ac_kapa(d.property("kategori"))
        d.setChecked(True)
        self.yigin.setCurrentWidget(self.sayfalar[kod])

    def yeni_metot(self):
        p = YeniMetotPenceresi(self)
        if p.exec() != QDialog.Accepted:
            return
        t = p.tanim.currentData()
        mt = metot_olustur(p.ad.text(), None, p.kategori.currentText(), t["dosya"] if t else None)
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
