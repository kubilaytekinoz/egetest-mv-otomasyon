# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# ANA PENCERE
#   solda: kategoriler > metotlar > açık metodun adımları (durum işaretleriyle), altta Personel ve Ayarlar
#          daraltılınca adımlar sadece işaret olarak kalır; buradan da gezilebilir
#   sağda: seçilen metodun sayfası (arayuz/metot_sayfasi.py), Personel ya da Ayarlar
# ---------------------------------------------------------------------------
import os

from PySide6.QtCore import Qt, QSize, QEvent, QTimer
from PySide6.QtWidgets import (QApplication, QMenu, QSystemTrayIcon, QMainWindow, QWidget, QHBoxLayout, QVBoxLayout, QLabel, QPushButton,
                               QStackedWidget, QFrame, QButtonGroup, QDialog, QLineEdit, QComboBox, QScrollArea,
                               QGridLayout, QRadioButton)

from cekirdek.ayarlar import program_klasoru
from cekirdek.personel import personel_listesi, tr_sira
from cekirdek.esitleme import Esitleme, kimlik, personel_birlestir
from cekirdek.sunucu import SunucuHatasi, olaylar, parmak_izi
from cekirdek.metotlar import (ad_kullaniliyor, metotlari_listele, metot_olustur, metot_sil,
                               eski_surumden_tasi, kategorileri_listele, ROL_ADLARI)
from .metot_sayfasi import MetotSayfasi, eski_kayit_sor
from .ayarlar_ekrani import AyarlarEkrani
from .esitleme_ekrani import EsitlemeEkrani
from .esitleyici import Esitleyici
from .giris_ekrani import GirisEkrani, KodVerme, SifreVerme
from .gorevler import GorevlerEkrani, Nobetci
from .personel_ekrani import PersonelEkrani
from .parcalar import (ikon, durum_ikonu, stil_yenile, uyar, dosya_sec, secenek_sor)
from cekirdek import guncelleme as gn
from .guncelleme_penceresi import Bakici, GuncellemePenceresi
from .pencere import boyut_bilgisi, one_getir
from .stil import RENK
from .tanima_penceresi import tanit

SURUM = "3.30.0"
ESIT_ADI = "Eşitle ve güncelle"


class YeniMetotPenceresi(QDialog):
    """'Yeni metot' düğmesine basınca açılan pencere: ad, kategori ve metodun kendi dosyaları."""

    def __init__(self, parent=None, klasor=""):
        super().__init__(parent)
        self.onay = None                        # tanıma penceresinde onaylananlar
        self.klasor, self.dosyalar, self._yazilar = klasor, {}, {}      # dosyalar: rol -> (yol, şifre)
        self.setWindowTitle("Yeni metot")
        self.setMinimumWidth(540)
        l = QVBoxLayout(self)
        l.setContentsMargins(24, 22, 24, 18)
        l.setSpacing(6)
        b = QLabel("Yeni metot validasyonu")
        b.setObjectName("bolumBaslik")
        l.addWidget(b)
        a = QLabel("Metodun kendi dosyalarını seçin. Program kopyalarıyla çalışır, seçtiğiniz dosyalar değişmez.")
        a.setObjectName("aciklama")
        a.setWordWrap(True)
        l.addWidget(a)
        l.addSpacing(12)
        l.addWidget(self._etiket("Ad"))
        self.ad = QLineEdit()
        self.ad.setPlaceholderText("ör. Havuz suyu bakır (MVÖ39-01)")
        l.addWidget(self.ad)
        self.ad_uyari = QLabel("Bu adda bir metot var, başka bir ad yazın.")
        self.ad_uyari.setObjectName("uyariYazi")
        self.ad_uyari.setVisible(False)
        l.addWidget(self.ad_uyari)
        l.addSpacing(10)
        l.addWidget(self._etiket("Kategori"))
        self.kategori = QComboBox()
        self.kategori.setEditable(True)          # listede yoksa yeni kategori yazılabilir
        self.kategori.addItems(kategorileri_listele())
        self.kategori.setCurrentIndex(-1)
        self.kategori.lineEdit().setPlaceholderText("Seçin ya da yeni kategori yazın")
        l.addWidget(self.kategori)
        l.addSpacing(10)
        l.addWidget(self._etiket("Dosyalar"))
        kart = QFrame()
        kart.setObjectName("kart")
        g = QGridLayout(kart)
        g.setContentsMargins(16, 10, 12, 10)
        g.setHorizontalSpacing(12)
        g.setVerticalSpacing(8)
        g.setColumnStretch(1, 1)
        for r, rol in enumerate(("mv", "kk", "word")):
            e = QLabel(ROL_ADLARI[rol])
            e.setObjectName("dosyaAd")
            y = QLabel("Gerekli" if rol == "mv" else "İsteğe bağlı, sonra da eklenir")
            y.setObjectName("dosyaYok")
            d = QPushButton("Seç")
            d.setObjectName("ikinciDugme")
            d.setAutoDefault(False)
            d.setCursor(Qt.PointingHandCursor)
            d.clicked.connect(lambda _=False, x=rol: self._sec(x))
            for c, w in enumerate((e, y, d)):
                g.addWidget(w, r, c)
            self._yazilar[rol] = (y, d)
        l.addWidget(kart)
        l.addSpacing(10)
        l.addWidget(self._etiket("Excel'deki ölçümler"))
        self.kalsin = QRadioButton("Kalsın, üzerinden devam edeyim")
        self.bosalsin = QRadioButton("Boşaltılsın, sıfırdan başlayayım (analistler de silinir)")
        self.kalsin.setChecked(True)
        for k in (self.kalsin, self.bosalsin):
            k.setCursor(Qt.PointingHandCursor)
            l.addWidget(k)
        l.addSpacing(16)
        alt = QHBoxLayout()
        alt.setSpacing(8)
        alt.addStretch(1)
        vaz = QPushButton("Vazgeç", self)
        vaz.setObjectName("ikinciDugme")
        vaz.setAutoDefault(False)
        vaz.clicked.connect(self.reject)
        self.tamam = QPushButton("Oluştur", self)
        self.tamam.setObjectName("anaDugme")
        self.tamam.setDefault(True)
        self.tamam.clicked.connect(self.accept)
        for d in (vaz, self.tamam):
            d.setCursor(Qt.PointingHandCursor)
            alt.addWidget(d)
        l.addLayout(alt)
        self.tamam.setEnabled(False)
        self.ad.textChanged.connect(self._denetle)

    def _sec(self, rol):
        x = dosya_sec(self, rol, self.klasor)
        if not x:
            return
        if rol == "mv":                    # programın tanımadığı Excel'i baştan söyle, bütün pencere dolunca değil
            try:
                devam, self.onay = tanit(self, *x)
                if not devam:
                    return
            except Exception as h:
                uyar(self, "Bu Excel'le başlanamıyor", str(h))
                return
        self.dosya_koy(rol, *x)

    def dosya_koy(self, rol, yol, sifre=None):
        self.dosyalar[rol], self.klasor = (yol, sifre), os.path.dirname(yol)
        y, d = self._yazilar[rol]
        y.setText(y.fontMetrics().elidedText(os.path.basename(yol), Qt.ElideMiddle, 250))
        y.setToolTip(yol)
        y.setObjectName("aciklama")
        y.style().unpolish(y)
        y.style().polish(y)
        d.setText("Değiştir")
        self._denetle()

    def _denetle(self):
        t = self.ad.text()
        var = bool(t.strip()) and ad_kullaniliyor(t)
        self.ad_uyari.setVisible(var)
        self.tamam.setEnabled(bool(t.strip()) and not var and "mv" in self.dosyalar)

    @staticmethod
    def _etiket(yazi):
        e = QLabel(yazi)
        e.setObjectName("alanEtiket")
        return e


class AnaPencere(QMainWindow):
    GENIS, DAR = 244, 56     # sol menünün açık ve daraltılmış genişliği

    def __init__(self, ayarlar):
        super().__init__()
        self.ayarlar = ayarlar
        eski_surumden_tasi(ayarlar, program_klasoru())   # 2.0.0'dan gelenler için, bir kez
        self._adimlar_kapali = False      # açık metodun adımları menüde gizli mi
        self._bakici, self._yeni_surum, self.yeniden_baslat = None, None, False
        self.sayfalar = {}          # metot kodu -> MetotSayfasi
        self.dugmeler = {}          # metot kodu -> soldaki düğme
        self.kategori_dugmeleri = {}  # kategori adı -> başlık düğmesi
        self.liste_ogeleri = []     # menüdeki tüm başlık/metot düğmeleri (yeniden kurarken silinir)

        self.setWindowTitle("Egetest Metot Validasyon")
        self.resize(1320, 820)          # gerçek boyutu ve yeri açılışta arayuz/pencere.py ayarlar
        self.setMinimumSize(1066, 640)

        merkez = QWidget()
        self.kapi = QStackedWidget()             # önce giriş ekranı, sonra program
        self.setCentralWidget(self.kapi)
        self.kapi.addWidget(merkez)
        self.giris = GirisEkrani(ayarlar)
        self.giris.girildi.connect(self._girildi)
        self.giris.sunucusuz.connect(self._sunucusuz)
        self.kapi.addWidget(self.giris)
        yatay = QHBoxLayout(merkez)
        yatay.setContentsMargins(0, 0, 0, 0)
        yatay.setSpacing(0)

        # ---------------- sol menü ----------------
        # Daraltılabilir: üstteki ‹ düğmesiyle ince bir şeride dönüşür, › ile geri açılır.
        self.kenar = QFrame()
        self.kenar.setObjectName("kenarCubugu")
        self.kenar.setFixedWidth(self.GENIS)
        m = QVBoxLayout(self.kenar)
        m.setContentsMargins(12, 14, 12, 12)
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
        self.daralt_dugme = QPushButton()
        self.daralt_dugme.setIcon(ikon("sol"))
        self.daralt_dugme.setObjectName("daralt")
        self.daralt_dugme.setFixedSize(30, 30)
        self.daralt_dugme.setFocusPolicy(Qt.NoFocus)
        self.daralt_dugme.setShortcut("Ctrl+B")
        self.daralt_dugme.setToolTip("Menüyü daralt")
        self.daralt_dugme.clicked.connect(self.menuyu_daralt_ac)
        ust.addWidget(self.daralt_dugme, 0, Qt.AlignTop)
        m.addLayout(ust)

        # dar modda gizlenecek her şey bu kutuda
        self.menu_govde = QWidget()
        mg = QVBoxLayout(self.menu_govde)
        mg.setContentsMargins(0, 0, 0, 0)
        mg.setSpacing(2)
        mg.addSpacing(12)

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
        self.liste_kap = liste_kap
        mg.addWidget(liste_kap, 1)

        yeni = self.yeni_dugme = QPushButton("Yeni metot")
        yeni.setIcon(ikon("arti", RENK["vurgu_koyu"]))
        yeni.setObjectName("yeniMetot")
        yeni.clicked.connect(self.yeni_metot)
        mg.addWidget(yeni)
        mg.addSpacing(6)
        ayr = QFrame()
        ayr.setObjectName("menuAyirici")
        mg.addWidget(ayr)
        mg.addSpacing(6)
        self.gorev_dugme = QPushButton("Görevler")            # sadece sunucuya girilince görünür
        self.gorev_dugme.setIcon(ikon("gorev"))
        self.gorev_dugme.setCheckable(True)
        self.gorev_dugme.setObjectName("altMenu")
        self.gorev_dugme.setVisible(False)
        mg.addWidget(self.gorev_dugme)
        self.personel_dugme = QPushButton("Personel")
        self.personel_dugme.setIcon(ikon("kisi"))
        self.personel_dugme.setCheckable(True)
        self.personel_dugme.setObjectName("altMenu")
        mg.addWidget(self.personel_dugme)
        self.esit_dugme = QPushButton(ESIT_ADI)      # eşitleme dikkat isterse yazısı değişir
        self.esit_dugme.setIcon(ikon("esit"))
        self.esit_dugme.setCheckable(True)
        self.esit_dugme.setObjectName("altMenu")
        mg.addWidget(self.esit_dugme)
        self.ayar_dugme = QPushButton("Ayarlar")
        self.ayar_dugme.setIcon(ikon("ayar"))
        self.ayar_dugme.setCheckable(True)
        self.ayar_dugme.setObjectName("altMenu")
        mg.addWidget(self.ayar_dugme)
        self.oturum_dugme = QPushButton()            # kim girdi, çıkış
        self.oturum_dugme.setIcon(ikon("cikis"))
        self.oturum_dugme.setObjectName("altMenu")
        self.oturum_dugme.setVisible(False)
        self.oturum_dugme.clicked.connect(self._oturumu_kapat)
        mg.addWidget(self.oturum_dugme)
        # yeni sürüm bulununca görünür
        self.guncelle_dugme = QPushButton("Güncelle", self)
        self.guncelle_dugme.setIcon(ikon("indir", RENK["vurgu_koyu"]))
        self.guncelle_dugme.setObjectName("yeniMetot")
        self.guncelle_dugme.setVisible(False)
        self.guncelle_dugme.clicked.connect(self.guncelle)
        mg.addWidget(self.guncelle_dugme)
        sv = QLabel("Sürüm %s" % SURUM)
        sv.setObjectName("surum")
        sv.setContentsMargins(10, 6, 0, 0)
        mg.addWidget(sv)
        m.addWidget(self.menu_govde, 1)

        # dar mod: açık metodun adımları sadece işaret olarak
        self.dar_govde = QWidget()
        self.dar_liste = QVBoxLayout(self.dar_govde)
        self.dar_liste.setContentsMargins(0, 12, 0, 0)
        self.dar_liste.setSpacing(4)
        self.dar_govde.setVisible(False)
        m.addWidget(self.dar_govde, 1)
        self.adim_dugmeleri = []    # [(adım, düğme)] açık menü
        self.dar_dugmeleri = []     # [(adım, düğme)] dar menü
        yatay.addWidget(self.kenar)

        self.menu_grubu = QButtonGroup(self)
        self.menu_grubu.addButton(self.ayar_dugme)
        self.menu_grubu.addButton(self.personel_dugme)
        self.menu_grubu.addButton(self.gorev_dugme)
        self.menu_grubu.addButton(self.esit_dugme)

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
        self.personel_ekrani.girisler = lambda: ({k["kisa"]: k for k in self.gorev_ekrani.kisiler}
                                                 if self.gorev_ekrani.admin_mi() else None)
        self.personel_ekrani.kod_ver = self._kod_ver
        self.yigin.addWidget(self.personel_ekrani)
        self.personel_dugme.clicked.connect(lambda: self._sec("__personel__"))

        self.gorev_ekrani = GorevlerEkrani(ayarlar)
        self.gorev_ekrani.metotlar = lambda: [m for m in metotlari_listele() if m.sablon_yolu("mv")]
        self.gorev_ekrani.al_istendi.connect(self._gorev_al)
        self.yigin.addWidget(self.gorev_ekrani)
        self.gorev_dugme.clicked.connect(lambda: self._sec("__gorev__"))
        self.ayarlar_ekrani.sunucu_degisti.connect(self._sunucu_degisti)
        self.ayarlar_ekrani.giris_istendi.connect(lambda: self._kilitle())
        self.ayarlar_ekrani.sifre_istendi.connect(self._sifre_ver)
        self.ayarlar_ekrani.esitleme_istendi.connect(self._esitleme_ayari)
        self._nobetci, self._tepsi, self._cikiliyor = None, None, False
        self._esitleyici, self._sorulan, self._esit_soruldu = None, set(), False

        self.esit_ekrani = EsitlemeEkrani()
        self.esit_ekrani.guncelleme_iste.connect(self._guncelleme_istendi)
        self.esit_ekrani.esitle_istendi.connect(self._esitlemeye_bas)
        self.esit_ekrani.ac_istendi.connect(lambda: self._esitleme_sor(elle=True))
        self.esit_ekrani.giris_istendi.connect(lambda: self._kilitle())
        self.esit_ekrani.guncelleme_yaz("Sürüm %s" % SURUM)
        self.yigin.addWidget(self.esit_ekrani)
        self.esit_dugme.clicked.connect(lambda: self._sec("__esit__"))

        self.bos = self._bos_ekran()
        self.yigin.addWidget(self.bos)

        self.listeyi_kur(ac=False)                   # metot, giriş ekranı geçilince açılır: açılış beklemesin
        if self.ayarlar["menu_dar"]:
            self._menu_genisligi(self.DAR, anim=False)
        self._acilis()

    # ------------------------------------------------------------------
    # Sunucu: giriş, görevler, bildirim, saatin yanındaki simge
    # ------------------------------------------------------------------
    @property
    def oturum(self):
        """Sunucunun giriş cevabı {'jeton','rol','ad','kullanici'}; girilmediyse None"""
        return self.gorev_ekrani.oturum

    def _lab_mi(self):
        """Laboratuvar hesabı: metotlar ve personel görünmez, sadece iş panosu"""
        return self.oturum is not None and not self.gorev_ekrani.admin_mi()

    def _acilis(self):
        """Program açılırken: oturum açık bırakıldıysa doğrudan, yoksa giriş ekranıyla"""
        ot = self.ayarlar["sunucu_oturum"]
        if self.ayarlar["sunucu_kodu"] and ot:
            self._oturumu_ac(ot)
        elif self.ayarlar["sunucusuz"]:
            self.listeyi_kur()
            self.kapi.setCurrentIndex(0)
        else:
            self._kilitle()

    def _girildi(self, cevap, hatirla):
        onceki = self.ayarlar["son_giren"]
        self.ayarlar.veri.update(sunucu_oturum=cevap if hatirla else None, sunucusuz=False, son_giren=cevap["kullanici"])
        if onceki != cevap["kullanici"]:
            self.ayarlar.veri["sunucu_gorulen"] = []
        self.ayarlar.kaydet()
        self._oturumu_ac(cevap)

    def _oturumu_ac(self, cevap):
        g = self.gorev_ekrani
        g.oturum, g.gorevler, g.kisiler, g._imza = cevap, [], [], None
        g.kayit_bekleyen.clear()
        self.ayarlar_ekrani.oturum = cevap
        self.kapi.setCurrentIndex(0)
        g.ciz()
        self._gorunumu_ayarla()
        self._sec("__gorev__")
        self._tepsi_kur(True)
        self._nobeti_bitir()
        self._nobetci = Nobetci(self.ayarlar["sunucu_kodu"], cevap["jeton"], self)
        self._nobetci.okundu.connect(self._liste_geldi)
        self._nobetci.koptu.connect(lambda h: g.yenile(g.gorevler, g.kisiler, h))
        self._nobetci.kapandi.connect(self._oturum_gecersiz)
        self._nobetci.start()
        self._esitleyiciyi_kur()

    def _nobeti_bitir(self):
        n, self._nobetci = self._nobetci, None
        if n is not None:
            for x in (n.okundu, n.koptu, n.kapandi):
                x.disconnect()
            n.bitir()

    def _oturumdan_cik(self):
        self._nobeti_bitir()
        self._esitleyiciyi_bitir()
        self._esit_soruldu = False
        self.gorev_ekrani.oturum = self.ayarlar_ekrani.oturum = None
        self.gorev_ekrani.gorevler, self.gorev_ekrani._imza = [], None
        self.gorev_ekrani.taslak.clear()
        self._tepsi_kur(False)
        self._gorunumu_ayarla()

    def _kilitle(self, mesaj=""):
        """Giriş ekranı"""
        self._oturumdan_cik()
        self.kapi.setCurrentIndex(1)
        self.giris.ac(mesaj)

    def _oturum_gecersiz(self, mesaj):
        self.ayarlar["sunucu_oturum"] = None
        self._kilitle(mesaj)

    def _sunucusuz(self):
        """Giriş ekranında 'Sunucusuz devam et'. Bağlantı kodu hiç girilmediyse bir daha sorulmaz; girildiyse sadece bu sefer."""
        if not self.ayarlar["sunucu_kodu"]:
            self.ayarlar["sunucusuz"] = True
        self._oturumdan_cik()
        self.listeyi_kur()
        self.kapi.setCurrentIndex(0)

    def _sunucu_degisti(self):
        """Ayarlar'da bağlantı kodu girildi ya da kaldırıldı"""
        if self.ayarlar["sunucu_kodu"]:
            self._kilitle()
        else:
            self._oturumdan_cik()

    def _oturumu_kapat(self):
        """Başkası girecek: kaydedilmemiş iş varsa önce sorulur"""
        if not all(s.kaydedilmemis_sor() for s in self.sayfalar.values()):
            return
        self._esitlemeyi_bosalt()
        try:
            self.gorev_ekrani.iste("cikis")
        except SunucuHatasi:
            pass                                 # sunucuya ulaşılamasa da bu bilgisayarda oturum kapanır
        self.ayarlar["sunucu_oturum"] = None
        self.giris.kullanici.clear()
        self._kilitle()

    def _kod_ver(self, kisi):
        """Admin, Personel sayfasından gönderme kodu veriyor"""
        KodVerme(self, kisi, lambda kod: self.gorev_ekrani.iste("kod_ver", kisa=kisi["kisa"], kod=kod)).exec()

    def _sifre_ver(self, hesap, baslik):
        SifreVerme(self, baslik, lambda s: self.gorev_ekrani.iste("sifre_degistir", kullanici=hesap, sifre=s)).exec()

    def _personeli_aktar(self, sunucuda=None):
        """Personel listesi adminin bilgisayarları arasında eşitlenir. sunucuda: görev listesiyle gelen kişiler"""
        g, burada, onceki = self.gorev_ekrani, personel_listesi(self.ayarlar), self.ayarlar["sunucu_personel"] or []

        def birlestir(kisiler):
            return personel_birlestir(burada, [{"ad": k["ad"], "kisa": k["kisa"]} for k in kisiler if k["aktif"]], onceki)

        def ayni(x, y):
            return {p["kisa"]: p["ad"] for p in x} == {p["kisa"]: p["ad"] for p in y}
        try:
            if sunucuda is not None:
                yeni, yaz, sil = birlestir(sunucuda)
                if not yaz and not sil and ayni(yeni, burada) and ayni(yeni, onceki):
                    return
            yeni, yaz, sil = birlestir(g.iste("liste")["kisiler"])       # eldeki liste eskimiş olabilir: karar taze listeyle
            if yaz or sil:
                g.iste("kisiler_yaz", kisiler=yaz, silinen=sil)
        except SunucuHatasi:
            return                               # bağlantı yok: pano zaten söylüyor, sonra yeniden bakılır
        self.ayarlar.veri["sunucu_personel"] = yeni
        if ayni(yeni, burada):
            self.ayarlar.kaydet()
            return
        self.ayarlar["personel"] = yeni          # başka bilgisayarda eklenen / silinen kişiler
        self.personel_ekrani.listeyi_ciz()
        if QApplication.activeModalWidget() is None:
            for x in self.sayfalar.values():
                if not self._mesgul_mu(x.metot.kod):
                    x.ekranlari_kur()

    # ------------------------------------------------------------------
    # Metotların eşitlenmesi (arayuz/esitleyici.py)
    # ------------------------------------------------------------------
    def _esitleyiciyi_kur(self):
        self._esitleyiciyi_bitir()
        if self.gorev_ekrani.admin_mi() and self.ayarlar["esitleme"]:
            e = self._esitleyici = Esitleyici(self.ayarlar, self.oturum, self)
            e.mesgul_mu = self._mesgul_mu
            e.durum_degisti.connect(self._esitleme_yaz)
            e.metot_geldi.connect(self._metot_geldi)
            e.metotlar_degisti.connect(self._listeyi_tazele)
            e.metot_silindi.connect(self._metot_kalkti)
        self._esitleme_yaz()
        self._adimlari_ciz()

    def _esitleyiciyi_bitir(self):
        e, self._esitleyici = self._esitleyici, None
        if e is not None:
            for x in (e.durum_degisti, e.metot_geldi, e.metotlar_degisti, e.metot_silindi):
                x.disconnect()
            e.bitir()
            e.deleteLater()

    def _esitlemeyi_bosalt(self):
        """Kaydedilip henüz sunucuya gitmeyen varsa kapanmadan gönderilir"""
        if self._esitleyici is not None and self._esitleyici.degisen_var():
            QApplication.setOverrideCursor(Qt.WaitCursor)
            try:
                self._esitleyici.bosalt()
            finally:
                QApplication.restoreOverrideCursor()

    def _esitleme_sor(self, elle=False):
        """Metotlar eşitlensin mi: bu bilgisayarda bir kez kendiliğinden, sonra Eşitle ve güncelle'den istenirse"""
        if self.oturum is None or not self.gorev_ekrani.admin_mi() or (self.ayarlar["esitleme"] is not None and not elle):
            return
        if QApplication.activeModalWidget() is not None or not self.isVisible():
            QTimer.singleShot(3000, self._esitleme_sor)
            return
        n = len(metotlari_listele())
        c = secenek_sor(self, "Metotlar eşitlensin mi?", "%s Sunucudakiler de bu bilgisayara iner. Böylece hangi bilgisayardan girerseniz girin kaldığınız "
                        "yerden devam edersiniz.\n\nExcel'ler, kartlar, Word raporları ve dosyaların şifreleri sunucunuza gider; sadece admin hesabı açabilir. "
                        "Sonradan Ayarlar'dan açıp kapatabilirsiniz." % ("Bu bilgisayardaki %d metot sunucuya gönderilir." % n if n else "Bu bilgisayarda metot yok."),
                        [("Bu bilgisayarda olmasın", False), ("Eşitle", True)])
        if c is not None:
            self._esitleme_ayari(c)

    def _esitleme_ayari(self, acik):
        self.ayarlar["esitleme"] = acik
        self._esitleyiciyi_kur()
        self.ayarlar_ekrani.sunucuyu_ciz()

    def _mesgul_mu(self, kod):
        """Metotta kaydedilmemiş iş var mı (yazılmakta olan hücre dahil)"""
        s = self.sayfalar.get(kod)
        if s is None:
            return False
        if s.isVisible():
            s.girisi_tamamla()
        return s.degisiklik_var

    def _metot_geldi(self, kod):
        s = self.sayfalar.get(kod)
        if s is not None:
            s.ekranlari_kur()
            s._baslik_yaz()
            s._durum_yaz("Diğer bilgisayardaki son hali geldi", "tamam")

    def _metot_kalkti(self, kod):
        """Metot diğer bilgisayarda silinmiş"""
        s = self.sayfalar.pop(kod, None)
        if s is not None:
            s.canli_kapat()
            self.yigin.removeWidget(s)
            s.deleteLater()
        self._listeyi_tazele()

    def _listeyi_tazele(self):
        s, w = self._aktif_sayfa(), self.yigin.currentWidget()
        if s is not None and s.metot.kod in self.sayfalar:
            self.listeyi_kur(secilecek=s.metot.kod)
        else:
            self.listeyi_kur(ac=w is self.bos or s is not None)

    def _esitleme_yaz(self):
        e = self._esitleyici
        if self.yigin.currentWidget() is self.esit_ekrani:
            self.esit_ekrani.esitleme_yaz(self.oturum is not None, self._lab_mi(), e)
        yazi, aciklama, dikkat = e.yazi() if e is not None else ("", "", False)
        simge = ikon("esit", RENK["uyari"] if dikkat else None)
        yazi = yazi if dikkat else ESIT_ADI              # sorun yoksa menü hep aynı dursun
        self.esit_dugme.setText(yazi)
        for d in [self.esit_dugme] + ([self.esit_dar] if self._dar_esit_var() else []):
            d.setIcon(simge)
            d.setToolTip("%s. %s" % (yazi, aciklama) if dikkat and aciklama else yazi)
        if e is not None and any((s["kimlik"], s["rev"]) not in self._sorulan for s, _y in e.sorulacak):
            QTimer.singleShot(0, self._cakismalari_sor)

    def _dar_esit_var(self):
        try:
            return self.esit_dar.parent() is not None
        except (AttributeError, RuntimeError):          # henüz çizilmedi ya da silindi
            return False

    def _esitlemeye_bas(self):
        e = self._esitleyici
        if e is None:
            return
        if e.sorulacak:
            self._cakismalari_sor(hepsi=True)
        else:
            e.simdi()

    def _cakismalari_sor(self, hepsi=False):
        """İki bilgisayarda da değişmiş metotlar: hangisi kalsın"""
        e = self._esitleyici
        if e is None or QApplication.activeModalWidget() is not None or not self.isVisible():
            return
        if e.calisiyor:
            QTimer.singleShot(500, lambda: self._cakismalari_sor(hepsi))
            return
        for s, y in list(e.sorulacak):
            if not hepsi and (s["kimlik"], s["rev"]) in self._sorulan:
                continue
            self._sorulan.add((s["kimlik"], s["rev"]))
            burada, orada = e.fark_yazisi(s, y)
            secenek = [("Sonra karar vereceğim", None), ("Diğeri kalsın", "orada"), ("Buradaki kalsın", "burada")]
            bas, ek = "%s iki bilgisayarda da değişmiş." % y.metot.ad, ""
            if e.e.ayri_eklenmis(y):                   # aynı adlı iki ayrı metot olabilir
                bas = "%s adında bir metot sunucuda da var." % y.metot.ad
                ek = "Farklı metotlarsa ikisi de kalsın; buradaki \"%s\" adını alır, sonra değiştirebilirsiniz. Aynı metotsa birini seçin. " % e.yeni_ad(y)
                secenek = [("Sonra", None)] + secenek[1:] + [("İkisi de kalsın", "ikisi")]
            c = secenek_sor(self, "Hangisi kalsın?", "%s\n\nBuradaki son değişiklik: %s\nDiğeri: %s\n\n%s"
                            "Seçmediğiniz hali silinmez, metodun kayıt klasöründe Yedek içinde durur." % (bas, burada, orada, ek), secenek)
            if c and self._esitleyici is e:
                if c != "burada" and self._mesgul_mu(y.metot.kod):
                    uyar(self, "Önce kaydedin", "%s metodunda kaydedilmemiş değişiklikler var. Kaydedin ya da geri alın, sonra yeniden seçin." % y.metot.ad)
                    return
                e.karar_ver(s, y, c)
                return                                # sıradaki, bu bitince kendiliğinden sorulur

    def _gorunumu_ayarla(self):
        lab, girisli = self._lab_mi(), self.oturum is not None
        self.gorev_dugme.setVisible(girisli)
        self.gorev_dugme.setText("İş panosu" if lab else "Görevler")
        self.oturum_dugme.setVisible(girisli)
        self.oturum_dugme.setText("Çıkış yap (%s)" % self.oturum["kullanici"] if girisli else "")
        self.liste_kap.widget().setVisible(not lab)
        self.yeni_dugme.setVisible(not lab)
        self.personel_dugme.setVisible(not lab)
        self.ayarlar_ekrani.sunucuyu_ciz()
        self.personel_ekrani.listeyi_ciz()
        if not girisli and self.yigin.currentWidget() is self.gorev_ekrani:
            self.listeyi_kur()
        else:
            self._adimlari_ciz()

    def _liste_geldi(self, v):
        g = self.gorev_ekrani
        if g.oturum is None:
            return
        eski = g.kisiler
        g.yenile(v["gorevler"], v["kisiler"])
        if g.admin_mi():
            self._personeli_aktar(v["kisiler"])
            if self._esitleyici is not None:
                self._esitleyici.sunucu_surumu(v.get("metot_surum"))
            elif self.ayarlar["esitleme"] is None and v.get("metot_surum") is not None and not self._esit_soruldu:
                self._esit_soruldu = True
                QTimer.singleShot(300, self._esitleme_sor)
        if eski != v["kisiler"]:
            self.personel_ekrani.listeyi_ciz()
        n, ad = g.bekleyen_is(), "İş panosu" if self._lab_mi() else "Görevler"
        self.gorev_dugme.setText("%s (%d)" % (ad, n) if n else ad)
        if self._tepsi is not None:
            self._tepsi.setToolTip("Egetest Metot Validasyon" + (", %d iş bekliyor" % n if n else ""))
        # yeni gelişmeler bir kez bildirilir
        simdi = olaylar(v["gorevler"], g.admin_mi(), g.ad)
        gorulen = self.ayarlar["sunucu_gorulen"] or []
        yeni = [yazi for anahtar, yazi in simdi if anahtar not in gorulen]
        if [a for a, _y in simdi] != gorulen:
            self.ayarlar["sunucu_gorulen"] = [a for a, _y in simdi]
        if yeni:
            self.bildir(yeni)

    def bildir(self, yazilar):
        if self._tepsi is not None:
            self._tepsi.showMessage("Egetest" if len(yazilar) == 1 else "%d yeni gelişme var" % len(yazilar), "\n".join(yazilar[:4]),
                                    QSystemTrayIcon.Information, 10000)

    def _tepsi_kur(self, var):
        if not var or not QSystemTrayIcon.isSystemTrayAvailable():
            if self._tepsi is not None:
                self._tepsi.hide()
                self._tepsi.deleteLater()
                self._tepsi = None
            QApplication.setQuitOnLastWindowClosed(True)
            return
        if self._tepsi is not None:
            return
        QApplication.setQuitOnLastWindowClosed(False)          # pencere gizliyken açılıp kapanan bir uyarı programı kapatmasın
        self._tepsi = QSystemTrayIcon(QApplication.windowIcon(), self)
        m = QMenu(self)
        m.addAction("Aç", self._one)
        m.addAction("Çık", self._cik)
        self._tepsi.setContextMenu(m)
        self._tepsi.activated.connect(lambda n: self._one() if n in (QSystemTrayIcon.Trigger, QSystemTrayIcon.DoubleClick) else None)
        self._tepsi.messageClicked.connect(lambda: (self._one(), None if self.kapi.currentIndex() else self._sec("__gorev__")))
        self._tepsi.show()

    def _one(self):
        one_getir(self)

    def _cik(self):
        self._cikiliyor = True
        self.close()
        self._cikiliyor = False                 # kaydetme sorusunda vazgeçildiyse program açık kalır

    def _gorev_al(self, g):
        """Admin gelen ölçümü alıyor: görevin metodu açılır, ölçümler LOQ adımına yerleştirilir"""
        metotlar = metotlari_listele()
        m = next((x for x in metotlar if g["metot_kod"] in (kimlik(x), x.kod)), None) or next((x for x in metotlar if x.ad == g["metot"]), None)
        if m is None:
            uyar(self, "Metot bu bilgisayarda yok", "%s metodu bu programda bulunamadı. Görevi açan bilgisayardan alın ya da metodu aynı adla ekleyin." % g["metot"])
            return
        self._sec(m.kod)
        s = self._aktif_sayfa()
        if s is None or s.metot.kod != m.kod:
            return                              # kaydetme sorusunda vazgeçildi
        e = self.gorev_ekrani

        def vazgecildi():
            e.kayit_bekleyen.discard(g["son_no"])
            e.ciz()
        if s.gorevden_al(g, lambda: e.kaydedildi(g), vazgecildi):
            e.kayit_bekleyen.add(g["son_no"])
            e.ciz()

    # ------------------------------------------------------------------
    # Açık metodun adımları (metodun altında girintili; dar modda sadece işaret)
    # ------------------------------------------------------------------
    def _adim_ikonu(self, sayfa, a):
        d = sayfa.adim_durumu(a)
        return durum_ikonu(d) if d else ikon({"ozet": "liste", "dosyalar": "dosya"}[a["tur"]])

    def _adimlari_ciz(self):
        for _a, d in self.adim_dugmeleri:
            self.liste.removeWidget(d)
            d.setParent(None)
            d.deleteLater()
        while self.dar_liste.count():
            w = self.dar_liste.takeAt(0).widget()
            if w:
                w.setParent(None)
                w.deleteLater()
        self.adim_dugmeleri, self.dar_dugmeleri = [], []
        s = self._aktif_sayfa()
        for kod, d in self.dugmeler.items():
            acik = bool(s and s.metot.kod == kod)
            stil_yenile(d, acik=acik)
            d.setIcon(ikon("asagi" if acik and not self._adimlar_kapali else "sag", RENK["vurgu_koyu" if acik else "soluk"], 12))
        if s and s.metot.kod in self.dugmeler:
            ana = self.dugmeler[s.metot.kod]
            yer = self.liste.indexOf(ana) + 1
            for i, a in enumerate(s.adimlar):
                d = QPushButton(a["ad"])
                d.setObjectName("adim")
                d.setCheckable(True)
                d.setToolTip(a["ad"])
                d.clicked.connect(lambda _=False, w=a["w"]: s._goster(w))
                self.liste.insertWidget(yer + i, d)
                d.setVisible(not ana.isHidden() and not self._adimlar_kapali)      # yerine konduktan SONRA; önce olursa ayrı pencere gibi parlar
                self.adim_dugmeleri.append((a, d))
                k = QPushButton()
                k.setObjectName("adimDar")
                k.setCheckable(True)
                k.setFixedSize(32, 32)
                k.setToolTip(a["ad"])
                k.clicked.connect(lambda _=False, w=a["w"]: s._goster(w))
                self.dar_liste.addWidget(k)
                self.dar_dugmeleri.append((a, k))
        self.dar_liste.addStretch(1)
        alt = [("gorev", "İş panosu" if self._lab_mi() else "Görevler", "__gorev__")] if self.oturum else []
        alt += [] if self._lab_mi() else [("kisi", "Personel", "__personel__")]
        for ad, yazi, kod in alt + [("esit", ESIT_ADI, "__esit__"), ("ayar", "Ayarlar", None)]:
            k = QPushButton()
            k.setObjectName("adimDar")
            k.setIcon(ikon(ad))
            k.setFixedSize(32, 32)
            k.setToolTip(yazi)
            k.setCheckable(True)
            k.setChecked(self.yigin.currentWidget() is {"__gorev__": self.gorev_ekrani, "__personel__": self.personel_ekrani,
                                                        "__esit__": self.esit_ekrani}.get(kod, self.ayarlar_ekrani))
            if kod == "__esit__":
                self.esit_dar = k
            k.clicked.connect(lambda _=False, x=kod: self._sec(x))
            self.dar_liste.addWidget(k)
        self._esitleme_yaz()
        self._adimlari_isaretle()

    def _adimlari_isaretle(self):
        """Durum işaretlerini ve seçili adımı yeniler (veri girdikçe çağrılır)."""
        s = self._aktif_sayfa()
        if not s:
            return
        acik = s.acik_adim()
        for a, d in self.adim_dugmeleri + self.dar_dugmeleri:
            d.setIcon(self._adim_ikonu(s, a))
            d.setIconSize(QSize(16, 16))
            d.setChecked(a is acik)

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
        self.daralt_dugme.setIcon(ikon("sag" if dar else "sol"))
        self.daralt_dugme.setToolTip("Menüyü aç" if dar else "Menüyü daralt")
        self.marka_kutusu.setVisible(not dar)
        self.menu_govde.setVisible(not dar)
        self.dar_govde.setVisible(dar)
        self.kenar.setFixedWidth(hedef)

    def _personel_degisti(self):
        """Personel listesi değişince açık veri ekranlarındaki seçim kutuları yenilensin."""
        for s in self.sayfalar.values():
            s.ekranlari_kur()
        if self.gorev_ekrani.admin_mi():
            self._personeli_aktar()

    def _bos_ekran(self):
        w = QWidget()
        l = QVBoxLayout(w)
        l.setContentsMargins(32, 80, 32, 28)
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

    def listeyi_kur(self, secilecek=None, ac=True):
        """Soldaki menüyü kurar: kategori başlıkları ve altlarında metotlar.
        Başlığa tıklayınca o kategori açılır/kapanır (durum ayarlarda saklanır)."""
        for w in self.liste_ogeleri:
            if isinstance(w, QPushButton) and w in self.menu_grubu.buttons():
                self.menu_grubu.removeButton(w)
            self.liste.removeWidget(w)
            w.setParent(None)
            w.deleteLater()
        self.liste_ogeleri, self.dugmeler, self.kategori_dugmeleri = [], {}, {}
        for _a, d in self.adim_dugmeleri:
            self.liste.removeWidget(d)
            d.setParent(None)
            d.deleteLater()
        self.adim_dugmeleri = []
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
            for mt in sorted(gruplar[kat], key=lambda m: tr_sira(m.ad)):
                d = QPushButton(self._kisalt(mt.ad))
                d.setObjectName("metotDugme")
                d.setToolTip(mt.ad)
                d.setProperty("kategori", kat)
                d.clicked.connect(lambda _=False, k=mt.kod: self._metoda_tikla(k))
                d.setIconSize(QSize(12, 12))
                d.setIcon(ikon("sag", RENK["soluk"], 12))
                self.liste.insertWidget(i, d)
                d.setVisible(kat not in kapali)
                self.liste_ogeleri.append(d)
                self.dugmeler[mt.kod] = d
                i += 1
            self._kategori_yazisi(kat, len(gruplar[kat]), kat not in kapali)
        if not ac:                                             # açık ekran değişmesin, sadece menü yenilensin
            self._adimlari_ciz()
        elif secilecek and secilecek in self.dugmeler:
            self._sec(secilecek)
        elif self.ayarlar["son_metot"] in self.dugmeler:      # program en son çalışılan metodun Özet'iyle açılır
            self._sec(self.ayarlar["son_metot"])
        elif metotlar:
            self._sec(sorted(gruplar[sira[0]], key=lambda m: tr_sira(m.ad))[0].kod)
        else:
            self.yigin.setCurrentWidget(self.bos)
            self._adimlari_ciz()

    def _kategori_yazisi(self, kat, adet, acik):
        self.kategori_dugmeleri[kat].setText("%s  (%d)" % (kat, adet))
        self.kategori_dugmeleri[kat].setIcon(ikon("asagi" if acik else "sag", RENK["soluk"], 12))
        self.kategori_dugmeleri[kat].setIconSize(QSize(12, 12))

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
        s = self._aktif_sayfa()
        if s and s.metot.kategori == kat:
            for _a, d in self.adim_dugmeleri:
                d.setVisible(acik and not self._adimlar_kapali)
        self._kategori_yazisi(kat, adet, acik)

    # ------------------------------------------------------------------
    # Güncelleme
    # ------------------------------------------------------------------
    def guncellemeye_bak(self, elle=False):
        """Arka planda yeni sürüm arar. elle=True: kullanıcı istedi, sonuç her durumda yazılır."""
        if self._bakici is not None and self._bakici.isRunning():
            return
        self._bakici = Bakici(self)
        self._bakici.bulundu.connect(lambda b: self._surum_bulundu(b, elle))
        if elle:
            self.esit_ekrani.guncelleme_yaz("Bakılıyor", mesgul=True)
            self._bakici.olmadi.connect(self.esit_ekrani.guncelleme_yaz)
        self._bakici.start()

    def _surum_bulundu(self, bilgi, elle):
        yeni = gn.yeni_mi(bilgi["surum"], SURUM)
        self._yeni_surum = bilgi if yeni else None
        self.guncelle_dugme.setVisible(yeni)
        if yeni:
            self.guncelle_dugme.setText("Güncelle (%s)" % bilgi["surum"])
            self.esit_ekrani.guncelleme_yaz("Sürüm %s kullanıyorsunuz, %s hazır." % (SURUM, bilgi["surum"]), var=True)
        else:
            self.esit_ekrani.guncelleme_yaz("Sürüm %s, en güncel sürüm." % SURUM)
        if yeni and elle:
            self.guncelle()

    def _guncelleme_istendi(self):
        self.guncelle() if self._yeni_surum else self.guncellemeye_bak(elle=True)

    def guncelle(self):
        if not self._yeni_surum:
            return
        if not gn.paketli():
            uyar(self, "Sürüm %s hazır" % self._yeni_surum["surum"],
                 "Program koddan çalışıyor. VS Code terminalinde git pull yapıp yeniden açın.")
            return
        p = GuncellemePenceresi(self._yeni_surum, SURUM,
                                lambda: all(s.kaydedilmemis_sor() for s in self.sayfalar.values()), self)
        if p.exec() == QDialog.Accepted:
            self.yeniden_baslat = True          # uygulama.py kapanınca yeni exe'yi açar
            self.close()

    def _aktif_sayfa(self):
        w = self.yigin.currentWidget()
        return w if isinstance(w, MetotSayfasi) else None

    def _metoda_tikla(self, kod):
        """Menüde metoda tıklama: kapalıysa açar ve adımlarını altında listeler, açıksa adımları kapatır."""
        s = self._aktif_sayfa()
        if s and s.metot.kod == kod:
            self._adimlar_kapali = not self._adimlar_kapali
            self._menu_secimi(kod)
            self._adimlari_ciz()
            return
        eski, self._adimlar_kapali = self._adimlar_kapali, False
        self._sec(kod)
        if self._aktif_sayfa() is s and s is not None:     # kaydetme sorusunda vazgeçildi: menü olduğu gibi kalsın
            self._adimlar_kapali = eski

    def _sec(self, kod):
        """kod=None -> Ayarlar; '__personel__' -> Personel; '__gorev__' -> Görevler; '__esit__' -> Eşitle ve güncelle; değilse o metodun sayfası."""
        aktif = self._aktif_sayfa()
        if aktif and aktif.metot.kod != kod and not aktif.kaydedilmemis_sor():
            # vazgeçildi: seçimi eski metotta bırak
            self._menu_secimi(aktif.metot.kod)
            return
        if kod is None:
            self.yigin.setCurrentWidget(self.ayarlar_ekrani)
            self._menu_secimi(None)
            self._adimlari_ciz()
            return
        if kod == "__gorev__":
            self.yigin.setCurrentWidget(self.gorev_ekrani)
            self._menu_secimi("__gorev__")
            self._adimlari_ciz()
            return
        if kod == "__esit__":
            self.yigin.setCurrentWidget(self.esit_ekrani)
            self._menu_secimi("__esit__")
            self._adimlari_ciz()
            return
        if kod == "__personel__":
            self.personel_ekrani.listeyi_ciz()
            self.yigin.setCurrentWidget(self.personel_ekrani)
            self._menu_secimi("__personel__")
            self._adimlari_ciz()
            return
        if kod not in self.sayfalar:
            mt = next(m for m in metotlari_listele() if m.kod == kod)
            s = MetotSayfasi(mt, self.ayarlar)
            s.adi_degisti.connect(lambda k=kod: self._adi_degisti(k))
            s.silindi.connect(lambda k=kod: self._metot_sil(k))
            s.kategori_degisti.connect(lambda k=kod: self.listeyi_kur(secilecek=k))
            s.adimlar_degisti.connect(lambda x=s: self._adimlari_ciz() if x is self._aktif_sayfa() else None)
            s.durum_degisti.connect(lambda x=s: self._adimlari_isaretle() if x is self._aktif_sayfa() else None)
            self.sayfalar[kod] = s
            self.yigin.addWidget(s)
        d = self.dugmeler[kod]
        self.yigin.setCurrentWidget(self.sayfalar[kod])
        self.sayfalar[kod].disaridan_yenile()
        if self.ayarlar["son_metot"] != kod:
            self.ayarlar["son_metot"] = kod
        if d.property("kategori") in (self.ayarlar["kapali_kategoriler"] or []):
            self._kategori_ac_kapa(d.property("kategori"))
        self._menu_secimi(kod)
        self._adimlari_ciz()

    def _menu_secimi(self, kod):
        """Metotlarda seçili adım işaretlenir; Personel ve Ayarlar'da düğmenin kendisi."""
        self.menu_grubu.setExclusive(False)
        for b in self.menu_grubu.buttons():
            b.setChecked(False)
        self.menu_grubu.setExclusive(True)
        if kod is None:
            self.ayar_dugme.setChecked(True)
        elif kod == "__personel__":
            self.personel_dugme.setChecked(True)
        elif kod == "__gorev__":
            self.gorev_dugme.setChecked(True)
        elif kod == "__esit__":
            self.esit_dugme.setChecked(True)

    def yeni_metot(self):
        s = self._aktif_sayfa()
        if s and not s.kaydedilmemis_sor():
            return
        son = next((b["orijinal"] for m in metotlari_listele() for b in [m.sablon_bilgi("mv")] if b), "")
        k = os.path.dirname(son)
        p = YeniMetotPenceresi(self, k if os.path.isdir(k) else "")
        if p.exec() != QDialog.Accepted:
            return
        mt = metot_olustur(p.ad.text(), None, p.kategori.currentText())
        rol = "mv"
        try:
            for rol in ("mv", "kk", "word"):
                if rol in p.dosyalar:
                    mt.sablon_yukle(rol, *p.dosyalar[rol], onay=p.onay if rol == "mv" else None)
            if p.bosalsin.isChecked():
                mt.olcumleri_bosalt()
        except Exception as h:
            metot_sil(mt)
            uyar(self, "Metot oluşturulamadı", "%s: %s" % (ROL_ADLARI[rol], h))
            return
        for rol in ("mv", "kk", "word"):                  # aynı adla daha önce kaydedilmiş dosya varsa
            if mt.sablon_yolu(rol):
                eski_kayit_sor(self, mt, self.ayarlar, rol)
        self.listeyi_kur(secilecek=mt.kod)

    def _kisalt(self, ad):
        """Menüye sığmayan uzun adları '…' ile kısaltır (tam adı fareyle üzerine gelince görünür)."""
        return self.fontMetrics().elidedText(ad, Qt.ElideRight, 190)

    def _adi_degisti(self, kod):
        ad = self.sayfalar[kod].metot.ad
        self.dugmeler[kod].setText(self._kisalt(ad))
        self.dugmeler[kod].setToolTip(ad)

    def _metot_sil(self, kod):
        s = self.sayfalar.pop(kod)
        s.canli_kapat()
        if self._esitleyici is not None:             # sunucudan da silinsin; eşitlenmemişse hiçbir şey yapmaz
            self._esitleyici.e.silindi(s.metot)
        elif self.ayarlar["esitleme"] and self.ayarlar["sunucu_kodu"]:
            Esitleme(self.ayarlar, parmak_izi(self.ayarlar["sunucu_kodu"])).silindi(s.metot)
        metot_sil(s.metot)
        self.yigin.removeWidget(s)
        s.deleteLater()
        self.listeyi_kur()

    def _ayar_degisti(self):
        """Kayıt şekli/klasörü değişince açık metot sayfalarını yeniden kur (doğru dosya açılsın)."""
        for s in self.sayfalar.values():
            s.ekranlari_kur()

    def changeEvent(self, e):
        super().changeEvent(e)
        # Excel'den programa dönüldü: dosya orada değiştiyse yeni hali okunsun
        if e.type() == QEvent.ActivationChange and self.isActiveWindow():
            s = self._aktif_sayfa()
            if s:
                QTimer.singleShot(0, s.disaridan_yenile)

    def closeEvent(self, e):
        for s in self.sayfalar.values():
            if not s.kaydedilmemis_sor():
                e.ignore()
                return
        try:
            self.ayarlar["pencere"] = boyut_bilgisi(self)
        except OSError:
            pass                    # boyut saklanamadıysa kapanmaya engel değil
        app = QApplication.instance()
        if self._tepsi is not None and self.ayarlar["arka_plan"] and not (self._cikiliyor or self.yeniden_baslat or app.isSavingSession()):
            e.ignore()
            self.hide()
            if not self.ayarlar["tepsi_soylendi"]:
                self.ayarlar["tepsi_soylendi"] = True
                self._tepsi.showMessage("Program saatin yanında açık", "Yeni görev gelince haber verir. Kapatmak için simgeye sağ tıklayıp Çık deyin.",
                                        QSystemTrayIcon.Information, 10000)
            return
        if not app.isSavingSession():
            self._esitlemeyi_bosalt()
        self._nobeti_bitir()
        self._esitleyiciyi_bitir()
        for s in self.sayfalar.values():
            s.canli_kapat()
        if self._tepsi is not None:
            self._tepsi.hide()
        e.accept()
        if self._tepsi is not None:
            QTimer.singleShot(0, app.quit)
