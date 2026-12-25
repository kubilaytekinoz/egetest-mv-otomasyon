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
from cekirdek.ortak import Ortak, olaylar
from cekirdek.personel import personel_listesi, tr_sira
from cekirdek.metotlar import (ad_kullaniliyor, metotlari_listele, metot_olustur, metot_sil,
                               eski_surumden_tasi, kategorileri_listele, duzeni_denetle, ROL_ADLARI)
from .metot_sayfasi import MetotSayfasi, eski_kayit_sor
from .ayarlar_ekrani import AyarlarEkrani
from .giris_ekrani import GirisBilgisi, GirisEkrani
from .gorevler import GorevlerEkrani, Nobetci
from .personel_ekrani import PersonelEkrani
from .parcalar import (ikon, durum_ikonu, stil_yenile, uyar, dosya_sec)
from cekirdek import guncelleme as gn
from .guncelleme_penceresi import Bakici, GuncellemePenceresi
from .pencere import boyut_bilgisi, one_getir
from .stil import RENK

SURUM = "3.23.0"


class YeniMetotPenceresi(QDialog):
    """'Yeni metot' düğmesine basınca açılan pencere: ad, kategori ve metodun kendi dosyaları."""

    def __init__(self, parent=None, klasor=""):
        super().__init__(parent)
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
                duzeni_denetle(*x)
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
        self.kapi = QStackedWidget()             # ortak çalışmada önce giriş ekranı, sonra program
        self.setCentralWidget(self.kapi)
        self.kapi.addWidget(merkez)
        self.giris = GirisEkrani(ayarlar)
        self.giris.girildi.connect(self._girildi)
        self.giris.kur_istendi.connect(self._ilk_kurulum)
        self.giris.kes_istendi.connect(lambda: self.ayarlar_ekrani._ortak_kes())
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
        self.gorev_dugme = QPushButton("Görevler")            # sadece ortak klasör seçiliyse görünür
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
        self.ayar_dugme = QPushButton("Ayarlar")
        self.ayar_dugme.setIcon(ikon("ayar"))
        self.ayar_dugme.setCheckable(True)
        self.ayar_dugme.setObjectName("altMenu")
        mg.addWidget(self.ayar_dugme)
        self.oturum_dugme = QPushButton()            # sadece ortak çalışmada: kim girdi, çıkış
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

        # ---------------- sağ taraf ----------------
        self.yigin = QStackedWidget()
        self.yigin.setObjectName("icerik")
        yatay.addWidget(self.yigin, 1)

        self.ayarlar_ekrani = AyarlarEkrani(ayarlar)
        self.ayarlar_ekrani.ayar_degisti.connect(self._ayar_degisti)
        self.ayarlar_ekrani.guncelleme_iste.connect(self._guncelleme_istendi)
        self.ayarlar_ekrani.guncelleme_yaz("Sürüm %s" % SURUM)
        self.yigin.addWidget(self.ayarlar_ekrani)
        self.ayar_dugme.clicked.connect(lambda: self._sec(None))

        self.personel_ekrani = PersonelEkrani(ayarlar)
        self.personel_ekrani.degisti.connect(self._personel_degisti)
        self.personel_ekrani.girisler = lambda: ({k["kisa"]: k for k in self.gorev_ekrani.kisiler}
                                                 if self.ayarlar["ortak_klasor"] and self.gorev_ekrani.admin_mi() else None)
        self.personel_ekrani.giris_ver = self._giris_ver
        self.ayarlar_ekrani.personel_eklendi.connect(self.personel_ekrani.listeyi_ciz)
        self.yigin.addWidget(self.personel_ekrani)
        self.personel_dugme.clicked.connect(lambda: self._sec("__personel__"))

        self.gorev_ekrani = GorevlerEkrani(ayarlar)
        self.gorev_ekrani.metotlar = lambda: [m for m in metotlari_listele() if m.sablon_yolu("mv")]
        self.gorev_ekrani.al_istendi.connect(self._gorev_al)
        self.gorev_ekrani.degisti.connect(self._ortaga_bak)
        self.yigin.addWidget(self.gorev_ekrani)
        self.gorev_dugme.clicked.connect(lambda: self._sec("__gorev__"))
        self.ayarlar_ekrani.ortak_degisti.connect(self._ortak_kur)
        self._nobetci, self._tepsi, self._cikiliyor, self._ortak_kisa = None, None, False, set()
        self._oturum_sifre = None
        self._nobet = QTimer(self)
        self._nobet.setInterval(20000)
        self._nobet.timeout.connect(self._ortaga_bak)

        self.bos = self._bos_ekran()
        self.yigin.addWidget(self.bos)

        self.listeyi_kur()
        if self.ayarlar["menu_dar"]:
            self._menu_genisligi(self.DAR, anim=False)
        self._ortak_kur(ilk=True)

    # ------------------------------------------------------------------
    # Ortak çalışma: görevler, bildirim, saatin yanındaki simge
    # ------------------------------------------------------------------
    def _analist_mi(self):
        """Ortak çalışmada admin olmayan kişi: metotlar ve personel görünmez, sadece kendi görevleri"""
        return bool(self.ayarlar["ortak_klasor"]) and bool(self.gorev_ekrani.kisiler) and not self.gorev_ekrani.admin_mi()

    def _ortak_kur(self, ilk=False):
        var = bool(self.ayarlar["ortak_klasor"])
        g = self.gorev_ekrani
        g.kisiler = (Ortak(self.ayarlar["ortak_klasor"]).kisiler() or []) if var else []
        g.gorevler, g._imza = [], None
        if var:                                  # "oturumum açık kalsın" denmişse ve şifre değişmemişse doğrudan girilir
            ot = self.ayarlar["ortak_oturum"] or {}
            k = next((k for k in g.kisiler if k["kisa"] == ot.get("kisa") and k.get("sifre") and k["sifre"] == ot.get("sifre")), None)
            if k is None or not ilk:
                self._kilitle()
                return
            self.ayarlar["ortak_kisi"] = k["kisa"]
            self._oturum_sifre = k["sifre"]
        self.kapi.setCurrentIndex(0)
        self._oturumu_ac(ilk)

    def _oturumu_ac(self, ilk):
        """Giriş tamam (ya da ortak çalışma yok): programı kişiye göre kurar"""
        var, g = bool(self.ayarlar["ortak_klasor"]), self.gorev_ekrani
        if var and g.admin_mi():                 # başka adminin eklediği kişiler bu bilgisayarın listesine de gelsin
            liste = personel_listesi(self.ayarlar)
            eksik = [{"ad": k["ad"], "kisa": k["kisa"]} for k in g.kisiler if k["kisa"] not in {p["kisa"] for p in liste}]
            if eksik:
                self.ayarlar["personel"] = liste + eksik
        self._ortak_kisa = {p["kisa"] for p in personel_listesi(self.ayarlar)}
        self.personel_ekrani.listeyi_ciz()
        g.ciz()
        self._gorunumu_ayarla(ilk)
        self._tepsi_kur(var)
        if var:
            self._nobet.start()
            self._ortaga_bak()
        else:
            self._nobet.stop()

    def _kilitle(self, mesaj=""):
        self._nobet.stop()
        self._oturum_sifre = None
        self.kapi.setCurrentIndex(1)
        self.giris.ac(mesaj)

    def _girildi(self, kisi, hatirla):
        if self.ayarlar["ortak_kisi"] != kisi["kisa"]:
            self.ayarlar.veri["ortak_gorulen"] = []
        self.ayarlar.veri.update(ortak_kisi=kisi["kisa"], ortak_oturum={"kisa": kisi["kisa"], "sifre": kisi["sifre"]} if hatirla else None)
        self.ayarlar.kaydet()
        self._oturum_sifre = kisi["sifre"]
        self.gorev_ekrani.kisiler = self.gorev_ekrani.ortak.kisiler() or []
        self.gorev_ekrani.gorevler, self.gorev_ekrani._imza = [], None
        self.kapi.setCurrentIndex(0)
        self.ayarlar_ekrani.ortagi_ciz()
        self._oturumu_ac(True)
        self._sec("__gorev__")

    def _ilk_kurulum(self):
        if self.ayarlar_ekrani.kur(self.ayarlar["ortak_klasor"]):
            self.giris.ac("Şifre belirlendi, şimdi giriş yapın.")

    def _oturumu_kapat(self):
        """Başkası girecek: kaydedilmemiş iş varsa önce sorulur"""
        if all(s.kaydedilmemis_sor() for s in self.sayfalar.values()):
            self.ayarlar["ortak_oturum"] = None
            self.giris.kullanici.clear()
            self._kilitle()

    def _giris_ver(self, kisi):
        """Admin, Personel sayfasından kullanıcı adı / şifre veriyor"""
        p = GirisBilgisi(self, self.gorev_ekrani.ortak, kisi)
        p.exec()
        if not p.secilen:
            return
        self.gorev_ekrani.kisiler = self.gorev_ekrani.ortak.kisiler() or self.gorev_ekrani.kisiler
        if kisi["kisa"] == self.ayarlar["ortak_kisi"]:          # kendi şifresini değiştirdi: oturumu sürsün
            self._oturum_sifre = p.sonuc["sifre"]
            if self.ayarlar["ortak_oturum"]:
                self.ayarlar["ortak_oturum"] = {"kisa": kisi["kisa"], "sifre": p.sonuc["sifre"]}
        self._gorunumu_ayarla(False)
        self.personel_ekrani.listeyi_ciz()

    def _gorunumu_ayarla(self, sayfaya_git):
        """Admin / analist / tek başına görünümü. Rol okunamazsa (klasör henüz inmedi) metotlar gizlenmez."""
        analist = self._analist_mi()
        self.gorev_dugme.setVisible(bool(self.ayarlar["ortak_klasor"]))
        self.oturum_dugme.setVisible(bool(self.ayarlar["ortak_klasor"]))
        self.oturum_dugme.setText("Çıkış yap (%s)" % (self.gorev_ekrani.ben() or {}).get("kullanici", ""))
        self.liste_kap.widget().setVisible(not analist)
        self.yeni_dugme.setVisible(not analist)
        self.personel_dugme.setVisible(not analist)
        w = self.yigin.currentWidget()
        if analist and (sayfaya_git or w not in (self.gorev_ekrani, self.ayarlar_ekrani)):
            self._sec("__gorev__")
        elif not self.ayarlar["ortak_klasor"] and w is self.gorev_ekrani:
            self.listeyi_kur()
        else:
            self._adimlari_ciz()

    def _ortaga_bak(self):
        if not self.ayarlar["ortak_klasor"] or self.kapi.currentIndex() or (self._nobetci is not None and self._nobetci.isRunning()):
            return
        self._nobetci = Nobetci(self.ayarlar["ortak_klasor"], self)
        self._nobetci.okundu.connect(self._ortak_okundu)
        self._nobetci.olmadi.connect(lambda h: self.gorev_ekrani.yenile(self.gorev_ekrani.gorevler, None, h))
        self._nobetci.start()

    def _ortak_okundu(self, gorevler, kisiler):
        if not self.ayarlar["ortak_klasor"] or self.kapi.currentIndex():
            return
        g, analist = self.gorev_ekrani, self._analist_mi()
        ben = next((k for k in kisiler or [] if k["kisa"] == self.ayarlar["ortak_kisi"]), None)
        if kisiler is not None and (ben is None or ben.get("sifre") != self._oturum_sifre):
            self.ayarlar["ortak_oturum"] = None
            self._kilitle("Şifreniz değişti, yeniden giriş yapın.")
            return
        g.yenile(gorevler, kisiler)
        if self._analist_mi() != analist:              # admin bu arada rolünü değiştirdi
            self._gorunumu_ayarla(False)
            self.ayarlar_ekrani.ortagi_ciz()
        n = g.bekleyen_is()
        self.gorev_dugme.setText("Görevler (%d)" % n if n else "Görevler")
        if self._tepsi is not None:
            self._tepsi.setToolTip("Egetest Metot Validasyon" + (", %d iş bekliyor" % n if n else ""))
        # yeni gelişmeler bir kez bildirilir
        simdi = olaylar(gorevler, self.ayarlar["ortak_kisi"], g.admin_mi(), g.ad)
        gorulen = self.ayarlar["ortak_gorulen"] or []
        yeni = [yazi for anahtar, yazi in simdi if anahtar not in gorulen]
        if [a for a, _y in simdi] != gorulen:
            self.ayarlar["ortak_gorulen"] = [a for a, _y in simdi]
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
        m = next((x for x in metotlar if x.kod == g["metot_kod"]), None) or next((x for x in metotlar if x.ad == g["metot"]), None)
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
        alt = [("gorev", "Görevler", "__gorev__")] if self.ayarlar["ortak_klasor"] else []
        alt += [] if self._analist_mi() else [("kisi", "Personel", "__personel__")]
        for ad, yazi, kod in alt + [("ayar", "Ayarlar", None)]:
            k = QPushButton()
            k.setObjectName("adimDar")
            k.setIcon(ikon(ad))
            k.setFixedSize(32, 32)
            k.setToolTip(yazi)
            k.setCheckable(True)
            k.setChecked(self.yigin.currentWidget() is {"__gorev__": self.gorev_ekrani, "__personel__": self.personel_ekrani}.get(kod, self.ayarlar_ekrani))
            k.clicked.connect(lambda _=False, x=kod: self._sec(x))
            self.dar_liste.addWidget(k)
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
        if self.ayarlar["ortak_klasor"] and self.gorev_ekrani.admin_mi():         # adminin listesi herkese gitsin
            liste = personel_listesi(self.ayarlar)
            kisa = {p["kisa"] for p in liste}
            try:
                self.gorev_ekrani.ortak.personeli_aktar(liste, silinen=self._ortak_kisa - kisa)
            except OSError:
                pass                                                              # klasör kapalı: bir sonraki değişiklikte gider
            self._ortak_kisa = kisa
            self.gorev_ekrani.kisiler = self.gorev_ekrani.ortak.kisiler() or self.gorev_ekrani.kisiler
            self.personel_ekrani.listeyi_ciz()
            self.ayarlar_ekrani.ortagi_ciz()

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
        if secilecek and secilecek in self.dugmeler:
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
            self.ayarlar_ekrani.guncelleme_yaz("Bakılıyor", mesgul=True)
            self._bakici.olmadi.connect(self.ayarlar_ekrani.guncelleme_yaz)
        self._bakici.start()

    def _surum_bulundu(self, bilgi, elle):
        yeni = gn.yeni_mi(bilgi["surum"], SURUM)
        self._yeni_surum = bilgi if yeni else None
        self.guncelle_dugme.setVisible(yeni)
        if yeni:
            self.guncelle_dugme.setText("Güncelle (%s)" % bilgi["surum"])
            self.ayarlar_ekrani.guncelleme_yaz("Sürüm %s kullanıyorsunuz, %s hazır." % (SURUM, bilgi["surum"]), var=True)
        else:
            self.ayarlar_ekrani.guncelleme_yaz("Sürüm %s, en güncel sürüm." % SURUM)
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
        """kod=None -> Ayarlar; '__personel__' -> Personel; '__gorev__' -> Görevler; değilse o metodun sayfası."""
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
            self._ortaga_bak()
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
                    mt.sablon_yukle(rol, *p.dosyalar[rol])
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
        self._nobet.stop()
        if self._nobetci is not None:
            self._nobetci.wait(3000)
        if self._tepsi is not None:
            self._tepsi.hide()
        e.accept()
        if self._tepsi is not None:
            QTimer.singleShot(0, app.quit)
