# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# MATRİS EKRANI  (derişim x analist x tekrar — ör. TA1 tekrarlanabilirlik)
# JSON'da "tur": "matris" olan ekranlar bununla açılır.
#
# Analist sayısı SABİT DEĞİL (1, 2, 3, 4, 5 ...). Ekran personel sayısına göre kurulur:
#   - her analist bir satır, her derişim bir sütun; kesişimde bir ölçüm kartı
#   - karta tıklayınca küçük pencere açılır, o analistin o derişimdeki tekrarları girilir
#   - analist eklenir / çıkarılır / sırası değiştirilir; kartlar kendiliğinden yeniden dizilir
#
# Veriler önce ekranın kendi modelinde durur (self.veri), Excel'e kaydederken hücrelere dağıtılır.
# Şablondaki analist sütunu sayısı sadece taslaktır: analist sayısı değişince Excel'deki tablo
# o sayıya göre genişletilir / daraltılır (motor/yapi.py). Formül aralıkları da birlikte değişir:
# SUM(B34:J34) -> SUM(B34:M34) gibi. TA-ANOVA'daki 'Sütun 1..n' satırları da analist sayısı kadar olur.
#
# TA-ANOVA sayfası formül değil, sabit sayı: kaydederken ANOVA burada yeniden hesaplanıp yazılır.
# ---------------------------------------------------------------------------
import datetime as dt
import math
import re

from PySide6.QtCore import Qt, QTimer, QRectF, QPointF, Signal
from PySide6.QtGui import QColor, QPainter, QPen, QBrush, QKeySequence, QGuiApplication, QFont
from PySide6.QtWidgets import (QLabel, QFrame, QGridLayout, QHBoxLayout, QVBoxLayout, QDateEdit,
                               QPushButton, QMenu, QDialog, QLineEdit, QWidget, QTableWidget,
                               QTableWidgetItem, QHeaderView, QAbstractItemView, QSizePolicy,
                               QToolButton)

from openpyxl.utils import column_index_from_string, get_column_letter

from cekirdek.personel import personel_listesi
from motor import yapi
from motor.anova import tek_etken
from .parcalar import durum_ikonu, ikon, secenek_sor, sor, uyar, tarih_iste
from .stil import RENK
from .veri_ekrani import (EkranIskeleti, sayi_yazisi, sayi_oku, excel_tarihinden, excel_tarihine,
                          tarih_yaz, tarih_oku)

SATIR_BASI = 172       # kart ızgarasında soldaki analist sütunu
KART_YUKSEKLIGI = 104
ANALIST_EN_AZ = 2      # MVÖ validasyonları en az iki kişiyle yapılır


# ---------------------------------------------------------------------------
# Hesap yardımcıları (pencerede ve kartlarda anında gösterilen değerler için)
# Kaydedilen dosyadaki asıl sonuçlar her zaman Excel formüllerinden gelir.
# ---------------------------------------------------------------------------
def yerel_istatistik(degerler):
    """[x, ...] -> {'n', 'ort', 'sd', 'rsd', 'glow', 'ghigh'} (Excel'deki ORT, SD, %RSD, Grubb low/High)"""
    x = [v for v in degerler if v is not None]
    n = len(x)
    if n == 0:
        return {"n": 0}
    ort = sum(x) / n
    s = {"n": n, "ort": ort}
    if n >= 2:
        sd = math.sqrt(sum((v - ort) ** 2 for v in x) / (n - 1))
        s["sd"] = sd
        s["rsd"] = sd / ort * 100 if ort else None
        if sd:
            s["glow"] = (ort - min(x)) / sd
            s["ghigh"] = (max(x) - ort) / sd
    return s


def kisi_bul(ayarlar, kisa):
    """Kısaltmadan personel: tam eşleşme, yoksa kısaltması onunla başlayan tek kişi (ST -> STS)."""
    liste = personel_listesi(ayarlar)
    for p in liste:
        if p["kisa"] == kisa:
            return p
    aday = [p for p in liste if kisa and p["kisa"].startswith(kisa)]
    return aday[0] if len(aday) == 1 else None


# ---------------------------------------------------------------------------
# Küçük görsel parçalar
# ---------------------------------------------------------------------------
class NoktaSeridi(QWidget):
    """Tekrarların ortalama çevresindeki dağılımı: her ölçüm bir nokta. Aykırı değer göze batar."""

    def __init__(self, yukseklik=18, parent=None):
        super().__init__(parent)
        self.degerler = []
        self.setFixedHeight(yukseklik)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)

    def ayarla(self, degerler):
        self.degerler = [v for v in degerler if v is not None]
        self.update()

    def paintEvent(self, _e):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        w, h = self.width(), self.height()
        orta = h / 2
        p.setPen(QPen(QColor(RENK["cizgi"]), 1))
        p.drawLine(QPointF(4, orta), QPointF(w - 4, orta))
        if len(self.degerler) < 2:
            return
        ort = sum(self.degerler) / len(self.degerler)
        sapma = max(abs(v - ort) for v in self.degerler) or 1
        p.setPen(QPen(QColor(RENK["ikincil"]), 1))
        p.drawLine(QPointF(w / 2, orta - 5), QPointF(w / 2, orta + 5))     # ortalama
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(QColor(RENK["vurgu"])))
        r = 3.2
        for v in self.degerler:
            x = w / 2 + (v - ort) / sapma * (w / 2 - 8)
            p.drawEllipse(QRectF(x - r, orta - r, 2 * r, 2 * r))


class OlcumKarti(QFrame):
    """Bir analistin bir derişimdeki ölçümleri. Tıklanınca giriş penceresi açılır."""
    tiklandi = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("olcumKarti")
        self.setCursor(Qt.PointingHandCursor)
        self.setFocusPolicy(Qt.StrongFocus)      # Tab ile gezilir, Enter ile açılır
        self.setFixedHeight(KART_YUKSEKLIGI)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(14, 10, 14, 10)
        lay.setSpacing(2)
        ust = QHBoxLayout()
        ust.setSpacing(6)
        self.sayi = QLabel()
        self.sayi.setObjectName("kartUst")
        self.durum = QLabel()
        self.durum.setFixedSize(16, 16)
        ust.addWidget(self.sayi)
        ust.addStretch(1)
        ust.addWidget(self.durum)
        lay.addLayout(ust)
        self.ort = QLabel()
        self.ort.setObjectName("kartOrt")
        lay.addWidget(self.ort)
        alt = QHBoxLayout()
        alt.setSpacing(10)
        self.rsd = QLabel()
        self.rsd.setObjectName("kartAlt")
        self.serit = NoktaSeridi(14)
        alt.addWidget(self.rsd)
        alt.addWidget(self.serit, 1)
        lay.addLayout(alt)
        self.bos = QLabel("Değer gir")
        self.bos.setObjectName("kartBos")
        self.bos.setAlignment(Qt.AlignCenter)
        lay.addWidget(self.bos)

    def goster(self, degerler, tekrar, istat, durum):
        """durum: 'uygun' | 'degil' | 'eksik' | 'bos'"""
        bos = durum == "bos"
        for w in (self.sayi, self.durum, self.ort, self.rsd, self.serit):
            w.setVisible(not bos)
        self.bos.setVisible(bos)
        self.setProperty("durum", durum)
        self.style().unpolish(self)
        self.style().polish(self)
        if bos:
            return
        self.sayi.setText("%d / %d değer" % (istat["n"], tekrar))
        self.durum.setPixmap(durum_ikonu(durum).pixmap(16, 16))
        self.setToolTip({"uygun": "UYGUN", "degil": "UYGUN DEĞİL: istatistik tablosunda kırmızı değere bakın",
                         "eksik": "Eksik tekrar var"}[durum])
        self.ort.setText(sayi_yazisi(istat["ort"], 3, sade=False))
        self.ort.setToolTip("ORT")
        self.rsd.setText("%%RSD  %s" % (sayi_yazisi(istat["rsd"], 2, sade=False) if istat.get("rsd") is not None else "–"))
        self.serit.ayarla(degerler)

    def mouseReleaseEvent(self, e):
        if e.button() == Qt.LeftButton and self.rect().contains(e.position().toPoint()):
            self.tiklandi.emit()

    def keyPressEvent(self, e):
        if e.key() in (Qt.Key_Return, Qt.Key_Enter, Qt.Key_Space):
            self.tiklandi.emit()
        else:
            super().keyPressEvent(e)


class AnalistBasligi(QFrame):
    """Izgaranın solundaki analist satırı: kısaltma rozeti, ad ve işlemler menüsü (taşı / çıkar)."""

    def __init__(self, kisa, ad, ilk, son, yukari, asagi, cikar, parent=None, tarih="", tarih_sec=None, degistir=None, adaylar=()):
        super().__init__(parent)
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(10)
        rozet = QLabel(kisa or "?")
        rozet.setObjectName("kisaltmaRozet")
        rozet.setAlignment(Qt.AlignCenter)
        rozet.setFixedSize(46, 30)
        lay.addWidget(rozet)
        adl = QLabel(ad or "Personel listesinde yok")
        adl.setObjectName("analistAd" if ad else "ipucu")
        adl.setWordWrap(True)
        if tarih:                          # bu kişinin çalışması ortak tarihten farklı bir gündeyse
            y = QVBoxLayout()
            y.setSpacing(0)
            y.addStretch(1)
            y.addWidget(adl)
            t = QLabel(tarih)
            t.setObjectName("ipucu")
            t.setToolTip("Bu analistin analiz tarihi")
            y.addWidget(t)
            y.addStretch(1)
            lay.addLayout(y, 1)
        else:
            lay.addWidget(adl, 1)
        d = QToolButton()
        d.setObjectName("ikonDugme")
        d.setIcon(ikon("nokta3"))
        d.setToolTip("Kişiyi değiştir, sırala ya da çıkar")
        d.setCursor(Qt.PointingHandCursor)
        d.setPopupMode(QToolButton.InstantPopup)
        m = QMenu(d)
        if degistir:
            alt = m.addMenu("Yerine başkasını yaz")
            for k, adi in adaylar:
                alt.addAction("%s  –  %s" % (k, adi), lambda x=k: degistir(x))
            if not adaylar:
                alt.addAction("Başka kişi yok. Personel sayfasından ekleyin.").setEnabled(False)
            m.addSeparator()
        if tarih_sec:
            m.addAction("Analiz tarihi farklı...", lambda: tarih_sec())
            m.addSeparator()
        m.addAction("Yukarı taşı", lambda: yukari()).setEnabled(not ilk)
        m.addAction("Aşağı taşı", lambda: asagi()).setEnabled(not son)
        m.addSeparator()
        m.addAction("Analisti çıkar", lambda: cikar())
        d.setMenu(m)
        lay.addWidget(d)


# ---------------------------------------------------------------------------
# Değer giriş penceresi
# ---------------------------------------------------------------------------
class DegerKutusu(QLineEdit):
    """Tek tekrar kutusu. Birden çok satırlık yapıştırmayı alt kutulara dağıtır."""

    def __init__(self, pencere, sira):
        super().__init__()
        self.pencere, self.sira = pencere, sira
        self.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.setObjectName("degerKutusu")

    def keyPressEvent(self, e):
        if e.matches(QKeySequence.Paste):
            metin = QGuiApplication.clipboard().text()
            if "\n" in metin.strip() or "\t" in metin:
                self.pencere.yapistir(metin, self.sira)
                return
        if e.key() in (Qt.Key_Return, Qt.Key_Enter):
            self.pencere.sonraki_kutu(self.sira)
            return
        super().keyPressEvent(e)


class DegerPenceresi(QDialog):
    """Bir analistin bir derişimdeki tekrarlarını girdiği küçük pencere."""

    def __init__(self, ekran, s, a, parent=None):
        super().__init__(parent)
        self.ekran, self.s, self.a = ekran, s, a
        self.sonraki_istendi = False
        self.setWindowTitle("Değer girişi")
        self.setModal(True)
        self.setObjectName("degerPenceresi")
        kisa = ekran.analistler[a]
        kisi = kisi_bul(ekran.ayarlar, kisa)
        tekrar = ekran.tekrar

        kok = QVBoxLayout(self)
        kok.setContentsMargins(24, 20, 24, 18)
        kok.setSpacing(16)
        bas = QHBoxLayout()
        bas.setSpacing(12)
        rozet = QLabel(kisa)
        rozet.setObjectName("kisaltmaRozet")
        rozet.setAlignment(Qt.AlignCenter)
        rozet.setFixedSize(48, 30)
        bas.addWidget(rozet)
        bl = QVBoxLayout()
        bl.setSpacing(0)
        b1 = QLabel(kisi["ad"] if kisi else kisa)
        b1.setObjectName("bolumBaslik")
        b2 = QLabel("%s  ·  %d tekrar" % (ekran.seviye_adlari[s], tekrar))
        b2.setObjectName("ipucu")
        bl.addWidget(b1)
        bl.addWidget(b2)
        bas.addLayout(bl, 1)
        kok.addLayout(bas)

        govde = QHBoxLayout()
        govde.setSpacing(24)
        # sol: tekrar kutuları
        sol = QGridLayout()
        sol.setHorizontalSpacing(10)
        sol.setVerticalSpacing(6)
        self.kutular = []
        mevcut = ekran.veri.get((s, a)) or [None] * tekrar
        self._ilk_yazi = []
        for i in range(tekrar):
            n = QLabel(str(i + 1))
            n.setObjectName("ipucu")
            n.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
            n.setFixedWidth(16)
            k = DegerKutusu(self, i)
            k.setFixedSize(120, 32)
            yazi = sayi_yazisi(mevcut[i], 3) if mevcut[i] is not None else ""
            k.setText(yazi)
            self._ilk_yazi.append(yazi)
            k.textChanged.connect(lambda _t: self._yenile())
            sol.addWidget(n, i, 0)
            sol.addWidget(k, i, 1)
            self.kutular.append(k)
        govde.addLayout(sol)
        # sağ: anında hesap
        sag = QFrame()
        sag.setObjectName("pencereOzet")
        sag.setFixedWidth(230)
        sl = QVBoxLayout(sag)
        sl.setContentsMargins(16, 14, 16, 14)
        sl.setSpacing(8)
        self.ozet = {}
        for anahtar, ad in (("ort", "ORT"), ("sd", "SD"), ("rsd", "%RSD"), ("glow", "Grubb low"), ("ghigh", "Grubb High")):
            satir = QHBoxLayout()
            l = QLabel(ad)
            l.setObjectName("sonucAd")
            v = QLabel("–")
            v.setObjectName("pencereDeger")
            v.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
            satir.addWidget(l)
            satir.addStretch(1)
            satir.addWidget(v)
            sl.addLayout(satir)
            self.ozet[anahtar] = v
        sl.addSpacing(6)
        self.serit = NoktaSeridi(22)
        sl.addWidget(self.serit)
        self.not_ = QLabel()
        self.not_.setObjectName("ipucu")
        self.not_.setWordWrap(True)
        sl.addWidget(self.not_)
        sl.addStretch(1)
        govde.addWidget(sag)
        kok.addLayout(govde)

        alt = QHBoxLayout()
        alt.setSpacing(8)
        yap = QPushButton("Panodan yapıştır")
        yap.setObjectName("metinDugme")
        yap.setIcon(ikon("yapistir", RENK["vurgu"]))
        yap.setToolTip("Excel'den kopyaladığınız bir sütunu (alt alta değerler) kutulara dağıtır.")
        yap.clicked.connect(lambda: self.yapistir(QGuiApplication.clipboard().text(), 0))
        alt.addWidget(yap)
        alt.addStretch(1)
        vaz = QPushButton("Vazgeç")
        vaz.setObjectName("ikinciDugme")
        vaz.clicked.connect(self.reject)
        self.tamam = QPushButton("Kaydet")
        self.tamam.setObjectName("ikinciDugme")
        self.tamam.clicked.connect(lambda: self._kabul())
        self.sonraki = QPushButton("Kaydet, sonrakine geç", self)
        self.sonraki.setObjectName("anaDugme")
        self.sonraki.clicked.connect(lambda: self._kabul(sonraki=True))
        self.sonraki.setVisible(ekran.sonraki_kart(s, a) is not None)
        for d in (yap, vaz, self.tamam, self.sonraki):
            d.setCursor(Qt.PointingHandCursor)
            d.setAutoDefault(False)
        for d in (vaz, self.tamam, self.sonraki):
            alt.addWidget(d)
        kok.addLayout(alt)
        self._yenile()
        self.kutular[0].setFocus()

    # --------------------------------------------------------------
    def _degerler(self):
        """Kutulardaki değerler; dokunulmayan kutu dosyadaki tam değeri korur. Hatalılar ayrıca döner."""
        mevcut = self.ekran.veri.get((self.s, self.a)) or [None] * self.ekran.tekrar
        out, hatali = [], []
        for i, k in enumerate(self.kutular):
            if k.text() == self._ilk_yazi[i]:
                out.append(mevcut[i])
                continue
            try:
                out.append(sayi_oku(k.text()))
            except ValueError:
                out.append(None)
                hatali.append(i)
        return out, hatali

    def _yenile(self):
        degerler, hatali = self._degerler()
        for i, k in enumerate(self.kutular):
            k.setProperty("hatali", i in hatali)
            k.style().unpolish(k)
            k.style().polish(k)
        ist = yerel_istatistik(degerler)
        limit = self.ekran.grubbs_limiti()
        for anahtar, v in self.ozet.items():
            x = ist.get(anahtar)
            v.setText("–" if x is None else sayi_yazisi(x, 2 if anahtar == "rsd" else 3, sade=False))
            kotu = x is not None and ((anahtar == "rsd" and x >= self.ekran.rsd_limiti())
                                      or (anahtar in ("glow", "ghigh") and bool(limit) and x >= limit))
            v.setProperty("kotu", kotu)
            v.style().unpolish(v)
            v.style().polish(v)
        self.serit.ayarla(degerler)
        if hatali:
            self.not_.setText("Kırmızı kutular sayı değil. Örnek: 10,4")
        else:
            self.not_.setText("Sınırlar: Grubb < %s, %%RSD < %s"
                              % (sayi_yazisi(limit, 2), sayi_yazisi(self.ekran.rsd_limiti(), 1)))
        self.tamam.setEnabled(not hatali)
        self.sonraki.setEnabled(not hatali)

    def sonraki_kutu(self, i):
        if i + 1 < len(self.kutular):
            self.kutular[i + 1].setFocus()
            self.kutular[i + 1].selectAll()
        elif self.sonraki.isVisible() and self.sonraki.isEnabled():
            self._kabul(sonraki=True)
        elif self.tamam.isEnabled():
            self._kabul()

    def yapistir(self, metin, baslangic):
        """Excel'den kopyalanan sütunu (ya da satırı) kutulara dağıtır; sayı olmayanları atlar."""
        sayilar = []
        for x in re.split(r"[\t\r\n;]+", metin):
            try:
                if x.strip() and sayi_oku(x) is not None:
                    sayilar.append(x.strip())
            except ValueError:
                pass
        for j, x in enumerate(sayilar):
            if baslangic + j < len(self.kutular):
                self.kutular[baslangic + j].setText(x)

    def _kabul(self, sonraki=False):
        degerler, hatali = self._degerler()
        if hatali:
            return
        self.ekran.veri[(self.s, self.a)] = degerler
        self.sonraki_istendi = sonraki
        self.accept()


# ---------------------------------------------------------------------------
# Ekran
# ---------------------------------------------------------------------------
class MatrisEkrani(EkranIskeleti):
    YAPISTIR_IPUCU = ("TA1 sayfasındaki gibi kopyalanmış bütün bloğu yapıştırır: "
                      "her derişim için analistler yan yana, tekrarlar alt alta.")
    KART_IPUCU = "Karta tıklayıp tekrarları yazın. Noktalar tekrarların ortalama çevresindeki dağılımıdır."
    SILINECEK = "sütunları"
    IST_BASLIK = "İstatistikler"
    IST_IPUCU = "Değerler Excel formüllerinden gelir. Kırmızı hücreler sınırı geçenlerdir."
    EK_VERI = ()        # derişimlerin yanında analist başına tutulan diğer listeler (TÜ'de tarihler)

    def __init__(self, tanim, belge, parent=None):
        super().__init__(tanim, belge, parent)
        self.sayfa = tanim["sayfa"]
        self.yapi = tanim["yapi"]
        self.seviye_sayisi = self.yapi["seviye_sayisi"]
        self._yerlesim_belgesi = None
        self._bicim_belgesi, self._bicim = None, {}
        self.kolonlar = []          # Excel'de her derişimin analist sütunları: [[2,3,4],[5,6,7],[8,9,10]]
        self.anova_kolonlar, self.anova_bloklar = [], []
        self.tekrar = tanim["son_satir"] - tanim["ilk_satir"] + 1 if "son_satir" in tanim else 0
        self.istatistikler = tanim.get("istatistikler", [])
        self.anova = tanim.get("anova")
        self.kopyalar, self.kopya_kolonlar = tanim.get("kopyalar", []), []     # ölçümlerin aynısının yazıldığı başka sayfalar (HAM VERİLER)
        self.analistler = []    # ['ST', 'MA', ...] — sayısı serbest
        self.kisi_tarih = {}    # kısaltma -> kişinin kendi analiz tarihi (ortak tarihten farklıysa; başlığın üstünde yazar)
        self.veri = {}          # (derişim no, analist no) -> [tekrar değerleri]
        self.seviye_adlari = []
        self.anova_sonuclari = []
        self.kartlar = {}
        self.onceki_adimlar = []            # diğer adımlar (metot sayfası verir); eklenen analist boş adımlara da gelir
        self._ist_satirlari = []

        self.ekle(self._bilgi_karti())
        self._kok.addSpacing(22)

        # ---- ölçümler: kart ızgarası ----
        bw = QWidget()
        bas = QHBoxLayout(bw)
        bas.setContentsMargins(0, 0, 0, 0)
        b = QLabel("Ölçümler")
        b.setObjectName("bolumBaslik")
        bas.addWidget(b)
        bas.addStretch(1)
        tablo_yap = QPushButton("Excel'den tablo yapıştır")
        tablo_yap.setIcon(ikon("yapistir", RENK["vurgu"]))
        tablo_yap.setObjectName("metinDugme")
        tablo_yap.setCursor(Qt.PointingHandCursor)
        tablo_yap.setToolTip(self.YAPISTIR_IPUCU)
        tablo_yap.clicked.connect(lambda: self.yapistir(QGuiApplication.clipboard().text()))
        if tanim.get("yapi", {}).get("seviye_sayisi", 1) > 1:
            der = QPushButton("Derişimleri değiştir")
            der.setIcon(ikon("ayar", RENK["vurgu"]))
            der.setObjectName("metinDugme")
            der.setCursor(Qt.PointingHandCursor)
            der.setToolTip("TA1, TÜ ve ANOVA sayfalarındaki derişim başlıklarını birlikte değiştirir")
            der.clicked.connect(self.derisim_istendi)
            bas.addWidget(der)
        if tanim.get("cihaz"):
            from .cihaz_penceresi import cihaz_dugmesi
            bas.addWidget(cihaz_dugmesi(self, tanim["cihaz"]))
        bas.addWidget(tablo_yap)
        self.ekle(bw)
        self._kok.addSpacing(6)
        self.uyari = QLabel()
        self.uyari.setObjectName("uyariKart")
        self.uyari.setWordWrap(True)
        self.ekle(self.uyari)
        self.izgara_kap = QFrame()
        self.izgara_kap.setObjectName("izgara")
        self.izgara = QGridLayout(self.izgara_kap)
        self.izgara.setContentsMargins(16, 12, 16, 16)
        self.izgara.setHorizontalSpacing(10)
        self.izgara.setVerticalSpacing(10)
        self.ekle(self.izgara_kap)
        ip0 = QLabel(self.KART_IPUCU)
        ip0.setObjectName("ipucu")
        self.ekle(ip0)

        # ---- istatistikler: her satır bir analist, her sütun bir istatistik ----
        self._kok.addSpacing(26)
        b2 = QLabel(self.IST_BASLIK)
        b2.setObjectName("bolumBaslik")
        self.ekle(b2)
        self._kok.addSpacing(6)
        self.ist_tablo = QTableWidget()
        self.ist_tablo.setObjectName("matrisTablo")
        self._tablo_ortak(self.ist_tablo)
        self.ekle(self.ist_tablo)
        ip = QLabel(self.IST_IPUCU)
        ip.setObjectName("ipucu")
        self.ekle(ip)

        # ---- ANOVA ----
        if self.anova:
            self._kok.addSpacing(26)
            b3 = QLabel("ANOVA: Tek Etken")
            b3.setObjectName("bolumBaslik")
            self.ekle(b3)
            self._kok.addSpacing(6)
            self.anova_tablo = QTableWidget()
            self.anova_tablo.setObjectName("matrisTablo")
            self._tablo_ortak(self.anova_tablo)
            self.ekle(self.anova_tablo)
            ip3 = QLabel("Analistler arasında fark var mı? F < F ölçütü ise UYGUN. "
                         "Kaydedince %s sayfasına yazılır." % self.anova["sayfa"])
            ip3.setObjectName("ipucu")
            ip3.setWordWrap(True)
            self.ekle(ip3)

        self._iskeleti_bitir()
        self.yukle()

    @staticmethod
    def _tablo_ortak(t):
        t.verticalHeader().setVisible(False)
        t.setShowGrid(False)
        t.setEditTriggers(QAbstractItemView.NoEditTriggers)
        t.setSelectionMode(QAbstractItemView.NoSelection)
        t.setFocusPolicy(Qt.NoFocus)
        t.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        t.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        t.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        t.horizontalHeader().setHighlightSections(False)

    def _icerik_en_az(self):
        return 640

    # ------------------------------------------------------------------
    def _bilgi_karti(self):
        kart = QFrame()
        kart.setObjectName("bilgiKart")
        g = QGridLayout(kart)
        g.setContentsMargins(20, 14, 20, 14)
        g.setHorizontalSpacing(24)
        g.setVerticalSpacing(6)
        et = QLabel(self.tanim["tarih"]["ad"])
        et.setObjectName("alanEtiket")
        g.addWidget(et, 0, 0)
        self.tarih_metin = self.tanim["tarih"].get("tur") == "metin"
        if self.tarih_metin:               # Excel'de tarih yerine '11.06.2024- 18.02.2025' gibi bir aralık yazıyor
            self.tarih = QLineEdit()
            self.tarih.setFixedSize(210, 34)
            self.tarih.setPlaceholderText("ör. 11.06.2024 - 18.02.2025")
            self.tarih.textEdited.connect(lambda _t: self._degisti())
        else:
            self.tarih = QDateEdit()
            self.tarih.setCalendarPopup(True)
            self.tarih.setDisplayFormat("dd.MM.yyyy")
            self.tarih.setFixedSize(150, 34)
            self.tarih.dateChanged.connect(lambda _d: self._degisti())
        g.addWidget(self.tarih, 1, 0)
        et2 = QLabel("Analistler")
        et2.setObjectName("alanEtiket")
        g.addWidget(et2, 0, 1)
        sat = QHBoxLayout()
        sat.setSpacing(12)
        self.analist_ozeti = QLabel()
        self.analist_ozeti.setObjectName("analistOzeti")
        sat.addWidget(self.analist_ozeti)
        sat.addStretch(1)
        self.ekle_dugme = QPushButton("Analist ekle")
        self.ekle_dugme.setObjectName("ikinciDugme")
        self.ekle_dugme.setIcon(ikon("arti", RENK["vurgu"]))
        self.ekle_dugme.setCursor(Qt.PointingHandCursor)
        self.ekle_dugme.clicked.connect(self._analist_menusu)
        sat.addWidget(self.ekle_dugme)
        g.addLayout(sat, 1, 1)
        g.setColumnStretch(1, 1)
        return kart

    # ------------------------------------------------------------------
    # Excel'den okuma
    # ------------------------------------------------------------------
    def _hucre(self, sutun, tekrar_no):
        return "%s%d" % (sutun, self.tanim["ilk_satir"] + tekrar_no)

    def _sutun(self, s, a):
        """Derişim s, analist a için Excel sütun harfi (yoksa None)."""
        g = self.kolonlar[s] if s < len(self.kolonlar) else []
        return get_column_letter(g[a]) if a < len(g) else None

    def _yerlesim(self):
        """Excel'deki tablonun şu anki yerleşimi (birleştirilmiş derişim başlıklarından okunur)."""
        y, p = self.yapi, self.belge.paket
        self._yerlesim_belgesi = self.belge
        self.kolonlar = yapi.gruplar(p, self.sayfa, y["baslik_satiri"], column_index_from_string(y["ilk_sutun"]),
                                     self.seviye_sayisi)
        if self.anova:
            a = self.anova
            self.anova_kolonlar = yapi.gruplar(p, a["sayfa"], a["baslik_satiri"],
                                               column_index_from_string(a["ilk_sutun"]), self.seviye_sayisi)
            self.anova_bloklar = [b for c in self._blok_sutunlari() for b in yapi.anova_bloklari(p, a["sayfa"], c)]
        self.kopya_kolonlar = [yapi.gruplar(p, k["sayfa"], k["baslik_satiri"], column_index_from_string(k["ilk_sutun"]), self.seviye_sayisi)
                               for k in self.kopyalar]
        self._bicimi_sakla()

    def _blok_sutunlari(self):
        """ANOVA çıktıları alt alta (hepsi B'de) ya da yan yana (B, J, R) olabilir."""
        return tuple(self.anova.get("blok_sutunlari", ["B"]))

    # ---- hücre biçimi: her analistin kendi biçimi (ör. RA kalın) kendisiyle gelsin ----
    def _bicimi_sakla(self):
        """Dosya ilk açıldığında analistlerin hücre biçimlerini aklında tutar."""
        if self._bicim_belgesi is not self.belge:
            self._bicim_belgesi = self.belge
            self._bicim = self._bicim_oku()

    def _baslik_hucreleri(self):
        """Analiste bağlı başlık hücreleri: [(sayfa, satır, kısaltmanın olduğu satır, sütun grupları)]"""
        out, an, a = [], self.tanim.get("analist"), self.anova
        if an:
            out.append((self.sayfa, an["satir"], an["satir"], self.kolonlar))
            if an.get("tarih_satiri"):
                out.append((self.sayfa, an["tarih_satiri"], an["satir"], self.kolonlar))
        if a:
            out.append((a["sayfa"], a["analist_satiri"], a["analist_satiri"], self.anova_kolonlar))
            if a.get("kisi_tarih_satiri"):
                out.append((a["sayfa"], a["kisi_tarih_satiri"], a["analist_satiri"], self.anova_kolonlar))
        for k, g in zip(self.kopyalar, self.kopya_kolonlar):
            out.append((k["sayfa"], k["analist_satiri"], k["analist_satiri"], g))
        if an and an.get("olcum_bicimi"):      # son revizyonun kalın-italik işareti ölçümlerde de var: kişiyle birlikte taşınsın
            yer = [(self.sayfa, self.tanim["ilk_satir"], an["satir"], self.kolonlar)]
            yer += [(a["sayfa"], a["veri_ilk_satir"], a["analist_satiri"], self.anova_kolonlar)] if a else []
            yer += [(k["sayfa"], k["veri_ilk_satir"], k["analist_satiri"], g) for k, g in zip(self.kopyalar, self.kopya_kolonlar)]
            out += [(s, ilk + r, kisi, g) for s, ilk, kisi, g in yer for r in range(self.tekrar)]
        return out

    def _bicim_oku(self):
        b, p = {}, self.belge.paket
        for syf, r, kisi_satiri, gruplar in self._baslik_hucreleri():
            ilk = None
            for g in gruplar:
                for c in g:
                    ref = "%s%d" % (get_column_letter(c), r)
                    kisa = str(yapi.hucre_metni(p, syf, "%s%d" % (get_column_letter(c), kisi_satiri)) or "").strip()
                    stil = yapi.stil_oku(p, syf, ref)
                    ilk = ilk if ilk is not None else stil
                    if r == kisi_satiri or self.belge.deger(syf, ref) is not None:   # tarihi boş hücrede tarih biçimi yoktur
                        b.setdefault((syf, r, kisa), stil)
                        b.setdefault((syf, r, None), stil)       # yeni analist: ilk dolu sütunun biçimi
            b.setdefault((syf, r, None), ilk)
        return b

    def _bicim_uygula(self):
        for syf, r, _k, gruplar in self._baslik_hucreleri():
            yapi.stil_yaz(self.belge.paket, syf, {
                "%s%d" % (get_column_letter(c), r): self._bicim.get((syf, r, k), self._bicim.get((syf, r, None)))
                for g in gruplar for c, k in zip(g, self.analistler)})

    def _uyumlu(self):
        n = len(self.analistler)
        ok = n > 0 and all(len(g) == n for g in self.kolonlar)
        if ok and self.anova:
            ok = all(len(g) == n for g in self.anova_kolonlar) and all(len(b["ozet"]) == n for b in self.anova_bloklar)
        ok = ok and all(len(g) == n for k in self.kopya_kolonlar for g in k)
        return ok

    def _yapiyi_esitle(self):
        """Excel'deki analist sütunu sayısını ekrandaki analist sayısına getirir (ekler / siler)."""
        if self._yerlesim_belgesi is not self.belge:
            self._yerlesim()        # başka bir dosyaya geçildi (ör. 'yeni kopya' kaydından sonra temiz şablon)
        n = len(self.analistler)
        if n == 0 or self._uyumlu():
            return
        y, a = self.yapi, self.anova

        def islem(paket):
            yapi.gruplari_ayarla(paket, self.sayfa, y["baslik_satiri"], column_index_from_string(y["ilk_sutun"]),
                                 self.seviye_sayisi, n, bant=(y.get("bant_ilk", y["baslik_satiri"]), 100000),
                                 kopya_bandi=(y["baslik_satiri"], y["tablo_son_satir"]))
            if a:
                yapi.gruplari_ayarla(paket, a["sayfa"], a["baslik_satiri"], column_index_from_string(a["ilk_sutun"]),
                                     self.seviye_sayisi, n, bant=tuple(a["bant"]), kopya_bandi=tuple(a["bant"]))
                yapi.anova_bloklarini_ayarla(paket, a["sayfa"], n, self._blok_sutunlari())
            for k in self.kopyalar:
                yapi.gruplari_ayarla(paket, k["sayfa"], k["baslik_satiri"], column_index_from_string(k["ilk_sutun"]),
                                     self.seviye_sayisi, n, bant=tuple(k["bant"]),
                                     kopya_bandi=(k["baslik_satiri"], k["veri_ilk_satir"] + self.tekrar - 1))
        self.belge.yapi_degistir(islem)
        self._yerlesim()

    def yukle(self):
        self._yukleniyor = True
        s = self.sayfa
        d = self.belge.deger(s, self.tanim["tarih"]["hucre"])
        if self.tarih_metin:
            self._ilk_tarih = d
            self.tarih.setText(re.sub(r"\s+", " ", str(d or "")).strip())
            self._ilk_tarih_yazi = self.tarih.text()
        else:
            tarih_yaz(self.tarih, excel_tarihinden(d) or dt.date.today())
        self._yerlesim()
        self.seviye_adlari = [str(self.belge.deger(s, "%s%d" % (get_column_letter(g[0]), self.yapi["baslik_satiri"]))
                                  or "Derişim %d" % (i + 1)).strip() for i, g in enumerate(self.kolonlar)]
        satir = self.tanim["analist"]["satir"]
        self.analistler, self.veri, self.kisi_tarih = [], {}, {}
        ts = self.tanim["analist"].get("tarih_satiri")
        for a in range(len(self.kolonlar[0])):
            kisa = str(self.belge.deger(s, "%s%d" % (self._sutun(0, a), satir)) or "").strip()
            dolu = any(self.belge.deger(s, self._hucre(self._sutun(si, a), r)) is not None
                       for si in range(self.seviye_sayisi) for r in range(self.tekrar))
            if not kisa and not dolu:
                continue
            ai = len(self.analistler)
            self.analistler.append(kisa)
            kt = excel_tarihinden(self.belge.deger(s, "%s%d" % (self._sutun(0, a), ts))) if ts else None
            if kt:
                self.kisi_tarih[kisa] = kt
            for si in range(self.seviye_sayisi):
                self.veri[(si, ai)] = [self.belge.deger(s, self._hucre(self._sutun(si, a), r))
                                       for r in range(self.tekrar)]
        self._yukleniyor = False
        self.hatali.clear()
        self._yeniden_diz()

    # ------------------------------------------------------------------
    # Analist işlemleri
    # ------------------------------------------------------------------
    def _secili_kisiler(self):
        return [kisi_bul(self.ayarlar, k) for k in self.analistler]

    def _analist_menusu(self):
        m = QMenu(self)
        secili = [p["kisa"] for p in self._secili_kisiler() if p]
        liste = [p for p in personel_listesi(self.ayarlar)
                 if p["kisa"] not in secili and p["kisa"] not in self.analistler]
        if not liste:
            a = m.addAction("Eklenecek kişi yok. Personel sayfasından ekleyin.")
            a.setEnabled(False)
        for p in liste:
            m.addAction("%s  –  %s" % (p["kisa"], p["ad"]), lambda k=p["kisa"]: self._analist_ekle(k))
        m.exec(self.ekle_dugme.mapToGlobal(self.ekle_dugme.rect().bottomLeft()))

    def _bos_mu(self):
        """Bu adımda hiç ölçüm girilmemiş mi?"""
        return all(v is None for x in self.veri.values() for v in x or [])

    def _ayni_adimlar(self):
        """Aynı kişilerin çalıştığı, henüz ölçüm girilmemiş diğer adımlar (TA1, TÜ, Geri kazanım)"""
        return [e for e in self.onceki_adimlar if isinstance(e, MatrisEkrani) and e._bos_mu() and e.analistler == self.analistler]

    def _analist_ekle(self, kisa):
        for e in self._ayni_adimlar():
            e._kisi_ekle(kisa)
        self._kisi_ekle(kisa)

    def _kisi_ekle(self, kisa):
        a = len(self.analistler)
        self.analistler.append(kisa)
        for s in [*range(self.seviye_sayisi), *self.EK_VERI]:
            self.veri[(s, a)] = [None] * self.tekrar
        self._yeniden_diz()
        self._degisti()

    def _analist_cikar(self, a):
        dolu = any(v is not None for (_s, b), x in self.veri.items() if b == a for v in x or [])
        if dolu and len(self.analistler) <= ANALIST_EN_AZ:
            uyar(self, "En az %d analist gerekli" % ANALIST_EN_AZ, "Validasyon en az iki kişiyle yapılır. "
                 "Kişiyi değiştirmek için önce yenisini ekleyin, sonra bunu çıkarın.")
            return
        if dolu and not sor(self, "Analisti çıkar",
                            "%s ve girdiği bütün değerler çıkarılsın mı? Kaydedince Excel'deki %s da silinir."
                            % (self.analistler[a], self.SILINECEK), "Çıkar", tehlike=True):
            return
        if self._bos_mu():                  # yanlış eklenen kişi, ölçüm girilmemiş diğer adımlardan da çıkar
            for e in self._ayni_adimlar():
                e._kisi_cikar(a)
        self._kisi_cikar(a)

    def _kisi_cikar(self, a):
        self.kisi_tarih.pop(self.analistler[a], None)
        del self.analistler[a]
        yeni = {}
        for (s, b), v in self.veri.items():
            if b != a:
                yeni[(s, b if b < a else b - 1)] = v
        self.veri = yeni
        self._yeniden_diz()
        self._degisti()

    def _analist_degistir(self, a, yeni):
        """a. analistin yerine 'yeni' yazılır; TA1, TÜ ve Geri kazanım'da birlikte. Ölçümler kalsın mı, sorulur."""
        eski = self.analistler[a]
        adimlar = [self] + [e for e in self.onceki_adimlar if isinstance(e, MatrisEkrani)
                            and eski in e.analistler and yeni not in e.analistler]
        dolu = any(v is not None for e in adimlar for (_s, b), x in e.veri.items() if b == e.analistler.index(eski) for v in x or [])
        ne = "kalsin"
        if dolu:
            ne = secenek_sor(self, "%s yerine %s" % (eski, yeni),
                             "Değişiklik şu adımlarda yapılır: %s.\n\nÖlçümleri %s kendisi yapacaksa boşaltın. Sadece kısaltma yanlış "
                             "yazılmışsa ölçümler kalsın." % (", ".join(e.tanim["baslik"] for e in adimlar), yeni),
                             [("Vazgeç", None), ("Ölçümler kalsın", "kalsin"), ("Ölçümleri boşalt", "bosalt")])
            if ne is None:
                return
        for e in adimlar:
            e._kisi_degistir(eski, yeni, ne == "bosalt")

    def _kisi_degistir(self, eski, yeni, bosalt):
        a = self.analistler.index(eski)
        self.analistler[a] = yeni
        t = self.kisi_tarih.pop(eski, None)
        if t and not bosalt:
            self.kisi_tarih[yeni] = t
        if bosalt:
            for k in self.veri:
                if k[1] == a:
                    self.veri[k] = [None] * self.tekrar
        self._yeniden_diz()
        self._degisti()

    def _analist_tasi(self, a, yon):
        b = a + yon
        if not 0 <= b < len(self.analistler):
            return
        self.analistler[a], self.analistler[b] = self.analistler[b], self.analistler[a]
        for s in [*range(self.seviye_sayisi), *self.EK_VERI]:
            self.veri[(s, a)], self.veri[(s, b)] = self.veri.get((s, b)), self.veri.get((s, a))
        self._yeniden_diz()
        self._degisti()

    def _kisi_tarihi_sec(self, a):
        """Sonradan eklenen analistin çalışması başka gündeyse tarihi sütun başlığının üstüne yazılır."""
        k = self.analistler[a]
        d = tarih_iste(self, "Analiz tarihi", "%s bu çalışmayı hangi gün yaptı? Excel'de kısaltmasının üstüne yazılır." % k,
                       self.kisi_tarih.get(k) or tarih_oku(self.tarih),
                       "Ortak tarihi kullan" if k in self.kisi_tarih else None)
        if d is None:
            return
        if d == "sifirla":
            self.kisi_tarih.pop(k, None)
        else:
            self.kisi_tarih[k] = d
        self._yeniden_diz()
        self._degisti()

    # ------------------------------------------------------------------
    # Izgara
    # ------------------------------------------------------------------
    def _yeniden_diz(self):
        """Analist sayısı ya da sırası değişince kart ızgarasını ve tabloları baştan kurar."""
        while self.izgara.count():
            it = self.izgara.takeAt(0)
            w = it.widget()
            if w:
                w.hide()               # hemen gizle; yoksa silinene kadar eskisi üstte görünür
                w.setParent(None)
                w.deleteLater()
        self.kartlar = {}
        k = QLabel("Analist")
        k.setObjectName("alanEtiket")
        self.izgara.addWidget(k, 0, 0, Qt.AlignBottom)
        for s, ad in enumerate(self.seviye_adlari):
            l = QLabel(ad)
            l.setObjectName("izgaraBaslik")
            l.setAlignment(Qt.AlignCenter)
            self.izgara.addWidget(l, 0, s + 1)
        n = len(self.analistler)
        for a, kisa in enumerate(self.analistler):
            kisi = kisi_bul(self.ayarlar, kisa)
            bas = AnalistBasligi(kisa, kisi["ad"] if kisi else None, a == 0, a == n - 1,
                                 lambda _c=False, x=a: self._analist_tasi(x, -1),
                                 lambda _c=False, x=a: self._analist_tasi(x, +1),
                                 lambda _c=False, x=a: self._analist_cikar(x),
                                 tarih=self.kisi_tarih[kisa].strftime("%d.%m.%Y") if kisa in self.kisi_tarih else "",
                                 tarih_sec=(lambda x=a: self._kisi_tarihi_sec(x))
                                 if self.tanim.get("analist", {}).get("tarih_satiri") else None,
                                 degistir=lambda yeni, x=a: self._analist_degistir(x, yeni),
                                 adaylar=[(p["kisa"], p["ad"]) for p in personel_listesi(self.ayarlar)
                                          if p["kisa"] not in self.analistler])
            bas.setFixedWidth(SATIR_BASI)
            self.izgara.addWidget(bas, a + 1, 0)
            for s in range(self.seviye_sayisi):
                kart = OlcumKarti()
                kart.tiklandi.connect(lambda x=s, y=a: self.pencere_ac(x, y))
                self.izgara.addWidget(kart, a + 1, s + 1)
                self.kartlar[(s, a)] = kart
        if not n:
            bos = QLabel("Henüz analist yok. Yukarıdan  “Analist ekle”  ile başlayın; "
                         "her analist için derişim başına bir kart açılır. "
                         "Eklediğiniz kişi, ölçüm girilmemiş diğer adımlara da gelir.")
            bos.setObjectName("bosDurum")
            bos.setWordWrap(True)
            bos.setAlignment(Qt.AlignCenter)
            bos.setMinimumHeight(90)
            self.izgara.addWidget(bos, 1, 0, 1, self.seviye_sayisi + 1)
        self.izgara.setColumnMinimumWidth(0, SATIR_BASI)
        for s in range(self.seviye_sayisi):
            self.izgara.setColumnStretch(s + 1, 1)
        self._istatistik_tablosunu_kur()
        if self.anova:
            self._anova_tablosunu_kur()
        self._uyumu_goster()
        self.sonuclari_yenile()

    def _uyumu_goster(self):
        n = len(self.analistler)
        self.analist_ozeti.setText("%d analist  ·  Excel'de her derişim için %d sütun" % (n, n) if n
                                   else "Analist seçilmedi")
        self.uyari.setVisible(False)

    def kaydetme_engeli(self):
        """Kaydetmeye engel bir durum varsa açıklaması (metot sayfası kaydetmeden önce sorar).
        Analist eksikliği engel değildir: metot günlere yayılarak doldurulur; adım 'en az 2 analist' diye eksik görünür."""
        return None

    def sonraki_kart(self, s, a):
        """Pencerede 'sonrakine geç' için sıra: aynı analistin sonraki derişimi, sonra alttaki analist."""
        s += 1
        if s >= self.seviye_sayisi:
            s, a = 0, a + 1
        return (s, a) if a < len(self.analistler) else None

    def pencere_ac(self, s, a):
        while True:
            p = DegerPenceresi(self, s, a, self)
            if p.exec() != QDialog.Accepted:
                return
            self._degisti()
            if not p.sonraki_istendi:
                return
            nxt = self.sonraki_kart(s, a)
            if nxt is None:
                return
            s, a = nxt

    def yapistir(self, metin):
        """Excel'den kopyalanan bloğu dağıtır: sütunlar derişim sırasıyla, her derişimde analistler yan yana.
        Başlık satırı (ST MA RA ...) ve baştaki tarih sütunu atlanır."""
        n = len(self.analistler)
        if not n:
            uyar(self, "Yapıştır", "Önce analistleri ekleyin; sütunlar onlara göre dağıtılır.")
            return
        satirlar = [x.split("\t") for x in metin.replace("\r", "").split("\n") if x.strip()]

        def sayi(x):
            try:
                return sayi_oku(x)
            except ValueError:
                return None
        satirlar = [r for r in satirlar if sum(sayi(x) is not None for x in r) >= 2]
        beklenen = n * self.seviye_sayisi
        satirlar = [r[1:] if len(r) == beklenen + 1 else r for r in satirlar]
        if not satirlar or max(len(r) for r in satirlar) < beklenen:
            uyar(self, "Yapıştır", "Panodaki blokta %d sütun bekleniyordu (%d derişim × %d analist)."
                                    % (beklenen, self.seviye_sayisi, n))
            return
        for s in range(self.seviye_sayisi):
            for a in range(n):
                sutun = s * n + a
                self.veri[(s, a)] = [sayi(satirlar[r][sutun]) if r < len(satirlar) and sutun < len(satirlar[r]) else None
                                     for r in range(self.tekrar)]
        self._degisti()

    # ------------------------------------------------------------------
    # Girişler ve hesap
    # ------------------------------------------------------------------
    def _analist_degerleri(self, s, a):
        if a < len(self.analistler):
            return self.veri.get((s, a)) or [None] * self.tekrar
        return [None] * self.tekrar

    def _girisler(self, onizleme):
        s0 = self.sayfa
        out = {}
        if self.tarih_metin:                    # dokunulmadıysa Excel'deki yazı (satır sonları vb.) aynen kalır
            t = self.tarih.text().strip()
            d = self._ilk_tarih if t == self._ilk_tarih_yazi else t or None
        else:
            d = tarih_oku(self.tarih)
        out[(s0, self.tanim["tarih"]["hucre"])] = excel_tarihine(d) if onizleme and not self.tarih_metin else d
        satir = self.tanim["analist"]["satir"]
        if not self.analistler:                 # herkes çıkarıldıysa eski kısaltmalar Excel'de kalmasın
            for g in self.kolonlar:
                for c in g:
                    ek = [self.tanim["analist"]["tarih_satiri"]] if self.tanim["analist"].get("tarih_satiri") else []
                    for r in [satir] + ek + [self.tanim["ilk_satir"] + i for i in range(self.tekrar)]:
                        out[(s0, "%s%d" % (get_column_letter(c), r))] = None
            if not onizleme:
                out.update(self._anova_girisleri(d) if self.anova else {})
                out.update(self._kopya_girisleri(d))
            return out
        if not self._uyumlu():
            return out
        for s in range(self.seviye_sayisi):
            for a in range(len(self.analistler)):
                sut = self._sutun(s, a)
                out[(s0, "%s%d" % (sut, satir))] = self.analistler[a]
                if self.tanim["analist"].get("tarih_satiri"):
                    kt = self.kisi_tarih.get(self.analistler[a])
                    out[(s0, "%s%d" % (sut, self.tanim["analist"]["tarih_satiri"]))] = excel_tarihine(kt) if kt and onizleme else kt
                degerler = self._analist_degerleri(s, a)
                for r in range(self.tekrar):
                    out[(s0, self._hucre(sut, r))] = degerler[r]
        if not onizleme:
            out.update(self._anova_girisleri(d) if self.anova else {})
            out.update(self._kopya_girisleri(d))
        return out

    def _kopya_girisleri(self, tarih):
        """HAM VERİLER gibi sayfalar: ölçümler formülle bağlı değil, program aynısını yazar."""
        out = {}
        for k, gruplar in zip(self.kopyalar, self.kopya_kolonlar):
            if k.get("tarih"):
                out[(k["sayfa"], k["tarih"])] = tarih
            for s, cols in enumerate(gruplar):
                for a, c in enumerate(cols):
                    sut = get_column_letter(c)
                    out[(k["sayfa"], "%s%d" % (sut, k["analist_satiri"]))] = self.analistler[a] if a < len(self.analistler) else None
                    for r, v in enumerate(self._analist_degerleri(s, a)):
                        out[(k["sayfa"], "%s%d" % (sut, k["veri_ilk_satir"] + r))] = v
        return out

    def _anova_girisleri(self, tarih):
        """TA-ANOVA sayfası: ölçümlerin kopyası + her derişim için Anova: Tek Etken tablosu (sabit sayılar)."""
        an, out = self.anova, {}
        sa = an["sayfa"]
        if an.get("tarih"):
            out[(sa, an["tarih"])] = tarih
        for s, cols in enumerate(self.anova_kolonlar):
            for a, c in enumerate(cols):
                sut = get_column_letter(c)
                if an.get("analist_satiri"):
                    out[(sa, "%s%d" % (sut, an["analist_satiri"]))] = self.analistler[a] if a < len(self.analistler) else None
                if an.get("kisi_tarih_satiri"):
                    out[(sa, "%s%d" % (sut, an["kisi_tarih_satiri"]))] = \
                        self.kisi_tarih.get(self.analistler[a]) if a < len(self.analistler) else None
                degerler = self._analist_degerleri(s, a)
                for r in range(self.tekrar):
                    out[(sa, "%s%d" % (sut, an["veri_ilk_satir"] + r))] = degerler[r]
        for s, blok in enumerate(self.anova_bloklar):
            res = self.anova_sonuclari[s] if s < len(self.anova_sonuclari) else None
            h = lambda i, c0=column_index_from_string(blok["sutun"]): get_column_letter(c0 + i)      # noqa: E731
            for i, r in enumerate(blok["ozet"]):
                o = res["ozet"][i] if res and i < len(res["ozet"]) else None
                for col, key in zip((h(1), h(2), h(3), h(4)), ("say", "toplam", "ortalama", "varyans")):
                    out[(sa, "%s%d" % (col, r))] = o[key] if o else None
            for col, key in zip([h(i) for i in range(1, 7)], ("ss_ara", "df_ara", "ms_ara", "F", "p", "F_kritik")):
                out[(sa, "%s%d" % (col, blok["ara"]))] = res[key] if res else None
            for col, key in zip((h(1), h(2), h(3)), ("ss_ic", "df_ic", "ms_ic")):
                out[(sa, "%s%d" % (col, blok["ic"]))] = res[key] if res else None
            for col, key in zip((h(1), h(2)), ("ss_top", "df_top")):
                out[(sa, "%s%d" % (col, blok["toplam"]))] = res[key] if res else None
        return out

    def onizleme_girisleri(self):
        self._yapiyi_esitle()
        return self._girisler(onizleme=True)

    def temizle(self):
        for k in self.veri:
            self.veri[k] = [None] * self.tekrar
        if self.kisi_tarih:
            self.kisi_tarih = {}
            self._yeniden_diz()
        self._degisti()

    def sayi_hucresi(self, hucre):
        m = re.match(r"([A-Z]+)(\d+)$", hucre)
        ilk = self.tanim["ilk_satir"]
        return ilk <= int(m.group(2)) < ilk + self.tekrar and column_index_from_string(m.group(1)) in {c for g in self.kolonlar for c in g}

    def canli_sakla(self):
        return dict(super().canli_sakla(), kisiler=list(self.analistler))

    def canli_engel(self, durum):
        k = self.analistler
        if len(k) != len(durum["kisiler"]) or (k != durum["kisiler"] and ("" in k or len(set(k)) != len(k))):
            return "kişi eklemek ve çıkarmak programdan yapılır"
        return None

    def girisler(self):
        self._yapiyi_esitle()
        if self._uyumlu():
            self._bicim_uygula()
        return self._girisler(onizleme=False)

    def _degisti(self):
        if self._yukleniyor:
            return
        QTimer.singleShot(30, self.sonuclari_yenile)
        self.degisti.emit()

    def grubbs_limiti(self):
        for ist in self.istatistikler:
            if ist.get("limit_hucresi"):
                return self.belge.deger(self.sayfa, ist["limit_hucresi"])
        return None

    def rsd_limiti(self):
        for ist in self.istatistikler:
            if ist.get("limit_formulden") and "RSD" in ist["ad"]:
                return self._formul_siniri(ist) or 7.3
            if ist.get("limit_degeri") is not None:
                return ist["limit_degeri"]
        return 7.3

    def _anovalari_hesapla(self):
        """Her derişim için analistler arası tek etkenli ANOVA (en az 2 analist, değerler tam olmalı)."""
        self.anova_sonuclari = []
        for s in range(self.seviye_sayisi):
            gruplar = [self.veri.get((s, a)) or [] for a in range(len(self.analistler))]
            if len(gruplar) >= 2 and all(len(g) == self.tekrar and all(v is not None for v in g) for g in gruplar):
                try:
                    self.anova_sonuclari.append(tek_etken(gruplar))
                    continue
                except ZeroDivisionError:
                    pass
            self.anova_sonuclari.append(None)

    def sonuclari_yenile(self):
        self._yapiyi_esitle()
        self.belge.onizle(self._girisler(onizleme=True))
        self._anovalari_hesapla()
        self._kartlari_yaz()
        self._istatistikleri_yaz()
        if self.anova:
            self._anova_yaz()
        self._sonuclari_goster()

    # ------------------------------------------------------------------
    # Kartlar
    # ------------------------------------------------------------------
    def _kart_durumu(self, s, a):
        degerler = self.veri.get((s, a)) or []
        dolu = sum(v is not None for v in degerler)
        if dolu == 0:
            return "bos"
        if dolu < self.tekrar:
            return "eksik"
        if self._uyumlu():      # Excel'in kendi UYGUN / UYGUN DEĞİL hücreleri
            sut = self._sutun(s, a)
            kararlar = [str(self.belge.deger(self.sayfa, "%s%d" % (sut, ist["karar_satiri"])) or "")
                        for ist in self.istatistikler if ist.get("karar_satiri")]
            if any(self._asiyor(sut, ist) for ist in self.istatistikler):
                return "degil"
            return "degil" if any("DEĞİL" in k.upper() or not k for k in kararlar) else "uygun"
        ist = yerel_istatistik(degerler)       # Excel sütunu yoksa ekranda aynı sınırlarla kontrol
        lim = self.grubbs_limiti() or 99
        iyi = (ist.get("rsd") or 0) < self.rsd_limiti() and (ist.get("glow") or 0) < lim and (ist.get("ghigh") or 0) < lim
        return "uygun" if iyi else "degil"

    def _asiyor(self, sut, ist):
        """Değer, Excel'deki sınır hücresini aşıyor mu? Karar formülü yanlış satıra bakıyorsa Excel yine UYGUN yazabilir."""
        if not ist.get("limit_hucresi") or not ist.get("karar_satiri"):
            return False
        v, lim = self.belge.deger(self.sayfa, "%s%d" % (sut, ist["satir"])), self.belge.deger(self.sayfa, ist["limit_hucresi"])
        return isinstance(v, (int, float)) and isinstance(lim, (int, float)) and v >= lim

    def _kartlari_yaz(self):
        for (s, a), kart in self.kartlar.items():
            degerler = self.veri.get((s, a)) or [None] * self.tekrar
            kart.goster(degerler, self.tekrar, yerel_istatistik(degerler), self._kart_durumu(s, a))

    # ------------------------------------------------------------------
    # İstatistik tablosu: satırlar derişim > analist, sütunlar Excel'deki istatistikler
    # ------------------------------------------------------------------
    def _istatistik_tablosunu_kur(self):
        t = self.ist_tablo
        t.clear()
        t.clearSpans()
        basliklar = [""]
        for ist in self.istatistikler:
            sinir = self._sinir(ist)
            basliklar.append(ist.get("baslik", ist["ad"]) + ("\n" + sinir if sinir else ""))
        basliklar.append("Uygunluk")
        t.setColumnCount(len(basliklar))
        for i, b in enumerate(basliklar):
            it = QTableWidgetItem(b)
            it.setTextAlignment((Qt.AlignLeft if i == 0 else Qt.AlignRight) | Qt.AlignVCenter)
            if 0 < i <= len(self.istatistikler) and self.istatistikler[i - 1].get("aciklama"):
                it.setToolTip(self.istatistikler[i - 1]["aciklama"])
            t.setHorizontalHeaderItem(i, it)
        hh = t.horizontalHeader()
        hh.setFixedHeight(48)
        hh.setSectionResizeMode(0, QHeaderView.Fixed)
        t.setColumnWidth(0, 84)
        for i in range(1, len(basliklar) - 1):
            hh.setSectionResizeMode(i, QHeaderView.Stretch)
        hh.setSectionResizeMode(len(basliklar) - 1, QHeaderView.Fixed)
        t.setColumnWidth(len(basliklar) - 1, 78)
        n = len(self.analistler)
        satir_sayisi = self.seviye_sayisi * (n + 1) if n else 0
        t.setRowCount(satir_sayisi)
        self._ist_satirlari = []    # (satır, derişim, analist)
        r = 0
        for s, ad in enumerate(self.seviye_adlari if n else []):
            t.setSpan(r, 0, 1, len(basliklar))
            bas = QTableWidgetItem(ad)
            f = QFont()
            f.setWeight(QFont.DemiBold)
            bas.setFont(f)
            bas.setBackground(QBrush(QColor(RENK["zemin"])))
            t.setItem(r, 0, bas)
            t.setRowHeight(r, 28)
            r += 1
            for a in range(n):
                kisi = kisi_bul(self.ayarlar, self.analistler[a])
                it = QTableWidgetItem(self.analistler[a])
                it.setToolTip(kisi["ad"] if kisi else "")
                t.setItem(r, 0, it)
                t.setRowHeight(r, 32)
                self._ist_satirlari.append((r, s, a))
                r += 1
        yuks = sum(t.rowHeight(i) for i in range(satir_sayisi))
        t.setFixedHeight(yuks + 48 + 4)
        t.setVisible(bool(n))

    def _sinir(self, ist):
        if ist.get("limit_hucresi"):
            return "< " + sayi_yazisi(self.belge.deger(self.sayfa, ist["limit_hucresi"]), 2)
        if ist.get("limit_formulden"):
            x = self._formul_siniri(ist)
            return "< " + sayi_yazisi(x, 2) if x is not None else ""
        return ist.get("limit", "")

    def _formul_siniri(self, ist):
        """=IF(AND(C25<11,C25),...) -> 11: her metodun sınırı kendi Excel'inden"""
        f = self.belge.hesap.formuller.get((self.sayfa, "%s%d" % (self._sutun(0, 0), ist["karar_satiri"])), "") if self.kolonlar else ""
        m = re.search(r"<\s*(\d+(?:\.\d+)?)", f)
        return float(m.group(1)) if m else None

    def _istatistikleri_yaz(self):
        t = self.ist_tablo
        uyumlu = self._uyumlu()
        for r, s, a in self._ist_satirlari:
            sut = self._sutun(s, a) if uyumlu else None
            yerel = yerel_istatistik(self.veri.get((s, a)) or [])
            for c, ist in enumerate(self.istatistikler):
                if sut is not None:
                    v = self.belge.deger(self.sayfa, "%s%d" % (sut, ist["satir"]))
                else:   # Excel'de karşılığı yok: ekranda hesaplanabilenler gösterilir
                    v = {13: yerel.get("ort"), 14: yerel.get("sd"), 25: yerel.get("rsd"),
                         17: yerel.get("glow"), 20: yerel.get("ghigh")}.get(ist["satir"])
                it = QTableWidgetItem(sayi_yazisi(v, ist.get("ondalik", 3), sade=False) if isinstance(v, (int, float)) else "–")
                it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                if ist.get("karar_satiri") and sut is not None:
                    k = str(self.belge.deger(self.sayfa, "%s%d" % (sut, ist["karar_satiri"])) or "")
                    if "DEĞİL" in k.upper() or self._asiyor(sut, ist):
                        it.setForeground(QBrush(QColor(RENK["hata"])))
                        it.setBackground(QBrush(QColor(RENK["hata_acik"])))
                        it.setToolTip(("UYGUN DEĞİL, sınır %s" if "DEĞİL" in k.upper() else
                                       "Sınırı (%s) aşıyor. Excel UYGUN yazıyor; karar formülü başka hücreye bakıyor olabilir.") % self._sinir(ist))
                t.setItem(r, c + 1, it)
            durum = self._kart_durumu(s, a)
            it = QTableWidgetItem({"uygun": "UYGUN", "degil": "DEĞİL", "eksik": "eksik", "bos": "–"}[durum])
            it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            renk = RENK["uygun"] if durum == "uygun" else RENK["hata"] if durum == "degil" else RENK["ikincil"]
            it.setForeground(QBrush(QColor(renk)))
            f = QFont()
            f.setWeight(QFont.Bold)
            it.setFont(f)
            t.setItem(r, len(self.istatistikler) + 1, it)

    # ------------------------------------------------------------------
    # ANOVA tablosu
    # ------------------------------------------------------------------
    def _anova_tablosunu_kur(self):
        t = self.anova_tablo
        t.clear()
        bas = ["", "F", "P-değeri", "F ölçütü", "Sonuç"]
        t.setColumnCount(len(bas))
        for i, b in enumerate(bas):
            it = QTableWidgetItem(b)
            it.setTextAlignment((Qt.AlignLeft if i == 0 else Qt.AlignRight) | Qt.AlignVCenter)
            t.setHorizontalHeaderItem(i, it)
        hh = t.horizontalHeader()
        hh.setFixedHeight(36)
        hh.setSectionResizeMode(0, QHeaderView.Fixed)
        t.setColumnWidth(0, 84)
        for i in range(1, len(bas)):
            hh.setSectionResizeMode(i, QHeaderView.Stretch)
        t.setRowCount(self.seviye_sayisi)
        for s, ad in enumerate(self.seviye_adlari):
            t.setItem(s, 0, QTableWidgetItem(ad))
            t.setRowHeight(s, 32)
        t.setFixedHeight(32 * self.seviye_sayisi + 36 + 4)

    def _anova_yaz(self):
        t = self.anova_tablo
        for s, res in enumerate(self.anova_sonuclari):
            if res is None:
                neden = "en az 2 analist gerekir" if len(self.analistler) < 2 else "değerler eksik"
                for c, x in enumerate(["–", "–", "–", neden]):
                    it = QTableWidgetItem(x)
                    it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                    it.setForeground(QBrush(QColor(RENK["ikincil"])))
                    t.setItem(s, c + 1, it)
                continue
            uygun = res["F"] < res["F_kritik"]
            for c, x in enumerate([sayi_yazisi(res["F"], 4, sade=False), sayi_yazisi(res["p"], 4, sade=False),
                                   sayi_yazisi(res["F_kritik"], 4, sade=False), "UYGUN" if uygun else "UYGUN DEĞİL"]):
                it = QTableWidgetItem(x)
                it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                if c == 3:
                    it.setForeground(QBrush(QColor(RENK["uygun"] if uygun else RENK["hata"])))
                    f = QFont()
                    f.setWeight(QFont.DemiBold)
                    it.setFont(f)
                t.setItem(s, c + 1, it)

    # ------------------------------------------------------------------
    def _karar_hucreleri(self, s):
        """Bütün analist sütunlarındaki UYGUN / UYGUN DEĞİL hücreleri."""
        return ["%s%d" % (self._sutun(sv, a), r) for sv in range(self.seviye_sayisi)
                for a in range(len(self.analistler)) for r in s["satirlar"]
                if self._kart_durumu(sv, a) in ("uygun", "degil")]      # boş kartı Excel "UYGUN" sayar, saymayalım

    def _sonuclari_goster(self):
        super()._sonuclari_goster()
        uyumlu = self._uyumlu()
        if not any(v is not None for d in self.veri.values() for v in d):    # hiç ölçüm yokken anlamsız sayı görünmesin
            for s, etiket in self.sonuc_etiketleri:
                if not s.get("tur"):
                    etiket.setText("–")
        for s, etiket in self.sonuc_etiketleri:
            if s.get("tur") == "matris_karar_ozet":
                # her analist sütununun UYGUN / UYGUN DEĞİL hücreleri (sütun sayısı değişken)
                hucreler = self._karar_hucreleri(s) if uyumlu else []
                asan = {"%s%d" % (self._sutun(sv, a), i["karar_satiri"]) for sv in range(self.seviye_sayisi)
                        for a in range(len(self.analistler)) for i in self.istatistikler if self._asiyor(self._sutun(sv, a), i)}
                kotu = [h for h in hucreler if h in asan or "DEĞİL" in str(self.belge.deger(self.sayfa, h) or "").upper()]
                if not hucreler:
                    etiket.setText("–")
                    etiket.setObjectName("sonucDeger")
                elif kotu:
                    etiket.setText("%d / %d uygun değil" % (len(kotu), len(hucreler)))
                    etiket.setObjectName("kararDegil")
                else:
                    etiket.setText("%d / %d uygun" % (len(hucreler), len(hucreler)))
                    etiket.setObjectName("kararUygun")
                etiket.setToolTip("Uygun olmayan: " + ", ".join(kotu) if kotu else "")
                etiket.style().unpolish(etiket)
                etiket.style().polish(etiket)
            elif s.get("tur") == "anova_detay":
                # her derişim için tek satır: F ve F ölçütü yan yana, sonuç işareti
                satirlar = []
                for sv, res in enumerate(self.anova_sonuclari):
                    ad = self.seviye_adlari[sv] if sv < len(self.seviye_adlari) else ""
                    if res is None:
                        sag = "<span style='color:#6A7C7A'>%s</span>" % (
                            "en az 2 analist" if len(self.analistler) < 2 else "değerler eksik")
                        isaret = ""
                    else:
                        uygun = res["F"] < res["F_kritik"]
                        sag = "%s <span style='color:#6A7C7A'>%s</span> %s" % (
                            sayi_yazisi(res["F"], 3, sade=False), "&lt;" if uygun else "≥",
                            sayi_yazisi(res["F_kritik"], 3, sade=False))
                        isaret = "<b style='color:%s'>%s</b>" % (RENK["uygun"] if uygun else RENK["hata"],
                                                                 "UYGUN" if uygun else "DEĞİL")
                    satirlar.append("<tr><td style='padding:3px 0'>%s</td><td align='right' style='padding:3px 8px'>%s</td>"
                                    "<td align='right' style='padding:3px 0'>%s</td></tr>" % (ad, sag, isaret))
                etiket.setTextFormat(Qt.RichText)
                etiket.setText("<table width='100%%' cellspacing='0'>"
                               "<tr><td></td><td align='right' style='color:#6A7C7A; padding:0 8px 2px 0'>F &lt; F ölçütü</td><td></td></tr>"
                               "%s</table>" % "".join(satirlar))
                etiket.setObjectName("anovaDetay")
                etiket.setMinimumWidth(0)
                etiket.style().unpolish(etiket)
                etiket.style().polish(etiket)
            elif s.get("tur") == "anova_ozet":
                bitmis = [r for r in self.anova_sonuclari if r]
                kotu = sum(1 for r in bitmis if r["F"] >= r["F_kritik"])
                if not bitmis:
                    etiket.setText("–")
                    etiket.setObjectName("sonucDeger")
                elif kotu:
                    etiket.setText("%d / %d uygun değil" % (kotu, self.seviye_sayisi))
                    etiket.setObjectName("kararDegil")
                else:
                    etiket.setText("%d / %d uygun" % (len(bitmis), self.seviye_sayisi))
                    etiket.setObjectName("kararUygun")
                etiket.style().unpolish(etiket)
                etiket.style().polish(etiket)
            elif not uyumlu:
                # analist sayısı şablonla aynı değilken Excel'in birleşik sonuçları yanıltıcı olur
                etiket.setText("–")
                etiket.setObjectName("sonucDeger")
                etiket.setToolTip("Analist sayısı Excel şablonuyla aynı olunca hesaplanır.")
                etiket.style().unpolish(etiket)
                etiket.style().polish(etiket)

    # ------------------------------------------------------------------
    def durum(self):
        if not self.analistler:
            return "bos", "Analist eklenmedi"
        ds = [self._kart_durumu(s, a) for s in range(self.seviye_sayisi) for a in range(len(self.analistler))]
        n = len(ds)
        if all(d == "bos" for d in ds):
            return "bos", "Henüz veri girilmedi"
        kotu = ds.count("degil") + sum(1 for r in self.anova_sonuclari if r and r["F"] >= r["F_kritik"])
        if kotu:
            return "degil", "%d kontrol UYGUN DEĞİL" % kotu
        eksik = ds.count("bos") + ds.count("eksik")
        if eksik:
            return "eksik", "%d / %d kart tamamlandı" % (n - eksik, n)
        if len(self.analistler) < ANALIST_EN_AZ:
            return "eksik", "En az %d analist olmalı" % ANALIST_EN_AZ
        return "uygun", "UYGUN, %d analist" % len(self.analistler)
