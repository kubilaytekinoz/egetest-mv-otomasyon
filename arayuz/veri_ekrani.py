# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# VERİ GİRİŞ EKRANI
# alanlar/*.json içindeki bir "ekran" tanımından otomatik oluşur:
#   - üstte bilgi kartı: bir kez girilen bilgiler (gerçek değer, tarih, analizi yapan)
#   - ana tablo: okunan değerler (beyaz hücreler), hesaplanan sütunlar (gri), satır satır personel
#   - (varsa) seçim tablosu: ana tablodan rastgele seçilen satırlar (ör. LOQ teyit)
#   - sağda sonuçlar: Excel formüllerinin sonucu, siz yazdıkça yenilenir
# Yeni bir ekran eklemek için kod yazmaya gerek yok, JSON'a tanım eklemek yeter.
# ---------------------------------------------------------------------------
import datetime as dt
import random
import re

from PySide6.QtCore import Qt, Signal, QTimer, QDate, QEvent, QRectF
from PySide6.QtGui import QColor, QBrush, QFont, QFontMetricsF, QPainter, QPen, QKeySequence, QGuiApplication
from PySide6.QtWidgets import (QWidget, QVBoxLayout, QHBoxLayout, QLabel, QTableWidget, QPushButton,
                               QTableWidgetItem, QHeaderView, QFrame, QAbstractItemView, QComboBox,
                               QSizePolicy, QScrollArea, QLineEdit, QDateEdit, QStylePainter,
                               QStyleOptionComboBox, QStyle, QCheckBox, QGridLayout, QStyledItemDelegate,
                               QAbstractItemDelegate)
from openpyxl.utils import range_boundaries, get_column_letter

from cekirdek.personel import personel_listesi
from .parcalar import ikon
from .stil import RENK

SATIR_YUKSEKLIGI = 36
BASLIK_YUKSEKLIGI = 38
GIRIS_ONDALIK = 6         # girilen sayılar en çok 6 ondalıkla gösterilir (terazi sapması 0,0001 gibi)
ICERIK_GENISLIGI = 1000   # içerik pencereyle birlikte genişler ama bundan fazla yayılmaz
PANEL_GENISLIGI = 320     # sağdaki sonuç paneli
PANEL_DAR = 256           # dar pencerede panel en fazla bu kadar daralır (hiçbir zaman alta inmez)
KENAR_SOL, KENAR_SAG = 32, 20


# ---------------------------------------------------------------------------
# Yardımcılar
# ---------------------------------------------------------------------------
def sayi_yazisi(v, ondalik=3, sade=True):
    """Sayıyı Türkçe yazar. sade=True: sondaki sıfırlar atılır (10,000 -> 10 ; 10,400 -> 10,4)."""
    if v is None or v == "":
        return ""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        t = ("{:.%df}" % ondalik).format(v)
        if sade and "." in t:
            t = t.rstrip("0").rstrip(".")
        return t.replace(".", ",")
    return str(v)


def sayi_oku(metin):
    """Kullanıcının yazdığı '10,4' ya da '10.4' -> 10.4. Boşsa None, sayı değilse ValueError."""
    m = (metin or "").strip().replace(" ", "")
    if not m:
        return None
    if m.count(",") == 1 and "." in m:   # 1.234,5 gibi binlik ayırıcılı yazım
        m = m.replace(".", "")
    m = m.replace(",", ".")
    # float() 'nan', 'inf', '1_0' gibi yazıları da sayı sayar; Excel'e bunlar gitmesin
    if not re.fullmatch(r"[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d{1,3})?", m):
        raise ValueError(metin)
    return float(m)


def aralik_hucreleri(aralik):
    """'C4:C13' -> ['C4', 'C5', ..., 'C13']"""
    c1, r1, c2, r2 = range_boundaries(aralik)
    return ["%s%d" % (get_column_letter(c), r) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]


def personel_doldur(kutu, ayarlar, secili, ilk_yazi=""):
    """Personel listesini kutuya doldurur. Dosyadaki kısaltma listede yoksa (ör. Excel'de 'ST',
    listede 'STS – Sema Tan Sönmez') ve kısaltması onunla başlayan tek kişi varsa onun adıyla
    gösterilir; kısaltma dosyadaki gibi kalır. Kimseyle eşleşmezse '(listede yok)' yazar."""
    kutu.clear()
    kutu.addItem(ilk_yazi, "")
    liste = personel_listesi(ayarlar)
    for p in liste:
        kutu.addItem("%s  –  %s" % (p["kisa"], p["ad"]), p["kisa"])
    if secili and kutu.findData(secili) < 0:
        adaylar = [p for p in liste if p["kisa"].startswith(secili)]
        if len(adaylar) == 1:
            kutu.addItem("%s  –  %s" % (secili, adaylar[0]["ad"]), secili)
        else:
            kutu.addItem("%s  (listede yok)" % secili, secili)
    kutu.setCurrentIndex(max(0, kutu.findData(secili)) if secili else 0)


def excel_tarihinden(v):
    """Excel'in gün sayısı (45254) -> tarih (24.11.2023)"""
    if isinstance(v, (int, float)) and 20000 < v < 80000:
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(v))
    if isinstance(v, dt.datetime):
        return v.date()
    return v if isinstance(v, dt.date) else None


def excel_tarihine(d):
    """tarih -> Excel'in gün sayısı (formüller tarihle hesap yapıyorsa canlı hesap için)"""
    return float((d - dt.date(1899, 12, 30)).days)


class KaydirIc(QWidget):
    """Kaydırılabilir alanın içi. Satır kayan yazıların (açıklamalar) gerçek yüksekliğini hesaba katar;
    yoksa Qt içeriği birkaç piksel küçük kurar ve yazılar tabloların üstüne biner."""

    def resizeEvent(self, e):
        lay = self.layout()
        if lay is not None and lay.hasHeightForWidth():
            gereken = lay.totalHeightForWidth(self.width())
            if self.minimumHeight() != gereken:
                self.setMinimumHeight(gereken)
        super().resizeEvent(e)


class KisaltmaKutusu(QComboBox):
    """Tablodaki personel seçimi: kapalıyken sadece kısaltma (MAK), açılınca tam ad listesi."""

    def paintEvent(self, _e):
        p = QStylePainter(self)
        opt = QStyleOptionComboBox()
        self.initStyleOption(opt)
        opt.currentText = self.currentData() or ""
        p.drawComplexControl(QStyle.CC_ComboBox, opt)
        p.drawControl(QStyle.CE_ComboBoxLabel, opt)

    def showPopup(self):
        self.view().setMinimumWidth(240)   # açılan liste tam adlar sığacak kadar geniş olsun
        super().showPopup()


class GirisDelegesi(QStyledItemDelegate):
    """Yazılabilir hücreleri sarımsı bir kutu gibi çizer: nereye veri girileceği bakınca belli olsun."""

    def paint(self, p, opt, idx):
        if not self.parent()._yazilabilir(idx.row(), idx.column()):
            super().paint(p, opt, idx)
            return
        hatali = idx.data(Qt.BackgroundRole) is not None      # sayı olmayan hücreye kırmızı zemin verilir
        odak = bool(opt.state & QStyle.State_HasFocus)
        p.save()
        p.setPen(QColor(RENK["ince_cizgi"]))
        p.drawLine(opt.rect.bottomLeft(), opt.rect.bottomRight())     # satır çizgisi kesilmesin
        p.setRenderHint(QPainter.Antialiasing)
        k = QRectF(opt.rect).adjusted(6, 3.5, -6, -3.5)
        kenar = RENK["hata"] if hatali else RENK["vurgu"] if odak else RENK["giris_cizgi"]
        p.setPen(QPen(QColor(kenar), 2 if odak else 1))
        p.setBrush(QColor(RENK["hata_acik"] if hatali else RENK["giris"]))
        p.drawRoundedRect(k, 5, 5)
        yf = QFont(opt.font)
        yf.setWeight(QFont.DemiBold)
        p.setFont(yf)
        p.setPen(QColor(RENK["murekkep"]))
        k = k.adjusted(10, 0, -10, 0)
        yazi = QFontMetricsF(yf).elidedText(str(idx.data() or ""), Qt.ElideMiddle, k.width())
        p.drawText(k, self._yasla(idx), yazi)
        p.restore()

    @staticmethod
    def _yasla(idx):
        """Sayılar sağda; yazı hücreleri (UserRole = "yazi", ör. Sample name) solda"""
        return (Qt.AlignLeft if idx.data(Qt.UserRole) == "yazi" else Qt.AlignRight) | Qt.AlignVCenter

    def createEditor(self, ust, opt, idx):
        e = super().createEditor(ust, opt, idx)
        if isinstance(e, QLineEdit):
            e.setAlignment(self._yasla(idx))
            e.textEdited.connect(lambda _t: self.parent().yaziliyor.emit())
        return e

    def updateEditorGeometry(self, e, opt, idx):
        e.setGeometry(opt.rect.adjusted(6, 3, -6, -3))

    def eventFilter(self, e, olay):
        # hücre düzenlenirken Ctrl+V: birden çok satır varsa alttaki hücrelere dağıt
        if olay.type() == QEvent.KeyPress and olay.matches(QKeySequence.Paste):
            metin = QGuiApplication.clipboard().text()
            if "\n" in metin.strip() or "\t" in metin.strip():
                t = self.parent()
                self.closeEditor.emit(e, QAbstractItemDelegate.NoHint)
                t.yapistir(metin)
                return True
        # Enter: yazılanı kabul et ve alttaki hücreyi düzenlemeye aç (Excel'deki gibi)
        if olay.type() == QEvent.KeyPress and olay.key() in (Qt.Key_Return, Qt.Key_Enter):
            t = self.parent()
            r, c = t.currentRow(), t.currentColumn()
            self.commitData.emit(e)
            self.closeEditor.emit(e, QAbstractItemDelegate.NoHint)
            QTimer.singleShot(0, lambda: t.alta_gec(r, c))
            return True
        return super().eventFilter(e, olay)


class GirisTablosu(QTableWidget):
    """Excel gibi davranan tablo: Enter alttaki hücreye geçer, Ctrl+V alt alta yapıştırır, Delete siler."""
    yaziliyor = Signal()      # hücreye yazılmaya başlandı (Enter beklenmeden Kaydet düğmesi açılsın)

    def __init__(self):
        super().__init__()
        self.setItemDelegate(GirisDelegesi(self))

    def _yazilabilir(self, r, c):
        it = self.item(r, c)
        return it is not None and bool(it.flags() & Qt.ItemIsEditable)

    def yapistir(self, metin):
        """Panodaki bloğu seçili hücreden başlayarak dağıtır; hesaplanan hücrelere dokunmaz."""
        satirlar = metin.replace("\r", "").rstrip("\n").split("\n")
        r0, c0 = max(0, self.currentRow()), max(0, self.currentColumn())
        for i, satir in enumerate(satirlar):
            for j, x in enumerate(satir.split("\t")):
                if r0 + i < self.rowCount() and self._yazilabilir(r0 + i, c0 + j):
                    self.item(r0 + i, c0 + j).setText(x.strip())

    def alta_gec(self, r, c):
        if self._yazilabilir(r + 1, c):
            self.setCurrentCell(r + 1, c)
            self.editItem(self.item(r + 1, c))

    def keyPressEvent(self, e):
        r, c = self.currentRow(), self.currentColumn()
        if e.matches(QKeySequence.Paste):
            self.yapistir(QGuiApplication.clipboard().text())
            return
        if e.key() == Qt.Key_Delete and self._yazilabilir(r, c):
            self.item(r, c).setText("")
            return
        if e.key() in (Qt.Key_Return, Qt.Key_Enter):
            self.alta_gec(r, c)
            return
        super().keyPressEvent(e)


# Tablo, içinde durduğu sütunun genişliğini doldurur. Sayı sütunları (okunan, hesaplanan) eşit
# paylaşarak esner; No, tarih, personel gibi sütunlar içeriklerine göre sabit genişliktedir.
# Bir sütun için farklı sabit genişlik istenirse JSON'da "genislik" verilir.
SABIT_GENISLIK = {"No": 52, "tarih": 140, "secim_tarih": 140, "personel": 116, "secim_personel": 116,
                  "kaynak": 116}
ESNEYEN = ("giris", "secim", "hesap", "salt", "yazi")


def tablo_hazirla(tablo, sutunlar, satir_sayisi):
    """Tablonun başlıklarını, satır yüksekliğini ve sütun genişliklerini ayarlar."""
    tablo.setColumnCount(len(sutunlar))
    tablo.setRowCount(satir_sayisi)
    # Başlık, altındaki değerlerle aynı tarafa yaslanır: sayılar sağda, yazılar solda
    for i, s in enumerate(sutunlar):
        baslik = QTableWidgetItem(s["baslik"])
        sayi_sutunu = s.get("tur") in ESNEYEN and s["baslik"] != "No" and not s.get("sola")
        baslik.setTextAlignment((Qt.AlignRight if sayi_sutunu else Qt.AlignLeft) | Qt.AlignVCenter)
        tablo.setHorizontalHeaderItem(i, baslik)
    tablo.verticalHeader().setVisible(False)
    tablo.verticalHeader().setDefaultSectionSize(SATIR_YUKSEKLIGI)
    tablo.setShowGrid(False)
    tablo.setSelectionMode(QAbstractItemView.SingleSelection)
    hh = tablo.horizontalHeader()
    hh.setHighlightSections(False)
    hh.setStretchLastSection(False)
    hh.setMinimumSectionSize(40)
    sabit_toplam, esneyen = 0, 0
    for i, s in enumerate(sutunlar):
        anahtar = "No" if s["baslik"] == "No" else s.get("tur")
        if s.get("genislik") or (anahtar in SABIT_GENISLIK and anahtar not in ESNEYEN):
            g = s.get("genislik") or SABIT_GENISLIK[anahtar]
            hh.setSectionResizeMode(i, QHeaderView.Fixed)
            tablo.setColumnWidth(i, g)
            sabit_toplam += g
        else:
            hh.setSectionResizeMode(i, QHeaderView.Stretch)
            esneyen += 1
    hh.setFixedHeight(BASLIK_YUKSEKLIGI)
    tablo.setFixedHeight(SATIR_YUKSEKLIGI * satir_sayisi + BASLIK_YUKSEKLIGI + 4)   # satırlar + başlık + kenarlık
    tablo.setMinimumWidth(sabit_toplam + esneyen * 104 + 4)           # daralınca sayılar kesilmesin
    tablo.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
    tablo.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
    tablo.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)


def carp(v, sutun):
    """Excel'de 0,86 duran % geri kazanım ekranda 86,0 görünsün ("carpan": 100)"""
    return v * sutun["carpan"] if "carpan" in sutun and isinstance(v, (int, float)) else v


class TarihHucresi(QDateEdit):
    """Tablo içindeki tarih seçimi (takvimli)."""

    def __init__(self, tarih=None):
        super().__init__()
        self.setObjectName("hucreTarih")
        self.setCalendarPopup(True)
        self.setDisplayFormat("dd.MM.yyyy")
        tarih_yaz(self, tarih or dt.date.today())


def tarih_yaz(kutu, d):
    kutu.setDate(QDate(d.year, d.month, d.day))


def tarih_oku(kutu):
    q = kutu.date()
    return dt.date(q.year(), q.month(), q.day())


def hucre_ogesi(metin, tur, sola=False):
    """Tablo hücresi: 'giris' beyaz ve yazılabilir, diğerleri salt okunur."""
    it = QTableWidgetItem(metin)
    kalin = QFont()
    kalin.setWeight(QFont.DemiBold)
    if tur == "yazi":
        it.setData(Qt.UserRole, "yazi")
    if tur in ("giris", "yazi"):
        it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsEditable)
        it.setFont(kalin)
    else:
        it.setForeground(QBrush(QColor(RENK["murekkep"])))
        if tur == "secim":
            it.setFont(kalin)
        it.setFlags(Qt.ItemIsEnabled)
    it.setTextAlignment(Qt.AlignVCenter | (Qt.AlignLeft if sola else Qt.AlignRight))
    return it


# ---------------------------------------------------------------------------
# Ortak ekran iskeleti: bütün veri ekranları aynı yerleşimi kullanır
# ---------------------------------------------------------------------------
class EkranIskeleti(QWidget):
    """[ içerik sütunu (kaydırılır) ][ sonuçlar paneli ][ boşluk ]
    Sonuç paneli HER ZAMAN sağda durur (aşağı inmez). Pencere daralınca önce panel biraz daralır,
    sonra içerik sütunu en dar haline kadar küçülür; daha da dar pencerede içerik yana kaydırılır.
    Alt sınıflar içeriği self._kok'a ekler, sonra self._iskeleti_bitir() çağırır."""
    degisti = Signal()   # kullanıcı bir değeri değiştirdiğinde metot sayfasına haber verir
    derisim_istendi = Signal()   # TA1 / TÜ başlığındaki "Derişimleri değiştir"
    gezin = Signal(int)  # sayfa sonundaki düğmeler: -1 önceki adım, +1 sonraki adım

    def __init__(self, tanim, belge, parent=None):
        super().__init__(parent)
        self.tanim = tanim
        self.belge = belge
        self.ayarlar = belge.ayarlar
        self.hatali = set()       # hatalı (sayıya çevrilemeyen) girişler
        self.secim = None         # LOQ teyit gibi seçim bölümü (sadece tablolu ekranlarda)
        self.secilenler = None
        self._yukleniyor = False
        # Yerleşim:  [ içerik (kaydırılır) ][ sonuçlar paneli ][ boşluk ]
        # Geniş ekranda artan boşluk en sağda kalır, içerik ve panel yayılmaz.
        dis = self._dis = QHBoxLayout(self)
        dis.setContentsMargins(0, 0, 0, 0)
        dis.setSpacing(0)

        # ---- sol: kaydırılabilir alan ----
        kaydir = QScrollArea()
        kaydir.setWidgetResizable(True)
        kaydir.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)   # sadece çok dar pencerede çıkar
        kaydir.setMaximumWidth(KENAR_SOL + ICERIK_GENISLIGI + KENAR_SAG + 12)   # 12: kaydırma çubuğu
        self._kaydir = kaydir
        ic = KaydirIc()
        ic.setObjectName("kaydirIc")
        kaydir.setWidget(ic)
        dis.addWidget(kaydir, 1)
        sutun_kok = QVBoxLayout(ic)
        sutun_kok.setContentsMargins(KENAR_SOL, 20, KENAR_SAG, 28)
        sutun = QWidget()
        sutun.setMaximumWidth(ICERIK_GENISLIGI)
        self._icerik_sutunu = sutun
        sutun_kok.addWidget(sutun)
        kok = QVBoxLayout(sutun)
        self._kok = kok
        kok.setContentsMargins(0, 0, 0, 0)
        kok.setSpacing(6)

        acik = QLabel(tanim.get("aciklama", ""))
        acik.setObjectName("aciklama")
        acik.setWordWrap(True)
        kok.addWidget(acik)
        kok.addSpacing(8)

    def ekle(self, w):
        self._kok.addWidget(w)
        return w

    def gezinme_yaz(self, onceki, sonraki):
        """Sayfa sonundaki 'önceki / sonraki adım' düğmelerinin yazıları (yoksa None)."""
        for d, ad in ((self.onceki_dugme, onceki), (self.sonraki_dugme, sonraki)):
            d.setVisible(bool(ad))
            d.setText("  " + (ad or "") + "  ")

    def _iskeleti_bitir(self):
        self._kok.addSpacing(22)
        gz = QWidget()
        gl = QHBoxLayout(gz)
        gl.setContentsMargins(0, 0, 0, 0)
        self.onceki_dugme, self.sonraki_dugme = QPushButton(), QPushButton()
        self.onceki_dugme.setIcon(ikon("sol"))
        self.sonraki_dugme.setIcon(ikon("sag"))
        self.sonraki_dugme.setLayoutDirection(Qt.RightToLeft)     # ok sağda dursun
        for d, yon in ((self.onceki_dugme, -1), (self.sonraki_dugme, 1)):
            d.setObjectName("ikinciDugme")
            d.setCursor(Qt.PointingHandCursor)
            d.clicked.connect(lambda _=False, y=yon: self.gezin.emit(y))
        gl.addWidget(self.onceki_dugme)
        gl.addStretch(1)
        gl.addWidget(self.sonraki_dugme)
        self._kok.addWidget(gz)
        self._kok.addStretch(1)
        self._sag = self._sonuc_paneli()
        self._dis.addWidget(self._sag, 0)
        self._dis.addStretch(0)
        self._icerik_sutunu.setMinimumWidth(self._icerik_en_az())   # bundan daralırsa yana kaydırma çıkar

    def resizeEvent(self, e):
        super().resizeEvent(e)
        # önce içerik rahat genişliğini (720) alır, kalan yere göre panel 256 - 320 arasında olur
        bos = self.width() - (KENAR_SOL + 720 + KENAR_SAG + 12 + 50)
        g = max(PANEL_DAR, min(PANEL_GENISLIGI, bos))
        self.panel.setFixedWidth(g)
        self._sag.setFixedWidth(g + 10 + 28 + 12)     # sağ boşluk + ince kaydırma çubuğu

    def _icerik_en_az(self):
        """İçeriğin kesilmeden sığabileceği en dar genişlik. Tablolu ekranlar kendi tablolarına göre hesaplar."""
        tablolar = [w for w in (getattr(self, "tablo", None), getattr(self, "secim_tablo", None)) if w is not None]
        return max([t.minimumWidth() for t in tablolar] + [560])

    def _sonuc_paneli(self):
        # Panel kendi içinde dikey kaydırılır: kısa pencerede (ör. 1366x768, %125 ölçek) kesilmesin
        sag = QScrollArea()
        sag.setObjectName("panelKaydir")
        sag.setWidgetResizable(True)
        sag.setFrameShape(QFrame.NoFrame)
        sag.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        ic = QWidget()
        ic.setObjectName("kaydirIc")
        sag.setWidget(ic)
        sl_dis = QVBoxLayout(ic)
        sl_dis.setContentsMargins(10, 20, 28, 12)   # üstü içerikle aynı hizada
        sl_dis.setAlignment(Qt.AlignTop)
        self.panel = QFrame()
        self.panel.setObjectName("sonucPanel")
        self.panel.setFixedWidth(PANEL_GENISLIGI)
        self.panel.setSizePolicy(QSizePolicy.Fixed, QSizePolicy.Maximum)
        pl = QVBoxLayout(self.panel)
        pl.setContentsMargins(20, 16, 20, 16)
        pl.setSpacing(0)
        pb = QLabel("Sonuçlar")
        pb.setObjectName("bolumBaslik")
        pl.addWidget(pb)
        pb.setToolTip("Değerler Excel'deki formüllerle hesaplanır; siz yazdıkça yenilenir.")
        pl.addSpacing(6)
        self.sonuc_etiketleri = []
        for s in self.tanim.get("sonuclar", []):
            if s.get("tur") == "baslik":          # panelde bölüm başlığı (ör. "TA-ANOVA")
                pl.addSpacing(14)
                b = QLabel(s["ad"])
                b.setObjectName("panelBolum")
                pl.addWidget(b)
                pl.addSpacing(2)
                continue
            if s.get("tur") == "not":             # küçük açıklama (ör. sonucun nereye gittiği)
                n = QLabel(s["ad"])
                n.setObjectName("ipucu")
                n.setWordWrap(True)
                pl.addSpacing(4)
                pl.addWidget(n)
                continue
            ay = QFrame()
            ay.setObjectName("ayiriciInce")
            pl.addWidget(ay)
            satir = QWidget()
            dikey = s.get("vurgu") or s.get("tur") in ("karar", "karar_ozet", "anova_ozet", "matris_karar_ozet",
                                                     "anova_detay", "ozel")
            sl = QVBoxLayout(satir) if dikey else QHBoxLayout(satir)
            sl.setContentsMargins(0, 8, 0, 8)
            sl.setSpacing(2)
            ad = QLabel(s["ad"], satir)
            ad.setObjectName("sonucAd")
            ad.setVisible(bool(s["ad"]))
            if dikey:
                sl.addWidget(ad)
            else:
                # uzun adlar alt satıra kayar; değer hiçbir zaman kesilmez
                ad.setWordWrap(True)
                ad.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
                sl.setSpacing(12)
                sl.addWidget(ad, 1)
            if dikey:
                sl.setSpacing(6 if s.get("tur") else 0)
            deger = QLabel("–")
            deger.setObjectName("sonucDegerVurgu" if s.get("vurgu") else "sonucDeger")
            deger.setTextInteractionFlags(Qt.TextSelectableByMouse)
            if s.get("aciklama"):
                deger.setToolTip(s["aciklama"])
                ad.setToolTip(s["aciklama"])
            if not dikey:
                deger.setSizePolicy(QSizePolicy.Minimum, QSizePolicy.Preferred)
                deger.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
            sl.addWidget(deger, 0)
            pl.addWidget(satir)
            self.sonuc_etiketleri.append((s, deger))
        sl_dis.addWidget(self.panel, 0, Qt.AlignTop)
        sl_dis.addStretch(1)
        return sag

    def _sonuclari_goster(self):
        """Sağ paneldeki sonuçları (Excel formüllerinin güncel değerleri) yazar."""
        for s, etiket in self.sonuc_etiketleri:
            if s.get("tur") in ("anova_ozet", "matris_karar_ozet", "anova_detay", "ozel"):
                continue   # ekranın kendisi doldurur (matris ekranı)
            if s.get("tur") == "karar_ozet":
                # birçok "UYGUN / UYGUN DEĞİL" hücresini tek satırda özetler
                hucreler = [h for a in s["araliklar"] for h in aralik_hucreleri(a)]
                kotu = [h for h in hucreler if "DEĞİL" in str(self.belge.deger(s["sayfa"], h) or "").upper()]
                if kotu:
                    etiket.setText("%d / %d uygun değil" % (len(kotu), len(hucreler)))
                    etiket.setToolTip("Uygun olmayan hücreler: " + ", ".join(kotu))
                else:
                    etiket.setText("%d / %d uygun" % (len(hucreler), len(hucreler)))
                    etiket.setToolTip("")
                etiket.setObjectName("kararDegil" if kotu else "kararUygun")
                etiket.style().unpolish(etiket)
                etiket.style().polish(etiket)
                continue
            v = self.belge.deger(s["sayfa"], s["hucre"])
            if s.get("yuzde") and isinstance(v, (int, float)):
                v = v * s.get("carpan", 100)   # Excel'de oran (0,0227) olarak duruyor; % olarak gösterilir
            if s.get("tur") == "karar":
                metin = str(v or "–")
                kotu = "DEĞİL" in metin.upper()
                etiket.setText(metin if v else "Henüz hesaplanmadı")
                etiket.setObjectName("kararYok" if not v else "kararDegil" if kotu else "kararUygun")
                etiket.style().unpolish(etiket)
                etiket.style().polish(etiket)
            else:
                t = sayi_yazisi(v, s.get("ondalik", 3), sade=False) if v is not None else "–"
                if s.get("yuzde") and v is not None:
                    t = "%" + t
                etiket.setText(t + ("  " + s["birim"] if s.get("birim") and v is not None else ""))
                # yazının tamamı sığsın: genişliği yazının gerçek uzunluğuna göre ayarla (kesilmesin)
                etiket.ensurePolished()
                etiket.setMinimumWidth(etiket.fontMetrics().horizontalAdvance(etiket.text()) + 6)


    # ---- metot sayfasının kullandığı ortak işler ---------------------------
    def onizleme_girisleri(self):
        """Formülleri canlı hesaplamak için ekrandaki geçerli değerler."""
        return self.girisler()

    # ---- canlı Excel'de elle değiştirilen hücreler (metot_sayfasi._canli_elle) ----
    CANLI_KORU = ()              # yukle() baştan kurar ama bunlar dosyanın son haline ait; aynen kalmalı

    def canli_hucreler(self):
        """Bu ekranın Excel'e yazdığı hücreler, tarihler Excel'deki gibi gün sayısı"""
        g = self.onizleme_girisleri() if self.hatali else self.girisler()
        return {k: excel_tarihine(v) if isinstance(v, dt.date) else (None if v == "" else v) for k, v in g.items()}

    def sayi_sutunlari(self):
        return ()

    def sayi_hucresi(self, hucre):
        """Yazı kabul etmeyen hücre mi"""
        m = re.match(r"([A-Z]+)(\d+)$", hucre)
        return m.group(1) in self.sayi_sutunlari() and int(m.group(2)) >= self.tanim.get("ilk_satir", 1)

    def canli_sakla(self):
        return {a: getattr(self, a) for a in self.CANLI_KORU}

    def canli_yerine_koy(self, durum):
        for a, v in durum.items():
            if a in self.CANLI_KORU:
                setattr(self, a, v)

    def canli_engel(self, _durum):
        """Değişiklik alınamıyorsa nedeni"""
        return None

    def canli_degisti(self):
        self.degisti.emit()

    def temizle(self):
        """Yeni çalışma: ölçümleri boşaltır (cihaz değerleri gibi kalıcı bilgiler durur)."""

    # ---- adımın durumu (sol menü ve Özet ekranı kullanır) ------------------
    def durum(self):
        """(durum, açıklama) — durum: 'uygun' | 'degil' | 'eksik' | 'bos'"""
        return "bos", "Henüz veri girilmedi"

    def _karar_durumu(self):
        """Paneldeki UYGUN / UYGUN DEĞİL hücresine göre durum."""
        s = next((x for x in self.tanim.get("sonuclar", []) if x.get("tur") == "karar"), None)
        v = str(self.belge.deger(s["sayfa"], s["hucre"]) or "") if s else ""
        if not v:
            return "bos", "Henüz hesaplanmadı"
        return ("degil", "UYGUN DEĞİL") if "DEĞİL" in v.upper() else ("uygun", "UYGUN")

    def ana_sonuc(self):
        """Özet ekranında gösterilecek en önemli sonuç: (ad, değer) ya da None"""
        for s, etiket in self.sonuc_etiketleri:
            if s.get("vurgu"):
                return s.get("kisa_ad", s["ad"]), etiket.text()
        return None


# ---------------------------------------------------------------------------
# Ekran
# ---------------------------------------------------------------------------
class VeriEkrani(EkranIskeleti):
    """Tablolu veri giriş ekranı (ör. LOQ tayini)."""

    def __init__(self, tanim, belge, parent=None):
        super().__init__(tanim, belge, parent)
        kok, ekle = self._kok, self.ekle
        self.secim = tanim.get("secim")          # LOQ teyit gibi rastgele seçim bölümü (yoksa None)
        self.bilgiler = tanim.get("bilgiler", [])
        self.giris_sutunlari = [i for i, s in enumerate(tanim["sutunlar"]) if s["tur"] == "giris"]
        self.yazi_sutunlari = [i for i, s in enumerate(tanim["sutunlar"]) if s["tur"] == "yazi"]      # elle yazılan adlar (ör. '1 mL pipet')
        self.personel_sutunu = next((i for i, s in enumerate(tanim["sutunlar"]) if s["tur"] == "personel"), None)
        self.hatali = set()       # sayıya çevrilemeyen hücreler (satır, sütun) ya da ("bilgi", id)
        self.secilenler = None    # seçim bölümünde ana tablonun hangi satırları seçildi (0'dan başlar)
        self.dosyadaki_secim = []
        self.dosyadaki_secim_personel = []
        self.bilgi_alanlari = {}  # bilgi id -> giriş kutusu

        # ---- bilgi kartı ----
        if self.bilgiler:
            ekle(self._bilgi_karti())
            kok.addSpacing(26)

        # ---- ana tablo ----
        b = QLabel(tanim.get("tablo_baslik", "Ölçümler"))
        b.setObjectName("bolumBaslik")
        self.yedek = []                     # tabloya sığmayan ya da çıkarılan kişilere ait ölçümler: [{'x','tarih','kisa'}]
        if self.secim and self.personel_sutunu is not None:              # başlığın sağında "Kişiler" ve "Cihazdan al"
            from .cihaz_penceresi import cihaz_dugmesi, kisiler_dugmesi
            bw = QWidget()
            bs = QHBoxLayout(bw)
            bs.setContentsMargins(0, 0, 0, 0)
            bs.addWidget(b)
            bs.addStretch(1)
            if any(s["tur"] == "tarih" for s in tanim["sutunlar"]):
                sirala = QPushButton("Tarihe göre sırala")
                sirala.setIcon(ikon("liste", RENK["vurgu"]))
                sirala.setObjectName("metinDugme")
                sirala.setCursor(Qt.PointingHandCursor)
                sirala.setToolTip("Ölçümleri eski tarihten yeniye dizer; boş satırlar sona gider")
                sirala.clicked.connect(self.tarihe_gore_sirala)
                bs.addWidget(sirala)
            bs.addWidget(kisiler_dugmesi(self))
            if tanim.get("cihaz"):
                bs.addWidget(cihaz_dugmesi(self, tanim["cihaz"]))
            b = bw
        ekle(b)
        kok.addSpacing(6)
        self.tablo = GirisTablosu()
        tablo_hazirla(self.tablo, tanim["sutunlar"], tanim["son_satir"] - tanim["ilk_satir"] + 1)
        self.tablo.setEditTriggers(QAbstractItemView.AllEditTriggers)
        self.tablo.itemChanged.connect(self._hucre_degisti)
        self.tablo.yaziliyor.connect(self.degisti)
        ekle(self.tablo)
        ipucu = QLabel("Sarı hücrelere yazın. Enter alt satıra geçer; Excel'den kopyaladığınız sütunu Ctrl+V ile yapıştırabilirsiniz.")
        ipucu.setObjectName("ipucu")
        ipucu.setWordWrap(True)
        ekle(ipucu)
        self.bag_notu = QLabel()
        self.bag_notu.setObjectName("ipucu")
        self.bag_notu.setWordWrap(True)
        self.bag_notu.setVisible(False)
        ekle(self.bag_notu)

        # ---- seçim bölümü (LOQ teyit) ----
        if self.secim:
            kok.addSpacing(30)
            ust_w = QWidget()
            ust = QHBoxLayout(ust_w)
            ust.setContentsMargins(0, 0, 0, 0)
            sb = QLabel(self.secim["baslik"])
            sb.setObjectName("bolumBaslik")
            ust.addWidget(sb)
            ust.addStretch(1)
            self.sec_dugme = QPushButton("Rastgele seç")
            self.sec_dugme.setObjectName("ikinciDugme")
            self.sec_dugme.setCursor(Qt.PointingHandCursor)
            self.sec_dugme.clicked.connect(self.rastgele_sec)
            ust.addWidget(self.sec_dugme)
            ekle(ust_w)
            sa = QLabel(self.secim.get("aciklama", ""))
            sa.setObjectName("aciklama")
            sa.setWordWrap(True)
            sa.setObjectName("ipucu")
            ekle(sa)
            self.secim_uyari = QLabel()
            self.secim_uyari.setObjectName("uyariYazi")
            self.secim_uyari.setWordWrap(True)
            self.secim_uyari.setVisible(False)
            ekle(self.secim_uyari)
            kok.addSpacing(6)
            self.secim_tablo = QTableWidget()
            tablo_hazirla(self.secim_tablo, self.secim["sutunlar"], self._secim_satir_sayisi())
            self.secim_tablo.setEditTriggers(QAbstractItemView.NoEditTriggers)
            ekle(self.secim_tablo)

        self._iskeleti_bitir()
        self.yukle()

    # ------------------------------------------------------------------
    # Arayüz parçaları
    # ------------------------------------------------------------------
    def _bilgi_karti(self):
        """Üstteki kart: etiketler bir satırda, kutular altındaki satırda, hepsi aynı hizada."""
        kart = QFrame()
        kart.setObjectName("bilgiKart")
        g = QGridLayout(kart)
        g.setContentsMargins(20, 16, 20, 16)
        g.setHorizontalSpacing(24)
        g.setVerticalSpacing(6)
        for sira, b in enumerate(self.bilgiler):
            et = QLabel(b["ad"] + (" (%s)" % b["birim"] if b.get("birim") else ""))
            et.setObjectName("alanEtiket")
            g.addWidget(et, 0, sira)
            if b["tur"] == "sayi":
                w = QLineEdit()
                w.setObjectName("girisKutu")
                w.setFixedWidth(120)
                w.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
                w.editingFinished.connect(lambda x=b: self._bilgi_degisti(x))
                w.textEdited.connect(lambda _t, x=b: self._bilgi_degisti(x, yaziyor=True))
            elif b["tur"] == "tarih":
                w = QDateEdit()
                w.setCalendarPopup(True)
                w.setDisplayFormat("dd.MM.yyyy")
                w.setFixedWidth(150)
                w.dateChanged.connect(lambda _d, x=b: self._bilgi_degisti(x))
                # işaretliyse üstteki tarih bütün satırlara gider; değilse satır satır seçilir
                self.tarih_hepsi = QCheckBox("Bütün ölçümler aynı tarihte")
                self.tarih_hepsi.setChecked(True)
                self.tarih_hepsi.toggled.connect(self._tarih_hepsi_degisti)
                g.addWidget(self.tarih_hepsi, 2, sira)
            else:  # personel
                w = QComboBox()
                w.setMinimumWidth(220)
                w.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
                w.activated.connect(lambda _i, x=b: self._bilgi_degisti(x))
            w.setFixedHeight(34)
            g.addWidget(w, 1, sira, Qt.AlignLeft if b["tur"] != "personel" else Qt.Alignment())
            self.bilgi_alanlari[b["id"]] = w
        g.setColumnStretch(len(self.bilgiler) - 1, 1)
        return kart

    def _personel_doldur(self, kutu, secili, ilk_yazi=""):
        personel_doldur(kutu, self.ayarlar, secili, ilk_yazi)

    # ------------------------------------------------------------------
    def _formullu(self, hucre):
        """Excel'de formül olan hücreye hiç yazılmaz; değeri bağlı olduğu hücreden gelir."""
        return (self.tanim["sayfa"], hucre) in self.belge.hesap.formuller

    # ---- "=F5" gibi bağlı tarih ve kişi hücreleri ----
    # Bunlar hesap değil, aynı bilgiyi tekrar yazmamak için konmuş bağlardır. Ekrandaki değer bağın gösterdiğiyle aynıysa formül
    # durur; farklıysa (kullanıcı değiştirdi ya da satırlar sıralandı) Kaydet'te o hücreye değerin kendisi yazılır, ekranda da söylenir.
    def _bag(self, hucre):
        """(sütun harfi, ana tablodaki satır sırası) ya da None"""
        m = re.match(r"=\$?([A-Z]+)\$?(\d+)$", self.belge.hesap.formuller.get((self.tanim["sayfa"], hucre), ""))
        r = int(m.group(2)) - self.tanim["ilk_satir"] if m else -1
        return (m.group(1), r) if 0 <= r < self.tablo.rowCount() else None

    def _bag_ayikla(self, out, onizleme=False):
        """Formüllü hücreleri yazılacaklardan çıkarır; değeri bağından farklı olan tarih / kişi hücreleri kalır"""
        tc, sayfa = self._tarih_sutunu(), self.tanim["sayfa"]
        listeler = {}
        if tc is not None:
            listeler[self.tanim["sutunlar"][tc]["sutun"]] = self._satir_tarihleri()
        if self.personel_sutunu is not None:
            listeler[self.tanim["sutunlar"][self.personel_sutunu]["sutun"]] = self._satir_personeli()
        son = {}
        for (s, h), v in out.items():
            if not self._formullu(h):
                son[(s, h)] = v
            elif not onizleme and v is not None:
                b = self._bag(h)
                if b and b[0] in listeler and re.match(r"[A-Z]+", h).group(0) == b[0] and listeler[b[0]][b[1]] != v:
                    son[(s, h)] = v
                    self.belge.paket.cozulebilir.add((sayfa, h))
        return son

    def _bag_notunu_yaz(self):
        if not self.secim:
            return
        g = {**self._tablo_girisleri(sadece_gecerli=False, hatasiz=True), **self._secim_girisleri()}
        h = sorted((h for s, h in g if self._formullu(h)), key=lambda x: (int(re.sub(r"\D", "", x)), x))
        self.bag_notu.setText("Excel'de %s hücresi başka satıra formülle bağlıydı. Tarih ya da kişi artık farklı olduğu için kaydederken "
                              "oraya formül yerine değerin kendisi yazılacak." % ", ".join(h) if h else "")
        self.bag_notu.setVisible(bool(h))

    def _hucre(self, satir_no, sutun, bolum=None):
        bolum = bolum or self.tanim
        return "%s%d" % (sutun["sutun"], bolum["ilk_satir"] + satir_no + sutun.get("satir_farki", 0))

    def yukle(self):
        """Excel'deki mevcut değerleri ekrana doldurur."""
        self._yukleniyor = True
        self._ilk = {}       # (satır, sütun) ya da bilgi id -> (ekrandaki yazı, dosyadaki tam değer)
        sayfa = self.tanim["sayfa"]
        for r in range(self.tablo.rowCount()):
            for c, s in enumerate(self.tanim["sutunlar"]):
                v = self.belge.deger(sayfa, self._hucre(r, s))
                if s["tur"] == "personel":
                    kutu = KisaltmaKutusu()
                    kutu.setObjectName("hucreSecim")
                    self._personel_doldur(kutu, v)
                    kutu.activated.connect(lambda _i: self._personel_degisti())
                    self.tablo.setCellWidget(r, c, kutu)
                    continue
                if s["tur"] == "tarih":
                    t = TarihHucresi(excel_tarihinden(v))
                    t.dateChanged.connect(lambda _d: self._satir_tarihi_degisti())
                    if self._formullu(self._hucre(r, s)):
                        t.setToolTip("Excel'de üst satıra bağlı (=%s); üstteki değişince bu da değişir. Buraya farklı bir tarih de yazabilirsiniz."
                                     % self.belge.hesap.formuller[(sayfa, self._hucre(r, s))].lstrip("="))
                    self.tablo.setCellWidget(r, c, t)
                    continue
                if s["baslik"] == "No":
                    metin = sayi_yazisi(v, 0)
                elif s["tur"] == "yazi":
                    metin = str(v if v is not None else "").strip()
                    self._ilk[(r, c)] = (metin, v)
                elif s["tur"] == "hesap":
                    metin = sayi_yazisi(carp(v, s), s.get("ondalik", 1), sade=False)   # % geri kazanım tek ondalık: 52,0
                else:
                    metin = sayi_yazisi(v, s.get("ondalik", GIRIS_ONDALIK)).strip()
                if s["tur"] == "giris":
                    self._ilk[(r, c)] = (metin, v)
                self.tablo.setItem(r, c, hucre_ogesi(metin, s["tur"], sola=s["baslik"] == "No" or s.get("sola", False)))
        # bilgi kartı
        for b in self.bilgiler:
            w = self.bilgi_alanlari[b["id"]]
            if b["tur"] == "sayi":
                v = self.belge.deger(sayfa, aralik_hucreleri(b["hucreler"][0])[0])
                w.setText(sayi_yazisi(v, GIRIS_ONDALIK))
                self._ilk[b["id"]] = (w.text(), v)
                w.setProperty("hatali", False)
            elif b["tur"] == "tarih":
                tarihler = self._satir_tarihleri()
                hepsi_ayni = len(set(tarihler)) <= 1
                tarih_yaz(w, tarihler[0] if tarihler else dt.date.today())
                self.tarih_hepsi.setChecked(hepsi_ayni)
                self._tarih_kilitleri(hepsi_ayni)
            else:
                self._ust_personeli_guncelle()
        self.hatali.clear()
        if self.secim:
            self._secim_yukle()
            self.yedek = self._yedek_yukle()
        self._son_tarihler = self._satir_tarihleri()
        self._yukleniyor = False
        self.sonuclari_yenile()
        if self.giris_sutunlari:
            self.tablo.setCurrentCell(0, self.giris_sutunlari[0])

    # ------------------------------------------------------------------
    # Bilgi kartı ve personel
    # ------------------------------------------------------------------
    def _ust_personeli_guncelle(self):
        """Üstteki 'Analizi yapan': bütün satırlar aynı kişiyse onu, değilse 'Birden fazla kişi' gösterir."""
        w = self.bilgi_alanlari.get("personel")
        if w is None:
            return
        kisiler = set(x for x in self._satir_personeli() if x)
        if len(kisiler) == 1:
            self._personel_doldur(w, kisiler.pop(), "Seçin")
        else:
            self._personel_doldur(w, None, "Birden fazla kişi" if kisiler else "Seçin")

    def _bilgi_degisti(self, b, yaziyor=False):
        if self._yukleniyor:
            return
        w = self.bilgi_alanlari[b["id"]]
        if b["tur"] == "sayi":
            try:
                sayi = sayi_oku(w.text())
                self.hatali.discard(("bilgi", b["id"]))
                w.setProperty("hatali", False)
                if not yaziyor and sayi is not None:
                    w.setText(sayi_yazisi(sayi, GIRIS_ONDALIK))
            except ValueError:
                self.hatali.add(("bilgi", b["id"]))
                w.setProperty("hatali", True)
            w.style().unpolish(w)
            w.style().polish(w)
        elif b["tur"] == "tarih":
            if self.tarih_hepsi.isChecked():
                self._tarihleri_esitle()
        elif b["tur"] == "personel":
            kisa = w.currentData()
            if kisa and self.personel_sutunu is not None:   # bütün satırlara uygula
                for r in range(self.tablo.rowCount()):
                    k = self.tablo.cellWidget(r, self.personel_sutunu)
                    if k.findData(kisa) < 0:
                        k.addItem(w.currentText(), kisa)
                    k.setCurrentIndex(k.findData(kisa))
            if self.secim:
                self._secim_ciz()
        QTimer.singleShot(60, self.sonuclari_yenile)
        self.degisti.emit()

    # ---- tarih -----------------------------------------------------------
    def _tarih_sutunu(self):
        return next((i for i, s in enumerate(self.tanim["sutunlar"]) if s["tur"] == "tarih"), None)

    def _satir_tarihleri(self):
        c = self._tarih_sutunu()
        if c is None:
            return []
        return [tarih_oku(self.tablo.cellWidget(r, c)) for r in range(self.tablo.rowCount())
                if self.tablo.cellWidget(r, c) is not None]

    def _tarih_kilitleri(self, hepsi_ayni):
        """Hepsi aynıysa satırlardaki tarihler kilitli (üstten değişir); değilse üstteki kilitli."""
        c = self._tarih_sutunu()
        if c is not None:
            for r in range(self.tablo.rowCount()):
                self.tablo.cellWidget(r, c).setEnabled(not hepsi_ayni)
        if "tarih" in self.bilgi_alanlari:
            self.bilgi_alanlari["tarih"].setEnabled(hepsi_ayni)

    def _tarihleri_esitle(self):
        c = self._tarih_sutunu()
        if c is None:
            return
        d = tarih_oku(self.bilgi_alanlari["tarih"])
        eski = self._yukleniyor
        self._yukleniyor = True
        for r in range(self.tablo.rowCount()):
            tarih_yaz(self.tablo.cellWidget(r, c), d)
        self._son_tarihler = self._satir_tarihleri()
        self._yukleniyor = eski

    def _tarih_hepsi_degisti(self, isaretli):
        if self._yukleniyor:
            return
        if isaretli:
            self._tarihleri_esitle()
        self._tarih_kilitleri(isaretli)
        if self.secim:
            self._secim_ciz()
        self.degisti.emit()

    def _satir_tarihi_degisti(self):
        if self._yukleniyor:
            return
        # Excel'deki gibi: üst satırın tarihi değişince ona bağlı (=F5) ve aynı tarihte duran alt satırlar da değişir
        eski, yeni, c = self._son_tarihler, self._satir_tarihleri(), self._tarih_sutunu()
        self._yukleniyor = True
        for r, d in enumerate(yeni):
            hucre = lambda i: self._hucre(i, self.tanim["sutunlar"][c])      # noqa: E731
            if r < len(eski) and d != eski[r] and not self._formullu(hucre(r)):
                for j in range(r + 1, len(yeni)):
                    if (self._bag(hucre(j)) or (0, None))[1] != j - 1 or eski[j] != eski[r]:
                        break
                    tarih_yaz(self.tablo.cellWidget(j, c), d)
        self._yukleniyor = False
        self._son_tarihler = self._satir_tarihleri()
        if self.secim:
            self._secim_ciz()
        QTimer.singleShot(60, self.sonuclari_yenile)
        self.degisti.emit()

    def _personel_degisti(self):
        """Tablodan bir satırın personeli değişti."""
        if self._yukleniyor:
            return
        self._ust_personeli_guncelle()
        if self.secim:
            self._secim_ciz()
        self.degisti.emit()

    def _satir_personeli(self):
        if self.personel_sutunu is None:
            return []
        out = []
        for r in range(self.tablo.rowCount()):
            k = self.tablo.cellWidget(r, self.personel_sutunu)
            out.append((k.currentData() or "") if k else "")
        return out

    # ------------------------------------------------------------------
    # Seçim bölümü (LOQ teyit)
    # ------------------------------------------------------------------
    def _ana_degerler(self):
        """Ana tablodaki kaynak sütunun değerleri (sayı değilse None)."""
        c = next(i for i, s in enumerate(self.tanim["sutunlar"]) if s.get("sutun") == self.secim["kaynak_sutun"])
        out = []
        for r in range(self.tablo.rowCount()):
            try:
                out.append(self._tam_deger((r, c), self.tablo.item(r, c).text()))
            except ValueError:
                out.append(None)
        return out

    def _secim_satir_sayisi(self):
        return self.secim["son_satir"] - self.secim["ilk_satir"] + 1

    def _secim_tarih_sutunu(self):
        return next((s["sutun"] for s in self.secim["sutunlar"] if s.get("tur") == "secim_tarih"), None)

    def _secim_personel_sutunu(self):
        return next((s["sutun"] for s in self.secim["sutunlar"] if s.get("tur") == "secim_personel"), None)

    def _secim_yukle(self):
        """Dosyadaki teyit değerlerini okur ve hangi satırlardan seçildiğini bulur."""
        sayfa, sec = self.tanim["sayfa"], self.secim
        n = self._secim_satir_sayisi()
        psut = self._secim_personel_sutunu()
        self.dosyadaki_secim = [self.belge.deger(sayfa, "%s%d" % (sec["hedef_sutun"], sec["ilk_satir"] + i))
                                for i in range(n)]
        self.dosyadaki_secim_personel = [self.belge.deger(sayfa, "%s%d" % (psut, sec["ilk_satir"] + i)) if psut else None
                                         for i in range(n)]
        tsut = self._secim_tarih_sutunu()
        self.dosyadaki_secim_tarih = [excel_tarihinden(self.belge.deger(sayfa, "%s%d" % (tsut, sec["ilk_satir"] + i)))
                                      if tsut else None for i in range(n)]
        ana = self._ana_degerler()

        def tutuyor(k, v):
            return ana[k] is not None and v is not None and abs(ana[k] - v) < 1e-9

        # 1) Son kayıtta seçilen satırlar metodun ayarlarında saklı; değerler hâlâ tutuyorsa onu kullan
        #    (aynı değer iki satırda olabildiği için sadece değere bakmak yanlış satırı gösterebilir)
        sakli = (getattr(self.belge.metot, "veri", {}).get("secimler") or {}).get(self.tanim.get("id"))
        if (sakli and len(sakli) == n and all(0 <= k < len(ana) for k in sakli)
                and all(tutuyor(k, v) for k, v in zip(sakli, self.dosyadaki_secim))):
            self.secilenler = list(sakli)
            self._secim_ciz()
            return
        # 2) Yoksa değerleri yukarıdaki satırlarla eşleştirmeye çalış
        kalan, eslesen = list(range(len(ana))), []
        per, tar = self._satir_personeli(), self._satir_tarihleri()
        for i, v in enumerate(self.dosyadaki_secim):
            # aynı değer birkaç satırda olabilir: önce kişisi ve tarihi de tutan satır
            uyan = lambda k: (bool(per) and per[k] == str(self.dosyadaki_secim_personel[i] or "").strip()) + (bool(tar) and tar[k] == self.dosyadaki_secim_tarih[i])     # noqa: E731
            j = max((k for k in kalan if tutuyor(k, v)), key=uyan, default=None)
            if j is None:
                eslesen = None
                break
            eslesen.append(j)
            kalan.remove(j)
        self.secilenler = eslesen
        self._secim_ciz()

    def rastgele_sec(self):
        """Ana tablodan rastgele, birbirinden farklı satırlar seçer (ör. 10 içinden 5)."""
        n = self._secim_satir_sayisi()
        dolu = [i for i, v in enumerate(self._ana_degerler()) if v is not None]     # boş satır seçilmesin
        if len(dolu) < n:
            self.secim_uyari.setText("Seçim için en az %d ölçüm girilmeli, şu an %d tane var." % (n, len(dolu)))
            self.secim_uyari.setVisible(True)
            return
        # birkaç denemeden, en çok kişinin ölçümünü içereni alınır: herkesten en az bir ölçüm olsun
        per, secim, en = self._satir_personeli(), None, -1
        hedef = min(n, len({per[i] for i in dolu if per[i]})) if per else 0
        for baglara_uy in (True, False):         # önce Excel'deki bağlara uyan seçim; herkes sığmazsa bağlara bakmadan
            for _ in range(60):
                s = self._bagli_secim(dolu, baglara_uy)
                if s is None or en >= hedef:
                    break
                k = len({per[i] for i in s if per and per[i]})
                if k > en:
                    secim, en = s, k
        if secim is None:
            self.secim_uyari.setText("Excel'de bir teyit satırı formülle yukarıdaki bir ölçüme bağlı ve o satır boş. Önce onu doldurun.")
            self.secim_uyari.setVisible(True)
            return
        self.secilenler = secim
        self.sonuclari_yenile()
        self.degisti.emit()

    # ---- cihazdan alma (cihaz_penceresi.py) ----
    def olcum_kayitlari(self):
        """Ana tablonun satırları: [{'x','tarih','kisa'}]"""
        per, tar = self._satir_personeli(), self._satir_tarihleri()
        return [{"x": v, "kisa": per[r] if per else None, "tarih": tar[r] if tar else None} for r, v in enumerate(self._ana_degerler())]

    def baglar(self):
        """Excel'de formülle bağlı ana satırlar: [(satır, satır, kişi de aynı mı)]. Tarihi üstünden gelenler (=F5) ve
        teyitte değeri bir satırdan, tarihi ya da kişisi başka satırdan alınanlar (=D10, =F11, =G11)."""
        out, tc, sec = [], self._tarih_sutunu(), self.secim
        for r in range(self.tablo.rowCount()):
            b = self._bag(self._hucre(r, self.tanim["sutunlar"][tc])) if tc is not None else None
            if b:
                out.append((r, b[1], False))
        for r in range(sec["ilk_satir"], sec["son_satir"] + 1) if sec else ():
            d = self._bag("%s%d" % (sec["hedef_sutun"], r))
            for c in (self._secim_tarih_sutunu(), self._secim_personel_sutunu()):
                b = self._bag("%s%d" % (c, r)) if c and d else None
                if b and b[1] != d[1]:
                    out.append((d[1], b[1], True))
        return sorted(set(out))

    def olcumleri_yaz(self, kayitlar):
        """Satırları verilen kayıtlarla doldurur (None: boş satır)"""
        c = next(i for i, s in enumerate(self.tanim["sutunlar"]) if s.get("sutun") == self.secim["kaynak_sutun"])
        tc = self._tarih_sutunu()
        tarihler = {k["tarih"] for k in kayitlar if k}
        self._yukleniyor = True
        if tc is not None:
            self.tarih_hepsi.setChecked(len(tarihler) == 1)
        self.secilenler, self.dosyadaki_secim = None, [None] * self._secim_satir_sayisi()     # eski teyit seçimi başka satırları gösterirdi
        for r, k in enumerate(kayitlar):
            self.tablo.item(r, c).setText(sayi_yazisi(k["x"], GIRIS_ONDALIK).strip() if k else "")
            self.hatali.discard((r, c))
            self._ilk[(r, c)] = (self.tablo.item(r, c).text(), k["x"] if k else None)
            if tc is not None:
                ust = tarih_oku(self.tablo.cellWidget(r - 1, tc)) if r and self._formullu(self._hucre(r, self.tanim["sutunlar"][tc])) else dt.date.today()
                tarih_yaz(self.tablo.cellWidget(r, tc), k["tarih"] if k and k["tarih"] else ust)
            if self.personel_sutunu is not None:
                self._personel_doldur(self.tablo.cellWidget(r, self.personel_sutunu), k["kisa"] if k else None)
        if tc is not None:
            if len(tarihler) == 1 and None not in tarihler:
                tarih_yaz(self.bilgi_alanlari["tarih"], next(iter(tarihler)))
            self._tarih_kilitleri(self.tarih_hepsi.isChecked())
        self._son_tarihler = self._satir_tarihleri()
        self._yukleniyor = False
        self._ust_personeli_guncelle()
        self._secim_ciz()
        self.sonuclari_yenile()
        if sum(k is not None for k in kayitlar) >= self._secim_satir_sayisi():
            self.rastgele_sec()
        self.degisti.emit()

    def tarihe_gore_sirala(self):
        from cekirdek.cihaz import sira_anahtari
        hepsi = self.olcum_kayitlari()
        dolu = sorted((x for x in hepsi if x["x"] is not None), key=lambda x: sira_anahtari((x["tarih"], x["kisa"])))
        yeni = dolu + [None] * (len(hepsi) - len(dolu))
        if self.hatali or not dolu or all((a or {"x": None})["x"] == b["x"] and (a is None or a == b) for a, b in zip(yeni, hepsi)):
            return                                          # zaten sıralı (ya da önce kırmızı hücre düzeltilmeli)
        self.olcumleri_yaz(yeni)

    def yedek_sakla(self):
        """Kaydet'te metodun ayarlarına yazılır: tabloda olmayan ölçümler ve o andaki tablo"""
        return {"ekran": [self._kayit(x) for x in self.olcum_kayitlari() if x["x"] is not None], "yedek": [self._kayit(x) for x in self.yedek]}

    @staticmethod
    def _kayit(x):
        return [x["x"], x["tarih"].isoformat() if x["tarih"] else None, x["kisa"]]

    def _yedek_yukle(self):
        s = (getattr(self.belge.metot, "veri", {}).get("loq_yedek") or {}).get(self.tanim.get("id"))
        if not s:
            return []
        yedek = list(s["yedek"])
        ekran = [self._kayit(x) for x in self.olcum_kayitlari() if x["x"] is not None]
        if ekran != s["ekran"]:                 # Excel başka yerde değişmiş: tabloya girmiş olanlar yedekte ikinci kez durmasın
            for x in ekran:
                if x in yedek:
                    yedek.remove(x)
        return [{"x": v, "tarih": dt.date.fromisoformat(t) if t else None, "kisa": k} for v, t, k in yedek]

    def _bagli_secim(self, dolu, baglara_uy=True):
        """Rastgele seçim. Teyit satırında okunan değer '=D10' ise hep o ölçüm. baglara_uy: tarih ya da kişi formüllüyse
        o tarihteki / o kişinin ölçümlerinden biri seçilir."""
        n, sec, sayfa = self._secim_satir_sayisi(), self.secim, self.tanim["sayfa"]
        psut, tsut = self._secim_personel_sutunu(), self._secim_tarih_sutunu()
        per, tar, aday, bagli = self._satir_personeli(), self._satir_tarihleri(), [], False
        for i in range(n):
            r = sec["ilk_satir"] + i
            f = self.belge.hesap.formuller.get((sayfa, "%s%d" % (sec["hedef_sutun"], r)))
            x = list(dolu)
            if f:
                m = re.match(r"=\$?%s\$?(\d+)$" % sec["kaynak_sutun"], f)
                x = [k for k in x if m and k == int(m.group(1)) - self.tanim["ilk_satir"]]
            tb, pb = self._bag("%s%d" % (tsut, r)), self._bag("%s%d" % (psut, r))
            if tb and tar and baglara_uy:
                x, f = [k for k in x if tar[k] == tar[tb[1]]], True
            if pb and per and baglara_uy:
                x, f = [k for k in x if per[k] == per[pb[1]]], True
            random.shuffle(x)
            aday.append(x)
            bagli = bagli or bool(f)
        if not bagli:
            return sorted(random.sample(dolu, n))
        out = [None] * n

        def yerlestir(kalan):
            if not kalan:
                return True
            i = min(kalan, key=lambda j: sum(k not in out for k in aday[j]))      # en az seçeneği olan satırdan başla
            for k in aday[i]:
                if k not in out:
                    out[i] = k
                    if yerlestir([j for j in kalan if j != i]):
                        return True
                    out[i] = None
            return False
        return out if yerlestir(list(range(n))) else None

    def _secim_ciz(self):
        sec, sayfa = self.secim, self.tanim["sayfa"]
        ana, per, tar = self._ana_degerler(), self._satir_personeli(), self._satir_tarihleri()
        for r in range(self.secim_tablo.rowCount()):
            for c, s in enumerate(sec["sutunlar"]):
                tur = s.get("tur")
                if tur == "kaynak":
                    metin = "%d. ölçüm" % (self.secilenler[r] + 1) if self.secilenler else "–"
                elif tur == "secim":
                    metin = sayi_yazisi(ana[self.secilenler[r]] if self.secilenler else self.dosyadaki_secim[r], GIRIS_ONDALIK)
                elif tur == "secim_tarih":
                    d = tar[self.secilenler[r]] if self.secilenler and tar else self.dosyadaki_secim_tarih[r]
                    metin = d.strftime("%d.%m.%Y") if d else ""
                elif tur == "secim_personel":
                    metin = (per[self.secilenler[r]] if self.secilenler and per
                             else self.dosyadaki_secim_personel[r]) or ""
                elif s["baslik"] == "No":
                    metin = sayi_yazisi(self.belge.deger(sayfa, self._hucre(r, s, sec)), 0)
                else:
                    metin = sayi_yazisi(carp(self.belge.deger(sayfa, self._hucre(r, s, sec)), s), 1, sade=False)
                sola = tur in ("kaynak", "secim_personel", "secim_tarih") or s["baslik"] == "No"
                self.secim_tablo.setItem(r, c, hucre_ogesi(metin, "secim" if tur == "secim" else "salt", sola=sola))
        if self.secilenler:
            self.secim_uyari.setVisible(False)
            self.sec_dugme.setText("Başka %d seç" % self.secim_tablo.rowCount())
        else:
            self.secim_uyari.setText("Bu değerler yukarıdaki ölçümlerden seçilmemiş. "
                                     "Seçmek için Rastgele seç düğmesine basın.")
            self.secim_uyari.setVisible(True)
            self.sec_dugme.setText("Rastgele seç")

    def _secim_girisleri(self, sadece_gecerli=False):
        """Seçim bölümünün yazılacak hücreleri: okunan değer + analizi yapan"""
        if not self.secim:
            return {}
        sec, sayfa = self.secim, self.tanim["sayfa"]
        ana, per, tar = self._ana_degerler(), self._satir_personeli(), self._satir_tarihleri()
        psut, tsut = self._secim_personel_sutunu(), self._secim_tarih_sutunu()
        out = {}
        for i in range(self._secim_satir_sayisi()):
            satir = sec["ilk_satir"] + i
            v = ana[self.secilenler[i]] if self.secilenler else self.dosyadaki_secim[i]
            if not (sadece_gecerli and v is None and self.secilenler):
                out[(sayfa, "%s%d" % (sec["hedef_sutun"], satir))] = v
            if psut and self.secilenler and per:
                out[(sayfa, "%s%d" % (psut, satir))] = per[self.secilenler[i]] or None
            if tsut and self.secilenler and tar:
                d = tar[self.secilenler[i]]
                out[(sayfa, "%s%d" % (tsut, satir))] = excel_tarihine(d) if sadece_gecerli else d
        return self._bag_ayikla(out, sadece_gecerli)

    # ------------------------------------------------------------------
    # Girişleri toplama
    # ------------------------------------------------------------------
    def _bilgi_girisleri(self, onizleme=False):
        out = {}
        sayfa = self.tanim["sayfa"]
        for b in self.bilgiler:
            w = self.bilgi_alanlari[b["id"]]
            if b["tur"] == "sayi":
                if ("bilgi", b["id"]) in self.hatali:
                    continue
                deger = self._tam_deger(b["id"], w.text())
            elif b["tur"] == "tarih" and b.get("hucreler"):
                d = tarih_oku(w)
                deger = excel_tarihine(d) if onizleme else d
            else:
                continue   # tarih ve personel satır satır yazılır
            for aralik in b["hucreler"]:
                for h in aralik_hucreleri(aralik):
                    if not self._formullu(h):
                        out[(sayfa, h)] = deger
        return out

    def _tam_deger(self, anahtar, yazi):
        """Dokunulmayan hücre dosyadaki tam değeriyle kalır (ekranda yuvarlanmış görünse bile)."""
        eski = self._ilk.get(anahtar)
        return eski[1] if eski and eski[0] == yazi else sayi_oku(yazi)

    def onizleme_girisleri(self):
        return self.gecerli_girisler()

    def temizle(self):
        if self.tanim.get("kalici"):
            return
        for r in range(self.tablo.rowCount()):
            for c in self.giris_sutunlari:
                if not self.tanim["sutunlar"][c].get("kalici"):
                    self.tablo.item(r, c).setText("")
        self.yedek = []
        if self.secim:
            self.secilenler = None
            self.dosyadaki_secim = [None] * self._secim_satir_sayisi()
            self._secim_ciz()

    def _tablo_girisleri(self, sadece_gecerli=False, hatasiz=False):
        out = {}
        sayfa = self.tanim["sayfa"]
        per = self._satir_personeli()
        tc = self._tarih_sutunu()
        for r in range(self.tablo.rowCount()):
            for c in self.giris_sutunlari:
                if (sadece_gecerli or hatasiz) and (r, c) in self.hatali:
                    continue
                out[(sayfa, self._hucre(r, self.tanim["sutunlar"][c]))] = self._tam_deger(
                    (r, c), self.tablo.item(r, c).text())
                k = self.tanim["sutunlar"][c].get("kopya")        # aynı değerin formülsüz durduğu ikinci yer (KAL. BEL. C19:C26)
                if k:
                    out[(sayfa, self._hucre(r, k))] = out[(sayfa, self._hucre(r, self.tanim["sutunlar"][c]))]
            for c in self.yazi_sutunlari:
                yazi = self.tablo.item(r, c).text().strip()
                ilk = self._ilk[(r, c)]
                out[(sayfa, self._hucre(r, self.tanim["sutunlar"][c]))] = ilk[1] if yazi == ilk[0] else yazi or None
            if self.personel_sutunu is not None:
                s = self.tanim["sutunlar"][self.personel_sutunu]
                out[(sayfa, self._hucre(r, s))] = per[r] or None
            if tc is not None:
                d = tarih_oku(self.tablo.cellWidget(r, tc))
                if per and not per[r] and not any(self.tablo.item(r, c).text().strip() for c in self.giris_sutunlari):
                    d = None                                              # ölçümü de kişisi de olmayan satırda tarih kalmasın
                out[(sayfa, self._hucre(r, self.tanim["sutunlar"][tc]))] = excel_tarihine(d) if sadece_gecerli and d else d
        return self._bag_ayikla(out, sadece_gecerli)

    def girisler(self):
        """Kaydedilecek tüm değerler: {(sayfa, hücre): değer}."""
        out = self._bilgi_girisleri()
        out.update(self._tablo_girisleri())
        out.update(self._secim_girisleri())
        return out

    CANLI_KORU = ("yedek", "secilenler")      # teyit seçimi satır numarasıyla durur; ölçüm değişince teyit de değişsin

    def sayi_sutunlari(self):
        return {s["sutun"] for s in self.tanim["sutunlar"] if s["tur"] == "giris"}

    def sayi_hucresi(self, hucre):
        return super().sayi_hucresi(hucre) or any(hucre in aralik_hucreleri(a) for b in self.bilgiler if b["tur"] == "sayi" for a in b["hucreler"])

    def canli_yerine_koy(self, durum):
        super().canli_yerine_koy(durum)
        if self.secim:
            self._secim_ciz()

    def gecerli_girisler(self):
        """Canlı hesap için: sadece geçerli değerler (hatalı hücreler atlanır, tarih gün sayısı olarak)."""
        out = self._bilgi_girisleri(onizleme=True)
        out.update(self._tablo_girisleri(sadece_gecerli=True))
        out.update(self._secim_girisleri(sadece_gecerli=True))
        return out

    def durum(self):
        if self.hatali:
            return "degil", "Sayı olmayan hücre var"
        dolu = top = 0
        for r in range(self.tablo.rowCount()):
            for c in self.giris_sutunlari:
                top += 1
                dolu += bool(self.tablo.item(r, c) and self.tablo.item(r, c).text().strip())
        if not dolu:
            return "bos", "Henüz veri girilmedi"
        if dolu < top:
            return "eksik", "%d / %d değer girildi" % (dolu, top)
        if self.secim and not self.secilenler and any(v is None for v in self.dosyadaki_secim):
            return "eksik", "%s için ölçüm seçilmedi" % self.secim["baslik"]
        return "uygun", "%d değer girildi" % top

    # ------------------------------------------------------------------
    def _hucre_degisti(self, it):
        if not self._yukleniyor and it.column() in self.yazi_sutunlari:
            self.degisti.emit()
            return
        if self._yukleniyor or it.column() not in self.giris_sutunlari:
            return
        anahtar = (it.row(), it.column())
        try:
            sayi = sayi_oku(it.text())
            self.hatali.discard(anahtar)
            it.setData(Qt.BackgroundRole, None)
            it.setToolTip("")
            self._yukleniyor = True
            it.setText(sayi_yazisi(sayi, GIRIS_ONDALIK))   # 10,40 -> 10,4 (sade gösterim)
            self._yukleniyor = False
        except ValueError:
            self.hatali.add(anahtar)
            it.setBackground(QBrush(QColor(RENK["hata_acik"])))
            it.setToolTip("Sayı değil. Örnek: 10,4")
        QTimer.singleShot(60, self.sonuclari_yenile)   # kısa bekleyip hesapla (akıcı olsun)
        self.degisti.emit()

    def _sonuclari_goster(self):
        super()._sonuclari_goster()
        if self.secim and not any(v is not None for v in self._ana_degerler()):   # ölçüm yokken anlamsız 0,0000 görünmesin
            for s, etiket in self.sonuc_etiketleri:
                if not s.get("tur"):
                    etiket.setText("–")

    def sonuclari_yenile(self):
        """Girilen değerlerle formülleri yeniden hesaplar; hesaplanan sütunları ve sağ paneli günceller."""
        self.belge.onizle(self.gecerli_girisler())
        self._yukleniyor = True
        for c, s in enumerate(self.tanim["sutunlar"]):
            if s["tur"] == "hesap":
                for r in range(self.tablo.rowCount()):
                    v = self.belge.deger(self.tanim["sayfa"], self._hucre(r, s))
                    if self.giris_sutunlari and not any(self.tablo.item(r, g).text().strip() for g in self.giris_sutunlari):
                        v = None                  # ölçüm girilmeden %0,0 görünmesin
                    self.tablo.item(r, c).setText(sayi_yazisi(carp(v, s), s.get("ondalik", 1), sade=False))
        self._yukleniyor = False
        self._bag_notunu_yaz()
        if self.secim:
            self._secim_ciz()
        self._sonuclari_goster()
