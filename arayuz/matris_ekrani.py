# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# MATRİS EKRANI  (derişim x analist x tekrar tablosu — ör. TA1 tekrarlanabilirlik)
# JSON'da "tur": "matris" olan ekranlar bununla açılır.
#   - bilgi kartı: analiz tarihi + analistler (her derişimde aynı sıra)
#   - ölçüm tablosu: iki katlı başlık (üstte derişim, altta analist kısaltması)
#   - istatistik tablosu: Excel'in hesapladığı ortalama, SD, %RSD, Grubbs, Horrat... aynı sütun hizasında
#   - sağda sonuçlar paneli (ortak iskelet)
# Excel'den kopyalanan bloğu Ctrl+V ile tabloya yapıştırmak mümkündür.
# ---------------------------------------------------------------------------
import re

from PySide6.QtCore import Qt, QTimer, QRect
from PySide6.QtGui import QColor, QBrush, QFont, QPainter, QPen, QKeySequence, QGuiApplication
from PySide6.QtWidgets import (QLabel, QFrame, QGridLayout, QComboBox, QDateEdit, QHeaderView,
                               QTableWidgetItem, QAbstractItemView, QSizePolicy, QStylePainter,
                               QStyleOptionComboBox, QStyle)

from .stil import RENK
from .veri_ekrani import (EkranIskeleti, GirisTablosu, sayi_yazisi, sayi_oku, personel_doldur,
                          excel_tarihinden, excel_tarihine, tarih_yaz, tarih_oku, hucre_ogesi,
                          SATIR_YUKSEKLIGI)

ETIKET_GENISLIGI = 112     # soldaki satır adı sütunu (iki tabloda da aynı, sütunlar alt alta hizalı)
UST_KAT = 26               # başlığın üst katı (derişim adı)
ALT_KAT = 32               # başlığın alt katı (analist kısaltması)
IST_SATIR = 42             # istatistik satırları iki katlı (ad + sınır), biraz daha yüksek


# ---------------------------------------------------------------------------
# Yardımcı parçalar
# ---------------------------------------------------------------------------
class AdKutusu(QComboBox):
    """Personel seçimi: dar yerde ad sığmazsa '…' ile kısaltılır (yazı kutudan taşmaz)."""

    def paintEvent(self, _e):
        p = QStylePainter(self)
        opt = QStyleOptionComboBox()
        self.initStyleOption(opt)
        alan = self.style().subControlRect(QStyle.CC_ComboBox, opt, QStyle.SC_ComboBoxEditField, self)
        opt.currentText = self.fontMetrics().elidedText(opt.currentText, Qt.ElideRight, alan.width() - 4)
        p.drawComplexControl(QStyle.CC_ComboBox, opt)
        p.drawControl(QStyle.CE_ComboBoxLabel, opt)

    def showPopup(self):
        self.view().setMinimumWidth(max(self.width(), 260))
        super().showPopup()


class GrupluBaslik(QHeaderView):
    """İki katlı başlık: üst katta derişim adı (birkaç sütunu kaplar), alt katta sütun başlığı."""

    def __init__(self, parent=None):
        super().__init__(Qt.Horizontal, parent)
        self.gruplar = []    # [(ad, ilk sütun, son sütun)]
        self.setFixedHeight(UST_KAT + ALT_KAT)

    def paintSection(self, painter, rect, index):
        painter.save()
        painter.fillRect(rect, QColor(RENK["yuzey"]))
        painter.restore()
        super().paintSection(painter, rect.adjusted(0, UST_KAT, 0, 0), index)

    def paintEvent(self, e):
        super().paintEvent(e)
        p = QPainter(self.viewport())
        f = QFont(self.font())
        f.setPointSizeF(9.5)
        f.setWeight(QFont.DemiBold)
        p.setFont(f)
        for ad, ilk, son in self.gruplar:
            x1 = self.sectionViewportPosition(ilk)
            x2 = self.sectionViewportPosition(son) + self.sectionSize(son)
            p.setPen(QColor(RENK["murekkep"]))
            p.drawText(QRect(x1, 4, x2 - x1, UST_KAT - 6), Qt.AlignCenter, ad)
            p.setPen(QPen(QColor(RENK["vurgu"]), 2))          # derişimin altına ince vurgu çizgisi
            p.drawLine(x1 + 10, UST_KAT - 1, x2 - 10, UST_KAT - 1)
            p.setPen(QPen(QColor(RENK["cizgi"]), 1))          # derişimler arası dikey ayırıcı
            p.drawLine(x1, 0, x1, self.height())
        p.end()


class MatrisTablo(GirisTablosu):
    """Derişim grupları arasında dikey ayırıcı çizen tablo. Ctrl+V ile Excel'den yapıştırılabilir."""

    def __init__(self, ekran):
        super().__init__()
        self.ekran = ekran
        self.ayirici_sutunlar = []

    def paintEvent(self, e):
        super().paintEvent(e)
        p = QPainter(self.viewport())
        p.setPen(QPen(QColor(RENK["cizgi"]), 1))
        for c in self.ayirici_sutunlar:
            x = self.columnViewportPosition(c)
            p.drawLine(x, 0, x, self.viewport().height())
        p.end()

    def keyPressEvent(self, e):
        if e.matches(QKeySequence.Paste) and self.ekran is not None:
            self.ekran.yapistir(QGuiApplication.clipboard().text())
            return
        super().keyPressEvent(e)


def matris_tablosu_hazirla(tablo, satir_sayisi, sutun_sayisi, ilk_baslik, satir_yuksekligi=SATIR_YUKSEKLIGI):
    """İki tablo da aynı ölçülerde kurulur ki sütunlar alt alta hizalı dursun."""
    baslik = GrupluBaslik(tablo)
    tablo.setHorizontalHeader(baslik)
    tablo.setColumnCount(sutun_sayisi + 1)
    tablo.setRowCount(satir_sayisi)
    it = QTableWidgetItem(ilk_baslik)
    it.setTextAlignment(Qt.AlignLeft | Qt.AlignVCenter)
    tablo.setHorizontalHeaderItem(0, it)
    tablo.verticalHeader().setVisible(False)
    tablo.verticalHeader().setDefaultSectionSize(satir_yuksekligi)
    tablo.verticalHeader().setSectionResizeMode(QHeaderView.Fixed)
    tablo.setShowGrid(False)
    tablo.setSelectionMode(QAbstractItemView.SingleSelection)
    baslik.setHighlightSections(False)
    baslik.setMinimumSectionSize(40)
    baslik.setSectionResizeMode(0, QHeaderView.Fixed)
    tablo.setColumnWidth(0, ETIKET_GENISLIGI)
    for c in range(1, sutun_sayisi + 1):
        baslik.setSectionResizeMode(c, QHeaderView.Stretch)
    tablo.setFixedHeight(satir_yuksekligi * satir_sayisi + UST_KAT + ALT_KAT + 4)
    tablo.setMinimumWidth(ETIKET_GENISLIGI + sutun_sayisi * 62 + 4)   # 100,15 gibi sayılar kesilmesin
    tablo.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
    tablo.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
    tablo.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
    tablo.setObjectName("matrisTablo")   # sayı hücrelerinde iç boşluk daha dar (stil.py)
    return baslik


# ---------------------------------------------------------------------------
# Ekran
# ---------------------------------------------------------------------------
class MatrisEkrani(EkranIskeleti):

    def __init__(self, tanim, belge, parent=None):
        super().__init__(tanim, belge, parent)
        self.sayfa = tanim["sayfa"]
        self.gruplar = tanim["gruplar"]
        self.sutunlar = [s for g in self.gruplar for s in g["sutunlar"]]      # B..J
        self.satir_sayisi = tanim["son_satir"] - tanim["ilk_satir"] + 1
        self.analist_sayisi = tanim["analist"]["sayi"]
        self.istatistikler = tanim.get("istatistikler", [])

        self.ekle(self._bilgi_karti())
        self._kok.addSpacing(26)

        b = QLabel("Ölçümler")
        b.setObjectName("bolumBaslik")
        self.ekle(b)
        self._kok.addSpacing(6)
        self.tablo = MatrisTablo(self)
        self.baslik = matris_tablosu_hazirla(self.tablo, self.satir_sayisi, len(self.sutunlar), "Tekrar")
        self.tablo.setEditTriggers(QAbstractItemView.AllEditTriggers)
        self.tablo.itemChanged.connect(self._hucre_degisti)
        self.ekle(self.tablo)
        ipucu = QLabel("Beyaz hücrelere yazın; Enter ile alt satıra geçilir. Excel'den kopyaladığınız "
                       "bloğu ilk hücreyi seçip Ctrl+V ile yapıştırabilirsiniz.")
        ipucu.setObjectName("ipucu")
        ipucu.setWordWrap(True)
        self.ekle(ipucu)

        if self.istatistikler:
            self._kok.addSpacing(26)
            b2 = QLabel("İstatistikler")
            b2.setObjectName("bolumBaslik")
            self.ekle(b2)
            self._kok.addSpacing(6)
            self.ist_tablo = MatrisTablo(None)
            satir = len(self.istatistikler) + 1          # + en altta sütun sütun "Uygunluk"
            self.ist_baslik = matris_tablosu_hazirla(self.ist_tablo, satir, len(self.sutunlar), "",
                                                     satir_yuksekligi=IST_SATIR)
            self.ist_tablo.setEditTriggers(QAbstractItemView.NoEditTriggers)
            self.ist_tablo.setSelectionMode(QAbstractItemView.NoSelection)
            self.ist_tablo.setFocusPolicy(Qt.NoFocus)
            self.ekle(self.ist_tablo)
            ip2 = QLabel("Kırmızı hücreler sınırı geçen değerlerdir; üzerine gelince sınır görünür.")
            ip2.setObjectName("ipucu")
            self.ekle(ip2)

        # derişim grupları ve aralarındaki ayırıcılar
        ilk = 1
        for t in [self.tablo] + ([self.ist_tablo] if self.istatistikler else []):
            t.ayirici_sutunlar = []
        for g in self.gruplar:
            for t in [self.tablo] + ([self.ist_tablo] if self.istatistikler else []):
                t.ayirici_sutunlar.append(ilk)
            ilk += len(g["sutunlar"])

        self._iskeleti_bitir()
        self.yukle()

    # ------------------------------------------------------------------
    def _bilgi_karti(self):
        """Üstte analiz tarihi, altında üç analist yan yana (adlar sığacak genişlikte)."""
        kart = QFrame()
        kart.setObjectName("bilgiKart")
        g = QGridLayout(kart)
        g.setContentsMargins(20, 16, 20, 16)
        g.setHorizontalSpacing(16)
        g.setVerticalSpacing(6)
        et = QLabel(self.tanim["tarih"]["ad"])
        et.setObjectName("alanEtiket")
        g.addWidget(et, 0, 0)
        self.tarih = QDateEdit()
        self.tarih.setCalendarPopup(True)
        self.tarih.setDisplayFormat("dd.MM.yyyy")
        self.tarih.setFixedSize(140, 34)
        self.tarih.dateChanged.connect(lambda _d: self._degisti())
        g.addWidget(self.tarih, 1, 0, Qt.AlignLeft)
        g.setRowMinimumHeight(2, 14)
        self.analist_kutulari = []
        for i in range(self.analist_sayisi):
            e = QLabel("%d. analist" % (i + 1))
            e.setObjectName("alanEtiket")
            g.addWidget(e, 3, i)
            k = AdKutusu()
            k.setFixedHeight(34)
            k.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Fixed)
            k.activated.connect(lambda _i: self._analist_degisti())
            g.addWidget(k, 4, i)
            self.analist_kutulari.append(k)
            g.setColumnStretch(i, 1)
        not_ = QLabel("Her derişimde analistler bu sırayla ölçer; tablo başlıkları buradan gelir.")
        not_.setObjectName("ipucu")
        g.addWidget(not_, 5, 0, 1, self.analist_sayisi)
        return kart

    # ------------------------------------------------------------------
    def _hucre(self, sutun, satir_no):
        return "%s%d" % (sutun, self.tanim["ilk_satir"] + satir_no)

    def _analist_hucreleri(self, i):
        """i. analistin kısaltmasının yazıldığı hücreler (her derişimde bir tane)."""
        satir = self.tanim["analist"]["satir"]
        return ["%s%d" % (g["sutunlar"][i], satir) for g in self.gruplar]

    def _grup_adlari(self):
        return [str(self.belge.deger(self.sayfa, g["ad_hucresi"]) or "").strip() for g in self.gruplar]

    def yukle(self):
        self._yukleniyor = True
        s = self.sayfa
        d = excel_tarihinden(self.belge.deger(s, self.tanim["tarih"]["hucre"]))
        if d:
            tarih_yaz(self.tarih, d)
        for i, k in enumerate(self.analist_kutulari):
            personel_doldur(k, self.ayarlar, str(self.belge.deger(s, self._analist_hucreleri(i)[0]) or ""), "Seçin")
        self._dosyadaki = {}   # (satır, sütun) -> (ekrandaki yazı, dosyadaki tam değer)
        for r in range(self.satir_sayisi):
            no = hucre_ogesi("%d" % (r + 1), "salt", sola=True)
            self.tablo.setItem(r, 0, no)
            for c, sut in enumerate(self.sutunlar):
                v = self.belge.deger(s, self._hucre(sut, r))
                yazi = sayi_yazisi(v, 3)
                self._dosyadaki[(r, c + 1)] = (yazi, v)
                self.tablo.setItem(r, c + 1, hucre_ogesi(yazi, "giris"))
        ilk = 1
        self.baslik.gruplar = []
        for ad, g in zip(self._grup_adlari(), self.gruplar):
            self.baslik.gruplar.append((ad, ilk, ilk + len(g["sutunlar"]) - 1))
            ilk += len(g["sutunlar"])
        if self.istatistikler:
            self.ist_baslik.gruplar = list(self.baslik.gruplar)
            for r, ist in enumerate(self.istatistikler):
                self.ist_tablo.setItem(r, 0, hucre_ogesi("", "salt"))
                self.ist_tablo.setCellWidget(r, 0, self._ist_etiketi(ist))
            self.ist_tablo.setItem(len(self.istatistikler), 0, hucre_ogesi("", "salt"))
            self.ist_tablo.setCellWidget(len(self.istatistikler), 0, self._ist_etiketi({"ad": "Uygunluk"}, kalin=True))
        self._yukleniyor = False
        self.hatali.clear()
        self._basliklari_yaz()
        self.sonuclari_yenile()

    def _ist_siniri(self, ist):
        """'< 7,3' gibi sınır yazısı (varsa). Grubbs sınırı Excel'deki tablo değeri hücresinden okunur."""
        if ist.get("limit_hucresi"):
            return "< " + sayi_yazisi(self.belge.deger(self.sayfa, ist["limit_hucresi"]), 2)
        return ist.get("limit", "")

    def _ist_etiketi(self, ist, kalin=False):
        """İstatistik satırının adı; sınırı varsa altında küçük gri yazıyla."""
        sinir = self._ist_siniri(ist)
        et = QLabel()
        et.setObjectName("istEtiket")
        et.setText("<span style='font-weight:%d'>%s</span>%s" % (
            700 if kalin else 500, ist.get("kisa_ad", ist["ad"]),
            "<br><span style='color:#7C8B86; font-size:8pt'>sınır %s</span>" % sinir.replace("<", "&lt;") if sinir else ""))
        et.setContentsMargins(10, 0, 4, 0)
        if ist.get("aciklama"):
            et.setToolTip(ist["aciklama"])
        return et

    def _basliklari_yaz(self):
        """Alt kat başlıkları: analist kısaltmaları (kutulardan)."""
        kisalar = [k.currentData() or "–" for k in self.analist_kutulari]
        for t in [self.tablo] + ([self.ist_tablo] if self.istatistikler else []):
            for c in range(len(self.sutunlar)):
                it = QTableWidgetItem(kisalar[c % self.analist_sayisi])
                it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                t.setHorizontalHeaderItem(c + 1, it)

    # ------------------------------------------------------------------
    def _analist_degisti(self):
        self._basliklari_yaz()
        self._degisti()

    def _degisti(self):
        if self._yukleniyor:
            return
        QTimer.singleShot(60, self.sonuclari_yenile)
        self.degisti.emit()

    def _hucre_degisti(self, it):
        if self._yukleniyor or it.column() == 0:
            return
        anahtar = (it.row(), it.column())
        try:
            sayi = sayi_oku(it.text())
            self.hatali.discard(anahtar)
            it.setBackground(QBrush(QColor("#FFFFFF")))
            it.setToolTip("")
            self._yukleniyor = True
            it.setText(sayi_yazisi(sayi, 3))
            self._yukleniyor = False
        except ValueError:
            self.hatali.add(anahtar)
            it.setBackground(QBrush(QColor("#F8E3E0")))
            it.setToolTip("Sayı değil. Örnek: 10,4")
        self._degisti()

    def yapistir(self, metin):
        """Excel'den kopyalanan bloğu seçili hücreden başlayarak yapıştırır.
        Sayı olmayan satırlar (başlık satırı: ST MA RA...) atlanır. Blok tablodan bir sütun genişse
        ilk sütun (tarih sütunu) atlanır."""
        satirlar = [s.split("\t") for s in metin.replace("\r", "").split("\n") if s.strip()]

        def sayi_mi(x):
            try:
                return sayi_oku(x) is not None
            except ValueError:
                return False
        satirlar = [s for s in satirlar if any(sayi_mi(x) for x in s[1:] or s)]
        if not satirlar:
            return
        if max(len(s) for s in satirlar) == len(self.sutunlar) + 1:
            satirlar = [s[1:] for s in satirlar]   # baştaki tarih sütunu
        r0 = max(self.tablo.currentRow(), 0)
        c0 = max(self.tablo.currentColumn(), 1)
        for i, satir in enumerate(satirlar):
            for j, x in enumerate(satir):
                r, c = r0 + i, c0 + j
                if r < self.satir_sayisi and 1 <= c <= len(self.sutunlar):
                    self.tablo.item(r, c).setText(re.sub(r"\s", "", x))   # _hucre_degisti kontrol eder

    # ------------------------------------------------------------------
    def _girisler(self, onizleme):
        s = self.sayfa
        out = {}
        d = tarih_oku(self.tarih)
        out[(s, self.tanim["tarih"]["hucre"])] = excel_tarihine(d) if onizleme else d
        for i, k in enumerate(self.analist_kutulari):
            for h in self._analist_hucreleri(i):
                out[(s, h)] = k.currentData() or None
        for r in range(self.satir_sayisi):
            for c, sut in enumerate(self.sutunlar):
                if (r, c + 1) in self.hatali:
                    continue
                yazi = self.tablo.item(r, c + 1).text()
                eski = self._dosyadaki.get((r, c + 1))
                # dokunulmayan hücre dosyadaki tam değeriyle kalır (10,450000000000044 gibi; yuvarlanmaz)
                out[(s, self._hucre(sut, r))] = eski[1] if eski and eski[0] == yazi else sayi_oku(yazi)
        return out

    def girisler(self):
        return self._girisler(onizleme=False)

    def sonuclari_yenile(self):
        self.belge.onizle(self._girisler(onizleme=True))
        if self.istatistikler:
            self._istatistikleri_yaz()
        self._sonuclari_goster()

    def _istatistikleri_yaz(self):
        s = self.sayfa
        kotu_renk, kotu_zemin = QColor(RENK["hata"]), QColor("#FBE4E1")
        sutun_iyi = [True] * len(self.sutunlar)
        for r, ist in enumerate(self.istatistikler):
            for c, sut in enumerate(self.sutunlar):
                v = self.belge.deger(s, "%s%d" % (sut, ist["satir"]))
                it = hucre_ogesi(sayi_yazisi(v, ist.get("ondalik", 3), sade=False) if v is not None else "–", "salt")
                it.setForeground(QBrush(QColor(RENK["murekkep"])))
                if ist.get("aciklama"):
                    it.setToolTip(ist["aciklama"])
                if ist.get("karar_satiri"):
                    karar = str(self.belge.deger(s, "%s%d" % (sut, ist["karar_satiri"])) or "")
                    if "DEĞİL" in karar.upper() or not karar:
                        sutun_iyi[c] = False
                        it.setForeground(QBrush(kotu_renk))
                        kf = QFont()
                        kf.setWeight(QFont.DemiBold)
                        it.setFont(kf)
                        it.setBackground(QBrush(kotu_zemin))
                        it.setToolTip("UYGUN DEĞİL  ·  sınır %s" % self._ist_siniri(ist))
                self.ist_tablo.setItem(r, c + 1, it)
        son = len(self.istatistikler)
        kalin = QFont()
        kalin.setWeight(QFont.Bold)
        kalin.setPointSizeF(12)
        for c, iyi in enumerate(sutun_iyi):
            it = hucre_ogesi("✓" if iyi else "✕", "salt")
            it.setForeground(QBrush(QColor(RENK["uygun"] if iyi else RENK["hata"])))
            it.setFont(kalin)
            it.setToolTip("Bu sütunun bütün kontrolleri uygun." if iyi else "Bu sütunda uygun olmayan kontrol var.")
            self.ist_tablo.setItem(son, c + 1, it)
