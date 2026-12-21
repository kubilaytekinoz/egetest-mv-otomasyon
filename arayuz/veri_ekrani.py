# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# VERİ GİRİŞ EKRANI
# alanlar/KMVO70_AKM.json içindeki bir "ekran" tanımından otomatik oluşur:
#   - solda tablo: salt okunur sütunlar gri, veri girilen sütun beyaz
#   - sağda sonuçlar: Excel formüllerinin sonucu, siz yazdıkça yenilenir
# Yeni bir ekran eklemek için kod yazmaya gerek yok, JSON'a tanım eklemek yeter.
# ---------------------------------------------------------------------------
from PySide6.QtCore import Qt, Signal, QTimer
from PySide6.QtGui import QColor, QBrush, QFont
from PySide6.QtWidgets import (QWidget, QVBoxLayout, QHBoxLayout, QLabel, QTableWidget,
                               QTableWidgetItem, QHeaderView, QFrame, QAbstractItemView,
                               QSizePolicy)

from .stil import RENK


def sayi_yazisi(v, ondalik=3):
    """10.21 -> '10,210' (Türkçe virgül)"""
    if v is None or v == "":
        return ""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        if float(v).is_integer() and ondalik == 0:
            return str(int(v))
        return ("{:.%df}" % ondalik).format(v).replace(".", ",")
    return str(v)


def sayi_oku(metin):
    """Kullanıcının yazdığı '10,4' ya da '10.4' -> 10.4. Boşsa None, sayı değilse ValueError."""
    m = (metin or "").strip().replace(" ", "")
    if not m:
        return None
    if m.count(",") == 1 and "." in m:   # 1.234,5 gibi binlik ayırıcılı yazım
        m = m.replace(".", "")
    return float(m.replace(",", "."))


class GirisTablosu(QTableWidget):
    """Enter'a basınca bir alttaki hücreye geçen tablo (Excel'deki gibi)."""

    def keyPressEvent(self, e):
        if e.key() in (Qt.Key_Return, Qt.Key_Enter):
            r, c = self.currentRow(), self.currentColumn()
            if self.state() == QAbstractItemView.EditingState:
                self.commitData(self.focusWidget())
                self.closeEditor(self.focusWidget(), QAbstractItemView.NoHint)
            if r + 1 < self.rowCount():
                self.setCurrentCell(r + 1, c)
                self.editItem(self.item(r + 1, c))
            return
        super().keyPressEvent(e)


class VeriEkrani(QWidget):
    degisti = Signal()   # kullanıcı bir değeri değiştirdiğinde ana pencereye haber verir

    def __init__(self, tanim, belge, parent=None):
        super().__init__(parent)
        self.tanim = tanim
        self.belge = belge
        self.giris_sutunlari = [i for i, s in enumerate(tanim["sutunlar"]) if s["tur"] == "giris"]
        self.hatali = set()       # sayıya çevrilemeyen hücreler (satır, sütun)
        self._yukleniyor = False

        kok = QVBoxLayout(self)
        kok.setContentsMargins(36, 30, 36, 18)
        kok.setSpacing(6)

        baslik = QLabel(tanim["baslik"])
        baslik.setObjectName("sayfaBaslik")
        kok.addWidget(baslik)
        acik = QLabel(tanim.get("aciklama", ""))
        acik.setObjectName("aciklama")
        acik.setWordWrap(True)
        kok.addWidget(acik)
        kok.addSpacing(18)

        govde = QHBoxLayout()
        govde.setSpacing(24)
        kok.addLayout(govde, 1)

        # ---- tablo ----
        self.tablo = GirisTablosu()
        sut = tanim["sutunlar"]
        satir_sayisi = tanim["son_satir"] - tanim["ilk_satir"] + 1
        self.tablo.setColumnCount(len(sut))
        self.tablo.setRowCount(satir_sayisi)
        self.tablo.setHorizontalHeaderLabels([s["baslik"] for s in sut])
        self.tablo.verticalHeader().setVisible(False)
        self.tablo.verticalHeader().setDefaultSectionSize(38)
        self.tablo.setShowGrid(False)
        self.tablo.setSelectionMode(QAbstractItemView.SingleSelection)
        self.tablo.setEditTriggers(QAbstractItemView.AllEditTriggers)
        hh = self.tablo.horizontalHeader()
        for i, s in enumerate(sut):
            if s["sutun"] == "B" and s["baslik"] == "No":
                hh.setSectionResizeMode(i, QHeaderView.Fixed)
                self.tablo.setColumnWidth(i, 56)
            else:
                hh.setSectionResizeMode(i, QHeaderView.Stretch)
        hh.setDefaultAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        self.tablo.setMinimumWidth(460)
        self.tablo.setFixedHeight(38 * satir_sayisi + 40)
        self.tablo.itemChanged.connect(self._hucre_degisti)

        sol = QVBoxLayout()
        sol.addWidget(self.tablo)
        ipucu = QLabel("Beyaz hücrelere yazın. Enter ile alt satıra geçilir. Ondalık için virgül ya da nokta kullanabilirsiniz.")
        ipucu.setObjectName("aciklama")
        ipucu.setWordWrap(True)
        sol.addWidget(ipucu)
        sol.addStretch(1)
        govde.addLayout(sol, 3)

        # ---- sonuçlar ----
        self.panel = QFrame()
        self.panel.setObjectName("sonucPanel")
        self.panel.setMinimumWidth(270)
        self.panel.setMaximumWidth(380)
        self.panel.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Maximum)
        pl = QVBoxLayout(self.panel)
        pl.setContentsMargins(22, 18, 22, 20)
        pl.setSpacing(0)
        pb = QLabel("Sonuçlar")
        pb.setObjectName("bolumBaslik")
        pl.addWidget(pb)
        pa = QLabel("Excel'deki formüllerle hesaplanır.")
        pa.setObjectName("aciklama")
        pl.addWidget(pa)
        pl.addSpacing(10)
        self.sonuc_etiketleri = []
        for s in tanim.get("sonuclar", []):
            pl.addWidget(self._ayirici())
            satir = QWidget()
            sl = QVBoxLayout(satir) if s.get("vurgu") or s.get("tur") == "karar" else QHBoxLayout(satir)
            sl.setContentsMargins(0, 10, 0, 10)
            ad = QLabel(s["ad"])
            ad.setObjectName("sonucAd")
            sl.addWidget(ad)
            if isinstance(sl, QHBoxLayout):
                sl.addStretch(1)
            deger = QLabel("–")
            deger.setObjectName("sonucDegerVurgu" if s.get("vurgu") else "sonucDeger")
            deger.setTextInteractionFlags(Qt.TextSelectableByMouse)
            if s.get("tur") == "karar" and s.get("aciklama"):
                deger.setToolTip(s["aciklama"])
            sl.addWidget(deger)
            pl.addWidget(satir)
            self.sonuc_etiketleri.append((s, deger))
        govde.addWidget(self.panel, 2, Qt.AlignTop)

        self.yukle()

    def _ayirici(self):
        f = QFrame()
        f.setObjectName("ayirici")
        return f

    # ------------------------------------------------------------------
    def _hucre(self, satir_no, sutun):
        return "%s%d" % (sutun["sutun"], self.tanim["ilk_satir"] + satir_no)

    def yukle(self):
        """Excel'deki mevcut değerleri tabloya doldurur."""
        self._yukleniyor = True
        sayfa = self.tanim["sayfa"]
        for r in range(self.tablo.rowCount()):
            for c, s in enumerate(self.tanim["sutunlar"]):
                v = self.belge.deger(sayfa, self._hucre(r, s))
                ondalik = 0 if s["sutun"] == "B" else (1 if s["tur"] == "hesap" else 3)
                it = QTableWidgetItem(sayi_yazisi(v, ondalik))
                if s["tur"] == "giris":
                    it.setBackground(QBrush(QColor("#FFFFFF")))
                    it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsEditable)
                    f = QFont()
                    f.setWeight(QFont.DemiBold)
                    it.setFont(f)
                else:
                    it.setBackground(QBrush(QColor("#F4F7F5")))
                    it.setForeground(QBrush(QColor(RENK["ikincil"])))
                    it.setFlags(Qt.ItemIsEnabled)
                it.setTextAlignment(Qt.AlignVCenter | (Qt.AlignLeft if s["sutun"] == "B" else Qt.AlignRight))
                self.tablo.setItem(r, c, it)
        self.hatali.clear()
        self._yukleniyor = False
        self.sonuclari_yenile()
        if self.giris_sutunlari:
            self.tablo.setCurrentCell(0, self.giris_sutunlari[0])

    def girisler(self):
        """Tablodaki girilen değerler: {(sayfa, hücre): sayı}. Hatalı hücre varsa ValueError."""
        out = {}
        for r in range(self.tablo.rowCount()):
            for c in self.giris_sutunlari:
                s = self.tanim["sutunlar"][c]
                out[(self.tanim["sayfa"], self._hucre(r, s))] = sayi_oku(self.tablo.item(r, c).text())
        return out

    def gecerli_girisler(self):
        """Canlı hesap için: sadece sayıya çevrilebilen hücreler (hatalı olanlar atlanır)."""
        out = {}
        for r in range(self.tablo.rowCount()):
            for c in self.giris_sutunlari:
                if (r, c) in self.hatali:
                    continue
                s = self.tanim["sutunlar"][c]
                out[(self.tanim["sayfa"], self._hucre(r, s))] = sayi_oku(self.tablo.item(r, c).text())
        return out

    def _hucre_degisti(self, it):
        if self._yukleniyor or it.column() not in self.giris_sutunlari:
            return
        anahtar = (it.row(), it.column())
        try:
            sayi = sayi_oku(it.text())
            self.hatali.discard(anahtar)
            it.setBackground(QBrush(QColor("#FFFFFF")))
            it.setToolTip("")
            # yazılan sayıyı diğerleri gibi 3 ondalıkla göster (10,8 -> 10,800)
            self._yukleniyor = True
            it.setText(sayi_yazisi(sayi, 3))
            self._yukleniyor = False
        except ValueError:
            self.hatali.add(anahtar)
            it.setBackground(QBrush(QColor("#F8E3E0")))
            it.setToolTip("Sayı değil. Örnek: 10,4")
        # Yazdıkça hemen değil, kısa bir bekleyişten sonra hesapla (akıcı olsun)
        QTimer.singleShot(60, self.sonuclari_yenile)
        self.degisti.emit()

    def sonuclari_yenile(self):
        """Girilen değerlerle formülleri yeniden hesaplar ve sağ paneli günceller."""
        gecerli = self.gecerli_girisler()
        if gecerli:
            self.belge.onizle(gecerli)
        # tablodaki hesaplanan sütunlar (% geri kazanım gibi)
        self._yukleniyor = True
        for c, s in enumerate(self.tanim["sutunlar"]):
            if s["tur"] == "hesap":
                for r in range(self.tablo.rowCount()):
                    v = self.belge.deger(self.tanim["sayfa"], self._hucre(r, s))
                    self.tablo.item(r, c).setText(sayi_yazisi(v, 1))
        self._yukleniyor = False
        for s, etiket in self.sonuc_etiketleri:
            v = self.belge.deger(s["sayfa"], s["hucre"])
            if s.get("tur") == "karar":
                metin = str(v or "–")
                etiket.setText(("✓  " if "DEĞİL" not in metin.upper() else "✕  ") + metin.capitalize()
                               if v else "–")
                etiket.setObjectName("kararDegil" if "DEĞİL" in metin.upper() else "kararUygun")
                etiket.style().unpolish(etiket)
                etiket.style().polish(etiket)
            else:
                t = sayi_yazisi(v, s.get("ondalik", 3)) if v is not None else "–"
                etiket.setText(t + ("  " + s["birim"] if s.get("birim") and v is not None else ""))
