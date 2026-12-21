# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# VERİ GİRİŞ EKRANI
# alanlar/*.json içindeki bir "ekran" tanımından otomatik oluşur:
#   - üstte ana tablo: salt okunur sütunlar gri, veri girilen sütun beyaz
#   - (varsa) altta "seçim" tablosu: ana tablodan rastgele seçilen satırlar (ör. LOQ teyit)
#   - sağda sonuçlar: Excel formüllerinin sonucu, siz yazdıkça yenilenir
# Yeni bir ekran eklemek için kod yazmaya gerek yok, JSON'a tanım eklemek yeter.
# ---------------------------------------------------------------------------
import random

from PySide6.QtCore import Qt, Signal, QTimer
from PySide6.QtGui import QColor, QBrush, QFont
from PySide6.QtWidgets import (QWidget, QVBoxLayout, QHBoxLayout, QLabel, QTableWidget, QPushButton,
                               QTableWidgetItem, QHeaderView, QFrame, QAbstractItemView,
                               QSizePolicy, QScrollArea)

from .stil import RENK

SATIR_YUKSEKLIGI = 34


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


def tablo_hazirla(tablo, sutunlar, satir_sayisi):
    """Tablonun başlıklarını, satır yüksekliğini ve sütun genişliklerini ayarlar."""
    tablo.setColumnCount(len(sutunlar))
    tablo.setRowCount(satir_sayisi)
    tablo.setHorizontalHeaderLabels([s["baslik"] for s in sutunlar])
    tablo.verticalHeader().setVisible(False)
    tablo.verticalHeader().setDefaultSectionSize(SATIR_YUKSEKLIGI)
    tablo.setShowGrid(False)
    tablo.setSelectionMode(QAbstractItemView.SingleSelection)
    hh = tablo.horizontalHeader()
    for i, s in enumerate(sutunlar):
        if s["baslik"] == "No":
            hh.setSectionResizeMode(i, QHeaderView.Fixed)
            tablo.setColumnWidth(i, 52)
        else:
            hh.setSectionResizeMode(i, QHeaderView.Stretch)
    hh.setDefaultAlignment(Qt.AlignLeft | Qt.AlignVCenter)
    tablo.setFixedHeight(SATIR_YUKSEKLIGI * satir_sayisi + 40)
    tablo.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)


def hucre_ogesi(metin, tur, sola=False):
    """Tablo hücresi: 'giris' beyaz ve yazılabilir, diğerleri gri ve salt okunur."""
    it = QTableWidgetItem(metin)
    if tur == "giris":
        it.setBackground(QBrush(QColor("#FFFFFF")))
        it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsEditable)
        f = QFont()
        f.setWeight(QFont.DemiBold)
        it.setFont(f)
    else:
        it.setBackground(QBrush(QColor("#F4F7F5")))
        it.setForeground(QBrush(QColor(RENK["murekkep"] if tur == "secim" else RENK["ikincil"])))
        if tur == "secim":
            f = QFont()
            f.setWeight(QFont.DemiBold)
            it.setFont(f)
        it.setFlags(Qt.ItemIsEnabled)
    it.setTextAlignment(Qt.AlignVCenter | (Qt.AlignLeft if sola else Qt.AlignRight))
    return it


class VeriEkrani(QWidget):
    degisti = Signal()   # kullanıcı bir değeri değiştirdiğinde metot sayfasına haber verir

    def __init__(self, tanim, belge, parent=None):
        super().__init__(parent)
        self.tanim = tanim
        self.belge = belge
        self.secim = tanim.get("secim")          # LOQ teyit gibi rastgele seçim bölümü (yoksa None)
        self.giris_sutunlari = [i for i, s in enumerate(tanim["sutunlar"]) if s["tur"] == "giris"]
        self.hatali = set()       # sayıya çevrilemeyen hücreler (satır, sütun)
        self.secilenler = None    # seçim bölümünde, ana tablonun hangi satırları seçildi (0'dan başlar)
        self.dosyadaki_secim = []
        self._yukleniyor = False

        dis = QHBoxLayout(self)
        dis.setContentsMargins(0, 0, 0, 0)
        dis.setSpacing(0)

        # ---- sol: kaydırılabilir alan (açıklama + tablolar) ----
        kaydir = QScrollArea()
        kaydir.setWidgetResizable(True)
        kaydir.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        ic = QWidget()
        ic.setObjectName("kaydirIc")
        kaydir.setWidget(ic)
        dis.addWidget(kaydir, 1)
        kok = QVBoxLayout(ic)
        kok.setContentsMargins(36, 22, 24, 24)
        kok.setSpacing(6)

        acik = QLabel(tanim.get("aciklama", ""))
        acik.setObjectName("aciklama")
        acik.setWordWrap(True)
        kok.addWidget(acik)
        kok.addSpacing(10)

        # ana tablo
        self.tablo = GirisTablosu()
        tablo_hazirla(self.tablo, tanim["sutunlar"], tanim["son_satir"] - tanim["ilk_satir"] + 1)
        self.tablo.setEditTriggers(QAbstractItemView.AllEditTriggers)
        self.tablo.itemChanged.connect(self._hucre_degisti)
        kok.addWidget(self.tablo)
        ipucu = QLabel("Beyaz hücrelere yazın. Enter ile alt satıra geçilir. "
                       "Ondalık için virgül ya da nokta kullanabilirsiniz.")
        ipucu.setObjectName("aciklama")
        ipucu.setWordWrap(True)
        kok.addWidget(ipucu)

        # seçim bölümü (LOQ teyit)
        if self.secim:
            kok.addSpacing(24)
            ust = QHBoxLayout()
            sb = QLabel(self.secim["baslik"])
            sb.setObjectName("bolumBaslik")
            ust.addWidget(sb)
            ust.addStretch(1)
            self.sec_dugme = QPushButton("Rastgele seç")
            self.sec_dugme.setObjectName("ikinciDugme")
            self.sec_dugme.clicked.connect(self.rastgele_sec)
            ust.addWidget(self.sec_dugme)
            kok.addLayout(ust)
            sa = QLabel(self.secim.get("aciklama", ""))
            sa.setObjectName("aciklama")
            sa.setWordWrap(True)
            kok.addWidget(sa)
            self.secim_uyari = QLabel()
            self.secim_uyari.setObjectName("uyariYazi")
            self.secim_uyari.setWordWrap(True)
            self.secim_uyari.setVisible(False)
            kok.addWidget(self.secim_uyari)
            kok.addSpacing(6)
            self.secim_tablo = QTableWidget()
            tablo_hazirla(self.secim_tablo, self.secim["sutunlar"],
                          self.secim["son_satir"] - self.secim["ilk_satir"] + 1)
            self.secim_tablo.setEditTriggers(QAbstractItemView.NoEditTriggers)
            kok.addWidget(self.secim_tablo)
        kok.addStretch(1)

        # ---- sağ: sonuçlar ----
        sag = QWidget()
        sl_dis = QVBoxLayout(sag)
        sl_dis.setContentsMargins(0, 22, 36, 24)
        self.panel = QFrame()
        self.panel.setObjectName("sonucPanel")
        self.panel.setFixedWidth(330)
        self.panel.setSizePolicy(QSizePolicy.Fixed, QSizePolicy.Maximum)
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
            dikey = s.get("vurgu") or s.get("tur") == "karar"
            sl = QVBoxLayout(satir) if dikey else QHBoxLayout(satir)
            sl.setContentsMargins(0, 9, 0, 9)
            ad = QLabel(s["ad"])
            ad.setObjectName("sonucAd")
            sl.addWidget(ad)
            if not dikey:
                sl.addStretch(1)
            deger = QLabel("–")
            deger.setObjectName("sonucDegerVurgu" if s.get("vurgu") else "sonucDeger")
            deger.setTextInteractionFlags(Qt.TextSelectableByMouse)
            if s.get("aciklama"):
                deger.setToolTip(s["aciklama"])
            sl.addWidget(deger)
            pl.addWidget(satir)
            self.sonuc_etiketleri.append((s, deger))
        sl_dis.addWidget(self.panel)
        sl_dis.addStretch(1)
        dis.addWidget(sag)

        self.yukle()

    def _ayirici(self):
        f = QFrame()
        f.setObjectName("ayirici")
        return f

    # ------------------------------------------------------------------
    def _hucre(self, satir_no, sutun, bolum=None):
        bolum = bolum or self.tanim
        return "%s%d" % (sutun["sutun"], bolum["ilk_satir"] + satir_no)

    def _ondalik(self, s):
        return 0 if s["baslik"] == "No" else (1 if s.get("tur") == "hesap" else 3)

    def yukle(self):
        """Excel'deki mevcut değerleri tablolara doldurur."""
        self._yukleniyor = True
        sayfa = self.tanim["sayfa"]
        for r in range(self.tablo.rowCount()):
            for c, s in enumerate(self.tanim["sutunlar"]):
                v = self.belge.deger(sayfa, self._hucre(r, s))
                self.tablo.setItem(r, c, hucre_ogesi(sayi_yazisi(v, self._ondalik(s)), s["tur"],
                                                     sola=s["baslik"] == "No"))
        self.hatali.clear()
        if self.secim:
            self._secim_yukle()
        self._yukleniyor = False
        self.sonuclari_yenile()
        if self.giris_sutunlari:
            self.tablo.setCurrentCell(0, self.giris_sutunlari[0])

    # ---- seçim bölümü (LOQ teyit) -------------------------------------
    def _ana_degerler(self):
        """Ana tablodaki kaynak sütunun değerleri (sayı değilse None)."""
        c = next(i for i, s in enumerate(self.tanim["sutunlar"]) if s.get("sutun") == self.secim["kaynak_sutun"])
        out = []
        for r in range(self.tablo.rowCount()):
            try:
                out.append(sayi_oku(self.tablo.item(r, c).text()))
            except ValueError:
                out.append(None)
        return out

    def _secim_yukle(self):
        """Dosyadaki teyit değerlerini okur. Hepsi ana tablodaki farklı satırlarla eşleşiyorsa
        o satırlar 'seçilmiş' kabul edilir; eşleşmiyorsa değerler olduğu gibi gösterilir."""
        sayfa, sec = self.tanim["sayfa"], self.secim
        n = sec["son_satir"] - sec["ilk_satir"] + 1
        self.dosyadaki_secim = [self.belge.deger(sayfa, "%s%d" % (sec["hedef_sutun"], sec["ilk_satir"] + i))
                                for i in range(n)]
        ana = self._ana_degerler()
        # 1) Son kayıtta hangi satırların seçildiği metodun ayarlarında saklı; değerler hâlâ tutuyorsa onu kullan
        #    (aynı değer iki satırda olabildiği için sadece değere bakmak yanlış satırı gösterebilir)
        sakli = (getattr(self.belge.metot, "veri", {}).get("secimler") or {}).get(self.tanim.get("id"))
        if (sakli and len(sakli) == n and all(0 <= k < len(ana) for k in sakli)
                and all(ana[k] is not None and v is not None and abs(ana[k] - v) < 1e-9
                        for k, v in zip(sakli, self.dosyadaki_secim))):
            self.secilenler = list(sakli)
            self._secim_ciz()
            return
        # 2) Yoksa değerleri yukarıdaki satırlarla eşleştirmeye çalış
        kalan = list(range(len(ana)))
        eslesen = []
        for v in self.dosyadaki_secim:
            j = next((k for k in kalan if v is not None and ana[k] is not None and abs(ana[k] - v) < 1e-9), None)
            if j is None:
                eslesen = None
                break
            eslesen.append(j)
            kalan.remove(j)
        self.secilenler = eslesen
        self._secim_ciz()

    def rastgele_sec(self):
        """Ana tablodan rastgele, birbirinden farklı satırlar seçer (ör. 10 içinden 5)."""
        n = self.secim["son_satir"] - self.secim["ilk_satir"] + 1
        self.secilenler = sorted(random.sample(range(self.tablo.rowCount()), n))
        self.sonuclari_yenile()
        self.degisti.emit()

    def _secim_ciz(self):
        sec, sayfa = self.secim, self.tanim["sayfa"]
        ana = self._ana_degerler()
        for r in range(self.secim_tablo.rowCount()):
            for c, s in enumerate(sec["sutunlar"]):
                tur = s.get("tur")
                if tur == "kaynak":
                    metin = "%d. ölçüm" % (self.secilenler[r] + 1) if self.secilenler else "–"
                elif tur == "secim":
                    v = ana[self.secilenler[r]] if self.secilenler else self.dosyadaki_secim[r]
                    metin = sayi_yazisi(v, 3)
                else:
                    metin = sayi_yazisi(self.belge.deger(sayfa, self._hucre(r, s, sec)), self._ondalik(s))
                self.secim_tablo.setItem(r, c, hucre_ogesi(metin, tur, sola=tur == "kaynak" or s["baslik"] == "No"))
        if self.secilenler:
            self.secim_uyari.setVisible(False)
            self.sec_dugme.setText("Başka %d seç" % self.secim_tablo.rowCount())
        else:
            self.secim_uyari.setText("Bu değerler yukarıdaki ölçümlerden seçilmemiş. "
                                     "Seçmek için Rastgele seç düğmesine basın.")
            self.secim_uyari.setVisible(True)
            self.sec_dugme.setText("Rastgele seç")

    def _secim_girisleri(self, sadece_gecerli=False):
        """Seçim bölümünün yazılacak hücreleri: {(sayfa, hücre): değer}"""
        if not self.secim:
            return {}
        sec = self.secim
        ana = self._ana_degerler()
        out = {}
        for i in range(sec["son_satir"] - sec["ilk_satir"] + 1):
            v = ana[self.secilenler[i]] if self.secilenler else self.dosyadaki_secim[i]
            if sadece_gecerli and v is None and self.secilenler:
                continue
            out[(self.tanim["sayfa"], "%s%d" % (sec["hedef_sutun"], sec["ilk_satir"] + i))] = v
        return out

    # ---- girişler -------------------------------------------------------
    def girisler(self):
        """Kaydedilecek tüm değerler: {(sayfa, hücre): sayı}. Hatalı hücre varsa ValueError."""
        out = {}
        for r in range(self.tablo.rowCount()):
            for c in self.giris_sutunlari:
                s = self.tanim["sutunlar"][c]
                out[(self.tanim["sayfa"], self._hucre(r, s))] = sayi_oku(self.tablo.item(r, c).text())
        out.update(self._secim_girisleri())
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
        out.update(self._secim_girisleri(sadece_gecerli=True))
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
        """Girilen değerlerle formülleri yeniden hesaplar; tablolardaki hesaplanan sütunları ve sağ paneli günceller."""
        self.belge.onizle(self.gecerli_girisler())
        self._yukleniyor = True
        for c, s in enumerate(self.tanim["sutunlar"]):
            if s["tur"] == "hesap":
                for r in range(self.tablo.rowCount()):
                    v = self.belge.deger(self.tanim["sayfa"], self._hucre(r, s))
                    self.tablo.item(r, c).setText(sayi_yazisi(v, 1))
        self._yukleniyor = False
        if self.secim:
            self._secim_ciz()
        for s, etiket in self.sonuc_etiketleri:
            v = self.belge.deger(s["sayfa"], s["hucre"])
            if s.get("tur") == "karar":
                metin = str(v or "–")
                kotu = "DEĞİL" in metin.upper()
                etiket.setText((("✕  " if kotu else "✓  ") + metin.capitalize()) if v else "–")
                etiket.setObjectName("kararDegil" if kotu else "kararUygun")
                etiket.style().unpolish(etiket)
                etiket.style().polish(etiket)
            else:
                t = sayi_yazisi(v, s.get("ondalik", 3)) if v is not None else "–"
                etiket.setText(t + ("  " + s["birim"] if s.get("birim") and v is not None else ""))
