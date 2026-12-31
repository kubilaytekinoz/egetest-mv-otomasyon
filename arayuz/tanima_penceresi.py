# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# "BU EXCEL TANINDI" PENCERESİ
# Hazır tanımı olmayan bir M.V. Excel'i seçilince açılır:
#   1) bulunan tablolar ve Excel'deki yerleri (kullanıcı bakar, onaylar)
#   2) formül kontrolü: şüpheli yerler ve önerilen düzeltmeler. Hiçbiri kendiliğinden işaretli gelmez.
#   3) işaretlenen düzeltmelerle ana sonuçların nasıl değişeceği
# Onaylanmadan metot oluşmaz. Düzeltmeler sadece programın kopyasına uygulanır, seçilen dosya değişmez.
# ---------------------------------------------------------------------------
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QCheckBox, QDialog, QFrame, QGridLayout, QHBoxLayout, QLabel, QLineEdit, QPushButton, QScrollArea, QVBoxLayout, QWidget

from cekirdek import denetim, tani
from cekirdek.metotlar import duzeni_denetle, excelden_tanim
from .stil import RENK
from .veri_ekrani import sayi_yazisi


def tanit(parent, yol, sifre=None):
    """Excel'i tanır; hazır tanımı yoksa onay penceresini açar.
    Döner: (devam edilsin mi, onay). onay sablon_yukle'ye verilir; hazır tanımda None. Tanınmazsa ValueError."""
    t, pk = duzeni_denetle(yol, sifre)
    if t != tani.OTOMATIK:
        return True, None
    p = TanimaPenceresi(pk, parent)
    return p.exec() == QDialog.Accepted, p.onay()


class TanimaPenceresi(QDialog):

    def __init__(self, paket, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Excel tanındı")
        self.paket, self.tanim = paket, excelden_tanim(paket)
        self.bulgular = denetim.denetle(paket)
        self.kutular, self.adlar, self.sonuc_yazilari = [], {}, []
        kok = QVBoxLayout(self)
        kok.setContentsMargins(0, 0, 0, 0)
        kok.setSpacing(0)
        ic = QWidget()
        ic.setObjectName("sayfaIci")
        self.alan = QScrollArea()
        self.alan.setWidgetResizable(True)
        self.alan.setFrameShape(QFrame.NoFrame)
        self.alan.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.alan.setWidget(ic)
        kok.addWidget(self.alan, 1)
        l = QVBoxLayout(ic)
        l.setContentsMargins(24, 20, 24, 16)
        l.setSpacing(8)
        l.addWidget(self._yazi("Bu Excel'in tabloları bulundu", "bolumBaslik"))
        l.addWidget(self._yazi("Yerleri doğruysa onaylayın. Adım adlarını değiştirebilirsiniz. Seçtiğiniz dosya değişmez, program kendi kopyasında çalışır.", "aciklama"))
        l.addWidget(self._bulunanlar())
        eksik = self.tanim["bulunmayan"] + ["%s sayfası" % s for s in self.tanim["kullanilmayan"]]
        if eksik:
            l.addWidget(self._yazi("Tanınamayan, programda adımı olmayacaklar: %s." % ", ".join(eksik), "uyariKart"))
        l.addSpacing(10)
        l.addWidget(self._yazi("Formül kontrolü", "bolumBaslik"))
        if self.bulgular:
            ust = QHBoxLayout()
            ust.addWidget(self._yazi("Şüpheli yerler aşağıda. İşaretlemediğiniz hiçbir formül değişmez; emin değilseniz boş bırakın.", "aciklama"), 1)
            if any(b["duzelt"] for b in self.bulgular):
                self.hepsi = QPushButton("Hepsini işaretle")
                self.hepsi.setObjectName("metinDugme")
                self.hepsi.setAutoDefault(False)
                self.hepsi.setCursor(Qt.PointingHandCursor)
                self.hepsi.clicked.connect(self._hepsini_sec)
                ust.addWidget(self.hepsi, 0, Qt.AlignTop)
            l.addLayout(ust)
            l.addWidget(self._kontroller())
            l.addSpacing(10)
            l.addWidget(self._yazi("Sonuçlar", "bolumBaslik"))
            l.addWidget(self._sonuc_karti())
        else:
            l.addWidget(self._yazi("Şüpheli bir yer bulunmadı.", "aciklama"))
        l.addStretch(1)
        alt = QFrame()
        alt.setObjectName("ustCubuk")
        a = QHBoxLayout(alt)
        a.setContentsMargins(24, 12, 24, 12)
        a.setSpacing(8)
        a.addStretch(1)
        vaz = QPushButton("Vazgeç")
        vaz.setObjectName("ikinciDugme")
        vaz.clicked.connect(self.reject)
        self.tamam = QPushButton("Onayla")
        self.tamam.setObjectName("anaDugme")
        self.tamam.clicked.connect(self.accept)
        for d in (vaz, self.tamam):
            d.setCursor(Qt.PointingHandCursor)
            d.setAutoDefault(False)
            a.addWidget(d)
        self.tamam.setDefault(True)
        kok.addWidget(alt)
        e = (parent.screen() if parent else self.screen()).availableGeometry()
        self.resize(min(820, e.width() - 60), min(780, e.height() - 80))
        self._yenile()

    @staticmethod
    def _yazi(t, ad):
        e = QLabel(t)
        e.setObjectName(ad)
        e.setWordWrap(True)
        return e

    @staticmethod
    def _kart():
        k = QFrame()
        k.setObjectName("kart")
        g = QGridLayout(k)
        g.setContentsMargins(18, 12, 18, 12)
        g.setHorizontalSpacing(18)
        g.setVerticalSpacing(7)
        return k, g

    def _bulunanlar(self):
        k, g = self._kart()
        for c, ad in enumerate(("Adım", "Excel sayfası", "Bulunan")):
            g.addWidget(self._yazi(ad, "alanEtiket"), 0, c)
        for r, (kimlik, baslik, sayfa, yer) in enumerate(self.tanim["bulunan"], 1):
            if ": " in baslik:                         # numune türü Excel'deki başlıktan geldi; istenirse değiştirilir
                w = QLineEdit(baslik)
                w.setMinimumHeight(30)
                self.adlar[kimlik] = (w, baslik)
            else:
                w = self._yazi(baslik, "dosyaAd")
            g.addWidget(w, r, 0)
            g.addWidget(self._yazi(sayfa.strip(), "aciklama"), r, 1)
            g.addWidget(self._yazi(yer, "aciklama"), r, 2)
        for c, s in enumerate((5, 4, 4)):
            g.setColumnStretch(c, s)
        return k

    def _kontroller(self):
        k, g = self._kart()
        g.setHorizontalSpacing(10)
        g.setColumnStretch(1, 1)
        r = 0
        for b in self.bulgular:
            if r:
                c = QFrame()
                c.setObjectName("ayiriciInce")
                g.addWidget(c, r, 0, 1, 2)
                r += 1
            y = b["yerler"]
            yer = ", ".join(y[:4]) + (" ve %d yer daha" % (len(y) - 4) if len(y) > 4 else "")
            bas, acik = self._yazi(b["baslik"], "dosyaAd"), self._yazi("%s\n%s" % (b["aciklama"], yer), "aciklama")
            if b["duzelt"]:
                kutu = QCheckBox()
                kutu.setAccessibleName(b["baslik"])
                kutu.setCursor(Qt.PointingHandCursor)
                kutu.toggled.connect(lambda _x: self._yenile())
                g.addWidget(kutu, r, 0, Qt.AlignTop)
                self.kutular.append((kutu, b))
                bas.setCursor(Qt.PointingHandCursor)
                bas.mousePressEvent = lambda _e, x=kutu: x.toggle()
                oneri = b["duzelt"][0]
                acik.setText(acik.text() + "\nDüzeltilirse: %s hücresi %s" % (oneri[1], oneri[2] if isinstance(oneri[2], str) else sayi_yazisi(oneri[2], 6)))
            else:
                g.addWidget(self._yazi("•", "aciklama"), r, 0, Qt.AlignTop | Qt.AlignHCenter)
            sag = QVBoxLayout()
            sag.setSpacing(2)
            sag.addWidget(bas)
            sag.addWidget(acik)
            g.addLayout(sag, r, 1)
            r += 1
        return k

    def _sonuc_karti(self):
        k, g = self._kart()
        for c, ad in enumerate(("", "Excel'deki hali", "İşaretlilerle")):
            e = self._yazi(ad, "alanEtiket")
            e.setAlignment(Qt.AlignRight if c else Qt.AlignLeft)
            g.addWidget(e, 0, c)
        self.once = denetim.sonuclar(self.paket, self.tanim["ekranlar"])
        for r, x in enumerate(self.once, 1):
            a, b = QLabel(self._deger(x)), QLabel()
            for c, w in ((1, a), (2, b)):
                w.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
                g.addWidget(w, r, c)
            g.addWidget(QLabel(x[0]), r, 0)
            self.sonuc_yazilari.append(b)
        g.setColumnStretch(0, 1)
        g.setColumnMinimumWidth(1, 130)
        g.setColumnMinimumWidth(2, 130)
        return k

    @staticmethod
    def _deger(x):
        _ad, v, yuzde, birim = x
        if v is None:
            return "hesaplanamıyor"
        return "%" + sayi_yazisi(v * 100, 2, sade=False) if yuzde else sayi_yazisi(v, 4, sade=False) + (" " + birim if birim else "")

    # ------------------------------------------------------------------
    def _secili(self):
        return [b for k, b in self.kutular if k.isChecked()]

    def _hepsini_sec(self):
        ac = len(self._secili()) < len(self.kutular)
        for k, _b in self.kutular:
            k.blockSignals(True)
            k.setChecked(ac)
            k.blockSignals(False)
        self._yenile()

    def _yenile(self):
        s = self._secili()
        self.tamam.setText("Onayla, %d düzeltmeyi uygula" % len(s) if s else "Onayla")
        if self.kutular:
            self.hepsi.setText("İşaretleri kaldır" if len(s) == len(self.kutular) else "Hepsini işaretle")
        if not self.sonuc_yazilari:
            return
        yeni = denetim.sonuclar(self.paket, self.tanim["ekranlar"], s) if s else self.once
        for w, a, b in zip(self.sonuc_yazilari, self.once, yeni):
            fark = self._deger(a) != self._deger(b)
            w.setText(self._deger(b))
            w.setStyleSheet("font-weight: 600; color: %s" % RENK["vurgu"] if fark else "")

    def onay(self):
        return {"duzeltmeler": self._secili(), "basliklar": {k: w.text().strip() for k, (w, ilk) in self.adlar.items() if w.text().strip() and w.text().strip() != ilk}}
