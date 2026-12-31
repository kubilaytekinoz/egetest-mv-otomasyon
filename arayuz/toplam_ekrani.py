# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# TOPLAM BELİRSİZLİK EKRANI   (JSON'da "tur": "toplam")
# Veri girilmez. BELİRSİZLİK ve ÖRN.BELİRSİZLİK sayfalarındaki bütçeyi gösterir:
# her bileşenin değeri ve toplama katkısı (u² payı). Bileşene tıklayınca geldiği adım açılır.
# ---------------------------------------------------------------------------
import re

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QLabel, QFrame, QGridLayout, QProgressBar, QPushButton

from .veri_ekrani import EkranIskeleti, sayi_yazisi


class ToplamEkrani(EkranIskeleti):

    def __init__(self, tanim, belge, parent=None):
        super().__init__(tanim, belge, parent)
        self.onceki_adimlar = []         # metot sayfası doldurur
        self.butce_parcalari = []        # [(bütçe, [(hücre, değer, çubuk, pay)], birleşik, genişletilmiş)]
        self.uyari = QLabel()
        self.uyari.setObjectName("uyariKart")
        self.uyari.setWordWrap(True)
        self.ekle(self.uyari)
        for i, b in enumerate(tanim["butceler"]):
            if i:
                self._kok.addSpacing(20)
            self.ekle(self._kart(b))
        self._iskeleti_bitir()
        self.yukle()

    def _kart(self, b):
        kart = QFrame()
        kart.setObjectName("kart")
        g = QGridLayout(kart)
        g.setContentsMargins(20, 16, 20, 16)
        g.setHorizontalSpacing(16)
        g.setVerticalSpacing(10)
        g.setColumnStretch(1, 1)
        g.setColumnMinimumWidth(0, 250)
        bas = QLabel(b["baslik"])
        bas.setObjectName("bolumBaslik")
        g.addWidget(bas, 0, 0, 1, 2)
        for c, ad in ((2, "Pay"), (3, "u(X)/x")):
            e = QLabel(ad)
            e.setObjectName("alanEtiket")
            e.setAlignment(Qt.AlignRight | Qt.AlignBottom)
            g.addWidget(e, 0, c)
        satirlar = []
        for i, r in enumerate(range(b["satirlar"][0], b["satirlar"][1] + 1), 1):
            ad = QPushButton(str(self.belge.deger(b["sayfa"], "B%d" % r) or ""))
            ad.setObjectName("metinDugme")
            ad.setStyleSheet("text-align: left; padding: 3px 0;")
            kaynak, sutun = self._kaynak(b["sayfa"], "D%d" % r)
            adim = self.tanim["adimlar"].get("%s!%s" % (kaynak, sutun)) or self.tanim["adimlar"].get(kaynak)     # aynı sayfada iki tablo olabilir
            ad.setToolTip(("Geldiği adımı aç (%s sayfası)" if adim else "%s sayfasından gelir; programda henüz adımı yok") % kaynak)
            ad.setCursor(Qt.PointingHandCursor if adim else Qt.ArrowCursor)
            ad.clicked.connect(lambda _=False, x=adim: self._adimi_ac(x))
            cubuk = QProgressBar()
            cubuk.setObjectName("payCubugu")
            cubuk.setRange(0, 1000)
            cubuk.setTextVisible(False)
            pay, deger = QLabel(), QLabel()
            for x, en in ((pay, 48), (deger, 64)):
                x.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
                x.setMinimumWidth(en)
            pay.setObjectName("sonucAd")
            g.addWidget(ad, i, 0)
            g.addWidget(cubuk, i, 1)
            g.addWidget(pay, i, 2)
            g.addWidget(deger, i, 3)
            satirlar.append(("D%d" % r, deger, cubuk, pay))
        n = len(satirlar) + 1
        c = QFrame()
        c.setObjectName("ayirici")
        g.addWidget(c, n, 0, 1, 4)
        a = QLabel("Birleşik Belirsizlik")
        a.setObjectName("sonucAd")
        bir = QLabel()
        bir.setAlignment(Qt.AlignRight)
        a2 = QLabel("Genişletilmiş Belirsizlik")
        a2.setObjectName("formAlanAd")
        gen = QLabel()
        gen.setObjectName("butceSonuc")
        gen.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        g.addWidget(a, n + 1, 0)
        g.addWidget(bir, n + 1, 2, 1, 2)
        g.addWidget(a2, n + 2, 0)
        g.addWidget(gen, n + 2, 1, 1, 3)
        self.butce_parcalari.append((b, satirlar, bir, gen))
        return kart

    def _kaynak(self, sayfa, hucre):
        """Değerin geldiği asıl sayfa ve sütun. Bütçe diğer bütçeden okuyorsa (=BELİRSİZLİK!D6 ya da =D6) oradan devam edilir."""
        butceler = {b["sayfa"] for b in self.tanim["butceler"]}
        for _ in range(4):
            f = self.belge.hesap.formuller.get((sayfa, hucre), "")
            m = re.match(r"^=(?:'?([^'!]+)'?!)?\$?([A-Z]+)\$?(\d+)(?:/100)?$", f)
            if not m:
                break
            sayfa, hucre = m.group(1) or sayfa, m.group(2) + m.group(3)
            if sayfa not in butceler:
                break
        return sayfa, re.match("[A-Z]+", hucre).group(0)

    def _adimi_ac(self, kimlik):
        e = next((x for x in self.onceki_adimlar if x.tanim.get("id") == kimlik), None)
        if e is not None:
            sayfa = self.parent()
            while sayfa is not None and not hasattr(sayfa, "_goster"):
                sayfa = sayfa.parent()
            if sayfa is not None:
                sayfa._goster(e)

    # ------------------------------------------------------------------
    def yukle(self):
        self.sonuclari_yenile()

    def girisler(self):
        return {}

    def _eksikler(self):
        return [e for e in self.onceki_adimlar if e.tanim["dosya"] == "mv" and e.tanim["id"] != "word" and e.durum()[0] != "uygun"]

    def sonuclari_yenile(self):
        self.belge.hesap.sonuc.clear()
        for b, satirlar, bir, gen in self.butce_parcalari:
            d = [self.belge.deger(b["sayfa"], h) for h, *_ in satirlar]
            sayi = [x if isinstance(x, (int, float)) else None for x in d]
            top = sum(x * x for x in sayi if x is not None)
            tam = all(sayi)            # 0 da eksik demektir: o adım henüz doldurulmamış
            for x, (_h, deger, cubuk, pay) in zip(sayi, satirlar):
                p = x * x / top if tam else 0
                deger.setText(sayi_yazisi(x, 4, sade=False) if x else "–")
                cubuk.setValue(round(p * 1000))
                pay.setText("–" if not tam else "< %1" if p < 0.005 else "%" + sayi_yazisi(p * 100, 0))
            v = [self.belge.deger(b["sayfa"], b[k]) for k in ("birlesik", "genisletilmis")]
            bir.setText(sayi_yazisi(v[0], 4, sade=False) if tam else "–")
            gen.setText("%" + sayi_yazisi(v[1] * 100, 1, sade=False) if tam else "–")
        self._sonuclari_goster()
        eksik = self._eksikler()
        self.uyari.setVisible(bool(eksik))
        self.uyari.setText("Bu sonuç henüz kesin değil. Bakılması gereken adımlar: %s."
                           % ", ".join(e.tanim["baslik"] for e in eksik))

    def durum(self):
        if any(not isinstance(self.belge.deger(b["sayfa"], b["genisletilmis"]), (int, float)) for b in self.tanim["butceler"]):
            return "bos", "Önceki adımlar bekleniyor"
        n = len(self._eksikler())
        if n:
            return "eksik", "Kesin değil, %d adıma bakılmalı" % n
        return "uygun", "Hesaplandı"
