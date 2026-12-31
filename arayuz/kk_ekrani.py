# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# KALİTE KONTROL KARTI   (JSON'da "tur": "kk")
#   1) İlk değerler TÜ'nün orta derişiminden (ör. 50 mg/L) kendiliğinden gelir: değer, personel, tarih.
#      Xort, s ve limitler SADECE bunlardan hesaplanır (D9, E9 formüllerinin aralığı bu değerlerdir).
#   2) Sonraki gözlemler bu ekrandan girilir; limitleri değiştirmez, limitlere göre denetlenir.
# Kart yaşayan tek bir dosyadır; "yeni kopya" ayarında bile üzerine yazılır (cekirdek/belge.py).
# Kartta sonraki gözlem varken TÜ değişirse limitler kendiliğinden değişmez, kullanıcıya sorulur.
# ---------------------------------------------------------------------------
import datetime as dt
import math
import os
import re

from lxml import etree
from PySide6.QtCore import Qt, QPointF, QRectF, QTimer
from PySide6.QtGui import QColor, QPainter, QPen, QFont, QPolygonF
from PySide6.QtWidgets import (QWidget, QLabel, QFrame, QGridLayout, QHBoxLayout, QLineEdit, QPushButton, QToolTip,
                               QComboBox, QToolButton, QTableWidgetItem)

from cekirdek.personel import personel_listesi
from motor import yapi
from .parcalar import ikon, sor, stil_yenile
from .stil import RENK
from .veri_ekrani import (EkranIskeleti, GirisTablosu, KisaltmaKutusu, TarihHucresi, tablo_hazirla, hucre_ogesi,
                          sayi_yazisi, sayi_oku, excel_tarihinden, excel_tarihine, tarih_oku)

ACIKLAMALAR = ["", "kalite kontrol", "ara kontrol"]       # karttaki örnek açıklamalar; başka yazı da yazılabilir
DURUM_YAZISI = {"uygun": "Limit içinde", "uyari": "Uyarı bölgesi", "disi": "Kontrol dışı"}


def guzel_eksen(lo, hi):
    """Değerleri rahatça içine alan yuvarlak eksen: (en az, en çok, adım)"""
    pay = (hi - lo) * .12 or abs(hi) * .02 or 1
    ham = (hi - lo + 2 * pay) / 5
    us = 10 ** math.floor(math.log10(ham))
    adim = next(k * us for k in (1, 2, 2.5, 5, 10) if k * us >= ham * .999)
    a, b = math.floor((lo - pay) / adim) * adim, math.ceil((hi + pay) / adim) * adim
    return (max(a, 0.0) if lo >= 0 else a), b, adim


PERSONEL = 12      # L sütunu


class KontrolGrafigi(QWidget):
    """Kontrol kartı: gözlemler, ortalama, uyarı (±2s) ve kontrol (±3s) çizgileri. Noktanın üstüne gelince ayrıntı."""
    SOL, SAG, UST, ALT = 56, 92, 26, 30

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setMinimumSize(520, 290)
        self.setMouseTracking(True)
        self.noktalar, self.n_ref, self.lim, self.odak = [], 0, {}, None      # noktalar: [(no, x, durum, ipucu)]

    def yaz(self, noktalar, n_ref, lim):
        self.noktalar, self.n_ref, self.lim, self.odak = noktalar, n_ref, lim, None
        self.update()

    def _olcek(self):
        y = [n[1] for n in self.noktalar] + list(self.lim.values())
        a, b, adim = guzel_eksen(min(y), max(y))
        n = max(10, max(k[0] for k in self.noktalar))
        r = QRectF(self.SOL, self.UST, self.width() - self.SOL - self.SAG, self.height() - self.UST - self.ALT)
        return r, a, b, adim, n, (lambda i: r.left() + (i - .5) / n * r.width()), (lambda v: r.bottom() - (v - a) / (b - a) * r.height())

    def paintEvent(self, _e):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        kucuk = QFont(self.font())
        kucuk.setPointSizeF(8.5)
        p.setFont(kucuk)
        if not self.noktalar or not self.lim:
            p.setPen(QColor(RENK["soluk"]))
            p.drawText(self.rect(), Qt.AlignCenter, "Grafik, tekrarüretilebilirlik (TÜ) değerleri tamamlanınca çizilir.")
            return
        r, a, b, adim, n, X, Y = self._olcek()
        # eksen
        ond = max(0, -math.floor(math.log10(adim) + 1e-9)) + (1 if abs(adim * 10 ** max(0, -math.floor(math.log10(adim) + 1e-9)) % 1) > 1e-6 else 0)
        v = a
        while v <= b + adim * .01:
            p.setPen(QPen(QColor(RENK["ince_cizgi"]), 1))
            p.drawLine(QPointF(r.left(), Y(v)), QPointF(r.right(), Y(v)))
            p.setPen(QColor(RENK["soluk"]))
            p.drawText(QRectF(0, Y(v) - 9, self.SOL - 8, 18), Qt.AlignRight | Qt.AlignVCenter, sayi_yazisi(v, ond, sade=False))
            v += adim
        ara = next(k for k in (1, 2, 5, 10, 20) if n / k <= 14)
        for i in range(1, n + 1):
            if i == 1 or (i % ara == 0 and i > 2):
                p.drawText(QRectF(X(i) - 20, r.bottom() + 6, 40, 16), Qt.AlignCenter, str(i))
        # validasyon değerleri ile sonraki gözlemler arası
        if self.n_ref and len(self.noktalar) and self.noktalar[-1][0] > self.n_ref:
            x = (X(self.n_ref) + X(self.n_ref + 1)) / 2
            p.setPen(QPen(QColor(RENK["kutu_cizgi"]), 1))
            p.drawLine(QPointF(x, 4), QPointF(x, r.bottom()))
            p.setPen(QColor(RENK["soluk"]))
            if x - r.left() > 90:
                p.drawText(QRectF(r.left(), 3, x - r.left() - 8, 16), Qt.AlignRight, "Validasyon")
            if r.right() - x > 100:
                p.drawText(QRectF(x + 8, 3, r.right() - x, 16), Qt.AlignLeft, "Sonraki gözlemler")
        # limit çizgileri; adları sağda, üst üste binmeyecek şekilde
        cizgiler = [("ÜKL", RENK["hata"], Qt.SolidLine), ("ÜUL", RENK["uyari"], Qt.DashLine), ("Xort", RENK["ikincil"], Qt.SolidLine),
                    ("AUL", RENK["uyari"], Qt.DashLine), ("AKL", RENK["hata"], Qt.SolidLine)]
        alt = -100.0
        for ad, renk, tur in cizgiler:
            y = Y(self.lim[ad])
            p.setPen(QPen(QColor(renk), 1.2, tur))
            p.drawLine(QPointF(r.left(), y), QPointF(r.right(), y))
            ty = max(y, alt + 15)
            alt = ty
            p.setPen(QColor(RENK["ikincil"]))
            p.drawText(QRectF(r.right() + 8, ty - 9, self.SAG - 8, 18), Qt.AlignLeft | Qt.AlignVCenter,
                       "%s %s" % (ad, sayi_yazisi(self.lim[ad], ondalik_sec(self.lim), sade=False)))
        # gözlemler
        p.setPen(QPen(QColor(RENK["vurgu"]), 1.6))
        p.setBrush(Qt.NoBrush)
        p.drawPolyline(QPolygonF([QPointF(X(i), Y(v)) for i, v, *_ in self.noktalar]))
        for k, (i, v, d, _t) in enumerate(self.noktalar):
            renk = {"uyari": RENK["uyari"], "disi": RENK["hata"]}.get(d, RENK["vurgu"])
            p.setPen(QPen(QColor(RENK["yuzey"]), 1.5))
            p.setBrush(QColor(renk))
            y = 6 if k == self.odak else 5 if d != "uygun" else 4
            p.drawEllipse(QPointF(X(i), Y(v)), y, y)

    def mouseMoveEvent(self, e):
        if not self.noktalar or not self.lim:
            return
        _r, _a, _b, _ad, _n, X, Y = self._olcek()
        k = min(range(len(self.noktalar)), key=lambda j: abs(X(self.noktalar[j][0]) - e.position().x()))
        i, v, _d, t = self.noktalar[k]
        yakin = abs(X(i) - e.position().x()) < 14
        yeni = k if yakin else None
        if yeni != self.odak:
            self.odak = yeni
            self.update()
            if yakin:
                QToolTip.showText(self.mapToGlobal(QPointF(X(i) + 8, Y(v) - 46).toPoint()), t, self)
            else:
                QToolTip.hideText()

    def leaveEvent(self, _e):
        self.odak = None
        self.update()


def ondalik_sec(lim):
    """Limitler birbirinden ayırt edilecek kadar ondalık (s = 0,37 -> 2 ; s = 0,004 -> 4)"""
    s = abs(lim["ÜKL"] - lim["Xort"]) / 3
    return 2 if s <= 0 or s >= .1 else min(5, 1 - math.floor(math.log10(s)))


class _GozlemTablosu(GirisTablosu):
    """Yapıştırılan blok satır sayısını aşarsa ekran yeni satır açar."""

    def __init__(self, ekran):
        super().__init__()
        self.ekran = ekran

    def yapistir(self, metin):
        gereken = max(0, self.currentRow()) + len(metin.replace("\r", "").rstrip("\n").split("\n"))
        r, c = max(0, self.currentRow()), max(1, self.currentColumn())
        if gereken > self.rowCount():
            self.ekran.satir_ekle(gereken - self.rowCount())
            self.setCurrentCell(r, c)
        super().yapistir(metin)


class KKEkrani(EkranIskeleti):
    SUTUNLAR = [{"baslik": "No", "tur": "salt"}, {"baslik": "Gözlem (X)", "tur": "giris"},
                {"baslik": "Personel", "tur": "personel", "genislik": 100}, {"baslik": "Tarih", "tur": "tarih"},
                {"baslik": "Açıklama", "tur": "metin", "genislik": 142}, {"baslik": "Durum", "tur": "metin", "genislik": 116},
                {"baslik": "", "tur": "metin", "genislik": 40}]

    def __init__(self, tanim, belge, parent=None):
        super().__init__(tanim, belge, parent)
        self.sayfa, self.ilk, self.kapasite = tanim["sayfa"], tanim["ilk_satir"], tanim["son_satir"] - tanim["ilk_satir"] + 1
        self._onceki, self._tu, self._tu_degisti, self._gercek_elle = [], None, False, False
        self.referans, self.sonraki, self.fark = [], [], None
        kok = self._kok

        kart = QFrame()
        kart.setObjectName("bilgiKart")
        g = QGridLayout(kart)
        g.setContentsMargins(20, 14, 20, 16)
        g.setHorizontalSpacing(16)
        g.setVerticalSpacing(4)
        self.deney, self.metod, self.madde, self.gercek = QLineEdit(), QLineEdit(), QLineEdit(), QLineEdit()
        for r, c, en, ad, w in ((0, 0, 1, "Deney adı", self.deney), (0, 1, 2, "Metot", self.metod),
                                (2, 0, 2, "Referans standart malzeme", self.madde), (2, 2, 1, "Gerçek değer (mg/L)", self.gercek)):
            e = QLabel(ad)
            e.setObjectName("alanEtiket")
            g.addWidget(e, r, c, 1, en)
            w.setFixedHeight(34)
            g.addWidget(w, r + 1, c, 1, en)
            g.setRowMinimumHeight(r, 22)
        for c, k in ((0, 5), (1, 3), (2, 2)):
            g.setColumnStretch(c, k)
        for w in (self.deney, self.metod, self.madde):
            w.textEdited.connect(lambda _t: self._degisti())
        self.gercek.setObjectName("degerKutusu")
        self.gercek.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.gercek.textEdited.connect(self._gercek_yazildi)
        self.ekle(kart)
        kok.addSpacing(14)

        # ---- TÜ ile kart farklıysa ----
        self.uyari_kart = QFrame()
        self.uyari_kart.setObjectName("uyariKart")
        ul = QHBoxLayout(self.uyari_kart)
        ul.setContentsMargins(12, 8, 8, 8)
        self.uyari = QLabel()
        self.uyari.setWordWrap(True)
        ul.addWidget(self.uyari, 1)
        self.al_dugme = QPushButton("TÜ değerlerini al", self.uyari_kart)
        self.al_dugme.setObjectName("ikinciDugme")
        self.al_dugme.setCursor(Qt.PointingHandCursor)
        self.al_dugme.clicked.connect(self._tu_al)
        ul.addWidget(self.al_dugme)
        self.ekle(self.uyari_kart)
        kok.addSpacing(6)

        gk = QFrame()
        gk.setObjectName("kart")
        gl = QHBoxLayout(gk)
        gl.setContentsMargins(8, 12, 4, 8)
        self.grafik = KontrolGrafigi()
        gl.addWidget(self.grafik)
        self.ekle(gk)
        kok.addSpacing(22)

        # ---- sonraki gözlemler ----
        ust = QWidget()
        sl = QHBoxLayout(ust)
        sl.setContentsMargins(0, 0, 0, 0)
        b = QLabel("Sonraki gözlemler")
        b.setObjectName("bolumBaslik")
        sl.addWidget(b)
        sl.addStretch(1)
        self.ekle_dugme = QPushButton("Gözlem ekle", ust)
        self.ekle_dugme.setObjectName("ikinciDugme")
        self.ekle_dugme.setIcon(ikon("arti", RENK["vurgu"]))
        self.ekle_dugme.setCursor(Qt.PointingHandCursor)
        self.ekle_dugme.clicked.connect(self._ekle_tikla)
        sl.addWidget(self.ekle_dugme)
        self.ekle(ust)
        kok.addSpacing(4)
        self.tablo = _GozlemTablosu(self)
        self.tablo.setEditTriggers(self.tablo.EditTrigger.AllEditTriggers)
        self.tablo.itemChanged.connect(self._hucre_degisti)
        self.tablo.yaziliyor.connect(self.degisti)
        self.ekle(self.tablo)
        self.ipucu = QLabel()
        self.ipucu.setObjectName("ipucu")
        self.ipucu.setWordWrap(True)
        self.ekle(self.ipucu)
        kok.addSpacing(20)

        # ---- validasyondan gelenler ----
        self.ref_dugme = QPushButton()
        self.ref_dugme.setObjectName("metinDugme")
        self.ref_dugme.setCursor(Qt.PointingHandCursor)
        self.ref_dugme.setStyleSheet("text-align: left; padding: 4px 0;")
        self.ref_dugme.clicked.connect(self._ref_ac_kapa)
        self.ekle(self.ref_dugme)
        self.ref_tablo = GirisTablosu()
        self.ref_tablo.setVisible(False)
        self.ekle(self.ref_tablo)
        self._iskeleti_bitir()
        self.yukle()

    # ------------------------------------------------------------------
    # TÜ ekranıyla bağ
    # ------------------------------------------------------------------
    @property
    def onceki_adimlar(self):
        return self._onceki

    @onceki_adimlar.setter
    def onceki_adimlar(self, ekranlar):          # metot sayfası bütün adımları kurunca verir
        self._onceki = ekranlar
        self._tu = next((e for e in ekranlar if e.tanim.get("id") == "tu"), None)
        if self._tu is not None:
            self._tu.degisti.connect(self._tu_yazildi)
        self._esitle()

    def _tu_yazildi(self):
        self._tu_degisti = True

    def _tu_degerleri(self):
        """TÜ tamamsa orta derişimin değerleri, Excel'deki sırayla; değilse None."""
        t = self._tu
        if t is None or not t.analistler:
            return None
        s = self.tanim["seviye"]
        out = [{"x": x, "kisa": k, "tarih": g, "aciklama": None}
               for a, k in enumerate(t.analistler) for x, g in zip(t._liste(s, a), t._liste("tarih", a))]
        return out if all(k["x"] is not None for k in out) else None

    def _tu_derisimi(self):
        m = re.match(r"\s*(\d+(?:[.,]\d+)?)", self._tu.seviye_adlari[self.tanim["seviye"]]) if self._tu else None
        return float(m.group(1).replace(",", ".")) if m else None

    @staticmethod
    def _ayni(a, b):
        return len(a) == len(b) and all(x["x"] is not None and abs(x["x"] - y["x"]) < 1e-9 and (x["kisa"] or "") == (y["kisa"] or "")
                                        and x["tarih"] == y["tarih"] for x, y in zip(a, b))

    def _esitle(self):
        """TÜ'deki güncel değerleri karta yansıtır (gerekiyorsa sorar)."""
        t = self._tu_degerleri()
        if t is None:
            self.fark = None if self._tu is None else "eksik"
        elif self._ayni(self.referans, t):
            self.fark = None
        elif not self.referans or (self._tu_degisti and not self.sonraki):
            self._referans_yap(t)
        else:
            self.fark = "degisti"
        if not self.referans and not self._gercek_elle and self._tu_derisimi():
            self._gercek_yaz(self._tu_derisimi())

    def _referans_yap(self, t):
        if len(t) + len(self.sonraki) > self.kapasite:
            self.fark = "sigmiyor"
            return
        self.referans, self.fark = t, None
        if not self._gercek_elle and self._tu_derisimi():
            self._gercek_yaz(self._tu_derisimi())
        self._tablolari_kur()

    def _tu_al(self):
        t = self._tu_degerleri()
        if t is None or (self.sonraki and not sor(
                self, "TÜ değerleri karta alınsın mı?", "Kartın ortalaması ve limitleri yeni değerlerle değişir; "
                "sonraki %d gözlem yeni limitlere göre denetlenir." % len(self.sonraki), "Al")):
            return
        self._referans_yap(t)
        self._degisti()

    # ------------------------------------------------------------------
    # Excel
    # ------------------------------------------------------------------
    def _son_ref_satiri(self):
        """D9 formülündeki aralığın son satırı: =AVERAGE(B9:B29) -> 29"""
        m = self._desen().search(self.belge.hesap.formuller.get((self.sayfa, self.tanim["aralik_hucreleri"][0]), ""))
        if not m:
            raise ValueError("Kalite kontrol kartı beklenen şablonda değil: %s hücresinde AVERAGE(B%d:B..) formülü yok."
                             % (self.tanim["aralik_hucreleri"][0], self.ilk))
        return int(m.group(2))

    def _desen(self):
        return re.compile(r"(\$?B\$?%d:\$?B\$?)(\d+)" % self.ilk)

    def yukle(self):
        self._yukleniyor = True
        d = lambda h: self.belge.deger(self.sayfa, h)      # noqa: E731
        b = self.tanim["basliklar"]
        for w, k in ((self.deney, "deney"), (self.metod, "metod"), (self.madde, "madde")):
            w.setText(str(d(b[k]) or ""))
            w.setCursorPosition(0)
        self._gercek_yaz(d("C%d" % self.ilk))
        son = self._son_ref_satiri()
        kayit = lambda r: {"x": d("B%d" % r), "kisa": str(d("L%d" % r) or "").strip() or None,     # noqa: E731
                           "tarih": excel_tarihinden(d("M%d" % r)), "aciklama": str(d("N%d" % r) or "").strip() or None}
        hepsi = [kayit(r) for r in range(self.ilk, self.ilk + self.kapasite)]
        if self.tanim.get("birlesik_personel"):        # kısaltma birleşik hücrenin sadece ilk satırında durur
            for a, b in yapi.dikey_birlesimler(self.belge.paket, self.sayfa, PERSONEL, self.ilk, self.ilk + self.kapasite - 1):
                for r in range(a + 1, b + 1):
                    hepsi[r - self.ilk]["kisa"] = hepsi[a - self.ilk]["kisa"]
        n = son - self.ilk + 1
        self.referans = hepsi[:n] if all(k["x"] is not None for k in hepsi[:n]) else []
        kalan = hepsi[n:]
        while kalan and all(kalan[-1][a] is None for a in ("x", "kisa", "tarih")):
            kalan.pop()
        self.sonraki = kalan
        self._dosyada = self._hucreler()               # kaydederken sadece gerçekten değişen kart yazılsın
        self._dosyada_n, self._dosyada_sonraki = len(self.referans), len(self.sonraki)
        self._tu_degisti = self._gercek_elle = False
        self.hatali.clear()
        self._yukleniyor = False
        self._tablolari_kur()
        if self._tu is not None:
            self.sonuclari_yenile()

    def _hucreler(self):
        """Ekrandaki kartın Excel karşılığı: {(sayfa, hücre): değer}"""
        s, b, out = self.sayfa, self.tanim["basliklar"], {}
        for w, k in ((self.deney, "deney"), (self.metod, "metod"), (self.madde, "madde")):
            out[(s, b[k])] = w.text().strip() or None
        v = self.gercek_deger()
        satirlar = self.referans + self.sonraki
        for i in range(self.kapasite):
            r = self.ilk + i
            if not self.referans:                 # ilk değerler yokken gözlem hücrelerine hiç dokunulmaz
                out[(s, "C%d" % r)] = v
                continue
            k = satirlar[i] if i < len(satirlar) else {"x": None, "kisa": None, "tarih": None, "aciklama": None}
            out.update({(s, "B%d" % r): k["x"], (s, "C%d" % r): v, (s, "L%d" % r): k["kisa"], (s, "M%d" % r): k["tarih"]})
            if self.tanim.get("birlesik_personel") and 0 < i < len(self.referans) and k["kisa"] == satirlar[i - 1]["kisa"]:
                out[(s, "L%d" % r)] = None
            # N sütununda ilk satırlarda kısaltma açıklamaları var; sadece sonraki gözlemlerin satırları bizim
            if i >= len(self.referans) and i < len(satirlar):
                out[(s, "N%d" % r)] = k["aciklama"]
        # bazı kartlarda gerçek değer =C9 diye üst satırdan gelir; formüllü hücre kendisi güncellenir, yazılmaz
        return {k: v for k, v in out.items() if k not in self.belge.hesap.formuller}

    def _personeli_birlestir(self):
        """Aynı kişinin art arda gelen ilk değerleri L sütununda tek birleşik hücre olur (TÜ'deki kişi ve gün sayısına göre)."""
        if not self.tanim.get("birlesik_personel") or not self.referans:
            return
        bloklar, bas, kisi = [], 0, [k["kisa"] for k in self.referans]
        for i in range(1, len(kisi) + 1):
            if i == len(kisi) or kisi[i] != kisi[bas]:
                if i - bas > 1:
                    bloklar.append((self.ilk + bas, self.ilk + i - 1))
                bas = i
        p, son = self.belge.paket, self.ilk + self.kapasite - 1
        if bloklar != yapi.dikey_birlesimler(p, self.sayfa, PERSONEL, self.ilk, son):
            yapi.dikey_birlestir(p, self.sayfa, PERSONEL, self.ilk, son, bloklar)

    def _araligi_ayarla(self):
        """Xort ve s, validasyondan gelen değerlerin tamamını kapsasın (Excel'de satır eklenince olacağı gibi)."""
        if not self.referans:
            return
        son = self.ilk + len(self.referans) - 1
        if son == self._son_ref_satiri():
            return
        desen = self._desen()

        def islem(paket):
            yol = paket.sayfalar[self.sayfa]
            for c in paket._xml(yol).iter(yapi.N + "c"):
                f = c.find(yapi.N + "f")
                if c.get("r") in self.tanim["aralik_hucreleri"] and f is not None:
                    f.text = desen.sub(lambda x: x.group(1) + str(son), f.text)
            paket.degisen.add(yol)
        self.belge.yapi_degistir(islem)

    def _dosyadan_farkli(self):
        h = self._hucreler()
        return any(self._dosyada.get(k) != v for k, v in h.items()) or any(k not in h and v is not None for k, v in self._dosyada.items())

    CANLI_KORU = ("_dosyada", "_dosyada_n", "_dosyada_sonraki", "_tu_degisti")

    def canli_hucreler(self):
        return {k: excel_tarihine(v) if isinstance(v, dt.date) else v for k, v in self._hucreler().items()}

    def sayi_sutunlari(self):
        return "BC"

    def canli_sakla(self):
        return dict(super().canli_sakla(), gercek=self.gercek_deger(), elle=self._gercek_elle)

    def canli_yerine_koy(self, durum):
        super().canli_yerine_koy(durum)
        self._gercek_elle = durum["elle"] or self.gercek_deger() != durum["gercek"]

    def girisler(self):
        """Kart değişmediyse {} döner; metot sayfası o zaman dosyaya hiç dokunmaz."""
        self._esitle()
        if not self._dosyadan_farkli():
            # önceki sürümün kaydettiği kartta yazdırma alanı / grafik işareti düzelmemişse bu kayıtta düzelsin
            if os.path.exists(self.belge.calisma_dosyasi_yolu()) and self._gorunumu_duzelt():
                return self._hucreler()
            return {}
        self._araligi_ayarla()
        self._personeli_birlestir()
        h = self._hucreler()
        # eskiden gözlem olan satır artık değilse açıklaması da silinsin
        h.update({k: None for k in self._dosyada if k not in h})
        self.belge.onizle(self.onizleme_girisleri())
        self._grafik_ekseni()
        self._gorunumu_duzelt()
        return h

    def _gorunumu_duzelt(self):
        """Şablonda yazdırma alanı 20. değerde bitiyor ve grafikte 21. nokta elle kırmızı çarpı yapılmış; ikisi de hesabı etkilemez."""
        p, degisti = self.belge.paket, False
        son = self.ilk + len(self.referans) + len(self.sonraki) - 1
        for dn in p._xml("xl/workbook.xml").iter(yapi.N + "definedName"):
            m = re.match(r"^('?%s'?!\$A\$1:\$[A-Z]+\$)(\d+)$" % re.escape(self.sayfa), dn.text or "") if dn.get("name") == "_xlnm.Print_Area" else None
            if m and int(m.group(2)) < son:
                dn.text = m.group(1) + str(son)
                p.degisen.add("xl/workbook.xml")
                degisti = True
        C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
        for yol in [a for a in p.parcalar if re.match(r"xl/charts/chart\d+\.xml$", a)]:
            kok = etree.fromstring(p.parcalar[yol])
            nokta = list(kok.iter(C + "dPt"))
            for x in nokta:
                x.getparent().remove(x)
            if nokta:
                p.parca_yaz(yol, etree.tostring(kok, xml_declaration=True, encoding="UTF-8", standalone=True))
                degisti = True
        return degisti

    def onizleme_girisleri(self):
        self._araligi_ayarla()
        return {k: excel_tarihine(v) if isinstance(v, dt.date) else v for k, v in self._hucreler().items()}

    def _grafik_ekseni(self):
        """Excel'deki grafiğin dikey ekseni 48-52'ye sabitlenmiş. Değerler bu aralığa sığıyorsa dokunulmaz;
        sığmıyorsa (başka derişim) eksen değerlere göre ayarlanır. 50'den çok gözlemde yatay eksen uzatılır."""
        lim, x = self.limitler(), [k["x"] for k in self.referans + self.sonraki if k["x"] is not None]
        if not lim or not x:
            return
        y = x + list(lim.values()) + ([self.gercek_deger()] if self.gercek_deger() is not None else [])
        C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
        p = self.belge.paket
        for yol in [a for a in p.parcalar if re.match(r"xl/charts/chart\d+\.xml$", a)]:
            kok = etree.fromstring(p.parcalar[yol])
            degisti = False
            for e in kok.iter(C + "valAx"):
                olcek = e.find(C + "scaling")
                en_az, en_cok = olcek.find(C + "min"), olcek.find(C + "max")
                if e.find(C + "axPos").get("val") == "l" and en_az is not None and en_cok is not None:
                    a, b = float(en_az.get("val")), float(en_cok.get("val"))
                    if min(y) < a or max(y) > b or (max(y) - min(y)) < (b - a) * .15:
                        a, b, adim = guzel_eksen(min(y), max(y))
                        en_az.set("val", "%.10g" % a)
                        en_cok.set("val", "%.10g" % b)
                        bicim = e.find(C + "numFmt")
                        if bicim is not None and adim < .01:
                            bicim.set("formatCode", "0." + "0" * min(6, 1 - math.floor(math.log10(adim))))
                        degisti = True
                elif e.find(C + "axPos").get("val") == "b" and en_cok is not None \
                        and len(self.referans) + len(self.sonraki) > float(en_cok.get("val")):
                    en_cok.set("val", str(self.kapasite + 4 - self.kapasite % 5))
                    degisti = True
            if degisti:
                p.parca_yaz(yol, etree.tostring(kok, xml_declaration=True, encoding="UTF-8", standalone=True))

    # ------------------------------------------------------------------
    # Değerler
    # ------------------------------------------------------------------
    def gercek_deger(self):
        try:
            return self._gercek[1] if self.gercek.text() == self._gercek[0] else sayi_oku(self.gercek.text())
        except ValueError:
            return None

    def _gercek_yaz(self, v):
        v = v if isinstance(v, (int, float)) else None
        self._gercek = (sayi_yazisi(v, 6).strip() if v is not None else "", v)
        self.gercek.setText(self._gercek[0])
        stil_yenile(self.gercek, hatali=False)

    def derisim_degisti(self, eski, yeni):
        """Orta derişim değişti: gerçek değer eskisiyle aynıysa yenisi yazılır. Karta sonradan kontrol ölçümü eklendiyse dokunulmaz,
        o ölçümler eski derişimdedir. Döner: değişti mi"""
        v = self._gercek[1]
        if self.sonraki or self._gercek_elle or not isinstance(v, (int, float)) or abs(v - eski) > 1e-9 or v == yeni:
            return False
        self._gercek_yaz(yeni)
        self.sonuclari_yenile()
        return True

    def _gercek_yazildi(self, t):
        self._gercek_elle = True
        try:
            sayi_oku(t)
            self.hatali.discard("gercek")
        except ValueError:
            self.hatali.add("gercek")
        stil_yenile(self.gercek, hatali="gercek" in self.hatali)
        self._degisti()

    def limitler(self):
        if not self.referans:
            return {}
        d = {ad: self.belge.deger(self.sayfa, "%s%d" % (c, self.ilk)) for ad, c in
             (("Xort", "D"), ("AUL", "F"), ("ÜUL", "G"), ("AKL", "H"), ("ÜKL", "I"))}
        return d if all(isinstance(v, (int, float)) for v in d.values()) else {}

    @staticmethod
    def denetle(x, lim):
        if x is None or not lim:
            return None
        if x < lim["AKL"] or x > lim["ÜKL"]:
            return "disi"
        return "uyari" if x < lim["AUL"] or x > lim["ÜUL"] else "uygun"

    # ------------------------------------------------------------------
    # Tablolar
    # ------------------------------------------------------------------
    def _tablolari_kur(self):
        self._yukleniyor = True
        t = self.tablo
        t.clearContents()
        tablo_hazirla(t, self.SUTUNLAR, len(self.sonraki))
        kisiler = [(p["kisa"], p["ad"]) for p in personel_listesi(self.ayarlar)]
        for r, k in enumerate(self.sonraki):
            t.setItem(r, 0, hucre_ogesi(str(len(self.referans) + r + 1), "salt", sola=True))
            t.setItem(r, 1, hucre_ogesi(sayi_yazisi(k["x"], 6).strip() if k["x"] is not None else "", "giris"))
            p = KisaltmaKutusu()
            p.setObjectName("hucreSecim")
            p.addItem("Seçin", None)
            for kisa, ad in kisiler + ([(k["kisa"], k["kisa"])] if k["kisa"] and k["kisa"] not in dict(kisiler) else []):
                p.addItem("%s  –  %s" % (kisa, ad) if kisa != ad else kisa, kisa)
            p.setCurrentIndex(max(0, p.findData(k["kisa"])))
            p.activated.connect(lambda _i, x=k, w=p: self._alan(x, "kisa", w.currentData()))
            t.setCellWidget(r, 2, p)
            g = TarihHucresi(k["tarih"])
            k["tarih"] = k["tarih"] or tarih_oku(g)
            g.dateChanged.connect(lambda _d, x=k, w=g: self._alan(x, "tarih", tarih_oku(w)))
            t.setCellWidget(r, 3, g)
            a = QComboBox()
            a.setObjectName("hucreSecim")
            a.setEditable(True)
            a.addItems(ACIKLAMALAR)
            a.setCurrentText(k["aciklama"] or "")
            a.editTextChanged.connect(lambda m, x=k: self._alan(x, "aciklama", m.strip() or None))
            t.setCellWidget(r, 4, a)
            t.setItem(r, 5, hucre_ogesi("", "salt", sola=True))
            s = QToolButton()
            s.setObjectName("ikonDugme")
            s.setIcon(ikon("carpi"))
            s.setToolTip("Gözlemi sil")
            s.setCursor(Qt.PointingHandCursor)
            s.clicked.connect(lambda _=False, x=r: self._sil(x))
            t.setCellWidget(r, 6, s)
        t.setVisible(bool(self.sonraki))
        rt = self.ref_tablo
        tablo_hazirla(rt, [{"baslik": "No", "tur": "salt"}, {"baslik": "Gözlem (X)", "tur": "salt"}, {"baslik": "Personel", "tur": "personel"},
                           {"baslik": "Tarih", "tur": "tarih"}, {"baslik": "Durum", "tur": "metin", "genislik": 140}], len(self.referans))
        for r, k in enumerate(self.referans):
            for c, (m, sola) in enumerate(((str(r + 1), True), (sayi_yazisi(k["x"], self.tanim.get("ondalik", 2), sade=False), False), (k["kisa"] or "", True),
                                           (k["tarih"].strftime("%d.%m.%Y") if k["tarih"] else "", True), ("", True))):
                rt.setItem(r, c, hucre_ogesi(m, "salt", sola=sola))
        self._ref_yazisi()
        self._yukleniyor = False

    def _ref_yazisi(self):
        acik = not self.ref_tablo.isHidden()
        self.ref_dugme.setVisible(bool(self.referans))
        self.ref_dugme.setText(" Validasyondan gelen %d değer" % len(self.referans))
        self.ref_dugme.setIcon(ikon("asagi" if acik else "sag", RENK["vurgu"], 12))

    def _ref_ac_kapa(self):
        self.ref_tablo.setVisible(self.ref_tablo.isHidden())
        self._ref_yazisi()

    def satir_ekle(self, n=1):
        n = min(n, self.kapasite - len(self.referans) - len(self.sonraki))
        for _ in range(n):
            son = self.sonraki[-1] if self.sonraki else {"kisa": None}
            self.sonraki.append({"x": None, "kisa": son["kisa"], "tarih": dt.date.today(), "aciklama": None})
        self._tablolari_kur()
        self._degisti()

    def _ekle_tikla(self):
        self.satir_ekle()
        r = self.tablo.rowCount() - 1
        self.tablo.setFocus()
        self.tablo.setCurrentCell(r, 1)
        self.tablo.editItem(self.tablo.item(r, 1))
        QTimer.singleShot(0, lambda: self._kaydir.ensureWidgetVisible(self.ipucu, 0, 40))

    def _sil(self, r):
        k = self.sonraki[r]
        if k["x"] is not None and not sor(self, "Gözlemi sil", "%d. gözlem (%s) silinsin mi? Altındakiler bir yukarı kayar."
                                          % (len(self.referans) + r + 1, sayi_yazisi(k["x"], 4).strip()), "Sil", tehlike=True):
            return
        del self.sonraki[r]
        self.hatali = {h for h in self.hatali if h == "gercek"}
        self._tablolari_kur()
        self._degisti()

    def _alan(self, kayit, ad, deger):
        if not self._yukleniyor and kayit[ad] != deger:
            kayit[ad] = deger
            self._degisti()

    def _hucre_degisti(self, it):
        if self._yukleniyor or it.column() != 1:
            return
        r = it.row()
        self._yukleniyor = True
        try:
            self.sonraki[r]["x"] = sayi_oku(it.text())
            self.hatali.discard((r, 1))
            it.setData(Qt.BackgroundRole, None)
        except ValueError:
            self.sonraki[r]["x"] = None
            self.hatali.add((r, 1))
            it.setBackground(QColor(RENK["hata_acik"]))
        self._yukleniyor = False
        self._degisti()

    def _degisti(self):
        if self._yukleniyor:
            return
        QTimer.singleShot(30, self.sonuclari_yenile)
        self.degisti.emit()

    # ------------------------------------------------------------------
    def sonuclari_yenile(self):
        self._esitle()
        self.belge.onizle(self.onizleme_girisleri())
        lim = self.limitler()
        ond = ondalik_sec(lim) if lim else 2
        for s, _e in self.sonuc_etiketleri:
            if s.get("ek_ondalik") is not None:
                s["ondalik"] = ond + s["ek_ondalik"]
        self._sonuclari_goster()
        for s, e in self.sonuc_etiketleri:
            if s.get("id") in ("uyari", "kontrol"):
                a, b = ("AUL", "ÜUL") if s["id"] == "uyari" else ("AKL", "ÜKL")
                e.setText("%s  –  %s" % (sayi_yazisi(lim[a], ond, sade=False), sayi_yazisi(lim[b], ond, sade=False)) if lim else "–")
            elif not self.referans and not s.get("tur"):
                e.setText("–")
        nokta, self._yukleniyor = [], True
        for i, k in enumerate(self.referans + self.sonraki):
            d = self.denetle(k["x"], lim)
            if d:
                nokta.append((i + 1, k["x"], d, "%d. gözlem: %s\n%s\n%s" % (
                    i + 1, sayi_yazisi(k["x"], 4).strip(), "  ".join(x for x in (k["kisa"], k["tarih"].strftime("%d.%m.%Y") if k["tarih"] else None) if x),
                    DURUM_YAZISI[d])))
            j = i - len(self.referans)
            it = self.tablo.item(j, 5) if j >= 0 else self.ref_tablo.item(i, 4)
            if isinstance(it, QTableWidgetItem):
                it.setText(DURUM_YAZISI.get(d, ""))
                it.setForeground(QColor({"uyari": RENK["uyari"], "disi": RENK["hata"]}.get(d, RENK["ikincil"])))
        self._yukleniyor = False
        self.grafik.yaz(nokta, len(self.referans), lim)
        dolu = len(self.referans) + len(self.sonraki) >= self.kapasite
        self.ekle_dugme.setEnabled(bool(self.referans) and not dolu)
        self.ipucu.setText("Kart doldu (%d satır)." % self.kapasite if dolu else
                           "Validasyondan sonra yapılan kontrol ölçümleri. Limitleri değiştirmez." if self.sonraki or self.referans
                           else "Önce tekrarüretilebilirlik (TÜ) değerlerini tamamlayın; kartın ilk değerleri oradan gelir.")
        m = {"degisti": "Karttaki ilk değerler TÜ sayfasındakilerle aynı değil. Kartın limitleri şimdilik eski değerlerle duruyor.",
             "sigmiyor": "TÜ değerleri ve sonraki gözlemler karta sığmıyor (en çok %d satır)." % self.kapasite}.get(self.fark)
        self.uyari.setText(m or "")
        self.al_dugme.setVisible(self.fark == "degisti")
        self.uyari_kart.setVisible(bool(m))

    def showEvent(self, e):
        super().showEvent(e)
        if self._dosyadan_farkli():         # TÜ'den gelen değerler ekranda var, dosyada yok: Kaydet açılsın
            QTimer.singleShot(0, self.degisti.emit)

    def durum(self):
        self._esitle()
        if not self.referans:
            return "bos", "TÜ tamamlanınca dolar"
        if self.fark in ("degisti", "sigmiyor"):
            return "eksik", "TÜ değerleriyle aynı değil"
        self.belge.onizle(self.onizleme_girisleri())
        lim = self.limitler()
        ds = [self.denetle(k["x"], lim) for k in self.referans + self.sonraki]
        if self.hatali:
            return "degil", "Sayı olmayan giriş var"
        if ds.count("disi"):
            return "degil", "%d gözlem kontrol limitlerinin dışında" % ds.count("disi")
        bos = sum(k["x"] is None for k in self.sonraki)
        if bos:
            return "eksik", "%d gözlemin değeri girilmedi" % bos
        m = "%d değer" % len(ds)
        return "uygun", m + (", %d tanesi uyarı bölgesinde" % ds.count("uyari") if ds.count("uyari") else ", hepsi limit içinde")
