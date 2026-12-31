# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# FORM EKRANI  (tablosuz, birkaç alanlı hesap ekranı — ör. LOQ doğrulaması)
# JSON'da "tur": "form" olan ekranlar bununla açılır. Alan türleri:
#   tam_sayi : kullanıcı girer (ör. n)                         -> hücreye yazılır
#   tablo    : başka bir alandan tablo değeri bulunur (ör. t)  -> hücreye yazılır
#   salt     : Excel'deki değer gösterilir, değiştirilmez (ör. k)
# Yerleşim ve sonuç paneli LOQ tayini ekranıyla aynıdır (EkranIskeleti).
# ---------------------------------------------------------------------------
from PySide6.QtCore import Qt, QTimer
from PySide6.QtWidgets import QLabel, QFrame, QGridLayout, QSpinBox, QVBoxLayout, QAbstractSpinBox

from cekirdek.tablolar import tablo_degeri, tablo
from .veri_ekrani import EkranIskeleti, sayi_yazisi


class FormEkrani(EkranIskeleti):

    def __init__(self, tanim, belge, parent=None):
        super().__init__(tanim, belge, parent)
        self.alanlar = tanim.get("alanlar", [])
        self.kutular = {}      # alan id -> giriş kutusu ya da değer yazısı
        self.notlar = {}       # alan id -> sağdaki açıklama yazısı

        b = QLabel("Girdiler")
        b.setObjectName("bolumBaslik")
        self.ekle(b)
        self._kok.addSpacing(6)
        self.ekle(self._girdi_karti())

        if tanim.get("formul"):
            self._kok.addSpacing(24)
            fb = QLabel("Hesap")
            fb.setObjectName("bolumBaslik")
            self.ekle(fb)
            self._kok.addSpacing(6)
            kutu = QFrame()
            kutu.setObjectName("formulKutu")
            fl = QVBoxLayout(kutu)
            fl.setContentsMargins(20, 16, 20, 16)
            fl.setSpacing(6)
            genel = QLabel(tanim["formul"])
            genel.setObjectName("formulGenel")
            self.formul_sayili = QLabel()
            self.formul_sayili.setObjectName("formulSayili")
            self.formul_sayili.setTextInteractionFlags(Qt.TextSelectableByMouse)
            fl.addWidget(genel)
            fl.addWidget(self.formul_sayili)
            self.ekle(kutu)

        self._iskeleti_bitir()
        self.yukle()

    # ------------------------------------------------------------------
    def _girdi_karti(self):
        """Her alan bir satır: ad | kutu ya da değer | nereden geldiği"""
        kart = QFrame()
        kart.setObjectName("bilgiKart")
        g = QGridLayout(kart)
        g.setContentsMargins(20, 10, 20, 10)
        g.setHorizontalSpacing(20)
        g.setVerticalSpacing(0)
        for sira, a in enumerate(self.alanlar):
            if sira:
                ay = QFrame()
                ay.setObjectName("ayirici")
                g.addWidget(ay, 2 * sira - 1, 0, 1, 3)
            satir = 2 * sira
            ad = QLabel(a["ad"])
            ad.setObjectName("formAlanAd")
            g.addWidget(ad, satir, 0)
            if a["tur"] == "tam_sayi":
                w = QSpinBox()
                w.setObjectName("girisKutu")
                w.setRange(a.get("en_az", 0), a.get("en_cok", 999))
                w.setFixedWidth(110)
                w.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
                w.setButtonSymbols(QAbstractSpinBox.NoButtons)   # yazılır ya da ok tuşlarıyla değişir
                w.valueChanged.connect(self._degisti)
            else:   # tablo / salt: sadece değer gösterilir
                w = QLabel("–")
                w.setObjectName("formDeger")
                w.setFixedWidth(110)
                w.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
            w.setFixedHeight(34)
            g.addWidget(w, satir, 1, Qt.AlignVCenter)
            n = QLabel(a.get("aciklama", ""))
            n.setObjectName("ipucu")
            n.setWordWrap(True)
            g.addWidget(n, satir, 2)
            g.setRowMinimumHeight(satir, 52)
            self.kutular[a["id"]] = w
            self.notlar[a["id"]] = n
        g.setColumnStretch(2, 1)
        g.setColumnMinimumWidth(0, 190)
        return kart

    # ------------------------------------------------------------------
    def yukle(self):
        """Excel'deki mevcut değerleri ekrana getirir."""
        self._yukleniyor = True
        sayfa = self.tanim["sayfa"]
        for a in self.alanlar:
            v = self.belge.deger(sayfa, a["hucre"])
            w = self.kutular[a["id"]]
            if a["tur"] == "tam_sayi":
                w.setValue(int(v) if isinstance(v, (int, float)) else w.minimum())
            else:
                w.setText(sayi_yazisi(v, 3))
        self._yukleniyor = False
        self.hatali.clear()
        self.sonuclari_yenile()

    def _degisti(self):
        if self._yukleniyor:
            return
        QTimer.singleShot(30, self.sonuclari_yenile)
        self.degisti.emit()

    # ------------------------------------------------------------------
    def _degerler(self):
        """Ekrandaki girdilerden hücrelere yazılacak değerler. Tablo değerleri burada bulunur.
        {(sayfa, hücre): değer}  ve  {alan id: değer}"""
        sayfa = self.tanim["sayfa"]
        yazilacak, deger = {}, {}
        self.hatali.clear()
        for a in self.alanlar:
            if a["tur"] == "tam_sayi":
                deger[a["id"]] = self.kutular[a["id"]].value()
                yazilacak[(sayfa, a["hucre"])] = deger[a["id"]]
        for a in self.alanlar:
            if a["tur"] == "tablo":
                satir = deger[a["satir_kaynagi"]] + a.get("satir_farki", 0)
                t = tablo_degeri(a["tablo"], satir, a["sutun"])
                deger[a["id"]] = t
                if t is None:
                    self.hatali.add(a["id"])
                else:
                    yazilacak[(sayfa, a["hucre"])] = t
            elif a["tur"] == "salt":
                deger[a["id"]] = self.belge.deger(sayfa, a["hucre"])
        return yazilacak, deger

    def sayi_hucresi(self, _hucre):
        return True

    def girisler(self):
        return self._degerler()[0]

    def sonuclari_yenile(self):
        yazilacak, deger = self._degerler()
        self.belge.onizle(yazilacak)
        # tablo değerleri ve nereden geldiği
        for a in self.alanlar:
            if a["tur"] != "tablo":
                continue
            w, n = self.kutular[a["id"]], self.notlar[a["id"]]
            satir = deger[a["satir_kaynagi"]] + a.get("satir_farki", 0)
            if a["id"] in self.hatali:
                w.setText("–")
                satirlar = sorted(int(k) for k in tablo(a["tablo"])["degerler"])
                n.setText("Tabloda f = %d yok (f %d ile %d arası olmalı)." % (satir, satirlar[0], satirlar[-1]))
                n.setObjectName("uyariYazi")
            else:
                w.setText(sayi_yazisi(deger[a["id"]], 3))
                n.setText("t tablosundan: f = n − 1 = %d, α = 0,05 (iki yönlü, %%%s sütunu)"
                          % (satir, a["sutun"].rstrip("%").replace(".", ",")))
                n.setObjectName("ipucu")
            n.style().unpolish(n)
            n.style().polish(n)
        # sayıları yerine konmuş formül
        if hasattr(self, "formul_sayili"):
            self.formul_sayili.setText(self._formul_metni())
        self._sonuclari_goster()

    def _formul_metni(self):
        """'S = 4,280 · 2,236 / (3 · 2,776) = 1,1493' — sayılar JSON'daki 'formul_hucreleri'nden okunur:
        [X(LOQ), √n, k, t, S]"""
        s = self.tanim["sayfa"]
        d = self.belge.deger
        h = self.tanim.get("formul_hucreleri", ["D7", "D9", "C11", "D10", "D13"])
        parcalar = [d(s, x) for x in h]
        if any(not isinstance(x, (int, float)) for x in parcalar):
            return "Hesaplanamadı: girdileri kontrol edin."
        x, kok_n, k, t, sonuc = parcalar
        return "S = %s · %s / (%s · %s) = %s" % (sayi_yazisi(x, 3, sade=False), sayi_yazisi(kok_n, 3, sade=False),
                                                 sayi_yazisi(k, 3), sayi_yazisi(t, 3, sade=False),
                                                 sayi_yazisi(sonuc, 4, sade=False))

    def durum(self):
        if self.hatali:
            return "degil", "Tablo değeri bulunamadı"
        return self._karar_durumu()
