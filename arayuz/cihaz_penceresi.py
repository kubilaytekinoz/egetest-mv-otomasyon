# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# CİHAZDAN AL
# LOQ, TA1, TÜ ve geri kazanım ekranlarındaki düğme. LOQ'daki "Kişiler" düğmesi de aynı pencereyi dosyasız açar (kişi çıkar / geri ekle).
# Cihazın .csv dosyaları seçilir, ne bulunduğu gösterilir, kişi seçilir;
# "Yerleştir" denince ekrana yazılır (Excel'e yine Kaydet ile geçer). Elle giriş olduğu gibi durur.
# Dosyaların okunması: cekirdek/cihaz.py
# ---------------------------------------------------------------------------
import datetime as dt
import os
import re

from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QBrush, QColor
from PySide6.QtWidgets import (QCheckBox, QComboBox, QDateEdit, QFileDialog, QFrame, QGridLayout, QLabel, QLineEdit, QPushButton, QScrollArea, QTableWidget,
                               QTableWidgetItem, QHeaderView)

from cekirdek import cihaz
from .matris_ekrani import kisi_bul
from .geri_kazanim_kisi import gk_hesapla
from .parcalar import _Pencere, ikon, stil_yenile, uyar
from .stil import RENK
from .veri_ekrani import GirisTablosu, SATIR_YUKSEKLIGI, personel_doldur, sayi_oku, sayi_yazisi, tarih_oku, tarih_yaz

SATIR = 30


def cihaz_dugmesi(ekran, tur):
    d = QPushButton("Cihazdan al")
    d.setIcon(ikon("yapistir", RENK["vurgu"]))
    d.setObjectName("metinDugme")
    d.setCursor(Qt.PointingHandCursor)
    d.setToolTip("Cihazın verdiği .csv dosyalarını okur; yazmadan önce gösterir")
    d.clicked.connect(lambda: cihazdan_al(ekran, tur))
    return d


def dosyalari_sec(ust):
    son = getattr(dosyalari_sec, "klasor", "")
    yollar, _ = QFileDialog.getOpenFileNames(ust, "Cihaz dosyalarını seçin", son, "Cihaz dosyası (*.csv *.txt)")
    if yollar:
        dosyalari_sec.klasor = os.path.dirname(yollar[0])
    return yollar


def cihazdan_al(ekran, tur):
    yollar = dosyalari_sec(ekran)
    if not yollar:
        return
    dosyalar = []
    for y in yollar:
        try:
            d = cihaz.oku(y)
        except (OSError, ValueError) as h:
            uyar(ekran, "Dosya okunamadı", str(h))
            return
        if d["tur"] not in (tur, None):
            uyar(ekran, "Başka adımın dosyası", "%s, %s çalışmasına ait görünüyor. Onu %s adımından alın."
                 % (d["dosya"], cihaz.ADLAR[d["tur"]], cihaz.ADLAR[d["tur"]]))
            return
        dosyalar.append(d)
    # önce tarih: numune adındaki gün no yanlış yazılabiliyor (TÜ2 dosyasının içinde TU1 gibi)
    dosyalar.sort(key=lambda d: (d["tarih"] or dt.date.min, d["gun"] or 0, d["dosya"]))
    p = {"loq": LoqPenceresi, "ta": TaPenceresi, "tu": TuPenceresi, "gk": GkPenceresi}[tur](ekran, dosyalar)
    p.exec()
    if p.secilen:
        p.yerlestir()


class CihazPenceresi(_Pencere):
    BASLIK, GENIS = "Cihazdan al", 600

    def __init__(self, ekran, dosyalar):
        super().__init__(ekran, self.BASLIK, None)
        self.ekran, self.dosyalar = ekran, dosyalar
        self.setFixedWidth(self.GENIS)
        g = QGridLayout()
        g.setHorizontalSpacing(14)
        g.setVerticalSpacing(6)
        for c, ad in enumerate(("Dosya", "Tarih") if dosyalar else ()):
            e = QLabel(ad)
            e.setObjectName("alanEtiket")
            g.addWidget(e, 0, c)
        self.tarihler = []
        for r, d in enumerate(dosyalar, 1):
            ad = QLabel()
            ad.setText(ad.fontMetrics().elidedText(d["dosya"], Qt.ElideMiddle, 390))
            ad.setToolTip(d["dosya"])
            t = QDateEdit()
            t.setCalendarPopup(True)
            t.setDisplayFormat("dd.MM.yyyy")
            t.setFixedSize(140, 34)
            tarih_yaz(t, d["tarih"] or dt.date.today())
            t.setToolTip("Dosya adından okundu" if d["tarih"] else "Dosya adında tarih yok; siz seçin")
            t.dateChanged.connect(lambda _d: self.hazirla())
            g.addWidget(ad, r, 0)
            g.addWidget(t, r, 1)
            self.tarihler.append(t)
        g.setColumnStretch(0, 1)
        self.kok.addLayout(g)
        if dosyalar:
            self.kok.addSpacing(6)
        s = QGridLayout()
        s.setHorizontalSpacing(14)
        s.setVerticalSpacing(4)
        self.secenekler = s
        e = QLabel("Bu ölçümleri kim yaptı?")
        e.setObjectName("alanEtiket")
        self.kisi = QComboBox()
        personel_doldur(self.kisi, ekran.ayarlar, None, "Seçin")
        for k in self.ekrandaki_kisiler():
            if self.kisi.findData(k) < 0:
                self.kisi.addItem(k, k)
        self.kisi.setFixedHeight(34)
        self.kisi.activated.connect(lambda _i: self.hazirla())
        if dosyalar:
            s.addWidget(e, 0, 0)
            s.addWidget(self.kisi, 1, 0)
        s.setColumnStretch(0, 1)
        self.kok.addLayout(s)
        self.ek_secenek()
        self.kok.addSpacing(6)
        self.tablo = self.tablo_olustur()
        self.tablo.verticalHeader().setVisible(False)
        self.tablo.setShowGrid(False)
        self.kok.addWidget(self.tablo)
        self.not_ = QLabel()
        self.not_.setObjectName("ipucu")
        self.not_.setWordWrap(True)
        self.kok.addWidget(self.not_)
        self.uyari = QLabel()
        self.uyari.setObjectName("uyariYazi")
        self.uyari.setWordWrap(True)
        self.kok.addWidget(self.uyari)
        self.tamam = self.dugmeler([("Vazgeç", None, "ikinciDugme"), ("Yerleştir", True, "anaDugme")])
        self.hazirla()
        self.kisi.setFocus()

    def ekrandaki_kisiler(self):
        return [k for k in getattr(self.ekran, "analistler", []) if k]

    def ek_secenek(self):
        pass

    def tablo_olustur(self):
        t = QTableWidget()
        t.setObjectName("matrisTablo")
        t.setEditTriggers(QTableWidget.NoEditTriggers)
        t.setSelectionMode(QTableWidget.NoSelection)
        t.setFocusPolicy(Qt.NoFocus)
        return t

    def tabloyu_yaz(self, basliklar, satirlar, koyu=()):
        t = self.tablo
        t.setColumnCount(len(basliklar))
        t.setRowCount(len(satirlar))
        for c, b in enumerate(basliklar):
            it = QTableWidgetItem(b)
            it.setTextAlignment((Qt.AlignLeft if c == 0 else Qt.AlignRight) | Qt.AlignVCenter)
            t.setHorizontalHeaderItem(c, it)
            t.horizontalHeader().setSectionResizeMode(c, QHeaderView.Stretch)
        t.horizontalHeader().setFixedHeight(32)
        for r, sat in enumerate(satirlar):
            t.setRowHeight(r, SATIR)
            for c, y in enumerate(sat):
                it = QTableWidgetItem(y)
                it.setTextAlignment((Qt.AlignLeft if c == 0 else Qt.AlignRight) | Qt.AlignVCenter)
                if r in koyu:
                    f = it.font()
                    f.setBold(True)
                    it.setFont(f)
                t.setItem(r, c, it)
        self.tablo_boyu = 32 + SATIR * min(len(satirlar), 11) + 4
        t.setFixedHeight(self.tablo_boyu)

    def bitir(self, notlar, uyarilar, hazir):
        atlanan = [a for d in self.dosyalar for a in d["atlanan"]]
        if atlanan:
            uyarilar = uyarilar + ["Sonucu okunamayan satırlar atlandı: %s." % ", ".join(atlanan)]
        self.not_.setText("\n".join(notlar))
        self.not_.setVisible(bool(notlar))
        self.uyari.setText("\n".join(uyarilar))
        self.uyari.setVisible(bool(uyarilar))
        self.tamam.setEnabled(bool(hazir and (self.kisi.currentData() or not self.dosyalar)))
        self._boyutla()
        QTimer.singleShot(0, self, self._boyutla)        # yeni eklenen kutular yerleştikten sonra bir daha

    def showEvent(self, e):
        super().showEvent(e)
        self._boyutla()

    def _boyutla(self):
        """Pencere, satıra bölünen yazılarla birlikte tam sığacak yükseklikte olur; ekrandan uzunsa tablo kaydırılır"""
        yuk = lambda: (self.kok.invalidate(), self.kok.activate(), self.kok.totalHeightForWidth(self.GENIS))[2]      # noqa: E731
        ekran = self.screen().availableGeometry().height() - 60
        self.tablo.setFixedHeight(self.tablo_boyu)
        fazla = yuk() - ekran
        if fazla > 0:
            self.tablo.setFixedHeight(max(32 + SATIR * 4 + 4, self.tablo_boyu - fazla))
        self.setFixedHeight(yuk())


# ---------------------------------------------------------------------------
class MatrisCihaz(CihazPenceresi):
    """TA1, TÜ ve geri kazanımın ortak kısmı"""

    def _secenek(self, satir, sutun, ad, liste, en=1):
        e, k = QLabel(ad), QComboBox()
        e.setObjectName("alanEtiket")
        for yazi, deger in liste:
            k.addItem(yazi, deger)
        k.setFixedHeight(34)
        k.activated.connect(lambda _i: self.hazirla())
        self.secenekler.addWidget(e, satir, sutun, 1, en)
        self.secenekler.addWidget(k, satir + 1, sutun, 1, en)
        return e, k

    def eslesmeyen_kutusu(self):
        """Derişimi adından anlaşılamayan okumalar sessizce atlanmaz: her biri için derişim seçilir ya da 'Alma' denir"""
        self.eslesmeyen = [o for o in cihaz.derisim_esle(self.dosyalar, self.ekran.seviye_adlari)[1]]
        if not self.eslesmeyen:
            return
        self.kok.addSpacing(6)
        e = QLabel("Derişimi anlaşılamayan okumalar, hangisi olduğunu seçin")
        e.setObjectName("alanEtiket")
        self.kok.addWidget(e)
        ic = QFrame()
        g = QGridLayout(ic)
        g.setContentsMargins(0, 0, 8, 0)
        g.setVerticalSpacing(6)
        g.setColumnStretch(0, 1)
        sayilar = cihaz.seviye_sayilari(self.ekran.seviye_adlari)
        for r, o in enumerate(self.eslesmeyen):
            o["karar"] = None
            k = QComboBox()
            k.addItem("Seçin", None)
            for ad, s in zip(self.ekran.seviye_adlari, sayilar):
                k.addItem(ad, s)
            k.addItem("Alma", "alma")
            k.setFixedSize(150, 32)
            k.activated.connect(lambda _i, o=o, k=k: self._derisim_secildi(o, k.currentData()))
            g.addWidget(QLabel(o["ad"] or "(adı boş)"), r, 0)
            g.addWidget(QLabel(sayi_yazisi(o["sonuc"], 4)), r, 1, Qt.AlignRight | Qt.AlignVCenter)
            g.addWidget(k, r, 2)
        kaydir = QScrollArea()
        kaydir.setFrameShape(QFrame.NoFrame)
        kaydir.setWidgetResizable(True)
        kaydir.setWidget(ic)
        ic.setAutoFillBackground(False)
        kaydir.viewport().setAutoFillBackground(False)
        kaydir.setFixedHeight(38 * min(len(self.eslesmeyen), 4))
        self.kok.addWidget(kaydir)

    def _derisim_secildi(self, o, karar):
        o["karar"] = karar
        o["derisim"] = karar if isinstance(karar, float) else None
        self.hazirla()

    def eslesmeyen_uyarisi(self):
        n = sum(o["karar"] is None for o in self.eslesmeyen)
        return ["%d okumanın derişimi seçilmedi." % n] if n else []

    def sigma_karari(self, n):
        """n ölçüm Excel'deki satırlara sığmıyorsa ne yapılacağını sorar. Döner: (sığmıyor mu, "artir" | "ilk" | None)"""
        e, cap, tasti, onceki = self.ekran, self.ekran.tekrar, n > self.ekran.tekrar, self.sigma.currentData()
        self.sigma_etiket.setVisible(tasti)
        self.sigma.setVisible(tasti)
        if not tasti:
            return False, None
        self.sigma_etiket.setText("%d ölçüm var, Excel'de kişi başına %d satır var" % (n, cap))
        self.sigma.clear()
        for yazi, d in [("Seçin", None)] + ([("Satır sayısını %d yap" % n, "artir")] if n <= e.gun.maximum() else []) + [("Baştan %d tanesini al" % cap, "ilk")]:
            self.sigma.addItem(yazi, d)
        self.sigma.setCurrentIndex(max(0, self.sigma.findData(onceki)))
        return True, self.sigma.currentData()

    def kisi_yeri(self):
        """Seçilen kişinin sırası; ekranda yoksa eklenir"""
        k = self.kisi.currentData()
        if k not in self.ekran.analistler:
            self.ekran._analist_ekle(k)
        return self.ekran.analistler.index(k)

    def uzerine(self, hucreler):
        """hucreler: [(seviye, satır)]; seçilen kişinin orada dolu kaç ölçümü var"""
        k, e = self.kisi.currentData(), self.ekran
        if k not in e.analistler:
            return 0
        a = e.analistler.index(k)
        return sum((e.veri.get((s, a)) or [None] * e.tekrar)[r] is not None for s, r in hucreler)

    def kisi_notu(self, hucreler):
        k, n = self.kisi.currentData(), self.uzerine(hucreler)
        if not k:
            return ["Kişiyi seçin."], []
        if k not in self.ekran.analistler:
            return ["%s bu adıma yeni analist olarak eklenecek." % k], []
        return [], (["%s için ekranda duran %d ölçümün yerine bunlar yazılacak." % (k, n)] if n else [])


class TaPenceresi(MatrisCihaz):
    BASLIK = "Cihazdan al: TA1"

    def ek_secenek(self):
        self.eslesmeyen_kutusu()

    def hazirla(self):
        e = self.ekran
        self.sonuc = cihaz.derisim_esle(self.dosyalar, e.seviye_adlari)[0]
        n = max([len(x) for x in self.sonuc] + [1])
        self.tabloyu_yaz(["Tekrar"] + e.seviye_adlari, [[str(r + 1)] + [sayi_yazisi(x[r]["sonuc"], 4) if r < len(x) else "–" for x in self.sonuc]
                                                       for r in range(min(n, e.tekrar))])
        notlar, uy = self.kisi_notu([(s, r) for s, x in enumerate(self.sonuc) for r in range(min(len(x), e.tekrar))])
        self.yeni_tarih = self.tarih_araligi()
        if self.yeni_tarih:
            notlar.append("Analiz tarihi %s olacak." % self.yeni_tarih)
        for ad, x in zip(e.seviye_adlari, self.sonuc):
            if x and len(x) != e.tekrar:
                uy.append("%s için %d okuma var, Excel'de %d satır var%s." % (ad, len(x), e.tekrar, "; ilk %d tanesi alınır" % e.tekrar if len(x) > e.tekrar else ""))
        secilmedi = self.eslesmeyen_uyarisi()
        self.bitir(notlar, uy + secilmedi, any(self.sonuc) and not secilmedi)

    def tarih_araligi(self):
        """Excel'deki '11.06.2024- 18.02.2025' yazısı yeni günleri de kapsasın; tarih alanı yazı değilse None"""
        if not getattr(self.ekran, "tarih_metin", False):
            return None
        eski = [dt.date(int(y), int(a), int(g)) for g, a, y in re.findall(r"(\d{1,2})\.(\d{1,2})\.(\d{4})", self.ekran.tarih.text())]
        hepsi = eski + [tarih_oku(t) for t in self.tarihler]
        a, b = min(hepsi), max(hepsi)
        if eski and (a, b) == (min(eski), max(eski)):
            return None
        return a.strftime("%d.%m.%Y") + (" - " + b.strftime("%d.%m.%Y") if b != a else "")

    def yerlestir(self):
        e, tarih = self.ekran, self.yeni_tarih
        a = self.kisi_yeri()
        for s, x in enumerate(self.sonuc):
            if x:
                v = [o["sonuc"] for o in x[:e.tekrar]]
                e.veri[(s, a)] = v + [None] * (e.tekrar - len(v))
        if tarih:
            e.tarih.setText(tarih)
        e._degisti()


class TuPenceresi(MatrisCihaz):
    """Seçilen dosyalardaki bütün okumalar alınır: her okuma Excel'de bir satır. Bir günde iki okuma varsa
    aynı tarihle iki satır olur."""
    BASLIK = "Cihazdan al: TÜ"

    def ek_secenek(self):
        self.eski_etiket, self.eski_sec = self._secenek(2, 0, "Bu kişinin ekrandaki ölçümleri", [
            ("Kalsın, yenileri altına ekle", "ekle"), ("Silinsin, sadece dosyadakiler yazılsın", "sil")])
        self.sigma_etiket, self.sigma = self._secenek(4, 0, "", [("", None)])
        self.eslesmeyen_kutusu()

    def _eskiler(self):
        """Kişinin ekranda dolu olan satırları: [(tarih, [değerler])]"""
        e, k = self.ekran, self.kisi.currentData()
        if k not in e.analistler:
            return []
        a = e.analistler.index(k)
        t, v = e._liste("tarih", a), [e._liste(s, a) for s in range(e.seviye_sayisi)]
        return [(t[r], [x[r] for x in v]) for r in range(e.tekrar) if any(x[r] is not None for x in v)]

    def hazirla(self):
        e, yeni, gunde = self.ekran, [], {}
        eski = self._eskiler()
        self.eski_etiket.setVisible(bool(eski))
        self.eski_sec.setVisible(bool(eski))
        if eski and self.eski_sec.currentData() == "sil":
            eski = []
        eski, kullanilan, ayni, tamamlanan = list(eski), set(), 0, 0
        for d, t in zip(self.dosyalar, self.tarihler):
            x = cihaz.derisim_esle([d], e.seviye_adlari)[0]
            for i in range(max(len(o) for o in x)):
                s = (tarih_oku(t), [o[i]["sonuc"] if i < len(o) else None for o in x])
                gunde[s[0]] = gunde.get(s[0], 0) + 1
                # aynı dosya ikinci kez seçildiyse satır çoğalmasın; ekranda yarım kalmış satır varsa tamamlansın
                uyan = [j for j, q in enumerate(eski) if j not in kullanilan and q[0] == s[0] and all(x is None or x == y for x, y in zip(q[1], s[1]))]
                j = next((j for j in uyan if eski[j] == s), uyan[0] if uyan else None)
                if j is None:
                    yeni.append(s)
                    continue
                kullanilan.add(j)
                if eski[j] == s:
                    ayni += 1
                else:
                    eski[j] = s
                    tamamlanan += 1
        n, cap = len(eski) + len(yeni), e.tekrar
        tasti, karar = self.sigma_karari(n)          # sığmıyorsa ne yapılacağını kullanıcı seçer
        self.satirlar = (eski + yeni)[:cap if karar == "ilk" else None]
        self.tabloyu_yaz(["Ölçüm", "Tarih"] + e.seviye_adlari, [
            [str(i + 1), t.strftime("%d.%m.%Y") if t else "–"] + [sayi_yazisi(v, 4) if v is not None else "–" for v in x]
            for i, (t, x) in enumerate(self.satirlar)], koyu=range(len(eski), n) if eski else ())
        k, notlar, uy = self.kisi.currentData(), [], []
        if not k:
            notlar.append("Kişiyi seçin.")
        elif k not in e.analistler:
            notlar.append("%s bu adıma yeni analist olarak eklenecek." % k)
        notlar.append("%d dosyadan %d ölçüm satırı çıktı.%s%s" % (len(self.dosyalar), sum(gunde.values()),
                      " Bir günde birden çok okuma varsa hepsi aynı tarihle alt alta yazılır." if max(gunde.values(), default=0) > 1 else "",
                      " Kalın olanlar yeni." if eski and yeni else ""))
        if karar == "artir":
            uy.append("Satır sayısı bütün analistlerde %d olur; diğerlerinin yeni satırları boş kalır." % n)
        if tamamlanan:
            notlar.append("Ekranda yarım duran %d satır tamamlanacak." % tamamlanan)
        if ayni:
            uy.append("%d satır zaten ekranda, bir daha yazılmayacak." % ayni)
        secilmedi = self.eslesmeyen_uyarisi()
        self.bitir(notlar, uy + secilmedi, (yeni or tamamlanan) and (karar or not tasti) and not secilmedi)

    def yerlestir(self):
        e, satirlar = self.ekran, self.satirlar
        if len(satirlar) > e.tekrar:
            e.gun.setValue(len(satirlar))
        a = self.kisi_yeri()
        bos = [None] * (e.tekrar - len(satirlar))
        e.veri[("tarih", a)] = [t for t, _x in satirlar] + bos
        for s in range(e.seviye_sayisi):
            e.veri[(s, a)] = [x[s] for _t, x in satirlar] + bos
        e._degisti()


class GkPenceresi(MatrisCihaz):
    """Geri kazanım: okunan değer Concentration'dan gelir. Sample name görünür; boşsa ya da yanlışsa elle yazılır.
    Adında '1 ppm' geçen satırın spiked teorik değeri 1 olur. Sample name Excel'e yazılmaz, orada sütunu yok."""
    BASLIK, GENIS = "Cihazdan al: Geri kazanım", 720
    SUTUNLAR = (("Okuma", 80), ("Sample name", 0), ("Spiked teorik", 118), ("Concentration", 118), ("Geri kazanım", 112))
    AD, SPIKE, OKUNAN, GK = 1, 2, 3, 4

    def ek_secenek(self):
        self.no, self.numune, self._son_kisi = QLineEdit(), QLineEdit(), None
        self.no.setPlaceholderText("ör. 26/HS-001")
        self.no.setText(next((n for d in self.dosyalar for n in (cihaz.numune_no(o["ad"]) for o in d["okumalar"]) if n), ""))
        self.numune.setObjectName("girisKutu")
        self.numune.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.numune.setPlaceholderText("0")
        self.numune.setToolTip("Spike eklenmemiş numunenin sonucu; bulunamadıysa 0 yazın")
        self.numune.textChanged.connect(lambda _t: self.hazirla())
        for c, (ad, w, en) in enumerate((("Numune no", self.no, 200), ("Numune (mg/L)", self.numune, 120)), 1):
            e = QLabel(ad)
            e.setObjectName("alanEtiket")
            w.setFixedSize(en, 34)
            self.secenekler.addWidget(e, 0, c)
            self.secenekler.addWidget(w, 1, c)
        self.sigma_etiket, self.sigma = self._secenek(2, 0, "", [("", None)], en=3)

    def tablo_olustur(self):
        okumalar = [o for d in self.dosyalar for o in d["okumalar"]]
        self.okunan = [o["sonuc"] for o in okumalar]
        t = GirisTablosu()
        t.setColumnCount(len(self.SUTUNLAR))
        t.setRowCount(len(okumalar))
        t.setHorizontalHeaderLabels([ad for ad, _g in self.SUTUNLAR])
        t.setEditTriggers(QTableWidget.AllEditTriggers)
        t.setSelectionMode(QTableWidget.SingleSelection)
        t.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        t.verticalHeader().setDefaultSectionSize(SATIR_YUKSEKLIGI)
        t.horizontalHeader().setHighlightSections(False)
        t.horizontalHeader().setFixedHeight(36)
        for c, (_ad, g) in enumerate(self.SUTUNLAR):
            t.horizontalHeader().setSectionResizeMode(c, QHeaderView.Fixed if g else QHeaderView.Stretch)
            if g:
                t.setColumnWidth(c, g)
            t.horizontalHeaderItem(c).setTextAlignment((Qt.AlignLeft if c <= self.AD else Qt.AlignRight) | Qt.AlignVCenter)
        for r, o in enumerate(okumalar):
            s = o["derisim"] if o["derisim"] is not None else self.ekran.teorik()
            for c, y in enumerate((str(r + 1), o["ad"], sayi_yazisi(s, 6) if s is not None else "", sayi_yazisi(o["sonuc"], 6), "")):
                it = QTableWidgetItem(y)
                it.setTextAlignment((Qt.AlignLeft if c <= self.AD else Qt.AlignRight) | Qt.AlignVCenter)
                if c not in (self.AD, self.SPIKE):
                    it.setFlags(Qt.ItemIsEnabled)
                if c == self.AD:
                    it.setData(Qt.UserRole, "yazi")
                t.setItem(r, c, it)
        t.itemChanged.connect(self._hucre_degisti)
        self.tablo_boyu = 36 + SATIR_YUKSEKLIGI * min(len(okumalar), 14) + 4
        return t

    def _hucre_degisti(self, it):
        if it.column() == self.AD:                   # elle yazılan adda '1 ppm' varsa spiked teorik ondan gelsin
            d = cihaz.derisim(it.text())
            if d is not None:
                self.tablo.blockSignals(True)
                self.tablo.item(it.row(), self.SPIKE).setText(sayi_yazisi(d, 6))
                self.tablo.blockSignals(False)
            if not self.no.text().strip():
                self.no.setText(cihaz.numune_no(it.text()))
        if it.column() in (self.AD, self.SPIKE):
            self.hazirla()

    def hazirla(self):
        e, k = self.ekran, self.kisi.currentData()
        if k != self._son_kisi:                      # kişinin ekranda duran numunesi varsa kutulara gelsin
            self._son_kisi = k
            b = e.kisi.get(k) or {}
            for w, y in ((self.no, b.get("no")), (self.numune, b.get("yazi"))):
                if y and not w.text().strip():
                    w.blockSignals(True)
                    w.setText(y)
                    w.blockSignals(False)
        notlar, uy, hata = [], [], False
        try:
            self.numune_deger = sayi_oku(self.numune.text())
        except ValueError:
            self.numune_deger, hata = None, True
        stil_yenile(self.numune, hatali=hata)
        self.spike = []
        self.tablo.blockSignals(True)
        for r, v in enumerate(self.okunan):
            it = self.tablo.item(r, self.SPIKE)
            try:
                s, yanlis = sayi_oku(it.text()), False
            except ValueError:
                s, yanlis = None, True
            hata = hata or yanlis
            it.setData(Qt.BackgroundRole, QBrush(QColor(RENK["hata_acik"])) if yanlis else None)
            self.spike.append(s)
            gk = gk_hesapla(v, s, self.numune_deger)
            self.tablo.item(r, self.GK).setText("%" + sayi_yazisi(gk * 100, 1, sade=False) if gk is not None else "–")
        self.tablo.blockSignals(False)
        self.tablo.viewport().update()
        n, cap = len(self.okunan), e.tekrar
        tasti, karar = self.sigma_karari(n)
        if not k:
            notlar.append("Kişiyi seçin.")
        elif k not in e.analistler:
            notlar.append("%s bu adıma yeni analist olarak eklenecek." % k)
        elif any(v is not None for v in e._liste(0, e.analistler.index(k))):
            uy.append("%s için ekranda duran okumaların yerine bunlar yazılacak." % k)
        if hata:
            uy.append("Kırmızı kutu sayı değil. Örnek: 0,007")
        elif self.numune_deger is None:
            notlar.append("Numune sonucunu da yazın, bulunamadıysa 0. Boş kalırsa geri kazanım hesaplanmaz.")
        bos = [str(r + 1) for r, s in enumerate(self.spike) if s is None]
        if bos and not hata:
            uy.append("Spiked teorik değeri boş olan okuma: %s." % ", ".join(bos))
        if karar == "artir":
            uy.append("Okuma sayısı bütün analistlerde %d olur; diğerlerinin yeni satırları boş kalır." % n)
        elif n < cap:
            uy.append("Dosyada %d okuma var, Excel'de %d satır var; kalanlar boş kalır." % (n, cap))
        gunler = {tarih_oku(t) for t in self.tarihler}
        if len(gunler) > 1:
            uy.append("Excel'de kişi başına tek tarih var; %s yazılacak." % max(gunler).strftime("%d.%m.%Y"))
        self.bitir(notlar, uy, not hata and (karar or not tasti))

    def yerlestir(self):
        e, n = self.ekran, len(self.okunan)
        if self.sigma_karari(n)[1] == "artir":
            e.gun.setValue(n)
        a, t = self.kisi_yeri(), e.tekrar
        b, bos = e.kisi[e.analistler[a]], [None] * max(0, t - n)
        e.veri[(0, a)] = self.okunan[:t] + bos
        ilk = next((s for s in self.spike if s is not None), None)
        e.kisi_miktarlari(a, [ilk if s is None else s for s in self.spike[:t]] + [ilk] * len(bos), [self.numune_deger] * t)
        b["no"] = self.no.text().strip()
        e.kisi_tarih[e.analistler[a]] = max(tarih_oku(x) for x in self.tarihler)
        e._yeniden_diz()                             # kişinin adının altındaki tarih de görünsün
        e._degisti()


class LoqPenceresi(CihazPenceresi):
    """Dosyayla açılırsa yeni ölçümleri ekler; dosyasız açılırsa ("Kişiler") sadece kimlerin ölçümlerinin duracağı seçilir.
    Tabloya sığmayan ve çıkarılan kişilere ait ölçümler atılmaz, ekran.yedek'te saklanır (veri_ekrani.py)."""
    BASLIK = "Cihazdan al: LOQ"

    def __init__(self, ekran, dosyalar=(), kisi=None):
        """kisi: görevden gelen ölçümlerde gönderen kişinin kısaltması"""
        if not dosyalar:
            self.BASLIK = "LOQ'daki kişiler"
        self.eski = [dict(x, ekranda=True) for x in ekran.olcum_kayitlari() if x["x"] is not None]
        self.yedek = [dict(x) for x in ekran.yedek]
        self.kutular, self.koru = {}, not dosyalar
        self.ilk_secim = {x["kisa"] for x in self.eski}
        super().__init__(ekran, list(dosyalar))
        if kisi:
            if self.kisi.findData(kisi) < 0:
                self.kisi.addItem(kisi, kisi)
            self.kisi.setCurrentIndex(self.kisi.findData(kisi))
            self.kisi.setEnabled(False)
            self.hazirla()

    def ek_secenek(self):
        self.karistir = QPushButton("Yeniden karıştır")
        self.karistir.setObjectName("ikinciDugme")
        self.karistir.setCursor(Qt.PointingHandCursor)
        self.karistir.setAutoDefault(False)
        self.karistir.clicked.connect(self._karistir)
        if self.dosyalar:
            self.secenekler.addWidget(self.karistir, 1, 1)
        self.kok.addSpacing(6)
        e = QLabel("Kimlerin ölçümleri kullanılsın?")
        e.setObjectName("alanEtiket")
        self.kok.addWidget(e)
        kart = QFrame()
        kart.setObjectName("bilgiKart")
        self.liste = QGridLayout(kart)
        self.liste.setContentsMargins(14, 10, 14, 10)
        self.liste.setVerticalSpacing(8)
        self.liste.setColumnStretch(0, 1)
        self.kok.addWidget(kart)

    def _karistir(self):
        self.koru = False
        self.hazirla(karistir=True)

    def _yeniler(self):
        """Dosyadaki ölçümler; ekranda ya da saklananlarda olan ikinci kez alınmaz"""
        k = self.kisi.currentData()
        kalan = [(x["x"], x["tarih"], x["kisa"]) for x in self.eski + self.yedek]
        yeni, tekrar = [], 0
        for d, t in zip(self.dosyalar, self.tarihler):
            for o in d["okumalar"]:
                y = (o["sonuc"], tarih_oku(t), k)
                if y in kalan:
                    kalan.remove(y)
                    tekrar += 1
                else:
                    yeni.append({"x": y[0], "tarih": y[1], "kisa": k, "yeni": True})
        return yeni, tekrar

    def _kisileri_ciz(self, havuz):
        """Ad soyadla işaret kutuları; ekrandakiler işaretli, daha önce çıkarılanlar işaretsiz gelir"""
        yeni_kisi = self.kisi.currentData() if self.dosyalar else None
        secili = {k: c.isChecked() for k, (c, _s) in self.kutular.items()}
        for c, s in self.kutular.values():
            for w in (c, s):
                self.liste.removeWidget(w)
                w.hide()
                w.deleteLater()
        self.kutular = {}
        for k in dict.fromkeys(x["kisa"] for x in havuz):
            p = kisi_bul(self.ekran.ayarlar, k) if k else None
            c = QCheckBox("%s  –  %s" % (k, p["ad"]) if p else k or "Kişisi yazılmamış")
            c.setChecked(secili.get(k, k in self.ilk_secim) or (k == yeni_kisi and k not in secili))
            c.toggled.connect(lambda _x: self.hazirla())
            s = QLabel("%d ölçüm" % sum(x["kisa"] == k for x in havuz))
            s.setObjectName("ipucu")
            r = len(self.kutular)
            self.liste.addWidget(c, r, 0)
            self.liste.addWidget(s, r, 1, Qt.AlignRight)
            c.show()
            s.show()
            self.kutular[k] = (c, s)

    def hazirla(self, karistir=False):
        e, k = self.ekran, self.kisi.currentData()
        yeni, tekrar = self._yeniler() if k or not self.dosyalar else ([], 0)
        self.havuz = self.eski + self.yedek + yeni
        anahtar = [(x["kisa"], sum(y["kisa"] == x["kisa"] for y in self.havuz)) for x in self.havuz]
        if anahtar != getattr(self, "_anahtar", None):
            self._anahtar = anahtar
            self._kisileri_ciz(self.havuz)
        secili = {q for q, (c, _s) in self.kutular.items() if c.isChecked()}
        aday = [x for x in self.havuz if x["kisa"] in secili]
        n = e.tablo.rowCount()
        degisti = secili != self.ilk_secim or karistir
        if self.dosyalar and not k:
            self.sonuc = None
        elif not self.dosyalar and not degisti:
            self.sonuc = [dict(x, ekranda=True) if x["x"] is not None else None for x in e.olcum_kayitlari()]
        else:
            self.sonuc = cihaz.loq_dagit(aday, n, e.baglar(), self.koru)
        notlar, uy, sayi = [], [], {}
        for x in self.sonuc or []:
            if x:
                sayi[x["kisa"]] = sayi.get(x["kisa"], 0) + 1
        dolu = sum(sayi.values())
        if self.dosyalar and not k:
            notlar.append("Ölçümleri yapanı seçin; satırlar ona göre dağıtılır.")
        elif not secili:
            uy.append("En az bir kişi işaretli olmalı.")
        elif self.sonuc is None:
            uy.append("Bu kadar kişiye %d satırda yer yok." % n)
        else:
            notlar.append("%d ölçümden %d tanesi tabloda: %s.%s" % (len(aday), dolu, ", ".join("%s %d" % (a or "?", b) for a, b in sayi.items()),
                          " Kalın olanlar yeni." if any(x and not x.get("ekranda") for x in self.sonuc) else ""))
            if degisti or self.dosyalar:
                notlar.append("Tabloya girmeyen ölçümler silinmez, bu bilgisayarda saklanır. LOQ teyit seçimi yenilenir.")
            if dolu < n:
                uy.append("%d satır boş kalıyor. Yeni ölçüm ekleyebilir ya da elle girebilirsiniz." % (n - dolu))
            if len(secili) < 2:
                uy.append("Validasyon en az iki kişiyle yapılır.")
            if self.dosyalar and not yeni:
                uy.append("Dosyadaki ölçümler daha önce alınmış.")
            elif tekrar:
                uy.append("%d ölçüm daha önce alındığı için bir kez sayıldı." % tekrar)
        goster = self.sonuc or []
        self.tabloyu_yaz(["No", "Okunan", "Tarih", "Analizi yapan"], [[str(i + 1)] + (["", "", ""] if x is None else [
            sayi_yazisi(x["x"], 4), x["tarih"].strftime("%d.%m.%Y") if x["tarih"] else "", x["kisa"] or "–"]) for i, x in enumerate(goster)],
            koyu={i for i, x in enumerate(goster) if x and not x.get("ekranda")})
        self.karistir.setEnabled(self.sonuc is not None and len(aday) > n)
        self.bitir(notlar, uy, self.sonuc is not None and secili and (degisti or yeni))

    def yerlestir(self):
        tabloda = {id(x) for x in self.sonuc if x}
        self.ekran.yedek = [{a: x[a] for a in ("x", "tarih", "kisa")} for x in self.havuz if id(x) not in tabloda]
        self.ekran.olcumleri_yaz(self.sonuc)


def kisiler_dugmesi(ekran):
    d = QPushButton("Kişiler")
    d.setIcon(ikon("kisi", RENK["vurgu"]))
    d.setObjectName("metinDugme")
    d.setCursor(Qt.PointingHandCursor)
    d.setToolTip("Bir kişinin ölçümlerini çıkarın ya da daha önce çıkarılanı geri ekleyin")
    d.clicked.connect(lambda: kisileri_sec(ekran))
    return d


def kisileri_sec(ekran):
    if not (ekran.yedek or any(x["x"] is not None for x in ekran.olcum_kayitlari())):
        uyar(ekran, "Henüz ölçüm yok", "Önce ölçümleri elle girin ya da cihazdan alın.")
        return
    p = LoqPenceresi(ekran)
    p.exec()
    if p.secilen:
        p.yerlestir()
