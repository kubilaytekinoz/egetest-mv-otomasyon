# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# CİHAZDAN AL
# LOQ, TA1 ve TÜ ekranlarındaki düğme. LOQ'daki "Kişiler" düğmesi de aynı pencereyi dosyasız açar (kişi çıkar / geri ekle).
# Cihazın .csv dosyaları seçilir, ne bulunduğu gösterilir, kişi seçilir;
# "Yerleştir" denince ekrana yazılır (Excel'e yine Kaydet ile geçer). Elle giriş olduğu gibi durur.
# Dosyaların okunması: cekirdek/cihaz.py
# ---------------------------------------------------------------------------
import datetime as dt
import os
import re

from PySide6.QtCore import Qt, QTimer
from PySide6.QtWidgets import (QCheckBox, QComboBox, QDateEdit, QFileDialog, QFrame, QGridLayout, QLabel, QPushButton, QTableWidget,
                               QTableWidgetItem, QHeaderView)

from cekirdek import cihaz
from .matris_ekrani import kisi_bul
from .parcalar import _Pencere, ikon, uyar
from .stil import RENK
from .veri_ekrani import personel_doldur, sayi_yazisi, tarih_oku, tarih_yaz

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
                 % (d["dosya"], cihaz.ADLAR[d["tur"]], cihaz.ADLAR[d["tur"]]) if d["tur"] != "gk" else
                 "%s geri kazanım dosyası; şimdilik elle giriliyor." % d["dosya"])
            return
        dosyalar.append(d)
    dosyalar.sort(key=lambda d: (d["gun"] or 0, d["tarih"] or dt.date.min, d["dosya"]))
    p = {"loq": LoqPenceresi, "ta": TaPenceresi, "tu": TuPenceresi}[tur](ekran, dosyalar)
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
        self.tablo = QTableWidget()
        self.tablo.setObjectName("matrisTablo")
        self.tablo.verticalHeader().setVisible(False)
        self.tablo.setEditTriggers(QTableWidget.NoEditTriggers)
        self.tablo.setSelectionMode(QTableWidget.NoSelection)
        self.tablo.setFocusPolicy(Qt.NoFocus)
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
    """TA1 ve TÜ'nün ortak kısmı"""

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

    def hazirla(self):
        e = self.ekran
        self.sonuc, yok = cihaz.derisim_esle(self.dosyalar, e.seviye_adlari)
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
        if yok:
            uy.append("Derişimi bu metotta olmayan okumalar alınmadı: %s." % ", ".join(yok))
        self.bitir(notlar, uy, any(self.sonuc))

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

    def _secenek(self, satir, sutun, ad, liste):
        e, k = QLabel(ad), QComboBox()
        e.setObjectName("alanEtiket")
        for yazi, deger in liste:
            k.addItem(yazi, deger)
        k.setFixedHeight(34)
        k.activated.connect(lambda _i: self.hazirla())
        self.secenekler.addWidget(e, satir, sutun)
        self.secenekler.addWidget(k, satir + 1, sutun)
        return e, k

    def ek_secenek(self):
        self.eski_etiket, self.eski_sec = self._secenek(2, 0, "Bu kişinin ekrandaki ölçümleri", [
            ("Kalsın, yenileri altına ekle", "ekle"), ("Silinsin, sadece dosyadakiler yazılsın", "sil")])
        self.sigma_etiket, self.sigma = self._secenek(4, 0, "", [("", None)])

    def _eskiler(self):
        """Kişinin ekranda dolu olan satırları: [(tarih, [değerler])]"""
        e, k = self.ekran, self.kisi.currentData()
        if k not in e.analistler:
            return []
        a = e.analistler.index(k)
        t, v = e._liste("tarih", a), [e._liste(s, a) for s in range(e.seviye_sayisi)]
        return [(t[r], [x[r] for x in v]) for r in range(e.tekrar) if any(x[r] is not None for x in v)]

    def hazirla(self):
        e, yok, yeni, gunde = self.ekran, [], [], {}
        eski = self._eskiler()
        self.eski_etiket.setVisible(bool(eski))
        self.eski_sec.setVisible(bool(eski))
        if eski and self.eski_sec.currentData() == "sil":
            eski = []
        kalan, ayni = list(eski), 0
        for d, t in zip(self.dosyalar, self.tarihler):
            x, y = cihaz.derisim_esle([d], e.seviye_adlari)
            yok += y
            for i in range(max(len(o) for o in x)):
                s = (tarih_oku(t), [o[i]["sonuc"] if i < len(o) else None for o in x])
                gunde[s[0]] = gunde.get(s[0], 0) + 1
                if s in kalan:                       # aynı dosya ikinci kez seçildiyse satır çoğalmasın
                    kalan.remove(s)
                    ayni += 1
                else:
                    yeni.append(s)
        n, cap = len(eski) + len(yeni), e.tekrar
        # sığmıyorsa ne yapılacağını kullanıcı seçer
        tasti, onceki = n > cap, self.sigma.currentData()
        self.sigma_etiket.setVisible(tasti)
        self.sigma.setVisible(tasti)
        if tasti:
            self.sigma_etiket.setText("%d ölçüm var, Excel'de kişi başına %d satır var" % (n, cap))
            self.sigma.clear()
            for yazi, d in [("Seçin", None)] + ([("Satır sayısını %d yap" % n, "artir")] if n <= e.gun.maximum() else []) + [("Baştan %d tanesini al" % cap, "ilk")]:
                self.sigma.addItem(yazi, d)
            self.sigma.setCurrentIndex(max(0, self.sigma.findData(onceki)))
        karar = self.sigma.currentData() if tasti else None
        self.satirlar = (eski + yeni)[:cap if karar == "ilk" else None]
        self.tabloyu_yaz(["Ölçüm", "Tarih"] + e.seviye_adlari, [
            [str(i + 1), t.strftime("%d.%m.%Y") if t else "–"] + [sayi_yazisi(v, 4) if v is not None else "–" for v in x]
            for i, (t, x) in enumerate(self.satirlar)], koyu=range(len(eski), n) if eski else ())
        k, notlar, uy = self.kisi.currentData(), [], []
        if not k:
            notlar.append("Kişiyi seçin.")
        elif k not in e.analistler:
            notlar.append("%s bu adıma yeni analist olarak eklenecek." % k)
        notlar.append("%d dosyadan %d okuma alındı.%s%s" % (len(self.dosyalar), sum(gunde.values()),
                      " Bir günde birden çok okuma varsa hepsi aynı tarihle alt alta yazılır." if max(gunde.values(), default=0) > 1 else "",
                      " Kalın olanlar yeni." if eski and yeni else ""))
        if karar == "artir":
            uy.append("Satır sayısı bütün analistlerde %d olur; diğerlerinin yeni satırları boş kalır." % n)
        if ayni:
            uy.append("%d okuma zaten ekranda, bir daha yazılmayacak." % ayni)
        if yok:
            uy.append("Derişimi bu metotta olmayan okumalar alınmadı: %s." % ", ".join(yok))
        self.bitir(notlar, uy, yeni and (karar or not tasti))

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


class LoqPenceresi(CihazPenceresi):
    """Dosyayla açılırsa yeni ölçümleri ekler; dosyasız açılırsa ("Kişiler") sadece kimlerin ölçümlerinin duracağı seçilir.
    Tabloya sığmayan ve çıkarılan kişilere ait ölçümler atılmaz, ekran.yedek'te saklanır (veri_ekrani.py)."""
    BASLIK = "Cihazdan al: LOQ"

    def __init__(self, ekran, dosyalar=()):
        if not dosyalar:
            self.BASLIK = "LOQ'daki kişiler"
        self.eski = [dict(x, ekranda=True) for x in ekran.olcum_kayitlari() if x["x"] is not None]
        self.yedek = [dict(x) for x in ekran.yedek]
        self.kutular, self.koru = {}, not dosyalar
        self.ilk_secim = {x["kisa"] for x in self.eski}
        super().__init__(ekran, list(dosyalar))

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
            self.sonuc = cihaz.loq_dagit(aday, n, e.bagli_satirlar(), e.teyit_satirlari(), self.koru)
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
