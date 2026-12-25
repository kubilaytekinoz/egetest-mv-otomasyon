# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# CİHAZDAN AL
# LOQ, TA1 ve TÜ ekranlarındaki düğme. Cihazın .csv dosyaları seçilir, ne bulunduğu gösterilir, kişi seçilir;
# "Yerleştir" denince ekrana yazılır (Excel'e yine Kaydet ile geçer). Elle giriş olduğu gibi durur.
# Dosyaların okunması: cekirdek/cihaz.py
# ---------------------------------------------------------------------------
import datetime as dt
import os
import re

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QComboBox, QDateEdit, QFileDialog, QGridLayout, QLabel, QPushButton, QTableWidget, QTableWidgetItem, QHeaderView

from cekirdek import cihaz
from cekirdek.personel import personel_listesi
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
        for c, ad in enumerate(("Dosya", "Tarih")):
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
        t.setFixedHeight(32 + SATIR * min(len(satirlar), 11) + 4)

    def bitir(self, notlar, uyarilar, hazir):
        atlanan = [a for d in self.dosyalar for a in d["atlanan"]]
        if atlanan:
            uyarilar = uyarilar + ["Sonucu okunamayan satırlar atlandı: %s." % ", ".join(atlanan)]
        self.not_.setText("\n".join(notlar))
        self.not_.setVisible(bool(notlar))
        self.uyari.setText("\n".join(uyarilar))
        self.uyari.setVisible(bool(uyarilar))
        self.tamam.setEnabled(bool(hazir and self.kisi.currentData()))
        self.adjustSize()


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
    BASLIK = "Cihazdan al: TÜ"

    def ek_secenek(self):
        """Günde birden çok okuma varsa hangisinin yazılacağı sorulur; program kendi seçmez. Son seçim hatırlanır."""
        x, _ = cihaz.derisim_esle(self.dosyalar, self.ekran.seviye_adlari)
        self.coklu = max(len(cihaz.derisim_esle([d], self.ekran.seviye_adlari)[0][s]) for d in self.dosyalar for s in range(len(x)))
        self.hangi = QComboBox()
        self.hangi.addItem("Seçin", None)
        for i in range(self.coklu):
            self.hangi.addItem("%d. okuma" % (i + 1), i)
        self.hangi.addItem("Ortalaması", "ort")
        self.hangi.setFixedHeight(34)
        self.hangi.setCurrentIndex(max(0, self.hangi.findData((getattr(self.ekran.belge.metot, "veri", None) or {}).get("cihaz_okuma"))))
        self.hangi.activated.connect(lambda _i: self.hazirla())
        if self.coklu > 1:
            e = QLabel("Günde %d okuma var, hangisi yazılsın?" % self.coklu)
            e.setObjectName("alanEtiket")
            self.secenekler.addWidget(e, 0, 1)
            self.secenekler.addWidget(self.hangi, 1, 1)
            self.secenekler.setColumnStretch(1, 1)

    def _gunler(self):
        """[(dosya sırası, Excel'deki gün satırı ya da None)]: dosyadaki TÜ1, TÜ2 numarası; yoksa kişinin ilk boş günleri"""
        e, k = self.ekran, self.kisi.currentData()
        a = e.analistler.index(k) if k in e.analistler else None
        dolu = {r for r in range(e.tekrar) if a is not None and any((e._liste(s, a))[r] is not None for s in range(e.seviye_sayisi))}
        alinan, out = {d["gun"] - 1 for d in self.dosyalar if d["gun"]}, []
        for d in self.dosyalar:
            r = d["gun"] - 1 if d["gun"] else next((r for r in range(e.tekrar) if r not in dolu | alinan), None)
            if r is not None:
                alinan.add(r)
            out.append(r if r is not None and 0 <= r < e.tekrar else None)
        return out

    def hazirla(self):
        e, sec = self.ekran, self.hangi.currentData() if self.coklu > 1 else 0
        self.gunler, self.sonuc, yok, satir = self._gunler(), [], [], []
        for d, t, r in zip(self.dosyalar, self.tarihler, self.gunler):
            x, y = cihaz.derisim_esle([d], e.seviye_adlari)
            yok += y
            deger = []
            for o in x:
                v = [q["sonuc"] for q in o]
                deger.append(None if not v or sec is None else round(sum(v) / len(v), 4) if sec == "ort" else v[sec] if sec < len(v) else None)
            self.sonuc.append(deger)
            goster = [sayi_yazisi(v, 4) if v is not None else " / ".join(sayi_yazisi(q["sonuc"], 4) for q in o) or "–" for v, o in zip(deger, x)]
            satir.append(["%d. gün" % (r + 1) if r is not None else "Yer yok", tarih_oku(t).strftime("%d.%m.%Y")] + goster)
        self.tabloyu_yaz(["Gün", "Tarih"] + e.seviye_adlari, satir)
        notlar, uy = self.kisi_notu([(s, r) for r, x in zip(self.gunler, self.sonuc) if r is not None for s, v in enumerate(x) if v is not None])
        if sec is None:
            notlar.append("Hangi okumanın yazılacağını seçin.")
        if None in self.gunler:
            uy.append("Excel'de kişi başına %d gün var. Fazla dosya için önce üstteki gün sayısını artırın." % e.tekrar)
        cift = {r for r in self.gunler if r is not None and self.gunler.count(r) > 1}
        if cift:
            uy.append("Aynı güne ait birden çok dosya seçildi: TÜ%s." % ", TÜ".join(str(r + 1) for r in sorted(cift)))
        if yok:
            uy.append("Derişimi bu metotta olmayan okumalar alınmadı: %s." % ", ".join(yok))
        self.bitir(notlar, uy, sec is not None and None not in self.gunler and not cift)

    def yerlestir(self):
        e = self.ekran
        a = self.kisi_yeri()
        gun = e._liste("tarih", a)
        for r, t, x in zip(self.gunler, self.tarihler, self.sonuc):
            gun[r] = tarih_oku(t)
            for s, v in enumerate(x):
                if v is not None:
                    e.veri[(s, a)] = e._liste(s, a)
                    e.veri[(s, a)][r] = v
        e.veri[("tarih", a)] = gun
        m = getattr(e.belge, "metot", None)
        if self.coklu > 1 and m is not None and hasattr(m, "veri") and m.veri.get("cihaz_okuma") != self.hangi.currentData():
            m.veri["cihaz_okuma"] = self.hangi.currentData()
            m.kaydet()
        e._degisti()


class LoqPenceresi(CihazPenceresi):
    BASLIK = "Cihazdan al: LOQ"

    def ek_secenek(self):
        self.karistir = QPushButton("Yeniden karıştır")
        self.karistir.setObjectName("ikinciDugme")
        self.karistir.setCursor(Qt.PointingHandCursor)
        self.karistir.setAutoDefault(False)
        self.karistir.clicked.connect(self.hazirla)
        self.secenekler.addWidget(self.karistir, 1, 1)

    def hazirla(self):
        e, k = self.ekran, self.kisi.currentData()
        eski = [x for x in e.olcum_kayitlari() if x["x"] is not None]
        kalan = [(x["x"], x["tarih"], x["kisa"]) for x in eski]
        yeni, tekrar = [], 0
        for d, t in zip(self.dosyalar, self.tarihler):
            for o in d["okumalar"]:
                y = (o["sonuc"], tarih_oku(t), k)
                if y in kalan:                       # aynı dosya ikinci kez seçildiyse ölçümler çoğalmasın
                    kalan.remove(y)
                    tekrar += 1
                else:
                    yeni.append({"x": y[0], "tarih": y[1], "kisa": k, "yeni": True})
        n = e.tablo.rowCount()
        self.sonuc = cihaz.loq_dagit(eski + yeni, n, e.bagli_satirlar()) if k else None
        notlar, uy = [], []
        if not k:
            notlar.append("Kişiyi seçin; ölçümler ona göre dağıtılır.")
        elif not yeni:
            uy.append("Bu dosyadaki ölçümler zaten ekranda.")
        elif self.sonuc is None:
            uy.append("Excel'de bazı satırların tarihi formülle birbirine bağlı (ilk 4 satır gibi) ve oraya aynı kişinin aynı günkü yeterli ölçümü yok. "
                      "Değerleri elle girin.")
        else:
            sayi = {}
            for x in self.sonuc:
                if x:
                    sayi[x["kisa"]] = sayi.get(x["kisa"], 0) + 1
            notlar.append("Ekrandaki %d ve dosyadaki %d ölçümden rastgele %d tanesi: %s. Kalın olanlar yeni." % (
                len(eski), len(yeni), sum(sayi.values()), ", ".join("%s %d" % q for q in sayi.items())))
            notlar.append("Yerleştirince LOQ teyit için de yeniden seçim yapılır.")
        if tekrar and yeni:
            uy.append("%d ölçüm zaten ekranda olduğu için bir kez sayıldı." % tekrar)
        goster = self.sonuc or [dict(x) for x in (eski + yeni)[:n]]
        if self.sonuc is None:
            goster = yeni
        self.tabloyu_yaz(["No", "Okunan", "Tarih", "Analizi yapan"], [[str(i + 1)] + (["", "", ""] if x is None else [
            sayi_yazisi(x["x"], 4), x["tarih"].strftime("%d.%m.%Y") if x["tarih"] else "", x["kisa"] or "–"]) for i, x in enumerate(goster)],
            koyu={i for i, x in enumerate(goster) if x and x.get("yeni") and self.sonuc})
        self.karistir.setEnabled(self.sonuc is not None and len(eski) + len(yeni) > n)
        self.bitir(notlar, uy, self.sonuc is not None and yeni)

    def yerlestir(self):
        self.ekran.olcumleri_yaz(self.sonuc)
