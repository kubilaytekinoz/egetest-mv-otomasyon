# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# ARA KESİNLİK EKRANI  (TÜ, tekrarüretilebilirlik)
# JSON'da "tur": "ara_kesinlik" olan ekranlar bununla açılır.
#
# Görünüm TA1 ile aynıdır (MatrisEkrani'nden türer); Excel'deki yerleşim farklıdır:
#   TA1: her analist bir SÜTUN.   TÜ: her satır bir analistin bir GÜNÜ, derişimler yan yana.
# Şablondaki 3 analist x 7 gün sadece taslaktır. Analist ya da gün sayısı değişince:
#   - TÜ'de satır eklenir / silinir (sadece A:E; yan tablolar yerinde kalır)
#   - formül aralıkları (AVERAGE(C4:C24) ...) ve BELİRSİZLİK'teki başvurular birlikte güncellenir
#   - Grubbs tablo değeri ölçüm sayısına göre yazılır
#   - TÜ-ANOVA ve (yüklüyse) kalite kontrol kartı da yeni sayıya göre doldurulur
# ---------------------------------------------------------------------------
import datetime as dt
import re

from openpyxl.utils import column_index_from_string
from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QBrush, QFont, QGuiApplication
from PySide6.QtWidgets import (QLabel, QFrame, QGridLayout, QHBoxLayout, QVBoxLayout, QPushButton,
                               QDialog, QSpinBox, QAbstractSpinBox, QTableWidgetItem, QHeaderView, QAbstractItemView)

from cekirdek.belge import CalismaBelgesi
from motor import yapi
from motor.anova import grubbs_siniri
from .matris_ekrani import ANALIST_EN_AZ, MatrisEkrani, yerel_istatistik, kisi_bul
from .pencere import sigan_satir
from .parcalar import ikon, sor, uyar
from .stil import RENK
from .veri_ekrani import GirisTablosu, sayi_yazisi, sayi_oku, excel_tarihinden, excel_tarihine, SATIR_YUKSEKLIGI

T = "tarih"        # self.veri[(T, analist)] -> o analistin günleri (datetime.date ya da None)
GUN_EN_AZ, GUN_EN_COK = 2, 31


def tarih_coz(yazi):
    """'24.11.2023', '24-11-23', '24/11/2023' -> date;  boş -> None;  anlaşılmazsa ValueError"""
    y = yazi.strip()
    if not y:
        return None
    m = re.match(r"^(\d{1,2})[./-](\d{1,2})[./-](\d{2}|\d{4})(\s.*)?$", y)
    if not m:
        raise ValueError(yazi)
    yil = int(m.group(3))
    return dt.date(yil + 2000 if yil < 100 else yil, int(m.group(2)), int(m.group(1)))


def tarih_yazisi(d):
    return d.strftime("%d.%m.%Y") if d else ""


# ---------------------------------------------------------------------------
# Giriş penceresi: bir analistin bütün günleri ve derişimleri tek tabloda (Excel'deki blok gibi)
# ---------------------------------------------------------------------------
class AnalistPenceresi(QDialog):

    def __init__(self, ekran, a, seviye=0, parent=None):
        super().__init__(parent)
        self.ekran, self.a = ekran, a
        self.sonraki_istendi = False
        self.setWindowTitle("Değer girişi")
        kisa = ekran.analistler[a]
        kisi = kisi_bul(ekran.ayarlar, kisa)
        n, sv = ekran.tekrar, ekran.seviye_sayisi

        kok = QVBoxLayout(self)
        kok.setContentsMargins(24, 20, 24, 18)
        kok.setSpacing(14)
        bas = QHBoxLayout()
        bas.setSpacing(12)
        rozet = QLabel(kisa)
        rozet.setObjectName("kisaltmaRozet")
        rozet.setAlignment(Qt.AlignCenter)
        rozet.setFixedSize(48, 30)
        bas.addWidget(rozet)
        bl = QVBoxLayout()
        bl.setSpacing(0)
        b1 = QLabel(kisi["ad"] if kisi else kisa)
        b1.setObjectName("bolumBaslik")
        b2 = QLabel("%d gün, her derişimde günde bir ölçüm" % n)
        b2.setObjectName("ipucu")
        bl.addWidget(b1)
        bl.addWidget(b2)
        bas.addLayout(bl, 1)
        self.sirala = QPushButton("Günleri art arda doldur")
        self.sirala.setObjectName("metinDugme")
        self.sirala.setToolTip("İlk günün tarihinden başlayıp diğer günleri birer gün arttırarak yazar.")
        self.sirala.clicked.connect(self._gunleri_doldur)
        bas.addWidget(self.sirala)
        kok.addLayout(bas)

        # ---- tablo ----
        gorunen = sigan_satir(parent, min(n, 14), SATIR_YUKSEKLIGI)      # fazlası kaydırılır; ekrana göre değişir
        t = self.tablo = GirisTablosu()
        t.setColumnCount(sv + 2)
        t.setRowCount(n)
        t.setHorizontalHeaderLabels(["Gün", "Tarih"] + ekran.seviye_adlari)
        t.verticalHeader().setVisible(False)
        t.verticalHeader().setDefaultSectionSize(SATIR_YUKSEKLIGI)
        t.setShowGrid(False)
        t.setSelectionMode(QAbstractItemView.SingleSelection)
        t.setEditTriggers(QAbstractItemView.AllEditTriggers)
        t.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        hh = t.horizontalHeader()
        hh.setHighlightSections(False)
        hh.setFixedHeight(36)
        for c in range(sv + 2):
            t.horizontalHeaderItem(c).setTextAlignment((Qt.AlignLeft if c == 0 else Qt.AlignRight) | Qt.AlignVCenter)
            hh.setSectionResizeMode(c, QHeaderView.Fixed)
            t.setColumnWidth(c, 56 if c == 0 else 142 if c == 1 else 118)
        t.setFixedWidth(56 + 142 + 118 * sv + (16 if n > gorunen else 4))
        t.setFixedHeight(36 + SATIR_YUKSEKLIGI * gorunen + 4)
        self._ilk = {}
        for r in range(n):
            no = QTableWidgetItem(str(r + 1))
            no.setFlags(Qt.ItemIsEnabled)
            t.setItem(r, 0, no)
            for c in range(1, sv + 2):
                v = ekran._liste(T if c == 1 else c - 2, a)[r]
                yazi = tarih_yazisi(v) if c == 1 else sayi_yazisi(v, 3) if v is not None else ""
                it = QTableWidgetItem(yazi)
                it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                t.setItem(r, c, it)
                self._ilk[(r, c)] = (yazi, v)
        t.itemChanged.connect(lambda _i: self._yenile())
        kok.addWidget(t)

        # ---- anında özet: sütunların altında aynı hizada ----
        oz = QFrame()
        oz.setObjectName("pencereOzet")
        oz.setFixedWidth(t.width())
        g = QGridLayout(oz)
        g.setContentsMargins(12, 10, 18 if n <= gorunen else 30, 10)
        g.setSpacing(4)
        g.setColumnMinimumWidth(0, 56 + 142 - 16)
        self.ozet = {}
        for i, ad in enumerate(("ORT", "%RSD")):
            e = QLabel(ad)
            e.setObjectName("sonucAd")
            g.addWidget(e, i, 0)
            for s in range(sv):
                v = QLabel("–")
                v.setObjectName("pencereDeger")
                v.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
                g.addWidget(v, i, s + 1)
                g.setColumnStretch(s + 1, 1)
                self.ozet[(ad, s)] = v
        kok.addWidget(oz)
        self.not_ = QLabel()
        self.not_.setObjectName("ipucu")
        kok.addWidget(self.not_)

        alt = QHBoxLayout()
        alt.setSpacing(8)
        yap = QPushButton("Panodan yapıştır")
        yap.setIcon(ikon("yapistir", RENK["vurgu"]))
        yap.setObjectName("metinDugme")
        yap.setToolTip("Excel'den kopyaladığınız bloğu dağıtır: tarih ve ölçümler ya da sadece ölçümler.")
        yap.clicked.connect(lambda: self.yapistir(QGuiApplication.clipboard().text()))
        alt.addWidget(yap)
        alt.addStretch(1)
        vaz = QPushButton("Vazgeç")
        vaz.clicked.connect(self.reject)
        self.tamam = QPushButton("Kaydet")
        self.tamam.clicked.connect(lambda: self._kabul())
        self.sonraki = QPushButton("Kaydet, sonraki analiste geç", self)
        self.sonraki.clicked.connect(lambda: self._kabul(True))
        son = a + 1 >= len(ekran.analistler)
        self.sonraki.setVisible(not son)
        for d in (vaz, self.tamam, self.sonraki):
            d.setObjectName("ikinciDugme")
            alt.addWidget(d)
        (self.tamam if son else self.sonraki).setObjectName("anaDugme")
        for d in (yap, vaz, self.tamam, self.sonraki, self.sirala):
            d.setCursor(Qt.PointingHandCursor)
            d.setAutoDefault(False)
        kok.addLayout(alt)
        self._yenile()
        t.setCurrentCell(0, seviye + 2)
        t.setFocus()

    def _oku(self):
        """{(gün, sütun): değer}, hatalı hücreler. Dokunulmayan hücre dosyadaki tam değeriyle kalır."""
        out, hatali = {}, []
        for k, (yazi, v) in self._ilk.items():
            y = self.tablo.item(*k).text()
            if y == yazi:
                out[k] = v
                continue
            try:
                out[k] = tarih_coz(y) if k[1] == 1 else sayi_oku(y)
            except ValueError:
                out[k] = None
                hatali.append(k)
        return out, hatali

    def _yenile(self):
        deger, hatali = self._oku()
        self.tablo.blockSignals(True)
        for k in self._ilk:
            self.tablo.item(*k).setData(Qt.BackgroundRole, QBrush(QColor(RENK["hata_acik"])) if k in hatali else None)
        self.tablo.blockSignals(False)
        self.tablo.viewport().update()
        for s in range(self.ekran.seviye_sayisi):
            ist = yerel_istatistik([deger[(r, s + 2)] for r in range(self.ekran.tekrar)])
            self.ozet[("ORT", s)].setText(sayi_yazisi(ist["ort"], 3, sade=False) if ist["n"] else "–")
            self.ozet[("%RSD", s)].setText(sayi_yazisi(ist["rsd"], 2, sade=False) if ist.get("rsd") is not None else "–")
        self.not_.setText("Kırmızı hücreleri düzeltin. Örnek tarih: 24.11.2023, örnek sayı: 10,4" if hatali
                          else "Grubb kontrolü bütün analistlerin ölçümleri birlikte yapılır; sonucu ekranda görünür.")
        self.tamam.setEnabled(not hatali)
        self.sonraki.setEnabled(not hatali)

    def _gunleri_doldur(self):
        try:
            d = tarih_coz(self.tablo.item(0, 1).text())
        except ValueError:
            d = None
        if not d:
            self.not_.setText("Önce 1. günün tarihini yazın, örneğin 24.11.2023")
            self.tablo.setCurrentCell(0, 1)
            self.tablo.editItem(self.tablo.item(0, 1))
            return
        for r in range(1, self.ekran.tekrar):
            self.tablo.item(r, 1).setText(tarih_yazisi(d + dt.timedelta(days=r)))

    def yapistir(self, metin):
        """Sütun sayısına göre nereye yazılacağını bulur: derişim sayısı kadarsa ölçümler, bir fazlaysa
        tarih + ölçümler, iki fazlaysa analist + tarih + ölçümler. Daha azı seçili hücreden başlar."""
        satirlar = [x.split("\t") for x in metin.replace("\r", "").split("\n") if x.strip()]
        if not satirlar:
            return
        sv = self.ekran.seviye_sayisi
        en = max(len(x) for x in satirlar)
        if en == sv + 2:
            satirlar = [x[1:] for x in satirlar]
            en -= 1
        if en in (sv, sv + 1):
            self.tablo.setCurrentCell(0, 2 if en == sv else 1)
        self.tablo.yapistir("\n".join("\t".join(x) for x in satirlar))

    def _kabul(self, sonraki=False):
        # açık kalan hücre varsa yazılanı kabul et
        self.tablo.setCurrentCell(-1, -1)
        deger, hatali = self._oku()
        if hatali:
            self._yenile()
            return
        e = self.ekran
        for c in range(1, e.seviye_sayisi + 2):
            e.veri[(T if c == 1 else c - 2, self.a)] = [deger[(r, c)] for r in range(e.tekrar)]
        self.sonraki_istendi = sonraki
        self.accept()


# ---------------------------------------------------------------------------
# Ekran
# ---------------------------------------------------------------------------
class AraKesinlikEkrani(MatrisEkrani):
    YAPISTIR_IPUCU = ("TÜ sayfasındaki gibi kopyalanmış bütün satırları yapıştırır: "
                      "analistler alt alta; tarih ve derişimler yan yana.")
    KART_IPUCU = ("Karta tıklayınca analistin bütün günleri açılır. "
                  "Noktalar günlerin ortalama çevresindeki dağılımıdır.")
    SILINECEK = "satırları"
    EK_VERI = (T,)

    def _bilgi_karti(self):
        kart = QFrame()
        kart.setObjectName("bilgiKart")
        g = QGridLayout(kart)
        g.setContentsMargins(20, 14, 20, 14)
        g.setHorizontalSpacing(24)
        g.setVerticalSpacing(6)
        for c, ad in enumerate(("Gün sayısı", "Analistler")):
            e = QLabel(ad)
            e.setObjectName("alanEtiket")
            g.addWidget(e, 0, c)
        self.gun = QSpinBox()
        self.gun.setObjectName("girisKutu")
        self.gun.setRange(GUN_EN_AZ, GUN_EN_COK)
        self.gun.setFixedSize(110, 34)
        self.gun.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.gun.setButtonSymbols(QAbstractSpinBox.NoButtons)
        self.gun.setKeyboardTracking(False)       # '12' yazarken önce 1 güne düşmesin
        self.gun.setToolTip("Her analistin kaç farklı günde ölçüm yaptığı")
        self.gun.valueChanged.connect(self._gun_degisti)
        g.addWidget(self.gun, 1, 0)
        sat = QHBoxLayout()
        self.analist_ozeti = QLabel()
        self.analist_ozeti.setObjectName("analistOzeti")
        self.ekle_dugme = QPushButton("Analist ekle")
        self.ekle_dugme.setObjectName("ikinciDugme")
        self.ekle_dugme.setIcon(ikon("arti", RENK["vurgu"]))
        self.ekle_dugme.setCursor(Qt.PointingHandCursor)
        self.ekle_dugme.clicked.connect(self._analist_menusu)
        sat.addWidget(self.analist_ozeti)
        sat.addStretch(1)
        sat.addWidget(self.ekle_dugme)
        g.addLayout(sat, 1, 1)
        g.setColumnStretch(1, 1)
        return kart

    # ------------------------------------------------------------------
    # Excel'deki yerleşim
    # ------------------------------------------------------------------
    def _liste(self, s, a):
        """Analistin s derişimindeki (ya da tarih) listesi; hep gün sayısı kadar."""
        x = list(self.veri.get((s, a)) or [])[:self.tekrar]
        return x + [None] * (self.tekrar - len(x))

    def _yerlesim(self):
        y, p, a = self.yapi, self.belge.paket, self.anova
        self._yerlesim_belgesi = self.belge
        self.ilk = self.tanim["ilk_satir"]
        ort = yapi.metin_satiri(p, self.sayfa, y["capa_sutunu"], y["capa"], self.ilk)
        if ort is None:
            raise ValueError("%s sayfasında '%s' satırı bulunamadı; dosya beklenen şablonda değil."
                             % (self.sayfa, y["capa"]))
        self.ort = ort                       # özet satırlarının başı; veri satırları hemen üstünde biter
        self.satir_sayisi = ort - self.ilk
        for s in self.tanim["sonuclar"]:     # paneldeki sonuç hücreleri de satır sayısıyla kayar
            if "ofset" in s:
                s["hucre"] = "%s%d" % (s["sutun"], ort + s["ofset"])
        self.anova_kolonlar = yapi.gruplar(p, a["sayfa"], a["baslik_satiri"],
                                           column_index_from_string(a["ilk_sutun"]), self.seviye_sayisi)
        self.anova_bloklar = yapi.anova_bloklari(p, a["sayfa"])
        ilk_blok = yapi.metin_satiri(p, a["sayfa"], "B", "Anova: Tek Etken", a["veri_ilk_satir"])
        self.anova_gun = ilk_blok - 1 - a["veri_ilk_satir"]     # arada bir boş satır var
        self._bicimi_sakla()

    # ---- satırların biçimi (kalın yazı, blok çizgileri) analistle birlikte taşınır ----
    BICIM_SUTUNLARI = "ABCDE"

    def _satir_sahipleri(self):
        """{kısaltma: [satır no, ...]} — dosyadaki haliyle"""
        out = {}
        for r in range(self.ilk, self.ort):
            k = str(yapi.hucre_metni(self.belge.paket, self.sayfa, "A%d" % r) or "").strip()
            out.setdefault(k, []).append(r)
        return out

    def _bicim_oku(self):
        b = super()._bicim_oku()
        for k, satirlar in self._satir_sahipleri().items():
            x = [{c: yapi.stil_oku(self.belge.paket, self.sayfa, "%s%d" % (c, r)) for c in self.BICIM_SUTUNLARI}
                 for r in satirlar]
            b[("satir", k)] = x
            b.setdefault(("satir", None), x)
        return b

    def _bicim_uygula(self):
        super()._bicim_uygula()
        st = {}
        for a, k in enumerate(self.analistler):
            x = self._bicim.get(("satir", k), self._bicim.get(("satir", None)))
            for i in range(self.tekrar if x else 0):
                # ilk ve son satır bloğun kenar çizgilerini taşır; aradakiler ikinci satır gibi
                kaynak = x[0] if i == 0 else x[-1] if i == self.tekrar - 1 else x[min(1, len(x) - 1)]
                for c, s in kaynak.items():
                    st["%s%d" % (c, self.ilk + a * self.tekrar + i)] = s
        yapi.stil_yaz(self.belge.paket, self.sayfa, st)

    def _uyumlu(self):
        n = len(self.analistler)
        return (n > 0 and self.satir_sayisi == n * self.tekrar and self.anova_gun == self.tekrar
                and all(len(g) == n for g in self.anova_kolonlar)
                and all(len(b["ozet"]) == n for b in self.anova_bloklar))

    def _yapiyi_esitle(self):
        if self._yerlesim_belgesi is not self.belge:
            self._yerlesim()
        n, gun = len(self.analistler), self.tekrar
        if n == 0 or self._uyumlu():
            return
        y, a = self.yapi, self.anova

        def islem(paket):
            yapi.satirlari_ayarla(paket, self.sayfa, self.ilk, self.ort - 1, n * gun, bant=tuple(y["bant"]))
            v0 = a["veri_ilk_satir"]
            yapi.satirlari_ayarla(paket, a["sayfa"], v0, v0 + self.anova_gun - 1, gun)
            bant = (a["baslik_satiri"], v0 + gun)
            yapi.gruplari_ayarla(paket, a["sayfa"], a["baslik_satiri"], column_index_from_string(a["ilk_sutun"]),
                                 self.seviye_sayisi, n, bant=bant, kopya_bandi=bant)
            yapi.anova_bloklarini_ayarla(paket, a["sayfa"], n)
        self.belge.yapi_degistir(islem)
        self._yerlesim()

    def yukle(self):
        """Excel'deki satırları analistlere ayırır: A sütununda aynı kısaltmalı satırlar bir analistindir."""
        self._yukleniyor = True
        self._yerlesim()
        y, d = self.yapi, self.belge.deger
        self.seviye_adlari = [str(d(self.sayfa, "%s%d" % (c, y["baslik_satiri"])) or c).strip() for c in y["sutunlar"]]
        self.analistler, self.veri = [], {}
        satirlar = {}
        for r in range(self.ilk, self.ort):
            kisa = str(d(self.sayfa, "%s%d" % (y["analist_sutunu"], r)) or "").strip()
            deger = [d(self.sayfa, "%s%d" % (c, r)) for c in y["sutunlar"]]
            if not kisa and all(v is None for v in deger):
                continue
            t = excel_tarihinden(d(self.sayfa, "%s%d" % (y["tarih_sutunu"], r)))
            satirlar.setdefault(kisa, []).append((t, deger))
        self.tekrar = max([GUN_EN_AZ] + [len(x) for x in satirlar.values()]) if satirlar else 7
        for a, (kisa, liste) in enumerate(satirlar.items()):
            self.analistler.append(kisa)
            bos = [None] * (self.tekrar - len(liste))
            self.veri[(T, a)] = [x[0] for x in liste] + bos
            for s in range(self.seviye_sayisi):
                self.veri[(s, a)] = [x[1][s] for x in liste] + bos
        self.gun.setValue(self.tekrar)
        self._yukleniyor = False
        self.hatali.clear()
        self._yeniden_diz()

    # ------------------------------------------------------------------
    # Gün sayısı ve giriş
    # ------------------------------------------------------------------
    def _gun_degisti(self, yeni):
        if self._yukleniyor or yeni == self.tekrar:
            return
        silinecek = sum(1 for (s, _a), x in self.veri.items() if s != T for v in x[yeni:] if v is not None)
        if silinecek and not sor(self, "Gün sayısını azalt",
                                 "%d. günden sonraki %d ölçüm silinsin mi?" % (yeni, silinecek), "Sil", tehlike=True):
            self.gun.blockSignals(True)
            self.gun.setValue(self.tekrar)
            self.gun.blockSignals(False)
            return
        self.tekrar = yeni
        for k in list(self.veri):
            self.veri[k] = self._liste(*k)
        self._yeniden_diz()
        self._degisti()

    def _uyumu_goster(self):
        n = len(self.analistler)
        self.analist_ozeti.setText("%d analist, her derişimde %d ölçüm" % (n, n * self.tekrar) if n
                                   else "Analist seçilmedi")
        self.uyari.setVisible(False)

    def pencere_ac(self, s, a):
        while True:
            p = AnalistPenceresi(self, a, s, self)
            if p.exec() != QDialog.Accepted:
                return
            self._degisti()
            if not p.sonraki_istendi:
                return
            a += 1

    def yapistir(self, metin):
        """TÜ'deki gibi kopyalanan bütün satırlar: [analist] [tarih] 10 50 100. Analistler alt alta, gün sayısı kadar."""
        n, sv = len(self.analistler), self.seviye_sayisi
        if not n:
            uyar(self, "Yapıştır", "Önce analistleri ekleyin; satırlar onlara sırayla dağıtılır.")
            return
        satirlar = []
        for x in metin.replace("\r", "").split("\n"):
            h = [y.strip() for y in x.split("\t")]
            if len(h) < sv:
                continue
            try:
                deger = [sayi_oku(y) for y in h[-sv:]]
            except ValueError:
                continue            # başlık satırı
            tarih = None
            for y in h[:-sv]:
                try:
                    tarih = tarih_coz(y) or tarih
                except ValueError:
                    pass
            satirlar.append((tarih, deger))
        if len(satirlar) != n * self.tekrar:
            uyar(self, "Yapıştır", "Panoda %d ölçüm satırı var; %d analist ve %d gün için %d satır gerekiyor. "
                 "Gün sayısını ya da analistleri düzeltip yeniden deneyin." % (len(satirlar), n, self.tekrar, n * self.tekrar))
            return
        for a in range(n):
            blok = satirlar[a * self.tekrar:(a + 1) * self.tekrar]
            if any(t for t, _v in blok):
                self.veri[(T, a)] = [t for t, _v in blok]
            for s in range(sv):
                self.veri[(s, a)] = [v[s] for _t, v in blok]
        self._degisti()

    # ------------------------------------------------------------------
    # Excel'e yazılacaklar
    # ------------------------------------------------------------------
    def _olcum_sayisi(self, s):
        return sum(v is not None for a in range(len(self.analistler)) for v in self._liste(s, a))

    def _girisler(self, onizleme):
        out, y, s0 = {}, self.yapi, self.sayfa
        if not self._uyumlu():
            return out
        for a, kisa in enumerate(self.analistler):
            tarih = self._liste(T, a)
            for r in range(self.tekrar):
                satir = self.ilk + a * self.tekrar + r
                t = tarih[r]
                out[(s0, "%s%d" % (y["analist_sutunu"], satir))] = kisa
                out[(s0, "%s%d" % (y["tarih_sutunu"], satir))] = excel_tarihine(t) if t and onizleme else t
                for s, c in enumerate(y["sutunlar"]):
                    out[(s0, "%s%d" % (c, satir))] = self._liste(s, a)[r]
        for s, c in enumerate(y["sutunlar"]):       # Grubbs tablo değeri: G(0.05, ölçüm sayısı)
            g = grubbs_siniri(self._olcum_sayisi(s))
            if g:
                for of in self.tanim["grubbs"]["ofsetler"]:
                    out[(s0, "%s%d" % (c, self.ort + of))] = round(g, 3)
        if not onizleme:
            out.update(self._anova_girisleri(None))
        return out

    # ------------------------------------------------------------------
    # Kartlar, istatistikler, durum
    # ------------------------------------------------------------------
    def _ist_hucre(self, s, ofset):
        return self.belge.deger(self.sayfa, "%s%d" % (self.yapi["sutunlar"][s], self.ort + ofset))

    def _kotu(self, s, ist):
        return bool(ist.get("karar")) and "DEĞİL" in str(self._ist_hucre(s, ist["karar"]) or "").upper()

    def _kart_durumu(self, s, a):
        x = self._liste(s, a)
        dolu = [v for v in x if v is not None]
        if not dolu:
            return "bos"
        if len(dolu) < self.tekrar:
            return "eksik"
        # Grubbs bütün ölçümlere birlikte bakar; aykırı değer hangi analistteyse onun kartı işaretlenir
        if self._uyumlu():
            hepsi = [v for b in range(len(self.analistler)) for v in self._liste(s, b) if v is not None]
            for ist in self.istatistikler:
                if self._kotu(s, ist) and ((ist["ad"] == "Grubb low" and min(hepsi) in dolu)
                                           or (ist["ad"] == "Grubb High" and max(hepsi) in dolu)):
                    return "degil"
        return "uygun"

    def _sinir(self, ist, s=None):
        if "limit_ofset" in ist:
            v = self._ist_hucre(s or 0, ist["limit_ofset"])
            return "< " + sayi_yazisi(v, 3) if v is not None else ""
        return ist.get("limit", "")

    def _istatistik_tablosunu_kur(self):
        t = self.ist_tablo
        t.clear()
        basliklar = [""] + [i["ad"] for i in self.istatistikler] + ["Uygunluk"]
        t.setColumnCount(len(basliklar))
        for c, b in enumerate(basliklar):
            it = QTableWidgetItem(b)
            it.setTextAlignment((Qt.AlignLeft if c == 0 else Qt.AlignRight) | Qt.AlignVCenter)
            t.setHorizontalHeaderItem(c, it)
        hh = t.horizontalHeader()
        hh.setFixedHeight(48)
        for c in range(len(basliklar)):
            sabit = c in (0, len(basliklar) - 1)
            hh.setSectionResizeMode(c, QHeaderView.Fixed if sabit else QHeaderView.Stretch)
            if sabit:
                t.setColumnWidth(c, 72 if c == 0 else 78)
        t.setRowCount(self.seviye_sayisi)
        for s, ad in enumerate(self.seviye_adlari):
            t.setItem(s, 0, QTableWidgetItem(ad))
            t.setRowHeight(s, 34)
        t.setFixedHeight(48 + 34 * self.seviye_sayisi + 4)
        t.setVisible(bool(self.analistler))

    def _istatistikleri_yaz(self):
        t, uyumlu = self.ist_tablo, self._uyumlu()
        for c, ist in enumerate(self.istatistikler):
            sinir = self._sinir(ist) if uyumlu else ""
            t.horizontalHeaderItem(c + 1).setText(ist["ad"] + ("\n" + sinir if sinir else ""))
        for s in range(self.seviye_sayisi):
            kotu_var = False
            for c, ist in enumerate(self.istatistikler):
                v = self._ist_hucre(s, ist["ofset"]) if uyumlu else None
                it = QTableWidgetItem(sayi_yazisi(v, ist["ondalik"], sade=False) if isinstance(v, (int, float)) else "–")
                it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                it.setToolTip(ist.get("aciklama", ""))
                if uyumlu and self._kotu(s, ist):
                    kotu_var = True
                    it.setForeground(QBrush(QColor(RENK["hata"])))
                    it.setBackground(QBrush(QColor(RENK["hata_acik"])))
                    it.setToolTip("UYGUN DEĞİL, sınır %s" % self._sinir(ist, s))
                t.setItem(s, c + 1, it)
            tam = uyumlu and self._olcum_sayisi(s) == self.satir_sayisi
            it = QTableWidgetItem("DEĞİL" if kotu_var else "UYGUN" if tam else "eksik")
            it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            it.setForeground(QBrush(QColor(RENK["hata"] if kotu_var else RENK["uygun"] if tam else RENK["ikincil"])))
            f = QFont()
            f.setWeight(QFont.Bold)
            it.setFont(f)
            t.setItem(s, len(self.istatistikler) + 1, it)

    def _karar_hucreleri(self, _s):
        return ["%s%d" % (c, self.ort + i["karar"]) for sv, c in enumerate(self.yapi["sutunlar"])
                if any(self._kart_durumu(sv, a) != "bos" for a in range(len(self.analistler)))
                for i in self.istatistikler if i.get("karar")]

    def durum(self):
        if not self.analistler:
            return "bos", "Analist eklenmedi"
        ds = [self._kart_durumu(s, a) for s in range(self.seviye_sayisi) for a in range(len(self.analistler))]
        if all(d == "bos" for d in ds):
            return "bos", "Henüz veri girilmedi"
        kotu = sum(self._kotu(s, i) for s in range(self.seviye_sayisi) for i in self.istatistikler) if self._uyumlu() else 0
        kotu += sum(1 for r in self.anova_sonuclari if r and r["F"] >= r["F_kritik"])
        if kotu:
            return "degil", "%d kontrol UYGUN DEĞİL" % kotu
        eksik = ds.count("bos") + ds.count("eksik")
        if eksik:
            return "eksik", "%d / %d kart tamamlandı" % (len(ds) - eksik, len(ds))
        if len(self.analistler) < ANALIST_EN_AZ:
            return "eksik", "En az %d analist olmalı" % ANALIST_EN_AZ
        return "uygun", "UYGUN, %d analist, %d gün" % (len(self.analistler), self.tekrar)

    # ------------------------------------------------------------------
    # Kalite kontrol kartı: gözlemler = 50 mg/L ölçümleri
    # ------------------------------------------------------------------
    def kk_aktar(self, metot, ayarlar):
        """KK kartı yüklüyse 50 mg/L ölçümlerini gözlem sütununa yazar. (kaydedilen yol, mesaj) döner.
        Xort ve s formüllerinin aralığı (B9:B29) ölçüm sayısına göre uzar / kısalır, Excel'de satır
        eklenince olacağı gibi. Kartta bu ölçümlerin altına sonradan gözlem eklenmişse karta dokunmaz."""
        k = self.tanim.get("kk")
        if not k or not metot.sablon_yolu("kk") or not self.analistler:
            return None, None
        yeni = [v for a in range(len(self.analistler)) for v in self._liste(k["seviye"], a)]
        if any(v is None for v in yeni):
            return None, "%s ölçümleri eksik olduğu için KK kartı güncellenmedi" % self.seviye_adlari[k["seviye"]]
        b = CalismaBelgesi(metot, ayarlar, "kk")
        syf, sut, ilk = k["sayfa"], k["sutun"], k["ilk_satir"]
        desen = re.compile(r"(\$?%s\$?%d:\$?%s\$?)(\d+)" % (sut, ilk, sut))
        m = desen.search(b.hesap.formuller.get((syf, k["aralik_hucreleri"][0]), ""))
        if not m:
            return None, "KK kartı beklenen şablonda değil, güncellenmedi"
        eski_son, yeni_son = int(m.group(2)), ilk + len(yeni) - 1
        eski = [b.deger(syf, "%s%d" % (sut, r)) for r in range(ilk, eski_son + 1)]
        if len(eski) == len(yeni) and all(x is not None and abs(x - y) < 1e-9 for x, y in zip(eski, yeni)):
            return None, None                # kart zaten güncel
        if yeni_son != eski_son:
            if any(b.deger(syf, "%s%d" % (sut, r)) is not None for r in range(eski_son + 1, eski_son + 400)):
                return None, "KK kartına sonradan gözlem eklenmiş, güncellenmedi"

            def aralik(paket):
                yol = paket.sayfalar[syf]
                for c in paket._xml(yol).iter(yapi.N + "c"):
                    f = c.find(yapi.N + "f")
                    if c.get("r") in k["aralik_hucreleri"] and f is not None:
                        f.text = desen.sub(lambda x: x.group(1) + str(yeni_son), f.text)
                paket.degisen.add(yol)
            b.yapi_degistir(aralik)
        gercek = b.deger(syf, "%s%d" % (k["gercek_sutun"], ilk))
        g = {}
        for i, r in enumerate(range(ilk, max(eski_son, yeni_son) + 1)):
            g[(syf, "%s%d" % (sut, r))] = yeni[i] if i < len(yeni) else None
            if i < len(yeni):
                g[(syf, "%s%d" % (k["gercek_sutun"], r))] = gercek
        return b.kaydet(g), "KK kartı da güncellendi"
