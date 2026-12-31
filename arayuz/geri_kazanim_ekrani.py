# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# GERİ KAZANIM EKRANI   (JSON'da "tur": "geri_kazanim")
#
# Kullanıcı girer : tarih, numune, spike, analistler, her analistin okunan değerleri
# Program yazar   : teorik = numune + spike, okuma no
# Excel hesaplar  : geri kazanım, ORT, SD, U(x), Ui, relatif belirsizlik (formüllere dokunulmaz)
# Sadece ekranda  : Tablo 8'deki sınır kontrolü (%80 - 110 gibi) ve t testi. Excel'deki t testi
#                   hücresi (#REF!) olduğu gibi kalır.
#
# Analist ve okuma sayısı serbesttir; Excel'deki satırlar buna göre artar / azalır (TÜ gibi).
# ---------------------------------------------------------------------------
import datetime as dt
import math
import re

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QBrush, QFont, QGuiApplication
from PySide6.QtWidgets import (QLabel, QFrame, QGridLayout, QHBoxLayout, QVBoxLayout, QPushButton, QDialog,
                               QLineEdit, QSpinBox, QAbstractSpinBox, QDateEdit, QTableWidgetItem, QHeaderView,
                               QAbstractItemView, QWidget)

from cekirdek.tablolar import tablo
from motor import yapi
from motor.anova import f_kritik
from .ara_kesinlik_ekrani import AraKesinlikEkrani
from .matris_ekrani import ANALIST_EN_AZ, yerel_istatistik, kisi_bul
from .pencere import sigan_satir
from .parcalar import ikon, sor, uyar, stil_yenile
from .stil import RENK
from .veri_ekrani import (GirisTablosu, sayi_yazisi, sayi_oku, excel_tarihinden, excel_tarihine, tarih_yaz,
                          tarih_oku, SATIR_YUKSEKLIGI)

ANALIST = 2        # B sütunu


def yuzde(x, ondalik=1):
    return "%" + sayi_yazisi(x * 100, ondalik, sade=False)


class OkumaPenceresi(QDialog):
    """Bir analistin okunan değerleri; yanında geri kazanım anında hesaplanır."""
    SUTUNLAR = (("Okuma", 110), ("Spiked okunan (mg/L)", 232), ("Geri kazanım", 166))
    OKUNAN, GK = 1, 2          # sütun sırası; bakırda araya spiked teorik ve numune girer

    def __init__(self, ekran, a, parent=None):
        super().__init__(parent)
        self.ekran, self.a = ekran, a
        self.sonraki_istendi = False
        self.setWindowTitle("Okunan değerler")
        kisa, n = ekran.analistler[a], ekran.tekrar
        kisi = kisi_bul(ekran.ayarlar, kisa)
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
        self.b2 = QLabel(ekran.pencere_notu())
        self.b2.setObjectName("ipucu")
        bl.addWidget(b1)
        bl.addWidget(self.b2)
        bas.addLayout(bl, 1)
        kok.addLayout(bas)
        self._ek_alanlar(kok)

        gorunen = sigan_satir(parent, min(n, 14), SATIR_YUKSEKLIGI)      # fazlası kaydırılır; ekrana göre değişir
        t = self.tablo = GirisTablosu()
        t.setColumnCount(len(self.SUTUNLAR))
        t.setRowCount(n)
        t.setHorizontalHeaderLabels([ad for ad, _g in self.SUTUNLAR])
        t.verticalHeader().setVisible(False)
        t.verticalHeader().setDefaultSectionSize(SATIR_YUKSEKLIGI)
        t.setShowGrid(False)
        t.setSelectionMode(QAbstractItemView.SingleSelection)
        t.setEditTriggers(QAbstractItemView.AllEditTriggers)
        t.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        hh = t.horizontalHeader()
        hh.setHighlightSections(False)
        hh.setFixedHeight(36)
        for c, (_ad, g) in enumerate(self.SUTUNLAR):
            hh.setSectionResizeMode(c, QHeaderView.Fixed)
            t.setColumnWidth(c, g)
            t.horizontalHeaderItem(c).setTextAlignment((Qt.AlignLeft if c == 0 else Qt.AlignRight) | Qt.AlignVCenter)
        t.setFixedWidth(sum(g for _ad, g in self.SUTUNLAR) + (16 if n > gorunen else 4))
        t.setFixedHeight(36 + SATIR_YUKSEKLIGI * gorunen + 4)
        self._ilk = []
        for r, v in enumerate(ekran._liste(0, a)):
            yazi = sayi_yazisi(v, 3) if v is not None else ""
            self._ilk.append((yazi, v))
            for c, y in enumerate([str(r + 1), *self._ek_hucreler(r), yazi, ""]):
                it = QTableWidgetItem(y)
                it.setTextAlignment((Qt.AlignLeft if c == 0 else Qt.AlignRight) | Qt.AlignVCenter)
                if c in (0, self.GK):
                    it.setFlags(Qt.ItemIsEnabled)
                t.setItem(r, c, it)
        t.itemChanged.connect(self._hucre_degisti)
        kok.addWidget(t, 0, Qt.AlignHCenter)
        self.not_ = QLabel()
        self.not_.setObjectName("ipucu")
        self.not_.setWordWrap(True)
        kok.addWidget(self.not_)

        alt = QHBoxLayout()
        alt.setSpacing(8)
        yap = QPushButton("Panodan yapıştır")
        yap.setIcon(ikon("yapistir", RENK["vurgu"]))
        yap.setObjectName("metinDugme")
        yap.clicked.connect(self._yapistir)
        alt.addWidget(yap)
        alt.addStretch(1)
        vaz = QPushButton("Vazgeç")
        vaz.clicked.connect(self.reject)
        self.tamam = QPushButton("Kaydet")
        self.tamam.clicked.connect(lambda: self._kabul())
        self.sonraki = QPushButton("Kaydet, sonrakine geç", self)
        self.sonraki.clicked.connect(lambda: self._kabul(True))
        son = a + 1 >= len(ekran.analistler)
        self.sonraki.setVisible(not son)
        for d in (vaz, self.tamam, self.sonraki):
            d.setObjectName("ikinciDugme")
            alt.addWidget(d)
        stil_yenile(self.tamam if son else self.sonraki, ad="anaDugme")
        for d in (yap, vaz, self.tamam, self.sonraki):
            d.setCursor(Qt.PointingHandCursor)
            d.setAutoDefault(False)
        kok.addLayout(alt)
        self._yenile()
        t.setCurrentCell(0, self.OKUNAN)
        t.setFocus()

    # bakır gibi, analiste özel bilgi (tarih, numune) isteyen düzenler doldurur (geri_kazanim_kisi.py)
    def _ek_alanlar(self, kok):
        pass

    def _ek_kaydet(self):
        return True

    def _ek_hucreler(self, _r):
        return []

    def _hucre_degisti(self, it):
        if it.column() not in (0, self.GK):
            self._yenile()

    def _gk(self, v, r):
        return self.ekran.gk_oku(self.a, v, r)

    def _yapistir(self):
        self.tablo.setCurrentCell(0, self.OKUNAN)
        self.tablo.yapistir(QGuiApplication.clipboard().text())

    def _oku(self):
        out, hatali = [], []
        for r, (yazi, v) in enumerate(self._ilk):
            y = self.tablo.item(r, self.OKUNAN).text()
            try:
                out.append(v if y == yazi else sayi_oku(y))     # dokunulmayan hücre tam değeriyle kalır
            except ValueError:
                out.append(None)
                hatali.append(r)
        return out, hatali

    def _yenile(self):
        deger, hatali = self._oku()
        alt, ust, _ppm = self.ekran.sinir()
        self.tablo.blockSignals(True)
        disarida = 0
        for r, v in enumerate(deger):
            self.tablo.item(r, self.OKUNAN).setData(Qt.BackgroundRole, QBrush(QColor(RENK["hata_acik"])) if r in hatali else None)
            gk = self._gk(v, r)
            it = self.tablo.item(r, self.GK)
            it.setText(yuzde(gk) if gk is not None else "–")
            kotu = gk is not None and alt is not None and not alt <= gk * 100 <= ust
            disarida += kotu
            it.setForeground(QBrush(QColor(RENK["hata"] if kotu else RENK["murekkep"])))
        self.tablo.blockSignals(False)
        self.tablo.viewport().update()
        gk = [x for x in (self._gk(v, r) for r, v in enumerate(deger)) if x is not None]
        if hatali:
            m = "Kırmızı hücre sayı değil. Örnek: 25,3"
        elif disarida:
            m = "%d okuma %%%g - %g sınırının dışında." % (disarida, alt, ust)
        elif gk:
            m = "Ortalama geri kazanım %s" % yuzde(sum(gk) / len(gk))
        else:
            m = "Enter alttaki okumaya geçer."
        self.not_.setText(m)
        self.tamam.setEnabled(not hatali)
        self.sonraki.setEnabled(not hatali)

    def _kabul(self, sonraki=False):
        self.tablo.setCurrentCell(-1, -1)       # açık hücre varsa yazılanı kabul et
        deger, hatali = self._oku()
        if hatali:
            self._yenile()
            return
        if not self._ek_kaydet():
            return
        self.ekran.veri[(0, self.a)] = deger
        self.sonraki_istendi = sonraki
        self.accept()


class GeriKazanimEkrani(AraKesinlikEkrani):
    PENCERE = OkumaPenceresi
    YAPISTIR_IPUCU = ("Spiked okunan sütununu (analistler alt alta) ya da analistler yan yana olacak "
                      "şekilde kopyalanmış bloğu yapıştırır.")
    KART_IPUCU = "Karta tıklayıp okunan değerleri yazın. Noktalar okumaların ortalama çevresindeki dağılımıdır."
    EK_VERI = ()
    IST_BASLIK = "Analistlere göre"
    IST_IPUCU = "Bütün okumaların ortak sonucu sağdaki panelde, Excel formüllerinden gelir."

    # ------------------------------------------------------------------
    def _bilgi_karti(self):
        kart = QFrame()
        kart.setObjectName("bilgiKart")
        g = QGridLayout(kart)
        g.setContentsMargins(20, 14, 20, 14)
        g.setHorizontalSpacing(16)
        g.setVerticalSpacing(6)
        self.tarih = QDateEdit()
        self.tarih.setCalendarPopup(True)
        self.tarih.setDisplayFormat("dd.MM.yyyy")
        self.tarih.setFixedSize(150, 34)
        self.tarih.dateChanged.connect(lambda _d: self._degisti())
        self.numune, self.spike = QLineEdit(), QLineEdit()
        for k in (self.numune, self.spike):
            k.setObjectName("girisKutu")
            k.setFixedSize(100, 34)
            k.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
            k.textEdited.connect(lambda _t: self._miktar_degisti())
        self.teorik_yazi = QLabel("–")
        self.teorik_yazi.setObjectName("formDeger")
        self.teorik_yazi.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.teorik_yazi.setToolTip("Numune + spike; Excel'e de yazılır")
        self.gun = QSpinBox()
        self.gun.setObjectName("girisKutu")
        self.gun.setRange(2, 31)
        self.gun.setFixedSize(100, 34)
        self.gun.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.gun.setButtonSymbols(QAbstractSpinBox.NoButtons)
        self.gun.setKeyboardTracking(False)
        self.gun.setToolTip("Her analistin kaç okuma yaptığı")
        self.gun.valueChanged.connect(self._gun_degisti)
        for c, (ad, w) in enumerate(((self.tanim["tarih"]["ad"], self.tarih), ("Numune (mg/L)", self.numune),
                                     ("Spike (mg/L)", self.spike), ("Spiked teorik", self.teorik_yazi),
                                     ("Okuma sayısı", self.gun))):
            e = QLabel(ad)
            e.setObjectName("alanEtiket")
            g.addWidget(e, 0, c)
            g.addWidget(w, 1, c)
        g.setColumnStretch(5, 1)
        g.setRowMinimumHeight(2, 6)
        alt = QWidget()
        sat = QHBoxLayout(alt)
        sat.setContentsMargins(0, 0, 0, 0)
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
        g.addWidget(alt, 3, 0, 1, 6)
        return kart

    # ------------------------------------------------------------------
    # Numune, spike, teorik ve sınır
    # ------------------------------------------------------------------
    def _kisi_degistir(self, eski, yeni, bosalt):
        ek = self.ekler.pop(eski, "")                 # 'RA/09.03.2026': tarih ölçümle birlikte kalır ya da gider
        if "/" in ek and not bosalt:
            self.ekler[yeni] = yeni + ek[ek.index("/"):]
        super()._kisi_degistir(eski, yeni, bosalt)

    def _miktar_oku(self):
        """(numune, spike) — dokunulmayan kutu dosyadaki tam değeriyle kalır; okunamayan None."""
        out = []
        for ad, k in (("numune", self.numune), ("spike", self.spike)):
            yazi, v = self._ilk_miktar.get(ad, ("", None))
            if k.text() != yazi:
                try:
                    v = sayi_oku(k.text())
                    self.hatali.discard(ad)
                except ValueError:
                    v = None
                    self.hatali.add(ad)
            else:
                self.hatali.discard(ad)
            out.append(v)
        return out

    def _miktar_degisti(self):
        self._miktar_oku()
        for ad, k in (("numune", self.numune), ("spike", self.spike)):
            stil_yenile(k, hatali=ad in self.hatali)
        self._degisti()

    def teorik(self):
        n, s = self._miktar_oku()
        return round(n + s, 10) if n is not None and s is not None and n + s > 0 else None

    def sinir(self):
        """(alt %, üst %, ppm): Tablo 8'de spike miktarına denk gelen satır."""
        s = self._miktar_oku()[1]
        if not s or s <= 0:
            return None, None, None
        satirlar = sorted(tablo("geri_kazanim_sinirlari")["satirlar"], key=lambda x: -x["ppm"])
        x = next((x for x in satirlar if s >= x["ppm"]), satirlar[-1])
        return x["alt"], x["ust"], x["ppm"]

    def gk_oku(self, _a, v, _r=0):
        """Bir okumanın geri kazanımı (0,98 gibi); hesaplanamıyorsa None"""
        t = self.teorik()
        return v / t if v is not None and t else None

    def _gk(self, a):
        return [x for x in (self.gk_oku(a, v, r) for r, v in enumerate(self._liste(0, a))) if x is not None]

    def pencere_notu(self):
        t = self.teorik()
        return "Teorik değer %s mg/L" % sayi_yazisi(t, 3) if t else "Numune ve spike girilince geri kazanım hesaplanır"

    def _disarida(self, gk):
        alt, ust, _p = self.sinir()
        return sum(not alt <= x * 100 <= ust for x in gk) if alt is not None else 0

    # ------------------------------------------------------------------
    # Excel'deki yerleşim
    # ------------------------------------------------------------------
    def _yerlesim(self):
        y, p = self.yapi, self.belge.paket
        self._yerlesim_belgesi = self.belge
        self.ilk = self.tanim["ilk_satir"]
        ort = yapi.metin_satiri(p, self.sayfa, y["capa_sutunu"], y["capa"], self.ilk)
        if ort is None:
            raise ValueError("%s sayfasında 'ORT' satırı bulunamadı; dosya beklenen şablonda değil." % self.sayfa)
        self.ort = ort
        self.satir_sayisi = ort - self.ilk
        self.bloklar = yapi.dikey_birlesimler(p, self.sayfa, self._no("kisi"), self.ilk, ort - 1)
        for s in self.tanim["sonuclar"]:
            if "ofset" in s:
                s["hucre"] = "%s%d" % (s["sutun"], ort + s["ofset"])
        self._bicimi_sakla()

    BICIM_SUTUNLARI = "BCDEFGH"

    def _no(self, _ad):
        return ANALIST

    def _satir_sahipleri(self):
        return {str(yapi.hucre_metni(self.belge.paket, self.sayfa, "B%d" % a) or "").split("/")[0].strip():
                list(range(a, b + 1)) for a, b in self.bloklar}

    def _beklenen_bloklar(self):
        return [(self.ilk + a * self.tekrar, self.ilk + (a + 1) * self.tekrar - 1) for a in range(len(self.analistler))]

    def _uyumlu(self):
        n = len(self.analistler)
        return n > 0 and self.satir_sayisi == n * self.tekrar and self.bloklar == self._beklenen_bloklar()

    def _yapiyi_esitle(self):
        if self._yerlesim_belgesi is not self.belge:
            self._yerlesim()
        n = len(self.analistler) * self.tekrar
        if n == 0 or self._uyumlu():
            return

        def islem(paket):
            yapi.satirlari_ayarla(paket, self.sayfa, self.ilk, self.ort - 1, n, bant=tuple(self.yapi["bant"]))
            yapi.dikey_birlestir(paket, self.sayfa, ANALIST, self.ilk, self.ilk + n - 1, self._beklenen_bloklar())
        self.belge.yapi_degistir(islem)
        self._yerlesim()

    def yukle(self):
        self._yukleniyor = True
        self._yerlesim()
        d = lambda h: self.belge.deger(self.sayfa, h)     # noqa: E731
        t = excel_tarihinden(d(self.tanim["tarih"]["hucre"]))
        tarih_yaz(self.tarih, t or dt.date.today())
        self.seviye_adlari = ["Geri kazanım"]
        self.analistler, self.veri, self.ekler = [], {}, {}
        okunan = []
        r = self.ilk
        while r < self.ort:                    # birleştirilmiş B hücresi = bir analist
            son = next((b for a, b in self.bloklar if a == r), r)
            etiket = str(d("B%d" % r) or "").strip()
            deger = [d("G%d" % i) for i in range(r, son + 1)]
            if etiket or any(v is not None for v in deger):
                # 'RA/09.03.2026' gibi yazılmışsa ek kısmı saklanır, kaydederken aynen geri yazılır
                m = re.match(r"^([^/]+?)\s*(/.*)?$", etiket)
                kisa = m.group(1) if m else etiket
                self.ekler[kisa] = etiket
                self.analistler.append(kisa)
                okunan.append(deger)
            r = son + 1
        self.tekrar = max([2] + [len(x) for x in okunan]) if okunan else 7
        for a, x in enumerate(okunan):
            self.veri[(0, a)] = x + [None] * (self.tekrar - len(x))
        self._ilk_miktar = {}
        self._farkli = False
        for ad, k, c in (("numune", self.numune, "D"), ("spike", self.spike, "E")):
            hepsi = [d("%s%d" % (c, i)) for i in range(self.ilk, self.ort)]
            dolu = [x for x in hepsi if isinstance(x, (int, float))]
            v = dolu[0] if dolu else None
            self._farkli |= len(set(dolu)) > 1
            yazi = sayi_yazisi(v, 4) if v is not None else ""
            self._ilk_miktar[ad] = (yazi, v)
            k.setText(yazi)
            stil_yenile(k, hatali=False)
        self.gun.setValue(self.tekrar)
        self.hatali.clear()
        self._yukleniyor = False
        self._yeniden_diz()

    # ------------------------------------------------------------------
    def _gun_degisti(self, yeni):
        if self._yukleniyor or yeni == self.tekrar:
            return
        silinecek = sum(v is not None for x in self.veri.values() for v in (x or [])[yeni:])
        if silinecek and not sor(self, "Okuma sayısını azalt", "%d. okumadan sonraki %d değer silinsin mi?"
                                 % (yeni, silinecek), "Sil", tehlike=True):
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
        self.analist_ozeti.setText("%d analist, toplam %d okuma" % (n, n * self.tekrar) if n else "Analist seçilmedi")
        self._uyariyi_yaz()

    def _tam(self):
        """Bütün okumalar girilmiş mi? Excel boş okumayı %0 sayar; eksikken ortalama ve belirsizlik yanıltır."""
        return self.teorik() is not None and all(v is not None for a in range(len(self.analistler)) for v in self._liste(0, a))

    def _uyariyi_yaz(self):
        m = []
        if self._farkli:
            m.append("Excel'de satırların numune ya da spike değerleri birbirinden farklı. "
                     "Kaydederseniz hepsine yukarıdaki değerler yazılır.")
        if any(v is not None for x in self.veri.values() for v in x or []) and not self._tam():
            m.append("Eksik giriş var. Excel boş okumayı %0 saydığı için sonuçlar bütün okumalar girilince gösterilir.")
        self.uyari.setText("\n".join(m))
        self.uyari.setVisible(bool(m))

    def pencere_ac(self, _s, a):
        while True:
            p = self.PENCERE(self, a, self)
            if p.exec() != QDialog.Accepted:
                return
            self._yeniden_diz()          # kartın solundaki tarih de yenilensin
            self._degisti()
            if not p.sonraki_istendi:
                return
            a += 1

    def yapistir(self, metin):
        n, t = len(self.analistler), self.tekrar
        if not n:
            uyar(self, "Yapıştır", "Önce analistleri ekleyin; değerler onlara sırayla dağıtılır.")
            return
        satirlar = []
        for x in metin.replace("\r", "").split("\n"):
            sayi = []
            for y in x.split("\t"):
                try:
                    sayi.append(sayi_oku(y))
                except ValueError:
                    sayi.append(None)
            if any(v is not None for v in sayi):
                satirlar.append(sayi)
        en = max([len(x) for x in satirlar] or [0])
        if en == 1 and len(satirlar) == n * t:
            sutun = [x[0] for x in satirlar]
            for a in range(n):
                self.veri[(0, a)] = sutun[a * t:(a + 1) * t]
        elif en == n and len(satirlar) == t and all(len(x) == n for x in satirlar):
            for a in range(n):
                self.veri[(0, a)] = [x[a] for x in satirlar]
        else:
            uyar(self, "Yapıştır", "Panodaki blok uymuyor. Tek sütunda %d değer (analistler alt alta) ya da "
                 "%d satır × %d sütun (analistler yan yana) kopyalayın." % (n * t, t, n))
            return
        self._degisti()

    # ------------------------------------------------------------------
    def _girisler(self, onizleme):
        out, s = {}, self.sayfa
        d = tarih_oku(self.tarih)
        out[(s, self.tanim["tarih"]["hucre"])] = excel_tarihine(d) if onizleme else d
        if not self.analistler:                 # herkes çıkarıldıysa eski kısaltmalar Excel'de kalmasın
            out.update({(s, "%s%d" % (c, r)): None for r in range(self.ilk, self.ort) for c in "BG"})
            return out
        if not self._uyumlu():
            return out
        numune, spike = self._miktar_oku()
        for a, kisa in enumerate(self.analistler):
            for i, v in enumerate(self._liste(0, a)):
                r = self.ilk + a * self.tekrar + i
                for c, x in (("B", self.ekler.get(kisa, kisa) if i == 0 else None), ("C", i + 1), ("D", numune),
                             ("E", spike), ("F", self.teorik()), ("G", v)):
                    out[(s, "%s%d" % (c, r))] = x
        return out

    def sayi_sutunlari(self):
        return "DEFG"

    def kaydetme_engeli(self):
        if self.teorik() is None and any(v is not None for x in self.veri.values() for v in x or []):
            return "Geri kazanım için numune ve spike değerlerini girin."
        return super().kaydetme_engeli()

    # ------------------------------------------------------------------
    # Görünüm
    # ------------------------------------------------------------------
    def _kart_durumu(self, s, a):
        dolu = sum(v is not None for v in self._liste(s, a))
        if not dolu:
            return "bos"
        if self._disarida(self._gk(a)):
            return "degil"
        return "uygun" if dolu == self.tekrar and self.teorik() else "eksik"

    def _kartlari_yaz(self):
        t = self.teorik()
        self.teorik_yazi.setText("%s mg/L" % sayi_yazisi(t, 3) if t else "–")
        for (s, a), kart in self.kartlar.items():
            x = self._liste(s, a)
            durum = self._kart_durumu(s, a)
            kart.goster(x, self.tekrar, yerel_istatistik(x), durum)
            gk = self._gk(a)
            if gk:
                kart.ort.setText(yuzde(sum(gk) / len(gk)))
                kart.ort.setToolTip("Ortalama geri kazanım")
                kart.rsd.setText("en düşük %s, en yüksek %s" % (yuzde(min(gk)), yuzde(max(gk))))
            if durum == "degil":
                kart.setToolTip("Sınırın dışında okuma var")

    EK_SUTUN = ()          # alt sınıfın tabloya eklediği sütunlar

    def _ek_yazilar(self, _a):
        return []

    _SUTUN = ["", "Okunan ORT", "Geri kazanım", "SD", "En düşük", "En yüksek", "Uygunluk"]

    def _istatistik_tablosunu_kur(self):
        t = self.ist_tablo
        t.clear()
        basliklar = self._SUTUN[:1] + list(self.EK_SUTUN) + self._SUTUN[1:]
        t.setColumnCount(len(basliklar))
        for c, b in enumerate(basliklar):
            it = QTableWidgetItem(b)
            it.setTextAlignment((Qt.AlignLeft if c == 0 else Qt.AlignRight) | Qt.AlignVCenter)
            t.setHorizontalHeaderItem(c, it)
            t.horizontalHeader().setSectionResizeMode(c, QHeaderView.Fixed if c == 0 else QHeaderView.Stretch)
        t.setColumnWidth(0, 72)
        t.horizontalHeader().setFixedHeight(36)
        t.setRowCount(len(self.analistler))
        for r, k in enumerate(self.analistler):
            t.setItem(r, 0, QTableWidgetItem(k))
            t.setRowHeight(r, 34)
        t.setFixedHeight(36 + 34 * len(self.analistler) + 4)
        t.setVisible(bool(self.analistler))

    def _istatistikleri_yaz(self):
        for a in range(len(self.analistler)):
            x, gk = yerel_istatistik(self._liste(0, a)), self._gk(a)
            g = yerel_istatistik(gk)
            durum = self._kart_durumu(0, a)
            ek = self._ek_yazilar(a)
            for c, y in enumerate(ek):
                it = QTableWidgetItem(y)
                it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                it.setToolTip(y)
                self.ist_tablo.setItem(a, c + 1, it)
            yazilar = [sayi_yazisi(x["ort"], self.tanim.get("ondalik", 2), sade=False) if x["n"] else "–", yuzde(g["ort"]) if gk else "–",
                       sayi_yazisi(g["sd"], 4, sade=False) if g.get("sd") is not None else "–",
                       yuzde(min(gk)) if gk else "–", yuzde(max(gk)) if gk else "–",
                       {"uygun": "UYGUN", "degil": "DEĞİL", "eksik": "eksik", "bos": "–"}[durum]]
            for c, y in enumerate(yazilar):
                it = QTableWidgetItem(y)
                it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                if (c == 3 and gk and self._disarida([min(gk)])) or (c == 4 and gk and self._disarida([max(gk)])):
                    it.setForeground(QBrush(QColor(RENK["hata"])))
                    it.setBackground(QBrush(QColor(RENK["hata_acik"])))
                if c == 5:
                    it.setForeground(QBrush(QColor(RENK.get(durum, RENK["ikincil"]) if durum != "degil" else RENK["hata"])))
                    f = QFont()
                    f.setWeight(QFont.Bold)
                    it.setFont(f)
                self.ist_tablo.setItem(a, c + 1 + len(ek), it)

    def t_testi(self):
        """(t, t tablo, serbestlik derecesi): geri kazanımın 1'den farkı önemli mi? (%95, iki yönlü)"""
        gk = [x for a in range(len(self.analistler)) for x in self._gk(a)]
        i = yerel_istatistik(gk)
        if i["n"] < 2 or not i["sd"]:
            return None
        f = i["n"] - 1
        return abs(1 - i["ort"]) / (i["sd"] / math.sqrt(i["n"])), math.sqrt(f_kritik(0.05, 1, f)), f

    def _sonuclari_goster(self):
        super()._sonuclari_goster()
        self._uyariyi_yaz()
        if not self._tam():
            for s, e in self.sonuc_etiketleri:
                if s.get("hucre"):
                    e.setText("–")
        gk = [x for a in range(len(self.analistler)) for x in self._gk(a)]
        for s, e in self.sonuc_etiketleri:
            if s.get("tur") != "ozel":
                continue
            e.setMinimumWidth(0)
            if s["id"] == "sinir":
                alt, ust, ppm = self.sinir()
                if not gk or alt is None:
                    e.setText("Henüz hesaplanmadı")
                    stil_yenile(e, ad="kararYok")
                    continue
                kotu = self._disarida(gk)
                e.setText("%d / %d okuma sınır dışında" % (kotu, len(gk)) if kotu else "Bütün okumalar UYGUN")
                e.setToolTip("Tablo 8: %s ppm için %%%g - %g" % (sayi_yazisi(ppm, 3), alt, ust))
                stil_yenile(e, ad="kararDegil" if kotu else "kararUygun")
            else:
                t = self.t_testi()
                if not t:
                    e.setText("–")
                else:
                    e.setTextFormat(Qt.RichText)
                    e.setWordWrap(True)
                    e.setText("<div>t = %s &nbsp; t tablo = %s</div><div style='color:%s'>f = %d. Geri kazanımın 1'den farkı %s.</div>"
                              % (sayi_yazisi(t[0], 2, sade=False), sayi_yazisi(t[1], 3, sade=False), RENK["ikincil"], t[2],
                                 "önemli" if t[0] > t[1] else "önemli değil"))
                stil_yenile(e, ad="anovaDetay")

    def durum(self):
        if not self.analistler:
            return "bos", "Analist eklenmedi"
        ds = [self._kart_durumu(0, a) for a in range(len(self.analistler))]
        if self.hatali:
            return "degil", "Sayı olmayan giriş var"
        if all(d == "bos" for d in ds):
            return "bos", "Henüz veri girilmedi"
        if self.teorik() is None:
            return "eksik", "Numune ya da spike girilmedi"
        kotu = sum(self._disarida(self._gk(a)) for a in range(len(ds)))
        if kotu:
            return "degil", "%d okuma sınır dışında" % kotu
        eksik = sum(d != "uygun" for d in ds)
        if eksik:
            return "eksik", "%d / %d analist tamamlandı" % (len(ds) - eksik, len(ds))
        if len(self.analistler) < ANALIST_EN_AZ:
            return "eksik", "En az %d analist olmalı" % ANALIST_EN_AZ
        return "uygun", "UYGUN, %d analist, %d okuma" % (len(ds), len(ds) * self.tekrar)
