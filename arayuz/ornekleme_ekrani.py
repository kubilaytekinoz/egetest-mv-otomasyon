# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# ÖRNEKLEMEDEN GELEN BELİRSİZLİK   (JSON'da "tur": "ornekleme")
# Her satır bir numune alma noktası: personel, tarih, yer, metot, nokta kodu ve dört sonuç
# (1. örnek Xİ11, Xİ12 ; 2. örnek Xİ21, Xİ22). Satıra tıklayınca giriş penceresi açılır.
# Nokta sayısı serbesttir: Excel'de A:M satırları artar / azalır; 55. satırdaki örnek tablo yerinde kalır.
# ---------------------------------------------------------------------------
import datetime as dt

from PySide6.QtCore import Qt, Signal, QTimer
from PySide6.QtWidgets import (QLabel, QFrame, QGridLayout, QHBoxLayout, QVBoxLayout, QPushButton, QDialog,
                               QLineEdit, QComboBox, QDateEdit, QWidget, QToolButton, QMenu)

from cekirdek.personel import personel_listesi, tr_buyuk
from motor import yapi
from .parcalar import durum_ikonu, ikon, sor, stil_yenile
from .stil import RENK
from .veri_ekrani import (EkranIskeleti, sayi_yazisi, sayi_oku, excel_tarihinden, excel_tarihine, tarih_yaz, tarih_oku)

ALANLAR = ("personel", "tarih", "yer", "metot", "nokta")       # A, B, C, D, E
SONUC_ADLARI = ("Xİ11", "Xİ12", "Xİ21", "Xİ22")                # F, G, H, I
EN_AZ, EN_COK = 2, 30


def bos_kayit(metot=""):
    return {"personel": None, "tarih": None, "yer": None, "metot": metot, "nokta": None, "sonuc": [None] * 4}


class NoktaSatiri(QFrame):
    """Listedeki bir nokta: kod, yer, personel ve sonuçların kısa özeti."""
    tiklandi = Signal()

    def __init__(self, cikar, parent=None):
        super().__init__(parent)
        self.setObjectName("ozetSatir")
        self.setCursor(Qt.PointingHandCursor)
        self.setFocusPolicy(Qt.StrongFocus)
        l = QHBoxLayout(self)
        l.setContentsMargins(18, 9, 8, 9)
        l.setSpacing(14)
        self.im = QLabel()
        self.im.setFixedSize(16, 16)
        l.addWidget(self.im)
        y = QVBoxLayout()
        y.setSpacing(1)
        self.yer = QLabel()
        self.yer.setObjectName("formAlanAd")
        self.alt = QLabel()
        self.alt.setObjectName("ipucu")
        for e in (self.yer, self.alt):
            e.setMinimumWidth(60)
            y.addWidget(e)
        l.addLayout(y, 1)
        self.sayilar = []
        for ad in ("1. örnek", "2. örnek", "Ortalama"):
            k = QVBoxLayout()
            k.setSpacing(1)
            u, d = QLabel(ad), QLabel()
            u.setObjectName("ipucu")
            for e in (u, d):
                e.setAlignment(Qt.AlignRight)
                e.setFixedWidth(96 if ad != "Ortalama" else 66)
                k.addWidget(e)
            l.addLayout(k)
            self.sayilar.append(d)
        self.sayilar[2].setObjectName("formAlanAd")
        m = QToolButton()
        m.setObjectName("ikonDugme")
        m.setIcon(ikon("nokta3"))
        m.setToolTip("Noktayı çıkar")
        m.setPopupMode(QToolButton.InstantPopup)
        menu = QMenu(m)
        self.cikar_islemi = menu.addAction("Noktayı çıkar", cikar)
        m.setMenu(menu)
        l.addWidget(m)
        self._yer = ""

    def yaz(self, k, durum, ondalik=2):
        self.im.setPixmap(durum_ikonu(durum).pixmap(16, 16))
        self._yer = k["yer"] or "Yeni nokta, bilgileri girin"
        self.yer.setToolTip(self._yer)
        self.alt.setText(", ".join(x for x in (k["nokta"], k["personel"], k["tarih"].strftime("%d.%m.%Y") if k["tarih"] else None) if x))
        s = k["sonuc"]
        for e, (a, b) in zip(self.sayilar, ((s[0], s[1]), (s[2], s[3]))):
            e.setText("%s / %s" % (sayi_yazisi(a, ondalik) or "–", sayi_yazisi(b, ondalik) or "–"))
        self.sayilar[2].setText(sayi_yazisi(sum(s) / 4, ondalik, sade=False) if None not in s else "–")
        self._sigdir()

    def _sigdir(self):
        self.yer.setText(self.yer.fontMetrics().elidedText(self._yer, Qt.ElideRight, max(60, self.yer.width())))

    def resizeEvent(self, e):
        super().resizeEvent(e)
        QTimer.singleShot(0, self._sigdir)

    def mouseReleaseEvent(self, e):
        if e.button() == Qt.LeftButton and self.rect().contains(e.position().toPoint()):
            self.tiklandi.emit()

    def keyPressEvent(self, e):
        if e.key() in (Qt.Key_Return, Qt.Key_Enter, Qt.Key_Space):
            self.tiklandi.emit()
        else:
            super().keyPressEvent(e)


class NoktaPenceresi(QDialog):

    def __init__(self, ekran, i, parent=None):
        super().__init__(parent)
        self.ekran, self.i = ekran, i
        self.sonraki_istendi = False
        k = ekran.kayitlar[i]
        self.setWindowTitle("Numune alma noktası")
        self.setMinimumWidth(560)
        kok = QVBoxLayout(self)
        kok.setContentsMargins(24, 20, 24, 18)
        kok.setSpacing(12)
        b = QLabel("%d. nokta" % (i + 1))
        b.setObjectName("bolumBaslik")
        kok.addWidget(b)

        g = QGridLayout()
        g.setHorizontalSpacing(14)
        g.setVerticalSpacing(4)
        self.yer, self.nokta, self.metot = QLineEdit(k["yer"] or ""), QLineEdit(k["nokta"] or ""), QLineEdit(k["metot"] or "")
        self.yer.setCursorPosition(0)
        self.nokta.setPlaceholderText(ekran.tanim.get("nokta_ornegi", "AS-0613-1"))
        self.personel = QComboBox()
        self.personel.setEditable(True)
        adlar = [tr_buyuk(p["ad"]) for p in personel_listesi(ekran.ayarlar)]
        for x in ekran.kayitlar:               # listede olmayan numune alma personeli de seçilebilsin
            if x["personel"] and x["personel"] not in adlar:
                adlar.append(x["personel"])
        self.personel.addItems(adlar)
        self.personel.setCurrentText(k["personel"] or "")
        self.tarih = QDateEdit()
        self.tarih.setCalendarPopup(True)
        self.tarih.setDisplayFormat("dd.MM.yyyy")
        tarih_yaz(self.tarih, k["tarih"] or dt.date.today())
        for r, c, en, ad, w in ((0, 0, 2, "Numune alınan yer", self.yer), (2, 0, 1, "Örnekleme noktası", self.nokta),
                                (2, 1, 1, "Tarih", self.tarih), (4, 0, 1, "Numuneyi alan personel", self.personel),
                                (4, 1, 1, "Metot", self.metot)):
            e = QLabel(ad)
            e.setObjectName("alanEtiket")
            g.addWidget(e, r, c, 1, en)
            w.setFixedHeight(34)
            g.addWidget(w, r + 1, c, 1, en)
            g.setRowMinimumHeight(r, 24)
        g.setColumnStretch(0, 1)
        g.setColumnStretch(1, 1)
        kok.addLayout(g)

        # ---- sonuçlar: iki örnek yan yana, her birinde iki analiz ----
        s = QGridLayout()
        s.setHorizontalSpacing(14)
        s.setVerticalSpacing(6)
        self.kutular, self.farklar = [], []
        self._ilk = [(sayi_yazisi(v, 4) if v is not None else "", v) for v in k["sonuc"]]
        for o in range(2):
            kart = QFrame()
            kart.setObjectName("pencereOzet")
            q = QGridLayout(kart)
            q.setContentsMargins(14, 10, 14, 10)
            q.setVerticalSpacing(6)
            bas = QLabel("%d. örnek (mg/L)" % (o + 1))
            bas.setObjectName("formAlanAd")
            q.addWidget(bas, 0, 0, 1, 2)
            for a in range(2):
                n = o * 2 + a
                e = QLabel(SONUC_ADLARI[n])
                e.setObjectName("sonucAd")
                w = QLineEdit(self._ilk[n][0])
                w.setObjectName("degerKutusu")
                w.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
                w.setFixedHeight(34)
                w.textChanged.connect(lambda _t: self._yenile())
                w.returnPressed.connect(lambda x=n: self._enter(x))
                q.addWidget(e, a + 1, 0)
                q.addWidget(w, a + 1, 1)
                self.kutular.append(w)
            f = QLabel()
            f.setObjectName("ipucu")
            f.setAlignment(Qt.AlignRight)
            q.addWidget(f, 3, 0, 1, 2)
            self.farklar.append(f)
            s.addWidget(kart, 0, o)
        kok.addSpacing(4)
        kok.addLayout(s)
        self.not_ = QLabel()
        self.not_.setObjectName("ipucu")
        kok.addWidget(self.not_)

        alt = QHBoxLayout()
        alt.setSpacing(8)
        alt.addStretch(1)
        vaz = QPushButton("Vazgeç")
        vaz.clicked.connect(self.reject)
        self.tamam = QPushButton("Kaydet")
        self.tamam.clicked.connect(lambda: self._kabul())
        self.sonraki = QPushButton("Kaydet, sonrakine geç", self)
        self.sonraki.clicked.connect(lambda: self._kabul(True))
        son = i + 1 >= len(ekran.kayitlar)
        self.sonraki.setVisible(not son)
        for d in (vaz, self.tamam, self.sonraki):
            d.setObjectName("ikinciDugme")
            d.setCursor(Qt.PointingHandCursor)
            d.setAutoDefault(False)
            alt.addWidget(d)
        stil_yenile(self.tamam if son else self.sonraki, ad="anaDugme")
        kok.addLayout(alt)
        self._yenile()
        (self.kutular[0] if k["yer"] else self.yer).setFocus()

    def _oku(self):
        out, hatali = [], []
        for n, w in enumerate(self.kutular):
            yazi, v = self._ilk[n]
            try:
                out.append(v if w.text() == yazi else sayi_oku(w.text()))
            except ValueError:
                out.append(None)
                hatali.append(n)
        return out, hatali

    def _yenile(self):
        v, hatali = self._oku()
        for n, w in enumerate(self.kutular):
            stil_yenile(w, hatali=n in hatali)
        ekran_ondalik = self.ekran.tanim.get("ondalik", 2) + 1
        for o, f in enumerate(self.farklar):
            a, b = v[2 * o], v[2 * o + 1]
            f.setText("Fark %s" % sayi_yazisi(abs(a - b), ekran_ondalik) if a is not None and b is not None else "İki analiz sonucu girin")
        self.not_.setText("Kırmızı kutular sayı değil. Örnek: 10,8" if hatali else "")
        self.not_.setVisible(bool(hatali))
        self.tamam.setEnabled(not hatali)
        self.sonraki.setEnabled(not hatali)

    def _enter(self, n):
        if n < 3:
            self.kutular[n + 1].setFocus()
            self.kutular[n + 1].selectAll()
        else:
            self._kabul(not self.sonraki.isHidden())

    def _kabul(self, sonraki=False):
        v, hatali = self._oku()
        if hatali:
            return
        yaz = lambda w: w.text().strip() or None      # noqa: E731
        self.ekran.kayitlar[self.i] = {
            "personel": self.personel.currentText().strip() or None, "tarih": tarih_oku(self.tarih), "yer": yaz(self.yer),
            "metot": yaz(self.metot), "nokta": yaz(self.nokta), "sonuc": v}
        self.sonraki_istendi = sonraki
        self.accept()


class OrneklemeEkrani(EkranIskeleti):

    def __init__(self, tanim, belge, parent=None):
        super().__init__(tanim, belge, parent)
        self.sayfa = tanim["sayfa"]
        self.kayitlar, self.satirlar = [], []
        self._yerlesim_belgesi = None

        kart = QFrame()
        kart.setObjectName("bilgiKart")
        g = QHBoxLayout(kart)
        g.setContentsMargins(20, 14, 20, 14)
        g.setSpacing(16)
        k = QVBoxLayout()
        k.setSpacing(6)
        e = QLabel("Analizi yapan")
        e.setObjectName("alanEtiket")
        self.analist = QComboBox()
        self.analist.setEditable(True)
        self.analist.setFixedSize(280, 34)
        self.analist.addItems([tr_buyuk(p["ad"]) for p in personel_listesi(self.ayarlar)])
        self.analist.editTextChanged.connect(lambda _t: self._degisti())
        k.addWidget(e)
        k.addWidget(self.analist)
        g.addLayout(k)
        g.addStretch(1)
        self.ekle(kart)
        self._kok.addSpacing(22)

        ust = QWidget()
        ul = QHBoxLayout(ust)
        ul.setContentsMargins(0, 0, 0, 0)
        self.baslik = QLabel()
        self.baslik.setObjectName("bolumBaslik")
        ul.addWidget(self.baslik)
        ul.addStretch(1)
        self.ekle_dugme = QPushButton("Nokta ekle")
        self.ekle_dugme.setObjectName("ikinciDugme")
        self.ekle_dugme.setIcon(ikon("arti", RENK["vurgu"]))
        self.ekle_dugme.setCursor(Qt.PointingHandCursor)
        self.ekle_dugme.clicked.connect(self._nokta_ekle)
        ul.addWidget(self.ekle_dugme)
        self.ekle(ust)
        self._kok.addSpacing(6)
        self.uyari = QLabel()
        self.uyari.setObjectName("uyariKart")
        self.uyari.setWordWrap(True)
        self.ekle(self.uyari)
        self.liste_kart = QFrame()
        self.liste_kart.setObjectName("kart")
        self.liste = QVBoxLayout(self.liste_kart)
        self.liste.setContentsMargins(1, 6, 1, 6)
        self.liste.setSpacing(0)
        self.ekle(self.liste_kart)
        ip = QLabel("Satıra tıklayıp bilgileri ve dört analiz sonucunu girin.")
        ip.setObjectName("ipucu")
        self.ekle(ip)
        self._iskeleti_bitir()
        self.yukle()

    # ------------------------------------------------------------------
    # Excel'deki yerleşim
    # ------------------------------------------------------------------
    def _yerlesim(self):
        y = self.tanim["yapi"]
        self._yerlesim_belgesi = self.belge
        self.ilk = self.tanim["ilk_satir"]
        ort = yapi.metin_satiri(self.belge.paket, self.sayfa, y["capa_sutunu"], y["capa"], self.ilk)
        if ort is None and y.get("capa_formul"):       # 'ORTALAMA' yazısı silinmiş olabilir: ilk ortalama formülünün satırı
            ort = next((r for r in range(self.ilk, self.ilk + 200)
                        if self.belge.hesap.formuller.get((self.sayfa, "%s%d" % (y["capa_formul"], r)), "").startswith("=AVERAGE(")), None)
        if ort is None:
            raise ValueError("%s sayfasında '%s' satırı bulunamadı; dosya beklenen şablonda değil." % (self.sayfa, y["capa"]))
        self.ort = ort
        for s in self.tanim["sonuclar"]:
            if "ofset" in s:
                s["hucre"] = "%s%d" % (s["sutun"], ort + s["ofset"])

    def _uyumlu(self):
        return self.ort - self.ilk == len(self.kayitlar)

    def _yapiyi_esitle(self):
        if self._yerlesim_belgesi is not self.belge:
            self._yerlesim()
        if self._uyumlu():
            return
        n, bant = len(self.kayitlar), tuple(self.tanim["yapi"]["bant"])
        fark = n - (self.ort - self.ilk)

        def islem(paket):
            # Hesap bloğunun altındaki boş satırlar kullanılır: yukarıda açılan yer kadar aşağıda kapatılır,
            # böylece 55. satırdaki örnek tablo (sütunları bandın dışına taşıyor) hiç kaymaz
            yapi.satirlari_ayarla(paket, self.sayfa, self.ilk, self.ort - 1, n, bant=bant)
            bos = self.ort + fark + 13
            yapi.kaydir(paket, self.sayfa, yapi.Islem("satir", bos, -fark, bant))
        self.belge.yapi_degistir(islem)
        self._yerlesim()

    # ------------------------------------------------------------------
    def yukle(self):
        self._yukleniyor = True
        self._yerlesim()
        d = lambda h: self.belge.deger(self.sayfa, h)      # noqa: E731
        self.analist.setCurrentText(str(d(self.tanim["analist_hucresi"]) or ""))
        self.kayitlar = []
        for r in range(self.ilk, self.ort):
            m = {a: d("%s%d" % (c, r)) for a, c in zip(ALANLAR, "ABCDE")}
            m["tarih"] = excel_tarihinden(m["tarih"])
            m["sonuc"] = [d("%s%d" % (c, r)) for c in "FGHI"]
            self.kayitlar.append(m)
        self._yukleniyor = False
        self._listeyi_kur()

    def _listeyi_kur(self):
        while self.liste.count():
            w = self.liste.takeAt(0).widget()
            if w:
                w.hide()
                w.setParent(None)
                w.deleteLater()
        self.satirlar = []
        for i in range(len(self.kayitlar)):
            if i:
                c = QFrame()
                c.setObjectName("ayiriciInce")
                self.liste.addWidget(c)
            s = NoktaSatiri(lambda x=i: self._nokta_cikar(x))
            s.cikar_islemi.setEnabled(len(self.kayitlar) > EN_AZ)
            s.tiklandi.connect(lambda x=i: self.pencere_ac(x))
            self.liste.addWidget(s)
            self.satirlar.append(s)
        self.ekle_dugme.setEnabled(len(self.kayitlar) < EN_COK)
        self.sonuclari_yenile()

    def _nokta_ekle(self):
        self.kayitlar.append(bos_kayit(next((k["metot"] for k in reversed(self.kayitlar) if k["metot"]), None)))
        self._listeyi_kur()
        self._degisti()
        self.pencere_ac(len(self.kayitlar) - 1)

    def _nokta_cikar(self, i):
        k = self.kayitlar[i]
        if (k["yer"] or any(v is not None for v in k["sonuc"])) and not sor(
                self, "Noktayı çıkar", "%s ve sonuçları silinsin mi?" % (k["yer"] or "%d. nokta" % (i + 1)), "Çıkar", tehlike=True):
            return
        del self.kayitlar[i]
        self._listeyi_kur()
        self._degisti()

    def pencere_ac(self, i):
        while True:
            p = NoktaPenceresi(self, i, self)
            if p.exec() != QDialog.Accepted:
                return
            self._degisti()
            if not p.sonraki_istendi:
                return
            i += 1

    def temizle(self):
        self.kayitlar = [bos_kayit(k["metot"]) for k in self.kayitlar]
        self._listeyi_kur()
        self._degisti()

    # ------------------------------------------------------------------
    def _girisler(self, onizleme):
        out, s = {(self.sayfa, self.tanim["analist_hucresi"]): self.analist.currentText().strip() or None}, self.sayfa
        for i, k in enumerate(self.kayitlar):
            r = self.ilk + i
            for a, c in zip(ALANLAR, "ABCDE"):
                v = k[a]
                out[(s, "%s%d" % (c, r))] = excel_tarihine(v) if a == "tarih" and v and onizleme else v
            for v, c in zip(k["sonuc"], "FGHI"):
                out[(s, "%s%d" % (c, r))] = v
        return out

    def sayi_sutunlari(self):
        return "FGHI"

    def girisler(self):
        self._yapiyi_esitle()
        return self._girisler(False)

    def onizleme_girisleri(self):
        self._yapiyi_esitle()
        return self._girisler(True)

    def _degisti(self):
        if self._yukleniyor:
            return
        QTimer.singleShot(30, self.sonuclari_yenile)
        self.degisti.emit()

    @staticmethod
    def _kayit_durumu(k):
        dolu = sum(v is not None for v in k["sonuc"])
        if not dolu and not k["yer"]:
            return "bos"
        return "uygun" if dolu == 4 and k["yer"] and k["nokta"] else "eksik"

    def _tam(self):
        return all(None not in k["sonuc"] for k in self.kayitlar)

    def sonuclari_yenile(self):
        self.belge.onizle(self.onizleme_girisleri())
        self.baslik.setText("%d numune alma noktası" % len(self.kayitlar))
        for w, k in zip(self.satirlar, self.kayitlar):
            w.yaz(k, self._kayit_durumu(k), self.tanim.get("ondalik", 2))
        self._sonuclari_goster()
        tam = self._tam()
        self.uyari.setVisible(not tam)
        self.uyari.setText("Eksik sonuç var. Excel boş sonucu 0 saydığı için belirsizlik bütün sonuçlar girilince gösterilir.")
        if not tam:
            for s, e in self.sonuc_etiketleri:
                e.setText("–")

    def durum(self):
        ds = [self._kayit_durumu(k) for k in self.kayitlar]
        if all(d == "bos" for d in ds):
            return "bos", "Henüz veri girilmedi"
        n = sum(d == "uygun" for d in ds)
        if n < len(ds):
            return "eksik", "%d / %d nokta tamamlandı" % (n, len(ds))
        return "uygun", "%d nokta girildi" % n
