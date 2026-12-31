# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# GERİ KAZANIM, KİŞİYE GÖRE NUMUNE   (JSON'da "tur": "geri_kazanim_kisi", ör. havuz suyu bakır)
#
# AKM'deki geri kazanımdan farkı: her analistin numunesi, numune sonucu ve tarihi ayrıdır.
#   Geri kazanım = (okunan - numune) / spike            "formul": "fark"   (bakır, alüminyum)
#                = okunan / (numune + spike)             "formul": "teorik" (nitrat; toplam ayrı sütunda durur)
# Excel formülüne dokunulmaz. Sütunlar tanımdaki 'sutun' bölümünden gelir; yoksa bakırdaki yerler:
#   B 'XX 25/NUMUNE-NO' (birleştirilmiş), D spike, E numune, F okunan, H tarih (birleştirilmiş).
# Aynı sayfada yan yana iki tablo olabilir (atık su, kullanım suyu): her biri kendi sütunlarında genişler / daralır.
# İlk analistin numune no'su Excel'de numune sütununun başlığında durur; program da oraya yazar.
# ---------------------------------------------------------------------------
import datetime as dt
import re

from openpyxl.utils import column_index_from_string
from PySide6.QtCore import Qt
from PySide6.QtGui import QBrush, QColor, QGuiApplication
from PySide6.QtWidgets import (QLabel, QFrame, QGridLayout, QHBoxLayout, QPushButton, QLineEdit, QSpinBox, QAbstractSpinBox,
                               QDateEdit)

from cekirdek.personel import personel_listesi
from motor import yapi
from .geri_kazanim_ekrani import GeriKazanimEkrani, OkumaPenceresi
from .parcalar import ikon, stil_yenile
from .stil import RENK
from .veri_ekrani import sayi_yazisi, sayi_oku, excel_tarihinden, excel_tarihine, tarih_yaz, tarih_oku

BAKIR_SUTUN = {"kisi": "B", "no": "C", "spike": "D", "numune": "E", "teorik": None, "okunan": "F", "gk": "G", "tarih": "H"}


class KisiOkumaPenceresi(OkumaPenceresi):
    """Üstte tarih ve numune no; tabloda Excel'deki sırayla spiked teorik, numune, okunan ve geri kazanım.
    Spiked teorik ve numune çoğunlukla her satırda aynıdır: ilk satıra yazılan, aynı duran alt satırlara da geçer."""
    SUTUNLAR = (("Okuma", 72), ("Spiked teorik (mg/L)", 160), ("Numune (mg/L)", 132), ("Spiked okunan (mg/L)", 166), ("Geri kazanım", 120))
    SPIKE, NUMUNE, OKUNAN, GK = 1, 2, 3, 4

    def __init__(self, ekran, a, parent=None):
        if ekran.teorik_formul:
            self.SUTUNLAR = (("Okuma", 72), ("Spike (mg/L)", 130)) + self.SUTUNLAR[2:]
        super().__init__(ekran, a, parent)

    def _ek_alanlar(self, kok):
        e, kisa = self.ekran, self.ekran.analistler[self.a]
        self._ek_ilk, self._ust = {}, {}
        self.tarih, self.no = QDateEdit(), QLineEdit(e.kisi[kisa]["no"])
        self.tarih.setCalendarPopup(True)
        self.tarih.setDisplayFormat("dd.MM.yyyy")
        tarih_yaz(self.tarih, e.kisi_tarih.get(kisa) or dt.date.today())
        self.no.setPlaceholderText("ör. 26/HS-001")
        g = QGridLayout()
        g.setHorizontalSpacing(12)
        g.setVerticalSpacing(4)
        for c, (ad, w) in enumerate((("Tarih", self.tarih), ("Numune no", self.no))):
            et = QLabel(ad)
            et.setObjectName("alanEtiket")
            g.addWidget(et, 0, c)
            w.setFixedHeight(34)
            g.addWidget(w, 1, c)
        self.tarih.setFixedWidth(140)
        g.setColumnStretch(1, 1)
        kok.addLayout(g)

    def _ek_hucreler(self, r):
        out = []
        for c, v in ((self.SPIKE, self.ekran.satir_spike(self.a, r)), (self.NUMUNE, self.ekran.satir_numune(self.a, r))):
            yazi = sayi_yazisi(v, 6) if v is not None else ""
            self._ek_ilk[(r, c)] = (yazi, v)
            if r == 0:
                self._ust[c] = yazi
            out.append(yazi)
        return out

    def _hucre_degisti(self, it):
        c = it.column()
        if c in self._ust and it.row() == 0:
            self.tablo.blockSignals(True)
            for r in range(1, self.tablo.rowCount()):
                if self.tablo.item(r, c).text() in ("", self._ust[c]):
                    self.tablo.item(r, c).setText(it.text())
            self.tablo.blockSignals(False)
            self._ust[c] = it.text()
        super()._hucre_degisti(it)

    def _yapistir(self):
        """Excel'den: sadece okunan; numune + okunan; teorik + numune + okunan; ya da okuma no ile başlayan blok"""
        metin = QGuiApplication.clipboard().text()
        en = max(len(x.split("\t")) for x in metin.replace("\r", "").split("\n"))
        self.tablo.setCurrentCell(0, {1: self.OKUNAN, 2: self.NUMUNE, 3: self.SPIKE}.get(en, 0))
        self.tablo.yapistir(metin)

    def _ek_oku(self):
        """({sütun: [satır satır değer]}, sayı olmayan hücreler). Boş satır, sütundaki ilk dolu değeri alır."""
        out, hatali = {}, []
        for c in (self.SPIKE, self.NUMUNE):
            x = []
            for r in range(self.tablo.rowCount()):
                y, (yazi, v) = self.tablo.item(r, c).text(), self._ek_ilk[(r, c)]
                try:
                    x.append(v if y == yazi else sayi_oku(y))
                except ValueError:
                    x.append(None)
                    hatali.append((r, c))
            ilk = next((v for v in x if v is not None), None)
            out[c] = [ilk if v is None and (r, c) not in hatali else v for r, v in enumerate(x)]
        return out, hatali

    def _gk(self, v, r):
        x = self._ek_oku()[0]
        return self.ekran.gk_hesap(v, x[self.SPIKE][r], x[self.NUMUNE][r])

    def _yenile(self):
        super()._yenile()
        x, hatali = self._ek_oku()
        self.tablo.blockSignals(True)
        for k in self._ek_ilk:
            self.tablo.item(*k).setData(Qt.BackgroundRole, QBrush(QColor(RENK["hata_acik"])) if k in hatali else None)
        self.tablo.blockSignals(False)
        self.tablo.viewport().update()
        if hatali:
            self.not_.setText("Kırmızı hücre sayı değil. Örnek: 0,007")
            self.tamam.setEnabled(False)
            self.sonraki.setEnabled(False)
        elif any(v is not None for v in self._oku()[0]):
            if x[self.SPIKE][0] is None:
                self.not_.setText("Spiked teorik değerini de yazın; ilk satıra yazınca hepsine gelir.")
            elif x[self.NUMUNE][0] is None:
                self.not_.setText("Numune sonucunu da yazın, bulunamadıysa 0. İlk satıra yazınca hepsine gelir.")

    def _ek_kaydet(self):
        x, hatali = self._ek_oku()
        if hatali:
            self._yenile()
            return False
        e, kisa = self.ekran, self.ekran.analistler[self.a]
        # Excel'den kopyalanınca  "XX 25/NO-1"  gibi tırnaklı ve kısaltmalı gelir; sadece numune no'su kalsın
        no = self.no.text().replace('"', " ").split()
        if len(no) > 1 and no[0] in {p["kisa"] for p in personel_listesi(e.ayarlar)} | set(e.analistler):
            no = no[1:]
        e.kisi_miktarlari(self.a, x[self.SPIKE], x[self.NUMUNE])
        e.kisi[kisa]["no"] = " ".join(no)
        e.kisi_tarih[kisa] = tarih_oku(self.tarih)
        return True


def gk_hesapla(okunan, spike, numune):
    """Excel'deki formül: (okunan - numune) / spike"""
    return (okunan - numune) / spike if None not in (okunan, spike, numune) and spike > 0 else None


class GeriKazanimKisiEkrani(GeriKazanimEkrani):
    PENCERE = KisiOkumaPenceresi
    KART_IPUCU = "Karta tıklayıp tarihi, spiked teorik, numune ve okunan değerleri yazın. Noktalar okumaların ortalama çevresindeki dağılımıdır."
    EK_SUTUN = ("Numune no", "Numune")

    def __init__(self, tanim, belge, parent=None):
        self.sut = dict(BAKIR_SUTUN, **(tanim.get("sutun") or {}))
        self.teorik_formul = tanim.get("formul") == "teorik"
        self.BICIM_SUTUNLARI = [v for k, v in self.sut.items() if v]
        super().__init__(tanim, belge, parent)

    def gk_hesap(self, okunan, spike, numune):
        """Excel'deki formülün aynısı"""
        if self.teorik_formul:
            return okunan / (numune + spike) if None not in (okunan, spike, numune) and spike > 0 else None
        return gk_hesapla(okunan, spike, numune)

    def _bilgi_karti(self):
        kart = QFrame()
        kart.setObjectName("bilgiKart")
        g = QGridLayout(kart)
        g.setContentsMargins(20, 14, 20, 14)
        g.setHorizontalSpacing(16)
        g.setVerticalSpacing(6)
        self.spike = QLineEdit()
        self.spike.setObjectName("girisKutu")
        self.spike.setToolTip("Excel'de Spiked Teorik. Buraya yazınca bütün satırlara geçer;\nkarta tıklayıp satır satır da değiştirilebilir.")
        self.spike.textEdited.connect(lambda _t: self._miktar_degisti())
        self.teorik_yazi = QLabel()                 # AKM'de numune + spike gösterilir; burada spike'ın kendisi, ekrana konmaz
        self.gun = QSpinBox()
        self.gun.setObjectName("girisKutu")
        self.gun.setRange(2, 31)
        self.gun.setButtonSymbols(QAbstractSpinBox.NoButtons)
        self.gun.setKeyboardTracking(False)
        self.gun.setToolTip("Her analistin kaç okuma yaptığı")
        self.gun.valueChanged.connect(self._gun_degisti)
        for c, (ad, w) in enumerate((("Spike (mg/L)", self.spike), ("Okuma sayısı", self.gun))):
            w.setFixedSize(110, 34)
            w.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
            e = QLabel(ad)
            e.setObjectName("alanEtiket")
            g.addWidget(e, 0, c)
            g.addWidget(w, 1, c)
        e = QLabel("Analistler")
        e.setObjectName("alanEtiket")
        g.addWidget(e, 0, 2)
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
        g.addLayout(sat, 1, 2)
        g.setColumnStretch(2, 1)
        return kart

    # ------------------------------------------------------------------
    # Spike ve kişiye özel bilgiler
    # ------------------------------------------------------------------
    def _miktar_oku(self):
        yazi, v = self._ilk_miktar.get("spike", ("", None))
        self.hatali.discard("spike")
        if self.spike.text() != yazi:
            try:
                v = sayi_oku(self.spike.text())
            except ValueError:
                v = None
                self.hatali.add("spike")
        return 0, v

    def _miktar_degisti(self):
        self._miktar_oku()
        for b in self.kisi.values():             # üstteki değer bütün satırlara geçer
            for x in b["satir"].values():
                x.pop("spike", None)
        stil_yenile(self.spike, hatali="spike" in self.hatali)
        self._degisti()

    def teorik(self):
        s = self._miktar_oku()[1]
        return s if s and s > 0 else None

    def satir_spike(self, a, r):
        return self.kisi[self.analistler[a]]["satir"].get(r, {}).get("spike", self._miktar_oku()[1])

    def satir_numune(self, a, r):
        b = self.kisi[self.analistler[a]]
        return b["satir"].get(r, {}).get("numune", b["numune"])

    def kisi_miktarlari(self, a, spike, numune):
        """Satır satır spike ve numune. Hepsinde aynı olan ortak değerde, farklı satırlar 'satir' içinde durur."""
        b = self.kisi[self.analistler[a]]
        b["numune"], b["yazi"], b["satir"] = numune[0], sayi_yazisi(numune[0], 6) if numune[0] is not None else "", {}
        if self._miktar_oku()[1] is None and spike[0] is not None:
            yazi = sayi_yazisi(spike[0], 6)
            self._ilk_miktar["spike"] = (yazi, spike[0])
            self.spike.setText(yazi)
        ortak = self._miktar_oku()[1]
        for r, (s, n) in enumerate(zip(spike, numune)):
            x = {ad: v for ad, v, o in (("spike", s, ortak), ("numune", n, numune[0])) if v is not None and v != o}
            if x:
                b["satir"][r] = x

    def gk_oku(self, a, v, r=0):
        return self.gk_hesap(v, self.satir_spike(a, r), self.satir_numune(a, r))

    def pencere_notu(self):
        return "Geri kazanım = okunan / (numune + spike)" if self.teorik_formul else "Geri kazanım = (okunan − numune) / spiked teorik"

    @staticmethod
    def _bos_kisi():
        return {"no": "", "numune": None, "yazi": "", "etiket": None, "satir": {}}

    def _kisi_ekle(self, kisa):
        self.kisi[kisa] = self._bos_kisi()
        super()._kisi_ekle(kisa)

    def _kisi_cikar(self, a):
        self.kisi.pop(self.analistler[a], None)
        super()._kisi_cikar(a)

    def _kisi_degistir(self, eski, yeni, bosalt):
        b = self.kisi.pop(eski)
        self.kisi[yeni] = self._bos_kisi() if bosalt else dict(b, etiket=None)
        super()._kisi_degistir(eski, yeni, bosalt)

    def temizle(self):
        self.kisi = {k: self._bos_kisi() for k in self.analistler}
        super().temizle()

    # ------------------------------------------------------------------
    # Excel'deki yerleşim
    # ------------------------------------------------------------------
    def _no(self, ad):
        return column_index_from_string(self.sut[ad])

    def _yerlesim(self):
        super()._yerlesim()
        self.tarih_bloklari = yapi.dikey_birlesimler(self.belge.paket, self.sayfa, self._no("tarih"), self.ilk, self.ort - 1)

    @staticmethod
    def _etiketi_ayir(etiket):
        """'AB 25/NO-1' ya da 'AB/25/NO-1' -> ('AB', '25/NO-1')"""
        m = re.match(r"([^\s/]*)[\s/]*(.*)$", etiket, re.S)
        return m.group(1), m.group(2).strip()

    def _satir_sahipleri(self):
        return {self._etiketi_ayir(str(yapi.hucre_metni(self.belge.paket, self.sayfa, "%s%d" % (self.sut["kisi"], a)) or "").strip())[0]: list(range(a, b + 1))
                for a, b in self.bloklar}

    def _uyumlu(self):
        return super()._uyumlu() and self.tarih_bloklari == self._beklenen_bloklar()

    def _yapiyi_esitle(self):
        if self._yerlesim_belgesi is not self.belge:
            self._yerlesim()
        n = len(self.analistler) * self.tekrar
        if n == 0 or self._uyumlu():
            return

        def islem(paket):
            yapi.satirlari_ayarla(paket, self.sayfa, self.ilk, self.ort - 1, n, bant=tuple(self.yapi["bant"]))
            for c in (self._no("kisi"), self._no("tarih")):
                yapi.dikey_birlestir(paket, self.sayfa, c, self.ilk, self.ilk + n - 1, self._beklenen_bloklar())
            self._formul_koy(paket, range(self.ilk, self.ilk + n))       # satırlar yer değiştirdi: elle yazılmış eski sonuçlar kalmasın
        self.belge.yapi_degistir(islem)
        self._yerlesim()

    # Bazı Excel'lerde (alüminyum) geri kazanım yüzdesi formül değil, elle yazılmış sayı. Okuma değişince o sayı eski
    # okumanın sonucu olarak kalırdı; değişen satıra tablonun kendi formülü konur. Değişmeyen satıra dokunulmaz.
    def _formul_koy(self, paket, satirlar):
        from openpyxl.formula.translate import Translator
        from motor.excel_hesap import Hesaplayici
        yapi.paylasimli_formulleri_ac(paket, self.sayfa)
        f, c = Hesaplayici(paket).formuller, self.sut["gk"]
        k = next((r for r in range(self.ilk, self.ilk + 400) if (self.sayfa, "%s%d" % (c, r)) in f), None)
        for r in satirlar if k else ():
            if (self.sayfa, "%s%d" % (c, r)) not in f:
                paket.formul_yaz(self.sayfa, "%s%d" % (c, r), Translator(f[(self.sayfa, "%s%d" % (c, k))], origin="%s%d" % (c, k)).translate_formula("%s%d" % (c, r)))

    def _elle_yazilan(self):
        """Yüzdesi formül olmayan satırlar"""
        f = self.belge.hesap
        x = [(self.sayfa, "%s%d" % (self.sut["gk"], r)) for r in range(self.ilk, self.ort)]
        return [self.ilk + i for i, h in enumerate(x) if h not in f.formuller and isinstance(f.sabitler.get(h), (int, float))]

    def _satir_girisleri(self):
        return {self.ilk + a * self.tekrar + i: (v, self.satir_spike(a, i), self.satir_numune(a, i))
                for a in range(len(self.analistler)) for i, v in enumerate(self._liste(0, a))}

    def _degisti(self):
        if not self._yukleniyor and self.analistler and self._uyumlu():
            x, y = self._satir_girisleri(), self._ilk_girisler
            d = [r for r in self._elle_yazilan() if x.get(r) != y.get(r)]
            if d:
                self.belge.yapi_degistir(lambda p: self._formul_koy(p, d))
                self._yerlesim()
        super()._degisti()

    def yukle(self):
        self._yukleniyor = True
        self._yerlesim()
        d = lambda h: self.belge.deger(self.sayfa, h)     # noqa: E731
        h = lambda ad, i: d("%s%d" % (self.sut[ad], i))     # noqa: E731
        sayi = lambda v: v if isinstance(v, (int, float)) else None      # noqa: E731
        self.seviye_adlari = ["Geri kazanım"]
        self.analistler, self.veri, self.ekler, self.kisi, self.kisi_tarih = [], {}, {}, {}, {}
        self._farkli, okunan, r = False, [], self.ilk
        while r < self.ort:                    # birleştirilmiş B hücresi = bir analist
            son = next((b for a, b in self.bloklar if a == r), r)
            etiket = str(h("kisi", r) or "").strip()
            deger = [h("okunan", i) for i in range(r, son + 1)]
            if etiket or any(v is not None for v in deger):
                kisa, no = self._etiketi_ayir(etiket)
                if not self.analistler and not no:           # ilk analistin numunesi sütun başlığında
                    no = str(d(self.tanim["ilk_numune_hucresi"]) or "").strip()
                e = [sayi(h("numune", i)) for i in range(r, son + 1)]
                q = [sayi(h("spike", i)) for i in range(r, son + 1)]
                n0 = next((x for x in e if x is not None), None)
                self._farkli |= any(None in x and any(v is not None for v in x) for x in (e, q))
                self.kisi[kisa] = {"no": no, "numune": n0, "yazi": sayi_yazisi(n0, 6) if n0 is not None else "",
                                   "etiket": (no, etiket) if self.analistler else None,
                                   "satir": {i: {k: v for k, v in (("numune", e[i] if e[i] != n0 else None), ("spike", q[i])) if v is not None}
                                             for i in range(len(e))}}
                t = excel_tarihinden(h("tarih", r))
                if t:
                    self.kisi_tarih[kisa] = t
                self.analistler.append(kisa)
                okunan.append(deger)
            r = son + 1
        self.tekrar = max([2] + [len(x) for x in okunan]) if okunan else 7
        for a, x in enumerate(okunan):
            self.veri[(0, a)] = x + [None] * (self.tekrar - len(x))
        s = [x for x in (sayi(h("spike", i)) for i in range(self.ilk, self.ort)) if x is not None]
        for b in self.kisi.values():               # ortak spike'tan farklı olan satırlar kalsın
            satir = {i: {k: v for k, v in x.items() if k != "spike" or v != s[0]} for i, x in b["satir"].items()}
            b["satir"] = {i: x for i, x in satir.items() if x}
        yazi = sayi_yazisi(s[0], 6) if s else ""
        self._ilk_miktar = {"spike": (yazi, s[0] if s else None)}
        self.spike.setText(yazi)
        stil_yenile(self.spike, hatali=False)
        self.gun.setValue(self.tekrar)
        self.hatali.clear()
        self._ilk_girisler = self._satir_girisleri()
        self._yukleniyor = False
        self._yeniden_diz()

    # ------------------------------------------------------------------
    def _tam(self):
        return super()._tam() and all(k["numune"] is not None for k in self.kisi.values())

    def _uyariyi_yaz(self):
        m = []
        if self.analistler and self._uyumlu():
            elle, disi = self._elle_yazilan(), yapi.aralik_disi(self.belge.hesap, self.sayfa, [self.sut["okunan"], self.sut["gk"], self.sut["tarih"]], self.ilk, self.ort)
            if elle:
                m.append("Excel'de %d okumanın geri kazanımı formül değil, elle yazılmış; öyle bırakıldı. Bir okumayı değiştirirseniz o satıra formül konur." % len(elle))
            if disi:
                m.append(yapi.ARALIK_UYARISI % disi)
        if self._farkli:
            m.append("Excel'de bazı satırların spiked teorik ya da numune değeri boş. Kaydederseniz diğer satırlardaki değer yazılır.")
        if any(v is not None for x in self.veri.values() for v in x or []) and not self._tam():
            m.append("Eksik giriş var. Sonuçlar spike, numune ve bütün okumalar girilince gösterilir.")
        nosuz = [k for a, k in enumerate(self.analistler) if not self.kisi[k]["no"] and any(v is not None for v in self._liste(0, a))]
        if nosuz:
            m.append("Numune no yazılmamış: %s. Word raporundaki geri kazanım cümlesinde geçiyor; karta tıklayıp yazın." % ", ".join(nosuz))
        self.uyari.setText("\n".join(m))
        self.uyari.setVisible(bool(m))

    def _kart_durumu(self, s, a):
        d = super()._kart_durumu(s, a)
        return "eksik" if d == "uygun" and self.kisi[self.analistler[a]]["numune"] is None else d

    def _ek_yazilar(self, a):
        b = self.kisi[self.analistler[a]]
        n = {self.satir_numune(a, r) for r in range(self.tekrar)}
        return [b["no"] or "–", "farklı" if len(n) > 1 else sayi_yazisi(b["numune"], 4) if b["numune"] is not None else "–"]

    def _etiket(self, a):
        """Kişi hücresi: dokunulmadıysa dosyadaki yazı aynen (satır sonu dahil)"""
        kisa = self.analistler[a]
        b = self.kisi[kisa]
        if a == 0 or not b["no"]:
            return kisa
        return b["etiket"][1] if b["etiket"] and b["etiket"][0] == b["no"] else "%s\n%s" % (kisa, b["no"])

    def _girisler(self, onizleme):
        out, s, k, ilk_no = {}, self.sayfa, self.sut, (self.sayfa, self.tanim["ilk_numune_hucresi"])
        if not self.analistler:
            out.update({(s, "%s%d" % (k[c], r)): None for r in range(self.ilk, self.ort) for c in ("kisi", "spike", "numune", "teorik", "okunan", "tarih") if k[c]})
            out[ilk_no] = None
            return out
        if not self._uyumlu():
            return out
        out[ilk_no] = self.kisi[self.analistler[0]]["no"] or None
        for a, kisa in enumerate(self.analistler):
            t = self.kisi_tarih.get(kisa)
            for i, v in enumerate(self._liste(0, a)):
                r = self.ilk + a * self.tekrar + i
                sp, n = self.satir_spike(a, i), self.satir_numune(a, i)
                x = {"kisi": self._etiket(a) if i == 0 else None, "no": i + 1, "spike": sp, "numune": n, "okunan": v,
                     "tarih": (excel_tarihine(t) if onizleme else t) if t and i == 0 else None}
                if k["teorik"]:
                    x["teorik"] = round(n + sp, 10) if None not in (n, sp) else None
                for c, y in x.items():
                    h = (s, "%s%d" % (k[c], r))
                    if h not in self.belge.hesap.formuller:        # toplamı formülle yazılmış Excel'de formül kalsın
                        out[h] = y
        return out

    CANLI_KORU = ("_ilk_girisler",)          # yüzdesi elle yazılmış satırda okuma değiştiği anlaşılsın

    def sayi_sutunlari(self):
        return {self.sut[k] for k in ("spike", "numune", "teorik", "okunan") if self.sut[k]}

    def canli_degisti(self):
        self._degisti()

    def kaydetme_engeli(self):
        if self.teorik() is None and any(v is not None for x in self.veri.values() for v in x or []):
            return "Geri kazanım için spike değerini girin."
        return None
