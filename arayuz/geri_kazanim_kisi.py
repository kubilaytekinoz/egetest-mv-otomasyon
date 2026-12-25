# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# GERİ KAZANIM, KİŞİYE GÖRE NUMUNE   (JSON'da "tur": "geri_kazanim_kisi", ör. havuz suyu bakır)
#
# AKM'deki geri kazanımdan farkı: her analistin numunesi, numune sonucu ve tarihi ayrıdır.
#   Geri kazanım = (okunan - numune) / spike   (Excel formülü; dokunulmaz)
# Excel'deki yerleri: B 'XX 25/NUMUNE-NO' (birleştirilmiş), D spike, E numune, F okunan, H tarih (birleştirilmiş).
# İlk analistin numune no'su Excel'de E sütununun başlığında durur; program da oraya yazar.
# ---------------------------------------------------------------------------
import datetime as dt

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QLabel, QFrame, QGridLayout, QHBoxLayout, QPushButton, QLineEdit, QSpinBox, QAbstractSpinBox,
                               QDateEdit)

from cekirdek.personel import personel_listesi
from motor import yapi
from .geri_kazanim_ekrani import GeriKazanimEkrani, OkumaPenceresi, ANALIST
from .parcalar import ikon, stil_yenile
from .stil import RENK
from .veri_ekrani import sayi_yazisi, sayi_oku, excel_tarihinden, excel_tarihine, tarih_yaz, tarih_oku

TARIH = 8          # H sütunu


class KisiOkumaPenceresi(OkumaPenceresi):
    """Okunan değerlerin üstünde analistin tarihi, numune no'su ve numune sonucu"""

    def _ek_alanlar(self, kok):
        e, kisa = self.ekran, self.ekran.analistler[self.a]
        b = e.kisi[kisa]
        self.tarih, self.no, self.numune = QDateEdit(), QLineEdit(b["no"]), QLineEdit(b["yazi"])
        self.tarih.setCalendarPopup(True)
        self.tarih.setDisplayFormat("dd.MM.yyyy")
        tarih_yaz(self.tarih, e.kisi_tarih.get(kisa) or dt.date.today())
        self.no.setPlaceholderText("ör. 26/HS-001")
        self.numune.setPlaceholderText("0")
        self.numune.setObjectName("girisKutu")
        self.numune.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.numune.setToolTip("Spike eklenmemiş numunenin sonucu; bulunamadıysa 0 yazın")
        self.numune.textChanged.connect(lambda _t: self._yenile())
        g = QGridLayout()
        g.setHorizontalSpacing(12)
        g.setVerticalSpacing(4)
        for c, (ad, w, en) in enumerate((("Tarih", self.tarih, 0), ("Numune no", self.no, 1), ("Numune (mg/L)", self.numune, 0))):
            l = QLabel(ad)
            l.setObjectName("alanEtiket")
            g.addWidget(l, 0, c)
            w.setFixedHeight(34)
            if not en:
                w.setFixedWidth(140 if c == 0 else 110)
            g.addWidget(w, 1, c)
            g.setColumnStretch(c, en)
        kok.addLayout(g)

    def _numune_oku(self):
        """(değer, geçerli mi)"""
        b = self.ekran.kisi[self.ekran.analistler[self.a]]
        if self.numune.text() == b["yazi"]:
            return b["numune"], True
        try:
            return sayi_oku(self.numune.text()), True
        except ValueError:
            return None, False

    def _gk(self, v):
        s, n = self.ekran.teorik(), self._numune_oku()[0]
        return (v - n) / s if None not in (v, s, n) else None

    def _yenile(self):
        super()._yenile()
        n, gecerli = self._numune_oku()
        stil_yenile(self.numune, hatali=not gecerli)
        if not gecerli:
            self.not_.setText("Numune sonucu sayı değil. Örnek: 0,007")
            self.tamam.setEnabled(False)
            self.sonraki.setEnabled(False)
        elif n is None and any(v is not None for v in self._oku()[0]):
            self.not_.setText("Numune sonucunu da yazın; bulunamadıysa 0 yazın.")

    def _ek_kaydet(self):
        n, gecerli = self._numune_oku()
        if not gecerli:
            return False
        kisa = self.ekran.analistler[self.a]
        # Excel'den kopyalanınca  "XX 25/NO-1"  gibi tırnaklı ve kısaltmalı gelir; sadece numune no'su kalsın
        no = self.no.text().replace('"', " ").split()
        if len(no) > 1 and no[0] in {p["kisa"] for p in personel_listesi(self.ekran.ayarlar)} | set(self.ekran.analistler):
            no = no[1:]
        self.ekran.kisi[kisa].update(no=" ".join(no), numune=n, yazi=self.numune.text().strip())
        self.ekran.kisi_tarih[kisa] = tarih_oku(self.tarih)
        return True


class GeriKazanimKisiEkrani(GeriKazanimEkrani):
    PENCERE = KisiOkumaPenceresi
    KART_IPUCU = "Karta tıklayıp tarihi, numuneyi ve okunan değerleri yazın. Noktalar okumaların ortalama çevresindeki dağılımıdır."
    EK_SUTUN = ("Numune no", "Numune")

    def _bilgi_karti(self):
        kart = QFrame()
        kart.setObjectName("bilgiKart")
        g = QGridLayout(kart)
        g.setContentsMargins(20, 14, 20, 14)
        g.setHorizontalSpacing(16)
        g.setVerticalSpacing(6)
        self.spike = QLineEdit()
        self.spike.setObjectName("girisKutu")
        self.spike.setToolTip("Eklenen miktar (Excel'de Spiked Teorik)")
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
        stil_yenile(self.spike, hatali="spike" in self.hatali)
        self._degisti()

    def teorik(self):
        s = self._miktar_oku()[1]
        return s if s and s > 0 else None

    def gk_oku(self, a, v):
        s, n = self.teorik(), self.kisi[self.analistler[a]]["numune"]
        return (v - n) / s if None not in (v, s, n) else None

    def pencere_notu(self):
        s = self.teorik()
        return "Spike %s mg/L. Geri kazanım = (okunan − numune) / spike" % sayi_yazisi(s, 3) if s else \
            "Önce spike değerini girin; geri kazanım ona göre hesaplanır"

    @staticmethod
    def _bos_kisi():
        return {"no": "", "numune": None, "yazi": "", "etiket": None}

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
    def _yerlesim(self):
        super()._yerlesim()
        self.tarih_bloklari = yapi.dikey_birlesimler(self.belge.paket, self.sayfa, TARIH, self.ilk, self.ort - 1)

    def _satir_sahipleri(self):
        return {(str(yapi.hucre_metni(self.belge.paket, self.sayfa, "B%d" % a) or "").split() or [""])[0]: list(range(a, b + 1))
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
            for c in (ANALIST, TARIH):
                yapi.dikey_birlestir(paket, self.sayfa, c, self.ilk, self.ilk + n - 1, self._beklenen_bloklar())
        self.belge.yapi_degistir(islem)
        self._yerlesim()

    def yukle(self):
        self._yukleniyor = True
        self._yerlesim()
        d = lambda h: self.belge.deger(self.sayfa, h)     # noqa: E731
        sayi = lambda v: v if isinstance(v, (int, float)) else None      # noqa: E731
        self.seviye_adlari = ["Geri kazanım"]
        self.analistler, self.veri, self.ekler, self.kisi, self.kisi_tarih = [], {}, {}, {}, {}
        self._farkli, okunan, r = False, [], self.ilk
        while r < self.ort:                    # birleştirilmiş B hücresi = bir analist
            son = next((b for a, b in self.bloklar if a == r), r)
            etiket = str(d("B%d" % r) or "").strip()
            deger = [d("F%d" % i) for i in range(r, son + 1)]
            if etiket or any(v is not None for v in deger):
                kisa, no = (etiket.split(None, 1) + ["", ""])[:2]
                if not self.analistler and not no:           # ilk analistin numunesi E başlığında
                    no = str(d(self.tanim["ilk_numune_hucresi"]) or "").strip()
                e = [sayi(d("E%d" % i)) for i in range(r, son + 1)]
                self._farkli |= len(set(e)) > 1
                self.kisi[kisa] = {"no": no, "numune": e[0], "yazi": sayi_yazisi(e[0], 6) if e[0] is not None else "",
                                   "etiket": (no, etiket) if self.analistler else None}
                t = excel_tarihinden(d("H%d" % r))
                if t:
                    self.kisi_tarih[kisa] = t
                self.analistler.append(kisa)
                okunan.append(deger)
            r = son + 1
        self.tekrar = max([2] + [len(x) for x in okunan]) if okunan else 7
        for a, x in enumerate(okunan):
            self.veri[(0, a)] = x + [None] * (self.tekrar - len(x))
        s = [x for x in (sayi(d("D%d" % i)) for i in range(self.ilk, self.ort)) if x is not None]
        self._farkli |= len(set(s)) > 1
        yazi = sayi_yazisi(s[0], 6) if s else ""
        self._ilk_miktar = {"spike": (yazi, s[0] if s else None)}
        self.spike.setText(yazi)
        stil_yenile(self.spike, hatali=False)
        self.gun.setValue(self.tekrar)
        self.hatali.clear()
        self._yukleniyor = False
        self._yeniden_diz()

    # ------------------------------------------------------------------
    def _tam(self):
        return super()._tam() and all(k["numune"] is not None for k in self.kisi.values())

    def _uyariyi_yaz(self):
        m = []
        if self._farkli:
            m.append("Excel'de aynı analistin satırlarında farklı numune ya da spike değerleri var. "
                     "Kaydederseniz hepsine ilk satırdaki değer yazılır.")
        if any(v is not None for x in self.veri.values() for v in x or []) and not self._tam():
            m.append("Eksik giriş var. Sonuçlar spike, numune ve bütün okumalar girilince gösterilir.")
        self.uyari.setText("\n".join(m))
        self.uyari.setVisible(bool(m))

    def _kart_durumu(self, s, a):
        d = super()._kart_durumu(s, a)
        return "eksik" if d == "uygun" and self.kisi[self.analistler[a]]["numune"] is None else d

    def _ek_yazilar(self, a):
        b = self.kisi[self.analistler[a]]
        return [b["no"] or "–", sayi_yazisi(b["numune"], 4) if b["numune"] is not None else "–"]

    def _etiket(self, a):
        """B hücresi: dokunulmadıysa dosyadaki yazı aynen (satır sonu dahil)"""
        kisa = self.analistler[a]
        b = self.kisi[kisa]
        if a == 0 or not b["no"]:
            return kisa
        return b["etiket"][1] if b["etiket"] and b["etiket"][0] == b["no"] else "%s\n%s" % (kisa, b["no"])

    def _girisler(self, onizleme):
        out, s, ilk_no = {}, self.sayfa, (self.sayfa, self.tanim["ilk_numune_hucresi"])
        if not self.analistler:
            out.update({(s, "%s%d" % (c, r)): None for r in range(self.ilk, self.ort) for c in "BDEFH"})
            out[ilk_no] = None
            return out
        if not self._uyumlu():
            return out
        spike = self._miktar_oku()[1]
        out[ilk_no] = self.kisi[self.analistler[0]]["no"] or None
        for a, kisa in enumerate(self.analistler):
            t = self.kisi_tarih.get(kisa)
            for i, v in enumerate(self._liste(0, a)):
                r = self.ilk + a * self.tekrar + i
                for c, x in (("B", self._etiket(a) if i == 0 else None), ("C", i + 1), ("D", spike), ("E", self.kisi[kisa]["numune"]),
                             ("F", v), ("H", (excel_tarihine(t) if onizleme else t) if t and i == 0 else None)):
                    out[(s, "%s%d" % (c, r))] = x
        return out

    def kaydetme_engeli(self):
        if self.teorik() is None and any(v is not None for x in self.veri.values() for v in x or []):
            return "Geri kazanım için spike değerini girin."
        return None
