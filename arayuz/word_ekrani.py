# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# WORD RAPORU EKRANI   (JSON'da "tur": "word")
# Ölçüm girilmez. Revizyon bilgisi ve işaretlenecek personel seçilir; "Raporu hazırla" deyince Excel'deki
# tablolar, grafikler ve sayılar Word'e yazılır. İşin kendisi: cekirdek/rapor.py ve motor/word_rapor.py
# ---------------------------------------------------------------------------
import os

from PySide6.QtCore import Qt, QDate, QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (QLabel, QFrame, QGridLayout, QHBoxLayout, QVBoxLayout, QPushButton, QRadioButton, QCheckBox,
                               QLineEdit, QDateEdit, QPlainTextEdit, QApplication, QWidget, QButtonGroup)

from cekirdek import rapor
from cekirdek.gunluk import hata_yaz
from cekirdek.personel import ad_bul, tr_buyuk
from motor.word_rapor import revizyonlar, sonraki_revizyon
from .parcalar import uyar, sor
from .veri_ekrani import EkranIskeleti

ONERI_SONU = "personeline ait metot verifikasyon çalışmaları eklenmiştir."


class WordEkrani(EkranIskeleti):

    def __init__(self, tanim, belge, sayfa, parent=None):
        super().__init__(tanim, belge, parent)
        self.metot, self.sayfa = belge.metot, sayfa      # sayfa: metot sayfası (kaydetme ve Excel içerikleri için)
        self.kutular = {}                                # kısaltma -> işaret kutusu
        self._oneri = ""
        self._son_ozet = None

        # ---- revizyon ----
        kart, k = self._kart("Revizyon")
        self.ayni = QRadioButton()
        self.yeni = QRadioButton()
        gr = QButtonGroup(self)
        gr.addButton(self.ayni)
        gr.addButton(self.yeni)
        self.ayni.setChecked(True)
        self.ayni_not = self._not("Revizyon tablosuna dokunulmaz. Taslağı düzeltirken bunu seçin.", 26)
        self.yeni_not = self._not("Revizyon tablosuna satır eklenir, sayfa üstündeki revizyon no ve tarih değişir.", 26)
        for r, n in ((self.ayni, self.ayni_not), (self.yeni, self.yeni_not)):
            r.setCursor(Qt.PointingHandCursor)
            k.addWidget(r)
            k.addWidget(n)
            k.addSpacing(6)
        self.form = QWidget()
        g = QGridLayout(self.form)
        g.setContentsMargins(26, 6, 0, 0)
        g.setHorizontalSpacing(16)
        g.setVerticalSpacing(6)
        self.no, self.sayfa_no = QLineEdit(), QLineEdit()
        self.no.setMaxLength(4)
        self.sayfa_no.setPlaceholderText("ör. 06-17")
        self.tarih = QDateEdit(QDate.currentDate())
        self.tarih.setDisplayFormat("dd.MM.yyyy")
        self.tarih.setCalendarPopup(True)
        for i, (ad, w) in enumerate((("Revizyon no", self.no), ("Tarih", self.tarih), ("Değişen sayfalar", self.sayfa_no))):
            e = QLabel(ad)
            e.setObjectName("alanEtiket")
            g.addWidget(e, 0, i)
            g.addWidget(w, 1, i)
            g.setColumnStretch(i, 1)
        e = QLabel("Yapılan revizyon ve nedeni")
        e.setObjectName("alanEtiket")
        g.setRowMinimumHeight(2, 6)
        g.addWidget(e, 3, 0, 1, 3)
        self.neden = QPlainTextEdit()
        self.neden.setFixedHeight(84)
        self.neden.setTabChangesFocus(True)
        g.addWidget(self.neden, 4, 0, 1, 3)
        g.addWidget(self._not("Her satır ayrı madde olur."), 5, 0, 1, 3)
        self.eski = QCheckBox("Önceki revizyonun işaretlerini kaldır")
        self.eski.setChecked(True)
        self.eski.setToolTip("Raporda kalın, italik ve altı çizili yazılmış eski değişiklikler normal yazıya döner")
        g.setRowMinimumHeight(6, 4)
        g.addWidget(self.eski, 7, 0, 1, 3)
        k.addWidget(self.form)
        self.ekle(kart)
        self._kok.addSpacing(18)

        # ---- işaretler ----
        kart, k = self._kart("Bu revizyonda eklenen ya da yenilenenler")
        k.addWidget(self._not("Seçtikleriniz raporda kalın, italik ve altı çizili yazılır."))
        k.addSpacing(6)
        self._isaret_yeri = QGridLayout()
        self._isaret_yeri.setHorizontalSpacing(24)
        self._isaret_yeri.setVerticalSpacing(8)
        k.addLayout(self._isaret_yeri)
        self.ekle(kart)
        self._kok.addSpacing(18)

        # ---- düğmeler ----
        s = QWidget()
        sl = QHBoxLayout(s)
        sl.setContentsMargins(0, 0, 0, 0)
        sl.setSpacing(8)
        self.hazirla_dugme = QPushButton("Raporu hazırla")
        self.hazirla_dugme.setObjectName("anaDugme")
        self.hazirla_dugme.clicked.connect(self.hazirla)
        self.ac_dugme = QPushButton("Word'de aç")
        self.ac_dugme.setObjectName("ikinciDugme")
        self.ac_dugme.clicked.connect(self._ac)
        self.don_dugme = QPushButton("Önceki hale dön")
        self.don_dugme.setObjectName("metinDugme")
        self.don_dugme.setToolTip("Son hazırlamadan önceki raporu geri getirir")
        self.don_dugme.clicked.connect(self._don)
        for d in (self.hazirla_dugme, self.ac_dugme, self.don_dugme):
            d.setCursor(Qt.PointingHandCursor)
            sl.addWidget(d)
        sl.addStretch(1)
        self.ekle(s)

        # ---- son hazırlamanın özeti ----
        self._kok.addSpacing(18)
        self.ozet_kart, k = self._kart("Yapılanlar")
        self.ozet_yeri = QVBoxLayout()
        self.ozet_yeri.setSpacing(6)
        k.addLayout(self.ozet_yeri)
        self.ekle(self.ozet_kart)
        self._iskeleti_bitir()
        self.yeni.toggled.connect(self._revizyon_secildi)
        self.yukle()

    # ---- parçalar --------------------------------------------------------
    def _kart(self, baslik):
        kart = QFrame()
        kart.setObjectName("kart")
        k = QVBoxLayout(kart)
        k.setContentsMargins(20, 16, 20, 18)
        k.setSpacing(2)
        b = QLabel(baslik)
        b.setObjectName("bolumBaslik")
        k.addWidget(b)
        k.addSpacing(6)
        return kart, k

    @staticmethod
    def _not(metin, sol=0):
        n = QLabel(metin)
        n.setObjectName("ipucu")
        n.setWordWrap(True)
        n.setContentsMargins(sol, 0, 0, 0)
        return n

    # ---- okuma -----------------------------------------------------------
    def yukle(self):
        """Raporun şu anki revizyonunu ve Excel'deki analistleri okur."""
        self._oku_hatasi = None
        try:
            wd = rapor.rapor_ac(self.metot, self.ayarlar)
            r = revizyonlar(wd)
            self._son_no = r[-1][0] if r else None
            sonraki = sonraki_revizyon(wd)
        except Exception as h:
            self._oku_hatasi, self._son_no, sonraki = str(h), None, "00"
        self._revizyon_var = self._son_no is not None
        self.ayni.setText("Rev. %s güncellensin" % self._son_no if self._son_no else "Rapor güncellensin")
        self.yeni.setText("Yeni revizyon eklensin (Rev. %s)" % sonraki)
        self.yeni.setEnabled(self._revizyon_var)
        self.no.setText(sonraki)
        self.ozet_kart.setVisible(self._son_ozet is not None)
        self._kisileri_kur()
        self._revizyon_secildi()
        self.sonuclari_yenile()

    def _analistler(self):
        """TA1 ekranındaki analistler (kaydedilmemiş olsa da ekrandaki hali)"""
        e = next((x for x in self.sayfa.veri_ekranlari if x.tanim.get("id") == "ta1"), None)
        return [a for a in getattr(e, "analistler", []) if a] if e is not None else []

    def _varsayilan_isaret(self):
        """İlk seferde Excel'de işaretli (kalın, italik, altı çizili) analistler; sonra en son seçilenler"""
        r = self.metot.veri.get("rapor")
        if r:
            return set(r.get("isaretli", [])), r.get("ornekleme", False)
        try:
            from motor.word_tablo import ExcelGorunum
            g = ExcelGorunum(self.belge.paket.zip_bytes())
            s = g.wb["TÜ"]
            isa = {str(s.cell(i, 1).value).strip() for i in range(4, 80) if s.cell(i, 1).value and g.isaretli("TÜ", "A%d" % i)}
            return isa, g.isaretli("atıksu-örneklemeden gelen", "A6")
        except Exception:
            return set(), False

    def _kisileri_kur(self):
        an = self._analistler()
        if self.kutular and list(self.kutular) == an + ["*orn"]:
            return
        if self.kutular:
            secili = {k for k, x in self.kutular.items() if x.isChecked()}
            orn = "*orn" in secili
        else:
            secili, orn = self._varsayilan_isaret()
        while self._isaret_yeri.count():
            x = self._isaret_yeri.takeAt(0).widget()
            x.hide()
            x.deleteLater()
        self.kutular = {}
        for i, k in enumerate(an + ["*orn"]):
            ad = "Örnekleme çalışması" if k == "*orn" else ad_bul(self.ayarlar, k)
            x = QCheckBox(ad if k == "*orn" else "%s (%s)" % (ad, k) if ad else k)
            x.setChecked(orn if k == "*orn" else k in secili)
            x.setCursor(Qt.PointingHandCursor)
            x.toggled.connect(self._oneri_yaz)
            self._isaret_yeri.addWidget(x, i // 2, i % 2)
            self.kutular[k] = x
        self._isaret_yeri.setColumnStretch(0, 1)
        self._isaret_yeri.setColumnStretch(1, 1)

    def _revizyon_secildi(self, *_):
        self.form.setVisible(self.yeni.isChecked())
        # yeni revizyonda eski revizyonun kişileri seçili gelmesin; vazgeçilirse seçimler geri gelir
        if self.yeni.isChecked():
            self._onceki_secim = {k for k, x in self.kutular.items() if x.isChecked()}
            for x in self.kutular.values():
                x.setChecked(False)
        elif getattr(self, "_onceki_secim", None) is not None:
            for k, x in self.kutular.items():
                x.setChecked(k in self._onceki_secim)
            self._onceki_secim = None
        self._oneri_yaz()

    def _oneri_yaz(self, *_):
        """Açıklama kutusu boşsa ya da öneri duruyorsa, seçilen kişilere göre yazılır; elle yazılana dokunulmaz."""
        if self.neden.toPlainText().strip() not in ("", self._oneri):
            return
        satir = []
        for k, x in self.kutular.items():
            if not x.isChecked():
                continue
            if k == "*orn":
                satir.append("Numune almadan gelen belirsizlik çalışması yenilenmiştir.")
            else:
                p = (ad_bul(self.ayarlar, k) or k).split()
                satir.append("%s %s" % (" ".join(p[:-1] + [tr_buyuk(p[-1])]), ONERI_SONU))
        self._oneri = "\n".join(satir)
        self.neden.setPlainText(self._oneri)

    # ---- hazırlama ---------------------------------------------------------
    def _revizyon(self):
        """Yeni revizyon bilgisi, None (seçilmedi) ya da ValueError (eksik)"""
        if not self.yeni.isChecked():
            return None
        no = self.no.text().strip()
        neden = [s.strip(" •-\t") for s in self.neden.toPlainText().splitlines() if s.strip(" •-\t")]
        if not no:
            raise ValueError("Revizyon numarasını yazın.")
        if not self.sayfa_no.text().strip():
            raise ValueError("Değişen sayfaları yazın (ör. 06-17).")
        if not neden:
            raise ValueError("Yapılan revizyonu yazın.")
        return {"no": no, "sayfa": self.sayfa_no.text().strip(), "tarih": self.tarih.date().toString("dd.MM.yyyy"), "aciklama": neden}

    def hazirla(self):
        if self._oku_hatasi:
            uyar(self, "Word açılamadı", self._oku_hatasi)
            return
        if not self.sayfa.kaydedilmemis_sor():
            return
        try:
            rev = self._revizyon()
        except ValueError as h:
            uyar(self, "Eksik bilgi", str(h))
            return
        secili = {k for k, x in self.kutular.items() if x.isChecked()}
        QApplication.setOverrideCursor(Qt.WaitCursor)
        hata = None
        try:
            mv, kk = self.sayfa.excel_icerikleri()
            _yol, self._son_ozet = rapor.hazirla(self.metot, self.ayarlar, mv, kk, secili - {"*orn"}, "*orn" in secili, rev,
                                                 bool(rev) and self.eski.isChecked())
        except Exception as h:
            hata = h
        finally:
            QApplication.restoreOverrideCursor()
        if hata is not None:
            if not isinstance(hata, (ValueError, OSError)):
                hata_yaz(type(hata), hata, hata.__traceback__)
            uyar(self, "Rapor hazırlanamadı", str(hata))
            return
        self._onceki_secim = None          # hazırlanan seçim kalsın
        self.ayni.setChecked(True)         # yeni revizyon eklendi; tekrar basılırsa ikinci satır eklenmesin
        self._oneri = ""
        self.neden.setPlainText("")
        self.sayfa_no.clear()
        self._ozeti_yaz(rev)
        self.yukle()
        self.sayfa._durumlari_yenile()

    def _ozeti_yaz(self, rev):
        while self.ozet_yeri.count():
            x = self.ozet_yeri.takeAt(0).widget()
            x.hide()
            x.deleteLater()
        s, satir = self._son_ozet, []
        n = len([t for t in s["tablolar"] if t != "kk_grafik"])
        satir.append(("tamam", "%d tablo ve grafikler Excel'deki değerlerle yazıldı." % n))
        if rev:
            satir.append(("tamam", "Rev. %s eklendi, sayfa üstündeki revizyon no ve tarih değişti." % rev["no"]))
        for ad, eski, yeni in s["degisen"]:
            satir.append(("tamam", "%s %s iken %s yapıldı." % (ad, eski, yeni)))
        if s["kaldirilan"]:
            satir.append(("tamam", "%d yerde eski revizyon işareti kaldırıldı." % s["kaldirilan"]))
        for ad in s["bulunamayan"]:
            satir.append(("uyari", "%s için Word'de yer bulunamadı; elle ekleyin." % ad))
        satir += [("uyari", u) for u in s["uyarilar"]]
        for tur, metin in satir:
            w = QLabel(metin)
            w.setWordWrap(True)
            w.setObjectName("uyariKart" if tur == "uyari" else "sonucAd")
            w.setTextInteractionFlags(Qt.TextSelectableByMouse)
            self.ozet_yeri.addWidget(w)
        self.ozet_kart.setVisible(True)

    def _ac(self):
        yol = rapor.rapor_yolu(self.metot, self.ayarlar)
        if not QDesktopServices.openUrl(QUrl.fromLocalFile(yol)):
            uyar(self, "Word açılamadı", "Raporu klasöründen açın: %s" % yol)

    def _don(self):
        if not sor(self, "Önceki hale dön", "Rapor, son hazırlamadan önceki haline döner. O zamandan beri Word'de yaptığınız "
                   "düzeltmeler de geri gider.", "Geri dön", tehlike=True):
            return
        try:
            rapor.onceki_hale_don(self.metot, self.ayarlar)
        except OSError as h:
            uyar(self, "Geri dönülemedi", str(h))
            return
        self._son_ozet = None
        self.yukle()
        self.sayfa._durumlari_yenile()

    # ---- metot sayfasının kullandıkları --------------------------------------
    def girisler(self):
        return {}

    def sonuclari_yenile(self):
        self._kisileri_kur()                   # TA1'e analist eklendiyse / çıkarıldıysa
        self._sonuclari_goster()
        self.ac_dugme.setVisible(os.path.exists(rapor.rapor_yolu(self.metot, self.ayarlar)))
        self.don_dugme.setVisible(rapor.onceki_var(self.metot))

    def durum(self):
        d = rapor.durum(self.metot, self.ayarlar)
        if d[0] == "uygun" and self.sayfa.degisiklik_var:
            return "eksik", "Kaydedilmemiş değişiklikler raporda yok"
        return d

    def ana_sonuc(self):
        return ("Revizyon", self._son_no) if self._son_no else None
