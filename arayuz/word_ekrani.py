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
from motor.word_rapor import crm_yerleri, revizyonlar, sonraki_revizyon
from .parcalar import uyar, sor
from .veri_ekrani import EkranIskeleti

ONERI_SONU = "personeline ait metot verifikasyon çalışmaları eklenmiştir."
CIKAN_SONU = "personeline ait çalışma verileri çıkarılmıştır."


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
        self.ayni_not = self._not("Yeni satır eklenmez; açıklama kutusunu değiştirirseniz tablodaki yazı da değişir.", 26)
        self.fark_not = self._not("")
        k.addWidget(self.fark_not)
        k.addSpacing(6)
        self.yeni_not = self._not("Revizyon tablosuna satır eklenir, sayfa üstündeki revizyon no ve tarih değişir.", 26)
        for r, n in ((self.ayni, self.ayni_not), (self.yeni, self.yeni_not)):
            r.setCursor(Qt.PointingHandCursor)
            k.addWidget(r)
            k.addWidget(n)
            k.addSpacing(6)
        self.ayni_form = QWidget()
        a = QVBoxLayout(self.ayni_form)
        a.setContentsMargins(26, 6, 0, 0)
        a.setSpacing(6)
        self.ayni_etiket = QLabel("Yapılan revizyon ve nedeni")
        self.ayni_etiket.setObjectName("alanEtiket")
        self.ayni_neden = QPlainTextEdit()
        self.ayni_neden.setFixedHeight(84)
        self.ayni_neden.setTabChangesFocus(True)
        a.addWidget(self.ayni_etiket)
        a.addWidget(self.ayni_neden)
        a.addWidget(self._not("Her satır ayrı madde olur."))
        k.addWidget(self.ayni_form)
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

        # ---- CRM ----
        self.crm_kart, k = self._kart("CRM (referans malzeme)")
        g = QGridLayout()
        g.setHorizontalSpacing(16)
        g.setVerticalSpacing(6)
        self.marka, self.lot = QLineEdit(), QLineEdit()
        for i, (ad, x) in enumerate((("Marka", self.marka), ("Lot numarası", self.lot))):
            e = QLabel(ad)
            e.setObjectName("alanEtiket")
            g.addWidget(e, 0, i)
            g.addWidget(x, 1, i)
            g.setColumnStretch(i, 1)
        k.addLayout(g)
        k.addSpacing(4)
        self.crm_not = self._not("")
        k.addWidget(self.crm_not)
        self.ekle(self.crm_kart)
        self.crm_ara = QWidget()
        self.crm_ara.setFixedHeight(11)
        self.ekle(self.crm_ara)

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
            self._wd, self._crm = wd, [(m, l) for _p, m, l in crm_yerleri(wd)]
            self._son_aciklama, son_sayfa = (r[-1][3], r[-1][1]) if r else ("", "")
        except Exception as h:
            self._oku_hatasi, self._son_no, sonraki = str(h), None, "00"
            self._wd, self._crm, self._son_aciklama, son_sayfa = None, [], "", ""
        self.ayni_neden.setPlainText(self._son_aciklama)
        self.sayfa_no.setPlaceholderText("ör. %s" % (son_sayfa or "06-17"))
        self.crm_kart.setVisible(bool(self._crm))
        self.crm_ara.setVisible(bool(self._crm))
        if self._crm:
            self.marka.setText(self._crm[0][0])
            self.lot.setText(self._crm[0][1])
            self.crm_not.setText("Raporda %d yerde geçiyor; değiştirirseniz hepsine yazılır." % len(self._crm) if len(set(self._crm)) == 1 else
                                 "Raporda farklı yazılmış: %s. Değiştirirseniz hepsine aynısı yazılır." % ", ".join(sorted({"%s %s" % x for x in self._crm})))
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
            from motor.word_tablo import ExcelGorunum, sadece_sayfalar
            m = rapor.modul(self.metot)
            return m.varsayilan_isaret(ExcelGorunum(sadece_sayfalar(self.belge.paket, m.ISARET_SAYFALARI)))
        except Exception:
            return set(), False

    def _farki_yaz(self, an):
        """Son revizyondan sonra eklenen / çıkan analistler: hem kullanıcıya söylenir hem revizyon nedeni önerisinde kullanılır"""
        try:
            self._eklenen, self._cikan = rapor.kisi_farki(self.metot, self.ayarlar, self._wd, an) if self._wd is not None else ([], [])
        except Exception:
            self._eklenen, self._cikan = [], []
        m = [", ".join(ad_bul(self.ayarlar, k) or k for k in self._eklenen) + " eklendi"] if self._eklenen else []
        m += [", ".join(self._cikan) + " çıkarıldı"] if self._cikan else []
        self.fark_not.setText("Rev. %s'dan bu yana %s. Yeni revizyon eklemek isterseniz nedeni hazır gelir." % (self._son_no, ", ".join(m)) if m else "")
        self.fark_not.setVisible(bool(m))

    def _kisileri_kur(self):
        an = self._analistler()
        if an != getattr(self, "_fark_an", None):
            self._fark_an = an
            self._farki_yaz(an)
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
        self.ayni_form.setVisible(self._revizyon_var and not self.yeni.isChecked())
        # yeni revizyonda eski revizyonun kişileri seçili gelmesin; vazgeçilirse seçimler geri gelir
        if self.yeni.isChecked():
            self._onceki_secim = {k for k, x in self.kutular.items() if x.isChecked()}
            for k, x in self.kutular.items():
                x.setChecked(k in self._eklenen)          # son revizyondan sonra eklenenler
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
        satir += ["%s %s" % (ad, CIKAN_SONU) for ad in self._cikan]
        self._oneri = "\n".join(satir)
        self.neden.setPlainText(self._oneri)

    # ---- hazırlama ---------------------------------------------------------
    @staticmethod
    def _maddeler(kutu):
        return [s.strip(" •-\t") for s in kutu.toPlainText().splitlines() if s.strip(" •-\t")]

    def _revizyon(self):
        """Yeni revizyon bilgisi, None (seçilmedi) ya da ValueError (eksik)"""
        if not self.yeni.isChecked():
            return None
        no = self.no.text().strip()
        neden = self._maddeler(self.neden)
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
        ek, crm = {}, (self.marka.text().strip(), self.lot.text().strip())
        if self._crm and crm != self._crm[0]:
            if not all(crm) or set("()") & set("".join(crm)):
                uyar(self, "Eksik bilgi", "CRM markasını ve lot numarasını yazın; parantez kullanmayın.")
                return
            ek["crm"] = crm
        aciklama = self._maddeler(self.ayni_neden)
        if not rev and self._son_no and aciklama and "\n".join(aciklama) != self._son_aciklama:
            ek["aciklama"] = (self._son_no, aciklama)
        secili = {k for k, x in self.kutular.items() if x.isChecked()}
        QApplication.setOverrideCursor(Qt.WaitCursor)
        hata = None
        try:
            mv, kk = self.sayfa.excel_icerikleri()
            _yol, self._son_ozet = rapor.hazirla(self.metot, self.ayarlar, mv, kk, secili - {"*orn"}, "*orn" in secili, rev,
                                                 bool(rev) and self.eski.isChecked(), ek)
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
        self._fark_an = None               # yeni revizyondan sonra fark sıfırlanır
        self.yukle()
        self.sayfa._durumlari_yenile()

    def _ozeti_yaz(self, rev):
        while self.ozet_yeri.count():
            x = self.ozet_yeri.takeAt(0).widget()
            x.hide()
            x.deleteLater()
        s, satir = self._son_ozet, []
        n = len([t for t in s["tablolar"] if not t.endswith("grafik")])
        satir.append(("tamam", "%d tablo ve grafikler Excel'deki değerlerle yazıldı." % n))
        if rev:
            satir.append(("tamam", "Rev. %s eklendi, sayfa üstündeki revizyon no ve tarih değişti." % rev["no"]))
        for ad, eski, yeni in s["degisen"]:
            satir.append(("tamam", "%s %s iken %s yapıldı." % (ad, eski, yeni)))
        satir += [("tamam", x) for x in s.get("notlar", [])]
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
        self._son_ozet = self._fark_an = None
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
