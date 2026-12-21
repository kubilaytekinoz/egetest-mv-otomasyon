# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# METOT SAYFASI
# Soldaki listeden bir metot (ör. AKM) seçilince sağda açılan sayfa:
#   üstte metot adı (Yeniden adlandır / Sil)
#   sekmeler: "Dosyalar" + bu metodun veri giriş ekranları (ör. LOQ tayini)
#   altta kaydetme çubuğu (sadece veri ekranlarında görünür)
# ---------------------------------------------------------------------------
import os

from PySide6.QtCore import Signal
from PySide6.QtWidgets import (QWidget, QVBoxLayout, QHBoxLayout, QLabel, QPushButton, QFrame,
                               QStackedWidget, QButtonGroup, QFileDialog, QInputDialog, QLineEdit,
                               QMessageBox)

from cekirdek.belge import CalismaBelgesi
from cekirdek.metotlar import ROL_ADLARI, SifreGerekli
from .veri_ekrani import VeriEkrani, EkranIskeleti
from .form_ekrani import FormEkrani
from .matris_ekrani import MatrisEkrani
from .ayarlar_ekrani import klasor_ac


class DosyalarSekmesi(QWidget):
    """Metodun dosyaları: M.V. Excel'i, KK kartı, Word. Bir kez yüklenir."""
    degisti = Signal()

    ACIKLAMA = {
        "mv": "Zorunlu. Veriler bu dosyaya yazılır.",
        "kk": "İsteğe bağlı.",
        "word": "İsteğe bağlı.",
    }

    def __init__(self, metot, parent=None):
        super().__init__(parent)
        self.metot = metot
        kok = QVBoxLayout(self)
        kok.setContentsMargins(36, 22, 36, 30)
        kok.setSpacing(0)
        a = QLabel("Dosyaları bir kez yükleyin. Uygulama kendi kopyasını saklar ve hep onu kullanır; "
                   "orijinal dosyalarınız değişmez.")
        a.setObjectName("aciklama")
        a.setWordWrap(True)
        kok.addWidget(a)
        kok.addSpacing(14)
        self.satirlar = {}
        for rol in ("mv", "kk", "word"):
            kok.addWidget(self._satir(rol))
        kok.addSpacing(24)
        self.ekran_notu = QLabel()
        self.ekran_notu.setObjectName("aciklama")
        self.ekran_notu.setWordWrap(True)
        kok.addWidget(self.ekran_notu)
        kok.addStretch(1)
        self._ekran_notu_yaz()

    def _ekran_notu_yaz(self):
        if not self.metot.ekranlar:
            self.ekran_notu.setText("Bu metot için henüz veri giriş ekranı tanımlanmadı. "
                                    "Dosyaları yükledikten sonra hangi alanlara veri girileceğini birlikte belirleyeceğiz.")
        else:
            self.ekran_notu.setText("Veri giriş ekranları: %s" % ", ".join(e["baslik"] for e in self.metot.ekranlar))

    def _satir(self, rol):
        w = QFrame()
        w.setObjectName("satir")
        l = QHBoxLayout(w)
        l.setContentsMargins(0, 12, 0, 12)
        sol = QVBoxLayout()
        sol.setSpacing(2)
        ad = QLabel(ROL_ADLARI[rol])
        ad.setObjectName("dosyaAd")
        dosya = QLabel()
        dosya.setWordWrap(True)
        sol.addWidget(ad)
        sol.addWidget(dosya)
        l.addLayout(sol, 1)
        kaldir = QPushButton("Kaldır")
        kaldir.setObjectName("metinDugme")
        kaldir.clicked.connect(lambda _=False, r=rol: self._kaldir(r))
        yukle = QPushButton()
        yukle.setObjectName("ikinciDugme")
        yukle.clicked.connect(lambda _=False, r=rol: self._yukle(r))
        l.addWidget(kaldir)
        l.addSpacing(10)
        l.addWidget(yukle)
        self.satirlar[rol] = (dosya, yukle, kaldir)
        self._satir_guncelle(rol)
        return w

    def _satir_guncelle(self, rol):
        dosya, yukle, kaldir = self.satirlar[rol]
        if self.metot.sablon_yolu(rol):
            b = self.metot.sablon_bilgi(rol)
            dosya.setText("%s   ·   %s tarihinde yüklendi" % (self.metot.gorunen_ad(rol), b.get("yuklenme", "")))
            dosya.setObjectName("aciklama")
            yukle.setText("Değiştir")
            kaldir.setVisible(True)
        else:
            dosya.setText("Yüklenmedi. %s" % self.ACIKLAMA[rol])
            dosya.setObjectName("dosyaYok")
            yukle.setText("Yükle")
            kaldir.setVisible(False)
        dosya.style().unpolish(dosya)
        dosya.style().polish(dosya)

    def _yukle(self, rol):
        filtre = "Word (*.docx)" if rol == "word" else "Excel (*.xlsx *.xlsm)"
        yol, _ = QFileDialog.getOpenFileName(self, "%s – %s seçin" % (self.metot.ad, ROL_ADLARI[rol]), "", filtre)
        if not yol:
            return
        sifre = None
        while True:
            try:
                self.metot.sablon_yukle(rol, yol, sifre)
                break
            except SifreGerekli:
                sifre, tamam = QInputDialog.getText(
                    self, "Şifreli dosya",
                    "%s şifreli. Dosyanın şifresini girin.\nŞifre bu bilgisayarda saklanır, bir daha sorulmaz."
                    % os.path.basename(yol), QLineEdit.Password)
                if not tamam:
                    return
            except Exception as e:  # yanlış dosya vb.
                QMessageBox.warning(self, "Yüklenemedi", str(e))
                return
        self._satir_guncelle(rol)
        self.degisti.emit()

    def _kaldir(self, rol):
        if QMessageBox.question(self, "Dosyayı kaldır",
                                "%s, %s metodundan kaldırılsın mı? Kayıt klasörünüzdeki dosyalar silinmez."
                                % (ROL_ADLARI[rol], self.metot.ad)) != QMessageBox.Yes:
            return
        self.metot.sablon_kaldir(rol)
        self._satir_guncelle(rol)
        self.degisti.emit()


class MetotSayfasi(QWidget):
    adi_degisti = Signal()
    silindi = Signal()
    kategori_degisti = Signal()

    def __init__(self, metot, ayarlar, parent=None):
        super().__init__(parent)
        self.metot = metot
        self.ayarlar = ayarlar
        self.belgeler = {}       # rol -> CalismaBelgesi
        self.veri_ekranlari = []
        self.degisiklik_var = False

        kok = QVBoxLayout(self)
        kok.setContentsMargins(0, 0, 0, 0)
        kok.setSpacing(0)

        # ---- başlık ----
        ust = QWidget()
        ul = QVBoxLayout(ust)
        ul.setContentsMargins(36, 26, 36, 0)
        ul.setSpacing(12)
        bs = QHBoxLayout()
        self.baslik = QLabel(metot.ad)
        self.baslik.setObjectName("sayfaBaslik")
        bs.addWidget(self.baslik, 1)
        ad_d = QPushButton("Yeniden adlandır")
        ad_d.setObjectName("metinDugme")
        ad_d.clicked.connect(self._yeniden_adlandir)
        sil_d = QPushButton("Metodu sil")
        sil_d.setObjectName("metinDugmeTehlike")
        sil_d.clicked.connect(self._sil)
        bs.addWidget(ad_d)
        bs.addSpacing(18)
        bs.addWidget(sil_d)
        ul.addLayout(bs)
        ks = QHBoxLayout()
        ks.setSpacing(8)
        self.kategori_etiket = QLabel()
        self.kategori_etiket.setObjectName("aciklama")
        ks.addWidget(self.kategori_etiket)
        kd = QPushButton("Değiştir")
        kd.setObjectName("metinDugme")
        kd.clicked.connect(self._kategori_degistir)
        ks.addWidget(kd)
        ks.addStretch(1)
        ul.addLayout(ks)
        self._kategori_yaz()
        # sekme çubuğu
        self.sekme_satiri = QHBoxLayout()
        self.sekme_satiri.setSpacing(4)
        self.sekme_grubu = QButtonGroup(self)
        ul.addLayout(self.sekme_satiri)
        kok.addWidget(ust)
        cizgi = QFrame()
        cizgi.setObjectName("ayirici")
        kok.addWidget(cizgi)

        self.yigin = QStackedWidget()
        kok.addWidget(self.yigin, 1)

        # ---- alt kaydetme çubuğu ----
        self.alt = QFrame()
        self.alt.setObjectName("altCubuk")
        al = QHBoxLayout(self.alt)
        al.setContentsMargins(36, 12, 36, 12)
        self.durum = QLabel()
        self.durum.setObjectName("durum")
        al.addWidget(self.durum, 1)
        self.klasor_dugme = QPushButton("Klasörü aç")
        self.klasor_dugme.setObjectName("metinDugme")
        self.klasor_dugme.setVisible(False)
        self.klasor_dugme.clicked.connect(self._klasor_ac)
        al.addWidget(self.klasor_dugme)
        al.addSpacing(16)
        self.geri_dugme = QPushButton("Değişiklikleri geri al")
        self.geri_dugme.setObjectName("ikinciDugme")
        self.geri_dugme.clicked.connect(self.geri_al)
        al.addWidget(self.geri_dugme)
        self.kaydet_dugme = QPushButton("Kaydet")
        self.kaydet_dugme.setObjectName("anaDugme")
        self.kaydet_dugme.setShortcut("Ctrl+S")
        self.kaydet_dugme.clicked.connect(self.kaydet)
        al.addWidget(self.kaydet_dugme)
        kok.addWidget(self.alt)

        self.dosyalar = DosyalarSekmesi(metot)
        self.dosyalar.degisti.connect(self.ekranlari_kur)
        self.ekranlari_kur(ilk=True)

    # ------------------------------------------------------------------
    def _sekme(self, ad, w):
        d = QPushButton(ad)
        d.setObjectName("sekme")
        d.setCheckable(True)
        d.clicked.connect(lambda _=False, x=w: self._goster(x))
        self.sekme_grubu.addButton(d)
        self.sekme_satiri.addWidget(d)
        self.yigin.addWidget(w)
        w.setProperty("sekme_dugmesi", d)
        return d

    def ekranlari_kur(self, ilk=False):
        """Sekmeleri (Dosyalar + veri ekranları) baştan kurar. Dosya yüklenince/kaldırılınca çağrılır."""
        if self.degisiklik_var and not self.kaydedilmemis_sor():
            return
        dosyalardaydi = not ilk and self.yigin.currentWidget() is self.dosyalar
        self.metot.yenile()
        for rol in self.dosyalar.satirlar:            # Dosyalar sekmesindeki satırlar da güncel olsun
            self.dosyalar._satir_guncelle(rol)
        self.dosyalar._ekran_notu_yaz()
        # temizle
        for b in list(self.sekme_grubu.buttons()):
            self.sekme_grubu.removeButton(b)
        while self.sekme_satiri.count():          # sekme düğmeleri ve boşluk dahil her şeyi sil
            dugme = self.sekme_satiri.takeAt(0).widget()
            if dugme is not None:
                dugme.setParent(None)
                dugme.deleteLater()
        while self.yigin.count():
            w = self.yigin.widget(0)
            self.yigin.removeWidget(w)
            if w is not self.dosyalar:
                w.deleteLater()
        self.veri_ekranlari, self.belgeler = [], {}
        self.degisiklik_var = False

        # veri ekranları
        for tanim in self.metot.ekranlar:
            rol = tanim["dosya"]
            try:
                if rol not in self.belgeler:
                    self.belgeler[rol] = CalismaBelgesi(self.metot, self.ayarlar, rol)
                sinif = {"form": FormEkrani, "matris": MatrisEkrani}.get(tanim.get("tur"), VeriEkrani)
                w = sinif(tanim, self.belgeler[rol])
                w.degisti.connect(self._degisti)
                self.veri_ekranlari.append(w)
            except FileNotFoundError:
                w = self._bilgi_ekrani("%s yüklenmedi" % self._rol_adi(rol),
                                       "Bu ekranı kullanmak için önce Dosyalar sekmesinden %s yükleyin."
                                       % self._rol_adi(rol).lower())
            except Exception as e:  # dosya bozuk, şifre yanlış vb.
                w = self._bilgi_ekrani("Dosya açılamadı", str(e))
            self._sekme(tanim["baslik"], w)
        self._sekme("Dosyalar", self.dosyalar)
        self.sekme_satiri.addStretch(1)

        # hangi sekme açılsın: dosya yüklerken Dosyalar'da kal, değilse ilk veri ekranı
        if self.veri_ekranlari and not dosyalardaydi:
            self._goster(self.veri_ekranlari[0])
        else:
            self._goster(self.dosyalar)
        self._durum_yaz()

    def _rol_adi(self, rol):
        return ROL_ADLARI.get(rol, rol)

    def _bilgi_ekrani(self, baslik, metin):
        w = QWidget()
        l = QVBoxLayout(w)
        l.setContentsMargins(36, 60, 36, 30)
        b = QLabel(baslik)
        b.setObjectName("bolumBaslik")
        a = QLabel(metin)
        a.setObjectName("aciklama")
        a.setWordWrap(True)
        a.setMaximumWidth(560)
        d = QPushButton("Dosyalar sekmesine git")
        d.setObjectName("ikinciDugme")
        d.setFixedWidth(200)
        d.clicked.connect(lambda: self._goster(self.dosyalar))
        l.addWidget(b)
        l.addWidget(a)
        l.addSpacing(12)
        l.addWidget(d)
        l.addStretch(1)
        return w

    def _goster(self, w):
        self.yigin.setCurrentWidget(w)
        d = w.property("sekme_dugmesi")
        if d:
            d.setChecked(True)
        self.alt.setVisible(isinstance(w, EkranIskeleti))
        if isinstance(w, EkranIskeleti):
            w.sonuclari_yenile()   # başka sekmede değişen değerler bu ekranın sonuçlarına da yansısın

    # ------------------------------------------------------------------
    def _degisti(self):
        self.degisiklik_var = True
        self._durum_yaz()

    def _durum_yaz(self, mesaj=None, tur=None):
        if mesaj:
            self.durum.setText(mesaj)
            self.durum.setObjectName({"hata": "durumHata", "tamam": "durumTamam"}.get(tur, "durum"))
        elif self.degisiklik_var:
            self.durum.setText("Kaydedilmemiş değişiklikler var")
            self.durum.setObjectName("durumDegisti")
        else:
            b = self.belgeler.get("mv")
            self.durum.setText("Açık dosya: %s" % os.path.basename(b.kaynak).split("__", 1)[-1] if b else "")
            self.durum.setObjectName("durum")
        self.durum.style().unpolish(self.durum)
        self.durum.style().polish(self.durum)
        self.geri_dugme.setEnabled(self.degisiklik_var)
        self.kaydet_dugme.setEnabled(self.degisiklik_var)

    def kaydet(self):
        for e in self.veri_ekranlari:
            if e.hatali:
                self._goster(e)
                self._durum_yaz("%s ekranında sayı olmayan hücre var; kırmızı hücreleri düzeltin."
                                % e.tanim["baslik"], "hata")
                return
        for e in self.veri_ekranlari:
            engel = getattr(e, "kaydetme_engeli", lambda: None)()
            if engel:
                self._goster(e)
                self._durum_yaz("%s: kaydedilemedi. Ekrandaki uyarıya bakın." % e.tanim["baslik"], "hata")
                return
        # aynı dosyaya giden girişler tek seferde yazılır
        girisler = {}
        for e in self.veri_ekranlari:
            girisler.setdefault(e.tanim["dosya"], {}).update(e.girisler())
        kaydedilen = []
        try:
            for rol, g in girisler.items():
                kaydedilen.append(self.belgeler[rol].kaydet(g))
        except Exception as e:
            self._durum_yaz(str(e), "hata")
            return
        self.degisiklik_var = False
        self._son_klasor = os.path.dirname(kaydedilen[0]) if kaydedilen else None
        # rastgele seçilen satırları (LOQ teyit) hatırla; açılışta aynı satırlar gösterilsin
        secimler = {e.tanim.get("id"): e.secilenler for e in self.veri_ekranlari if e.secim and e.secilenler}
        if secimler:
            self.metot.veri.setdefault("secimler", {}).update(secimler)
            self.metot.kaydet()
        self._durum_yaz("Kaydedildi: %s" % ", ".join(os.path.basename(k) for k in kaydedilen), "tamam")
        self.geri_dugme.setEnabled(False)
        self.kaydet_dugme.setEnabled(False)
        self.klasor_dugme.setVisible(True)
        for rol, yol in zip(girisler, kaydedilen):
            if self.ayarlar["kayit_sekli"] == "yeni_kopya":
                # bir sonraki kayıt yine temiz şablondan başlasın; ekrandaki değerler aynen kalır
                self._belgeyi_yenile(rol, ekrani_yukle=False)
            else:
                self.belgeler[rol].kaynak = yol   # artık çalışma dosyası açık

    def _klasor_ac(self):
        k = getattr(self, "_son_klasor", None)
        klasor_ac(k or self.ayarlar["kayit_klasoru"])

    def _belgeyi_yenile(self, rol, ekrani_yukle=True):
        self.belgeler[rol] = CalismaBelgesi(self.metot, self.ayarlar, rol)
        for e in self.veri_ekranlari:
            if e.tanim["dosya"] == rol:
                e.belge = self.belgeler[rol]
                if ekrani_yukle:
                    e.yukle()
                else:
                    e.sonuclari_yenile()

    def geri_al(self):
        """Kaydedilmemiş değişiklikleri atar, dosyadaki son hali geri getirir."""
        for rol in list(self.belgeler):
            self._belgeyi_yenile(rol)
        self.degisiklik_var = False
        self._durum_yaz()

    def kaydedilmemis_sor(self):
        """Kaydedilmemiş değişiklik varsa sorar. Devam edilebilirse True döner."""
        if not self.degisiklik_var:
            return True
        c = QMessageBox.question(self, "Kaydedilmemiş değişiklikler",
                                 "%s için kaydedilmemiş değişiklikler var. Kaydedilsin mi?" % self.metot.ad,
                                 QMessageBox.Save | QMessageBox.Discard | QMessageBox.Cancel)
        if c == QMessageBox.Save:
            self.kaydet()
            return not self.degisiklik_var
        if c == QMessageBox.Discard:
            self.degisiklik_var = False
            return True
        return False

    # ------------------------------------------------------------------
    def _yeniden_adlandir(self):
        ad, tamam = QInputDialog.getText(self, "Yeniden adlandır", "Metodun yeni adı:", text=self.metot.ad)
        if tamam and ad.strip():
            self.metot.yeniden_adlandir(ad)
            self.baslik.setText(self.metot.ad)
            self.adi_degisti.emit()

    def _kategori_yaz(self):
        self.kategori_etiket.setText("Kategori: %s" % self.metot.kategori)

    def _kategori_degistir(self):
        from cekirdek.metotlar import kategorileri_listele
        liste = kategorileri_listele()
        mevcut = liste.index(self.metot.kategori) if self.metot.kategori in liste else 0
        kat, tamam = QInputDialog.getItem(self, "Kategori", "Kategori seçin ya da yeni bir ad yazın:",
                                          liste, mevcut, True)
        if tamam and kat.strip():
            self.metot.kategori_degistir(kat)
            self._kategori_yaz()
            self.kategori_degisti.emit()

    def _sil(self):
        if QMessageBox.question(
                self, "Metodu sil",
                "%s silinsin mi?\nUygulamadaki kopyaları ve ayarları silinir. "
                "Kayıt klasörünüzdeki dosyalar ve orijinal dosyalarınız silinmez." % self.metot.ad
        ) != QMessageBox.Yes:
            return
        self.degisiklik_var = False
        self.silindi.emit()
