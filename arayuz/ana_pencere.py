# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# ANA PENCERE
#   solda menü (veri giriş ekranları + Ayarlar)
#   ortada seçili ekran
#   altta kaydetme çubuğu (durum yazısı, Geri al, Kaydet)
# ---------------------------------------------------------------------------
import os

from PySide6.QtWidgets import (QMainWindow, QWidget, QHBoxLayout, QVBoxLayout, QLabel, QPushButton,
                               QStackedWidget, QFrame, QButtonGroup, QMessageBox)

from cekirdek.belge import CalismaBelgesi, alan_tanimlari
from .veri_ekrani import VeriEkrani
from .ayarlar_ekrani import AyarlarEkrani, klasor_ac

SURUM = "2.0.0"


class AnaPencere(QMainWindow):
    def __init__(self, ayarlar):
        super().__init__()
        self.ayarlar = ayarlar
        self.tanimlar = alan_tanimlari()
        self.belgeler = {}           # rol -> CalismaBelgesi
        self.ekranlar = []           # VeriEkrani listesi
        self.menu_dugmeleri = []     # soldaki veri ekranı düğmeleri
        self.degisiklik_var = False
        self.son_kayit = None
        self._ilk_kurulum_bitti = False

        self.setWindowTitle("Egetest Metot Validasyon")
        self.resize(1240, 780)
        self.setMinimumSize(980, 640)

        merkez = QWidget()
        self.setCentralWidget(merkez)
        yatay = QHBoxLayout(merkez)
        yatay.setContentsMargins(0, 0, 0, 0)
        yatay.setSpacing(0)

        # ---------------- sol menü ----------------
        self.kenar = QFrame()
        self.kenar.setObjectName("kenarCubugu")
        self.kenar.setFixedWidth(232)
        self.menu = QVBoxLayout(self.kenar)
        self.menu.setContentsMargins(16, 22, 16, 18)
        self.menu.setSpacing(2)
        m1 = QLabel("Egetest")
        m1.setObjectName("marka")
        m2 = QLabel(self.tanimlar.get("metot", "Metot validasyon"))
        m2.setObjectName("markaAlt")
        m2.setWordWrap(True)
        self.menu.addWidget(m1)
        self.menu.addWidget(m2)
        self.menu.addSpacing(26)
        mb = QLabel("Veri girişi")
        mb.setObjectName("menuBaslik")
        self.menu.addWidget(mb)
        self.menu.addSpacing(4)
        self.menu_grubu = QButtonGroup(self)
        self.menu_grubu.setExclusive(True)
        self.veri_dugmeleri_yeri = self.menu.count()
        self.menu.addStretch(1)
        self.kayit_bilgi = QLabel()
        self.kayit_bilgi.setObjectName("kayitBilgi")
        self.kayit_bilgi.setWordWrap(True)
        self.menu.addWidget(self.kayit_bilgi)
        self.menu.addSpacing(10)
        self.ayar_dugme = QPushButton("Ayarlar")
        self.ayar_dugme.setCheckable(True)
        self.menu_grubu.addButton(self.ayar_dugme)
        self.menu.addWidget(self.ayar_dugme)
        sv = QLabel("Sürüm %s" % SURUM)
        sv.setObjectName("kayitBilgi")
        self.menu.addSpacing(8)
        self.menu.addWidget(sv)
        yatay.addWidget(self.kenar)

        # ---------------- sağ taraf ----------------
        sag = QWidget()
        sag.setObjectName("icerik")
        sl = QVBoxLayout(sag)
        sl.setContentsMargins(0, 0, 0, 0)
        sl.setSpacing(0)
        self.yigin = QStackedWidget()
        sl.addWidget(self.yigin, 1)

        # alt kaydetme çubuğu
        self.alt = QFrame()
        self.alt.setObjectName("altCubuk")
        al = QHBoxLayout(self.alt)
        al.setContentsMargins(36, 12, 36, 12)
        self.durum = QLabel()
        self.durum.setObjectName("durum")
        al.addWidget(self.durum, 1)
        self.klasor_dugme = QPushButton("Klasörü aç")
        self.klasor_dugme.setObjectName("metinDugme")
        self.klasor_dugme.clicked.connect(lambda: klasor_ac(self.ayarlar["kayit_klasoru"]))
        self.klasor_dugme.setVisible(False)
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
        sl.addWidget(self.alt)
        yatay.addWidget(sag, 1)

        # Ayarlar ekranı (her zaman var)
        self.ayarlar_ekrani = AyarlarEkrani(ayarlar)
        self.ayarlar_ekrani.sablon_degisti.connect(self.ekranlari_kur)
        self.ayarlar_ekrani.ayar_degisti.connect(self.ekranlari_kur)
        self.yigin.addWidget(self.ayarlar_ekrani)
        self.ayar_dugme.clicked.connect(lambda: self._goster(self.ayarlar_ekrani))

        self.ekranlari_kur()

    # ------------------------------------------------------------------
    def ekranlari_kur(self):
        """Şablon yüklüyse alan tanımlarından veri ekranlarını oluşturur; değilse yönlendirme ekranı gösterir."""
        if self.degisiklik_var and not self._kaydedilmemis_sor():
            return
        # Şu an Ayarlar mı açık? (eski ekranları silmeden önce bakmalıyız)
        ayarlardaydi = self._ilk_kurulum_bitti and self.yigin.currentWidget() is self.ayarlar_ekrani
        # eski veri ekranlarını ve menü düğmelerini temizle
        for e in self.ekranlar:
            self.yigin.removeWidget(e)
            e.deleteLater()
        for b in self.menu_dugmeleri:
            self.menu_grubu.removeButton(b)
            self.menu.removeWidget(b)
            b.setParent(None)
            b.deleteLater()
        self.menu_dugmeleri = []
        self.ekranlar, self.belgeler = [], {}
        self.degisiklik_var = False

        sekil = "Üzerine yaz" if self.ayarlar["kayit_sekli"] == "uzerine_yaz" else "Her kayıtta yeni kopya"
        self.kayit_bilgi.setText("Kaydetme: %s" % sekil)

        hata = None
        for i, tanim in enumerate(self.tanimlar["ekranlar"]):
            rol = tanim["dosya"]
            try:
                if rol not in self.belgeler:
                    self.belgeler[rol] = CalismaBelgesi(self.ayarlar, rol)
                ekran = VeriEkrani(tanim, self.belgeler[rol])
            except FileNotFoundError:
                ekran = self._sablon_yok_ekrani()
            except Exception as e:  # dosya bozuk/şifre yanlış vb.
                hata = str(e)
                ekran = self._sablon_yok_ekrani(hata)
            if isinstance(ekran, VeriEkrani):
                ekran.degisti.connect(self._degisti)
            self.ekranlar.append(ekran)
            self.yigin.addWidget(ekran)
            d = QPushButton(tanim["baslik"])
            d.setCheckable(True)
            d.clicked.connect(lambda _=False, w=ekran: self._goster(w))
            self.menu_grubu.addButton(d)
            self.menu.insertWidget(self.veri_dugmeleri_yeri + i, d)
            self.menu_dugmeleri.append(d)

        # Ayarlar ekranındayken şablon yüklendiyse orada kal; değilse (ilk açılış dahil) ilk veri ekranını aç
        if self.ekranlar and not ayarlardaydi:
            self._goster(self.ekranlar[0])
        else:
            self._goster(self.ayarlar_ekrani)
        self._ilk_kurulum_bitti = True
        self._durum_yaz()

    def _sablon_yok_ekrani(self, hata=None):
        w = QWidget()
        l = QVBoxLayout(w)
        l.setContentsMargins(36, 90, 36, 30)
        l.setSpacing(10)
        b = QLabel("Önce şablon dosyalarını yükleyin" if not hata else "Şablon açılamadı")
        b.setObjectName("sayfaBaslik")
        a = QLabel("Metot validasyon Excel'ini Ayarlar'dan bir kez yüklemeniz yeterli. "
                   "Uygulama kendi kopyasını saklar, bir daha sormaz." if not hata else hata)
        a.setObjectName("aciklama")
        a.setWordWrap(True)
        a.setMaximumWidth(560)
        d = QPushButton("Ayarlara git")
        d.setObjectName("anaDugme")
        d.setFixedWidth(160)
        d.clicked.connect(lambda: self._goster(self.ayarlar_ekrani))
        l.addWidget(b)
        l.addWidget(a)
        l.addSpacing(10)
        l.addWidget(d)
        l.addStretch(1)
        return w

    def _goster(self, w):
        """Ekranı açar, soldaki menüde ilgili düğmeyi seçili yapar."""
        self.yigin.setCurrentWidget(w)
        if w is self.ayarlar_ekrani:
            self.ayar_dugme.setChecked(True)
        elif w in self.ekranlar:
            self.menu_dugmeleri[self.ekranlar.index(w)].setChecked(True)
        # Kaydet çubuğu sadece veri giriş ekranlarında görünür
        self.alt.setVisible(isinstance(w, VeriEkrani))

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
            rol_belge = self.belgeler.get("mv")
            kaynak = os.path.basename(rol_belge.kaynak) if rol_belge else ""
            ad = kaynak.split("__", 1)[-1]
            self.durum.setText("Açık dosya: %s" % ad if kaynak else "")
            self.durum.setObjectName("durum")
        self.durum.style().unpolish(self.durum)
        self.durum.style().polish(self.durum)
        self.geri_dugme.setEnabled(self.degisiklik_var)
        self.kaydet_dugme.setEnabled(self.degisiklik_var)

    def kaydet(self):
        # Hatalı (sayı olmayan) hücre var mı?
        for e in self.ekranlar:
            if isinstance(e, VeriEkrani) and e.hatali:
                self._goster(e)
                self._durum_yaz("%s ekranında sayı olmayan hücre var; kırmızı hücreleri düzeltin." % e.tanim["baslik"], "hata")
                return
        # Ekranları dosyaya göre grupla: aynı dosyaya giden girişler tek seferde yazılır
        girisler = {}
        for e in self.ekranlar:
            if isinstance(e, VeriEkrani):
                girisler.setdefault(e.tanim["dosya"], {}).update(e.girisler())
        kaydedilen = []
        try:
            for rol, g in girisler.items():
                kaydedilen.append(self.belgeler[rol].kaydet(g))
        except Exception as e:
            self._durum_yaz(str(e), "hata")
            return
        self.degisiklik_var = False
        self.son_kayit = kaydedilen
        self._durum_yaz("Kaydedildi: %s" % ", ".join(os.path.basename(k) for k in kaydedilen), "tamam")
        self.geri_dugme.setEnabled(False)
        self.kaydet_dugme.setEnabled(False)
        self.klasor_dugme.setVisible(True)
        for rol, yol in zip(girisler, kaydedilen):
            if self.ayarlar["kayit_sekli"] == "yeni_kopya":
                # Bir sonraki kayıt yine temiz şablondan başlasın; ekrandaki değerler aynen kalır
                self._belgeyi_yenile(rol, ekrani_yukle=False)
            else:
                self.belgeler[rol].kaynak = yol   # artık çalışma dosyası açık

    def _belgeyi_yenile(self, rol, ekrani_yukle=True):
        """Dosyayı diskten yeniden açar ve o dosyaya bağlı ekranlara verir."""
        self.belgeler[rol] = CalismaBelgesi(self.ayarlar, rol)
        for e in self.ekranlar:
            if isinstance(e, VeriEkrani) and e.tanim["dosya"] == rol:
                e.belge = self.belgeler[rol]
                if ekrani_yukle:
                    e.yukle()          # dosyadaki değerleri tabloya geri getir
                else:
                    e.sonuclari_yenile()

    def geri_al(self):
        """Kaydedilmemiş değişiklikleri atar, dosyadaki son hali geri getirir."""
        for rol in list(self.belgeler):
            self._belgeyi_yenile(rol)
        self.degisiklik_var = False
        self._durum_yaz()

    # ------------------------------------------------------------------
    def _kaydedilmemis_sor(self):
        c = QMessageBox.question(self, "Kaydedilmemiş değişiklikler",
                                 "Kaydedilmemiş değişiklikler var. Kaydedilsin mi?",
                                 QMessageBox.Save | QMessageBox.Discard | QMessageBox.Cancel)
        if c == QMessageBox.Save:
            self.kaydet()
            return not self.degisiklik_var
        return c == QMessageBox.Discard

    def closeEvent(self, e):
        if self.degisiklik_var and not self._kaydedilmemis_sor():
            e.ignore()
            return
        e.accept()
