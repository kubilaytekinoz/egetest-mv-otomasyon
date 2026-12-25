# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# AYARLAR EKRANI  (bütün metotlar için ortak ayarlar)
#   0) Ortak M.V. Excel'i: bir kez yüklenir, bütün yeni metotlar onunla başlar
#   1) Kaydetme şekli: üzerine yaz / her kayıtta yeni kopya
#   2) Kayıt klasörü: her metodun kayıtları burada kendi adını taşıyan alt klasöre gider
# Metotların dosyaları her metodun kendi sayfasındaki "Dosyalar" sekmesinden yüklenir.
# ---------------------------------------------------------------------------
import os
import subprocess
import sys

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (QCheckBox, QGridLayout, QWidget, QVBoxLayout, QHBoxLayout, QLabel, QPushButton, QFileDialog,
                               QRadioButton, QButtonGroup, QScrollArea, QFrame)


from cekirdek.belge import tasinacak_klasorler, klasorleri_tasi
from cekirdek import ortak as o
from cekirdek.metotlar import metotlari_listele
from cekirdek.personel import personel_listesi
from .parcalar import secenek_sor, sor, uyar


def klasor_ac(yol):
    """Windows Gezgini'nde klasörü açar."""
    os.makedirs(yol, exist_ok=True)
    if sys.platform.startswith("win"):
        os.startfile(yol)
    elif sys.platform == "darwin":
        subprocess.Popen(["open", yol])
    else:
        subprocess.Popen(["xdg-open", yol])


class AyarlarEkrani(QWidget):
    ayar_degisti = Signal()
    guncelleme_iste = Signal()
    ortak_degisti = Signal()

    def __init__(self, ayarlar, parent=None):
        super().__init__(parent)
        self.ayarlar = ayarlar

        dis = QVBoxLayout(self)
        dis.setContentsMargins(0, 0, 0, 0)
        kaydir = QScrollArea()
        kaydir.setWidgetResizable(True)
        dis.addWidget(kaydir)
        ic = QWidget()
        ic.setObjectName("kaydirIc")
        kaydir.setWidget(ic)

        kok = QVBoxLayout(ic)
        kok.setContentsMargins(32, 22, 32, 28)
        kok.setSpacing(6)
        dis_kok = kok
        kok.setSizeConstraint(QVBoxLayout.SetMinimumSize)
        b = QLabel("Ayarlar")
        b.setObjectName("sayfaBaslik")
        kok.addWidget(b)
        kok.addSpacing(12)
        kok = self._kart(dis_kok)

        # ---- 1) Kaydetme şekli ----
        kok.addWidget(self._baslik("Kaydetme şekli", "Kaydet'e bastığınızda dosyalar nasıl kaydedilsin?"))
        self.grup = QButtonGroup(self)
        for kod, ad, acik in (
            ("uzerine_yaz", "Çalışma dosyasının üzerine yaz",
             "Kayıt klasöründe tek bir güncel dosya olur. Uygulama açılınca en son girdiğiniz değerler gelir."),
            ("yeni_kopya", "Her kayıtta yeni kopya oluştur",
             "Şablon hep temiz kalır. Her kayıtta tarih ve saat eklenmiş yeni bir dosya oluşur."),
        ):
            rb = QRadioButton(ad)
            rb.setProperty("kod", kod)
            rb.setChecked(ayarlar["kayit_sekli"] == kod)
            self.grup.addButton(rb)
            kok.addWidget(rb)
            a = QLabel(acik)
            a.setObjectName("aciklama")
            a.setWordWrap(True)
            a.setContentsMargins(26, 0, 0, 8)
            kok.addWidget(a)
        self.grup.buttonToggled.connect(self._kayit_sekli)
        dis_kok.addSpacing(10)
        kok = self._kart(dis_kok)

        # ---- 2) Kayıt klasörü ----
        kok.addWidget(self._baslik("Kayıt klasörü",
                                   "Kaydedilen dosyalar buraya yazılır. Her metot kendi adını taşıyan bir alt klasöre kaydedilir."))
        satir = QHBoxLayout()
        self.klasor_etiket = QLabel(ayarlar["kayit_klasoru"])
        self.klasor_etiket.setTextInteractionFlags(Qt.TextSelectableByMouse)
        self.klasor_etiket.setWordWrap(True)
        satir.addWidget(self.klasor_etiket, 1)
        d1 = QPushButton("Değiştir")
        d1.setObjectName("ikinciDugme")
        d1.clicked.connect(self._klasor_sec)
        d2 = QPushButton("Klasörü aç")
        d2.setObjectName("ikinciDugme")
        d2.clicked.connect(lambda: klasor_ac(self.ayarlar["kayit_klasoru"]))
        satir.addWidget(d1)
        satir.addWidget(d2)
        kok.addLayout(satir)
        dis_kok.addSpacing(10)
        kok = self._kart(dis_kok)

        # ---- 3) Güncelleme ----
        kok.addWidget(self._baslik("Güncelleme", "Program her açılışta yeni sürüm olup olmadığına kendisi bakar."))
        satir = QHBoxLayout()
        self.surum_etiket = QLabel()
        self.surum_etiket.setWordWrap(True)
        satir.addWidget(self.surum_etiket, 1)
        self.surum_dugme = QPushButton("Şimdi bak")
        self.surum_dugme.setObjectName("ikinciDugme")
        self.surum_dugme.clicked.connect(self.guncelleme_iste)
        satir.addWidget(self.surum_dugme)
        kok.addLayout(satir)
        dis_kok.addSpacing(10)

        # ---- 4) Ortak çalışma ----
        kok = self._kart(dis_kok)
        kok.addWidget(self._baslik("Ortak çalışma", "Admin görev açar, analist ölçümünü kendi bilgisayarından gönderir. "
                                   "Herkesin görebildiği bir OneDrive klasörü gerekir."))
        self.ortak_ic = QVBoxLayout()
        self.ortak_ic.setSpacing(8)
        kok.addLayout(self.ortak_ic)
        dis_kok.addStretch(1)
        self.ortagi_ciz()

    # ------------------------------------------------------------------
    # Ortak çalışma
    # ------------------------------------------------------------------
    def ortagi_ciz(self):
        while self.ortak_ic.count():
            w = self.ortak_ic.takeAt(0).widget()
            if w is not None:
                w.hide()
                w.deleteLater()
        ic = QWidget()
        k = QVBoxLayout(ic)
        k.setContentsMargins(0, 0, 0, 0)
        k.setSpacing(8)
        self.ortak_ic.addWidget(ic)
        yol = self.ayarlar["ortak_klasor"]
        satir = QHBoxLayout()
        e = QLabel(yol or "Kullanılmıyor.")
        e.setTextInteractionFlags(Qt.TextSelectableByMouse)
        e.setWordWrap(True)
        satir.addWidget(e, 1)

        def dugme(yazi, islem, tur="ikinciDugme"):
            d = QPushButton(yazi)
            d.setObjectName(tur)
            d.clicked.connect(lambda: islem())
            return d
        if not yol:
            satir.addWidget(dugme("OneDrive klasörünü seç", self._ortak_sec))
            k.addLayout(satir)
            return
        satir.addWidget(dugme("Klasörü aç", lambda: klasor_ac(yol)))
        satir.addWidget(dugme("Bağlantıyı kes", self._ortak_kes, "metinDugmeTehlike"))
        k.addLayout(satir)
        ort = o.Ortak(yol)
        kisiler = ort.kisiler()
        if kisiler is None:
            u = QLabel("Klasöre şu an ulaşılamıyor. OneDrive'ın açık olduğuna bakın.")
            u.setObjectName("uyariYazi")
            k.addWidget(u)
            return
        ben = next((x for x in kisiler if x["kisa"] == self.ayarlar["ortak_kisi"]), None)
        satir = QHBoxLayout()
        satir.addWidget(QLabel("Bu bilgisayarı kullanan: %s (%s)" % (ben["ad"], "admin" if ben.get("admin") else "analist") if ben
                               else "Bu bilgisayarı kullanan kişi seçilmedi"), 1)
        satir.addWidget(dugme("Kişiyi değiştir", lambda: self._ortak_kisi(kisiler)))
        k.addLayout(satir)
        a = QCheckBox("Pencereyi kapatınca saatin yanında açık kalsın, bildirimler gelsin")
        a.setChecked(self.ayarlar["arka_plan"])
        a.toggled.connect(self._arka_plan)
        k.addWidget(a)
        if ben and ben.get("admin"):
            e = QLabel("Adminler (görev açar, gelen ölçümü alır)")
            e.setObjectName("alanEtiket")
            k.addSpacing(4)
            k.addWidget(e)
            g = QGridLayout()
            g.setVerticalSpacing(8)
            for i, x in enumerate(kisiler):
                c = QCheckBox(x["ad"])
                c.setChecked(bool(x.get("admin")))
                c.setEnabled(x is not ben)               # admin kendini çıkarıp ortalığı adminsiz bırakmasın
                c.toggled.connect(lambda acik, kisa=x["kisa"]: self._admin_yap(kisa, acik))
                g.addWidget(c, i // 2, i % 2)
            k.addLayout(g)

    def _ortak_sec(self):
        from .gorevler import KisiSecme
        secilen = QFileDialog.getExistingDirectory(self, "Herkesin görebildiği OneDrive klasörünü seçin", os.environ.get("OneDrive", ""))
        if not secilen:
            return
        yol = o.yeri(secilen)
        ort = o.Ortak(yol)
        try:
            if o.kurulu(yol):
                kisiler = ort.kisiler()
                if kisiler is None:
                    uyar(self, "Klasör henüz inmedi", "OneDrive dosyaları indirsin, biraz sonra yeniden deneyin.")
                    return
                kisa = KisiSecme.sor(self, "Siz kimsiniz?", "Bu bilgisayarda görevler bu kişiye göre gösterilir.", kisiler, "Bağlan")
                if not kisa:
                    return
            else:
                personel = personel_listesi(self.ayarlar)
                if not personel:
                    uyar(self, "Önce personeli ekleyin", "Bu klasörde henüz ortak çalışma yok. Siz kuracaksanız önce Personel sayfasından kişileri "
                         "ekleyin. Başkası kurduysa OneDrive'ın klasörü indirmesini bekleyin.")
                    return
                kisa = KisiSecme.sor(self, "Ortak çalışmayı başlat", "Seçtiğiniz klasörün içinde EgetestMV adında yeni bir klasör açılacak. "
                                     "Diğer dosyalara dokunulmaz.\n\nSiz kimsiniz? Admin olarak ekleneceksiniz; sonra başka admin de seçebilirsiniz.",
                                     personel, "Başlat")
                if not kisa:
                    return
                ort.kisileri_yaz([{"ad": p["ad"], "kisa": p["kisa"], "admin": p["kisa"] == kisa} for p in personel])
        except OSError as h:
            uyar(self, "Klasöre yazılamadı", "Klasörü düzenleme izniniz olduğuna bakın.\n\n%s" % (h.strerror or h))
            return
        self.ayarlar.veri.update(ortak_klasor=yol, ortak_kisi=kisa, ortak_gorulen=[])
        self.ayarlar.kaydet()
        self.ortagi_ciz()
        self.ortak_degisti.emit()

    def _ortak_kisi(self, kisiler):
        from .gorevler import KisiSecme
        kisa = KisiSecme.sor(self, "Siz kimsiniz?", "Bu bilgisayarda görevler bu kişiye göre gösterilir.", kisiler, "Değiştir")
        if kisa:
            self.ayarlar.veri.update(ortak_kisi=kisa, ortak_gorulen=[])
            self.ayarlar.kaydet()
            self.ortagi_ciz()
            self.ortak_degisti.emit()

    def _ortak_kes(self):
        if sor(self, "Bağlantıyı kes", "Bu bilgisayarda görevler görünmez olur. OneDrive'daki dosyalar durur, diğer kişiler etkilenmez.",
               "Bağlantıyı kes", tehlike=True):
            self.ayarlar.veri.update(ortak_klasor="", ortak_kisi="", ortak_gorulen=[])
            self.ayarlar.kaydet()
            self.ortagi_ciz()
            self.ortak_degisti.emit()

    def _arka_plan(self, acik):
        self.ayarlar["arka_plan"] = acik

    def _admin_yap(self, kisa, acik):
        ort = o.Ortak(self.ayarlar["ortak_klasor"])
        kisiler = ort.kisiler()
        if kisiler is None:
            return
        for x in kisiler:
            if x["kisa"] == kisa:
                x["admin"] = acik
        try:
            ort.kisileri_yaz(kisiler)
        except OSError as h:
            uyar(self, "Klasöre yazılamadı", str(h.strerror or h))
        self.ortak_degisti.emit()

    def guncelleme_yaz(self, metin, var=False, mesgul=False):
        self.surum_etiket.setText(metin)
        self.surum_dugme.setText("Güncelle" if var else "Şimdi bak")
        self.surum_dugme.setEnabled(not mesgul)

    @staticmethod
    def _kart(dis):
        """Ayar grubu için beyaz kart; içine eklenecek yerleşimi döner."""
        k = QFrame()
        k.setObjectName("kart")
        k.setMaximumWidth(760)
        l = QVBoxLayout(k)
        l.setContentsMargins(20, 16, 20, 18)
        l.setSpacing(6)
        dis.addWidget(k)
        return l

    # ------------------------------------------------------------------
    def _baslik(self, metin, aciklama):
        w = QWidget()
        l = QVBoxLayout(w)
        l.setContentsMargins(0, 0, 0, 8)
        l.setSpacing(2)
        b = QLabel(metin)
        b.setObjectName("bolumBaslik")
        a = QLabel(aciklama)
        a.setObjectName("aciklama")
        a.setWordWrap(True)
        l.addWidget(b)
        l.addWidget(a)
        return w

    def _kayit_sekli(self, dugme, secili):
        if secili:
            self.ayarlar["kayit_sekli"] = dugme.property("kod")
            self.ayar_degisti.emit()

    def _klasor_sec(self):
        k = QFileDialog.getExistingDirectory(self, "Kayıt klasörünü seçin", self.ayarlar["kayit_klasoru"])
        k = os.path.normpath(k) if k else ""
        if k and k != os.path.normpath(self.ayarlar["kayit_klasoru"]):
            # eski kayıtlar da yeni yere gelsin; yoksa program orada dosya bulamaz ve şablondan başlar
            try:
                cift = tasinacak_klasorler(self.ayarlar, [m.ad for m in metotlari_listele()], k)
                if cift:
                    c = secenek_sor(self, "Kayıtlar taşınsın mı?", "Eski klasörde %d metodun kayıtları var. Taşırsanız "
                                    "kaldığınız yerden devam edersiniz. Taşımazsanız program yüklediğiniz ilk Excel'den "
                                    "başlar, eski kayıtlar yerinde durur." % len(cift),
                                    [("Vazgeç", None), ("Taşımadan değiştir", "birak"), ("Taşı", "tasi")])
                    if c is None:
                        return
                    if c == "tasi":
                        klasorleri_tasi(cift)
            except ValueError as h:
                uyar(self, "Klasör değiştirilemedi", str(h))
                return
            self.ayarlar["kayit_klasoru"] = k
            self.klasor_etiket.setText(k)
            self.ayar_degisti.emit()
