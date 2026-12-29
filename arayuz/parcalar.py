# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# ORTAK PARÇALAR
#   ikon(...)        : çizgi ikonlar (SVG); yazı tipine bağlı olmadığı için her bilgisayarda aynı görünür
#   durum_ikonu(...) : adımın durumu (tamam / eksik / uygun değil / boş)
#   sor, uyar, metin_iste, listeden_iste : Türkçe düğmeli pencereler
#                      (Qt'nin hazır pencerelerinde düğmeler İngilizce çıkıyor: Yes / No / Discard)
# ---------------------------------------------------------------------------
import os

from PySide6.QtCore import Qt, QByteArray, QRectF
from PySide6.QtGui import QIcon, QPixmap, QPainter, QFontDatabase
from PySide6.QtSvg import QSvgRenderer
from PySide6.QtWidgets import (QWidget, QDialog, QVBoxLayout, QHBoxLayout, QLabel, QPushButton, QLineEdit,
                               QComboBox)

from cekirdek.ayarlar import program_klasoru
from .stil import RENK

_CIZIM = {
    "sol": '<path d="M9.8 3.8 5.6 8l4.2 4.2"/>',
    "carpi": '<path d="M4.4 4.4l7.2 7.2M11.6 4.4l-7.2 7.2"/>',
    "sag": '<path d="M6.2 3.8 10.4 8l-4.2 4.2"/>',
    "asagi": '<path d="M3.8 6.2 8 10.4l4.2-4.2"/>',
    "arti": '<path d="M8 3.2v9.6M3.2 8h9.6"/>',
    "indir": '<path d="M8 2.6v7.4M4.8 7L8 10.2 11.2 7M3 13.2h10"/>',
    "nokta3": '<g fill="{r}" stroke="none"><circle cx="3.4" cy="8" r="1.35"/><circle cx="8" cy="8" r="1.35"/>'
              '<circle cx="12.6" cy="8" r="1.35"/></g>',
    "kisi": '<circle cx="8" cy="5.4" r="2.6"/><path d="M2.9 13.4c.6-2.7 2.6-4 5.1-4s4.5 1.3 5.1 4"/>',
    "ayar": '<path d="M2.5 4.6h6M12 4.6h1.5M2.5 11.4H4M7.5 11.4h6"/><circle cx="10.2" cy="4.6" r="1.7"/>'
            '<circle cx="5.8" cy="11.4" r="1.7"/>',
    "cikis": '<path d="M9.6 2.8H3.4v10.4h6.2"/><path d="M6.8 8h6.6M11 5.4 13.6 8 11 10.6"/>',
    "gorev": '<rect x="2.6" y="2.6" width="10.8" height="10.8" rx="1.8"/><path d="M5.4 8.2 7.2 10l3.4-3.8"/>',
    "esit": '<path d="M13 6.6A5.2 5.2 0 0 0 3.6 5M3 9.4A5.2 5.2 0 0 0 12.4 11"/><path d="M3.4 2.4V5h2.6M12.6 13.6V11H10"/>',
    "dosya": '<path d="M4 2.2h5l3.2 3.2v8.4H4z"/><path d="M8.8 2.4v3.2H12"/>',
    "liste": '<path d="M5.8 4h7.4M5.8 8h7.4M5.8 12h7.4"/><path d="M2.8 4h.01M2.8 8h.01M2.8 12h.01" stroke-width="2"/>',
    "klasor": '<path d="M2 12.6V3.8h4.2l1.4 1.7H14v7.1z"/>',
    "yapistir": '<rect x="3.2" y="3" width="9.6" height="10.8" rx="1.2"/><path d="M6 3V1.9h4V3M5.8 7h4.4M5.8 10h4.4"/>',
}
# durum ikonları: şekil de renk de farklı (renk ayırt edemeyen biri de anlasın)
_DURUM = {
    "uygun": '<circle cx="8" cy="8" r="7" fill="{uygun}"/><path d="M4.8 8.2 7 10.4l4.2-4.6" stroke="#fff" stroke-width="1.7"/>',
    "degil": '<circle cx="8" cy="8" r="7" fill="{hata}"/><path d="M5.6 5.6l4.8 4.8M10.4 5.6l-4.8 4.8" stroke="#fff" stroke-width="1.7"/>',
    "eksik": '<circle cx="8" cy="8" r="6.2" stroke="{uyari}" stroke-width="1.6"/><path d="M8 3.8a4.2 4.2 0 0 1 0 8.4z" fill="{uyari}"/>',
    "bos": '<circle cx="8" cy="8" r="6.2" stroke="#9DB0AA" stroke-width="1.5"/>',
}
_onbellek = {}


def _ciz(govde, boy, kalinlik=1.5, renk="#000"):
    svg = ('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 16 16" fill="none" stroke="%s" '
           'stroke-width="%s" stroke-linecap="round" stroke-linejoin="round">%s</svg>' % (renk, kalinlik, govde))
    r = QSvgRenderer(QByteArray(svg.encode("utf-8")))
    ic = QIcon()
    for oran in (1, 2, 3):       # %100 / %150 / %200 ekran ölçeklerinde de net dursun
        pm = QPixmap(boy * oran, boy * oran)
        pm.fill(Qt.transparent)
        p = QPainter(pm)
        r.render(p, QRectF(0, 0, boy * oran, boy * oran))
        p.end()
        pm.setDevicePixelRatio(oran)
        ic.addPixmap(pm)
    return ic


def ikon(ad, renk=None, boy=16):
    renk = renk or RENK["ikincil"]
    k = (ad, renk, boy)
    if k not in _onbellek:
        _onbellek[k] = _ciz(_CIZIM[ad].replace("{r}", renk), boy, renk=renk)
    return _onbellek[k]


def durum_ikonu(durum, boy=16):
    """durum: 'uygun' (tamam) | 'degil' (sınır dışı / hatalı) | 'eksik' | 'bos'"""
    k = ("durum", durum, boy)
    if k not in _onbellek:
        _onbellek[k] = _ciz(_DURUM[durum].format(**RENK), boy, renk="none")
    return _onbellek[k]


def fontlari_yukle():
    """Programla gelen yazı tipini (IBM Plex Sans) yükler; her bilgisayarda aynı görünüm için."""
    k = os.path.join(program_klasoru(), "varlik", "fontlar")
    for f in sorted(os.listdir(k)) if os.path.isdir(k) else []:
        if f.lower().endswith(".ttf"):
            QFontDatabase.addApplicationFont(os.path.join(k, f))


def stil_yenile(w, **ozellikler):
    """Özelliği (ör. durum='uygun') değiştirir ve görünümü yeniler."""
    ad = ozellikler.pop("ad", None)
    if ad is not None:
        w.setObjectName(ad)
    for a, d in ozellikler.items():
        w.setProperty(a, d)
    w.style().unpolish(w)
    w.style().polish(w)


# ---------------------------------------------------------------------------
# Türkçe pencereler
# ---------------------------------------------------------------------------
class _Pencere(QDialog):
    def __init__(self, ust, baslik, metin):
        super().__init__(ust)
        self.setWindowTitle(baslik)
        self.setMinimumWidth(420)
        self.secilen = None
        self.kok = QVBoxLayout(self)
        self.kok.setContentsMargins(24, 22, 24, 20)
        self.kok.setSpacing(8)
        b = QLabel(baslik)
        b.setObjectName("bolumBaslik")
        self.kok.addWidget(b)
        if metin:
            m = QLabel(metin)
            m.setObjectName("aciklama")
            m.setWordWrap(True)
            self.kok.addWidget(m)
        self.kok.addSpacing(10)

    def dugmeler(self, liste):
        """liste: [(yazı, dönecek değer, düğme türü)] — en sağdaki ana düğme"""
        s = QHBoxLayout()
        s.setSpacing(8)
        s.addStretch(1)
        for yazi, deger, tur in liste:
            d = QPushButton(yazi)
            d.setObjectName(tur)
            d.setCursor(Qt.PointingHandCursor)
            d.clicked.connect(lambda _=False, x=deger: self._sec(x))
            s.addWidget(d)
        d.setDefault(True)
        self.kok.addSpacing(6)
        self.kok.addLayout(s)
        return d

    def _sec(self, x):
        self.secilen = x
        self.accept()


def sor(ust, baslik, metin, onay, tehlike=False):
    """Onay sorusu. onay: yapılacak işin adı ('Sil', 'Çıkar'); True/False döner."""
    p = _Pencere(ust, baslik, metin)
    p.dugmeler([("Vazgeç", False, "ikinciDugme"), (onay, True, "tehlikeDugme" if tehlike else "anaDugme")])
    p.exec()
    return bool(p.secilen)


def kaydetme_sorusu(ust, metin):
    """'kaydet' | 'atla' | None (vazgeçildi)"""
    p = _Pencere(ust, "Kaydedilmemiş değişiklikler", metin)
    p.dugmeler([("Vazgeç", None, "ikinciDugme"), ("Kaydetmeden devam et", "atla", "ikinciDugme"),
                ("Kaydet", "kaydet", "anaDugme")])
    p.exec()
    return p.secilen


def secenek_sor(ust, baslik, metin, secenekler):
    """secenekler: [(yazı, dönecek değer)], sonuncusu ana düğme. Pencere kapatılırsa None."""
    p = _Pencere(ust, baslik, metin)
    son = len(secenekler) - 1
    p.dugmeler([(y, d, "anaDugme" if i == son else "ikinciDugme") for i, (y, d) in enumerate(secenekler)])
    p.exec()
    return p.secilen


def uyar(ust, baslik, metin):
    p = _Pencere(ust, baslik, metin)
    p.dugmeler([("Tamam", True, "anaDugme")])
    p.exec()


def metin_iste(ust, baslik, metin, deger="", gizli=False, onay="Tamam"):
    """Tek satır yazı ister; vazgeçilirse None."""
    p = _Pencere(ust, baslik, metin)
    k = QLineEdit(deger)
    k.selectAll()
    if gizli:
        k.setEchoMode(QLineEdit.Password)
    p.kok.addWidget(k)
    p.dugmeler([("Vazgeç", None, "ikinciDugme"), (onay, True, "anaDugme")])
    k.setFocus()
    p.exec()
    return k.text() if p.secilen else None


def tarih_iste(ust, baslik, metin, tarih, sifirla=None):
    """Tarih seçtirir. Döner: date | "sifirla" | None (vazgeçildi). sifirla: varsa ortadaki düğmenin yazısı"""
    import datetime as dt
    from PySide6.QtCore import QDate
    from PySide6.QtWidgets import QDateEdit
    p = _Pencere(ust, baslik, metin)
    k = QDateEdit(QDate(tarih.year, tarih.month, tarih.day))
    k.setCalendarPopup(True)
    k.setDisplayFormat("dd.MM.yyyy")
    p.kok.addWidget(k)
    p.dugmeler([("Vazgeç", None, "ikinciDugme")] + ([(sifirla, "sifirla", "ikinciDugme")] if sifirla else []) + [("Tamam", True, "anaDugme")])
    p.exec()
    if p.secilen is not True:
        return p.secilen
    q = k.date()
    return dt.date(q.year(), q.month(), q.day())


def derisim_kutulari(degerler):
    """Üç derişim için yan yana sayı kutuları. Döner: (widget, [QLineEdit])"""
    w = QWidget()
    s = QHBoxLayout(w)
    s.setContentsMargins(0, 0, 0, 0)
    s.setSpacing(8)
    kutular = []
    for v in degerler:
        k = QLineEdit(("%.6f" % v).rstrip("0").rstrip(".").replace(".", ","))
        k.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        s.addWidget(k, 1)
        kutular.append(k)
    b = QLabel("mg/L")
    b.setObjectName("aciklama")
    s.addWidget(b)
    return w, kutular


def derisimleri_oku(kutular):
    """[sayı, sayı, sayı]; eksik, hatalı ya da küçükten büyüğe sıralı değilse None."""
    from .veri_ekrani import sayi_oku
    try:
        d = [sayi_oku(k.text()) for k in kutular]
    except ValueError:
        return None
    if any(x is None or x < 0.000001 for x in d) or not d[0] < d[1] < d[2]:
        return None
    return d


def derisim_iste(ust, baslik, metin, degerler, onay):
    p = _Pencere(ust, baslik, metin)
    w, kutular = derisim_kutulari(degerler)
    p.kok.addWidget(w)
    u = QLabel("Üç derişimi küçükten büyüğe yazın.")
    u.setObjectName("ipucu")
    p.kok.addWidget(u)
    tamam = p.dugmeler([("Vazgeç", None, "ikinciDugme"), (onay, True, "anaDugme")])
    for k in kutular:
        k.textChanged.connect(lambda _t: tamam.setEnabled(derisimleri_oku(kutular) is not None))
    kutular[0].setFocus()
    kutular[0].selectAll()
    p.exec()
    return derisimleri_oku(kutular) if p.secilen else None


def listeden_iste(ust, baslik, metin, liste, secili=""):
    """Listeden seçtirir ya da yeni ad yazdırır; vazgeçilirse None."""
    p = _Pencere(ust, baslik, metin)
    k = QComboBox()
    k.setEditable(True)
    k.addItems(liste)
    k.setCurrentText(secili)
    p.kok.addWidget(k)
    p.dugmeler([("Vazgeç", None, "ikinciDugme"), ("Değiştir", True, "anaDugme")])
    p.exec()
    return k.currentText() if p.secilen else None


def dosya_sec(ust, rol, baslangic=""):
    """Metodun dosyasını seçtirir, şifreliyse şifresini sorar. Döner: (yol, şifre) ya da None (vazgeçildi)"""
    import os
    from PySide6.QtWidgets import QFileDialog
    from cekirdek.metotlar import ROL_ADLARI
    from motor.xlsx_paket import sifre_coz
    yol, _ = QFileDialog.getOpenFileName(ust, "%s seçin" % ROL_ADLARI[rol], baslangic,
                                         "Word (*.docx)" if rol == "word" else "Excel (*.xlsx *.xlsm)")
    if not yol:
        return None
    yol, sifre = os.path.normpath(yol), None
    while True:
        try:
            with open(yol, "rb") as f:
                sifre_coz(f.read(), [sifre] if sifre else [])
            return yol, sifre
        except OSError:
            uyar(ust, "Dosya açılamadı", "%s okunamadı." % os.path.basename(yol))
            return None
        except ValueError:
            sifre = metin_iste(ust, "Şifreli dosya", "%s%s şifreli. Şifreyi bir kez girin; bu bilgisayarda saklanır, bir daha sorulmaz."
                               % ("Şifre tutmadı, tekrar deneyin. " if sifre else "", os.path.basename(yol)), gizli=True, onay="Aç")
            if sifre is None:
                return None
