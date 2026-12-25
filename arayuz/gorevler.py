# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# GÖREVLER  (ortak klasör seçiliyse görünür)
#   Admin  : görev açar; gelen ölçümü inceler, alır ya da geri gönderir. "Al" deyince o metodun LOQ adımı açılır,
#            ölçümler yerleştirilir; görev ancak Excel kaydedilince tamamlanır.
#   Analist: sadece kendi görevlerini görür; cihaz dosyasını bırakır ya da elle yazar, gönderir.
# Dosya işleri: cekirdek/ortak.py
# ---------------------------------------------------------------------------
import datetime as dt
import os

from PySide6.QtCore import QDate, Qt, QThread, Signal
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (QCheckBox, QComboBox, QDateEdit, QFrame, QGridLayout, QHBoxLayout, QHeaderView, QLabel, QPlainTextEdit,
                               QPushButton, QScrollArea, QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget)

from cekirdek import cihaz, ortak as o
from .cihaz_penceresi import dosyalari_sec
from .parcalar import _Pencere, ikon, sor, uyar
from .stil import RENK
from .veri_ekrani import GirisTablosu, SATIR_YUKSEKLIGI, TarihHucresi, sayi_oku, sayi_yazisi, tarih_oku

DURUM = {o.BEKLIYOR: ("Bekliyor", "uyari"), o.GELDI: ("Geldi", "vurgu"), o.GERI: ("Geri gönderildi", "hata"),
         o.TAMAM: ("Alındı", "uygun"), o.IPTAL: ("İptal", "ikincil")}


class Nobetci(QThread):
    """Ortak klasörü pencereyi dondurmadan okur (OneDrive dosyayı o anda indiriyor olabilir)"""
    okundu = Signal(object, object)         # görevler, kişiler
    olmadi = Signal(str)

    def __init__(self, yol, parent=None):
        super().__init__(parent)
        self.ortak = o.Ortak(yol)

    def run(self):
        try:
            self.okundu.emit(self.ortak.gorevler(), self.ortak.kisiler())
        except OSError:
            self.olmadi.emit("Ortak klasöre şu an ulaşılamıyor. OneDrive'ın açık olduğuna bakın.")


def _etiket(metin, tur="alanEtiket"):
    e = QLabel(metin)
    e.setObjectName(tur)
    e.setWordWrap(tur in ("aciklama", "ipucu", "uyariYazi"))
    return e


def _dugme(yazi, tur, islem, ik=None):
    d = QPushButton(yazi)
    d.setObjectName(tur)
    d.setCursor(Qt.PointingHandCursor)
    d.setAutoDefault(False)
    if ik:
        d.setIcon(ikon(ik, RENK["vurgu"]))
    d.clicked.connect(lambda: islem())
    return d


# ---------------------------------------------------------------------------
# Liste
# ---------------------------------------------------------------------------
class GorevlerEkrani(QWidget):
    al_istendi = Signal(object)             # admin "Al" dedi: ana pencere metodu açar
    degisti = Signal()                      # görev açıldı / gönderildi: liste hemen yeniden okunsun

    def __init__(self, ayarlar, parent=None):
        super().__init__(parent)
        self.ayarlar, self.gorevler, self.kisiler, self.hata = ayarlar, [], [], ""
        self.metotlar = lambda: []           # ana pencere verir: görev açılabilecek metotlar
        self.kayit_bekleyen = set()          # alınan ama Excel'i henüz kaydedilmeyen gönderimler
        dis = QVBoxLayout(self)
        dis.setContentsMargins(0, 0, 0, 0)
        kaydir = QScrollArea()
        kaydir.setWidgetResizable(True)
        dis.addWidget(kaydir)
        ic = QWidget()
        ic.setObjectName("kaydirIc")
        kaydir.setWidget(ic)
        self.kok = QVBoxLayout(ic)
        self.kok.setContentsMargins(32, 22, 32, 28)
        self.kok.setSpacing(6)
        ust = QHBoxLayout()
        self.baslik = _etiket("Görevler", "sayfaBaslik")
        ust.addWidget(self.baslik)
        ust.addStretch(1)
        self.ac_dugme = _dugme("Görev aç", "anaDugme", self.gorev_ac)
        ust.addWidget(self.ac_dugme)
        self.kok.addLayout(ust)
        self.alt = _etiket("", "aciklama")
        self.kok.addWidget(self.alt)
        self.uyari = _etiket("", "uyariYazi")
        self.kok.addWidget(self.uyari)
        self.kok.addSpacing(10)
        self.liste = QVBoxLayout()
        self.liste.setSpacing(6)
        self.kok.addLayout(self.liste)
        self.kok.addStretch(1)
        self.ciz()

    # ---- kim ---------------------------------------------------------------
    @property
    def ortak(self):
        return o.Ortak(self.ayarlar["ortak_klasor"])

    def ben(self):
        return next((k for k in self.kisiler if k["kisa"] == self.ayarlar["ortak_kisi"]), None)

    def admin_mi(self):
        return bool((self.ben() or {}).get("admin"))

    def ad(self, kisa):
        return next((k["ad"] for k in self.kisiler if k["kisa"] == kisa), kisa)

    def bekleyen_is(self):
        """Menüde görünen sayı: adminde incelenecekler, analistte yapılacaklar"""
        ben = self.ayarlar["ortak_kisi"]
        n = sum(g["kisa"] == ben and g["durum"] in (o.BEKLIYOR, o.GERI) for g in self.gorevler)
        return n + (sum(g["durum"] == o.GELDI for g in self.gorevler) if self.admin_mi() else 0)

    # ---- çizim --------------------------------------------------------------
    def yenile(self, gorevler, kisiler, hata=""):
        imza = (gorevler, kisiler, hata, sorted(self.kayit_bekleyen))
        if imza == getattr(self, "_imza", None):
            return                           # değişen bir şey yoksa ekran oynamasın
        self._imza = imza
        self.gorevler, self.hata = gorevler, hata
        if kisiler is not None:
            self.kisiler = kisiler
        self.ciz()

    def ciz(self):
        while self.liste.count():
            w = self.liste.takeAt(0).widget()
            if w is not None:
                w.hide()
                w.deleteLater()
        admin, ben = self.admin_mi(), self.ayarlar["ortak_kisi"]
        self.ac_dugme.setVisible(admin)
        self.baslik.setText("Görevler" if admin else "Görevlerim")
        self.alt.setText("Analistlere iş verin, gelen ölçümleri inceleyip alın." if admin
                         else "Size verilen işler. Ölçümü bitirince cihazın dosyasını buradan gönderin.")
        self.uyari.setText(self.hata)
        self.uyari.setVisible(bool(self.hata))
        d = lambda *t: [g for g in self.gorevler if g["durum"] in t and (admin or g["kisa"] == ben)]      # noqa: E731
        if admin:
            bolumler = [("Gelenler", d(o.GELDI), "Yeni gelen ölçüm yok."), ("Bekleyenler", d(o.BEKLIYOR, o.GERI), "Bekleyen görev yok."),
                        ("Tamamlananlar", d(o.TAMAM)[:20], "")]
        else:
            bolumler = [("Yapılacaklar", d(o.GERI, o.BEKLIYOR), "Bekleyen göreviniz yok."), ("Gönderilenler", d(o.GELDI), ""),
                        ("Tamamlananlar", d(o.TAMAM)[:20], "")]
        for ad, gorevler, bos in bolumler:
            if not gorevler and not bos:
                continue
            b = _etiket("%s (%d)" % (ad, len(gorevler)) if gorevler else ad, "bolumBaslik")
            b.setContentsMargins(0, 8, 0, 2)
            self.liste.addWidget(b)
            kart = QFrame()
            kart.setObjectName("kart")
            k = QVBoxLayout(kart)
            k.setContentsMargins(20, 6, 14, 6)
            k.setSpacing(0)
            if not gorevler:
                e = _etiket(bos, "aciklama")
                e.setContentsMargins(0, 8, 0, 8)
                k.addWidget(e)
            for i, g in enumerate(gorevler):
                if i:
                    c = QFrame()
                    c.setObjectName("ayiriciInce")
                    k.addWidget(c)
                k.addWidget(self._satir(g, admin, ben))
            self.liste.addWidget(kart)

    def _satir(self, g, admin, ben):
        w = QWidget()
        s = QHBoxLayout(w)
        s.setContentsMargins(0, 9, 0, 9)
        s.setSpacing(16)
        sol = QVBoxLayout()
        sol.setSpacing(1)
        ad = QLabel(o.is_adi(g))
        f = ad.font()
        f.setBold(True)
        ad.setFont(f)
        sol.addWidget(ad)
        parca = [self.ad(g["kisa"])] if admin else []
        if g["durum"] in (o.BEKLIYOR, o.GERI):
            t = o.tarih(g["son_tarih"])
            if t:
                gun = (t - dt.date.today()).days
                parca.append("son tarih %s%s" % (t.strftime("%d.%m.%Y"), ", %d gün geçti" % -gun if gun < 0 else ", bugün" if gun == 0 else ""))
        elif g["gonderim"]:
            parca.append("%d ölçüm, %s" % (len(g["gonderim"]["satirlar"]), o.zaman_yazisi(g["gonderim"]["zaman"])))
        yazi = ", ".join(parca)
        sol.addWidget(_etiket(yazi[:1].upper() + yazi[1:], "ipucu"))
        if g["durum"] == o.GERI and g["karar"].get("not"):
            sol.addWidget(_etiket("Geri gönderme nedeni: %s" % g["karar"]["not"], "uyariYazi"))
        elif g["durum"] == o.BEKLIYOR and g["not"]:
            sol.addWidget(_etiket(g["not"], "ipucu"))
        s.addLayout(sol, 1)
        yazi, renk = DURUM[g["durum"]]
        if g["durum"] == o.GELDI and not admin:
            yazi, renk = "İnceleniyor", "ikincil"
        if g["son_no"] in self.kayit_bekleyen:
            yazi, renk = "Kaydet bekleniyor", "uyari"
        e = QLabel(yazi)
        e.setStyleSheet("color: %s; font-weight: 600;" % RENK[renk])
        s.addWidget(e)
        if g["durum"] in (o.BEKLIYOR, o.GERI) and g["kisa"] == ben:
            s.addWidget(_dugme("Ölçümü gir", "anaDugme", lambda: self.olcum_gir(g)))
        if admin and g["durum"] == o.GELDI:
            s.addWidget(_dugme("İncele", "anaDugme", lambda: self.incele(g)))
        elif g["durum"] in (o.TAMAM, o.GELDI):
            s.addWidget(_dugme("Göster", "ikinciDugme", lambda: Inceleme(self, g, sadece_bak=True).exec()))
        if admin and g["durum"] in (o.BEKLIYOR, o.GERI):
            s.addWidget(_dugme("İptal et", "metinDugmeTehlike", lambda: self.iptal(g)))
        return w

    # ---- işlemler -------------------------------------------------------------
    def _dene(self, islem):
        """Klasöre yazar; OneDrive kapalı ya da klasör yoksa söyler"""
        try:
            islem()
        except OSError as h:
            uyar(self, "Ortak klasöre yazılamadı", "OneDrive'ın açık olduğuna ve klasörü düzenleme izniniz olduğuna bakın.\n\n%s" % (h.strerror or h))
            return False
        self.degisti.emit()
        return True

    def gorev_ac(self):
        metotlar = self.metotlar()
        if not metotlar:
            uyar(self, "Önce metot ekleyin", "Görev, programdaki bir metot için açılır.")
            return
        p = GorevAcma(self, metotlar)
        p.exec()
        if p.secilen:
            self._dene(p.ac)

    def olcum_gir(self, g):
        p = OlcumGonderme(self, g)
        p.exec()
        if p.secilen and self._dene(p.gonder):
            uyar(self, "Gönderildi", "Ölçümleriniz %s için gönderildi. OneDrive dosyayı taşıyınca karşı tarafta görünür." % o.is_adi(g))

    def incele(self, g):
        p = Inceleme(self, g)
        p.exec()
        if p.secilen == "al":
            self.al_istendi.emit(g)
        elif p.secilen == "geri":
            neden = metin_al(self, "Geri gönder", "%s neyi düzeltsin?" % self.ad(g["kisa"]), "Geri gönder")
            if neden:
                self._dene(lambda: self.ortak.karar_ver(g, False, neden, self.ayarlar["ortak_kisi"]))

    def iptal(self, g):
        if sor(self, "Görevi iptal et", "%s, %s. Görev listeden kalkar." % (self.ad(g["kisa"]), o.is_adi(g)), "İptal et", tehlike=True):
            self._dene(lambda: self.ortak.iptal_et(g, self.ayarlar["ortak_kisi"]))

    def kaydedildi(self, g):
        """Alınan ölçümlerin olduğu Excel kaydedildi: görev tamam"""
        self.kayit_bekleyen.discard(g["son_no"])
        self._dene(lambda: self.ortak.karar_ver(g, True, "", self.ayarlar["ortak_kisi"]))


def metin_al(ust, baslik, metin, onay):
    """Birkaç satırlık yazı ister; boş bırakılamaz. Vazgeçilirse None."""
    p = _Pencere(ust, baslik, metin)
    k = QPlainTextEdit()
    k.setFixedHeight(90)
    k.setTabChangesFocus(True)
    p.kok.addWidget(k)
    d = p.dugmeler([("Vazgeç", None, "ikinciDugme"), (onay, True, "anaDugme")])
    d.setEnabled(False)
    k.textChanged.connect(lambda: d.setEnabled(bool(k.toPlainText().strip())))
    k.setFocus()
    p.exec()
    return k.toPlainText().strip() if p.secilen else None


# ---------------------------------------------------------------------------
# Admin: görev açma
# ---------------------------------------------------------------------------
class GorevAcma(_Pencere):
    def __init__(self, ekran, metotlar):
        super().__init__(ekran, "Görev aç", None)
        self.ekran = ekran
        self.setFixedWidth(520)
        g = QGridLayout()
        g.setHorizontalSpacing(14)
        g.setVerticalSpacing(4)
        self.metot, self.adim, self.tarih = QComboBox(), QComboBox(), QDateEdit(QDate.currentDate().addDays(7))
        for m in metotlar:
            self.metot.addItem(m.ad, m.kod)
        for a, ad in o.ADIMLAR.items():
            self.adim.addItem(ad, a)
        self.tarih.setCalendarPopup(True)
        self.tarih.setDisplayFormat("dd.MM.yyyy")
        for c, (ad, w, en) in enumerate((("Metot", self.metot, 1), ("İş", self.adim, 0), ("Son tarih", self.tarih, 0))):
            g.addWidget(_etiket(ad), 0, c)
            w.setFixedHeight(34)
            if not en:
                w.setFixedWidth(130)
            g.addWidget(w, 1, c)
            g.setColumnStretch(c, en)
        self.kok.addLayout(g)
        self.kok.addSpacing(8)
        self.kok.addWidget(_etiket("Kime"))
        kart = QFrame()
        kart.setObjectName("bilgiKart")
        k = QGridLayout(kart)
        k.setContentsMargins(14, 10, 14, 10)
        k.setVerticalSpacing(8)
        self.kutular = {}
        for i, p in enumerate(ekran.kisiler):
            x = QCheckBox(p["ad"])
            x.toggled.connect(self._bak)
            k.addWidget(x, i // 2, i % 2)
            self.kutular[p["kisa"]] = x
        self.kok.addWidget(kart)
        self.kok.addSpacing(8)
        self.kok.addWidget(_etiket("Not (isteğe bağlı)"))
        self.yazi = QPlainTextEdit()
        self.yazi.setPlaceholderText("ör. 0,1 mg/L, 5 okuma")
        self.yazi.setFixedHeight(64)
        self.yazi.setTabChangesFocus(True)
        self.kok.addWidget(self.yazi)
        self.tamam = self.dugmeler([("Vazgeç", None, "ikinciDugme"), ("Görev aç", True, "anaDugme")])
        self._bak()

    def _secili(self):
        return [k for k, x in self.kutular.items() if x.isChecked()]

    def _bak(self, *_):
        self.tamam.setEnabled(bool(self._secili()))

    def ac(self):
        for k in self._secili():
            self.ekran.ortak.gorev_ac(self.metot.currentText(), self.metot.currentData(), self.adim.currentData(), k, tarih_oku(self.tarih),
                                      self.yazi.toPlainText().strip(), self.ekran.ayarlar["ortak_kisi"])


# ---------------------------------------------------------------------------
# Ölçüm tablosu (analistte yazılabilir, adminde salt okunur)
# ---------------------------------------------------------------------------
def _tablo(basliklar, tablo):
    tablo.setColumnCount(len(basliklar))
    tablo.verticalHeader().setVisible(False)
    tablo.verticalHeader().setDefaultSectionSize(SATIR_YUKSEKLIGI)
    tablo.setShowGrid(False)
    tablo.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
    h = tablo.horizontalHeader()
    h.setHighlightSections(False)
    h.setFixedHeight(36)
    for c, (ad, g, sag) in enumerate(basliklar):
        it = QTableWidgetItem(ad)
        it.setTextAlignment((Qt.AlignRight if sag else Qt.AlignLeft) | Qt.AlignVCenter)
        tablo.setHorizontalHeaderItem(c, it)
        h.setSectionResizeMode(c, QHeaderView.Fixed if g else QHeaderView.Stretch)
        if g:
            tablo.setColumnWidth(c, g)
    return tablo


def _hucre(yazi, sag=False, yazilir=False, tur=None):
    it = QTableWidgetItem(yazi)
    it.setTextAlignment((Qt.AlignRight if sag else Qt.AlignLeft) | Qt.AlignVCenter)
    it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsEditable if yazilir else Qt.ItemIsEnabled)
    if tur:
        it.setData(Qt.UserRole, tur)
    return it


class OlcumGonderme(_Pencere):
    """Analist: cihaz dosyasını bırakır ya da seçer, gerekirse elle satır ekler. Cihazdan gelen değer değiştirilemez."""
    AD, X, TARIH, KAYNAK, SIL = 1, 2, 3, 4, 5

    def __init__(self, ekran, g):
        super().__init__(ekran, o.is_adi(g), None)
        self.g, self.ekran, self.satirlar, self.dosyalar = g, ekran, [], []
        self.setFixedWidth(720)
        self.setAcceptDrops(True)
        t = o.tarih(g["son_tarih"])
        bilgi = (["Son tarih %s." % t.strftime("%d.%m.%Y")] if t else []) + ([g["not"]] if g["not"] else [])
        if bilgi:
            self.kok.addWidget(_etiket(" ".join(bilgi), "aciklama"))
        if g["durum"] == o.GERI:
            self.kok.addWidget(_etiket("Geri gönderme nedeni: %s" % g["karar"].get("not", ""), "uyariYazi"))
        self.alan = QFrame()
        self.alan.setObjectName("birakAlani")
        a = QHBoxLayout(self.alan)
        a.setContentsMargins(16, 12, 12, 12)
        a.addWidget(_etiket("Cihazın .csv dosyasını buraya sürükleyip bırakın", "alanEtiket"), 1)
        a.addWidget(_dugme("Cihazdan al", "ikinciDugme", self._sec_dosya, "yapistir"))
        self.kok.addWidget(self.alan)
        self.kok.addSpacing(4)
        self.tablo = _tablo((("No", 52, 0), ("Sample name", 0, 0), ("Okunan (mg/L)", 130, 1), ("Tarih", 142, 0), ("Kaynak", 76, 0), ("", 44, 0)), GirisTablosu())
        self.tablo.setEditTriggers(QTableWidget.AllEditTriggers)
        self.tablo.setSelectionMode(QTableWidget.SingleSelection)
        self.tablo.itemChanged.connect(self._yazildi)
        self.kok.addWidget(self.tablo)
        alt = QHBoxLayout()
        alt.addWidget(_dugme("Elle satır ekle", "metinDugme", self._elle, "arti"))
        alt.addStretch(1)
        self.kok.addLayout(alt)
        self.kok.addWidget(_etiket("Not (isteğe bağlı)"))
        self.yazi = QPlainTextEdit()
        self.yazi.setFixedHeight(56)
        self.yazi.setTabChangesFocus(True)
        self.kok.addWidget(self.yazi)
        self.uyari = _etiket("", "uyariYazi")
        self.kok.addWidget(self.uyari)
        self.tamam = self.dugmeler([("Vazgeç", None, "ikinciDugme"), ("Gönder", True, "anaDugme")])
        if g["gonderim"]:                       # geri gelen işte öncekiler hazır dursun, sadece yanlış düzeltilsin
            self.satirlar = [dict(s, tarih=o.tarih(s["tarih"])) for s in g["gonderim"]["satirlar"]]
            self.dosyalar = [dict(d) for d in g["gonderim"]["dosyalar"]]
            self.yazi.setPlainText(g["gonderim"]["not"])
        self._ciz()

    # ---- dosya ---------------------------------------------------------------
    def dragEnterEvent(self, e):
        if any(u.isLocalFile() for u in e.mimeData().urls()):
            e.acceptProposedAction()

    def dropEvent(self, e):
        e.acceptProposedAction()
        self.dosya_ekle([u.toLocalFile() for u in e.mimeData().urls() if u.isLocalFile()])

    def _sec_dosya(self):
        self.dosya_ekle(dosyalari_sec(self))

    def dosya_ekle(self, yollar):
        for y in yollar:
            ad = os.path.basename(y)
            if any(d["ad"] == ad for d in self.dosyalar):
                uyar(self, "Dosya zaten eklendi", ad)
                continue
            try:
                d = cihaz.oku(y)
            except (OSError, ValueError) as h:
                uyar(self, "Dosya okunamadı", str(h))
                continue
            if d["tur"] not in (self.g["adim"], None):
                uyar(self, "Başka işin dosyası", "%s, %s çalışmasına ait görünüyor. Bu görev %s için."
                     % (ad, cihaz.ADLAR[d["tur"]], o.ADIMLAR[self.g["adim"]]))
                continue
            self.dosyalar.append({"ad": ad, "kaynak": y, "sayi": len(d["okumalar"])})
            self.satirlar += [{"ad": k["ad"], "x": k["sonuc"], "tarih": d["tarih"] or dt.date.today(), "dosya": ad} for k in d["okumalar"]]
            if d["atlanan"]:
                uyar(self, "Bazı satırlar okunamadı", "%s: %s" % (ad, ", ".join(x or "adı boş" for x in d["atlanan"])))
        self._ciz()

    # ---- tablo -----------------------------------------------------------------
    def _elle(self):
        self.satirlar.append({"ad": "", "x": None, "tarih": self.satirlar[-1]["tarih"] if self.satirlar else dt.date.today(), "dosya": None})
        self._ciz()
        r = len(self.satirlar) - 1
        self.tablo.setCurrentCell(r, self.X)
        self.tablo.editItem(self.tablo.item(r, self.X))

    def _sil(self, r):
        d = self.satirlar.pop(r)["dosya"]
        if d and not any(s["dosya"] == d for s in self.satirlar):       # dosyadan hiç okuma kalmadı
            self.dosyalar = [x for x in self.dosyalar if x["ad"] != d]
        self._ciz()

    def _ciz(self):
        t = self.tablo
        t.blockSignals(True)
        t.setRowCount(0)
        t.setRowCount(len(self.satirlar))
        for r, s in enumerate(self.satirlar):
            elle = s["dosya"] is None
            t.setItem(r, 0, _hucre(str(r + 1)))
            t.setItem(r, self.AD, _hucre(s["ad"], yazilir=True, tur="yazi"))
            t.setItem(r, self.X, _hucre(sayi_yazisi(s["x"], 6).strip() if s["x"] is not None else "", True, elle))
            t.item(r, self.X).setToolTip("" if elle else "Cihazdan geldi, değiştirilemez. Yanlışsa satırı silip elle ekleyin.")
            k = TarihHucresi(s["tarih"])
            k.dateChanged.connect(lambda _d, s=s, k=k: s.update(tarih=tarih_oku(k)))
            t.setCellWidget(r, self.TARIH, k)
            t.setItem(r, self.KAYNAK, _hucre("elle" if elle else "cihaz"))
            x = _dugme("×", "metinDugmeTehlike", lambda r=r: self._sil(r))
            x.setToolTip("Satırı sil")
            x.setStyleSheet("font-size: 14pt; padding: 0;")
            t.setCellWidget(r, self.SIL, x)
        t.blockSignals(False)
        t.setVisible(bool(self.satirlar))
        t.setFixedHeight(36 + SATIR_YUKSEKLIGI * min(len(self.satirlar), 8) + 4)
        self._bak()
        self.adjustSize()

    def _yazildi(self, it):
        s = self.satirlar[it.row()]
        if it.column() == self.AD:
            s["ad"] = it.text().strip()
        elif it.column() == self.X:
            try:
                s["x"], hata = sayi_oku(it.text()), False
            except ValueError:
                s["x"], hata = None, True
            self.tablo.blockSignals(True)
            it.setData(Qt.BackgroundRole, QColor(RENK["hata_acik"]) if hata else None)
            self.tablo.blockSignals(False)
        self._bak()

    def _bak(self):
        m = []
        if any(s["x"] is None for s in self.satirlar):
            m.append("Okunan değeri boş ya da sayı olmayan satır var.")
        for d in self.dosyalar:
            n = sum(s["dosya"] == d["ad"] for s in self.satirlar)
            if n < d["sayi"]:
                m.append("%s dosyasındaki %d okumanın %d tanesi gönderiliyor; nedenini nota yazın." % (d["ad"], d["sayi"], n))
        self.uyari.setText("\n".join(m))
        self.uyari.setVisible(bool(m))
        self.tamam.setEnabled(bool(self.satirlar) and all(s["x"] is not None for s in self.satirlar))

    def gonder(self):
        self.ekran.ortak.gonder(self.g, self.satirlar, self.dosyalar, self.yazi.toPlainText().strip())


class Inceleme(_Pencere):
    """Gelen ölçümler. sadece_bak: karar düğmeleri olmadan gösterir"""

    def __init__(self, ekran, g, sadece_bak=False):
        super().__init__(ekran, o.is_adi(g), None)
        s, dosyalar = g["gonderim"]["satirlar"], g["gonderim"]["dosyalar"]
        self.setFixedWidth(660)
        self.kok.addWidget(_etiket("%s, %s tarihinde gönderdi." % (ekran.ad(g["kisa"]), o.zaman_yazisi(g["gonderim"]["zaman"])), "aciklama"))
        if g["gonderim"]["not"]:
            self.kok.addWidget(_etiket("Notu: %s" % g["gonderim"]["not"], "aciklama"))
        t = _tablo((("No", 52, 0), ("Sample name", 0, 0), ("Okunan (mg/L)", 130, 1), ("Tarih", 116, 0), ("Kaynak", 90, 0)), QTableWidget())
        t.setSelectionMode(QTableWidget.NoSelection)
        t.setFocusPolicy(Qt.NoFocus)
        t.setRowCount(len(s))
        for r, x in enumerate(s):
            for c, h in enumerate((str(r + 1), x["ad"] or "–", sayi_yazisi(x["x"], 6).strip(), o.tarih(x["tarih"]).strftime("%d.%m.%Y"), "elle" if x["dosya"] is None else "cihaz")):
                t.setItem(r, c, _hucre(h, c == 2))
            if x["dosya"] is None:
                t.item(r, 4).setForeground(QColor(RENK["uyari"]))
        t.setFixedHeight(36 + SATIR_YUKSEKLIGI * min(len(s), 10) + 4)
        self.kok.addWidget(t)
        m = ["%s dosyasındaki %d okumanın %d tanesi gönderilmiş." % (d["ad"], d["sayi"], n)
             for d in dosyalar for n in [sum(x["dosya"] == d["ad"] for x in s)] if n < d["sayi"]]
        elle = sum(x["dosya"] is None for x in s)
        m += ["%d ölçüm elle yazılmış, cihaz dosyası yok." % elle] if elle else []
        if m:
            self.kok.addWidget(_etiket("\n".join(m), "uyariYazi"))
        if dosyalar:
            self.kok.addWidget(_etiket("Cihaz dosyası: %s" % ", ".join(d["ad"] for d in dosyalar), "ipucu"))
        self.dugmeler([("Kapat", None, "ikinciDugme")] if sadece_bak else
                      [("Vazgeç", None, "ikinciDugme"), ("Geri gönder", "geri", "ikinciDugme"), ("Al", "al", "anaDugme")])


class KisiSecme(_Pencere):
    """Bu bilgisayarı kim kullanıyor?"""

    def __init__(self, ust, baslik, metin, kisiler, onay):
        super().__init__(ust, baslik, metin)
        self.kutu = QComboBox()
        self.kutu.addItem("Seçin", None)
        for k in kisiler:
            self.kutu.addItem(k["ad"], k["kisa"])
        self.kutu.setFixedHeight(34)
        self.kok.addWidget(self.kutu)
        d = self.dugmeler([("Vazgeç", None, "ikinciDugme"), (onay, True, "anaDugme")])
        d.setEnabled(False)
        self.kutu.currentIndexChanged.connect(lambda i: d.setEnabled(i > 0))

    @classmethod
    def sor(cls, *a):
        p = cls(*a)
        p.exec()
        return p.kutu.currentData() if p.secilen else None
