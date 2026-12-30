# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# EŞİTLEYİCİ  (kararlar: cekirdek/esitleme.py)
# Birkaç saniyede bir bu bilgisayarda bir şey değişti mi diye bakar; sunucuda değişiklik olduğunu görev listesinin cevabından öğrenir.
# İşler sırayla yapılır: ağ kısmı arkada (Is), dosyalara dokunan kısım ana iş parçacığında ve sadece ekranda soru / pencere yokken.
# ---------------------------------------------------------------------------
import platform
import time

from PySide6.QtCore import QCoreApplication, QEventLoop, QObject, QThread, QTimer, Signal
from PySide6.QtWidgets import QApplication

from cekirdek.esitleme import Ertelendi, Esitleme
from cekirdek.gunluk import hata_yaz
from cekirdek.metotlar import metotlari_listele
from cekirdek.sunucu import Sunucu, SunucuHatasi, parmak_izi, zaman_yazisi

ESKI_SUNUCU = "Sunucu güncellenmeli: sunucuda bir kez  sudo egetest-mv kur  çalıştırın."


class Is(QThread):
    """Tek bir ağ işi"""
    def __init__(self, islem, parent):
        super().__init__(parent)
        self.islem, self.sonuc, self.hata = islem, None, None

    def run(self):
        try:
            self.sonuc = self.islem()
        except Exception as h:
            self.hata = h


class Esitleyici(QObject):
    durum_degisti = Signal()
    metot_geldi = Signal(str)                # başka bilgisayardan gelen metodun kodu; açık sayfası yeniden okunsun
    metotlar_degisti = Signal()              # tur bitti, gelen metot vardı: menü yeniden kurulsun
    metot_silindi = Signal(str)              # başka bilgisayarda silinen metodun kodu (buradan da silindi)

    def __init__(self, ayarlar, oturum, parent=None):
        super().__init__(parent)
        self.ayarlar, self.oturum = ayarlar, oturum
        self.e = Esitleme(ayarlar, parmak_izi(ayarlar["sunucu_kodu"]))
        self.mesgul_mu = lambda kod: False    # ana pencere verir: metotta kaydedilmemiş iş var mı
        self.sorulacak = []                   # [(sunucudaki, Yerel)]: iki bilgisayarda da değişmiş olanlar
        self.hata, self.ertelenen, self.son = "", [], None
        self._imza, self._metot_surum, self._sunucu_surum = None, None, None
        self._isler, self._gelen, self._sunucu_adlari = [], set(), []
        self._is, self._sunucu, self._bekle, self._bitti, self._toplam, self._yapilan = None, None, 0, False, 0, 0
        self._zaman = QTimer(self, interval=3000)
        self._zaman.timeout.connect(self.bak)
        self._zaman.start()
        QTimer.singleShot(0, self.bak)

    # ---- durum ---------------------------------------------------------------
    @property
    def calisiyor(self):
        return self._is is not None

    def yazi(self):
        """(kısa yazı, uzun açıklama, dikkat ister mi)"""
        if self.sorulacak:
            return "Karar bekliyor (%d)" % len(self.sorulacak), "İki bilgisayarda da değişen metot var, Karar ver deyip hangisinin kalacağını seçin.", True
        if self.hata:
            return "Eşitlenemedi", self.hata, True
        if self.calisiyor:
            return ("Eşitleniyor (%d/%d)" % (min(self._yapilan + 1, self._toplam), self._toplam) if self._toplam > 1 else "Eşitleniyor"), "", False
        if self.ertelenen:
            return "Eşitleme bekliyor", "\n".join(self.ertelenen), True
        return ("Eşitlendi", "Son eşitleme %s" % time.strftime("%H:%M", self.son), False) if self.son else ("Eşitleniyor", "", False)

    def metot_durumlari(self):
        """[(ad, yazı, simge)]: bu bilgisayardaki her metot"""
        out, soru = [], {y.kimlik for _s, y in self.sorulacak}
        for m in metotlari_listele():
            try:
                y = self.e.yerel(m)
                eski = self.e.durum["metotlar"].get(y.kimlik)
                if y.kimlik in soru:
                    x = "Karar bekliyor", "eksik"
                elif eski and eski["ozet"] == y.ozet:
                    x = "Sunucuda", "uygun"
                else:
                    x = "Gönderilecek", "bos"
            except Ertelendi:
                x = "Dosyası açık, bekliyor", "eksik"
            out.append((m.ad,) + x)
        return out

    # ---- döngü -----------------------------------------------------------------
    def sunucu_surumu(self, no):
        """Görev listesinin cevabında gelen sayı: başka bilgisayar bir metot gönderdiyse değişir"""
        if no is None:
            self._hata_yaz(ESKI_SUNUCU)
            self._bekle = time.monotonic() + 60
        elif no != self._sunucu_surum:
            self._sunucu_surum = no
            if self.hata:
                self._bekle = 0
            QTimer.singleShot(0, self.bak)

    def simdi(self):
        self._bekle, self._imza = 0, None
        self.bak()

    def degisen_var(self):
        """Sunucuya henüz gitmemiş bir şey olabilir mi"""
        return self.calisiyor or self._imza != self.e.imza()

    def bak(self):
        if self._bitti or self.calisiyor or time.monotonic() < self._bekle or QApplication.activeModalWidget() is not None:
            return
        imza = self.e.imza()
        if imza == self._imza and self._sunucu_surum == self._metot_surum and not self.ertelenen:
            return
        surum = self._sunucu_surum
        self._toplam = self._yapilan = 0
        self._yap(lambda s: s.iste("metotlar", self.oturum["jeton"], sure=30)["metotlar"], lambda m: self._karar(m, imza, surum))

    def _yap(self, agda, sonra):
        """agda(sunucu) arkada çalışır; sonra(sonuç) ana iş parçacığında, ekranda açık soru yokken"""
        s = self._sunucu = Sunucu(self.ayarlar["sunucu_kodu"])
        i = self._is = Is(lambda: agda(s), self)
        i.finished.connect(lambda: self._ag_bitti(i, sonra))
        i.start()
        self.durum_degisti.emit()

    def _ag_bitti(self, i, sonra):
        if self._bitti or i is not self._is:
            return
        if QApplication.activeModalWidget() is not None:       # açık pencerenin altında ekranlar değişmesin
            QTimer.singleShot(400, lambda: self._ag_bitti(i, sonra))
            return
        self._is = None
        i.deleteLater()
        try:
            if i.hata is not None:
                raise i.hata
            sonra(i.sonuc)
        except Ertelendi as h:
            self._ertele(str(h))
            self._sonraki()
        except SunucuHatasi as h:
            if h.kod == 409:                                   # tam o sırada diğer bilgisayar gönderdi: baştan bakılır
                self._isler, self._imza = [], None
                self._bitir(tamam=False)
            elif h.kod == 422:
                self._ertele(str(h))
                self._sonraki()
            else:
                self._olmadi(ESKI_SUNUCU if h.kod == 404 and "sürüm" in str(h) else str(h))
        except Exception as h:
            hata_yaz(type(h), h, h.__traceback__)
            self._olmadi("Beklenmeyen bir sorun oldu, birazdan yeniden denenecek.")

    def _ertele(self, yazi):
        if yazi not in self.ertelenen:
            self.ertelenen.append(yazi)

    def _hata_yaz(self, yazi):
        if self.hata != yazi:
            self.hata = yazi
            self.durum_degisti.emit()

    def _olmadi(self, yazi):
        self._isler, self._bekle = [], time.monotonic() + 20
        self._imza = None
        self.hata = yazi
        self.durum_degisti.emit()

    # ---- işler ---------------------------------------------------------------------
    def _karar(self, metotlar, imza, surum):
        self.hata = ""
        self._sunucu_adlari = [m["ad"] for m in metotlar if not m["silindi"]]
        isler, self.ertelenen = self.e.kararlar(metotlar)
        self.sorulacak = [(s, y) for ad, s, y in isler if ad == "sor"]
        self._isler = [x for x in isler if x[0] != "sor"]
        self._imza, self._metot_surum = (imza if not self._isler else None), surum
        self._toplam, self._yapilan, self._gelen = len(self._isler), -1, set()
        self._sonraki()

    def _sonraki(self):
        self._yapilan += 1
        if not self._isler:
            self._bitir()
            return
        ad, s, y = self._isler.pop(0)
        jeton, e = self.oturum["jeton"], self.e
        if y is not None and ad in ("al", "sil_burada") and self.mesgul_mu(y.metot.kod):
            self._ertele("%s diğer bilgisayarda değişti. Buradaki değişiklikleri kaydedince ya da geri alınca eşitlenir." % y.metot.ad)
            self._sonraki()
            return
        try:
            if ad == "gonder":
                icerik, dosyalar = e.icerik(y), e.gidecek(s, y)

                def gonder(sunucu):
                    v = dict(kimlik=y.kimlik, ad=y.metot.ad, kod=y.metot.kod, onceki_rev=s["rev"] if s else 0, dosyalar=dosyalar, bilgisayar=platform.node()[:100])
                    for _ in range(3):
                        c = sunucu.iste("metot_koy", jeton, sure=30, **v)
                        if "rev" in c:
                            return c["rev"]
                        for sha in c["eksik"]:
                            if sha not in icerik:
                                raise SunucuHatasi("Metodun bir dosyası sunucuda bulunamadı.")
                            sunucu.dosya_gonder(jeton, sha, icerik[sha])
                    raise SunucuHatasi("Dosyalar sunucuya yazılamadı.")
                self._yap(gonder, lambda rev: (e.gonderildi(y, rev), self._sonraki()))
            elif ad == "al":
                self._indir(e.gereken(s, y), lambda g: self._alindi(s, y, g))
            elif ad == "geri_getir":
                self._indir({s["dosyalar"][a]["sha"] for a in y.eksik}, lambda g: (e.geri_getir(s, y, g), self._geldi(y.metot.kod), self._sonraki()))
            elif ad == "sil_sunucuda":
                self._yap(lambda sunucu: sunucu.iste("metot_sil", jeton, kimlik=s["kimlik"], onceki_rev=s["rev"]),
                          lambda _c: (e.sunucudan_silindi(s["kimlik"]), self._sonraki()))
            else:                                    # sil_burada
                kod = y.metot.kod
                e.burada_sil(y)
                self.metot_silindi.emit(kod)
                self._sonraki()
        except Ertelendi as h:
            self._ertele(str(h))
            self._sonraki()

    def _indir(self, izler, sonra):
        izler, jeton = list(izler), self.oturum["jeton"]
        self._yap(lambda sunucu: {x: sunucu.dosya_al(jeton, x) for x in izler}, sonra)

    def _alindi(self, s, y, icerikler):
        # indirirken burada bir şey kaydedildiyse ya da yazılmaya başlandıysa üzerine yazılmaz; sonraki turda yeniden bakılır
        if y is not None and (self.mesgul_mu(y.metot.kod) or not self.e.ayni_mi(y)):
            raise Ertelendi("%s diğer bilgisayarda değişti. Buradaki değişiklikleri kaydedince ya da geri alınca eşitlenir." % y.metot.ad)
        self._geldi(self.e.al(s, y, icerikler))
        self._sonraki()

    def _geldi(self, kod):
        self._gelen.add(kod)
        self.metot_geldi.emit(kod)

    def _bitir(self, tamam=True):
        if tamam:
            self.son = time.localtime()
        if self.ertelenen:
            self._bekle = time.monotonic() + 10
        gelen, self._gelen = self._gelen, set()
        if gelen:
            self.metotlar_degisti.emit()
        self.durum_degisti.emit()
        QTimer.singleShot(0, self.bak)

    # ---- iki yerde de değişenler ----------------------------------------------------------
    def fark_yazisi(self, s, y):
        """Soruda gösterilecek: hangi hal ne zaman, nerede"""
        burada = max(d["mt"] for d in y.dosyalar.values()) / 1e9
        return time.strftime("%d.%m.%Y %H:%M", time.localtime(burada)), "%s, %s" % (s["bilgisayar"] or "diğer bilgisayar", zaman_yazisi(s["zaman"]))

    def yeni_ad(self, y):
        return self.e.bos_ad(y.metot.ad, self._sunucu_adlari)

    def karar_ver(self, s, y, karar):
        """karar: 'burada' | 'orada' (seçilmeyen önce Yedek klasörüne konur, sonra seçilen iki tarafa da yayılır) | 'ikisi'"""
        if self.calisiyor:
            self._ertele("%s: eşitleme sürüyor, birazdan yeniden sorulacak." % y.metot.ad)
            return
        self.sorulacak = [x for x in self.sorulacak if x[1] is not y]
        self._isler, self._toplam, self._yapilan, self._gelen = [], 1, 0, set()

        def yap(g):
            if self.mesgul_mu(y.metot.kod) or not self.e.ayni_mi(y):
                raise Ertelendi("%s bu arada değişti, yeniden sorulacak." % y.metot.ad)
            if karar == "ikisi":
                self.e.ikisi_kalsin(y, self.yeni_ad(y))
                self._geldi(y.metot.kod)
            elif karar == "burada":
                self.e.yedekle(y.metot.ad, "diğer bilgisayardaki", {a: g[d["sha"]] for a, d in s["dosyalar"].items()})
                self.e.burada_kalsin(y, s)
            else:
                buradaki = self.e.icerik(y)
                self.e.yedekle(y.metot.ad, "bu bilgisayardaki", {a: buradaki[d["sha"]] for a, d in y.dosyalar.items()})
                self._geldi(self.e.al(s, y, g))
            self._imza = None
            self._sonraki()
        self._indir({d["sha"] for d in s["dosyalar"].values()} if karar != "ikisi" else (), yap)

    # ---- kapanış ----------------------------------------------------------------------------
    def bosalt(self, sure=10):
        """Program kapanırken: kaydedilip henüz gitmeyenler için en çok 'sure' saniye beklenir. Yetişmezse sonraki açılışta gider."""
        son = time.monotonic() + sure
        self._bekle = 0
        while time.monotonic() < son and not self.hata and not self.ertelenen and not self.sorulacak and self.degisen_var():
            self.bak()
            QCoreApplication.processEvents(QEventLoop.ExcludeUserInputEvents)
            time.sleep(.02)

    def bitir(self):
        self._bitti = True
        self._zaman.stop()
        if self._is is not None:
            self._sunucu.kes()
            self._is.wait(15000)
