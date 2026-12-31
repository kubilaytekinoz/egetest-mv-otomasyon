# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# CANLI EXCEL
# Programa yazılan değer, açık duran Excel penceresinde anında görünür (Windows'ta, Excel kuruluysa).
# Excel'de elle değiştirilen hücre de programa geçer (sadece programda karşılığı olanlar).
#
# Kayıt klasöründeki dosya açılmaz: Excel açtığı dosyayı kilitler, Kaydet çalışmazdı. Onun yerine geçici klasöre
# "CANLI ..." adında bir kopya yazılır, salt okunur açılır, hücreleri dışarıdan değiştirilir. Kaydetmek programdan
# yapılır; kapanınca kopya silinir.
#
# Elle değişiklik: açık sayfa düzenli okunur, programın son bıraktığı halle karşılaştırılır ('temel'). Fark 'elle'
# sinyaliyle programa gider; program almadığını 'geri' ile eski haline döndürür (arayuz/metot_sayfasi.py).
#
# Excel'le ayrı bir iş parçacığı konuşur: Excel açılırken ya da kullanıcı bir hücrenin içindeyken program donmaz.
# Kullanıcının açık olan başka Excel dosyalarına dokunulmasın diye kendi Excel'ini başlatır.
# ---------------------------------------------------------------------------
import os
import queue
import re
import shutil
import sys
import tempfile
import threading
import time

from PySide6.QtCore import QObject, Signal

from .gunluk import hata_yaz

KLASOR = os.path.join(tempfile.gettempdir(), "EgetestMV_canli")
# kullanıcı hücreye yazarken Excel dışarıyı dinlemez; biraz sonra yeniden denenir
MESGUL = {-2147418111, -2147417846, -2146777998}


class ExcelYok(Exception):
    pass


def destekli():
    return sys.platform.startswith("win")


def excel_baslat():
    """Yeni bir Excel programı (Windows COM). Testlerde yerine sahtesi konur."""
    try:
        import pythoncom
        import win32com.client.dynamic as dinamik
    except ImportError:
        raise ExcelYok("Excel bağlantısı bu programda yok.")
    pythoncom.CoInitialize()
    try:
        x = pythoncom.CoCreateInstance("Excel.Application", None, pythoncom.CLSCTX_LOCAL_SERVER, pythoncom.IID_IDispatch)
    except pythoncom.com_error:
        raise ExcelYok("Bu bilgisayarda Excel bulunamadı.")
    return dinamik.Dispatch(x)


def _kod(h):
    k = getattr(h, "hresult", None)
    ek = getattr(h, "excepinfo", None)
    return {k, ek[5] if ek and len(ek) > 5 else None}


def dosya_adi(ad):
    return "CANLI %s.xlsx" % (re.sub(r'[\\/:*?"<>|\[\]]+', " ", ad).strip()[:80] or "Excel")


def korumasiz(ham):
    """Kopyadaki sayfa koruması kalkar; yoksa Excel kilitli hücreye dışarıdan da yazdırmaz."""
    import io
    import zipfile
    cikti = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(ham)) as z, zipfile.ZipFile(cikti, "w", zipfile.ZIP_DEFLATED) as y:
        for i in z.infolist():
            b = z.read(i)
            if i.filename.startswith("xl/worksheets/"):
                b = re.sub(rb"<sheetProtection\b[^>]*?(/>|>\s*</sheetProtection>)", b"", b)
            y.writestr(i, b)
    return cikti.getvalue()


SATIR, SUTUN, ARA = 400, 100, .7        # sayfanın okunan bölümü; iki okuma arası (saniye)


def _harf(n):
    h = ""
    while n:
        n, k = divmod(n - 1, 26)
        h = chr(65 + k) + h
    return h


def _formul_mu(f):
    return isinstance(f, str) and f.startswith("=")


def sayfa_oku(kitap, sayfa):
    """({hücre: değer}, {hücre: formül ya da yazı}): sayfanın dolu hücreleri, iki seferde topluca"""
    s = kitap.Worksheets(sayfa)
    u = s.UsedRange
    r = max(2, min(SATIR, u.Row + u.Rows.Count - 1))
    c = max(2, min(SUTUN, u.Column + u.Columns.Count - 1))
    a = s.Range("A1:%s%d" % (_harf(c), r))
    return tuple({"%s%d" % (_harf(j), i): v for i, sat in enumerate(blok, 1) for j, v in enumerate(sat, 1) if v not in (None, "")}
                 for blok in (a.Value2, a.Formula))


def farklar(temel, simdi):
    """({hücre: (yeni değer, eskiden dolu muydu, formül müydü)}, satır / sütun mu eklendi)"""
    (d0, f0), (d1, f1) = temel, simdi
    out, kayan = {}, 0
    for h in d0.keys() | d1.keys() | f0.keys() | f1.keys():
        eski, yeni = f0.get(h), f1.get(h)
        if _formul_mu(eski):
            if yeni != eski:
                out[h] = (d1.get(h), True, True)
                kayan += _formul_mu(yeni)
        elif d0.get(h) != d1.get(h) or _formul_mu(yeni):
            out[h] = (d1.get(h), h in d0, False)
    return out, kayan >= 3


class CanliExcel(QObject):
    durum = Signal(str, str)       # 'acildi' | 'mesgul' | 'hazir' | 'kapandi' | 'hata', açıklama
    yeniden = Signal(str, bool)    # rol, elle mi: hücreye yazılamadı ya da elle satır / sütun eklendi; dosyanın tamamı yeniden verilsin
    elle = Signal(str, object)       # rol, {(sayfa, hücre): (yeni değer, eskiden dolu muydu, formül müydü)}

    def __init__(self, baslat=None, klasor=None, parent=None):
        super().__init__(parent)
        self._baslat, self._kok = baslat or excel_baslat, klasor or KLASOR
        self._is, self._ip, self._dur = queue.Queue(), None, threading.Event()

    # ---- programın çağırdıkları (hiçbiri beklemez) ----
    def ac(self, rol, ad, ham, sifre=None, sayfa=None, sayfalar=()):
        """Dosyayı açar; açıksa yeni haliyle, aynı sayfa ve aynı yerde yeniden açar. sayfalar: elle değişikliğe bakılacaklar"""
        if self._ip is None:
            self._dur.clear()
            self._is = queue.Queue()
            self._ip = threading.Thread(target=self._calis, args=(self._is, self._dur), daemon=True)
            self._ip.start()
        self._is.put(("ac", rol, dosya_adi(ad), ham, sifre, sayfa, tuple(sayfalar)))

    def yaz(self, rol, degerler, goster=None):
        """degerler: {(sayfa, hücre): sayı | yazı | None}. goster: (sayfa, hücre), Excel oraya gider."""
        self._is.put(("yaz", rol, dict(degerler), goster))

    def git(self, rol, sayfa):
        self._is.put(("git", rol, sayfa))

    def geri(self, rol, degerler):
        """Alınmayan elle değişiklikler. Formülse formülü, değilse verilen değer (yoksa açılıştaki) geri konur."""
        self._is.put(("geri", rol, dict(degerler)))

    def mesaj(self, yazi):
        """Excel'in altındaki durum çubuğunda birkaç saniye görünür"""
        self._is.put(("mesaj", None, yazi))

    def calisiyor(self):
        return self._ip is not None

    def kapat(self, bekle=0):
        ip, self._ip = self._ip, None
        if ip:
            self._dur.set()
            self._is.put(("kapat",))
            if bekle:
                ip.join(bekle)

    # ---- iş parçacığı ----
    def _calis(self, isler, dur):
        kitaplar, uyg, klasor = {}, None, None
        sebep, mesaj_sonu = ("kapandi", ""), None

        def dene(f):
            """Excel meşgulse yeniden dener; başka hatayı olduğu gibi bırakır"""
            sayac = 0
            while True:
                try:
                    v = f()
                    if sayac > 3:
                        self.durum.emit("hazir", "")
                    return v
                except Exception as h:
                    if dur.is_set() or not (_kod(h) & MESGUL or (isinstance(h, AttributeError) and sayac < 20)):
                        raise
                    sayac += 1
                    if sayac == 4:
                        self.durum.emit("mesgul", "")
                    dur.wait(.25)

        def acik(rol):
            try:
                dene(lambda: kitaplar[rol]["kitap"].Name)
                return True
            except Exception:
                return False

        def okunamadi(k, h):
            """Tek yön çalışmaya devam eder; üst üste olursa bir kez söylenir, nedeni günlüğe yazılır"""
            k["okunamadi"] = k.get("okunamadi", 0) + 1
            if k["okunamadi"] == 5:
                hata_yaz(type(h), h, h.__traceback__)
                self.durum.emit("okunamiyor", "Excel'deki elle değişiklikler okunamıyor; değerleri programdan girin.")

        def bak(rol):
            """Elle değişen hücreleri programa bildirir. Excel meşgulse sessizce geçer, bir sonrakinde bakar."""
            k = kitaplar[rol]
            try:
                acik_sayfa = k["kitap"].ActiveSheet.Name
                bakilacak, k["onceki"] = {acik_sayfa, k.get("onceki")} - {None}, acik_sayfa     # değiştirip hemen başka sayfaya geçmiş olabilir
                hepsi = {}
                for s in bakilacak & k["temel"].keys():
                    yeni = sayfa_oku(k["kitap"], s)
                    fark, kaydi = farklar(k["temel"][s], yeni)
                    if kaydi:
                        k["temel"] = {}                                # yeniden açılana kadar bakma
                        self.yeniden.emit(rol, True)
                        return
                    for h, x in fark.items():
                        d, f = k["temel"][s]
                        (d.__setitem__(h, x[0]) if x[0] is not None else d.pop(h, None))
                        if not x[2]:                                   # formüllüde temel formül kalır ki geri konabilsin
                            f.pop(h, None)
                        hepsi[(s, h)] = x
                if hepsi:
                    k["kitap"].Saved = True
                    hepsi = {c: x for c, x in hepsi.items() if not x[2] or c not in k["bildirilen"]}
                    k["bildirilen"] |= {c for c, x in hepsi.items() if x[2]}
                    if hepsi:
                        self.elle.emit(rol, hepsi)
                k["okunamadi"] = 0
            except Exception as h:
                if not _kod(h) & MESGUL:
                    okunamadi(k, h)

        def koy(k, sayfa, hucre, v, zorla=False):
            a = k["kitap"].Worksheets(sayfa).Range(hucre)
            d, f = k["temel"].get(sayfa, ({}, {}))
            simdi = dene(lambda: a.Value2)
            if not zorla and not _formul_mu(f.get(hucre)) and simdi != d.get(hucre):
                return                                                 # kullanıcı az önce elle değiştirmiş; önce o okunsun
            if simdi != v or dene(lambda: a.HasFormula):               # aynıysa yazılmaz: Excel'in geri al listesi silinmesin
                # başındaki tırnak: '1.11.2024' gibi yazıyı Excel tarihe çevirmesin (hücrede görünmez)
                y = "'" + v if isinstance(v, str) else v
                dene(lambda: setattr(a, "Value2", y))
                simdi = dene(lambda: a.Value2)
            (d.__setitem__(hucre, simdi) if simdi not in (None, "") else d.pop(hucre, None))
            f.pop(hucre, None)

        try:
            uyg = self._baslat()
            os.makedirs(self._kok, exist_ok=True)
            klasor = tempfile.mkdtemp(dir=self._kok)
            while True:
                try:
                    x = isler.get(timeout=ARA)
                except queue.Empty:
                    if kitaplar and not any(acik(r) for r in kitaplar):       # kullanıcı Excel'i kapattı
                        break
                    for r in kitaplar:
                        bak(r)
                    if mesaj_sonu and time.time() > mesaj_sonu:
                        mesaj_sonu = None
                        dene(lambda: setattr(uyg, "StatusBar", False))
                    continue
                if x[0] == "kapat" or dur.is_set():
                    break
                rol = x[1]
                if x[0] == "mesaj":
                    if kitaplar:
                        dene(lambda: setattr(uyg, "StatusBar", x[2]))
                        mesaj_sonu = time.time() + 12
                    continue
                if x[0] == "ac":
                    if rol in kitaplar and acik(rol):
                        bak(rol)
                    self._dosya_ac(uyg, kitaplar, klasor, dene, okunamadi, *x[1:])
                    continue
                if rol not in kitaplar:
                    continue
                if not acik(rol):
                    del kitaplar[rol]
                    if not kitaplar:
                        break
                    continue
                kk, k = kitaplar[rol], kitaplar[rol]["kitap"]
                if x[0] == "git":
                    dene(lambda: k.Activate())
                    dene(lambda: k.Worksheets(x[2]).Activate())
                    continue
                try:
                    if x[0] == "geri":
                        for (sayfa, hucre), v in x[2].items():
                            f = kk["temel"].get(sayfa, ({}, {}))[1].get(hucre)
                            if _formul_mu(f):
                                dene(lambda: setattr(k.Worksheets(sayfa).Range(hucre), "Formula", f))
                            else:
                                koy(kk, sayfa, hucre, v, True)
                            kk["bildirilen"].discard((sayfa, hucre))
                        dene(lambda: setattr(k, "Saved", True))
                        continue
                    for (sayfa, hucre), v in x[2].items():
                        koy(kk, sayfa, hucre, v)
                    if x[3]:
                        dene(lambda: k.Activate())
                        dene(lambda: uyg.Goto(k.Worksheets(x[3][0]).Range(x[3][1])))
                    dene(lambda: setattr(k, "Saved", True))                   # kapatırken 'kaydedilsin mi' diye sormasın
                except Exception:
                    if dur.is_set() or not acik(rol):
                        continue
                    self.yeniden.emit(rol, False)
        except ExcelYok as h:
            sebep = ("hata", str(h))
        except Exception as h:
            if not dur.is_set():
                sebep = ("hata", "Excel'e bağlanılamadı (%s)." % h)
        finally:
            for r in list(kitaplar):
                try:
                    kitaplar[r]["kitap"].Close(False)
                except Exception:
                    pass
            try:
                if uyg is not None and not uyg.Workbooks.Count:       # kullanıcı bu pencerede başka dosya açtıysa kalsın
                    uyg.Quit()
            except Exception:
                pass
            kitaplar = uyg = None                                      # COM nesneleri bu iş parçacığında bırakılır
            if klasor:
                shutil.rmtree(klasor, ignore_errors=True)
            if not dur.is_set():
                self._ip = None
                self.durum.emit(*sebep)

    def _dosya_ac(self, uyg, kitaplar, klasor, dene, okunamadi, rol, ad, ham, sifre, sayfa, sayfalar):
        yer, ilk = None, not kitaplar
        if rol in kitaplar:
            k = kitaplar.pop(rol)["kitap"]
            try:                                                       # yeniden açınca aynı sayfa, aynı satır görünsün
                p = k.Windows(1)
                yer = (k.ActiveSheet.Name, p.ScrollRow, p.ScrollColumn)
            except Exception:
                pass
            try:
                dene(lambda: k.Close(False))
            except Exception:
                pass
        yol = os.path.join(klasor, ad)
        with open(yol, "wb") as f:
            f.write(ham)
        dene(lambda: setattr(uyg, "DisplayAlerts", False))
        try:
            # dosya, bağlantılar güncellenmesin, salt okunur, biçim, şifre, yazma şifresi, 'salt okunur önerilir' sorusu çıkmasın
            k = dene(lambda: uyg.Workbooks.Open(yol, 0, True, 5, sifre or "", "", True))
        finally:
            dene(lambda: setattr(uyg, "DisplayAlerts", True))
        kitaplar[rol] = {"kitap": k, "temel": {}, "bildirilen": set()}
        dene(lambda: setattr(uyg, "Visible", True))
        dene(lambda: setattr(uyg, "Calculation", -4105))               # otomatik hesap
        dene(lambda: uyg.CalculateFull())
        try:
            kitaplar[rol]["temel"] = {s: dene(lambda: sayfa_oku(k, s)) for s in sayfalar}
        except Exception as h:                                         # elle değişiklik okunamaz ama programdan Excel'e yine gider
            kitaplar[rol]["okunamadi"] = 4
            okunamadi(kitaplar[rol], h)
        try:
            uyg.UserControl = True
            if ilk and not yer and destekli():                         # ilk açılışta Excel penceresi öne gelsin
                import ctypes
                ctypes.windll.user32.SetForegroundWindow(int(uyg.Hwnd))
        except Exception:
            pass
        try:
            s = yer[0] if yer else sayfa
            if s:
                k.Worksheets(s).Activate()
            if yer:
                k.Windows(1).ScrollRow, k.Windows(1).ScrollColumn = yer[1], yer[2]
        except Exception:
            pass                                                       # görünüm; sayfa adı değişmişse ilk sayfada kalsın
        dene(lambda: setattr(k, "Saved", True))
        self.durum.emit("acildi", "ilk" if ilk and not yer else "")
