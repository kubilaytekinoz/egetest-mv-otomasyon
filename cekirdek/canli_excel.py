# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# CANLI EXCEL
# Programa yazılan değer, açık duran Excel penceresinde anında görünür (Windows'ta, Excel kuruluysa).
#
# Kayıt klasöründeki dosya açılmaz: Excel açtığı dosyayı kilitler, Kaydet çalışmazdı. Onun yerine geçici klasöre
# "CANLI ..." adında bir kopya yazılır, salt okunur açılır, hücreleri dışarıdan değiştirilir. Bakmak içindir;
# oraya elle yazılan geri alınmaz, kapanınca kopya silinir.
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

from PySide6.QtCore import QObject, Signal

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
    return "CANLI %s (sadece bakmak için).xlsx" % (re.sub(r'[\\/:*?"<>|\[\]]+', " ", ad).strip()[:80] or "Excel")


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


class CanliExcel(QObject):
    durum = Signal(str, str)       # 'acildi' | 'mesgul' | 'hazir' | 'kapandi' | 'hata', açıklama
    yeniden = Signal(str)          # rol: bir hücreye yazılamadı, dosyanın tamamı yeniden verilsin

    def __init__(self, baslat=None, klasor=None, parent=None):
        super().__init__(parent)
        self._baslat, self._kok = baslat or excel_baslat, klasor or KLASOR
        self._is, self._ip, self._dur = queue.Queue(), None, threading.Event()

    # ---- programın çağırdıkları (hiçbiri beklemez) ----
    def ac(self, rol, ad, ham, sifre=None, sayfa=None):
        """Dosyayı açar; açıksa yeni haliyle, aynı sayfa ve aynı yerde yeniden açar."""
        if self._ip is None:
            self._dur.clear()
            self._is = queue.Queue()
            self._ip = threading.Thread(target=self._calis, args=(self._is, self._dur), daemon=True)
            self._ip.start()
        self._is.put(("ac", rol, dosya_adi(ad), ham, sifre, sayfa))

    def yaz(self, rol, degerler, goster=None):
        """degerler: {(sayfa, hücre): sayı | yazı | None}. goster: (sayfa, hücre), Excel oraya gider."""
        self._is.put(("yaz", rol, dict(degerler), goster))

    def git(self, rol, sayfa):
        self._is.put(("git", rol, sayfa))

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
        sebep = ("kapandi", "")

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

        try:
            uyg = self._baslat()
            os.makedirs(self._kok, exist_ok=True)
            klasor = tempfile.mkdtemp(dir=self._kok)
            while True:
                try:
                    x = isler.get(timeout=2)
                except queue.Empty:
                    if kitaplar and not any(acik(r) for r in kitaplar):       # kullanıcı Excel'i kapattı
                        break
                    continue
                if x[0] == "kapat" or dur.is_set():
                    break
                rol = x[1]
                if x[0] == "ac":
                    self._dosya_ac(uyg, kitaplar, klasor, dene, *x[1:])
                    continue
                if rol not in kitaplar:
                    continue
                if not acik(rol):
                    del kitaplar[rol]
                    if not kitaplar:
                        break
                    continue
                k = kitaplar[rol]["kitap"]
                if x[0] == "git":
                    dene(lambda: k.Activate())
                    dene(lambda: k.Worksheets(x[2]).Activate())
                    continue
                try:
                    for (sayfa, hucre), v in x[2].items():
                        # başındaki tırnak: '1.11.2024' gibi yazıyı Excel tarihe çevirmesin (hücrede görünmez)
                        y = "'" + v if isinstance(v, str) else v
                        dene(lambda: setattr(k.Worksheets(sayfa).Range(hucre), "Value2", y))
                    if x[3]:
                        dene(lambda: k.Activate())
                        dene(lambda: uyg.Goto(k.Worksheets(x[3][0]).Range(x[3][1])))
                    dene(lambda: setattr(k, "Saved", True))                   # kapatırken 'kaydedilsin mi' diye sormasın
                except Exception:
                    if dur.is_set() or not acik(rol):
                        continue
                    self.yeniden.emit(rol)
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

    def _dosya_ac(self, uyg, kitaplar, klasor, dene, rol, ad, ham, sifre, sayfa):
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
        kitaplar[rol] = {"kitap": k}
        dene(lambda: setattr(uyg, "Visible", True))
        dene(lambda: setattr(uyg, "Calculation", -4105))               # otomatik hesap
        dene(lambda: uyg.CalculateFull())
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
