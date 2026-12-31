# -*- coding: utf-8 -*-
# Canlı Excel. Gerçek Excel yerine aynı komutları alan sahtesi kullanılır (Excel sadece Windows'ta var).
#   MV_BAKIR, MV_BAKIR_KK (şifresi MV_BAKIR_KK_SIFRE), isteğe bağlı MV_NO3     python testler/test_canli.py
import io, os, sys, tempfile, threading, time
import datetime as dt
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
G = tempfile.mkdtemp()
os.environ["EGETEST_MV_VERI"] = os.path.join(G, "veri")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from PySide6.QtWidgets import QApplication
from arayuz import metot_sayfasi as ms, matris_ekrani as me, geri_kazanim_ekrani as gkm, ara_kesinlik_ekrani as akm, kk_ekrani as kke
from arayuz.stil import QSS
from cekirdek import canli_excel as ce, metotlar as M
from cekirdek.ayarlar import Ayarlar
from cekirdek.personel import personel_ekle
from motor.excel_hesap import Hesaplayici
from motor.xlsx_paket import XlsxPaket

app = QApplication([]); app.setStyle("Fusion"); app.setStyleSheet(QSS)
sonuc, hatalar, uyarilar = [], [], []
sys.excepthook = lambda *a: (hatalar.append(a), sys.__excepthook__(*a))
threading.excepthook = lambda a: hatalar.append(a)
ms.hata_yaz = lambda *a: (hatalar.append(a), print("YAKALANAN", a[1]))
kke.sor = me.sor = gkm.sor = akm.sor = ms.sor = lambda *a, **k: True
ms.uyar = lambda _u, *a: uyarilar.append(a)


def kontrol(ad, ok, ek=""):
    sonuc.append(bool(ok)); print("TAMAM" if ok else "HATA ", ad, "" if ok else ek)


def bekle(kosul=lambda: False, sure=1.0):
    son = time.time() + sure
    while time.time() < son:
        app.processEvents(); time.sleep(.01)
        if kosul(): return True
    return False


class ComHatasi(Exception):
    def __init__(self, k): super().__init__(k); self.hresult, self.excepinfo = k, None


class Excel:
    """Sahte Excel: açılan dosyayı okur, hücreye yazılanı tutar"""
    son = None

    def __init__(self):
        Excel.son = self
        self.kitaplar, self.acilis, self.mesgul, self.kapandi, self.gidilen, self.yazilan, self.bozuk = [], [], False, False, None, 0, None
        self.ip = threading.get_ident()
        self.Workbooks = self

    def __setattr__(self, a, v):
        if a == "Visible": self._bak()
        object.__setattr__(self, a, v)

    def _bak(self):
        assert threading.get_ident() == self.ip, "başka iş parçacığından çağrıldı"
        if self.kapandi: raise ComHatasi(-2147023174)
        if self.mesgul: raise ComHatasi(-2147418111)

    @property
    def Count(self): return len(self.kitaplar)

    def Open(self, yol, _b, salt, _c, sifre, _y, _o):
        self._bak(); assert salt is True
        k = Kitap(self, yol, sifre); self.kitaplar.append(k); self.acilis.append(os.path.basename(yol)); return k

    def CalculateFull(self): self._bak()
    def Goto(self, r): self._bak(); self.gidilen = (r.sayfa, r.ref)
    def Quit(self): self.kapandi = True


class Kitap:
    def __init__(self, x, yol, sifre):
        self.x, self.yol = x, yol
        open(yol, "ab").close()
        p = XlsxPaket(yol, [sifre] if sifre else None)
        self.h, self.sayfalar, self.sifreli = Hesaplayici(p), set(p.sayfalar), open(yol, "rb").read(2) != b"PK"
        self.ActiveSheet = Sayfa(self, sorted(self.sayfalar)[0]); self.pencere = type("P", (), {"ScrollRow": 1, "ScrollColumn": 1})()

    @property
    def Name(self):
        self.x._bak()
        if self not in self.x.kitaplar: raise ComHatasi(-2147417848)
        return os.path.basename(self.yol)

    def Windows(self, _i): return self.pencere
    def Activate(self): self.x._bak()
    def Close(self, _k): self.x._bak(); self.x.kitaplar.remove(self)
    def Worksheets(self, ad): self.x._bak(); assert ad in self.sayfalar, ad; return Sayfa(self, ad)


class Sayfa:
    def __init__(self, k, ad): self.k, self.Name = k, ad
    def Activate(self): self.k.x._bak(); self.k.ActiveSheet = self
    def Range(self, ref): return Hucre(self.k, self.Name, ref)


class Hucre:
    def __init__(self, k, sayfa, ref): object.__setattr__(self, "k", k); object.__setattr__(self, "sayfa", sayfa); object.__setattr__(self, "ref", ref)

    def __setattr__(self, a, v):
        assert a == "Value2" and (v is None or isinstance(v, (int, float, str))) and not isinstance(v, dt.date), (a, v)
        x = self.k.x; x._bak()
        if x.bozuk == self.ref: x.bozuk = None; raise ComHatasi(-2146827284)
        if isinstance(v, str): assert v[0] == "'"; v = v[1:]
        assert (self.sayfa, self.ref) not in self.k.h.formuller, "formüllü hücreye yazıldı: %s!%s" % (self.sayfa, self.ref)
        x.yazilan += 1; self.k.h.sabitler[(self.sayfa, self.ref)] = v; self.k.h.sonuc.clear()


ms.MetotSayfasi.CANLI = lambda self: ce.CanliExcel(Excel, os.path.join(G, "canli"))
ms.MetotSayfasi.CANLI_VAR = True
ay = Ayarlar(); ay["kayit_klasoru"] = os.path.join(G, "kayit"); personel_ekle(ay, "Deneme Kişi", "DK")
SIF = os.environ.get("MV_BAKIR_KK_SIFRE")


def yakin(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)): return abs(a - b) <= 1e-9 * max(1, abs(a))
    return (str(a).strip() if a not in (None, "") else None) == (str(b).strip() if b not in (None, "") else None)


def ayni(kitap, yol, sifre=None):
    """Excel'de görünen ile kaydedilen dosya aynı mı"""
    h = Hesaplayici(XlsxPaket(yol, [sifre] if sifre else None))
    f = [(k, kitap.h.formuller.get(k), v) for k, v in h.formuller.items() if kitap.h.formuller.get(k) != v] + [k for k in kitap.h.formuller if k not in h.formuller]
    s = [(k, kitap.h.sabitler.get(k), h.sabitler.get(k)) for k in set(h.sabitler) | set(kitap.h.sabitler) if not yakin(kitap.h.sabitler.get(k), h.sabitler.get(k))]
    return f[:5] + s[:8]


def dur(s):
    """Gönderilecek ve işlenecek bir şey kalmayana kadar"""
    bekle(sure=.35); bekle(lambda: s.canli is None or s.canli._is.empty(), 10); bekle(sure=.15)


def sayfa(ad, mv, kk=None):
    m = M.metot_olustur(ad, None, "Su"); m.sablon_yukle("mv", mv)
    if kk: m.sablon_yukle("kk", kk, SIF)
    s = ms.MetotSayfasi(m, ay); s.resize(1366, 860); s.show(); bekle(sure=.3)
    return s, {e.tanim["id"]: e for e in s.veri_ekranlari}


s, E = sayfa("Bakır", os.environ["MV_BAKIR"], os.environ["MV_BAKIR_KK"])
loq, ta, tu, kk = (E[k] for k in ("loq", "ta1", "tu", "kk"))
s._goster(loq); bekle(sure=.3)
s.grab().save(os.path.join(G, "kapali.png"))
t = time.time(); s.canli_dugme.click(); t = time.time() - t
bekle(lambda: s.canli_dugme.text() == "Canlı Excel'i kapat", 10)
x = Excel.son
kontrol("açıldı, açık adımın sayfasında", x.acilis == ["CANLI Bakır (sadece bakmak için).xlsx"] and x.kitaplar[0].ActiveSheet.Name == "LOQ" and not s.degisiklik_var, (x.acilis, x.kitaplar[0].ActiveSheet.Name))
print("      açma hazırlığı %.2f sn" % t)
s.grab().save(os.path.join(G, "acik.png"))
kontrol("açmak kayıt klasörüne dosya koymuyor", not os.path.exists(s.belgeler["mv"].calisma_dosyasi_yolu()))
loq.tablo.item(2, 1).setText("0,0777"); t = time.time()
ok = bekle(lambda: .0777 in x.kitaplar[0].h.sabitler.values(), 5)
kontrol("yazılan değer Excel'de", ok and x.gidilen == ("LOQ", "D7") and len(x.acilis) == 1, (x.gidilen, x.acilis)); print("      gecikme %.2f sn, %d hücre yazıldı" % (time.time() - t, x.yazilan))
kontrol("sonuç Excel'de de aynı", yakin(x.kitaplar[0].h.deger("LOQ", "D16"), s.belgeler["mv"].deger("LOQ", "D16")))
loq.tablo.item(3, 1).setText("abc"); dur(s); loq.tablo.item(3, 1).setText("0,08"); dur(s)
kontrol("hatalı hücre düzelince gitti", x.kitaplar[0].h.deger("LOQ", "D8") == .08)

s._goster(ta); dur(s)
kontrol("adım değişince Excel de o sayfaya geçti", x.kitaplar[0].ActiveSheet.Name == "TA1")
ta.veri[(0, 0)][0] = .2999; ta._degisti(); dur(s)
kontrol("TA1 değeri ve ANOVA kopyası gitti", x.kitaplar[0].h.deger("TA1", "C6") == .2999 and x.kitaplar[0].h.deger("TA-ANOVA", "C4") == .2999 and len(x.acilis) == 1, x.acilis)
x.kitaplar[0].pencere.ScrollRow = 17
ta._kisi_ekle("DK"); [ta.veri.__setitem__((v, len(ta.analistler) - 1), [q * 1.01 for q in ta.veri[(v, 0)]]) for v in range(3)]; ta._yeniden_diz(); ta._degisti(); dur(s)
kontrol("kişi eklenince kopya yeniden açıldı, aynı yerde", len(x.acilis) == 2 and len(x.kitaplar) == 1 and x.kitaplar[0].pencere.ScrollRow == 17 and x.kitaplar[0].ActiveSheet.Name == "TA1", (x.acilis, x.kitaplar[0].pencere.ScrollRow))
s._goster(tu); dur(s); tu.veri[(1, 0)][0] = .987; tu._degisti(); dur(s)
s.kaydet(); dur(s)
kontrol("Excel açıkken kaydedildi", not s.degisiklik_var, s.durum.text())
kontrol("Excel'de görünen = kaydedilen dosya", not ayni(x.kitaplar[0], s.belgeler["mv"].calisma_dosyasi_yolu()), ayni(x.kitaplar[0], s.belgeler["mv"].calisma_dosyasi_yolu()))
n = len(x.acilis); s._goster(kk); dur(s)
kontrol("kart kendi penceresinde, şifreli açıldı", len(x.kitaplar) == 2 and x.kitaplar[1].sifreli == bool(SIF) and x.kitaplar[1].ActiveSheet.Name == "veriler", x.acilis)
kk.satir_ekle(1); kk.sonraki[-1].update(x=.97, kisa="DK", tarih=dt.date(2026, 2, 1), aciklama="1.02.2026"); kk._tablolari_kur(); kk._degisti(); dur(s)
s.kaydet(); dur(s)
kontrol("kart: görünen = kaydedilen", not ayni(x.kitaplar[-1], s.belgeler["kk"].calisma_dosyasi_yolu(), SIF), ayni(x.kitaplar[-1], s.belgeler["kk"].calisma_dosyasi_yolu(), SIF))

mv = lambda: next(k for k in x.kitaplar if "kart" not in k.yol.lower())
s._goster(loq); dur(s); x.mesgul = True
loq.tablo.item(2, 1).setText("0,0555"); ok = bekle(lambda: s.canli_dugme.text() == "Excel bekleniyor...", 5)
kontrol("kullanıcı hücredeyken bekliyor", ok); x.mesgul = False
kontrol("çıkınca yazılıyor", bekle(lambda: mv().h.deger("LOQ", "D7") == .0555 and s.canli_dugme.text() == "Canlı Excel'i kapat", 5))
n = len(x.acilis); x.bozuk = "D7"; loq.tablo.item(2, 1).setText("0,0666"); dur(s); dur(s)
kontrol("yazılamayan hücrede dosya baştan veriliyor", len(x.acilis) == n + 1 and mv().h.deger("LOQ", "D7") == .0666)
s.geri_al(); dur(s)
kontrol("Geri al Excel'de de geri alıyor", mv().h.deger("LOQ", "D7") == .0777, mv().h.deger("LOQ", "D7"))
klasor = os.path.dirname(x.kitaplar[0].yol); x.kitaplar.clear()
kontrol("kullanıcı Excel'i kapatınca düğme eski haline dönüyor", bekle(lambda: s.canli is None, 6) and s.canli_dugme.text() == "Excel'de canlı göster" and x.kapandi and not os.path.exists(klasor) and not uyarilar, uyarilar)
s.canli_dugme.click(); bekle(lambda: s.canli_dugme.text() == "Canlı Excel'i kapat", 10); y = Excel.son
kontrol("yeniden açılıyor", y is not x and len(y.kitaplar) == 1)
s.canli_dugme.click(); bekle(sure=.3)
kontrol("düğmeyle kapanıyor", y.kapandi and s.canli is None and not os.listdir(os.path.join(G, "canli")))


def yok(): raise ce.ExcelYok("Bu bilgisayarda Excel bulunamadı.")


ms.MetotSayfasi.CANLI = lambda self: ce.CanliExcel(yok, os.path.join(G, "canli"))
s.canli_dugme.click(); bekle(lambda: bool(uyarilar), 5)
kontrol("Excel yoksa söylüyor", uyarilar == [("Excel'de gösterilemiyor", "Bu bilgisayarda Excel bulunamadı.")] and s.canli is None and not s.degisiklik_var)

if os.environ.get("MV_NO3"):
    ms.MetotSayfasi.CANLI = lambda self: ce.CanliExcel(Excel, os.path.join(G, "canli"))
    s, E = sayfa("Nitrat", os.environ["MV_NO3"]); s.canli_dugme.click(); bekle(lambda: s.canli_dugme.text() == "Canlı Excel'i kapat", 10); x = Excel.son
    for i, e in enumerate(s.veri_ekranlari): s._goster(e); dur(s)
    kontrol("nitrat: bütün adımlar gezildi, yeniden açılmadı", len(x.acilis) == 1 and x.kitaplar[0].ActiveSheet.Name == "BELİRSİZLİK", x.acilis)
    g = E["geri_kazanim_2"]; s._goster(g); g.veri[(0, 0)][0] = .15; g._degisti(); dur(s); s.kaydet(); dur(s)
    kontrol("nitrat: görünen = kaydedilen", not ayni(x.kitaplar[0], s.belgeler["mv"].calisma_dosyasi_yolu()), ayni(x.kitaplar[0], s.belgeler["mv"].calisma_dosyasi_yolu()))
    s.canli_kapat()
kontrol("beklenmeyen hata yok", not hatalar, hatalar[:2])
print("\nSONUÇ:", "hepsi tamam" if all(sonuc) else "%d HATA" % sonuc.count(False)); print("ekranlar:", G)
