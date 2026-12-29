# -*- coding: utf-8 -*-
# Güncelleme testi (lab dosyası gerekmez):  python testler/test_guncelleme.py
import functools, hashlib, http.server, json, os, sys, tempfile, threading, time
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
G = tempfile.mkdtemp()
os.environ["EGETEST_MV_VERI"] = os.path.join(G, "veri")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from PySide6.QtWidgets import QApplication, QDialog
from arayuz import ana_pencere as ap
from arayuz.guncelleme_penceresi import GuncellemePenceresi
from arayuz.parcalar import fontlari_yukle
from arayuz.stil import QSS
from cekirdek import guncelleme as gn
from cekirdek.ayarlar import Ayarlar

app = QApplication([])
app.setStyle("Fusion")
fontlari_yukle()
app.setStyleSheet(QSS)
sonuc, hatalar = [], []
sys.excepthook = lambda *a: (hatalar.append(a), sys.__excepthook__(*a))


def kontrol(ad, ok, ek=""):
    sonuc.append(bool(ok))
    print("TAMAM" if ok else "HATA ", ad, ek)


def bekle(kosul, sure=10):
    son = time.time() + sure
    while time.time() < son and not kosul():
        app.processEvents()
        time.sleep(.02)
    return kosul()


Y = os.path.join(G, "yayin"); os.makedirs(Y)
yeni = os.urandom(3_000_000)
class Sessiz(http.server.SimpleHTTPRequestHandler):
    def log_message(self, *a): pass
srv = http.server.ThreadingHTTPServer(("127.0.0.1", 0), functools.partial(Sessiz, directory=Y))
threading.Thread(target=srv.serve_forever, daemon=True).start()
os.environ["no_proxy"] = os.environ["NO_PROXY"] = "127.0.0.1"
os.environ["EGETEST_MV_GUNCELLEME"] = "http://127.0.0.1:%d/" % srv.server_port


def yayinla(surum="9.1.0", **k):
    b = {"surum": surum, "dosya": "EgetestMV.exe", "boyut": len(yeni), "sha256": hashlib.sha256(yeni).hexdigest(),
         "notlar": ["Word raporu programdan dolduruluyor.", "Küçük düzeltmeler."], **k}
    json.dump(b, open(os.path.join(Y, "surum.json"), "w"))
    open(os.path.join(Y, "EgetestMV.exe"), "wb").write(yeni)


exe = os.path.join(G, "Egetest MV.exe")
sys.executable, sys.frozen = exe, True
def eski_exe():
    open(exe, "wb").write(b"eski")

kontrol("sürüm karşılaştırma", gn.yeni_mi("3.10.0", "3.9.9") and not gn.yeni_mi("3.6.0", "3.6.0") and not gn.yeni_mi("3.5.9", "3.6.0"))
ay = Ayarlar()
ay["sunucusuz"] = True          # giriş ekranı ayrı denenir: test_sunucu.py
w = ap.AnaPencere(ay); w.resize(1366, 768); w.show()
et, dg = w.esit_ekrani.surum_etiket, w.esit_ekrani.surum_dugme
kontrol("yayın yokken", (w.guncellemeye_bak(True), bekle(lambda: "bulunamadı" in et.text()))[1] and dg.isEnabled(), et.text())
yayinla(ap.SURUM)
w.guncellemeye_bak(True)
kontrol("en güncel", bekle(lambda: "en güncel" in et.text()) and w.guncelle_dugme.isHidden(), et.text())
yayinla(dosya="..\\kotu.exe")
w.guncellemeye_bak(True)
kontrol("geçersiz bilgi reddediliyor", bekle(lambda: "okunamadı" in et.text()), et.text())
yayinla()
w.guncellemeye_bak()
kontrol("yeni sürüm menüde görünüyor", bekle(lambda: not w.guncelle_dugme.isHidden()), w.guncelle_dugme.text())
w.esit_dugme.click(); app.processEvents(); kontrol("sayfada Güncelle düğmesi", dg.text() == "Güncelle" and dg.isVisible()); w.grab().save(os.path.join(G, "ayar.png"))

b = gn.son_surum()
eski_exe()
p = GuncellemePenceresi(b, ap.SURUM, lambda: False, w); p.show(); p._basla()
kontrol("kaydetmekten vazgeçince indirmiyor", p.indirici is None)
p.once = lambda: True; app.processEvents(); p.grab().save(os.path.join(G, "pencere.png"))
p._basla(); bekle(lambda: p.result() == QDialog.Accepted)
kontrol("indirildi ve yerine kondu", open(exe, "rb").read() == yeni and open(exe + ".eski", "rb").read() == b"eski")
kontrol("eskisi temizleniyor", gn.artiklari_sil() and os.listdir(os.path.dirname(exe)).count("Egetest MV.exe.eski") == 0)

eski_exe()
yayinla(sha256="0" * 64)
p = GuncellemePenceresi(gn.son_surum(), ap.SURUM, lambda: True, w); p.show(); p._basla(); bekle(lambda: "bozuk" in p.durum.text())
kontrol("bozuk indirme kullanılmıyor", open(exe, "rb").read() == b"eski" and p.tamam.isEnabled() and not os.path.exists(exe + ".yeni"), p.durum.text())
p.adjustSize(); app.processEvents(); p.grab().save(os.path.join(G, "hata.png")); p.reject()
yayinla()
p = GuncellemePenceresi(gn.son_surum(), ap.SURUM, lambda: True, w); p.show(); p._basla(); p.reject()
bekle(lambda: p.indirici is None)
kontrol("vazgeçilebiliyor", open(exe, "rb").read() == b"eski" and not os.path.exists(exe + ".yeni") and p.result() != QDialog.Accepted)
asil = os.rename
def bozuk(a, c):
    if a.endswith(".yeni"):
        raise PermissionError
    asil(a, c)
gn.os.rename = bozuk
p = GuncellemePenceresi(gn.son_surum(), ap.SURUM, lambda: True, w); p.show(); p._basla(); bekle(lambda: "yerine konamadı" in p.durum.text())
gn.os.rename = asil
kontrol("yerine konamazsa eski program duruyor", open(exe, "rb").read() == b"eski", p.durum.text())
srv.shutdown(); srv.server_close()
w._yeni_surum = None; w.guncellemeye_bak(True)
kontrol("internet yokken", bekle(lambda: "ulaşılamadı" in et.text()), et.text())
w._bakici.wait()
kontrol("beklenmeyen hata yok", not hatalar)
print("\nSONUÇ:", "hepsi tamam" if all(sonuc) else "%d HATA" % sonuc.count(False)); print("ekranlar:", G)
