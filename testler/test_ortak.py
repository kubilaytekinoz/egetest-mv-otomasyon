# -*- coding: utf-8 -*-
# Ortak çalışma: admin görev açar, analist gönderir, admin geri gönderir / alır.  MV_BAKIR=<Excel> python testler/test_ortak.py
# İki kişi, iki ayrı ayar klasörü, tek ortak klasör; cihaz dosyaları burada üretilir.
import datetime as dt, json, os, sys, tempfile, time
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
G = tempfile.mkdtemp()
A, B, BULUT = (os.path.join(G, x) for x in ("admin", "analist", "OneDrive"))
os.makedirs(os.path.join(BULUT, "Başka işler")); open(os.path.join(BULUT, "Başka işler", "liste.txt"), "w").write("dokunma")
os.environ["EGETEST_MV_VERI"] = A
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from PySide6.QtCore import QMimeData, QPointF, Qt, QUrl
from PySide6.QtGui import QDropEvent
from PySide6.QtWidgets import QApplication, QFileDialog, QPushButton
from arayuz import ana_pencere as ap, ayarlar_ekrani as ae, cihaz_penceresi as cp, gorevler as gv, metot_sayfasi as ms
from arayuz.parcalar import fontlari_yukle
from arayuz.stil import QSS
from cekirdek import metotlar as M, ortak as o
from cekirdek.ayarlar import Ayarlar
from cekirdek.personel import personel_ekle

app = QApplication([]); app.setStyle("Fusion"); fontlari_yukle(); app.setStyleSheet(QSS)
sonuc, hatalar, uyarilar = [], [], []
sys.excepthook = lambda *a: (hatalar.append(a), sys.__excepthook__(*a))
for m in (ap, ae, cp, gv, ms):
    m.uyar = lambda _u, b, x: uyarilar.append((b, x))
for m in (ae, gv, ms):
    m.sor = lambda *a, **k: True


def kontrol(ad, ok, ek=""):
    sonuc.append(bool(ok)); print("TAMAM" if ok else "HATA ", ad, ek)


def bekle(n=10):
    for _ in range(n):
        app.processEvents(); time.sleep(.03)


def bak(p):
    """20 saniyelik nöbeti beklemeden klasöre baktırır"""
    p._ortaga_bak(); p._nobetci.wait(5000); bekle(4)
    if p._nobetci.isRunning(): p._nobetci.wait()
    p._ortaga_bak(); p._nobetci.wait(5000); bekle(4)


def csv(ad, satirlar):
    y = os.path.join(G, ad)
    open(y, "w", encoding="utf-16", newline="").write("\r\n".join(["Sample name\tA484\tConcentration"] + ["%s\t%s\t%s" % s for s in satirlar]) + "\r\n")
    return y


def otomatik(sinif, islem, resim=None):
    """Açılan pencerede islem yapılır, sonra kapanır"""
    def ex(p):
        p.show(); bekle(3); islem(p); bekle(3)
        if resim: p.grab().save(os.path.join(G, resim))
        p.close()
    sinif.exec = ex


dugme = lambda w, yazi: [d for d in w.findChildren(QPushButton) if d.text() == yazi and not d.isHidden()]
LOQ = csv("BakirXLOQ_7_9_2026_1_31_42_PM.csv", [("X_LOQ %d" % (i + 1) if i else "", "0.08", "%.3f" % (.096 + i * .001)) for i in range(5)])
TU = csv("BakirXTU1_7_13_2026_1_32_31_PM.csv", [("X_TU1 0.3ppm 1", "0.2", "0.289")])

# ---- admin kurar ----
aa = Ayarlar(); aa["kayit_klasoru"] = os.path.join(G, "kayit")
for ad, k in (("Admin Bir", "AB"), ("Analist İki", "Aİ"), ("Analist Üç", "AÜ")):
    personel_ekle(aa, ad, k)
met = M.metot_olustur("Bakır", None, "Su"); met.sablon_yukle("mv", os.environ["MV_BAKIR"])
pa = ap.AnaPencere(aa); pa.resize(1366, 860); pa.show(); bekle()
kontrol("ortak klasör yokken program eskisi gibi", pa.gorev_dugme.isHidden() and pa._tepsi is None and not pa._nobet.isActive() and app.quitOnLastWindowClosed())
QFileDialog.getExistingDirectory = staticmethod(lambda *a, **k: BULUT)
otomatik(gv.KisiSecme, lambda p: (p.kutu.setCurrentIndex(p.kutu.findData("AB")), setattr(p, "secilen", True)), "p_kisi.png")
pa._sec(None); pa.ayarlar_ekrani._ortak_sec(); bekle()
kontrol("EgetestMV açıldı, başka dosyaya dokunulmadı", sorted(os.listdir(BULUT)) == ["Başka işler", "EgetestMV"] and open(os.path.join(BULUT, "Başka işler", "liste.txt")).read() == "dokunma")
kontrol("kuran admin, Görevler göründü", pa.gorev_ekrani.admin_mi() and not pa.gorev_dugme.isHidden() and not pa.yeni_dugme.isHidden())
pa.grab().save(os.path.join(G, "ayar.png"))

# ---- görev ----
def gorev(p):
    kontrol("kişi seçilmeden görev açılmıyor", not p.tamam.isEnabled())
    p.kutular["Aİ"].setChecked(True); p.kutular["AÜ"].setChecked(True); p.yazi.setPlainText("0,1 mg/L, 5 okuma"); p.secilen = True
otomatik(gv.GorevAcma, gorev, "p_gorev.png")
pa._sec("__gorev__"); dugme(pa.gorev_ekrani, "Görev aç")[0].click(); bak(pa)
kontrol("iki kişiye iki görev", [(g["kisa"], g["durum"]) for g in pa.gorev_ekrani.gorevler] in ([("AÜ", "bekliyor"), ("Aİ", "bekliyor")], [("Aİ", "bekliyor"), ("AÜ", "bekliyor")]))

# ---- analistin bilgisayarı ----
os.environ["EGETEST_MV_VERI"] = B
ab = Ayarlar(); pb = ap.AnaPencere(ab); pb.resize(1200, 760); pb.show(); bildirim = []; pb.bildir = lambda y: bildirim.append(y)
otomatik(gv.KisiSecme, lambda p: (p.kutu.setCurrentIndex(p.kutu.findData("Aİ")), setattr(p, "secilen", True)))
pb.ayarlar_ekrani._ortak_sec(); bak(pb)
kontrol("analist sadece kendi işini görüyor", pb.yeni_dugme.isHidden() and pb.personel_dugme.isHidden() and pb.gorev_ekrani.ac_dugme.isHidden() and pb.gorev_dugme.text() == "Görevler (1)"
        and len(dugme(pb.gorev_ekrani, "Ölçümü gir")) == 1 and pb.yigin.currentWidget() is pb.gorev_ekrani, pb.gorev_dugme.text())
kontrol("bildirim geldi, bir kez", bildirim == [["Yeni görev: Bakır, LOQ"]], bildirim); bak(pb); kontrol("aynı bildirim tekrar gelmiyor", len(bildirim) == 1)
pb.grab().save(os.path.join(G, "analist.png"))


def birak(p, *yollar):
    m = QMimeData(); m.setUrls([QUrl.fromLocalFile(y) for y in yollar])
    p.dropEvent(QDropEvent(QPointF(5, 5), Qt.CopyAction, m, Qt.LeftButton, Qt.NoModifier))


def ilk_gonderim(p):
    kontrol("boş gönderilemiyor", not p.tamam.isEnabled())
    birak(p, TU); kontrol("başka işin dosyası alınmıyor", not p.satirlar and "TÜ" in uyarilar[-1][1], uyarilar[-1:])
    birak(p, LOQ); birak(p, LOQ); kontrol("dosya bırakıldı, ikinci kez alınmadı", len(p.satirlar) == 5 and p.satirlar[0]["tarih"] == dt.date(2026, 7, 9) and p.tamam.isEnabled())
    kontrol("cihaz değeri kilitli, ad yazılabiliyor", not p.tablo.item(0, p.X).flags() & Qt.ItemIsEditable and p.tablo.item(0, p.AD).flags() & Qt.ItemIsEditable)
    p.tablo.item(0, p.AD).setText("X_LOQ 1"); p._sil(4); kontrol("eksik okuma söyleniyor", "4 tanesi" in p.uyari.text(), p.uyari.text())
    p._elle(); kontrol("değersiz satırla gönderilemiyor", not p.tamam.isEnabled())
    p.tablo.item(4, p.X).setText("abc"); kontrol("sayı olmayan gönderilemiyor", not p.tamam.isEnabled())
    p.tablo.item(4, p.X).setText("0,111"); p.yazi.setPlainText("Son okuma tekrarlandı"); p.secilen = True
otomatik(gv.OlcumGonderme, ilk_gonderim, "p_gonder.png")
dugme(pb.gorev_ekrani, "Ölçümü gir")[0].click(); bak(pb)
kontrol("gönderildi", pb.gorev_dugme.text() == "Görevler" and not dugme(pb.gorev_ekrani, "Ölçümü gir") and len(dugme(pb.gorev_ekrani, "Göster")) == 1)

# ---- admin geri gönderir ----
os.environ["EGETEST_MV_VERI"] = A; bildirim_a = []; pa.bildir = lambda y: bildirim_a.append(y); bak(pa)
g = next(g for g in pa.gorev_ekrani.gorevler if g["kisa"] == "Aİ")
kontrol("adminde geldi", g["durum"] == "geldi" and bildirim_a == [["Analist İki gönderdi: Bakır, LOQ"]] and pa.gorev_dugme.text() == "Görevler (1)", bildirim_a)
asil = os.path.join(g["klasor"], *g["gonderim"]["dosyalar"][0]["yer"].split("/"))
kontrol("cihazın asıl dosyası saklandı", open(asil, "rb").read() == open(LOQ, "rb").read())
otomatik(gv.Inceleme, lambda p: setattr(p, "secilen", "geri"), "p_incele.png"); gv.metin_al = lambda *a: "Tarihi kontrol et"
dugme(pa.gorev_ekrani, "İncele")[0].click(); bak(pa)
os.environ["EGETEST_MV_VERI"] = B; bak(pb)
kontrol("analiste geri geldi, nedeni yazıyor", bildirim[-1] == ["Geri gönderildi: Bakır, LOQ"] and pb.gorev_ekrani.gorevler and "Tarihi kontrol et" in json.dumps([x["karar"] for x in pb.gorev_ekrani.gorevler], ensure_ascii=False))
pb.grab().save(os.path.join(G, "analist2.png"))


def ikinci(p):
    kontrol("öncekiler hazır geldi", len(p.satirlar) == 5 and p.satirlar[4]["x"] == .111 and p.satirlar[0]["ad"] == "X_LOQ 1" and p.tamam.isEnabled())
    p._sil(4); p.secilen = True
otomatik(gv.OlcumGonderme, ikinci); dugme(pb.gorev_ekrani, "Ölçümü gir")[0].click(); bak(pb)

# ---- admin alır ----
os.environ["EGETEST_MV_VERI"] = A; bak(pa)
otomatik(gv.Inceleme, lambda p: setattr(p, "secilen", "al"))
yakala = {}
def loq(p):
    yakala.update(kisi=p.kisi.currentData(), kilit=not p.kisi.isEnabled(), acik=p.tamam.isEnabled(), n=len(p.dosyalar[0]["okumalar"])); p.secilen = True
otomatik(cp.LoqPenceresi, loq, "p_loq.png")
dugme(pa.gorev_ekrani, "İncele")[0].click(); bekle()
s = pa._aktif_sayfa(); ek = s.veri_ekranlari[0]
kontrol("LOQ'ya kişi hazır geldi", yakala == {"kisi": "Aİ", "kilit": True, "acik": True, "n": 4}, yakala)
bak(pa); kontrol("Excel kaydedilmeden görev tamamlanmıyor", next(g for g in pa.gorev_ekrani.gorevler if g["kisa"] == "Aİ")["durum"] == "geldi" and pa.gorev_ekrani.kayit_bekleyen)
s.geri_al(); bak(pa); kontrol("Geri al: görev yerinde duruyor", not pa.gorev_ekrani.kayit_bekleyen and dugme(pa.gorev_ekrani, "İncele"))
pa._sec("__gorev__"); dugme(pa.gorev_ekrani, "İncele")[0].click(); bekle(); s.kaydet(); bekle(); bak(pa)
kontrol("kaydedince tamamlandı", next(g for g in pa.gorev_ekrani.gorevler if g["kisa"] == "Aİ")["durum"] == "tamam" and "Aİ" in {k["kisa"] for k in s.veri_ekranlari[0].olcum_kayitlari()})
pa._sec("__gorev__"); bekle(); pa.grab().save(os.path.join(G, "admin.png"))
os.environ["EGETEST_MV_VERI"] = B; bak(pb); kontrol("analiste alındı bildirimi", bildirim[-1] == ["Ölçümünüz alındı: Bakır, LOQ"], bildirim[-1:])

# ---- yarım dosya, çakışma kopyası, personel, rol, kapalı klasör ----
ort = o.Ortak(os.path.join(BULUT, "EgetestMV")); n = len(ort.gorevler())
y = next(g for g in ort.gorevler() if g["kisa"] == "AÜ")
open(os.path.join(y["klasor"], "gonderim-20260101-000000-000.json"), "w").write('{"satirlar": [')
open(os.path.join(y["klasor"], "karar-20260101-000000-000-BILGISAYAR.json"), "w").write("{}")
kontrol("yarım inen dosya ve çakışma kopyası sayılmıyor", next(g for g in ort.gorevler() if g["no"] == y["no"])["durum"] == "bekliyor" and len(ort.gorevler()) == n)
os.environ["EGETEST_MV_VERI"] = A; personel_ekle(aa, "Yeni Gelen", "YG"); pa._personel_degisti(); bekle()
kontrol("yeni personel ortak listeye gitti, admin aynı", [(k["kisa"], bool(k["admin"])) for k in ort.kisiler()] == [("AB", True), ("Aİ", False), ("AÜ", False), ("YG", False)], ort.kisiler())
pa.ayarlar_ekrani._admin_yap("Aİ", True); os.environ["EGETEST_MV_VERI"] = B; bak(pb)
kontrol("admin yapılan kişi admin görünümüne geçti", pb.gorev_ekrani.admin_mi() and not pb.yeni_dugme.isHidden())
os.rename(BULUT, BULUT + "_"); bak(pb); kontrol("klasör kapalıyken söylüyor, liste durmuyor", "ulaşılamıyor" in pb.gorev_ekrani.uyari.text() and pb.gorev_ekrani.gorevler); os.rename(BULUT + "_", BULUT)
bak(pb); kontrol("klasör gelince düzeldi", pb.gorev_ekrani.uyari.isHidden())

# ---- saatin yanı ----
class Tepsi:
    def __getattr__(self, ad): return lambda *a, **k: None
pb._tepsi = Tepsi(); pb.close(); bekle(3); kontrol("çarpı gizliyor, program açık", pb.isHidden() and pb._nobet.isActive())
from arayuz.pencere import one_getir
one_getir(pb); kontrol("geri açılıyor", pb.isVisible()); ab["arka_plan"] = False
app.quit = lambda: None; pb.close(); bekle(3); kontrol("ayar kapalıyken gerçekten kapanıyor", pb.isHidden() and not pb._nobet.isActive())
pb._tepsi = None; os.environ["EGETEST_MV_VERI"] = A; pa.ayarlar_ekrani._ortak_kes(); bekle()
kontrol("bağlantı kesilince eskisi gibi, dosyalar duruyor", pa.gorev_dugme.isHidden() and not pa._nobet.isActive() and len(ort.gorevler()) == n and pa._aktif_sayfa() is not None)
kontrol("beklenmeyen hata yok", not hatalar)
print("\nSONUÇ:", "hepsi tamam" if all(sonuc) else "%d HATA" % sonuc.count(False)); print("ekranlar:", G)
