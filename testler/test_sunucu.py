# -*- coding: utf-8 -*-
# Sunucu, giriş, görev, kodla gönderme, alma / geri gönderme.  MV_BAKIR=<Excel> python testler/test_sunucu.py
# Gerçek sunucu kodu bu bilgisayarda açılır; admin ve laboratuvar iki ayrı ayar klasörüyle bağlanır. openssl gerekir.
import datetime as dt, hashlib, json, os, subprocess, sys, tempfile, threading, time
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
G = tempfile.mkdtemp()
A, B, SV = (os.path.join(G, x) for x in ("admin", "lab", "sunucu"))
os.makedirs(SV); os.environ["EGETEST_MV_VERI"] = A
KOK = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path[:0] = [KOK, os.path.join(KOK, "sunucu")]
import egetest_sunucu as es
from PySide6.QtCore import QMimeData, QPointF, Qt, QUrl
from PySide6.QtGui import QDropEvent
from PySide6.QtWidgets import QApplication, QPushButton
from arayuz import ana_pencere as ap, ayarlar_ekrani as ae, cihaz_penceresi as cp, giris_ekrani as gr, gorevler as gv, metot_sayfasi as ms
from arayuz.parcalar import fontlari_yukle
from arayuz.stil import QSS
from cekirdek import metotlar as M, sunucu as sn
from cekirdek.ayarlar import Ayarlar
from cekirdek.personel import personel_ekle

sonuc, hatalar, uyarilar = [], [], []
sys.excepthook = lambda *a: (hatalar.append(a), sys.__excepthook__(*a))


def kontrol(ad, ok, ek=""):
    sonuc.append(bool(ok)); print("TAMAM" if ok else "HATA ", ad, ek if not ok or ek else "")


# ---------------------------------------------------------------- sunucu
def sertifika(k):
    subprocess.run(["openssl", "req", "-x509", "-newkey", "ec", "-pkeyopt", "ec_paramgen_curve:prime256v1", "-nodes", "-days", "30", "-subj", "/CN=deneme",
                    "-keyout", os.path.join(k, "ozel.pem"), "-out", os.path.join(k, "sertifika.pem")], check=True, capture_output=True)


sertifika(SV)
import socket
s_ = socket.socket(); s_.bind(("127.0.0.1", 0)); PORT = s_.getsockname()[1]; s_.close()
json.dump({"adres": "127.0.0.1", "port": PORT, "anahtar": "deneme-anahtar"}, open(os.path.join(SV, "ayar.json"), "w"))


def ac():
    global ag, servis
    ag, servis = es.sunucu_kur(SV, "127.0.0.1"); threading.Thread(target=ag.serve_forever, daemon=True).start()


ac(); KOD = es.baglanti_kodu(SV)


def olmaz(ad, islem, kod=None, icinde=""):
    try:
        islem(); kontrol(ad, False, "kabul edildi")
    except sn.SunucuHatasi as h:
        kontrol(ad, (kod is None or h.kod == kod) and icinde in str(h), str(h))


iste = lambda *a, **k: sn.Sunucu(KOD).iste(*a, **k)
j = iste("giris", kullanici="Tuğçe", sifre="1234")["jeton"]; l = iste("giris", kullanici="lab", sifre="1234")["jeton"]
olmaz("yanlış şifre", lambda: iste("giris", kullanici="lab", sifre="0000"), 403)
olmaz("oturumsuz istek", lambda: iste("liste"), 401); olmaz("uydurma oturum", lambda: iste("liste", "x"), 401)
bozuk = lambda **y: "EGT1-" + __import__("base64").urlsafe_b64encode(json.dumps(dict(sn.kodu_coz(KOD), **y)).encode()).decode().rstrip("=")
olmaz("anahtarı yanlış olan, şifreyi bilse de giremiyor", lambda: sn.Sunucu(bozuk(k="baska")).iste("giris", kullanici="tugce", sifre="1234"), 0, "tanımadı")
olmaz("başka sertifikaya hiçbir şey gönderilmiyor", lambda: sn.Sunucu(bozuk(s="0" * 64)).iste("giris", kullanici="tugce", sifre="1234"), 0, "bizim sunucumuz değil")
try: sn.kodu_coz(KOD[:-9]); kontrol("eksik kod", False)
except ValueError: kontrol("eksik kod anlaşılıyor", True)
kontrol("satırlara bölünmüş kod okunuyor", sn.kodu_coz(KOD[:30] + "\n  " + KOD[30:])["p"] == PORT)
iste("kisiler_yaz", j, kisiler=[{"ad": "Bir Kişi", "kisa": "BK"}, {"ad": "İki Kişi", "kisa": "İK"}])
for ad, istek, v in (("görev açamıyor", "gorev_ac", {}), ("kod veremiyor", "kod_ver", {"kisa": "BK", "kod": "1111"}), ("değerleri göremiyor", "gonderim", {"gorev": 1}), ("alamıyor", "al", {}),
                     ("şifre değiştiremiyor", "sifre_degistir", {"kullanici": "tugce", "sifre": "9999"})):
    olmaz("lab " + ad, lambda: iste(istek, l, **v), 403, "yetkiniz")
iste("gorev_ac", j, metot="M", metot_kod="m", adim="loq", kisalar=["BK"], son_tarih="2026-12-31", yazi_="")
SAT = [{"ad": "a", "x": .1, "tarih": "2026-07-09", "dosya": None}]
gon = lambda kod, sat=SAT, no=1: iste("gonder", l, gorev=no, kod=kod, satirlar=sat, dosyalar=[], yazi_="")
olmaz("kodu olmayan gönderemiyor", lambda: gon("1111"), None, "kod verilmemiş"); iste("kod_ver", j, kisa="BK", kod="1111"); iste("kod_ver", j, kisa="İK", kod="2222")
olmaz("harfli kod olmuyor", lambda: iste("kod_ver", j, kisa="BK", kod="abcd")); olmaz("başkasının koduyla olmuyor", lambda: gon("2222"), 403, "Kod yanlış")
olmaz("sayı olmayan değer", lambda: gon("1111", [dict(SAT[0], x="0,1")])); olmaz("bozuk tarih", lambda: gon("1111", [dict(SAT[0], tarih="dün")])); olmaz("boş gönderim", lambda: gon("1111", []))
gon("1111"); olmaz("ikinci kez gönderilemiyor", lambda: gon("1111"), None, "zaten gönderilmiş")
olmaz("lab gönderilen değeri açamıyor", lambda: iste("onceki", l, gorev=1, kod="1111"), None, "zaten gönderilmiş")
olmaz("eski gönderime karar verilemiyor", lambda: iste("al", j, gorev=1, gonderim=99), None, "yeniden inceleyin")
iste("geri", j, gorev=1, gonderim=1, neden="x"); kontrol("önceki değerler kendi koduyla", iste("onceki", l, gorev=1, kod="1111")["satirlar"] == SAT); iste("iptal", j, gorev=1)
kontrol("iptal edilen listede yok", iste("liste", l)["gorevler"] == [])
iste("gorev_ac", j, metot="M", metot_kod="m", adim="loq", kisalar=["BK", "BK"], son_tarih=None, yazi_="")
for _ in range(es.DENEME): 
    try: gon("0000", no=2)
    except sn.SunucuHatasi: pass
olmaz("üst üste yanlış kod kilitliyor, doğrusu da geçmiyor", lambda: gon("1111", no=2), 429); servis.yanlislar.clear()
t = [threading.Thread(target=lambda: son.append(gonder_dene())) for _ in range(6)]; son = []
def gonder_dene():
    try: gon("1111", no=2); return 1
    except sn.SunucuHatasi: return 0
[x.start() for x in t]; [x.join() for x in t]; kontrol("aynı anda altı gönderimden biri geçiyor", sum(son) == 1, son)
v = iste("liste", l)["surum"]; z = time.time(); threading.Timer(.6, lambda: iste("iptal", j, gorev=3)).start(); iste("bekle", l, sure=45, surum=v)
kontrol("değişiklik hemen duyuluyor", .4 < time.time() - z < 2.5, round(time.time() - z, 2))
bagli = socket.create_connection(("127.0.0.1", PORT)); z = time.time(); iste("liste", l); kontrol("konuşmayan bağlantı diğerlerini bekletmiyor", time.time() - z < 2); bagli.close()
ham = open(os.path.join(SV, "veri.db"), "rb").read() + open(os.path.join(SV, "veri.db-wal"), "rb").read()
kontrol("oturum anahtarı veritabanında açık durmuyor", j.encode() not in ham and l.encode() not in ham)
servis.yedekle(); kontrol("yedek alındı", os.listdir(os.path.join(SV, "yedek")) == ["veri-%s.db" % dt.date.today()])
iste("sifre_degistir", j, kullanici="lab", sifre="yeni-sifre"); olmaz("şifre değişince lab oturumu kapandı", lambda: iste("liste", l), 401); kontrol("değiştiren açık kaldı", iste("liste", j))
iste("sifre_degistir", j, kullanici="lab", sifre="1234"); servis.db.executescript("DELETE FROM gonderim; DELETE FROM gorev; DELETE FROM kisi; DELETE FROM oturum;")

# ---------------------------------------------------------------- program
app = QApplication([]); app.setStyle("Fusion"); fontlari_yukle(); app.setStyleSheet(QSS)
for m in (ap, ae, cp, gv, ms):
    m.uyar = lambda _u, b, x: uyarilar.append((b, x))
for m in (ae, gv, ms):
    m.sor = lambda *a, **k: True
ap.secenek_sor = lambda *a, **k: False              # metot eşitleme burada kapalı (test_esitleme.py dener)


def bekle(n=8):
    for _ in range(n):
        app.processEvents(); time.sleep(.03)


def olana_dek(kosul, sure=6):
    son = time.time() + sure
    while time.time() < son:
        bekle(2)
        if kosul(): return True
    return False


def csv(ad, satirlar):
    y = os.path.join(G, ad)
    open(y, "w", encoding="utf-16", newline="").write("\r\n".join(["Sample name\tA484\tConcentration"] + ["%s\t%s\t%s" % s for s in satirlar]) + "\r\n")
    return y


def otomatik(sinif, islem, resim=None):
    """Açılan pencerede islem yapılır, sonra kapanır"""
    def ex(p):
        p.show(); bekle(3); islem(p); bekle(2)
        if resim: p.grab().save(os.path.join(G, resim))
        p.close()
    sinif.exec = ex


dugme = lambda w, yazi: [d for d in w.findChildren(QPushButton) if d.text() == yazi and not d.isHidden()]
LOQ = csv("BakirXLOQ_7_9_2026_1_31_42_PM.csv", [("X_LOQ %d" % (i + 1) if i else "", "0.08", "%.3f" % (.096 + i * .001)) for i in range(5)])
TU = csv("BakirXTU1_7_13_2026_1_32_31_PM.csv", [("X_TU1 0.3ppm 1", "0.2", "0.289")])
aa = Ayarlar(); aa["kayit_klasoru"] = os.path.join(G, "kayit")
for ad, k in (("Analist İki", "Aİ"), ("Analist Üç", "AÜ")):
    personel_ekle(aa, ad, k)
met = M.metot_olustur("Bakır", None, "Su"); met.sablon_yukle("mv", os.environ["MV_BAKIR"])
pa = ap.AnaPencere(aa); pa.resize(1366, 860); pa.show(); bekle(); pa.bildir = lambda y: bild_a.append(y); bild_a, bild_b = [], []
kontrol("program giriş ekranıyla açılıyor, kod soruluyor", pa.kapi.currentIndex() == 1 and pa.giris.kod.isVisible()); pa.grab().save(os.path.join(G, "giris.png"))
pa.giris.ek_dugme.click(); bekle(); kontrol("sunucusuz devam: eskisi gibi", pa.kapi.currentIndex() == 0 and pa.gorev_dugme.isHidden() and pa.oturum is None and pa._aktif_sayfa() is not None and app.quitOnLastWindowClosed())
pa._sec("__esit__"); bekle(); kontrol("girişsiz: Giriş yap", pa.esit_ekrani.esit_dugme.text() == "Giriş yap"); pa.grab().save(os.path.join(G, "e_giris.png"))
p2 = ap.AnaPencere(Ayarlar()); kontrol("bir daha sormuyor", p2.kapi.currentIndex() == 0); p2.deleteLater()
otomatik(gr.BaglantiKodu, lambda p: (p.kod.setText("EGT1-abc"), p.tamam.click(), kontrol("yanlış bağlantı kodu söyleniyor", p.uyari.isVisible() and not p.secilen), p.kod.setText(KOD), p.tamam.click()), "p_kod.png")
pa._sec(None); dugme(pa.ayarlar_ekrani, "Bağlantı kodunu gir")[0].click(); bekle()


def gir(p, ad, sifre, hatirla=False):
    p.giris.kullanici.setText(ad); p.giris.sifre.setText(sifre); p.giris.hatirla.setChecked(hatirla); p.giris.gir_dugme.click(); bekle()


kontrol("kod girilince giriş ekranı", pa.kapi.currentIndex() == 1 and not pa.giris.kod.isVisible())
gir(pa, "tugce", "9999"); kontrol("yanlış şifre", pa.kapi.currentIndex() == 1 and "yanlış" in pa.giris.uyari.text())
gir(pa, "tugce", "1234"); kontrol("admin girdi", pa.kapi.currentIndex() == 0 and pa.gorev_ekrani.admin_mi() and not pa.yeni_dugme.isHidden() and pa.yigin.currentWidget() is pa.gorev_ekrani)
olana_dek(lambda: len(pa.gorev_ekrani.kisiler) == 2); pa._sec("__personel__"); bekle(); kontrol("personel sunucuya gitti", len(dugme(pa.personel_ekrani, "Kod ver")) == 2)
def kodver(p):
    p.kod.setText("12"); p.tamam.click(); kontrol("kısa kod olmuyor", p.uyari.isVisible() and not p.secilen, p.uyari.text()); p.kod.setText("2222"); p.tamam.click()
otomatik(gr.KodVerme, kodver, "p_kodver.png"); dugme(pa.personel_ekrani, "Kod ver")[0].click()
kontrol("kod verildi", olana_dek(lambda: len(dugme(pa.personel_ekrani, "Kodu değiştir")) == 1)); pa.grab().save(os.path.join(G, "personel.png"))
def gorev(p):
    kontrol("kişi seçilmeden görev açılmıyor", not p.tamam.isEnabled())
    p.kutular["Aİ"].setChecked(True); p.kutular["AÜ"].setChecked(True); p.yazi.setPlainText("0,1 mg/L, 5 okuma"); p.secilen = True
otomatik(gv.GorevAcma, gorev, "p_gorev.png"); pa._sec("__gorev__"); dugme(pa.gorev_ekrani, "Görev aç")[0].click()
kontrol("iki görev açıldı", olana_dek(lambda: len(pa.gorev_ekrani.gorevler) == 2))

# ---- laboratuvar bilgisayarı ----
os.environ["EGETEST_MV_VERI"] = B
ab = Ayarlar(); pb = ap.AnaPencere(ab); pb.resize(1300, 760); pb.show(); pb.bildir = lambda y: bild_b.append(y); bekle()
pb.giris.kod.setText(KOD); gir(pb, "lab", "1234", True); olana_dek(lambda: len(pb.gorev_ekrani.gorevler) == 2)
kontrol("lab herkesin işini görüyor, metot ve personel yok", pb.yeni_dugme.isHidden() and pb.personel_dugme.isHidden() and pb.gorev_ekrani.ac_dugme.isHidden() and pb.gorev_dugme.text() == "İş panosu (2)" and len(dugme(pb.gorev_ekrani, "Ölçümü gir")) == 2, pb.gorev_dugme.text())
kontrol("bildirim geldi", len(bild_b) == 1 and len(bild_b[0]) == 2 and "Analist İki" in " ".join(bild_b[0]), bild_b); bekle(); pb.grab().save(os.path.join(G, "pano.png"))
gorev_ai = lambda w=None: next(g for g in (w or pb).gorev_ekrani.gorevler if g["kisa"] == "Aİ")


def birak(p, *yollar):
    m = QMimeData(); m.setUrls([QUrl.fromLocalFile(y) for y in yollar])
    p.dropEvent(QDropEvent(QPointF(5, 5), Qt.CopyAction, m, Qt.LeftButton, Qt.NoModifier))


def doldur(p):
    kontrol("boş gönderilemiyor", not p.tamam.isEnabled())
    birak(p, TU); kontrol("başka işin dosyası alınmıyor", not p.satirlar and "TÜ" in uyarilar[-1][1])
    birak(p, LOQ); birak(p, LOQ); kontrol("dosya bırakıldı, ikinci kez alınmadı", len(p.satirlar) == 5 and p.satirlar[0]["tarih"] == dt.date(2026, 7, 9) and p.tamam.isEnabled())
    kontrol("cihaz değeri kilitli", not p.tablo.item(0, p.X).flags() & Qt.ItemIsEditable)
    p.tablo.item(0, p.AD).setText("X_LOQ 1"); p._sil(4); kontrol("eksik okuma söyleniyor", "4 tanesi" in p.uyari.text())
    p._elle(); p.tablo.item(4, p.X).setText("abc"); kontrol("sayı olmayan gönderilemiyor", not p.tamam.isEnabled()); p.tablo.item(4, p.X).setText("0,111")
otomatik(gv.OlcumGonderme, doldur, "p_olcum.png"); pb.gorev_ekrani.olcum_gir(gorev_ai())
kontrol("vazgeçince yarım kalan duruyor", len(pb.gorev_ekrani.taslak[gorev_ai()["id"]]["satirlar"]) == 5)
def kodla(p):
    p.kod.setText("1111"); p.tamam.click(); kontrol("yanlış kodla gitmiyor", not p.secilen and "Kod yanlış" in p.uyari.text(), p.uyari.text()); p.grab().save(os.path.join(G, "p_gonder.png")); p.kod.setText("2222"); p.tamam.click()
otomatik(gv.KodSorma, kodla); otomatik(gv.OlcumGonderme, lambda p: (kontrol("taslak geri geldi", len(p.satirlar) == 5 and p.satirlar[4]["x"] == .111), p.tamam.click())); pb.gorev_ekrani.olcum_gir(gorev_ai())
kontrol("panoda Gönderildi oldu, kilitlendi", olana_dek(lambda: gorev_ai()["durum"] == "geldi") and len(dugme(pb.gorev_ekrani, "Ölçümü gir")) == 1 and pb.gorev_dugme.text() == "İş panosu (1)")
db = open(os.path.join(SV, "veri.db"), "rb").read() + open(os.path.join(SV, "veri.db-wal"), "rb").read()
kontrol("dosya gitmedi, parmak izi gitti", b"A484" not in db and "A484".encode("utf-16-le") not in db and hashlib.sha256(open(LOQ, "rb").read()).hexdigest().encode() in db)

# ---- admin geri gönderir ----
os.environ["EGETEST_MV_VERI"] = A
kontrol("adminde hemen göründü, bildirim geldi", olana_dek(lambda: pa.gorev_dugme.text() == "Görevler (1)") and bild_a == [["Analist İki gönderdi: Bakır, LOQ"]], bild_a)
otomatik(gv.Inceleme, lambda p: setattr(p, "secilen", "geri"), "p_incele.png"); gv.metin_al = lambda *a: "Tarihi kontrol et"; dugme(pa.gorev_ekrani, "İncele")[0].click()
kontrol("laba geri geldi", olana_dek(lambda: gorev_ai()["durum"] == "geri") and bild_b[-1] == ["Geri gönderildi, Analist İki: Bakır, LOQ"], bild_b[-1:]); bekle(); pb.grab().save(os.path.join(G, "pano2.png"))
otomatik(gv.KodSorma, lambda p: (p.kod.setText("2222"), p.tamam.click())); otomatik(gv.OlcumGonderme, lambda p: (kontrol("öncekiler hazır geldi", len(p.satirlar) == 5 and p.satirlar[0]["ad"] == "X_LOQ 1"), p._sil(4), p.tamam.click()))
pb.gorev_ekrani.olcum_gir(gorev_ai()); olana_dek(lambda: gorev_ai(pa)["durum"] == "geldi")

# ---- admin alır ----
otomatik(gv.Inceleme, lambda p: setattr(p, "secilen", "al")); yakala = {}
def loq(p):
    yakala.update(kisi=p.kisi.currentData(), kilit=not p.kisi.isEnabled(), acik=p.tamam.isEnabled(), n=len(p.dosyalar[0]["okumalar"])); p.secilen = True
otomatik(cp.LoqPenceresi, loq); dugme(pa.gorev_ekrani, "İncele")[0].click(); bekle(); s = pa._aktif_sayfa()
kontrol("LOQ'ya kişi hazır geldi", yakala == {"kisi": "Aİ", "kilit": True, "acik": True, "n": 4}, yakala)
kontrol("Excel kaydedilmeden tamamlanmıyor", gorev_ai(pa)["durum"] == "geldi" and pa.gorev_ekrani.kayit_bekleyen)
s.geri_al(); bekle(); kontrol("Geri al: iş yerinde duruyor", not pa.gorev_ekrani.kayit_bekleyen and dugme(pa.gorev_ekrani, "İncele"))
pa._sec("__gorev__"); dugme(pa.gorev_ekrani, "İncele")[0].click(); bekle(); s.kaydet()
kontrol("kaydedince tamamlandı", olana_dek(lambda: gorev_ai(pa)["durum"] == "tamam" and gorev_ai()["durum"] == "tamam") and "Aİ" in {k["kisa"] for k in s.veri_ekranlari[0].olcum_kayitlari()})
pa._sec("__gorev__"); bekle(); pa.grab().save(os.path.join(G, "admin.png")); bekle(); pb.grab().save(os.path.join(G, "pano3.png")); pa._sec(None); bekle(); pa.grab().save(os.path.join(G, "ayar.png"))

# ---- kopma, oturum, çıkış, saatin yanı ----
ag.shutdown(); ag.server_close(); n = pb._nobetci; n.sunucu.kes(); n.sunucu._kesildi = False
kontrol("sunucu kapanınca söylüyor, liste duruyor", olana_dek(lambda: "bağlanılamadı" in pb.gorev_ekrani.uyari.text(), 40) and pb.gorev_ekrani.gorevler, pb.gorev_ekrani.uyari.text())
servis.db.close(); ac(); kontrol("sunucu gelince kendiliğinden düzeliyor", olana_dek(lambda: pb.gorev_ekrani.uyari.isHidden(), 12))
os.environ["EGETEST_MV_VERI"] = B; pc = ap.AnaPencere(Ayarlar()); bekle(3); kontrol("oturumu açık kalan şifresiz giriyor", pc.kapi.currentIndex() == 0 and pc._lab_mi()); pc._nobeti_bitir()
kontrol("lab şifresi ayar dosyasında yok", '"1234"' not in open(ab.yol, encoding="utf-8").read())
os.environ["EGETEST_MV_VERI"] = A; otomatik(gr.SifreVerme, lambda p: (p.sifre.setText("yeni-lab-sifresi"), p.tamam.click())); dugme(pa.ayarlar_ekrani, "Lab şifresi")[0].click()
kontrol("şifre değişince lab yeniden giriş istiyor", olana_dek(lambda: pb.kapi.currentIndex() == 1), pb.giris.uyari.text())
gir(pb, "lab", "1234"); kontrol("eski şifre geçmiyor", pb.kapi.currentIndex() == 1); gir(pb, "lab", "yeni-lab-sifresi"); kontrol("yenisi geçiyor", pb.kapi.currentIndex() == 0)
class Tepsi:
    def __getattr__(self, ad): return lambda *a, **k: None
pb._tepsi = Tepsi(); pb.close(); bekle(3); kontrol("çarpı gizliyor, program açık", pb.isHidden() and pb._nobetci is not None)
from arayuz.pencere import one_getir
one_getir(pb); kontrol("geri açılıyor", pb.isVisible()); pb.oturum_dugme.click(); bekle(); kontrol("çıkış yapınca giriş ekranı", pb.kapi.currentIndex() == 1 and pb._nobetci is None)
gercek, app.quit = app.quit, lambda: None; z = time.time(); pa.close(); bekle(3); kontrol("kapanırken bekletmiyor", time.time() - z < 4 and not pa.isVisible(), round(time.time() - z, 1)); pb._tepsi = None; pb.close()
kontrol("beklenmeyen hata yok", not hatalar)
print("\nSONUÇ:", "hepsi tamam" if all(sonuc) else "%d HATA" % sonuc.count(False)); print("ekranlar:", G)
