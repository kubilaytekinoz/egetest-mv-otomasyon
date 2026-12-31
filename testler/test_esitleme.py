# -*- coding: utf-8 -*-
# Metotların iki bilgisayar arasında eşitlenmesi.  MV_BAKIR=<Excel> [MV_BAKIR_KK MV_BAKIR_WORD ve şifreleri] python testler/test_esitleme.py
# Gerçek sunucu kodu burada açılır; iki bilgisayar = iki ayrı ayar ve kayıt klasörü.
import hashlib, json, os, socket, subprocess, sys, tempfile, threading, time
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
G = tempfile.mkdtemp()
SV = os.path.join(G, "sunucu"); os.makedirs(SV)
KOK = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path[:0] = [KOK, os.path.join(KOK, "sunucu")]
os.environ["EGETEST_MV_VERI"] = os.path.join(G, "a")
import egetest_sunucu as es
from PySide6.QtWidgets import QApplication
from arayuz import ana_pencere as ap, ayarlar_ekrani as ae, esitleyici as ey, metot_sayfasi as ms
from arayuz.parcalar import fontlari_yukle
from arayuz.stil import QSS
from cekirdek import esitleme as E, metotlar as M, sunucu as sn
from cekirdek.ayarlar import Ayarlar
from cekirdek.personel import personel_ekle, personel_sil

sonuc, hatalar, uyarilar, sorular = [], [], [], []
sys.excepthook = lambda *a: (hatalar.append(a), sys.__excepthook__(*a))


def kontrol(ad, ok, ek=""):
    sonuc.append(bool(ok)); print("TAMAM" if ok else "HATA ", ad, ek if not ok or ek else "", flush=True)


subprocess.run(["openssl", "req", "-x509", "-newkey", "ec", "-pkeyopt", "ec_paramgen_curve:prime256v1", "-nodes", "-days", "30", "-subj", "/CN=deneme",
                "-keyout", os.path.join(SV, "ozel.pem"), "-out", os.path.join(SV, "sertifika.pem")], check=True, capture_output=True)
s_ = socket.socket(); s_.bind(("127.0.0.1", 0)); PORT = s_.getsockname()[1]; s_.close()
json.dump({"adres": "127.0.0.1", "port": PORT, "anahtar": "deneme-anahtar"}, open(os.path.join(SV, "ayar.json"), "w"))


def ac():
    global ag, servis
    ag, servis = es.sunucu_kur(SV, "127.0.0.1"); threading.Thread(target=ag.serve_forever, daemon=True).start()


ac(); KOD = es.baglanti_kodu(SV); iste = lambda *a, **k: sn.Sunucu(KOD).iste(*a, **k)

# ---------------------------------------------------------------- sunucu
j = iste("giris", kullanici="tugce", sifre="1234")["jeton"]; l = iste("giris", kullanici="lab", sifre="1234")["jeton"]


def olmaz(ad, islem, kod):
    try:
        islem(); kontrol(ad, False, "kabul edildi")
    except sn.SunucuHatasi as h:
        kontrol(ad, h.kod == kod, "%s %s" % (h.kod, h))


g1 = os.urandom(300000); sha = hashlib.sha256(g1).hexdigest(); D = {"metot/metot.json": {"sha": sha, "boy": len(g1), "mt": 1}}
koy = lambda k="k1", ad="Deneme", rev=0, dosyalar=D, jet=j: iste("metot_koy", jet, kimlik=k, ad=ad, kod="d", onceki_rev=rev, dosyalar=dosyalar, bilgisayar="PC")
for ad, i in (("lab metotları göremiyor", lambda: iste("metotlar", l)), ("lab metot koyamıyor", lambda: koy(jet=l)), ("lab dosya gönderemiyor", lambda: sn.Sunucu(KOD).dosya_gonder(l, sha, b"x")),
              ("lab dosya indiremiyor", lambda: sn.Sunucu(KOD).dosya_al(l, sha))):
    olmaz(ad, i, 403)
olmaz("oturumsuz dosya yok", lambda: sn.Sunucu(KOD).dosya_al("x", sha), 401)
kontrol("eksik dosyayı istiyor", koy() == {"eksik": [sha]} and iste("metotlar", j)["metotlar"] == [])
olmaz("bozuk dosya saklanmıyor", lambda: sn.Sunucu(KOD).dosya_gonder(j, sha, g1[:-1] + b"x"), 400)
for kotu in ("../veri.db", "/etc/passwd", "", "0" * 63):
    olmaz("sunucuda başka dosya okunamıyor: %r" % kotu, lambda: sn.Sunucu(KOD).dosya_al(j, kotu), 404)
sn.Sunucu(KOD).dosya_gonder(j, sha, g1); kontrol("dosya gidip geldi", koy() == {"rev": 1} and sn.Sunucu(KOD).dosya_al(j, sha) == g1)
olmaz("araya giren varsa üzerine yazılmıyor", koy, 409); olmaz("aynı adlı ikinci metot olmuyor", lambda: koy("k2", "DENEME"), 422)
olmaz("dosya listesinde klasör dışı yol olmuyor", lambda: koy(rev=1, dosyalar={"metot/../x": D["metot/metot.json"]}), 400)
for r in range(1, 15): koy(rev=r)
n = servis.db.execute("SELECT COUNT(*) FROM hal").fetchone()[0]; kontrol("eski haller siliniyor", n == es.SON_HAL, n)
bosta = os.path.join(servis.dosyalar, "a" * 64); open(bosta, "w").close(); os.utime(bosta, (1, 1)); os.utime(servis._yol(sha), (1, 1)); servis.temizle()
kontrol("artık dosya gidiyor, kullanılan kalıyor", not os.path.exists(bosta) and os.path.exists(servis._yol(sha)))
es.BOS_KALSIN, eski_bos = 10 ** 18, es.BOS_KALSIN; olmaz("disk dolmasın diye duruyor", lambda: koy("k3", "Başka", dosyalar={"metot/metot.json": dict(D["metot/metot.json"], sha="b" * 64)}), 507); es.BOS_KALSIN = eski_bos
servis.db.executescript("DELETE FROM hal; DELETE FROM metot;")

# personel birleştirme
P = lambda *k: [{"ad": x, "kisa": x} for x in k]; B = E.personel_birlestir; ad = lambda r: ({p["kisa"] for p in r[0]}, {p["kisa"] for p in r[1]}, r[2])
kontrol("personel: ilk sefer birleşiyor", ad(B(P("A"), P("B"), [])) == ({"A", "B"}, {"A"}, []))
kontrol("personel: burada silinen gidiyor, orada silinen kalkıyor", ad(B(P("A", "C"), P("A", "B"), P("A", "B", "C"))) == ({"A"}, set(), ["B"]))
kontrol("personel: iki yerde eklenen", ad(B(P("A", "X"), P("A", "Y"), P("A"))) == ({"A", "X", "Y"}, {"X"}, []))

# ---------------------------------------------------------------- program: iki bilgisayar
app = QApplication([]); app.setStyle("Fusion"); fontlari_yukle(); app.setStyleSheet(QSS)
for m in (ap, ae, ms): m.uyar = lambda _u, b, x: uyarilar.append((b, x))
for m in (ae, ms): m.sor = lambda *a, **k: True
ms.eski_kayit_sor = lambda *a, **k: None
cevap = {"Metotlar eşitlensin mi?": True, "Hangisi kalsın?": None}
ap.secenek_sor = lambda _u, b, x, s: (sorular.append((b, x)), cevap[b])[1]
for ad_ in ("bak", "_ag_bitti", "karar_ver"):                 # iki bilgisayar aynı programda: her biri kendi klasöründe çalışsın
    def sar(eski):
        def f(self, *a, **k):
            once = os.environ["EGETEST_MV_VERI"]; os.environ["EGETEST_MV_VERI"] = os.path.dirname(self.ayarlar.yol)
            try: return eski(self, *a, **k)
            finally: os.environ["EGETEST_MV_VERI"] = once
        return f
    setattr(ey.Esitleyici, ad_, sar(getattr(ey.Esitleyici, ad_)))
eski_sor = ap.AnaPencere._cakismalari_sor


def bekle(n=8):
    for _ in range(n): app.processEvents(); time.sleep(.02)


def olana_dek(kosul, sure=20):
    son = time.time() + sure
    while time.time() < son:
        bekle(2)
        if kosul(): return True
    return False


class PC:
    def __init__(self, ad):
        self.ad, self.k, self.kayit = ad, os.path.join(G, ad), os.path.join(G, ad + "-kayit")
        self.gec(); self.a = Ayarlar(); self.a["kayit_klasoru"] = self.kayit; self.p = None

    def gec(self): os.environ["EGETEST_MV_VERI"] = self.k; return self

    def ac(self):
        self.gec(); self.a = Ayarlar(); p = self.p = ap.AnaPencere(self.a); p.resize(1366, 860); p.show(); p.bildir = lambda y: None
        if self.a["sunucu_oturum"] is None:
            p.giris.kod.setText(KOD); p.giris.kullanici.setText("tugce"); p.giris.sifre.setText("1234"); p.giris.hatirla.setChecked(True); p.giris.gir_dugme.click()
        bekle(); return p

    def bitti(self):
        e = self.p._esitleyici
        return e is not None and not e.calisiyor and e.son and not e.hata and e._sunucu_surum == e._metot_surum and e._imza == e.e.imza()

    def esit(self):
        """Eşitlenmesi bitene kadar bekler"""
        self.gec(); self.p._esitleyici.simdi() if self.p._esitleyici else None
        oldu = olana_dek(lambda: self.gec() and self.bitti()); 
        if not oldu: print("   !", self.ad, self.p._esitleyici and (self.p._esitleyici.yazi(), self.p._esitleyici.hata))
        return oldu

    def metot(self, ad): self.gec(); return next((m for m in M.metotlari_listele() if m.ad == ad), None)

    def sayfa(self, ad): self.gec(); self.p._sec(self.metot(ad).kod); bekle(); return self.p._aktif_sayfa()

    def loq(self, ad): s = self.sayfa(ad); return s.belgeler["mv"].deger("LOQ" if s.belgeler["mv"].paket.sayfa_var("LOQ") else s.veri_ekranlari[0].tanim["sayfa"], HUCRE)

    def yaz(self, ad, v, kaydet=True):
        s = self.sayfa(ad); e = s.veri_ekranlari[0]; t = e.tablo; t.item(0, SUTUN(e)).setText(v); bekle(2)
        if kaydet: s.kaydet(); bekle(2)
        return s

    def dosya(self, ad): return os.path.join(self.kayit, ad, self.metot(ad).kayit_adi("mv"))


def SUTUN(e):
    return next(c for c in range(e.tablo.columnCount()) if e.tablo.horizontalHeaderItem(c).text().lower().startswith("okunan"))


A, C = PC("a"), PC("c")
A.gec()
met = M.metot_olustur("Bakır", None, "Su"); met.sablon_yukle("mv", os.environ["MV_BAKIR"])
if os.environ.get("MV_BAKIR_KK"): met.sablon_yukle("kk", os.environ["MV_BAKIR_KK"], os.environ.get("MV_KK_SIFRE"))
if os.environ.get("MV_BAKIR_WORD"): met.sablon_yukle("word", os.environ["MV_BAKIR_WORD"], os.environ.get("MV_WORD_SIFRE"))
personel_ekle(A.a, "Analist İki", "Aİ")
A.ac(); kontrol("bir kez soruyor", olana_dek(lambda: any(b == "Metotlar eşitlensin mi?" for b, _x in sorular)) and "1 metot sunucuya" in sorular[0][1], sorular)
kontrol("ilk gönderme", A.esit() and len(iste("metotlar", j)["metotlar"]) == 1, A.p.esit_dugme.text())
s = A.sayfa("Bakır"); e = s.veri_ekranlari[0]; ilk_r = e.tanim["ilk_satir"]
HUCRE = next("%s%d" % (c["sutun"], ilk_r) for c in e.tanim["sutunlar"] if c["baslik"].lower().startswith("okunan"))
A.yaz("Bakır", "0,123"); kontrol("kaydedince gitti", A.esit() and iste("metotlar", j)["metotlar"][0]["rev"] == 2, iste("metotlar", j)["metotlar"][0]["rev"])

C.ac(); kontrol("diğer bilgisayara indi", olana_dek(lambda: C.gec() and C.p._esitleyici is not None and C.metot("Bakır") is not None) and C.esit() and "metot yok" in sorular[-1][1])
kontrol("kaydedilen değer orada", abs(C.loq("Bakır") - .123) < 1e-9, C.loq("Bakır"))
kontrol("dosyalar birebir aynı", open(A.dosya("Bakır"), "rb").read() == open(C.dosya("Bakır"), "rb").read() and os.stat(A.dosya("Bakır")).st_mtime_ns == os.stat(C.dosya("Bakır")).st_mtime_ns)
kontrol("kart ve Word de indi", all((A.metot("Bakır").sablon_yolu(r) is None) == (C.metot("Bakır").sablon_yolu(r) is None) for r in ("mv", "kk", "word")))
kontrol("personel de geldi", [p["kisa"] for p in C.a["personel"]] == ["Aİ"])
C.p._sec("__esit__"); C.p._esitleyici.son = None; C.p.esit_ekrani.esit_dugme.click(); bekle(1)
kontrol("Şimdi eşitle düğmesi çalışıyor", C.esit() and C.p.esit_ekrani.durum.text() == "Eşitlendi" and C.p.esit_ekrani.esit_dugme.isEnabled(), C.p.esit_ekrani.aciklama.text())
kontrol("metotların durumu yazıyor", C.p.esit_ekrani._imza == [("Bakır", "Sunucuda", "uygun")], C.p.esit_ekrani._imza); C.p.grab().save(os.path.join(G, "e_tamam.png"))
C.p._esitleme_ayari(False); bekle(); kontrol("kapalıyken Eşitlemeyi aç", C.p.esit_ekrani.esit_dugme.text() == "Eşitlemeyi aç"); C.p.esit_ekrani.esit_dugme.click(); kontrol("sayfadan açıldı", C.esit())
C.p._sec(None); bekle(); C.p.grab().save(os.path.join(G, "ayar.png"))

C.yaz("Bakır", "0,234"); kontrol("oradan kaydedilen gitti", C.esit()); A.sayfa("Bakır")
kontrol("açık sayfa kendiliğinden yenilendi", A.esit() and abs(A.loq("Bakır") - .234) < 1e-9, A.loq("Bakır")); r0 = iste("metotlar", j)["metotlar"][0]["rev"]
bekle(200); kontrol("boş yere gidip gelmiyor", iste("metotlar", j)["metotlar"][0]["rev"] == r0)

# kaydedilmemiş iş varken gelen değişiklik üzerine yazmıyor
s = A.yaz("Bakır", "0,345", kaydet=False); C.yaz("Bakır", "0,456"); C.esit()
kontrol("kaydedilmemiş iş korunuyor", olana_dek(lambda: A.p._esitleyici.ertelenen) and A.sayfa("Bakır").degisiklik_var and "kaydedince" in A.p._esitleyici.ertelenen[0], A.p.esit_dugme.text())
s.geri_al(); kontrol("geri alınca diğerinin hali geldi", A.esit() and abs(A.loq("Bakır") - .456) < 1e-9)

# iki yerde de değişti
for kim, hangi, beklenen in (("a", "burada", .5), ("a", "orada", .8)):
    ag.shutdown(); ag.server_close(); servis.db.close()
    A.yaz("Bakır", "0,5" if hangi == "burada" else "0,7"); C.yaz("Bakır", "0,6" if hangi == "burada" else "0,8"); olana_dek(lambda: A.p._esitleyici.hata, 15)
    kontrol("sunucu yokken çalışılıyor, durum yazıyor", A.p.esit_dugme.text() == "Eşitlenemedi", A.p.esit_dugme.text())
    ac(); C.esit(); cevap["Hangisi kalsın?"] = None; n = len(sorular); A.gec(); A.p._esitleyici.simdi()
    kontrol("çakışma soruldu", olana_dek(lambda: any(b == "Hangisi kalsın?" for b, _x in sorular[n:])) and A.p.esit_dugme.text() == "Karar bekliyor (1)", A.p.esit_dugme.text())
    bekle(60); kontrol("karar verilmeden dokunulmuyor, tekrar tekrar sorulmuyor", sum(b == "Hangisi kalsın?" for b, _x in sorular[n:]) == 1)
    A.p.grab().save(os.path.join(G, "karar.png"))
    cevap["Hangisi kalsın?"] = hangi; A.gec(); A.p._sec("__esit__"); bekle(); kontrol("sayfada Karar ver", A.p.esit_ekrani.esit_dugme.text() == "Karar ver"); A.p.grab().save(os.path.join(G, "e_karar.png")); A.p.esit_ekrani.esit_dugme.click(); ok = olana_dek(lambda: not A.p._esitleyici.sorulacak) and A.esit() and C.esit()
    kontrol("seçilen iki yerde de: %s" % hangi, ok and abs(A.loq("Bakır") - beklenen) < 1e-9 and abs(C.loq("Bakır") - beklenen) < 1e-9, (A.loq("Bakır"), C.loq("Bakır")))
    y = os.path.join(A.kayit, "Bakır", "Yedek"); son = sorted(os.listdir(y))[-1]
    from motor.xlsx_paket import XlsxPaket
    from motor.excel_hesap import Hesaplayici
    v = Hesaplayici(XlsxPaket(os.path.join(y, son, A.metot("Bakır").kayit_adi("mv"))).zip_bytes()).deger(e.tanim["sayfa"], HUCRE)
    kontrol("seçilmeyen hal yedekte", abs(v - (.6 if hangi == "burada" else .7)) < 1e-9 and ("diğer" in son) == (hangi == "burada"), (son, v)); time.sleep(1.1)

# çalışma dosyası kaybolursa sunucudaki silinmez, geri gelir
os.remove(C.dosya("Bakır")); C.p._sec(None); kontrol("kaybolan çalışma dosyası geri geldi", C.esit() and os.path.exists(C.dosya("Bakır")) and abs(C.loq("Bakır") - .8) < 1e-9)
# Excel'de açık dosya: hiçbir şey yarım kalmaz
gercek = E._yaz; kilitli = C.dosya("Bakır"); eski_g = open(kilitli, "rb").read(); once = {f: open(os.path.join(C.metot("Bakır").klasor, f), "rb").read() for f in os.listdir(C.metot("Bakır").klasor)}
def kilit(yol, g):
    if yol == kilitli: raise PermissionError
    gercek(yol, g)
E._yaz = kilit; A.yaz("Bakır", "0,9"); A.esit(); C.gec(); C.p._esitleyici.simdi()
kontrol("dosya açıkken bekliyor", olana_dek(lambda: C.p._esitleyici.ertelenen) and "açık" in C.p._esitleyici.ertelenen[0] and open(kilitli, "rb").read() == eski_g
        and once == {f: open(os.path.join(C.metot("Bakır").klasor, f), "rb").read() for f in os.listdir(C.metot("Bakır").klasor)}, C.p._esitleyici.ertelenen)
E._yaz = gercek; kontrol("kapanınca kendiliğinden geldi", C.esit() and abs(C.loq("Bakır") - .9) < 1e-9)

# ad değişikliği
ms.metin_iste = lambda *a, **k: "Bakır (yeni)"; A.sayfa("Bakır")._yeniden_adlandir(); kontrol("ad değişti", A.esit() and C.esit() and C.metot("Bakır (yeni)") and not C.metot("Bakır")
        and os.path.exists(C.dosya("Bakır (yeni)")) and not os.path.exists(os.path.join(C.kayit, "Bakır")) and abs(C.loq("Bakır (yeni)") - .9) < 1e-9)
kontrol("menüde de yeni ad", any("yeni" in d.toolTip() for d in C.p.dugmeler.values()))

# iki bilgisayarda ayrı ayrı eklenmiş aynı metot
cevap["Hangisi kalsın?"] = None
C.gec(); C.p._esitleyici._zaman.stop(); m2 = M.metot_olustur("Çinko", None, "Su"); m2.sablon_yukle("mv", os.environ["MV_BAKIR"])
A.gec(); m1 = M.metot_olustur("Çinko", None, "Su"); m1.sablon_yukle("mv", os.environ["MV_BAKIR"]); m1.veri["kategori"] = "Emisyon"; m1.kaydet(); A.esit(); n = len(sorular); C.p._esitleyici._zaman.start(); C.gec(); C.p._esitleyici.simdi()
kontrol("aynı adla iki yerde eklenen soruluyor", olana_dek(lambda: C.p._esitleyici.sorulacak) and len(iste("metotlar", j)["metotlar"]) == 2)
cevap["Hangisi kalsın?"] = "orada"; olana_dek(lambda: not C.p._esitleyici.calisiyor); C.gec(); C.p._sec("__esit__"); C.p.esit_ekrani.esit_dugme.click(); olana_dek(lambda: not C.p._esitleyici.sorulacak)
kontrol("tek metot oldu", C.esit() and C.metot("Çinko").kategori == "Emisyon" and len([m for m in M.metotlari_listele() if m.ad == "Çinko"]) == 1)

# aynı adlı ama farklı iki metot: ikisi de kalıyor
cevap["Hangisi kalsın?"] = "ikisi"; C.gec(); C.p._esitleyici._zaman.stop(); m2 = M.metot_olustur("Demir", None, "Atıksu"); m2.sablon_yukle("mv", os.environ["MV_BAKIR"])
A.gec(); m1 = M.metot_olustur("Demir", None, "Su"); m1.sablon_yukle("mv", os.environ["MV_BAKIR"]); A.esit(); C.p._esitleyici._zaman.start(); C.gec(); C.p._esitleyici.simdi()
ok = olana_dek(lambda: C.gec() and C.metot("Demir (2)") is not None) and C.esit() and A.esit()
# "(2)" adını, sunucuya sonra giden alır; hangisi olduğu zamanlamaya bağlı
kontrol("ikisi de kaldı, iki bilgisayarda da var", ok and len({(p.metot("Demir").kategori, p.metot("Demir (2)").kategori) for p in (A, C)}) == 1 and {A.metot("Demir").kategori, A.metot("Demir (2)").kategori} == {"Su", "Atıksu"}, (ok, [[(m.ad, m.kategori) for m in (p.gec(), M.metotlari_listele())[1]] for p in (A, C)], [(p.p._esitleyici.calisiyor, p.p._esitleyici.hata, p.p._esitleyici.ertelenen, p.bitti()) for p in (A, C)]))
C.gec(); C.p.listeyi_kur(ac=False); C.sayfa("Demir (2)")._sil(); C.sayfa("Demir")._sil(); C.esit(); A.esit()

# silme
A.gec(); A.p.listeyi_kur(ac=False); A.sayfa("Çinko")._sil(); kontrol("silinen diğerinden de kalktı", A.esit() and olana_dek(lambda: C.gec() and C.metot("Çinko") is None) and C.esit() and not A.metot("Çinko"), len(C.p.dugmeler))
# personel silme
A.gec(); personel_sil(A.a, "Aİ"); personel_ekle(A.a, "Analist Üç", "AÜ"); A.p.personel_ekrani.degisti.emit()
kontrol("personel silme ve ekleme gitti", olana_dek(lambda: [p["kisa"] for p in C.a["personel"]] == ["AÜ"]) and [p["kisa"] for p in A.a["personel"]] == ["AÜ"], C.a["personel"])

# kapanırken gitmeyen kalmasın
A.p._esitleyici._zaman.stop(); A.yaz("Bakır (yeni)", "0,111"); A.gec(); A.p._tepsi = None; r0 = max(m["rev"] for m in iste("metotlar", j)["metotlar"] if not m["silindi"]); app.quit = lambda: None; A.p.close(); bekle()
kontrol("kapanırken gönderdi", max(m["rev"] for m in iste("metotlar", j)["metotlar"] if not m["silindi"]) == r0 + 1); kontrol("diğeri aldı", C.esit() and abs(C.loq("Bakır (yeni)") - .111) < 1e-9)
# yeniden açılış, eski sunucu
A.ac(); kontrol("yeniden açılınca sormadan eşit", A.esit() and sum(b == "Metotlar eşitlensin mi?" for b, _x in sorular) == 3)
eski_yap = es.Servis.yap
def eski_sunucu(self, istek, veri, jeton):
    if istek.startswith("metot"): raise es.Hata("Bilinmeyen istek. Program ve sunucu sürümleri uymuyor olabilir.", 404)
    c = eski_yap(self, istek, veri, jeton); c.pop("metot_surum", None); return c
es.Servis.yap = eski_sunucu; A.p._esitleyici.simdi(); kontrol("eski sunucuda ne yapılacağını söylüyor", olana_dek(lambda: "egetest-mv kur" in A.p._esitleyici.hata), A.p._esitleyici.hata); es.Servis.yap = eski_yap
for p in (A, C): p.gec(); p.p._tepsi = None; p.p.close()
kontrol("beklenmeyen hata yok", not hatalar and not any(os.path.exists(os.path.join(p.k, "hata_gunlugu.txt")) for p in (A, C)))
print("\nSONUÇ:", "hepsi tamam" if all(sonuc) else "%d HATA" % sonuc.count(False)); print("ekranlar:", G)
