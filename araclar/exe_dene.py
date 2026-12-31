# -*- coding: utf-8 -*-
# Üretilen exe'yi gerçekten dener:  python araclar/exe_dene.py dist/EgetestMV.exe
#   1) exe geçici bir klasörde açılır, sahte bir "yeni sürüm" bulur, indirir, kendini değiştirir, kapanır
#   2) yeni exe kendiliğinden açılır, eskisini siler, kapanır
import functools, hashlib, http.server, json, os, shutil, subprocess, sys, tempfile, threading, time

exe = os.path.abspath(sys.argv[1])
g = tempfile.mkdtemp()
yayin, yer, veri, sonuc = [os.path.join(g, x) for x in ("yayin", "yer", "veri", "sonuc")]
for k in (yayin, yer, veri, sonuc):
    os.makedirs(k)
ad = "Egetest MV" + os.path.splitext(exe)[1]            # adında boşluk olan exe de çalışmalı
calisan = os.path.join(yer, ad)
shutil.copy2(exe, calisan)
# yeni sürüm: aynı program, sonuna bir bayt fazlası (değiştiği anlaşılsın)
ham = open(exe, "rb").read() + (b"" if sys.platform.startswith("win") is False else b"\0")
open(os.path.join(yayin, "Yeni.exe"), "wb").write(ham)
json.dump({"surum": "99.0.0", "dosya": "Yeni.exe", "boyut": len(ham), "sha256": hashlib.sha256(ham).hexdigest(),
           "notlar": ["deneme"]}, open(os.path.join(yayin, "surum.json"), "w"))
s = http.server.ThreadingHTTPServer(("127.0.0.1", 0), functools.partial(http.server.SimpleHTTPRequestHandler, directory=yayin))
threading.Thread(target=s.serve_forever, daemon=True).start()
ortam = dict(os.environ, EGETEST_MV_VERI=veri, EGETEST_MV_DENEME=sonuc, NO_PROXY="127.0.0.1", no_proxy="127.0.0.1",
             EGETEST_MV_GUNCELLEME="http://127.0.0.1:%d/" % s.server_port)
basla = time.time()
p = subprocess.Popen([calisan], env=ortam, cwd=yer)


def bekle(dosya, sure):
    yol, son = os.path.join(sonuc, dosya), time.time() + sure
    while time.time() < son:
        if os.path.exists(yol):
            time.sleep(1)
            return json.load(open(yol, encoding="utf-8"))
        time.sleep(1)
    print("Süre doldu:", dosya, "| klasör:", os.listdir(yer))
    log = os.path.join(veri, "hata_gunlugu.txt")
    if os.path.exists(log):
        print(open(log, encoding="utf-8").read()[-4000:])
    sys.exit(1)


bir = bekle("1.json", 180)
print("1. açılış:", bir)
print("tıklamadan pencereye: %.1f saniye, exe %.1f MB" % ((bir.get("acildi") or 0) - basla, os.path.getsize(exe) / 1e6))
iki = bekle("2.json", 180) if bir["tamam"] else {}
print("2. açılış (güncellenmiş):", iki)
time.sleep(8)
kalan = os.listdir(yer)
print("klasörde:", kalan)
tamam = bir["tamam"] and iki.get("tamam") and bir["gorunur"] and bir["font"] and bir["simge"] and bir.get("com", True) and p.poll() is not None \
    and open(calisan, "rb").read() == ham
print("SONUÇ:", "tamam" if tamam else "HATA")
sys.exit(0 if tamam else 1)
