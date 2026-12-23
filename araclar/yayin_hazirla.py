# -*- coding: utf-8 -*-
# Yayın için surum.json ve notlar.md üretir (GitHub Actions çalıştırır).
import hashlib, json, os, re, sys

kok = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
exe = sys.argv[1]
surum = open(os.path.join(kok, "SURUM.txt"), encoding="utf-8").read().strip()
kod = open(os.path.join(kok, "arayuz", "ana_pencere.py"), encoding="utf-8").read()
if 'SURUM = "%s"' % surum not in kod:
    sys.exit("SURUM.txt (%s) ile arayuz/ana_pencere.py içindeki SURUM aynı değil." % surum)
y = open(os.path.join(kok, "YENILIKLER.md"), encoding="utf-8").read()
m = re.search(r"^## %s\s*\n(.*?)(?=^## |\Z)" % re.escape(surum), y, re.M | re.S)
notlar = [x[2:].strip() for x in (m.group(1) if m else "").splitlines() if x.startswith("- ")]
veri = open(exe, "rb").read()
k = os.path.dirname(exe)
with open(os.path.join(k, "surum.json"), "w", encoding="utf-8") as f:
    json.dump({"surum": surum, "dosya": os.path.basename(exe), "boyut": len(veri),
               "sha256": hashlib.sha256(veri).hexdigest(), "notlar": notlar}, f, ensure_ascii=False, indent=2)
with open(os.path.join(k, "notlar.md"), "w", encoding="utf-8") as f:
    f.write("\n".join("- " + n for n in notlar) + "\n\nKurulum: EgetestMV.exe dosyasını indirip çalıştırın.\n")
print(surum, len(veri), notlar)
