#!/usr/bin/env bash
# ---------------------------------------------------------------------------
# EGETEST MV SUNUCUSU KURULUMU  (Ubuntu / Debian, root ile)
#
#   Kur ya da güncelle :  curl -fsSL <adres>/sunucu/kur.sh | bash
#   Bağlantı kodunu gör:  egetest-mv kod
#   Durumu gör         :  egetest-mv durum
#   Kaldır             :  egetest-mv kaldir       (veriler /var/lib/egetest-mv içinde kalır)
#
# Sunucudaki diğer uygulamalara dokunmaz: paket kurmaz, hiçbir servisi durdurmaz / yeniden başlatmaz, sunucuyu yeniden başlatmaz.
# Kendi kullanıcısıyla, kendi klasöründe, boş bulduğu bir portta, işlemci ve bellek sınırıyla çalışır.
# ---------------------------------------------------------------------------
set -euo pipefail

AD=egetest-mv
KULLANICI=egetestmv
KOD=/opt/$AD
VERI=/var/lib/$AD
BIRIM=/etc/systemd/system/$AD.service
KAYNAK=${EGETEST_KAYNAK:-https://raw.githubusercontent.com/kubilaytekinoz/egetest-mv-otomasyon/main/sunucu}

# Betik yarım inerse hiçbir şey çalışmasın diye her şey bu fonksiyonda; en alttaki satır gelmeden başlamaz
ana() {
dur() { echo; echo "DURDU: $*"; echo "Diğer uygulamalara dokunulmadı."; exit 1; }
ayar() { python3 -c 'import json,sys; print(json.load(open(sys.argv[1]))[sys.argv[2]])' "$VERI/ayar.json" "$1"; }

[ "$(id -u)" = 0 ] || dur "Bu komut root ile çalışır (başına sudo yazın)."

case "${1:-kur}" in
  kod)   exec python3 "$KOD/egetest_sunucu.py" "$VERI" kod ;;
  durum) systemctl --no-pager status "$AD" || true; journalctl -u "$AD" -n 15 --no-pager || true; exit 0 ;;
  kaldir)
    PORT=$(ayar port 2>/dev/null || true)
    systemctl disable --now "$AD" 2>/dev/null || true
    rm -f "$BIRIM" "/usr/local/bin/$AD"; rm -rf "$KOD"; systemctl daemon-reload
    if [ -n "$PORT" ] && [ -f "$VERI/ufw" ]; then ufw delete allow "$PORT/tcp" >/dev/null || true; rm -f "$VERI/ufw"; fi
    echo "Kaldırıldı. Veriler $VERI içinde duruyor; onları da silmek için: rm -rf $VERI"; exit 0 ;;
  kur) ;;
  *) dur "Bilinmeyen seçenek: $1" ;;
esac

echo "Egetest MV sunucusu kuruluyor"
for g in python3 openssl systemctl ss curl; do command -v $g >/dev/null || dur "$g bulunamadı."; done
python3 -c 'import sys,ssl,sqlite3; sys.exit(sys.version_info < (3, 8))' || dur "Python 3.8 ya da yenisi gerekli."

# 1) Yeni kod önce geçici yere iner; bozuk indiyse çalışana dokunulmaz
GECICI=$(mktemp -d); trap 'rm -rf "${GECICI:-}"' EXIT
for d in egetest_sunucu.py kur.sh; do curl -fsSL "$KAYNAK/$d" -o "$GECICI/$d" || dur "$d indirilemedi."; done
python3 -m py_compile "$GECICI/egetest_sunucu.py" || dur "İnen dosya bozuk."

# 2) Kendi kullanıcısı ve klasörleri
id "$KULLANICI" >/dev/null 2>&1 || useradd --system --no-create-home --shell /usr/sbin/nologin "$KULLANICI"
mkdir -p "$KOD" "$VERI"

# 3) İlk kurulum: boş port, anahtar, sertifika. Güncellemede bunlar değişmez, programlara yeniden kod girmek gerekmez.
if [ ! -f "$VERI/ayar.json" ]; then
  PORT=""
  for p in $(seq 8765 8799); do
    if [ -z "$(ss -Htan state listening "sport = :$p")" ]; then PORT=$p; break; fi
  done
  [ -n "$PORT" ] || dur "8765 ile 8799 arasında boş port yok."
  IP=${EGETEST_IP:-$(curl -4 -fsS --max-time 8 https://api.ipify.org 2>/dev/null || true)}
  [ -n "$IP" ] || IP=$(ip -4 route get 1.1.1.1 2>/dev/null | sed -n 's/.* src \([0-9.]*\).*/\1/p')
  [ -n "$IP" ] || dur "Sunucunun adresi bulunamadı. Şöyle deneyin: EGETEST_IP=adres bash kur.sh"
  openssl req -x509 -newkey ec -pkeyopt ec_paramgen_curve:prime256v1 -nodes -days 7300 -subj "/CN=egetest-mv" \
    -keyout "$VERI/ozel.pem" -out "$VERI/sertifika.pem" 2>/dev/null || dur "Sertifika oluşturulamadı."
  python3 - "$VERI/ayar.json" "$IP" "$PORT" <<'PY'
import json, secrets, sys
json.dump({"adres": sys.argv[2], "port": int(sys.argv[3]), "anahtar": secrets.token_urlsafe(24)}, open(sys.argv[1], "w"))
PY
fi
PORT=$(ayar port)
chown -R "$KULLANICI:$KULLANICI" "$VERI"; chmod 700 "$VERI"

# 4) Kod ve servis
install -m 644 "$GECICI/egetest_sunucu.py" "$KOD/egetest_sunucu.py"
install -m 755 "$GECICI/kur.sh" "/usr/local/bin/$AD"
cat > "$BIRIM" <<BIRIMSON
[Unit]
Description=Egetest MV sunucusu
After=network-online.target
Wants=network-online.target

[Service]
User=$KULLANICI
Group=$KULLANICI
ExecStart=/usr/bin/env python3 $KOD/egetest_sunucu.py $VERI
Restart=on-failure
RestartSec=5
# diğer uygulamaları yavaşlatmasın, onların dosyalarına erişemesin
MemoryMax=256M
CPUQuota=30%
Nice=10
NoNewPrivileges=yes
ProtectSystem=strict
ProtectHome=yes
PrivateTmp=yes
ReadWritePaths=$VERI

[Install]
WantedBy=multi-user.target
BIRIMSON
systemctl daemon-reload
systemctl enable "$AD" >/dev/null 2>&1
systemctl restart "$AD"

# 5) Güvenlik duvarı açıksa sadece bu portu ekler
if command -v ufw >/dev/null && ufw status 2>/dev/null | grep -q "^Status: active"; then
  ufw status | grep -q "^$PORT/tcp" || { ufw allow "$PORT/tcp" comment "Egetest MV" >/dev/null; touch "$VERI/ufw"; }
fi

# 6) Gerçekten cevap veriyor mu
TAMAM=""
for _ in 1 2 3 4 5 6 7 8 9 10; do
  sleep 1
  if [ "$(curl -ks -o /dev/null -w '%{http_code}' --max-time 3 "https://127.0.0.1:$PORT/" || true)" = 404 ]; then TAMAM=1; break; fi
done
if [ -z "$TAMAM" ]; then
  journalctl -u "$AD" -n 20 --no-pager || true
  systemctl disable --now "$AD" >/dev/null 2>&1 || true
  dur "Servis açılmadı, kapatıldı. Yukarıdaki yazıyı gönderin."
fi

echo
echo "TAMAM. Çalışıyor, port $PORT."
echo "Sunucu firmasının panelinde ayrı bir güvenlik duvarı varsa orada da $PORT/TCP açılmalı."
echo
echo "Programlara yapıştırılacak bağlantı kodu:"
echo
python3 "$KOD/egetest_sunucu.py" "$VERI" kod
echo
echo "Kodu sonra yeniden görmek için: $AD kod"
}

ana "$@"
