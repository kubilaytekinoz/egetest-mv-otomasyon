# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# AYARLAR
# Uygulamanın ayarlarını ve yüklenen şablon dosyalarını bilgisayarda saklar.
#
# Nerede saklanır?
#   Windows: C:\Users\<kullanıcı>\AppData\Roaming\EgetestMV\
#       ayarlar.json   -> kayıt şekli, kayıt klasörü, dosya şifreleri
#       sablon\        -> bir kez yüklenen şablon dosyalarının kopyası
# Bu klasör program klasöründen ayrı olduğu için program silinip yeniden
# indirilse (git clone) bile ayarlar ve şablonlar kaybolmaz.
# GitHub'a hiçbir zaman gönderilmez.
# ---------------------------------------------------------------------------
import json
import os


def veri_klasoru():
    """Ayarların ve şablonların durduğu klasör."""
    # Test için başka bir klasör kullanmak istenirse EGETEST_MV_VERI ortam değişkeni verilir
    k = os.environ.get("EGETEST_MV_VERI")
    if not k:
        taban = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), ".config")
        k = os.path.join(taban, "EgetestMV")
    os.makedirs(os.path.join(k, "sablon"), exist_ok=True)
    return k


def sablon_klasoru():
    return os.path.join(veri_klasoru(), "sablon")


def varsayilan_kayit_klasoru():
    """Kaydedilen dosyaların varsayılan yeri: Belgeler\\Egetest Metot Validasyon"""
    belgeler = os.path.join(os.path.expanduser("~"), "Documents")
    if not os.path.isdir(belgeler):
        belgeler = os.path.expanduser("~")
    return os.path.join(belgeler, "Egetest Metot Validasyon")


# Ayar dosyasında olmayan bir ayar istenirse bu değerler kullanılır
VARSAYILAN = {
    # "uzerine_yaz": çalışma dosyasının üzerine yazar (tek güncel dosya)
    # "yeni_kopya" : her kayıtta şablondan yeni, tarih-saatli bir kopya oluşturur
    "kayit_sekli": "uzerine_yaz",
    "kayit_klasoru": "",
    # Yüklenen şablonlar: rol -> {"dosya": "sablon klasöründeki ad", "orijinal": "ilk seçilen yol"}
    # rol: "mv" (metot validasyon Excel'i), "kk" (kalite kontrol kartı), "word" (Word raporu)
    "sablonlar": {},
    # Dosya şifreleri: rol -> şifre (şablon yüklenirken sorulur ve burada saklanır)
    "sifreler": {},
}


class Ayarlar:
    def __init__(self):
        self.yol = os.path.join(veri_klasoru(), "ayarlar.json")
        self.veri = dict(VARSAYILAN)
        if os.path.exists(self.yol):
            try:
                with open(self.yol, encoding="utf-8") as f:
                    self.veri.update(json.load(f))
            except (OSError, ValueError):
                pass  # bozuk ayar dosyası -> varsayılanlarla devam
        if not self.veri.get("kayit_klasoru"):
            self.veri["kayit_klasoru"] = varsayilan_kayit_klasoru()

    def __getitem__(self, anahtar):
        return self.veri.get(anahtar, VARSAYILAN.get(anahtar))

    def __setitem__(self, anahtar, deger):
        self.veri[anahtar] = deger
        self.kaydet()

    def kaydet(self):
        with open(self.yol, "w", encoding="utf-8") as f:
            json.dump(self.veri, f, ensure_ascii=False, indent=2)

    # --- şablonlar ---------------------------------------------------------
    def sablon_yolu(self, rol):
        """Yüklenmiş şablonun bilgisayardaki yolu; yüklenmemişse None."""
        s = (self["sablonlar"] or {}).get(rol)
        if not s:
            return None
        yol = os.path.join(sablon_klasoru(), s["dosya"])
        return yol if os.path.exists(yol) else None

    def sablon_adi(self, rol):
        s = (self["sablonlar"] or {}).get(rol)
        return s["dosya"] if s else None

    def sifre(self, rol):
        return (self["sifreler"] or {}).get(rol)
