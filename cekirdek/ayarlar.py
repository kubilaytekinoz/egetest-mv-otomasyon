# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# AYARLAR
# Uygulamanın ayarlarını ve yüklenen şablon dosyalarını bilgisayarda saklar.
#
# Nerede saklanır?
#   Windows: C:\Users\<kullanıcı>\AppData\Roaming\EgetestMV\
#       ayarlar.json   -> bütün metotlar için ortak ayarlar (kayıt şekli, kayıt klasörü)
#       metotlar\      -> her metodun kendi klasörü (dosyalar, şifreler, ekranlar)
# Bu klasör program klasöründen ayrı olduğu için program silinip yeniden
# indirilse (git clone) bile ayarlar ve şablonlar kaybolmaz.
# GitHub'a hiçbir zaman gönderilmez.
# ---------------------------------------------------------------------------
import json
import os
import shutil
import sys


def program_klasoru():
    """Programın kendi klasörü (.exe olarak çalışırken de doğru yeri verir)."""
    if getattr(sys, "frozen", False):
        return getattr(sys, "_MEIPASS", os.path.dirname(sys.executable))
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def veri_klasoru():
    """Ayarların ve şablonların durduğu klasör."""
    # Test için başka bir klasör kullanmak istenirse EGETEST_MV_VERI ortam değişkeni verilir
    k = os.environ.get("EGETEST_MV_VERI")
    if not k:
        taban = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), ".config")
        k = os.path.join(taban, "EgetestMV")
    os.makedirs(k, exist_ok=True)
    return k


def sablon_klasoru():
    """Eski sürümün (2.0.0) şablon klasörü; sadece taşıma için duruyor."""
    return os.path.join(veri_klasoru(), "sablon")


def varsayilan_kayit_klasoru():
    """Kaydedilen dosyaların varsayılan yeri: Belgeler\\Egetest Metot Validasyon"""
    ad = "Egetest Metot Validasyon"
    ev = os.path.expanduser("~")
    eski = os.path.join(ev, "Documents", ad)
    if os.path.isdir(eski):                 # daha önce buraya kaydedildiyse burada devam et
        return eski
    for belgeler in (_belgeler_klasoru(), os.path.join(ev, "Documents"), ev):
        if belgeler and os.path.isdir(belgeler):
            return os.path.join(belgeler, ad)
    return os.path.join(ev, ad)


def _belgeler_klasoru():
    """Windows'taki gerçek Belgeler klasörü (OneDrive'a taşınmışsa orası)."""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders") as k:
            return os.path.expandvars(winreg.QueryValueEx(k, "Personal")[0])
    except (ImportError, OSError):
        return None


def json_yaz(yol, veri):
    """Önce geçici dosyaya yazar, sonra yerine koyar: yazarken elektrik giderse eski dosya bozulmaz."""
    gecici = yol + ".tmp"
    with open(gecici, "w", encoding="utf-8") as f:
        json.dump(veri, f, ensure_ascii=False, indent=2)
        f.flush()
        os.fsync(f.fileno())
    os.replace(gecici, yol)


# Ayar dosyasında olmayan bir ayar istenirse bu değerler kullanılır
VARSAYILAN = {
    # "uzerine_yaz": çalışma dosyasının üzerine yazar (tek güncel dosya)
    # "yeni_kopya" : her kayıtta şablondan yeni, tarih-saatli bir kopya oluşturur
    "kayit_sekli": "uzerine_yaz",
    "kayit_klasoru": "",
    # Sol menüde kapalı (daraltılmış) kategoriler
    "kapali_kategoriler": [],
    # Sol menü daraltılmış mı
    "menu_dar": False,
    # Son pencere boyutu: {"g": genişlik, "y": yükseklik, "tam": tam ekran mı}; her zaman ana ekranda açılır
    "pencere": None,
    # En son açılan metodun kodu; program onunla açılır
    "son_metot": None,
    # Personel listesi: [{"ad": "Mert Akın", "kisa": "MA"}, ...]  (cekirdek/personel.py)
    "personel": [],
    # Sunucu (cekirdek/sunucu.py): görevler ve gelen ölçümler
    "sunucu_kodu": "",           # bağlantı kodu; sunucu kurulunca verilir, bir kez girilir
    "sunucu_oturum": None,       # "oturum açık kalsın" denmişse sunucunun giriş cevabı (şifre değil)
    "sunucusuz": False,          # açılışta giriş sorulmasın, program tek başına çalışsın
    "esitleme": None,            # metotlar sunucuyla eşitlensin mi (admin): None = henüz sorulmadı
    "sunucu_personel": [],       # sunucuyla en son eşitlenen personel listesi: kim nerede eklendi / silindi anlaşılsın
    "son_giren": "",             # hesap değişince bildirimler baştan
    "sunucu_gorulen": [],        # bildirimi gösterilmiş gelişmeler
    "arka_plan": True,           # pencere kapatılınca saatin yanında açık kalsın (sadece girişliyken)
    # Eski sürümden (2.0.0) kalan tek-metot şablon bilgisi; açılışta "AKM" metoduna taşınır.
    # Artık her metodun dosyaları ve şifreleri kendi klasöründe (cekirdek/metotlar.py).
    "sablonlar": {},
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
                # bozuk ayar dosyası -> varsayılanlarla devam; bozuk olan silinmesin, yanında dursun
                try:
                    shutil.copy2(self.yol, self.yol + ".bozuk")
                except OSError:
                    pass
        if not self.veri.get("kayit_klasoru"):
            self.veri["kayit_klasoru"] = varsayilan_kayit_klasoru()

    def __getitem__(self, anahtar):
        return self.veri.get(anahtar, VARSAYILAN.get(anahtar))

    def __setitem__(self, anahtar, deger):
        self.veri[anahtar] = deger
        self.kaydet()

    def kaydet(self):
        json_yaz(self.yol, self.veri)
