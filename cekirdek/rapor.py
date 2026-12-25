# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# WORD RAPORU (dosya işleri)
#   - Rapor, metodun kayıt klasöründeki tek bir Word dosyasıdır (yüklenen Word'ün adıyla).
#   - İlk seferde yüklenen Word'den, sonra hep kayıt klasöründeki rapordan devam edilir;
#     Word'de elle yaptığınız düzeltmeler kaybolmaz.
#   - Her yenilemeden önceki hal programın kendi klasöründe saklanır (önceki hale dön).
# Word'ün içeriğini değiştiren kısım: motor/word_rapor.py
# ---------------------------------------------------------------------------
import datetime as dt
import os
import shutil

from motor import word_bakir, word_rapor
from motor.excel_hesap import onbellekleri_guncelle
from motor.word_guncelle import WordPaket
from motor.xlsx_paket import XlsxPaket

from .belge import metot_kayit_klasoru, _iz
from .personel import ad_bul

ONCEKI = "word_onceki.docx"
MODULLER = {"bakir": word_bakir}            # düzen tanımındaki "rapor" değeri; yoksa AKM'ninki


def modul(metot):
    """Bu metodun raporunu yazan bölüm"""
    from . import duzen
    t = metot.veri.get("tanim")
    ad = duzen.tanim_oku(t).get("rapor") if t in duzen.tanim_dosyalari() else None
    return MODULLER.get(ad, word_rapor)


def rapor_yolu(metot, ayarlar):
    return os.path.join(metot_kayit_klasoru(ayarlar, metot.ad), metot.kayit_adi("word"))


def rapor_ac(metot, ayarlar):
    """Kayıt klasöründeki rapor (yoksa yüklenen Word) -> WordPaket"""
    yol = rapor_yolu(metot, ayarlar)
    kaynak = yol if os.path.exists(yol) else metot.sablon_yolu("word")
    s = metot.sifre("word")
    return WordPaket(kaynak, [s] if s else None)


def excel_hali(belge, girisler):
    """Excel'in ekrandaki değerlerle hesaplanmış hali (bytes). Dosyaya yazmaz."""
    p = XlsxPaket.bytes_ile(belge.paket.zip_bytes())
    p.cozulebilir = set(belge.paket.cozulebilir)
    for (sayfa, hucre), v in girisler.items():
        p.yaz(sayfa, hucre, v)
    onbellekleri_guncelle(p)
    return p.zip_bytes()


def hazirla(metot, ayarlar, mv, kk, isaretli, ornekleme, revizyon, eski_isaretler, ek=None):
    """mv, kk: Excel içerikleri (bytes; kk None olabilir). Raporu yenileyip kaydeder; yapılanların özetini döner."""
    mod = modul(metot)
    v = mod.Veri(mv, kk)
    eksik = v.eksikler()
    if eksik:
        raise ValueError("Excel'de henüz hesaplanmamış sonuçlar var: %s. Önce bu adımları doldurun." % ", ".join(eksik))
    wd = rapor_ac(metot, ayarlar)
    kisiler = [(k, ad_bul(ayarlar, k)) for k in v.analistler()]
    sonuc = mod.rapor_yenile(wd, v, kisiler, isaretli, ornekleme, revizyon, eski_isaretler, ek)
    if not sonuc["tablolar"]:
        raise ValueError("Word'de tabloların yerleri bulunamadı. Dosyalar'dan doğru Word raporunu yüklediğinizden emin olun.")
    yol = rapor_yolu(metot, ayarlar)
    try:
        os.makedirs(os.path.dirname(yol), exist_ok=True)
        yedek = os.path.join(metot.klasor, ONCEKI)
        shutil.copyfile(yol if os.path.exists(yol) else metot.sablon_yolu("word"), yedek + ".tmp")
        wd.kaydet(yol)
        os.replace(yedek + ".tmp", yedek)
    except PermissionError:
        raise PermissionError("%s açık olduğu için yazılamadı. Word'de kapatıp yeniden deneyin." % os.path.basename(yol))
    except OSError as h:
        raise OSError("%s yazılamadı (%s)." % (os.path.basename(yol), h.strerror or h))
    kisi_izi = (metot.veri.get("rapor") or {}).get("revizyon_kisileri")
    if revizyon:                                 # sonraki revizyonda kimin eklenip çıktığını söyleyebilmek için
        kisi_izi = {"no": revizyon["no"], "kisiler": word_rapor.katilan_adlari(wd)}
    metot.veri["rapor"] = {"revizyon_kisileri": kisi_izi, "zaman": dt.datetime.now().strftime("%d.%m.%Y %H:%M"), "excel": _excel_izi(metot, ayarlar),
                           "isaretli": sorted(isaretli), "ornekleme": bool(ornekleme)}
    metot.kaydet()
    return yol, sonuc


def kisi_farki(metot, ayarlar, wd, analistler):
    """Son revizyondan bu yana kimler değişti: (eklenen kısaltmalar, çıkanların adları). Revizyondaki kişiler, programın eklediği
    revizyonda saklanır; ilk seferde yüklenen Word'ün 'Çalışmaya katılanlar'ından okunur."""
    r = word_rapor.revizyonlar(wd)
    iz = (metot.veri.get("rapor") or {}).get("revizyon_kisileri")
    if iz and r and iz["no"] == r[-1][0]:
        eski = iz["kisiler"]
    else:
        s = metot.sifre("word")
        ilk = WordPaket(metot.sablon_yolu("word"), [s] if s else None)
        ayni = r and [x[0] for x in word_rapor.revizyonlar(ilk)][-1:] == [r[-1][0]]
        eski = word_rapor.katilan_adlari(ilk if ayni else wd)
    if not eski or not analistler:
        return [], []
    kalan, eklenen = list(eski), []
    for k in analistler:
        x = word_rapor.ad_esle(k, ad_bul(ayarlar, k), kalan)
        if x:
            kalan.remove(x)
        else:
            eklenen.append(k)
    return eklenen, [word_rapor.ad_bicimle(x) for x in kalan]


def _excel_izi(metot, ayarlar):
    """Rapor hazırlandıktan sonra Excel değişti mi diye bakmak için"""
    out = {}
    for rol in ("mv", "kk"):
        if metot.sablon_yolu(rol) and (rol == "kk" or ayarlar["kayit_sekli"] == "uzerine_yaz"):
            iz = _iz(os.path.join(metot_kayit_klasoru(ayarlar, metot.ad), metot.kayit_adi(rol)))
            out[rol] = list(iz) if iz else None
    return out


def durum(metot, ayarlar):
    """('bos' | 'eksik' | 'uygun', açıklama)"""
    r = metot.veri.get("rapor")
    if not r or not os.path.exists(rapor_yolu(metot, ayarlar)):
        return "bos", "Henüz hazırlanmadı"
    if r.get("excel") != _excel_izi(metot, ayarlar):
        return "eksik", "Excel rapordan sonra değişti"
    return "uygun", "%s tarihinde hazırlandı" % r["zaman"]


def onceki_var(metot):
    return os.path.exists(os.path.join(metot.klasor, ONCEKI))


def onceki_hale_don(metot, ayarlar):
    """Son yenilemeden önceki raporu geri getirir (bir adım)."""
    yedek, yol = os.path.join(metot.klasor, ONCEKI), rapor_yolu(metot, ayarlar)
    try:
        shutil.copyfile(yedek, yol + ".tmp")
        os.replace(yol + ".tmp", yol)
    except PermissionError:
        if os.path.exists(yol + ".tmp"):
            os.remove(yol + ".tmp")
        raise PermissionError("%s açık olduğu için geri alınamadı. Word'de kapatıp yeniden deneyin." % os.path.basename(yol))
    os.remove(yedek)
    if metot.veri.get("rapor"):
        metot.veri["rapor"]["excel"] = None        # rapor artık Excel'den eski
        metot.kaydet()
