# -*- coding: utf-8 -*-
"""
Veri giriş dosyası (VERI_GIRIS_*.xlsx) üretir.

  python giris_sablonu.py --profil profiller/KMVO70_AKM.json --cikti VERI_GIRIS_BOS.xlsx
  python giris_sablonu.py --profil ... --mv "M.V.EXCEL.xlsx" --kk "kart.xlsx" --cikti VERI_GIRIS_MEVCUT.xlsx
      (ikinci kullanım: mevcut dosyalardaki verileri giriş dosyasına geri aktarır;
       yeni çalışmada sadece değişen satırları düzeltmek yeterli olur)
"""
import argparse
import datetime as dt

import json
import os
import sys
import warnings

warnings.filterwarnings("ignore")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import Workbook  # noqa: E402
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side  # noqa: E402
from openpyxl.worksheet.datavalidation import DataValidation  # noqa: E402
from openpyxl.comments import Comment  # noqa: E402

from motor.xlsx_paket import XlsxPaket  # noqa: E402
from motor.excel_hesap import Hesaplayici  # noqa: E402
from mv_otomasyon import sifreler  # noqa: E402

BASLIK = PatternFill("solid", fgColor="1F4E78")
GIRIS = PatternFill("solid", fgColor="FFF2CC")
OPS = PatternFill("solid", fgColor="E2EFDA")
INCE = Side(style="thin", color="BFBFBF")
KENAR = Border(left=INCE, right=INCE, top=INCE, bottom=INCE)

OLCUM_SUTUNLARI = ["Seviye (mg/L)", "Operatör", "Tekrar no", "Tarih", "Sonuç (mg/L)",
                   "İlk tartım (g)", "Son tartım (g)", "Hacim (L)"]
GK_SUTUNLARI = ["Operatör", "Okuma no", "Tarih", "Numune (mg/L)", "Spike (mg/L)", "Spiked teorik (mg/L)",
                "Spiked okunan (mg/L)", "İlk tartım (g)", "Son tartım (g)", "Hacim (L)"]
KK_SUTUNLARI = ["Gözlem (X)", "Gerçek değer", "Personel", "Tarih"]

ACIKLAMA = {
    "Sonuç (mg/L)": "Sonucu doğrudan yazın VEYA ilk/son tartımı girin (o zaman sonuç Excel'deki formülle hesaplanır).",
    "İlk tartım (g)": "Boş süzgeç tartımı (g).",
    "Son tartım (g)": "Kurutma sonrası süzgeç tartımı (g).",
    "Hacim (L)": "Boş bırakılırsa GENEL sayfasındaki numune hacmi kullanılır.",
    "Operatör": "GENEL sayfasındaki kısaltma (ST, MA...) veya operatör no.",
    "Spiked teorik (mg/L)": "Boşsa Numune + Spike alınır.",
    "Spiked okunan (mg/L)": "Okunan değeri yazın VEYA ilk/son tartımı girin.",
}


def _sayfa(wb, ad, basliklar, genislik=15, not_metni=None):
    ws = wb.create_sheet(ad)
    for i, b in enumerate(basliklar, 1):
        c = ws.cell(1, i, b)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = BASLIK
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = KENAR
        if b in ACIKLAMA:
            c.comment = Comment(ACIKLAMA[b], "Otomasyon")
        ws.column_dimensions[c.column_letter].width = max(genislik, len(b) + 3)
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "A2"
    if not_metni:
        k = len(basliklar) + 2
        ws.cell(1, k, "NOT").font = Font(bold=True)
        for j, s in enumerate(not_metni.split("\n")):
            ws.cell(2 + j, k, s).font = Font(italic=True, color="7F7F7F")
        ws.column_dimensions[ws.cell(1, k).column_letter].width = 70
    return ws


def _satir_yaz(ws, r, degerler, basliklar):
    for i, b in enumerate(basliklar, 1):
        v = degerler.get(b)
        if b not in ("İlk tartım (g)", "Son tartım (g)"):
            v = _yuvarla(v)
        c = ws.cell(r, i, v)
        c.border = KENAR
        c.fill = OPS if b in ("İlk tartım (g)", "Son tartım (g)", "Hacim (L)") else GIRIS
        if isinstance(v, (dt.date, dt.datetime)):
            c.number_format = "DD.MM.YYYY"
        elif b in ("İlk tartım (g)", "Son tartım (g)"):
            c.number_format = "0.00000"


def _bos_satirlar(ws, bas, adet, basliklar):
    for r in range(bas, bas + adet):
        _satir_yaz(ws, r, {}, basliklar)


def _tarih(v):
    if isinstance(v, (int, float)) and 20000 < v < 80000:
        return (dt.datetime(1899, 12, 30) + dt.timedelta(days=v)).date()
    if isinstance(v, dt.datetime):
        return v.date()
    return v


def _yuvarla(v):
    return round(v, 6) if isinstance(v, float) else v


def olustur(profil, cikti, mv=None, kk=None, kk_sifreler=None, word=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "GENEL"
    p = profil
    h = None
    if mv:
        h = Hesaplayici(XlsxPaket(mv, sifreler(p, "mv")).zip_bytes())

    # --- GENEL ---
    for i, b in enumerate(["Ayar", "Değer"], 1):
        c = ws.cell(1, i, b)
        c.font, c.fill = Font(bold=True, color="FFFFFF"), BASLIK
    ayarlar = [("Yeni revizyon no", None, "Boş bırakılırsa Word'e revizyon satırı eklenmez."),
               ("Revizyon tarihi", None, "gg.aa.yyyy"),
               ("Revizyon sayfa no", None, "Örn: 06-17"),
               ("Revizyon açıklaması", None, "Birden fazla madde için Alt+Enter ile alt satıra geçin."),
               ("Tartım katsayısı (mg)", p["tartim_varsayilan"]["katsayi"], "g -> mg dönüşümü"),
               ("Numune hacmi (L)", p["tartim_varsayilan"]["hacim_L"], "Tartım satırında hacim boşsa bu kullanılır.")]
    for r, (k, v, n) in enumerate(ayarlar, 2):
        ws.cell(r, 1, k).font = Font(bold=True)
        c = ws.cell(r, 2, v)
        c.fill, c.border = GIRIS, KENAR
        c.comment = Comment(n, "Otomasyon")
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 50
    ws["B5"].alignment = Alignment(wrap_text=True, vertical="top")
    for i, b in enumerate(["Operatör no", "Kısaltma", "Ad Soyad"], 4):
        c = ws.cell(1, i, b)
        c.font, c.fill = Font(bold=True, color="FFFFFF"), BASLIK
    ws.column_dimensions["D"].width = 12
    ws.column_dimensions["E"].width = 10
    ws.column_dimensions["F"].width = 28
    ops = sorted({a.split("|")[1] for s in p["olcum_setleri"].values() if "yerlesim" in s for a in s["yerlesim"]},
                 key=lambda x: int(x))
    personel = {}
    if h:
        ta = p["olcum_setleri"].get("tekrarlanabilirlik")
        if ta:
            for a, yer in ta["yerlesim"].items():
                if yer.get("etiket"):
                    personel[a.split("|")[1]] = h.deger(ta["sayfa"], yer["etiket"])
    adlar = {}
    if word:
        import re
        from motor.word_guncelle import WordPaket, metin, w
        wd = WordPaket(word, sifreler(p, "word"))
        rx = re.compile(p["word"]["personel_deseni"])
        for par in wd.govde.iter(w + "p"):
            m = rx.match(metin(par))
            if m:
                adlar[m.group(2)] = m.group(1).strip()
    for r, op in enumerate(ops, 2):
        for col, v in ((4, int(op)), (5, personel.get(op)), (6, adlar.get(op))):
            c = ws.cell(r, col, v)
            c.fill, c.border = GIRIS, KENAR
    ws.cell(1, 8, "NOT").font = Font(bold=True)
    for j, t in enumerate(["Ad Soyad, Word'deki 'Çalışmaya katılanlar' listesine yazılır.",
                           "Kısaltma, Excel'deki ST / MA / RA etiketlerine yazılır.",
                           "Operatör no, Excel'deki sütun/blok yerini belirler (1, 2, 3)."], 2):
        ws.cell(j, 8, t).font = Font(italic=True, color="7F7F7F")
    ws.column_dimensions["H"].width = 62

    kisa = {op: personel.get(op) for op in ops}

    # --- ölçüm setleri ---
    for ad, ayar in p["olcum_setleri"].items():
        if ad == "geri_kazanim":
            ws2 = _sayfa(wb, ayar["giris_sayfasi"], GK_SUTUNLARI, not_metni=(
                "Her operatör için %d okuma.\nOkunan değeri ya da ilk/son tartımı girin." % ayar["tekrar_sayisi"]))
            r = 2
            bekleyen = []
            if h:
                for op, yer in sorted(ayar["operator_yerlesim"].items(), key=lambda kv: kv[1]["satir"]):
                    etiket = str(h.deger(ayar["sayfa"], yer["etiket"]) or "")
                    trh = None
                    if "/" in etiket:
                        try:
                            trh = dt.datetime.strptime(etiket.split("/")[1], "%d.%m.%Y").date()
                        except ValueError:
                            pass
                    for i in range(ayar["tekrar_sayisi"]):
                        rr = yer["satir"] + i
                        d = {"Operatör": kisa.get(op) or int(op), "Tarih": trh}
                        for alan, col in ayar["sutunlar"].items():
                            v = h.deger(ayar["sayfa"], "%s%d" % (col, rr))
                            d[{"Okuma no": "Okuma no", "Numune": "Numune (mg/L)", "Spike": "Spike (mg/L)",
                               "Spiked teorik": "Spiked teorik (mg/L)", "Sonuç": "Spiked okunan (mg/L)"}[alan]] = v
                        d["_sev"] = d.get("Spiked teorik (mg/L)")
                        bekleyen.append(d)
                for d in _tartimlari_esle(h, ayar.get("tartim_alani"), bekleyen, "Spiked okunan (mg/L)", "Operatör"):
                    _satir_yaz(ws2, r, d, GK_SUTUNLARI)
                    r += 1
            _bos_satirlar(ws2, r, 10, GK_SUTUNLARI)
            continue

        ws2 = _sayfa(wb, ayar["giris_sayfasi"], OLCUM_SUTUNLARI, not_metni=(
            "Her seviye ve her operatör için %d tekrar olmalı.\n"
            "Seviyeler: %s mg/L\n"
            "Sonucu ya yazın ya da ilk/son tartımı girin (yeşil sütunlar).\n"
            "Satır sırası önemli değil; program seviye/operatör/tekrar no'ya göre dizer." %
            (ayar["tekrar_sayisi"], ", ".join(ayar["seviyeler"]))))
        r = 2
        bekleyen = []
        if h:
            for a, yer in ayar["yerlesim"].items():
                sv, op = a.split("|")
                trh0 = _tarih(h.deger(ayar["sayfa"], yer["tarih"])) if yer.get("tarih") else None
                for i in range(ayar["tekrar_sayisi"]):
                    rr = yer["satir"] + i
                    trh = None
                    ref_y = ayar["yerlesim"].get("%s|%s" % (ayar["seviyeler"][0], op), {})
                    if ref_y.get("tarih_sutun"):
                        trh = _tarih(h.deger(ayar["sayfa"], "%s%d" % (ref_y["tarih_sutun"], rr)))
                    d = {"Seviye (mg/L)": int(sv) if sv.isdigit() else sv, "Operatör": kisa.get(op) or int(op),
                         "Tekrar no": i + 1, "Tarih": trh or trh0,
                         "Sonuç (mg/L)": h.deger(ayar["sayfa"], "%s%d" % (yer["sutun"], rr))}
                    d["_sev"] = float(sv)
                    bekleyen.append(d)
            for d in _tartimlari_esle(h, ayar.get("tartim_alani"), bekleyen, "Sonuç (mg/L)", "Operatör"):
                _satir_yaz(ws2, r, d, OLCUM_SUTUNLARI)
                r += 1
        _bos_satirlar(ws2, r, 10, OLCUM_SUTUNLARI)

        kkc = ayar.get("kalite_kontrol")
        if kkc and kkc.get("ek_giris_sayfasi"):
            ws3 = _sayfa(wb, kkc["ek_giris_sayfasi"], KK_SUTUNLARI, not_metni=(
                "Kalite kontrol kartına, validasyon verilerinden SONRA eklenecek rutin kontrol ölçümleri.\n"
                "İlk %d nokta otomatik olarak %s sayfasının %s mg/L verisinden gelir." %
                (len([a for a in ayar["yerlesim"] if a.startswith(kkc["seviye"] + "|")]) * ayar["tekrar_sayisi"],
                 ayar["giris_sayfasi"], kkc["seviye"])))
            r = 2
            if kk:
                hk = Hesaplayici(XlsxPaket(kk, kk_sifreler or sifreler(p, "kk")).zip_bytes())
                n0 = len([a for a in ayar["yerlesim"] if a.startswith(kkc["seviye"] + "|")]) * ayar["tekrar_sayisi"]
                for rr in range(kkc["ilk_satir"] + n0, kkc["son_satir"] + 1):
                    g = hk.deger(kkc["sayfa"], "%s%d" % (kkc["gozlem"], rr))
                    if isinstance(g, (int, float)):
                        _satir_yaz(ws3, r, {"Gözlem (X)": _yuvarla(g),
                                            "Gerçek değer": hk.deger(kkc["sayfa"], "%s%d" % (kkc["gercek"], rr)),
                                            "Personel": hk.deger(kkc["sayfa"], "%s%d" % (kkc["personel"], rr)),
                                            "Tarih": _tarih(hk.deger(kkc["sayfa"], "%s%d" % (kkc["tarih"], rr)))},
                                   KK_SUTUNLARI)
                        r += 1
            _bos_satirlar(ws3, r, 20, KK_SUTUNLARI)

    # --- düz tablolar ---
    for ad, ayar in p["tablolar"].items():
        bas = list(ayar["sutunlar"].keys())
        ws2 = _sayfa(wb, ayar["giris_sayfasi"], bas, not_metni=(
            "Tam %d satır girilmeli (Excel'deki formül aralığı sabit)." % ayar["satir_sayisi"]
            if ayar.get("tam_dolu") else "En fazla %d satır." % ayar["satir_sayisi"]))
        if ad == "ornekleme":
            ws2.column_dimensions["C"].width = 55
            ws2.column_dimensions["A"].width = 24
        for i in range(ayar["satir_sayisi"]):
            d = {}
            if h:
                for alan, col in ayar["sutunlar"].items():
                    v = h.deger(ayar["sayfa"], "%s%d" % (col, ayar["ilk_satir"] + i))
                    d[alan] = _tarih(v) if alan == "Tarih" else _yuvarla(v)
            _satir_yaz(ws2, 2 + i, d, bas)

    # personel doğrulama listesi
    for ws_ in wb.worksheets[1:]:
        basl = [c.value for c in ws_[1]]
        for ad in ("Operatör",):
            if ad in basl:
                col = ws_.cell(1, basl.index(ad) + 1).column_letter
                dv = DataValidation(type="list", formula1="=GENEL!$E$2:$E$%d" % (len(ops) + 1), allow_blank=True)
                dv.error = "GENEL sayfasındaki kısaltmalardan birini seçin."
                ws_.add_data_validation(dv)
                dv.add("%s2:%s500" % (col, col))
    wb.save(cikti)
    return cikti


def _tartimlari_esle(h, alan, kayitlar, sonuc_alani, op_alani):
    """Mevcut dosyadan aktarımda, yardımcı alandaki tartım satırlarını veri satırlarıyla eşleştirir.
    1. tur: birebir aynı değer (tartım sonucu Excel'e değer olarak yapıştırılmışsa).
    2. tur: aynı seviye + tartımı olan operatörde ±0,001 (sonuç elle yuvarlanıp yazılmışsa)."""
    if not alan or not kayitlar:
        return kayitlar
    satirlar = []
    for r in range(alan["ilk_satir"], alan["son_satir"] + 1):
        ilk = h.deger(alan["sayfa"], "%s%d" % (alan["ilk"], r))
        son = h.deger(alan["sayfa"], "%s%d" % (alan["son"], r))
        v = h.deger(alan["sayfa"], "%s%d" % (alan["sonuc"], r))
        if isinstance(ilk, (int, float)) and isinstance(son, (int, float)) and isinstance(v, float):
            satirlar.append({"r": r, "ilk": ilk, "son": son, "v": v,
                             "hacim": h.deger(alan["sayfa"], "%s%d" % (alan["hacim"], r)),
                             "sev": h.deger(alan["sayfa"], "%s%d" % (alan["seviye"], r))})

    def uygun_seviye(t, d):
        return not isinstance(t["sev"], (int, float)) or d.get("_sev") is None or float(t["sev"]) == float(d["_sev"])

    def ata(t, d):
        d["İlk tartım (g)"], d["Son tartım (g)"], d["Hacim (L)"] = t["ilk"], t["son"], t["hacim"]
        d[sonuc_alani] = None
        satirlar.remove(t)

    for d in kayitlar:
        x = d.get(sonuc_alani)
        if not isinstance(x, float):
            continue
        for t in satirlar:
            if t["v"] == x and uygun_seviye(t, d):
                ata(t, d)
                break
    tartimli_op = {(d[op_alani], d.get("_sev")) for d in kayitlar if d.get("İlk tartım (g)") is not None}
    for d in kayitlar:
        x = d.get(sonuc_alani)
        if not isinstance(x, (int, float)) or (d[op_alani], d.get("_sev")) not in tartimli_op:
            continue
        for t in satirlar:
            if abs(t["v"] - x) <= 0.001 and uygun_seviye(t, d):
                ata(t, d)
                break
    for d in kayitlar:
        d.pop("_sev", None)
    return kayitlar


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--profil", required=True)
    ap.add_argument("--cikti", required=True)
    ap.add_argument("--mv")
    ap.add_argument("--kk")
    ap.add_argument("--word")
    a = ap.parse_args()
    prof = json.load(open(a.profil, encoding="utf-8"))
    print(olustur(prof, a.cikti, a.mv, a.kk, word=a.word))
