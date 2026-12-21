# -*- coding: utf-8 -*-
"""
EGETEST - Metot Validasyon Otomasyonu
=====================================
Ham verileri tek bir giriş dosyasından alır ve şunları yapar:
  * M.V. Excel'deki ilgili hücrelere yazar (formüllere DOKUNMAZ)
  * Tartımlardan gelen sonuçları Excel'in kendi formülüyle (yardımcı alan) bulur
  * ANOVA (Veri Çözümleme) tablolarını yeniden hesaplayıp aynı hücrelere yazar
  * Kalite kontrol kartını doldurur
  * Word raporunda sayıları, revizyon satırını, başlığı, personeli ve grafiği günceller
  * Dosyaları aynı şifrelerle, ayrı bir çıktı klasörüne kaydeder
  * Tüm UYGUN / UYGUN DEĞİL sonuçlarını bir kontrol raporunda listeler

Kullanım:
  python mv_otomasyon.py                      -> pencere açılır
  python mv_otomasyon.py --giris VERI_GIRIS.xlsx --profil profiller/KMVO70_AKM.json \
        --mv "M.V.EXCEL.xlsx" --kk "kalite kontrol kartı.xlsx" --word "KMVÖ70.docx" --cikti cikti
"""
import argparse
import datetime as dt
import json
import os
import sys
import traceback
import warnings

warnings.filterwarnings("ignore")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import load_workbook  # noqa: E402

from motor.xlsx_paket import XlsxPaket, HataDeger, ref_ayir, sutun_no  # noqa: E402
from motor.excel_hesap import Hesaplayici, onbellekleri_guncelle  # noqa: E402
from motor.anova import tek_etken  # noqa: E402
from motor.word_guncelle import WordPaket, grafik_onbellek_guncelle, tr_sayi  # noqa: E402
import guncelleyici  # noqa: E402


def sifreler(profil, anahtar):
    """Profildeki + bilgisayardaki ayarlar_yerel.json'daki şifreler."""
    yerel = (guncelleyici.yerel_ayarlar().get("sifreler") or {}).get(anahtar) or []
    return list(yerel) + list(profil["dosyalar"].get(anahtar, {}).get("sifreler") or [])


class GirisHatasi(Exception):
    pass


# =====================================================================
# Giriş dosyası okuma
# =====================================================================
def _bos(v):
    return v is None or (isinstance(v, str) and not v.strip())


def _sayi(v, alan, satir, sayfa):
    if _bos(v):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).strip().replace(",", "."))
    except ValueError:
        raise GirisHatasi("%s sayfası %d. satır '%s' sayı değil: %r" % (sayfa, satir, alan, v))


def _tarih(v, alan, satir, sayfa):
    if _bos(v):
        return None
    if isinstance(v, dt.datetime):
        return v.date() if v.time() == dt.time(0) else v
    if isinstance(v, dt.date):
        return v
    s = str(v).strip()
    for f in ("%d.%m.%Y", "%d/%m/%Y", "%Y-%m-%d", "%d.%m.%y"):
        try:
            return dt.datetime.strptime(s, f).date()
        except ValueError:
            pass
    raise GirisHatasi("%s sayfası %d. satır '%s' tarih okunamadı: %r (gg.aa.yyyy yazın)" % (sayfa, satir, alan, v))


def tablo_oku(wb, sayfa):
    """1. satır başlık, 2. satırdan itibaren veri. Boş satırlar atlanır."""
    if sayfa not in wb.sheetnames:
        return None
    ws = wb[sayfa]
    basliklar = []
    for c in ws[1]:
        basliklar.append(str(c.value).strip() if c.value is not None else None)
    satirlar = []
    for r in ws.iter_rows(min_row=2):
        d = {}
        for b, c in zip(basliklar, r):
            if b:
                d[b] = c.value
        if all(_bos(v) for v in d.values()):
            continue
        d["_satir"] = r[0].row
        satirlar.append(d)
    return satirlar


def genel_oku(wb):
    ws = wb["GENEL"]
    ayar = {}
    for r in range(2, ws.max_row + 1):
        k, v = ws.cell(r, 1).value, ws.cell(r, 2).value
        if k:
            ayar[str(k).strip()] = v
    personel = []
    for r in range(2, ws.max_row + 1):
        no, kisa, ad = ws.cell(r, 4).value, ws.cell(r, 5).value, ws.cell(r, 6).value
        if _bos(no) or _bos(kisa):
            continue
        personel.append({"no": str(int(no)) if isinstance(no, (int, float)) else str(no).strip(),
                         "kisa": str(kisa).strip() if kisa else "",
                         "ad": str(ad).strip() if ad else ""})
    return ayar, personel


def _op_no(v, kisa_no, satir, sayfa):
    if _bos(v):
        raise GirisHatasi("%s sayfası %d. satır: 'Operatör' boş." % (sayfa, satir))
    s = str(int(v)) if isinstance(v, (int, float)) else str(v).strip()
    if s in kisa_no.values():
        return s
    if s.upper() in kisa_no:
        return kisa_no[s.upper()]
    raise GirisHatasi("%s sayfası %d. satır: '%s' GENEL sayfasındaki personel listesinde yok." % (sayfa, satir, s))


def _seviye(v):
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip().replace(",", ".")


# =====================================================================
# Ana iş
# =====================================================================
class Otomasyon:
    def __init__(self, profil_yolu, giris_yolu, dosyalar, cikti_klasoru, log=print):
        self.profil = json.load(open(profil_yolu, encoding="utf-8"))
        self.giris_yolu = giris_yolu
        self.dosyalar = dosyalar
        self.cikti = cikti_klasoru
        self.log = log
        self.uyarilar = []
        self.yazilan = 0
        self.anova_sonuclari = []
        self.word_degisim = []

    # ---------------------------------------------------------------
    def calistir(self):
        p = self.profil
        self.log("Profil: %s" % p["ad"])
        gwb = load_workbook(self.giris_yolu, data_only=True)
        self.ayar, self.personel = genel_oku(gwb)
        if not self.personel:
            raise GirisHatasi("GENEL sayfasında personel listesi boş.")
        self.kisa = {x["no"]: x["kisa"] for x in self.personel}
        self.kisa_no = {x["kisa"].upper(): x["no"] for x in self.personel}
        self.katsayi = self.ayar.get("Tartım katsayısı (mg)") or p["tartim_varsayilan"]["katsayi"]
        self.hacim = self.ayar.get("Numune hacmi (L)") or p["tartim_varsayilan"]["hacim_L"]

        # dosyaları aç
        self.paket = {}
        for anahtar in p["dosyalar"]:
            yol = self.dosyalar.get(anahtar) if not anahtar.startswith("_") else None
            if not yol:
                continue
            if anahtar == "word":
                self.word = WordPaket(yol, sifreler(p, anahtar))
                self.log("Açıldı: %s" % os.path.basename(yol))
            else:
                self.paket[anahtar] = XlsxPaket(yol, sifreler(p, anahtar))
                self.log("Açıldı: %s" % os.path.basename(yol))
        if "mv" not in self.paket:
            raise GirisHatasi("M.V. Excel dosyası seçilmedi.")

        # 1) ölçüm setleri (tartım -> sonuç, veri, ANOVA, KK)
        setler = {}
        for ad, ayar in p.get("olcum_setleri", {}).items():
            satirlar = tablo_oku(gwb, ayar["giris_sayfasi"])
            if satirlar is None:
                self.log("- %s: giriş sayfası yok, atlandı" % ad)
                continue
            if ad == "geri_kazanim":
                self.geri_kazanim(ayar, satirlar)
            else:
                setler[ad] = self.olcum_seti(ad, ayar, satirlar)
                if ayar.get("kalite_kontrol") and "kk" in self.paket:
                    self.kalite_kontrol(ayar, setler[ad], gwb)

        # 2) düz tablolar
        for ad, ayar in p.get("tablolar", {}).items():
            satirlar = tablo_oku(gwb, ayar["giris_sayfasi"])
            if satirlar is None:
                self.log("- %s: giriş sayfası yok, atlandı" % ad)
                continue
            self.duz_tablo(ad, ayar, satirlar)

        # 3) önbellekleri (görünen sonuçları) güncelle
        self.hesap = {}
        for anahtar, pk in self.paket.items():
            h, desteksiz = onbellekleri_guncelle(pk)
            self.hesap[anahtar] = h
            if desteksiz:
                self.uyarilar.append("%s: %d formül Python'da hesaplanamadı; Excel açılışta hesaplar." % (anahtar, len(desteksiz)))
            # Excel içindeki grafikler
            for yol in list(pk.parcalar):
                if yol.startswith("xl/charts/chart") and yol.endswith(".xml"):
                    grafik_onbellek_guncelle(pk._xml(yol), self._aralik_fn(h))
                    pk.degisen.add(yol)

        # 4) Word
        if getattr(self, "word", None) is not None:
            self.word_guncelle()

        # 5) kaydet + rapor
        return self.kaydet()

    # ---------------------------------------------------------------
    def _aralik_fn(self, h):
        def fn(sayfa, aralik):
            if sayfa not in h.wb.sheetnames:
                return None
            vals = h.aralik(sayfa, aralik)
            return [None if isinstance(v, HataDeger) else v for v in vals]
        return fn

    def yaz(self, hedef, sayfa, ref, deger):
        self.paket[hedef].yaz(sayfa, ref, deger)
        self.yazilan += 1

    def _tartim_ve_sonuc(self, hedef, alan, kayitlar):
        """Tartımı olan kayıtları yardımcı alana yazar, sonucu Excel'in formülünden alır."""
        tartimli = [k for k in kayitlar if k["ilk"] is not None and k["son"] is not None]
        if not alan:
            return
        satirlar = list(range(alan["ilk_satir"], alan["son_satir"] + 1))
        if len(tartimli) > len(satirlar):
            raise GirisHatasi("%s yardımcı tartım alanı %d satır; %d tartım girildi." %
                              (alan["sayfa"], len(satirlar), len(tartimli)))
        if not tartimli:
            return  # yardımcı alana dokunma
        pk = self.paket[hedef]
        for i, r in enumerate(satirlar):
            k = tartimli[i] if i < len(tartimli) else None
            for anahtar in ("seviye", "ilk", "son", "katsayi", "hacim"):
                ref = "%s%d" % (alan[anahtar], r)
                if pk.formul_mu(alan["sayfa"], ref):
                    continue
                if k is None:
                    deger = None
                else:
                    deger = {"seviye": k.get("seviye_sayi"), "ilk": k["ilk"], "son": k["son"],
                             "katsayi": k.get("katsayi") or self.katsayi,
                             "hacim": k.get("hacim") or self.hacim}[anahtar]
                self.yaz(hedef, alan["sayfa"], ref, deger)
            if k is not None:
                k["_sonuc_ref"] = "%s%d" % (alan["sonuc"], r)
        h = Hesaplayici(pk.zip_bytes())
        for k in tartimli:
            v = h.deger(alan["sayfa"], k["_sonuc_ref"])
            if isinstance(v, HataDeger) or v is None:
                raise GirisHatasi("%s!%s tartım sonucu hesaplanamadı (%s)." % (alan["sayfa"], k["_sonuc_ref"], v))
            if k["sonuc"] is not None and abs(k["sonuc"] - v) > 0.01:
                self.uyarilar.append("%s %d. satır: girilen sonuç %.3f, tartımdan çıkan %.3f -> tartım kullanıldı." %
                                     (k["_sayfa"], k["_satir"], k["sonuc"], v))
            k["sonuc"] = v

    # ---------------------------------------------------------------
    def olcum_seti(self, ad, ayar, satirlar):
        sayfa_ad = ayar["giris_sayfasi"]
        kayitlar = []
        for s in satirlar:
            r = s["_satir"]
            k = {
                "_satir": r, "_sayfa": sayfa_ad,
                "seviye": _seviye(s.get("Seviye (mg/L)")),
                "seviye_sayi": _sayi(s.get("Seviye (mg/L)"), "Seviye", r, sayfa_ad),
                "op": _op_no(s.get("Operatör"), self.kisa_no, r, sayfa_ad),
                "tekrar": _sayi(s.get("Tekrar no"), "Tekrar no", r, sayfa_ad),
                "tarih": _tarih(s.get("Tarih"), "Tarih", r, sayfa_ad),
                "sonuc": _sayi(s.get("Sonuç (mg/L)"), "Sonuç", r, sayfa_ad),
                "ilk": _sayi(s.get("İlk tartım (g)"), "İlk tartım", r, sayfa_ad),
                "son": _sayi(s.get("Son tartım (g)"), "Son tartım", r, sayfa_ad),
                "hacim": _sayi(s.get("Hacim (L)"), "Hacim", r, sayfa_ad),
            }
            if k["sonuc"] is None and (k["ilk"] is None or k["son"] is None):
                raise GirisHatasi("%s sayfası %d. satır: ne sonuç ne de tartım (ilk+son) girilmiş." % (sayfa_ad, r))
            kayitlar.append(k)

        # gruplama ve sayı kontrolü
        gruplar = {}
        for k in kayitlar:
            gruplar.setdefault("%s|%s" % (k["seviye"], k["op"]), []).append(k)
        for g in gruplar.values():
            g.sort(key=lambda k: (k["tekrar"] if k["tekrar"] is not None else 1e9, k["_satir"]))
        n = ayar["tekrar_sayisi"]
        eksik = []
        for anahtar in ayar["yerlesim"]:
            sv, op = anahtar.split("|")
            adet = len(gruplar.get(anahtar, []))
            if adet != n:
                eksik.append("seviye %s mg/L, %s (Operatör %s): %d kayıt var, %d olmalı" %
                             (sv, self.kisa.get(op, "?"), op, adet, n))
        fazla = [g for g in gruplar if g not in ayar["yerlesim"]]
        if eksik or fazla:
            msg = "%s sayfasında veri sayıları uymuyor:\n  - " % sayfa_ad + "\n  - ".join(eksik)
            if fazla:
                msg += "\n  - Bu dosyada yeri olmayan grup(lar): " + ", ".join(fazla)
            raise GirisHatasi(msg)

        # tartım -> sonuç (Excel formülüyle). Sıra: yerleşim sırası
        sirali = []
        for anahtar in ayar["yerlesim"]:
            sirali.extend(gruplar[anahtar])
        # Yardımcı alanda orijinal düzen: önce seviye, sonra kişi
        self._tartim_ve_sonuc(ayar["hedef"], ayar.get("tartim_alani"),
                              sorted(sirali, key=lambda k: (float(k["seviye"]), k["op"], k["tekrar"] or 0)))

        # veri hücreleri
        hedef, sayfa = ayar["hedef"], ayar["sayfa"]
        for anahtar, yer in ayar["yerlesim"].items():
            g = gruplar[anahtar]
            op = anahtar.split("|")[1]
            for i, k in enumerate(g):
                r = yer["satir"] + i
                self.yaz(hedef, sayfa, "%s%d" % (yer["sutun"], r), k["sonuc"])
                if yer.get("personel_sutun"):
                    self.yaz(hedef, sayfa, "%s%d" % (yer["personel_sutun"], r), self.kisa[op])
                if yer.get("tarih_sutun"):
                    self.yaz(hedef, sayfa, "%s%d" % (yer["tarih_sutun"], r), k["tarih"])
            if yer.get("etiket"):
                self.yaz(hedef, sayfa, yer["etiket"], self.kisa[op])
            if yer.get("tarih") and g[0]["tarih"]:
                self.yaz(hedef, sayfa, yer["tarih"], g[0]["tarih"])

        # ANOVA
        an = ayar.get("anova")
        if an:
            for anahtar, yer in an["yerlesim"].items():
                g = gruplar[anahtar]
                op = anahtar.split("|")[1]
                for i, k in enumerate(g):
                    self.yaz(hedef, an["sayfa"], "%s%d" % (yer["sutun"], yer["satir"] + i), k["sonuc"])
                if yer.get("etiket"):
                    self.yaz(hedef, an["sayfa"], yer["etiket"], self.kisa[op])
                if yer.get("tarih") and g[0]["tarih"]:
                    self.yaz(hedef, an["sayfa"], yer["tarih"], g[0]["tarih"])
            for blok in an["bloklar"]:
                sv = blok["seviye"]
                # gruplar, ANOVA sayfasındaki sütun sırasıyla
                sira = sorted([a for a in an["yerlesim"] if a.split("|")[0] == sv],
                              key=lambda a: sutun_no(an["yerlesim"][a]["sutun"]))
                res = tek_etken([[k["sonuc"] for k in gruplar[a]] for a in sira])
                s = an["sayfa"]
                for i, o in enumerate(res["ozet"]):
                    r = blok["ozet_ilk_satir"] + i
                    for col, key in zip("CDEF", ("say", "toplam", "ortalama", "varyans")):
                        self.yaz(hedef, s, "%s%d" % (col, r), o[key])
                r = blok["anova_satir"]
                for col, key in zip("CDEFGH", ("ss_ara", "df_ara", "ms_ara", "F", "p", "F_kritik")):
                    self.yaz(hedef, s, "%s%d" % (col, r), res[key])
                for col, key in zip("CDE", ("ss_ic", "df_ic", "ms_ic")):
                    self.yaz(hedef, s, "%s%d" % (col, r + 1), res[key])
                for col, key in zip("CD", ("ss_top", "df_top")):
                    self.yaz(hedef, s, "%s%d" % (col, r + 3), res[key])
                self.anova_sonuclari.append({"sayfa": s, "seviye": sv, "F": res["F"], "F_kritik": res["F_kritik"],
                                             "p": res["p"], "uygun": res["F"] < res["F_kritik"]})
        self.log("- %s: %d kayıt yazıldı" % (ad, len(kayitlar)))
        return {"gruplar": gruplar, "ayar": ayar}

    # ---------------------------------------------------------------
    def kalite_kontrol(self, ayar, veri, gwb):
        kk = ayar["kalite_kontrol"]
        sv = kk["seviye"]
        sira = sorted([a for a in ayar["yerlesim"] if a.split("|")[0] == sv],
                      key=lambda a: ayar["yerlesim"][a]["satir"])
        noktalar = []
        for a in sira:
            op = a.split("|")[1]
            for k in veri["gruplar"][a]:
                noktalar.append({"gozlem": k["sonuc"], "gercek": float(sv), "personel": self.kisa[op], "tarih": k["tarih"]})
        ek = tablo_oku(gwb, kk.get("ek_giris_sayfasi") or "") or []
        for s in ek:
            r = s["_satir"]
            g = _sayi(s.get("Gözlem (X)"), "Gözlem", r, "KK_EK")
            if g is None:
                continue
            per = s.get("Personel")
            noktalar.append({"gozlem": g,
                             "gercek": _sayi(s.get("Gerçek değer"), "Gerçek değer", r, "KK_EK") or float(sv),
                             "personel": str(per).strip() if per else None,
                             "tarih": _tarih(s.get("Tarih"), "Tarih", r, "KK_EK")})
        kapasite = kk["son_satir"] - kk["ilk_satir"] + 1
        if len(noktalar) > kapasite:
            raise GirisHatasi("Kalite kontrol kartında %d satır yer var, %d nokta girildi." % (kapasite, len(noktalar)))
        for i in range(kapasite):
            r = kk["ilk_satir"] + i
            n = noktalar[i] if i < len(noktalar) else None
            self.yaz("kk", kk["sayfa"], "%s%d" % (kk["gozlem"], r), n and n["gozlem"])
            self.yaz("kk", kk["sayfa"], "%s%d" % (kk["personel"], r), n and n["personel"])
            self.yaz("kk", kk["sayfa"], "%s%d" % (kk["tarih"], r), n and n["tarih"])
            if n:
                self.yaz("kk", kk["sayfa"], "%s%d" % (kk["gercek"], r), n["gercek"])
        self.log("- kalite kontrol kartı: %d nokta yazıldı" % len(noktalar))

    # ---------------------------------------------------------------
    def geri_kazanim(self, ayar, satirlar):
        sayfa_ad = ayar["giris_sayfasi"]
        kayitlar = []
        for s in satirlar:
            r = s["_satir"]
            k = {"_satir": r, "_sayfa": sayfa_ad,
                 "op": _op_no(s.get("Operatör"), self.kisa_no, r, sayfa_ad),
                 "tarih": _tarih(s.get("Tarih"), "Tarih", r, sayfa_ad),
                 "Okuma no": _sayi(s.get("Okuma no"), "Okuma no", r, sayfa_ad),
                 "Numune": _sayi(s.get("Numune (mg/L)"), "Numune", r, sayfa_ad),
                 "Spike": _sayi(s.get("Spike (mg/L)"), "Spike", r, sayfa_ad),
                 "Spiked teorik": _sayi(s.get("Spiked teorik (mg/L)"), "Spiked teorik", r, sayfa_ad),
                 "sonuc": _sayi(s.get("Spiked okunan (mg/L)"), "Spiked okunan", r, sayfa_ad),
                 "ilk": _sayi(s.get("İlk tartım (g)"), "İlk tartım", r, sayfa_ad),
                 "son": _sayi(s.get("Son tartım (g)"), "Son tartım", r, sayfa_ad),
                 "hacim": _sayi(s.get("Hacim (L)"), "Hacim", r, sayfa_ad)}
            if k["Spiked teorik"] is None and k["Numune"] is not None and k["Spike"] is not None:
                k["Spiked teorik"] = k["Numune"] + k["Spike"]
            k["seviye_sayi"] = k["Spiked teorik"]
            if k["sonuc"] is None and (k["ilk"] is None or k["son"] is None):
                raise GirisHatasi("%s sayfası %d. satır: ne 'Spiked okunan' ne de tartım girilmiş." % (sayfa_ad, r))
            kayitlar.append(k)
        gruplar = {}
        for k in kayitlar:
            gruplar.setdefault(k["op"], []).append(k)
        for g in gruplar.values():
            g.sort(key=lambda k: (k["Okuma no"] or 1e9, k["_satir"]))
        n = ayar["tekrar_sayisi"]
        eksik = ["%s (Operatör %s): %d kayıt var, %d olmalı" % (self.kisa.get(op, "?"), op, len(gruplar.get(op, [])), n)
                 for op in ayar["operator_yerlesim"] if len(gruplar.get(op, [])) != n]
        if eksik:
            raise GirisHatasi("%s sayfasında veri sayıları uymuyor:\n  - " % sayfa_ad + "\n  - ".join(eksik))
        sirali = []
        for op in sorted(ayar["operator_yerlesim"], key=lambda o: ayar["operator_yerlesim"][o]["satir"]):
            sirali.extend(gruplar[op])
        self._tartim_ve_sonuc(ayar["hedef"], ayar.get("tartim_alani"), sirali)
        hedef, sayfa = ayar["hedef"], ayar["sayfa"]
        for op, yer in ayar["operator_yerlesim"].items():
            g = gruplar[op]
            etiket = self.kisa[op] + ("/" + g[0]["tarih"].strftime("%d.%m.%Y") if g[0]["tarih"] else "")
            self.yaz(hedef, sayfa, yer["etiket"], etiket)
            for i, k in enumerate(g):
                r = yer["satir"] + i
                for alan, col in ayar["sutunlar"].items():
                    self.yaz(hedef, sayfa, "%s%d" % (col, r), k["sonuc"] if alan == "Sonuç" else k[alan])
        self.log("- geri kazanım: %d kayıt yazıldı" % len(kayitlar))

    # ---------------------------------------------------------------
    def duz_tablo(self, ad, ayar, satirlar):
        sayfa_ad = ayar["giris_sayfasi"]
        n = ayar["satir_sayisi"]
        if ayar.get("tam_dolu") and len(satirlar) != n:
            raise GirisHatasi("%s sayfasında %d satır olmalı, %d satır girilmiş "
                              "(Excel'deki formül aralığı sabit)." % (sayfa_ad, n, len(satirlar)))
        if len(satirlar) > n:
            raise GirisHatasi("%s sayfasına en fazla %d satır girilebilir." % (sayfa_ad, n))
        for i in range(n):
            s = satirlar[i] if i < len(satirlar) else {}
            r = ayar["ilk_satir"] + i
            for alan, col in ayar["sutunlar"].items():
                v = s.get(alan)
                if alan == "Tarih":
                    v = _tarih(v, alan, s.get("_satir", 0), sayfa_ad)
                elif alan == "Personel" and not _bos(v):
                    v = str(v).strip()
                elif isinstance(v, str) and alan.startswith(("Xi", "Gerçek", "Okunan")):
                    v = _sayi(v, alan, s.get("_satir", 0), sayfa_ad)
                self.yaz(ayar["hedef"], ayar["sayfa"], "%s%d" % (col, r), v)
        self.log("- %s: %d satır yazıldı" % (ad, len(satirlar)))

    # ---------------------------------------------------------------
    def word_guncelle(self):
        wcfg = self.profil["word"]
        wd = self.word
        for alan in wcfg.get("sayi_alanlari", []):
            kaynak, sayfa, ref = alan["kaynak"]
            if kaynak not in self.hesap:
                continue
            v = self.hesap[kaynak].deger(sayfa, ref)
            if v is None or isinstance(v, HataDeger):
                self.uyarilar.append("Word '%s': %s!%s değeri hesaplanamadı." % (alan["ad"], sayfa, ref))
                continue
            yeni = tr_sayi(v, alan["ondalik"])
            eski = wd.sayi_degistir(alan["desen"], alan.get("kacinci", 1), yeni)
            if eski is None:
                self.uyarilar.append("Word'de '%s' yazısı bulunamadı." % alan["ad"])
            else:
                self.word_degisim.append("%s: %s -> %s" % (alan["ad"], eski, yeni))

        rev = self.ayar.get("Yeni revizyon no")
        if not _bos(rev):
            rev = str(int(rev)).zfill(2) if isinstance(rev, (int, float)) else str(rev).strip()
            tarih = _tarih(self.ayar.get("Revizyon tarihi"), "Revizyon tarihi", 0, "GENEL") or dt.date.today()
            tstr = tarih.strftime("%d.%m.%Y")
            aciklama = [a.strip() for a in str(self.ayar.get("Revizyon açıklaması") or "").split("\n") if a.strip()]
            if not aciklama:
                aciklama = ["Metot verifikasyon çalışması güncellenmiştir."]
            wd.revizyon_ekle(wcfg.get("revizyon_tablosu", 0), rev,
                             str(self.ayar.get("Revizyon sayfa no") or ""), tstr, aciklama)
            wd.baslik_revizyon(rev, tstr)
            self.word_degisim.append("Revizyon %s (%s) eklendi, sayfa başlıkları güncellendi." % (rev, tstr))

        if wcfg.get("personel_deseni") and any(x["ad"] for x in self.personel):
            wd.personel_yaz(wcfg["personel_deseni"], [(x["no"], x["ad"]) for x in self.personel])
            self.word_degisim.append("Çalışmaya katılanlar listesi yazıldı (%d kişi)." % len(self.personel))

        g = wcfg.get("grafik")
        if g and g["kaynak"] in self.paket:
            pk = self.paket[g["kaynak"]]
            adet = wd.grafikleri_guncelle(self._aralik_fn(self.hesap[g["kaynak"]]),
                                          yeni_gomulu_xlsx=pk.zip_bytes())
            if adet:
                self.word_degisim.append("Kalite kontrol grafiği yeni verilerle güncellendi.")
        self.uyarilar.extend(wd.notlar)

    # ---------------------------------------------------------------
    ONEMLI_DEGERLER = [
        ("LOD", "loq", "D16"), ("LOQ (hesaplanan)", "loq", "D17"),
        ("Tekrarlanabilirlik RSDpool", "TA1", "B40"), ("Tekrarüretilebilirlik RSDpool", "TÜ", "C53"),
        ("Geri kazanım (ortalama)", "GERİ KAZANIM", "H29"),
        ("Geri kazanım relatif belirsizliği", "GERİ KAZANIM", "H34"),
        ("Örneklemeden gelen belirsizlik", "atıksu-örneklemeden gelen", "H25"),
        ("Hacim ve cihaz belirsizliği", "hacim belirsizliği", "G7"),
        ("Birleşik belirsizlik (örneklemeli)", "ÖRN.BELİRSİZLİK", "D11"),
        ("Genişletilmiş belirsizlik (örneklemeli, k=2)", "ÖRN.BELİRSİZLİK", "D12"),
        ("Birleşik belirsizlik (müşteri numunesi)", "BELİRSİZLİK", "D10"),
        ("Genişletilmiş belirsizlik (müşteri numunesi, k=2)", "BELİRSİZLİK", "D11"),
    ]

    def ozet(self):
        """Arayüz ve rapor için yapılandırılmış sonuç."""
        h = self.hesap["mv"]
        kriterler = []
        for (sayfa, ref), v in sorted(h.sonuc.items(), key=lambda kv: (h.wb.sheetnames.index(kv[0][0]),
                                                                          ref_ayir(kv[0][1])[1], sutun_no(ref_ayir(kv[0][1])[0]))):
            if not (isinstance(v, str) and "UYGUN" in v.upper()):
                continue
            col, row = ref_ayir(ref)
            ws = h.wb[sayfa]
            etiket = ""
            for cc in range(sutun_no(col) - 1, 0, -1):
                x = ws.cell(row, cc).value
                if isinstance(x, str) and not x.startswith("="):
                    etiket = x.strip()
                    break
            ust = ""
            for rr in range(row - 1, 0, -1):
                x = ws.cell(rr, sutun_no(col)).value
                if isinstance(x, str) and not x.startswith("=") and "UYGUN" not in x.upper():
                    ust = x.strip()
                    break
            kriterler.append({"sayfa": sayfa, "hucre": ref, "etiket": etiket, "grup": ust,
                              "sonuc": v, "uygun": "DEĞİL" not in v.upper()})
        degerler = []
        for ad, s, r in self.ONEMLI_DEGERLER:
            if s in h.wb.sheetnames:
                v = h.deger(s, r)
                degerler.append({"ad": ad, "deger": v if isinstance(v, (int, float)) else None})
        kk = None
        if "kk" in self.hesap:
            k = self.hesap["kk"]
            lim = {ad: k.deger("veriler", r) for ad, r in
                   [("Xort", "D9"), ("s", "E9"), ("AUL", "F9"), ("ÜUL", "G9"), ("AKL", "H9"), ("ÜKL", "I9")]}
            noktalar = []
            for i in range(9, 90):
                x = k.deger("veriler", "B%d" % i)
                if isinstance(x, (int, float)):
                    t = k.deger("veriler", "M%d" % i)
                    if isinstance(t, (int, float)):
                        t = (dt.date(1899, 12, 30) + dt.timedelta(days=int(t))).strftime("%d.%m.%Y")
                    noktalar.append({"no": i - 8, "x": x, "personel": k.deger("veriler", "L%d" % i),
                                     "tarih": t if isinstance(t, str) else None})
            ok = all(isinstance(v, float) for v in lim.values())
            for n in noktalar:
                n["durum"] = "normal"
                if ok:
                    if n["x"] < lim["AKL"] or n["x"] > lim["ÜKL"]:
                        n["durum"] = "kontrol_disi"
                    elif n["x"] < lim["AUL"] or n["x"] > lim["ÜUL"]:
                        n["durum"] = "uyari"
            kk = {"limitler": lim if ok else None, "noktalar": noktalar}
        hatali = [{"sayfa": s, "hucre": r, "hata": str(v)} for (s, r), v in h.sonuc.items() if isinstance(v, HataDeger)]
        uygunsuz = sum(1 for k in kriterler if not k["uygun"]) + sum(1 for a in self.anova_sonuclari if not a["uygun"])
        return {
            "profil": self.profil["ad"], "giris": os.path.basename(self.giris_yolu),
            "yazilan": self.yazilan, "uygunsuz": uygunsuz,
            "kriterler": kriterler, "anova": self.anova_sonuclari, "degerler": degerler, "kk": kk,
            "word": self.word_degisim,
            "resimler": self.profil.get("word", {}).get("elle_guncellenecek_resimler", []) if self.word_degisim else [],
            "hatali": hatali, "uyarilar": self.uyarilar,
        }

    def kontrol_raporu(self):
        o = self.ozet()
        out = ["METOT VALİDASYON OTOMASYONU - KONTROL RAPORU",
               "Tarih: %s" % dt.datetime.now().strftime("%d.%m.%Y %H:%M"),
               "Profil: %s" % o["profil"], "Giriş dosyası: %s" % o["giris"],
               "Yazılan hücre sayısı: %d" % o["yazilan"], "",
               "GENEL DURUM: %s" % ("TÜM KRİTERLER UYGUN" if o["uygunsuz"] == 0 else "%d KRİTER UYGUN DEĞİL" % o["uygunsuz"]),
               "", "UYGUNLUK SONUÇLARI (Excel formüllerinin sonucu)"]
        out += ["  %-22s %-6s %-28s %-14s %s" % (k["sayfa"], k["hucre"], k["etiket"][:28], k["grup"][:14], k["sonuc"])
                for k in o["kriterler"]]
        out += ["", "ANOVA (Tek Etken, α=0,05)"]
        out += ["  %s %s mg/L: F=%.4f, F ölçütü=%.4f, p=%.4f -> %s" %
                (a["sayfa"], a["seviye"], a["F"], a["F_kritik"], a["p"], "UYGUN" if a["uygun"] else "DİKKAT: F ≥ F ölçütü")
                for a in o["anova"]]
        out += ["", "ÖNEMLİ DEĞERLER"]
        out += ["  %-48s %s" % (d["ad"], "%.5f" % d["deger"] if d["deger"] is not None else "-") for d in o["degerler"]]
        if o["kk"]:
            out += ["", "KALİTE KONTROL KARTI"]
            if o["kk"]["limitler"]:
                out += ["  %-6s %.4f" % (k, v) for k, v in o["kk"]["limitler"].items()]
            dis = ["%d. nokta (%.3f)" % (n["no"], n["x"]) for n in o["kk"]["noktalar"] if n["durum"] == "kontrol_disi"]
            out.append("  Kontrol limiti dışı nokta: %s" % (", ".join(dis) if dis else "yok"))
        if o["word"]:
            out += ["", "WORD RAPORUNDA YAPILANLAR"] + ["  - " + x for x in o["word"]]
            out += ["  ! Word'deki tablolar Excel'den RESİM olarak yapıştırılmış; bunlar otomatik değişmez.",
                    "    Yeni Excel'den kopyalayıp 'Resim olarak yapıştır' ile değiştirin:"]
            out += ["      * " + x for x in o["resimler"]]
        if o["hatali"]:
            out += ["", "HATA VEREN FORMÜLLER (dosyada zaten var olan)"]
            out += ["  %s!%s -> %s" % (x["sayfa"], x["hucre"], x["hata"]) for x in o["hatali"]]
        if o["uyarilar"]:
            out += ["", "UYARILAR"] + ["  - " + u for u in o["uyarilar"]]
        return "\n".join(out), o["uygunsuz"]

    def kaydet(self):
        zaman = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        klasor = os.path.join(self.cikti, "cikti_" + zaman)
        os.makedirs(klasor, exist_ok=True)
        yollar = []
        for anahtar, pk in self.paket.items():
            yol = os.path.join(klasor, os.path.basename(self.dosyalar[anahtar]))
            pk.kaydet(yol)
            yollar.append(yol)
        if getattr(self, "word", None) is not None:
            yol = os.path.join(klasor, os.path.basename(self.dosyalar["word"]))
            self.word.kaydet(yol)
            yollar.append(yol)
        rapor, uygunsuz = self.kontrol_raporu()
        ryol = os.path.join(klasor, "KONTROL_RAPORU.txt")
        open(ryol, "w", encoding="utf-8-sig").write(rapor)
        yollar.append(ryol)
        self.log("")
        self.log(rapor)
        self.log("")
        self.log("Çıktılar: %s" % klasor)
        return klasor, yollar, uygunsuz


# =====================================================================
# Pencere (GUI)
# =====================================================================
def pencere():
    import tkinter as tk
    from tkinter import filedialog, messagebox, scrolledtext

    kok = tk.Tk()
    kok.title("EGETEST - Metot Validasyon Otomasyonu  (sürüm %s)" % guncelleyici.mevcut_surum())
    burasi = os.path.dirname(os.path.abspath(__file__))
    alanlar = {}

    def satir(i, etiket, anahtar, tur, varsayilan=""):
        tk.Label(kok, text=etiket, anchor="w", width=26).grid(row=i, column=0, sticky="w", padx=6, pady=3)
        v = tk.StringVar(value=varsayilan)
        tk.Entry(kok, textvariable=v, width=64).grid(row=i, column=1, padx=4)

        def sec():
            if tur == "klasor":
                y = filedialog.askdirectory()
            else:
                y = filedialog.askopenfilename(filetypes=tur)
            if y:
                v.set(y)
        tk.Button(kok, text="Seç…", command=sec).grid(row=i, column=2, padx=4)
        alanlar[anahtar] = v

    profiller = os.path.join(burasi, "profiller")
    vprof = ""
    if os.path.isdir(profiller):
        js = [f for f in os.listdir(profiller) if f.endswith(".json")]
        if js:
            vprof = os.path.join(profiller, sorted(js)[0])
    xl = [("Excel", "*.xlsx *.xlsm")]
    satir(0, "Profil (metot)", "profil", [("Profil", "*.json")], vprof)
    satir(1, "Veri giriş dosyası", "giris", xl)
    satir(2, "M.V. Excel", "mv", xl)
    satir(3, "Kalite kontrol kartı", "kk", xl)
    satir(4, "Word raporu", "word", [("Word", "*.docx")])
    satir(5, "Çıktı klasörü", "cikti", "klasor", os.path.join(burasi, "cikti"))

    kutu = scrolledtext.ScrolledText(kok, width=105, height=24, font=("Consolas", 9))
    kutu.grid(row=7, column=0, columnspan=3, padx=6, pady=6)

    def log(s):
        kutu.insert("end", s + "\n")
        kutu.see("end")
        kok.update()

    def calis():
        kutu.delete("1.0", "end")
        try:
            dosyalar = {k: alanlar[k].get().strip() for k in ("mv", "kk", "word") if alanlar[k].get().strip()}
            o = Otomasyon(alanlar["profil"].get(), alanlar["giris"].get(), dosyalar,
                          alanlar["cikti"].get() or os.path.join(burasi, "cikti"), log=log)
            klasor, _, uygunsuz = o.calistir()
            if uygunsuz:
                messagebox.showwarning("Bitti", "Dosyalar hazır, ancak %d kriter UYGUN DEĞİL.\n%s" % (uygunsuz, klasor))
            else:
                messagebox.showinfo("Bitti", "Dosyalar hazır, tüm kriterler uygun.\n%s" % klasor)
            try:
                os.startfile(klasor)
            except Exception:
                pass
        except GirisHatasi as e:
            log("\nGİRİŞ HATASI:\n" + str(e))
            messagebox.showerror("Giriş hatası", str(e))
        except Exception as e:
            log("\nHATA:\n" + traceback.format_exc())
            messagebox.showerror("Hata", str(e))

    def guncelle():
        from tkinter import simpledialog
        ayar = guncelleyici.yerel_ayarlar()
        gh = ayar.setdefault("github", {})
        if not gh.get("token"):
            t = simpledialog.askstring("GitHub erişim anahtarı",
                                       "GitHub erişim anahtarını (token) yapıştırın.\n"
                                       "Bir kez sorulur, sadece bu bilgisayarda saklanır.", show="*", parent=kok)
            if not t:
                return
            gh["token"] = t.strip()
            guncelleyici.yerel_ayar_kaydet(ayar)
        kutu.delete("1.0", "end")
        log("Güncelleme kontrol ediliyor...")
        try:
            oldu, mesaj = guncelleyici.guncelle(log=log)
        except Exception as e:
            oldu, mesaj = False, "Güncelleme hatası: %s" % e
        log(mesaj)
        if oldu:
            messagebox.showinfo("Güncellendi", mesaj + "\nProgram yeniden açılacak.")
            kok.destroy()
            guncelleyici.yeniden_baslat()
        else:
            messagebox.showinfo("Güncelleme", mesaj)

    alt = tk.Frame(kok)
    alt.grid(row=6, column=0, columnspan=3, pady=8)
    tk.Button(alt, text="ÇALIŞTIR", command=calis, bg="#2e7d32", fg="white",
              font=("Segoe UI", 11, "bold"), width=20).pack(side="left", padx=10)
    tk.Button(alt, text="⟳ GÜNCELLE", command=guncelle, bg="#1565c0", fg="white",
              font=("Segoe UI", 10, "bold"), width=14).pack(side="left", padx=10)
    kok.mainloop()


def main():
    if len(sys.argv) == 1 or sys.argv[1:] == ["--yeniden"]:
        import web_arayuz
        return web_arayuz.baslat()
    if sys.argv[1:] == ["--pencere"]:
        return pencere()
    ap = argparse.ArgumentParser(description="EGETEST metot validasyon otomasyonu")
    ap.add_argument("--profil", required=True)
    ap.add_argument("--giris", required=True)
    ap.add_argument("--mv", required=True)
    ap.add_argument("--kk")
    ap.add_argument("--word")
    ap.add_argument("--cikti", default="cikti")
    a = ap.parse_args()
    dosyalar = {k: v for k, v in (("mv", a.mv), ("kk", a.kk), ("word", a.word)) if v}
    try:
        _, _, uygunsuz = Otomasyon(a.profil, a.giris, dosyalar, a.cikti).calistir()
    except GirisHatasi as e:
        print("\nGİRİŞ HATASI:\n" + str(e))
        sys.exit(2)
    sys.exit(1 if uygunsuz else 0)


if __name__ == "__main__":
    main()
