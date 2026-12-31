# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# TÜ, BİRLEŞİK ANALİST HÜCRELİ DÜZEN   (JSON'da "tur": "ara_kesinlik_blok", ör. havuz suyu bakır)
#
# Ekran AKM'deki TÜ ile aynıdır; Excel'deki yerleşim farklıdır:
#   TÜ         : B analist (günleri boyunca birleşik), C tarih, D:F derişimler
#   HAM VERİLER: aynı tablonun formülsüz kopyası (yeri 'PERSONEL' / 'KİŞİLER' başlığından bulunur)
#   TÜ-ANOVA   : solda aynı kopya; sağda her derişim için analistler yan yana (I:K, M:O, Q:S) ve
#                altlarında yan yana üç 'Anova: Tek Etken' çıktısı (I, Q, Y)
# Analist ya da gün sayısı değişince hepsi birlikte genişler / daralır; ORT, SD, Min, Max aralıkları son ölçümde biter.
# ---------------------------------------------------------------------------
import re

from openpyxl.utils import column_index_from_string, get_column_letter

from motor import yapi
from .ara_kesinlik_ekrani import AraKesinlikEkrani, GUN_EN_AZ, T
from .veri_ekrani import excel_tarihinden, excel_tarihine, sayi_yazisi

ANALIST = 2        # B sütunu


class AraKesinlikBlokEkrani(AraKesinlikEkrani):
    BICIM_SUTUNLARI = "BCDEF"
    SATIR_ADI = "Ölçüm"
    KART_IPUCU = "Karta tıklayınca analistin bütün ölçümleri açılır. Noktalar ölçümlerin ortalama çevresindeki dağılımıdır."

    # ------------------------------------------------------------------
    # Excel'deki yerleşim
    # ------------------------------------------------------------------
    def _yerlesim(self):
        y, p, a = self.yapi, self.belge.paket, self.anova
        self._yerlesim_belgesi, self._yerlesim_no = self.belge, getattr(self.belge, "yapi_no", 0)
        self.ilk = self.tanim["ilk_satir"]
        ort = yapi.metin_satiri(p, self.sayfa, y["capa_sutunu"], y["capa"], self.ilk)
        if ort is None:
            raise ValueError("%s sayfasında '%s' satırı bulunamadı; dosya beklenen şablonda değil." % (self.sayfa, y["capa"]))
        self.ort, self.satir_sayisi = ort, ort - self.ilk
        for s in self.tanim["sonuclar"]:
            if "ofset" in s:
                s["hucre"] = "%s%d" % (s["sutun"], ort + s["ofset"])
        self.bloklar = yapi.dikey_birlesimler(p, self.sayfa, ANALIST, self.ilk, ort - 1)
        # formülsüz kopyalar: (sayfa, ilk sütun, ilk satır, birleşik bloklar)
        self.tu_kopyalari = []
        for k in self.tanim["tablo_kopyalari"]:
            c = next(c for c in range(1, 200) if str(yapi.hucre_metni(p, k["sayfa"], "%s%d" % (get_column_letter(c), k["baslik_satiri"]))
                                                     or "").strip() in ("PERSONEL", "KİŞİLER", "KİŞİ"))
            v = k["baslik_satiri"] + 1
            self.tu_kopyalari.append((k["sayfa"], c, v, yapi.dikey_birlesimler(p, k["sayfa"], c, v, v + self.satir_sayisi - 1)))
        self.anova_bloklar = [b for c in a["blok_sutunlari"] for b in yapi.anova_bloklari(p, a["sayfa"], c)]
        n = len(self.anova_bloklar[0]["ozet"])
        c0 = column_index_from_string(a["ilk_sutun"])
        ara = n + a.get("ara", 1)                 # derişimler arasında boş sütun (nitratta iki)
        self.anova_kolonlar = [list(range(c0 + s * ara, c0 + s * ara + n)) for s in range(self.seviye_sayisi)]
        basi = yapi.metin_satiri(p, a["sayfa"], a["blok_sutunlari"][0], "Anova: Tek Etken", a["veri_ilk_satir"])
        self.anova_gun = basi - a["bosluk"] - a["veri_ilk_satir"]
        self._bicimi_sakla()

    def _baslik_hucreleri(self):
        return []                              # yan yana sütunların üstünde kısaltma yok

    def _satir_sahipleri(self):
        return {str(yapi.hucre_metni(self.belge.paket, self.sayfa, "B%d" % a) or "").strip(): list(range(a, b + 1)) for a, b in self.bloklar}

    def _beklenen(self, ilk):
        t = self.tekrar
        return [(ilk + a * t, ilk + (a + 1) * t - 1) for a in range(len(self.analistler))]

    def _uyumlu(self):
        n = len(self.analistler)
        return (n > 0 and self.satir_sayisi == n * self.tekrar and self.bloklar == self._beklenen(self.ilk)
                and all(b == self._beklenen(v) for _s, _c, v, b in self.tu_kopyalari)
                and self.anova_gun == self.tekrar and all(len(b["ozet"]) == n for b in self.anova_bloklar))

    def _yapiyi_esitle(self):
        if self._yerlesim_belgesi is not self.belge or self._yerlesim_no != getattr(self.belge, "yapi_no", 0):
            self._yerlesim()       # TA1'e analist eklenince HAM VERİLER'deki TÜ kopyası sağa kayar; yeri yeniden bulunur
        n, gun = len(self.analistler), self.tekrar
        if n == 0 or self._uyumlu():
            return
        a, sa, yan = self.anova, self.anova["sayfa"], tuple(self.anova["bant"])

        def islem(p):
            yapi.satirlari_ayarla(p, self.sayfa, self.ilk, self.ort - 1, n * gun, bant=tuple(self.yapi["bant"]))
            yapi.dikey_birlestir(p, self.sayfa, ANALIST, self.ilk, self.ilk + n * gun - 1, self._beklenen(self.ilk))
            for syf, c, v, _b in self.tu_kopyalari:
                yapi.satirlari_ayarla(p, syf, v, v + self.satir_sayisi - 1, n * gun, bant=(c, c + 1 + self.seviye_sayisi))
                yapi.dikey_birlestir(p, syf, c, v, v + n * gun - 1, self._beklenen(v))
            # sağdaki yan yana sütunlar: önce gün satırları (ANOVA çıktıları da kayar), sonra analist sütunları
            v = a["veri_ilk_satir"]
            yapi.satirlari_ayarla(p, sa, v, v + self.anova_gun - 1, gun, bant=yan)
            eski = len(self.anova_kolonlar[0])
            for g in reversed(self.anova_kolonlar):
                if n > eski:
                    yapi.kaydir(p, sa, yapi.Islem("sutun", g[-1], n - eski, (v, v + gun - 1)), kaynak=g[0], kopya_bandi=(v, v + gun - 1))
                elif n < eski:
                    yapi.kaydir(p, sa, yapi.Islem("sutun", g[0] + 1, -(eski - n), (v, v + gun - 1)))
            yapi.anova_bloklarini_ayarla(p, sa, n, tuple(a["blok_sutunlari"]), bant=yan)
        self.belge.yapi_degistir(islem)
        self._yerlesim()

    def yukle(self):
        self._yukleniyor = True
        self._yerlesim()
        y, s0 = self.yapi, self.sayfa
        d = lambda c, r: self.belge.deger(s0, "%s%d" % (c, r))      # noqa: E731
        self.seviye_adlari = [str(d(c, y["baslik_satiri"]) or c).strip() for c in y["sutunlar"]]
        self.analistler, self.veri = [], {}
        kisiler, r = [], self.ilk
        while r < self.ort:                    # birleşik B hücresi = bir analist
            son = next((b for a, b in self.bloklar if a == r), r)
            kisa = str(d("B", r) or "").strip()
            satirlar = [(excel_tarihinden(d("C", i)), [d(c, i) for c in y["sutunlar"]]) for i in range(r, son + 1)]
            if kisa or any(v is not None for _t, x in satirlar for v in x):
                kisiler.append((kisa, satirlar))
            r = son + 1
        self.tekrar = max([GUN_EN_AZ] + [len(x) for _k, x in kisiler]) if kisiler else 7
        for a, (kisa, x) in enumerate(kisiler):
            self.analistler.append(kisa)
            bos = [None] * (self.tekrar - len(x))
            self.veri[(T, a)] = [t for t, _v in x] + bos
            for s in range(self.seviye_sayisi):
                self.veri[(s, a)] = [v[s] for _t, v in x] + bos
        self.gun.setValue(self.tekrar)
        self._yukleniyor = False
        self.hatali.clear()
        self._yeniden_diz()

    # ------------------------------------------------------------------
    # Excel'e yazılacaklar
    # ------------------------------------------------------------------
    def _tablo(self, sayfa, c0, ilk, tarih_cevir):
        """Analist / tarih / derişimler tablosunun bir kopyası (TÜ, HAM VERİLER, TÜ-ANOVA aynı biçimde)"""
        out, h = {}, get_column_letter
        for i in range(self.satir_sayisi):
            a, g = divmod(i, self.tekrar)
            var = a < len(self.analistler)
            t = self._liste(T, a)[g] if var else None
            out[(sayfa, "%s%d" % (h(c0), ilk + i))] = self.analistler[a] if var and g == 0 else None
            out[(sayfa, "%s%d" % (h(c0 + 1), ilk + i))] = excel_tarihine(t) if t and tarih_cevir else t
            for s in range(self.seviye_sayisi):
                out[(sayfa, "%s%d" % (h(c0 + 2 + s), ilk + i))] = self._liste(s, a)[g] if var else None
        return out

    def _girisler(self, onizleme):
        if self.analistler and not self._uyumlu():
            return {}
        out, s0 = self._tablo(self.sayfa, ANALIST, self.ilk, onizleme), self.sayfa
        for s, c in enumerate(self.yapi["sutunlar"] if self.analistler else []):
            n = self._olcum_sayisi(s)
            g = self._grubbs(n)
            if g:                              # sınır ve n, girilen ölçüm sayısına göre
                for of in self.tanim["grubbs"]["ofsetler"]:
                    out[(s0, "%s%d" % (c, self.ort + of))] = g
                for of in self.tanim["grubbs"]["n_ofsetleri"]:
                    out[(s0, "%s%d" % (c, self.ort + of))] = n
                for of in self.tanim["grubbs"]["n_etiketleri"]:
                    out[(s0, "%s%d" % (self.yapi["capa_sutunu"], self.ort + of))] = n
        if not onizleme:
            for syf, c, v, _b in self.tu_kopyalari:
                out.update(self._tablo(syf, c, v, False))
            out.update(self._anova_girisleri(None))
        return out

    def sonuclari_yenile(self):
        super().sonuclari_yenile()
        n = yapi.aralik_disi(self.belge.hesap, self.sayfa, self.yapi["sutunlar"], self.ilk, self.ort) if self.analistler and self._uyumlu() else 0
        self.uyari.setText(yapi.ARALIK_UYARISI % n if n else "")
        self.uyari.setVisible(bool(n))

    @staticmethod
    def _grubbs(n):
        from motor.anova import grubbs_siniri
        g = grubbs_siniri(n)
        return round(g, 3) if g else None

    def _sinir(self, ist, s=None):
        """Sınır, Excel'deki Uygunluk formülünden okunur (=IF(AND(D39<11,D39),...) -> 11)"""
        if ist.get("limit_formulden"):
            f = self.belge.hesap.formuller.get((self.sayfa, "%s%d" % (self.yapi["sutunlar"][s or 0], self.ort + ist["karar"])), "")
            m = re.search(r"<\s*(\d+(?:\.\d+)?)", f)
            return "< " + sayi_yazisi(float(m.group(1)), 2) if m else ""
        return super()._sinir(ist, s)
