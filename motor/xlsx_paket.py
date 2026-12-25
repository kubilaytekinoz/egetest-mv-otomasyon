# -*- coding: utf-8 -*-
"""
Excel (.xlsx) dosyasını XML seviyesinde açıp sadece istenen hücrelere değer yazar.

- Formül içeren hücrelere ASLA yazmaz (yazmaya çalışılırsa hata verir).
- Grafik, resim, çizim, stil, korumalar olduğu gibi kalır (openpyxl ile kaydedilmez).
- Şifreli dosyaları açar ve aynı şifreyle tekrar şifreleyerek kaydeder.
"""
# ---------------------------------------------------------------------------
# NE İŞE YARAR?
# Bir .xlsx dosyası aslında içinde XML (metin) dosyaları olan bir ZIP'tir.
#   xl/workbook.xml          -> sayfa adları
#   xl/worksheets/sheet1.xml -> bir sayfanın hücreleri
#   xl/charts/chart1.xml     -> grafikler
# Bu dosya Excel'i ZIP olarak açar, SADECE istediğimiz hücrenin XML'ini değiştirir,
# geri kalan her şeyi (grafik, resim, stil, şifre) bayt bayt aynen bırakır.
# openpyxl ile kaydetseydik grafikler ve resimler kaybolurdu; bu yüzden böyle yapıyoruz.
# ---------------------------------------------------------------------------
import io
import os
import re
import zipfile
import datetime as dt
from lxml import etree

# Excel XML'inde kullanılan ad alanları (Excel'in kendi standart adresleri, değiştirmeyin)
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PNS = "http://schemas.openxmlformats.org/package/2006/relationships"
N = "{%s}" % NS


# Formül olan bir hücreye yazmaya çalışırsak bu hata fırlatılır -> formüller korunur.
class FormulHucresiHatasi(Exception):
    pass


# Şifreli dosyayı açar. Şifre listesini sırayla dener.
def sifre_coz(veri: bytes, sifreler):
    """Şifreli Office dosyasını çözer. (cozulmus_bytes, kullanilan_sifre) döner."""
    if veri[:4] == b"PK\x03\x04":
        return veri, None
    import msoffcrypto
    for s in sifreler or []:
        try:
            f = msoffcrypto.OfficeFile(io.BytesIO(veri))
            f.load_key(password=str(s))
            out = io.BytesIO()
            f.decrypt(out)
            return out.getvalue(), str(s)
        except Exception:
            continue
    raise ValueError("Dosya şifreli ve verilen şifrelerle açılamadı.")


# Kaydederken dosyayı tekrar aynı şifreyle kilitler.
def sifrele(veri: bytes, sifre):
    if not sifre:
        return veri
    from msoffcrypto.format.ooxml import OOXMLFile
    out = io.BytesIO()
    OOXMLFile(io.BytesIO(veri)).encrypt(str(sifre), out)
    return out.getvalue()


# 'D12' -> ('D', 12) gibi hücre adresini sütun harfi ve satır numarasına ayırır.
def ref_ayir(ref):
    m = re.match(r"^\$?([A-Z]+)\$?(\d+)$", ref.upper())
    if not m:
        raise ValueError("Geçersiz hücre adresi: %s" % ref)
    return m.group(1), int(m.group(2))


# 'A'->1, 'B'->2, 'AA'->27 ... (sütun harfini sayıya çevirir)
def sutun_no(harf):
    n = 0
    for ch in harf:
        n = n * 26 + (ord(ch) - 64)
    return n


def sutun_harf(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


# Excel tarihleri 30.12.1899'dan beri geçen gün sayısı olarak tutar. Ör: 01.01.2024 = 45292
def excel_tarih(d):
    if isinstance(d, dt.datetime):
        d0 = dt.datetime(1899, 12, 30)
        return (d - d0).total_seconds() / 86400.0
    if isinstance(d, dt.date):
        return float((d - dt.date(1899, 12, 30)).days)
    raise TypeError(d)


# ANA SINIF: bir Excel dosyasını temsil eder.
# Kullanımı:
#     pk = XlsxPaket("dosya.xlsx", ["sifre1", "sifre2"])
#     pk.yaz("loq", "D4", 10.4)      # loq sayfası D4 hücresine 10,4 yaz
#     pk.kaydet("yeni.xlsx")          # aynı şifreyle kaydet
class XlsxPaket:
    def __init__(self, yol, sifreler=None):
        if isinstance(yol, bytes):            # hazır içerik (Word raporu hazırlanırken)
            ham, yol = yol, None
        else:
            with open(yol, "rb") as f:
                ham = f.read()
        self.kaynak_yol = yol
        self.zipveri, self.sifre = sifre_coz(ham, sifreler)
        z = zipfile.ZipFile(io.BytesIO(self.zipveri))
        self.parcalar = {}
        self.sira = []
        for info in z.infolist():
            self.parcalar[info.filename] = z.read(info.filename)
            self.sira.append(info)
        self._agaclar = {}
        self.degisen = set()
        self.cozulebilir = set()        # (sayfa, hücre): üstüne tarih / kişi yazılmasına izin verilen "=F5" gibi bağlar (LOQ)
        self._sayfa_yollari()

    @classmethod
    def bytes_ile(cls, veri):
        """Şifresi çözülmüş Excel içeriğinden (bytes) açar."""
        return cls(veri)

    # ---- iç yardımcılar -------------------------------------------------
    def _xml(self, yol):
        if yol not in self._agaclar:
            self._agaclar[yol] = etree.fromstring(self.parcalar[yol])
        return self._agaclar[yol]

    # Sayfa adı -> içindeki XML dosyasının yolu  (ör. 'loq' -> 'xl/worksheets/sheet2.xml')
    def _sayfa_yollari(self):
        wb = self._xml("xl/workbook.xml")
        rels = etree.fromstring(self.parcalar["xl/_rels/workbook.xml.rels"])
        hedef = {r.get("Id"): r.get("Target") for r in rels}
        self.sayfalar = {}
        for sh in wb.iter(N + "sheet"):
            t = hedef[sh.get("{%s}id" % RNS)]
            t = t.lstrip("/")
            if not t.startswith("xl/"):
                t = "xl/" + t
            self.sayfalar[sh.get("name")] = t

    def sayfa_var(self, ad):
        return ad in self.sayfalar

    # Verilen hücrenin XML elemanını bulur; yoksa (olustur=True ise) satırı/hücreyi oluşturur.
    def _hucre(self, sayfa, ref, olustur=True):
        if sayfa not in self.sayfalar:
            raise KeyError("Sayfa bulunamadı: %s" % sayfa)
        yol = self.sayfalar[sayfa]
        kok = self._xml(yol)
        sd = kok.find(N + "sheetData")
        harf, satir = ref_ayir(ref)
        ref = "%s%d" % (harf, satir)
        row = None
        onceki = None
        for r in sd.iterchildren(N + "row"):
            rn = int(r.get("r"))
            if rn == satir:
                row = r
                break
            if rn > satir:
                break
            onceki = r
        if row is None:
            if not olustur:
                return None, yol
            row = etree.Element(N + "row")
            row.set("r", str(satir))
            if onceki is None:
                sd.insert(0, row)
            else:
                onceki.addnext(row)
        c = None
        cn = sutun_no(harf)
        onc = None
        for x in row.iterchildren(N + "c"):
            xh, _ = ref_ayir(x.get("r"))
            xn = sutun_no(xh)
            if xn == cn:
                c = x
                break
            if xn > cn:
                break
            onc = x
        if c is None:
            if not olustur:
                return None, yol
            c = etree.Element(N + "c")
            c.set("r", ref)
            if onc is None:
                row.insert(0, c)
            else:
                onc.addnext(c)
            # yeni hücreye bir üstteki hücrenin stilini ver
            ust = self._stil_bul(sd, harf, satir)
            if ust:
                c.set("s", ust)
            if row.get("spans"):
                del row.attrib["spans"]
        return c, yol

    # Yeni oluşturulan hücreye, üstündeki hücrenin biçimini (yazı tipi, kenarlık, sayı biçimi) verir.
    def _stil_bul(self, sd, harf, satir):
        bulunan = None
        for r in sd.iterchildren(N + "row"):
            if int(r.get("r")) >= satir:
                break
            hedef = "%s%s" % (harf, r.get("r"))
            for x in r.iterchildren(N + "c"):
                if x.get("r") == hedef and x.get("s"):
                    bulunan = x.get("s")
        return bulunan

    # ---- dışa açık -------------------------------------------------------
    # Hücrede formül var mı? (True/False)
    def formul_mu(self, sayfa, ref):
        c, _ = self._hucre(sayfa, ref, olustur=False)
        return c is not None and c.find(N + "f") is not None

    # HÜCREYE DEĞER YAZAR. Programın en önemli fonksiyonu.
    # - Hücrede formül varsa YAZMAZ, hata verir (formüller korunur).
    # - deger: sayı, yazı, tarih ya da None (None = hücreyi boşalt).
    def yaz(self, sayfa, ref, deger):
        """deger: None (temizle), sayı, metin, tarih."""
        c, yol = self._hucre(sayfa, ref, olustur=deger is not None)
        if c is None:
            return
        if c.find(N + "f") is not None and (sayfa, ref) in self.cozulebilir:
            from . import yapi                   # paylaşımlı formülse komşu hücrelerin formülü bozulmasın diye önce ayrılır
            yapi._calcchain_kaldir(self)
            yapi.paylasimli_formulleri_ac(self, sayfa)
        elif c.find(N + "f") is not None:
            raise FormulHucresiHatasi(
                "%s!%s formül içeriyor, üzerine yazılmadı." % (sayfa, ref))
        for ch in list(c):
            c.remove(ch)
        if "t" in c.attrib:
            del c.attrib["t"]
        if deger is None or deger == "":
            pass
        elif isinstance(deger, (dt.date, dt.datetime)):
            v = etree.SubElement(c, N + "v")
            x = excel_tarih(deger)
            v.text = repr(int(x)) if x == int(x) else repr(x)
        elif isinstance(deger, bool):
            c.set("t", "b")
            etree.SubElement(c, N + "v").text = "1" if deger else "0"
        elif isinstance(deger, (int, float)):
            v = etree.SubElement(c, N + "v")
            v.text = repr(int(deger)) if float(deger).is_integer() and abs(deger) < 1e15 else repr(float(deger))
        else:
            c.set("t", "inlineStr")
            is_ = etree.SubElement(c, N + "is")
            t = etree.SubElement(is_, N + "t")
            t.text = str(deger)
            if t.text != t.text.strip():
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        self.degisen.add(yol)

    def formul_yaz(self, sayfa, ref, formul):
        """Hücreye formül koyar. SADECE kullanıcının onayladığı düzeltmeler için (cekirdek/duzen.py duzelt); biçim aynı kalır."""
        c, yol = self._hucre(sayfa, ref, olustur=True)
        for ch in list(c):
            c.remove(ch)
        if "t" in c.attrib:
            del c.attrib["t"]
        etree.SubElement(c, N + "f").text = formul.lstrip("=")
        self.degisen.add(yol)

    # Formül hücresinde ekranda görünen son sonucu günceller (formülün kendisine dokunmaz).
    # Excel dosyayı açınca zaten yeniden hesaplar; bu, dosya Excel'de açılmadan da doğru sonucun görünmesi için.
    def onbellek_yaz(self, sayfa, ref, deger):
        """Formül hücresinin önbellek (gösterilen) değerini günceller; formüle dokunmaz."""
        c, yol = self._hucre(sayfa, ref, olustur=False)
        if c is None or c.find(N + "f") is None:
            return
        v = c.find(N + "v")
        if v is None:
            v = etree.SubElement(c, N + "v")
        if "t" in c.attrib:
            del c.attrib["t"]
        if isinstance(deger, HataDeger):
            c.set("t", "e")
            v.text = str(deger)
        elif isinstance(deger, bool):
            c.set("t", "b")
            v.text = "1" if deger else "0"
        elif isinstance(deger, (int, float)):
            v.text = repr(float(deger)) if not float(deger).is_integer() else repr(int(deger))
        elif deger is None:
            v.text = "0"
        else:
            c.set("t", "str")
            v.text = str(deger)
        self.degisen.add(yol)

    def parca_yaz(self, yol, veri: bytes):
        self.parcalar[yol] = veri
        self._agaclar.pop(yol, None)

    # Dosyayı kaydeder. fullCalcOnLoad: 'Excel açılınca tüm formülleri yeniden hesapla' işareti.
    # Bu yüzden Excel kapatırken 'kaydedilsin mi?' diye sorabilir, normaldir.
    def kaydet(self, yol, sifre="__ayni__", tam_hesapla=True):
        # Excel açılışta her şeyi yeniden hesaplasın
        if tam_hesapla and getattr(self, "tam_hesapla", True):
            wb = self._xml("xl/workbook.xml")
            cp = wb.find(N + "calcPr")
            if cp is None:
                cp = etree.SubElement(wb, N + "calcPr")
            cp.set("fullCalcOnLoad", "1")
            self.degisen.add("xl/workbook.xml")
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
            for info in self.sira:
                ad = info.filename
                if ad in self._agaclar and ad in self.degisen:
                    veri = etree.tostring(self._agaclar[ad], xml_declaration=True,
                                          encoding="UTF-8", standalone=True)
                else:
                    veri = self.parcalar[ad]
                z.writestr(info, veri)
        veri = out.getvalue()
        if sifre == "__ayni__":
            sifre = self.sifre
        veri = sifrele(veri, sifre)
        # Önce yanına yazılır, sonra yerine konur: kaydederken bir şey ters giderse eski dosya sağlam kalır
        gecici = yol + ".tmp"
        try:
            with open(gecici, "wb") as f:
                f.write(veri)
            os.replace(gecici, yol)
        except OSError:
            if os.path.exists(gecici):
                os.remove(gecici)
            raise
        return yol

    # Dosyanın şu anki (şifresiz) halini bellekte verir; formül hesaplamak için kullanılır.
    def zip_bytes(self):
        """Şifresiz, güncel hali (hesaplama için)."""
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
            for info in self.sira:
                ad = info.filename
                if ad in self._agaclar and ad in self.degisen:
                    veri = etree.tostring(self._agaclar[ad], xml_declaration=True,
                                          encoding="UTF-8", standalone=True)
                else:
                    veri = self.parcalar[ad]
                z.writestr(info, veri)
        return out.getvalue()


# Excel hata değerleri (#REF!, #DIV/0! gibi) için özel tip.
class HataDeger(str):
    """Excel hata değeri (#REF!, #DIV/0! ...)."""
    pass
