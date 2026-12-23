# -*- coding: utf-8 -*-
"""
Word (.docx) raporunda biçimi bozmadan metin/sayı günceller, revizyon satırı ekler,
sayfa başlığındaki revizyon no/tarihini değiştirir, personel listesini yazar ve
gömülü kalite kontrol grafiğinin verisini yeniler.
"""
# ---------------------------------------------------------------------------
# NE İŞE YARAR?
# .docx de .xlsx gibi içinde XML olan bir ZIP'tir (word/document.xml = metin).
# Bu dosya Word raporunda biçimi bozmadan şunları değiştirir:
#   * metin içindeki sayılar (RSDpool, LOQ)
#   * revizyon tablosuna yeni satır
#   * sayfa başlığındaki revizyon no / tarih
#   * 'Çalışmaya katılanlar' listesi
#   * gömülü kalite kontrol grafiğinin verileri
# Excel'den resim olarak yapıştırılmış tabloları gerçek Word tablosuna çeviren kısım word_rapor.py'dedir.
# ---------------------------------------------------------------------------
import copy
import io
import os
import re
import zipfile
from lxml import etree

from .xlsx_paket import sifre_coz, sifrele

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
w = "{%s}" % W
c_ = "{%s}" % C
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


# Bir Word elemanının (paragraf, hücre) düz metnini verir.
def metin(el):
    return "".join(t.text or "" for t in el.iter(w + "t"))


# Word bir cümleyi birden çok parçaya (run) bölebilir, ör: 'RSD' + 'POOL= 0,0' + '23'.
# Bu fonksiyon parçalara bakmadan metindeki bir aralığı değiştirir ve yazı biçimini korur.
def paragraf_aralik_degistir(p, bas, son, yeni):
    """Paragrafın düz metnindeki [bas, son) aralığını 'yeni' ile değiştirir;
    ilk karakterin bulunduğu çalışmanın (run) biçimini korur."""
    konum = 0
    ilk = True
    for t in p.iter(w + "t"):
        s = t.text or ""
        a, b = konum, konum + len(s)
        konum = b
        if b <= bas or a >= son:
            continue
        i1, i2 = max(bas, a) - a, min(son, b) - a
        if ilk:
            t.text = s[:i1] + yeni + s[i2:]
            ilk = False
        else:
            t.text = s[:i1] + s[i2:]
        if t.text != (t.text or "").strip():
            t.set(XML_SPACE, "preserve")


def paragraf_metni_yaz(p, yeni):
    ts = list(p.iter(w + "t"))
    if not ts:
        r = etree.SubElement(p, w + "r")
        ts = [etree.SubElement(r, w + "t")]
    ts[0].text = yeni
    ts[0].set(XML_SPACE, "preserve")
    for t in ts[1:]:
        t.text = ""


# 0.0227 -> '0,023' (Türkçe ondalık virgül)
def tr_sayi(x, ondalik):
    return ("{:.%df}" % ondalik).format(float(x)).replace(".", ",")


def _grid_hucreleri(tr):
    """(baslangic_sutun, tc) listesi; gridSpan hesaba katılır."""
    out, k = [], 0
    for tc in tr.findall(w + "tc"):
        out.append((k, tc))
        gs = tc.find(w + "tcPr/" + w + "gridSpan")
        k += int(gs.get(w + "val")) if gs is not None else 1
    return out


# ANA SINIF: bir Word dosyasını temsil eder.
#     wd = WordPaket("rapor.docx", ["şifre"])
#     wd.sayi_degistir(...); wd.kaydet("yeni.docx")
class WordPaket:
    def __init__(self, yol, sifreler=None):
        ham = open(yol, "rb").read()
        self.zipveri, self.sifre = sifre_coz(ham, sifreler)
        z = zipfile.ZipFile(io.BytesIO(self.zipveri))
        self.sira = z.infolist()
        self.parcalar = {i.filename: z.read(i.filename) for i in self.sira}
        self.agac = {}
        self.notlar = []

    def x(self, yol):
        if yol not in self.agac:
            self.agac[yol] = etree.fromstring(self.parcalar[yol])
        return self.agac[yol]

    @property
    def govde(self):
        return self.x("word/document.xml").find(w + "body")

    # --- sayılar ----------------------------------------------------------
    # Metinde deseni bulur (ör. 'RSD POOL= 0,023'), sayıyı yenisiyle değiştirir. kacinci: kaçıncı eşleşme.
    def sayi_degistir(self, desen, kacinci, yeni_metin):
        rx = re.compile(desen)
        bulunan = 0
        for p in self.govde.iter(w + "p"):
            m = rx.search(metin(p))
            if not m:
                continue
            bulunan += 1
            if bulunan == kacinci:
                eski = m.group(1)
                paragraf_aralik_degistir(p, m.start(1), m.end(1), yeni_metin)
                return eski
        return None

    # --- revizyon ---------------------------------------------------------
    # Revizyon tablosuna, son dolu satırı kopyalayarak yeni satır ekler (biçim aynı kalır).
    def revizyon_ekle(self, tablo_no, rev_no, sayfa_no, tarih, aciklamalar):
        tablolar = self.govde.findall(w + "tbl")
        tbl = tablolar[tablo_no]
        satirlar = tbl.findall(w + "tr")
        dolu_son = None
        bos = None
        for tr in satirlar[1:]:
            if metin(tr).strip():
                dolu_son = tr
            elif bos is None and dolu_son is not None:
                bos = tr
        if dolu_son is None:
            raise ValueError("Revizyon tablosunda dolu satır bulunamadı.")
        for tr in satirlar[1:]:
            if metin(tr.findall(w + "tc")[0]).strip() == str(rev_no):
                self.notlar.append("Revizyon %s zaten tabloda var; tekrar eklenmedi." % rev_no)
                return
        yeni = copy.deepcopy(dolu_son)
        if bos is not None:
            bos.addprevious(yeni)
            bos.getparent().remove(bos)
        else:
            dolu_son.addnext(yeni)
        hucreler = yeni.findall(w + "tc")
        for tc, deger in zip(hucreler[:3], [rev_no, sayfa_no, tarih]):
            ps = tc.findall(w + "p")
            paragraf_metni_yaz(ps[0], str(deger))
            for p in ps[1:]:
                tc.remove(p)
        tc = hucreler[3]
        ps = tc.findall(w + "p")
        sablon = ps[0]
        for p in ps:
            tc.remove(p)
        for a in aciklamalar:
            p = copy.deepcopy(sablon)
            paragraf_metni_yaz(p, a)
            tc.append(p)

    # Her sayfanın üstündeki tabloda 'REVİZYON NO' ve 'REVİZYON TARİHİ' altını günceller.
    def baslik_revizyon(self, rev_no, tarih):
        for yol in list(self.parcalar):
            if not re.match(r"word/header\d*\.xml$", yol):
                continue
            kok = self.x(yol)
            for tbl in kok.iter(w + "tbl"):
                trs = tbl.findall(w + "tr")
                for i, tr in enumerate(trs[:-1]):
                    basliklar = {metin(tc).strip().upper(): k for k, tc in _grid_hucreleri(tr)}
                    alt = {k: tc for k, tc in _grid_hucreleri(trs[i + 1])}
                    for ad, deger in (("REVİZYON TARİHİ", tarih), ("REVİZYON NO", rev_no)):
                        k = basliklar.get(ad)
                        if k is not None and k in alt:
                            ps = alt[k].findall(w + "p")
                            if ps:
                                paragraf_metni_yaz(ps[0], str(deger))

    # --- personel ---------------------------------------------------------
    # 'Ad Soyad (Operatör n)' satırlarını yazar; kişi sayısı artarsa satır ekler, azalırsa siler.
    def personel_yaz(self, desen, personel):
        """personel: [(operatör_no, ad_soyad), ...]"""
        rx = re.compile(desen)
        mevcut = [p for p in self.govde.iter(w + "p") if rx.match(metin(p))]
        if not mevcut:
            self.notlar.append("Word'de '(Operatör n)' satırları bulunamadı; personel listesi yazılmadı.")
            return
        son = mevcut[-1]
        for i, (no, ad) in enumerate(personel):
            if i < len(mevcut):
                p = mevcut[i]
            else:
                p = copy.deepcopy(son)
                son.addnext(p)
                son = p
            paragraf_metni_yaz(p, "%s (Operatör %s)" % (ad, no))
        for p in mevcut[len(personel):]:
            p.getparent().remove(p)

    # --- grafik -----------------------------------------------------------
    # Word içindeki grafiklerin verisini ve içlerindeki gömülü Excel'i yeniler.
    def grafikleri_guncelle(self, deger_fn, yeni_gomulu_xlsx=None):
        sayi = 0
        for yol in list(self.parcalar):
            if re.match(r"word/charts/chart\d+\.xml$", yol):
                grafik_onbellek_guncelle(self.x(yol), deger_fn)
                sayi += 1
                if yeni_gomulu_xlsx is not None:
                    rels = yol.replace("charts/", "charts/_rels/") + ".rels"
                    if rels in self.parcalar:
                        r = etree.fromstring(self.parcalar[rels])
                        for rel in r:
                            if rel.get("Target", "").endswith(".xlsx"):
                                hedef = "word/embeddings/" + rel.get("Target").split("/")[-1]
                                if hedef in self.parcalar:
                                    self.parcalar[hedef] = yeni_gomulu_xlsx
        return sayi

    def kaydet(self, yol, sifre="__ayni__"):
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
            for info in self.sira:
                ad = info.filename
                if ad in self.agac:
                    veri = etree.tostring(self.agac[ad], xml_declaration=True,
                                          encoding="UTF-8", standalone=True)
                else:
                    veri = self.parcalar[ad]
                z.writestr(info, veri)
            for ad in self.parcalar:                      # sonradan eklenen parçalar (grafikler)
                if ad not in {i.filename for i in self.sira}:
                    z.writestr(ad, etree.tostring(self.agac[ad], xml_declaration=True, encoding="UTF-8", standalone=True)
                               if ad in self.agac else self.parcalar[ad])
        veri = out.getvalue()
        veri = sifrele(veri, self.sifre if sifre == "__ayni__" else sifre)
        # önce yan dosyaya yazılır: yarıda kesilirse eski rapor bozulmaz
        gecici = yol + ".tmp"
        try:
            with open(gecici, "wb") as f:
                f.write(veri)
            os.replace(gecici, yol)
        except OSError:
            if os.path.exists(gecici):
                os.remove(gecici)
            raise

    # --- parça ve bağlantılar (resim, grafik) ------------------------------
    def rel_yolu(self, parca):
        k, ad = parca.rsplit("/", 1)
        return "%s/_rels/%s.rels" % (k, ad)

    def rel_bul(self, kimlik, parca="word/document.xml"):
        """rId -> hedef parçanın adı (ör. 'word/media/image1.emf')"""
        yol = self.rel_yolu(parca)
        if yol not in self.parcalar:
            return None
        for r in self.x(yol):
            if r.get("Id") == kimlik and r.get("TargetMode") != "External":
                t = r.get("Target")
                return t.lstrip("/") if t.startswith("/") else os.path.normpath(os.path.join(os.path.dirname(parca), t)).replace("\\", "/")
        return None

    def rel_ekle(self, tur, hedef, parca="word/document.xml"):
        yol = self.rel_yolu(parca)
        P = "http://schemas.openxmlformats.org/package/2006/relationships"
        if yol not in self.parcalar:
            self.parcalar[yol] = b""
            self.agac[yol] = etree.Element("{%s}Relationships" % P, nsmap={None: P})
        kok = self.x(yol)
        var, n = {r.get("Id") for r in kok}, 1
        while "rId%d" % n in var:
            n += 1
        etree.SubElement(kok, "{%s}Relationship" % P, Id="rId%d" % n, Target=hedef,
                         Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + tur)
        return "rId%d" % n

    def tur_yaz(self, parca, tur, uzanti=False):
        """[Content_Types].xml kaydı"""
        kok = self.x("[Content_Types].xml")
        ns = "{http://schemas.openxmlformats.org/package/2006/content-types}"
        if uzanti:
            if not any(e.get("Extension", "").lower() == parca for e in kok.iter(ns + "Default")):
                kok.insert(0, etree.Element(ns + "Default", Extension=parca, ContentType=tur))
        elif not any(e.get("PartName") == "/" + parca for e in kok.iter(ns + "Override")):
            etree.SubElement(kok, ns + "Override", PartName="/" + parca, ContentType=tur)

    def kullanilmayan_resimleri_at(self):
        """Tabloya çevrilen eski resimler dosyada kalmasın (içlerinde eski veriler duruyor)."""
        yol = self.rel_yolu("word/document.xml")
        metin_ = etree.tostring(self.x("word/document.xml")).decode()
        for r in list(self.x(yol)):
            if r.get("Type", "").endswith("/image") and r.get("TargetMode") != "External" and '"%s"' % r.get("Id") not in metin_:
                hedef = "word/" + r.get("Target")
                self.x(yol).remove(r)
                ad = r.get("Target").split("/")[-1]
                if not any(ad.encode() in (etree.tostring(self.agac[k]) if k in self.agac else v)
                           for k, v in self.parcalar.items() if k.endswith(".rels")):
                    self.parcalar.pop(hedef, None)
                    self.sira = [i for i in self.sira if i.filename != hedef]


# Grafik XML'inde her serinin 'veriler!$B$9:$B$89' gibi bir kaynak adresi ve
# o anki değerlerin kopyası (önbellek) vardır. Bu fonksiyon kopyayı yeni değerlerle değiştirir.
def grafik_onbellek_guncelle(kok, deger_fn):
    """Grafik XML'indeki (Excel veya Word içi) her seri için önbellek değerlerini
    deger_fn(sayfa, aralik) -> [değer,...] ile yeniden yazar."""
    for ref in list(kok.iter(c_ + "numRef")) + list(kok.iter(c_ + "strRef")):
        f = ref.find(c_ + "f")
        if f is None or "!" not in (f.text or ""):
            continue
        sayfa, aralik = f.text.rsplit("!", 1)
        sayfa = sayfa.strip("'")
        degerler = deger_fn(sayfa, aralik.replace("$", ""))
        if degerler is None:
            continue
        sayisal = ref.tag == c_ + "numRef"
        cache = ref.find(c_ + ("numCache" if sayisal else "strCache"))
        if cache is None:
            cache = etree.SubElement(ref, c_ + ("numCache" if sayisal else "strCache"))
        fc = cache.find(c_ + "formatCode")
        for ch in list(cache):
            if ch is not fc:
                cache.remove(ch)
        pc = etree.SubElement(cache, c_ + "ptCount")
        pc.set("val", str(len(degerler)))
        for i, v in enumerate(degerler):
            if v is None or v == "":
                continue
            if sayisal:
                try:
                    v = float(v)
                except (TypeError, ValueError):
                    continue
            pt = etree.SubElement(cache, c_ + "pt")
            pt.set("idx", str(i))
            etree.SubElement(pt, c_ + "v").text = repr(v) if sayisal else str(v)
