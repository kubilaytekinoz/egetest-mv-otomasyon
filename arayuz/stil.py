# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# GÖRÜNÜM (renkler, yazı tipleri, kenar boşlukları)
# Qt'de görünüm, web'deki CSS'e çok benzeyen "QSS" ile ayarlanır.
# Renk değiştirmek isterseniz sadece RENK sözlüğünü değiştirmeniz yeterli.
# ---------------------------------------------------------------------------

RENK = {
    "zemin": "#F1F4F2",       # içerik alanının arka planı (açık, yeşilimsi gri)
    "yuzey": "#FFFFFF",       # tablo ve paneller
    "kenar_cubugu": "#15302B",  # soldaki koyu menü
    "murekkep": "#17302C",    # ana yazı rengi
    "ikincil": "#5B6B66",     # açıklama yazıları
    "cizgi": "#D6DED9",       # ayırıcı çizgiler
    "vurgu": "#0E6B6B",       # düğmeler, seçili menü (atıksu yeşili)
    "vurgu_koyu": "#0A5252",
    "uygun": "#2E7D4F",
    "hata": "#B42318",
    "giris_zemin": "#F7FBFA",  # veri girilecek hücrelerin zemini
}

# Windows'ta hazır gelen yazı tipleri; yoksa sistemdeki benzeri kullanılır
YAZI = '"Segoe UI Variable Text", "Segoe UI", "Inter", sans-serif'
SAYI = '"Bahnschrift", "Segoe UI", "Inter", sans-serif'   # sayılar için teknik, DIN benzeri yazı

QSS = """
QWidget {{
    font-family: {yazi};
    font-size: 10pt;
    color: {murekkep};
}}
QMainWindow, #icerik, MetotSayfasi {{ background: {zemin}; }}

/* ---------- sol menü ---------- */
#kenarCubugu {{ background: {kenar_cubugu}; }}
#kenarCubugu QLabel {{ color: #E6EEEB; }}
#marka {{ font-size: 15pt; font-weight: 700; color: #FFFFFF; }}
#markaAlt {{ font-size: 10pt; color: #93AEA6; }}
#menuBaslik {{ color: #7F9C94; font-size: 9pt; padding: 0 4px; }}
#kenarCubugu QPushButton {{
    text-align: left; padding: 9px 14px; border: none; border-radius: 4px;
    color: #D3E0DC; background: transparent; font-size: 10.5pt;
}}
#kenarCubugu QPushButton:hover {{ background: #1E3F39; }}
#kenarCubugu QPushButton:checked {{ background: {vurgu}; color: #FFFFFF; font-weight: 600; }}
#kayitBilgi {{ color: #93AEA6; font-size: 9pt; }}
#menuKaydir, #menuIc {{ background: transparent; border: none; }}
#kenarCubugu QPushButton#kategori {{
    color: #9DBAB2; font-size: 9.5pt; font-weight: 600; padding: 10px 8px 4px 8px; background: transparent;
}}
#kenarCubugu QPushButton#kategori:hover {{ color: #FFFFFF; background: transparent; }}
#kenarCubugu QPushButton#metotDugme {{ padding-left: 26px; }}
#menuAyirici {{ background: #2A4842; max-height: 1px; min-height: 1px; }}
#kenarCubugu QPushButton#yeniMetot {{
    color: #CFE3DD; border: 1px dashed #3E6159; background: transparent; padding: 8px 14px;
}}
#kenarCubugu QPushButton#yeniMetot:hover {{ border-color: #8FB9AE; color: #FFFFFF; background: transparent; }}

/* ---------- metot sayfası sekmeleri ---------- */
QPushButton#sekme {{
    background: transparent; border: none; border-bottom: 3px solid transparent;
    padding: 8px 14px 10px 14px; color: {ikincil}; font-size: 10.5pt; border-radius: 0;
}}
QPushButton#sekme:hover {{ color: {murekkep}; }}
QPushButton#sekme:checked {{ color: {murekkep}; border-bottom-color: {vurgu}; font-weight: 600; }}
QPushButton#metinDugmeTehlike {{
    background: transparent; border: none; color: {hata}; padding: 2px 0; text-decoration: underline;
}}
QDialog {{ background: {yuzey}; }}
QLineEdit, QComboBox {{
    border: 1px solid #B9C7C2; border-radius: 4px; padding: 7px 9px; background: #FFFFFF;
}}
QLineEdit:focus, QComboBox:focus {{ border-color: {vurgu}; }}

/* ---------- başlıklar ---------- */
#sayfaBaslik {{ font-size: 19pt; font-weight: 600; }}
#aciklama {{ color: {ikincil}; }}
#bolumBaslik {{ font-size: 12pt; font-weight: 600; }}

/* ---------- tablo ---------- */
QTableWidget {{
    background: {yuzey}; border: 1px solid {cizgi}; border-radius: 4px;
    gridline-color: #E6ECE9; selection-background-color: #D7EAE7; selection-color: {murekkep};
    font-family: {sayi}; font-size: 11pt;
}}
QHeaderView::section {{
    background: {yuzey}; color: {ikincil}; border: none; border-bottom: 1px solid {cizgi};
    padding: 8px 10px; font-family: {yazi}; font-size: 9.5pt; font-weight: 600;
}}
QTableWidget QLineEdit {{
    border: 2px solid {vurgu}; padding: 0 6px; background: #FFFFFF; font-family: {sayi}; font-size: 11pt;
}}

/* ---------- sonuç paneli ---------- */
#sonucPanel {{ background: {yuzey}; border: 1px solid {cizgi}; border-radius: 4px; }}
#sonucAd {{ color: {ikincil}; }}
#sonucDeger {{ font-family: {sayi}; font-size: 13pt; }}
#sonucDegerVurgu {{ font-family: {sayi}; font-size: 26pt; color: {vurgu}; }}
#sonucBirim {{ color: {ikincil}; }}
#kararUygun {{ color: {uygun}; font-weight: 700; font-size: 12pt; }}
#kararDegil {{ color: {hata}; font-weight: 700; font-size: 12pt; }}
#ayirici {{ background: {cizgi}; max-height: 1px; min-height: 1px; }}

/* ---------- alt çubuk ---------- */
#altCubuk {{ background: {yuzey}; border-top: 1px solid {cizgi}; }}
#durum {{ color: {ikincil}; }}
#uyariYazi {{ color: #A86A12; font-weight: 600; }}
#durumDegisti {{ color: #A86A12; font-weight: 600; }}
#durumHata {{ color: {hata}; font-weight: 600; }}
#durumTamam {{ color: {uygun}; font-weight: 600; }}

/* ---------- düğmeler ---------- */
QPushButton#anaDugme {{
    background: {vurgu}; color: #FFFFFF; border: none; border-radius: 4px;
    padding: 9px 26px; font-weight: 600; font-size: 10.5pt;
}}
QPushButton#anaDugme:hover {{ background: {vurgu_koyu}; }}
QPushButton#anaDugme:disabled {{ background: #A8BAB4; }}
QPushButton#ikinciDugme {{
    background: transparent; color: {murekkep}; border: 1px solid #B9C7C2; border-radius: 4px;
    padding: 8px 18px;
}}
QPushButton#ikinciDugme:hover {{ border-color: {vurgu}; color: {vurgu}; }}
QPushButton#ikinciDugme:disabled {{ color: #A8BAB4; border-color: #DCE3E0; }}
QPushButton#metinDugme {{
    background: transparent; border: none; color: {vurgu}; padding: 2px 0; text-decoration: underline;
}}
QPushButton#metinDugme:hover {{ color: {vurgu_koyu}; }}

/* ---------- ayarlar ---------- */
#satir {{ border-bottom: 1px solid {cizgi}; }}
#dosyaAd {{ font-weight: 600; }}
#dosyaYok {{ color: {ikincil}; font-style: italic; }}
QRadioButton {{ spacing: 10px; font-weight: 600; }}
QRadioButton::indicator {{ width: 16px; height: 16px; }}
QScrollArea {{ border: none; background: transparent; }}
#kaydirIc {{ background: {zemin}; }}

QToolTip {{ background: {murekkep}; color: #FFFFFF; border: none; padding: 6px 8px; }}
""".format(yazi=YAZI, sayi=SAYI, **RENK)
