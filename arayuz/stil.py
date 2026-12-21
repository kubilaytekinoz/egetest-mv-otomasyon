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
    font-family: {sayi}; font-size: 10.5pt;
}}
QTableWidget::item {{ padding: 0 10px; border-bottom: 1px solid #EDF1EF; }}
QHeaderView::section {{
    background: {yuzey}; color: {ikincil}; border: none; border-bottom: 1px solid {cizgi};
    padding: 9px 10px; font-family: {yazi}; font-size: 9pt; font-weight: 600;
}}
QTableWidget QLineEdit {{
    border: 2px solid {vurgu}; padding: 0 6px; background: #FFFFFF; font-family: {sayi}; font-size: 11pt;
}}

/* ---------- sonuç paneli ---------- */
#sonucPanel {{ background: {yuzey}; border: 1px solid {cizgi}; border-radius: 4px; }}
#sonucAd {{ color: {ikincil}; }}
#panelKaydir {{ background: transparent; }}
#panelBolum {{ color: {vurgu_koyu}; font-weight: 700; font-size: 9pt; padding-top: 2px; }}
#anovaDetay {{ font-family: {sayi}; font-size: 10pt; color: {murekkep}; }}
#sonucDeger {{ font-family: {sayi}; font-size: 13pt; }}
#sonucDegerVurgu {{ font-family: {sayi}; font-size: 24pt; color: {vurgu}; }}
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

/* ---------- bilgi kartı (gerçek değer, tarih, analizi yapan) ---------- */
#bilgiKart {{ background: {yuzey}; border: 1px solid {cizgi}; border-radius: 6px; }}
#alanEtiket {{ color: {ikincil}; font-size: 9pt; font-weight: 600; }}
#ipucu {{ color: #7C8B86; font-size: 9pt; }}
QLineEdit[hatali="true"] {{ border: 1px solid {hata}; background: #FDF1EF; }}
QDateEdit {{
    border: 1px solid #B9C7C2; border-radius: 4px; padding: 0 9px; background: #FFFFFF;
    font-family: {sayi}; font-size: 10.5pt;
}}
QDateEdit:focus {{ border-color: {vurgu}; }}
QDateEdit::drop-down, QComboBox::drop-down {{ border: none; width: 22px; }}
QComboBox {{ padding: 0 9px; }}
QLineEdit {{ padding: 0 9px; }}
QComboBox QAbstractItemView {{
    border: 1px solid {cizgi}; background: #FFFFFF; selection-background-color: #D7EAE7;
    selection-color: {murekkep}; outline: none; padding: 4px;
}}
QCalendarWidget QToolButton {{ color: {murekkep}; font-weight: 600; }}
QCalendarWidget QWidget#qt_calendar_navigationbar {{ background: #EEF3F1; }}

/* tablo içindeki personel seçimi: çerçevesiz, satıra gömülü görünsün */
QComboBox#hucreSecim {{
    border: none; border-radius: 0; background: transparent; padding: 0 6px;
    font-family: {yazi}; font-size: 9.5pt; color: {murekkep};
}}
QComboBox#hucreSecim:hover {{ background: #EEF3F1; }}
QDateEdit#hucreTarih {{
    border: none; border-radius: 0; background: transparent; padding: 0 4px;
    font-family: {sayi}; font-size: 10pt; color: {murekkep};
}}
QDateEdit#hucreTarih:hover {{ background: #EEF3F1; }}
QDateEdit#hucreTarih:disabled {{ color: {ikincil}; }}
QDateEdit:disabled {{ color: {ikincil}; background: #F4F7F5; }}
QCheckBox {{ spacing: 7px; color: {ikincil}; font-size: 9pt; padding-top: 2px; }}
QCheckBox::indicator {{ width: 15px; height: 15px; }}

/* ---------- matris ekranı (TA1): analist x derişim kartları ---------- */
QTableWidget#matrisTablo {{ font-size: 10pt; }}
QTableWidget#matrisTablo::item {{ padding: 0 6px; }}
QTableWidget#matrisTablo QHeaderView::section {{ padding: 4px 6px; font-size: 8.5pt; }}
#izgara {{ background: {yuzey}; border: 1px solid {cizgi}; border-radius: 6px; }}
#izgaraBaslik {{ font-weight: 600; color: {murekkep}; padding-bottom: 2px; border-bottom: 2px solid {vurgu}; }}
#analistAd {{ font-weight: 600; font-size: 9.5pt; }}
#analistOzeti {{ color: {ikincil}; font-size: 10pt; }}
QToolButton#kucukDugme {{
    border: none; background: transparent; color: {ikincil}; padding: 1px 5px; font-size: 8.5pt; border-radius: 3px;
}}
QToolButton#kucukDugme:hover {{ background: #EEF3F1; color: {vurgu}; }}
QToolButton#kucukDugme:disabled {{ color: #C9D3CF; }}
#olcumKarti {{ background: #FAFCFB; border: 1px solid {cizgi}; border-radius: 6px; }}
#olcumKarti:hover {{ border-color: {vurgu}; background: #FFFFFF; }}
#olcumKarti[durum="bos"] {{ background: transparent; border: 1px dashed #B9C7C2; }}
#olcumKarti[durum="bos"]:hover {{ border-color: {vurgu}; background: #F4F9F8; }}
#olcumKarti[durum="degil"] {{ border-color: #E7B4AE; background: #FFF8F7; }}
#kartUst {{ color: {ikincil}; font-size: 8.5pt; }}
#kartDurum {{ font-size: 8pt; font-weight: 700; }}
#kartDurum[durum="uygun"] {{ color: {uygun}; }}
#kartDurum[durum="degil"] {{ color: {hata}; }}
#kartDurum[durum="eksik"] {{ color: #A86A12; }}
#kartOrt {{ font-family: {sayi}; font-size: 17pt; color: {murekkep}; }}
#kartAlt {{ font-family: {sayi}; color: {ikincil}; font-size: 9pt; }}
#kartBos {{ color: {vurgu}; font-weight: 600; }}
#bosDurum {{ color: {ikincil}; }}
#uyariKart {{
    background: #FDF6E9; border: 1px solid #EBCF9B; border-radius: 4px; padding: 10px 12px; color: #6E4A0E;
    margin-bottom: 8px;
}}
#degerPenceresi {{ background: {zemin}; }}
QLineEdit#degerKutusu {{ font-family: {sayi}; font-size: 11pt; }}
QLineEdit#degerKutusu[hatali="true"] {{ border: 1px solid {hata}; background: #FDF1EF; }}
#pencereOzet {{ background: {yuzey}; border: 1px solid {cizgi}; border-radius: 6px; }}
#pencereDeger {{ font-family: {sayi}; font-size: 11pt; }}
#pencereDeger[kotu="true"] {{ color: {hata}; font-weight: 700; }}

/* ---------- form ekranı (LOQ doğrulaması) ---------- */
#formAlanAd {{ font-weight: 600; }}
#formDeger {{ font-family: {sayi}; font-size: 12pt; color: {murekkep}; padding-right: 10px; }}
QSpinBox {{
    border: 1px solid #B9C7C2; border-radius: 4px; padding: 0 6px; background: #FFFFFF;
    font-family: {sayi}; font-size: 11pt; min-height: 32px;
}}
QSpinBox:focus {{ border-color: {vurgu}; }}
#formulKutu {{ background: #F7FAF9; border: 1px solid {cizgi}; border-left: 3px solid {vurgu}; border-radius: 4px; }}
#formulGenel {{ color: {ikincil}; font-family: {sayi}; font-size: 10.5pt; }}
#formulSayili {{ color: {murekkep}; font-family: {sayi}; font-size: 13pt; }}

/* ---------- personel ---------- */
#kisaltmaRozet {{
    background: #E2EFEC; color: {vurgu_koyu}; border-radius: 4px; padding: 4px 0;
    font-family: {sayi}; font-weight: 700;
}}

/* ---------- sol menü daraltma ---------- */
#kenarCubugu QPushButton#daralt {{
    padding: 0; border: 1px solid #2E4E47; border-radius: 4px; color: #CFE3DD;
    font-size: 14pt; text-align: center;
}}
#kenarCubugu QPushButton#daralt:hover {{ background: #1E3F39; color: #FFFFFF; }}

/* ---------- ince kaydırma çubukları ---------- */
QScrollBar:vertical {{ background: transparent; width: 10px; margin: 2px; }}
QScrollBar::handle:vertical {{ background: #C5D1CD; border-radius: 3px; min-height: 30px; }}
QScrollBar::handle:vertical:hover {{ background: #A8B8B2; }}
QScrollBar::add-line, QScrollBar::sub-line {{ height: 0; width: 0; }}
QScrollBar::add-page, QScrollBar::sub-page {{ background: transparent; }}
#menuKaydir QScrollBar::handle:vertical {{ background: #2E4E47; }}

/* giriş kutularının yüksekliği her yerde aynı */
QLineEdit, QComboBox, QDateEdit {{ min-height: 32px; }}
QTableWidget QLineEdit, QComboBox#hucreSecim, QDateEdit#hucreTarih {{ min-height: 0; }}

QToolTip {{ background: {murekkep}; color: #FFFFFF; border: none; padding: 6px 8px; }}
""".format(yazi=YAZI, sayi=SAYI, **RENK)
