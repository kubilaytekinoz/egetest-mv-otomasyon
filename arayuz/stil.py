# -*- coding: utf-8 -*-
# ---------------------------------------------------------------------------
# GÖRÜNÜM (renkler, yazı tipi, kenar boşlukları)
# Qt'de görünüm, web'deki CSS'e çok benzeyen "QSS" ile ayarlanır.
# Renk değiştirmek isterseniz sadece RENK sözlüğünü değiştirmeniz yeterli.
#
# Kurallar:
#   - Sarımsı kutu = siz yazarsınız.  Beyaz = Excel hesaplar.
#   - Yeşil / kırmızı sadece UYGUN / UYGUN DEĞİL için; turuncu eksik ya da kaydedilmemiş için.
#   - Petrol yeşili (vurgu) sadece tıklanabilen ve seçili olan şeylerde.
# ---------------------------------------------------------------------------
import os

from cekirdek.ayarlar import program_klasoru

RENK = {
    "zemin": "#F3F6F5",         # içerik alanı
    "yuzey": "#FFFFFF",         # kart ve tablolar
    "menu": "#E6EDEB",          # soldaki menü
    "menu_ustu": "#D9E4E1",     # menüde fareyle üzerine gelince
    "murekkep": "#14282B",      # ana yazı
    "ikincil": "#4C5F5E",       # açıklama yazıları
    "soluk": "#6A7C7A",         # en önemsiz yazılar
    "cizgi": "#D5DFDC",         # ayırıcı çizgiler
    "ince_cizgi": "#E8EEEC",    # tablo satır araları
    "kutu_cizgi": "#A9BAB6",    # giriş kutusu kenarı
    "vurgu": "#0B6470",         # düğmeler, seçili olanlar
    "vurgu_koyu": "#084B55",
    "vurgu_acik": "#DCECEE",
    "uygun": "#1E7A46",
    "uygun_acik": "#E3F3E9",
    "hata": "#B3261E",
    "hata_acik": "#FBE9E7",
    "uyari": "#A86400",
    "uyari_acik": "#FDF3DF",
    "giris": "#FFFAE3",         # veri girilen hücreler
    "giris_cizgi": "#E2D29A",
}

YAZI = '"IBM Plex Sans", "Segoe UI", sans-serif'
_IK = os.path.join(program_klasoru(), "varlik", "ikonlar").replace("\\", "/")

QSS = """
QWidget {{ font-family: {yazi}; font-size: 10pt; color: {murekkep}; }}
QMainWindow, #icerik, MetotSayfasi, #kaydirIc {{ background: {zemin}; }}
QScrollArea {{ border: none; background: transparent; }}
QDialog {{ background: {yuzey}; }}
QToolTip {{ background: {murekkep}; color: #FFFFFF; border: none; padding: 6px 8px; }}

/* ---------- sol menü ---------- */
#kenarCubugu {{ background: {menu}; border-right: 1px solid {cizgi}; }}
#marka {{ font-size: 14pt; font-weight: 700; }}
#markaAlt, #surum {{ font-size: 9pt; color: {soluk}; }}
#menuKaydir, #menuIc {{ background: transparent; border: none; }}
#menuAyirici {{ background: #CBD7D4; max-height: 1px; min-height: 1px; }}
#kenarCubugu QPushButton {{
    text-align: left; padding: 7px 10px; border: none; border-radius: 6px; background: transparent;
}}
#kenarCubugu QPushButton:hover {{ background: {menu_ustu}; }}
#kenarCubugu QPushButton:focus {{ outline: none; border: 1px solid {vurgu}; padding: 6px 9px; }}
#kenarCubugu QPushButton:checked {{ background: {vurgu}; color: #FFFFFF; font-weight: 600; }}
#kenarCubugu QPushButton#kategori {{ color: {soluk}; font-size: 9pt; font-weight: 600; padding: 8px 6px 4px 6px; }}
#kenarCubugu QPushButton#kategori:hover {{ color: {murekkep}; background: transparent; }}
#kenarCubugu QPushButton#metotDugme {{ font-weight: 600; }}
#kenarCubugu QPushButton#metotDugme[acik="true"] {{ color: {vurgu_koyu}; }}
#kenarCubugu QPushButton#adim {{ padding-left: 16px; }}
#kenarCubugu QPushButton#adimDar {{ padding: 0; text-align: center; }}
#kenarCubugu QPushButton#adimDar:checked {{ background: {yuzey}; border: 1px solid {vurgu}; }}
/* Personel ve Ayarlar: seçili görünümü adımlarla aynı */
#kenarCubugu QPushButton#altMenu {{ border: 1px solid transparent; }}
#kenarCubugu QPushButton#altMenu:checked {{ background: {yuzey}; color: {vurgu_koyu}; border: 1px solid {cizgi}; }}
#kenarCubugu QPushButton#adim:checked {{ background: {yuzey}; color: {vurgu_koyu}; border: 1px solid {cizgi}; padding: 6px 9px 6px 15px; }}
#kenarCubugu QPushButton#yeniMetot {{ color: {vurgu_koyu}; font-weight: 600; }}
#kenarCubugu QPushButton#daralt {{ padding: 0; text-align: center; }}

/* ---------- başlık çubuğu ---------- */
#ustCubuk {{ background: {yuzey}; border-bottom: 1px solid {cizgi}; }}
#sayfaBaslik {{ font-size: 16pt; font-weight: 600; }}
#sayfaAlt {{ color: {ikincil}; }}
#durum {{ color: {soluk}; }}
#durumDegisti {{ color: {uyari}; font-weight: 600; }}
#durumHata {{ color: {hata}; font-weight: 600; }}
#durumTamam {{ color: {uygun}; font-weight: 600; }}

/* ---------- yazılar ---------- */
#aciklama {{ color: {ikincil}; }}
#bolumBaslik {{ font-size: 12pt; font-weight: 600; }}
#alanEtiket {{ color: {ikincil}; font-size: 9pt; font-weight: 600; }}
#ipucu {{ color: {soluk}; font-size: 9pt; }}
#uyariYazi {{ color: {uyari}; font-weight: 600; }}
#ayirici {{ background: {cizgi}; max-height: 1px; min-height: 1px; }}
#ayiriciInce {{ background: {ince_cizgi}; max-height: 1px; min-height: 1px; }}

/* ---------- kartlar ---------- */
#bilgiKart, #izgara, #sonucPanel, #kart {{ background: {yuzey}; border: 1px solid {cizgi}; border-radius: 8px; }}

#birakAlani {{ background: {vurgu_acik}; border: 1px dashed {vurgu}; border-radius: 8px; }}

/* ---------- giriş kutuları ---------- */
QLineEdit, QComboBox, QDateEdit, QSpinBox {{
    border: 1px solid {kutu_cizgi}; border-radius: 6px; padding: 0 10px; background: #FFFFFF; min-height: 32px;
    selection-background-color: {vurgu}; selection-color: #FFFFFF;
}}
QLineEdit:hover, QComboBox:hover, QDateEdit:hover, QSpinBox:hover {{ border-color: {ikincil}; }}
QLineEdit:focus, QComboBox:focus, QDateEdit:focus, QSpinBox:focus {{ border: 2px solid {vurgu}; padding: 0 9px; }}
QLineEdit:disabled, QComboBox:disabled, QDateEdit:disabled {{ color: {soluk}; background: {zemin}; border-color: {cizgi}; }}
QLineEdit#girisKutu, QSpinBox#girisKutu, QLineEdit#degerKutusu {{ background: {giris}; font-weight: 600; font-size: 11pt; }}
QLineEdit[hatali="true"], QLineEdit#degerKutusu[hatali="true"], QLineEdit#girisKutu[hatali="true"] {{ border-color: {hata}; background: {hata_acik}; }}
QPlainTextEdit {{
    border: 1px solid {kutu_cizgi}; border-radius: 6px; padding: 5px 6px; background: #FFFFFF;
    selection-background-color: {vurgu}; selection-color: #FFFFFF;
}}
QPlainTextEdit:focus {{ border: 2px solid {vurgu}; padding: 4px 5px; }}
QComboBox::drop-down, QDateEdit::drop-down {{ border: none; width: 28px; }}
QComboBox::down-arrow {{ image: url("{ik}/asagi.svg"); width: 16px; height: 16px; }}
QDateEdit::down-arrow {{ image: url("{ik}/takvim.svg"); width: 16px; height: 16px; }}
QComboBox QAbstractItemView {{
    border: 1px solid {cizgi}; background: #FFFFFF; selection-background-color: {vurgu_acik};
    selection-color: {murekkep}; outline: none; padding: 4px;
}}
QCheckBox {{ spacing: 8px; }}
QCheckBox::indicator {{ width: 16px; height: 16px; border: 1px solid {kutu_cizgi}; border-radius: 4px; background: #FFFFFF; }}
QCheckBox::indicator:hover {{ border-color: {vurgu}; }}
QCheckBox::indicator:checked {{ background: {vurgu}; border-color: {vurgu}; image: url("{ik}/onay_beyaz.svg"); }}
QRadioButton {{ spacing: 10px; font-weight: 600; }}
QCalendarWidget QToolButton {{ font-weight: 600; background: transparent; border: none; padding: 4px 8px; }}
QCalendarWidget QWidget#qt_calendar_navigationbar {{ background: {menu}; }}
QMenu {{ background: #FFFFFF; border: 1px solid {cizgi}; padding: 5px; }}
QMenu::item {{ padding: 7px 26px 7px 14px; border-radius: 4px; }}
QMenu::item:selected {{ background: {vurgu_acik}; }}
QMenu::item:disabled {{ color: {soluk}; }}
QMenu::separator {{ height: 1px; background: {cizgi}; margin: 5px 8px; }}

/* ---------- düğmeler ---------- */
QPushButton#anaDugme, QPushButton#tehlikeDugme {{
    background: {vurgu}; color: #FFFFFF; border: 1px solid {vurgu}; border-radius: 6px; padding: 7px 20px; font-weight: 600;
}}
QPushButton#anaDugme:hover {{ background: {vurgu_koyu}; border-color: {vurgu_koyu}; }}
QPushButton#anaDugme:focus {{ border: 2px solid {murekkep}; padding: 6px 19px; }}
QPushButton#anaDugme:disabled {{ background: #DDE5E3; border-color: #DDE5E3; color: #7F918E; }}
QPushButton#tehlikeDugme {{ background: {hata}; border-color: {hata}; }}
QPushButton#tehlikeDugme:hover {{ background: #8E1C16; }}
QPushButton#ikinciDugme {{
    background: {yuzey}; border: 1px solid {kutu_cizgi}; border-radius: 6px; padding: 7px 16px; font-weight: 500;
}}
QPushButton#ikinciDugme:hover {{ border-color: {vurgu}; color: {vurgu_koyu}; background: #F6FAFA; }}
QPushButton#ikinciDugme:focus {{ border: 2px solid {vurgu}; padding: 6px 15px; }}
QPushButton#ikinciDugme:disabled {{ color: #9AABA7; border-color: {cizgi}; background: transparent; }}
QPushButton#metinDugme, QPushButton#metinDugmeTehlike {{
    background: transparent; border: none; color: {vurgu}; padding: 6px 8px; font-weight: 600; border-radius: 6px;
}}
QPushButton#metinDugme:hover {{ background: {vurgu_acik}; }}
QPushButton#metinDugme:focus, QPushButton#metinDugmeTehlike:focus {{ border: 1px solid {vurgu}; padding: 5px 7px; }}
QPushButton#metinDugmeTehlike {{ color: {hata}; }}
QPushButton#metinDugmeTehlike:hover {{ background: {hata_acik}; }}
QToolButton#ikonDugme {{ border: 1px solid transparent; background: transparent; border-radius: 6px; padding: 5px; }}
QToolButton#ikonDugme:hover {{ background: {menu}; }}
QToolButton#ikonDugme:focus {{ border-color: {vurgu}; }}
QToolButton#ikonDugme::menu-indicator {{ image: none; }}

/* ---------- tablo ---------- */
QTableWidget {{
    background: {yuzey}; border: 1px solid {cizgi}; border-radius: 8px;
    selection-background-color: transparent; selection-color: {murekkep}; font-size: 10.5pt;
}}
QTableWidget::item {{ padding: 0 12px; border-bottom: 1px solid {ince_cizgi}; }}
QHeaderView {{ background: transparent; }}
QHeaderView::section {{
    background: transparent; color: {ikincil}; border: none; border-bottom: 1px solid {cizgi};
    padding: 0 15px; font-size: 9pt; font-weight: 600;
}}
QTableWidget QLineEdit {{ border: 2px solid {vurgu}; border-radius: 5px; padding: 0 9px; background: #FFFFFF; font-weight: 600; font-size: 10.5pt; min-height: 0; }}
QComboBox#hucreSecim, QDateEdit#hucreTarih {{
    border: 1px solid {giris_cizgi}; border-radius: 5px; background: {giris}; padding: 0 0 0 8px; min-height: 0; margin: 3px 4px;
}}
QComboBox#hucreSecim:hover, QDateEdit#hucreTarih:hover {{ border-color: {ikincil}; }}
QDateEdit#hucreTarih {{ padding-left: 1px; }}
QDateEdit#hucreTarih:disabled {{ color: {murekkep}; background: transparent; border-color: transparent; }}
QDateEdit#hucreTarih::down-arrow:disabled {{ image: none; }}

/* ---------- sonuç paneli ---------- */
#panelKaydir {{ background: transparent; }}
#panelBolum {{ font-weight: 600; font-size: 10.5pt; }}
#sonucAd {{ color: {ikincil}; }}
#sonucDeger {{ font-size: 11.5pt; font-weight: 500; }}
#sonucDegerVurgu {{ font-size: 24pt; font-weight: 500; }}
#kararUygun, #kararDegil, #kararYok {{ border-radius: 6px; padding: 7px 10px; font-weight: 600; font-size: 10.5pt; }}
#kararUygun {{ color: {uygun}; background: {uygun_acik}; }}
#kararDegil {{ color: {hata}; background: {hata_acik}; }}
#kararYok {{ color: {soluk}; background: {zemin}; }}

/* ---------- belirsizlik bütçesi ---------- */
#payCubugu {{ background: {zemin}; border: none; border-radius: 4px; max-height: 8px; min-height: 8px; }}
#payCubugu::chunk {{ background: {vurgu}; border-radius: 4px; }}
#butceSonuc {{ font-size: 22pt; font-weight: 500; }}

/* ---------- özet ekranı ---------- */
#ozetSatir {{ background: transparent; border: none; border-radius: 0; }}
#ozetSatir:hover {{ background: #F6FAFA; }}
#ozetSatir:focus {{ background: {vurgu_acik}; }}
#ozetAd {{ font-weight: 600; font-size: 11pt; }}
#ozetDurum[durum="uygun"] {{ color: {uygun}; }}
#ozetDurum[durum="degil"] {{ color: {hata}; }}
#ozetDurum[durum="eksik"] {{ color: {uyari}; }}
#ozetDurum[durum="bos"] {{ color: {soluk}; }}
#ozetDeger {{ font-size: 13pt; font-weight: 500; }}
#ilerleme {{ background: {cizgi}; border: none; border-radius: 3px; max-height: 6px; min-height: 6px; }}
#ilerleme::chunk {{ background: {uygun}; border-radius: 3px; }}

/* ---------- analist x derişim kartları ---------- */
QTableWidget#matrisTablo {{ font-size: 10pt; }}
QTableWidget#matrisTablo::item {{ padding: 0 2px; }}
QTableWidget#matrisTablo QHeaderView::section {{ padding: 0 5px; }}
#izgaraBaslik {{ font-weight: 600; font-size: 10.5pt; }}
#analistAd {{ font-weight: 600; }}
#analistOzeti {{ color: {ikincil}; }}
#olcumKarti {{ background: {yuzey}; border: 1px solid {cizgi}; border-radius: 8px; }}
#olcumKarti:hover, #olcumKarti:focus {{ border-color: {vurgu}; background: #F6FAFA; }}
#olcumKarti[durum="bos"], #olcumKarti[durum="eksik"] {{ background: {giris}; border: 1px solid {giris_cizgi}; }}
#olcumKarti[durum="bos"]:hover, #olcumKarti[durum="bos"]:focus, #olcumKarti[durum="eksik"]:hover, #olcumKarti[durum="eksik"]:focus {{ border-color: {vurgu}; }}
#olcumKarti[durum="degil"] {{ border-color: #E0A59F; background: {hata_acik}; }}
#olcumKarti[durum="degil"]:hover, #olcumKarti[durum="degil"]:focus {{ border-color: {hata}; }}
#kartUst, #kartAlt {{ color: {ikincil}; font-size: 9pt; }}
#kartOrt {{ font-size: 16pt; font-weight: 500; }}
#kartBos {{ color: {vurgu_koyu}; font-weight: 600; }}
#bosDurum {{ color: {ikincil}; }}
#uyariKart {{ background: {uyari_acik}; border-radius: 6px; padding: 10px 12px; color: #6B4100; }}
#kisaltmaRozet {{ background: {vurgu_acik}; color: {vurgu_koyu}; border-radius: 6px; font-weight: 700; }}

/* ---------- değer giriş penceresi ---------- */
#pencereOzet {{ background: {zemin}; border-radius: 8px; }}
#pencereDeger {{ font-size: 11pt; font-weight: 500; }}
#pencereDeger[kotu="true"] {{ color: {hata}; font-weight: 700; }}

/* ---------- form ekranı (LOQ doğrulaması) ---------- */
#formAlanAd {{ font-weight: 600; }}
#formDeger {{ font-size: 11.5pt; font-weight: 500; padding-right: 11px; }}
#formulKutu {{ background: {yuzey}; border: 1px solid {cizgi}; border-radius: 8px; }}
#formulGenel {{ color: {ikincil}; font-size: 10.5pt; }}
#formulSayili {{ font-size: 14pt; font-weight: 500; }}

/* ---------- dosyalar, personel, ayarlar ---------- */
#dosyaAd {{ font-weight: 600; font-size: 10.5pt; }}
#dosyaYok {{ color: {soluk}; }}

/* ---------- ince kaydırma çubukları ---------- */
QScrollBar:vertical {{ background: transparent; width: 12px; margin: 2px; }}
QScrollBar:horizontal {{ background: transparent; height: 12px; margin: 2px; }}
QScrollBar::handle {{ background: #BFCDC9; border-radius: 4px; min-height: 36px; min-width: 36px; }}
QScrollBar::handle:hover {{ background: #97ABA6; }}
QScrollBar::add-line, QScrollBar::sub-line {{ height: 0; width: 0; }}
QScrollBar::add-page, QScrollBar::sub-page {{ background: transparent; }}
""".format(yazi=YAZI, ik=_IK, **RENK)
