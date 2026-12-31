# Geliştirme notları

Bu dosya, uygulamayı adım adım kurarken alınan kararları ve veri girilecek alanları tutar.
Hangi bilgisayarda çalışırsanız çalışın `git pull` ile güncel hali gelir.

## Kararlar

- Uygulama **masaüstü uygulaması (.exe)** olacak, kendi penceresi olacak.
- Ayrı bir veri giriş dosyası **olmayacak**; veriler doğrudan uygulamanın ekranından girilecek.
- Excel'ler aynen kalacak; uygulama **sadece veri girilen hücrelerin üstüne yazacak**, geri kalanını Excel formülleri hesaplayacak.
- Çıktı olarak **sadece gelen dosyalar** (M.V. Excel, kalite kontrol kartı, Word) güncellenecek; ek dosya üretilmeyecek.
- Solda **metot validasyonları listesi** (AKM, Florür, Klorür ...); **+ Yeni metot** ile elle eklenir.
- Metotlar **kategorilere** göre gruplanır (Atıksu, Emisyon, Su ...); kategori başlığına tıklayınca açılır/kapanır.
- Her metodun dosyaları (M.V. Excel, KK, Word) kendi sayfasındaki **Dosyalar** adımından **bir kez** yüklenir; açılışta hiçbir şey sorulmaz.
- **Ayarlar** sadece ortak ayarlar içerir: kaydetme şekli ve kayıt klasörü.
- **Personel** ayrı bir sayfada bir kez girilir; kısaltma ad soyaddan üretilir (Mert Akın → MA, Mehmet Ali Kaya → MAK), elle değiştirilebilir. Excel'e kısaltma yazılır.
- Sol menü bir düğmeyle **daraltılıp açılabilir** (durum hatırlanır).
- Sayılar sade gösterilir (10,000 → 10 ; 10,400 → 10,4); % geri kazanım hep tek ondalık.
- Tablo sütunları içeriğe göre sabit genişlikte; tablolar ekrana yayılmaz.
- Kaydetme şekli Ayarlar'dan seçilir: **üzerine yaz** ya da **her kayıtta yeni kopya**.
- Personel sayısı değişirse (4, 5 kişi) Excel'e **yeni sütun eklenebilir** (sırası gelince ele alınacak).
- Her değişiklik GitHub'a gönderilecek; kodlarda anlaşılır Türkçe yorumlar olacak.

## Veri girilecek alanlar (sırayla eklenecek)

| # | Excel sayfası | Alan | Hücreler | Not |
|---|---|---|---|---|
| 1 | loq | Okunan değer (ppm) | D4 – D13 | 10 değer, elle girilir |
| 1a | loq | Gerçek değer (ppm) | C4 – C13, C23 – C27 | **Bir kez** girilir, hepsine yazılır |
| 1b | loq | Tarih | F4 – F13 | "Hepsi aynı" işaretliyse üstten bir kez seçilir; değilse satır satır (takvim) |
| 1c | loq | Analizi yapan | G4 – G13 | Üstten seçilince hepsine uygulanır; satır satır değiştirilebilir |
| 2 | loq | LOQ teyit okunan değer | D23 – D27 | Yukarıdaki 10 ölçümden **rastgele 5'i** seçilir ("Başka 5 seç" ile yeniden seçilir) |
| 2a | loq | LOQ teyit analizi yapan | G23 – G27 | Seçilen ölçümün personeli kendiliğinden gelir |
| 2b | loq | LOQ teyit tarihi | F23 – F27 | Seçilen ölçümün tarihi kendiliğinden gelir |
| 3 | loq doğrulaması | n (spike örnek sayısı) | D8 | **Şimdilik elle girilir** (2–22); ileride teyit sayısından gelebilir |
| 3a | loq doğrulaması | t tablo değeri | C2 | n girilince `veriler/t_tablosu.json`'dan bulunur: f = n − 1, %97,5 sütunu (α = 0,05 iki yönlü) |
| 4 | TA1 | Ölçümler (3 derişim × 3 analist × 7 tekrar) | B6 – J12 | Tabloya yazılır ya da Excel'den Ctrl+V ile yapıştırılır |
| 4a | TA1 | Analiz tarihi | A6 | Bir kez seçilir |
| 4b | TA1 | Analistler | B5 – J5 | "+ Analist ekle" ile seçilir (sayısı serbest); her derişime aynı sırayla yazılır |
| 4c | TA-ANOVA | Ölçüm kopyası + Anova: Tek Etken | C4:K11, C17:H59 | Formül değil; kaydederken yeniden hesaplanıp yazılır (Excel çıktısıyla birebir) |

**Sayfalar arası ilişki (TA)**
- TA1 → TA-ANOVA: ölçümlerin kopyası + ANOVA (formül değil, program yazar).
- TA1!B40 (TU RSDPOOL) → BELİRSİZLİK!D5 ve ÖRN.BELİRSİZLİK!D5 (formülle).
- TÜ ayrı bir çalışma (günler × analistler, kendi verisi) → TÜ-ANOVA. TA1'den veri almıyor.

**Arayüz (3.0.0)**
- Sol menü: kategori > metot > adımlar. Her adımın işareti ekranın `durum()` fonksiyonundan gelir (uygun / degil / eksik / bos). Yeni ekran türü yazınca `durum()` da yazılmalı.
- Metoda girince Özet açılır (arayuz/ozet_ekrani.py). Kaydet ve geri al üst çubukta; Ctrl+S, Ctrl+PageUp / PageDown, Ctrl+B.
- Sarı kutu = kullanıcı yazar, beyaz = Excel hesaplar. Renkler arayuz/stil.py içindeki RENK sözlüğünde.
- Yazı tipi (IBM Plex Sans, OFL lisansı) ve ikonlar `varlik/` klasöründe; exe'ye de eklenir.
- Soru pencereleri arayuz/parcalar.py'den (`sor`, `uyar`, `metin_iste`); QMessageBox kullanılmaz, düğmeleri İngilizce çıkıyor.
- Sonuç paneli her zaman sağda; dar pencerede 256 px'e kadar daralır, kısa pencerede kendi içinde kayar.
- Test: `testler/test_arayuz.py` (MV_SABLON şablon yolu).

**Geri kazanım notları** (arayuz/geri_kazanim_ekrani.py)
- Girilen: A2 tarih, D numune, E spike, B analist, G okunan. F teorik (= numune + spike) ve C okuma no program yazar. H ve altı Excel formülü.
- Analist = birleştirilmiş B hücresi. Satırlar analist x okuma sayısına göre artar / azalır; B:P kayar, Q:V'deki tartım tablosu yerinde kalır, sayfadaki formül resmi de yazıyla birlikte kayar.
- Sınır (Tablo 8) `veriler/geri_kazanim_sinirlari.json`; spike miktarına göre seçilir (10 ppm: %80 - 110). Sadece ekranda.
- t testi sadece ekranda (t = 4,68 > 2,086: fark önemli). Excel'deki N54 (#REF!), H56 (20) ve ters yazılmış sonuç cümlesine **kullanıcı isteğiyle dokunulmaz**.
- Excel boş okumayı %0 sayar; eksik okuma varken sonuçlar ekranda gösterilmez.

**Hücre biçimi**: analistin kalın yazısı ve blok çizgileri dosya açılınca saklanır, kaydederken aynı analistin satır / sütunlarına geri verilir (`_bicim_oku`, `_bicim_uygula`).

**TÜ notları** (arayuz/ara_kesinlik_ekrani.py)
- Girilen: A analist, B tarih, C:E ölçümler (4. satırdan 'ORT' satırına kadar). Satır sayısı = analist x gün; ikisi de serbest.
- Satır ekleme/silme sadece A:E'de (motor/yapi.py `satirlari_ayarla`); aynı satırlardaki AOAC, Grubbs, tartım tabloları (G:T) yerinde kalır.
- Özet hücreleri 'ORT' satırına göre bulunur (JSON'da `ofset`), sabit adres kullanılmaz.
- Grubbs tablo değeri ölçüm sayısına göre yazılır (motor/anova.py `grubbs_siniri`). Şablondaki 2,51 14 ölçüm içindi, 21 ölçümde 2,734.
- Kaydedince TÜ-ANOVA ve (yüklüyse) KK kartı B9:B.. (50 mg/L) da yazılır; karttaki D9/E9 aralığı ölçüm sayısına uyar. Karta sonradan gözlem eklenmişse dokunulmaz.
- Sorulacak: C50, C51, C54 formülleri 100 mg/L'yi katmıyor (TA1'de RSDPOOL üçünü de alıyor). Katılırsa TU RSDPOOL 0,0298 -> 0,0251.
- RA'nın tartım tablosu (P:T) ölçümlere elle kopyalanmış; program tartımları kullanmıyor.
- Word raporundaki RSDPOOL ve tablolar henüz güncellenmiyor.
- Testler: testler/test_tu_satirlari.py, testler/test_arayuz.py (MV_KK, MV_KK_SIFRE isteğe bağlı).

**TA1 notları**
- Ekran analist sayısından bağımsız: her analist bir satır, her derişim bir kart. Karta tıklanınca değer penceresi açılır.
- Şablondaki 3 analist sütunu sadece taslak. Analist eklenip çıkarılınca Excel'deki tablo o sayıya göre
  genişler/daralır (motor/yapi.py): formül aralıkları (SUM(B34:J34) gibi), birleştirilmiş başlıklar, sütun
  genişlikleri, başka sayfalardan gelen başvurular birlikte güncellenir. TA-ANOVA'nın veri tablosu ve
  'Sütun 1..n' satırları da analist sayısı kadar olur.
- Doğrulama: 1–5 analistle bütün formüller hem kendi hesaplayıcımızla hem LibreOffice'le yeniden hesaplandı,
  fark çıkmadı (TU RSDPOOL, Toplam(n-1), BELİRSİZLİK!D5 dahil). 3→2→4→1→3 zincirinden sonra formüller şablonla birebir aynı.
- İstatistikler (ortalama, SD, %RSD, Grubbs, Horrat r, r) ve uygunluklar Excel'den okunur, ekranda gösterilir.
- B41 "En kötü durum" = MAX(B24:G24): 100 mg/L sütunlarına (H–J) bakmıyor. Sorulacak.
- RA'nın değerleri sayfadaki tartım tablosundan (V–Z, Z sütunu formül) geliyor ama D/G/J'ye sayı olarak kopyalanmış. Tartımdan otomatik gelsin mi? Sorulacak.
- Grubbs tablo değeri (2,02) n = 7 için sabit yazılmış (B18, B21...).
- Dokunulmayan hücreler dosyadaki tam değeriyle kalır (10,450000000000044 yuvarlanmaz).

**Analistsiz başlangıç (3.8.1)**: temiz kopyada kısaltmalar silinir, hücre biçimleri ilk analistinki olur (`duzen.analistleri_bosalt`).
Eklenen kişi, listesi aynı ve ölçümü boş olan diğer adımlara da eklenir (`_ayni_adimlar`). Kaydı olan eski metotlara dokunulmaz.

**TA1'de kişinin tarihi (3.8.0)**: 4. satırda (TA-ANOVA'da 3.) analist sütununun üstündeki tarih kişiye aittir; ekleme, çıkarma ve sıra
değişiminde kişiyle birlikte taşınır (`kisi_tarih`, JSON'da `tarih_satiri` / `kisi_tarih_satiri`).

**Kalite kontrol kartı (3.7.0)** (`arayuz/kk_ekrani.py`, tanım: alanlar JSON'da "kk")
- Kartın ilk n değeri = TÜ'nün orta derişimi (analist x gün; şablonda 3 x 7 = 21, ilk hali büyük ihtimalle 2 x 7 = 14). Limitler sadece bunlardan (D9, E9 aralığı).
- Yazılanlar: B gözlem, C gerçek değer, L personel, M tarih, N açıklama (sadece sonraki gözlemler), D3 / D4 / F5 başlıklar. En çok 81 satır.
- Sonraki gözlem varken TÜ değişirse limitler kendiliğinden değişmez, "TÜ değerlerini al" düğmesi çıkar.
- Kart her ayarda tek dosyadır. Değişmediyse dosyaya dokunulmaz. Kart yazılamazsa M.V. Excel'i yine kaydedilir.
- Excel'deki grafiğin dikey ekseni 48-52'ye sabit: değerler sığmıyorsa eksen ayarlanır (formül değil, sadece görünüm).
- **Kalite birimine sorulacak, dokunulmadı:** R (%) formülü C9/D9 (gerçek / ortalama), ters olabilir; yazdırma alanı A1:N28 olduğu için
  21. değer (29. satır) ve sonrası kağıda çıkmıyor; limitler için en az değer sayısı; validasyondan sonra kim, ne sıklıkla gözlem giriyor.
- Test: `testler/test_kk.py`.

**Kendini güncelleme (3.6.0)**
- Yayınlama: YENILIKLER.md'ye bölüm ekle, SURUM.txt ve `arayuz/ana_pencere.py` SURUM'u artır, main'e gönder. `.github/workflows/exe.yml`
  Windows'ta exe üretir, `araclar/exe_dene.py` ile açıp kendini güncellemesini dener, geçerse Releases'e koyar.
- Program açılınca `surum.json`'a bakar (`cekirdek/guncelleme.py`); indirir, sha256 doğrular, exe'yi değiştirir, yeniden açar.
- Depo herkese açık olduğu için anahtar gerekmez. Depo gizli yapılırsa güncelleme çalışmaz.
- Koda şifre, personel ya da tesis adı YAZILMAZ (açıklama satırlarına da). Test: `testler/test_guncelleme.py`.

**Her metot kendi Excel'iyle (3.9.0)** (`cekirdek/duzen.py`)
- 3.5-3.8'deki ortak Excel fikri kalktı; metotların Excel'leri birbirinden farklı (sayfa adları, yerleşim, ek belirsizlikler).
- `duzen_bul`: Excel, alanlar/*.json düzenlerinden hangisine uyuyor? Sayfa adı, aranan satırlar (ORT) ve sonuç hücrelerinin formül olması denetlenir.
  Yeni düzen = alanlar/ içine yeni JSON. Tanınmayan Excel alınmaz.
- Yeni metot penceresinde ölçümler kalır ya da boşaltılır (`Metot.olcumleri_bosalt`). Eski metotlar olduğu gibi çalışır.
- En az 2 analist (`ANALIST_EN_AZ`). Test: `testler/test_duzen.py`.

**Havuz suyu bakır (3.10.0)** (`alanlar/MVO39_BAKIR.json`)
- Bütün Excel adımları (3.12.0) ve kalite kontrol kartı (3.14.0, `birlesik_personel`; test: `testler/test_bakir_kart.py`) hazır.
- Word (3.15.0): `motor/word_bakir.py`, tanımda `"rapor": "bakir"`; test: `testler/test_bakir_word.py`. Yerler başlıktan ve resim sırasından, sonraki
  hazırlamalarda bizim koyduğumuz "EMV" adından bulunur. Mor giriş zemini rapora geçmez.
- TÜ: `arayuz/ara_kesinlik_blok.py`. JSON'daki `duzeltmeler` sadece kullanıcının onayladığı formül düzeltmeleridir (`duzen.duzelt`); belge açılırken
  bellekte yapılır, Kaydet'te çalışma dosyasına geçer. Asıl Excel'e yazılmaz.
- Şablondaki D50:F50'nin gösterilen değerleri 28 ölçümden (n-1 = 27) kalmaydı, 0,203 de oradan. Doğrusu 0,1501; TU RSDPOOL %5,82 yerine %5,00.
- 3.13.0 denetimi, kullanıcı/kaliteci kararı bekleyenler: örnekleme H23 ve H21 parantezi, 50 mL balon joje değeri 250, LOQ teyitte s olarak 10 ölçümün
  SD'si, Horwitz'de D2 = 10000 (ppm için 1e6 olmalı, HorRat yaklaşık iki kat büyük), %5,00 TU RSDPOOL'un rapora geçmesi.
- Geri kazanım kişiye göre: `arayuz/geri_kazanim_kisi.py`. JSON sütunlarında `satir_farki`, `kopya`, `kalici` (`VeriEkrani`).
- JSON: `imza` (ekranı olmayan sayfalar da tanınsın), `bosalt` (boşaltılacak aralıklar), `kopyalar` (HAM VERİLER), `blok_sutunlari` (yan yana ANOVA).
- Formül olan giriş hücresine yazılmaz (`VeriEkrani._formullu`). Döngüsel formülün (TÜ ORT..Max, D6:D63) dosyadaki son sonucu korunur.
- Test: `testler/test_bakir.py` (MV_BAKIR).

**Pencere ve dosya güvenliği (3.4.0)**
- arayuz/pencere.py: ana ekranda açılış, boyut hatırlama, tek pencere (QLocalServer), tekerlek süzgeci, hata yakalama.
- Beklenmeyen hatalar `AppData\Roaming\EgetestMV\hata_gunlugu.txt` dosyasına yazılır.
- Kayıtlar ve ayarlar önce `.tmp` dosyasına yazılıp yerine konur. Çalışma dosyası Excel'de değişirse fark edilir (`belge.disarida_degisti`).
- Kayıt klasörü metodun adından gelir: ad değişince klasör de yeniden adlandırılır, aynı ad iki metoda verilemez.
- Yüklenen dosya kayıt klasörünün içindeyse kayıtlar `... - çalışma.xlsx` adıyla tutulur (`metot.kayit_adi`).
- Açılır pencerelerdeki tablo yüksekliği `sigan_satir` ile ekrana göre belirlenir.
- `setVisible(True)` parça yerleşime eklendikten (ya da üst öğesi verildikten) sonra çağrılmalı; yoksa Windows'ta bir an ayrı pencere açılıp kapanır.
- Test: `testler/test_akis.py`.
- Hâlâ sabit: LOQ 10 ölçüm + 5 teyit, TA1 7 tekrar, üç derişim. Değişip değişmediği soruldu.

**Belirsizlik ekranları (3.3.0)**
- Hacim: D (değer) ve E (sapma) girilir; faktörler salt okunur. `"kalici": true` olduğu için "ölçümleri boşalt" dokunmaz.
- Örnekleme (`tur: ornekleme`): 6. satırdan ORTALAMA satırına kadar A:E bilgiler, F:I sonuçlar. Nokta sayısı 2-30; sadece A:M kayar,
  hesap bloğunun altındaki boş satırlar kullanılır, 55. satırdaki örnek tablo ve sağdaki şekiller yerinde kalır.
- Toplam (`tur: toplam`): BELİRSİZLİK ve ÖRN.BELİRSİZLİK, sadece gösterim. Pay = u² / toplam u².
- Yapı değişince (`belge.yapi_no`) bütün ekranlar değerlerini yeniden önizletir; yoksa kaydedilmemiş girişler canlı toplamdan düşerdi.
- **Kalite birimine sorulacak, dokunulmadı:**
  1. ÖRN.BELİRSİZLİK D7, örnekleme RSD(S) (H22) yerine H25'i (between target: tesisler arası fark) alıyor.
  2. Örnekleme H21: `SQRT(H19*H19)-(M17)` parantezi; `SQRT(H19^2-M17)` olmalı gibi.
  3. Hacim: dağılım "Dikdörtgen" yazıyor ama etüv ve terazide faktör 2; terazi sapması 1 g'a oranlanıyor.

**LOQ doğrulaması notları**
- t tablosu sayfadaki iki resimden (f 1–10 ve 11–21) tek tek aktarıldı; 231 değerin hepsi scipy ile kontrol edildi, fark yok.
- D16 şu an `loq!D15`'i (10 LOQ ölçümünün std sapması) alıyor. Teyit std sapması (`loq!D29`) mı olmalı? **Kalite birimine sorulacak**, şimdilik dokunulmadı.
- Karar formülü `s < S` (eşitlikte UYGUN DEĞİL). Excel'deki gibi bırakıldı.

Yeni alan eklemek için `alanlar/KMVO70_AKM.json` içindeki `ekranlar` listesine bir bölüm eklenir.

### Cihaz dosyaları (3.16.0)
- `cekirdek/cihaz.py` okur ve LOQ'yu dağıtır, `arayuz/cihaz_penceresi.py` gösterir. Ekranı açan ayar: JSON'da `"cihaz": "loq" | "ta" | "tu"`.
- Değer `Concentration` sütunundan alınır; absorbans kullanılmaz (bazı dosyalarda ondalığı kaymış). Tarih dosya adındaki ay_gün_yıl.
- LOQ dağıtımı tarih sırasındadır (`loq_dagit`). Excel'deki "=F5" gibi tarih / kişi bağlarına (`baglar`) olabildiğince uyulur. Ekrandaki değer bağdan farklıysa
  Kaydet'te o hücreye değerin kendisi yazılır (`_bag_ayikla`, `paket.cozulebilir`); başka hiçbir formüllü hücreye yazılamaz.
- LOQ'da tabloda olmayan ölçümler `ekran.yedek`'te, Kaydet'te metodun ayarındaki `loq_yedek`'te durur.
- TÜ'de her okuma bir satırdır (`SATIR_ADI = "Ölçüm"`); günde iki okuma olabilir.
- Geri kazanımda satıra özel spike/numune `kisi[...]["satir"]` içinde; ortak değerler üstte.
- Geri kazanımda Sample name Excel'e yazılmaz (sütunu yok); addaki "1 ppm" spiked teorik değerini, "26/HS-001" gibi yazı numune no'yu doldurur.
- Numune adları elle yazılıyor ve hatalı olabiliyor ("ppm" yerine "pp", TÜ2 dosyasında "TU1"). Anlaşılmayan okuma sessizce atlanmaz, sorulur; sıra tarihe göredir.
- Kalibrasyon dosyaları şimdilik alınmıyor (kullanıcı kararı).

### Sunucu ve görevler (3.25.0)
- 3.22.0 ve 3.23.0'daki OneDrive'lı sistem 3.24.0'da kaldırıldı (kodu `ortak-calisma` dalında); yerine sunucu geldi.
- `sunucu/egetest_sunucu.py`: tek dosya, sadece Python'un kendi kütüphaneleri, tek sqlite. `sunucu/kur.sh` kurar, günceller, kaldırır.
- `cekirdek/sunucu.py`: programın bağlantısı. Bağlantı kodunda adres, port, sertifikanın parmak izi ve erişim anahtarı var; parmak izi tutmazsa hiçbir şey gönderilmez. **Gerçek kod depoya konmaz.**
- Yetki sunucuda denetlenir (`ADMIN`, `ORTAK`); arayüzde düğme gizlemek yeterli sayılmaz.
- `tugce/1234` ve `lab/1234` ilk hesaplardır, kullanıcının isteğiyle kodda.
- Görevlerle sunucuya dosya gitmez: değer, tarih, numune adı, elle/cihaz, dosya adı ve sha256.
- İş "tamam" sayılmadan önce Excel'in kaydedilmesi beklenir (`kayit_bekleyen`).
- Şimdilik sadece LOQ (`ADIMLAR`); TA1, TÜ ve geri kazanım sonra.

### Metotları eşitleme (3.26.0)
- `cekirdek/esitleme.py` karar verir (arayüz ve ağ yok), `arayuz/esitleyici.py` işleri sırayla yapar. Dosyalara sadece ana iş parçacığı dokunur, ağ arkadadır.
- Karar üç hale bakar: buradaki, son eşitlenen (`esitleme.json`), sunucudaki. Sunucu `onceki_rev` tutmazsa kabul etmez (409); üzerine yazma olmaz.
- Metodun kimliği klasöründeki `kimlik.txt`. `metot.json` içine konmadı: açık sayfa eski `veri`yi yazınca kaybolurdu.
- Dosya tarihleri de taşınır; `rapor.durum` Excel'in tarihine baktığı için yoksa "Excel rapordan sonra değişti" yazar.
- Kaybolan çalışma dosyası "silindi" sayılmaz, sunucudan geri gelir. Şablon değişmişse (baştan başlama) yokluğu doğrudur.
- `al` ya hepsini yazar ya hiçbirini; metot.json en son yazılır.
- Sunucuda dosyalar parmak iziyle `dosyalar/` içinde. Metot başına son 10 hal + 14 günün birer hali; toplam 5 GB, diskte en az 1 GB boş kalır.
- metot.json içindeki dosya şifreleri de sunucuya gider (diğer bilgisayarda açılabilsin diye); sadece admin okuyabilir.
- Personel: `personel_birlestir`, son eşitlenen liste `sunucu_personel` ayarında.
- Test: `testler/test_esitleme.py` (iki bilgisayar, gerçek sunucu kodu).

### Hız (3.28.0)
- `Hesaplayici(paket)` hücreleri bellekteki XML'den okur; `Hesaplayici(bytes)` openpyxl ile okur (karşılaştırma ve alışılmadık dosyalar için). İkisi aynı sonucu vermeli: `testler/test_hizli_okuma.py dosya.xlsx ...`
- Word ekranı kişi işaretlerine bakarken sadece `ISARET_SAYFALARI` okunur.
- Exe `exe.spec` ile üretilir; kullanılmayan Qt parçaları atılır. Yeni bir Qt modülü kullanılırsa oradaki listeye bakın. `araclar/exe_dene.py` açılış süresini yazar.

### Excel'i tanıma (3.29.0)
- `duzen.duzen_bul` hazır tanım bulamazsa `cekirdek/tani.py` tabloları yazılardan ve formüllerden bulur, tanımı üretir. Kalıp `MVO39_BAKIR.json`'dır; AKM ve bakır eskisi gibi kendi JSON'undan açılır.
- Üretilen tanım metodun `metot.json`'unda durur (`tanim: "OTOMATIK"`, `ekranlar`, `otomatik`). Koddan `Metot.tanim_sozlugu` ile okunur.
- `cekirdek/denetim.py` şüpheli formülleri listeler; `duzelt` boşsa sadece bilgidir. Yeni kontrol eklerken doğru Excel'de yanlış alarm vermediğine bakın. Uygulama yalnızca `sablon_yukle(onay=...)` içinde, programın kopyasında.
- `arayuz/tanima_penceresi.py`: onay penceresi. Geri kazanım sütunları ve formül türü tanımdaki `sutun` ve `formul`'den gelir.
- Test: `testler/test_tani.py` (MV_AL, MV_AL_KK, MV_NO3, MV_NO3_KK, MV_KK_SIFRE).
- Sıradaki: tanınan metotlarda Word raporu; titrasyon ve emisyon Excel'i.

### Canlı Excel (3.30.0)
- `cekirdek/canli_excel.py`: Excel'le ayrı iş parçacığında COM (pywin32) ile konuşur. Kayıt dosyasını değil, geçici klasördeki salt okunur "CANLI ..." kopyasını açar; koruma ve kilit derdi olmaz.
- `MetotSayfasi._canli_guncelle`: ekranların `girisler()` çıktısını son gönderilenle karşılaştırır, sadece farkı yollar. Formüller değiştiyse (satır / sütun eklenmesi) dosya baştan verilir.
- Elle değişiklik (3.31.0): açık sayfa ~0,7 saniyede bir okunur, `temel` ile karşılaştırılır, fark `elle` sinyaliyle gelir. `MetotSayfasi._canli_al` değerleri hesaba koyup ekranın `yukle()`'sini çağırır, sonra `canli_hucreler()` ile gerçekten alındığına bakar; alınmayan `geri` ile Excel'de eski haline döner. Yeni ekran türü eklerken `CANLI_KORU`, `sayi_sutunlari` ve `canli_engel`'e bakın.
- Test: `testler/test_canli.py` sahte Excel'le (MV_BAKIR, MV_BAKIR_KK, MV_NO3, MV_SABLON). Exe denemesi COM bağlantısının exe içinde çalıştığını denetler; gerçek Excel GitHub'da yok, elle denenmeli.

## Klasör düzeni

- `uygulama.py`: başlangıç noktası (VS Code'da F5)
- `arayuz/`: pencereler (ana pencere, veri giriş ekranı, ayarlar, renkler)
- `cekirdek/`: ayarlar, metotlar (her metodun dosyaları) ve belge işleri (canlı hesap, kaydetme)
- `alanlar/`: hazır veri ekranı tanımları (yeni metot oluştururken seçilebilir). `"tur": "form"` olan ekranlar tablosuz hesap ekranıdır (arayuz/form_ekrani.py), `"tur": "matris"` derişim × analist tablosudur (arayuz/matris_ekrani.py)
- `veriler/`: sabit tablolar (ör. t tablosu); exe'ye de eklenir
- `motor/`: Excel/Word'e yazma ve formül hesaplama

## Sıradaki işler

- [ ] Sayfalar: her metodun Excel'inde hangi hücrelere veri girileceği (kullanıcıyla tek tek konuşulacak)
- [ ] Diğer veri giriş alanları (kullanıcı sırayla söyleyecek)
- [ ] Personel sayısına göre Excel'e sütun ekleme
- [x] Word raporunun programdan güncellenmesi (3.8.0)
- [ ] LOQ doğrulaması: n değerinin nereden geleceği netleşince otomatik yap; D16 için kalite birimi cevabı
- [x] Analist sayısına göre Excel'e sütun ekleme/çıkarma (TA1, TA-ANOVA). TÜ ve diğerleri sırası gelince
- [ ] Arayüzün genel elden geçirilmesi (kullanıcı hâlâ beğenmiyor)
- [x] Güncelleme düğmesi (exe için GitHub üzerinden yeni sürüm indirme)
- [x] Sol menüde MVÖ metotlarına açma / kapama tuşu; tıklayınca adımları altında listelensin ya da kapansın

## Hazır olan çekirdek (motor klasörü)

- `motor/xlsx_paket.py`: Excel'e hücre yazma (formüllere dokunmaz, grafik/şifre korunur)
- `motor/excel_hesap.py`: Excel formüllerini Excel olmadan hesaplama
- `motor/anova.py`: ANOVA tablolarının yeniden hesaplanması
- `motor/word_tablo.py`: Excel alanını aynı görünümde gerçek Word tablosuna çevirir (yazı tipi, kenarlık, renk, birleşik hücre, sayı biçimi)
- `motor/word_rapor.py`: raporun tamamı. Tablo yerleri bölüm başlıklarından bulunur; koyduğumuz tablonun `tblCaption` özelliğinde
  "EMV <kod> <genişlik>x<yükseklik>" yazar, ikinci yenilemede oradan tanınır. Aynı girdiyle ikinci kez çalışınca sonuç birebir aynıdır.
  Belirsizlik grafikleri Excel'deki grafikten Word grafiği olarak üretilir. İşaret kuralı: kalın + italik + altı çizili = son revizyon
- Rapor ekranındaki ek girişler (`ek`: CRM, açıklama) `word_rapor.ekleri_yaz`'da; bakırın geri kazanım cümlesi `word_bakir.gk_cumlesi`'nde.
  Elle yazılmış "personeli sonucu ... olarak bulunan" cümlesi, numunesi Excel'de durdukça korunur. Kişi farkı: `rapor.kisi_farki`
- `cekirdek/rapor.py`: raporun dosya işleri (kayıt klasöründeki tek dosya, bir önceki hal metodun klasöründe `word_onceki.docx`)
- `motor/word_guncelle.py`: Word raporunda sayı, revizyon, personel ve grafik güncelleme
