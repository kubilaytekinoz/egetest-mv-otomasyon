# EGETEST – Metot Validasyon Otomasyonu (KMVÖ70 / AKM)

Excel'deki **formüllere ve hesaplara dokunmaz**. Sadece dışarıdan girilen verileri tek bir
giriş dosyasından alıp doğru hücrelere yazar, Excel'in kendi formülleriyle sonucu kontrol eder.

## Kurulum (bir kez)

1. Bilgisayarda Python yoksa https://www.python.org adresinden indirip kurun.
   Kurulumda **"Add Python to PATH"** kutusunu işaretleyin.
2. Bu klasörü bilgisayara kopyalayın.
3. `calistir.bat` dosyasına çift tıklayın. İlk açılışta gerekli 3 paket (openpyxl, lxml,
   msoffcrypto-tool) otomatik kurulur.

## Şifreler ve güncelleme ayarı (bir kez)

Dosya şifreleri ve GitHub anahtarı depoda **tutulmaz**. Bunlar sadece bilgisayardaki
`ayarlar_yerel.json` dosyasında saklanır. Bu dosya `ayarlar_yerel.ornek.json`'dan kopyalanıp
doldurulur ve GitHub'a hiçbir zaman gönderilmez.

    "sifreler": {"mv": [], "kk": ["KK_SIFRESI"], "word": ["WORD_SIFRESI"]}

## Güncelleme

Sayfanın sağ üstündeki **Güncellemeleri denetle** düğmesine basın.
- İlk basışta GitHub erişim anahtarı (token) sorulur. Bir kez girmeniz yeterli.
- Yeni sürüm varsa iner, kurulur ve program yeniden açılır.
- Eski sürüm `yedek` klasörüne alınır.
- Ayarlar, veri giriş dosyaları ve çıktılar korunur.

Token almak için: GitHub > Settings > Developer settings > Fine-grained tokens > Generate.
Sadece `egetest-mv-otomasyon` deposunu seçin ve **Contents: Read-only** izni verin.

## Her çalışmada

1. `calistir.bat` dosyasına çift tıklayın. Program tarayıcıda açılır; internet gerekmez, her şey bu
   bilgisayarda çalışır. Siyah pencere program açık kaldığı sürece açık kalmalı.
2. Dosyaları sayfanın solundaki alana sürükleyin. Dördünü birden bırakabilirsiniz; hangisinin ne
   olduğunu program kendisi tanır.
   - Veri giriş dosyası (zorunlu)
   - Metot validasyon Excel'i (zorunlu)
   - Kalite kontrol kartı ve Word raporu (isteğe bağlı)
3. **Çalıştır**'a basın. Sağda şunlar görünür:
   - Kriterlerin sonucu
   - Kalite kontrol kartı grafiği (limit dışı noktalar işaretli)
   - ANOVA ve hesaplanan değerler
   - Word'de elle yapıştırılacak tabloların kontrol listesi
4. Çıktılar soldan indirilebilir ya da **Çıktı klasörünü aç** ile açılabilir. Orijinal dosyaların
   üzerine yazılmaz.

İlk kez kullanırken: metot validasyon Excel'ini bırakıp **Mevcut Excel'den veri giriş dosyası
oluştur**'a basın. Excel'deki veriler giriş dosyasına aktarılır, siz sadece değişen satırları
düzeltirsiniz.

Veri giriş dosyasında:
- **Sarı hücreler:** veri girişi
- **Yeşil hücreler:** tartım (ilk/son tartım, hacim). Tartım girilirse sonuç sütunu boş bırakılır;
  sonuç Excel'deki `(son-ilk)*katsayı/hacim` formülüyle hesaplanır.
- **GENEL sayfası:** personel listesi ve yeni revizyon bilgileri. Revizyon no boşsa Word'e revizyon
  satırı eklenmez.

Program ayrıca komut satırından da çalışır (ayrıntı için `python mv_otomasyon.py --help`).

## Program ne yapar?

| Yer | Yapılan |
|---|---|
| TA1 / TÜ / GERİ KAZANIM | Sonuçlar ilgili hücrelere yazılır. Tartımlar yardımcı alana (U–Z, O–T, Q–V) yazılır. |
| TA-ANOVA / TÜ-ANOVA | Veri bloğu doldurulur. ANOVA tabloları, Excel'in "Anova: Tek Etken" aracıyla aynı yöntemle yeniden hesaplanır. |
| loq, örnekleme | Tablolar doldurulur. |
| KK kartı | İlk 21 nokta TÜ 50 mg/L verisinden gelir. `KK_EK` sayfasındaki rutin ölçümler arkasına eklenir. |
| Word | RSDpool değerleri, hesaplanan LOQ, revizyon satırı, sayfa başlıkları (rev. no/tarih), çalışmaya katılanlar listesi ve KK grafiği güncellenir. |

**Kontroller:** Eksik veya fazla tekrar, listede olmayan operatör, okunamayan tarih ve LOQ'da 10'dan
farklı satır sayısı gibi durumlarda program hiçbir dosya üretmeden durur ve hatanın yerini söyler.

## Elle yapılması gereken tek şey

Word'deki tablolar Excel'den **resim olarak** yapıştırılmış. Bunları program değiştiremez.
Kontrol raporunda listelenen tabloları yeni Excel'den kopyalayıp Word'de
**Giriş > Yapıştır > Özel Yapıştır > Resim** ile değiştirin.

## Excel'i ilk açtığınızda

Program, Excel'e "açılışta her şeyi yeniden hesapla" komutu ekler. Bu yüzden Excel kapanırken
"değişiklikleri kaydetmek istiyor musunuz?" diye sorabilir. Bu normaldir.

## Başka bir metot eklemek (şablon mantığı)

Hücre adresleri `profiller\KMVO70_AKM.json` dosyasında tanımlı. Yeni bir metot için bu dosyayı
kopyalayıp hücre adreslerini o metodun Excel'ine göre değiştirmek yeterli; program kodu değişmez.
Yeni metodun boş giriş dosyası şu komutla üretilir:

    python giris_sablonu.py --profil profiller\YENI.json --cikti VERI_GIRIS_YENI.xlsx

Mevcut Excel'deki verilerle dolu giriş dosyası için `--mv`, `--kk` ve `--word` seçeneklerini de ekleyin.

## Bu sürümde düzeltilenler / dikkat

- **TÜ-ANOVA 50 mg/L:** Orijinal dosyada H7 = 51,30 yazıyordu, oysa TÜ sayfasındaki veri 51,05.
  Program ANOVA'yı TÜ verisinden yeniden hesapladığı için bu düzeldi (F: 1,863 → 2,081, yine UYGUN).
- **GERİ KAZANIM!N54:** `=(1-#REF!)/#REF!` formülü bozuk. Formüllere dokunulmadığı için olduğu gibi
  bırakıldı, kontrol raporunda listelenir.
