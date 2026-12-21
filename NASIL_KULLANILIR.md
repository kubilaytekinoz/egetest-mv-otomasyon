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

Penceredeki **⟳ GÜNCELLE** düğmesine basın.
- İlk basışta GitHub erişim anahtarı (token) sorulur. Bir kez girmeniz yeterli.
- Yeni sürüm varsa iner, kurulur ve program yeniden açılır.
- Eski sürüm `yedek` klasörüne alınır.
- Ayarlar, veri giriş dosyaları ve çıktılar korunur.

Token almak için: GitHub > Settings > Developer settings > Fine-grained tokens > Generate.
Sadece `egetest-mv-otomasyon` deposunu seçin ve **Contents: Read-only** izni verin.

## Her çalışmada

1. `VERI_GIRIS_KMVO70.xlsx` dosyasını açın (içinde şu anki veriler hazır).
   Sadece **yeni/değişen** satırları düzeltin.
   - **Sarı hücreler:** veri girişi
   - **Yeşil hücreler:** tartım (ilk/son tartım, hacim). Tartım girilirse sonuç sütununu boş bırakın.
     Sonuç, Excel'deki `(son-ilk)*katsayı/hacim` formülüyle hesaplanır.
   - **GENEL sayfası:** personel listesi (operatör no, kısaltma, ad soyad) ve yeni revizyon bilgileri.
     Revizyon no boş bırakılırsa Word'e revizyon satırı eklenmez.
2. `calistir.bat` → dosyaları seçin → **ÇALIŞTIR**.
3. `cikti\cikti_TARİH_SAAT` klasörü açılır. İçinde şunlar olur:
   - M.V. Excel, KK kartı, Word raporu (aynı şifrelerle, **orijinallerin üzerine yazılmaz**)
   - `KONTROL_RAPORU.txt`: tüm UYGUN / UYGUN DEĞİL sonuçları, ANOVA, KK limit dışı noktalar, uyarılar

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
