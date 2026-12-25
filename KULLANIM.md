# Egetest Metot Validasyon – Masaüstü uygulaması

## VS Code'dan çalıştırma

1. Terminalde bir kez: `pip install -r requirements.txt`
2. **F5**'e basın (ya da terminalde `python uygulama.py`).

## Exe ve güncelleme

Exe'yi https://github.com/kubilaytekinoz/egetest-mv-otomasyon/releases/latest sayfasından **bir kez** indirin
(`EgetestMV.exe`), Masaüstü ya da Belgeler gibi bir klasöre koyun. Python gerekmez.
Yeni sürüm çıkınca solda **Güncelle** düğmesi görünür; basınca program kendini yeniler. Kayıtlar ve ayarlar etkilenmez.

## İlk kullanım

1. **+ Yeni metot** ile adı ve kategoriyi yazın, metodun kendi M.V. Excel'ini seçin. Kalite kontrol kartı ve Word raporu isteğe bağlıdır,
   sonra **Dosyalar** adımından da eklenir. Seçtiğiniz dosyalar değişmez, program kopyalarıyla çalışır.
2. Excel'deki ölçümler kalsın mı, boşaltılsın mı seçin. Boşaltınca analistler de silinir, formüller kalır.
   Program Excel'in düzenini tanımıyorsa almaz ve farklı sayfaları söyler; o düzen programa eklenince güncellemeyle gelir.
3. **Personel** sayfasından analizi yapan kişileri ekleyin (kısaltma kendiliğinden oluşur).
4. **Ayarlar**'dan kaydetme şeklini ve kayıt klasörünü seçin (bütün metotlar için ortak):
   - *Çalışma dosyasının üzerine yaz*: tek ve güncel bir dosya olur.
   - *Her kayıtta yeni kopya oluştur*: şablon temiz kalır, her kayıtta tarih-saatli yeni dosya oluşur.
   Her metodun kayıtları, kayıt klasöründe kendi adını taşıyan alt klasöre gider.

## Günlük kullanım

Soldan metodu seçin, altında açılan adımlardan birine tıklayın, sarı hücrelere yazın
(Enter ile alt satıra geçilir), sağdaki sonuçları kontrol edin, **Kaydet**'e (Ctrl+S) basın.

Yeni bir validasyona başlarken sağ üstteki **⋯** menüsünden **Yeni çalışma için ölçümleri boşalt**'ı seçin.
Analistler ve cihaz bilgileri kalır; Kaydet'e basana kadar **Geri al** ile dönebilirsiniz.

Dosyayı Excel'de de değiştirip kaydettiyseniz programa dönünce yeni hali kendiliğinden okunur.
Programda kaydedilmemiş değişiklik varsa kaydederken hangisinin kalacağı sorulur.

Daha önce doldurulmuş bir M.V. Excel'iniz varsa metodun **Dosyalar** adımından yükleyin; içindeki analistler ve ölçümler ekrana gelir.
Kayıt, kayıt klasöründeki kopyaya yapılır, yüklediğiniz dosya değişmez. Bir kişinin yerine başkasını yazmak için adının yanındaki
**⋯ > Yerine başkasını yaz**'ı kullanın.

## Cihazdan alma (bakır: LOQ, TA1, TÜ, geri kazanım)
1. İlgili adımda **Cihazdan al** düğmesine basın, cihazın verdiği .csv dosyasını seçin (TÜ'de birkaç günü birlikte seçebilirsiniz).
2. Ölçümleri kimin yaptığını seçin. Tarih dosya adından gelir, yanlışsa değiştirin.
3. Listeye bakıp **Yerleştir** deyin. Değerler ekrana yazılır; Excel'e **Kaydet** ile geçer.

LOQ'da işaretli kişilerin ölçümleri karıştırılır, herkesten en az bir ölçüm kalır. Tabloya sığmayanlar silinmez, bu bilgisayarda saklanır.
Satırlar tarihe göre dizilir; elle girdiklerinizi **Tarihe göre sırala** ile dizebilirsiniz.
Bir kişiyi çıkarmak ya da geri eklemek için LOQ'daki **Kişiler** düğmesine basıp işaretini kaldırın / koyun.

TÜ'de seçtiğiniz dosyalardaki bütün okumalar alınır; bir günde iki okuma varsa aynı tarihle iki satır olur.

Geri kazanımda numune no ve numune sonucunu da aynı pencerede yazın. Sample name boşsa elle doldurulabilir; sadece ekranda görünür, Excel'e yazılmaz.

## Kalite kontrol kartı

Kart metodun son adımıdır. TÜ tamamlanınca ilk değerler (personel ve tarihiyle) kendiliğinden gelir, limitler onlardan hesaplanır.
Validasyondan sonraki kontrol ölçümlerini **Gözlem ekle** ile girin; limit içinde mi, uyarı bölgesinde mi, kontrol dışı mı hemen görünür.
Kart yoksa metodun **Dosyalar** adımından yükleyin.

## Word raporu

Metodun **Dosyalar** adımından Word raporunu bir kez yükleyin; **Word raporu** adımı açılır.

- **Rev. .. güncellensin**: tablolar, grafikler ve sayılar yenilenir, revizyon tablosuna dokunulmaz.
- **Yeni revizyon eklensin**: revizyon satırı eklenir, sayfa üstündeki no ve tarih değişir, eski işaretler kalkar.
- Seçtiğiniz kişiler raporda kalın, italik ve altı çizili yazılır.
- Rapor kayıt klasörüne kaydedilir. Word'de elle yaptığınız düzeltmeler sonraki hazırlamalarda korunur;
  tabloların içini ise program her seferinde Excel'den yeniden yazar.
- **Önceki hale dön** son hazırlamayı geri alır.
- İçindekiler'deki sayfa numaraları eski görünürse Word'de Ctrl+A, sonra F9.

**Revizyon nedeni ve CRM:** Kişi eklenip çıkarıldıysa ekranda yazar; "Yeni revizyon eklensin" deyince neden kutusu dolu gelir, düzeltebilirsiniz.
CRM markası ve lot numarası kutulardan değiştirilir, raporda geçtiği her yere yazılır.

## Ortak çalışma (görevler)
Görevi açan kişi admin, ölçümü yapan analisttir. Bilgisayarlar ortak bir OneDrive klasörü üzerinden haberleşir.

**Bir kez, admin:** OneDrive'da bir klasör açıp analistlerle düzenleme izniyle paylaşın. Programda **Ayarlar > Ortak çalışma**'dan o klasörü seçin,
kullanıcı adınızı ve şifrenizi belirleyin. Program içinde EgetestMV klasörünü açar, başka dosyaya dokunmaz. Giriş yapıp **Personel**'den herkesi ekleyin
ve **Şifre ver** ile kullanıcı adı ve şifre verin. Başka admin de oradan işaretlenir.

**Bir kez, her analist:** Paylaşılan klasörü OneDrive'da kendi dosyalarına kısayol olarak ekleyin, bilgisayara inmesini bekleyin. Programda
**Ayarlar > Ortak çalışma**'dan aynı klasörü seçin, adminin verdiği bilgilerle girin.

**Sonra:** Admin **Görevler > Görev aç** der. Analist **Ölçümü gir** deyip cihaz dosyasını bırakır, **Gönder** der. Admin **İncele** deyip alır ya da
nedenini yazıp geri gönderir. Görev, Excel kaydedilince tamamlanır. Şifresini unutana admin Personel'den yenisini verir.

## Sorun olursa

Beklenmeyen hatalar `C:\Users\<kullanıcı>\AppData\Roaming\EgetestMV\hata_gunlugu.txt` dosyasına yazılır.

## Ayarlar nerede saklanır?

`C:\Users\<kullanıcı>\AppData\Roaming\EgetestMV\`
Her metodun dosyaları `metotlar\<metot>\` altında durur.
Program klasörü silinip yeniden indirilse de metotlar ve ayarlar kaybolmaz.
