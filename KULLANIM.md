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

## Yeni bir Excel eklemek

1. "Yeni metot"a basıp M.V. Excel'ini seçin. Program ilk kez gördüğü bir düzense "Excel tanındı" penceresi açılır.
2. Bulunan tabloların yerine bakın; geri kazanım ve örnekleme adımlarının adını değiştirebilirsiniz.
3. "Formül kontrolü" bölümünde doğru bulduğunuz düzeltmeleri işaretleyin. İşaretlemedikleriniz olduğu gibi kalır. En altta sonucun önceki ve sonraki hali yazar.
4. "Onayla"ya basın. Seçtiğiniz dosya değişmez.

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

## Yazdığını Excel'de canlı görmek

1. Metodu açıp üstteki "Excel'de canlı göster"e basın. Excel ayrı pencerede açılır; iki pencereyi yan yana koyun (Windows tuşu + sağ / sol ok).
2. Programa yazdığınız değer Excel'de görünür. Kişi ekleyip çıkarınca pencere bir an kapanıp açılır.
3. Excel'de bir ölçümü değiştirip Enter'a basarsanız ya da yapıştırırsanız program da alır. Formülün üstüne yazılan geri döner. Kişi, satır ve sütun ekleme programdan yapılır.
4. Kaydetmek programdaki Kaydet düğmesiyle olur; Excel'i kaydetmeden kapatabilirsiniz. Excel'de bir hücrenin içinde kalırsanız program bekler, Enter ya da Esc'e basınca devam eder.

## Cihazdan alma (bakır: LOQ, TA1, TÜ, geri kazanım)
1. İlgili adımda **Cihazdan al** düğmesine basın, cihazın verdiği .csv dosyasını seçin (TÜ'de birkaç günü birlikte seçebilirsiniz).
2. Ölçümleri kimin yaptığını seçin. Tarih dosya adından gelir, yanlışsa değiştirin.
3. Listeye bakıp **Yerleştir** deyin. Değerler ekrana yazılır; Excel'e **Kaydet** ile geçer.

LOQ'da işaretli kişilerin ölçümleri karıştırılır, herkesten en az bir ölçüm kalır. Tabloya sığmayanlar silinmez, bu bilgisayarda saklanır.
Satırlar tarihe göre dizilir; elle girdiklerinizi **Tarihe göre sırala** ile dizebilirsiniz.
Bir kişiyi çıkarmak ya da geri eklemek için LOQ'daki **Kişiler** düğmesine basıp işaretini kaldırın / koyun.

TÜ'de seçtiğiniz dosyalardaki bütün okumalar alınır; bir günde iki okuma varsa aynı tarihle iki satır olur.

Geri kazanımda numune no ve numune sonucunu da aynı pencerede yazın. Sample name boşsa elle doldurulabilir; sadece ekranda görünür, Excel'e yazılmaz.

## Sunucu ve görevler (LOQ)
Kurulum (Ubuntu sunucuda bir kez, root ile):

    curl -fsSL https://raw.githubusercontent.com/kubilaytekinoz/egetest-mv-otomasyon/main/sunucu/kur.sh | bash

- Kendi kullanıcısı, klasörü ve boş bir portuyla (8765-8799) çalışır; paket kurmaz, başka servise dokunmaz. Bellek ve işlemci sınırı vardır.
- Bitince **bağlantı kodu** verir. Her bilgisayarda giriş ekranına bir kez yapıştırılır. Kodu herkese açık yerde paylaşmayın.
- Sunucu firmasının panelinde ayrı güvenlik duvarı varsa yazdığı port orada da açılmalı (TCP).
- `egetest-mv kod` kodu yeniden gösterir, `egetest-mv durum` çalışıyor mu bakar, `egetest-mv kur` günceller, `egetest-mv kaldir` kaldırır (veriler kalır).

Kullanım:
1. İlk hesaplar `tugce / 1234` (admin) ve `lab / 1234`. Şifreler **Ayarlar > Sunucu**'dan değişir.
2. Admin **Personel**'de her analiste kod verir (4-8 rakam), **Görevler > Görev aç** ile metodu ve kişileri seçer.
3. Laboratuvar **İş panosu**nda **Ölçümü gir** der, değerleri yazar ya da cihaz dosyasını bırakır, kendi koduyla gönderir.
4. Admin **İncele** deyip alır ya da geri gönderir. Excel kaydedilince görev tamamlanır.

## Metotları eşitleme (admin)
- `tugce` ile girince bir kez sorulur: **Eşitle** denirse bu bilgisayardaki metotlar sunucuya gider, sunucudakiler buraya iner. Ayarlar > Sunucu'dan açılıp kapatılır.
- **Kaydet** dedikten birkaç saniye sonra kendiliğinden gider; Excel'i dışarıda değiştirip kaydetmek de sayılır. Kaydedilmemiş değişiklik gitmez.
- **Eşitle ve güncelle** sayfasında durum, son eşitleme zamanı ve **Şimdi eşitle** düğmesi vardır. Bir sorun olursa menüdeki yazı değişir (Eşitlenemedi, Karar bekliyor, Eşitleme bekliyor); nedeni sayfada yazar.
- Dosya Excel'de açıksa ya da ekranda kaydedilmemiş iş varsa gelen hali bekler, üzerine yazılmaz.
- İki bilgisayarda da değişen metotta hangisinin kalacağı sorulur. Seçilmeyen: `<kayıt klasörü>\<metot>\Yedek`.
- Aynı adlı metot iki bilgisayarda ayrı ayrı eklenmişse **İkisi de kalsın** da denebilir: buradaki "Bakır (2)" adını alır, sonra değiştirilebilir.
- Bir metot silinirse diğer bilgisayarlardan da kalkar; kayıt klasöründeki dosyalar durur.
- Kayıt klasörünün yeri, pencere boyutu gibi ayarlar ve cihaz dosyaları eşitlenmez. Laboratuvar hesabı metotlara erişemez.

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

## Sorun olursa

Beklenmeyen hatalar `C:\Users\<kullanıcı>\AppData\Roaming\EgetestMV\hata_gunlugu.txt` dosyasına yazılır.

## Ayarlar nerede saklanır?

`C:\Users\<kullanıcı>\AppData\Roaming\EgetestMV\`
Her metodun dosyaları `metotlar\<metot>\` altında durur.
Program klasörü silinip yeniden indirilse de metotlar ve ayarlar kaybolmaz.
