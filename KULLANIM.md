# Egetest Metot Validasyon – Masaüstü uygulaması

## VS Code'dan çalıştırma

1. Terminalde bir kez: `pip install -r requirements.txt`
2. **F5**'e basın (ya da terminalde `python uygulama.py`).

## Exe oluşturma

`exe_olustur.bat` dosyasına çift tıklayın. Birkaç dakika sürer.
Sonuç: `dist\Egetest MV.exe`. Tek bir dosyadır; Python kurulu olmayan bilgisayarda da çalışır.

## İlk kullanım

1. Sol alttaki **+ Yeni metot** ile metodu ekleyin (ör. "Florür (KMVÖ12)") ve kategorisini seçin
   (Atıksu, Emisyon, Su ya da yeni bir kategori yazın).
   AKM için "Hazır veri ekranları" listesinden KMVÖ70'i seçebilirsiniz.
2. Metodun sayfasında **Dosyalar** adımınden o metodun Excel'ini (varsa KK kartı ve Word'ünü) **bir kez** yükleyin.
   Şifreli dosyalarda şifre bir kez sorulur ve saklanır.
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

## Sorun olursa

Beklenmeyen hatalar `C:\Users\<kullanıcı>\AppData\Roaming\EgetestMV\hata_gunlugu.txt` dosyasına yazılır.

## Ayarlar nerede saklanır?

`C:\Users\<kullanıcı>\AppData\Roaming\EgetestMV\`
Her metodun dosyaları `metotlar\<metot>\` altında durur.
Program klasörü silinip yeniden indirilse de metotlar ve ayarlar kaybolmaz.
