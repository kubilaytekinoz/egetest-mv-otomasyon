# Egetest Metot Validasyon – Masaüstü uygulaması

## VS Code'dan çalıştırma

1. Terminalde bir kez: `pip install -r requirements.txt`
2. **F5**'e basın (ya da terminalde `python uygulama.py`).

## Exe oluşturma

`exe_olustur.bat` dosyasına çift tıklayın. Birkaç dakika sürer.
Sonuç: `dist\Egetest MV.exe`. Tek bir dosyadır; Python kurulu olmayan bilgisayarda da çalışır.

## İlk kullanım

1. Uygulamayı açın, **Ayarlar**'a gidin.
2. **Şablon dosyaları** bölümünde metot validasyon Excel'ini (ve varsa KK kartı ile Word'ü) **bir kez** yükleyin.
   Şifreli dosyalarda şifre sorulur; şifre bu bilgisayarda saklanır, bir daha sorulmaz.
3. **Kaydetme şekli**ni seçin:
   - *Çalışma dosyasının üzerine yaz*: kayıt klasöründe tek ve güncel bir dosya olur.
   - *Her kayıtta yeni kopya oluştur*: şablon temiz kalır, her kayıtta tarih-saatli yeni bir dosya oluşur.

## Günlük kullanım

Soldan ekranı seçin, beyaz hücrelere değerleri yazın (Enter ile alt satıra geçilir),
sağdaki sonuçları kontrol edin, **Kaydet**'e (Ctrl+S) basın.

## Ayarlar nerede saklanır?

`C:\Users\<kullanıcı>\AppData\Roaming\EgetestMV\`
Program klasörü silinip yeniden indirilse de ayarlar ve şablonlar kaybolmaz.
