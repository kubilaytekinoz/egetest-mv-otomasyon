# Geliştirme notları

Bu dosya, uygulamayı adım adım kurarken alınan kararları ve veri girilecek alanları tutar.
Hangi bilgisayarda çalışırsanız çalışın `git pull` ile güncel hali gelir.

## Kararlar

- Uygulama **masaüstü uygulaması (.exe)** olacak, kendi penceresi olacak.
- Ayrı bir veri giriş dosyası **olmayacak**; veriler doğrudan uygulamanın ekranından girilecek.
- Excel'ler aynen kalacak; uygulama **sadece veri girilen hücrelerin üstüne yazacak**, geri kalanını Excel formülleri hesaplayacak.
- Çıktı olarak **sadece gelen dosyalar** (M.V. Excel, kalite kontrol kartı, Word) güncellenecek; ek dosya üretilmeyecek.
- Şablon dosyaları **bir kez** Ayarlar'dan yüklenir; açılışta hiçbir şey sorulmaz.
- Kaydetme şekli Ayarlar'dan seçilir: **üzerine yaz** ya da **her kayıtta yeni kopya**.
- Personel sayısı değişirse (4, 5 kişi) Excel'e **yeni sütun eklenebilir** (sırası gelince ele alınacak).
- Her değişiklik GitHub'a gönderilecek; kodlarda anlaşılır Türkçe yorumlar olacak.

## Veri girilecek alanlar (sırayla eklenecek)

| # | Excel sayfası | Alan | Hücreler | Not |
|---|---|---|---|---|
| 1 | loq | Okunan değer (ppm) | D4 – D13 | 10 değer |

Yeni alan eklemek için `alanlar/KMVO70_AKM.json` içindeki `ekranlar` listesine bir bölüm eklenir.

## Klasör düzeni

- `uygulama.py`: başlangıç noktası (VS Code'da F5)
- `arayuz/`: pencereler (ana pencere, veri giriş ekranı, ayarlar, renkler)
- `cekirdek/`: ayarlar ve belge işleri (şablon yükleme, canlı hesap, kaydetme)
- `alanlar/`: hangi ekranda hangi hücrelere veri girileceği
- `motor/`: Excel/Word'e yazma ve formül hesaplama

## Sıradaki işler

- [ ] Diğer veri giriş alanları (kullanıcı sırayla söyleyecek)
- [ ] Personel sayısına göre Excel'e sütun ekleme
- [ ] Güncelleme düğmesi (exe için GitHub üzerinden yeni sürüm indirme)

## Hazır olan çekirdek (motor klasörü)

- `motor/xlsx_paket.py`: Excel'e hücre yazma (formüllere dokunmaz, grafik/şifre korunur)
- `motor/excel_hesap.py`: Excel formüllerini Excel olmadan hesaplama
- `motor/anova.py`: ANOVA tablolarının yeniden hesaplanması
- `motor/word_guncelle.py`: Word raporunda sayı, revizyon, personel ve grafik güncelleme
