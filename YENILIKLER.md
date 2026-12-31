# Yenilikler

Her sürümde en üste yeni bölüm eklenir. Program, güncelleme penceresinde bu maddeleri gösterir.

## 3.31.0
- Canlı Excel artık iki yönlü: Excel'de elle değiştirdiğiniz ya da yapıştırdığınız değer programa da geçiyor. Hücreden çıkınca (Enter) bir iki saniye içinde görünüyor; kaydetmek yine programdaki Kaydet ile.
- Üstüne yazılan formül, kopya hücre ve sayı yerine yazılan yazı alınmıyor; Excel'de eski haline dönüyor, nedeni programda ve Excel'in alt çubuğunda yazıyor.
- Satır, sütun ve kişi ekleme yine programdan yapılıyor.

## 3.30.0
- "Excel'de canlı göster" düğmesi: Excel yanda açılıyor, programa yazdığınız değer anında orada görünüyor ve formüller gözünüzün önünde hesaplanıyor. Adım değiştirince Excel de o sayfaya geçiyor.
- Açılan dosya bakmak için geçici bir kopya; kayıt klasöründeki Excel kilitlenmiyor, Kaydet çalışmaya devam ediyor. Oraya elle yazılan programa geçmiyor.
- Bilgisayarda Excel kurulu olmalı.

## 3.29.0
- Yeni Excel'ler tanınıyor: alüminyum ve nitrat azotu Excel'i seçilince program tabloları kendisi buluyor, "şunları buldum" diye gösteriyor; onaylayınca adımlar açılıyor.
- Aynı pencerede formül kontrolü var: şüpheli yerler, önerilen düzeltme ve sonucun nasıl değişeceği. İşaretlenmeyen hiçbir formül değişmiyor; seçilen Excel'e hiç dokunulmuyor.
- Birden çok numune türü: her tür için ayrı geri kazanım ve örnekleme adımı, hepsinin belirsizliği tek ekranda. Yan yana duran geri kazanım tablolarına kişi eklenince öteki tablo yerinden oynamıyor.
- Geri kazanım yüzdesi elle yazılmış Excel'lerde, okuması değişen satıra formül konuyor.
- Tanınan metotlarda Word raporu adımı henüz yok.

## 3.28.0
- Metotlar yaklaşık iki kat hızlı açılıyor ve kaydediliyor; program açılırken gereksiz yere metot yüklenmiyor.
- Exe küçüldü, daha çabuk açılıyor ve güncelleme daha çabuk iniyor.
- Aynı adlı iki ayrı metot eşitlenirken "İkisi de kalsın" denebiliyor; buradaki "Bakır (2)" gibi bir ad alıyor.

## 3.27.0
- Sol menüde "Eşitle ve güncelle" sayfası: "Şimdi eşitle" ve "Güncellemeye bak" düğmeleri, son eşitleme zamanı ve her metodun sunucuda olup olmadığı bir arada.
- Güncelleme bölümü Ayarlar'dan bu sayfaya taşındı.

## 3.26.0
- Metotlar sunucu üzerinden eşitleniyor: admin hangi bilgisayardan girerse girsin kaldığı yerden devam ediyor. Excel'ler, kalite kontrol kartları, Word raporları ve personel listesi birlikte gidip geliyor.
- İnternet yokken program aynen çalışıyor, bağlanınca kendisi gönderiyor. Durum sol menünün altında yazıyor.
- Aynı metot iki bilgisayarda da değişmişse hangisinin kalacağı soruluyor; seçilmeyen hali kayıt klasöründe "Yedek" içinde duruyor.
- Sunucunun bir kez güncellenmesi gerekiyor: sunucuda "sudo egetest-mv kur". Bağlantı kodu ve görevler aynı kalıyor.

## 3.25.0
- Program giriş ekranıyla açılıyor: admin (tugce) ve laboratuvar (lab). Görevler kendi sunucunuz üzerinden gidiyor. Sunucu kurulana kadar "Sunucusuz devam et" ile eskisi gibi çalışır.
- Admin, LOQ için kişilere görev açıyor. Laboratuvarda "İş panosu" kime ne iş düştüğünü gösteriyor.
- Analist ölçümleri elle yazıyor ya da cihaz dosyasından alıyor, kendi koduyla gönderiyor. Gönderilen değişmiyor.
- Admin gelenleri inceleyip Excel'e alıyor ya da nedenini yazıp geri gönderiyor. Excel kaydedilince iş tamamlanıyor.
- Sunucuya sadece değerler gidiyor; Excel, Word ve cihaz dosyaları bilgisayarda kalıyor.

## 3.24.0
- OneDrive ile ortak çalışma (görevler, giriş ekranı) kaldırıldı; program 3.21.0'daki gibi tek başına çalışıyor. Metotlar ve kayıtlar aynen duruyor.

## 3.21.0
- Hacim ve cihaz belirsizliğinde cihaz adları değiştirilebiliyor (ör. "Kalibrasyon (1 mL pipet)").
- TA1 ve TÜ'ye "Derişimleri değiştir" düğmesi geldi; önceden sadece üç nokta menüsündeydi.
- Derişim değişince Word raporundaki cümleler, çalışma aralığı ve kalite kontrol kartındaki gerçek değer de değişiyor.

## 3.20.0
- Word raporu: CRM markası ve lot numarası programdan giriliyor, raporda geçtiği her yere yazılıyor.
- Revizyon nedeni hazır geliyor: son revizyondan bu yana kimin eklenip çıktığını program buluyor. Var olan revizyonun açıklaması da programdan düzeltilebiliyor.
- Bakır geri kazanım cümlesindeki kişiler ve numune no'lar Excel'e göre yazılıyor, çıkarılan kişi cümleden de çıkıyor.
- Geri kazanımda numune no'su yazılmamış kişi varsa program uyarıyor.
- Programın yazdığı yerlerdeki mavi boya kalkıyor.

## 3.19.0
- LOQ ölçümleri cihazdan alınınca ya da kişi seçilince tarihe göre diziliyor. Elle girilenler için "Tarihe göre sırala" düğmesi eklendi.
- LOQ'da bütün tarihler değiştirilebiliyor. Excel'de üst satıra formülle bağlı olanlar önceden kilitliydi.
- Bağlı bir satıra farklı tarih yazılırsa Excel'de o hücreye formül yerine tarihin kendisi yazılıyor; hangi hücreler olduğu tablonun altında gösteriliyor.

## 3.18.1
- Cihaz dosyasında "ppm" yerine "pp" yazılmış okumalar da alınıyor; önceden atlanıyordu.
- TA1 ve TÜ'de derişimi anlaşılamayan okuma artık atlanmıyor, hangi derişim olduğu soruluyor.
- TÜ dosyaları tarihe göre sıralanıyor; numune adındaki gün numarası yanlış yazılmış olsa da karışmıyor.

## 3.18.0
- Bakır geri kazanıma da "Cihazdan al" geldi. Okunan değer Concentration sütunundan alınıyor.
- Sample name pencerede görünüyor, boşsa elle yazılıyor. Adında "1 ppm" geçiyorsa spiked teorik 1 oluyor.
- Numune no ve numune sonucu aynı pencerede giriliyor, geri kazanım % yazmadan önce görülüyor.

## 3.17.0
- LOQ'ya "Kişiler" düğmesi geldi: bir kişinin ölçümleri ad soyadla seçilip çıkarılıyor, sonra geri eklenebiliyor. Cihazdan alırken de eski kişiler işaretlenip seçiliyor.
- LOQ'da tabloya sığmayan ve çıkarılan ölçümler silinmiyor, bu bilgisayarda saklanıyor.
- Bakır TÜ: seçilen bütün dosyalardaki bütün okumalar alınıyor. Bir günde iki okuma varsa aynı tarihle iki satır oluyor; satırlar yetmezse ne yapılacağı soruluyor.
- Bakır geri kazanım: spiked teorik ve numune değerleri okunan değerlerin yanında, satır satır görülüp değiştirilebiliyor. İlk satıra yazılan hepsine geçiyor.

## 3.16.0
- Bakırın LOQ, TA1 ve TÜ adımlarına "Cihazdan al" düğmesi geldi: cihazın .csv dosyası seçiliyor, değerler ve tarih okunuyor, yazmadan önce gösteriliyor. Elle giriş aynen duruyor.
- LOQ'da ekrandaki eski ölçümlerle dosyadakiler birlikte alınıp rastgele dağıtılıyor, herkesten en az bir ölçüm kalıyor.
- TÜ'de günde birden çok okuma varsa hangisinin yazılacağı soruluyor.
- LOQ teyit seçimi de elverdiğince herkesten en az bir ölçüm alıyor.

## 3.15.1
- Bakır TA1'e analist eklenince eski kişinin kalın-italik ölçüm işareti yeni kişiye geçmiyor.
- ANOVA özetinde analist eklenince ortada kalan kalın çizgi artık en altta.
- Geri kazanımda Excel'den yapıştırılan numune no'daki tırnak ve kısaltma kendiliğinden temizleniyor.
- Eski sürümle kaydedilmiş kalite kontrol kartının yazdırma alanı ilk Kaydet'te düzeliyor.

## 3.15.0
- Havuz suyu bakıra Word raporu geldi: tablolar gerçek Word tablosu, grafikler Word grafiği; metindeki LOQ, RSDPOOL ve operatör sayıları Excel'den yazılıyor.
- Yeni revizyon, işaretler, çalışmaya katılanlar ve içindekiler AKM'deki gibi otomatik.
- Kalite kontrol kartında yazdırma alanı son değere kadar uzuyor; grafikteki 21. noktanın elle konmuş farklı işareti kalktı.

## 3.14.0
- Havuz suyu bakıra kalite kontrol kartı geldi: ilk değerler TÜ'nün 1 mg/L ölçümlerinden kendiliğinden yazılıyor, sonraki gözlemler buradan ekleniyor.
- Karttaki birleşik personel hücreleri kişi ve gün sayısına göre ayarlanıyor.

## 3.13.0
- Bakır Excel'i baştan sona denetlendi; programın kopyasında üç yazım hatası düzeltildi: TA1 Grubb High uygunluğu, hacimde atlanan cihaz satırı, kalibrasyonda x(ci). Sonuçlar değişmedi.
- TA1'de sürüklenince 3,02, 4,02 diye giden Grubbs tablo değeri satırı düzeldi.

## 3.12.0
- Havuz suyu bakıra TÜ adımı geldi: analist, gün ve ölçümler; TÜ-ANOVA ve HAM VERİLER kendiliğinden doluyor.
- TÜ'de ORT, SD, Min ve Max artık girilen son ölçüm satırında bitiyor; analist ya da gün sayısı değişince aralık da değişiyor.
- TÜ'de elle yazılmış Toplam(RSD2X(n-1)) yerine toplama formülü geldi. Düzeltmeler programın kopyasında yapılır, asıl Excel değişmez.

## 3.11.0
- Havuz suyu bakırda yeni adımlar: geri kazanım, hacim ve cihaz, referans, kalibrasyon, örnekleme ve toplam belirsizlik.
- Bakırda geri kazanım kişiye göre giriliyor: her analistin tarihi, numune no'su, numune sonucu ve okumaları ayrı.
- Kalibrasyonda konsantrasyon ve absorbans girince doğru ve belirsizlik anında görünüyor.

## 3.10.0
- Havuz suyu bakır (MVÖ39-01) Excel'i artık açılıyor. İlk adımda LOQ, LOQ doğrulaması ve TA1 (TA-ANOVA ve HAM VERİLER ile birlikte) var; diğer sayfalar olduğu gibi kalıyor.
- Excel'de formülle bağlı olan giriş hücrelerine dokunulmuyor; LOQ teyit seçimi de bu formüllere uyuyor.
- TA1'de sınırı aşan değer, Excel yanlışlıkla UYGUN yazsa bile kırmızı görünüyor.

## 3.9.0
- Ortak Excel kalktı: her metot kendi Excel'i, kartı ve Word'üyle açılıyor. Dosyalar "Yeni metot" penceresinde seçiliyor.
- Yeni metotta Excel'deki ölçümler kalabiliyor ya da analistlerle birlikte boşaltılabiliyor.
- Program Excel'in düzenini tanıyor; tanımadığı bir Excel'i yanlış hücrelere yazmamak için almıyor ve hangi sayfaların farklı olduğunu söylüyor.

## 3.8.2
- Analistin yanındaki ⋯ menüsüne "Yerine başkasını yaz" geldi: TA1, TÜ ve Geri kazanım'da birlikte değişir, ölçümler isterseniz kalır isterseniz boşalır.

## 3.8.1
- Yeni metotlarda ST, MA, RA hazır gelmiyor; sadece sizin eklediğiniz analistler görünüyor.
- Eklediğiniz analist, ölçüm girilmemiş TA1, TÜ ve Geri kazanım adımlarına birlikte geliyor.
- Yanlış eklenen, ölçümü olmayan analist çıkarılabiliyor; analistler tamamlanmadan da kaydedilebiliyor.

## 3.8.0
- Word raporu: tablolar, grafikler ve metindeki sayılar Excel'den kendiliğinden yazılıyor; tablolar artık resim değil, gerçek Word tablosu.
- Yeni revizyon satırı, sayfa üstündeki revizyon no ve tarih, çalışmaya katılanlar ve değişiklik işaretleri raporda otomatik.
- İçindekiler'deki sayfa numaralarını Word kendisi sayıyor.
- TA1'de analistin analiz tarihi kendi sütununda kalıyor (analist eklenince başkasının üstüne kayıyordu) ve ekrandan değiştirilebiliyor.

## 3.7.0
- Kalite kontrol kartı ekranı: ilk değerler TÜ'den personel ve tarihiyle gelir, sonraki gözlemler buradan girilir, grafik ve limit denetimi ekranda.
- Kalite kontrol kartı da bir kez yükleniyor, bütün metotlar onu kullanıyor.
- Sol menüde metoda tıklayınca adımları açılıp kapanıyor.

## 3.6.1
- Güncelle düğmesinin simgesi yenilendi.

## 3.6.0
- Program yeni sürümü kendisi buluyor ve tek düğmeyle güncelleniyor.

## 3.5.0
- Metot validasyon Excel'i bir kez yükleniyor, bütün metotlar onu kullanıyor.
- Analist sayısı 2'nin altına inmiyor.
