# HYS Fotoğraf Analiz Raporu

## Kaynak

`Camera.zip`, 23 fotoğraf içeriyor. Fotoğraflar mevcut HYS Excel/VBA ekranlarını ve resmî belge örneklerini gösteriyor.

## Onaylanan ekranlar

1. Ana yönetim paneli
2. Şehir dışı dört personelli beyanname paneli
3. Şehir içi/yurt içi yolculuk paneli
4. Personel kayıt/güncelleme paneli
5. Rayiç yönetim paneli
6. Harcırah takip paneli
7. Mutemet dilekçesi paneli
8. Resmî görev bildirimi ve yolculuk belgesi
9. Takip ve ek belge görünümü

## Yeni veri eşlemesi

Takip fotoğrafları aşağıdaki alanları doğruluyor:

- Olur numarası
- Giriş tarihi
- Gidiş tarihi
- Dönüş tarihi
- Gün sayısı
- Gidilen yer
- Bütçe şube teslim tarihi
- Kontrol edilmesi
- Ödeme emri kesim tarihi
- Saymanlık/doner ser tesis durumu
- Açıklama
- İmzalama ve onay durumu

Dört personelli ekran aşağıdaki alanları doğruluyor:

- Sicil numarası
- Birlik/ünvan
- Rütbe
- Ad soyad
- T.C. kimlik numarası
- Hesap/IBAN
- Derece ve kademe
- Ek gösterge
- Gündelik
- Görev yeri
- Gidiş/dönüş tarih ve saatleri
- İstanbul varış tarihi/saatleri
- Yol gideri gidiş/dönüş
- Gidiş/dönüş araç durumu
- Otel günü ve otel ücreti
- Zaruri güzergahlar
- Avans ve kesinti

## Resmî belge gözlemleri

Fotoğraftaki belgelerde:

- Kurum başlığı
- Konu ve belge numarası
- Görev mak/ünvan alanları
- Gidiş/dönüş bilgileri
- Net ödeme/görev açıklaması
- Imza ve onay alanları
- QR/doğrulama kodu
- Kurum iletişim bilgileri

görünüyor. Bu alanlar orijinal belgenin bulunduğu Excel sayfasında kesin hücre eşlemesi yapılmadan Web/PDF şablonuna aktarılmamalıdır.

## Uygulama kararları

- Ana açılış formu mevcut `giriş` isimli UserForm olarak korunmalıdır.
- Koyu lacivert/limon-altın vurgusu mevcut HYS görsel kimliği korunmalıdır.
- Personel paneli 4 kartlı yan yana tasarım olarak uygulanmalıdır.
- Takip ekranı filtre, yeni kayıt, güncelleme ve toplu aktarma alanlarına sahip olmalıdır.
- Fotoğraf verilerinden gerçek personel kaydı otomatik oluşturulmamalıdır.
