# HYS Test Raporu

## Linux ortamında yapılan doğrulamalar

- Kaynak XLSM ZIP paketi okunabilir ve `xl/vbaProject.bin` içeriyor.
- 22 çalışma sayfası mevcut.
- VBA/UserForm kaynakları envanterde mevcut.
- Paket dosyaları ve ZIP bütünlüğü kontrol edildi.
- Web temel hesaplama testleri 3/3 geçti.
- Excel VBA dosyaları statik biçim kontrolünden geçti.

## Windows Excel'de zorunlu testler

1. Kurulum betiğinin VBA bileşenlerini içe aktarması.
2. Mevcut `giriş` UserForm'unun açılması.
3. `HYS_Test.HYS_TumCekirdekTestleriCalistir` çalıştırılması.
4. `HYS_Access.HYS_VeritabaniniOlustur` ile `.accdb` oluşturulması.
5. Access bağlantı testinin başarılı olması.
6. Dört kişilik beyan kaydının tek beyanda dört personel kaydı olarak doğrulanması.
7. Şehir içi ve şehir dışı formlarının açılması.
8. Rayiç, personel, takip, bildirim ve onay modüllerinin gerçek veriyle test edilmesi.
9. Orijinal Excel şablonlarının hücre, birleştirme, yazdırma alanı ve PDF çıktılarıyla karşılaştırılması.
10. `.xlsm` dosyasının makro imzası ve güvenlik ayarlarıyla açılması.

## Verilmeyen sonuçlar

Bu ortamda gerçek `.accdb`, Office COM, LibreOffice/Excel, PDF karşılaştırması ve VBA derleme testleri çalıştırılamaz.

## Fotoğraf kaynak analizi

Kullanıcının `Camera.zip` arşivinde 23 JPEG bulundu. Görseller Excel/VBA kullanıcı arayüzlerini, resmî belge çıktılarını ve mevcut veri tablolarını gösteriyor. Gerçek kişisel, kurum ve hesap verileri güvenlik nedeniyle GitHub deposuna eklenmedi.

### Tespit edilen ekranlar

- Ana lacivert/merkezi yönetim menüsü
- Şehir içi ve şehir dışı harcırah işlemleri
- Dört personelin yan yana yönetildiği harcırah beyan paneli
- Personel sorgulama ve kayıt/güncelleme paneli
- Rayiç yönetim paneli
- Harcırah takip formu ve kayıt listesi
- Mutemet dilekçesi personel bilgisi formu
- Resmî görev/harcırah belge çıktıları
- Yol yolculuk gideri ve şehir içi mesafe/konaklama tabloları
- Banka/saymanlık benzeri Excel veri listeleri

### Tespit edilen veri alanları

- Ünvan, birim, ad, soyad, sicil ve T.C. kimlik
- IBAN, derece, kademe ve ek gösterge
- Görev gidiş/dönüş tarihi ve saatleri
- Görev yapılan yer
- Gündelik/gün sayısı
- Yol gideri gidiş/dönüş
- Otel ücreti ve konaklama günleri
- Avans, damga vergisi ve net tutar
- Evrak kontrol, astsubay kontrol, ödeme emri kesimi ve saymanlığa gönderim
- Beyan/olur numarası, inceleme tarihi ve ödeme durumu

### Layout gözlemleri

- Ana ekran sabit koyu lacivert sol menü ve geniş çalışma alanı kullanıyor.
- Personel panelleri dört eşit sütun halinde yer alıyor.
- Resmî belgelerde imza, kurum adı, konu, adres, tarih ve doğrulama alanları korunmuş durumda.
- Banka ve saymanlık sayfalarında kolon sıraları, birleştirme ve imza alanları resmî çıktı düzenine ait.
- Takip ekranında kayıt listesi, filtre alanları, yeni kayıt, güncelleme ve yardımcı işlem butonları bulunuyor.

### Eksik ve blokajlı kaynaklar

- Fotoğraflar `.xlsm/.accdb/.pdf` yerine ekran çıktısı olduğundan birebir doğrudan import yapılamaz.
- Gerçek rayiç tabloları, resmî PDF şablonları ve yazdırma alanları hala ayrı kaynak dosya olarak gereklidir.
- Fotoğraftaki kişi ve hesap bilgileri gerçek veri olarak otomatik sisteme aktarılmamalıdır.
- OCR çalışması için güvenli belge örnekleri ve gerçek `.pdf/.jpg/.png` dosyaları kullanılmalıdır.
