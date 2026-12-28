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
