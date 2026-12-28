# HYS Sıfırdan VBA Paketi

Bu paket, mevcut Excel çalışma kitabına eklenebilecek import-edilebilir çekirdek VBA modüllerini ve yeni temel UserForm dosyalarını içerir.

## Dosyalar

- `HYS_AnaMenu.bas`: Ana menü giriş noktası.
- `HYS_Cekirdek.bas`: Sicil, IBAN, mükerrer kayıt ve hata kaydı yardımcıları.
- `HYS_Hesaplama.bas`: Gün sayısı ve net harcırah hesapları.
- `HYS_DortKisi.bas`: BEYAN sayfasındaki dört kişi kolonları için kontrol.
- `frmHysMenu.frm`: Yeni ana UserForm.
- `frmHysPersonel.frm`: Yeni personel formu iskeleti.

## Windows Excel kurulum

1. Orijinal `.xlsm` dosyasını Microsoft Excel'de açın.
2. `Alt+F11` ile VBA düzenleyicisini açın.
3. `Dosya > Dosyadan İçe Aktar` ile `.bas` dosyalarını içe aktarın.
4. `Dosya > Dosyadan İçe Aktar` ile `.frm` dosyalarını içe aktarın.
5. VBA Project'e güvenli makro imzası ekleyin.
6. Excel'i yeniden açıp `HYS_AnaMenu.HYS_MenuAc` prosedürünü çalıştırın.

## Sınırlamalar

- Bu paket mevcut UserForm tasarımlarını çalıştığı gibi yenilemez; Microsoft Excel'in Linux üzerinde VBA/Office COM altyapısı bulunmadığı için gerçek `.xlsm` dosyası otomatik olarak değiştirilemedi.
- `frmHysPersonel` veri tabanına kalıcı yazmaz; HESAP tablosu ve gerçek personel şeması elde edilince kayıt kodu bağlanmalıdır.
- Resmî çıktı yerleşimleri değiştirilmedi; kaynak Excel şablonları üzerinde karşılaştırmalı test yapılmadan tamamlanmış sayılmaz.
