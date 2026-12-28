# HYS VBA Tam Paket Notu

## Gerçekten hazır olanlar

- UserForm açılış ve ana menü modülü
- Sicil, IBAN ve hata kontrolü
- Dört kişilik beyan kolon eşlemesi
- Şehir içi ve şehir dışı için ayrı dört personelli UserForm
- Personel ve beyan için Access kayıt modülü
- Access veritabanı tablo oluşturma modülü
- Banka, saymanlık, teslim senedi, takip ve arşiv işlem girişleri
- Rol bazlı yönetici yetki kontrolü
- Lacivert tema uygulama yardımcısı
- Windows Excel `.xlsm` kurulum betiği

## Access kayıt akışı

- Çalışma kitabı klasöründe `HYS.accdb` oluşturulur.
- `Personel`, `Beyan`, `BeyanPersonel`, `Rayic`, `Fabrika`, `Otel`, `Bildirim`, `Onay`, `BankaListe`, `Saymanlik`, `TeslimSenedi`, `Takip`, `Evrak`, `EvrakArsiv`, `OcrKuyruk`, `PersonelHarcirahGecmisi`, `IslemGecmisi`, `Kullanici`, `Rol`, `SistemAyar` ve `HataKaydi` tabloları oluşturulur.
- Tablolar tekrar oluşturma işleminde mevcut tablolar korunur.
- Dört sicil tek beyan kaydına bağlı dört ayrı `BeyanPersonel` kaydı olarak yazılır.

## Windows Excel kurulumunda yapılacaklar

```cmd
cscript HYS_Kurulum.vbs "C:\HYS\BANKA VE BANKA LİSTESİ.xlsm.xlsx"
```

Betik:

1. `.xlsm/.xlsm.xlsx` dosyasını açar.
2. `.bas` ve `.frm` dosyalarını VBA Project'e içe aktarır.
3. Access `HYS.accdb` dosyasını çalışma kitabı klasöründe oluşturur.
4. Çalışma kitabını kaydeder.

## Tam olarak eksik kalanlar

- Mevcut UserForm `.frm/.frx` dosyalarının Linux ortamında yeniden derlenmesi
- Gerçek `.accdb` dosyasının Linux'ta oluşturulması
- Resmî `.pdf/.xlsx` çıktılarının gerçek Office ortamında karşılaştırılması
- Mevcut UserForm tasarımlarının pixel ve satır eşlemelerinin Windows Excel'de doğrulanması
- OCR, gerçek belge yükleme ve malware tarama doğrulaması

Bu öğeler erişim, Office COM ve Microsoft Access ACE olmadan tamamlanmış olarak kabul edilmez.
