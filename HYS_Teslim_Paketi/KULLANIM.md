# HYS Kullanım Kılavuzu

## Excel kurulumu

1. ZIP paketini Windows bilgisayarına çıkarın.
2. `Kurulum.bat` dosyasını çalıştırın.
3. VBA Project nesne modeline erişim için güvenlik izni verin.
4. Excel'i açıp Access Database Engine 12.0 sürücüsünün kurulu olduğunu doğrulayın.

## Açılış

- Mevcut çalışma kitabındaki `giriş` UserForm'u açılış ekranı olarak kullanılır.
- Yeni modül menüsü `HYS_AnaMenu.HYS_MenuAc` ile açılır.
- Şehir içi ve şehir dışı işlemleri ayrı UserForm’larda yürütülür.

## Access

- Access dosyası çalışma kitabı klasöründe `HYS.accdb` olarak oluşturulur.
- `HYS_Access.HYS_VeritabaniniOlustur` tablo oluşturma veya eksik tablo tamamlama işlemini yapar.
- `HYS_Access.HYS_AccessBaglantisiniTestEt` bağlantıyı test eder.

## Test

VBA Araçları/Immediate Window’da:

```vb
HYS_Test.HYS_TumCekirdekTestleriCalistir
```

## Yedekleme

PowerShell:

```powershell
.\Yedekleme.ps1 -SourceFolder "C:\HYS"
```
