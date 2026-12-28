# HYS - Harcırah Yönetim Sistemi

Bu paket, `HYS_Source` altında bulunan Excel/VBA kaynaklarının çalışan bir web uygulamasına dönüştürülmesi için çekirdek modülleri içerir.

## Durum

Çalışanlar:

- VB.NET hesaplama motoru
- Şehir dışı ve şehir içi beyan türü ayrımı
- Dört personel üzerinden beyan API'si
- Personel başına gündelik, yol, otel, kesinti ve net hesaplama
- SQLite kalıcı test veritabanı
- Beyan listesi ve kayıt API'leri
- .NET Framework 4.8/IIS için dağıtım ve Access için şema iskeleti
- Birleşik HYS kaynağı ve envanter raporu

Windows/Office testleri tamamlanana kadar kesin olarak açıklanmayanlar:

- Resmî Excel/PDF şablonlarının otomatik doldurulması
- Microsoft Access `.accdb` canlı bağlantısı
- OCR motoru
- Active Directory kimlik entegrasyonu
- 30+ eşzamanlı kullanıcı yük testi
- IIS üretim yayımlaması

Bu nedenle yukarıdaki öğeler tamamlandı veya çalışıyor olarak bildirilmez.

## Çalıştırma

Geliştirme ortamı:

```bash
dotnet restore HYS_App/HYS.slnx
dotnet build HYS_App/HYS.slnx
dotnet test HYS_App/HYS.slnx --no-build
dotnet run --project HYS_App/HYS.Web/HYS.Web.csproj --urls http://127.0.0.1:5080
```

Ana ekran: `http://127.0.0.1:5080`

## Veritabanı

Linux doğrulama ortamı `HYS_App/HYS.Web/hys.db` altında SQLite dosyası kullanır. Kullanılacak dosya yolu:

```bash
HYS_DATABASE=/tam/yol/hys.db dotnet run --project HYS_App/HYS.Web/HYS.Web.csproj
```

Windows Access şema taslağı: `HYS_App/Database/HYS_Access.sql`

## API

- `POST /api/beyan`: Beyan kaydeder ve kişisel hesaplamaları döndürür.
- `GET /api/beyan`: Kayıtlı beyannamelere ait özetleri döndürür.
