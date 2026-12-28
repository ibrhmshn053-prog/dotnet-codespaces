# HYS Excel Teslim Paketi

Bu paket Windows Microsoft Excel ile kurulmak üzere hazırlanmıştır.

## İçerik

- `HYS.xlsm`: Orijinal Excel/VBA çalışma kitabının makro çalıştırabilen kopyası
- `VBA/`: İçeri aktarılacak `.bas` ve `.frm` dosyaları
- `Kurulum.bat`: VBA kurulumunu başlatır
- `HYS_Kurulum.vbs`: VBA bileşenlerini orijinal çalışma kitabına aktarır

## Kurulum

1. Paketi Windows bilgisayara çıkarın.
2. Microsoft Access Database Engine 12.0 veya daha yeni sürümün kurulu olduğundan emin olun.
3. `Kurulum.bat` dosyasına çift tıklayın.
4. VBA Project'e güvenin sorulursa Güven'i seçin veya VBA Project nesne modeline erişime izin verin.
5. `HYS.xlsm` dosyasını açın.

Kurulum betiği `.bas` ve `.frm` dosyalarını çalışma kitabının VBA Project'ine aktarır; `HYS.accdb` dosyasını çalışma kitabı klasöründe oluşturur.

## Sınırlama

Bu Linux ortamında Microsoft Office VBA derleyicisi ve Access ACE sürücüsü bulunmadığı için Excel/VBA binary dosyası otomatik olarak değiştirilmedi. Windows Excel üzerinde kurulum test edilmeden paket tamamlanmış kabul edilmemelidir.

## Dahil edilen modüller

- Çekirdek sicil/IBAN/hata kontrolleri
- Hesaplama motoru
- Dört kişi beyannamesi
- Şehir içi ve şehir dışı UserForm’ları
- Access tablo oluşturma ve beyan kaydı
- Access yedekleme modülü
- Çekirdek test modülü

OCR, banka mutabakatı ve resmî PDF/Excel layout doğrulaması bu pakette otomatik tamamlanmış kabul edilmez.
