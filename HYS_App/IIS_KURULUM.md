# IIS Kurulum

Bu Linux ortamında IIS/Windows Server doğrulaması yapılmadı. Aşağıdaki adımlar Windows Server üzerinde yapılmalıdır.

1. Windows Server üzerinde .NET 10 Hosting Bundle veya kurum standardı .NET Framework 4.8 ortamını yükleyin.
2. IIS Application Pool'u uygulamanın kullandığı runtime için No Managed Code/Integrated olarak seçin.
3. Microsoft Access Database Engine 64-bit sürücüsünü IIS uygulama mimarisiyle eşleşecek şekilde kurun.
4. Uygulama klasörüne IIS uygulama hesabının okuma/yazma yetkisi verin.
5. Access dosyasını uygulama dışındaki yedeklenebilir bir klasöre koyun.
6. `HYS_DATABASE` veya IIS ortam değişkeninde dosya konumunu ayarlayın.
7. Web sitesi HTTPS bağı ve kurum içi DNS kaydıyla yayınlayın.
8. Active Directory Windows Authentication kullanılıyorsa IIS'te Anonymous Authentication kapatılmalı ve Windows Authentication açılmalıdır.
9. Dosya yüklemeleri için ayrı klasör, dosya boyutu ve MIME türü kısıtlamaları uygulanmalıdır.
10. `.accdb` dosyası için scheduled backup, restore smoke test ve günlük bütünlük kontrolü eklenmelidir.
