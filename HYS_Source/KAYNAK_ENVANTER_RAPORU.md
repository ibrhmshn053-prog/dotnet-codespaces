# HYS Kaynak Envanter Raporu

## Mevcut kaynaklar

`Orijinal dosyalar.zip` arşivinden çıkarılan 56 dosya aşağıdaki kaynakları içeriyor:

- 13 UserForm VB6/VBA kod metni
- 22 çalışma sayfasına ilişkin VBA modül/sınıf/modül çıkarımı
- 1 `vbaProject.bin` dosyası
- Harcırah, görev, bildirim, onay, takip, rayiç, otel, sicil ve mutemet işlemlerine ait kodlar

## ZIP içinde bulunmayan kritik dosyalar

Aşağıdaki dosyalar gerçek dönüşüm ve doğrulama için gereklidir:

- Orijinal `.xlsm` veya `.xls` çalışma kitabı
- Microsoft Access `.accdb` veya `.mdb` veritabanı
- Orijinal resmi Excel çıktı şablonları
- Orijinal PDF çıktı örnekleri veya şablonları
- Banka/saymanlık/rayiç veri tabloları

## ZIP içindeki sınırlamalar

- UserForm dosyaları `.txt` biçimindedir.
- `.frm/.frx` form tasarım dosyaları ve form denetim yerleşimleri tam olarak sağlanmamıştır.
- `vbaProject.bin` korunmuş olmasına rağmen Linux ortamında VBA derleme veya form tasarımı olarak doğrudan çalıştırılabilir değildir.
- ZIP, bir `.accdb/.mdb` veritabanı veya Excel/PDF şablon ikilisi içermemektedir.

## Belirlenen iş alanları

- Şehir içi ve şehir dışı işlemleri
- Dört personelin aynı ekranda yönetilmesi
- Harcırah hesapları
- Rayiç ve otel sınırları
- Banka mutabakatı
- Saymanlık teslim kayıtları
- Bildirim ve onay akışı
- Takip ve geçmiş kayıtları
- Hata, eksik veri ve mükerrer kayıt kontrolleri
- Resmî çıktı yazdırma

## Mevcut güvenlik ve bütünlük gözlemleri

- Kaynak kodda örnek ve yer tutucu kısımlar bulunduğu için eksiksiz iş kuralı olarak kullanılmamalıdır.
- Gerçek veri şeması elde edilmeden veri geçişi ve Access bağlantı katmanı üretilemez.
- Resmî çıktı yerleşimleri orijinaller olmadan birebir korunamaz.

## Sonraki adım

Orijinal Excel çalışma kitabı ve aşağıdaki dosyalardan en az biri çalışma alanına eklenmelidir:

1. `.accdb/.mdb`
2. Resmî Excel şablonları
3. Resmî PDF şablonları veya örnekleri

## Derin kaynak analizi

### Çalışma kitabı yapısı

- Çalışma kitabında 22 sayfa bulundu.
- Paket, VBA projesini `xl/vbaProject.bin` olarak içeriyor.
- VBA ilişkisi ve gömülü makro ikilisi mevcut; dosya adı `.xlsx` olsa da çalışma kitabı paketinde VBA içeriği korunuyor.
- Çalışma kitabında 22 XML çalışma sayfası, 22 çizim/şablon ilişkisine göre görev ve çıktı sayfaları ile 21 gömülü EMF görseli bulundu.
- Tanımlı yazdırma alanları yalnızca dört sayfa için bulunuyor:
  - `KLAVUZ`: `A1:B19`
  - `BEYAN`: `A19:O76`
  - `ONAY`: `A1:K59`
  - `HESAP`: `A1:AB4536`
- `HESAP!$M$1:$M$3294` için filtre veritabanı tanımı bulundu.

### Sayfa listesi

Çıkarılan çalışma kitabı paketinde belirlenen sayfalar:

- `KLAVUZ`
- `SİSTEM UYARILARI`
- `BEYAN`
- `BİLDİRİM1`
- `BİLDİRİM2`
- `BİLDİRİM3`
- `BİLDİRİM4`
- `ONAY`
- `TESLİM SENEDİ`
- `SAYMANLIK`
- `Rayicler`
- `HESAP`
- `TAKİP`
- `MUTEMETDİLEKÇESİ`
- `ŞEHİRİÇİ`
- `ŞEHİRBİL1`
- `ŞEHİRBİL2`
- `ŞEHİRBİL3`
- `ŞEHİRBİL4`
- `ŞEHİRİÇİONAY`
- `ŞEHİRİÇİTESLİMSENEDİ`
- `ŞEHİRİÇİSAYMANLIK`

### Formül ve çıktı yoğunluğu

- Çalışma kitabı XML'inde toplam sayfa formül yoğunluğu yüksek; özellikle resmi çıktı sayfalarında çok sayıda hücre birleşimi ve formül var.
- En yoğun hücre birleşimi kümeleri çıktı sayfalarında bulunuyor:
  - `BİLDİRİM1` grubu
  - `ONAY`
  - `TESLİM SENEDİ`
  - `SAYMANLIK`
  - `ŞEHİRİÇİ` ve şehir içi çıktı sayfaları
- `HESAP` sayfası dört personel ve rayiç/harcırah hesap verilerinin büyük bölümünü tutuyor gibi görünse de gerçek iş kuralları Excel formülleri ve VBA kodları birlikte çözülmeden tahmin edilmemelidir.

### VBA kaynak kapsamı

- 13 UserForm metni çıkarıldı.
- En kapsamlı form `frmHarcırah` 427 satır, `frmGorev` 371 satır ve `Sayfa1` modülü 4386 satırdır.
- `Sayfa1` içinde `Worksheet_Change` eventi, şehir içi/dışı kişi alanları, renklendirme, hesaplama tetikleme ve çıktı kısımları bulunuyor.
- `frmHarcırah`, `fmrGorev`, `frmKisiEkle1`, `frmTakip`, `frmRayic`, `frmOtelTablosu` ve giriş ekranı gerçek kullanıcı iş akışlarına ait ana modüllerdir.
- `frmHarcırah` içinde açıkça “kodlarınız aynen kalabilir” şeklinde yer tutucu açıklama vardır.
- `Sayfa1.txt` içinde renk ve hücre uyarılarını açmak için kullanıcıya “bu satırı ekleyin” şeklinde açık yer tutucu kod yorumları bulunuyor.
- `modTema`, `modUyari`, `Module3` ve buton sınıfları UI davranışını, kilitleme ve kapatma akışını sağlıyor.
- `clsRayic`, `clsSicil`, `clsModernSicil` ve `frmRayic` rayiç/personel giriş katmanının ayrıştırılması için yeniden kullanılabilir tasarım noktalarıdır.

### Tespit edilen iş akışları

- Dört personel üzerinden aynı beyanda bağımsız kayıt
- Şehir dışı beyandan bildirime, onaya, teslim senedine ve saymanlığa geçiş
- Şehir içi ayrı işlem ve onay sayfaları
- Mutemet dilekçesi, takip, rayiç ve otel yönetimi
- Personel veri sorgulama, kaydetme, güncelleme ve temizleme
- Resmî çıktı yazdırma ve e-posta/EBYS benzeri kopyalama adımları
- Kullanıcı giriş/şifre kontrolü
- Excel hücrelerinden hücre renklendirme, kayıt doğrulama ve dört personel kontrolü

### Geliştirme öncelikleri

1. Orijinal çalışma kitabından gerçek hücre ve formül eşlemesini çıkar.
2. VBA'daki şehir dışı/şehir içi hesaplama kurallarını test vektörleriyle doğrula.
3. Çıktı sayfalarında birleşim ve yazdırma alanlarını şablon olarak koru.
4. Personel, rayiç, beyanname ve takip için Access tablolarını gerçek çalışma alanı sahasıyla hizala.
5. `frmHarcırah` içindeki eksik/yer tutucu prosedürleri gerçek veri kaydıyla değiştir.
6. Word VBA yorumları veya Office COM bağımlılıklarını .NET çıktısına doğru çapraşık taşımadan ayrı servislerde uygula.
7. Windows/Office ortamında ham çalışma kitabı ile karşılaştırmalı hesaplama ve PDF testlerini çalıştır.

## Personel ve beyanname hücre eşlemesi

Kaynak VBA'dan çıkarılan dört kişi alanları `BEYAN` sayfasında `L`, `M`, `N`, `O` sütunlarına karşılık geliyor. Bu kolonlar kişi 1'den kişi 4'e doğru ilerliyor.

| Veri alanı | BEYAN hücresi (Kişi 1) | BEYAN hücresi (Kişi 2) | BEYAN hücresi (Kişi 3) | BEYAN hücresi (Kişi 4) |
|---|---:|---:|---:|---:|
| Sicil | `L21` | `M21` | `N21` | `O21` |
| Birlik/Birim | `L22` | `M22` | `N22` | `O22` |
| Rütbe | `L23` | `M23` | `N23` | `O23` |
| Ad | `L24` | `M24` | `N24` | `O24` |
| Soyad | `L25` | `M25` | `N25` | `O25` |
| T.C. kimlik | `L26` | `M26` | `N26` | `O26` |
| Hesap/IBAN | `L27` | `M27` | `N27` | `O27` |
| Derece | `L28` | `M28` | `N28` | `O28` |
| Ek gösterge | `L29` | `M29` | `N29` | `O29` |
| Gündelik | `L30` | `M30` | `N30` | `O30` |
| Detay alanları | `L32:L75` | `M32:M75` | `N32:N75` | `O32:O75` |
| Özel açıklama | `L75` | `M75` | `N75` | `O75` |

Notlar:

- Sicil sütunları başlangıçta ayrı yükleme dizisi ile okunuyor.
- Birim alanı `BEYAN` sayfasından, rütbe/ad/soyad/T.C./hesap/derece/ek gösterge alanları `HESAP` sayfasından sicile göre bulunuyor.
- `HESAP` anahtar alanı sicildir; personel bilgileri bu sicil üzerinden offset kolonlarla okunuyor.
- Detay alanları dört kişi için ayrı 44 satırlık hücre bloğu olarak tutuluyor.

## Bildirim ayrıştırması

`frmDetaySayfasi` modülünde her kişi ayrı `BİLDİRİM<n>` sayfasından okunuyor:

- Ad soyad: `B14`
- Ünvan: `B15`
- Kadro derecesi: `B16`
- Gündelik tutarı: `B18`
- Kurum/daire: `J16`
- Bütçe yılı: `J17`
- Güzergah gidiş/geliş: `B21/B22`
- Gün sayısı: `C21`
- Gidiş tarih/saat: `A21/K21`
- Geliş tarih/dönüş saat: `A22/L22`
- Bir günlük/gündelik toplam: `E21`
- Yol gideri gidiş/dönüş: `H21/H22`
- Satır genel toplam: `J21`
- Araç gidiş/dönüş: `F21/F22`
- Güzergah ve ücret çiftleri: `G24:G33` / `J24:J33`
- Otel: `J34`
- Alt toplam: `J36`
- Avans kesintisi: `J37`
- Tahakkuk eden: `J38`
- Damga vergisi: `J39`
- İtibari tutar: `J40`

Bu liste gerçek veri modelinde personel, görev, yolculuk, otel ve ödeme alt modellerine ayrılmalıdır. Bir hücre bloğunu tek belge metni olarak saklamak rapor, doğrulama ve takip açısından yetersizdir.

## TAKİP eşlemesi

`frmTakip` modülü `TAKİP` sayfasında `A:M` aralığını 13 alanlı liste olarak kullanıyor.

- Yeni kayıt, en uzun kullanılan kolon üzerinden bir sonraki satırı seçiyor.
- Form alanları tek bir `controlsList` koleksiyonu üzerinden A:M sütunlarına yazılıyor.
- Dış Excel dosyasından `SAYMANLIK` sayfasına açıp belirli satırlarda toplu aktarılıyor.
- Aktarımda firma/personel adı ve görev başlığı süzülüyor; `SAYMANLIK` kaynak sütunları `C:G` kullanılıyor.
- Mevcut uygulama kullanıcı rolü veya işlem geçmişi olmadan kayıt güncelliyor.

Bu nedenle web uygulamasında toplu aktarımın bekleme/önizleme/onay adımlarına ayrılması ve bütün güncelleme işlemlerinin `IslemGecmisi` ile tutulması gereklidir.

## Koddan çıkan doğrulama kuralları

- Bir beyanda en az biri seçili olmalı ve en fazla dört kişi desteklenmeli.
- `BEYAN.D14` ana beyanname varlığı veya kişisel kayıt kontrolü olarak kullanılıyor.
- `BEYAN.H1:H4` sütunları kişilerin mevcutluk veya geçerlilik durumunu gösteriyor.
- Kırmızı hücreler eksik/hatalı alan olarak form kontrolüne yansıtılıyor.
- Kişi bilgileri için sicil, birim, rütbe, ad, soyad, T.C. kimlik, hesap, derece, ek gösterge ve gündelik alanları ayrı kontrol ediliyor.
- Kayıt işlemleri Excel hesaplama ve ekran güncellemelerini geçici olarak kapatıyor; web sürümünde bunun yerine sunucu tarafı işlem ve bütünüyle parametreli sorgular kullanılmalıdır.

## Güvenlik ve bütünlük riskleri

- VBA katmanında çalışma sayfası koruma şifresi kaynak metinde maskeleme ile `*****` olarak geçiyor.
- UserForm kaynaklarında kullanıcı adı/parola akışı, ancak personel ve yönetici yetkilendirme için yetersiz veri modeli bırakmış olabilir.
- Takip güncellemesi ve rayiç kaydı için işlem geçmişi veya kullanıcı kimliği kaynakta görünmüyor.
- VBA'da `CreateObject("Excel.Application")`, hücre düzeyi yazmalar ve COM gibi Office bağımlılıkları .NET Web uygulamasına birebir taşınmamalı.
- Resmî çıktı biçimi için PDF/Excel şablon dosyaları henüz ayrı karşılaştırma örnekleriyle doğrulanmamış durumda.
