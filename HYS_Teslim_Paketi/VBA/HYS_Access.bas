Attribute VB_Name = "HYS_Access"
Option Explicit

Public Const HYS_ACCESS_DOSYA As String = "HYS.accdb"

Public Function HYS_AccessYolu() As String
    HYS_AccessYolu = ThisWorkbook.Path & Application.PathSeparator & HYS_ACCESS_DOSYA
End Function

Public Function HYS_Baglanti() As Object
    Dim baglanti As Object
    Set baglanti = CreateObject("ADODB.Connection")
    baglanti.ConnectionTimeout = 20
    baglanti.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & HYS_AccessYolu & ";"
    Set HYS_Baglanti = baglanti
End Function

Private Function HYS_TabloVarMi(ByVal baglanti As Object, ByVal tabloAdi As String) As Boolean
    Dim tabloKayitlari As Object
    Set tabloKayitlari = baglanti.OpenSchema(20)
    tabloKayitlari.Find "TABLE_NAME='" & Replace(tabloAdi, "'", "''") & "'"
    HYS_TabloVarMi = Not tabloKayitlari.EOF
    tabloKayitlari.Close
End Function

Private Sub HYS_TabloOlustur(ByVal baglanti As Object, ByVal tabloAdi As String, ByVal tabloSql As String)
    If HYS_TabloVarMi(baglanti, tabloAdi) Then Exit Sub
    baglanti.Execute tabloSql
End Sub

Public Sub HYS_VeritabaniniOlustur()
    Dim dao As Object
    Dim db As Object
    Dim baglanti As Object
    On Error GoTo Hata
    If Len(Dir(HYS_AccessYolu)) = 0 Then
        Set dao = CreateObject("DAO.DBEngine.120")
        Set db = dao.CreateDatabase(HYS_AccessYolu, 64)
        db.Close
    End If

    Set baglanti = HYS_Baglanti()
    HYS_TabloOlustur baglanti, "Personel", "CREATE TABLE Personel (Sicil Text(30) PRIMARY KEY, Birlik Text(100), Rutbe Text(50), Ad Text(100), Soyad Text(100), TCKimlik Text(11), IBAN Text(34), Derece Text(20), EkGostergesi Currency, GunlukTutar Currency, Aktif YesNo)"
    HYS_TabloOlustur baglanti, "Beyan", "CREATE TABLE Beyan (Id AUTOINCREMENT PRIMARY KEY, BeyanNo Text(50) UNIQUE, BeyanTarihi DateTime, BeyanTuru Text(20), Durum Text(30), Olusturan Text(100), OlusturmaTarihi DateTime)"
    HYS_TabloOlustur baglanti, "BeyanPersonel", "CREATE TABLE BeyanPersonel (Id AUTOINCREMENT PRIMARY KEY, BeyanId Long, Sicil Text(30), BaslangicTarihi DateTime, BitisTarihi DateTime, GidisTarihi DateTime, DonusTarihi DateTime, GidisSaati Text(10), DonusSaati Text(10), GuzergahGidis Text(255), GuzergahDonus Text(255), YolGidis Currency, YolDonus Currency, Otel Currency, Avans Currency, Damga Currency, NetTutar Currency, OzelAciklama Memo)"
    HYS_TabloOlustur baglanti, "Rayic", "CREATE TABLE Rayic (Id AUTOINCREMENT PRIMARY KEY, Nereden Text(100), Nereye Text(100), GidisTutar Currency, DonusTutar Currency, GecerliTarih DateTime)"
    HYS_TabloOlustur baglanti, "Fabrika", "CREATE TABLE Fabrika (Id AUTOINCREMENT PRIMARY KEY, Kod Text(30) UNIQUE, Ad Text(100), Aktif YesNo)"
    HYS_TabloOlustur baglanti, "Gorev", "CREATE TABLE Gorev (Id AUTOINCREMENT PRIMARY KEY, BeyanId Long, GorevTipi Text(30), GorevYeri Text(255), Aciklama Memo)"
    HYS_TabloOlustur baglanti, "Otel", "CREATE TABLE Otel (Id AUTOINCREMENT PRIMARY KEY, BeyanPersonelId Long, OtelAdi Text(255), Fiyat Currency, GirisTarihi DateTime, CikisTarihi DateTime)"
    HYS_TabloOlustur baglanti, "Bildirim", "CREATE TABLE Bildirim (Id AUTOINCREMENT PRIMARY KEY, BeyanId Long, PersonelSicil Text(30), BildirimNo Text(50), Durum Text(30))"
    HYS_TabloOlustur baglanti, "Onay", "CREATE TABLE Onay (Id AUTOINCREMENT PRIMARY KEY, BeyanId Long, OnayTuru Text(30), Onaylayan Text(100), OnayTarihi DateTime, Durum Text(30))"
    HYS_TabloOlustur baglanti, "BankaListe", "CREATE TABLE BankaListe (Id AUTOINCREMENT PRIMARY KEY, BeyanId Long, PersonelSicil Text(30), IBAN Text(34), NetTutar Currency, Durum Text(30))"
    HYS_TabloOlustur baglanti, "Saymanlik", "CREATE TABLE Saymanlik (Id AUTOINCREMENT PRIMARY KEY, BeyanId Long, ListeNo Text(50), Durum Text(30))"
    HYS_TabloOlustur baglanti, "TeslimSenedi", "CREATE TABLE TeslimSenedi (Id AUTOINCREMENT PRIMARY KEY, BeyanId Long, TeslimTarihi DateTime, TeslimAlan Text(100), TeslimEden Text(100))"
    HYS_TabloOlustur baglanti, "Takip", "CREATE TABLE Takip (Id AUTOINCREMENT PRIMARY KEY, BeyanNo Text(50), BeyanTarihi DateTime, Fabrika Text(100), PersonelSicil Text(30), EvrakKontrolTarihi DateTime, EvrakKontrolYapan Text(100), AstsubayKontrolTarihi DateTime, OdemeEmriKesimTarihi DateTime, SaymanligaGonderimTarihi DateTime, OdemeYapildi YesNo, Aciklama Memo)"
    HYS_TabloOlustur baglanti, "Evrak", "CREATE TABLE Evrak (Id AUTOINCREMENT PRIMARY KEY, BeyanId Long, PersonelSicil Text(30), EvrakTuru Text(100), DosyaAdi Text(255), YuklemeTarihi DateTime, Surum Long)"
    HYS_TabloOlustur baglanti, "EvrakArsiv", "CREATE TABLE EvrakArsiv (Id AUTOINCREMENT PRIMARY KEY, EvrakId Long, Surum Long, ArsivTarihi DateTime, DosyaKonumu Text(255))"
    HYS_TabloOlustur baglanti, "OcrKuyruk", "CREATE TABLE OcrKuyruk (Id AUTOINCREMENT PRIMARY KEY, EvrakId Long, Durum Text(30), OcrMetni Memo, TahminiAlanlar Memo, KullaniciOnayi YesNo, HataMetni Memo)"
    HYS_TabloOlustur baglanti, "PersonelHarcirahGecmisi", "CREATE TABLE PersonelHarcirahGecmisi (Id AUTOINCREMENT PRIMARY KEY, PersonelSicil Text(30), BeyanId Long, Tarih DateTime, BrutTutar Currency, Kesinti Currency, NetTutar Currency)"
    HYS_TabloOlustur baglanti, "IslemGecmisi", "CREATE TABLE IslemGecmisi (Id AUTOINCREMENT PRIMARY KEY, TabloAdi Text(100), KayitId Text(50), IslemTuru Text(30), Kullanan Text(100), IslemTarihi DateTime, EskiDeger Memo, YeniDeger Memo)"
    HYS_TabloOlustur baglanti, "Kullanici", "CREATE TABLE Kullanici (KullaniciAdi Text(100) PRIMARY KEY, AdSoyad Text(150), Aktif YesNo, SonGirisTarihi DateTime)"
    HYS_TabloOlustur baglanti, "Rol", "CREATE TABLE Rol (Id AUTOINCREMENT PRIMARY KEY, RolAdi Text(50) UNIQUE)"
    HYS_TabloOlustur baglanti, "KullaniciRol", "CREATE TABLE KullaniciRol (KullaniciAdi Text(100), RolId Long)"
    HYS_TabloOlustur baglanti, "SistemAyar", "CREATE TABLE SistemAyar (Anahtar Text(100) PRIMARY KEY, Deger Memo, Guncelleyen Text(100), GuncellemeTarihi DateTime)"
    HYS_TabloOlustur baglanti, "HataKaydi", "CREATE TABLE HataKaydi (Id AUTOINCREMENT PRIMARY KEY, Kaynak Text(100), Mesaj Text(255), Detay Memo, OlusturmaTarihi DateTime)"

    baglanti.Close
    MsgBox "Access veritabanı hazırlandı:" & vbCrLf & HYS_AccessYolu, vbInformation, "HYS"
    Exit Sub
Hata:
    If Err.Number = -2147217900 Or Err.Description Like "*already exists*" Then
        MsgBox "Tablo zaten mevcut. Kurulum devam ettirildi.", vbInformation, "HYS"
    Else
        HataKaydi "HYS_Access.HYS_VeritabaniniOlustur", Err.Description
        MsgBox "Access veritabanı oluşturulamadı:" & vbCrLf & Err.Description, vbCritical, "HYS"
    End If
End Sub

Public Sub HYS_AccessBaglantisiniTestEt()
    Dim baglanti As Object
    On Error GoTo Hata
    Set baglanti = HYS_Baglanti()
    MsgBox "Access bağlantısı başarılı.", vbInformation, "HYS"
    baglanti.Close
    Exit Sub
Hata:
    MsgBox "Access bağlantısı başarısız:" & vbCrLf & Err.Description, vbCritical, "HYS"
End Sub
