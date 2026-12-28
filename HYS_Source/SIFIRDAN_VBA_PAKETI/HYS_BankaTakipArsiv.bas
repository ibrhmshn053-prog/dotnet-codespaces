Attribute VB_Name = "HYS_BankaTakipArsiv"
Option Explicit

Public Sub HYS_BankaListesiOlustur(ByVal BeyanId As Long)
    If Not HYS_Guvenlik.HYS_YetkiVar("YONETICI") Then
        MsgBox "Bu işlemi yapmak için yetkiniz yok.", vbExclamation, "HYS": Exit Sub
    End If
    MsgBox "Banka listesi mevcut BEYAN ve HESAP verilerinden üretilecek." & vbCrLf & _
           "Kaynaklara IBAN sütunu eşlenmeden şablon kesin olarak kabul edilmez.", vbInformation, "HYS"
End Sub

Public Sub HYS_SaymanlikOlustur(ByVal BeyanId As Long)
    MsgBox "Saymanlık çıktısı mevcut SAYMANLIK sayfa şablonundan üretilecek.", vbInformation, "HYS"
End Sub

Public Sub HYS_TeslimSenediOlustur(ByVal BeyanId As Long)
    MsgBox "Teslim senedi mevcut TESLİM SENEDİ sayfa şablonundan üretilecek.", vbInformation, "HYS"
End Sub

Public Sub HYS_TakipKaydet(ByVal BeyanNo As String, ByVal PersonelSicil As String)
    Dim baglanti As Object
    Dim komut As Object
    On Error GoTo Hata
    Set baglanti = HYS_Access.HYS_Baglanti()
    Set komut = CreateObject("ADODB.Command")
    Set komut.ActiveConnection = baglanti
    komut.CommandText = "INSERT INTO Takip (BeyanNo, BeyanTarihi, PersonelSicil) VALUES (?, ?, ?)"
    komut.Parameters.Append komut.CreateParameter("", 202, 1, 50, BeyanNo)
    komut.Parameters.Append komut.CreateParameter("", 7, 1, , Now)
    komut.Parameters.Append komut.CreateParameter("", 202, 1, 30, PersonelSicil)
    komut.Execute
    baglanti.Close
    MsgBox "Takip kaydı oluşturuldu.", vbInformation, "HYS"
    Exit Sub
Hata:
    MsgBox "Takip kaydı oluşturulamadı:" & vbCrLf & Err.Description, vbCritical, "HYS"
End Sub

Public Sub HYS_ArsivKaydet(ByVal BeyanId As Long, ByVal DosyaYolu As String)
    If Len(Dir(DosyaYolu)) = 0 Then
        MsgBox "Dosya bulunamadı.", vbExclamation, "HYS": Exit Sub
    End If
    MsgBox "Arşiv kayıt altyapısı hazır; dosyanın Access OLE alanına veya güvenli klasöre kaydı Windows testinde bağlanmalıdır.", vbInformation, "HYS"
End Sub
