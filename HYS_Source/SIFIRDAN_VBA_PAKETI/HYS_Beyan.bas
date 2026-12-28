Attribute VB_Name = "HYS_Beyan"
Option Explicit

Public Sub HYS_BeyaniKaydet(ByVal BeyanNo As String, ByVal BeyanTuru As String)
    Dim baglanti As Object
    Dim komut As Object
    Dim beyanId As Variant
    Dim i As Long
    Dim sutun As String
    Dim ws As Worksheet
    Dim sicil As String
    Dim kayit As Long

    On Error GoTo Hata
    BeyanNo = HYS_Cekirdek.MetniTemizle(BeyanNo)
    If BeyanNo = "" Then
        MsgBox "Beyan numarası boş olamaz.", vbExclamation, "HYS": Exit Sub
    End If

    Set ws = ThisWorkbook.Worksheets("BEYAN")
    Set baglanti = HYS_Access.HYS_Baglanti()

    Set komut = CreateObject("ADODB.Command")
    Set komut.ActiveConnection = baglanti
    komut.CommandText = "INSERT INTO Beyan (BeyanNo, BeyanTarihi, BeyanTuru, Durum, Olusturan, OlusturmaTarihi) VALUES (?, ?, ?, ?, ?, ?)"
    komut.Parameters.Append komut.CreateParameter("", 202, 1, 50, BeyanNo)
    komut.Parameters.Append komut.CreateParameter("", 7, 1, , Now)
    komut.Parameters.Append komut.CreateParameter("", 202, 1, 20, BeyanTuru)
    komut.Parameters.Append komut.CreateParameter("", 202, 1, 30, "Taslak")
    komut.Parameters.Append komut.CreateParameter("", 202, 1, 100, HYS_Guvenlik.HYS_AktifKullanici)
    komut.Parameters.Append komut.CreateParameter("", 7, 1, , Now)
    komut.Execute

    Set komut = CreateObject("ADODB.Command")
    Set komut.ActiveConnection = baglanti
    komut.CommandText = "SELECT TOP 1 Id FROM Beyan WHERE BeyanNo=?"
    komut.Parameters.Append komut.CreateParameter("", 202, 1, 50, BeyanNo)
    beyanId = komut.Execute.Fields("Id").Value

    For i = 1 To 4
        sutun = HYS_DortKisi.BeyanSutunu(i)
        sicil = HYS_Cekirdek.SicilNormalize(ws.Range(sutun & "21").Value)
        If sicil <> "" Then
            Set komut = CreateObject("ADODB.Command")
            Set komut.ActiveConnection = baglanti
            komut.CommandText = "INSERT INTO BeyanPersonel (BeyanId, Sicil, OzelAciklama) VALUES (?, ?, ?)"
            komut.Parameters.Append komut.CreateParameter("", 3, 1, , beyanId)
            komut.Parameters.Append komut.CreateParameter("", 202, 1, 30, sicil)
            komut.Parameters.Append komut.CreateParameter("", 201, 1, , HYS_Cekirdek.MetniTemizle(ws.Range(sutun & "75").Value))
            komut.Execute
            kayit = kayit + 1
        End If
    Next i

    baglanti.Close
    If kayit = 0 Then
        MsgBox "En az bir sicil girilmelidir.", vbExclamation, "HYS": Exit Sub
    End If
    MsgBox kayit & " personel kaydı beyana bağlandı.", vbInformation, "HYS"
    Exit Sub
Hata:
    HataKaydi "HYS_Beyan.HYS_BeyaniKaydet", Err.Description
    MsgBox "Beyan kaydedilemedi:" & vbCrLf & Err.Description, vbCritical, "HYS"
End Sub

Public Sub HYS_BeyaniSicillerleKaydet(ByVal BeyanNo As String, ByVal BeyanTuru As String, ByVal Siciller As Variant)
    Dim baglanti As Object
    Dim komut As Object
    Dim beyanId As Variant
    Dim i As Long
    Dim sicil As String
    Dim kayit As Long

    On Error GoTo Hata
    BeyanNo = HYS_Cekirdek.MetniTemizle(BeyanNo)
    If BeyanNo = "" Then
        MsgBox "Beyan numarası boş olamaz.", vbExclamation, "HYS": Exit Sub
    End If
    If Not IsArray(Siciller) Then
        MsgBox "Personel listesi geçersiz.", vbExclamation, "HYS": Exit Sub
    End If

    Set baglanti = HYS_Access.HYS_Baglanti()

    Set komut = CreateObject("ADODB.Command")
    Set komut.ActiveConnection = baglanti
    komut.CommandText = "INSERT INTO Beyan (BeyanNo, BeyanTarihi, BeyanTuru, Durum, Olusturan, OlusturmaTarihi) VALUES (?, ?, ?, ?, ?, ?)"
    komut.Parameters.Append komut.CreateParameter("", 202, 1, 50, BeyanNo)
    komut.Parameters.Append komut.CreateParameter("", 7, 1, , Now)
    komut.Parameters.Append komut.CreateParameter("", 202, 1, 20, BeyanTuru)
    komut.Parameters.Append komut.CreateParameter("", 202, 1, 30, "Taslak")
    komut.Parameters.Append komut.CreateParameter("", 202, 1, 100, HYS_Guvenlik.HYS_AktifKullanici)
    komut.Parameters.Append komut.CreateParameter("", 7, 1, , Now)
    komut.Execute

    Set komut = CreateObject("ADODB.Command")
    Set komut.ActiveConnection = baglanti
    komut.CommandText = "SELECT TOP 1 Id FROM Beyan WHERE BeyanNo=?"
    komut.Parameters.Append komut.CreateParameter("", 202, 1, 50, BeyanNo)
    beyanId = komut.Execute.Fields("Id").Value

    For i = LBound(Siciller) To UBound(Siciller)
        sicil = HYS_Cekirdek.SicilNormalize(Siciller(i))
        If sicil <> "" Then
            Set komut = CreateObject("ADODB.Command")
            Set komut.ActiveConnection = baglanti
            komut.CommandText = "INSERT INTO BeyanPersonel (BeyanId, Sicil) VALUES (?, ?)"
            komut.Parameters.Append komut.CreateParameter("", 3, 1, , beyanId)
            komut.Parameters.Append komut.CreateParameter("", 202, 1, 30, sicil)
            komut.Execute
            kayit = kayit + 1
        End If
    Next i

    baglanti.Close
    If kayit = 0 Then
        MsgBox "En az bir sicil girilmelidir.", vbExclamation, "HYS": Exit Sub
    End If
    MsgBox kayit & " personel kaydı beyana bağlandı.", vbInformation, "HYS"
    Exit Sub
Hata:
    HataKaydi "HYS_Beyan.HYS_BeyaniSicillerleKaydet", Err.Description
    MsgBox "Beyan kaydedilemedi:" & vbCrLf & Err.Description, vbCritical, "HYS"
End Sub
