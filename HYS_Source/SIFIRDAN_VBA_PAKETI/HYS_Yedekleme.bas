Attribute VB_Name = "HYS_Yedekleme"
Option Explicit

Public Sub HYS_AutomatikYedekle()
    Dim dosyaSistemi As Object
    Dim yedekKlasoru As String
    Dim dosyaAdi As String
    Dim kaynakWorkbook As String
    Dim kaynakAccess As String

    Set dosyaSistemi = CreateObject("Scripting.FileSystemObject")
    yedekKlasoru = ThisWorkbook.Path & Application.PathSeparator & "Yedekler"

    If Not dosyaSistemi.FolderExists(yedekKlasoru) Then
        dosyaSistemi.CreateFolder yedekKlasoru
    End If

    dosyaAdi = Format$(Now, "yyyymmdd-hhnnss")
    kaynakWorkbook = ThisWorkbook.FullName
    kaynakAccess = HYS_Access.HYS_AccessYolu

    On Error GoTo Hata
    dosyaSistemi.CopyFile kaynakWorkbook, yedekKlasoru & Application.PathSeparator & "HYS-" & dosyaAdi & ".xlsm", True
    If Len(Dir(kaynakAccess)) > 0 Then
        dosyaSistemi.CopyFile kaynakAccess, yedekKlasoru & Application.PathSeparator & "HYS-" & dosyaAdi & ".accdb", True
    End If
    MsgBox "Yedekleme tamamlandı:" & vbCrLf & yedekKlasoru, vbInformation, "HYS"
    Exit Sub
Hata:
    HataKaydi "HYS_Yedekleme.HYS_AutomatikYedekle", Err.Description
    MsgBox "Yedekleme yapılamadı:" & vbCrLf & Err.Description, vbCritical, "HYS"
End Sub
