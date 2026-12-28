Attribute VB_Name = "HYS_Cekirdek"
Option Explicit

Public Function MetniTemizle(ByVal Deger As Variant) As String
    If IsError(Deger) Or IsNull(Deger) Then
        MetniTemizle = ""
    Else
        MetniTemizle = Trim$(CStr(Deger))
    End If
End Function

Public Function SicilNormalize(ByVal Sicil As Variant) As String
    Dim sonuc As String
    sonuc = MetniTemizle(Sicil)
    If sonuc = "" Then Exit Function
    sonuc = Replace(Replace(Replace(Replace(sonuc, " ", ""), ".", ""), "-", ""), vbTab, "")
    SicilNormalize = sonuc
End Function

Public Function IbanNormalize(ByVal Iban As Variant) As String
    IbanNormalize = Replace(MetniTemizle(Iban), " ", "")
End Function

Public Function IbanFormatKontrol(ByVal Iban As Variant) As Boolean
    Dim temiz As String
    temiz = UCase$(IbanNormalize(Iban))
    IbanFormatKontrol = False
    If Len(temiz) < 26 Then Exit Function
    If Left$(temiz, 2) <> "TR" Then Exit Function
    If Not MetinRakamMi(Mid$(temiz, 3)) Then Exit Function
    IbanFormatKontrol = True
End Function

Public Function MetinRakamMi(ByVal Deger As String) As Boolean
    Dim i As Long
    If Deger = "" Then Exit Function
    For i = 1 To Len(Deger)
        If Mid$(Deger, i, 1) < "0" Or Mid$(Deger, i, 1) > "9" Then Exit Function
    Next i
    MetinRakamMi = True
End Function

Public Function KayıtMukerrerMi(ByVal SayfaAdi As String, ByVal Kolon As String, ByVal Aranan As String) As Boolean
    Dim ws As Worksheet
    On Error GoTo Hata
    Set ws = ThisWorkbook.Worksheets(SayfaAdi)
    KayıtMukerrerMi = Application.WorksheetFunction.CountIf(ws.Columns(Kolon), Aranan) > 0
    Exit Function
Hata:
    KayıtMukerrerMi = False
End Function

Public Sub HataKaydi(ByVal Kaynak As String, ByVal Mesaj As String)
    If ThisWorkbook.Worksheets("SİSTEM UYARILARI").Range("A2").Value = "" Then
        ThisWorkbook.Worksheets("SİSTEM UYARILARI").Range("A2").Value = Now
        ThisWorkbook.Worksheets("SİSTEM UYARILARI").Range("B2").Value = Kaynak
        ThisWorkbook.Worksheets("SİSTEM UYARILARI").Range("C2").Value = Mesaj
    Else
        ThisWorkbook.Worksheets("SİSTEM UYARILARI").Cells(Rows.Count, "A").End(xlUp).Offset(1, 0).Resize(1, 3).Value = _
            Array(Now, Kaynak, Mesaj)
    End If
End Sub
