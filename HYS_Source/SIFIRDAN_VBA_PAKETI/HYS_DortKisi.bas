Attribute VB_Name = "HYS_DortKisi"
Option Explicit

Public Function BeyanSutunu(ByVal KisiNo As Long) As String
    Select Case KisiNo
        Case 1: BeyanSutunu = "L"
        Case 2: BeyanSutunu = "M"
        Case 3: BeyanSutunu = "N"
        Case 4: BeyanSutunu = "O"
        Case Else
            Err.Raise vbObjectError + 515, "HYS_DortKisi.BeyanSutunu", "Kişi numarası 1 ile 4 arasında olmalıdır."
    End Select
End Function

Public Sub DortKisiKontrolEt(ByVal BekleyenMesaj As Boolean)
    Dim ws As Worksheet
    Dim sayi As Long
    Dim i As Long
    Dim sutun As String
    Dim sicil As String

    Set ws = ThisWorkbook.Worksheets("BEYAN")
    sayi = 0

    For i = 1 To 4
        sutun = BeyanSutunu(i)
        sicil = SicilNormalize(ws.Range(sutun & "21").Value)
        If sicil <> "" Then
            sayi = sayi + 1
            If Len(sicil) < 3 Then
                ws.Range(sutun & "21").Interior.Color = RGB(255, 200, 200)
            Else
                ws.Range(sutun & "21").Interior.Color = RGB(255, 255, 255)
            End If
        End If
    Next i

    If sayi = 0 And BekleyenMesaj Then
        MsgBox "En az bir personel sicili girilmelidir.", vbExclamation, "HYS"
    End If
End Sub
