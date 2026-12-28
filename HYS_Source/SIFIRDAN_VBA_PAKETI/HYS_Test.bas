Attribute VB_Name = "HYS_Test"
Option Explicit

Public Sub HYS_TumCekirdekTestleriCalistir()
    Dim gecen As Long
    Dim toplam As Long

    toplam = toplam + 1
    If GunTesti = True Then gecen = gecen + 1
    toplam = toplam + 1
    If HesaplamaTesti = True Then gecen = gecen + 1
    toplam = toplam + 1
    If IbanTesti = True Then gecen = gecen + 1
    toplam = toplam + 1
    If DortKisiTesti = True Then gecen = gecen + 1
    toplam = toplam + 1
    If MukerrerTesti = True Then gecen = gecen + 1

    MsgBox gecen & " / " & toplam & " çekirdek test geçti.", _
           IIf(gecen = toplam, vbInformation, vbExclamation), "HYS Test"
End Sub

Private Function GunTesti() As Boolean
    On Error GoTo Hata
    GunTesti = (HYS_Hesaplama.GunSayisi(#1/10/2026#, #1/12/2026#) = 3)
    Exit Function
Hata:
    GunTesti = False
End Function

Private Function HesaplamaTesti() As Boolean
    On Error GoTo Hata
    HesaplamaTesti = (HYS_Hesaplama.NetHarcirah(1000, 3, 500, 400, 500, 50) = 3350)
    Exit Function
Hata:
    HesaplamaTesti = False
End Function

Private Function IbanTesti() As Boolean
    IbanTesti = HYS_Cekirdek.IbanFormatKontrol("TR000000000000000000000000") _
        And Not HYS_Cekirdek.IbanFormatKontrol("XX000000000000")
End Function

Private Function DortKisiTesti() As Boolean
    On Error GoTo Hata
    DortKisiTesti = True
    If HYS_DortKisi.BeyanSutunu(1) <> "L" Then DortKisiTesti = False
    If HYS_DortKisi.BeyanSutunu(4) <> "O" Then DortKisiTesti = False
    Exit Function
Hata:
    DortKisiTesti = False
End Function

Private Function MukerrerTesti() As Boolean
    On Error GoTo Hata
    MukerrerTesti = True
    If HYS_Cekirdek.SicilNormalize(" 12-34 ") <> "1234" Then MukerrerTesti = False
    Exit Function
Hata:
    MukerrerTesti = False
End Function
