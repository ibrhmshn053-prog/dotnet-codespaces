Attribute VB_Name = "HYS_Hesaplama"
Option Explicit

Public Function GunSayisi(ByVal BaslangicTarihi As Variant, ByVal BitisTarihi As Variant) As Long
    If IsNull(BaslangicTarihi) Or IsNull(BitisTarihi) Then Exit Function
    If Not IsDate(BaslangicTarihi) Or Not IsDate(BitisTarihi) Then Exit Function
    If CDate(BitisTarihi) < CDate(BaslangicTarihi) Then
        Err.Raise vbObjectError + 513, "HYS_Hesaplama.GunSayisi", "Bitiş tarihi başlangıçtan önce olamaz."
    End If
    GunSayisi = DateDiff("d", CDate(BaslangicTarihi), CDate(BitisTarihi)) + 1
End Function

Public Function NetHarcirah(ByVal GunlukTutar As Currency, ByVal GunSayisi As Long, _
                            ByVal YolGideri As Currency, ByVal OtelUcreti As Currency, _
                            ByVal AvansKesintisi As Currency, ByVal DamgaVergisi As Currency) As Currency
    Dim araToplam As Currency
    If GunSayisi < 0 Then
        Err.Raise vbObjectError + 514, "HYS_Hesaplama.NetHarcirah", "Görev günü negatif olamaz."
    End If
    araToplam = (GunlukTutar * GunSayisi) + YolGideri + OtelUcreti
    NetHarcirah = araToplam - AvansKesintisi - DamgaVergisi
    If NetHarcirah < 0 Then NetHarcirah = 0
End Function
