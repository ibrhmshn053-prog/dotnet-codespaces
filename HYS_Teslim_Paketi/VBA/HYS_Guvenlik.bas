Attribute VB_Name = "HYS_Guvenlik"
Option Explicit

Public HYS_AktifKullanici As String
Public HYS_AktifRol As String

Public Function HYS_YetkiVar(ByVal GerekenRol As String) As Boolean
    HYS_YetkiVar = UCase$(Trim$(HYS_AktifRol)) = UCase$(Trim$(GerekenRol)) _
        Or UCase$(Trim$(HYS_AktifRol)) = "YONETICI"
End Function

Public Sub HYS_Giris(ByVal Kullanici As String, ByVal Rol As String)
    HYS_AktifKullanici = Trim$(Kullanici)
    HYS_AktifRol = UCase$(Trim$(Rol))
End Sub

Public Sub HYS_Cikis()
    HYS_AktifKullanici = ""
    HYS_AktifRol = ""
End Sub
