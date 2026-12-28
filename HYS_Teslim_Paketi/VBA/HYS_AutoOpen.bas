Attribute VB_Name = "HYS_AutoOpen"
Option Explicit

Public Sub Auto_Open()
    On Error Resume Next
    HYS_Access.HYS_VeritabaniniOlustur
End Sub
