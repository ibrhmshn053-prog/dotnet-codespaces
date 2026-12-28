Attribute VB_Name = "HYS_Arayuz"
Option Explicit

Public Sub HYS_TemaUygula(frm As Object)
    On Error Resume Next
    frm.BackColor = RGB(236, 240, 241)
    frm.ForeColor = RGB(44, 62, 80)
    Dim ctl As Control
    For Each ctl In frm.Controls
        Select Case TypeName(ctl)
            Case "CommandButton", "Label"
                If TypeName(ctl) = "CommandButton" Then
                    ctl.BackColor = RGB(44, 62, 80)
                    ctl.ForeColor = RGB(255, 255, 255)
                    ctl.Font.Name = "Segoe UI"
                    ctl.Font.Size = 10
                End If
            Case "TextBox", "ListBox", "ComboBox"
                ctl.BackColor = RGB(255, 255, 255)
                ctl.ForeColor = RGB(44, 62, 80)
        End Select
    Next ctl
End Sub

Public Sub HYS_AnaEkranAc()
    On Error GoTo Hata
    giriş.Show vbModal
    Exit Sub
Hata:
    MsgBox "Mevcut giriş UserForm'u yüklenemedi:" & vbCrLf & Err.Description, vbCritical, "HYS"
End Sub
