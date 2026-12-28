VERSION 5.00
Begin VB.UserForm frmHysSehirIci
   Caption         =   "Şehir İçi Harcırah Beyanı"
   ClientHeight    =   7200
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   12800
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtBeyanNo
      Height          =   360
      Left            =   1800
      Top             =   240
      Width           =   2400
   End
End
Attribute VB_Name = "frmHysSehirIci"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub UserForm_Initialize()
    HYS_Arayuz.HYS_TemaUygula Me
    Me.Width = 12800
    Me.Height = 7200
    Dim i As Long
    Dim leftPos As Long
    leftPos = 180
    For i = 1 To 4
        With Me.Controls.Add("Forms.Frame.1", "frmKisi" & i)
            .Left = leftPos
            .Top = 720
            .Width = 2700
            .Height = 5200
            .Caption = "PERSONEL " & i
        End With
        With Me.Controls("frmKisi" & i).Controls.Add("Forms.Label.1", "lblSicil" & i)
            .Left = 180: .Top = 360: .Width = 700: .Caption = "Sicil"
        End With
        With Me.Controls("frmKisi" & i).Controls.Add("Forms.TextBox.1", "txtSicil" & i)
            .Left = 180: .Top = 540: .Width = 2200
        End With
        leftPos = leftPos + 2850
    Next i
    With Me.Controls.Add("Forms.CommandButton.1", "btnKaydet")
        .Caption = "BEYAN VE ACCESS'E KAYDET"
        .Left = 900
        .Top = 6200
        .Width = 2600
        .Height = 480
    End With
End Sub

Private Sub btnKaydet_Click()
    If Trim$(txtBeyanNo.Text) = "" Then
        MsgBox "Beyan numarası zorunludur.", vbExclamation, "HYS": Exit Sub
    End If
    Dim i As Long
    Dim siciller(1 To 4) As String
    For i = 1 To 4
        siciller(i) = Me.Controls("frmKisi" & i).Controls("txtSicil" & i).Text
    Next i
    HYS_Beyan.HYS_BeyaniSicillerleKaydet txtBeyanNo.Text, "SEHIR ICI", siciller
End Sub
