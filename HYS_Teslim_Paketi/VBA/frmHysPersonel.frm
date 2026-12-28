VERSION 5.00
Begin VB.UserForm frmHysPersonel
   Caption         =   "Personel İşlemleri"
   ClientHeight    =   6000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   7200
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtSicil
      Height          =   360
      Left            =   1800
      Top             =   600
      Width           =   3000
   End
   Begin VB.TextBox txtAdSoyad
      Height          =   360
      Left            =   1800
      Top             =   1080
      Width           =   3000
   End
   Begin VB.TextBox txtIBAN
      Height          =   360
      Left            =   1800
      Top             =   1560
      Width           =   3000
   End
   Begin VB.CommandButton cmdKaydet
      Caption         =   "Kaydet"
      Height          =   600
      Left            =   1800
      Top             =   2400
      Width           =   1500
   End
   Begin VB.CommandButton cmdTemizle
      Caption         =   "Temizle"
      Height          =   600
      Left            =   3500
      Top             =   2400
      Width           =   1500
   End
End
Attribute VB_Name = "frmHysPersonel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdKaydet_Click()
    If SicilNormalize(txtSicil.Text) = "" Then
        MsgBox "Sicil zorunludur.", vbExclamation, "HYS"
        txtSicil.SetFocus
        Exit Sub
    End If
    If txtIBAN.Text <> "" And Not IbanFormatKontrol(txtIBAN.Text) Then
        MsgBox "IBAN biçimi geçersizdir.", vbExclamation, "HYS"
        txtIBAN.SetFocus
        Exit Sub
    End If
    MsgBox "Personel kontrolü tamamlandı. Kurumsal kayıt işlemi için HESAP tablosu eşlemesi uygulanmalıdır.", vbInformation, "HYS"
End Sub

Private Sub cmdTemizle_Click()
    txtSicil.Text = ""
    txtAdSoyad.Text = ""
    txtIBAN.Text = ""
    txtSicil.SetFocus
End Sub
