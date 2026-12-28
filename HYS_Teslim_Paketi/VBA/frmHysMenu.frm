VERSION 5.00
Begin VB.UserForm frmHysMenu
   Caption         =   "HYS - Harcırah Yönetim Sistemi"
   ClientHeight    =   7200
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   9800
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdSehirDisi
      Caption         =   "Şehir Dışı Beyan"
      Height          =   600
      Left            =   360
      Top             =   600
      Width           =   2200
   End
   Begin VB.CommandButton cmdSehirIci
      Caption         =   "Şehir İçi Beyan"
      Height          =   600
      Left            =   360
      Top             =   1320
      Width           =   2200
   End
   Begin VB.CommandButton cmdPersonel
      Caption         =   "Personel"
      Height          =   600
      Left            =   360
      Top             =   2040
      Width           =   2200
   End
   Begin VB.CommandButton cmdRayic
      Caption         =   "Rayiç"
      Height          =   600
      Left            =   360
      Top             =   2760
      Width           =   2200
   End
   Begin VB.CommandButton cmdTakip
      Caption         =   "Takip"
      Height          =   600
      Left            =   360
      Top             =   3480
      Width           =   2200
   End
   Begin VB.CommandButton cmdBildirims
      Caption         =   "Bildirim ve Onay"
      Height          =   600
      Left            =   360
      Top             =   4200
      Width           =   2200
   End
   Begin VB.CommandButton cmdCikis
      Caption         =   "Çıkış"
      Height          =   600
      Left            =   360
      Top             =   4920
      Width           =   2200
   End
End
Attribute VB_Name = "frmHysMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdSehirDisi_Click()
    On Error Resume Next
    ThisWorkbook.Worksheets("BEYAN").Activate
End Sub

Private Sub cmdSehirIci_Click()
    On Error Resume Next
    ThisWorkbook.Worksheets("ŞEHİRİÇİ").Activate
End Sub

Private Sub cmdPersonel_Click()
    On Error GoTo Hata
    frmKisiEkle1.Show vbModal
    Exit Sub
Hata:
    MsgBox "Personel formu yüklenemedi: " & Err.Description, vbCritical, "HYS"
End Sub

Private Sub cmdRayic_Click()
    On Error GoTo Hata
    frmRayic.Show vbModal
    Exit Sub
Hata:
    MsgBox "Rayiç formu yüklenemedi: " & Err.Description, vbCritical, "HYS"
End Sub

Private Sub cmdTakip_Click()
    On Error GoTo Hata
    frmTakip.Show vbModal
    Exit Sub
Hata:
    MsgBox "Takip formu yüklenemedi: " & Err.Description, vbCritical, "HYS"
End Sub

Private Sub cmdBildirims_Click()
    On Error GoTo Hata
    frmBildirim.Show vbModal
    Exit Sub
Hata:
    MsgBox "Bildirim formu yüklenemedi: " & Err.Description, vbCritical, "HYS"
End Sub

Private Sub cmdCikis_Click()
    Unload Me
End Sub
