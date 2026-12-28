Option Explicit

Dim excelApp, workbook, vbProject
Dim dosyaYolu, paketYolu, vbComp

If WScript.Arguments.Count = 0 Then
    WScript.Echo "Kullanım: cscript HYS_Kurulum.vbs ""C:\Yol\BANKA VE BANKA LİSTESİ.xlsm.xlsx"""
    WScript.Quit 1
End If

dosyaYolu = WScript.Arguments(0)
paketYolu = CreateObject("Scripting.FileSystemObject").GetParentFolderName(WScript.ScriptFullName)

Set excelApp = CreateObject("Excel.Application")
excelApp.Visible = True
excelApp.DisplayAlerts = False
Set workbook = excelApp.Workbooks.Open(dosyaYolu)
Set vbProject = workbook.VBProject

Dim dosya
For Each dosya In CreateObject("Scripting.FileSystemObject").GetFolder(paketYolu).Files
    Select Case LCase(CreateObject("Scripting.FileSystemObject").GetExtensionName(dosya.Name))
        Case "bas"
            On Error Resume Next
            vbProject.VBComponents.Import dosya.Path
            If Err.Number <> 0 Then WScript.Echo "İçe aktarılmadı: " & dosya.Name & " - " & Err.Description
            Err.Clear
            On Error GoTo 0
        Case "frm"
            On Error Resume Next
            vbProject.VBComponents.Import dosya.Path
            If Err.Number <> 0 Then WScript.Echo "İçe aktarılmadı: " & dosya.Name & " - " & Err.Description
            Err.Clear
            On Error GoTo 0
    End Select
Next

excelApp.Run "HYS_Access.HYS_VeritabaniniOlustur"
workbook.Save
WScript.Echo "HYS VBA paket kurulumu tamamlandı."
