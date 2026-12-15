VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm5TempAvail 
   Caption         =   "  Ambient Temperature"
   ClientHeight    =   2400
   ClientLeft      =   42
   ClientTop       =   329
   ClientWidth     =   3514
   OleObjectBlob   =   "UserForm5TempAvail.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserForm5TempAvail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim mbScreenUpdating As Boolean

Public Sub UserForm_Initialize()
'    wbUserDataBook.Activate
'    wbUserDataBook.Windows(1).WindowState = xlMaximized
    mbScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = True
End Sub

Public Sub OptionButton1_Click()
    strTempsAvail = "Yes"
    Unload UserForm5TempAvail
    If strAutomate <> "Automate" Then
        UserForm6TempCols.Show
    Else
        'Hardcode Temp column
        UserForm6TempCols.RefEdit2.Text = "$V$6"
        UserForm6TempCols.OKRangeButton2_Click
    End If
End Sub

Private Sub OptionButton2_Click()
    strTempsAvail = "No"
    Unload UserForm5TempAvail
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Set rngData = Nothing
    Application.ScreenUpdating = mbScreenUpdating

End Sub
