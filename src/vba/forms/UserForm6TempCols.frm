VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm6TempCols 
   Caption         =   "  Ambient Temperature"
   ClientHeight    =   2835
   ClientLeft      =   42
   ClientTop       =   329
   ClientWidth     =   3514
   OleObjectBlob   =   "UserForm6TempCols.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserForm6TempCols"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim mbScreenUpdating As Boolean
Private Sub PickRange2_Click()
    Dim r As Range
    On Error Resume Next
    Set r = Application.InputBox("Select the range, then click OK.", "Select Range", RefEdit2.Text, Type:=8)
    On Error GoTo 0
    If Not r Is Nothing Then RefEdit2.Text = r.Address
End Sub

Private Sub CancelRangeButton_Click()
'gh added October 2015
    gbCancel = True
    Unload Me
End Sub

'Public for Savings Estimation Automation
Public Sub OKRangeButton2_Click()
    On Error GoTo BadRange
    If strTempsAvail = "Yes" Then Set rngTemps = Range(RefEdit2.Text)
    Unload UserForm6TempCols
    Exit Sub

BadRange:
    MsgBox "The selection is not a valid range."
    Unload UserForm6TempCols
'    Application.Calculation = lngCalcSetting
    Application.ScreenUpdating = True
End Sub

Private Sub OptionButton1_Click()
    strTempsAvail = "Yes"
End Sub

Private Sub OptionButton2_Click()
    strTempsAvail = "No"
End Sub

Private Sub UserForm_Initialize()
    mbScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = True
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Set rngData = Nothing
    Application.ScreenUpdating = mbScreenUpdating

End Sub
