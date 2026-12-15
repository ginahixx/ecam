VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm9ScatterData 
   Caption         =   "  Point Selection"
   ClientHeight    =   2730
   ClientLeft      =   42
   ClientTop       =   329
   ClientWidth     =   4025
   OleObjectBlob   =   "UserForm9ScatterData.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserForm9ScatterData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub PickRange1_Click()
    Dim r As Range
    On Error Resume Next
    Set r = Application.InputBox("Select the range, then click OK.", "Select Range", RefEdit1.Text, Type:=8)
    On Error GoTo 0
    If Not r Is Nothing Then RefEdit1.Text = r.Address
End Sub
Private Sub CancelRangeButton_Click()
'gh added October 2015
    gbCancel = True
    Unload Me
End Sub

'Public for Savings Estimation Automation
Public Sub OKRangeButton1_Click()
    On Error GoTo BadRange
    Set rngData = Range(RefEdit1.Text)
    Unload UserForm9ScatterData
    Exit Sub

BadRange:
    MsgBox "Select cells from the row of headings.", , "Not a valid range."
    Set rngData = Nothing
'    Application.Calculation = lngCalcSetting
    Application.ScreenUpdating = True
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Set rngData = Nothing
End Sub
