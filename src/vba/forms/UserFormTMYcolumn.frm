VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormTMYcolumn 
   Caption         =   "  TMY3 Temperatures"
   ClientHeight    =   2835
   ClientLeft      =   42
   ClientTop       =   329
   ClientWidth     =   3514
   OleObjectBlob   =   "UserFormTMYcolumn.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserFormTMYcolumn"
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

Public Sub OKRangeButton2_Click()
    On Error GoTo BadRange
    Set rngTemps = Range(RefEdit2.Text)
    Unload Me
'    Unload UserFormTMYcolumn
    Exit Sub

BadRange:
    MsgBox "The selection is not a valid range."
    Unload Me
'    Unload UserFormTMYcolumn
    Application.ScreenUpdating = True
End Sub

Private Sub UserForm_Initialize()
    mbScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = True
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Set rngTemps = Nothing
    Application.ScreenUpdating = mbScreenUpdating
End Sub
