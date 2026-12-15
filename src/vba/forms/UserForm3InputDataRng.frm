VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm3InputDataRng 
   Caption         =   "  Input the Data Range"
   ClientHeight    =   3017
   ClientLeft      =   42
   ClientTop       =   329
   ClientWidth     =   4340
   OleObjectBlob   =   "UserForm3InputDataRng.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserForm3InputDataRng"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim mbScreenUpdating As Boolean
Private Sub PickRange1_Click()
    Dim r As Range
    On Error Resume Next
    Set r = Application.InputBox("Select the range, then click OK.", "Select Range", RefEdit1.Text, Type:=8)
    On Error GoTo 0
    If Not r Is Nothing Then RefEdit1.Text = r.Address
End Sub

Private Sub CancelRangeButton_Click()
'gh added 10-2-15
    iTimeCols = 5
    Unload Me
End Sub

'Public for Savings Estimation Automation
Public Sub OKRangeButton1_Click()
    Dim cel As Range

    On Error GoTo BadRange

    Set rngData = Range(RefEdit1.Text)
    If rngData.Rows.Count < 3 Or rngData.Columns.Count < 2 Or (rngData.Columns.Count = 2 And iTimeCols = 2) Then GoTo BadRange

    For Each cel In rngData.Rows(1).Cells
        If Len(Trim(cel.Value)) = 0 Or Application.IsLogical(cel) = True Or Application.IsErr(cel) = True Then
            MsgBox "Header in cell " & cel.Address & " is not text or a number.", , "Error in Input Range"
            GoTo BadRange2
        End If
    Next cel
    
    'gh I think Bill added 2 lines below due to the focus problem
    RefEdit1.Text = ""
    UserForm3InputDataRng.OKRangeButton1.SetFocus

    Unload UserForm3InputDataRng
    Exit Sub

BadRange:
    MsgBox "The selection is not a valid range."
    Application.ScreenUpdating = True
    Exit Sub
BadRange2:
    '    MsgBox "The selection is not a valid range."
    Unload UserForm3InputDataRng
    Application.ScreenUpdating = True
End Sub

Private Sub UserForm_Initialize()
    mbScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = True

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then iTimeCols = 5
    Application.ScreenUpdating = mbScreenUpdating
End Sub
