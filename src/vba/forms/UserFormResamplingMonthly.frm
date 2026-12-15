VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormResamplingMonthly 
   Caption         =   "  Input the Monthly Resampling Headers"
   ClientHeight    =   7798
   ClientLeft      =   42
   ClientTop       =   329
   ClientWidth     =   6545
   OleObjectBlob   =   "UserFormResamplingMonthly.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserFormResamplingMonthly"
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

Private Sub CancelResampleRng_Click()
'gh added October 2015
    gbCancel = True
    Unload Me

End Sub

Public Sub OKresampleRng_Click()
    Dim cel As Range

    On Error GoTo BadRange

    Set rngData = Range(RefEdit1.Text)
'    If rngData.Columns.Count < 2 Or (rngData.Columns.Count = 2 And iTimeCols = 2) Then GoTo BadRange
'    Workbooks(rngData.Parent.Parent.Name).Activate
'    Worksheets(rngData.Parent.Name).Activate
'   Set WSdata = Worksheets(rngData.Parent.Name)

    For Each cel In rngData.Rows(1).Cells
        If Len(Trim(cel.Value)) = 0 Or Application.IsLogical(cel) = True Or Application.IsErr(cel) = True Then GoTo BadRange2
    Next cel
    
    'gh: I think Bill added 2 lines below due to the focus problem
    RefEdit1.Text = ""
    UserFormResamplingMonthly.OKresampleRng.SetFocus

    'Unload Me
    Unload UserFormResamplingMonthly
    Exit Sub

BadRange:
    MsgBox "The selection is not a valid range."
    Unload UserFormResamplingMonthly
    Application.ScreenUpdating = True
    Exit Sub
BadRange2:
    MsgBox "Header in cell " & cel.Address & " is not text or a number.", , "Error in Input Range"
    Unload UserFormResamplingMonthly
    Application.ScreenUpdating = True
End Sub

Private Sub UserForm_Initialize()
    mbScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = True
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
'gh changed october 2015. set gbcancel instead of icols
    If CloseMode = vbFormControlMenu Then gbCancel = True
    Application.ScreenUpdating = mbScreenUpdating

End Sub
