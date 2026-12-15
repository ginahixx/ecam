VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm13AnalysisPeriods 
   Caption         =   "Input the Dates for the Analysis Periods"
   ClientHeight    =   4065
   ClientLeft      =   28
   ClientTop       =   343
   ClientWidth     =   8554.001
   OleObjectBlob   =   "UserForm13AnalysisPeriods.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserForm13AnalysisPeriods"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim dblMin As Double
Dim dblMax As Double

Private Sub CancelBtn_Click()
'gh added November 2015
    gbCancel = True
    Unload Me
End Sub

Private Sub UserForm_Initialize()
    Dim rngDates As Range
    Dim iLastRow As Long
    
    iLastRow = Worksheets("Data").Rows.Count
    
    On Error Resume Next
    ActiveSheet.PivotTables("ptECAM1").RowFields(1).LabelRange.Ungroup
    On Error GoTo 0
    
    With Worksheets("Data")
        Set rngDates = .Range(.Range("C7"), .Range("C1").Offset(iLastRow - 1, 0).End(xlUp))
    End With
    
    dblMin = Application.WorksheetFunction.Min(rngDates)
    dblMax = Application.WorksheetFunction.Max(rngDates)
    
    TextBox1.Value = Format(dblMin, "m-d-yyyy")
    TextBox2.Value = Format(dblMax, "m-d-yyyy")
End Sub

Private Sub TextBox2_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If TextBox2.Value = "" Then TextBox2.Value = 40000
    If DateValue(TextBox2.Value) < dblMax Then
        TextBox3.Value = Format(DateValue(TextBox2.Value) + 1, "m-d-yyyy")
        TextBox4.Value = Format(dblMax, "m-d-yyyy")
    End If
End Sub

Private Sub OK_Click()
    If TextBox1.Value = "" Then
        dblBaseStart = dblMin
    Else
        dblBaseStart = DateValue(TextBox1.Value)
    End If
    
    If TextBox2.Value = "" Then
        dblBaseEnd = dblMax
    Else
        dblBaseEnd = DateValue(TextBox2.Value)
    End If
    
    If TextBox3.Value <> "" Then dblPostStart = DateValue(TextBox3.Value)
    If dblPostStart - dblBaseEnd < 0 Then
        strPromptPost = "The date the project was completed must be later than or "
        strPromptPost = strPromptPost & "equal to the date the project started." & vbCrLf & vbCrLf
        strPromptPost = strPromptPost & "The post period start date will be set to the baseline period end date."
        MsgBox strPromptPost, , "The post period starts before the baseline is over."
        dblPostStart = dblBaseEnd
    End If
    
    If TextBox3.Value <> "" Then dblPostEnd = DateValue(TextBox4.Value)
    
    Unload Me 'UserForm13AnalysisPeriods
End Sub
