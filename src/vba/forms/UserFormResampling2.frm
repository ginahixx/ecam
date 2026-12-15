VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormResampling2 
   Caption         =   "Data Resampling"
   ClientHeight    =   10275
   ClientLeft      =   42
   ClientTop       =   378
   ClientWidth     =   16324
   OleObjectBlob   =   "UserFormResampling2.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserFormResampling2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim iCount As Integer
Dim cel As Range
Dim rngTimeStamps As Range

'Private Sub AverageButton_Click()
''gh October 2015 added array handling of selection choices
'On Error GoTo ErrorHandler
'    Dim arSelected() As Integer
'    Dim iCount As Integer
'    Dim iSelected As Integer
'    Const csProc As String = "AverageButton_Click"
'
'    iSelected = 0
'    For iCount = 0 To ListBox3.ListCount - 1
'        If ListBox3.Selected(iCount) = True Then
'            ReDim Preserve arSelected(iSelected)
'            arSelected(iSelected) = iCount
'            iSelected = iSelected + 1
'        End If
'    Next iCount
'    For iCount = LBound(arSelected) To UBound(arSelected)
'        Worksheets("wsPtsList").Range("J6").Offset(arSelected(iCount), 0) = gcResampleAvg
'    Next iCount
'    Call ListBox3Continue
'
''    Dim iCount As Integer
''    For iCount = 0 To ListBox3.ListCount - 1
''        If ListBox3.Selected(iCount) = True Then
''            Worksheets("wsPtsList").Range("J6").Offset(iCount, 0) = gcResampleAvg
''        End If
''    Next iCount
''    Call ListBox3Continue
'ProcExit:
'    On Error Resume Next
'    Exit Sub
'
'ErrorHandler:
'    'add more robust error messaging later
'    If Err.Number = 9 Then  'nothing selected
'        MsgBox "You must select a line before using this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
'    Else
'        Call ShowError("Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly, "", 0)
'        MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
'    End If
'    Resume ProcExit
'    Resume
'
'End Sub

Public Sub OKbutton_Click()
'gh October 2015 added error handling
'gh 11-6-15 changed to public so SEM could call it.
On Error GoTo ErrorHandler
    Const csProc As String = "OKbutton_Click"

Dim boolUnique As Boolean
Dim strMsg As String
    dblIntervalToFill = TextBox1.Value / 60 / 24 + 0.00004  'Units of dblIntervalToFill are days
    dblIntervalToFillCOV = TextBox3.Value / 24 + 0.00004  'Units of dblIntervalToFillCOV are days
    dblIntervalResample = TextBox2.Value / 60 / 24   'Units of dblIntervalResample are days
    lngRowsResample = Int((dblTimeStampMax + dblDataInterval + 0.00004 - dblTimeStampMin) / dblIntervalResample)
    
'   There is an issue with upsampling if dblIntervalToFill is less than dblInterval Resample
    If dblIntervalToFill < dblIntervalResample Then
        dblIntervalToFill = dblIntervalResample
    End If
    
'    ActiveWorkbook.Names.Add Name:="IntervalToFill", RefersTo:=dblIntervalToFill
'    ActiveWorkbook.Names.Add Name:="IntervalToFillCOV", RefersTo:=dblIntervalToFillCOV
    ActiveWorkbook.Names.Add Name:="IntervalResample", RefersTo:=dblIntervalResample
'    ActiveWorkbook.Names.Add Name:="RowsToResample", RefersTo:=lngRowsResample

'UserFormResampling2.Show vbModeless
'UserFormResampling2.Hide   '***** This has been here and likely needs to stay
Unload UserFormResampling2   '***** Try this instead of Hide

Call UpdateRanges
Call Resample
    
ProcExit:
    On Error Resume Next
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
'    If Err.Number = 1004 Then
'        MsgBox "You must be on a sheet with a chart to use this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
'    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
        'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
'    End If
    Resume ProcExit
    Resume
End Sub

Private Sub CancelButton_Click()
    Dim bStatus As Boolean
    Unload UserFormResampling2
    If SheetExists("wsPtsList") Then
        bStatus = Application.DisplayAlerts
        Application.DisplayAlerts = False
        Worksheets("wsPtsList").Delete
        Application.DisplayAlerts = bStatus
    End If

End Sub

Private Sub AnalogButton_Click()
'gh October 2015 added array handling of selection choices
On Error GoTo ErrorHandler
    Dim arSelected() As Integer
    Dim iCount As Integer
    Dim iSelected As Integer
    Const csProc As String = "AnalogButton_Click"
    
    iSelected = 0
    For iCount = 0 To ListBox3.ListCount - 1
        If ListBox3.Selected(iCount) = True Then
            ReDim Preserve arSelected(iSelected)
            arSelected(iSelected) = iCount
            iSelected = iSelected + 1
        End If
    Next iCount
    For iCount = LBound(arSelected) To UBound(arSelected)
        Worksheets("wsPtsList").Range("H6").Offset(arSelected(iCount), 0) = "Analog"
        Worksheets("wsPtsList").Range("H6").Offset(arSelected(iCount), 1) = gcResampleInterp
    Next iCount
    Call ListBox3Continue
    
ProcExit:
    On Error Resume Next
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    If err.Number = 9 Then  'nothing selected
        MsgBox "You must select a line before using this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
        MsgBox "Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly
    End If
    Resume ProcExit
    Resume
    
End Sub

Private Sub DigitalButton_Click()
'gh October 2015 added array handling of selection choices
On Error GoTo ErrorHandler
    Dim arSelected() As Integer
    Dim iCount As Integer
    Dim iSelected As Integer
    Const csProc As String = "DigitalButton_Click"
    
    iSelected = 0
    For iCount = 0 To ListBox3.ListCount - 1
        If ListBox3.Selected(iCount) = True Then
            ReDim Preserve arSelected(iSelected)
            arSelected(iSelected) = iCount
            iSelected = iSelected + 1
        End If
    Next iCount
    For iCount = LBound(arSelected) To UBound(arSelected)
        Worksheets("wsPtsList").Range("H6").Offset(arSelected(iCount), 0) = "Digital"
        Worksheets("wsPtsList").Range("H6").Offset(arSelected(iCount), 1) = gcResampleNearest
    Next iCount
    Call ListBox3Continue
    
ProcExit:
    On Error Resume Next
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    If err.Number = 9 Then  'nothing selected
        MsgBox "You must select a line before using this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
        MsgBox "Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly
    End If
    Resume ProcExit
    Resume

End Sub

Public Sub InterpolateButton_Click()
'gh October 2015 added array handling of selection choices
On Error GoTo ErrorHandler
    Dim arSelected() As Integer
    Dim iCount As Integer
    Dim iSelected As Integer
    Const csProc As String = "InterpolateButton_Click"
    
    iSelected = 0
    For iCount = 0 To ListBox3.ListCount - 1
        If ListBox3.Selected(iCount) = True Then
            ReDim Preserve arSelected(iSelected)
            arSelected(iSelected) = iCount
            iSelected = iSelected + 1
        End If
    Next iCount
    For iCount = LBound(arSelected) To UBound(arSelected)
        Worksheets("wsPtsList").Range("I6").Offset(arSelected(iCount), 0) = gcResampleInterp
    Next iCount
    Call ListBox3Continue
    
ProcExit:
    On Error Resume Next
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    If err.Number = 9 Then  'nothing selected
        MsgBox "You must select a line before using this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
        MsgBox "Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly
    End If
    Resume ProcExit
    Resume

End Sub

Public Sub PriorTimeButton_Click()
'gh October 2015 added array handling of selection choices
On Error GoTo ErrorHandler
    Dim arSelected() As Integer
    Dim iCount As Integer
    Dim iSelected As Integer
    Const csProc As String = "PriorTimeButton_Click"
    
    iSelected = 0
    For iCount = 0 To ListBox3.ListCount - 1
        If ListBox3.Selected(iCount) = True Then
            ReDim Preserve arSelected(iSelected)
            arSelected(iSelected) = iCount
            iSelected = iSelected + 1
        End If
    Next iCount
    For iCount = LBound(arSelected) To UBound(arSelected)
        Worksheets("wsPtsList").Range("I6").Offset(arSelected(iCount), 0) = gcResampleNearest
    Next iCount
    Call ListBox3Continue
    
ProcExit:
    On Error Resume Next
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    If err.Number = 9 Then  'nothing selected
        MsgBox "You must select a line before using this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
        MsgBox "Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly
    End If
    Resume ProcExit
    Resume
End Sub

Public Sub BlankNullButton_Click()
'gh October 2015 added array handling of selection choices
On Error GoTo ErrorHandler
    Dim arSelected() As Integer
    Dim iCount As Integer
    Dim iSelected As Integer
    Const csProc As String = "BlankNullButton_Click"
    
    iSelected = 0
    For iCount = 0 To ListBox3.ListCount - 1
        If ListBox3.Selected(iCount) = True Then
            ReDim Preserve arSelected(iSelected)
            arSelected(iSelected) = iCount
            iSelected = iSelected + 1
        End If
    Next iCount
    For iCount = LBound(arSelected) To UBound(arSelected)
        Worksheets("wsPtsList").Range("I6").Offset(arSelected(iCount), 0) = gcResampleNone
    Next iCount
    Call ListBox3Continue
    
ProcExit:
    On Error Resume Next
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    If err.Number = 9 Then  'nothing selected
        MsgBox "You must select a line before using this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
        MsgBox "Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly
    End If
    Resume ProcExit
    Resume

End Sub

Private Sub SumButton_Click()
'gh October 2015 added array handling of selection choices
On Error GoTo ErrorHandler
    Dim arSelected() As Integer
    Dim iCount As Integer
    Dim iSelected As Integer
    Const csProc As String = "SumButton_Click"
    
    iSelected = 0
    For iCount = 0 To ListBox3.ListCount - 1
        If ListBox3.Selected(iCount) = True Then
            ReDim Preserve arSelected(iSelected)
            arSelected(iSelected) = iCount
            iSelected = iSelected + 1
        End If
    Next iCount
    For iCount = LBound(arSelected) To UBound(arSelected)
        Worksheets("wsPtsList").Range("I6").Offset(arSelected(iCount), 0) = gcResampleSum
    Next iCount
    Call ListBox3Continue
ProcExit:
    On Error Resume Next
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    If err.Number = 9 Then  'nothing selected
        MsgBox "You must select a line before using this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
        MsgBox "Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly
    End If
    Resume ProcExit
    Resume
End Sub

Private Sub TimestampsButton_Click()
    For iCount = 0 To ListBox1.ListCount - 1
        If ListBox1.Selected(iCount) = True Then
            Worksheets("wsPtsList").Range("B6").Offset(iCount, 1) = "Timestamp"
        Else
            Worksheets("wsPtsList").Range("B6").Offset(iCount, 1) = Worksheets("wsPtsList").Range("B6").Offset(iCount, 0)
        End If
    Next iCount
    Call ListBox1Continue
    Call ListBox2Fill
    Call ListBox3Fill
End Sub

Private Sub DataButton_Click()
    For iCount = 0 To ListBox1.ListCount - 1
        If ListBox1.Selected(iCount) = True Then
            Worksheets("wsPtsList").Range("B6").Offset(iCount, 1) = "Data"
        Else
            Worksheets("wsPtsList").Range("B6").Offset(iCount, 1) = Worksheets("wsPtsList").Range("B6").Offset(iCount, 0)
        End If
    Next iCount
    Call ListBox1Continue
    Call ListBox2Fill
    Call ListBox3Fill
End Sub

Private Sub ListBox1Continue()
    If Not ActiveSheet.Name = "wsPtsList" Then
        Worksheets("wsPtsList").Activate
    End If
    
    With Worksheets("wsPtsList")
        '.Visible = True
        .Range(Range("B6").Offset(0, 1), Range("B6").Offset(ListBox1.ListCount - 1, 1)).Copy
        .Range("B6").PasteSpecial
        .Range(Range("B6").Offset(0, 1), Range("B6").Offset(ListBox1.ListCount - 1, 1)).Clear
        '.Visible = False
    End With
    ListBox1.RowSource = Worksheets("wsPtsList").Range("A6").CurrentRegion.Address(external:=True)
End Sub

Private Sub ListBox2Fill()
Dim rngFieldType As Range
Dim cel As Range
Dim iCount As Integer
Dim iCount2 As Integer

    With Worksheets("wsPtsList")
        .Range("D6").CurrentRegion.Clear
        .Range("G6").CurrentRegion.Clear
        Set rngFieldType = .Range(.Range("A6"), .Range("A6").End(xlDown)).Offset(0, 1)
    
        iCount = 0
        iCount2 = 0
        For Each cel In rngFieldType
            If cel.Value = "Timestamp" Then
                Range("D6").Offset(iCount, 0).Value = cel.Offset(0, -1).Value
                iCount = iCount + 1
            Else
                Range("G6").Offset(iCount2, 0).Value = cel.Offset(0, -1).Value
                iCount2 = iCount2 + 1
            End If
        Next cel
    End With
    
    Call IntervalOrCOV
    Call ResampleMethod
    
    ListBox2.RowSource = Worksheets("wsPtsList").Range("D6").CurrentRegion.Address(external:=True)
    ListBox3.RowSource = Worksheets("wsPtsList").Range("G6").CurrentRegion.Address(external:=True)
    
    Set cel = Nothing
    Set rngFieldType = Nothing
End Sub

Public Sub IntervalButton_Click()
'gh October 2015 added array handling of selection choices
On Error GoTo ErrorHandler
    Dim arSelected() As Integer
    Dim iCount As Integer
    Dim iSelected As Integer
    Const csProc As String = "IntervalButton_Click"
    
    iSelected = 0
    For iCount = 0 To ListBox2.ListCount - 1
        If ListBox2.Selected(iCount) = True Then
            ReDim Preserve arSelected(iSelected)
            arSelected(iSelected) = iCount
            iSelected = iSelected + 1
        End If
    Next iCount
    For iCount = LBound(arSelected) To UBound(arSelected)
        Worksheets("wsPtsList").Range("D6").Offset(arSelected(iCount), 1) = "Interval"
    Next iCount
    Call ListBox2Continue
    Call ListBox3Fill
    
ProcExit:
    On Error Resume Next
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    If err.Number = 9 Then  'nothing selected
        MsgBox "You must select a line before using this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
        MsgBox "Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly
    End If
    Resume ProcExit
    Resume

End Sub

Private Sub COVbutton_Click()
'gh October 2015 added array handling of selection choices
On Error GoTo ErrorHandler
    Dim arSelected() As Integer
    Dim iCount As Integer
    Dim iSelected As Integer
    Const csProc As String = "COVbutton_Click"
    
    iSelected = 0
    For iCount = 0 To ListBox2.ListCount - 1
        If ListBox2.Selected(iCount) = True Then
            ReDim Preserve arSelected(iSelected)
            arSelected(iSelected) = iCount
            iSelected = iSelected + 1
        End If
    Next iCount
    For iCount = LBound(arSelected) To UBound(arSelected)
        Worksheets("wsPtsList").Range("D6").Offset(arSelected(iCount), 1) = "COV"
    Next iCount
    Call ListBox2Continue
    Call ListBox3Fill
    
ProcExit:
    On Error Resume Next
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    If err.Number = 9 Then  'nothing selected
        MsgBox "You must select a line before using this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
        MsgBox "Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly
    End If
    Resume ProcExit
    Resume

End Sub

Private Sub ListBox2Continue()
    ListBox2.RowSource = Worksheets("wsPtsList").Range("D6").CurrentRegion.Address(external:=True)
End Sub

Private Sub ListBox3Fill()
Dim rngFieldType As Range
Dim cel As Range
Dim iCount2 As Integer

    With Worksheets("wsPtsList")
        .Range("G6").CurrentRegion.Clear
        Set rngFieldType = .Range(.Range("A6"), .Range("A1000").End(xlUp)).Offset(0, 1)
    
        iCount = 0
        For Each cel In rngFieldType
            If cel.Value = "Timestamp" Then
            Else
                Range("G6").Offset(iCount2, 0).Value = cel.Offset(0, -1).Value
                'Range("G6").Offset(iCount2, 3).Value = gcResampleInterp
                iCount2 = iCount2 + 1
            End If
        Next cel
    End With
    
    Call CountUnique
    Call ResampleMethod
    
    ListBox3.RowSource = Worksheets("wsPtsList").Range("G6").CurrentRegion.Address(external:=True)
    
    Set cel = Nothing
    Set rngFieldType = Nothing
End Sub

Private Sub ListBox3Continue()
    ListBox3.RowSource = Worksheets("wsPtsList").Range("G6").CurrentRegion.Address(external:=True)
End Sub

Public Sub TimeWtAverageButton_Click()
'gh October 2015 added array handling of selection choices
On Error GoTo ErrorHandler
    Dim arSelected() As Integer
    Dim iCount As Integer
    Dim iSelected As Integer
    Const csProc As String = "TimeWtAverageButton_Click"
    
    iSelected = 0
    For iCount = 0 To ListBox3.ListCount - 1
        If ListBox3.Selected(iCount) = True Then
            ReDim Preserve arSelected(iSelected)
            arSelected(iSelected) = iCount
            iSelected = iSelected + 1
        End If
    Next iCount
    For iCount = LBound(arSelected) To UBound(arSelected)
        Worksheets("wsPtsList").Range("I6").Offset(arSelected(iCount), 0) = gcResampleTimeWt
    Next iCount
    Call ListBox3Continue
    
ProcExit:
    On Error Resume Next
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    If err.Number = 9 Then  'nothing selected
        MsgBox "You must select a line before using this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
        MsgBox "Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly
    End If
    Resume ProcExit
    Resume

End Sub

Private Sub UserForm_Activate()
'gh added to handle cancel from initialize
'Debug.Print "in userfor.activate, cancel = " & gbCancel
    If gbCancel Then
        Unload Me
        If SheetExists("wsPtsList") Then
            Application.DisplayAlerts = False
            Worksheets("wsPtsList").Delete
            Application.DisplayAlerts = True
        End If
        'Application.ScreenUpdating = True
        gbCancel = False
    End If
End Sub

Private Sub UserForm_Initialize()
'gh October 2015 added error handling
On Error GoTo ErrorHandler
    Const csProc As String = "UserForm_Initialize"
    
    Dim rngDataOnly As Range
'    Dim rngDataSections() As Range
    Dim rngDateTimeHdrs() As Range
    Dim rngXinterp As Range
'    Dim cel As Range  ' is module variable
'    Dim rngDataHeaders As Range  ' is public variable
'    Dim rngDateTimeHdrsAll As Range  ' is public variable
'    Dim rngTimestamps As Range  ' is module variable
    
'    rngDataHeaders contains all the headers, both timestamps and data headers
'    rngDataOnly is a temporary range variable that includes a single section of data (can be multiple fields) but no timestamps. (headers and records)
'    rngDataSections() is an array for each of the data sections, including headers and records for both timestamps and data (headers and records)
'    rngDateTimeHdrs() is an array for each of the DateTime field headers (headers only)
'    rngDateTimeHdrsAll is a public range variable for the Union of all the rngDateTimeHdrs() (headers only)
'    rngTimestamps is a temporary range variable that includes a single column of timestamps, not including the field header (records only)
'    iDateTimeHdrs is the number of DateTime Headers
'    iCountHdrs is the number of fields, including both Timestamps and Data
    
    Dim iCountHdrs As Integer
    Dim iCountHdr As Integer
    Dim iColsData As Integer
    
    Dim strFieldType As String
    Dim strTimeStampType As String
    Dim strResampleMethod As String
    Dim intTimeGapFill As Integer
    
    ListBox1.MultiSelect = 1
    ListBox2.MultiSelect = 1
    ListBox3.MultiSelect = 1
    
    If SheetExists("wsPtsList") Then
        Application.DisplayAlerts = False
        Worksheets("wsPtsList").Delete
        Application.DisplayAlerts = True
    End If
    
    Worksheets.Add
    ActiveSheet.Name = "wsPtsList"
    With Worksheets("wsPtsList")
        '.Visible = False    'gh uncommented 2/11/16
        .Range("A4").Value = "Timestamps and Points List"
        .Range("D4").Value = "Timestamps List"
        .Range("G4").Value = "Data Points List"
        .Columns("A").ColumnWidth = 22
        .Columns("B").ColumnWidth = 11
        .Columns("D").ColumnWidth = 22
        .Columns("E").ColumnWidth = 11
        .Columns("G").ColumnWidth = 22
        .Columns("H:J").ColumnWidth = 11
    End With
    
    Set rngDataHeaders = rngData.Rows(1)
    Set rngDateTimeHdrsAll = Nothing
    iCountHdrs = rngDataHeaders.Cells.Count
    rngDataHeaders.Copy
    Worksheets("wsPtsList").Range("A6").PasteSpecial Paste:=xlPasteValues, Transpose:=True
'    ActiveWorkbook.Names.Add "rngDataHeaders", RefersTo:=rngDataHeaders
    
    iDateTimeHdrs = 0
    dblTimeStampMin = 60000
    dblTimeStampMax = 0
    dblDataInterval = 60000
    For Each cel In rngDataHeaders.Cells
        If IsDateTime(cel.Offset(1, 0)) = True Then
            iDateTimeHdrs = iDateTimeHdrs + 1
            Set rngTimeStamps = Range(cel.Offset(1, 0), cel.Offset(gclngXLMaxRows - cel.Row, 0).End(xlUp))
            Call Check1ColumnDateFormat(rngTimeStamps)
            If Application.WorksheetFunction.Min(rngTimeStamps) < dblTimeStampMin Then
                dblTimeStampMin = Application.WorksheetFunction.Min(rngTimeStamps)
            End If
            If Application.WorksheetFunction.Max(rngTimeStamps) > dblTimeStampMax Then
                dblTimeStampMax = Application.WorksheetFunction.Max(rngTimeStamps)
            End If
            
            Worksheets("wsPtsList").Range("A1").FormulaArray = "=ABS(MODE('" & rngTimeStamps.Parent.Name & "'!" & rngTimeStamps.Cells(2, 1).Address & ":" & rngTimeStamps.Cells(rngTimeStamps.Cells.Count + 1, 1).Address & "-" & "'" & rngTimeStamps.Parent.Name & "'!" & rngTimeStamps.Cells(1, 1).Address & ":" & rngTimeStamps.Cells(rngTimeStamps.Cells.Count, 1).Address & "))"
            If Worksheets("wsPtsList").Range("A1").Value < dblDataInterval Then dblDataInterval = Worksheets("wsPtsList").Range("A1").Value
            Worksheets("wsPtsList").Range("A1").Clear
        End If
    Next cel
'    ActiveWorkbook.Names.Add Name:="DateTimeFirst", RefersTo:=dblTimeStampMin
'    ActiveWorkbook.Names.Add Name:="DateTimeLast", RefersTo:=dblTimeStampMax
    If iDateTimeHdrs = 0 Then   'there weren't any time fields
        MsgBox "There was a problem with the data you selected. Please try again and make sure you have at least one datetime field selected.", vbOKOnly + vbCritical, "No Datetime Field Found"
        gbCancel = True
        'Application.ScreenUpdating = False
        GoTo ProcExit
    End If
    ReDim rngDataSections(1 To iDateTimeHdrs)
    ReDim rngDateTimeHdrs(1 To iDateTimeHdrs)
    
'   Determine range for each Timestamp header
    iDateTimeHdr = 0
    For iCountHdr = 1 To iCountHdrs
        Set cel = rngDataHeaders.Cells(1, 1).Offset(0, iCountHdr - 1)
        If rngDateTimeHdrsAll Is Nothing Then Set rngDateTimeHdrsAll = cel
        If IsDateTime(cel.Offset(1, 0)) = True Then
            iDateTimeHdr = iDateTimeHdr + 1
            Set rngDateTimeHdrs(iDateTimeHdr) = cel
            Set rngDateTimeHdrsAll = Union(rngDateTimeHdrsAll, cel)
            Worksheets("wsPtsList").Range("B5").Offset(iCountHdr, 0).Value = "Timestamp"
        Else
            Worksheets("wsPtsList").Range("B5").Offset(iCountHdr, 0).Value = "Data"
        End If
    Next iCountHdr
    ListBox1.RowSource = Worksheets("wsPtsList").Range("A6").CurrentRegion.Address(external:=True)
    
    Call ListBox2Fill
        
'   Determine range for each Timestamp header plus associated data
'   Note that this can only occur after the range for each Timestamp header has been determined
    For iDateTimeHdr = 1 To iDateTimeHdrs
        If iDateTimeHdr < iDateTimeHdrs Then
            Set rngDataSections(iDateTimeHdr) = Range(rngDateTimeHdrs(iDateTimeHdr).End(xlDown), rngDateTimeHdrs(iDateTimeHdr + 1).Offset(0, -1))
        Else
            iColsData = rngData.Columns.Count - (rngDateTimeHdrs(iDateTimeHdr).Column - rngData.Cells(1, 1).Column) - 1
            Set rngDataSections(iDateTimeHdr) = Range(rngDateTimeHdrs(iDateTimeHdr).End(xlDown), rngDateTimeHdrs(iDateTimeHdr).Offset(0, iColsData))
        End If
    
    Next iDateTimeHdr
    
    Call ListBox3Fill
    
    'Cleanup
    Set cel = Nothing
'    Set rngDataHeaders = Nothing
    For iDateTimeHdr = 1 To iDateTimeHdrs
'        Set rngDataSections(iDateTimeHdr) = Nothing
        Set rngDateTimeHdrs(iDateTimeHdr) = Nothing
    Next iDateTimeHdr
        
ProcExit:
    On Error Resume Next

    Exit Sub

ErrorHandler:
    'add more robust error messaging later
'    If Err.Number = 1004 Then
'        MsgBox "You must be on a sheet with a chart to use this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
'    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
'    End If
    Resume ProcExit
    Resume
End Sub 'UserForm_Initialize
