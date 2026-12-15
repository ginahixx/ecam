Attribute VB_Name = "modzKoranPivotTables"

'===========================================================================
'Copyright 2018 William E. Koran, P.E.

'Licensed under the Apache License, Version 2.0 (the "License");
'you may not use this file except in compliance with the License.
'You may obtain a copy of the License at

'    http://www.apache.org/licenses/LICENSE-2.0

'Unless required by applicable law or agreed to in writing, software
'distributed under the License is distributed on an "AS IS" BASIS,
'WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
'See the License for the specific language governing permissions and
'limitations under the License.
'===========================================================================

Sub SetupFirstPT()
   'gh 10-7-15 added error handling and suspend code
   On Error GoTo ErrorHandler
   Const csProc As String = "SetupFirstPT"
   Dim WS As Worksheet
   Dim bLocalSuspend As Boolean
   Dim pvtFld As PivotField

   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart

   If NameExists("rngOrigHeaders") Then
      '*gh should this test instead use: If Not IsEcamWkb
      'gh 10-7-15 commented below after addiong suspend code
      'Application.ScreenUpdating = False

      Worksheets.Add
      ActiveSheet.Name = "pt1"
      Set WS = Worksheets("Data")

      If Val(Application.Version) < 12 Then
         ActiveWorkbook.PivotCaches.Add(SourceType:=xlDatabase, SourceData:=WS.Range(WS.Range("C6").End(xlDown), _
            WS.Range("C6").End(xlToRight))).CreatePivotTable TableDestination:=Worksheets("pt1").Range("B26"), _
            TableName:="ptECAM1" ', DefaultVersion:=xlPivotTableVersion11
      Else
         ActiveWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=WS.Range(WS.Range("C6").End(xlDown), _
            WS.Range("C6").End(xlToRight)).Address(ReferenceStyle:=xlR1C1, external:=True)).CreatePivotTable TableDestination:=Worksheets("pt1").Range("B26"), _
            TableName:="ptECAM1"
      End If

      On Error Resume Next
      With ActiveSheet.PivotTables("ptECAM1")
         Call UngroupPTfields
         With .PivotFields("MonthYr")
            .Orientation = xlPageField
            .NumberFormat = "mmm yyyy"
            .Orientation = xlHidden
         End With
         .RowAxisLayout xlTabularRow
         .ShowValuesRow = True
      End With
      'On Error GoTo 0    'gh commented 6-24-16 and added line below
      On Error GoTo ErrorHandler

      Worksheets("pt1").Visible = xlVeryHidden
      gbIsECAM = True
   Else
      Call NotECAMworkbook
   End If

ProcExit:
   On Error Resume Next
   Set WS = Nothing
   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)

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

Sub UngroupPTfields()
   Dim pvtFld As PivotField
   On Error Resume Next
   For Each pvtFld In ActiveSheet.PivotTables("ptECAM1").PivotFields
      pvtFld.Orientation = xlRowField
      pvtFld.DataRange.Ungroup
      pvtFld.Orientation = xlHidden
   Next pvtFld
   On Error GoTo 0
   Set pvtFld = Nothing
End Sub

Sub MetricsPivots(strWS As String, strMetricField1 As String, strMetricField2 As String)
   ' This sub creates one PivotTable with MetricField1 as a row field and MetricField2 as a column field
   '   or it creates two PivotTables, the first using MetricField1 as a ColumnField and the second using MetricField2 as a ColumnField.

   Dim rngPT As Range
   Dim strMetricField As String

   Application.ScreenUpdating = False

   On Error GoTo 0

   Worksheets(strWS & strMetricField1 & strMetricField2).Activate

   For iPT = 1 To nPivots
      If iPT = 1 Then
         strMetricField = strMetricField1
         Set rngPT = Worksheets(strWS & strMetricField1 & strMetricField2).Range("B26")
      Else
         strMetricField = strMetricField2
         Set rngPT = Worksheets(strWS & strMetricField1 & strMetricField2).Range("I26")
      End If

      ActiveWorkbook.Worksheets("pt1").PivotTables(1).PivotCache. _
         CreatePivotTable TableDestination:=rngPT, _
         TableName:="ptECAM" & iPT    ', DefaultVersion:=xlPivotTableVersion10

      With ActiveSheet.PivotTables("ptECAM" & iPT)
         .PivotFields("MonthYr").NumberFormat = "mmm yyyy"
         If nPivots = 1 Then
            .PivotFields(strMetricField1).Orientation = xlColumnField
            .PivotFields(strMetricField2).Orientation = xlRowField
            .PivotFields(strMetricField1).Orientation = xlColumnField
            .PivotFields(strMetricField2).Orientation = xlRowField
         Else
            .PivotFields(strMetricField).Orientation = xlColumnField
            .PivotFields(strMetricField).Subtotals = Array(False, False, False, False, False, False, False, False, False, False, False, False)
         End If
         On Error Resume Next
         .PivotFields("Daytype").PivotItems("Weekday").Position = 1
         .PivotFields("Daytype").PivotItems("Saturday").Position = 2
         .PivotFields("Occupancy").PivotItems("Occ").Position = 1
         .PivotFields("Occupancy").PivotItems("Unocc").Position = 2
         .PivotFields("Occupancy").PivotItems("Startup").Position = 3
         On Error GoTo 0
         '        .PivotFields("Occupancy").Orientation = xlColumnField
         .DataPivotField.Caption = "Points"
         .GrandTotalName = "All Periods"

         On Error Resume Next
         .RowAxisLayout xlTabularRow
         On Error GoTo 0
         .ColumnGrand = False
         '            .RowGrand = False
         For Each cel In rngData
            .AddDataField .PivotFields(cel.Value), "Avg " & cel.Value, xlAverage
            .PivotFields("Avg " & cel.Value).NumberFormat = "0.00"
         Next cel
         If .DataFields.Count > 1 Then
            With .DataPivotField
               .Orientation = xlRowField
               .Position = 1
            End With
         End If
      End With
   Next iPT

End Sub    'MetricsPivots

Sub AddPageFields()
   Call ptPageFieldsGeneral(ActiveSheet.PivotTables("ptECAM1"))
End Sub

Sub ptPageFieldsGeneral(Pt As PivotTable)
   Dim WS As Worksheet
   Dim pf As PivotField
   Dim iCount As Integer
   Dim strStatusMsg As String

   Application.ScreenUpdating = False
   On Error Resume Next

   iCount = 0

   With Pt
      For Each pf In .PivotFields
         If Right(pf.Name, 6) = "Status" Then
            If iCount < 10 Then
               If pf.Orientation = xlHidden Then pf.Orientation = xlPageField
               iCount = iCount + 1
            End If
         End If
      Next pf

      If iCount = 10 Then
         strStatusMsg = "Only the first 10 Status points will be displayed."
         strStatusMsg = strStatusMsg & vbCrLf & vbCrLf
         strStatusMsg = strStatusMsg & "ECAM is set up to display a maximum of 10 Status points "
         strStatusMsg = strStatusMsg & "in the filter fields for Metrics."
         strStatusMsg = strStatusMsg & vbCrLf & vbCrLf
         strStatusMsg = strStatusMsg & "You can move and change Status fields after the Table is created."
         iCount = 0
      End If

      With .PivotFields("TempRng")
         If .Orientation = xlHidden Then .Orientation = xlPageField
      End With
      With .PivotFields("1degBin")
         If .Orientation = xlHidden Then .Orientation = xlPageField
         .AutoSort xlDescending, "1degBin"
      End With
      With .PivotFields("5degBin")
         If .Orientation = xlHidden Then .Orientation = xlPageField
         .AutoSort xlDescending, "5degBin"
      End With
      With .PivotFields("Holiday")
         If .Orientation = xlHidden Then .Orientation = xlPageField
      End With
      With .PivotFields("Daytype")
         If .Orientation = xlHidden Then .Orientation = xlPageField
      End With
      With .PivotFields("Weekday")
         If .Orientation = xlHidden Then .Orientation = xlPageField
      End With
      With .PivotFields("Occupancy")
         If .Orientation = xlHidden Then .Orientation = xlPageField
      End With
      With .PivotFields("Time")
         If .Orientation = xlHidden Then .Orientation = xlPageField
         .NumberFormat = "h:mm AM/PM"
      End With
      With .PivotFields("Hour")
         If .Orientation = xlHidden Then .Orientation = xlPageField
      End With
      With .PivotFields("Day")
         If .Orientation = xlHidden Then .Orientation = xlPageField
      End With
      With .PivotFields("MonthYr")
         If .Orientation = xlHidden Then .Orientation = xlPageField
      End With
      With .PivotFields("Month")
         If .Orientation = xlHidden Then .Orientation = xlPageField
      End With
      With .PivotFields("Year")
         If .Orientation = xlHidden Then .Orientation = xlPageField
      End With
      With .PivotFields("Date")
         If .Orientation = xlHidden Then .Orientation = xlPageField
         .AutoSort xlDescending, "Date"
      End With
      With .PivotFields("DateRng")
         If .Orientation = xlHidden Then .Orientation = xlPageField
      End With
        
      .PivotFields("DateTime").AutoSort xlDescending, "DateTime"
   End With

   On Error GoTo 0
   '    Application.ScreenUpdating = True
   Set WS = Nothing
   Set pf = Nothing
End Sub 'ptPageFieldsGeneral

Sub ptRowFormats()
'   *** This Sub is Not Used ***
'   *** This Sub is Not Used ***
'   *** This Sub is Not Used ***
   Dim iRow As Integer
   Dim Pt As PivotTable
    
   Set Pt = ActiveSheet.PivotTables(1)
   Pt.RowRange.Interior.ColorIndex = 0
   For iRow = 3 To 200
      Pt.DataBodyRange.Rows(iRow).Interior.ColorIndex = iRow - 3
   Next iRow

End Sub

Sub PTformats()
'   *** This Sub is Not Used ***
'   *** This Sub is Not Used ***
'   *** This Sub is Not Used ***
Dim iRow As Integer
    Dim Pt As PivotTable

    Set Pt = ActiveSheet.PivotTables(1)

    With Pt.DataBodyRange
        .Interior.ColorIndex = 35
        .Font.Size = 11
    End With
   Pt.RowRange.Interior.ColorIndex = 12
    With Pt.DataLabelRange
        .Interior.ColorIndex = 51
        .Font.Size = 11
    End With
    With Pt.TableRange1.Rows(2)
        .Interior.ColorIndex = 25
        .Font.ColorIndex = 2
        .Font.Size = 11
        .Font.FontStyle = "bold"
    End With
'For iRow = 1 To 200
'pt.TableRange1.Rows(iRow).Interior.ColorIndex = iRow - 2
'Next iRow
    Pt.ColumnRange.Rows(2).HorizontalAlignment = xlRight
    Pt.TableRange1.Rows(1).Borders.LineStyle = xlLineStyleNone

    Set Pt = Nothing
End Sub

Sub TestPT_RangeNames()
   Call PT_RangeNames
End Sub

Sub PT_RangeNames(Optional bStatic As Boolean = False)
   'gh 10/2/15 added error handling and suspend
   On Error GoTo ErrorHandler
   Const csProc As String = "PT_RangeNames"
   Dim bLocalSuspend As Boolean
   Dim WS As Worksheet
   Dim pvtTable As PivotTable
   Dim strName As String
   Dim rng As Range
   Dim iFieldNum As Integer
   Dim numFields As Integer
   Dim rowMax As Long
   Dim ptRows As Long
   Dim rngFirstCell As Range
   Dim rngMaxRows As Range
   Dim rngFirstRow As Range
   Dim rngFinalRowFldCell As Range
   
   Dim iMaxPointsInSeries As Long
   Dim strNumRows As String
        
   Dim iptName As Integer
   Dim iOffset As Integer  '  This is used to offset the range from the PivotField
    
   '   bLocalSuspend = Not gbSuspended
   '   If Not gbSuspended Then Call SuspendStart
    
   Set WS = ActiveSheet
    
   'Added for multiple PTs on a worksheet
   nPivots = WS.PivotTables.Count
    
   For nPT = 1 To nPivots
      iptName = 1 * Right(WS.PivotTables(nPT).Name, Len(WS.PivotTables(nPT).Name) - 6)
      Set pvtTable = WS.PivotTables(nPT)
    
      With pvtTable
         .ColumnGrand = False
         .HasAutoFormat = False
         '        .RowGrand = False
      End With
    
   strFirstCell = WS.Name & "!pt" & iptName & "FirstDataCell"
      Set rngFirstCell = pvtTable.DataBodyRange.Cells(0, 1)
      ActiveWorkbook.ActiveSheet.Names.Add Name:=strFirstCell, RefersTo:=rngFirstCell
      
'      numFields = Range(rngFirstCell, rngFirstCell.Offset(0, -1).End(xlToRight)).Cells.Count
      iColsPerPT = Evaluate(ActiveWorkbook.Names("iColsPerPT").Value)
      numFields = Range(rngFirstCell, rngFirstCell.Offset(0, iColsPerPT).End(xlToLeft)).Cells.Count
      If pvtTable.DataBodyRange.Columns.Count > numFields Then numFields = pvtTable.DataBodyRange.Columns.Count
      
      strNumFields = "pt" & iptName & "numFields"
      ActiveWorkbook.ActiveSheet.Names.Add Name:=WS.Name & "!" & strNumFields, RefersTo:=numFields
    
      iMaxPointsInSeries = 32000
      If Val(Application.Version) >= 12 Then
         If InCompatibilityMode = False Then iMaxPointsInSeries = gclngXLMaxRows - rngFirstCell.Row - 1 '999000 'gh this should be a variable (constant)
      End If
      
      Set rngMaxRows = Range(rngFirstCell.Offset(0, -1), rngFirstCell.Offset(iMaxPointsInSeries, -1))
      strName = "pt" & iptName & "RngMaxRows"
      ActiveWorkbook.ActiveSheet.Names.Add Name:=WS.Name & "!" & strName, RefersToR1C1:=rngMaxRows
      
'      strNumRows = "pt" & iptName & "RngMaxRowsOLD"
'            ActiveWorkbook.ActiveSheet.Names.Add Name:=WS.Name & "!" & strNumRows, RefersTo:="=OFFSET(" & WS.Name & "!pt" & iptName & "FirstDataCell,0,-1," & iMaxPointsInSeries & ",1)"
        
      strNumRows = "pt" & iptName & "NumRows"
'            ActiveWorkbook.ActiveSheet.Names.Add Name:=WS.Name & "!" & strNumRows, RefersTo:="=COUNTA(OFFSET(" & WS.Name & "!pt" & iptName & "FirstDataCell,0,-1," & iMaxPointsInSeries & ",1))"
      ActiveWorkbook.ActiveSheet.Names.Add Name:=WS.Name & "!" & strNumRows, RefersToR1C1:="=COUNTA(" & WS.Name & "!pt" & iptName & "rngMaxRows)"
    
      iOffset = -1
      
      Set rngFirstRow = pvtTable.DataBodyRange.Rows(1).Offset(-1, 0)
      strName = "pt" & iptName & "FirstRow"
      ActiveWorkbook.ActiveSheet.Names.Add Name:=WS.Name & "!" & strName, RefersToR1C1:=rngFirstRow
      
'      Set rngDataRngMax = Range(rngFirstCell.Offset(0, -1), rngFirstCell.Offset(iMaxPointsInSeries, numFields + 1))
      Set rngDataRngMax = Range(rngFirstCell.Offset(0, -2), rngFirstCell.Offset(iMaxPointsInSeries, numFields + 1))
      strName = WS.Name & "!pt" & iptName & "dataRngMax"
      ActiveWorkbook.ActiveSheet.Names.Add Name:=strName, RefersToR1C1:=rngDataRngMax
      
      Set rngFinalRowFldCell = rngFirstCell.Offset(0, -1)
      strName = WS.Name & "!pt" & iptName & "FinalRowFldCell"
      ActiveWorkbook.ActiveSheet.Names.Add Name:=strName, RefersToR1C1:=rngFinalRowFldCell
      
      strName = WS.Name & "!pt" & iptName & "dataRange"
      ActiveWorkbook.ActiveSheet.Names.Add Name:=strName, RefersToR1C1:= _
         "=" & WS.Name & "!pt" & iptName & "FinalRowFldCell:INDEX(" & WS.Name & "!pt" & iptName & "dataRngMax," & WS.Name & "!" & strNumRows & "-0," & strNumFields & "+2)"
      
            
'      If bStatic = False Then
'         strName = WS.Name & "!pt" & iptName & "dataRange"
'         ActiveWorkbook.ActiveSheet.Names.Add Name:=strName, RefersToR1C1:="=OFFSET(pt" & iptName & "FirstDataCell,0,-1," & strNumRows & "-0," & strNumFields & "+1)"
'      End If

      If bStatic = False Then
         For iFieldNum = 1 To numFields
            strName = WS.Name & "!pt" & iptName & "FieldName" & Format(iFieldNum, "00")
            ActiveWorkbook.ActiveSheet.Names.Add Name:=strName, RefersToR1C1:="=INDEX(pt" & iptName & "dataRange,1," & iFieldNum + 1 & ")"
    
            strName = WS.Name & "!pt" & iptName & "Field" & Format(iFieldNum, "00")
            ActiveWorkbook.ActiveSheet.Names.Add Name:=strName, RefersToR1C1:="=INDEX(pt" & iptName & "dataRange,2," & iFieldNum + 1 & ")" & ":" & "INDEX(pt" & iptName & "dataRange," & strNumRows & "," & iFieldNum + 1 & ")"
         Next iFieldNum
      Else
         For iFieldNum = 1 To numFields + 2
            strName = WS.Name & "!pt" & iptName & "FieldName" & Format(iFieldNum, "00")
            ActiveWorkbook.ActiveSheet.Names.Add Name:=strName, RefersToR1C1:=pvtTable.DataLabelRange.Columns(iFieldNum)
            strName = WS.Name & "!pt" & iptName & "Field" & Format(iFieldNum, "00")
            ActiveWorkbook.ActiveSheet.Names.Add Name:=strName, RefersToR1C1:=pvtTable.DataBodyRange.Columns(iFieldNum)
         Next iFieldNum
      End If
      
      strName = WS.Name & "!pt" & iptName & "Field0Category"
      If bStatic = False Then
         ActiveWorkbook.ActiveSheet.Names.Add Name:=strName, RefersToR1C1:="=INDEX(pt" & iptName & "dataRange,2,1)" & ":" & "INDEX(pt" & iptName & "dataRange," & strNumRows & ",1)"
      Else
         ActiveWorkbook.ActiveSheet.Names.Add Name:=strName, RefersToR1C1:=pvtTable.DataBodyRange.Columns(0)
      End If
   Next nPT
    
ProcExit:
   On Error Resume Next
   Set WS = Nothing
   Set pvtTable = Nothing
   Set rng = Nothing
   Set rngFirstCell = Nothing
   '   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   '    If Err.Number = xx Then
   '        MsgBox "xx", vbOKOnly + vbInformation, "Improper calling of feature"
   '    Else
   Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
   'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
   '    End If
   Resume ProcExit
   Resume

End Sub   'PT_RangeNames

Sub SetPivotItemsPositions(Pt As PivotTable)
   Dim iOrientation As Integer
   Dim iPTitem As Integer
   On Error Resume Next
   With Pt
      With .PivotFields("Weekday")
         iOrientation = .Orientation
         If .Orientation = xlHidden Then .Orientation = xlPageField
         .PivotItems("Sunday").Position = 7
         .Orientation = iOrientation
      End With
      With .PivotFields("Daytype")
         iOrientation = .Orientation
         If .Orientation = xlHidden Then .Orientation = xlPageField
         .PivotItems("Weekday").Position = 1
         .PivotItems("Saturday").Position = 2
         .Orientation = iOrientation
      End With
      With .PivotFields("Occupancy")
         iOrientation = .Orientation
         If .Orientation = xlHidden Then .Orientation = xlPageField
         .PivotItems("Occ").Position = 1
         .PivotItems("Unocc").Position = 2
         .PivotItems("Startup").Position = 3
         .Orientation = iOrientation
      End With
      With .PivotFields("DateRng")
         iOrientation = .Orientation
         If .Orientation = xlHidden Then .Orientation = xlPageField
         For iPTitem = 1 To .PivotItems.Count
            If Left(.PivotItems(iPTitem).Name, 4) = "Base" Then .PivotItems(iPTitem).Position = 1
            If Left(.PivotItems(iPTitem).Name, 4) = "Post" Then .PivotItems(iPTitem).Position = 2
            If Left(.PivotItems(iPTitem).Name, 4) = "Duri" Then .PivotItems(iPTitem).Position = 3
         Next iPTitem
         .Orientation = iOrientation
      End With
      '        With .PivotFields("MonthYr")
      '            iOrientation = .Orientation
      '            If .Orientation = xlHidden Then .Orientation = xlPageField
      '            .NumberFormat = "mmm yyyy"
      '            .Orientation = iOrientation
      '        End With
   End With
   'On Error GoTo 0    'gh commented out
End Sub

Sub NamesClean(strWkShtName As String)
   Dim WS As Worksheet
   Set WS = Worksheets(strWkShtName)
   On Error Resume Next
   With WS
      .Names("ListAnnualWeekScheds").Delete
      .Names("ListDaySchedules").Delete
      .Names("ListStartDates").Delete
      .Names("ListWeekSchedules").Delete
      .Names("MonthArray").Delete
      .Names("MonthDaysArray").Delete
      .Names("MonthsArray").Delete
      .Names("numAnnualScheds").Delete
      .Names("WeekdayArray").Delete
   End With
   'On Error GoTo 0    'gh commented out
   Set WS = Nothing
End Sub

Sub CreateHistoryPivotTable(strWkShtName As String)
   Dim cel As Range
   Dim strTitle1 As String
   Dim strTitle2 As String
   Dim strMsg As String
   Dim strMsgTitle As String
   Dim rngHeaders As Range

   Application.ScreenUpdating = False
   Application.EnableEvents = False

   If Not rngData Is Nothing Then
      Set rngHeaders = Worksheets("Data").Range(Worksheets("Data").Range("C6"), Worksheets("Data").Range("C6").End(xlToRight))
        
      If Intersect(rngData, rngHeaders) Is Nothing Or rngData.Rows.Count > 1 Then
         strMsg = "Select just the headers for the points you want, not multiple rows."
         strMsgTitle = "Error in Point Selection"
         MsgBox strMsg, , strMsgTitle
         UserForm8LPdata.Show
         If Not rngData Is Nothing Then
            If rngData.Rows.Count > 1 Then
               Set rngData = Nothing
               strMsgTitle = "Point Selection Error for Summarize Data."
               strMsg = "Make sure your data and selection is OK, then try again."
               strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
               strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
               MsgBox strMsg, , strMsgTitle
               gbCancel = True
               GoTo ProcExit
            End If
         End If
      End If

      '        strWkshtName = "chtHistory"
      If SheetExists(strWkShtName) = False Then
         ThisWorkbook.Worksheets("ptUpdateEvent").Copy Before:=Sheets(1)
         '            Worksheets.Add
         Worksheets("ptUpdateEvent").Name = strWkShtName
         Worksheets(strWkShtName).Visible = True
         Worksheets(strWkShtName).Activate
         ActiveWindow.DisplayGridlines = False
         Call NamesClean(strWkShtName)
      Else
         On Error Resume Next
         Worksheets(strWkShtName).Visible = True
         Worksheets(strWkShtName).Activate
         Worksheets(strWkShtName).ChartObjects(1).Delete
         Worksheets(strWkShtName).PivotTables(1).TableRange2.Clear
         '        Worksheets(strWkshtName).Visible = xlVeryHidden
         On Error GoTo ErrorHandler
      End If

      Application.ScreenUpdating = False
        
      ActiveWorkbook.Worksheets("pt1").PivotTables(1).PivotCache. _
         CreatePivotTable TableDestination:=Worksheets(strWkShtName).Range("B26"), _
         TableName:="ptECAM1" ', DefaultVersion:=xlPivotTableVersion10

      With ActiveSheet.PivotTables("ptECAM1")
         .ColumnGrand = False
         .HasAutoFormat = False
         .RowGrand = False
      End With

      Application.ScreenUpdating = False
        
      With ActiveSheet.PivotTables("ptECAM1")
         .PivotFields("Time").Orientation = xlRowField
         .PivotFields("Time").NumberFormat = "h:mm AM/PM"
      End With

      Call ptPageFieldsGeneral(ActiveSheet.PivotTables("ptECAM1"))
      Call SetPivotItemsPositions(ActiveSheet.PivotTables("ptECAM1"))

      With ActiveSheet.PivotTables("ptECAM1")
         '            On Error Resume Next
         '            .PivotFields("Daytype").PivotItems("Weekday").Position = 1
         '            .PivotFields("Daytype").PivotItems("Saturday").Position = 2
         '            On Error GoTo 0
         For Each cel In rngData
            .AddDataField .PivotFields(cel.Value), "Avg " & cel.Value, xlAverage
            .PivotFields("Avg " & cel.Value).NumberFormat = "0.00"
         Next cel
         If rngData.Cells.Count > 1 Then
            .DataPivotField.Orientation = xlColumnField
            .PivotFields("Day").Orientation = xlPageField
            .PivotFields("Day").Position = 5
            On Error Resume Next
            .PivotFields("Daytype").CurrentPage = "Weekday"
            On Error GoTo ErrorHandler
         Else
            '                .PivotFields("Day").Orientation = xlColumnField
         End If
         '            .PivotFields("Date").AutoSort xlDescending, "Date"
         .PivotFields("DateTime").AutoSort xlDescending, "DateTime"

      End With
      '''''''''''''''''''
      '        Columns("B:B").EntireColumn.ColumnWidth = 21
      '        Columns("C:C").EntireColumn.ColumnWidth = 11

      With ActiveSheet.PivotTables("ptECAM1")
         .PivotFields("Day").Orientation = xlPageField
         .PivotFields("Day").Position = 6
         If rngData.Cells.Count > 1 Then
            .DataPivotField.Orientation = xlColumnField
         End If
         For Each pf In .PageFields
            If pf.CurrentPage <> "(All)" Then pf.LabelRange.Font.FontStyle = "Bold"
         Next pf
         For Each pf In .PageFields
            If pf.CurrentPage <> "(All)" Then Range(pf.LabelRange, pf.LabelRange.Offset(0, 1)).Font.FontStyle = "Bold"
         Next pf
      End With

        
   Else
      Worksheets(strCurrentSheet).Activate
   End If  'not rngdata is nothing

   'Start of end of sub CreateHistoryPivotTable
   '        Range("A1").Select
   ActiveSheet.Columns("A:A").ColumnWidth = 5
   ActiveSheet.Columns("B:B").ColumnWidth = 13
   ActiveSheet.Columns("C:C").ColumnWidth = 16

   ActiveSheet.Calculate
ProcExit:
   On Error Resume Next
    
   '    Set rngData = Nothing
   Set rngHeaders = Nothing
   '    Application.Calculation = lngCalcSetting
   '    Application.EnableEvents = True
   '    Application.ScreenUpdating = True
   Exit Sub

ErrorHandler:
   strMsgTitle = "Unknown Error in Create History Data."
   strMsg = "Make sure your data and selection is OK, then try again."
   strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
   strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
   MsgBox strMsg, , strMsgTitle
   If Not rngData Is Nothing And Not rngHeaders Is Nothing Then
      If Intersect(rngData, rngHeaders) Is Nothing Or rngData.Rows.Count > 1 Then
         MsgBox "Select only cells from the row of headings," & vbCrLf & "not the column.", , "Not a valid range."
      Else
         MsgBox strMsg, , strMsgTitle
      End If
   Else
      '        Set rngData = Nothing
      '        strMsgTitle = "Unknown Error in Create History Data."
      '        strMsg = "Make sure your data and selection is OK, then try again."
      '        strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
      '        strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
      MsgBox strMsg, , strMsgTitle
   End If

   Set rngData = Nothing
   Set rngHeaders = Nothing
   'Application.Calculation = lngCalcSetting   'gh commented
   Application.ScreenUpdating = True
   Application.EnableEvents = True

End Sub    'CreateHistoryPivotTable

Sub FromTimeToDateTime()
   Dim dblMin As Double
   Dim dblMax As Double
   Dim mySeries As Series
   '    Dim strFirstDataCell As String
   Dim strFirstDataCellName As String
   Dim strXValues As String
   Dim seriesName As String
   Dim iDateTime As Long

   Application.ScreenUpdating = False
   Application.EnableEvents = False

   With ActiveSheet.PivotTables("ptECAM1")
      On Error Resume Next
      .PivotFields("Time").Orientation = xlHidden
      On Error GoTo 0
      .PivotFields("Daytype").CurrentPage = "(All)"

      With Worksheets("Data")
         iDateTime = .Range(.Range("C7"), .Range("C7").End(xlDown)).Cells.Count
      End With

      If iDateTime <= 32000 Or Val(Application.Version) >= 12 Then
         With ActiveSheet.PivotTables("ptECAM1").PivotFields("DateTime")
            .Orientation = xlRowField
            .Position = 1
            .Subtotals = Array(False, False, False, False, False, False, False, False, False, False, False, False)
            .AutoSort xlDescending, "DateTime"
         End With
      Else
         strMsg = "There are more timestamps than your version of Excel can put in a PivotTable."
         strMsg = strMsg & vbCrLf & "The time series history will use Time rather than DateTime "
         strMsg = strMsg & vbCrLf & "and the time axis will not be labeled."
         strMsgTitle = "Too Many Timestamps"
         MsgBox strMsg, , strMsgTitle
         With .PivotFields("Time")
            .Orientation = xlRowField
            .Position = 1
            .Subtotals = Array(False, False, False, False, False, False, False, False, False, False, False, False)
         End With
      End If

      With .PivotFields("Date")
         .Orientation = xlRowField
         .Position = 1
         .Subtotals = Array(False, False, False, False, False, False, False, False, False, False, False, False)
      End With
      On Error Resume Next
      .RowAxisLayout xlTabularRow
      On Error GoTo 0
   End With
    
   iptName = 1
   strFirstDataCellName = ActiveSheet.Name & "!pt" & iptName & "FirstDataCell"
   ActiveWorkbook.Names.Add Name:=strFirstDataCellName, RefersTo:=ActiveSheet.PivotTables("ptECAM1").DataBodyRange.Cells(0, 1)
    
   '    Application.ScreenUpdating = True
   '    Application.EnableEvents = True
End Sub   'FromTimeToDateTime

Sub DeleteExtraPivotItems(pf As PivotField)
   'gh 10/2/15 added error handling and suspend
   On Error GoTo ErrorHandler
   Const csProc As String = "DeleteExtraPivotItems"
   Dim iSeries As Integer
   Dim iFontSize As Integer
    
   With ActiveChart
      If .HasLegend = False Then
         .HasLegend = True
         .Legend.Font.Size = 8
      End If
      .Legend.Position = xlRight
      .Legend.Height = .Legend.Height - 1
      .Legend.Height = .Legend.Height + 1
      iFontSize = .Legend.Font.Size
      .Legend.Font.Size = 4
      For iSeries = .SeriesCollection.Count To pf.PivotItems.Count + 1 Step -1
         .Legend.LegendEntries(iSeries).LegendKey.Delete
      Next iSeries
      .Legend.Font.Size = iFontSize
      .Legend.Position = xlRight
   End With
ProcExit:
   On Error Resume Next
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   If err.Number = -2147467259 Then
      'has something to do with having more items than are on the legend
      Debug.Print err.Number & ":" & err.Description
      Resume Next
   Else
      Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
      'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
   End If
   Resume ProcExit
   Resume
    
End Sub


