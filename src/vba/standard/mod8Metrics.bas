Attribute VB_Name = "mod8Metrics"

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


Sub MetricsDaytypeOccupancySF()
' This sub creates a table using GETPIVOTDATA formulas to organize the output from 2 PivotTables, one for each MetricField.
'gh October 2015 added error handling and suspend

   'Called by UI

   'Calls PerSFmetricsRngData
   'Calls MetricsPivots("ptMetricsSF", "Daytype", "Occupancy")
   'Calls ptPageFieldsGeneral(ActiveSheet.PivotTables("ptECAM1"))
   'Calls ptPageFieldsGeneral(ActiveSheet.PivotTables("ptECAM2"))
   'Calls MetricsTable("ptMetricsSFDaytypeOccupancy", "Daytype", "Occupancy")
   'Calls ChartMetricsSF
   
On Error GoTo ErrorHandler
    Const csProc As String = "MetricsDaytypeOccupancySF"

    Dim strMsg As String
    Dim strMsgTitle As String
    Dim rngHeaders As Range
    Dim bLocalSuspend As Boolean

    bLocalSuspend = Not gbSuspended
    If Not gbSuspended Then Call SuspendStart
    'gh commented after adding suspend
'    lngCalcSetting = Application.Calculation
'    Application.Calculation = xlCalculationManual

    '    Application.ScreenUpdating = False
    If Not IsEcamWkb Then
        Call NotECAMworkbook
        GoTo ProcExit
    End If
    
'    If SheetExists("pt1") = False Then
'        Call SetupFirstPT
'    End If
    
    Call PerSFmetricsRngData

    If Not rngData Is Nothing Then

        If SheetExists("ptMetricsSFDaytypeOccupancy") = False Then
            Worksheets.Add
            ActiveSheet.Name = "ptMetricsSFDaytypeOccupancy"
        Else
            Worksheets("ptMetricsSFDaytypeOccupancy").Visible = True
            On Error Resume Next
            Worksheets("ptMetricsSFDaytypeOccupancy").PivotTables(2).TableRange2.Clear
            Worksheets("ptMetricsSFDaytypeOccupancy").PivotTables(1).TableRange2.Clear
            On Error GoTo ErrorHandler
        End If

        nPivots = 2
        Call MetricsPivots("ptMetricsSF", "Daytype", "Occupancy")

        Call ptPageFieldsGeneral(ActiveSheet.PivotTables("ptECAM1"))
        Call ptPageFieldsGeneral(ActiveSheet.PivotTables("ptECAM2"))

        ActiveSheet.Columns("B:Z").EntireColumn.AutoFit

        On Error Resume Next
        Application.DisplayAlerts = False
        Worksheets("MetricsPerSF").Delete
        Application.DisplayAlerts = True
        On Error GoTo ErrorHandler

        ThisWorkbook.Worksheets("MetricsPerSF").Copy Before:=Sheets(1)
        ActiveWindow.DisplayGridlines = False
        ActiveWorkbook.Worksheets("MetricsPerSF").Name = "MetricsPerSF"

        '        Call MetricsTableSF
        Call MetricsTable("ptMetricsSFDaytypeOccupancy", "Daytype", "Occupancy")
        Call ChartMetricsSF

        Worksheets("ptMetricsSFDaytypeOccupancy").Visible = xlVeryHidden

    Else

        strMsg = "There are no points normalized by square footage."
        strMsg = strMsg & vbCrLf & "Did you enter a square footage and map at least one point?"
        strMsg = strMsg & vbCrLf & "Building area and point mapping can be entered from the Definition of Points menu."
        strMsgTitle = "No Metrics created."
        MsgBox strMsg, , strMsgTitle

    End If

ProcExit:
    On Error Resume Next

    If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
    Application.Calculate   'gh needed?
'    Application.Calculation = lngCalcSetting
'
'    Application.ScreenUpdating = True
    Set rngData = Nothing
    Exit Sub    'PerSFmetrics

ErrorHandler:
    Set rngHeaders = Worksheets("Data").Range(Worksheets("Data").Range("C6"), Worksheets("Data").Range("C6").End(xlToRight))
    If Intersect(rngData, rngHeaders) Is Nothing Or rngData.Rows.Count > 1 Then
        MsgBox "Select only cells from the row of headings," & vbCrLf & "not the column.", , "Not a valid range."
    Else
        strMsgTitle = "Unknown Error in Watts per SF Metrics."
        strMsg = "Make sure your data and selection is OK, then try again."
        strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
        strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
        MsgBox strMsg, , strMsgTitle
    End If

    'Set rngData = Nothing
    Set rngHeaders = Nothing
    'Application.Calculation = lngCalcSetting
    'Application.ScreenUpdating = True
    Resume ProcExit
    Resume

End Sub    'PerSFmetrics

Sub PerSFmetricsRngData()
    Dim WS As Worksheet
    Dim cel As Range
    Application.ScreenUpdating = False

        Set rngData = Nothing
        Set WS = Worksheets("Data")
        For Each cel In WS.Range(WS.Range("D6"), WS.Range("D6").End(xlToRight))
            If Right(cel.Value, 5) = "perSF" Then
            If rngData Is Nothing Then
            Set rngData = cel
            Else
                Set rngData = Union(rngData, cel)
                End If
            End If
        Next cel
    Set WS = Nothing
    Set cel = Nothing
End Sub

Sub MetricsDaytypeOccupancyR()
'gh October 2015 added error handling and suspend

   'Called by UI

   'Calls MetricsPivots("ptMetrics", "Daytype", "Occupancy")
   'Calls ptPageFieldsGeneral(ActiveSheet.PivotTables("ptECAM1"))
   'Calls ptPageFieldsGeneral(ActiveSheet.PivotTables("ptECAM2"))
   'Calls MetricsTable("ptMetricsDaytypeOccupancy", "Daytype", "Occupancy")

On Error GoTo ErrorHandler
    Const csProc As String = "MetricsDaytypeOccupancyR"
    
    Dim rngHeaders As Range
    Dim bLocalSuspend As Boolean

    bLocalSuspend = Not gbSuspended
    If Not gbSuspended Then Call SuspendStart

    If Not IsEcamWkb Then
        Call NotECAMworkbook
        GoTo ProcExit
    End If
    
    Worksheets("Data").Activate
    Application.ScreenUpdating = True
    UserForm8LPdata.Show

    If Not rngData Is Nothing Then
        On Error GoTo ErrorHandler
        Application.ScreenUpdating = False

        If SheetExists("ptMetricsDaytypeOccupancy") = False Then
            Worksheets.Add
            ActiveSheet.Name = "ptMetricsDaytypeOccupancy"
        Else
            Worksheets("ptMetricsDaytypeOccupancy").Visible = True
            On Error Resume Next
            Worksheets("ptMetricsDaytypeOccupancy").PivotTables(2).TableRange2.Clear
            Worksheets("ptMetricsDaytypeOccupancy").PivotTables(1).TableRange2.Clear
            On Error GoTo ErrorHandler
        End If

        nPivots = 2
        Call MetricsPivots("ptMetrics", "Daytype", "Occupancy")
        Call ptPageFieldsGeneral(ActiveSheet.PivotTables("ptECAM1"))
        Call ptPageFieldsGeneral(ActiveSheet.PivotTables("ptECAM2"))

        ActiveSheet.Columns("B:Z").EntireColumn.AutoFit

        On Error Resume Next
        
        Application.DisplayAlerts = False
        Worksheets("MetricsDaytypeOccupancy").Delete
        'gh commented
        'Application.DisplayAlerts = True
        On Error GoTo ErrorHandler

        ThisWorkbook.Worksheets("MetricsDaytypeOccupancy").Copy Before:=Sheets(1)
        ActiveWindow.DisplayGridlines = False
        ActiveWorkbook.Worksheets("MetricsDaytypeOccupancy").Name = "MetricsDaytypeOccupancy"

        Call MetricsTable("ptMetricsDaytypeOccupancy", "Daytype", "Occupancy")

        Application.Calculate
        'gh commented after adding suspend code
        'Application.Calculation = lngCalcSetting
    End If
    
ProcExit:
    On Error Resume Next
    Set rngData = Nothing
    If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
    Exit Sub    'MetricsDaytypeOccupancy

ErrorHandler:
    '*gh this seems dangerous. can cause error
    Set rngHeaders = Worksheets("Data").Range(Worksheets("Data").Range("C6"), Worksheets("Data").Range("C6").End(xlToRight))
    If Intersect(rngData, rngHeaders) Is Nothing Or rngData.Rows.Count > 1 Then
        MsgBox "Select only cells from the row of headings," & vbCrLf & "not the column.", , "Not a valid range."
    Else
        strMsgTitle = "Unknown Error in Daytype and Occupancy Metrics."
        strMsg = "Make sure your data and selection is OK, then try again."
        strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
        strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
        MsgBox strMsg, , strMsgTitle
    End If

    'Set rngData = Nothing
    Set rngHeaders = Nothing
    'Application.Calculation = lngCalcSetting
    'Application.ScreenUpdating = True
    Resume ProcExit
    Resume

End Sub    'MetricsDaytypeOccupancy

Sub MetricsDaytypeMonthYrB()
'gh October 2015 added error handling and suspend
On Error GoTo ErrorHandler
    Const csProc As String = "MetricsDaytypeMonthYrB"
    
    Dim rngHeaders As Range
    Dim bLocalSuspend As Boolean

    bLocalSuspend = Not gbSuspended
    If Not gbSuspended Then Call SuspendStart
    'lngCalcSetting = Application.Calculation
    'Application.Calculation = xlCalculationManual
    If Not IsEcamWkb Then
        Call NotECAMworkbook
        GoTo ProcExit
    End If
    
    Worksheets("Data").Activate
    Application.ScreenUpdating = True
    UserForm8LPdata.Show

    If Not rngData Is Nothing Then
        On Error GoTo ErrorHandler
        Application.ScreenUpdating = False

'        If SheetExists("pt1") = False Then
'            Call SetupFirstPT
'        End If

        If SheetExists("ptMetricsDaytypeMonthYr") = False Then
            Worksheets.Add
            ActiveSheet.Name = "ptMetricsDaytypeMonthYr"
        Else
            Worksheets("ptMetricsDaytypeMonthYr").Visible = True
            On Error Resume Next
            Worksheets("ptMetricsDaytypeMonthYr").PivotTables(1).TableRange2.Clear
            On Error GoTo ErrorHandler
        End If

        nPivots = 1
'        Call MetricsPivots2("Daytype", "MonthYr")
        Call MetricsPivots("ptMetrics", "Daytype", "MonthYr")

        Call ptPageFieldsGeneral(ActiveSheet.PivotTables("ptECAM1"))
        ActiveSheet.Columns("B:Z").EntireColumn.AutoFit
        
        Application.Calculate
        'Application.Calculation = lngCalcSetting
    End If
    
ProcExit:
    On Error Resume Next
    Set rngData = Nothing
    If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
    Exit Sub 'MetricsDaytypeMonthYrB

ErrorHandler:
    'gh dangerous, can cause error
    Set rngHeaders = Worksheets("Data").Range(Worksheets("Data").Range("C6"), Worksheets("Data").Range("C6").End(xlToRight))
    If Intersect(rngData, rngHeaders) Is Nothing Or rngData.Rows.Count > 1 Then
        MsgBox "Select only cells from the row of headings," & vbCrLf & "not the column.", , "Not a valid range."
    Else
        strMsgTitle = "Unknown Error in Daytype and Occupancy Metrics."
        strMsg = "Make sure your data and selection is OK, then try again."
        strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
        strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
        MsgBox strMsg, , strMsgTitle
    End If

    'Set rngData = Nothing
    Set rngHeaders = Nothing
    'Application.Calculation = lngCalcSetting
    'Application.ScreenUpdating = True
    Resume ProcExit

End Sub    'MetricsDaytypeMonthYrB

Sub MetricsOccupancyMonthYrB()
'gh October 2015 added error handling and suspend
On Error GoTo ErrorHandler
    Const csProc As String = "MetricsOccupancyMonthYrB"
    
    Dim rngHeaders As Range
    Dim bLocalSuspend As Boolean

    bLocalSuspend = Not gbSuspended
    If Not gbSuspended Then Call SuspendStart
    If Not IsEcamWkb Then
        Call NotECAMworkbook
        GoTo ProcExit
    End If

    Worksheets("Data").Activate
    Application.ScreenUpdating = True
    UserForm8LPdata.Show

    If Not rngData Is Nothing Then
        On Error GoTo ErrorHandler
        Application.ScreenUpdating = False

'        If SheetExists("pt1") = False Then
'            Call SetupFirstPT
'        End If

        If SheetExists("ptMetricsOccupancyMonthYr") = False Then
            Worksheets.Add
            ActiveSheet.Name = "ptMetricsOccupancyMonthYr"
        Else
            Worksheets("ptMetricsOccupancyMonthYr").Visible = True
            On Error Resume Next
            Worksheets("ptMetricsOccupancyMonthYr").PivotTables(1).TableRange2.Clear
            On Error GoTo ErrorHandler
        End If

        nPivots = 1
'        Call MetricsPivots2("Occupancy", "MonthYr")
        Call MetricsPivots("ptMetrics", "Occupancy", "MonthYr")
        Call ptPageFieldsGeneral(ActiveSheet.PivotTables("ptECAM1"))
        ActiveSheet.Columns("B:Z").EntireColumn.AutoFit
        
        Application.Calculate
        'Application.Calculation = lngCalcSetting
    End If
    
ProcExit:
    On Error Resume Next
    Set rngData = Nothing
    If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)

    Exit Sub 'MetricsOccupancyMonthYrB

ErrorHandler:
    'gh bad practice can cause error
    Set rngHeaders = Worksheets("Data").Range(Worksheets("Data").Range("C6"), Worksheets("Data").Range("C6").End(xlToRight))
    If Intersect(rngData, rngHeaders) Is Nothing Or rngData.Rows.Count > 1 Then
        MsgBox "Select only cells from the row of headings," & vbCrLf & "not the column.", , "Not a valid range."
    Else
        strMsgTitle = "Unknown Error in Daytype and Occupancy Metrics."
        strMsg = "Make sure your data and selection is OK, then try again."
        strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
        strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
        MsgBox strMsg, , strMsgTitle
    End If

    'Set rngData = Nothing
    Set rngHeaders = Nothing
    'Application.Calculation = lngCalcSetting
    'Application.ScreenUpdating = True
    Resume ProcExit
    Resume
    
End Sub    'MetricsOccupancyMonthYrB

Sub MAPEbase(Optional strAutomate As Variant = "Manual")
   Dim strMsg As String
   If SheetExistsPartial("BaseSumry") Then
      Call MAPE("Baseline", strAutomate)
   Else
      If strAutomate <> "Automate" Then
         strMsg = "BaseSumry worksheet not available"
         strMsg = strMsg & vbCrLf & "MAPE cannot be calculated."
         MsgBox "Baseline Summary unavailable", vbOKOnly, strMsg
      End If
   End If
End Sub

Sub MAPEpost(Optional strAutomate As Variant = "Manual")
   Dim strMsg As String
   If SheetExistsPartial("PostSumry") Then
      Call MAPE("Post Period", strAutomate)
   Else
      If strAutomate <> "Automate" Then
         strMsg = "PostSumry worksheet not available"
         strMsg = strMsg & vbCrLf & "MAPE cannot be calculated."
         MsgBox "Post Summary unavailable", vbOKOnly, strMsg
      End If
   End If
End Sub

Sub MAPE(strPeriod As String, Optional strAutomate As Variant = "Manual")
   On Error GoTo ErrorHandler
   Const csProc As String = "MAPE"
   
   Dim rngPT As Range
   Dim iFldCount As Integer
   Dim bLocalSuspend As Boolean
   Dim rngModeled As Range
   Dim rngHeaders As Range

   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart
   If Not IsEcamWkb Then
      Call NotECAMworkbook
      GoTo ProcExit
   End If
   
   If strAutomate <> "Automate" Then
      Worksheets("Data").Activate
      Application.ScreenUpdating = True
      UserForm8_MAPE.Show
   Else
      If strNrmlzBillingData <> "NrmlzBillingData" Then
'          Set rngData = Worksheets("Data").Range("W6:X6")
          Set rngData = Worksheets("Data").Range("W6")
      Else
         Set rngData = Worksheets("Data").Range("Y6")
      End If
      With Worksheets("Data")
         Set rngHeaders = .Range(.Range("C6"), .Range("C6").End(xlToRight))
         Set rngModeled = rngHeaders.Find(rngData.Value & " Modeled")
         Set rngData = Union(rngData, rngModeled)
      End With
   End If

   If Not rngData Is Nothing Then
      On Error GoTo ErrorHandler
      Application.ScreenUpdating = False

      If SheetExists("MAPE" & Left(strPeriod, 4)) = False Then
         Worksheets.Add
         ActiveSheet.Name = "MAPE" & Left(strPeriod, 4)
      Else
         Worksheets("MAPE" & Left(strPeriod, 4)).Visible = True
         Worksheets("MAPE" & Left(strPeriod, 4)).Activate
         On Error Resume Next
         Worksheets("MAPE" & Left(strPeriod, 4)).PivotTables(1).TableRange2.Clear
         On Error GoTo ErrorHandler
      End If
   
      Set rngPT = Range("B26")

      ActiveWorkbook.Worksheets("pt1").PivotTables(1).PivotCache.CreatePivotTable TableDestination:=rngPT, TableName:="ptECAM1"
      
      With ActiveSheet.PivotTables("ptECAM1")
         .RowAxisLayout xlTabularRow
         .ShowValuesRow = True
         With .PivotFields("MonthYr")
            .Orientation = xlRowField
            .Position = 1
         End With
         For Each cel In rngData
            .AddDataField .PivotFields(cel.Value), "Avg " & cel.Value, xlAverage
            .PivotFields("Avg " & cel.Value).NumberFormat = "0.00"
         Next cel
      End With
      Call ptPageFieldsGeneral(ActiveSheet.PivotTables("ptECAM1"))
      With ActiveSheet.PivotTables("ptECAM1")
         .PivotFields("DateRng").ClearAllFilters
         .PivotFields("DateRng").CurrentPage = strPeriod
         .ColumnGrand = False
         iFldCount = .PivotFields("MonthYr").DataRange.Count
      End With
      
      With Range(Range("E28"), Range("E27").Offset(iFldCount, 0))
         .FormulaR1C1 = "=ABS(RC[-2]-RC[-1])/RC[-2]"
         .NumberFormat = "0.00%"
      End With
      With Range("E27")
         .Value = "% diff."
         .Font.Bold = True
         .HorizontalAlignment = xlRight
      End With
      With Range("E27").Offset(iFldCount + 1, 0)
         .FormulaR1C1 = "=AVERAGE(R[-" & iFldCount & "]C:R[-1]C)"
         .Font.Size = 14
         .Font.Bold = True
      End With
      ActiveWorkbook.Names.Add "MAPE" & Left(strPeriod, 4), RefersTo:=Range("E27").Offset(iFldCount + 1, 0).Value
   End If
   
   Call TabColorsMandV
   Call OrderMandVsheets

ProcExit:
   On Error Resume Next
   Set rngData = Nothing
   Set rngModeled = Nothing
   Set rngHeaders = Nothing
   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   Exit Sub 'MAPE

ErrorHandler:
   'gh dangerous, can cause error
   Set rngHeaders = Worksheets("Data").Range(Worksheets("Data").Range("C6"), Worksheets("Data").Range("C6").End(xlToRight))
   If Intersect(rngData, rngHeaders) Is Nothing Or rngData.Rows.Count > 1 Then
      MsgBox "Select only cells from the row of headings," & vbCrLf & "not the column.", , "Not a valid range."
   Else
      strMsgTitle = "Unknown Error in MAPE."
      strMsg = "Make sure your data and selection is OK, then try again."
      strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
      strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
      MsgBox strMsg, , strMsgTitle
   End If

   'Set rngData = Nothing
'   Set rngHeaders = Nothing
   'Application.Calculation = lngCalcSetting
   'Application.ScreenUpdating = True
   Resume ProcExit
   Resume
End Sub    'MAPE

Sub Benchmarks()

   Dim WS As Worksheet
   Dim WSreport As Worksheet
   Dim strWSname As String
   Dim strWSsumryName As String
   Dim strWSannualName As String
   Dim strDepVar As String
   Dim strMeasureShort As String
   Dim iPeriod As Integer
   Dim strWSprefix As String
   Dim pvtTable As PivotTable
   Dim celRef As Range
   Dim iPvtTable As Integer
   Dim strMsg As String
   Dim dblWattsMultiplier As Double
   Dim dblBtuMultiplier As Double
   Dim numPts As Integer
   Dim MaxWperSF As Double
   Dim TempAtMaxWperSF As Single
   Dim ModelMaxWperSF As Double
   Dim ModelBaseloadWperSF As Double
   Dim dWdThtg As Double
   Dim dWdTclg As Double
   Dim rngSum As Range
   Dim rngSumDays As Range

   'Check to see if points have been defined and models created.
   If NameExists("BldgArea") Then
      iBldgArea = Evaluate(ActiveWorkbook.Names("BldgArea").RefersTo)
   Else
      strMsg = "The building area needs to be input before this report can be provided."
      strMsg = strMsg & vbCrLf & vbCrLf & "If they haven't been created, a baseline model and/or a post model"
      strMsg = strMsg & vbCrLf & "will need to be created before this report can be provided."
      iBldgArea = Application.InputBox(Prompt:="Enter the building area in square feet.", Title:="Input Building Area", Type:=1)
      If iBldgArea < 10 Then GoTo ProcExit
      ActiveWorkbook.Names.Add "BldgArea", RefersTo:=iBldgArea
      If Not SheetExistsPartial("BaseBy") And Not SheetExistsPartial("PostBy") Then GoTo ProcExit
   End If
      
   If Not SheetExistsPartial("BaseBy") And Not SheetExistsPartial("PostBy") Then
      strMsg = "A baseline model and/or a post model needs to be created before this report can be provided."
      MsgBox strMsg, vbOKOnly, "Need Energy Model to be Created"
      GoTo ProcExit
   End If
   
   If NameExists("mvDaytypeOrOccupancy") Then
      strMV_DaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").RefersTo)
   Else
      strMsg = "A baseline model and/or a post model needs to be created before this report can be provided."
      MsgBox strMsg, vbOKOnly, "Need Energy Model to be Created"
      GoTo ProcExit
   End If
   
   strNrmlzBillingData = Evaluate(ActiveWorkbook.Names("strNrmlzBillingData").RefersTo)

   If SheetExists("BenchmarksReport") Then
      Application.DisplayAlerts = False
      Worksheets("BenchmarksReport").Delete
      Application.DisplayAlerts = True
   End If
   Worksheets.Add
   ActiveSheet.Name = "BenchmarksReport"
   
   Range("A4").Value = "Baseline, Actual Weather"
   Range("A5").Value = "Baseline, Typical Weather"
   Range("A6").Value = "Reporting Period, Actual Weather"
   Range("A7").Value = "Reporting Period, Typical Weather"
   Range("B3").Value = "kWh/sf/year"
   Range("C3").Value = "kBtu/sf/year"

   dblBtuMultiplier = 1
   
   For iPeriod = 1 To 2
      If iPeriod = 1 Then
         strWSprefix = "BaseBy"
         Range("A1").Offset(10 * iPeriod, 0).Value = "Baseline"
      Else
         strWSprefix = "PostBy"
         Range("A1").Offset(10 * iPeriod, 0).Value = "Reporting Period"
      End If
      
      strWSname = SheetNameFromPartial(strWSprefix)
      strWSsumryName = SheetNameFromPartial(Left(strWSprefix, 4) & "Sumry")
      strWSannualName = SheetNameFromPartial("Nrmlz" & Left(strWSprefix, 4))
      If strNrmlzBillingData = "NrmlzBillingData" Then strWSannualName = SheetNameFromPartial("Nrmlz" & Left(strWSprefix, 4) & "Monthly")
      If Len(strWSname) > 6 Then
         Set celRef = Worksheets(strWSname).PivotTables(1).PageRange.Cells(Worksheets(strWSname).PivotTables(1).PageRange.Cells.Count)
         strDepVar = celRef.Offset(3, 1).Value

         If Right(strDepVar, 3) = "_kW" Then
            strMeasureDefined = "kW"
            dblBtuMultiplier = 3412.1412
         End If
         If Right(strDepVar, 4) = "_kWh" Then
            strMeasureDefined = "kWh"
            dblBtuMultiplier = 3412.1412
         End If
         If Right(strDepVar, 5) = "_th/hr" Then
            strMeasureDefined = "thermsPerDay"
            dblBtuMultiplier = 100000
         End If
         If Right(strDepVar, 3) = "_th" Then
            strMeasureDefined = "therms"
            dblBtuMultiplier = 100000
         End If
         
         If dblBtuMultiplier = 1 Then
            strMsg = "The units of the energy measure need to be determined."
            strMsg = strMsg & vbCrLf & "Please select the units for the measure as it was in your original data."
            MsgBox strMsg, vbOKOnly, "Unknown Energy Measure Units"
            UserFormBenchmarkEnergyUnits.Show
         End If
         If strMeasureDefined = "NA" Then GoTo ProcExit
      
         If strMeasureDefined = "kW" Then dblBtuMultiplier = 3.4121412
         If strMeasureDefined = "kWh" Then dblBtuMultiplier = 3.4121412
         If strMeasureDefined = "thermsPerHour" Then dblBtuMultiplier = 100
         If strMeasureDefined = "thermsPerDay" Then dblBtuMultiplier = 100
         If strMeasureDefined = "therms" Then dblBtuMultiplier = 100
         
         If strNrmlzBillingData = "NrmlzBillingData" Then  'Model is monthly billing data
            If SheetExists(strWSsumryName) Then
               With Worksheets(strWSsumryName)
                  If .PivotTables(1).RowRange.Cells.Count >= 12 Then
                     Set rngSum = .Range(.PivotTables(1).RowRange.Columns(1).Cells(.PivotTables(1).RowRange.Rows.Count), .PivotTables(1).RowRange.Columns(1).Cells(.PivotTables(1).RowRange.Rows.Count - 11))
                     Set rngSumDays = rngSum.Offset(0, 10)
                     Set rngSum = rngSum.Offset(0, 12)
                     If strMeasureDefined = "kW" Then strMeasureDefined = "kWh"
                     If strMeasureDefined = "kWh" Then
                        Range("B2").Offset(2 * iPeriod, 0).Value = 365 / Application.WorksheetFunction.Sum(rngSumDays) * Application.WorksheetFunction.Sum(rngSum) / iBldgArea
                        Range("C2").Offset(2 * iPeriod, 0).Value = dblBtuMultiplier * Range("B2").Offset(2 * iPeriod, 0).Value
                     End If
                     If Left(strMeasureDefined, 6) = "therms" Then
                        Range("C2").Offset(2 * iPeriod, 0).Value = dblBtuMultiplier * 365 / Application.WorksheetFunction.Sum(rngSumDays) * Application.WorksheetFunction.Sum(rngSum) / iBldgArea
                     End If
                  End If
               End With
            End If
         Else  'i.e. strNrmlzBillingData <> "NrmlzBillingData"
            If strMV_DaytypeOrOccupancy = "Dtype" Then  'Model is Daily data
               If SheetExists(strWSsumryName) Then
                  With Worksheets(strWSsumryName)
                     If .PivotTables(1).RowRange.Cells.Count >= 350 Then
                        Set rngSum = .Range(.PivotTables(1).RowRange.Columns(1).Cells(.PivotTables(1).RowRange.Rows.Count), .PivotTables(1).RowRange.Columns(1).Cells(.PivotTables(1).RowRange.Rows.Count - Application.WorksheetFunction.Min(364, .PivotTables(1).RowRange.Rows.Count - 2)))
                        '                        Set rngSumDays = rngSum.Offset(0, 10)
                        Set rngSum = rngSum.Offset(0, 3)
                        If strMeasureDefined = "kWh" Then
                           Range("B2").Offset(2 * iPeriod, 0).Value = 365 / rngSum.Cells.Count * Application.WorksheetFunction.Sum(rngSum) / iBldgArea
                           Range("C2").Offset(2 * iPeriod, 0).Value = dblBtuMultiplier * Range("B2").Offset(2 * iPeriod, 0).Value
                        End If
                        If strMeasureDefined = "kW" Then
                           Range("B2").Offset(2 * iPeriod, 0).Value = 24 * 365 / rngSum.Cells.Count * Application.WorksheetFunction.Sum(rngSum) / iBldgArea
                           Range("C2").Offset(2 * iPeriod, 0).Value = dblBtuMultiplier * Range("B2").Offset(2 * iPeriod, 0).Value
                        End If
                        If strMeasureDefined = "therms" Then
                           Range("C2").Offset(2 * iPeriod, 0).Value = dblBtuMultiplier * 365 / rngSum.Cells.Count * Application.WorksheetFunction.Sum(rngSum) / iBldgArea
                        End If
                        If strMeasureDefined = "thermsPerHour" Then
                           Range("C2").Offset(2 * iPeriod, 0).Value = 24 * dblBtuMultiplier * 365 / rngSum.Cells.Count * Application.WorksheetFunction.Sum(rngSum) / iBldgArea
                        End If
                     End If
                  End With
               End If
            Else 'i.e. strMV_DaytypeOrOccupancy="Occ" so Model is Hourly data
               If SheetExists(strWSsumryName) Then
                  With Worksheets(strWSsumryName)
                     If .PivotTables(1).RowRange.Cells.Count >= 7900 Then
                        Set rngSum = .Range(.PivotTables(1).RowRange.Columns(1).Cells(.PivotTables(1).RowRange.Rows.Count), .PivotTables(1).RowRange.Columns(1).Cells(.PivotTables(1).RowRange.Rows.Count - Application.WorksheetFunction.Min(8759, .PivotTables(1).RowRange.Rows.Count - 2)))
                        '                        Set rngSumDays = rngSum.Offset(0, 10)
                        Set rngSum = rngSum.Offset(0, 3)
                        If strMeasureDefined = "kWh" Then
                           Range("B2").Offset(2 * iPeriod, 0).Value = 8760 / rngSum.Cells.Count * Application.WorksheetFunction.Sum(rngSum) / iBldgArea
                           Range("C2").Offset(2 * iPeriod, 0).Value = dblBtuMultiplier * Range("B2").Offset(2 * iPeriod, 0).Value
                        End If
                        If strMeasureDefined = "kW" Then
                           Range("B2").Offset(2 * iPeriod, 0).Value = 8760 / rngSum.Cells.Count * Application.WorksheetFunction.Sum(rngSum) / iBldgArea
                           Range("C2").Offset(2 * iPeriod, 0).Value = dblBtuMultiplier * Range("B2").Offset(2 * iPeriod, 0).Value
                        End If
                        If strMeasureDefined = "therms" Then
                           Range("C2").Offset(2 * iPeriod, 0).Value = dblBtuMultiplier * 8760 / rngSum.Cells.Count * Application.WorksheetFunction.Sum(rngSum) / iBldgArea
                        End If
                        If strMeasureDefined = "thermsPerDay" Then
                           Range("C2").Offset(2 * iPeriod, 0).Value = 1 / 24 * dblBtuMultiplier * 8760 / rngSum.Cells.Count * Application.WorksheetFunction.Sum(rngSum) / iBldgArea
                        End If
                     End If  '.PivotTables(1).RowRange.Cells.Count >= 7900
                  End With  'Worksheets(strWSsumryName)
               End If  'SheetExists(strWSsumryName)
            End If  'strMV_DaytypeOrOccupancy = "Dtype"
            
         End If  'strNrmlzBillingData = "NrmlzBillingData"

         If SheetExists(strWSannualName) Then
            With Worksheets(strWSannualName)
               If strMeasureDefined = "kW" Or strMeasureDefined = "kWh" Then
                  Range("B3").Offset(2 * iPeriod, 0).Value = .Range("E6").Offset(iPeriod, 0).Value / iBldgArea
                  Range("C3").Offset(2 * iPeriod, 0).Value = dblBtuMultiplier * Range("B3").Offset(2 * iPeriod, 0).Value
               End If
               If Left(strMeasureDefined, 6) = "therms" Then
                  Range("C3").Offset(2 * iPeriod, 0).Value = dblBtuMultiplier * .Range("E6").Offset(iPeriod, 0).Value / iBldgArea
               End If
            End With
         End If  'SheetExists(strWSannualName)

         'Calculate various W per SF values if measure is kW or kWh and model intervals are hourly
         If strMV_DaytypeOrOccupancy = "Occ" And Left(strMeasureDefined, 2) = "kW" Then
            With Worksheets(strWSname)
               Range("A2").Offset(10 * iPeriod, 0).Value = "# points"
               Range("A3").Offset(10 * iPeriod, 0).Value = "Maximum W/sf"
               '               Range("A4").Offset(10 * iPeriod, 0).Value = "OAT at Max W/sf"
               Range("A4").Offset(10 * iPeriod, 0).Value = "Modeled Max W/sf"
               Range("A5").Offset(10 * iPeriod, 0).Value = "Modeled Base W/sf"
               Range("A6").Offset(10 * iPeriod, 0).Value = ChrW(916) & "W/sf per " & ChrW(916) & "temp, heating"
               Range("A7").Offset(10 * iPeriod, 0).Value = ChrW(916) & "W/sf per " & ChrW(916) & "temp, cooling"

               For iPvtTable = 1 To .PivotTables.Count
                  Set pvtTable = .PivotTables("ptECAM" & iPvtTable)
                  Set celRef = pvtTable.PageRange.Cells(pvtTable.PageRange.Cells.Count)

                  numPts = celRef.Offset(-15, 0)
                  MaxWperSF = 1000 * Application.WorksheetFunction.Max(pvtTable.DataBodyRange.Columns(2)) / iBldgArea
                  '                  TempAtMaxWperSF = Application.WorksheetFunction.Index(pvtTable.DataBodyRange.Columns(1), Application.WorksheetFunction.Match(Application.WorksheetFunction.Max(pvtTable.DataBodyRange.Columns(2)), pvtTable.DataBodyRange.Columns(2)), 0)
                  ModelMaxWperSF = 1000 * celRef.Offset(-24, 10) / iBldgArea
                  ModelBaseloadWperSF = 1000 * celRef.Offset(-26, 10) / iBldgArea
                  dWdThtg = 1000 * celRef.Offset(-24, 1) / iBldgArea
                  dWdTclg = 1000 * celRef.Offset(-24, 3) / iBldgArea

                  Range("A1").Offset(10 * iPeriod, iPvtTable).Value = celRef
                  Range("A2").Offset(10 * iPeriod, iPvtTable).Value = numPts
                  Range("A3").Offset(10 * iPeriod, iPvtTable).Value = MaxWperSF
                  '                  Range("A4").Offset(10 * iPeriod, iPvtTable).Value = TempAtMaxWperSF
                  Range("A4").Offset(10 * iPeriod, iPvtTable).Value = ModelMaxWperSF
                  Range("A5").Offset(10 * iPeriod, iPvtTable).Value = ModelBaseloadWperSF
                  If Len(celRef.Offset(-33, 1).Value) > 1 Then Range("A6").Offset(10 * iPeriod, iPvtTable).Value = dWdThtg
                  If Len(celRef.Offset(-33, 3).Value) > 1 Then Range("A7").Offset(10 * iPeriod, iPvtTable).Value = dWdTclg
               Next iPvtTable
            End With
         Else
            Range("A1").Value = "Values for Watts per SF are not provided since models are not hourly."
         End If
      End If
   Next iPeriod
   
   Range("B3:C3").Font.Bold = True
   Range("B4:C7").NumberFormat = "0.0"
   
   Range("B11:AZ11").HorizontalAlignment = xlRight
   Range("B21:AZ21").HorizontalAlignment = xlRight
   Range("A11:AZ11").Font.Bold = True
   Range("A21:AZ21").Font.Bold = True
   Range("A12:AZ12").NumberFormat = "#,##0"
   Range("A22:AZ22").NumberFormat = "#,##0"
   Range("A13:AZ16").NumberFormat = "0.0"
   Range("A23:AZ26").NumberFormat = "0.0"
   Range("A17:AZ18").NumberFormat = "0.000"
   Range("A27:AZ28").NumberFormat = "0.000"
  
   Columns("A").ColumnWidth = 32
   Columns("B:AZ").ColumnWidth = 12

ProcExit:

   Set WS = Nothing
   Set WSreport = Nothing
   Set rngSum = Nothing
   Set rngSumDays = Nothing
End Sub
