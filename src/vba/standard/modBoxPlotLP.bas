Attribute VB_Name = "modBoxPlotLP"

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

Dim rngFirstHeaderCel As Range
Dim numFields As Integer

Sub BoxPlotLP()
'gh 10/2/15 added error handling and suspend
On Error GoTo ErrorHandler
    Const csProc As String = "BoxPlotLP"
    Dim rng As Range
    Dim bLocalSuspend As Boolean

    bLocalSuspend = Not gbSuspended
    If Not gbSuspended Then Call SuspendStart
        
    'Application.ScreenUpdating = False

    Call CreateBoxPlotPT("ptBoxPlotLP")
    If Not IsEcamWkb Or gbCancel Then
        gbCancel = False
        GoTo ProcExit
    End If
    Call DataSummaryPivotTable

'    Application.ScreenUpdating = False
'    lngCalcSetting = Application.Calculation
'    Application.Calculation = xlCalculationManual

    Call BoxPlotData
    Set rng = Range(rngFirstHeaderCel.Offset(-1, 0), rngFirstHeaderCel.Offset(6, numFields))
    Call BoxPlotChart(rng)
    Call BoxPlotMinMax
    Call BoxPlotMinMaxFormat
    Call BoxPlotMedianAvg
    Call FormatChartStandard
    Call BoxPlotChartCleanup

    ActiveSheet.Range("A1").Select
ProcExit:
    On Error Resume Next
    Set rngFirstHeaderCel = Nothing
    Set rngData = Nothing
    '    Application.Calculate
    
    If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
'    Application.Calculation = lngCalcSetting
'    Application.ScreenUpdating = True
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
    'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
    Resume ProcExit

End Sub

Sub CreateBoxPlotPT(WkshtName As String)
'gh 10/2/15 added error handling and suspend
On Error GoTo ErrorHandler
    Const csProc As String = "CreateBoxPlotPT"
    Dim cel As Range
    Dim strTitle1 As String
    Dim strTitle2 As String
    Dim strMsg As String
    Dim strMsgTitle As String
    Dim rngHeaders As Range
    Dim bLocalSuspend As Boolean

    bLocalSuspend = Not gbSuspended
    If Not gbSuspended Then Call SuspendStart

'    Application.ScreenUpdating = False
'    'gh why are the lines below commented?
'    lngCalcSetting = Application.Calculation
'    Application.Calculation = xlCalculationManual

'   If SheetExists("pt1") = False Then
'      Call SetupFirstPT
'   Else
'      gbIsECAM = True
'   End If
   If SheetExists("pt1") = True Then gbIsECAM = True

    If Not gbIsECAM Then
        GoTo ProcExit
    End If
    strCurrentSheet = ActiveSheet.Name
    Worksheets("Data").Activate
    Application.ScreenUpdating = True

    If rngData Is Nothing Then
        UserForm8LPdata.Show
    End If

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
                    strMsgTitle = "Unknown Error in " & csProc & "."
                    strMsg = "Make sure your data and selection is OK, then try again."
                    strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
                    strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
                    MsgBox strMsg, , strMsgTitle
                    gbCancel = True
                    GoTo ProcExit
                End If
            End If
        End If

        Application.ScreenUpdating = False
        If SheetExists(WkshtName) = False Then
            Worksheets.Add
            ActiveSheet.Name = WkshtName
            ActiveWindow.DisplayGridlines = False
        Else
            On Error Resume Next
            Worksheets(WkshtName).Visible = True
            Worksheets(WkshtName).Activate
            Worksheets(WkshtName).ChartObjects(1).Delete
            Worksheets(WkshtName).PivotTables(1).TableRange2.Clear
            '        Worksheets(WkshtName).Visible = xlVeryHidden
            On Error GoTo ErrorHandler
        End If

        ActiveWorkbook.Worksheets("pt1").PivotTables(1).PivotCache. _
                CreatePivotTable TableDestination:=Worksheets(WkshtName).Range("B26"), _
                                 TableName:="ptECAM1"    ', DefaultVersion:=xlPivotTableVersion10

        With ActiveSheet.PivotTables("ptECAM1")
            .ColumnGrand = False
            .HasAutoFormat = False
            .RowGrand = False
            On Error Resume Next
            .RowAxisLayout xlTabularRow
            On Error GoTo 0
        End With

        With ActiveSheet.PivotTables("ptECAM1")
'            For Each pf In .PivotFields
'                If Right(pf.Name, 6) = "Status" Then
'                    If iCount < 10 Then
'                        If pf.Orientation = xlHidden Then pf.Orientation = xlPageField
'                        iCount = iCount + 1
'                    End If
'                End If
'            Next pf
'
'            .PivotFields("TempRng").Orientation = xlPageField
'            .PivotFields("1degBin").Orientation = xlPageField
'            .PivotFields("1degBin").AutoSort xlDescending, "1degBin"
'            .PivotFields("5degBin").Orientation = xlPageField
'            .PivotFields("5degBin").AutoSort xlDescending, "5degBin"
'            .PivotFields("Holiday").Orientation = xlPageField
'            '    .PivotFields("Occupancy").Orientation = xlPageField
'            .PivotFields("Daytype").Orientation = xlPageField
'            .PivotFields("Weekday").Orientation = xlPageField
'            '    .PivotFields("Hour").Orientation = xlPageField
'            .PivotFields("MonthYr").Orientation = xlPageField
'            On Error Resume Next
'            .PivotFields("MonthYr").NumberFormat = "mmm yyyy"
'            On Error GoTo ErrorHandler
'            .PivotFields("Month").Orientation = xlPageField
'            .PivotFields("Year").Orientation = xlPageField

            .PivotFields("Date").Orientation = xlRowField

            .PivotFields("Time").Orientation = xlColumnField
            .PivotFields("Time").NumberFormat = "h:mm AM/PM"
        End With
        
        Call ptPageFieldsGeneral(ActiveSheet.PivotTables("ptECAM1"))
        Call SetPivotItemsPositions(ActiveSheet.PivotTables("ptECAM1"))

        Worksheets(WkshtName).Activate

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
                strMsgTitle = "Too many points for a Box Plot Load Profile"
                strMsg = "Box Plot Load Profiles can only use one data point."
                strMsg = strMsg & vbCrLf & "The chart will not be created.  To create a Box Plot Load Profile,"
                strMsg = strMsg & vbCrLf & "start again but just select a single data point header."
            End If
        End With
        '''''''''''''''''''
        Columns("B:B").EntireColumn.ColumnWidth = 21
        Columns("C:C").EntireColumn.ColumnWidth = 11

    Else
        Worksheets(strCurrentSheet).Activate
    End If  'not rngdata is nothing

    'Start of end of sub CreateBoxPlotPT
ProcExit:
    On Error Resume Next
    'Set rngData = Nothing   'moved from ErrorHandler
    'Set rngHeaders = Nothing 'moved from ErrorHandler
    Application.Calculate   'gh* needed?
    If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
'    Application.Calculation = lngCalcSetting
'    Application.ScreenUpdating = True
    Exit Sub

ErrorHandler:
    strMsgTitle = "Unknown Error in CreateBoxPlotPT."
    strMsg = "Make sure your data and selection is OK, then try again."
    strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
    strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
    If Not rngData Is Nothing And Not rngHeaders Is Nothing Then
        If Intersect(rngData, rngHeaders) Is Nothing Or rngData.Rows.Count > 1 Then
            MsgBox "Select only cells from the row of headings," & vbCrLf & "not the column.", , "Not a valid range."
        Else
            MsgBox strMsg, , strMsgTitle
        End If
    Else
'        strMsgTitle = "Unknown Error in CreateBoxPlotPT."
'        strMsg = "Make sure your data and selection is OK, then try again."
'        strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
'        strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
        MsgBox strMsg, , strMsgTitle
    End If

    Set rngData = Nothing   'should this be moved to procexit?
    Set rngHeaders = Nothing 'should this be moved to procexit?
    'Application.Calculation = lngCalcSetting 'moved to procexit
    'Application.ScreenUpdating = True 'moved to procexit
    Resume ProcExit

End Sub    'CreateBoxPlotPT

Sub BoxPlotData()
' This Sub creates data summaries of the DataFields in the active DataRange of a PivotTable
'    Dim rngFirstHeaderCel As Range
    Dim pTabl As PivotTable
    Dim strMsg As String
    Dim strTitle As String
'    Dim numFields As Integer
    Dim strName As String

'    Application.ScreenUpdating = False
'    lngCalcSetting = Application.Calculation
'    Application.Calculation = xlCalculationManual

    On Error GoTo ErrorHandler
    
    Set pTabl = ActiveSheet.PivotTables("ptECAM1")
    '    If Not NameExists(ActiveSheet.Name & "!pt1FirstDataCell") Then Call PT_RangeNames
    numFields = pTabl.DataBodyRange.Columns.Count

    Call PT_RangeNames
    
    strName = ActiveSheet.Name & "!pt1FirstDataCell"
    Set rngFirstHeaderCel = ActiveSheet.Range(strName).Offset(-16, numFields + 4)
    pTabl.DataBodyRange.Rows(0).Copy
    rngFirstHeaderCel.PasteSpecial

    Set rngFirstHeaderCel = ActiveSheet.Range(strName).Offset(-15, numFields + 3)
    
    Call BoxPlotStatsHeaders
    Call BoxPlotStatsFormulas

    On Error GoTo 0

    Set pTabl = Nothing
'    Application.Calculation = lngCalcSetting
'    Application.ScreenUpdating = True
    Exit Sub


ErrorHandler:
    Application.Calculation = lngCalcSetting
    Application.ScreenUpdating = True
    Set rngFirstHeaderCel = Nothing
    Set pTabl = Nothing
    strMsg = " The active worksheet either does not contain a PivotTable or the PivotTable doesn't have any data." & vbCrLf
    strMsg = strMsg & "Error in setting up data for the BoxPlot."
    strTitle = "No PivotTable data available for Summary"
    MsgBox strMsg, , strTitle
End Sub   'BoxPlotData

Sub BoxPlotStatsHeaders()
'Sub BoxPlotStatsHeaders(rngFirstHeaderCel As Range)
    rngFirstHeaderCel.FormulaR1C1 = "Minimum"
    rngFirstHeaderCel.Offset(1, 0).FormulaR1C1 = "Min to 5th Percentile"
    rngFirstHeaderCel.Offset(2, 0).FormulaR1C1 = "5th to 25th Percentile"
    rngFirstHeaderCel.Offset(3, 0).FormulaR1C1 = "25th to 50th Percentile"
    rngFirstHeaderCel.Offset(4, 0).FormulaR1C1 = "50th to 75th Percentile"
    rngFirstHeaderCel.Offset(5, 0).FormulaR1C1 = "75th to 95th Percentile"
    rngFirstHeaderCel.Offset(6, 0).FormulaR1C1 = "95th Percentile to Max"
    Range(rngFirstHeaderCel, rngFirstHeaderCel.Offset(6, 0)).HorizontalAlignment = xlRight
End Sub   'BoxPlotStatsHeaders

Sub BoxPlotStatsFormulas()
'Sub BoxPlotStatsFormulas(rngFirstHeaderCel As Range, numFields As Integer)
    Dim rng As Range
    rngFirstHeaderCel.Offset(0, 1).FormulaR1C1 = "=R[28]C"
    rngFirstHeaderCel.Offset(1, 1).FormulaR1C1 = "=R[25]C-R[27]C"
    rngFirstHeaderCel.Offset(2, 1).FormulaR1C1 = "=R[21]C-R[24]C"
    rngFirstHeaderCel.Offset(3, 1).FormulaR1C1 = "=R[19]C-R[20]C"
    rngFirstHeaderCel.Offset(4, 1).FormulaR1C1 = "=R[17]C-R[18]C"
    rngFirstHeaderCel.Offset(5, 1).FormulaR1C1 = "=R[13]C-R[16]C"
    rngFirstHeaderCel.Offset(6, 1).FormulaR1C1 = "=R[10]C-R[12]C"

    Set rng = Range(rngFirstHeaderCel.Offset(0, 1), rngFirstHeaderCel.Offset(6, 1))
    rng.Copy
    Range(rng, rng.Offset(0, numFields - 1)).PasteSpecial

    Set rng = Nothing
End Sub   'BoxPlotStatsFormulas

Sub BoxPlotChart(rng As Range)
    Dim strChtName As String
    Dim strSheetName As String
    Dim cht As Chart
    Dim strMinusValues As String
    Dim strPlusValues As String

    strMinusValues = "=" & ActiveSheet.Name & "!" & Range(rngFirstHeaderCel.Offset(1, 1), rngFirstHeaderCel.Offset(1, numFields)).Address(ReferenceStyle:=xlR1C1)
    strPlusValues = "=" & ActiveSheet.Name & "!" & Range(rngFirstHeaderCel.Offset(6, 1), rngFirstHeaderCel.Offset(6, numFields)).Address(ReferenceStyle:=xlR1C1)
    
    strSheetName = ActiveSheet.Name
    Charts.Add
    strChtName = ActiveChart.Name

    With ActiveChart
        .ChartType = xlColumnStacked
        .SetSourceData source:=rng
        .Location where:=xlLocationAsObject, Name:=strSheetName
    End With

        ActiveChart.SeriesCollection(1).Select
        ActiveChart.ChartGroups(1).GapWidth = 70
        ActiveChart.ChartArea.Width = 620
        ActiveChart.ChartArea.Height = 320

    With ActiveChart.SeriesCollection(1)   '0 to minimum
        .Format.Fill.Visible = msoFalse
        .Format.Line.Visible = msoFalse
    End With
    With ActiveChart.SeriesCollection(2)   'minimum to 5th percentile
        .Format.Fill.Visible = msoFalse
        .Format.Line.Visible = msoFalse
        .HasErrorBars = True
        With .ErrorBars
            .EndStyle = xlNoCap
            With .Format.Line
                .Visible = msoTrue
                .ForeColor.ObjectThemeColor = msoThemeColorAccent1
                .ForeColor.RGB = RGB(0, 0, 100)
On Error Resume Next
                .ForeColor.TintAndShade = 0.301
'                .ForeColor.Brightness = 0.400000006
On Error GoTo 0
            End With
        End With
        .ErrorBar Direction:=xlY, Include:=xlErrorBarIncludeMinusValues, Type:=xlCustom, Amount:="={0}", MinusValues:=strMinusValues   '
'        .HasErrorBars = False
                ActiveChart.SeriesCollection(2).ErrorBars.Border.ColorIndex = 37
                ActiveChart.SeriesCollection(2).ErrorBars.Format.Line.ForeColor.TintAndShade = 0.301
    End With
    With ActiveChart.SeriesCollection(3)   '5th percentile to 25th percentile
        With .Format.Fill
            .Visible = msoTrue
            .ForeColor.ObjectThemeColor = msoThemeColorAccent1
            .ForeColor.TintAndShade = 0.251
On Error Resume Next
'            .ForeColor.Brightness = 0.400000006
On Error GoTo 0
            .Solid
        End With
        .Format.Line.Visible = msoFalse
    End With
    With ActiveChart.SeriesCollection(4)   '25th percentile to 50th percentile
        With .Format.Fill
            .Visible = msoTrue
            .ForeColor.ObjectThemeColor = msoThemeColorAccent1
            .ForeColor.TintAndShade = -0.35
On Error Resume Next
'            .ForeColor.Brightness = -0.25
On Error GoTo 0
            .Solid
        End With
    End With
    With ActiveChart.SeriesCollection(5)   '50th percentile to 75th percentile
        With .Format.Fill
            .Visible = msoTrue
            .ForeColor.ObjectThemeColor = msoThemeColorAccent1
            .ForeColor.TintAndShade = -0.35
On Error Resume Next
'            .ForeColor.Brightness = -0.25
On Error GoTo 0
            .Solid
        End With
    End With
    With ActiveChart.SeriesCollection(6)   '75th percentile to 95th percentile
        With .Format.Fill
            .Visible = msoTrue
            .ForeColor.ObjectThemeColor = msoThemeColorAccent1
            .ForeColor.TintAndShade = 0.25
On Error Resume Next
'            .ForeColor.Brightness = 0.400000006
On Error GoTo 0
            .Solid
        End With
            .HasErrorBars = True
        With .ErrorBars
            .EndStyle = xlNoCap
            With .Format.Line
                .Visible = msoTrue
'                .Border.Color = RGB(0, 0, 100)
                .ForeColor.ObjectThemeColor = msoThemeColorAccent1
                .ForeColor.RGB = RGB(0, 0, 100)
On Error Resume Next
                .ForeColor.TintAndShade = 0.301
                ActiveChart.SeriesCollection(6).ErrorBars.Border.ColorIndex = 37
                ActiveChart.SeriesCollection(6).ErrorBars.Format.Line.ForeColor.TintAndShade = 0.301
'                .ForeColor.Brightness = 0.400000006
On Error GoTo 0
            End With
        End With
        .ErrorBar Direction:=xlY, Include:=xlErrorBarIncludePlusValues, Type:=xlCustom, Amount:=strPlusValues, MinusValues:="={0}"   '
'        .HasErrorBars = False
    End With
    ActiveChart.SeriesCollection(2).ErrorBars.Format.Line.ForeColor.RGB = RGB(0, 100, 200)
    ActiveChart.SeriesCollection(2).ErrorBars.Format.Line.ForeColor.TintAndShade = 0.4
    ActiveChart.SeriesCollection(6).ErrorBars.Format.Line.ForeColor.RGB = RGB(0, 100, 200)
    ActiveChart.SeriesCollection(6).ErrorBars.Format.Line.ForeColor.TintAndShade = 0.4
ActiveChart.SeriesCollection(7).Delete
End Sub   'BoxPlotChart

Sub BoxPlotMinMax()
Attribute BoxPlotMinMax.VB_ProcData.VB_Invoke_Func = " \n14"
    Dim seriesName As String
    Dim seriesValues As String
    
    ActiveChart.SeriesCollection.NewSeries
    seriesName = "=" & ActiveSheet.Name & "!" & rngFirstHeaderCel.Address
    seriesValues = "=" & ActiveSheet.Name & "!" & Range(rngFirstHeaderCel.Offset(0, 1), rngFirstHeaderCel.Offset(0, numFields)).Address
    ActiveChart.SeriesCollection(7).Name = seriesName
    ActiveChart.SeriesCollection(7).Values = seriesValues
    
    ActiveChart.SeriesCollection.NewSeries
    seriesName = "=" & ActiveSheet.Name & "!" & rngFirstHeaderCel.Offset(16, 0).Address
    seriesValues = "=" & ActiveSheet.Name & "!" & Range(rngFirstHeaderCel.Offset(16, 1), rngFirstHeaderCel.Offset(16, numFields)).Address
    ActiveChart.SeriesCollection(8).Name = seriesName
    ActiveChart.SeriesCollection(8).Values = seriesValues
End Sub   'BoxPlotMinMax

Sub BoxPlotMinMaxFormat()
Attribute BoxPlotMinMaxFormat.VB_ProcData.VB_Invoke_Func = " \n14"
    ActiveChart.SeriesCollection(7).ChartType = xlLineMarkers
    With ActiveChart.SeriesCollection(7)
        .MarkerStyle = 2
        .MarkerSize = 3
        With .Format.Fill
            .Visible = msoTrue
            .ForeColor.ObjectThemeColor = msoThemeColorAccent1
            .ForeColor.TintAndShade = 0
            .Solid
        End With
        With .Format.Line
            .Visible = msoTrue
            .ForeColor.ObjectThemeColor = msoThemeColorAccent1
            .ForeColor.TintAndShade = 0
        End With
        .Format.Line.Visible = msoFalse
    End With

    ActiveChart.SeriesCollection(8).ChartType = xlLineMarkers
    With ActiveChart.SeriesCollection(8)
        .MarkerStyle = 2
        .MarkerSize = 3
        With .Format.Fill
            .Visible = msoTrue
            .ForeColor.ObjectThemeColor = msoThemeColorAccent1
            .ForeColor.TintAndShade = 0
            .Solid
        End With
        With .Format.Line
            .Visible = msoTrue
            .ForeColor.ObjectThemeColor = msoThemeColorAccent1
            .ForeColor.TintAndShade = 0
On Error Resume Next
            .ForeColor.Brightness = -0.25
On Error GoTo 0
        End With
        .Format.Line.Visible = msoFalse
    End With
End Sub   'BoxPlotMinMaxFormat

Sub BoxPlotMedianAvg()
Attribute BoxPlotMedianAvg.VB_ProcData.VB_Invoke_Func = " \n14"
    Dim seriesName As String
    Dim seriesValues As String
    
    ActiveChart.SeriesCollection.NewSeries
    seriesName = "=" & ActiveSheet.Name & "!" & rngFirstHeaderCel.Offset(22, 0).Address
    seriesValues = "=" & ActiveSheet.Name & "!" & Range(rngFirstHeaderCel.Offset(22, 1), rngFirstHeaderCel.Offset(22, numFields)).Address
    With ActiveChart.SeriesCollection(9)
        .ChartType = xlLineMarkers
        .Name = seriesName
        .Values = seriesValues
        .MarkerStyle = -4142
        .Border.Color = RGB(0, 0, 100)
        With .Format.Line
            .ForeColor.ObjectThemeColor = msoThemeColorAccent1
'On Error Resume Next
            .ForeColor.TintAndShade = -1
'            .ForeColor.Brightness = -0.5
On Error GoTo 0
            .Weight = 2.5
        End With
    End With
    
    ActiveChart.SeriesCollection.NewSeries
    seriesName = "=" & ActiveSheet.Name & "!" & rngFirstHeaderCel.Offset(35, 0).Address
    seriesValues = "=" & ActiveSheet.Name & "!" & Range(rngFirstHeaderCel.Offset(35, 1), rngFirstHeaderCel.Offset(35, numFields)).Address
    With ActiveChart.SeriesCollection(10)
        .ChartType = xlLineMarkers
        .Name = seriesName
        .Values = seriesValues
        .MarkerStyle = -4142
        .Border.Color = RGB(255, 0, 0)
        With .Format.Line
            .ForeColor.ObjectThemeColor = msoThemeColorAccent1
'On Error Resume Next
            .ForeColor.TintAndShade = -0.25
'            .ForeColor.Brightness = -0.25
'On Error GoTo 0
            .ForeColor.RGB = RGB(255, 0, 0)
            .Weight = 2
        End With
    End With
End Sub   'BoxPlotMedianAvg

Sub BoxPlotChartCleanup()
    With ActiveSheet.ChartObjects(1)
        .Left = Range("E1").Left + 1
        .Top = Range("E1").Top + 1
        .Height = 308
        .Width = 520
    End With
    ActiveChart.Legend.LegendEntries(6).Delete
    ActiveChart.Legend.LegendEntries(5).Delete
End Sub
