Attribute VB_Name = "modScheduleChart"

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

Option Explicit

Sub ScheduleChart()
    Dim pf As PivotField  'gh added to compile
    Dim iPage As Integer
    
    If Not IsEcamWkb Then
        Call NotECAMworkbook
        GoTo ProcExit
    End If
    
    Call CreateLoadProfileForSchedule("ptSchedule")

'    Application.ScreenUpdating = False

    ActiveSheet.ChartObjects(1).Select
    iPage = 2
    With ActiveSheet.PivotTables("ptECAM1")
        If .PageFields("MonthYr").PivotItems.Count < 2 Then iPage = 1
        .PageFields("MonthYr").CurrentPage = .PageFields("MonthYr").PivotItems(iPage).Value
        .PivotFields("Day").Orientation = xlPageField
        .PivotFields("Date").Orientation = xlColumnField
        Call DeleteExtraPivotItems(.PivotFields("Date"))
        For Each pf In .PageFields
            If pf.CurrentPage <> "(All)" Then Range(pf.LabelRange, pf.LabelRange.Offset(0, 1)).Font.FontStyle = "Bold"
        Next pf
        Call DeleteExtraPivotItems(.PivotFields("Date"))
    End With

    ActiveChart.ChartType = xlSurface
    ActiveChart.HasAxis(xlValue) = True

    Call ScheduleChartAxes
    Call ScheduleChartColors
    Call NoLinesBetweenContours
    Call FormatScheduleChart
    
    ActiveSheet.Range("A1").Select

ProcExit:
    Set rngData = Nothing
    Application.ScreenUpdating = True
End Sub    'ScheduleChart

Sub CreateLoadProfileForSchedule(strWkShtName As String)
'gh November 2015 added error handling and suspend
On Error GoTo ErrorHandler
    Const csProc As String = "CreateLoadProfileForSchedule"
    Dim cel As Range
    Dim strTitle1 As String
    Dim strTitle2 As String
    Dim strMsg As String
    Dim strMsgTitle As String
    Dim rngHeaders As Range
    Dim strOccupancyValue As String
    Dim blocalsuspend As Boolean

    blocalsuspend = Not gbSuspended
    If Not gbSuspended Then Call SuspendStart
    
'    Application.ScreenUpdating = False
'    lngCalcSetting = Application.Calculation
'    Application.Calculation = xlCalculationManual

    strOccupancyValue = "OccupancyValue"

    'On Error GoTo ErrorHandler
    
    If SheetExists(strWkShtName) = False Then
            Worksheets.Add
            ActiveSheet.Name = strWkShtName
            ActiveWindow.DisplayGridlines = False
            
        Else
            On Error Resume Next
            Worksheets(strWkShtName).Visible = True
            Worksheets(strWkShtName).Activate
            Worksheets(strWkShtName).ChartObjects(1).Delete
            Worksheets(strWkShtName).PivotTables(1).TableRange2.Clear
            '        Worksheets(strWkshtName).Visible = xlVeryHidden
            On Error GoTo ErrorHandler
        End If

        ActiveWorkbook.Worksheets("pt1").PivotTables(1).PivotCache. _
                CreatePivotTable TableDestination:=Worksheets(strWkShtName).Range("B26"), _
                                 TableName:="ptECAM1" ', DefaultVersion:=xlPivotTableVersion10

        With ActiveSheet.PivotTables("ptECAM1")
            .ColumnGrand = False
            .HasAutoFormat = False
            .RowGrand = False
            On Error Resume Next
            .RowAxisLayout xlTabularRow
            On Error GoTo ErrorHandler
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
'            .PivotFields("Daytype").Orientation = xlPageField
'            .PivotFields("Weekday").Orientation = xlPageField
'            .PivotFields("MonthYr").Orientation = xlPageField
'            On Error Resume Next
'            .PivotFields("MonthYr").NumberFormat = "mmm yyyy"
'            On Error GoTo ErrorHandler
'            .PivotFields("Month").Orientation = xlPageField
'            .PivotFields("Year").Orientation = xlPageField
'            .PivotFields("Date").Orientation = xlPageField

            .PivotFields("Time").Orientation = xlRowField
            .PivotFields("Time").NumberFormat = "h:mm AM/PM"
        End With
        
        Call ptPageFieldsGeneral(ActiveSheet.PivotTables("ptECAM1"))
        Call SetPivotItemsPositions(ActiveSheet.PivotTables("ptECAM1"))

'        Worksheets(strWkshtName).Activate

        With ActiveSheet.PivotTables("ptECAM1")
'            On Error Resume Next
'            .PivotFields("Daytype").PivotItems("Weekday").Position = 1
'            .PivotFields("Daytype").PivotItems("Saturday").Position = 2
            On Error GoTo ErrorHandler
            .AddDataField .PivotFields(strOccupancyValue), "Avg " & strOccupancyValue, xlAverage
            .PivotFields("Avg " & strOccupancyValue).NumberFormat = "0.0"
            .PivotFields("Day").Orientation = xlColumnField
        End With
        '''''''''''''''''''
        Columns("B:B").EntireColumn.ColumnWidth = 21
        Columns("C:C").EntireColumn.ColumnWidth = 11

        Call CreateLineChartFromPT
        ActiveChart.ChartArea.Border.LineStyle = 0
        With ActiveChart
            .Axes(xlCategory).HasTitle = False
            .ChartArea.Border.LineStyle = 0
            .Legend.Height = .Legend.Height - 1
            .Legend.Height = .Legend.Height + 1
        End With

    'Start of end of sub CreateLoadProfileForSchedule
ProcExit:
    On Error Resume Next
    Set rngHeaders = Nothing
        Application.Calculate
        'Application.Calculation = lngCalcSetting
    If gbSuspended And blocalsuspend Then Call SuspendEnd(csProc)
    Exit Sub

ErrorHandler:
    '*gh below can cause error
    strMsgTitle = "Unknown Error in Schedule Check Chart."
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
'        strMsgTitle = "Unknown Error in Schedule Check Chart."
'        strMsg = "Make sure your data and selection is OK, then try again."
'        strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
'        strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
        MsgBox strMsg, , strMsgTitle
    End If

    Set rngData = Nothing
    'Set rngHeaders = Nothing
'    Application.Calculation = lngCalcSetting
'    Application.ScreenUpdating = True
    Resume ProcExit
    Resume

End Sub    'CreateLoadProfileForSchedule

Sub ScheduleChartAxes()
    Dim iTimeStamps As Integer
    
    iptName = 1

    ActiveSheet.ChartObjects(1).Activate
    With ActiveChart
        .SetElement (msoElementPrimaryCategoryGridLinesMajor)
        .SetElement (msoElementSeriesAxisGridLinesMajor)
        With .Axes(xlSeries)
            .TickMarkSpacing = 1
            .TickLabelSpacing = 1
            .MajorTickMark = xlNone
        End With
        With .Axes(xlCategory)
            .MajorTickMark = xlNone
            iTimeStamps = Application.WorksheetFunction.Count(Range("pt" & iptName & "Field0Category"))
            .TickMarkSpacing = Int(4 * (iTimeStamps + 1) / 96)
            .TickLabelSpacing = Int(8 * (iTimeStamps + 1) / 96)

        End With
        With .Axes(xlValue)
            .MaximumScale = 3
            .MinimumScale = 0
            .MajorUnit = 1
        End With
        .HasLegend = True
        .SetElement (msoElementLegendRight)
'        Call ScheduleChartColors
'        .SetElement (msoElementLegendNone)
    End With
End Sub
Sub ScheduleChartColors()
Attribute ScheduleChartColors.VB_ProcData.VB_Invoke_Func = " \n14"
    With ActiveChart.Legend.LegendEntries(1).LegendKey
        With .Format.Fill
            .Visible = msoTrue
            .ForeColor.ObjectThemeColor = msoThemeColorAccent1
On Error Resume Next
            .ForeColor.TintAndShade = 0.45
'            .ForeColor.Brightness = 0.6
On Error GoTo 0
            .Transparency = 0.2
            .Solid
        End With
    End With
    With ActiveChart.Legend.LegendEntries(2).LegendKey
        With .Format.Fill
            .Visible = msoTrue
            .ForeColor.ObjectThemeColor = msoThemeColorAccent1
On Error Resume Next
            .ForeColor.TintAndShade = 0.1
'            .ForeColor.Brightness = 0.1
On Error GoTo 0
           .Transparency = 0
            .Solid
        End With
    End With
    With ActiveChart.Legend.LegendEntries(3).LegendKey
        With .Format.Fill
            .Visible = msoTrue
            .ForeColor.ObjectThemeColor = msoThemeColorAccent1
On Error Resume Next
            .ForeColor.TintAndShade = -0.4
'            .ForeColor.Brightness = -0.25
On Error GoTo 0
            .Transparency = 0
            .Solid
        End With
    End With
End Sub

Sub FormatScheduleChart()
    With ActiveChart
        .DepthPercent = 360
        .Elevation = 90
        .Perspective = 0
        .Rotation = 0
        .HeightPercent = 5
        
        On Error Resume Next
        .AutoScaling = False
        With .ChartArea
'            .Width = 360
            .Width = 500
            .Height = 360
            .Left = Range("E1").Left
            .Top = Range("E1").Top
        End With
        .DepthPercent = 220
        With .PlotArea
            .Top = 2
            .Height = 350
        End With
        With .Axes(xlSeries)
            .TickLabelPosition = xlTickLabelPositionHigh
            .TickLabelPosition = xlHigh
            .TickLabels.Font.Size = 9
            .ReversePlotOrder = True
        End With
        .HasLegend = False
        .Axes(xlValue).Delete
        .Axes(xlValue).AxisTitle.Delete
        .PlotArea.Width = .ChartArea.Width - .PlotArea.Left - 5   ' - .Legend.Width
        .Axes(xlCategory).TickLabels.Orientation = xlUpward
        .ChartGroups(1).Has3DShading = 0
        
        On Error GoTo 0
    End With
End Sub
