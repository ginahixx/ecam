Attribute VB_Name = "mod9KoranCharts"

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

Sub ShowHighlightForm()
   Dim strMsg As String
   If ActiveChart Is Nothing Then
      strMsg = "The selection is not a scatter chart." & vbCrLf & "Select a scatter chart before using this capability."
      MsgBox strMsg, vbOKOnly, "Not a Scatter Chart"
      Exit Sub
   End If

   UserFormHiLiteDays.Show
End Sub

Sub UnHiliteDays()
   Call ScatterHighlightV2(False)
End Sub
Sub ScatterHighlightV2(boolHiLite As Boolean)
   
On Error GoTo ErrorHandler
   Const csProc As String = "ScatterHighlightV2"
   
   Dim srs As Series
   Dim cht As Chart
   Dim strMsg As String
   Dim rngDateTime As Range
   Dim rngHighlight As Range
   Dim rngLastHighlight As Range
   Dim pTable As PivotTable
   Dim strTimeFld As String
   Dim strSrsFormula As String
   Dim strPtable As String
   Dim strPtName As String
   Dim strWSname As String
   Dim iSortOrder As Integer
   Dim strFldFormula As String
   Dim iDays As Integer
   Dim iCellsHiLite As Long
   Dim iCells As Long
   Dim bXisField0Category As Boolean
   Dim iXisField0Category As Integer
   Dim iSrs As Integer
   Dim iSrsCount As Integer
   Dim iMarkerSize() As Integer
   Dim iMarkerStyle() As Integer
   Dim time1 As Double
   Dim time2 As Double
   Dim deltaTime1to2 As Double
   Dim bLocalSuspend As Boolean

   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart

   time1 = Now()

   iDays = Evaluate(ActiveWorkbook.Names("iDaysToHiLite").Value)

   If ActiveChart Is Nothing Then
      strMsg = "The selection is not a scatter chart." & vbCrLf & "Select a scatter chart before using this capability."
      MsgBox strMsg, vbOKOnly, "Not a Scatter Chart"
      Exit Sub
   End If

'         Set chtObj = ActiveChart.Parent
'         Set cht = chtObj.Chart
   Set cht = ActiveChart
   strWSname = ActiveSheet.Name

   'Determine which PivotTable is the source for the selected chart
   Set srs = ActiveChart.SeriesCollection(1)
   strSrsFormula = srs.Formula
   strPtable = Mid(strSrsFormula, InStr(1, strSrsFormula, "!pt") + 3, 2)
   If Not IsNumeric(Right(strPtable, 1)) Then
      strPtable = Mid(strSrsFormula, InStr(1, strSrsFormula, "!pt") + 3, 1)
   End If
   strPtName = "ptECAM" & strPtable
   Set pTable = ActiveSheet.PivotTables(strPtName)

   'Make sure there there is a DateTime type of field, and it is the only time field
   strTimeFld = pTable.RowRange.Cells(1, 1).Value
   If pTable.RowFields.Count = 0 Or (strTimeFld <> "DateTime" And strTimeFld <> "Date" And strTimeFld <> "DateHour") Then
      strMsg = "The first PivotTable field is not DateTime or Date, or there is more than one time field." & vbCrLf & "ECAM cannot determine the recent data."
      MsgBox strMsg, vbOKOnly, "Not an eligible Chart"
      Exit Sub
   End If

   'If the recent data was already highlighted, delete those additional series
   'Note that .FullSeriesCollection was first available in Excel 2013, i.e. Val(Application.Version)=15
   '.FullSeriesCollection includes series that are filtered, but .SeriesCollection only includes visible series.
   With cht
      If Val(Application.Version) < 15 Then
         iSrsCount = .SeriesCollection.Count
         ReDim iMarkerSize(iSrsCount)
         ReDim iMarkerStyle(iSrsCount)
         For iSrs = 1 To iSrsCount
            iMarkerSize(iSrs) = .SeriesCollection(iSrs).MarkerSize
            iMarkerStyle(iSrs) = .SeriesCollection(iSrs).MarkerStyle
         Next iSrs
         For iSrs = iSrsCount To 1 Step -1
            Set srs = .SeriesCollection(iSrs)
            If InStr(LCase(srs.Name), LCase("Recent")) <> 0 Then
               srs.Delete
            End If
         Next iSrs
         iSrsCount = .SeriesCollection.Count
         For iSrs = 1 To iSrsCount
            Set srs = .SeriesCollection(iSrs)
            .SeriesCollection(iSrs).MarkerSize = iMarkerSize(iSrs)
            .SeriesCollection(iSrs).MarkerStyle = iMarkerStyle(iSrs)
            '         Debug.Print iSrs, srs.MarkerForegroundColorIndex, srs.MarkerBackgroundColorIndex, srs.MarkerForegroundColor, srs.MarkerBackgroundColor
         Next iSrs
      Else
         iSrsCount = .FullSeriesCollection.Count
         ReDim iMarkerSize(iSrsCount)
         ReDim iMarkerStyle(iSrsCount)
         For iSrs = 1 To iSrsCount
            iMarkerSize(iSrs) = .FullSeriesCollection(iSrs).MarkerSize
            iMarkerStyle(iSrs) = .FullSeriesCollection(iSrs).MarkerStyle
         Next iSrs
         For iSrs = iSrsCount To 1 Step -1
            Set srs = .FullSeriesCollection(iSrs)
            If InStr(LCase(srs.Name), LCase("Recent")) <> 0 Then
               srs.IsFiltered = False
               srs.Delete
            End If
         Next iSrs
         iSrsCount = .FullSeriesCollection.Count
         For iSrs = 1 To iSrsCount
            Set srs = .FullSeriesCollection(iSrs)
            .FullSeriesCollection(iSrs).MarkerSize = iMarkerSize(iSrs)
            .FullSeriesCollection(iSrs).MarkerStyle = iMarkerStyle(iSrs)
            '         Debug.Print iSrs, srs.MarkerForegroundColorIndex, srs.MarkerBackgroundColorIndex, srs.MarkerForegroundColor, srs.MarkerBackgroundColor
         Next iSrs
      End If
   End With
   
   If boolHiLite = True Then
      'Get PivotTable sort order
      Set rngDateTime = ActiveSheet.PivotTables(strPtName).PivotFields(strTimeFld).DataRange
      iCells = rngDateTime.Cells.Count
      iSortOrder = 1
      If rngDateTime.Cells(2, 1).Value < rngDateTime.Cells(1, 1).Value Then iSortOrder = 2
      '1 is ascending
      '2 is descending

      If iSortOrder = 1 Then  'sorted ascending, oldest at top
         'Find most recent data, subtract iDays to find oldest data to highlight
         Set rngLastHighlight = rngDateTime.Cells(Application.Match(CDbl(rngDateTime.Cells(iCells, 1)) - iDays, rngDateTime, 1), 1)
         Set rngHighlight = Range(rngDateTime.Cells(iCells, 1), rngLastHighlight)
         '            iPointFirst = Range(rngDateTime.Cells(iCells, 1), rngLastHighlight).Cells.Count
      Else  'sorted descending, newest at top
         'Find most recent data, subtract iDays to find oldest data to highlight
         Set rngLastHighlight = rngDateTime.Cells(Application.Match(CDbl(rngDateTime.Cells(1, 1)) - iDays, rngDateTime, -1), 1)
         Set rngHighlight = Range(rngDateTime.Cells(1, 1), rngLastHighlight)
         '            iPointFirst = 1
      End If
      iCellsHiLite = rngHighlight.Cells.Count

      bXisField0Category = False
      iXisField0Category = 1
      If InStr(cht.SeriesCollection(1).Formula, "Category") > 5 Or InStr(cht.SeriesCollection(1).Formula, "category") > 5 Then
         bXisField0Category = True
         iXisField0Category = 0
      End If
      
      time1 = Now()
      If bXisField0Category = True Then
         If NameExists(ActiveSheet.Name & "!pt" & strPtable & "Field0category") Then
            strFldFormula = ActiveWorkbook.Names(strWSname & "!pt" & strPtable & "Field0category").RefersToR1C1
            If iSortOrder = 1 Then  'sorted ascending, oldest at top
               strFldFormula = Replace(strFldFormula, ",2,1):", "," & iCells - iCellsHiLite + 3 & ",1):")
               strFldFormula = Replace(strFldFormula, strWSname & "!pt" & strPtable & "NumRows,1", iCells + 1 & ",1")
            Else
               strFldFormula = Replace(strFldFormula, strWSname & "!pt" & strPtable & "NumRows,1", iCellsHiLite & ",1")
            End If
            ActiveWorkbook.Names.Add Name:=strWSname & "!pt" & strPtable & "Field0categoryHiLite", RefersToR1C1:=strFldFormula
         End If
      Else
         If NameExists(ActiveSheet.Name & "!pt" & strPtable & "Field01") Then
            strFldFormula = ActiveWorkbook.Names(strWSname & "!pt" & strPtable & "Field01").RefersToR1C1
            If iSortOrder = 1 Then  'sorted ascending, oldest at top
               strFldFormula = Replace(strFldFormula, ",2,2):", "," & iCells - iCellsHiLite + 3 & ",2):")
               '                  strFldFormula = Replace(strFldFormula, strWSname & "!pt" & strPtable & "NumRows,2", iCells + 1 & ",2")
            Else
               strFldFormula = Replace(strFldFormula, strWSname & "!pt" & strPtable & "NumRows,2", iCellsHiLite + 1 & ",2")
            End If
            ActiveWorkbook.Names.Add Name:=strWSname & "!pt" & strPtable & "Field01HiLite", RefersToR1C1:=strFldFormula
         End If
      End If

      With cht
         If Val(Application.Version) < 15 Then
            iSrsCount = .SeriesCollection.Count
         Else
            iSrsCount = .FullSeriesCollection.Count
         End If
         If Left(strWSname, 6) = "BaseBy" Or Left(strWSname, 6) = "PostBy" Then iSrsCount = 1
      
         'Need to edit .XValues differently for scattercharts with with or without categories, since they use different named ranges
         'scattercharts with categories have .XValues based on ptnField0Category, scattercharts without categories have .XValues based on ptnField01
         'For scattercharts without categories and .XValues based on ptnField01, need to start names of series at ptnField02 instead of ptnField01
         For iSrs = 1 + iXisField0Category To iSrsCount + iXisField0Category
            If Val(Application.Version) < 15 Then GoTo 100
            If .FullSeriesCollection(iSrs).IsFiltered = False Then
100                        strFldFormula = ActiveWorkbook.Names(strWSname & "!pt" & strPtable & "Field" & Format(iSrs, "00")).RefersToR1C1
               If iSortOrder = 1 Then
                  strFldFormula = Replace(strFldFormula, ",2," & iSrs + 1 & "):", "," & iCells - iCellsHiLite + 3 & "," & iSrs + 1 & "):")
               End If
               ActiveWorkbook.Names.Add Name:=strWSname & "!pt" & strPtable & "Field" & Format(iSrs, "00") & "HiLite", RefersToR1C1:=strFldFormula
               If Val(Application.Version) < 15 Then GoTo 110
            End If '.FullSeriesCollection(iSrs).IsFiltered = False
110                  Next iSrs
      
         For iSrs = 1 To iSrsCount
            If Val(Application.Version) < 15 Then GoTo 200
            If .FullSeriesCollection(iSrs).IsFiltered = False Then
200                        Set srs = .SeriesCollection.NewSeries
               With srs
                  If bXisField0Category = True Then
                     .XValues = "=" & strWSname & "!pt" & strPtable & "Field0categoryHiLite"
                     .Values = "=" & strWSname & "!pt" & strPtable & "Field" & Format(iSrs, "00") & "HiLite"
                     'Couldn't get the chart series name in a form that would automatically update, starting from the corresponding name for all the data.
                     '                        .Name = cht.FullSeriesCollection(iSrs).Name & " Recent " & iDays & " Days"
                     .Name = cht.SeriesCollection(iSrs).Name & " Recent " & iDays & " Days"
                  Else
                     .XValues = "=" & strWSname & "!pt" & strPtable & "Field01HiLite"
                     .Values = "=" & strWSname & "!pt" & strPtable & "Field" & Format(iSrs + 1, "00") & "HiLite"
                     '                        .Name = cht.FullSeriesCollection(iSrs).Name & " Recent " & iDays & " Days"
                     '                        .Name = cht.FullSeriesCollection(iSrs + 1).Name & " Recent " & iDays & " Days"
                     .Name = cht.SeriesCollection(iSrs).Name & " Recent " & iDays & " Days"
                     If iDays = 1 Then .Name = cht.SeriesCollection(iSrs).Name & " Recent " & iDays & " Day"
                  End If
                  .MarkerStyle = xlMarkerStyleCircle '8
                  .MarkerSize = cht.FullSeriesCollection(iSrs).MarkerSize + 2
                  .Format.Fill.Visible = msoTrue
                  '.MarkerBackgroundColorIndex = cht.SeriesCollection(iSrs).PlotColorIndex
                  '.ForeColor.ObjectThemeColor = msoThemeColorAccent2
                  .MarkerForegroundColor = RGB(146, 208, 80)
                  '.MarkerBackgroundColorIndex = cht.SeriesCollection(iSrs).MarkerBackgroundColorIndex
               End With
               If Val(Application.Version) < 15 Then GoTo 210
            End If '.FullSeriesCollection(iSrs).IsFiltered = False
210                  Next iSrs
      End With 'cht

      strMsg = "If any filters are changed after highlighting recent data, the highlighting" & vbCrLf
      strMsg = strMsg & "will usually need to be repeated to ensure the correct data is highlighted."
      MsgBox strMsg, vbOKOnly, "Highlighting may be incorrect if filters are changed"
      time2 = Now()
      deltaTime1to2 = (time2 - time1) * 24 * 60 * 60
      Debug.Print deltaTime1to2, "seconds"
   
   End If 'boolHiLite = True
   '         Set WS = Nothing
ProcExit:
   On Error Resume Next
   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   Debug.Print err.Number & ":" & err.Description
   If InStr(err.Description, "PivotTables property") > 0 Then
      MsgBox "This function only works with charts based on pivot tables."
      Resume ProcExit
'   ElseIf err.Number = 1004 Then
'      MsgBox "Error in " & csProc & ".  You must first create a Message here about needing to create by day chart first.", vbOKOnly + vbInformation, "Improper calling of feature"
'      Resume ProcExit
   Else
      Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
      'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
   End If
   Resume ProcExit
   
End Sub 'ScatterHighlightV2

Sub TestSeriesIndex()
   Dim srsExisting As Series
   Dim cht As Chart
   Dim iSrs As Integer

   iSrs = 0
   Set cht = ActiveChart
   cht.SeriesCollection
   For Each srsExisting In cht.SeriesCollection
      iSrs = iSrs + 1
      Debug.Print srsExisting.Name, iSrs
   Next srsExisting

   For iSrs = 1 To cht.SeriesCollection.Count
      Set srsExisting = cht.SeriesCollection(iSrs)
      Debug.Print srsExisting.Name, iSrs
   Next iSrs
End Sub

Sub Chart3dColoredDaytypes()
   'gh 10/2/15 added error handling
   On Error GoTo ErrorHandler
   Const csProc As String = "Chart3dColoredDaytypes"
   Dim pf As PivotField
   Dim iSeries As Integer
   Dim bLocalSuspend As Boolean

   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart
    
   If Not SheetExists("ptLPchartDay") Then
      MsgBox "You must create a Load Profile by Day chart prior to using this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
      GoTo ProcExit
   End If
    
   Application.ScreenUpdating = False
    
   'gh added
   ActiveWorkbook.Worksheets("ptLPchartDay").Activate
   ActiveSheet.ChartObjects(1).Select
   With ActiveSheet.PivotTables("ptECAM1")
      'gh there is no check to see if month is a filter. But it still generates chart ok.
      '        .PivotFields("MonthYr").CurrentPage = .PivotFields("MonthYr").PivotItems(1).Name
      .PivotFields("Day").Orientation = xlPageField
      '        .PivotFields("Day").Position = 6
      '        If rngdata.Cells.Count > 1 Then
      '            .DataPivotField.Orientation = xlColumnField
      '        Else
      .PivotFields("Date").Orientation = xlColumnField
      .PivotFields("Date").AutoSort xlAscending, "Date"  '''***New 2011-12-27 to handle newly typical sort Descending of Date field
      Call DeleteExtraPivotItems(.PivotFields("Date"))
      '        End If
      For Each pf In .PageFields
         If pf.CurrentPage <> "(All)" Then Range(pf.LabelRange, pf.LabelRange.Offset(0, 1)).Font.FontStyle = "Bold"
      Next pf
      Call DeleteExtraPivotItems(.PivotFields("Date"))
   End With

   Call ConvertChartTo3D

   iSeries = 31
   While ActiveChart.SeriesCollection.Count > ActiveSheet.PivotTables("ptECAM1").DataBodyRange.Columns.Count
      ActiveChart.SeriesCollection(iSeries).Delete
      iSeries = iSeries - 1
   Wend

   Call ColorByDayType

   With ActiveChart
      .HasLegend = False
      With .Axes(xlSeries)
         .TickLabelSpacing = 2
         .TickMarkSpacing = 1
         .ReversePlotOrder = True
      End With
      With ActiveChart.Axes(xlValue)
         .MinimumScaleIsAuto = True
         .MaximumScaleIsAuto = True
         .MinorUnitIsAuto = True
         .MajorUnitIsAuto = True
      End With
      .PlotArea.Width = 600
   End With
   ActiveSheet.ChartObjects(1).Height = 500
   ActiveSheet.Range("A1").Select

ProcExit:
   On Error Resume Next
   Set rngData = Nothing
   Set pf = Nothing
   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   '    Application.ScreenUpdating = True
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   Debug.Print err.Number & ":" & err.Description
   If InStr(err.Description, "PivotTables property") > 0 Then
      MsgBox "You must be on a sheet with..."
      Resume ProcExit
   ElseIf err.Number = 1004 Then
      MsgBox "Error in " & csProc & ".  You must first create a Message here about needing to create by day chart first.", vbOKOnly + vbInformation, "Improper calling of feature"
      Resume ProcExit
   Else
      Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
      'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
   End If
   Resume ProcExit
   Resume
End Sub 'Chart3dColoredDaytypes

Sub ColorByDayType()
         'gh 10/2/15 added error handling and suspend
         On Error GoTo ErrorHandler
         Const csProc As String = "ColorByDayType"
         Dim bLocalSuspend As Boolean
         Dim myCht As Chart
         Dim mySeries As Series
         Dim Daytype As Integer
    
'         bLocalSuspend = Not gbSuspended
'         If Not gbSuspended Then Call SuspendStart

ActiveSheet.Calculate
    
         Set myCht = ActiveChart
         For Each mySeries In myCht.SeriesCollection
            Daytype = Weekday(mySeries.Name, vbMonday)
            On Error GoTo 100
            Select Case Daytype
               Case 1
                  mySeries.Interior.ColorIndex = 17
               Case 2
                  mySeries.Interior.ColorIndex = 17
               Case 3
                  mySeries.Interior.ColorIndex = 17
               Case 4
                  mySeries.Interior.ColorIndex = 17
               Case 5
                  mySeries.Interior.ColorIndex = 17
               Case 6
                  mySeries.Interior.ColorIndex = 22
               Case 7
                  mySeries.Interior.ColorIndex = 22
            End Select
            On Error GoTo ErrorHandler
         Next mySeries
         GoTo ProcExit
100:
         For Each mySeries In myCht.SeriesCollection
            Daytype = Weekday(mySeries.Name, vbMonday)
            Select Case Daytype
               Case 1
                  mySeries.Border.ColorIndex = 25
               Case 2
                  mySeries.Border.ColorIndex = 25
               Case 3
                  mySeries.Border.ColorIndex = 25
               Case 4
                  mySeries.Border.ColorIndex = 25
               Case 5
                  mySeries.Border.ColorIndex = 25
               Case 6
                  mySeries.Border.ColorIndex = 30
               Case 7
                  mySeries.Border.ColorIndex = 30
            End Select
         Next mySeries

ProcExit:
         On Error Resume Next
         Set myCht = Nothing
         If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
         Exit Sub

ErrorHandler:
         'add more robust error messaging later
         Debug.Print err.Number & ":" & err.Description
         If err.Number = 13 Then
            MsgBox "Error in " & csProc & ". Something wrong with series: " & mySeries.Name & ".", vbOKOnly + vbInformation, "Series error"
         Else
            Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
            'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
         End If
         Resume ProcExit
         Resume
         'Application.ScreenUpdating = True
End Sub 'ColorByDayType


Sub ContourChart()
   'gh 10/2/15 added error handling
   On Error GoTo ErrorHandler
   Const csProc As String = "ContourChart"
   Dim pf As PivotField
   Dim iSeries As Integer
   Application.ScreenUpdating = False

   ActiveSheet.ChartObjects(1).Select
   With ActiveSheet.PivotTables(1)
      .PivotFields("Day").Orientation = xlPageField
      .PivotFields("Date").Orientation = xlColumnField
      .PivotFields("Date").AutoSort xlAscending, "Date"  '''***to handle typical sort Descending of Date field
      Call DeleteExtraPivotItems(.PivotFields("Date"))
      For Each pf In .PageFields
         If pf.CurrentPage <> "(All)" Then Range(pf.LabelRange, pf.LabelRange.Offset(0, 1)).Font.FontStyle = "Bold"
      Next pf
      Call DeleteExtraPivotItems(.PivotFields("Date"))
   End With

   iSeries = 31
   On Error Resume Next
   While ActiveChart.SeriesCollection.Count > ActiveSheet.PivotTables("ptECAM1").DataBodyRange.Columns.Count
      ActiveChart.SeriesCollection(iSeries).Delete
      iSeries = iSeries - 1
   Wend
   On Error GoTo ErrorHandler

   ActiveChart.ChartType = xlSurface   'gh* this causes an error not sure why
   ActiveChart.HasAxis(xlValue) = True
   With ActiveChart.Axes(xlValue)
      .MajorUnit = (.MaximumScale - .MinimumScale) / 16
   End With
   
   Call SurfaceChartColors
   Call NoLinesBetweenContours

   With ActiveChart
      .HasLegend = False
      With .Axes(xlSeries)
         .TickLabelSpacing = 1
         .TickMarkSpacing = 1
         .ReversePlotOrder = False
      End With
      .HasLegend = True
      .Legend.Position = xlRight
      .DepthPercent = 400
      .Elevation = 90
      .Perspective = 0
      .Rotation = 90
      .HeightPercent = 5
      .Axes(xlCategory).TickLabels.Orientation = xlHorizontal
      On Error Resume Next
      With .Axes(xlSeries)
         .TickLabelPosition = xlTickLabelPositionHigh
         .TickLabelPosition = xlHigh
         .TickLabels.Font.Size = 8
      End With
      ActiveChart.Legend.Font.Size = 8
      .Legend.Format.TextFrame2.TextRange.Font.Size = 8
      .ChartArea.Width = 460
      .AutoScaling = False
      .ChartArea.Height = 320
      .Axes(xlValue).Delete
      .Axes(xlValue).AxisTitle.Delete
      .PlotArea.Width = .ChartArea.Width - .Legend.Width - .PlotArea.Left - 5
      .ChartGroups(1).Has3DShading = 0
      On Error GoTo ErrorHandler

   End With
   
   ActiveSheet.Range("A1").Select
ProcExit:
   On Error Resume Next
   Set rngData = Nothing
   Set pf = Nothing
   Application.ScreenUpdating = True
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   Debug.Print err.Number & ":" & err.Description
   If InStr(err.Description, "PivotTables property") > 0 Then
      MsgBox "You must be on a sheet with..."
      Resume ProcExit
   ElseIf err.Number = -2080081728 Then
      Call ShowError("Error in " & csProc & ". Automation Error.", vbOKOnly + vbInformation, "Unknown Error", 0)
      'MsgBox "Error in " & csProc & ". Automation Error.", vbOKOnly + vbInformation, "Unknown Error"
   Else
      Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
      'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
   End If
   Resume ProcExit
   Resume
End Sub 'ContourChart

Sub ConvertChartTo3D()
   ActiveChart.ChartType = xl3DColumn
   Call Format3D_stacks
   Call NoLinesBetweenContours
   '    Application.ScreenUpdating = True
End Sub

Sub CreateCalendarLP()
   'gh 10/2/15 added error handling
   On Error GoTo ErrorHandler
   Const csProc As String = "CreateCalendarLP"
   Dim strMsg As String
   Dim strMsgTitle As String
   Dim iDataFields As Integer
   Dim pf As PivotField

   '    Call CreateLoadProfile
   Application.ScreenUpdating = False

   With ActiveSheet.PivotTables(1)
      iDataFields = 0
      For Each pf In .DataFields
         iDataFields = iDataFields + 1
      Next pf

      If iDataFields = 1 And .PivotFields("MonthYr").CurrentPage <> "(All)" Then
         ActiveSheet.ChartObjects(1).Select
         .PivotFields("Day").Orientation = xlPageField
         .PivotFields("Day").Position = 6

         .PivotFields("Date").Orientation = xlColumnField
         .PivotFields("Date").AutoSort xlAscending, "Date"  '''***to handle typically sorted Date field

         Call DeleteExtraPivotItems(.PivotFields("Date"))
         For Each pf In .PageFields
            If pf.CurrentPage <> "(All)" Then Range(pf.LabelRange, pf.LabelRange.Offset(0, 1)).Font.FontStyle = "Bold"
         Next pf
         Range("A1").Select
         Call CalendarLPsFromPT
      Else
         strMsg = "Calendar Charts can only plot one parameter" & vbCrLf
         strMsg = strMsg & "and must have a single MonthYr selected." & vbCrLf & vbCrLf
         strMsg = strMsg & "Create a Load Profile by Day with just a single parameter" & vbCrLf
         strMsg = strMsg & "and select a single MonthYr prior to creating a Calendar Chart."
         strMsgTitle = "Too much data to chart in a Calendar"
         MsgBox strMsg, , strMsgTitle
         Range("A1").Select
      End If
   End With

ProcExit:
   On Error Resume Next
   Application.ScreenUpdating = True
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   If err.Number = 1004 Then
      MsgBox "You must be on a sheet with a pivot table to use this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
   Else
      Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
      'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
   End If
   Resume ProcExit
    
    
End Sub    'CreateCalendarLP

Sub CreateHistoryChart()
   '   Note that History charts, although they appear as a line chart,
   '   Are actually x-y scatter charts with time as the x-axis variable.
   'gh November 2015 added error handling and suspend
   On Error GoTo ErrorHandler
   Const csProc As String = "CreateHistoryChart"
   Dim bLocalSuspend As Boolean

   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart

   Call GetDataforHistory
   'gh 10/2/15 add IsECAM and cancel test
   If gbCancel Then
      gbCancel = False
   ElseIf gbIsECAM Then
      Call CreateHistoryPivotTable("chtHistory")
      Call CreateLineChartFromPT
      Call FromTimeToDateTime
      Call FromLPtoHistory
      Call FormatChartStandard
      Call FormatHistoryChart
   End If
   Range("A1").Select
   'Application.EnableEvents = True
   'Application.Calculation = lngCalcSetting
ProcExit:
   On Error Resume Next
   Set rngData = Nothing

   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   '    If Err.Number = 1004 Then
   '        MsgBox "You must be on a sheet with a chart to use this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
   '    Else
   Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
   '        MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
   '    End If
   Resume ProcExit
   Resume
End Sub     'CreateHistoryChart

Sub CreateLoadProfile(strCaller As String)
   'gh 10/2/15 added error handling
   On Error GoTo ErrorHandler
   Const csProc As String = "CreateLoadProfile"
   Dim cel As Range
   Dim strTitle1 As String
   Dim strTitle2 As String
   Dim strMsg As String
   Dim strMsgTitle As String
   Dim rngHeaders As Range
   Dim strWSname As String
   Dim strColumnField As String
   Dim bLocalSuspend As Boolean

   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart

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
               GoTo ProcExit
            End If
         End If
      End If
      
      Select Case strCaller
         Case "CreateLPbyDateRng"
            strWSname = "ptLPchartDateRng"
            strColumnField = "DateRng"
         Case "CreateLPbyDay"
            strWSname = "ptLPchartDay"
            strColumnField = "Day"
         Case "CreateLPbyDaytype"
            strWSname = "ptLPchartDaytype"
            strColumnField = "Daytype"
         Case "CreateLPbyMonthYr"
            strWSname = "ptLPchartMonthYr"
            strColumnField = "MonthYr"
         Case "CreateLPbyYear"
            strWSname = "ptLPchartYr"
            strColumnField = "Year"
         Case "SEMtracking"
            strWSname = "PerfTracking"
            strColumnField = "Day"
      End Select

      Application.ScreenUpdating = False
      If SheetExists(strWSname) = False Then
         Worksheets.Add
         ActiveSheet.Name = strWSname
         ActiveWindow.DisplayGridlines = False
      Else
         On Error Resume Next
         Worksheets(strWSname).Visible = True
         Worksheets(strWSname).Activate
         Worksheets(strWSname).ChartObjects(1).Delete
         Worksheets(strWSname).PivotTables(1).TableRange2.Clear
         On Error GoTo ErrorHandler
      End If

      ActiveWorkbook.Worksheets("pt1").PivotTables(1).PivotCache. _
         CreatePivotTable TableDestination:=Worksheets(strWSname).Range("B26"), _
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
        If Not strWSname = "PerfTracking" Then
            Call ptPageFieldsGeneral(ActiveSheet.PivotTables("ptECAM1"))
            Call SetPivotItemsPositions(ActiveSheet.PivotTables("ptECAM1"))
        End If

         .PivotFields("Time").Orientation = xlRowField
         .PivotFields("Time").NumberFormat = "h:mm AM/PM"
      End With

      Worksheets(strWSname).Activate

      With ActiveSheet.PivotTables("ptECAM1")
         For Each cel In rngData
            .AddDataField .PivotFields(cel.Value), "Avg " & cel.Value, xlAverage
            .PivotFields("Avg " & cel.Value).NumberFormat = "0.00"
         Next cel
         If rngData.Cells.Count > 1 Then
            .DataPivotField.Orientation = xlColumnField
            .PivotFields(strColumnField).Orientation = xlPageField
            .PivotFields("Day").Position = 5
            On Error Resume Next
            .PivotFields("Daytype").CurrentPage = "Weekday"
            On Error GoTo ErrorHandler
         Else
            .PivotFields(strColumnField).Orientation = xlColumnField
         End If
      End With
      '''''''''''''''''''
      Columns("B:B").EntireColumn.ColumnWidth = 21
      Columns("C:C").EntireColumn.ColumnWidth = 11

      If strWSname <> "PerfTracking" Then
         Call CreateLineChartFromPT
         Call FormatChartStandard
         '         Call BoldChartLines
         '         ActiveChart.ChartArea.Border.LineStyle = 0

         With ActiveChart
            If rngData.Cells.Count <= 2 Then
               strTitle1 = ActiveSheet.PivotTables(1).DataFields(1).LabelRange.Cells(1).Value
               .Axes(xlValue, xlPrimary).HasTitle = True
               .Axes(xlValue, xlPrimary).AxisTitle.Characters.Text = strTitle1
               .Axes(xlValue).AxisTitle.Left = 5
               If rngData.Cells.Count = 2 Then
                  strTitle2 = ActiveSheet.PivotTables(1).DataFields(2).LabelRange.Cells(1).Value
                  .SeriesCollection(2).AxisGroup = 2
                  .Axes(xlValue, xlSecondary).HasTitle = True
                  .Axes(xlValue, xlSecondary).AxisTitle.Characters.Text = strTitle2
               End If
            End If
            .ChartArea.Border.LineStyle = 0
            .Legend.Height = .Legend.Height - 1
            .Legend.Height = .Legend.Height + 1
         End With
         '         Call FormatChartStandard
         Call BoldChartLines
         Call SignifDigitsChartScales
         ActiveChart.ChartArea.Border.LineStyle = 0
      End If

   Else
      Worksheets(strCurrentSheet).Activate
   End If  'not rngdata is nothing

   'Start of end of sub CreateLoadProfile
ProcExit:
   On Error Resume Next
   Application.Calculate
   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   '    Application.Calculation = lngCalcSetting
   '    Application.ScreenUpdating = True
   Exit Sub

ErrorHandler:
   strMsgTitle = "Unknown Error in " & csProc & "."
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
      '        strMsgTitle = "Unknown Error in Create Load Profile."
      '        strMsg = "Make sure your data and selection is OK, then try again."
      '        strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
      '        strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
      MsgBox strMsg, , strMsgTitle
   End If
   Set rngData = Nothing   'gh: should this be moved to exit proc?
   Set rngHeaders = Nothing    'gh: should this be moved to exit proc?

   Resume ProcExit
   Resume
End Sub    'CreateLoadProfile

Sub CreateLoadProfileDOW(WkshtName As String, Optional strAutomate As Variant = "Manual")
   'gh 10/2/15 added error handling and suspend

   On Error GoTo ErrorHandler
   Const csProc As String = "CreateLoadProfileDOW"
   Dim bLocalSuspend As Boolean
   Dim pf As PivotField
   Dim cel As Range
   Dim iCount As Integer
   Dim strTitle1 As String
   Dim strTitle2 As String
   Dim strMsg As String
   Dim strMsgTitle As String
   Dim rngHeaders As Range

   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart

   If Not IsEcamWkb Then
      Call NotECAMworkbook
      GoTo ProcExit
   End If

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
      'For Savings Estimation Automation
      If strAutomate <> "Automate" Then
         UserForm8LPdata.Show
      Else
         Set rngData = Range("W6")
      End If
        
      If gbCancel Then
         'gbCancel = False   'needs to stay in cancel state so calling procedure knows
         GoTo ProcExit
      End If
   
   End If

   If Not rngData Is Nothing Then
      '*gh the input checking below is clunky. maybe change to some sort of selection validation routine which can be called a couple times or until cancel is hit
      Set rngHeaders = Worksheets("Data").Range(Worksheets("Data").Range("C6"), Worksheets("Data").Range("C6").End(xlToRight))
      If Intersect(rngData, rngHeaders) Is Nothing Or rngData.Rows.Count > 1 Then
         strMsg = "Select just the headers for the points you want, not multiple rows."
         strMsgTitle = "Error in Point Selection"
         MsgBox strMsg, , strMsgTitle
         UserForm8LPdata.Show
         If Not rngData Is Nothing Then
            If rngData.Rows.Count > 1 Then
               Set rngData = Nothing
               strMsgTitle = "Point Selection Error in " & csProc & "."
               strMsg = "Make sure your data and selection is OK, then try again."
               strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
               strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
               MsgBox strMsg, , strMsgTitle
               gbCancel = True
               GoTo ProcExit
            ElseIf rngData.Columns.Count > 1 Then
               Set rngData = Nothing
               strMsgTitle = "Point Selection Error in " & csProc & "."
               strMsg = "You can only select 1 point. Make sure your data and selection is OK, then try again."
               strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
               strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
               MsgBox strMsg, , strMsgTitle
               gbCancel = True
               GoTo ProcExit
            End If
         End If
      ElseIf rngData.Columns.Count > 1 Then
         'gh added nov 2015. I think this is ok. Causes problems below if more than one header is selected.
         Set rngData = Nothing
         strMsgTitle = "Point Selection Error in " & csProc & "."
         strMsg = "You can only select 1 point. Make sure your data and selection is OK, then try again."
         strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
         strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
         MsgBox strMsg, , strMsgTitle
         gbCancel = True
         GoTo ProcExit
      End If
      '        Application.ScreenUpdating = False
      If SheetExists(WkshtName) = False Then
         Worksheets.Add After:=Sheets("Data")
         ActiveSheet.Name = WkshtName
         ActiveWindow.DisplayGridlines = False
      Else
         On Error Resume Next
         Worksheets(WkshtName).Visible = True
         Worksheets(WkshtName).Activate
         Worksheets(WkshtName).ChartObjects(1).Delete
         Worksheets(WkshtName).PivotTables(1).TableRange2.Clear
         On Error GoTo ErrorHandler
      End If
      Worksheets(WkshtName).Rows("1:15").RowHeight = 15
        
      ActiveWorkbook.Worksheets("pt1").PivotTables(1).PivotCache. _
         CreatePivotTable TableDestination:=Worksheets(WkshtName).Range("B26"), _
         TableName:="ptECAM1" ', DefaultVersion:=xlPivotTableVersion10

      With ActiveSheet.PivotTables("ptECAM1")
         .ColumnGrand = False
         .HasAutoFormat = False
         .RowGrand = False
         On Error Resume Next
         .RowAxisLayout xlTabularRow
         On Error GoTo ErrorHandler
      End With

      Worksheets(WkshtName).Activate

      With ActiveSheet.PivotTables("ptECAM1")
         On Error Resume Next
         .PivotFields("Daytype").PivotItems("Weekday").Position = 1
         .PivotFields("Daytype").PivotItems("Saturday").Position = 2
         .AddDataField .PivotFields(rngData.Value), "Avg " & rngData.Value, xlAverage
         .PivotFields("Avg " & rngData.Value).NumberFormat = "0.00"
         .PivotFields("WeekDay").Orientation = xlColumnField
         .PivotFields("WeekDay").PivotItems("Sunday").Position = 7
         .PivotFields("Hour").Orientation = xlRowField
         
         With .PivotFields("DateRng")
            If .Orientation = xlHidden Then .Orientation = xlPageField
         End With

         On Error GoTo ErrorHandler
         '*gh added check for multiple columns before this point
      End With
      '''''''''''''''''''
      Columns("B:B").EntireColumn.ColumnWidth = 21
      Columns("C:C").EntireColumn.ColumnWidth = 11
        
      Call PT_RangeNames

      '        Call CreateLineChartsFromPT
      Call CreateLineChartFromPT
      Call FormatChartStandard
      Call BoldChartLines
      ActiveChart.ChartArea.Border.LineStyle = 0

      With ActiveChart
         .Parent.Left = Range("G1").Left
         .Parent.Top = Range("G1").Top
         .Parent.Width = 500
         .Parent.Height = 300
         strTitle1 = ActiveSheet.PivotTables(1).DataFields(1).LabelRange.Cells(1).Value
         .Axes(xlValue, xlPrimary).HasTitle = True
         .Axes(xlValue, xlPrimary).AxisTitle.Characters.Text = strTitle1
         .Axes(xlValue).AxisTitle.Left = 5
         .ChartArea.Border.LineStyle = 0
         .Legend.Height = .Legend.Height - 1
         .Legend.Height = .Legend.Height + 1
      End With

   Else
      Worksheets(strCurrentSheet).Activate
   End If  'not rngdata is nothing

   'Start of end of sub CreateLoadProfile
ProcExit:
   On Error Resume Next
   Set pf = Nothing
   Set rngHeaders = Nothing
   Application.Calculate
   '        Application.Calculation = lngCalcSetting
   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   Exit Sub 'CreateLoadProfileDOW

ErrorHandler:
   'Application.ScreenUpdating = True
   Debug.Print err.Number & ": " & err.Description
   strMsgTitle = "Unknown Error in Create Load Profile (Day Of Week)."
   strMsg = "Make sure your data and selection is OK, then try again."
   strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
   strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."

   If Not rngHeaders Is Nothing Then
      If Intersect(rngData, rngHeaders) Is Nothing Or rngData.Rows.Count > 1 Then
         MsgBox "Select only cells from the row of headings," & vbCrLf & "not the column.", , "Not a valid range."
      Else
         MsgBox strMsg, , strMsgTitle
      End If
   ElseIf InStr(err.Description, "Unable to get the Pivot") > 0 Then
      Resume Next
   Else
      MsgBox strMsg, , strMsgTitle
      gbCancel = True
   End If

   Set rngData = Nothing
   'Set rngHeaders = Nothing
   'Application.Calculation = lngCalcSetting
   Resume ProcExit
   Resume

End Sub    'CreateLoadProfileDOW

Sub CreateLPbyDateRng()
   'gh November 2015 added error handling and suspend
   On Error GoTo ErrorHandler
   Const csProc As String = "CreateLPbyDateRng"
   Dim pf As PivotField
   Dim bLocalSuspend As Boolean

   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart

   Call CreateLoadProfile(csProc)
   If Not rngData Is Nothing Then
      With ActiveSheet.PivotTables("ptECAM1")
         On Error Resume Next
         .PivotFields("Daytype").CurrentPage = "Weekday"
         On Error GoTo ErrorHandler
         .PivotFields("Day").Orientation = xlPageField
         .PivotFields("Day").Position = 6
         If rngData.Cells.Count > 1 Then
            .DataPivotField.Orientation = xlColumnField
         Else
            .PivotFields("DateRng").Orientation = xlColumnField
            Call DeleteExtraPivotItems(.PivotFields("DateRng"))
         End If
         For Each pf In .PageFields
            If pf.CurrentPage <> "(All)" Then Range(pf.LabelRange, pf.LabelRange.Offset(0, 1)).Font.FontStyle = "Bold"
         Next pf
      End With

      Range("A1").Select

   End If    'Not rngdata Is Nothing
ProcExit:
   On Error Resume Next
   Set rngData = Nothing
   Set pf = Nothing
   'Application.ScreenUpdating = True
   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
   Resume ProcExit
   Resume
    
End Sub     'CreateLPbyDateRng

Sub CreateLPbyDay()
   'gh November 2015 added error handling and suspend
   On Error GoTo ErrorHandler
   Const csProc As String = "CreateLPbyDay"
   Dim bLocalSuspend As Boolean

   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart

   Call CreateLoadProfile(csProc)
   If Not rngData Is Nothing Then
      Range("A1").Select
   End If    'Not rngdata Is Nothing Then

ProcExit:
   On Error Resume Next
   Set rngData = Nothing
   'Application.ScreenUpdating = True
   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
   Resume ProcExit
   Resume
End Sub 'CreateLPbyDay

Sub CreateLPbyDayOfWeek(Optional strAutomate As Variant = "Manual")
   'Called from UI
   'Called from DaytypingControl
   'Calls CreateLoadProfileDOW
   'gh October 2015 added error handling and suspend
   On Error GoTo ErrorHandler
   Const csProc As String = "CreateLPbyDayOfWeek"
   Dim pf As PivotField
   Dim strTitle1 As String
   Dim bLocalSuspend As Boolean

   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart

   Call CreateLoadProfileDOW("LP_DOW", strAutomate)
   'gh added october to handle cancel
   If gbCancel Then
      'gbCancel = False   'need to leave so calling procedure knows
      GoTo ProcExit
   End If
   
   If Not rngData Is Nothing Then
      With ActiveSheet.PivotTables("ptECAM1")
         For Each pf In .PageFields
            If pf.CurrentPage <> "(All)" Then Range(pf.LabelRange, pf.LabelRange.Offset(0, 1)).Font.FontStyle = "Bold"
         Next pf
      End With
        
      With ActiveSheet.ChartObjects(1).Chart
         With .Axes(xlCategory)
            .AxisBetweenCategories = False
            .TickLabels.Orientation = xlHorizontal
            strTitle1 = ActiveSheet.PivotTables(1).DataFields(1).LabelRange.Cells(1).Value
            .HasTitle = True
            .AxisTitle.Characters.Text = ActiveSheet.PivotTables(1).DataFields(1).LabelRange.Cells(2).Value
         End With
      End With

      Range("A1").Select

   End If    'Not rngdata Is Nothing Then
ProcExit:
   On Error Resume Next
   Set rngData = Nothing
   Set pf = Nothing
   'Application.ScreenUpdating = True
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
    
End Sub 'CreateLPbyDayOfWeek

Sub CreateLPbyDaytype()
   'gh November 2015 added error handling and suspend
   On Error GoTo ErrorHandler
   Const csProc As String = "CreateLPbyDaytype"
   Dim pf As PivotField
   Dim bLocalSuspend As Boolean

   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart
    
   Call CreateLoadProfile(csProc)
   If Not rngData Is Nothing Then
      With ActiveSheet.PivotTables("ptECAM1")
         .PivotFields("Day").Orientation = xlPageField
         .PivotFields("Day").Position = 6
         If rngData.Cells.Count > 1 Then
            .DataPivotField.Orientation = xlColumnField
         Else
            .PivotFields("Daytype").Orientation = xlColumnField
            Call DeleteExtraPivotItems(.PivotFields("Daytype"))
         End If
         For Each pf In .PageFields
            If pf.CurrentPage <> "(All)" Then Range(pf.LabelRange, pf.LabelRange.Offset(0, 1)).Font.FontStyle = "Bold"
         Next pf
      End With

      Range("A1").Select

   End If    'Not rngdata Is Nothing Then

ProcExit:
   On Error Resume Next

   Set rngData = Nothing
   Set pf = Nothing
   'Application.ScreenUpdating = True
   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
   Resume ProcExit
   Resume
    
End Sub 'CreateLPbyDaytype

Sub CreateLPbyMonthYr()
   'gh November 2015 added error handling and suspend
   On Error GoTo ErrorHandler
   Const csProc As String = "CreateLPbyMonthYr"
    
   Dim pf As PivotField
   Dim bLocalSuspend As Boolean

   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart

   Call CreateLoadProfile(csProc)
   If Not rngData Is Nothing Then
      With ActiveSheet.PivotTables("ptECAM1")
         .PivotFields("Day").Orientation = xlPageField
         .PivotFields("Day").Position = 6
         If rngData.Cells.Count > 1 Then
            .DataPivotField.Orientation = xlColumnField
         Else
            .PivotFields("MonthYr").Orientation = xlColumnField
            Call DeleteExtraPivotItems(.PivotFields("MonthYr"))
         End If
         For Each pf In .PageFields
            If pf.CurrentPage <> "(All)" Then Range(pf.LabelRange, pf.LabelRange.Offset(0, 1)).Font.FontStyle = "Bold"
         Next pf
      End With

      Range("A1").Select

   End If    'Not rngdata Is Nothing
ProcExit:
   On Error Resume Next
   Set rngData = Nothing
   Set pf = Nothing

   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   Exit Sub
   'Application.ScreenUpdating = True
    
ErrorHandler:
   'add more robust error messaging later
   Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
   Resume ProcExit
   Resume
End Sub     'CreateLPbyMonthYr

Sub CreateLPbyYear()
   'gh November 2015 added error handling and suspend
   On Error GoTo ErrorHandler
   Const csProc As String = "CreateLPbyYear"
   Dim pf As PivotField
   Dim bLocalSuspend As Boolean

   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart
    
   Call CreateLoadProfile(csProc)
   If Not rngData Is Nothing Then
      With ActiveSheet.PivotTables("ptECAM1")
         .PivotFields("Day").Orientation = xlPageField
         .PivotFields("Day").Position = 6
         If rngData.Cells.Count > 1 Then
            .DataPivotField.Orientation = xlColumnField
         Else
            .PivotFields("Year").Orientation = xlColumnField
            Call DeleteExtraPivotItems(.PivotFields("Year"))
         End If
         For Each pf In .PageFields
            If pf.CurrentPage <> "(All)" Then pf.LabelRange.Font.FontStyle = "Bold"
         Next pf
         For Each pf In .PageFields
            If pf.CurrentPage <> "(All)" Then Range(pf.LabelRange, pf.LabelRange.Offset(0, 1)).Font.FontStyle = "Bold"
         Next pf
      End With

      Range("A1").Select

   End If    'Not rngdata Is Nothing
ProcExit:
   On Error Resume Next

   Set rngData = Nothing
   Set pf = Nothing
   'Application.ScreenUpdating = True
   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
   Resume ProcExit
   Resume
End Sub     'CreateLPbyYear

Sub CreateLPforHistory(strWkShtName As String, Optional boolRetuning As Boolean = False)
   Dim pf As PivotField
   Dim cel As Range
   Dim strTitle1 As String
   Dim strTitle2 As String
   Dim strMsg As String
   Dim strMsgTitle As String
   Dim rngHeaders As Range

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
               GoTo ErrorHandler
            End If
         End If
      End If

      Application.ScreenUpdating = False
      Application.EnableEvents = False

      If SheetExists(strWkShtName) = False Then
         ThisWorkbook.Worksheets("ptUpdateEvent").Copy Before:=Sheets(1)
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

      Worksheets(strWkShtName).Activate

      With ActiveSheet.PivotTables("ptECAM1")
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
         .PivotFields("Date").AutoSort xlDescending, "Date"
         .PivotFields("DateTime").AutoSort xlDescending, "DateTime"

      End With

      Call CreateLineChartFromPT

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

      Call FromLPtoHistory
      
      If boolRetuning = False Then

         Call FormatChartStandard

         With ActiveChart
            If rngData.Cells.Count <= 2 Then
               strTitle1 = ActiveSheet.PivotTables(1).DataFields(1).LabelRange.Cells(1).Value
               .Axes(xlValue, xlPrimary).HasTitle = True
               .Axes(xlValue, xlPrimary).AxisTitle.Characters.Text = strTitle1
               .Axes(xlValue).AxisTitle.Left = 5
               If rngData.Cells.Count = 2 Then
                  strTitle2 = ActiveSheet.PivotTables(1).DataFields(2).LabelRange.Cells(1).Value
                  .SeriesCollection(2).AxisGroup = 2
                  .SeriesCollection(2).ChartType = xlXYScatterLinesNoMarkers
                  .Axes(xlValue, xlSecondary).HasTitle = True
                  .Axes(xlValue, xlSecondary).AxisTitle.Characters.Text = strTitle2
               End If
            End If

            .ChartArea.Border.LineStyle = 0
            .Legend.Height = .Legend.Height - 1
            .Legend.Height = .Legend.Height + 1

            On Error Resume Next 'for charts that don't have a Category Axis
            .Axes(xlCategory).TickLabels.Font.Size = 9
            On Error GoTo ErrorHandler
            .HasTitle = False
            '            On Error Resume Next
            If Val(Val(Application.Version)) > 11 Then Call Excel_2007_ChartSetElement

            .Legend.Position = xlBottom
            If rngData.Cells.Count = 1 Then
               .HasLegend = False
               .Parent.Height = 320
            Else
               .Parent.Height = 320 + .Legend.Height
            End If
            With .PlotArea
               .Top = 1
               '.Height = 293
               'small PlotArea.Height to give room for "ddd, m/d/yy" format for dates, plus room for 1-line legend.
               .Height = 240    'was .height- ActiveChart.Legend.Height; changed to increase .ChartArea.Height for multi-line legends.
               .Width = 410
               If rngData.Cells.Count = 1 Then .Width = 430
            End With
         End With
      
      End If
        
   Else
      Worksheets(strCurrentSheet).Activate
   End If  'not rngdata is nothing

   'Start of end of sub CreateLPforHistory
   ActiveSheet.Columns("A:A").ColumnWidth = 5
   ActiveSheet.Columns("B:B").ColumnWidth = 13
   ActiveSheet.Columns("C:C").ColumnWidth = 16

   Application.Calculate
    
   Set rngData = Nothing
   Set rngHeaders = Nothing
   Application.EnableEvents = True
   Application.ScreenUpdating = True
   Exit Sub

ErrorHandler:
   If Intersect(rngData, rngHeaders) Is Nothing Or rngData.Rows.Count > 1 Then
      MsgBox "Select only cells from the row of headings," & vbCrLf & "not the column.", , "Not a valid range."
   Else
      Set rngData = Nothing
      strMsgTitle = "Unknown Error in Create History Chart."
      strMsg = "Make sure your data and selection is OK, then try again."
      strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
      strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
      MsgBox strMsg, , strMsgTitle
   End If

   Set rngData = Nothing
   Set rngHeaders = Nothing
   Application.Calculation = lngCalcSetting
   Application.ScreenUpdating = True

End Sub    'CreateLPforHistory

Sub CreateLPforHistoryRetuning(strWkShtName As String)
   Dim pf As PivotField
   Dim cel As Range
   Dim strTitle1 As String
   Dim strTitle2 As String
   Dim strMsg As String
   Dim strMsgTitle As String
   Dim rngHeaders As Range
   '    Dim strWkshtName As String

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
               GoTo ErrorHandler
            End If
         End If
      End If

      Application.ScreenUpdating = False
      Application.EnableEvents = False

      If SheetExists(strWkShtName) = False Then
         ThisWorkbook.Worksheets("ptUpdateEvent").Copy Before:=Sheets(1)
         Worksheets("ptUpdateEvent").Name = strWkShtName
         Worksheets(strWkShtName).Visible = True
         Worksheets(strWkShtName).Activate
         ActiveWindow.DisplayGridlines = False
         Call NamesClean(strWkShtName)
      Else
         On Error Resume Next
         Worksheets(strWkShtName).Visible = True
         Worksheets(strWkShtName).Activate
      End If

      On Error GoTo ErrorHandler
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

      Worksheets(strWkShtName).Activate

      With ActiveSheet.PivotTables("ptECAM1")
         On Error Resume Next
         .PivotFields("Daytype").PivotItems("Weekday").Position = 1
         .PivotFields("Daytype").PivotItems("Saturday").Position = 2
         On Error GoTo 0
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
         .PivotFields("Date").AutoSort xlDescending, "Date"
         .PivotFields("DateTime").AutoSort xlDescending, "DateTime"

      End With

      Call CreateLineChartFromPT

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

      Call FromLPtoHistory


   Else
      Worksheets(strCurrentSheet).Activate
   End If  'not rngdata is nothing

   'Start of end of sub CreateLPforHistory
   '    Range("A1").Select
   ActiveSheet.Columns("A:A").ColumnWidth = 5
   ActiveSheet.Columns("B:B").ColumnWidth = 13
   ActiveSheet.Columns("C:C").ColumnWidth = 16

   Application.Calculate

   Set rngData = Nothing
   Set rngHeaders = Nothing
   Application.Calculation = lngCalcSetting
   Application.EnableEvents = True
   '    Application.ScreenUpdating = True
   Exit Sub

ErrorHandler:
   If Intersect(rngData, rngHeaders) Is Nothing Or rngData.Rows.Count > 1 Then
      MsgBox "Select only cells from the row of headings," & vbCrLf & "not the column.", , "Not a valid range."
   Else
      Set rngData = Nothing
      strMsgTitle = "Unknown Error in Create Load Profile for History Retuning."
      strMsg = "Make sure your data and selection is OK, then try again."
      strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
      strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
      MsgBox strMsg, , strMsgTitle
   End If

   Set rngData = Nothing
   Set rngHeaders = Nothing
   Application.Calculation = lngCalcSetting
   Application.ScreenUpdating = True

End Sub    'CreateLPforHistoryRetuning

Sub CreateScatterChartByDateRng()
   'gh November 2015 added error handling and suspend
   On Error GoTo ErrorHandler
   Const csProc As String = "CreateScatterChartByDateRng"
   Dim pf As PivotField
   Dim strTitle As String
   Dim strXTitle As String
   Dim bLocalSuspend As Boolean

   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart

   Call CreateScatterChartByDay("ptScatterChartDateRng")
   If Not rngData Is Nothing Then
      With ActiveSheet.PivotTables("ptECAM1")
         .PivotFields("Day").Orientation = xlPageField
         .PivotFields("Day").Position = 4
         On Error Resume Next
         .PivotFields("Occupancy").CurrentPage = "Occ"
         .PivotFields("Occupancy").PivotItems("Occ").Position = 1
         .PivotFields("Occupancy").PivotItems("Unocc").Position = 2
         .PivotFields("Occupancy").PivotItems("Startup").Position = 3
         On Error GoTo 0
         If rngData.Cells.Count > 2 Then
            .DataPivotField.Orientation = xlColumnField
            .PivotFields("DateRng").Orientation = xlPageField
            '.PivotFields("DateRng").Position = 5
         Else
            .PivotFields("DateRng").Orientation = xlColumnField
            '.PivotFields("DateRng").AutoSort xlDescending, "DateRng"
            Call DeleteExtraPivotItems(.PivotFields("DateRng"))
         End If
         For Each pf In .PageFields
            If pf.CurrentPage <> "(All)" Then Range(pf.LabelRange, pf.LabelRange.Offset(0, 1)).Font.FontStyle = "Bold"
         Next pf
         
         Call ElimNonNumbersFromScatterXvals("ptECAM1")
         strTitle = .DataFields(1).Name
         strXTitle = .RowFields(.RowFields.Count).Name
      End With

      With ActiveChart
         .Axes(xlCategory).HasTitle = True
         .Axes(xlCategory).AxisTitle.Characters.Text = strXTitle
         If ActiveSheet.PivotTables("ptECAM1").DataFields.Count = 1 Then
            .Axes(xlValue, xlPrimary).HasTitle = True
            .Axes(xlValue, xlPrimary).AxisTitle.Characters.Text = strTitle
         End If
      End With

      Range("A1").Select
      ActiveSheet.DrawingObjects(1).Placement = xlMove

      Call PureScatter
   End If    'Not rngdata Is Nothing Then

ProcExit:
   On Error Resume Next
   Set rngData = Nothing
   Set pf = Nothing
   '    Application.ScreenUpdating = True
   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
   Resume ProcExit
   Resume

End Sub     'CreateScatterChartByDateRng

Sub ElimNonNumbersFromScatterXvals(strPT As String)
    Dim pvtTable As PivotTable
    Dim pvtField As PivotField
    Dim rng As Range
    Dim iCount As Long
    
    Set pvtTable = ActiveSheet.PivotTables(strPT)
    Set pvtField = pvtTable.RowFields(pvtTable.RowFields.Count)
    Set rng = pvtField.DataRange
    
    For iCount = rng.Cells.Count To 1 Step -1
        If Not Application.WorksheetFunction.IsNumber(rng.Cells(iCount)) Then
            pvtField.PivotItems(rng.Cells(iCount).Value).Visible = False
        End If
    Next iCount
End Sub

Sub CreateScatterChartByDay(WkshtName As String)
   'gh October 2015 added error handling and suspend
   On Error GoTo ErrorHandler
   Const csProc As String = "CreateScatterChartByDay"
   Dim rngHeaders As Range
   Dim cel As Range
   Dim strMsg As String
   Dim strMsgTitle As String
   Dim bLocalSuspend As Boolean

   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart

   If Not IsEcamWkb Then
      Call NotECAMworkbook
      GoTo ProcExit
   End If

   strCurrentSheet = ActiveSheet.Name
   Worksheets("Data").Activate

   strCurrentSheet = ActiveSheet.Name
   Worksheets("Data").Activate
   Application.ScreenUpdating = True

   If rngData Is Nothing Then
      UserForm9ScatterData.Show
   End If

   If Not rngData Is Nothing Then
      Set rngHeaders = Worksheets("Data").Range(Worksheets("Data").Range("C6"), Worksheets("Data").Range("C6").End(xlToRight))
      If Intersect(rngData, rngHeaders) Is Nothing Or rngData.Rows.Count > 1 Or rngData.Cells.Count < 2 Then
         strMsg = "Select just the headers for the points you want, not multiple rows."
         strMsg = strMsg & vbCrLf & vbCrLf & "At least 2 headers must be selected for a scatter chart."
         strMsg = strMsg & vbCrLf & "Select the independent variable first, hold down the Ctrl key, "
         strMsg = strMsg & vbCrLf & "and then select the second and subsequent variables."
         strMsgTitle = "Error in Point Selection"
         MsgBox strMsg, , strMsgTitle
         UserForm9ScatterData.Show
         If Not rngData Is Nothing Then
            If rngData.Rows.Count > 1 Then
               Set rngData = Nothing
               strMsgTitle = "Unknown Error in Create Scatter Chart."
               strMsg = "Make sure your data and selection is OK, then try again."
               strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
               strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
               MsgBox strMsg, , strMsgTitle
               GoTo ProcExit
            End If
         End If
      End If
   End If

   If Not rngData Is Nothing Then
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
         On Error GoTo ErrorHandler
      End If

      ActiveWorkbook.Worksheets("pt1").PivotTables(1).PivotCache. _
         CreatePivotTable TableDestination:=Worksheets(WkshtName).Range("B26"), _
         TableName:="ptECAM1" ', DefaultVersion:=xlPivotTableVersion10

      With ActiveSheet.PivotTables("ptECAM1")
         .ColumnGrand = False
         .HasAutoFormat = False
         .RowGrand = False
         On Error Resume Next
         .RowAxisLayout xlTabularRow
         On Error GoTo 0
      End With

      With ActiveSheet.PivotTables("ptECAM1")
         Call ptPageFieldsGeneral(ActiveSheet.PivotTables("ptECAM1"))
         Call SetPivotItemsPositions(ActiveSheet.PivotTables("ptECAM1"))
            
         On Error Resume Next
            
         .PivotFields("DateTime").NumberFormat = "[$-409]m/d/yy h:mm AM/PM;@"
         '        .PivotFields("DateTime").Subtotals = _
                  Array(False, False, False, False, False, False, False, False, False, False, False, False)
         On Error GoTo ErrorHandler
      End With

      Columns("B:B").EntireColumn.ColumnWidth = 21
      Columns("C:C").EntireColumn.ColumnWidth = 11

      With ActiveSheet.PivotTables("ptECAM1")

         For Each cel In rngData
            If cel.Value = rngData.Cells(1).Value Then
               .PivotFields(rngData.Cells(1).Value).Orientation = xlRowField
               .PivotFields(rngData.Cells(1).Value).AutoSort xlDescending, rngData.Cells(1).Value
               .PivotFields(rngData.Cells(1).Value).Subtotals = Array( _
                  False, False, False, False, False, False, False, False, False, False, False, False)
            Else
               .AddDataField .PivotFields(cel.Value), "Avg " & cel.Value, xlAverage
               .PivotFields("Avg " & cel.Value).NumberFormat = "0.00"
            End If
         Next cel
         If rngData.Cells.Count > 2 Then
            .DataPivotField.Orientation = xlColumnField
            .PivotFields("Day").Orientation = xlPageField
            .PivotFields("Day").Position = 4
         Else
            .PivotFields("Day").Orientation = xlColumnField
         End If
      End With

      Call CreateScatterChartFromPTwithCategory
      ActiveChart.ChartArea.Border.LineStyle = 0

      Selection.Left = Range("g7").Left
      Selection.Top = Range("g7").Top
      
      Call FormatScatterChartStandard
      ActiveChart.ChartArea.Border.LineStyle = 0

   Else
      Worksheets(strCurrentSheet).Activate
   End If    'if not rngdata is nothing

   'Start of end of sub CreateScatterChartByDay
ProcExit:
   On Error Resume Next
   Application.Calculate   'gh wants to know: is this needed here?
   Set rngHeaders = Nothing
   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   '    Application.Calculation = lngCalcSetting
   '    Application.ScreenUpdating = True   'moved from errorhandler
   Exit Sub

ErrorHandler:
   strMsgTitle = "Unknown Error in Create Scatter Chart."
   strMsg = "Make sure your data and selection is OK, then try again."
   strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
   strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
   If Not rngData Is Nothing And Not rngHeaders Is Nothing Then
      If Intersect(rngData, rngHeaders) Is Nothing Or rngData.Rows.Count > 1 Or rngData.Cells.Count < 2 Then
         strMsg = "At least 2 headers must be selected for a scatter chart."
         strMsg = strMsg & vbCrLf & "Select the independent variable first, hold down the Ctrl key, "
         strMsg = strMsg & vbCrLf & "and then select the second and subsequent variables."
         strMsg = strMsg & vbCrLf & vbCrLf & "Select only cells from the row of headings, not the column."
         strMsgTitle = "Not a valid range."
         MsgBox "Select only cells from the row of headings," & vbCrLf & "not the column.", , "Not a valid range."
      Else
         MsgBox strMsg, , strMsgTitle
      End If
   Else
      '        strMsgTitle = "Unknown Error in Create Scatter Chart."
      '        strMsg = "Make sure your data and selection is OK, then try again."
      '        strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
      '        strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
      MsgBox strMsg, , strMsgTitle
   End If

   Set rngData = Nothing   '***should this be in procexit
   'Set rngHeaders = Nothing    '***should this be in procexit
   'Application.Calculation = lngCalcSetting
   'Application.ScreenUpdating = True
   Resume ProcExit
   Resume
End Sub  'CreateScatterChartByDay

Sub CreateScatterChartByOcc()
   'gh November 2015 added error handling and suspend
   On Error GoTo ErrorHandler
   Const csProc As String = "CreateScatterChartByOcc"
   Dim pf As PivotField
   Dim strTitle As String
   Dim strXTitle As String
   Dim bLocalSuspend As Boolean

   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart
   Application.ScreenUpdating = False
   Call CreateScatterChartByDay("ptScatterChartOcc")
   If Not rngData Is Nothing Then
      With ActiveSheet.PivotTables("ptECAM1")
         .PivotFields("Day").Orientation = xlPageField
         .PivotFields("Day").Position = 4
         If rngData.Cells.Count > 2 Then
            .DataPivotField.Orientation = xlColumnField
            '                .PivotFields("Occupancy").Orientation = xlPageField
            On Error Resume Next
            .PivotFields("Occupancy").CurrentPage = "Occ"
            On Error GoTo 0
            .PivotFields("Occupancy").Position = 9
         Else
            .PivotFields("Occupancy").Orientation = xlColumnField
            Call DeleteExtraPivotItems(.PivotFields("Occupancy"))
         End If
            
         For Each pf In .PageFields
            If pf.CurrentPage <> "(All)" Then Range(pf.LabelRange, pf.LabelRange.Offset(0, 1)).Font.FontStyle = "Bold"
         Next pf
         Call ElimNonNumbersFromScatterXvals("ptECAM1")
         strTitle = .DataFields(1).Name
         strXTitle = .RowFields(.RowFields.Count).Name
      End With

      With ActiveChart
         .Axes(xlCategory).HasTitle = True
         .Axes(xlCategory).AxisTitle.Characters.Text = strXTitle
         If ActiveSheet.PivotTables("ptECAM1").DataFields.Count = 1 Then
            .Axes(xlValue, xlPrimary).HasTitle = True
            .Axes(xlValue, xlPrimary).AxisTitle.Characters.Text = strTitle
         End If
      End With

      Range("A1").Select
      ActiveSheet.DrawingObjects(1).Placement = xlMove
    
      Call PureScatter
   End If    'Not rngdata Is Nothing Then

ProcExit:
   On Error Resume Next
   Set rngData = Nothing
   Set pf = Nothing
   '    Application.ScreenUpdating = True
   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
   Resume ProcExit
   Resume

End Sub     'CreateScatterChartByOcc

Sub DataSummaryRawData()
   Application.EnableEvents = False

   Call GetDataforHistory
    
   If gbIsECAM Then    'gh added Oct 2015
      Call CreateHistoryPivotTable("ptDataSummary")
      If gbCancel Then
         gbCancel = False
      Else
         Call FromTimeToDateTime
         Call PT_RangeNames
         Call DataSummaryPivotTable
            
         Set rngData = Nothing
         Range("A1").Select
         Application.EnableEvents = True
      End If
   End If
End Sub

Sub Excel_2007_ChartSetElement()
   ActiveChart.SetElement (msoElementChartTitleNone)
End Sub

Sub Format3D_stacks()
   ActiveChart.ChartGroups(1).GapWidth = 10
   With ActiveChart
      .ChartArea.AutoScaleFont = False
      '        Added for Excel 2007
      .AutoScaling = False
      '        End of Add for Excel 2007
      .DepthPercent = 900
      .GapDepth = 10
      .Elevation = 25
      .Perspective = 20
      .Rotation = 15
      .RightAngleAxes = False
      .HeightPercent = 75
      .Walls.Interior.ColorIndex = 15
      .Floor.Interior.ColorIndex = 16
      With .Axes(xlSeries).TickLabels.Font
         .Name = "Arial"
         .FontStyle = "Regular"
         .Size = 8
      End With

      .HasAxis(xlValue) = True

      With .Axes(xlValue)
         .HasMajorGridlines = True
         With .MajorGridlines.Border
            .ColorIndex = 48
            .Weight = xlHairline
         End With
         With .TickLabels.Font
            .Name = "Arial"
            .Size = 9
         End With
      End With
      With .Axes(xlCategory)
         .TickLabelSpacing = 12
         .TickMarkSpacing = 12
         With .TickLabels.Font
            .Name = "Arial"
            .Size = 9
         End With
         .HasMajorGridlines = True
         With .MajorGridlines.Border
            .ColorIndex = 48
            .Weight = xlHairline
         End With
      End With
      'Added for Excel 2007 to compensate for contour chart needing series Labels at xlHigh
      With .Axes(xlSeries)
         .TickLabelPosition = xlLow
         .TickLabels.Font.Size = 8
      End With
      'End of Added for Excel 2007
   End With
End Sub 'Format3D_stacks

Sub FormatHistoryChart()
   Dim cel As Range
   Dim strTitle1 As String
   Dim strTitle2 As String
   Dim strMsg As String
   Dim strMsgTitle As String
   Dim rngHeaders As Range
    
   Application.ScreenUpdating = False
   Application.EnableEvents = False

   With ActiveChart
      If rngData.Cells.Count <= 2 Then
         strTitle1 = ActiveSheet.PivotTables(1).DataFields(1).LabelRange.Cells(1).Value
         .Axes(xlValue, xlPrimary).HasTitle = True
         .Axes(xlValue, xlPrimary).AxisTitle.Characters.Text = strTitle1
         .Axes(xlValue).AxisTitle.Left = 5
         If rngData.Cells.Count = 2 Then
            strTitle2 = ActiveSheet.PivotTables(1).DataFields(2).LabelRange.Cells(1).Value
            .SeriesCollection(2).AxisGroup = 2
            .SeriesCollection(2).ChartType = xlXYScatterLinesNoMarkers
            .Axes(xlValue, xlSecondary).HasTitle = True
            .Axes(xlValue, xlSecondary).AxisTitle.Characters.Text = strTitle2
         End If
      End If

      .ChartArea.Border.LineStyle = 0
      .Legend.Height = .Legend.Height - 1
      .Legend.Height = .Legend.Height + 1

      On Error Resume Next 'for charts that don't have a Category Axis
      .Axes(xlCategory).TickLabels.Font.Size = 9
      On Error GoTo ErrorHandler
      .HasTitle = False
      
      If Val(Val(Application.Version)) > 11 Then Call Excel_2007_ChartSetElement

      .Legend.Position = xlBottom
      If rngData.Cells.Count = 1 Then
         .HasLegend = False
         .Parent.Height = 320
      Else
         .Parent.Height = 320 + .Legend.Height
      End If
      With .PlotArea
         .Top = 1
         '.Height = 293
         'small PlotArea.Height to give room for "ddd, m/d/yy" format for dates, plus room for 1-line legend.
         .Height = 235    'was .height- ActiveChart.Legend.Height; changed to increase .ChartArea.Height for multi-line legends.
         .Width = 410
         If rngData.Cells.Count = 1 Then .Width = 430
      End With
   End With
        
   'Start of end of FormatHistoryChart
   ActiveSheet.Columns("A:A").ColumnWidth = 5
   ActiveSheet.Columns("B:B").ColumnWidth = 13
   ActiveSheet.Columns("C:C").ColumnWidth = 16

   Application.Calculate
   Call SignifDigitsChartScales
    
   '    Set rngData = Nothing
   Set rngHeaders = Nothing
   '    Application.Calculation = lngCalcSetting
   Application.EnableEvents = True
   Application.ScreenUpdating = True
   Exit Sub

ErrorHandler:
   If Intersect(rngData, rngHeaders) Is Nothing Or rngData.Rows.Count > 1 Then
      MsgBox "Select only cells from the row of headings," & vbCrLf & "not the column.", , "Not a valid range."
   Else
      strMsgTitle = "Unknown Error in Create History Chart."
      strMsg = "Make sure your data and selection is OK, then try again."
      strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
      strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
      MsgBox strMsg, , strMsgTitle
      Set rngData = Nothing
   End If

   Set rngData = Nothing
   Set rngHeaders = Nothing
    
   Application.Calculation = lngCalcSetting
   Application.EnableEvents = True
   Application.ScreenUpdating = True

End Sub    'FormatHistoryChart

Sub RunFormatStdResiduals()
   Call FormatStdResiduals(Selection)
End Sub

Sub FormatStdResiduals(rng As Range, Optional iNegative As Integer = 1)
'  Called from
   '  Sub SEMtracking
   '  FormulasAllSumryData2
   '  Savings
'  No calls out

'  iNegative is to allow savings to be estimated as Baseline Modeled — Actual,
'  which is the negative of Residual, which is Actual — Baseline,
'  and still use this Sub for the significance of savings.

   Dim cel As Range
   Dim iCol As Integer

'   rng.ClearFormats
   
   For Each cel In rng
    If Not IsError(cel.Value) Then
        '      Debug.Print iCount
        If (iNegative * cel.Value) >= 3.5 Then
           cel.Interior.Color = RGB(180, 16, 25)
        ElseIf (iNegative * cel.Value) >= 3 Then
           cel.Interior.Color = RGB(222, 63, 22)
        ElseIf (iNegative * cel.Value) >= 2.5 Then
           cel.Interior.Color = RGB(254, 120, 42)
        ElseIf (iNegative * cel.Value) >= 2 Then
           cel.Interior.Color = RGB(255, 161, 58)
        ElseIf (iNegative * cel.Value) >= 1.5 Then
           cel.Interior.Color = RGB(255, 203, 90)
        ElseIf (iNegative * cel.Value) >= 1 Then
           cel.Interior.Color = RGB(255, 236, 156)
        ElseIf (iNegative * cel.Value) >= 0.5 Then
           cel.Interior.Color = RGB(255, 255, 210)
        ElseIf (iNegative * cel.Value) > -0.5 Then
           '         cel.Interior.Color = RGB(240, 245, 225)
           cel.Interior.Color = RGB(255, 255, 255)
        ElseIf (iNegative * cel.Value) > -1 Then
           cel.Interior.Color = RGB(217, 243, 213)
        ElseIf (iNegative * cel.Value) > -1.5 Then
           cel.Interior.Color = RGB(184, 234, 179)
        ElseIf (iNegative * cel.Value) > -2 Then
           cel.Interior.Color = RGB(146, 216, 144)
        ElseIf (iNegative * cel.Value) > -2.5 Then
           cel.Interior.Color = RGB(103, 195, 114)
        ElseIf (iNegative * cel.Value) > -3 Then
           cel.Interior.Color = RGB(66, 170, 88)
        ElseIf (iNegative * cel.Value) > -3.5 Then
           cel.Interior.Color = RGB(34, 140, 61)
        Else
           cel.Interior.Color = RGB(13, 97, 40)
        End If
    End If
   Next cel
            
End Sub 'FormatStdResiduals

Sub FormatStdResidualsInterimAndPost(rng As Range, Optional iNegative As Integer = 1)
'  Included here to use if desired.
'  Only change to FormatStdResiduals is a wider range,
'  so that the colors are meaningful relative to a baseline model.

'  iNegative is to allow savings to be estimated as Baseline Modeled — Actual,
'  which is the negative of Residual, which is Actual — Baseline,
'  and still use this Sub for the significance of savings

   Dim cel As Range

   Range(rng, rng.End(xlDown)).ClearFormats
   
   For Each cel In rng
      If (iNegative * cel.Value) > 7 Then
         cel.Interior.Color = RGB(180, 16, 25)
      ElseIf (iNegative * cel.Value) > 6 Then
         cel.Interior.Color = RGB(222, 63, 22)
      ElseIf (iNegative * cel.Value) > 5 Then
         cel.Interior.Color = RGB(254, 120, 42)
      ElseIf (iNegative * cel.Value) > 4 Then
         cel.Interior.Color = RGB(255, 161, 58)
      ElseIf (iNegative * cel.Value) > 3 Then
         cel.Interior.Color = RGB(255, 203, 90)
      ElseIf (iNegative * cel.Value) > 2 Then
         cel.Interior.Color = RGB(255, 236, 156)
      ElseIf (iNegative * cel.Value) > 1 Then
         cel.Interior.Color = RGB(255, 255, 210)
      ElseIf (iNegative * cel.Value) > -1 Then
         '         cel.Interior.Color = RGB(240, 245, 225)
         cel.Interior.Color = RGB(255, 255, 255)
      ElseIf (iNegative * cel.Value) > -2 Then
         cel.Interior.Color = RGB(217, 243, 213)
      ElseIf (iNegative * cel.Value) > -3 Then
         cel.Interior.Color = RGB(184, 234, 179)
      ElseIf (iNegative * cel.Value) > -4 Then
         cel.Interior.Color = RGB(146, 216, 144)
      ElseIf (iNegative * cel.Value) > -5 Then
         cel.Interior.Color = RGB(103, 195, 114)
      ElseIf (iNegative * cel.Value) > -6 Then
         cel.Interior.Color = RGB(66, 170, 88)
      ElseIf (iNegative * cel.Value) > -7 Then
         cel.Interior.Color = RGB(34, 140, 61)
      Else
         cel.Interior.Color = RGB(13, 97, 40)
      End If
   Next cel
            
End Sub 'FormatStdResidualsInterimAndPost

Sub FromLPtoHistory()
   Dim dblMin As Double
   Dim dblMax As Double
   Dim mySeries As Series
   '    Dim strFirstDataCell As String
   Dim strFirstCell As String
   Dim strXValues As String
   Dim seriesName As String
   Dim iDateTime As Long
   '    Dim nPT As Integer
   Dim iptName As Integer
   Dim strMsg As String
   Dim strMsgTitle As String
   
   Dim rngMaxRows As Range
   Dim rngFirstCell As Range
   Dim strName As String
   Dim strNumRows As String
   Dim iMaxPointsInSeries As Long
   Dim WS As Worksheet
   Dim rngFirstRow As Range
   Dim rngFinalRowFldCell As Range
   Dim strNumFields As String
   Dim numFields As Integer

   Application.ScreenUpdating = False
   Application.EnableEvents = False

   Set WS = ActiveSheet
   
   ActiveChart.ChartType = xlXYScatterLinesNoMarkers

   nPT = 1
   '    iPTname = 1 * Right(WS.PivotTables(nPT).Name, 1)
   iptName = 1 * Right(WS.PivotTables(nPT).Name, Len(WS.PivotTables(nPT).Name) - 6)
   seriesName = "'" & WS.Name & "'!pt" & iptName & "Field0Category"
   For Each mySeries In ActiveChart.SeriesCollection
      mySeries.XValues = "=" & seriesName
   Next mySeries
   ActiveChart.ChartType = xlXYScatterLinesNoMarkers

   With WS.PivotTables("ptECAM1")
      On Error Resume Next
      .PivotFields("Time").Orientation = xlHidden
      On Error GoTo 0
      .PivotFields("Daytype").CurrentPage = "(All)"

      '        iDateTime = Worksheets("pt1").PivotTables(1).PivotFields("DateTime").PivotItems.Count
      With Worksheets("Data")
         iDateTime = .Range(.Range("C7"), .Range("C7").End(xlDown)).Cells.Count
      End With

      If iDateTime <= 32000 Or Val(Application.Version) >= 12 Then
         With WS.PivotTables("ptECAM1").PivotFields("DateTime")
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

   Call PT_RangeNames

   Call HistoryScalesAdjust

   If iDateTime > 32000 And Val(Application.Version) < 12 Then
      ActiveChart.ChartType = xlLine
      With ActiveChart.Axes(xlCategory)
         .HasMajorGridlines = False
         .HasMinorGridlines = False
      End With
      ActiveChart.Axes(xlCategory).Delete
   End If
   
   Set rngMaxRows = Nothing
   Set rngFirstCell = Nothing
   Set WS = Nothing
   Set rngFirstRow = Nothing
   Set rngFinalRowFldCell = Nothing

End Sub   'FromLPtoHistory

Sub GetDataforHistory()
   Application.ScreenUpdating = False

'   If SheetExists("pt1") = False Then
'      Call SetupFirstPT
'   Else
'      gbIsECAM = True
'   End If
   If SheetExists("pt1") = True Then gbIsECAM = True
    
   'gh added 10/2/15 to handle calling this when there is no ecam data
   If gbIsECAM Then
      strCurrentSheet = ActiveSheet.Name
      Worksheets("Data").Activate
      Application.ScreenUpdating = True  ''' *** Don't delete this line!
    
      If rngData Is Nothing Then
         UserForm8LPdata.Show
      End If
   End If
End Sub    'SetupLPforHistory

Sub HistoryScalesAdjust()
   Dim dblMin As Double
   Dim dblMax As Double
   Dim dblTimePeriodDays As Double
   Dim myChartobj As ChartObject

   Application.ScreenUpdating = False
   On Error GoTo ErrorHandler

   For Each myChartobj In ActiveSheet.ChartObjects
      '    With ActiveSheet.ChartObjects(1).Chart.Axes(xlCategory)
      With myChartobj.Chart.Axes(xlCategory)
         Application.ScreenUpdating = False
         dblMin = Application.WorksheetFunction.Min(Range("pt" & iptName & "Field0Category"))
         dblMax = Application.WorksheetFunction.Max(Range("pt" & iptName & "Field0Category"))
         .MinimumScale = dblMin
         .MaximumScale = dblMax
         dblTimePeriodDays = dblMax - dblMin

         .TickLabels.NumberFormat = "[$-409]ddd, m/d/yyyy"
         .MajorUnitIsAuto = True
         
         If dblTimePeriodDays < 1461 Then  '4 years
            .MajorUnit = 61
         End If
         If dblTimePeriodDays < 730 Then   '2 years
            .MajorUnit = 31
         End If
         If dblTimePeriodDays < 183 Then
            .MajorUnit = 14
         End If
         If dblTimePeriodDays < 61.01 Then
            .MajorUnit = 7
         End If
         If dblTimePeriodDays < 21.01 Then
            .MajorUnit = 3
         End If
         If dblTimePeriodDays < 14.01 Then
            .MajorUnit = 1
         End If
         If dblTimePeriodDays < 4.01 Then
            .TickLabels.NumberFormat = "[$-409]ddd, m/d/yy h:mm AM/PM;@"
            .MajorUnit = 0.5
         End If
         If dblTimePeriodDays < 2.51 Then
            .MajorUnit = 0.25
         End If
         If dblTimePeriodDays < 1.01 Then
            .MajorUnit = 0.08333333333
         End If
         If dblTimePeriodDays < 0.1 Then
            .MajorUnit = 3.4722222222222E-03
         End If
         If dblTimePeriodDays < 0.04 Then
            .MajorUnitIsAuto = True
         End If

      End With
   Next myChartobj
   On Error GoTo 0
   '    Application.ScreenUpdating = True
   Exit Sub
ErrorHandler:
   Application.Calculation = lngCalcSetting
   Application.ScreenUpdating = True
End Sub

Sub NoLinesBetweenContours()
   '   This sub eliminates the lines on a contour chart

   Dim LegEntry As LegendEntry
   Dim ChtHasLegend As Boolean
   Dim ChtPlotWidth As Integer
   Dim ChtPlotHeight As Integer
   Dim ChtDepthPercent As Integer
   Dim ChtHeightPercent As Integer
   Dim LegFontSize As Integer
   Dim myCht As Chart
   Dim bScreenUpdating As Boolean

   bScreenUpdating = Application.ScreenUpdating
   Application.ScreenUpdating = False

   Set myCht = ActiveChart

   ChtHasLegend = False
   If myCht.HasLegend = True Then ChtHasLegend = True

   On Error Resume Next
   With myCht
      ChtPlotWidth = .PlotArea.Width
      ChtPlotHeight = .PlotArea.Height
      ChtDepthPercent = .DepthPercent
      ChtHeightPercent = .HeightPercent
      .HasLegend = True
      LegFontSize = .Legend.Font.Size
      .Legend.Font.Size = 1

      For Each LegEntry In .Legend.LegendEntries
         LegEntry.LegendKey.Border.LineStyle = xlNone
      Next LegEntry

      .Legend.Font.Size = LegFontSize
      .HasLegend = ChtHasLegend
      .PlotArea.Width = ChtPlotWidth
      .PlotArea.Height = ChtPlotHeight
      .DepthPercent = ChtDepthPercent
      .HeightPercent = ChtHeightPercent
   End With
   On Error GoTo 0

   Set myCht = Nothing
   Application.ScreenUpdating = bScreenUpdating

End Sub 'NoLinesBetweenContours

Sub Outliers(strRemove As String)
   Dim srs As Series
   Dim i As Long
   Dim nPoints As Long
   Dim strWS As String
   Dim chtObj As ChartObject
   Dim iPT As Integer
   Dim dblStdResid As Double
   Dim dblDateHour As Double
   Dim strDateHour As String
   Dim rngHeaders As Range
   Dim rngStdResids As Range
   Dim rngDateHour As Range
   Dim dblResidValue As Double
   Dim iColsPerPT As Integer
   Dim strMsg As String
   Dim dblTscore As Double
   Dim WS As Worksheet
   Dim iCellsPerTimeStamp As Integer
   
   If ActiveChart Is Nothing Then
      strMsg = "This is not a model worksheet or not a chart of a model." & vbCrLf & "Activate a model worksheet and select a chart before using this capability."
      MsgBox strMsg, vbOKOnly, "Not a model worksheet or chart of a model"
      If strRemove = "Remove" Then
        gbCancel = True
      End If
      Exit Sub
   End If
   
   Set chtObj = ActiveChart.Parent
   
   If NameExists("strFuel") Then gsFuel = Evaluate(ActiveWorkbook.Names("strFuel").Value)
   If NameExists("gsFuel") Then gsFuel = Evaluate(ActiveWorkbook.Names("gsFuel").Value)
   Set srs = ActiveChart.SeriesCollection(1)
   
   strMV_DaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
   Set WS = ActiveSheet
   strWS = Left(WS.Name, 6)
   If strWS <> "BaseBy" And strWS <> "PostBy" Then
      strMsg = "This is not a model worksheet or not a chart of a model." & vbCrLf & "Activate a model worksheet and select a chart before using this capability."
      MsgBox strMsg, vbOKOnly, "Not a model worksheet or chart of a model"
   Else
      If strWS = "BaseBy" And Not SheetExists("BaseSumry" & strMV_DaytypeOrOccupancy & gsFuel) Then Call ModelSumry("Base")
      If strWS = "PostBy" And Not SheetExists("PostSumry" & strMV_DaytypeOrOccupancy & gsFuel) Then Call ModelSumry("Post")
   
      Set rngHeaders = Worksheets("Data").Range(Worksheets("Data").Range("C6"), Worksheets("Data").Range("C6").End(xlToRight))

      Set rngStdResids = rngHeaders.Find("Std Resid", LookIn:=xlValues, lookat:=xlPart)
      iColsPerPT = Evaluate(ActiveWorkbook.Names("iColsPerPT").Value)
      
      If NameExists("ConfLvlOutlier") Then
         dblConfLvlOutlier = Evaluate(ActiveWorkbook.Names("ConfLvlOutlier").Value)
      Else
         dblConfLvlOutlier = 0.995
         ActiveWorkbook.Names.Add Name:="ConfLvlOutlier", RefersToR1C1:=dblConfLvlOutlier
      End If
      If dblConfLvlOutlier < 0.1 Then dblConfLvlOutlier = 0.995
    
      WS.Activate
      chtObj.Select
      'Assume a 2p model for approximation of Degrees of Freedom
      dblTscore = Application.WorksheetFunction.TInv(1 - dblConfLvlOutlier, ActiveChart.SeriesCollection(1).Points.Count - 2)
            
      With Worksheets("Data")
         .Range(.Range("C7"), .Range("C7").End(xlDown)).Offset(0, 18).NumberFormat = "General"
      End With
      
      With srs
         iPT = Mid(.Formula, InStr(.Formula, "pt") + 2, InStr(.Formula, "Field") - (InStr(.Formula, "pt") + 2))
         nPoints = .Points.Count
         For i = 1 To nPoints
            dblDateHour = Range("B39").Offset(i, (iPT - 1) * iColsPerPT)
            strDateHour = Format(dblDateHour, "m/d/yy  h AM/PM")
            With Worksheets("Data")
               Set rngDateHour = .Range(.Range("C7"), .Range("C7").End(xlDown)).Offset(0, 18).Find(dblDateHour, LookIn:=xlFormulas, lookat:=xlWhole)
            End With
            dblResidValue = rngDateHour.Offset(0, rngStdResids.Column - rngDateHour.Column).Value

            If Abs(dblResidValue) > dblTscore Then
               With .Points(i)
                  '                  .MarkerStyle = -4168
                  '                  .MarkerStyle = 1
'                                    .MarkerSize = .MarkerSize + 1
                  .Format.Fill.Visible = msoTrue
                  '                  .Format.Fill.ForeColor.RGB = RGB(112, 48, 160)
                  '                  .Format.Fill.ForeColor.RGB = RGB(0, 176, 80)
                  '                  .Format.Line.Visible = msoFalse
                  .Format.Line.Weight = 1.5
                  .Format.Line.Weight = 2#
                  .Format.Line.ForeColor.RGB = RGB(0, 190, 0)
               End With
               iCellsPerTimeStamp = Application.WorksheetFunction.CountIf(Range(rngDateHour, rngDateHour.End(xlDown)), "=" & rngDateHour.Value)
               If strRemove = "Remove" Then Range(rngDateHour, rngDateHour.Offset(iCellsPerTimeStamp - 1, 0)).Offset(0, -1).Value = "Outlier"
            End If
            .ChartType = xlXYScatter
         Next i
      End With
      
      With Worksheets("Data")
         .Range(.Range("C7"), .Range("C7").End(xlDown)).Offset(0, 18).NumberFormat = "m/d/yy  h AM/PM"
      End With
      
      Set WS = Nothing
   End If
End Sub 'Outliers

Sub OutliersEliminate()
    Call Outliers("Remove")
    If gbCancel Then
        gbCancel = False
    Else
        Call AddNewData
    End If
End Sub

Sub OutliersHighlight()
   Call Outliers("Keep")
End Sub

Sub OutliersNoHighlight()
   Dim srs As Series
   Dim strMsg As String
   Dim strWS As String
   
   If ActiveChart Is Nothing Then
      strMsg = "This is not a model worksheet or not a chart of a model." & vbCrLf & "Activate a model worksheet and select a chart before using this capability."
      MsgBox strMsg, vbOKOnly, "Not a model worksheet or chart of a model"
      Exit Sub
   End If
   
   strMV_DaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
   strWS = Left(ActiveSheet.Name, 6)
   If strWS <> "BaseBy" And strWS <> "PostBy" Then
      strMsg = "This is not a model worksheet or not a chart of a model." & vbCrLf & "Activate a model worksheet and select a chart before using this capability."
      MsgBox strMsg, vbOKOnly, "Not a model worksheet or chart of a model"
   Else
      Set srs = ActiveChart.SeriesCollection(1)
      srs.MarkerStyle = xlAutomatic
      srs.MarkerStyle = 2
      srs.MarkerSize = 5
   End If
End Sub 'OutliersNoHighlight

Sub CallSEMtracking()
    Call SEMtracking("Base", "AutomateSEMtrack")
End Sub

Sub SEMtracking(Optional strBasePostSvgs As String, Optional strAutomateSEMtrack As String)
'  Called from UI
'  Calls the following:
   '  CreateLoadProfile
   '  FormatStdResiduals (2 places)
   
   'gh November 2015 added error handling and suspend
   On Error GoTo ErrorHandler
   Const csProc As String = "SEMtracking"
   Dim bLocalSuspend As Boolean
   Dim strMsg As String
   Dim strMsgTitle As String
   Dim strWSname As String
   Dim rngTable As Range
   Dim cel As Range
   Dim strStdResid As String
   Dim rngHeaders As Range
   Dim rngStdResids As Range
   Dim strFuel As String
   Dim pivFld As PivotField
   Dim slicerItm As SlicerItem
   Dim slCache As SlicerCache

   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart

   If SheetExists("pt1") = True Then gbIsECAM = True
    
   If Not gbIsECAM Then
      GoTo ProcExit
   End If
   
   If NameExists("strNrmlzBillingData") Then
      strNrmlzBillingData = Evaluate(ActiveWorkbook.Names("strNrmlzBillingData").Value)
   Else
      strNrmlzBillingData = "No"
   End If
   strMV_DaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)

   With Worksheets("Data")
      Set rngHeaders = .Range(.Range("C6"), .Range("C6").End(xlToRight))
   End With
      
   If NameExists("strFuel") Then gsFuel = Evaluate(ActiveWorkbook.Names("strFuel").Value)
   If NameExists("gsFuel") Then gsFuel = Evaluate(ActiveWorkbook.Names("gsFuel").Value)
   If strAutomateSEMtrack = "AutomateSEMtrack" And Len(gsFuel) > 0 Then
      Set rngData = rngHeaders.Find(gsFuel & " Residual", LookIn:=xlValues)
   End If
   
   strWSname = "PerfTracking"
   If SheetExists(strWSname) Then Worksheets(strWSname).Delete
   
'   Call CreateLoadProfile(csProc)
'   Worksheets("SEMtracking").Name = "PerfTracking"

'Call SuspendEnd(csProc)
   If rngData Is Nothing Then
       Worksheets("Data").Activate
      Application.ScreenUpdating = True
      UserForm8LPdata.Show
   End If
    Application.ScreenUpdating = False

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
               GoTo ProcExit
            End If
         End If
      End If

'Call SuspendStart

        Worksheets.Add
        strWSname = "PerfTracking"
        ActiveSheet.Name = strWSname
        ActiveWindow.DisplayGridlines = False
        
        ActiveWorkbook.Worksheets("pt1").PivotTables(1).PivotCache. _
           CreatePivotTable TableDestination:=Worksheets(strWSname).Range("B26"), _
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
    '      .PivotFields("Time").Orientation = xlHidden
    '      .PivotFields("Day").Orientation = xlHidden
          If strMV_DaytypeOrOccupancy = "Occ" Then
             .PivotFields("Hour").Orientation = xlColumnField
          End If
          With .PivotFields("Date")
            .Orientation = xlRowField
            .AutoSort xlDescending, "Date"
          End With
          If strNrmlzBillingData <> "NrmlzBillingData" Then
             .PivotFields("Date").NumberFormat = "ddd, m/d/yyyy;@"
          End If
    '            .PivotFields("DateRng").CurrentPage = strBasePost
          Set rngTable = .DataBodyRange
       End With
       
       If Right(rngData.Value, 9) = "Std Resid" Then
          Call FormatStdResiduals(rngTable)
          With ActiveSheet.PivotTables("ptECAM1")
             .DataFields(.DataFields(1).Name).NumberFormat = "#,##0.00"
          End With
       Else
          With ActiveSheet.PivotTables("ptECAM1")
''''''             .DataFields(.DataFields(1).Name).Orientation = xlHidden
             
             '  Need to find "Std Resid" field to use as temporary DataField ******************************
             '  Issue: There could be more than 1 "Std Resid" field! ******************************
             Set rngStdResids = rngHeaders.Find(gsFuel & " Std Resid", LookIn:=xlValues)
             .AddDataField .PivotFields(rngStdResids.Value), "Avg " & rngStdResids.Value, xlAverage
             Set rngTable = .DataBodyRange
             Call FormatStdResiduals(rngTable)
    '         Call FormatStdResidualsInterimAndPost(rngTable)  'This is available to give StdResiduals coloring appropriate for post, rather than all green.
             .DataFields(.DataFields(1).Name).Orientation = xlHidden
             .AddDataField .PivotFields(rngData.Cells(1, 1).Value), "Avg " & rngData.Cells(1, 1).Value, xlAverage
             .DataFields(.DataFields(1).Name).NumberFormat = "#,##0"
             
          End With
       End If
    '   Columns("C").ColumnWidth = 12.5
        Columns("D:Z").EntireColumn.AutoFit
        Columns("C").ColumnWidth = Columns("D").ColumnWidth
    
       If Not rngData Is Nothing Then
          Range("A1").Select
       End If    'Not rngdata Is Nothing Then
       
        ActiveWindow.Zoom = 60
        Range("A1").Select
        ActiveWindow.SmallScroll Down:=24
        Range("AA26").Select
        ActiveWindow.DisplayGridlines = False
        
        For Each slCache In ActiveWorkbook.SlicerCaches
            If slCache.Name = "Slicer_DateRng" Then slCache.Delete
        Next slCache
        ActiveWorkbook.SlicerCaches.Add2(ActiveSheet.PivotTables("ptECAM1"), "DateRng") _
            .Slicers.Add ActiveSheet, , "DateRng", "DateRng", Range("AB26").Top, Range("AB26").Left, 144, 210
    '    ActiveWorkbook.SlicerCaches.Add2(ActiveSheet.PivotTables("ptECAM1"), "Daytype") _
    '        .Slicers.Add ActiveSheet, , "Daytype", "Daytype", Range("AE26").Top, Range("AE26").Left, 144, 210
    '    ActiveWorkbook.SlicerCaches.Add2(ActiveSheet.PivotTables("ptECAM1"), "Weekday") _
    '        .Slicers.Add ActiveSheet, , "Weekday", "Weekday", Range("AH26").Top, Range("AH26").Left, 144, 210
            
        If strBasePostSvgs = "Base" Then
            With ActiveWorkbook.SlicerCaches("Slicer_DateRng")
                .SlicerItems("Baseline").Selected = True
                For Each slicerItm In .SlicerItems
                    If slicerItm.Name <> "Baseline" Then slicerItm.Selected = False
                Next slicerItm
            End With
        End If
    End If
    
    Call SEMtrack_Key
    Range("AA26").Select
   
ProcExit:
   On Error Resume Next
   Set rngData = Nothing
   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   Set rngTable = Nothing
   Set cel = Nothing
   Set rngStdResids = Nothing
   Set rngHeaders = Nothing
   Set slCache = Nothing
   Set slicerItm = Nothing
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
   Resume ProcExit
   Resume
End Sub 'SEMtracking

Sub SEMtrack_Key()
    Range("AF26").Font.Bold = True
    Range("AF26").Value = "Color Key"
    Range("AF27").Value = "Std. Residual"
    Range("AF28").Value = "Deviation from Expected"
    Range("AF26:AG28").HorizontalAlignment = xlCenterAcrossSelection
    Range("AF29").Value = "From"
    Range("AG29").Value = "To"
    Range("AF29:AG29").HorizontalAlignment = xlCenter
    
    Range("AH30").Value = "  High Use"
    Range("AH45").Value = "  Low Use"
   
    Range("AF30").Value = 3.5
    Range("AG30").Value = 1000
    Range("AF31:AF37").FormulaR1C1 = "=R[-1]C-0.5"
    Range("AG31:AG37").FormulaR1C1 = "=RC[-1]+0.499"
    
    Range("AF38").Value = 0
    Range("AF39:AF45").FormulaR1C1 = "=R[-1]C-0.5"
    Range("AG38:AG44").FormulaR1C1 = "=RC[-1]-.499"
    Range("AG45").Value = -1000
    
    Range("AF30:AG45").Formula = Range("AF30:AG45").Value
    Range("AF30:AG45").NumberFormat = ("0.000")
    Range("AG30,AG45").NumberFormat = ("#,##0.")
    
    Columns("AF:AG").ColumnWidth = 7
    Call FormatStdResiduals(Range("AF30:AG45"))
    
    Range("AF30:AG30").Font.Color = RGB(255, 255, 255)
    Range("AF45:AG45").Font.Color = RGB(255, 255, 255)
    
    
End Sub

Sub SurfaceChartColors()
'  Called by ContourChart
'  Makes no calls

   Application.ScreenUpdating = False
   On Error Resume Next

   With ActiveChart.Legend
      .LegendEntries(16).LegendKey.Interior.Color = RGB(180, 16, 25)
      .LegendEntries(15).LegendKey.Interior.Color = RGB(222, 63, 22)
      .LegendEntries(14).LegendKey.Interior.Color = RGB(254, 120, 42)
      .LegendEntries(13).LegendKey.Interior.Color = RGB(255, 161, 58)
      .LegendEntries(12).LegendKey.Interior.Color = RGB(255, 203, 90)
      .LegendEntries(11).LegendKey.Interior.Color = RGB(255, 236, 156)
      .LegendEntries(10).LegendKey.Interior.Color = RGB(255, 255, 200)
      .LegendEntries(9).LegendKey.Interior.Color = RGB(240, 245, 225)
      .LegendEntries(8).LegendKey.Interior.Color = RGB(217, 243, 213)
      .LegendEntries(7).LegendKey.Interior.Color = RGB(184, 234, 179)
      .LegendEntries(6).LegendKey.Interior.Color = RGB(146, 216, 144)
      .LegendEntries(5).LegendKey.Interior.Color = RGB(103, 195, 114)
      .LegendEntries(4).LegendKey.Interior.Color = RGB(66, 170, 88)
      .LegendEntries(3).LegendKey.Interior.Color = RGB(34, 140, 61)
      .LegendEntries(2).LegendKey.Interior.Color = RGB(13, 97, 40)
      .LegendEntries(1).LegendKey.Interior.Color = RGB(9, 50, 25)
   End With
   On Error GoTo 0
   'Application.ScreenUpdating = True

End Sub 'StdResidChartColors

Sub TestObjectSelections()
   Dim Obj As Object
   Dim objSelection As Object
   Dim iObj As Integer
   Dim chtObj As ChartObject
    
   Set objSelection = ActiveSheet.ChartObjects(2)
   For Each chtObj In ActiveSheet.ChartObjects
      '        chtObj.Select
      objSelection = Union(chtObj, objSelection)
   Next chtObj
        
   iObj = 0
   Set objSelection = Selection
   For Each Obj In objSelection
      iObj = iObj + 1
   Next Obj
   Debug.Print iObj
End Sub
