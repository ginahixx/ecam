Attribute VB_Name = "modzKoran"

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

Sub SelectionNotPivotTable()
    'This Sub makes sure that the activecell is not in a PivotTable.
    'If the ActiveCell is in a PivotTable, creating a chart would result in a PivotChart instead of a normal chart.
    Dim pvtTable As PivotTable
    Dim rngPvtTables As Range
    
    Set rngPvtTables = Nothing
        
    For Each pvtTable In ActiveSheet.PivotTables
        With pvtTable
            If rngPvtTables Is Nothing Then
                Set rngPvtTables = .TableRange2
            Else
                Set rngPvtTables = Union(rngPvtTables, .TableRange2)
            End If
        End With
    Next pvtTable

    If TypeName(Selection) <> "Range" Then Range("A1").Select
'    If Not Intersect(ActiveCell, rngPvtTables) Is Nothing Then

    If Not Intersect(ActiveCell.CurrentRegion, rngPvtTables) Is Nothing Then
        Range("A1").Select
        Do Until Intersect(ActiveCell, rngPvtTables) Is Nothing
            Selection.Offset(0, 1).Select
        Loop
    End If
    
    Do Until Application.WorksheetFunction.CountA(Selection.CurrentRegion) = 0
        Selection.Offset(0, 1).Select
    Loop
    
    Set rngPvtTables = Nothing
    Set pvtTable = Nothing
End Sub

Sub CreateLineChartFromPT()

    Dim chtName As String
    Dim WS As Worksheet
    Dim wb As Workbook
    Dim mySeries As Series
    Dim seriesName As String
    Dim seriesValues As String
    Dim seriesXvalues As String
    Dim numFields As Integer
    Dim i As Integer
    Dim pvtTable As PivotTable
    Dim iptName As Integer

    Application.ScreenUpdating = False

    Set WS = ActiveSheet
    Set wb = ActiveWorkbook


    Call PT_RangeNames
    
    Call SelectionNotPivotTable
    Charts.Add
    ActiveChart.ChartType = xlLine

    On Error Resume Next
    
    ActiveChart.Legend.LegendEntries(1).LegendKey.Delete
    On Error GoTo 0

    nPT = 1
    iptName = 1 * Right(WS.PivotTables(nPT).Name, Len(WS.PivotTables(nPT).Name) - 6)
    numFields = Evaluate(WS.Names("pt" & iptName & "NumFields").RefersTo)

    For i = 1 To numFields
        ActiveChart.SeriesCollection.NewSeries
        seriesName = WS.Name & "!pt" & iptName & "FieldName" & Format(i, "00")
        seriesValues = "'" & WS.Name & "'!pt" & iptName & "Field" & Format(i, "00")
        ActiveChart.SeriesCollection(i).Name = "=" & seriesName
        ActiveChart.SeriesCollection(i).Values = "=" & seriesValues
    Next i

    ActiveChart.ChartType = xlLine

    seriesName = "'" & WS.Name & "'!pt" & iptName & "Field0Category"
    ActiveChart.SeriesCollection(1).XValues = "=" & seriesName

    With ActiveChart
        .Legend.Font.Size = 8
        .Location where:=xlLocationAsObject, Name:=WS.Name
'       On error statements added for Excel 2007
        On Error Resume Next
        .ChartArea.AutoScaleFont = False
        On Error GoTo 0
    End With

    ActiveSheet.DrawingObjects(1).Placement = xlMove

    ActiveWindow.Visible = False
    '    Application.ScreenUpdating = True

    Set wb = Nothing
    Set WS = Nothing

End Sub

Sub PureScatter()
   Dim strMyStr As String
   Dim iDateTimeEnd As Long
   Dim iDateTimeStart As Long
   Dim iDateTime As Long
   Dim strMsg As String
   Dim strMsgTitle As String
   Dim strFirstDataCellName As String
   
   Dim iPosition As Integer

   Application.ScreenUpdating = False

   On Error GoTo ErrorHandler

   If ActiveSheet.PivotTables("ptECAM1").RowFields.Count = 1 Then
      'Scatter chart will be changed from aggregated values of the independent variable to the most granular values.
      iDateTime = Worksheets("pt1").PivotTables(1).PivotFields("DateTime").PivotItems.Count

      If iDateTime < 32000 Or Val(Application.Version) >= 12 Then
'         iPosition = 1
'         If ActiveSheet.PivotTables("ptECAM1").RowFields(1).Name = "Date" Then iPosition = 2
         With ActiveSheet.PivotTables("ptECAM1").PivotFields("DateTime")
            .Orientation = xlRowField
            .Position = 1
'            .Position = iPosition
'            If ActiveSheet.PivotTables("ptECAM1").RowFields.Count = 2 Then
'               If ActiveSheet.PivotTables("ptECAM1").PivotFields("Date").Hidden = False Then .Position = 2
'            End If
            .Subtotals = Array(False, False, False, False, False, False, False, False, False, False, False, False)
            .AutoSort xlDescending, "DateTime"
         End With
      Else
         strMsg = "There are more timestamps than your version of Excel can put in a PivotTable."
         strMsg = strMsg & vbCrLf & "The scatter chart will use an average of the dependent values at each value of the independent variable."
         strMsg = strMsg & vbCrLf & "You can still create a scatter chart of all the data, up to the maximum number of points allowed in a chart,"
         strMsg = strMsg & vbCrLf & "through typical Excel methods, not basing the chart on a PivotTable."
         strMsgTitle = "Too Many Timestamps"
         MsgBox strMsg, , strMsgTitle
      End If

   Else
      If ActiveSheet.PivotTables("ptECAM1").RowFields.Count = 2 Then
         'Scatter chart will be changed from the most granular values the independent variable to aggregated values.
         With ActiveSheet.PivotTables("ptECAM1").PivotFields("DateTime")
            .Orientation = xlPageField
         End With
         With ActiveSheet.PivotTables("ptECAM1").RowFields(1)
            .PivotItems(1).Visible = False
            .PivotItems(1).Visible = True
         End With
      End If
   End If

   iptName = 1
   '    strFirstDataCellName = ActiveSheet.Name & "!pt" & iptName & "FirstDataCell"
   '    ActiveWorkbook.Names.Add Name:=strFirstDataCellName, RefersTo:=ActiveSheet.PivotTables("ptECAM1").DataBodyRange.Cells(0, 1)
   Call PT_RangeNames
   If ActiveSheet.PivotTables("ptECAM1").RowFields.Count = 1 Then
      'Scatter chart is aggregated values.
      With ActiveSheet.PivotTables("ptECAM1").RowFields(1)
         .PivotItems(1).Visible = False
         .PivotItems(1).Visible = True
      End With
   End If
   Application.ScreenUpdating = True
   Exit Sub    'PureScatter

ErrorHandler:
   strMsg = "There are more timestamps than your version of Excel can put in a PivotTable."
   strMsg = strMsg & vbCrLf & "You can still create a scatter chart through typical Excel methods."
   strMsgTitle = "Too Many Data Timestamps"
   MsgBox strMsg, , strMsgTitle
   Application.ScreenUpdating = True
   Application.Calculation = xlAutomatic  'lngCalcSetting
End Sub    'PureScatter

Sub CreateScatterChartFromPTwithCategory()

    Dim chtName As String
    Dim WS As Worksheet
    Dim wb As Workbook
    Dim mySeries As Series
    Dim seriesName As String
    Dim seriesValues As String
    Dim seriesXvalues As String
    Dim numFields As Integer
    Dim i As Integer
    Dim pvtTable As PivotTable
    Dim iptName As Integer

    Application.ScreenUpdating = False

    Set WS = ActiveSheet
    Set wb = ActiveWorkbook
    
    Call PT_RangeNames
    
    

    nPT = 1
    iptName = 1 * Right(WS.PivotTables(nPT).Name, Len(WS.PivotTables(nPT).Name) - 6)
    
    Call SelectionNotPivotTable
    
    Charts.Add
    ActiveChart.ChartType = xlXYScatter
   ActiveChart.Location where:=xlLocationAsObject, Name:=WS.Name

    On Error Resume Next
    ActiveChart.Legend.LegendEntries(1).LegendKey.Delete
    On Error GoTo 0
    
    
    
    numFields = Evaluate(WS.Names("pt" & iptName & "NumFields").RefersTo)

   With ActiveChart
      For i = 1 To numFields
         .SeriesCollection.NewSeries
         seriesName = "'" & WS.Name & "'!pt" & iptName & "FieldName" & Format(i, "00")
         seriesValues = "'" & WS.Name & "'!pt" & iptName & "Field" & Format(i, "00")
         seriesXvalues = "'" & WS.Name & "'!pt" & iptName & "Field0Category"
         '        ActiveChart.SeriesCollection(i).Name = "=" & seriesName
         .SeriesCollection(i).Values = "=" & seriesValues
         .SeriesCollection(i).XValues = "=" & seriesXvalues
         .SeriesCollection(i).Name = "=" & seriesName
         '        ActiveChart.SeriesCollection(i).MarkerSize = 3
      Next i
   End With

    '    ActiveChart.SeriesCollection(1).Delete
    '    With ActiveChart didn't work here.
    '    Suspect it has to do with moving the chart via ActiveChart.location, but doing that separately still didn't work.
    ActiveChart.Legend.Font.Size = 8
    ActiveChart.ChartArea.AutoScaleFont = False
    ActiveChart.ChartType = xlXYScatter
    ActiveSheet.DrawingObjects(1).Placement = xlMove

    ActiveWindow.Visible = False

    '    Application.ScreenUpdating = True
    Set wb = Nothing
    Set WS = Nothing

End Sub ' CreateScatterChartFromPTwithCategory

Sub CreateScatterChartsFromPT(Optional bStatic As Boolean = False)
   'Called From
   '  MVcontrol
   'Calls
   '  PT_RangeNames
   '  SelectionNotPivotTable
   '  FormatScatterChartStandard

    
   On Error GoTo ErrorHandler
   Const csProc As String = "CreateScatterChartsFromPT"
   Dim chtName As String
   Dim WS As Worksheet
   Dim wb As Workbook
   Dim mySeries As Series
   Dim seriesName As String
   Dim seriesValues As String
   Dim seriesXvalues As String
   Dim numFields As Integer
   Dim i As Integer
   Dim pvtTable As PivotTable

   Application.ScreenUpdating = False

   Set WS = ActiveSheet
   Set wb = ActiveWorkbook
    
   If bStatic = False Then
      Call PT_RangeNames
   Else
      Call PT_RangeNames(bStatic)
   End If

   nPivots = WS.PivotTables.Count
    
   For nPT = 1 To nPivots
      iptName = 1 * Right(WS.PivotTables(nPT).Name, Len(WS.PivotTables(nPT).Name) - 6)
      Set pvtTable = WS.PivotTables(nPT)
        
      Call SelectionNotPivotTable
            
      Charts.Add
      ActiveChart.ChartType = xlXYScatter
      ActiveChart.Location where:=xlLocationAsObject, Name:=WS.Name
      ActiveChart.Parent.Name = "Chart" & iptName
      With ActiveChart
         Do Until .SeriesCollection.Count = 0
            .SeriesCollection(1).Delete
         Loop
      End With
            
            
      If bStatic = False Then
         numFields = Evaluate(WS.Names("pt" & iptName & "NumFields").RefersTo)
      Else
         numFields = 3
      End If
      
      '   For scatter independent variable from first DataField
      With ActiveChart
         For i = 1 To numFields - 1
            .SeriesCollection.NewSeries
            seriesName = WS.Name & "!pt" & iptName & "FieldName" & Format(i, "00")
            seriesValues = "'" & WS.Name & "'!pt" & iptName & "Field" & Format(i, "00")
            seriesXvalues = "'" & WS.Name & "'!pt" & iptName & "Field01"
            .SeriesCollection(i).Values = "=" & seriesValues
            .SeriesCollection(i).XValues = "=" & seriesXvalues
            .SeriesCollection(i).Name = "=" & seriesName
            ActiveChart.SeriesCollection(i).MarkerSize = 3
         Next i
      End With
        
      With ActiveChart
         .SeriesCollection(1).Delete
         .Legend.Font.Size = 8
'        On error statements added for Excel 2007
         On Error Resume Next
         .ChartArea.AutoScaleFont = False
         On Error GoTo 0
         .ChartType = xlXYScatter
      End With
            
      ActiveSheet.DrawingObjects(nPT).Placement = xlMove
        
      Call FormatScatterChartStandard
        
      With ActiveChart
         .Parent.Left = pvtTable.TableRange1.Cells(1, 6).Left
         .Parent.Top = WS.Range("A8").Top
         .Parent.Width = 425
         If WS.Name = "HourlyByPrePost" Then .Parent.Top = pvtTable.TableRange1.Cells(1, 1).Offset(-18, 0).Top
         On Error GoTo 0
         If .SeriesCollection.Count = 1 Then
            .HasLegend = False
            .HasTitle = False
         End If
      End With
        
   Next nPT
    
   '        Application.ScreenUpdating = True

ProcExit:
   On Error Resume Next
   Set wb = Nothing
   Set WS = Nothing
   'If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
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

End Sub ' CreateScatterChartsFromPT

Sub FormatChartStandard()
   '    Application.ScreenUpdating = False
   With ActiveChart
      With .ChartArea
         .Interior.ColorIndex = 2
         .AutoScaleFont = False
         .Border.LineStyle = 0
         .Font.Name = "Arial"
         .Height = 308
         .Width = 460
      End With

      With ActiveSheet.ChartObjects(1)
         If ActiveSheet.ChartObjects.Count = 1 Then
            .Left = Range("E1").Left + 1
            .Top = Range("E1").Top + 1
         End If
'         .Height = 308
'         .Width = 460
      End With

      With .PlotArea
         .Border.Weight = xlThin
         .Border.LineStyle = xlAutomatic
         .Interior.ColorIndex = 52
         On Error Resume Next
         .Format.Fill.ForeColor.RGB = RGB(234, 234, 234)
         On Error GoTo 0
      End With

      If .HasAxis(xlCategory) = True Then
         With .Axes(xlCategory)
            .HasMajorGridlines = True
            .MajorTickMark = xlNone
            .TickLabels.Orientation = xlUpward
            If .TickLabels.NumberFormat <> "General" And Not .TickLabels.NumberFormat Like "0*" Then
               On Error Resume Next
               .AxisBetweenCategories = False
               On Error GoTo 0
            End If
            With .MajorGridlines.Border
               .ColorIndex = 8
               .Weight = xlHairline
               .LineStyle = xlContinuous
            End With
            On Error Resume Next
            .MajorGridlines.Format.Line.ForeColor.RGB = RGB(220, 220, 220)
            On Error GoTo 0
         End With
         On Error Resume Next
         .Axes(xlCategory).TickLabelSpacing = Int(.SeriesCollection(1).Points.Count / 12)
         On Error GoTo 0
         .Axes(xlCategory).TickMarkSpacing = .Axes(xlCategory).TickLabelSpacing
      End If

      With .Axes(xlValue)
         .HasMajorGridlines = True
         .HasMinorGridlines = False
         .MajorTickMark = xlNone
         .MinorTickMark = xlNone
         .TickLabelPosition = xlNextToAxis
         .MajorGridlines.Border.ColorIndex = 8
         On Error Resume Next
         .MajorGridlines.Format.Line.ForeColor.RGB = RGB(220, 220, 220)

         On Error GoTo 0
      End With
        
      If .HasLegend = True Then
         With .Legend
            .AutoScaleFont = False
            .Interior.ColorIndex = 52
            .Font.Name = "Arial"
            .Font.Size = 8
            On Error Resume Next
            .Format.Fill.ForeColor.RGB = 15395562
            On Error GoTo 0
         End With
      End If
              
      Call SignifDigitsChartScales
   End With
End Sub  'FormatChartStandard

Sub FormatScatterChartStandard()
'Calls
'    Sub SignifDigitsChartScales
'Called by
'    Sub CreateScatterChartByDay
'    Sub CreateScatterChartsFromPT
   
   Dim mySeries As Series

   Application.ScreenUpdating = False
   '    ActiveSheet.ChartObjects(1).Activate

   With ActiveChart
      With .ChartArea
        .Interior.ColorIndex = 2
        .Interior.Color = RGB(255, 255, 255)
        .AutoScaleFont = False
         .Border.LineStyle = 0
         .Font.Name = "Arial"
      End With

      With .PlotArea
         .Border.Weight = xlThin
         .Border.LineStyle = xlAutomatic
         .Interior.ColorIndex = 52
         On Error Resume Next
         .Format.Fill.ForeColor.RGB = RGB(234, 234, 234)
         On Error GoTo 0
      End With
      With .Axes(xlCategory)
         .MinimumScale = 0
         .TickLabels.NumberFormat = "0"
      End With
      With .Axes(xlValue)
         .TickLabels.NumberFormat = "#,##0.0"
         .MajorTickMark = xlNone
         .MinorTickMark = xlNone
         .MajorGridlines.Border.ColorIndex = 8
         .MajorGridlines.Format.Line.Visible = msoTrue
         .MajorGridlines.Format.Line.ForeColor.RGB = RGB(220, 220, 220)
'         .MajorGridlines.Format.Line..Transparency = 0
      End With
      
      For Each mySeries In .SeriesCollection
         With mySeries
            .MarkerBackgroundColorIndex = xlAutomatic
            .MarkerForegroundColorIndex = xlAutomatic
            .MarkerStyle = xlDiamond
            .MarkerSize = 3
         End With
      Next mySeries
      With .Legend
         .AutoScaleFont = False
'         .Interior.ColorIndex = 52
         .Interior.Color = RGB(234, 234, 234)
         .Font.Name = "Arial"
         .Font.Size = 8
      End With

      With .Parent
'         .Left = Range("E1").Left + 1
'         .Top = Range("E1").Top + 1
         .Height = 308
         .Width = 460
      End With
      
      Call SignifDigitsChartScales
   End With

   'Application.ScreenUpdating = True
End Sub    'FormatScatterChartStandard

Sub BoldChartLines()
    Dim myIndex As Integer
    On Error Resume Next
    For myIndex = 1 To ActiveChart.SeriesCollection.Count
        ActiveChart.SeriesCollection(myIndex).Border.Weight = xlMedium
        ActiveChart.SeriesCollection(myIndex).Format.Line.Weight = 1.5
    Next myIndex
    On Error GoTo 0
End Sub

Sub CalendarLPsFromPT()
    Application.ScreenUpdating = False

    Dim myRng As Range
    Dim WS As Worksheet
    Dim WS2 As Worksheet
    Dim pvtTable As PivotTable

    Application.DisplayAlerts = False
    Application.ScreenUpdating = False
    lngCalcSetting = Application.Calculation
    Application.Calculation = xlCalculationManual

    Call AddNameMonthArray

    'User selects data range (not including times or headings) prior to executing sub
    '    Set myRng = Selection
    ''''''''''''''''''''
    Set pvtTable = ActiveSheet.PivotTables(1)
    On Error Resume Next
    Set pvtTable = ActiveCell.PivotTable
    On Error GoTo 0

    With pvtTable
        .ColumnGrand = False
        .HasAutoFormat = False
        .RowGrand = False
'        .PivotFields("Weekday").PivotItems("Sunday").Position = 1
    End With
    
    Set myRng = pvtTable.DataBodyRange
    ''''''''''''''''''''

    Set WS2 = ActiveSheet

    Call AddCalendarSheet(WS2, myRng)
    Call LoopChartBuild(myRng)
'    Call SetScales("Calendar")
    Call SetScalesY("Calendar")
    Call FormatCalendar
    Call GreyGridlines

    Set myRng = Nothing
    Set WS = Nothing

    Application.Calculation = lngCalcSetting
    '    Application.ScreenUpdating = True

End Sub

Private Sub BuildChart(iCol As Integer, WS As Worksheet, rngPlotLoc As Range)
    Dim ch As ChartObject
    Dim iptName As Integer
    Dim seriesName As String
    Dim seriesValues As String
    
    iptName = 1
    
    Application.ScreenUpdating = False

    Set ch = Worksheets("Calendar").ChartObjects.Add(rngPlotLoc.Left, rngPlotLoc.Top, rngPlotLoc.Width, rngPlotLoc.Height)
'    ch.Chart.ChartWizard Source:=rngCht, gallery:=xlLine
        
        ch.Chart.ChartType = xlLine
        ch.Chart.SeriesCollection.NewSeries
        seriesName = WS.Name & "!pt" & iptName & "FieldName" & Format(iCol, "00")
        seriesValues = "'" & WS.Name & "'!pt" & iptName & "Field" & Format(iCol, "00")
        ch.Chart.SeriesCollection(1).Name = "=" & seriesName
        ch.Chart.SeriesCollection(1).Values = "=" & seriesValues

    With ch.Chart
'        .SeriesCollection(1).Border.Weight = xlMedium
        .SeriesCollection(1).Border.Weight = xlThin
        .SeriesCollection(1).Border.Color = 12611584   'New 12-10-2013
        .SeriesCollection(1).MarkerStyle = xlNone

        .HasAxis(xlCategory, xlPrimary) = False
        '    .HasAxis(xlValue, xlPrimary) = False
        .HasLegend = False
        .HasTitle = False
        .ChartArea.Border.LineStyle = xlNone
        .ChartArea.Interior.ColorIndex = xlNone

        With .PlotArea
        ' Statements added to get past error running in Excel 2007
        On Error Resume Next
            .Left = 1
        On Error GoTo 0
        ' End of statements added to get past error running in Excel 2007
            .Left = 1
            .Top = 1
            .Width = 82
            .Height = 68
'            .Width = 89
            .Width = 87
            .Height = 75
            .Border.LineStyle = xlNone
            .Interior.ColorIndex = xlNone
        End With
        With .PlotArea.Border
            .LineStyle = xlNone
            .LineStyle = xlContinuous
'            .ColorIndex = 48
            .Color = 12632256
            .Weight = xlHairline
        End With

        With .Axes(xlCategory)
            .HasMajorGridlines = False
            '        .HasMinorGridlines = False
        End With
        With .Axes(xlValue)
            .HasMajorGridlines = False
            .MajorTickMark = xlInside
            '        .HasMinorGridlines = False
        End With

        .HasAxis(xlCategory, xlPrimary) = True
        .HasAxis(xlValue, xlPrimary) = True
        .Axes(xlCategory, xlPrimary).CategoryType = xlAutomatic
        .Axes(xlValue).TickLabels.NumberFormat = "0"
        With .Axes(xlCategory)
            .MajorTickMark = xlNone
            .MinorTickMark = xlNone
            .TickLabelPosition = xlNone
            With .Border
                .Weight = xlHairline
                .LineStyle = xlAutomatic
            End With
        End With
        With .Axes(xlValue).TickLabels.Font
            .Size = 5
'            .ColorIndex = 15
            .Color = 13553360
            If rngPlotLoc.Column = 2 Then .ColorIndex = xlAutomatic
            If rngPlotLoc.Value = 1 Then .ColorIndex = xlAutomatic
            .Background = xlTransparent
        End With
        On Error Resume Next
        .ChartTitle.Delete
        On Error GoTo 0
    End With

End Sub

Sub TestIt()
    Call SetScalesX("BaseByDaytype")
End Sub

Sub SetScalesX(strWSname As String, Optional MinScaleIsAuto As Boolean, Optional MaxScaleIsAuto As Boolean)
   Dim xScaleMax As Double
   Dim xScaleMin As Double
   Dim myCht As ChartObject
   Application.ScreenUpdating = False

   xScaleMin = 1000000000000#
   xScaleMax = 0
   For Each myCht In Worksheets(strWSname).ChartObjects
      If MinScaleIsAuto = False Then
         myCht.Chart.Axes(xlCategory).MinimumScaleIsAuto = MinScaleIsAuto
      Else
         myCht.Chart.Axes(xlCategory).MinimumScaleIsAuto = True
      End If
      
      If MaxScaleIsAuto = False Then
         myCht.Chart.Axes(xlCategory).MaximumScaleIsAuto = MaxScaleIsAuto
      Else
         myCht.Chart.Axes(xlCategory).MaximumScaleIsAuto = True
      End If
      
      If myCht.Chart.Axes(xlCategory).MaximumScale > xScaleMax Then
         xScaleMax = myCht.Chart.Axes(xlCategory).MaximumScale
      End If
      
      If myCht.Chart.Axes(xlCategory).MinimumScale < xScaleMin Then
         xScaleMin = myCht.Chart.Axes(xlCategory).MinimumScale
      End If
   Next myCht
   For Each myCht In Worksheets(strWSname).ChartObjects
      myCht.Chart.Axes(xlCategory).MaximumScale = xScaleMax
      myCht.Chart.Axes(xlCategory).MinimumScale = xScaleMin
   Next myCht
   '    Application.ScreenUpdating = True
End Sub

Sub SetScalesY(strWSname As String)
   Dim yScaleMax As Double
   Dim yScaleMin As Double
   Dim myCht As ChartObject
   Application.ScreenUpdating = False

   yScaleMin = 1000000000000#
   yScaleMax = 0
   For Each myCht In Worksheets(strWSname).ChartObjects
      myCht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
      myCht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
      
      If myCht.Chart.Axes(xlValue).MaximumScale > yScaleMax Then
         yScaleMax = myCht.Chart.Axes(xlValue).MaximumScale
      End If
      If myCht.Chart.Axes(xlValue).MinimumScale < yScaleMin Then
         yScaleMin = myCht.Chart.Axes(xlValue).MinimumScale
      End If
   Next myCht
   For Each myCht In Worksheets(strWSname).ChartObjects
      myCht.Chart.Axes(xlValue).MaximumScale = yScaleMax
      myCht.Chart.Axes(xlValue).MinimumScale = yScaleMin
   Next myCht
   '    Application.ScreenUpdating = True
End Sub

Sub SetScalesXActiveWS()
    Dim strWSname As String
    strWSname = ActiveSheet.Name
    Call SetScalesX(strWSname)
End Sub

Sub SetScalesYActiveWS()
    Dim strWSname As String
    strWSname = ActiveSheet.Name
    Call SetScalesY(strWSname)
End Sub

Sub SetScalesSelectedCharts()
'  Called from UI
    UserFormChartFormatsBasic.Show
End Sub

Sub TestSetScales()
    Dim strNumberFormat As String
    Dim strNewNumberFormat As String
    
    strNumberFormat = ActiveChart.Axes(xlValue).TickLabels.NumberFormat
    
    If Left(strNumberFormat, 2) = "#," Then
        strNewNumberFormat = "#,##0." & String(5, "0")
    End If
    If Left(strNumberFormat, 2) = "0." Then
        strNewNumberFormat = "0." & String(5, "0")
    End If
    ActiveChart.Axes(xlValue).TickLabels.NumberFormat = strNewNumberFormat
End Sub

Private Sub GreyGridlines()
    Application.ScreenUpdating = False

    Dim myCht As ChartObject
    For Each myCht In ActiveSheet.ChartObjects
        With myCht.Chart
            With .Axes(xlCategory)
                .HasMajorGridlines = True
                .HasMinorGridlines = False
                .TickLabelSpacing = 16
                .TickMarkSpacing = 16
                With .MajorGridlines.Border
'                    .ColorIndex = 48
                    .Color = 12632256
                    .Weight = xlHairline
                    .LineStyle = xlContinuous
                End With
            End With

            With .Axes(xlValue)
                .HasMajorGridlines = True
                .HasMinorGridlines = False
                .TickLabels.AutoScaleFont = False
                With .MajorGridlines.Border
'                    .ColorIndex = 48
                    .Color = 12632256
                    .Weight = xlHairline
                    .LineStyle = xlContinuous
                End With
            End With
        End With
        Call GreyScalelines(myCht)
    Next myCht
End Sub
Private Sub GreyScalelines(myCht As ChartObject)

    With myCht.Chart
        .Axes(xlValue).Border.LineStyle = xlNone
        .Axes(xlCategory).Border.LineStyle = xlNone
    End With
End Sub
Private Sub AddNameMonthArray()
    If NameExists("MonthArray") Then
        ' Do Nothing
    Else
        ActiveWorkbook.Names.Add Name:="MonthArray", RefersTo:= _
                                 "={1,""January"";2,""February"";3,""March"";4,""April"";5,""May"";6,""June"";7,""July"";8,""August"";9,""September"";10,""October"";11,""November"";12,""December""}"
        ActiveWorkbook.Names("MonthArray").Visible = False
    End If
End Sub
Private Sub AddCalendarSheet(WS2 As Worksheet, myRng As Range)

    Dim WS As Worksheet
    Dim myName As String

    Application.ScreenUpdating = False

    On Error Resume Next
    Worksheets("Calendar").Delete
    Set WS = Worksheets.Add
    WS.Name = "Calendar"
    On Error GoTo 0
    Application.DisplayAlerts = True

    WS.Range("A1:A2").RowHeight = 20
    WS.Range("A3:A8").RowHeight = 70
    WS.Range("A1").ColumnWidth = 5
    WS.Range("B1:H1").ColumnWidth = 17
    myName = "=LOOKUP(MONTH('"
    myName = myName & WS2.Name & "'!" & myRng.Cells(1, 1).Offset(-1, 0).Address
    myName = myName & "),MonthArray)"
    myName = myName & " & " & " "" """ & "& Year('"
    myName = myName & WS2.Name & "'!" & myRng.Cells(1, 1).Offset(-1, 0).Address & ")"

    Range("E1").Formula = myName
    'Range("E1").Value = GetMonth(Month(myRng.Cells(1, 1).Offset(-1, 0).Value))
    Range("B2").Value = "Monday"
    Range("C2").Value = "Tuesday"
    Range("D2").Value = "Wednesday"
    Range("E2").Value = "Thursday"
    Range("F2").Value = "Friday"
    Range("G2").Value = "Saturday"
    Range("H2").Value = "Sunday"

    Range("E1").HorizontalAlignment = xlCenter
    With Range("E1").Font
        .Name = "Arial"
        .FontStyle = "Bold Italic"
        .Size = 18
        .ColorIndex = 25
    End With
    With Range("B2:H2")
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlBottom
    End With
    With Range("B2:H2").Font
        .Name = "Arial"
        .FontStyle = "Bold"
        .Size = 12
        .ColorIndex = xlAutomatic
    End With

End Sub

Private Sub LoopChartBuild(myRng As Range)

    Dim Col As Range
    Dim rngCht As Range
    Dim rngDate As Range
    Dim intWkDay As Integer
    Dim intDay As Integer
    Dim rngPlotLoc As Range
    Dim intWeek As Integer
    Dim myName As String
    Dim intWkDay1 As Integer
    
    Dim iCol As Integer
    Dim WS As Worksheet

    Application.ScreenUpdating = False

    intWkDay1 = Weekday(myRng.Cells(1, 1).Offset(-1, 0), vbMonday)

    For iCol = 1 To myRng.Columns.Count

        Set rngCht = myRng.Columns(iCol)
        Set rngDate = rngCht.Cells(1, 1).Offset(-1, 0)
        intWkDay = Weekday(rngDate, vbMonday)
        intDay = Day(rngDate)
        intWeek = 2 + Int((intWkDay1 + intDay - 2) / 7)

        Set rngPlotLoc = Worksheets("Calendar").Range("b2:H6").Cells(intWeek, intWkDay)
        With rngPlotLoc
            .Value = intDay & Chr(10) & ""
'            .Interior.ColorIndex = 15
            .Interior.Color = 13553360
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlBottom
            .AddIndent = True
            .IndentLevel = 6
            With .Font
                .ColorIndex = xlAutomatic
                .FontStyle = "Bold"
                .Name = "Arial"
                .Size = 14
            End With
        End With

        Set WS = Worksheets(myRng.Parent.Name)
        Call BuildChart(iCol, WS, rngPlotLoc)
    Next iCol

    Set Col = Nothing
    Set rngCht = Nothing
    Set rngDate = Nothing
    Set rngPlotLoc = Nothing

End Sub

Private Sub LoopChartUpdate(myRng As Range)

'   *** This Sub is Not Used ***
'   *** This Sub is Not Used ***
'   *** This Sub is Not Used ***

    Dim Col As Range
    Dim rngCht As Range
    Dim rngDate As Range
    Dim intWkDay As Integer
    Dim intDay As Integer
    Dim rngPlotLoc As Range
    Dim intWeek As Integer
    Dim myName As String
    Dim intWkDay1 As Integer
    Dim iChart As Integer

    Application.ScreenUpdating = False

    intWkDay1 = Weekday(myRng.Cells(1, 1).Offset(-1, 0), vbMonday)

    For iChart = 29 To myRng.Columns.Count
        'gh commented because function doesn't exist
        'ChartObjects(iChart).Delete

        For Each Col In myRng.Columns

            Set rngCht = Intersect(myRng, Col)
            Set rngDate = rngCht.Cells(1, 1).Offset(-1, 0)
            intWkDay = Weekday(rngDate, vbMonday)
            intDay = Day(rngDate)
            intWeek = 2 + Int((intWkDay1 + intDay - 2) / 7)

            Set rngPlotLoc = Worksheets("Calendar").Range("b2:H6").Cells(intWeek, intWkDay)
            With rngPlotLoc
                .Value = intDay & Chr(10) & ""
                .Interior.ColorIndex = 15
                .HorizontalAlignment = xlLeft
                .VerticalAlignment = xlBottom
                .AddIndent = True
                .IndentLevel = 6
                With .Font
                    .ColorIndex = xlAutomatic
                    .FontStyle = "Bold"
                    .Name = "Arial"
                    .Size = 14
                End With
            End With

            'gh commented out because passed variables are not of the correct type
            'Call BuildChart(rngCht, rngPlotLoc)

        Next Col
    'gh added so it would compile
    Next iChart
    
        Set Col = Nothing
        Set rngCht = Nothing
        Set rngDate = Nothing
        Set rngPlotLoc = Nothing

    End Sub

Private Sub FormatCalendar()
    Application.ScreenUpdating = False

    Worksheets("Calendar").Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False
    Range("A1").Select

    With ActiveSheet.PageSetup
    On Error Resume Next
        .LeftMargin = Application.InchesToPoints(0.5)
        .RightMargin = Application.InchesToPoints(0.5)
        .TopMargin = Application.InchesToPoints(0.5)
        .BottomMargin = Application.InchesToPoints(0.5)
        .HeaderMargin = Application.InchesToPoints(0.5)
        .FooterMargin = Application.InchesToPoints(0.5)
        .PrintArea = "$B$1:$H$8"
        .CenterHorizontally = True
        .Orientation = xlLandscape
    On Error GoTo 0
    End With
    ActiveSheet.DisplayAutomaticPageBreaks = False
End Sub

Sub CopySheetAndUpdateChartSource()
'gh November 2015 added error handling and suspend
'need to add some checks to see it this sheet is appropriate for this command. E.g. it has a chart
On Error GoTo ErrorHandler
    Const csProc As String = "CopySheetAndUpdateChartSource"
    Dim WS1 As Worksheet
    Dim WS2 As Worksheet
    Dim WS As Worksheet
    Dim WS1Cht As Chart
    Dim WS2Cht As Chart
    Dim oPvt As PivotTable
    Dim i As Integer
    Dim seriesName As String
    Dim seriesXvalues As String
    Dim seriesValues As String
    Dim vXValues As Variant
    Dim XVal1 As Double

    Set WS1 = ActiveSheet
    
    On Error Resume Next
    Set WS1Cht = WS1.ChartObjects(1).Chart
    On Error GoTo ErrorHandler
    If WS1Cht Is Nothing Then
        MsgBox "This function only applies to worksheets that have charts.", vbOKOnly + vbInformation, "Can't complete function"
        GoTo ProcExit
    End If
    
    On Error Resume Next
    Set oPvt = WS1.PivotTables(1)
    On Error GoTo ErrorHandler
    If oPvt Is Nothing Then
        MsgBox "This function only applies to worksheets that have pivot tables.", vbOKOnly + vbInformation, "Can't complete function"
        GoTo ProcExit
    End If
    
    Application.DisplayAlerts = False
    WS1.Copy Before:=ActiveSheet
    Application.DisplayAlerts = True

    Set WS2 = ActiveSheet

    i = 1
    For Each WS In ActiveWorkbook.Worksheets
        If IsNumeric(Right(WS.Name, 2)) Then
            i = Application.WorksheetFunction.Max(i, 1 * Right(WS.Name, 1))
        End If
    Next WS
    If i = 1 Then
        For Each WS In ActiveWorkbook.Worksheets
            If IsNumeric(Right(WS.Name, 1)) Then
                i = Application.WorksheetFunction.Max(i, 1 * Right(WS.Name, 1))
            End If
        Next WS
    End If

    If IsNumeric(Right(WS1.Name, 2)) Then
        WS2.Name = Left(WS1.Name, Len(WS1.Name) - 2) & i + 1
    Else
        If IsNumeric(Right(WS1.Name, 1)) Then
            WS2.Name = Left(WS1.Name, Len(WS1.Name) - 1) & i + 1
        Else
            WS2.Name = WS1.Name & i + 1
        End If
    End If

    Set WS1Cht = WS1.ChartObjects(1).Chart
    For i = 1 To WS2.ChartObjects.Count
        Set WS2Cht = WS2.ChartObjects(i).Chart
    Next i

    iptName = 1 * Right(WS2.PivotTables(1).Name, Len(WS2.PivotTables(1).Name) - 6)
'    iPTname = 1 * Right(WS.PivotTables(nPT).Name, Len(WS.PivotTables(nPT).Name) - 6)
        
    If WS2Cht.ChartType = xlXYScatter Then
        For i = 1 To WS2Cht.SeriesCollection.Count
            seriesValues = "'" & WS2.Name & "'!pt" & iptName & "Field" & Format(i, "00")
            vXValues = WS2Cht.SeriesCollection(i).XValues
            XVal1 = vXValues(1)
            If XVal1 = Evaluate(ActiveWorkbook.Names("'" & WS2.Name & "'!pt" & iptName & "Field01").RefersTo).Cells(1, 1) Then
                seriesXvalues = "'" & WS2.Name & "'!pt" & iptName & "Field01"
            Else
                seriesXvalues = "'" & WS2.Name & "'!pt" & iptName & "Field0Category"
            End If
            WS2Cht.SeriesCollection(i).Values = "=" & seriesValues
            WS2Cht.SeriesCollection(i).XValues = "=" & seriesXvalues
        Next i
    Else
        seriesXvalues = "'" & WS2.Name & "'!pt" & iptName & "Field0Category"
        For i = 1 To WS2Cht.SeriesCollection.Count
            On Error Resume Next
            WS2Cht.SeriesCollection(i).XValues = "=" & seriesXvalues
            On Error GoTo 0
            seriesValues = "'" & WS2.Name & "'!pt" & iptName & "Field" & Format(i, "00")
            WS2Cht.SeriesCollection(i).Values = "=" & seriesValues
        Next i
    End If
    On Error Resume Next
    For i = 1 To WS2Cht.SeriesCollection.Count
        seriesName = "'" & WS2.Name & "'!pt" & iptName & "FieldName" & Format(i, "00")
        WS2Cht.SeriesCollection(i).Name = "=" & seriesName
    Next i
    On Error GoTo ErrorHandler
    
ProcExit:
    On Error Resume Next
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    Debug.Print "Error in " & csProc & ". " & err.Number & ":" & err.Description
    If err.Number = 1004 Then
        MsgBox "You must be on a sheet with a chart to use this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
'        MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
    End If
    Resume ProcExit
    Resume

End Sub   'CopySheetAndUpdateChartSource
