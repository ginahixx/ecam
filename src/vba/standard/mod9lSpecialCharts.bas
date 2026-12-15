Attribute VB_Name = "mod9lSpecialCharts"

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

Sub GroupPTField(dblMinValue As Double, dblMaxValue As Double, dblIntervalWidth As Double)
    ActiveSheet.PivotTables("ptECAM1").RowFields(1).LabelRange.Group Start:=dblMinValue, End:=dblMaxValue, by:=dblIntervalWidth
End Sub

Sub CreateLoadDurationChart()
'gh November 2015 added error handling and suspend
On Error GoTo ErrorHandler
    Const csProc As String = "CreateLoadDurationChart"
    Dim blocalsuspend As Boolean

    blocalsuspend = Not gbSuspended
    If Not gbSuspended Then Call SuspendStart
    
    Call CreateLoadDuration("ptLoadDuration")
    If Not rngData Is Nothing Then
        With ActiveSheet.PivotTables("ptECAM1")
            For Each pf In .PageFields
                If pf.CurrentPage <> "(All)" Then Range(pf.LabelRange, pf.LabelRange.Offset(0, 1)).Font.FontStyle = "Bold"
            Next pf
        End With

        Range("A1").Select

    End If    'Not rngdata Is Nothing
ProcExit:
    On Error Resume Next

    Set rngData = Nothing
'    Application.ScreenUpdating = True
   If gbSuspended And blocalsuspend Then Call SuspendEnd(csProc)
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
    Resume ProcExit
    Resume
End Sub 'CreateLPbyDay

Sub CreateLoadDuration(WkshtName As String)
   'gh 10/2/15 added error handling and suspend
   On Error GoTo ErrorHandler
   Const csProc As String = "CreateLoadDuration"
   Dim blocalsuspend As Boolean
   Dim cel As Range
   Dim strTitle1 As String
   Dim strTitle2 As String
   Dim strMsg As String
   Dim strMsgTitle As String
   Dim rngHeaders As Range
   Dim iCel As Integer

   blocalsuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart

   If SheetExists("pt1") = True Then gbIsECAM = True

   If Not gbIsECAM Or gbCancel Then
      GoTo ProcExit
   End If

   strCurrentSheet = ActiveSheet.Name
   Worksheets("Data").Activate
   Application.ScreenUpdating = True

   If rngData Is Nothing Then
      UserForm9bLoadDurationData.Show
   End If

   If Not rngData Is Nothing Then
      Set rngHeaders = Worksheets("Data").Range(Worksheets("Data").Range("C6"), Worksheets("Data").Range("C6").End(xlToRight))
      If Intersect(rngData, rngHeaders) Is Nothing Or rngData.Rows.Count > 1 Then
         strMsg = "Select just the headers for the points you want, not multiple rows."
         strMsgTitle = "Error in Point Selection"
         MsgBox strMsg, , strMsgTitle
         UserForm9bLoadDurationData.Show
         If Not rngData Is Nothing Then
            If rngData.Rows.Count > 1 Then
               Set rngData = Nothing
               strMsgTitle = "Point Selection Error in Create Load Profile."
               strMsg = "Make sure your data and selection is OK, then try again."
               strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
               strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
               MsgBox strMsg, , strMsgTitle
               GoTo ProcExit
            End If
            If rngData.Cells.Count > 2 Then
               strMsg = "The Load Duration Chart one or two points."
               strMsg = strMsg & vbCrLf & "The chart will use the first two points you selected."
               strMsgTitle = "Too Many Points Selected for a Load Duration Chart"
               MsgBox strMsg, , strMsgTitle
               Set rngData = Range(rngData.Cells(1), rngData.Cells(2))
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
         Call ptPageFieldsGeneral(ActiveSheet.PivotTables("ptECAM1"))
         Call SetPivotItemsPositions(ActiveSheet.PivotTables("ptECAM1"))
         ''''' ***** There can be an issue with too many values of rngData to fit in the number of rows available, especially with Excel 2003
         iCel = 1
         On Error Resume Next
         For Each cel In rngData
            If iCel = 1 Then .PivotFields(cel.Value).Orientation = xlRowField
            If iCel = 2 Then .PivotFields(cel.Value).Orientation = xlColumnField
            iCel = iCel + 1
         Next cel
         On Error GoTo ErrorHandler
            
         UserForm10LoadDuration.Show
         If gbCancel Then
            gbCancel = False
            'gh doesn't really cancel. Too much has happened to undo, so better to just let it finish
            'GoTo ProcExit
         End If
            
         .AddDataField .PivotFields("Hours"), "Total Hours", xlSum
         .PivotFields("Total Hours").NumberFormat = "#,##0"
      End With
      '''''''''''''''''''
      Columns("B:B").EntireColumn.ColumnWidth = 21
      Columns("C:C").EntireColumn.ColumnWidth = 11

      Call CreateLoadDurationChartFromPT
      Call FormatChartStandard

      With ActiveChart
         '            If rngData.Cells.Count <= 2 Then
         strTitle1 = ActiveSheet.PivotTables(1).DataFields(1).LabelRange.Cells(1).Value
         .Axes(xlValue, xlPrimary).HasTitle = True
         .Axes(xlValue, xlPrimary).AxisTitle.Characters.Text = strTitle1
         .Axes(xlValue).AxisTitle.Left = 5
         '                If rngData.Cells.Count = 2 Then
         '                    strTitle2 = ActiveSheet.PivotTables(1).DataFields(2).LabelRange.Cells(1).Value
         '                    .SeriesCollection(2).AxisGroup = 2
         '                    .Axes(xlValue, xlSecondary).HasTitle = True
         '                    .Axes(xlValue, xlSecondary).AxisTitle.Characters.Text = strTitle2
         '                End If
         '            End If
         .Axes(xlCategory).HasTitle = True
         strTitle1 = rngData.Cells(1).Value
         .Axes(xlCategory).AxisTitle.Characters.Text = strTitle1
         '            .ChartArea.Border.LineStyle = 0
         .Legend.Height = .Legend.Height - 1
         .Legend.Height = .Legend.Height + 1
         If rngData.Cells.Count = 1 Then .HasLegend = False
         .HasTitle = False
         On Error Resume Next
         .ChartGroups(1).GapWidth = 80
         On Error GoTo ErrorHandler
      End With

   Else
      Worksheets(strCurrentSheet).Activate
   End If  'not rngdata is nothing

   'Start of end of sub CreateLoadDuration
ProcExit:
   On Error Resume Next
   Application.Calculate
   Set rngHeaders = Nothing
   Set cel = Nothing
   Set rngData = Nothing
   'Application.Calculation = lngCalcSetting
   If gbSuspended And blocalsuspend Then Call SuspendEnd(csProc)
   Exit Sub

ErrorHandler:
   If Intersect(rngData, rngHeaders) Is Nothing Or rngData.Rows.Count > 1 Then
      MsgBox "Select only cells from the row of headings," & vbCrLf & "not the column.", , "Not a valid range."
   Else
      strMsgTitle = "Unknown Error in " & csProc & "."
      strMsg = "Make sure your data and selection is OK, then try again."
      strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
      strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
      MsgBox strMsg, , strMsgTitle
   End If

   Resume ProcExit
   Resume
End Sub    'CreateLoadDuration

Sub CreateLoadDurationChartFromPT()

    Dim chtName As String
    Dim WS As Worksheet
    Dim wb As Workbook
    Dim mySeries As Series
    Dim seriesName As String
    Dim seriesValues As String
    Dim seriesXValues As String
    Dim numFields As Integer
    Dim i As Integer
    Dim myRange As Range
    Dim pvtTable As PivotTable
'    Dim nPT As Integer
    Dim iptName As Integer

    Application.ScreenUpdating = False

    Set WS = ActiveSheet
    Set wb = ActiveWorkbook

    Call PT_RangeNames
    
    Call SelectionNotPivotTable
    Charts.Add
    ActiveChart.ChartType = xlXYScatter

    On Error Resume Next
    ActiveChart.Legend.LegendEntries(1).LegendKey.Delete
    On Error GoTo 0
'    numFields = Evaluate(WS.Names("ptNumFields").RefersTo)
    nPT = 1
'    iPTname = 1 * Right(WS.PivotTables(nPT).Name, 1)
    iptName = 1 * Right(WS.PivotTables(nPT).Name, Len(WS.PivotTables(nPT).Name) - 6)
    numFields = Evaluate(WS.Names("pt" & iptName & "NumFields").RefersTo)

    For i = 1 To numFields
        ActiveChart.SeriesCollection.NewSeries
        seriesName = "'" & WS.Name & "'!pt" & iptName & "FieldName" & Format(i, "00")
        seriesValues = "'" & WS.Name & "'!pt" & iptName & "Field" & Format(i, "00")
        seriesXValues = "'" & WS.Name & "'!pt" & iptName & "Field0Category"
        '        ActiveChart.SeriesCollection(i).Name = "=" & seriesName
        ActiveChart.SeriesCollection(i).Values = "=" & seriesValues
        ActiveChart.SeriesCollection(i).XValues = "=" & seriesXValues
        ActiveChart.SeriesCollection(i).Name = "=" & seriesName
        '        ActiveChart.SeriesCollection(i).MarkerSize = 3
    Next i

    '    ActiveChart.SeriesCollection(1).Delete
    ActiveChart.ChartType = xlColumnClustered
    ActiveChart.location where:=xlLocationAsObject, Name:=WS.Name
    ActiveChart.Legend.Font.Size = 8
    ActiveChart.ChartArea.AutoScaleFont = False
    ActiveSheet.DrawingObjects(1).Placement = xlMove

    ActiveWindow.Visible = False

    '    Application.ScreenUpdating = True

    Set wb = Nothing
    Set WS = Nothing
    Set myRange = Nothing

End Sub ' CreateLoadDurationChartFromPT

Sub CreateResidualsCharts()
    Dim iptName As Integer
    Dim pvtTable As PivotTable
    Dim WS As Worksheet
    Dim iLeft As Long
    Dim iWidth As Integer
    
    Application.ScreenUpdating = False 'gh 11/19/15
    
    Set WS = ActiveSheet
    
    nPivots = ActiveSheet.PivotTables.Count
    For nPT = 1 To nPivots
        iptName = 1 * Right(WS.PivotTables(nPT).Name, Len(WS.PivotTables(nPT).Name) - 6)
        Set pvtTable = WS.PivotTables(nPT)
        
'    Application.ScreenUpdating = True  '''''''''''''''''****************
        Call SelectionNotPivotTable
        Call ResidualsTimeChartFromPT(iptName)
        With ActiveChart
            .Parent.Name = "ResidsTime" & iptName
            .Parent.Left = pvtTable.TableRange1.Cells(6, 1).Left
            .Parent.Top = pvtTable.TableRange1.Cells(6, 1).Top
            iLeft = .Parent.Left
            iWidth = .Parent.Width
        End With
        Call SelectionNotPivotTable
        Call ResidualsLagChartFromPT(iptName)
        With ActiveChart
            .Parent.Name = "ResidsLag" & iptName
'            .Parent.Left = pvtTable.TableRange1.Cells(6, 7).Left
'            .Parent.Left = ActiveSheet.ChartObjects(.Parent.Index - 1).Left + ActiveSheet.ChartObjects(.Parent.Index - 1).Width
            .Parent.Left = iLeft + iWidth
            .Parent.Top = pvtTable.TableRange1.Cells(6, 7).Top
        End With
        Call SelectionNotPivotTable
        Call ResidualsHistogram(iptName)
        With ActiveChart
            .Parent.Name = "ResidsHist" & iptName
            .Parent.Left = pvtTable.TableRange1.Cells(27, 1).Left
'            .Parent.Top = pvtTable.TableRange1.Cells(27, 1).Top
            .Parent.Top = ActiveSheet.ChartObjects(.Parent.Index - 1).Top + ActiveSheet.ChartObjects(.Parent.Index - 2).Height
        End With
    Next nPT
    
    Set WS = Nothing
    Set pvtTable = Nothing
    'Application.ScreenUpdating = True  'gh 11/19/15
End Sub

Sub ResidualsLagChartFromPT(iptName As Integer)
    Dim strSheetName As String
    Dim seriesName As String
    Dim seriesValues As String
    Dim seriesXValues As String

    strSheetName = ActiveSheet.Name
'    ActiveSheet.Shapes.AddChart.Select
    Charts.Add
    ActiveChart.location where:=xlLocationAsObject, Name:=strSheetName
    With ActiveChart
        .Parent.Name = "ResidsLag" & nPT
        .ChartType = xlXYScatter
        .SeriesCollection.NewSeries
        With .SeriesCollection(1)
            .XValues = "=" & ActiveSheet.Name & "!RhoValsA" & iptName
            .Values = "=" & ActiveSheet.Name & "!RhoValsB" & iptName
            .Name = "=""Residuals Lag Chart"""
        End With
        
        Call FormatScatterChartStandard
        
        .HasTitle = True
        With .ChartTitle
            .Text = "Residuals Lag Chart"
            .Characters.Font.Size = 12
            .Font.Bold = True
        End With
        
        With .SeriesCollection(1)
            .MarkerSize = 5
            .MarkerBackgroundColor = RGB(86, 67, 109)
            .MarkerForegroundColor = RGB(86, 67, 109)
        End With
        
        .HasLegend = False
        .ChartTitle.Font.Size = 12

        With .Axes(xlValue).MajorGridlines.Border
            .ColorIndex = 8
            .Weight = xlHairline
            .LineStyle = xlContinuous
        End With
        
        With .Axes(xlCategory)
            .MajorTickMark = xlNone
            .MajorUnit = ActiveChart.Axes(xlValue).MajorUnit
            .HasMajorGridlines = True
            .MajorTickMark = xlNone
'            .AxisBetweenCategories = False
            With .MajorGridlines.Border
                .ColorIndex = 8
                .Weight = xlHairline
                .LineStyle = xlContinuous
            End With
'            On Error Resume Next
'            .MajorGridlines.Format.Line.ForeColor.RGB = 14277081
        End With

        If .Axes(xlCategory).MinimumScale > .Axes(xlValue).MinimumScale Then .Axes(xlCategory).MinimumScale = .Axes(xlValue).MinimumScale
        If .Axes(xlCategory).MaximumScale < .Axes(xlValue).MaximumScale Then .Axes(xlCategory).MaximumScale = .Axes(xlValue).MaximumScale
        If .Axes(xlValue).MinimumScale > .Axes(xlCategory).MinimumScale Then .Axes(xlValue).MinimumScale = .Axes(xlCategory).MinimumScale
        If .Axes(xlValue).MaximumScale < .Axes(xlCategory).MaximumScale Then .Axes(xlValue).MaximumScale = .Axes(xlCategory).MaximumScale
        
        .PlotArea.Left = -4
        .PlotArea.Width = 1000
'       .ChartArea.Width -(.ChartArea.Width - .PlotArea.Width) = .PlotArea.Height - (.PlotArea.Height - .PlotArea.InsideHeight)
'        .ChartArea.Width = 32 + .PlotArea.Height - (.PlotArea.Height - .PlotArea.InsideHeight) + (.ChartArea.Width - .PlotArea.Width)
        .Parent.Width = 32 + .PlotArea.Height - (.PlotArea.Height - .PlotArea.InsideHeight) + (.ChartArea.Width - .PlotArea.Width)
        With .PlotArea
'            .InsideWidth = .InsideHeight
'            .Width -(.Width - .InsideWidth) = .Height - (.Height - .InsideHeight)
            .Width = .Height - (.Height - .InsideHeight) + (.Width - .InsideWidth)
'            If val(application.Version) < 12 Then .Width = 1000
            .Width = 1000
        End With
    End With
End Sub 'ResidualsLagChart

Sub SavingsHistoryCharts()
   Dim WSsavings As Worksheet

    strMV_DaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
    
    Set WSsavings = ActiveSheet
    Call ModelsTimeChartFromPT(1, "Base")

    WSsavings.Activate
    Call ModelsTimeChartFromPT(1, "Savings")
    
End Sub 'SavingsHistoryCharts

Sub TestModelsTimeChart()
   Dim strBasePostSvgs As String
   strMV_DaytypeOrOccupancy = "Daytype"
   strBasePostSvgs = "BaseSumry"
'   If NameExists("gsFuel") Then gsFuel = Evaluate(ActiveWorkbook.Names("gsFuel").Value)
   Call ModelsTimeChartFromPT(1, strBasePostSvgs)
End Sub
   
Sub ModelsTimeChartFromPT(iptName As Integer, strBasePostSvgs As String)
   Dim strWSname As String
   Dim seriesName As String
   Dim seriesValues As String
   Dim seriesXValues As String
   Dim cht As Chart
   Dim chtObj As ChartObject
   Dim strName As String
   Dim strNumRows As String
   
   strWSname = ActiveSheet.Name
   
   strNumRows = "pt" & iptName & "NumRows"
   strName = strWSname & "!pt" & iptName & "Field0Category"
'   ActiveWorkbook.Names.Add Name:=strName, RefersToR1C1:="=OFFSET(pt" & iptName & "FirstDataCell,1,-2," & strNumRows & "-1,1)"
   ActiveWorkbook.Names.Add Name:=strName, RefersToR1C1:="=INDEX(" & strWSname & "!pt" & iptName & "DataRngMax,2,1):INDEX(" & strWSname & "!pt" & iptName & "DataRngMax," & strNumRows & ",1)"
   
   Select Case strBasePostSvgs
      Case "Base"
         strName = "Baseline"
      Case "Post"
         strName = "Post"
      Case "Savings"
         strName = "Baseline"
   End Select
   
   Set chtObj = ActiveSheet.ChartObjects.Add(Range("E16").Left, Range("E16").Top, 120, 80)
   
   chtObj.Select
   Set cht = chtObj.Chart
   With cht
      .ChartType = xlXYScatter
        
      strWSname = strBasePostSvgs & "Sumry" & strMV_DaytypeOrOccupancy & gsFuel
      If strBasePostSvgs = "Savings" Then strWSname = "BaseSumry" & strMV_DaytypeOrOccupancy & gsFuel
      
      .SeriesCollection.NewSeries
      seriesValues = "'" & strWSname & "'!pt" & iptName & "Field02"
      If strNrmlzBillingData = "NrmlzBillingData" Then seriesValues = "'" & strWSname & "'!pt" & iptName & "Field10"
      seriesXValues = "'" & strWSname & "'!pt" & iptName & "Field0Category"
      With .SeriesCollection(1)
         .Values = "=" & seriesValues
         .XValues = "=" & seriesXValues
         .Name = strName     '"=""Baseline"""
      End With
        
      .SeriesCollection.NewSeries
      seriesValues = "'" & strWSname & "'!pt" & iptName & "Field03"
      If strNrmlzBillingData = "NrmlzBillingData" Then seriesValues = "'" & strWSname & "'!pt" & iptName & "Field11"
      seriesXValues = "'" & strWSname & "'!pt" & iptName & "Field0Category"
      With .SeriesCollection(2)
         .Values = "=" & seriesValues
         .XValues = "=" & seriesXValues
'         .Name = "=""Modeled Baseline"""
         .Name = "Modeled " & strName
      End With
        
      If strBasePostSvgs = "Savings" Then
         strWSname = ActiveSheet.Name
         .SeriesCollection.NewSeries
         seriesValues = "'" & strWSname & "'!pt" & iptName & "Field02"
         If strNrmlzBillingData = "NrmlzBillingData" Then seriesValues = "'" & strWSname & "'!pt" & iptName & "Field10"
         seriesXValues = "'" & strWSname & "'!pt" & iptName & "Field0Category"
         With .SeriesCollection(3)
            .Values = "=" & seriesValues
            .XValues = "=" & seriesXValues
            .Name = "=""Post"""
         End With
            
         .SeriesCollection.NewSeries
         seriesValues = "'" & strWSname & "'!pt" & iptName & "Field03"
         If strNrmlzBillingData = "NrmlzBillingData" Then seriesValues = "'" & strWSname & "'!pt" & iptName & "Field11"
         seriesXValues = "'" & strWSname & "'!pt" & iptName & "Field0Category"
         With .SeriesCollection(4)
            .Values = "=" & seriesValues
            .XValues = "=" & seriesXValues
            .Name = "=""Adjusted Baseline"""
         End With
      End If
        
      Call FormatChartStandard
        
      With .Parent
         .Name = "ModelsTime" & nPT
         .Left = ActiveSheet.Range("E17").Left
         .Top = ActiveSheet.Range("E17").Top
      End With

      .SetElement (msoElementChartTitleAboveChart)
      With .ChartTitle
         .Text = "History"
         .Characters.Font.Size = 12
         .Font.Bold = True
      End With
    
      '        With .FullSeriesCollection(1)
      With .SeriesCollection(1)
         With .Format.Line
            .Visible = msoTrue
            .ForeColor.RGB = RGB(192, 0, 0)
            '                    .Weight = 1.5
            .Weight = 1#
            .Transparency = 0
         End With
         With .Format.Fill
            .Visible = msoTrue
            .ForeColor.RGB = RGB(192, 0, 0)
            .Transparency = 0
            .Solid
         End With
         If strMV_DaytypeOrOccupancy = "Occ" Then
            .MarkerStyle = -4142
         Else
            '                    .MarkerSize = 5
            .MarkerSize = 3
            .MarkerBackgroundColor = RGB(192, 0, 0)
            .MarkerForegroundColor = RGB(192, 0, 0)
            '            .MarkerStyle = xlMarkerStyleCircle
         End If
      End With
        
      '        With .FullSeriesCollection(2)
      With .SeriesCollection(2)
         With .Format.Line
            .Visible = msoTrue
            .ForeColor.RGB = RGB(192, 0, 0)
            .Weight = 2.5
            .Transparency = 0.64
         End With
         .MarkerStyle = -4142
      End With
        
      If strBasePostSvgs = "Savings" Then
         '        With .FullSeriesCollection(3)
         With .SeriesCollection(3)
            With .Format.Fill
               .Visible = msoTrue
               .ForeColor.RGB = RGB(0, 95, 234)
            End With
            With .Format.Line
               .Visible = msoTrue
               .ForeColor.RGB = RGB(0, 95, 234)
               .Weight = 1#
            End With
            If strMV_DaytypeOrOccupancy = "Occ" Then
               .MarkerStyle = -4142
            Else
               .MarkerSize = 3
            End If
         End With
        
         '        With .FullSeriesCollection(4)
         With .SeriesCollection(4)
            With .Format.Line
               .Visible = msoTrue
               .ForeColor.RGB = RGB(112, 48, 160)
               .Weight = 2.5
               .Transparency = 0.64
            End With
            .MarkerStyle = -4142
         End With
      End If

      With .Axes(xlCategory)
         .TickLabels.Font.Size = 9
         On Error Resume Next
         .MajorGridlines.Format.Line.ForeColor.RGB = 14277081
         strWSname = ActiveSheet.Name
         dblMax = Application.WorksheetFunction.Max(Range("'" & strWSname & "'!pt" & iptName & "Field0Category"))
         strWSname = "BaseBy" & strMV_DaytypeOrOccupancy & gsFuel
         If strName = "Post" Then strWSname = "PostBy" & strMV_DaytypeOrOccupancy & gsFuel
         dblMin = Application.WorksheetFunction.Min(Range("'" & strWSname & "'!pt" & iptName & "Field0Category"))
         .MinimumScale = dblMin
         .MaximumScale = dblMax

         .TickLabels.NumberFormat = "[$-409]m/d/yyyy"
         .TickLabels.Orientation = xlUpward
         .MajorUnitIsAuto = True
         If dblMax - dblMin < 1463 Then
            .MajorUnit = 60.87
         End If
         If dblMax - dblMin < 731 Then
            .MajorUnit = 30.43
         End If
         If dblMax - dblMin < 31.01 Then
            .MajorUnit = 7
            .TickLabels.NumberFormat = "[$-409]ddd, m/d/yyyy"
         End If
         If dblMax - dblMin < 21.01 Then
            .MajorUnit = 3
         End If
         If dblMax - dblMin < 14.01 Then
            .MajorUnit = 1
         End If
         '        If dblMax - dblMin < 7.01 Then
         '            .TickLabels.NumberFormat = "[$-409]ddd, m/d/yy h:mm AM/PM;@"
         '        End If
         If dblMax - dblMin < 4.01 Then
            .TickLabels.NumberFormat = "[$-409]ddd, m/d/yy h:mm AM/PM;@"
            .MajorUnit = 0.5
         End If
         If dblMax - dblMin < 2.51 Then
            .MajorUnit = 0.25
         End If
         If dblMax - dblMin < 1.01 Then
            .MajorUnit = 0.08333333333
         End If
         If dblMax - dblMin < 0.01 Then
            .MajorUnitIsAuto = True
         End If
      End With

      .Parent.Width = Int((dblMax - dblMin) / 2)
      If .Parent.Width < 460 Then .Parent.Width = 460
        
      With .PlotArea
         .Top = 15
         '                .Height = 293
         'small PlotArea.Height to give room for "ddd, m/d/yy" format for dates, plus room for 1-line legend.
         .Height = 230    'was .height- ActiveChart.Legend.Height; changed to increase .ChartArea.Height for multi-line legends.
      End With

      On Error GoTo 0

   End With
End Sub    'ModelsTimeChartFromPT

Sub TestResidsTimeChart()
    Call ResidualsTimeChartFromPT(1)
   With ActiveChart
      .Parent.Name = "ResidsTime" & 1
      .Parent.Left = ActiveSheet.Range("N17").Left
      .Parent.Top = ActiveSheet.Range("E17").Top
   End With
End Sub

Sub TestNames()
Call ResidualsTimeChartFromPT(40)
End Sub

Sub ResidualsTimeChartFromPT(iptName As Integer)
   Dim strWSname As String
   Dim strName As String
   Dim seriesName As String
   Dim seriesValues As String
   Dim seriesXValues As String
   Dim iFieldNum As Integer
   Dim dblPctChg As Double
   Dim dblSlopeCoeff As Double
   Dim dblSlopeSE As Double
   Dim dblSlopeTstat As Double
   Dim strSignif As String
   Dim rndSlopeTstat As Double
   Dim rndCritTstat As Double
   Dim strTextBox As String
   Dim strDataRngFormula As String
   Dim WS As Worksheet
   Dim iCol As Integer
   Dim iTextToReplace As Integer
   Dim strToReplace As String
   
   Set WS = ActiveSheet

   strWSname = WS.Name
   iFieldNum = Evaluate(WS.Names("pt" & iptName & "NumFields").RefersTo)
   If iFieldNum < 8 Then iFieldNum = 8
   
   iCol = iFieldNum + Evaluate(WS.Names(strWSname & "!pt" & iptName & "FirstDataCell").RefersTo).Column
   
   
   strDataRngFormula = WS.Names(strWSname & "!pt" & iptName & "dataRngMax").RefersToR1C1
'   iTextToReplace = 2
'   If Left(Right(strDataRngFormula, iTextToReplace), 1) = "C" Then iTextToReplace = 1
'   strDataRngFormula = Left(strDataRngFormula, Len(strDataRngFormula) - iTextToReplace) & iCol
'   ActiveWorkbook.ActiveSheet.Names.Add Name:=strWSname & "!pt" & iptName & "dataRngMax", RefersToR1C1:=strDataRngFormula
   iTextToReplace = Len(strDataRngFormula) - InStrRev(strDataRngFormula, "C")
   strDataRngFormula = Left(strDataRngFormula, Len(strDataRngFormula) - iTextToReplace) & iCol
   ActiveWorkbook.ActiveSheet.Names.Add Name:=strWSname & "!pt" & iptName & "dataRngMax", RefersToR1C1:=strDataRngFormula

   strDataRngFormula = WS.Names(strWSname & "!pt" & iptName & "dataRange").RefersToR1C1
   strDataRngFormula = Replace(strDataRngFormula, strWSname & "!pt" & iptName & "numFields", iFieldNum)
   ActiveWorkbook.ActiveSheet.Names.Add Name:=strWSname & "!pt" & iptName & "dataRange", RefersToR1C1:=strDataRngFormula

   strName = strWSname & "!pt" & iptName & "Field" & Format(iFieldNum, "00")
   WS.Names.Add Name:=strName, RefersToR1C1:="=INDEX(pt" & iptName & "dataRange,2," & iFieldNum + 1 & ")" & ":" & "INDEX(pt" & iptName & "dataRange," & strWSname & "!pt" & iptName & "NumRows-0," & iFieldNum & "+1)"
   
   Charts.Add
   ActiveChart.location where:=xlLocationAsObject, Name:=strWSname
   With ActiveChart
      .Parent.Name = "ResidsTime" & nPT
      .ChartType = xlXYScatter
      .SeriesCollection.NewSeries
      seriesValues = "'" & strWSname & "'!pt" & iptName & "Field08"
      seriesXValues = "'" & strWSname & "'!pt" & iptName & "Field0Category"
      With .SeriesCollection(1)
         .Values = "=" & seriesValues
         .XValues = "=" & seriesXValues
         .Name = "=""Residuals vs. Time"""
      End With

      Call FormatScatterChartStandard
      
      dblSlopeCoeff = Application.WorksheetFunction.Slope(Evaluate(seriesValues), Evaluate(seriesXValues))
      dblPctChg = dblSlopeCoeff * (Application.WorksheetFunction.Max(Evaluate(seriesXValues)) - Application.WorksheetFunction.Min(Evaluate(seriesXValues)))
      dblSlopeSE = Application.WorksheetFunction.StEyx(Evaluate(seriesValues), Evaluate(seriesXValues)) * Sqr(1 / Application.WorksheetFunction.DevSq(Evaluate(seriesXValues)))
      dblSlopeTstat = Abs(dblSlopeCoeff / dblSlopeSE)
      rndSlopeTstat = Round(dblSlopeTstat, 2)
      rndCritTstat = Round(Range("C23").Value, 2)
      
      If dblSlopeTstat > Range("C23").Value Then
         strSignif = "Slope t-statistic (" & rndSlopeTstat & ") > critical t-statistic (" & rndCritTstat & ")."
         strSignif = strSignif & vbCrLf & "Slope is statistically significant."
      Else
         strSignif = "Slope t-statistic (" & rndSlopeTstat & ") < critical t-statistic (" & rndCritTstat & ")."
         strSignif = strSignif & vbCrLf & "Slope is NOT statistically significant."
      End If
      strTextBox = "Approximately " & Format(dblPctChg, "0.0%") & " change in energy use during period."
      strTextBox = strTextBox & vbCrLf & strSignif
      
      ActiveChart.Shapes.AddTextbox(msoTextOrientationHorizontal, 96, 33, 290, 49).Select
      Selection.ShapeRange(1).TextFrame2.TextRange.Characters.Text = strTextBox
      Selection.ShapeRange.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
      Selection.ShapeRange.Fill.ForeColor.RGB = RGB(255, 255, 255)

      .HasTitle = True
      With .ChartTitle
         .Text = "Residuals vs. Time"
         .Characters.Font.Size = 12
         .Font.Bold = True
      End With

      With .SeriesCollection(1)
         '         .MarkerBackgroundColor = RGB(86, 67, 109)
         '         .MarkerForegroundColor = RGB(86, 67, 109)
         '         .MarkerSize = 3
         .MarkerStyle = xlNone
         With .Border
            .Color = RGB(86, 67, 109)
            .Weight = xlThin
            .LineStyle = xlContinuous
         End With
         .Trendlines.Add
         With .Trendlines(1).Format.Line
            .ForeColor.RGB = RGB(255, 0, 0)
            .Weight = 1.5
         End With
      End With

      .HasLegend = False
      .ChartTitle.Font.Size = 12
      '        With .Axes(xlValue).MajorGridlines.Format.Line
      '            .Visible = msoTrue
      '            .ForeColor.ObjectThemeColor = msoThemeColorBackground1
      '            .ForeColor.Brightness = -0.150000006
      '        End With

      With .Axes(xlCategory)
         .TickLabels.Font.Size = 9
         On Error Resume Next
         .MajorGridlines.Format.Line.ForeColor.RGB = 14277081
         dblMin = Application.WorksheetFunction.Min(Range("pt" & iptName & "Field0Category"))
         dblMax = Application.WorksheetFunction.Max(Range("pt" & iptName & "Field0Category"))
         .MinimumScale = dblMin
         .MaximumScale = dblMax

         .TickLabels.NumberFormat = "[$-409]ddd, m/d/yyyy"
         .TickLabels.Orientation = xlUpward
         .MajorUnitIsAuto = True
         If dblMax - dblMin < 31.01 Then
            .MajorUnit = 7
         End If
         If dblMax - dblMin < 21.01 Then
            .MajorUnit = 3
         End If
         If dblMax - dblMin < 14.01 Then
            .MajorUnit = 1
         End If
         '        If dblMax - dblMin < 7.01 Then
         '            .TickLabels.NumberFormat = "[$-409]ddd, m/d/yy h:mm AM/PM;@"
         '        End If
         If dblMax - dblMin < 4.01 Then
            .TickLabels.NumberFormat = "[$-409]ddd, m/d/yy h:mm AM/PM;@"
            .MajorUnit = 0.5
         End If
         If dblMax - dblMin < 2.51 Then
            .MajorUnit = 0.25
         End If
         If dblMax - dblMin < 1.01 Then
            .MajorUnit = 0.08333333333
         End If
         If dblMax - dblMin < 0.01 Then
            .MajorUnitIsAuto = True
         End If
      End With
    
      With .Axes(xlValue)
         .TickLabels.NumberFormat = "0%"
      End With
      On Error GoTo 0
      
   End With
   Set WS = Nothing
End Sub    'ResidualsTimeChartFromPT

Sub TestHist()
    Call ResidualsHistogram(1)
End Sub

Sub ResidualsHistogram(iptName As Integer)
    Dim iCol As Integer
    Dim iBins As Integer
    Dim rngFirst As Range
    Dim rngChart As Range
    Dim strSheet As String

'    iBins = 10
    iBins = 9  ''' changed 6/27/2014 to place value of 0 in middle of center bin.

    Application.ScreenUpdating = False
    On Error GoTo 100

    iCol = ActiveSheet.PivotTables("ptECAM" & iptName).TableRange1.Cells(1, 1).Offset(0, 6).Column
    Set rngFirst = Cells(9, iCol)

    rngFirst.FormulaR1C1 = "Residuals"
    rngFirst.Offset(1, 0).FormulaR1C1 = "Min"
    rngFirst.Offset(2, 0).FormulaR1C1 = "#bins"
    rngFirst.Offset(3, 0).FormulaR1C1 = "SigDigits"
    rngFirst.Offset(1, 2).FormulaR1C1 = "Max"
    rngFirst.Offset(2, 2).FormulaR1C1 = "Increment"
    rngFirst.Offset(3, 2).FormulaR1C1 = "Formatted"
    rngFirst.Offset(4, 1).FormulaR1C1 = "Residual Range"
    rngFirst.Offset(4, 2).FormulaR1C1 = "Count"
    rngFirst.Offset(1, 1).FormulaR1C1 = "=PERCENTILE(Residuals" & iptName & ",0.01)-0.1*ABS(PERCENTILE(Residuals" & iptName & ",0.01))"
    rngFirst.Offset(1, 3).FormulaR1C1 = "=PERCENTILE(Residuals" & iptName & ",0.99)+0.1*ABS(PERCENTILE(Residuals" & iptName & ",0.99))"
    
    If (0 - rngFirst.Offset(1, 3).Value) < rngFirst.Offset(1, 1).Value Then
        rngFirst.Offset(1, 1).FormulaR1C1 = "=-(PERCENTILE(Residuals" & iptName & ",0.99)+0.1*ABS(PERCENTILE(Residuals" & iptName & ",0.99)))" '''added 6/27/2014
    Else
        rngFirst.Offset(1, 3).FormulaR1C1 = "=-(PERCENTILE(Residuals" & iptName & ",0.01)-0.1*ABS(PERCENTILE(Residuals" & iptName & ",0.01)))" '''added 6/27/2014
    End If
    
    rngFirst.Offset(2, 1).FormulaR1C1 = iBins
    rngFirst.Offset(2, 3).FormulaR1C1 = "=(R10C-R10C[-2])/R11C[-2]"
    rngFirst.Offset(3, 1).FormulaR1C1 = "2"
    rngFirst.Offset(3, 3).FormulaR1C1 = _
    "=IF(ISERROR(FIND(""."",ROUND(R11C,R12C[-2]-1-INT(LOG10(ABS(R11C)))))),""#,##0"",""#,##0."" & REPT(""0"",LEN(ROUND(R11C,R12C[-2]-1-INT(LOG10(ABS(R11C)))))-FIND(""."",ROUND(R11C,R12C[-2]-1-INT(LOG10(ABS(R11C)))))))"
    rngFirst.Offset(5, 0).FormulaR1C1 = "=R10C[+1]"
    Range(rngFirst.Offset(6, 0), rngFirst.Offset(6 + iBins - 1, 0)).FormulaR1C1 = "=R11C[+3]+R[-1]C"
    rngFirst.Offset(5, 1).FormulaR1C1 = "=""<""&TEXT(RC[-1],R12C[+2])"
    Range(rngFirst.Offset(6, 1), rngFirst.Offset(6 + iBins - 1, 1)).FormulaR1C1 = "=TEXT(R[-1]C[-1],R12C[+2]) & "" to "" & TEXT(RC[-1],R12C[+2])"
    rngFirst.Offset(6 + iBins, 1).FormulaR1C1 = "="">="" & TEXT(R[-1]C[-1],R12C[+2])"
    rngFirst.Offset(5, 2).FormulaR1C1 = "=COUNTIF(Residuals" & iptName & ",""<"" &RC[-2])"
    Range(rngFirst.Offset(6, 2), rngFirst.Offset(6 + iBins - 1, 2)).FormulaR1C1 = "=COUNTIF(Residuals" & iptName & ",""<""&RC[-2])-SUM(R14C:R[-1]C)"
    rngFirst.Offset(6 + iBins - 1, 2).FormulaR1C1 = "=COUNTIF(Residuals" & iptName & ","">=""&R[-1]C[-2])"

    Set rngChart = Range(rngFirst.Offset(4, 1), rngFirst.Offset(4 + iBins + 2, 2))
    On Error GoTo 0    'TEMPORARY
    strSheetName = ActiveSheet.Name
    Charts.Add
    ActiveChart.location where:=xlLocationAsObject, Name:=strSheetName
    With ActiveChart
        .ChartType = xlColumnClustered
        .SetSourceData source:=rngChart
        .ChartGroups(1).GapWidth = 80
        With .SeriesCollection(1)
            With .Border
                .ColorIndex = 18
                .Weight = xlThin
                .LineStyle = xlContinuous
            End With
            .Interior.ColorIndex = 18
        End With

        Call FormatChartStandard
        .Parent.Height = 303
        .Parent.Width = 460

        .Legend.Delete
        .HasTitle = True
        With .ChartTitle
            .Text = "Distribution of Residuals"
            .Characters.Font.Size = 12
            .Font.Bold = True
        End With
        With .Axes(xlValue, xlPrimary)
            .HasTitle = True
            .AxisTitle.Text = "Count of Residuals"
            .AxisTitle.Font.Size = 10
        End With
        With .Axes(xlCategory, xlPrimary)
            .HasTitle = True
            .AxisTitle.Text = "Residuals ValueBin"
            .AxisTitle.Font.Size = 9
        End With

    End With
    Set rngFirst = Nothing
    Set rngChart = Nothing
    Exit Sub

100 On Error Resume Next
    MsgBox "Error in Sub Residuals Histogram", , "Unhandled Error"
    Set rngFirst = Nothing
    Set rngChart = Nothing
    Application.ScreenUpdating = True

End Sub    'ResidualsHistogram

