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

Public rngResidsHeader As Range
Public intLagsToPlot As Integer

Sub GroupPTField(dblMinValue As Double, dblMaxValue As Double, dblIntervalWidth As Double)
    ActiveSheet.PivotTables("ptECAM1").RowFields(1).LabelRange.Group Start:=dblMinValue, End:=dblMaxValue, by:=dblIntervalWidth
End Sub

Sub CreateLoadDurationChart()
'gh November 2015 added error handling and suspend
On Error GoTo ErrorHandler
    Const csProc As String = "CreateLoadDurationChart"
    Dim bLocalSuspend As Boolean

    bLocalSuspend = Not gbSuspended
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
   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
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
   Dim bLocalSuspend As Boolean
   Dim cel As Range
   Dim strTitle1 As String
   Dim strTitle2 As String
   Dim strMsg As String
   Dim strMsgTitle As String
   Dim rngHeaders As Range
   Dim iCel As Integer

   bLocalSuspend = Not gbSuspended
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
   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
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
    Dim seriesXvalues As String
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
        seriesXvalues = "'" & WS.Name & "'!pt" & iptName & "Field0Category"
        '        ActiveChart.SeriesCollection(i).Name = "=" & seriesName
        ActiveChart.SeriesCollection(i).Values = "=" & seriesValues
        ActiveChart.SeriesCollection(i).XValues = "=" & seriesXvalues
        ActiveChart.SeriesCollection(i).Name = "=" & seriesName
        '        ActiveChart.SeriesCollection(i).MarkerSize = 3
    Next i

    '    ActiveChart.SeriesCollection(1).Delete
    ActiveChart.ChartType = xlColumnClustered
    ActiveChart.Location where:=xlLocationAsObject, Name:=WS.Name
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
    'Called from MVcontrol
    '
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
            If Mid(ActiveSheet.Name, 5, 5) = "Sumry" Then
                .Parent.Left = Range("L19").Left
                .Parent.Top = Range("L19").Top
            Else
                .Parent.Left = pvtTable.TableRange1.Cells(6, 1).Left
                .Parent.Top = pvtTable.TableRange1.Cells(6, 1).Top
            End If
            iLeft = .Parent.Left
            iWidth = .Parent.Width
        End With
'        Call SelectionNotPivotTable
'        Call ResidualsLagChartFromPT(iptName)
'        With ActiveChart
'            .Parent.Name = "ResidsLag" & iptName
'            .Parent.Left = iLeft + iWidth
'            .Parent.Top = pvtTable.TableRange1.Cells(6, 7).Top
'        End With
    Next nPT
    
    Call SelectionNotPivotTable
    If Mid(ActiveSheet.Name, 5, 5) = "Sumry" Then
        Call ResidualsHistogram(iptName)
        With ActiveChart
            .Parent.Name = "ResidsHist" & iptName
            If Mid(ActiveSheet.Name, 5, 5) = "Sumry" Then
                .Parent.Left = Range("L1").Left + ActiveSheet.ChartObjects("ModelsTime2").Width + 1
                .Parent.Top = Range("V1").Top
            Else
                .Parent.Left = pvtTable.TableRange1.Cells(27, 1).Left
                .Parent.Top = ActiveSheet.ChartObjects(.Parent.Index - 1).Top + ActiveSheet.ChartObjects(.Parent.Index - 2).Height
            End If
        End With
    End If

    Set WS = Nothing
    Set pvtTable = Nothing
    'Application.ScreenUpdating = True  'gh 11/19/15
End Sub

Sub ResidualsLagChartFromPT(iptName As Integer)
    Dim strSheetName As String
    Dim seriesName As String
    Dim seriesValues As String
    Dim seriesXvalues As String

    strSheetName = ActiveSheet.Name
'    ActiveSheet.Shapes.AddChart.Select
    Charts.Add
    ActiveChart.Location where:=xlLocationAsObject, Name:=strSheetName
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
'            If Val(Val(Application.Version)) < 12 Then .Width = 1000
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
   Dim seriesXvalues As String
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
      seriesXvalues = "'" & strWSname & "'!pt" & iptName & "Field0Category"
      With .SeriesCollection(1)
         .Values = "=" & seriesValues
         .XValues = "=" & seriesXvalues
         .Name = strName     '"=""Baseline"""
      End With
        
      .SeriesCollection.NewSeries
      If strMV_DaytypeOrOccupancy = "Occ" Then
        seriesValues = "'" & strWSname & "'!pt" & iptName & "Field09"
      Else
        seriesValues = "'" & strWSname & "'!pt" & iptName & "Field03"
      End If
      If strNrmlzBillingData = "NrmlzBillingData" Then seriesValues = "'" & strWSname & "'!pt" & iptName & "Field11"
      seriesXvalues = "'" & strWSname & "'!pt" & iptName & "Field0Category"
      With .SeriesCollection(2)
         .Values = "=" & seriesValues
         .XValues = "=" & seriesXvalues
'         .Name = "=""Modeled Baseline"""
         .Name = "Modeled " ' & strName
      End With
        
      If strBasePostSvgs = "Savings" Then
         strWSname = ActiveSheet.Name
         .SeriesCollection.NewSeries
         seriesValues = "'" & strWSname & "'!pt" & iptName & "Field02"
         If strNrmlzBillingData = "NrmlzBillingData" Then seriesValues = "'" & strWSname & "'!pt" & iptName & "Field10"
         seriesXvalues = "'" & strWSname & "'!pt" & iptName & "Field0Category"
         With .SeriesCollection(3)
            .Values = "=" & seriesValues
            .XValues = "=" & seriesXvalues
            .Name = "=""Post"""
         End With
            
         .SeriesCollection.NewSeries
         If strMV_DaytypeOrOccupancy = "Occ" Then
              seriesValues = "'" & strWSname & "'!pt" & iptName & "Field09"
         Else
              seriesValues = "'" & strWSname & "'!pt" & iptName & "Field03"
         End If
         If strNrmlzBillingData = "NrmlzBillingData" Then seriesValues = "'" & strWSname & "'!pt" & iptName & "Field11"
         seriesXvalues = "'" & strWSname & "'!pt" & iptName & "Field0Category"
         With .SeriesCollection(4)
            .Values = "=" & seriesValues
            .XValues = "=" & seriesXvalues
            .Name = "=""Adjusted Baseline"""
         End With
      End If
        
      Call FormatChartStandard
        
      With .Parent
         .Name = "ModelsTime" & nPT
         If strBasePostSvgs <> "Savings" Then
            .Left = ActiveSheet.Range("L1").Left
            .Top = ActiveSheet.Range("L1").Top
            .Height = 270
        Else
            .Left = ActiveSheet.Range("E16").Left
            .Top = ActiveSheet.Range("E16").Top
         End If
      End With

      .SetElement (msoElementChartTitleAboveChart)
      With .ChartTitle
         .Text = "History"
         .Characters.Font.Size = 12
         .Font.Bold = True
      End With
      
      .PlotArea.Width = .ChartArea.Width - .PlotArea.Left
    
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
         .Height = 210  '230    'was .height- ActiveChart.Legend.Height; changed to increase .ChartArea.Height for multi-line legends.
      End With
      
      .Legend.Left = .PlotArea.InsideLeft + .PlotArea.InsideWidth - .Legend.Width  ' - 5
      .Legend.Top = 0

   End With
   
   On Error GoTo 0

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
   Dim seriesXvalues As String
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
   
   iTextToReplace = Len(strDataRngFormula) - InStrRev(strDataRngFormula, "C")
   strDataRngFormula = Left(strDataRngFormula, Len(strDataRngFormula) - iTextToReplace) & iCol
   ActiveWorkbook.ActiveSheet.Names.Add Name:=strWSname & "!pt" & iptName & "dataRngMax", RefersToR1C1:=strDataRngFormula

   strDataRngFormula = WS.Names(strWSname & "!pt" & iptName & "dataRange").RefersToR1C1
   strDataRngFormula = Replace(strDataRngFormula, strWSname & "!pt" & iptName & "numFields", iFieldNum)
   ActiveWorkbook.ActiveSheet.Names.Add Name:=strWSname & "!pt" & iptName & "dataRange", RefersToR1C1:=strDataRngFormula

   strName = strWSname & "!pt" & iptName & "Field" & Format(iFieldNum, "00")
   WS.Names.Add Name:=strName, RefersToR1C1:="=INDEX(pt" & iptName & "dataRange,2," & iFieldNum + 1 & ")" & ":" & "INDEX(pt" & iptName & "dataRange," & strWSname & "!pt" & iptName & "NumRows-0," & iFieldNum & "+1)"
   
   Charts.Add
   ActiveChart.Location where:=xlLocationAsObject, Name:=strWSname
   With ActiveChart
      .Parent.Name = "ResidsTime" & nPT
      .ChartType = xlXYScatter
      .SeriesCollection.NewSeries
      seriesValues = "'" & strWSname & "'!pt" & iptName & "Field08"
      seriesXvalues = "'" & strWSname & "'!pt" & iptName & "Field0Category"
      With .SeriesCollection(1)
         .Values = "=" & seriesValues
         .XValues = "=" & seriesXvalues
         .Name = "=""Residuals vs. Time"""
      End With

      Call FormatScatterChartStandard
      
      ActiveChart.Parent.Height = 270
      
      dblSlopeCoeff = Application.WorksheetFunction.Slope(Evaluate(seriesValues), Evaluate(seriesXvalues))
      dblPctChg = dblSlopeCoeff * (Application.WorksheetFunction.Max(Evaluate(seriesXvalues)) - Application.WorksheetFunction.Min(Evaluate(seriesXvalues)))
      If Application.WorksheetFunction.Count(Evaluate(seriesXvalues)) > 2 And Application.WorksheetFunction.DevSq(Evaluate(seriesValues)) > 0 Then
        dblSlopeSE = Application.WorksheetFunction.StEyx(Evaluate(seriesValues), Evaluate(seriesXvalues)) * Sqr(1 / Application.WorksheetFunction.DevSq(Evaluate(seriesXvalues)))
        dblSlopeTstat = Abs(dblSlopeCoeff / dblSlopeSE)
        rndSlopeTstat = Round(dblSlopeTstat, 2)
        rndCritTstat = Round(Range("C23").Offset(0, (iptName - 1) * iColsPerPT).Value, 2)
        
        If dblSlopeTstat > Range("C23").Offset(0, (iptName - 1) * iColsPerPT).Value Then
           strSignif = "Slope t-statistic (" & rndSlopeTstat & ") > critical t-statistic (" & rndCritTstat & ")."
           strSignif = strSignif & vbCrLf & "Slope is statistically significant."
        Else
           strSignif = "Slope t-statistic (" & rndSlopeTstat & ") < critical t-statistic (" & rndCritTstat & ")."
           strSignif = strSignif & vbCrLf & "Slope is NOT statistically significant."
        End If
        strTextBox = "Approximately " & Format(dblPctChg, "0.00%") & " change in energy use during period."
        strTextBox = strTextBox & vbCrLf & strSignif
      End If
      
      If Application.WorksheetFunction.DevSq(Evaluate(seriesValues)) > 0 Then
        ActiveChart.Shapes.AddTextbox(msoTextOrientationHorizontal, 96, 33, 290, 46).Select
        Selection.ShapeRange.TextFrame2.TextRange.Font.Size = 10
        Selection.ShapeRange(1).TextFrame2.TextRange.Characters.Text = strTextBox
        Selection.ShapeRange.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
        Selection.ShapeRange.Fill.ForeColor.RGB = RGB(255, 255, 255)
      End If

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
            .Color = RGB(70, 116, 198)  'RGB(86, 67, 109)
            .Weight = xlThin
            .LineStyle = xlContinuous
         End With
         .Trendlines.Add
         With .Trendlines(1).Format.Line
            .ForeColor.RGB = RGB(220, 0, 0)
            .Weight = 2.5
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

Sub TestColorHistogramColumns()
ActiveChart.SeriesCollection(1).Format.Fill.ForeColor.RGB = RGB(70, 116, 198)
End Sub

Sub ResidualsHistogram(iptName As Integer)
    Dim iCol As Integer
    Dim iBins As Integer
    Dim rngFirst As Range
    Dim rngChart As Range
    Dim strSheet As String

    iBins = 9
    iBins = 11  ''' changed 4/7/2021 since there are more values when the histogram includes the full model instead of just a submodel.

    Application.ScreenUpdating = False
    On Error GoTo 100

    If Mid(ActiveSheet.Name, 5, 5) = "Sumry" Then
        Set rngFirst = Range("W19")
    Else
        iCol = ActiveSheet.PivotTables("ptECAM" & iptName).TableRange1.Cells(1, 1).Offset(0, 6).Column
        Set rngFirst = Cells(9, iCol)
    End If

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
    rngFirst.Offset(2, 3).FormulaR1C1 = "=(R[-1]C-R[-1]C[-2])/RC[-2]"
    rngFirst.Offset(3, 1).Value = "2"
    rngFirst.Offset(3, 3).FormulaR1C1 = _
    "=IF(ISERROR(FIND(""."",ROUND(R[-1]C,RC[-2]-1-INT(LOG10(ABS(R[-1]C)))))),""#,##0"",""#,##0."" & REPT(""0"",LEN(ROUND(R[-1]C,RC[-2]-1-INT(LOG10(ABS(R[-1]C)))))-FIND(""."",ROUND(R[-1]C,RC[-2]-1-INT(LOG10(ABS(R[-1]C)))))))"
    rngFirst.Offset(5, 0).FormulaR1C1 = "=R[-4]C[+1]"
    Range(rngFirst.Offset(6, 0), rngFirst.Offset(6 + iBins - 1, 0)).FormulaR1C1 = "=R" & rngFirst.Row + 2 & "C[+3]+R[-1]C"
    rngFirst.Offset(5, 1).FormulaR1C1 = "=""<""&TEXT(RC[-1],R" & rngFirst.Row + 3 & "C[+2])"
    Range(rngFirst.Offset(6, 1), rngFirst.Offset(6 + iBins - 1, 1)).FormulaR1C1 = "=TEXT(R[-1]C[-1],R" & rngFirst.Row + 3 & "C[+2]) & "" to "" & TEXT(RC[-1],R" & rngFirst.Row + 3 & "C[+2])"
    rngFirst.Offset(6 + iBins, 1).FormulaR1C1 = "="">="" & TEXT(R[-1]C[-1],R" & rngFirst.Row + 3 & "C[+2])"
    rngFirst.Offset(5, 2).FormulaR1C1 = "=COUNTIF(Residuals" & iptName & ",""<"" &RC[-2])"
    Range(rngFirst.Offset(6, 2), rngFirst.Offset(6 + iBins - 1, 2)).FormulaR1C1 = "=COUNTIF(Residuals" & iptName & ",""<""&RC[-2])-SUM(R14C:R[-1]C)"
    rngFirst.Offset(6 + iBins, 2).FormulaR1C1 = "=COUNTIF(Residuals" & iptName & ","">=""&R[-1]C[-2])"

    If strMV_FormulasToValues = "Yes" Then
        Range(rngFirst, rngFirst.Offset(15, 3)).FormulaR1C1 = Range(rngFirst, rngFirst.Offset(15, 3)).Value
    End If
    
    Set rngChart = Range(rngFirst.Offset(4, 1), rngFirst.Offset(4 + iBins + 2, 2))
    
    On Error GoTo 0    'TEMPORARY
    strSheetName = ActiveSheet.Name
    Charts.Add
    ActiveChart.Location where:=xlLocationAsObject, Name:=strSheetName
    With ActiveChart
        .ChartType = xlColumnClustered
        .SetSourceData source:=rngChart
        .ChartGroups(1).GapWidth = 80
        With .SeriesCollection(1)
            With .Border
'                .ColorIndex = 18
                .Weight = xlThin
                .LineStyle = xlContinuous
            End With
            .Interior.ColorIndex = 18
            On Error Resume Next
            .Format.Line.Visible = msoFalse
            .Format.Fill.ForeColor.RGB = RGB(70, 116, 198)
            On Error GoTo 0

        End With

        Call FormatChartStandard
        .Parent.Height = 270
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
            .TickLabels.Font.Size = 9
            .HasTitle = True
            .AxisTitle.Text = "Residuals Value Bin"
            .AxisTitle.Font.Size = 9
        End With
    End With
    Set rngFirst = Nothing
    Set rngChart = Nothing
    Exit Sub

100 On Error Resume Next
    MsgBox "Error in Sub ResidualsHistogram", , "Unhandled Error"
    Set rngFirst = Nothing
    Set rngChart = Nothing
    Application.ScreenUpdating = True

End Sub    'ResidualsHistogram

Sub ACF_Chart()
Dim chtObj As ChartObject
Dim seriesValues As String
Dim seriesXvalues As String
Dim iCharts As Integer

    
If strMV_DaytypeOrOccupancy = "Occ" Then
    iColOffset = 5
Else
    iColOffset = 11
End If

On Error Resume Next
ActiveSheet.ChartObjects("ACFchart").Delete
On Error GoTo 0
Set chtObj = ActiveSheet.ChartObjects.Add(Left:=Columns(12).Left + ActiveSheet.ChartObjects("ModelsTime2").Width + 1, Top:=Rows(19).Top, Height:=270, Width:=460)
    
chtObj.Select

With ActiveChart
    .Parent.Name = "ACFchart"
    .SeriesCollection.NewSeries
    .SeriesCollection(1).Name = "CorrCoeff"
    seriesValues = "'" & ActiveSheet.Name & "'!" & Range(rngResidsHeader.Offset(1, iColOffset + 1), rngResidsHeader.Offset(intLagsToPlot + 1, iColOffset + 1)).Address
    .SeriesCollection(1).Values = seriesValues
    seriesXvalues = "'" & ActiveSheet.Name & "'!" & Range(rngResidsHeader.Offset(1, iColOffset), rngResidsHeader.Offset(intLagsToPlot + 1, iColOffset)).Address
    .SeriesCollection(1).XValues = seriesXvalues
    On Error Resume Next
    .ChartArea.AutoScaleFont = False
    On Error GoTo 0
    
    Call FormatACFchart
    
    .ChartTitle.Text = "Autocorrelation Function Chart"
    .ChartTitle.Font.Size = 12
    .Axes(xlValue).MaximumScale = 1
    
    With .Axes(xlCategory, xlPrimary)
        .HasTitle = True
        .AxisTitle.Characters.Text = "Lag Number"
        .AxisTitle.Font.Size = 10
    End With
    With .Axes(xlValue, xlPrimary)
        .HasTitle = True
        .AxisTitle.Characters.Text = "Correlation Coefficient"
        .AxisTitle.Font.Size = 10
        .TickLabels.AutoScaleFont = False
        .TickLabels.Font.Size = 10
        .TickLabels.NumberFormat = "0.0"
    End With
    
    .Axes(xlCategory).TickLabels.Font.Size = 9
    
    With .PlotArea
        .Left = 25
        .Width = 450
        .Top = 20
        .Height = 220
    End With
    
    .Axes(xlValue).AxisTitle.Left = 4
    
    .HasLegend = False
    
End With
    
End Sub  'ACF_Chart

Sub FormatACFchart()
Dim iChtPts As Integer
Dim iTicLabelSpacing As Integer

   '    Application.ScreenUpdating = False
        
   With ActiveChart
      .ChartGroups(1).Overlap = 0
      .ChartGroups(1).GapWidth = 80
      .SeriesCollection(1).Format.Fill.ForeColor.RGB = RGB(70, 116, 198)
   
      With .ChartArea
         .Interior.ColorIndex = 2
         .AutoScaleFont = False
         .Border.LineStyle = 0
         .Font.Name = "Arial"
      End With

      With .PlotArea
         .Border.Weight = xlThin
         .Border.LineStyle = xlAutomatic
         .Interior.ColorIndex = 52
         On Error Resume Next
         .Format.Fill.ForeColor.RGB = 15395562
         On Error GoTo 0
      End With

      If .HasAxis(xlCategory) = True Then
         With .Axes(xlCategory)
            .HasMajorGridlines = True
            .MajorGridlines.Border.ColorIndex = 8
            On Error Resume Next
            .MajorGridlines.Format.Line.ForeColor.RGB = 14277081
            On Error GoTo 0
            .MajorTickMark = xlNone
            .TickLabels.Orientation = xlHorizontal
            .AxisBetweenCategories = True
         End With
         
         On Error Resume Next
         iChtPts = .SeriesCollection(1).Points.Count
         iTicLabelSpacing = 96
         If iChtPts < 1730 Then iTicLabelSpacing = 72
         If iChtPts < 1153 Then iTicLabelSpacing = 48
         If iChtPts < 577 Then iTicLabelSpacing = 24
         If iChtPts < 290 Then iTicLabelSpacing = 12
         If iChtPts < 92 Then iTicLabelSpacing = 7
         If iChtPts < 50 Then iTicLabelSpacing = 2
         If iChtPts < 25 Then iTicLabelSpacing = 1
         .Axes(xlCategory).TickLabelSpacing = iTicLabelSpacing
        .Axes(xlCategory).TickMarkSpacing = iTicLabelSpacing
         On Error GoTo 0
'         .Axes(xlCategory).TickMarkSpacing = .Axes(xlCategory).TickLabelSpacing
      End If

      With .Axes(xlValue)
         .HasMajorGridlines = True
         .HasMinorGridlines = False
         .MajorTickMark = xlNone
         .MinorTickMark = xlNone
         .TickLabelPosition = xlNextToAxis
         .MajorGridlines.Border.ColorIndex = 8
         On Error Resume Next
         .MajorGridlines.Format.Line.ForeColor.RGB = 14277081
         On Error GoTo 0
      End With
        
      .HasLegend = False

   End With
End Sub  'FormatACFchart

Sub CorrCoeffs()
Dim WS As Worksheet

Dim lngFirstRow As Long
Dim lngLastRow As Long
Dim intResidsColumn As Integer
Dim strFirstCel As String
Dim strLastCel As String
Dim lngNonNumericCells As Long
Dim iColOffset As Integer

Dim cel As Range

    strMV_DaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
    
'    UserFormResidualsHeader.Show
    If strMV_DaytypeOrOccupancy = "Occ" Then
        Set rngResidsHeader = Range("M39")
    Else
        Set rngResidsHeader = Range("G39")
    End If

'    UserFormLagsToShow.Show
    If strMV_DaytypeOrOccupancy = "Occ" Then
        intLagsToPlot = 696
    Else
        intLagsToPlot = 60
    End If
        
'    For Each cel In Range(Range("A2"), Range("A1").End(xlDown))
'        lngNonNumericCells = 0
'        If Not IsNumeric(cel.Value) Then
'            cel.Value = 0
'            cel.Interior.ColorIndex = 45
'            lngNonNumericCells = lngNonNumericCells + 1
'        End If
'    Next cel
'        If lngNonNumericCells >= 1 Then MsgBox "Some cells did not contain numbers.  These cells were changed to 0 and the cells were colored.", vbOKOnly, "Bad Data in Original Range of Residuals"
   
    Range(rngResidsHeader.Offset(1, 0), rngResidsHeader.Offset.End(xlDown)).NumberFormat = "0.00"
    
    strFirstCel = rngResidsHeader.Offset(1, 0).Address
    strLastCel = rngResidsHeader.End(xlDown).Address
    lngFirstRow = rngResidsHeader.Row
    lngLastRow = rngResidsHeader.End(xlDown).Row
    intResidsColumn = rngResidsHeader.Column
    
    Set WS = ActiveSheet
    
    WS.Names.Add Name:="RngResids", RefersTo:="=" & strFirstCel & ":" & strLastCel
'    WS.Names.Add Name:="LagNum", RefersToR1C1:="=RC" & intResidsColumn + 1
    WS.Names.Add Name:="LagNum", RefersToR1C1:="=RC[-1]"
    WS.Names.Add Name:="RhoValsBase", RefersToR1C1:="=INDEX(RngResids,1,1):INDEX(RngResids,count(RngResids)-LagNum,1)"
    WS.Names.Add Name:="RhoValsLag", RefersToR1C1:="=INDEX(RngResids,LagNum+1,1):INDEX(RngResids,count(RngResids),1)"
    
    If strMV_DaytypeOrOccupancy = "Occ" Then
        iColOffset = 5
    Else
        iColOffset = 11
    End If
    With Range(rngResidsHeader.Offset(1, iColOffset), rngResidsHeader.End(xlDown).Offset(0, iColOffset + 2))
        .Clear
    End With
    rngResidsHeader.Offset(0, iColOffset).Value = "Lag"
    rngResidsHeader.Offset(0, iColOffset + 1).Value = "Corr. Coeff."
    With Range(rngResidsHeader.Offset(1, iColOffset), rngResidsHeader.Offset(intLagsToPlot + 1, iColOffset))
        .Formula = "=row()-" & rngResidsHeader.Row + 1
        .Value = .Value
    End With
    With Range(rngResidsHeader.Offset(1, iColOffset + 1), rngResidsHeader.Offset(intLagsToPlot + 1, iColOffset + 1))
        .Formula = "=CORREL(RhoValsBase,RhoValsLag)"
        .Value = .Value
        .NumberFormat = "0.00"
    End With
    rngResidsHeader.Offset(0, iColOffset + 2) = "Durbin-Watson"
    With rngResidsHeader.Offset(1, iColOffset + 2)
        .Formula = "=SUMXMY2(RhoValsBase,RhoValsLag)/SUMSQ(RngResids)"
        .Value = .Value
        .NumberFormat = "0.00"
    End With
    
    Call ACF_Chart
    
    Range("D3").Select
    Set rngResidsHeader = Nothing

End Sub

Sub FitChart()

    Call SelectionNotPivotTable
    strMV_DaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
    
    On Error Resume Next
    ActiveSheet.ChartObjects("FitChart").Delete
    On Error GoTo 0
    
    Set chtObj = ActiveSheet.ChartObjects.Add(Left:=Columns(5).Left, Top:=Rows(16).Top, Height:=310, Width:=30)
    chtObj.Select

    With ActiveChart
        .Parent.Name = "FitChart"
        .ChartType = xlXYScatter
        .SeriesCollection.NewSeries
        On Error Resume Next
        .ChartArea.AutoScaleFont = False
        On Error GoTo 0
        With .SeriesCollection(1)
            .Name = "=" & ActiveSheet.Name & "!pt1FieldName02"
            .Values = "=" & ActiveSheet.Name & "!pt1Field02"
            If strMV_DaytypeOrOccupancy = "Occ" Then
              .XValues = "=" & ActiveSheet.Name & "!pt1Field09"
            Else
              .XValues = "=" & ActiveSheet.Name & "!pt1Field03"
            End If
            .MarkerSize = 3
        End With
        
        Call FormatScatterChartStandard
        
        .HasLegend = False
        
        With .ChartTitle
'            .Font.Name = "Arial"
            .Font.Size = 12
            .Text = "Model Fit Chart"
        End With
        
         With .Axes(xlCategory)
            .HasTitle = True
            .AxisTitle.Text = "Modeled"
'            .AxisTitle.Font.Size = 10
            .HasMajorGridlines = True
            .MajorGridlines.Border.ColorIndex = 8
            On Error Resume Next
            .MajorGridlines.Format.Line.ForeColor.RGB = RGB(220, 220, 220)
            On Error GoTo 0
            .MajorTickMark = xlNone
            .TickLabels.Orientation = xlHorizontal
         End With
        
        With .SeriesCollection(1)
            .MarkerBackgroundColor = RGB(192, 0, 0)   'dark red
            .MarkerForegroundColor = RGB(192, 0, 0)   'dark red
        End With
        
        .Axes(xlValue).TickLabels.NumberFormat = "0"
        
        With .Axes(xlValue, xlPrimary)
            .HasTitle = True
            .AxisTitle.Text = "Actual"
'            .AxisTitle.Font.Size = 10
        End With
        
        .Parent.Width = 300
        .Parent.Height = 315
        
        .SeriesCollection(1).Trendlines.Add
        .SeriesCollection(1).Trendlines(1).DisplayEquation = True
        .SeriesCollection(1).Trendlines(1).DisplayRSquared = True
        With .SeriesCollection(1).Trendlines(1).Format.Line
            .Visible = msoTrue
            .ForeColor.RGB = RGB(94, 134, 208)
            .Weight = 2.5
            .DashStyle = msoLineSolid
        End With
    End With
    
    With ActiveChart.PlotArea
        .InsideWidth = .InsideHeight
        .InsideHeight = .InsideWidth
    End With

    Call AdjustFitChartScales
    
'    With ActiveChart
'        .Legend.Left = .PlotArea.Left + .PlotArea.Width
'    End With
End Sub

Sub AdjustFitChartScales()
Dim dblValMin As Double
Dim dblValMax As Double

    With ActiveChart
        dblValMin = Application.WorksheetFunction.Min(.SeriesCollection(1).Values)
        dblValMax = Application.WorksheetFunction.Max(.SeriesCollection(1).Values)
    
        With .Axes(xlValue)
            .MajorUnitIsAuto = True
            Do While dblValMin > .MinimumScale + .MajorUnit
                .MinimumScale = .MinimumScale + .MajorUnit
            Loop
        End With
        With .Axes(xlValue)
            Do While dblValMax < .MaximumScale - .MajorUnit
                .MaximumScale = .MaximumScale - .MajorUnit
            Loop
        End With
        With .Axes(xlValue)
            Do While dblValMin > .MinimumScale + .MajorUnit
                .MinimumScale = .MinimumScale + .MajorUnit
            Loop
        End With
        .Axes(xlCategory).MinimumScale = .Axes(xlValue).MinimumScale
        .Axes(xlCategory).MaximumScale = .Axes(xlValue).MaximumScale
        .Axes(xlCategory).MajorUnit = .Axes(xlValue).MajorUnit
        
        .SeriesCollection(1).Trendlines(1).DataLabel.Left = .PlotArea.InsideLeft
        .SeriesCollection(1).Trendlines(1).DataLabel.Top = .PlotArea.InsideTop
        'For unknown reasons one of these location statements needs to be repeated.
        .SeriesCollection(1).Trendlines(1).DataLabel.Left = .PlotArea.InsideLeft
    End With
End Sub
