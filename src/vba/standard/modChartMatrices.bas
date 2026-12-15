Attribute VB_Name = "modChartMatrices"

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

Sub AddMatrixSheet(strMatrixSheetName As String)
    Application.ScreenUpdating = False

    Application.DisplayAlerts = False   'gh added november 2015
    If SheetExists(strMatrixSheetName) Then Worksheets(strMatrixSheetName).Delete
    Application.DisplayAlerts = True    'gh added november 2015
    
    ActiveWorkbook.Sheets.Add After:=ActiveSheet
    ActiveSheet.Name = strMatrixSheetName
    
    With ActiveWindow
        .DisplayGridlines = False
        .DisplayHeadings = False
    End With

    Columns("A:A").ColumnWidth = 4
    Columns("B:M").ColumnWidth = 32
    Rows("1").RowHeight = 19
    Rows("2:13").RowHeight = 136
End Sub

Sub AddSelectedChartsToMatrixSheet(strMatrixSheetName As String)
   '    Dim chtObj As ChartObject
   Dim Obj As Object
   Dim objSelection As Object
   Dim waitTime As Date    'gh I think this is the correct type
   Dim newHour As Double
   Dim newMinute As Double
   Dim newsecond As Double

   Application.ScreenUpdating = False

   If Not ActiveChart Is Nothing Then
      ' process
      ActiveChart.ChartArea.Copy
      ' The Application.Wait statement is needed to avoid an error at the .Paste statement
      '      newHour = Hour(Now())
      '      newMinute = Minute(Now())
      '      newsecond = Second(Now()) + 1
      '      waitTime = TimeSerial(newHour, newMinute, newsecond)
      '      Application.Wait waitTime
      Application.Wait (Now + TimeValue("00:00:01"))
      Worksheets(strMatrixSheetName).Paste
   Else
      Set objSelection = Selection
      For Each Obj In objSelection
         If TypeName(Obj) = "ChartObject" Then
            ' if gcbDebug=true then Debug.Print Obj.Name
            ' process
            ' Obj.Chart.ChartArea.Copy
            Obj.Copy
            ' The Application.Wait statement is needed to avoid an error at the .Paste statement
            '      newHour = Hour(Now())
            '      newMinute = Minute(Now())
            '      newsecond = Second(Now()) + 1
            '      waitTime = TimeSerial(newHour, newMinute, newsecond)
            '      Application.Wait waitTime
            Application.Wait (Now + TimeValue("00:00:01"))
            Worksheets(strMatrixSheetName).Paste
         End If
      Next
   End If
End Sub 'AddSelectedChartsToMatrixSheet

Sub ChartMatrixCreation(strMatrixSheetName)

   Dim iLooper As Integer
   Dim iColumn As Integer
   Dim iRow As Integer
   Dim numCharts As Integer
   Dim iColMax As Integer
   Dim HeightPercent As Integer
   Dim DepthPercent As Integer
   Dim WS As Worksheet
   Dim objButton As Object
   Dim strMVdaytypeOrOccupancy As String
    
   '    Dim iMatrix As Integer  '''''' This was intended to be passed byVal, and used for re-ordering,
   '''''' as well as first Matrix creation.  Re-ordering is not completed.
   '    iMatrix = 1

   Application.ScreenUpdating = False

   Worksheets(strMatrixSheetName).Activate
   numCharts = ActiveSheet.ChartObjects.Count

   If numCharts > 56 Then
      MsgBox "Too many charts!  Excel may be unstable!", , "Matrix Not Created"
   Else
      If numCharts <= 16 Then
         iColMax = 4
      Else
         '            If numCharts <= 25 Then
         '                iColmax = 5
         '            Else
         If numCharts <= 30 Then
            iColMax = 6
         Else
            If numCharts <= 42 Then
               iColMax = 7
            Else
               iColMax = 8
            End If
         End If
         '            End If
      End If
      If strMatrixSheetName = "BaseChartMatrix" Or strMatrixSheetName = "PostChartMatrix" Then
        strMVdaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
        If strMVdaytypeOrOccupancy = "Occ" Then
            iColMax = 4
        End If
      End If

      For iLooper = 1 To numCharts
         '            If iMatrix = 1 Then
         '                Columns("A:A").ColumnWidth = 4
         iRow = 1 + Int((iColMax - 1 + iLooper) / iColMax)
         iColumn = 2 + (iLooper - 1) Mod iColMax
         '            Else
         '                iRow = 1 + iLooper
         '                iColumn = 2
         '            End If

         '            If iMatrix = 1 Then
         With ActiveSheet.ChartObjects(iLooper)
            .Left = ActiveSheet.Columns(iColumn).Left
            .Top = ActiveSheet.Rows(iRow).Top
            .Width = 172
            .Height = 136

            On Error Resume Next
            With .Chart
               HeightPercent = 100  'For 3d columns of load profiles
               DepthPercent = 500  'For 3d columns of load profiles
               HeightPercent = 100  'For 3d columns of load profiles
               '    .HeightPercent = 100  'For color contour of load profiles
               '    .DepthPercent = 400  'For color contour of load profiles
               '    .Axes(xlCategory).Delete
               With .Axes(xlCategory)
                  If .TickLabels.NumberFormat = "[$-409]ddd, m/d/yyyy" Then .TickLabels.NumberFormat = "[$-409]m/d/yy"
               End With
               .Axes(xlValue).MajorGridlines.Delete
               With .Axes(xlSeries).Border
                  .ColorIndex = 48
                  .Weight = xlHairline
                  .LineStyle = xlContinuous
               End With
               With .Axes(xlValue).Border
                  .ColorIndex = 48
                  .Weight = xlHairline
                  .LineStyle = xlContinuous
               End With
               With .Walls.Border
                  .ColorIndex = 15
                  .Weight = xlHairline
                  .LineStyle = xlContinuous
               End With
            End With
            On Error GoTo 0

         End With

         ActiveSheet.ChartObjects(iLooper).Activate

         With ActiveChart.PlotArea
            .Top = 5
            .Height = 126
            .Left = 10
            .Width = 165
         End With

         ' ActiveChart.Axes(xlValue).HasTitle = False
         On Error Resume Next
         With ActiveChart
            .ChartTitle.Top = -10
            .ChartTitle.Left = .PlotArea.Left + .PlotArea.Width / 2 - .ChartTitle.Width / 2
         End With
         On Error GoTo 0
                
         ActiveChart.ChartArea.AutoScaleFont = False
         With ActiveChart.ChartArea.Font
            .Name = "Arial"
            .Size = 6
         End With

         On Error Resume Next
         ActiveChart.ChartArea.Border.LineStyle = 0
         ActiveChart.SeriesCollection(1).MarkerForegroundColorIndex = xlNone
         ActiveChart.SeriesCollection(2).MarkerForegroundColorIndex = xlNone
         On Error GoTo 0

         With ActiveChart
            On Error Resume Next
            .Legend.Position = xlLegendPositionBottom
            .Legend.Top = .Legend.Top + 2
            .PlotArea.Top = 5
            If ActiveChart.Axes(xlCategory).HasTitle = True Then
               .Axes(xlCategory).AxisTitle.Top = .ChartArea.Height - .Legend.Height - 13
               .PlotArea.Height = .Axes(xlCategory).AxisTitle.Top - .PlotArea.Top + 3
               .Axes(xlCategory).AxisTitle.Top = .ChartArea.Height - .Legend.Height - 13
            Else
               .PlotArea.Height = .ChartArea.Height - .PlotArea.Top - .Legend.Height - 2
            End If
                    
            If .Legend.Width > .ChartArea.Width Then
               .Legend.Width = .ChartArea.Width
               .Legend.Left = .ChartArea.Left
               .Legend.Width = .ChartArea.Width
               .Legend.Left = .ChartArea.Left
            End If
                    
            If .Legend.Height > .ChartArea.Height Then
               .Legend.Height = 25  '.ChartArea.Height
            End If

            .Axes(xlValue, xlPrimary).AxisTitle.Left = 1
            .Axes(xlValue).AxisTitle.Left = 1
            .PlotArea.Left = 10
            On Error GoTo 0
            ' ActiveChart.Axes(xlValue).HasTitle = False
            On Error Resume Next
            .ChartTitle.Top = -10
            .ChartTitle.Left = .PlotArea.Left + .PlotArea.Width / 2 - .ChartTitle.Width / 2
            On Error GoTo 0
         End With
         '            End If
      Next iLooper

   End If

   On Error Resume Next
   For Each WS In ActiveWorkbook.Worksheets
      For Each objButton In WS.Buttons
         If objButton.OnAction = ThisWorkbook.Name & "!AddSelectedChartsToMatrixSheet" Then objButton.Delete
      Next objButton
   Next WS
   On Error GoTo 0

   'Call OrderMandVsheets
   Range("$A$1").Select
End Sub    'ChartMatrixCreation

Sub MatrixAllCharts()
'  Called from UI
    Dim WS As Worksheet
    Dim chtObj As ChartObject  'gh I think this is the correct type
    Dim strMatrixSheetName As String
'    Dim btn As CommandBarButton
    
    Application.ScreenUpdating = False
'    The following lines set Snap-to-grid as tru
'    Set btn = CommandBars("Drawing").FindControl(ID:=549, Recursive:=True)
'    If btn.State = 0 Then btn.Execute
    strMatrixSheetName = "ChartMatrix"
    Call AddMatrixSheet(strMatrixSheetName)

    For Each WS In ActiveWorkbook.Worksheets
        If WS.Visible = True Then
            If Left(WS.Name, 11) <> "ChartMatrix" And Right(WS.Name, 11) <> "ChartMatrix" Then
                For Each chtObj In WS.ChartObjects
                    chtObj.Chart.ChartArea.Copy
            ' The Application.Wait statement is needed to avoid an error at the .Paste statement
'      newHour = Hour(Now())
'      newMinute = Minute(Now())
'      newsecond = Second(Now()) + 1
'      waitTime = TimeSerial(newHour, newMinute, newsecond)
'      Application.Wait waitTime
      Application.Wait (Now + TimeValue("00:00:01"))
      Worksheets(strMatrixSheetName).Paste
                Next chtObj
            End If
        End If
    Next WS

    Call ChartMatrixCreation(strMatrixSheetName)
    
    Application.ScreenUpdating = True
    Set WS = Nothing
End Sub    'MatrixAllCharts

Sub MatrixSelectedCharts()
'  Called from UI
    Dim WS As Worksheet
    Dim strMatrixSheetName As String
'    Dim btn As CommandBarButton
    
    Application.ScreenUpdating = False
'    The following lines set Snap-to-grid as tru
'    Set btn = CommandBars("Drawing").FindControl(ID:=549, Recursive:=True)
'    If btn.State = 0 Then btn.Execute
    strMatrixSheetName = "ChartMatrix"
    Call AddMatrixSheet(strMatrixSheetName)

    For Each WS In ActiveWorkbook.Worksheets
         If Left(WS.Name, 11) <> "ChartMatrix" And Right(WS.Name, 11) <> "ChartMatrix" Then
            WS.Activate
            Call AddSelectedChartsToMatrixSheet(strMatrixSheetName)
        End If
    Next WS

    Call ChartMatrixCreation(strMatrixSheetName)
    
    Application.ScreenUpdating = True
    Set WS = Nothing
End Sub    'MatrixSelectedCharts

Sub MatrixModelCharts()
'  Called from UI
    Dim WS As Worksheet
    Dim strMatrixSheetName As String
    
    Application.ScreenUpdating = False
'    The following lines set Snap-to-grid as tru
'    Set btn = CommandBars("Drawing").FindControl(ID:=549, Recursive:=True)
'    If btn.State = 0 Then btn.Execute
    Set WS = ActiveSheet
    If Left(WS.Name, 6) <> "BaseBy" And Left(WS.Name, 6) <> "PostBy" Then
       Application.ScreenUpdating = True
        MsgBox "Not an M&V Model worksheet" & vbCrLf & "Chart Matrix will not be Created", , "Wrong Worksheet"
        Exit Sub
    Else
      strMatrixSheetName = Left(WS.Name, 4) & "ChartMatrix"
      Call ChartModelMatrixPrep(strMatrixSheetName)
      Call TabColorsMandV
    End If
End Sub

Sub XaxisValues(xMin As Double, xMax As Double)
   Dim xScaleMajorUnit As Double
   Dim xScaleMin As Double
   Dim xScaleMax As Double
   Dim dblBlankSpace As Double
   
   dblBlankSpace = 0.2
   
   ActiveChart.Axes(xlCategory).MinimumScale = xMin
   ActiveChart.Axes(xlCategory).MaximumScale = xMax
   ActiveChart.Axes(xlCategory).MajorUnitIsAuto = True
   xScaleMajorUnit = ActiveChart.Axes(xlCategory).MajorUnit
   ActiveChart.Axes(xlCategory).MajorUnit = xScaleMajorUnit
'   xScaleMin = Application.WorksheetFunction.MRound(xMin, xScaleMajorUnit)
   If xMin >= 0 Then
      xScaleMin = Application.WorksheetFunction.MRound(xMin, xScaleMajorUnit)
   Else
      xScaleMin = -Application.WorksheetFunction.MRound(-xMin + xScaleMajorUnit / 2, xScaleMajorUnit)
   End If
   If xScaleMin > xMin Then xScaleMin = xScaleMin - xScaleMajorUnit
   'The next line is to give some room before the left-most point
   If xScaleMin > xMin - dblBlankSpace * xScaleMajorUnit Then xScaleMin = xScaleMin - xScaleMajorUnit
'   xScaleMax = Application.WorksheetFunction.MRound(xMax, xScaleMajorUnit)
   If xMax >= 0 Then
      xScaleMax = Application.WorksheetFunction.MRound(xMax, xScaleMajorUnit)
   Else
      xScaleMax = -Application.WorksheetFunction.MRound(-xMax + xScaleMajorUnit / 2, xScaleMajorUnit)
   End If
   If xScaleMax < xMax Then xScaleMax = xScaleMax + xScaleMajorUnit
   'The next line is to give some room after the right-most point
   If xScaleMax < xMax + dblBlankSpace * xScaleMajorUnit Then xScaleMax = xScaleMax + xScaleMajorUnit
   ActiveChart.Axes(xlCategory).MinimumScale = xScaleMin
   ActiveChart.Axes(xlCategory).MaximumScale = xScaleMax
End Sub      'XaxisValues

Sub TestMROUND()
   Dim xMin As Double
   Dim xScaleMajorUnit As Double
   Dim xScaleMin As Double

   xMin = 0
   xScaleMajorUnit = 20
   If xMin >= 0 Then
      xScaleMin = Application.WorksheetFunction.MRound(xMin, xScaleMajorUnit)
   Else
      xScaleMin = -Application.WorksheetFunction.MRound(-xMin + xScaleMajorUnit / 2, xScaleMajorUnit)
   End If

End Sub

Sub ChartsWithBaseAndPost()
   Dim strChartX As String
   Dim strChartY As String
   Dim strChartTitle As String
   Dim WS As Worksheet
   Dim pTabl As PivotTable
   Dim iPtabl As Integer
   Dim iColsPerPT As Integer
   Dim strMVdaytypeOrOccupancy As String
   Dim strWSbase As String
   Dim strWSpost As String
   Dim gsFuel As String
   Dim wsBase As Worksheet
   Dim wsPost As Worksheet
   Dim xMin As Double
   Dim xMax As Double
   Dim strMatrixSheetName As String

   iColsPerPT = Evaluate(ActiveWorkbook.Names("iColsPerPT").Value)
   strMVdaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)

   If NameExists("strFuel") Then gsFuel = Evaluate(ActiveWorkbook.Names("strFuel").Value)
   If NameExists("gsFuel") Then gsFuel = Evaluate(ActiveWorkbook.Names("gsFuel").Value)

   strWSbase = "Base" & "By" & strMVdaytypeOrOccupancy & gsFuel
   strWSpost = "Post" & "By" & strMVdaytypeOrOccupancy & gsFuel
   If SheetExists(strWSbase) And SheetExists(strWSpost) Then
      Set wsBase = Worksheets(strWSbase)
      Set wsPost = Worksheets(strWSpost)

      Sheets.Add After:=ActiveSheet
      ActiveSheet.Name = "BasePostCharts"
      For iPtabl = 1 To wsBase.PivotTables.Count
         ActiveSheet.Shapes.AddChart(xlXYScatterLinesNoMarkers, (iPtabl - 1) * 460, 0, 460, 308).Select
         ActiveChart.Parent.Name = "Chart" & iPtabl
         With ActiveChart
            strChartTitle = wsBase.Range("C36").Offset(0, (iPtabl - 1) * iColsPerPT).Value
            .HasTitle = True
            .ChartTitle.Characters.Font.Size = 14
            .ChartTitle.Characters.Text = strChartTitle
            strChartX = wsBase.Name & "!" & wsBase.Range("L9:L12").Offset(0, (iPtabl - 1) * iColsPerPT).Address
            strChartY = wsBase.Name & "!" & wsBase.Range("M9:M12").Offset(0, (iPtabl - 1) * iColsPerPT).Address
            .SeriesCollection.NewSeries
            .FullSeriesCollection(1).Name = "=""Base Model"""
            .FullSeriesCollection(1).XValues = strChartX
            .FullSeriesCollection(1).Values = strChartY
            .SeriesCollection.NewSeries
            .FullSeriesCollection(2).Name = "=""Post Model"""
            strChartX = wsPost.Name & "!" & wsPost.Range("L9:L12").Offset(0, (iPtabl - 1) * iColsPerPT).Address
            strChartY = wsPost.Name & "!" & wsPost.Range("M9:M12").Offset(0, (iPtabl - 1) * iColsPerPT).Address
            .FullSeriesCollection(2).XValues = strChartX
            .FullSeriesCollection(2).Values = strChartY
            
            Call FormatScatterChartStandard
            xMin = wsBase.Range("L9").Offset(0, (iPtabl - 1) * iColsPerPT).Value
            If xMin > wsPost.Range("L9").Offset(0, (iPtabl - 1) * iColsPerPT).Value Then xMin = wsPost.Range("L9").Offset(0, (iPtabl - 1) * iColsPerPT).Value
            xMax = wsBase.Range("L12").Offset(0, (iPtabl - 1) * iColsPerPT).Value
            If xMax < wsPost.Range("L12").Offset(0, (iPtabl - 1) * iColsPerPT).Value Then xMax = wsPost.Range("L12").Offset(0, (iPtabl - 1) * iColsPerPT).Value
            Call XaxisValues(xMin, xMax)
         End With
      Next iPtabl
    
      strMatrixSheetName = "BasePost" & "ChartMatrix"
      Call ChartModelMatrixPrep(strMatrixSheetName)
   Else
      MsgBox "Baseline and Post Models Need to be created before creating this chart", vbOKOnly, "Need Baseline and Post Models Available"
   End If
End Sub

Sub ChartModelMatrixPrep(strMatrixSheetName As String)
   Dim WS As Worksheet
    
   Dim chtObj As ChartObject
   Dim iChtObjects As Integer
   Dim iChtObj As Integer
    
   Set WS = ActiveSheet
   Call AddMatrixSheet(strMatrixSheetName)

   WS.Activate
   iChtObjects = 0
   For Each chtObj In WS.ChartObjects
      If Left(chtObj.Name, 5) = "Chart" Then
         If IsNumeric(Right(chtObj.Name, Len(chtObj.Name) - 5)) Then
            If iChtObjects < (1 * Right(chtObj.Name, Len(chtObj.Name) - 5)) Then iChtObjects = 1 * Right(chtObj.Name, Len(chtObj.Name) - 5)
         End If
      End If
   Next chtObj
    
   For iChtObj = 1 To iChtObjects
      ' The Application.Wait statements are needed to avoid an error at the .Copy and/or .Paste statements
      On Error Resume Next
      Application.Wait (Now + TimeValue("00:00:01"))
      ActiveSheet.ChartObjects("Chart" & iChtObj).Chart.ChartArea.Copy
      On Error GoTo 0
'      newHour = Hour(Now())
'      newMinute = Minute(Now())
'      newsecond = Second(Now()) + 1
'      waitTime = TimeSerial(newHour, newMinute, newsecond)
'      Application.Wait waitTime
      Application.Wait (Now + TimeValue("00:00:01"))
      Application.Wait (Now + TimeValue("00:00:01"))
      Worksheets(strMatrixSheetName).Paste
   Next iChtObj
            
   Application.DisplayAlerts = False
   If SheetExists("BasePostCharts") Then Worksheets("BasePostCharts").Delete
   Application.DisplayAlerts = True
   Worksheets(strMatrixSheetName).Activate
   Set WS = ActiveSheet
            
   For Each chtObj In WS.ChartObjects
      With chtObj.Chart
         If .SeriesCollection.Count >= 5 Then .SeriesCollection(5).Delete
         If .SeriesCollection.Count >= 4 Then .SeriesCollection(4).Delete
         If .SeriesCollection.Count >= 3 Then .SeriesCollection(3).Delete
         If .SeriesCollection.Count >= 2 Then .SeriesCollection(2).MarkerSize = 4
         .SeriesCollection(1).MarkerSize = 4
         .HasLegend = False
         With .Axes(xlCategory)
            '                .MinimumScale = 20
            '                .MaximumScale = 110
            '                .MajorUnit = 10
            .HasTitle = True
            .AxisTitle.Characters.Text = "Outside Air Temperature, ºF"
         End With
         With .Axes(xlValue)
            .MinimumScale = 0
            .TickLabels.NumberFormat = "#,##0"
            .HasTitle = True
            .AxisTitle.Characters.Text = "Electrical Demand, kW"
         End With
         '            Call XaxisValues(xMin, xMax)
      End With
   Next chtObj
    
   Call SetScalesX(ActiveSheet.Name, False, False)
   Call SetScalesY(ActiveSheet.Name)
   Call ChartMatrixCreation(strMatrixSheetName)
    
   Application.ScreenUpdating = True
   Set WS = Nothing
End Sub    'MatrixModelCharts

Sub MatrixSelectedChartsInfo()

Dim strMsg As String
Dim strTitle As String

strMsg = "Matrix Selected Charts will look on each worksheet to see if the current selection is" & vbCrLf
strMsg = strMsg & "one or more charts.  Each selected chart will be copied to a new worksheet, and" & vbCrLf
strMsg = strMsg & "arranged in a matrix of rows and columns.  The number of columns will be dependent" & vbCrLf
strMsg = strMsg & "upon the total number of charts to be matrixed." & vbCrLf & vbCrLf
strMsg = strMsg & "A maximum of 56 charts is allowed. There is little in the way of automatic formatting," & vbCrLf
strMsg = strMsg & "except for font shrinking, since all types of charts can be included. You can" & vbCrLf
strMsg = strMsg & "modify formatting of each chart as needed." & vbCrLf & vbCrLf
strMsg = strMsg & "After the matrix is created, you can drag charts around as you prefer."  '"They will" & vbCrLf
'strMsg = strMsg & "'snap' to location to maintain even distribution and an organized appearance."
strTitle = "Information on Chart Matrix"
MsgBox strMsg, , strTitle
End Sub
