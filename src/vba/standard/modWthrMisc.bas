Attribute VB_Name = "modWthrMisc"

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

Sub InputSiteWeatherName()
   UserFormWthrSiteActual.Show
End Sub

Sub InputTMYWeatherName()
   UserFormWthrSiteTMY.Show
End Sub

Sub TestMinBins()
   Dim nHoursLowAscending As Integer
   Dim nHoursLowDescending As Integer
   Dim nHoursHighAscending As Integer
   Dim nHoursHighDescending As Integer
   nHoursLowAscending = MinBinsToGet_nHours(15, "Low")
   nHoursLowDescending = MinBinsToGet_nHours(15, "Low")
   nHoursHighAscending = MinBinsToGet_nHours(15, "High")
   nHoursHighDescending = MinBinsToGet_nHours(15, "High")
End Sub

Function MinBinsToGet_nHours(nHours As Integer, strLowOrHigh As String, rngBins As Range, rngHours As Range) ', rngBins As Range, rngHours As Range
'   Dim rngBins As Range
'   Dim rngHours As Range
   Dim sglSum As Single
   Dim iSortOrder As Integer
   Dim iCells As Integer

   'strLowOrHigh can have values of "Low" or "High"
   
   With ActiveSheet.PivotTables("ptECAM1")
      On Error Resume Next
   '   Filter out 0 deg Bin so that blank cells are not counted
      .PivotFields("1degBin").PivotItems("0").Visible = False
      On Error GoTo 0
'      Set rngBins = .PivotFields("1degBin").DataRange
'      Set rngHours = .PivotFields(.DataFields(1).Name).DataRange
   End With
   
'   Set rngBins = Evaluate(ActiveSheet.Names("pt1field0Category").RefersTo)
'   Set rngHours = Evaluate(ActiveSheet.Names("pt1field01").RefersTo)
'
   iSortOrder = 1
   If rngBins.Cells(2, 1).Value < rngBins.Cells(1, 1).Value Then iSortOrder = 2
   '1 is ascending
   '2 is descending

   iCells = 1
   
   If strLowOrHigh = "Low" Then
      If iSortOrder = 1 Then 'Bins in Ascending order
         Do While sglSum < nHours
'            The first formula (commented out in each case below) is for cumulative bins.
'            sglSum = Application.WorksheetFunction.Sum(Range(rngHours.Cells(1, 1), rngHours.Cells(iCells, 1)))
'            The following formula is for 2 adjacent bins, simulating 2 degF bins from 1 degF bins.
            sglSum = Application.WorksheetFunction.Sum(Range(rngHours.Cells(iCells, 1), rngHours.Cells(iCells + 1, 1)))
            iCells = iCells + 1
         Loop
      Else 'then iSortOrder =2 = Bins in descending order
         Do While sglSum < nHours
'            sglSum = Application.WorksheetFunction.Sum(Range(rngHours.Cells(rngHours.Cells.Count, 1), rngHours.Cells(rngHours.Cells.Count - (iCells - 1), 1)))
            sglSum = Application.WorksheetFunction.Sum(Range(rngHours.Cells(rngHours.Cells.Count - (iCells - 0), 1), rngHours.Cells(rngHours.Cells.Count - (iCells - 1), 1)))
            iCells = iCells + 1
         Loop
      End If
   Else 'then strLowOrHigh="High"
      If iSortOrder = 1 Then 'Bins in Ascending order
         Do While sglSum < nHours
'            sglSum = Application.WorksheetFunction.Sum(Range(rngHours.Cells(rngHours.Cells.Count, 1), rngHours.Cells(rngHours.Cells.Count - (iCells - 1), 1)))
            sglSum = Application.WorksheetFunction.Sum(Range(rngHours.Cells(rngHours.Cells.Count - (iCells - 0), 1), rngHours.Cells(rngHours.Cells.Count - (iCells - 1), 1)))
            iCells = iCells + 1
         Loop
      Else 'then iSortOrder =2 = Bins in descending order
         Do While sglSum < nHours
'            sglSum = Application.WorksheetFunction.Sum(Range(rngHours.Cells(1, 1), rngHours.Cells(iCells, 1)))
            sglSum = Application.WorksheetFunction.Sum(Range(rngHours.Cells(iCells, 1), rngHours.Cells(iCells + 1, 1)))
            iCells = iCells + 1
         Loop
      End If
   End If
   
   Set rngBins = Nothing
   Set rngHours = Nothing
   
   MinBinsToGet_nHours = iCells - 1
End Function

Sub CheckWthrCoverageBase()
   Call CheckWthrCoverage("Baseline")
End Sub

Sub CheckWthrCoveragePost()
   Call CheckWthrCoverage("Post Period")
End Sub

Sub CheckWthrCoverage(strPeriod As String)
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
   Dim strWSname As String
   Dim rngHours As Range
   Dim rng1degBin As Range
   Dim rngTMYhourly As Range
   Dim strTMYhourlyRng As String
   Dim strWSnameTMY As String
   Dim rngBins As Range
'   Dim rngHours As Range

   blocalsuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart

   If SheetExists("pt1") = True Then gbIsECAM = True

   'If Not gbIsECAM Or gbCancel Then
   If Not gbIsECAM Then
      GoTo ProcExit
   End If

   strCurrentSheet = ActiveSheet.Name
   '   Worksheets("Data").Activate
   Application.ScreenUpdating = True
   
   Set rngHeaders = Worksheets("Data").Range(Worksheets("Data").Range("C6"), Worksheets("Data").Range("C6").End(xlToRight))
   Set rng1degBin = Worksheets("Data").Range("Q6")
   strWSname = "WthrCoverage" & Left(strPeriod, 4)
   Set rngHours = rngHeaders.Find("Hours", LookIn:=xlValues)
   Set rngData = Union(rng1degBin, rngHours)
   
   UserFormTMYcolumn.Show
    If gbCancel Then
        gbCancel = False
        GoTo ProcExit
    End If
    
   If Not rngTemps Is Nothing Then
      strWSnameTMY = rngTemps.Parent.Name
      Set rngTMYhourly = Range(rngTemps.Offset(1, 0), rngTemps.End(xlDown))
      strTMYhourlyRng = rngTMYhourly.Address(ReferenceStyle:=xlR1C1)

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
      
         On Error Resume Next
         .PivotFields("DateRng").ClearAllFilters
         .PivotFields("DateRng").CurrentPage = strPeriod

         iCel = 1
         For Each cel In rngData
            If iCel = 1 Then .PivotFields(cel.Value).Orientation = xlRowField
            If iCel = 2 Then .PivotFields(cel.Value).Orientation = xlColumnField
            iCel = iCel + 1
         Next cel
         On Error GoTo ErrorHandler
            
         If gbCancel Then
            gbCancel = False
            'gh doesn't really cancel. Too much has happened to undo, so better to just let it finish
            'GoTo ProcExit
         End If
            
         .AddDataField .PivotFields("Hours"), "Total Hours", xlSum
         .PivotFields("Total Hours").NumberFormat = "#,##0"
      End With
      
      With ActiveSheet.PivotTables("ptECAM1")
         Set rngBins = .PivotFields("1degBin").DataRange
         Set rngHours = .PivotFields(.DataFields(1).Name).DataRange
      End With
   
      
      Columns("B:B").EntireColumn.ColumnWidth = 21
      Columns("C:C").EntireColumn.ColumnWidth = 11

      Call CreateLoadDurationChartFromPT
      Call FormatChartStandard

      With ActiveChart
         strTitle1 = ActiveSheet.PivotTables(1).DataFields(1).LabelRange.Cells(1).Value
         .Axes(xlValue, xlPrimary).HasTitle = True
         .Axes(xlValue, xlPrimary).AxisTitle.Characters.Text = strTitle1
         .Axes(xlValue).AxisTitle.Left = 5
         With .Axes(xlCategory)
            strTitle1 = rngData.Cells(1).Value
            .HasTitle = True
            .AxisTitle.Characters.Text = strTitle1
            .ReversePlotOrder = True
            .Crosses = xlMaximum
            .TickLabels.Orientation = xlHorizontal
         End With
         .HasLegend = False
         '      .Legend.Height = .Legend.Height - 1
         '      .Legend.Height = .Legend.Height + 1
         '      If rngData.Cells.Count = 1 Then .HasLegend = False
         .HasTitle = False
         On Error Resume Next
         .ChartGroups(1).GapWidth = 80
         On Error GoTo ErrorHandler
      End With
      
      Range("I23").FormulaR1C1 = "input, absolute min hours"
      Range("I24").FormulaR1C1 = "input, percent max hours"
      
      Range("I28").FormulaR1C1 = "total actual weather hours"
      Range("I29").FormulaR1C1 = "bin with most hours"
      Range("I30").FormulaR1C1 = "bin with 2nd most hours"
      Range("I31").FormulaR1C1 = "min hours needed by %"
      Range("I32").FormulaR1C1 = "min hours needed"
      Range("I33").FormulaR1C1 = "low temp bin"
      Range("I34").FormulaR1C1 = "high temp bin"
      Range("I35").FormulaR1C1 = "input temp range expansion factor"
      Range("I36").FormulaR1C1 = "=TEXT(1-R35C10,""0%"") & "" min temperature"""
      Range("I37").FormulaR1C1 = "=TEXT(1+R35C10,""0%"") & "" max temperature"""
      Range("I23:I37").HorizontalAlignment = xlRight
          
      Range("J23").FormulaR1C1 = "10"
      Range("J24").FormulaR1C1 = "2%"
      
      Range("J28").FormulaR1C1 = "=SUM(" & strWSname & "!pt1Field01,1)"
      Range("J29").FormulaR1C1 = "=LARGE(" & strWSname & "!pt1Field01,1)"
      Range("J30").FormulaR1C1 = "=LARGE(" & strWSname & "!pt1Field01,2)"
      Range("J31").FormulaR1C1 = "=R[-7]C*SUM(R[-2]C:R[-1]C)"
      Range("J32").FormulaR1C1 = "=ROUND(MAX(R[-9]C,R[-1]C),0)"
      
      '      If Range("B28").Value > Range("B27").Value Then
      '         Range("J33").FormulaR1C1 = "=INDEX(" & strWSname & "!pt1Field0Category,MinBinsToGet_nHours(R32C10,""Low""))"
      '         Range("J34").FormulaR1C1 = "=INDEX(" & strWSname & "!pt1Field0Category,COUNT(" & strWSname & "!pt1Field0Category)+1-MinBinsToGet_nHours(R32C10,""High""))"
      '      Else
      '         Range("J33").FormulaR1C1 = "=INDEX(" & strWSname & "!pt1Field0Category,COUNT(" & strWSname & "!pt1Field0Category)+1-MinBinsToGet_nHours(R32C10,""Low""))"
      '         Range("J34").FormulaR1C1 = "=INDEX(" & strWSname & "!pt1Field0Category,MinBinsToGet_nHours(R32C10,""High""))"
      '      End If
      '  Moved the above check for sort order to worksheet, so that if PivotField is sorted, calcs will stay correct.
      Range("J33").FormulaR1C1 = "=IF(R[-5]C[-8]>R[-6]C[-8],INDEX(" & strWSname & "!pt1Field0Category,2+MinBinsToGet_nHours(R32C10,""Low""," & strWSname & "!pt1Field0Category," & strWSname & "!pt1Field01))," & Chr(10) & "INDEX(" & strWSname & "!pt1Field0Category,COUNT(" & strWSname & "!pt1Field0Category)-1-MinBinsToGet_nHours(R32C10,""Low""," & strWSname & "!pt1Field0Category," & strWSname & "!pt1Field01)))"
      Range("J34").FormulaR1C1 = "=IF(R[-6]C[-8]<R[-7]C[-8],INDEX(" & strWSname & "!pt1Field0Category,2+MinBinsToGet_nHours(R32C10,""High""," & strWSname & "!pt1Field0Category," & strWSname & "!pt1Field01))," & Chr(10) & "INDEX(" & strWSname & "!pt1Field0Category,COUNT(" & strWSname & "!pt1Field0Category)-1-MinBinsToGet_nHours(R32C10,""High""," & strWSname & "!pt1Field0Category," & strWSname & "!pt1Field01)))"
      '     Had the formulas saved as values, but then they don't update if the PivotTable is changed.
      '     Need to find a way to have the UDF for MinBinsToGet_nHours not change when Post is done after Base, or vice versa.  For some reason the values change.
      '      Range("J33").FormulaR1C1 = Range("J33").Value
      '      Range("J34").FormulaR1C1 = Range("J34").Value
      
      Range("J35").FormulaR1C1 = "10%"
      Range("J36").FormulaR1C1 = "=MAX(R[-3]C-(R35C10*(R34C10-R33C10)),MIN('" & strWSnameTMY & "'!" & strTMYhourlyRng & "))"
      Range("J37").FormulaR1C1 = "=MIN(R[-3]C+(R35C10*(R34C10-R33C10)),MAX('" & strWSnameTMY & "'!" & strTMYhourlyRng & "))"
      
      Range("J28:J37").NumberFormat = "0"
      Range("J35").NumberFormat = "0%"
      
      Range("M28").FormulaR1C1 = "TMY3 Minimum Temperature"
      Range("M29").FormulaR1C1 = "TMY3 Maximum Temperature"
      
      Range("M31").FormulaR1C1 = "TMY3 Temperature Coverage"
      Range("M32").FormulaR1C1 = "TMY3 Hours Within"
      Range("M33").FormulaR1C1 = "TMY3 Hours Coverage"
      Range("M34").FormulaR1C1 = "TMY3 Hours Not Covered"
      Range("M28:M34").HorizontalAlignment = xlRight
      
      Range("N28").FormulaR1C1 = "=MIN('" & strWSnameTMY & "'!" & strTMYhourlyRng & ")"
      Range("N29").FormulaR1C1 = "=MAX('" & strWSnameTMY & "'!" & strTMYhourlyRng & ")"
      
      Range("N31").FormulaR1C1 = "=(R[+6]C[-4] - R[+5]C[-4]) / (R[-2]C - R[-3]C)"
      Range("N32").FormulaR1C1 = "=COUNTIFS('" & strWSnameTMY & "'!" & strTMYhourlyRng & ","">="" & R36C10,'" & strWSnameTMY & "'!" & strTMYhourlyRng & ",""<="" & R37C10)"
      Range("N33").FormulaR1C1 = "=R[-1]C/COUNT('" & strWSnameTMY & "'!" & strTMYhourlyRng & ")"
      Range("N34").FormulaR1C1 = "=COUNT('" & strWSnameTMY & "'!" & strTMYhourlyRng & ")-R[-2]C"
      
      Range("N28:N37").NumberFormat = "0"
      Range("N31").NumberFormat = "0.0%"
      Range("N33").NumberFormat = "0.0%"
      
      
   End If 'Not rngTemps Is Nothing

   'Start of end of CheckWthrCoverage
ProcExit:
   On Error Resume Next
   Application.Calculate
   Set cel = Nothing
   Set rngHeaders = Nothing
   Set rngData = Nothing
   Set rngHours = Nothing
   Set rng1degBin = Nothing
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
End Sub    'CheckWthrCoverage


