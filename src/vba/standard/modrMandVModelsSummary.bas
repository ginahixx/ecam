Attribute VB_Name = "modrMandVModelsSummary"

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

Sub BaseSumry()
   Dim strPrompt As String
   Dim strTitle As String
   Dim strWSname As String
   
   
   
   If SheetExistsPartial("BaseBy") Then
      If NameExists("strNrmlzBillingData") Then
        strNrmlzBillingData = Evaluate(ActiveWorkbook.Names("strNrmlzBillingData").Value)
      Else
        strNrmlzBillingData = "No"
      End If
      
      ModelSumry ("Base")
      strWSname = ActiveSheet.Name
      Call BaselinePrecisionCheck
      If strNrmlzBillingData <> "NrmlzBillingData" And boolEVOmodelsOnly <> True Then Call SEMtracking("Base", "AutomateSEMtrack")
      Worksheets(strWSname).Activate
      Call TabColorsMandV
   Else
      strPrompt = "Baseline models don't exist." & vbCrLf & "You must create a baseline model before summarizing it."
      strTitle = "No Baseline Models Available"
      MsgBox strPrompt, vbOKOnly, strTitle
   End If
End Sub

Sub PostSumry()
   Dim strPrompt As String
   Dim strTitle As String
   Dim strWSname As String
   
   If SheetExistsPartial("PostBy") Then
      If NameExists("strNrmlzBillingData") Then
        strNrmlzBillingData = Evaluate(ActiveWorkbook.Names("strNrmlzBillingData").Value)
      Else
        strNrmlzBillingData = "No"
      End If
      
      ModelSumry ("Post")
      strWSname = ActiveSheet.Name
      Range(rngFirstRegressEqn(iPT).Offset(5, -1), rngFirstRegressEqn(iPT).Offset(6, 1)).Clear
      If strNrmlzBillingData <> "NrmlzBillingData" Then Call SEMtracking("Post", "AutomateSEMtrack")
      Worksheets(strWSname).Activate
      Call TabColorsMandV
   Else
      strPrompt = "Post models don't exist." & vbCrLf & "You must create a post model before summarizing it."
      strTitle = "No Post Models Available"
      MsgBox strPrompt, vbOKOnly, strTitle
   End If
End Sub

Function ModelSumry(strBasePost As String, Optional strAutomate As Variant = "Manual") As Boolean
   ' New Sub/Function August 2016 to allow calculation of full baseline model
   ' separate from estimating savings.
   ' This also allows estimation of uncertainty using the full baseline model
   ' rather than the individual pieces (e.g. change point segments or daytypes)
   On Error GoTo ErrorHandler
   Const csProc As String = "ModelSumry"

   Dim rngPT As Range
   Dim strPTfirstCell As String
   Dim pvtFld As PivotField
   Dim bLocalSuspend As Boolean
   Dim chtObj As ChartObject
   Dim WS As Worksheet
   Dim nLastRowData As Long
   Dim strPageFld As String
   Dim strFuel As String
   Dim iColFuel As Integer
   Dim iColDIP As Integer
   Dim iColDiff As Integer
   Dim iColOffset As Integer
   Dim dblColWidth As Double
   Dim rngFirst As Range
   Dim wsName As Name

   Dim dblTimeStart As Double
   Dim dblTimeFinish As Double
   Dim dblTimeElapse As Double
   
   dblTimeStart = Now

   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart

   If SheetExists("pt1") = True Then gbIsECAM = True
    
   If Not gbIsECAM Then
      GoTo ProcExit
   End If

   'strMV_DaytypeOrOccupancy holds either "Dtype" (or its parent) or "Occ" to define the PageField to vary in the PivotTables
   'strMV_DaytypeOrOccupancy is set by the response to UserFormDaytypeOrOccupancy
   'strMV_TimeBasis is also set by the response to UserFormDaytypeOrOccupancy
   strMV_DaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
   iRowMandVPT = Evaluate(ActiveWorkbook.Names("iRowMandVPT").Value)
   
   If NameExists("strFuel") Then gsFuel = Evaluate(ActiveWorkbook.Names("strFuel").Value)
   If NameExists("gsFuel") Then gsFuel = Evaluate(ActiveWorkbook.Names("gsFuel").Value)
    
'  *** Delete Worksheets dependent on Worksheet being added calculated herein.
   If SheetExists("NrmlzAllBy" & strMV_DaytypeOrOccupancy & gsFuel) = True Then
         For Each wsName In Worksheets("NrmlzAllBy" & strMV_DaytypeOrOccupancy & gsFuel).Names
            wsName.Delete
         Next wsName
      Worksheets("NrmlzAllBy" & strMV_DaytypeOrOccupancy & gsFuel).Delete
   End If
   If SheetExists("Nrmlz" & strBasePost & "By" & strMV_DaytypeOrOccupancy & gsFuel) = True Then
         For Each wsName In Worksheets("Nrmlz" & strBasePost & "By" & strMV_DaytypeOrOccupancy & gsFuel).Names
            wsName.Delete
         Next wsName
      Worksheets("Nrmlz" & strBasePost & "By" & strMV_DaytypeOrOccupancy & gsFuel).Delete
   End If
   If SheetExists("SavingsBy" & strMV_DaytypeOrOccupancy & gsFuel) = True Then
       If strBasePost <> "Post" Then
         For Each wsName In Worksheets("SavingsBy" & strMV_DaytypeOrOccupancy & gsFuel).Names
            wsName.Delete
         Next wsName
         Worksheets("SavingsBy" & strMV_DaytypeOrOccupancy & gsFuel).Delete
      End If
   End If
   If SheetExists(strBasePost & "Sumry" & strMV_DaytypeOrOccupancy & gsFuel) = True Then
         For Each wsName In Worksheets(strBasePost & "Sumry" & strMV_DaytypeOrOccupancy & gsFuel).Names
            wsName.Delete
         Next wsName
      Worksheets(strBasePost & "Sumry" & strMV_DaytypeOrOccupancy & gsFuel).Delete
   End If
    
   Worksheets.Add After:=Worksheets(strBasePost & "By" & strMV_DaytypeOrOccupancy & gsFuel)
   ActiveSheet.Name = strBasePost & "Sumry" & strMV_DaytypeOrOccupancy & gsFuel
   ActiveSheet.Rows("1:15").RowHeight = 15
    
   ActiveSheet.Names.Add "nParams1", RefersTo:=nParamsTotal(strBasePost)

   If NameExists("strNrmlzBillingData") Then
      strNrmlzBillingData = Evaluate(ActiveWorkbook.Names("strNrmlzBillingData").Value)
   Else
      strNrmlzBillingData = "No"
   End If
    
   nPivots = 1
   ReDim iColFirstDataCell(1 To nPivots)
   strPTfirstCell = "B" & iRowMandVPT - 3
   Set rngPT = Range(strPTfirstCell)  '.Offset(0, iColsPerPT * (iPT - 1))
    
   iPT = 1
   iColFirstDataCell(iPT) = Worksheets(strBasePost & "By" & strMV_DaytypeOrOccupancy & gsFuel).PivotTables("ptECAM" & iPT).DataLabelRange.Columns(1).Column
   ActiveSheet.Names.Add "xVal" & iPT, RefersToR1C1:="=RC" & iColFirstDataCell(iPT)
   
   Worksheets(strBasePost & "By" & strMV_DaytypeOrOccupancy & gsFuel).PivotTables("ptECAM1").TableRange2.Copy
   rngPT.PasteSpecial
   Selection.PivotTable.Name = "ptECAM" & iPT
   Range("A1").Select
   
   For Each pvtFld In ActiveSheet.PivotTables("ptECAM" & iPT).PageFields
      pvtFld.CurrentPage = "(All)"
   Next pvtFld
   
   strPageFld = ActiveSheet.PivotTables("ptECAM" & iPT).PageRange.Cells(2, 1).Value
   With ActiveSheet.PivotTables("ptECAM1").PivotFields(strPageFld)
      .Orientation = xlRowField
      .Position = 2
   End With
   For Each pvtFld In ActiveSheet.PivotTables("ptECAM1").RowFields
      pvtFld.Subtotals = Array(False, False, False, False, False, False, False, False, False, False, False, False)
   Next pvtFld

   If strNrmlzBillingData <> "No" Then
      iRowMandVPT = Evaluate(ActiveWorkbook.Names("iRowMandVPT").Value)
      Set rngPT = Range(Range("B" & iRowMandVPT + 1).Offset(0, 4), Range("B" & iRowMandVPT + 1).Offset(0, 13))
      rngPT.FormulaR1C1 = "=" & strBasePost & "By" & strMV_DaytypeOrOccupancy & gsFuel & "!RC[-1]"
      
   End If
   
   iRowsVer = 65528
   If Val(Val(Application.Version)) >= 12 Then
      If InCompatibilityMode = False Then iRowsVer = gclngXLMaxRows
   End If

   Set WS = Worksheets("Data")
   With WS
      nLastRowData = 6 + .Range(.Range("C7"), .Range("C" & iRowsVer).End(xlUp)).Rows.Count
   End With
    
   Call PT_RangeNames
   ReDim rngFirstDataCell(1 To nPivots)
   Set rngFirstDataCell(iPT) = Evaluate(ActiveSheet.Names("pt" & iPT & "FirstDataCell").RefersTo)
    
   If strNrmlzBillingData <> "No" Then
      iFuels = Evaluate(ActiveWorkbook.Names("iFuels").Value)
      strFuel = Evaluate(ActiveWorkbook.Names("strFuel").Value)
      
      With WS
         iColFuel = .Range(.Range("V6"), .Range("V6").End(xlToRight)).Find(strFuel, LookIn:=xlValues, lookat:=xlPart).Column
         iColDIP = .Range(.Range("V6"), .Range("V6").End(xlToRight)).Find("Days in Period", LookIn:=xlValues, lookat:=xlPart).Column
      End With
      
      iColDiff = iColFuel - iColDIP
      If iColDiff < 0 Then
         iColOffset = iFuels - iColDiff
      Else
         iColOffset = iColDiff - (iFuels - 1)
      End If
   
      With rngFirstDataCell(iPT)
         .Offset(0, 8).Value = "Days in Period"
         .Offset(0, 9).Value = strFuel
         .Offset(0, 10).Value = strFuel & " Calc"
         .Offset(0, 11).Value = "Residual2"
         
         .Offset(1, 8).FormulaArray = _
            "=INDEX(IF(NOT(ISBLANK(Data!R7C" & iColFuel & ":R" & nLastRowData & "C" & iColFuel & ")),Data!R7C" & iColDIP & ":R" & nLastRowData & "C" & iColDIP & ",""""),MATCH(RC2,IF(NOT(ISBLANK(Data!R7C" & iColFuel & ":R" & nLastRowData & "C" & iColFuel & ")),Data!R7C3:R" & nLastRowData & "C3,""""),0))"
         .Offset(1, 8).AutoFill destination:=Range(.Offset(1, 0), .End(xlDown)).Offset(0, 8)
            
         .Offset(1, 9).FormulaR1C1 = "=RC[-8]*RC[-1]"
         .Offset(1, 9).AutoFill destination:=Range(.Offset(1, 0), .End(xlDown)).Offset(0, 9)
        
         Range(.Offset(1, 0), .End(xlDown)).Offset(0, 10).FormulaR1C1 = "=RC[-8]*RC[-2]"
         Range(.Offset(1, 0), .End(xlDown)).Offset(0, 11).FormulaR1C1 = "=RC[-2]-RC[-1]"
         Range(.Offset(1, 9), .End(xlDown).Offset(0, 11)).NumberFormat = "#,##0"
         
         Application.Calculate
         '         Range(.Offset(2, 8), .End(xlDown).Offset(2, 9)).Formula = Range(.Offset(2, 8), .End(xlDown).Offset(2, 9)).Value
      End With
   End If
   
   With ActiveSheet
      .Names.Add "DateTimes" & iPT, RefersTo:="=pt" & iPT & "Field0Category"
      .Names.Add "xVals" & iPT, RefersTo:="=pt" & iPT & "Field01"
'      .Names.Add "Dtypes" & iPT, RefersToR1C1:="=INDEX(DateTimes" & iPT & ":xVals" & iPT & ",,2)"
      .Names.Add "yVals" & iPT, RefersTo:="=pt" & iPT & "Field02"
   End With
    
   Call SetPrePostPageField(strBasePost, ActiveSheet.Name)  'This Filters for Baseline or Post Period Data Only
   iPT = 1
   Call PrepRegressRangesSumry 'Sets VBA names for cells and ranges
   ActiveSheet.Names.Add "nPrime" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(19, 0).Address
    
   ActiveSheet.Names.Add "xVal" & iPT, RefersToR1C1:="=RC" & iColFirstDataCell(iPT)
    
   Call ModelProjection(strBasePost, strAutomate)
   
   '   Set rngFirstDataCell(iPT) = Evaluate(ActiveSheet.Names("pt" & iPT & "FirstDataCell").RefersTo)
   Set rngFirstRegressEqn(iPT) = rngFirstDataCell(iPT).Offset(-36, -1)
    
   With rngResids(1)
      ' Formula for residuals
      .FormulaR1C1 = "=RC[-2]-RC[-1]"
      .Locked = True
      .Cells(0).Value = "Residual"
      .NumberFormat = "#,##0"
   End With
   
   Call PT_RangeNames
   
''''''''''   Call SetPrePostPageField(strBasePost, ActiveSheet.Name)  'This Filters for Baseline or Post Period Data Only
   iPT = 1
   Set rngFirstDataCell(iPT) = Evaluate(ActiveSheet.Names("pt" & iPT & "FirstDataCell").RefersTo)
   Set rngFirstRegressEqn(iPT) = rngFirstDataCell(iPT).Offset(-36, -1)
   Call RegressionSumryLabels
   
   If Not NameExists("mPoints") Then
      If strNrmlzBillingData <> "NrmlzBillingData" Then
         If strMV_DaytypeOrOccupancy = "Occupancy" Or strMV_DaytypeOrOccupancy = "Occ" Then
            ActiveWorkbook.Names.Add "mPoints", RefersToR1C1:=8760
         Else
            ActiveWorkbook.Names.Add "mPoints", RefersToR1C1:=365
         End If
      Else
         ActiveWorkbook.Names.Add "mPoints", RefersToR1C1:=12
      End If 'strNrmlzBillingData <> "NrmlzBillingData"
   End If 'Not NameExists("mPoints")
   ActiveSheet.Names.Add "mPoints" & iPT, RefersTo:=Evaluate(ActiveWorkbook.Names("mPoints").Value)
   
   Call FormulasAllData1
   Call RegressionDataRanges
   
   If strMV_DaytypeOrOccupancy = "Occ" Then
      Call RegressionDataChangesSumry
   End If
    
   Call RegressionDataRanges2
   Call FormulasAllSumryData2(strBasePost)
   Call StdErrorLabels
   Range("C18:C19").Clear
   Call ModelSumryTable
   iPT = 1
   Call FormulasFormat1Column
   Call StdErrorCalcsAll(strBasePost)
   
   Set rngFirst = Range("E7")
   ActiveSheet.Columns("A:D").EntireColumn.AutoFit
'   dblColWidth = 2.5 + Len(Round(rngFirst, 0))
'   If 2.5 + Len(Round(rngFirst.Offset(1, 0), 0)) > dblColWidth Then dblColWidth = 2.5 + Len(Round(rngFirst.Offset(1, 0), 0))
'   If Len(rngFirst.Offset(4, 0)) > dblColWidth Then dblColWidth = Len(rngFirst.Offset(4, 0))
'   If Len(rngFirst.Offset(7, 0)) > dblColWidth Then dblColWidth = Len(rngFirst.Offset(7, 0))
   dblColWidth = 2.5 + Len(Round(rngFirst.Value, 0))
   If 2.5 + Len(Round(rngFirst.Offset(1, 0).Value, 0)) > dblColWidth Then dblColWidth = 2.5 + Len(Round(rngFirst.Offset(1, 0).Value, 0))
   If Len(rngFirst.Offset(4, 0).Value) > dblColWidth Then dblColWidth = Len(rngFirst.Offset(4, 0).Value)
   If Len(rngFirst.Offset(7, 0).Value) > dblColWidth Then dblColWidth = Len(rngFirst.Offset(7, 0).Value)
   
   ActiveSheet.Columns("E").ColumnWidth = dblColWidth
   rngFirst.Offset(4, 0).HorizontalAlignment = xlRight
   rngFirst.Offset(7, 0).HorizontalAlignment = xlRight
   
If boolEVOmodelsOnly <> True Then
'    Call SavingsHistoryCharts
   Call ModelsTimeChartFromPT(1, strBasePost)
   
   Range("A1").Select
   
   Call FitChart
   Call CreateResidualsCharts
   If strNrmlzBillingData <> "NrmlzBillingData" Then
      Call CorrCoeffs
   End If
   
   Range(Range("B" & iRowMandVPT + 1).Offset(0, 6), Range("B" & iRowMandVPT + 1).Offset(0, 8)).Clear
   Range("A1").Select
   
   Call CopyModelResults
End If
   ModelSumry = True
    
ProcExit:
   '   Call MVrngCleanup
   On Error Resume Next
   
   Set pvtFld = Nothing
   Set rngPT = Nothing
   Set chtObj = Nothing
   Set WS = Nothing
   Set rngFirst = Nothing
   Set wsName = Nothing
   
   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   Exit Function

ErrorHandler:
   'add more robust error messaging later
   If err.Number = 1004 Then
      MsgBox "There was a problem with the model you are trying to summarize Please try setting up the models again.", vbOKOnly + vbInformation, "Improper calling of feature"
   Else
      Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
      'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
   End If
   Resume ProcExit
   Resume
End Function 'ModelSumry

Sub CopyModelResults()
'  Calls AddNewData

   Dim strYname As String
   Dim rngY As Range
   Dim rngHeaders As Range
   Dim rng As Range
   Dim strWSsumryName As String
   Dim iRows As Long
   Dim iLastRow As Long
   Dim strDateRng As String
   Dim rngErrors As Range
   Dim rngStdResid As Range
   
   Dim dblFirstDate As Double
   Dim rngDates As Range
   Dim rngFirstDate As Range
   Dim rngLastDate As Range
   
   Dim iOffsetFirstDate As Long
   Dim dblLastDate As Double
   Dim iOffsetLastDate As Long
   Dim strFormula As String
   
   strWSsumryName = ActiveSheet.Name
   strDateRng = "Baseline"
   If Left(strWSsumryName, 4) = "Post" Then strDateRng = "Post Period"
   
   strMV_DaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
   
   With Worksheets(strWSsumryName).PivotTables("ptECAM1")
      strYname = .DataFields(2).SourceName
      iRows = .DataBodyRange.Rows.Count
      iLastRow = .DataBodyRange.Rows(1).Row + iRows - 1
   End With
   
   With Worksheets("Data")
      Set rngHeaders = .Range(.Range("C6"), .Range("C6").End(xlToRight))
      Set rngY = rngHeaders.Find(strYname, LookIn:=xlValues, lookat:=xlWhole)
      Set rng = .Range("C6").End(xlToRight).Offset(0, -3)
      
'      dblFirstDate = ActiveSheet.Range("B40").Value
''      Set rngFirstDate = .Range(.Range("C7"), .Range("C7").End(xlDown)).Find(dblFirstDate, LookIn:=xlValues)
'      iOffsetFirstDate = -1 + Application.Match(dblFirstDate, .Range(.Range("C7"), .Range("C7").End(xlDown)), 0)
'      iRows = .Range(.Range("C7"), .Range("C7").End(xlDown)).Rows.Count
'      iRows = .Range(.Range("C7").Offset(1 + iOffsetFirstDate, 0), .Range("C7").End(xlDown)).Rows.Count
      dblFirstDate = Int(ActiveSheet.Range("B40").Value)
      iOffsetFirstDate = -1 + Application.Match(dblFirstDate, .Range(.Range("I7"), .Range("I7").End(xlDown)), 0)
      
      If strNrmlzBillingData <> "NrmlzBillingData" Then
         If strMV_DaytypeOrOccupancy = "Occ" Then
            Set rngDates = .Range(.Range("U6"), .Range("U6").End(xlDown))
         Else
            Set rngDates = .Range(.Range("I6"), .Range("I6").End(xlDown))
         End If
      Else
         Set rngDates = .Range(.Range("I6"), .Range("I6").End(xlDown))
      End If
   End With

   Set rngLastDate = rngDates.Find(What:=CDate(ActiveSheet.Range("B39").End(xlDown).Value), LookIn:=xlFormulas, lookat:=xlPart, SearchDirection:=xlPrevious)
   Set rngFirstDate = rngDates.Find(What:=CDate(ActiveSheet.Range("B40").Value), LookIn:=xlFormulas, lookat:=xlPart, SearchDirection:=xlNext)
   iRows = 1 + rngLastDate.Row - rngFirstDate.Row
   iOffsetFirstDate = rngFirstDate.Row - 7
   
   Set rngStdResid = Range(rng, rng.Offset(0, -20)).Find(rngY.Value & " Std Resid", LookIn:=xlValues, lookat:=xlWhole)
   If rngStdResid Is Nothing Then
      Range(rng, rng.Offset(0, 2)).EntireColumn.Insert Shift:=xlToRight
      Set rng = rng.Offset(0, -3)
   Else
      Set rng = rngStdResid.Offset(0, -2)
   End If
   rng.Offset(0, 0).Value = rngY.Value & " Modeled"
   rng.Offset(0, 1).Value = rngY.Value & " Residual"
   rng.Offset(0, 2).Value = rngY.Value & " Std Resid"
   
   If strNrmlzBillingData <> "NrmlzBillingData" Then
      If strMV_DaytypeOrOccupancy = "Occ" Then
        strFormula = "=IF(RC20=""" & strDateRng & """,ROUND(INDEX(" & strWSsumryName & "!R40C12:R" & iLastRow & "C12,MATCH(Data!RC21," & strWSsumryName & "!R40C2:R" & iLastRow & "C2,0)),3),NA())"
        Range(rng.Offset(1 + iOffsetFirstDate, 0), rng.Offset(iRows + iOffsetFirstDate, 0)).FormulaR1C1 = strFormula
        strFormula = "=IF(RC20=""" & strDateRng & """,ROUND(INDEX(" & strWSsumryName & "!R40C13:R" & iLastRow & "C13,MATCH(Data!RC21," & strWSsumryName & "!R40C2:R" & iLastRow & "C2,0)),3),NA())"
        Range(rng.Offset(1 + iOffsetFirstDate, 1), rng.Offset(iRows + iOffsetFirstDate, 1)).FormulaR1C1 = strFormula
        strFormula = "=IF(RC20=""" & strDateRng & """,ROUND(INDEX(" & strWSsumryName & "!R40C16:R" & iLastRow & "C16,MATCH(Data!RC21," & strWSsumryName & "!R40C2:R" & iLastRow & "C2,0)),3),NA())"
        Range(rng.Offset(1 + iOffsetFirstDate, 2), rng.Offset(iRows + iOffsetFirstDate, 2)).FormulaR1C1 = strFormula
      Else
         Range(rng.Offset(1 + iOffsetFirstDate, 0), rng.Offset(iRows + 0 + iOffsetFirstDate, 0)).FormulaR1C1 = "=IF(RC20=""" & strDateRng & """,ROUND(INDEX(" & strWSsumryName & "!R40C6:R" & iLastRow & "C6,MATCH(INT(Data!RC21)," & strWSsumryName & "!R40C2:R" & iLastRow & "C2,0)),3),NA())"
         Range(rng.Offset(1 + iOffsetFirstDate, 1), rng.Offset(iRows + 0 + iOffsetFirstDate, 1)).FormulaR1C1 = "=IF(RC20=""" & strDateRng & """,ROUND(INDEX(" & strWSsumryName & "!R40C7:R" & iLastRow & "C7,MATCH(INT(Data!RC21)," & strWSsumryName & "!R40C2:R" & iLastRow & "C2,0)),3),NA())"
         Range(rng.Offset(1 + iOffsetFirstDate, 2), rng.Offset(iRows + 0 + iOffsetFirstDate, 2)).FormulaR1C1 = "=IF(RC20=""" & strDateRng & """,ROUND(INDEX(" & strWSsumryName & "!R40C16:R" & iLastRow & "C16,MATCH(INT(Data!RC21)," & strWSsumryName & "!R40C2:R" & iLastRow & "C2,0)),3),NA())"
      End If
   Else
      Range(rng.Offset(1 + iOffsetFirstDate, 0), rng.Offset(iRows + iOffsetFirstDate, 0)).FormulaR1C1 = "=ROUND(INDEX(" & strWSsumryName & "!R40C6:R" & iLastRow & "C6,MATCH(Data!RC9," & strWSsumryName & "!R40C2:R" & iLastRow & "C2,0)),3)"
      Range(rng.Offset(1 + iOffsetFirstDate, 1), rng.Offset(iRows + iOffsetFirstDate, 1)).FormulaR1C1 = "=ROUND(INDEX(" & strWSsumryName & "!R40C7:R" & iLastRow & "C7,MATCH(Data!RC9," & strWSsumryName & "!R40C2:R" & iLastRow & "C2,0)),3)"
      Range(rng.Offset(1 + iOffsetFirstDate, 2), rng.Offset(iRows + iOffsetFirstDate, 2)).FormulaR1C1 = "=ROUND(INDEX(" & strWSsumryName & "!R40C16:R" & iLastRow & "C16,MATCH(Data!RC9," & strWSsumryName & "!R40C2:R" & iLastRow & "C2,0)),3)"
   End If
   
   On Error Resume Next
   iRows = Worksheets("Data").Range(Worksheets("Data").Range("C7"), Worksheets("Data").Range("C7").End(xlDown)).Rows.Count
   On Error Resume Next
   Set rngErrors = Range(rng.Offset(1, 0), rng.Offset(iRows, 2)).SpecialCells(xlCellTypeFormulas, 16)
   On Error GoTo 0
   If Not rngErrors Is Nothing Then
      rngErrors.ClearContents
   End If
   On Error GoTo 0
   
   Range(rng.Offset(1, 0), rng.Offset(gclngXLMaxRows - rng.Row, -1).End(xlUp).Offset(0, 3)).Formula = Range(rng.Offset(1, 0), rng.Offset(gclngXLMaxRows - rng.Row, -1).End(xlUp).Offset(0, 3)).Value
   
   Application.Calculate
   Call AddNewData
   
   Worksheets(strWSsumryName).Activate
   
   Set rng = Nothing
   Set rngY = Nothing
   Set rngErrors = Nothing
End Sub 'CopyModelResults

Function nParamsTotal(strBasePost As String) As Integer
   Dim WS As Worksheet
   Dim iPTnum As Integer
'   Dim nParams1 As Integer
   Dim iPivotTables As Integer
   
   'multifuel edits here
   Set WS = Worksheets(strBasePost & "By" & strMV_DaytypeOrOccupancy & gsFuel)
   iPivotTables = WS.PivotTables.Count
   nParamsTotal = 0
   If iPivotTables > 1 Then nParamsTotal = 1

   For iPTnum = 1 To iPivotTables
      nParamsTotal = nParamsTotal + 1 * Evaluate(WS.Names("nParams" & iPTnum).Value)
   Next iPTnum
    If strMV_DaytypeOrOccupancy = "Occ" Then
      With Worksheets("Daytypes")
        nParamsTotal = nParamsTotal + Application.WorksheetFunction.Count(.Range(.Range("K1").Offset(1, 1), .Range("K1").End(xlToRight).Offset(24, 0)))
      End With
    End If
    
   Set WS = Nothing
End Function 'nParamsTotal

Public Sub AddEqns(sSrc As String)  ', lXLoc As Long, lYLoc As Long)
'Add eqn text box just beneath chart on the sheet with the passed name
On Error GoTo ErrorHandler
    Const csProc As String = "AddEqns"
    Dim WS As Worksheet
    Dim pvtTable As PivotTable
    Dim oChart As Shape
    Dim oTextShape As Shape
    Dim rType As Range
    Dim arPositions() As Integer
    Dim arStrings() As String
    Dim iSuper As Integer
    Dim iWidth As Integer
    Dim iIndex As Integer
    Dim i As Integer
    Dim sEqn As String
    Dim sModel As String
    'Dim sSign As String
    Dim sFunction As String
    Dim sTempFormat As String
    Dim sSlopeFormat As String
    Dim sInterceptFormat As String
    Dim bSuccess As Boolean

    sTempFormat = "#,##0.00"
    sSlopeFormat = "#,##0.0000"
    sInterceptFormat = "#,##0.0"
    
    Set WS = ActiveWorkbook.Sheets(sSrc)

    nPivots = WS.PivotTables.Count
    
'    'delete old eqn text boxes if there are any
    For Each oTextShape In WS.Shapes
        If InStr(oTextShape.Name, "Eqn") = 1 Then
            oTextShape.Delete
        End If
    Next oTextShape
    
    
    For nPT = 1 To nPivots
        iptName = 1 * Right(WS.PivotTables(nPT).Name, Len(WS.PivotTables(nPT).Name) - 6)
        Set pvtTable = WS.PivotTables(nPT)
    
        Set rType = pvtTable.TableRange2.Resize(1, 1).Offset(-33, 1)
        If gcbDebug Then Debug.Print "Type source: " & rType.Address
                If InStr(UCase(rType.Value), "1P") > 0 Then
            sEqn = "Y = " & Format(WS.Range("InterceptAll" & iptName), sInterceptFormat) & " "
            sModel = "1P"
        ElseIf InStr(UCase(rType.Value), "2P") > 0 Then
            sEqn = "Y = " & Format(WS.Range("InterceptAll" & iptName), sInterceptFormat) & " "
            sModel = "2P"
            If CDbl(WS.Range("SlopeAll" & iptName)) >= 0 Then
                sEqn = sEqn & "+ "
            End If
            sEqn = sEqn & Format(WS.Range("SlopeAll" & iptName), sSlopeFormat) & "X1"
        Else
            sEqn = "Y = " & Format(WS.Range("InterceptLow" & iptName), sInterceptFormat) & " "
            If InStr(rType.Value, "3P") > 0 Then
                sModel = "3P"
                If CDbl(WS.Range("SlopeLow" & iptName)) = 0 Then
                    sEqn = "Y = " & Format(WS.Range("InterceptLow" & iptName), sInterceptFormat) & " "
                    sEqn = sEqn & "+ "
                    sEqn = sEqn & Format(WS.Range("SlopeHigh" & iptName), sSlopeFormat)
                    sEqn = sEqn & " (X1 - "
                    sEqn = sEqn & Format(WS.Range("TempHigh" & iptName), sTempFormat) & ")+"
                Else
                    sEqn = "Y = " & Format(WS.Range("InterceptHigh" & iptName), sInterceptFormat) & " "
                    sEqn = sEqn & Format(WS.Range("SlopeLow" & iptName), sSlopeFormat)
                    sEqn = sEqn & " (X1 - "
                    sEqn = sEqn & Format(WS.Range("TempHigh" & iptName), sTempFormat) & ")-"
                End If
            ElseIf InStr(rType.Value, "4P") > 0 Then
                sModel = "4P"
                '=(InterceptLow1+SlopeLow1*TempLow1)+SlopeLow1*IF(X1-TempLow1<0, X1-TempLow1, 0)+SlopeHigh1*IF(X1-TempLow1>0, X1-TempLow1, 0)
                sEqn = "Y = (" & Format(WS.Range("InterceptLow" & iptName), sInterceptFormat) & " "
                If CDbl(WS.Range("SlopeLow" & iptName)) >= 0 Then
                    sEqn = sEqn & "+ "
                End If
                sEqn = sEqn & Format(WS.Range("SlopeLow" & iptName), sSlopeFormat) & "*"
                sEqn = sEqn & Format(WS.Range("TempLow" & iptName), sTempFormat) & ") "
                If CDbl(WS.Range("SlopeLow" & iptName)) >= 0 Then
                    sEqn = sEqn & "+ "
                End If
                sEqn = sEqn & Format(WS.Range("SlopeLow" & iptName), sSlopeFormat)
                sEqn = sEqn & " (X1 - "
                sEqn = sEqn & Format(WS.Range("TempLow" & iptName), sTempFormat) & ")- "
                If CDbl(WS.Range("SlopeHigh" & iptName)) >= 0 Then
                    sEqn = sEqn & "+ "
                End If
                sEqn = sEqn & Format(WS.Range("SlopeHigh" & iptName), sSlopeFormat) & " (X1 - "
                sEqn = sEqn & Format(WS.Range("TempLow" & iptName), sTempFormat) & ")+"
            ElseIf InStr(rType.Value, "5P Cool") > 0 Then
                sModel = "5P_C"
                '****This needs to be updated and the heat version added
                'calculate intercept as left point on middle curve
                sEqn = "Y = " & Format(WS.Range("InterceptLow" & iptName), sInterceptFormat) & " "
                'sEqn = sEqn & " + " & Format(WS.Range("SlopeMid" & iptName), sSlopeFormat)
                'sEqn = sEqn & " * " & Format(WS.Range("TempLow" & iptName), sTempFormat) & ") "
                'no Low section because slope is 0
                'mid section
                If CDbl(WS.Range("SlopeMid" & iptName)) >= 0 Then
                    sEqn = sEqn & "+ "
                End If
                sEqn = sEqn & Format(WS.Range("SlopeMid" & iptName), sSlopeFormat)
                sEqn = sEqn & "((X1 - " & Format(WS.Range("TempHigh" & iptName), sTempFormat) & ")- + "
                sEqn = sEqn & Format(WS.Range("TempHigh" & iptName), sTempFormat) & " - "
                sEqn = sEqn & Format(WS.Range("TempLow" & iptName), sTempFormat) & ")+ "
                'High section
                If CDbl(WS.Range("SlopeHigh" & iptName)) >= 0 Then
                    sEqn = sEqn & "+ "
                End If
                sEqn = sEqn & Format(WS.Range("SlopeHigh" & iptName), sSlopeFormat) & " (X1 - "
                sEqn = sEqn & Format(WS.Range("TempHigh" & iptName), sTempFormat) & ")+"
            ElseIf InStr(rType.Value, "5P Heat") > 0 Then
                sModel = "5P_H"
                sEqn = "Y = " & Format(WS.Range("InterceptLow" & iptName), sInterceptFormat) & " "
                'Low section
                If CDbl(WS.Range("SlopeLow" & iptName)) >= 0 Then
                    sEqn = sEqn & "+ "
                End If
                sEqn = sEqn & Format(WS.Range("SlopeLow" & iptName), sSlopeFormat)
                sEqn = sEqn & " ((X1 - "
                sEqn = sEqn & Format(WS.Range("TempLow" & iptName), sTempFormat) & ")- + "
                sEqn = sEqn & Format(WS.Range("TempLow" & iptName), sTempFormat) & ") "
                'mid section
                If CDbl(WS.Range("SlopeMid" & iptName)) >= 0 Then
                    sEqn = sEqn & "+ "
                End If
                sEqn = sEqn & Format(WS.Range("SlopeMid" & iptName), sSlopeFormat)
                sEqn = sEqn & "((X1 - " & Format(WS.Range("TempHigh" & iptName), sTempFormat) & ")- + "
                sEqn = sEqn & Format(WS.Range("TempHigh" & iptName), sTempFormat) & " - "
                sEqn = sEqn & Format(WS.Range("TempLow" & iptName), sTempFormat) & ")+ "
                'High section, Slope is zero so don't do anything
           
            ElseIf InStr(rType.Value, "5P") > 0 Then
                sModel = "5P"
                sEqn = "Y = " & Format(WS.Range("InterceptMid" & iptName), sInterceptFormat) & " "
                If CDbl(WS.Range("SlopeLow" & iptName)) >= 0 Then
                    sEqn = sEqn & "+ "
                End If
                sEqn = sEqn & Format(WS.Range("SlopeLow" & iptName), sSlopeFormat)
                sEqn = sEqn & " (X1 - "
                sEqn = sEqn & Format(WS.Range("TempLow" & iptName), sTempFormat) & ")- "
                If CDbl(WS.Range("SlopeHigh" & iptName)) >= 0 Then
                    sEqn = sEqn & "+ "
                End If
                sEqn = sEqn & Format(WS.Range("SlopeHigh" & iptName), sSlopeFormat) & " (X1 - "
                sEqn = sEqn & Format(WS.Range("TempHigh" & iptName), sTempFormat) & ")+"
            ElseIf InStr(rType.Value, "6P") > 0 Then
                '=(InterceptMid1+SlopeMid1*TempLow1)+IF(J32<TempLow1,SlopeLow1*(J32-TempLow1),IF(J32>TempHigh1,SlopeHigh1*(J32-TempHigh1),0))+IF(J32 < TempLow1,0,SlopeMid1*(MIN(J32,TempHigh1)-TempLow1))
                sModel = "6P"
                'calculate intercept as left point on middle curve
                sEqn = "Y = (" & Format(WS.Range("InterceptMid" & iptName), sInterceptFormat)
                sEqn = sEqn & " + " & Format(WS.Range("SlopeMid" & iptName), sSlopeFormat)
                sEqn = sEqn & " * " & Format(WS.Range("TempLow" & iptName), sTempFormat) & ") "
                'Low section
                If CDbl(WS.Range("SlopeLow" & iptName)) >= 0 Then
                    sEqn = sEqn & "+ "
                End If
                sEqn = sEqn & Format(WS.Range("SlopeLow" & iptName), sSlopeFormat)
                sEqn = sEqn & " (X1 - "
                sEqn = sEqn & Format(WS.Range("TempLow" & iptName), sTempFormat) & ")- "
                'mid section
                If CDbl(WS.Range("SlopeMid" & iptName)) >= 0 Then
                    sEqn = sEqn & "+ "
                End If
                sEqn = sEqn & Format(WS.Range("SlopeMid" & iptName), sSlopeFormat)
                'sEqn = sEqn & " (" & sFunction & "(X1, "
                'sEqn = sEqn & " (Min(X1, "
                sEqn = sEqn & "((X1 - " & Format(WS.Range("TempHigh" & iptName), sTempFormat) & ")- + "
                sEqn = sEqn & Format(WS.Range("TempHigh" & iptName), sTempFormat) & " - "
                'sEqn = sEqn & Format(ws.Range("TempLow" & iptName), sTempFormat) & ")" & sSign & " "
                sEqn = sEqn & Format(WS.Range("TempLow" & iptName), sTempFormat) & ")+ "
                'High section
                If CDbl(WS.Range("SlopeHigh" & iptName)) >= 0 Then
                    sEqn = sEqn & "+ "
                End If
                sEqn = sEqn & Format(WS.Range("SlopeHigh" & iptName), sSlopeFormat) & " (X1 - "
                sEqn = sEqn & Format(WS.Range("TempHigh" & iptName), sTempFormat) & ")+"
            Else
                'don't know what to do here
            End If
        End If
               
        sEqn = sModel & " Model Equation: " & sEqn
        If gcbDebug Then Debug.Print sEqn
        
        'Set oChart = ws.Shapes("Chart" & nPT)
        iWidth = 19 + (Len(sEqn) * 4.7)
        Set oTextShape = WS.Shapes.AddTextbox(msoTextOrientationHorizontal, rType.Offset(27, 4).Left, rType.Offset(27, 4).Top, iWidth, 25)
        oTextShape.Name = "Eqn" & iptName
        oTextShape.TextFrame.Characters.Text = sEqn
        'superscripts
        'arStrings = Array(")-", ")+") why isn't this working?
        ReDim arStrings(1)
        arStrings(0) = ")-"
        arStrings(1) = ")+"
        For i = LBound(arStrings) To UBound(arStrings)
            bSuccess = GetStringLocations(sEqn, arStrings(i), arPositions)
            If bSuccess Then
                For iIndex = LBound(arPositions) To UBound(arPositions)
                    oTextShape.TextFrame2.TextRange.Characters(arPositions(iIndex) + 1, 1).Font.BaselineOffset = 0.3
                Next iIndex
            End If
        Next i
        'subscripts
        'arStrings = Array("X1", "Yc", "Yh")
        ReDim arStrings(2)
        arStrings(0) = "X1"
        arStrings(1) = "Yc"
        arStrings(2) = "Yh"
        For i = LBound(arStrings) To UBound(arStrings)
            bSuccess = GetStringLocations(sEqn, arStrings(i), arPositions)
            If bSuccess Then
                For iIndex = LBound(arPositions) To UBound(arPositions)
                    oTextShape.TextFrame2.TextRange.Characters(arPositions(iIndex) + 1, 1).Font.BaselineOffset = -0.3
                Next iIndex
            End If
        Next i
                
        oTextShape.Shadow.Type = msoShadow21
        
    Next nPT

ProcExit:
    On Error Resume Next
    Set oTextShape = Nothing
    Exit Sub

ErrorHandler:
    Debug.Print "Error in " & csProc & ". " & err.Number & ":" & err.Description
    'Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
    
    Resume ProcExit
    Resume

End Sub

Sub BaselinePrecisionCheck()
   '  For Baseline Model Summary (BaseSumry) checks the estimated savings precision based on the
   '  estimated adjusted baseline uncertainty and the input expected savings percentage.
   '  If the precision is not adequate, it estimates the number of points needed to meet the required precision.
   '  The required precision is assumed equal to 1 minus the input or default Confidence Level.  (1-ConfLvl)

   Dim intSolverSolve As Integer
   Dim iPointsNeeded As Integer
   Dim strComment As String
   Dim sglPrecisionReqt As Single
   Dim sglFsave As Single
   Dim sglPrecision As Single
   Dim iNmax As Integer
   Dim strNrmlzBillingData As String
   Dim strMVdaytypeOrOccupancy As String
   
   strMVdaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
   strNrmlzBillingData = Evaluate(ActiveWorkbook.Names("strNrmlzBillingData").Value)
   
   Range("nPoints1").ClearComments
   sglFsave = Evaluate(ActiveWorkbook.Names("Fsave").RefersTo)
   sglPrecisionReqt = 1 - Evaluate(ActiveWorkbook.Names("ConfLvl").RefersTo)
   sglPrecision = Range("E13").Value / sglFsave
   
   If sglPrecision > sglPrecisionReqt Then
      If strNrmlzBillingData <> "No" Then
         rngFirstDataCell(1).Offset(0, 11).Value = "Savings"
         Range(rngFirstDataCell(1).Offset(1, 11), rngFirstDataCell(1).Offset(0, 11).End(xlDown)).FormulaR1C1 = "=RC[-1]-RC[-2]"
         iNmax = 24
      Else
         If strMVdaytypeOrOccupancy = "Dtype" Then
            iNmax = 730
         Else
            iNmax = 17520
         End If
      End If

      If Val(Val(Application.Version)) >= 14 Then
         Application.Run "SolverReset"  'Not OK with 2003 or 2007
         Application.Run "SolverOk", "$E$13", 3, 0.01, "nPoints1", 1, "GRG Nonlinear"
      Else
         Application.Run "SOLVER.Auto_open"
         Application.Run "SolverOk", "$E$13", 3, 0.01, "nPoints1"
      End If
      Application.Run "SolverAdd", "$C$21", 1, iNmax
   
      intSolverSolve = Application.Run("SolverSolve", True)
      If intSolverSolve <= 2 Then
         Application.Run "SolverFinish", 1
      Else
         Application.Run "SolverFinish", 2
      End If
   
      iPointsNeeded = Range("nPoints1").Value
      Range("nPoints1").FormulaR1C1 = "=COUNT(yVals1)"
      
      If intSolverSolve <= 1 Then
         strComment = "It was estimated that roughly " & iPointsNeeded & " points are needed to meet an avoided energy use savings precision of " & Format(sglPrecisionReqt, "0%")
         strComment = strComment & ", for the input assumed savings value of " & Format(sglFsave, "0%") & "."
      Else
         strComment = "The needed number of points to meet an avoided energy use savings precision of " & Format(sglPrecisionReqt, "0%")
         strComment = strComment & ", for the input assumed savings value of " & Format(sglFsave, "0%")
         strComment = strComment & " was greater than available in 2 years."
      End If
      With Range("nPoints1")
         .AddComment
         .Comment.Text Text:=strComment
         .Comment.Shape.Height = 85
         .Comment.Shape.Width = 115
         .Comment.Visible = False
      End With
   End If
End Sub

Sub TestCommentPrecision()
Dim strComment As String
Dim sglFsave As Single
Dim sglPrecisionReqt As Single
Dim sglPrecision As Single

   sglFsave = Evaluate(ActiveWorkbook.Names("Fsave").RefersTo)
   sglPrecisionReqt = 1 - Evaluate(ActiveWorkbook.Names("ConfLvl").RefersTo)
   sglPrecision = Worksheets("BaseSumryDtypeUsage").Range("E13").Value / sglFsave

         strComment = "The needed number of points to meet an avoided energy use savings precision of " & Format(sglPrecisionReqt, "0%")
         strComment = strComment & ", for the input assumed savings value of " & Format(sglFsave, "0%") & ","
         strComment = strComment & " could not be determined."
      With Range("A1")
         .AddComment
         .Comment.Text Text:=strComment
         .Comment.Shape.Height = 85
         .Comment.Shape.Width = 115
         .Comment.Visible = True
      End With

End Sub
