Attribute VB_Name = "modrMandVsavings"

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

Function Savings(Optional strAutomate As Variant = "Manual") As Boolean
   'gh October 2015 added error handling and suspend
   ' Changed Sub/Function August 2016 to allow estimation of uncertainty using the full baseline model
   ' rather than the individual pieces (e.g. change point segments or daytypes)
   On Error GoTo ErrorHandler
   Const csProc As String = "Savings"
    
   Dim rngPT As Range
   Dim cel As Range
   Dim strPTfirstCell As String
   Dim PageFld As PivotField
   Dim chtObj As ChartObject
   ReDim iColFirstDataCell(iPT)
   Dim bLocalSuspend As Boolean
   Dim strWS As String
   Dim strFormula As String
   Dim strFSUfactor As String
   Dim dblMonths As Double
   Dim dblA As Double
   Dim dblB As Double
   Dim dblC As Double
   Dim intnPoints As Integer
   Dim WS As Worksheet
   Dim wsName As Name
   Dim dblColWidth As Double
   Dim rngFirst As Range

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
    
   '  *** 2016-08-06 Changes to Create "BaseSumry..." worksheet "SavingsBy..." worksheet
   '  I kept getting Automation Error object invoked has disconnected.
   '  The error seemed to be caused by names that changed from worksheet to workbook level when a worksheet was deleted.
   '  So worksheet names are deleted prior to deleting the worksheet.
   ' *** 2018-02-21 Names can also be corrupted when a worksheet is deleted and the names change from worksheet to workbook level.
   
   If NameExists("strFuel") Then gsFuel = Evaluate(ActiveWorkbook.Names("strFuel").Value)
   If NameExists("gsFuel") Then gsFuel = Evaluate(ActiveWorkbook.Names("gsFuel").Value)

   If SheetExists("SavingsBy" & strMV_DaytypeOrOccupancy & gsFuel) = True Then
      For Each wsName In Worksheets("SavingsBy" & strMV_DaytypeOrOccupancy & gsFuel).Names
         wsName.Delete
      Next wsName
      Worksheets("SavingsBy" & strMV_DaytypeOrOccupancy & gsFuel).Delete
   End If
    
    If Not SheetExists("BaseSumry" & strMV_DaytypeOrOccupancy & gsFuel) Then
       Call BaseSumry
       bLocalSuspend = Not gbSuspended
       If Not gbSuspended Then Call SuspendStart
    End If
   '   DoEvents 'just a stab in the dark
   Worksheets("BaseSumry" & strMV_DaytypeOrOccupancy & gsFuel).Activate
   '  *** 2016-08-06 Changes to Create "BaseSumry..." worksheet "SavingsBy..." worksheet
    
   If NameExists("strNrmlzBillingData") Then
      strNrmlzBillingData = Evaluate(ActiveWorkbook.Names("strNrmlzBillingData").Value)
   Else
      strNrmlzBillingData = "No"
   End If
   
   iPT = 1
   nPivots = 1
   
   Set WS = Worksheets("BaseSumry" & strMV_DaytypeOrOccupancy & gsFuel)
   Application.Calculation = xlCalculationManual
   For Each wsName In WS.Names
      If Right(wsName, 4) = "Low1" Then
         wsName.Delete
      ElseIf Right(wsName, 4) = "Mid1" Then
         wsName.Delete
      ElseIf Right(wsName, 5) = "High1" Then
         wsName.Delete
      End If
   Next wsName
      
   Application.Calculate
   '***no msg triggered here. Hmm maybe sometime this is on and other it's not.
   Application.DisplayAlerts = False   'gh 11/19/15
   WS.Copy After:=WS
   Range("W20").CurrentRegion.Clear
   Range("R39").CurrentRegion.Clear
   Application.DisplayAlerts = True   'gh 11/19/15
   
   ActiveSheet.Name = "SavingsBy" & strMV_DaytypeOrOccupancy & gsFuel
   Call FilterDates(3, strAutomate)
   ActiveSheet.PivotTables(1).PivotFields("DateRng").CurrentPage = "Post Period"
   
   iPT = 1
   Call PrepRegressRanges
   Set rngFirstDataCell(iPT) = Evaluate(ActiveSheet.Names("pt" & iPT & "FirstDataCell").RefersTo)
   
   With rngModeledData(1)
      Range(.Cells(.Cells.Count + 1, 1), .Cells(1, 1).End(xlDown)).Clear
      .Formula = .Cells(1, 1).Formula
      .Offset(1, 0).Resize(.Rows.Count - 1, 1).Formula = .Offset(1, 0).Resize(.Rows.Count - 1, 1).Value
   End With
   With rngResids(1)
      .Cells(0, 1).Value = "Raw Savings"
      Range(.Cells(.Cells.Count + 1, 1), .Cells(1, 1).End(xlDown)).Clear
      .FormulaR1C1 = "=RC[-1]-RC[-2]"
      .Offset(1, 0).Resize(.Rows.Count - 1, 1).Formula = .Offset(1, 0).Resize(.Rows.Count - 1, 1).Value
   End With
   
   If strMV_DaytypeOrOccupancy = "Occ" Then
        Call SavingsTrendAdj
        With rngModelAdj(1)
           Range(.Cells(.Cells.Count + 1, 1), .Cells(1, 1).End(xlDown)).Clear
           .Formula = .Cells(1, 1).Formula
           .Offset(1, 0).Resize(.Rows.Count - 1, 1).Formula = .Offset(1, 0).Resize(.Rows.Count - 1, 1).Value
        End With
        With rngResidsAdj(1)
           .Cells(0, 1).Value = "Savings"
           Range(.Cells(.Cells.Count + 1, 1), .Cells(1, 1).End(xlDown)).Clear
           .FormulaR1C1 = "=RC[-1]-RC[-8]"
           .Offset(1, 0).Resize(.Rows.Count - 1, 1).Formula = .Offset(1, 0).Resize(.Rows.Count - 1, 1).Value
        End With
   End If
   
   With rngResidsNorm(1)
      Range(.Cells(.Cells.Count + 1, 1), .Cells(1, 1).End(xlDown)).Clear
   End With
   With rngResidsStd(1)
      Range(.Cells(.Cells.Count + 1, 1), .Cells(1, 1).End(xlDown)).Clear
   End With
   
   For Each chtObj In ActiveSheet.ChartObjects
      chtObj.Delete
   Next chtObj
   
   '   Call PrepRegressRanges 'Sets VBA names for cells and ranges  '*** moved to above Set rngFirstDataCell(iPT) because it hadn't been ReDim'd.
   Set rngFirstRegressEqn(iPT) = rngFirstDataCell(iPT).Offset(-36, -1)
   Range("B3:C7").Clear
   Range("B10:C15").Clear
   Range("B18:C20").Clear
   Range("B22:C27").Clear
   
   Range("B8").Value = "Fractional Savings Uncertainty"
   Range("C29").FormulaR1C1 = "=nPoints1"
   Range("C30").FormulaR1C1 = "=xAvg1"
   Range("B33").Font.Bold = True
   
   strWS = "BaseSumry" & strMV_DaytypeOrOccupancy & gsFuel
   intnPoints = Evaluate(ActiveSheet.Names("nPoints1").Value)
   dblMonths = intnPoints / (365 / (Range("B41").Value - Range("B40").Value) / 12)
   dblA = -0.00024
   dblB = 0.03535
   dblC = 1.00286
   If strNrmlzBillingData = "NrmlzBillingData" Then
      dblMonths = Evaluate(ActiveSheet.Names("nPoints" & iPT).Value)
      dblA = -0.00022
      dblB = 0.03306
      dblC = 0.94054
   End If
   strFSUfactor = "(" & dblA & "*" & dblMonths & "^2 + " & dblB & "*" & dblMonths & " + " & dblC & ")"
   Range("C8").FormulaR1C1 = "=BaseSumry" & strMV_DaytypeOrOccupancy & gsFuel & "!tStat" & iPT & "/ABS(R[+1]C[+2]/R[-1]C[+2]) * " & strFSUfactor & " * " & strWS & "!CVRMSE" & iPT & "*(nPoints" & iPT & "/BaseSumry" & strMV_DaytypeOrOccupancy & gsFuel & "!nprime" & iPT & "*(1+2/BaseSumry" & strMV_DaytypeOrOccupancy & gsFuel & "!nprime" & iPT & ")*1/nNewAll" & iPT & ")^0.5"  'Fractional Savings Uncertainty
   rngFirstRegressEqn(iPT).Offset(5, 1).FormulaR1C1 = "="" assuming "" & TEXT(nNewAll" & iPT & ",""0"") & "" post points"""

   iPT = 1
   ActiveSheet.Names.Add "mPoints" & iPT, RefersTo:=Evaluate(ActiveWorkbook.Names("mPoints").Value)
   '   Set rngFirstDataCell(iPT) = Evaluate(ActiveSheet.Names("pt" & iPT & "FirstDataCell").RefersTo)
   '   Set rngFirstRegressEqn(iPT) = rngFirstDataCell(iPT).Offset(-36, 0)
   
   Call StdErrorCalcsAll("Base")
   strFormula = "=TEXT(RC[2]/R[-2]C[2],""0.0%"") & "" � "" & TEXT(ABS(R[-1]C*RC[2]/R[-2]C[2]),""0.0%"")"
   rngFirstRegressEqn(iPT).Offset(6, 0).FormulaR1C1 = strFormula
   strFormula = "=TEXT(RC[+1],""#,##0"") & "" � "" & TEXT(ABS(R[-1]C[-1]*RC[+1]),""#,##0"")"
   rngFirstRegressEqn(iPT).Offset(6, 1).FormulaR1C1 = strFormula
   
   Application.Calculation = xlCalculationAutomatic '***************************  Can move this down later
   
   Set rngFirst = Range("E7")
   ActiveSheet.Columns("A:D").EntireColumn.AutoFit
   dblColWidth = 2.5 + Len(Round(rngFirst, 0))
   If 2.5 + Len(Round(rngFirst.Offset(1, 0), 0)) > dblColWidth Then dblColWidth = 2.5 + Len(Round(rngFirst.Offset(1, 0), 0))
   If Len(rngFirst.Offset(4, 0)) > dblColWidth Then dblColWidth = Len(rngFirst.Offset(4, 0))
   If Len(rngFirst.Offset(7, 0)) > dblColWidth Then dblColWidth = Len(rngFirst.Offset(7, 0))
   ActiveSheet.Columns("E").ColumnWidth = dblColWidth
   rngFirst.Offset(4, 0).HorizontalAlignment = xlRight
   rngFirst.Offset(7, 0).HorizontalAlignment = xlRight
   
   '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
   '   If strNrmlzBillingData <> "No" Then
   Call Savings2
   '   End If
   '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
   With rngResids(1).Offset(0, 4)
      .Formula = .Cells(1, 1).Formula
      .Offset(1, 0).Resize(.Rows.Count - 1, 1).Formula = .Offset(1, 0).Resize(.Rows.Count - 1, 1).Value
   End With
   With rngResids(1).Offset(0, 9)
      .Formula = .Cells(1, 1).Formula
      .Offset(1, 0).Resize(.Rows.Count - 1, 1).Formula = .Offset(1, 0).Resize(.Rows.Count - 1, 1).Value
   End With
   
If boolEVOmodelsOnly <> True Then
   Call FormatStdResiduals(rngResidsStd(iPT), -1)
 
   '   Call SavingsHistoryCharts
   Call ModelsTimeChartFromPT(1, "Savings")
   Range("A1").Select
End If
    
   Call CopyModelResults
   Call TabColorsMandV
                
   Savings = True
   
ProcExit:
   On Error Resume Next
   Call MVrngCleanup
   Set PageFld = Nothing
   Set rngPT = Nothing
   Set cel = Nothing
   Set WS = Nothing
   Set wsName = Nothing

   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   Exit Function

ErrorHandler:
   'add more robust error messaging later
   If err.Number = 1004 Then
      MsgBox "There was a problem in Sub Savings. Please try setting up the post period models again.", vbOKOnly + vbInformation, "Improper calling of feature"
   Else
      Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
      'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
   End If
   Resume ProcExit
   Resume
End Function 'Savings

Function SavingsMonthly(Optional strAutomate As Variant = "Manual") As Boolean
'  Called from UI and from SEMMonthly
    If NameExists("strNrmlzBillingData") Then
        strNrmlzBillingData = Evaluate(ActiveWorkbook.Names("strNrmlzBillingData").Value)
    Else
        strNrmlzBillingData = "NrmlzBillingData"
    End If
    If Not Savings Then
        GoTo ProcExit
    End If
    
    SavingsMonthly = True
    
ProcExit:
    Exit Function
End Function 'SavingsMonthly_

Sub Savings2()  '(Optional strAutomate As Variant="Manual")
   rngFirstDataCell(1).Offset(0, 7).Value = "SavingsNorm"
'   rngFirstDataCell(1).Offset(0, 10).Value = gsFuel & " Adj. Baseline"
   rngFirstDataCell(1).Offset(0, 12).Value = "Std Savings"
   If strNrmlzBillingData <> "No" Then
      rngFirstDataCell(1).Offset(0, 3).Value = "Savings per Day"
      rngFirstDataCell(1).Offset(0, 11).Value = "Savings"
      Range(rngFirstDataCell(1).Offset(1, 11), rngFirstDataCell(1).Offset(0, 11).End(xlDown)).FormulaR1C1 = "=RC[-1]-RC[-2]"
   End If
End Sub 'Savings2

Sub StdErrorLabels(Optional strAutomate As Variant = "Manual")
    Dim WSperiod As Worksheet
    
    Set WSperiod = Worksheets(strWSperiod)
    With WSperiod
        rngFirstRegressEqn(iPT).Offset(26, -1).FormulaR1C1 = "Count of Comparison xValues"
        rngFirstRegressEqn(iPT).Offset(27, -1).FormulaR1C1 = "Average of Comparison xValues"
        rngFirstRegressEqn(iPT).Offset(28, -1).FormulaR1C1 = "Total adj. Std. Error of Model Estimates"
        rngFirstRegressEqn(iPT).Offset(29, -1).FormulaR1C1 = "Total Std. Error of Noise of Predictions"
        rngFirstRegressEqn(iPT).Offset(30, -1).FormulaR1C1 = "Total Std. Error of Predictions"
    End With
    With WSperiod
        Range(rngFirstRegressEqn(iPT).Offset(26, 0), rngFirstRegressEqn(iPT).Offset(26, 0)).NumberFormat = "#,##0"
        Range(rngFirstRegressEqn(iPT).Offset(27, 0), rngFirstRegressEqn(iPT).Offset(30, 0)).NumberFormat = "#,##0.0"
    End With

    Exit Sub
1000:
    On Error GoTo 0
End Sub 'StdErrorLabels

Sub StdErrorCalcsLow()
    Dim strFormula As String
    Dim strFormulaPt2 As String
    Dim WSperiod As Worksheet
    
    Set WSperiod = Worksheets(strWSperiod)
    
    With WSperiod
        rngFirstRegressEqn(iPT).Offset(1, 1).FormulaArray = "=SUMSQ(IF(xVals" & iPT & "<TempLow" & iPT & ",Residuals" & iPT & ",""""))"
        rngFirstRegressEqn(iPT).Offset(2, 1).FormulaR1C1 = "=SQRT(R[-1]C/(nLow" & iPT & "- 2))"
        If rngFirstRegressEqn(iPT).Offset(18, 1).Value < 3 Then rngFirstRegressEqn(iPT).Offset(2, 1).FormulaR1C1 = "=RC[2]"
    End With
End Sub 'StdErrorCalcsLow

Sub StdErrorCalcsMid()
    Dim strFormula As String
    Dim strFormulaPt2 As String
    Dim WSperiod As Worksheet
    
    Set WSperiod = Worksheets(strWSperiod)
    
    With WSperiod
        rngFirstRegressEqn(iPT).Offset(1, 2).FormulaArray = "=SUMSQ(IF((xVals" & iPT & ">=TempLow" & iPT & ")*(xVals" & iPT & "<TempHigh" & iPT & "),Residuals" & iPT & ",""""))"
        rngFirstRegressEqn(iPT).Offset(2, 2).FormulaR1C1 = "=SQRT(R[-1]C/(nMid" & iPT & "- 2))"
    End With
End Sub 'StdErrorCalcsMid

Sub StdErrorCalcsHigh()
    Dim strFormula As String
    Dim strFormulaPt2 As String
    Dim WSperiod As Worksheet
    
    Set WSperiod = Worksheets(strWSperiod)
    
    With WSperiod
        rngFirstRegressEqn(iPT).Offset(1, 3).FormulaArray = "=SUMSQ(IF(xVals" & iPT & ">=TempHigh" & iPT & ",Residuals" & iPT & ",""""))"
        rngFirstRegressEqn(iPT).Offset(2, 3).FormulaR1C1 = "=SQRT(R[-1]C/(nHigh" & iPT & "- 2))"
        If rngFirstRegressEqn(iPT).Offset(18, 3).Value < 3 Then rngFirstRegressEqn(iPT).Offset(2, 3).FormulaR1C1 = "=RC[-2]"
    End With
End Sub 'StdErrorCalcsHigh

Sub StdErrorCalcsAll(strBasePost As String)
   Dim strFormula As String
   Dim strSavingsName As String
   Dim strComment As String
   Dim WSperiod As Worksheet
    
   Dim rngFirstRegEqn As Range
   
   Set WSperiod = ActiveSheet
   '   Set rngFirstRegEqn = Range("A1").Offset(rngFirstRegressEqn(1).Row - 1, rngFirstRegressEqn(1).Column - 1)
   Set rngFirstRegEqn = rngFirstRegressEqn(1)
    
   With WSperiod
      If Left(.Name, 7) = "Savings" Or Left(.Name, 9) = "PostSumry" Or Left(.Name, 9) = "NrmlzBase" Or Left(.Name, 9) = "NrmlzPost" Then
         rngFirstRegEqn.Offset(26, 0).FormulaR1C1 = "=nPoints1"   'Count of Comparison xValues
      Else
         If NameExists("mPoints") Then
            rngFirstRegEqn.Offset(26, 0).Formula = "=mPoints"
         Else
            rngFirstRegEqn.Offset(26, 0).FormulaR1C1 = "=nPoints1"   'Count of Comparison xValues
         End If
      End If
      
      rngFirstRegEqn.Offset(27, 0).FormulaArray = "=IF(R[-1]C=3,R[-13]C,AVERAGE(xVals1))"   'Average of Comparison xValues
    
      strFormula = "="
      If strNrmlzBillingData = "NrmlzBillingData" Then strFormula = strFormula & "365/12" & Chr(10) & "*"
      strFormula = strFormula & strBasePost & "Sumry" & strMV_DaytypeOrOccupancy & gsFuel & "!RMSEAll" & iPT & " * (nNewAll" & iPT & ")/SQRT(" & strBasePost & "Sumry" & strMV_DaytypeOrOccupancy & gsFuel & "!nPoints" & iPT & ")" & Chr(10)
      strFormula = strFormula & "          *SQRT(1+(" & strBasePost & "Sumry" & strMV_DaytypeOrOccupancy & gsFuel & "!xAvg" & iPT & "-xNewAvgAll" & iPT & ")^2" & Chr(10)
      strFormula = strFormula & "          /VARP(" & strBasePost & "Sumry" & strMV_DaytypeOrOccupancy & gsFuel & "!xVals" & iPT & "))"
      rngFirstRegEqn.Offset(28, 0).FormulaR1C1 = strFormula   'Total adj. Std. Error of Model Estimates
      '*** The above equation only gives uncertainty in the mean savings, not full savings (prediction) uncertainty.
      '*** The next part, added 8/17/2016, adds the prediction uncertainty.
      strFormula = "="
      If strNrmlzBillingData = "NrmlzBillingData" Then strFormula = strFormula & "365/12" & Chr(10) & "*"
      '      strFormula = strFormula & strBasePost & "Sumry" & strMV_DaytypeOrOccupancy & gsFuel & "!RMSEAll" & iPT & " * SQRT(nNewAll" & iPT & ")"
      strFormula = strFormula & strBasePost & "Sumry" & strMV_DaytypeOrOccupancy & gsFuel & "!RMSEAll" & iPT
      strFormula = strFormula & " * SQRT(nNewAll" & iPT & " * " & strBasePost & "Sumry" & strMV_DaytypeOrOccupancy & gsFuel & "!nPoints" & iPT & "/" & strBasePost & "Sumry" & strMV_DaytypeOrOccupancy & gsFuel & "!nPrime" & iPT & ")"
      rngFirstRegEqn.Offset(29, 0).FormulaR1C1 = strFormula   'Total Std. Error of Noise of Predictions
      rngFirstRegEqn.Offset(30, 0).FormulaR1C1 = "=SQRT(R[-2]C^2+R[-1]C^2)"
      '*** End of 8/17/2016 addition
        
      strFormula = "=TEXT(Fsave*R[-2]C[1],""#,##0"") & "" � "" & TEXT(R[-1]C[-1]*Fsave*R[-2]C[1]*nNewAll1/BaseSumry" & strMV_DaytypeOrOccupancy & gsFuel & "!nPoints1,""#,##0"")"
      If NameExists("BaseSumry" & strMV_DaytypeOrOccupancy & gsFuel & "!nPoints1") Then
         rngFirstRegEqn.Offset(6, 1).FormulaR1C1 = strFormula   'Savings Range from FSU in numbers, not percentages
      End If
      
      'Formula for overall uncertainty including the t-statistic
      strFormula = strBasePost & "Sumry" & strMV_DaytypeOrOccupancy & gsFuel & "!tstat1 * SEpTotal1"
      '      strFormula = "tstat1 * SEpTotal1"
      If rngModeledData(1).Cells(0, -3).Value = "Date" And strUseOrRate = "Rate" And strNrmlzBillingData <> "NrmlzBillingData" Then strFormula = "24*" & strFormula
      strFormula = "=" & strFormula
      rngFirstRegEqn.Offset(7, 2).FormulaR1C1 = strFormula   'Adjusted Baseline � Uncertainty @ input Confidence Level
      If Left(.Name, 9) = "BaseSumry" Then rngFirstRegEqn.Offset(7, 3).FormulaR1C1 = "=""Adjusted Baseline 켝ncertainty @ "" & TEXT(ConfLvl,""0%"") & "" Confidence Level"""
      If Left(.Name, 9) = "PostSumry" Then rngFirstRegEqn.Offset(7, 3).FormulaR1C1 = "=""Adjusted Post 켝ncertainty @ "" & TEXT(ConfLvl,""0%"") & "" Confidence Level"""
        
      strComment = "This Standard Error is of the Model applied to the Post or typical data." & Chr(10)
      strComment = strComment & "It is for the standard error of the adjusted total Estimate, " & Chr(10)
      strComment = strComment & "not the error in the prediction of a point."
      With rngFirstRegEqn.Offset(28, -1)
         If Not (.Comment Is Nothing) Then .Comment.Delete
         .AddComment
         .Comment.Text Text:=strComment
         .Comment.Shape.TextFrame.AutoSize = True
      End With
      strComment = "This Standard Error is of the noise (residuals) in the baseline data" & Chr(10)
      strComment = strComment & " relative to the model, applied to the Post or typical data." & Chr(10)
      With rngFirstRegEqn.Offset(29, -1)
         If Not (.Comment Is Nothing) Then .Comment.Delete
         .AddComment
         .Comment.Text Text:=strComment
         .Comment.Shape.TextFrame.AutoSize = True
      End With
   End With
End Sub 'StdErrorCalcsAll

Sub ModelSumryTable()
   Dim strComment As String
   Dim lngCmtArea As Long
   Dim intShpWidth As Integer
   Dim rngFirst As Range
   Dim strUncert As String

   '*******
   Call PrepRegressRanges 'Sets VBA names for cells and ranges
   '*******
   Set rngFirstRegressEqn(iPT) = rngFirstDataCell(iPT).Offset(-36, -1)
   Set rngFirst = rngFirstRegressEqn(1).Offset(4, 2)   'Adjusted Baseline Energy in numbers
   
   rngFirst.Offset(-3, 1).Value = "Site Weather Station"
   If NameExists("strWthrSiteActual") Then rngFirst.Offset(-3, 0).Value = Evaluate(ActiveWorkbook.Names("strWthrSiteActual").Value)
   Range(rngFirst.Offset(-3, 0), rngFirst.Offset(-2, 0)).HorizontalAlignment = xlRight
   
   If NameExists("strUseOrRate") Then strUseOrRate = Evaluate(ActiveWorkbook.Names("strUseOrRate").Value)
   
   intShpWidth = 200
   strComment = "When the calculations are on a daily basis, the actual and modeled numbers are the average values over a day.  " & Chr(10)
   strComment = strComment & "For a daily basis, the numbers have to be multiplied by 24 hours to get the total."
   strComment = strComment & "For a monthly basis, each month's average use per day has to be multiplied times the number of days."
   strComment = strComment & Chr(10) & Chr(10)
   strComment = strComment & "When hourly data is used, such as for an occupancy basis, the totals do not need to be multiplied by 24."
    
   With rngFirst
      .ClearComments
      .AddComment
      With .Comment
         .Visible = False
         .Text Text:=strComment, Start:=200
         .Shape.TextFrame.AutoSize = True
         If .Shape.Width > 250 Then
            lngCmtArea = .Shape.Width * .Shape.Height
            .Shape.Width = intShpWidth
            .Shape.Height = (lngCmtArea / intShpWidth) * 1
         End If
      End With
   End With

   If strNrmlzBillingData <> "NrmlzBillingData" Then
      If strMV_DaytypeOrOccupancy = "Occ" Then
        rngFirst.FormulaR1C1 = "=Sum(pt1field09)"   'Adjusted Baseline Energy
      Else
        rngFirst.FormulaR1C1 = "=Sum(pt1field03)"   'Adjusted Baseline Energy
      End If
      
      If rngModeledData(1).Cells(0, -3).Value = "Date" And strUseOrRate = "Rate" Then rngFirst.FormulaR1C1 = "=24*Sum(pt1field03)"  'Adjusted Baseline Energy
      rngFirst.Offset(1, 0).FormulaR1C1 = "=Sum(pt1field02)"   'Measured Energy
      If rngModeledData(1).Cells(0, -3).Value = "Date" And strUseOrRate = "Rate" Then rngFirst.Offset(1, 0).FormulaR1C1 = "=24*Sum(pt1field02)"   'Measured Energy
   Else
      rngFirst.FormulaR1C1 = "=Sum(pt1field11)"   'Adjusted Baseline Energy for monthly billing data
      rngFirst.Offset(1, 0).FormulaR1C1 = "=Sum(pt1field10)"   'Measured Energy for monthly billing data
   End If
    
   rngFirst.Offset(0, 1).Value = "Adjusted Baseline Energy"
   If Left(ActiveSheet.Name, 9) = "PostSumry" Then rngFirst.Offset(0, 1).Value = "Adjusted Post Energy"
   rngFirst.Offset(1, 1).Value = "Measured Energy"
   
   With rngFirst.Offset(2, 0)
      .FormulaR1C1 = "=R[-2]C-R[-1]C"
      .Offset(0, 1).Value = "Avoided Energy Use"
   End With
    
   With rngFirst.Offset(4, 0)
      .FormulaR1C1 = "=TEXT(R[-2]C,""#,##0"") & "" �"" & TEXT(R[-1]C,""#,##0"")"   'Avoided Energy Use and Uncertainty in numbers
      .Offset(0, 1).Value = "=""Avoided Energy Use and Uncertainty @ "" & TEXT(ConfLvl,""0%"") & "" Confidence Level"""
   End With
    
   With rngFirst.Offset(6, 0)
      .FormulaR1C1 = "=R[-3]C/R[-6]C"   '% Adjusted Baseline 켝ncertainty
      .Offset(0, 1).FormulaR1C1 = "=""Adjusted Baseline 켝ncertainty @ "" & TEXT(ConfLvl,""0%"") & "" Confidence Level"""
      If Left(ActiveSheet.Name, 9) = "PostSumry" Then .Offset(0, 1).FormulaR1C1 = "=""Adjusted Post 켝ncertainty @ "" & TEXT(ConfLvl,""0%"") & "" Confidence Level"""
   End With
    
   With rngFirst.Offset(7, 0)
      .FormulaR1C1 = "=TEXT(R[-5]C/R[-7]C,""0.0%"") & "" �"" & TEXT(R[-1]C,""0.0%"")"   '%Avoided Energy Use and Uncertainty
      .Offset(0, 1).Value = "=""Avoided Energy Use and Uncertainty @ "" & TEXT(ConfLvl,""0%"") & "" Confidence Level"""
   End With
    
   Range(rngFirst, rngFirst.Offset(3, 0)).NumberFormat = "#,##0"
   rngFirst.Offset(6, 0).NumberFormat = "0.0%"
    
   With Range(rngFirst.Offset(-3, 1), rngFirst.Offset(7, 1))
      .HorizontalAlignment = xlLeft
      .IndentLevel = 1
   End With
   Range(rngFirst.Offset(-3, 0), rngFirst.Offset(7, 1)).Font.Bold = True
    
   Call UncertaintyComment("C19")
    
   Set rngFirst = Nothing
End Sub 'ModelSumryTable

Sub BaselineAnnual()
   '  Called from UI
   If Not IsEcamWkb Then
      Call NotECAMworkbook
   ElseIf Not HasModel("BaseBy") Then Call NoModelCreated
   Else
      strMV_DaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
      If NameExists("strFuel") Then gsFuel = Evaluate(ActiveWorkbook.Names("strFuel").Value)
      If NameExists("gsFuel") Then gsFuel = Evaluate(ActiveWorkbook.Names("gsFuel").Value)
      If Not SheetExists("BaseSumry" & strMV_DaytypeOrOccupancy & gsFuel) Then
         Call BaseSumry
      End If
      Call NormalizeAnnual("Base")
      Call TabColorsMandV
   End If
End Sub

Sub PostAnnual()
'  Called from UI
   If Not IsEcamWkb Then
      Call NotECAMworkbook
   ElseIf Not HasModel("PostBy") Then Call NoModelCreated
   Else
      strMV_DaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
      If NameExists("strFuel") Then gsFuel = Evaluate(ActiveWorkbook.Names("strFuel").Value)
      If NameExists("gsFuel") Then gsFuel = Evaluate(ActiveWorkbook.Names("gsFuel").Value)
      If Not SheetExists("PostSumry" & strMV_DaytypeOrOccupancy & gsFuel) Then
         Call PostSumry
      End If
      Call NormalizeAnnual("Post")
      Call TabColorsMandV
   End If
End Sub

Sub BaselineAnnualMonthly()
   '  Called from UI
   If Not IsEcamWkb Then
      Call NotECAMworkbook
   ElseIf Not HasModel("BaseBy") Then Call NoModelCreated
   Else
      strMV_DaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
      If NameExists("strFuel") Then gsFuel = Evaluate(ActiveWorkbook.Names("strFuel").Value)
      If NameExists("gsFuel") Then gsFuel = Evaluate(ActiveWorkbook.Names("gsFuel").Value)
      If Not SheetExists("BaseSumry" & strMV_DaytypeOrOccupancy & gsFuel) Then
         Call BaseSumry
      End If
      Call NormalizeAnnual("BaseMonthly")
      Call TabColorsMandV
      
      Range("B40:B51").NumberFormat = "[$-409]mmm;@"
      Call SummarizeAnnualMonthly("BaseMonthly")
   End If
End Sub

Sub PostAnnualMonthly()
'  Called from UI
   If Not IsEcamWkb Then
      Call NotECAMworkbook
   ElseIf Not HasModel("PostBy") Then Call NoModelCreated
   Else
      strMV_DaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
      If NameExists("strFuel") Then gsFuel = Evaluate(ActiveWorkbook.Names("strFuel").Value)
      If NameExists("gsFuel") Then gsFuel = Evaluate(ActiveWorkbook.Names("gsFuel").Value)
      If Not SheetExists("PostSumry" & strMV_DaytypeOrOccupancy & gsFuel) Then
         Call PostSumry
      End If
      Call NormalizeAnnual("PostMonthly")
      Call TabColorsMandV
      
      Range("B40:B51").NumberFormat = "[$-409]mmm;@"
      Call SummarizeAnnualMonthly("PostMonthly")
   End If
End Sub

Sub SavingsAnnual(Optional strAutomate As Variant = "Manual")
   '  Called from UI except for also For Savings Estimation Automation
   Const csProc As String = "SavingsAnnual"
   Dim bLocalSuspend As Boolean
   If Not IsEcamWkb Then
      Call NotECAMworkbook
   ElseIf Not HasModel("BaseBy") Or Not HasModel("PostBy") Then
      Call NoModelCreated
   Else
      If Not SheetExistsPartial("NrmlzBase") Then Call BaselineAnnual
      If Not SheetExistsPartial("NrmlzPost") Then Call PostAnnual
      Call NormalizeAnnual("BasePost", strAutomate)
      Call TabColorsMandV
      Call NrmlzedLineChart
   End If
   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
End Sub

Sub SavingsAnnualMonthly(Optional strAutomate As Variant = "Manual")
   '  Called from UI
   Const csProc As String = "SavingsAnnualMonthly"
   Dim bLocalSuspend As Boolean
   If Not IsEcamWkb Then
      Call NotECAMworkbook
   ElseIf Not HasModel("BaseBy") Or Not HasModel("PostBy") Then
      Call NoModelCreated
   Else
      If Not SheetExistsPartial("NrmlzBase") Then Call BaselineAnnualMonthly
      If Not SheetExistsPartial("NrmlzPost") Then Call PostAnnualMonthly
      Call NormalizeAnnual("BasePostMonthly", strAutomate)
      bLocalSuspend = Not gbSuspended
      If Not gbSuspended Then Call SuspendStart
    
      Range("B40:B51").NumberFormat = "[$-409]mmm;@"
      Call SummarizeAnnualMonthly("BasePostMonthly")
      Call MonthlyNrmlzedLineChart
      Call TabColorsMandV
   End If
   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
End Sub

Sub NrmlzedLineChart()
   Dim strWSname As String
   Dim strSourceData As String
   Dim intRowLastDateTime As Long

'   Application.ScreenUpdating = False
   On Error GoTo 100 '''*** Sub has only been tested with Excel 2013

   strWSname = ActiveSheet.Name
   Charts.Add
   With ActiveChart
      .ChartType = xlXYScatterLinesNoMarkers
      intRowLastDateTime = Worksheets(strWSname).Range("B39").End(xlDown).Row
      strSourceData = strWSname & "!$B$39:$B$" & intRowLastDateTime & "," & strWSname & "!$D$39:$D$" & intRowLastDateTime & "," & strWSname & "!$E$39:$G$" & intRowLastDateTime & ""
      .SetSourceData source:=Range(strSourceData)
      .SeriesCollection(1).AxisGroup = 2
      .HasTitle = True
      .ChartTitle.Text = "Normalized Use and Savings"
      .ChartTitle.Characters.Font.Size = 14
      
      With .SeriesCollection(1).Format.Line
         .Visible = msoTrue
         .DashStyle = msoLineDash
      End With
      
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

      With .Axes(xlValue, xlPrimary)
         .HasTitle = True
         .AxisTitle.Characters.Text = "Average Demand"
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
      
      With .Axes(xlValue, xlSecondary)
         .HasTitle = True
         .AxisTitle.Characters.Text = "Ambient Temperature, 튔"
      End With
      
      With .Axes(xlCategory)
         .HasMajorGridlines = True
         .MajorTickMark = xlNone
         .TickLabels.Orientation = xlHorizontal
         If .TickLabels.NumberFormat <> "General" And Not .TickLabels.NumberFormat Like "0*" Then
            On Error Resume Next
            .AxisBetweenCategories = False
            On Error GoTo 0
         End If
         .MinimumScale = DateValue("1/1/2013")
         .MaximumScale = DateValue("12/31/2013")
         .TickLabels.NumberFormat = "m/dd"
         .MajorUnit = 30
         .MinorUnit = 7
         With .MajorGridlines.Border
            .ColorIndex = 8
            .Weight = xlHairline
            .LineStyle = xlContinuous
         End With
         On Error Resume Next
         .MajorGridlines.Format.Line.ForeColor.RGB = 14277081
         On Error GoTo 0
      End With
      
      With .Legend
         .AutoScaleFont = False
         .Interior.ColorIndex = 52
         .Font.Name = "Arial"
         .Font.Size = 8
         On Error Resume Next
         .Format.Fill.ForeColor.RGB = 15395562
         On Error GoTo 0
         .Position = xlBottom
      End With
   End With
   ActiveChart.Location where:=xlLocationAsObject, Name:=strWSname
   
   With ActiveChart.ChartArea
      .Height = 360
      .Width = 576
      .Top = Range("K4").Top
      .Left = Range("K4").Left
   End With
   
   Call SignifDigitsChartScales

'100      Application.ScreenUpdating = True
100:
End Sub

Sub FormatNrmlzSvgsChart()
   '    Application.ScreenUpdating = False
   With ActiveChart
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

         With .Axes(xlCategory)
            .HasMajorGridlines = True
            .MajorTickMark = xlNone
            .TickLabels.Orientation = xlHorizontal
            If .TickLabels.NumberFormat <> "General" And Not .TickLabels.NumberFormat Like "0*" Then
               On Error Resume Next
               .AxisBetweenCategories = False
               On Error GoTo 0
            End If
            .MinimumScale = DateValue("1/1/2013")
            .MaximumScale = DateValue("12/31/2013")
            .TickLabels.NumberFormat = "m/dd"
            .MajorUnit = 30
            .MinorUnit = 7
            With .MajorGridlines.Border
               .ColorIndex = 8
               .Weight = xlHairline
               .LineStyle = xlContinuous
            End With
            On Error Resume Next
            .MajorGridlines.Format.Line.ForeColor.RGB = 14277081
            On Error GoTo 0
         End With

      With .Axes(xlValue, xlPrimary)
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
              
      '      Call SignifDigitsChartScales
   End With
End Sub    'FormatNrmlzSvgsChart

Sub MonthlyNrmlzedLineChart()
    Dim strWSname As String
    Dim strSourceData As String
    
    Application.ScreenUpdating = False
    On Error GoTo 100 '''*** Sub has only been tested with Excel 2013
    
    strWSname = ActiveSheet.Name
    Charts.Add
    With ActiveChart
        .ChartType = xlLine
        strSourceData = strWSname & "!$B$39:$B$51," & strWSname & "!$D$39:$D$51," & strWSname & "!$H$39:$J$51"
        .SetSourceData source:=Range(strSourceData)
        .SeriesCollection(1).AxisGroup = 2
        .HasTitle = True
        .ChartTitle.Text = "Normalized Use and Savings"
        With .SeriesCollection(1).Format.Line
            .Visible = msoTrue
            .DashStyle = msoLineDash
        End With
        With .Axes(xlValue, xlPrimary)
            .HasTitle = True
            .AxisTitle.Characters.Text = "Monthly Energy Usage"
        End With
        With .Axes(xlValue, xlSecondary)
            .TickLabels.NumberFormat = "0"
            .HasTitle = True
            .AxisTitle.Characters.Text = "Ambient Temperature, 튔"
        End With
        .Axes(xlCategory).AxisBetweenCategories = False
        .Legend.Position = xlBottom
    End With
    ActiveChart.Location where:=xlLocationAsObject, Name:=strWSname
    Call FormatChartStandard
    ActiveChart.Axes(xlCategory).TickLabels.Orientation = xlHorizontal
    With ActiveChart.ChartArea
        .Height = 360
        .Width = 576
        .Top = Range("J4").Top
        .Left = Range("J4").Left
    End With
    ActiveChart.ChartTitle.Characters.Font.Size = 14
    
100      Application.ScreenUpdating = True
'100:
End Sub

Sub NormalizeAnnual(strPeriod As String, Optional strAutomate As Variant = "Manual")
   'Called by
      'BaselineAnnual
      'PostAnnual
      'BaselineAnnualMonthly
      'PostAnnualMonthly
      'SavingsAnnual
      'SavingsAnnualMonthly
   'Calls
      'OrderMandVsheets
      'RegressionSumryLabels
      'FormulasAllSumryData2
      'FormulasFormat
      'StdErrorLabels
      'StdErrorCalcsAll
      'RegressionSumryDataRanges

   'gh November 2015 added error handling and suspend
   
   On Error GoTo ErrorHandler
   Const csProc As String = "NormalizeAnnual"
    
   Dim WSperiod As Worksheet
   Dim iLastAnnualRow As Integer
    
   Dim strComment As String
   Dim strTMYsheet As String
   Dim strWSnrmlz As String
   Dim strBasePost As String
   Dim strPeriodShort As String
   Dim strWthrSiteTMY As String
    
   Dim rngTime As Range
   Dim rngDaytypeOrOcc As Range
   Dim rngTemp As Range
   Dim rngPost As Range
   Dim rngBase As Range
   Dim rngPeriod As Range
   Dim rngSavings As Range
   Dim rngBaseMonthly As Range
   Dim rngPostMonthly As Range
   Dim rngDaysInPeriod As Range
   Dim rngFirst As Range
   Dim rngFirstBaseRegressEqn() As Range
   Dim strFormula As String
   Dim strFormulaStart As String
   Dim bLocalSuspend As Boolean
   Dim iCol As Integer
   Dim dblColWidth As Double
   Dim bAllowNeg As Boolean
   Dim iSubModels As Integer
   Dim strHourAdj As String
   
   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart
    
   If Not IsEcamWkb Then
      Call NotECAMworkbook
      GoTo ProcExit
   End If
    
   strMV_DaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
   If NameExists("strFuel") Then gsFuel = Evaluate(ActiveWorkbook.Names("strFuel").Value)
   If NameExists("gsFuel") Then gsFuel = Evaluate(ActiveWorkbook.Names("gsFuel").Value)
   '  *** 2016-08-06 Changes to Create "BaseSumry..." worksheet "SavingsBy..." worksheet
   If Left(strPeriod, 4) = "Base" Then
      If Not SheetExists("BaseSumry" & strMV_DaytypeOrOccupancy & gsFuel) Then BaseSumry
   End If
   If Left(strPeriod, 4) = "Post" Or Right(strPeriod, 4) = "Post" Or Mid(strPeriod, 5, 4) = "Post" Then
      If Not SheetExists("PostSumry" & strMV_DaytypeOrOccupancy & gsFuel) Then PostSumry
   End If
   
   strNrmlzBillingData = "No"
   If Right(strPeriod, 7) = "Monthly" Then strNrmlzBillingData = "NrmlzBillingData"

   iLastAnnualRow = 404
   If strNrmlzBillingData = "NrmlzBillingData" Then iLastAnnualRow = 51
   If strMV_DaytypeOrOccupancy = "Occ" Then iLastAnnualRow = 8799
    
   strPeriodShort = strPeriod
   If Left(strPeriod, 8) = "BasePost" Then strPeriodShort = "All"
   strWSnrmlz = "Nrmlz" & strPeriodShort & "By" & strMV_DaytypeOrOccupancy & gsFuel
   Application.DisplayAlerts = False
   If SheetExists(strWSnrmlz) Then Worksheets(strWSnrmlz).Delete
   Application.DisplayAlerts = True
    
   Worksheets.Add
   ActiveSheet.Name = strWSnrmlz
   Call OrderMandVsheets
    
   strWSbase = "BaseBy" & strMV_DaytypeOrOccupancy & gsFuel
   strWSpost = "PostBy" & strMV_DaytypeOrOccupancy & gsFuel
   strWSperiod = strWSbase
   If strPeriod = "Post" Or strPeriod = "PostMonthly" Then strWSperiod = strWSpost
    
   Set WSperiod = Worksheets(strWSperiod)
   '    iRowMandVPT = Evaluate(ActiveWorkbook.Names("iRowMandVPT").Value)
   Set rngTime = Range("B40:B" & iLastAnnualRow)
   Set rngDaytypeOrOcc = rngTime.Offset(0, 1)
   Set rngTemp = rngTime.Offset(0, 2)
   Set rngPost = rngTime.Offset(0, 3)
   Set rngBase = rngTime.Offset(0, 4)
   Set rngSavings = rngTime.Offset(0, 5)
   If strNrmlzBillingData = "NrmlzBillingData" Then
      Set rngDaysInPeriod = rngTime.Offset(0, 5)
      Set rngPostMonthly = rngTime.Offset(0, 6)
      Set rngBaseMonthly = rngTime.Offset(0, 7)
      Set rngSavings = rngTime.Offset(0, 8)
   End If
    
   ActiveSheet.Names.Add "XVals1", RefersToR1C1:=rngTemp
   ActiveSheet.Names.Add "YVals1", RefersToR1C1:=rngBase
   If strPeriod = "Post" Or strPeriod = "PostMonthly" Then ActiveSheet.Names.Add "YVals1", RefersToR1C1:=rngPost
   ActiveSheet.Names.Add "Dtypes1", RefersToR1C1:=rngDaytypeOrOcc
    
   nPivots = WSperiod.PivotTables.Count
   ReDim strModelType(nPivots)
   ReDim rngFirstBaseRegressEqn(nPivots)
   ReDim rngFirstDataCell(nPivots)
   ReDim rngFirstRegressEqn(nPivots)
    
   strWSsavings = strWSnrmlz
   
   Worksheets(strWSnrmlz).Activate    '''''''''''''''''''''****************************************
   iPT = 1
    
   ActiveSheet.Names.Add "xVal1", RefersToR1C1:="=RC4"
   nPivots = Worksheets(strWSperiod).PivotTables.Count
   ActiveSheet.Names.Add "nPT", RefersToR1C1:="=1+(MATCH(RC3," & strWSperiod & "!R36C3:R36C2000,0)-1)/iColsPerPT"
    
   If SheetExists(strWSbase) Then ActiveSheet.Names.Add "ModelTypeBase", RefersTo:="=INDEX(" & strWSbase & "!R2C3:R2C2000,1,1+(nPT-1)*iColsPerPT)"
   If SheetExists(strWSpost) Then ActiveSheet.Names.Add "ModelTypePost", RefersTo:="=INDEX(" & strWSpost & "!R2C3:R2C2000,1,1+(nPT-1)*iColsPerPT)"

   strTMYsheet = "TMY3daily"
   rngTime.NumberFormat = "m/d/yyyy;@"
   If strNrmlzBillingData = "NrmlzBillingData" Then
      strTMYsheet = "TMY3monthly"
      rngTime.NumberFormat = "m/d/yyyy;@"
   End If
   If strMV_DaytypeOrOccupancy = "Occ" Then strTMYsheet = "TMY3hourly"
   
   rngDaytypeOrOcc.FormulaR1C1 = "=" & strTMYsheet & "!R[-33]C11"
   rngTime.FormulaR1C1 = "=" & strTMYsheet & "!R[-33]C3"
   rngTemp.FormulaR1C1 = "=" & strTMYsheet & "!R[-33]C4"
    
   Range("B39").Value = "DateTime"
   Range("C39").Value = strMV_DaytypeOrOccupancy
   Range("D39").Value = "Temp"
   If strPeriod = "BasePost" Then Range("G39").Value = "Savings"
   If strPeriod = "BasePostMonthly" Then
      Range("F39").Value = "Days in Period"
      Range("G39").Value = "Usage Post"
      Range("H39").Value = "Usage Baseline"
      Range("I39").Value = "Savings"
   End If
        
   If NameExists(gcsAllowMdlNegName) Then
      bAllowNeg = Evaluate(ActiveWorkbook.Names(gcsAllowMdlNegName).Value)
   End If
 
   If bAllowNeg Then
        strFormula = "="
   Else
        strFormula = "=MAX(0,"
   End If
   strFormula = strFormula & " IF(OR(ModelTypeBase=""2p"",ModelTypeBase=""1P Mean"")," & Chr(10)
   strFormula = strFormula & "INDIRECT(""" & strWSperiod & "!InterceptAll""&nPT)+INDIRECT(""" & strWSperiod & "!SlopeAll""&nPT)*RC4," & Chr(10)
   strFormula = strFormula & "IF(RC4<=INDIRECT(""" & strWSperiod & "!TempLow""&nPT),INDIRECT(""" & strWSperiod & "!InterceptLow""&nPT)+INDIRECT(""" & strWSperiod & "!SlopeLow""&nPT)*RC4," & Chr(10)
   strFormula = strFormula & "IF(RC4>=INDIRECT(""" & strWSperiod & "!TempHigh""&nPT),INDIRECT(""" & strWSperiod & "!InterceptHigh""&nPT)+INDIRECT(""" & strWSperiod & "!SlopeHigh""&nPT)*RC4," & Chr(10)
   strFormula = strFormula & "INDIRECT(""" & strWSperiod & "!InterceptMid""&nPT)+INDIRECT(""" & strWSperiod & "!SlopeMid""&nPT)*RC4)))"
   If Not bAllowNeg Then
        strFormula = strFormula & ")"
   End If
    
   Set rngPeriod = rngBase
   If strPeriod = "Post" Or strPeriod = "PostMonthly" Then
      Set rngPeriod = rngPost
      strFormula = Replace(strFormula, "Base", "Post")
   End If
   
'   Add hour-of-daytype adjustments for hourly models only
   If strMV_DaytypeOrOccupancy = "Occ" Then
        iSubModels = Evaluate(ActiveWorkbook.Names("iSubModels").Value)
        If strPeriod = "Base" Then
            strHourAdj = "+INDEX(Daytypes!R2C12:R25C" & 12 + iSubModels - 1 & ",HOUR(RC2),MATCH(RC3,Daytypes!R1C12:R1C" & 12 + iSubModels - 1 & "))"
        End If
        If strPeriod = "Post" Then
            strHourAdj = "+INDEX(Daytypes!R2C" & 13 + iSubModels & ":R25C" & 13 + 2 * iSubModels - 1 & ",HOUR(RC2),MATCH(RC3,Daytypes!R1C" & 13 + iSubModels & ":R1C" & 13 + 2 * iSubModels - 1 & "))"
        End If
        strFormula = strFormula & strHourAdj
   End If
   With rngPeriod
      ' Formula for baseline projection
      .FormulaR1C1 = strFormula
      .Locked = True
      .Cells(0).Value = "Baseline"
      If strPeriod = "Post" Or strPeriod = "PostMonthly" Then .Cells(0).Value = "Post"
      .NumberFormat = "#,##0"
   End With
   Application.Calculate
   rngPeriod.Offset(1, 0).Formula = rngPeriod.Offset(1, 0).Value
    
   If strPeriod = "BasePost" Or strPeriod = "BasePostMonthly" Then
      strFormula = Replace(strFormula, "Base", "Post")
      With rngPost
         ' Formula for post projection half-interval
         .FormulaR1C1 = strFormula
         .Locked = True
         .Cells(0).Value = "Post"
         .NumberFormat = "#,##0"
      End With
      Application.Calculate
      rngPost.Offset(1, 0).Formula = rngPost.Offset(1, 0).Value
        
      rngSavings.FormulaR1C1 = "=RC[-1]-RC[-2]"
   End If
    
   Range("A39:K39").Font.Bold = True
   Range("A37:B37").EntireColumn.AutoFit
   With Range("G37:H37")
      .ColumnWidth = 15
      .WrapText = True
   End With

   Set rngFirst = Range("E7")
   
   ' *** New on 2016-8-29
   iPT = 1
   Set rngFirstRegressEqn(iPT) = rngFirst.Offset(-4, -2)
   Set rngFirstDataCell(iPT) = rngFirstRegressEqn(iPT).Offset(36, 0)
   nPivots = 1
   
   ReDim rngModeledData(1 To nPivots)
   Set rngModeledData(iPT) = Range(rngFirstDataCell(iPT).Offset(1, 3), rngFirstDataCell(iPT).End(xlDown).Offset(0, 3))
   Call RegressionSumryLabels
   strBasePost = Left(strPeriod, 4)
   'FormulasAllSumryData2 correctly calculates Average Y and Average X
   Call FormulasAllSumryData2(strBasePost)
   
   Call FormulasFormat
   
   If Len(strPeriod) >= 8 And Left(strPeriod, 8) = "BasePost" Then
      Range("B3:D29").Clear
   Else
      Call StdErrorLabels
      Call StdErrorCalcsAll(strBasePost)
      Range("C29").FormulaR1C1 = "=nPoints1"
      Range("C30").FormulaR1C1 = "=xAvg1"
      Range("B33").Font.Bold = True
      
      Call RegressionSumryDataRanges
      strFormula = "=TEXT(RC[2]/R[-2]C[2],""0.0%"") & "" � "" & TEXT(R[-1]C*RC[2]/R[-2]C[2],""0.0%"")"
      rngFirstRegressEqn(iPT).Offset(6, 0).FormulaR1C1 = strFormula
      If NameExists("BaseSumry" & strMV_DaytypeOrOccupancy & gsFuel & "!nPoints1") Then
         strFormula = "=TEXT(RC[+1],""#,##0"") & "" � "" & TEXT(BaseSumry" & strMV_DaytypeOrOccupancy & gsFuel & "!R[-1]C[-1]*RC[+1]*nNewAll1/BaseSumry" & strMV_DaytypeOrOccupancy & gsFuel & "!nPoints1,""#,##0"")"
         rngFirstRegressEqn(iPT).Offset(6, 1).FormulaR1C1 = strFormula
      End If
      Range("B3:E15").Clear
      Range("B18:C20").Clear
      Range("B22:C27").Clear
   End If
   
   'Site Weather Station
   rngFirst.Offset(-3, 1).Value = "Site Weather Station"
   If NameExists("strWthrSiteActual") Then rngFirst.Offset(-3, 0).Value = Evaluate(ActiveWorkbook.Names("strWthrSiteActual").Value)
   'Long-Term Typical Weather Station
   rngFirst.Offset(-2, 1).Value = "Long-Term Typical Weather Station"
   strWthrSiteTMY = ""
   If NameExists("strWthrSiteTMY") Then
      strWthrSiteTMY = Evaluate(ActiveWorkbook.Names("strWthrSiteTMY").Value)
   Else
      If Len(strWthrSiteTMY) < 3 Then
         strWthrSiteTMY = Worksheets(strTMYsheet).Range("D4")
         If Len(strWthrSiteTMY) > 1 Then ActiveWorkbook.Names.Add Name:="strWthrSiteTMY", RefersToR1C1:=strWthrSiteTMY
      End If
   End If
   
   If NameExists("strWthrSiteTMY") Then rngFirst.Offset(-2, 0).Value = Evaluate(ActiveWorkbook.Names("strWthrSiteTMY").Value)
   Range(rngFirst.Offset(-3, 0), rngFirst.Offset(-2, 0)).HorizontalAlignment = xlRight
   
   strWSnrmlz = "NrmlzBaseBy" & strMV_DaytypeOrOccupancy & gsFuel
   If strPeriod = "BaseMonthly" Or strPeriod = "BasePostMonthly" Then strWSnrmlz = "NrmlzBaseMonthlyBy" & strMV_DaytypeOrOccupancy & gsFuel
   
   If strPeriod = "Base" Or strPeriod = "BasePost" Or strPeriod = "BaseMonthly" Or strPeriod = "BasePostMonthly" Then
      iCol = 6
      If strNrmlzBillingData = "NrmlzBillingData" Then iCol = 9
      If strMV_DaytypeOrOccupancy = "Occ" Or strPeriod = "BaseMonthly" Or strPeriod = "BasePostMonthly" Or strUseOrRate = "Cons" Then
         strFormulaStart = "="
      Else
         strFormulaStart = "=24*"
      End If
      strFormula = strFormulaStart & "SUM(R40C" & iCol & ":R8799C" & iCol & ")"
      rngFirst.Offset(0, 1).FormulaR1C1 = "Adjusted Baseline Energy"
      rngFirst.Offset(0, 0).FormulaR1C1 = strFormula
      
      strFormula = strFormulaStart & "BaseSumry" & strMV_DaytypeOrOccupancy & gsFuel & "!tstat1 * " & strWSnrmlz & "!SEpTotal1"
      rngFirst.Offset(3, 1).FormulaR1C1 = "=""Adjusted Baseline � Uncertainty @ "" & TEXT(ConfLvl,""0%"") & "" Confidence Level"""
      rngFirst.Offset(3, 0).FormulaR1C1 = strFormula
      
      rngFirst.Offset(9, 1).FormulaR1C1 = "=""Adjusted Baseline � Uncertainty @ "" & TEXT(ConfLvl,""0%"") & "" Confidence Level"""
      rngFirst.Offset(9, 0).FormulaR1C1 = "=R[-6]C/R[-9]C"
   End If
    
   strWSnrmlz = "NrmlzPostBy" & strMV_DaytypeOrOccupancy & gsFuel
   If strPeriod = "PostMonthly" Or strPeriod = "BasePostMonthly" Then strWSnrmlz = "NrmlzPostMonthlyBy" & strMV_DaytypeOrOccupancy & gsFuel
   
   If strPeriod = "Post" Or strPeriod = "BasePost" Or strPeriod = "PostMonthly" Or strPeriod = "BasePostMonthly" Then
      iCol = 5
      If strNrmlzBillingData = "NrmlzBillingData" Then iCol = 8
      If strMV_DaytypeOrOccupancy = "Occ" Or strPeriod = "PostMonthly" Or strPeriod = "BasePostMonthly" Or strUseOrRate = "Cons" Then
         strFormulaStart = "="
      Else
         strFormulaStart = "=24*"
      End If
      strFormula = strFormulaStart & "SUM(R40C" & iCol & ":R8799C" & iCol & ")"
      rngFirst.Offset(1, 1).FormulaR1C1 = "Adjusted Post Energy"
      rngFirst.Offset(1, 0).FormulaR1C1 = strFormula
      
      strFormula = strFormulaStart & "PostSumry" & strMV_DaytypeOrOccupancy & gsFuel & "!tstat1 * " & strWSnrmlz & "!SEpTotal1"
      rngFirst.Offset(4, 1).FormulaR1C1 = "=""Adjusted Post 켝ncertainty @ "" & TEXT(ConfLvl,""0%"") & "" Confidence Level"""
      rngFirst.Offset(4, 0).FormulaR1C1 = strFormula
        
      rngFirst.Offset(10, 1).FormulaR1C1 = "=""Adjusted Post 켝ncertainty @ "" & TEXT(ConfLvl,""0%"") & "" Confidence Level"""
      rngFirst.Offset(10, 0).FormulaR1C1 = "=R[-6]C/R[-9]C"
   End If
    
   If strPeriod = "BasePost" Or strPeriod = "BasePostMonthly" Then
      rngFirst.Offset(2, 0).FormulaR1C1 = "=R[-2]C-R[-1]C"
      rngFirst.Offset(2, 1).FormulaR1C1 = "Normalized Savings"
        
      rngFirst.Offset(5, 0).FormulaR1C1 = "=SQRT(SUM(R[-2]C^2,R[-1]C^2))"
      rngFirst.Offset(5, 1).FormulaR1C1 = "=""Adjusted Total 켝ncertainty @ "" & TEXT(ConfLvl,""0%"") & "" Confidence Level"""
        
      rngFirst.Offset(6, 0).FormulaR1C1 = "=TEXT(R[-4]C,""#,##0"") & "" �"" & TEXT(R[-1]C,""#,##0"")"
      rngFirst.Offset(6, 1).Value = "=""Normalized Savings and Uncertainty @ "" & TEXT(ConfLvl,""0%"") & "" Confidence Level"""
        
      rngFirst.Offset(8, 0).FormulaR1C1 = "=R[-6]C/R[-8]C"
      rngFirst.Offset(8, 1).FormulaR1C1 = "Normalized Savings, % of Baseline"
        
      rngFirst.Offset(11, 0).FormulaR1C1 = "=R[-6]C/R[-11]C"
      rngFirst.Offset(11, 1).FormulaR1C1 = "=""Adjusted Total 켝ncertainty @ "" & TEXT(ConfLvl,""0%"") & "" Confidence Level"""
        
      rngFirst.Offset(12, 0).FormulaR1C1 = "=TEXT(R[-4]C,""0.0%"") & "" �"" & TEXT(R[-1]C,""0.0%"")"
      rngFirst.Offset(12, 1).Value = "=""Normalized Savings and Uncertainty @ "" & TEXT(ConfLvl,""0%"") & "" Confidence Level"""
   End If
    
   Range(rngFirst, rngFirst.Offset(5, 0)).NumberFormat = "#,##0"
   Range(rngFirst.Offset(8, 0), rngFirst.Offset(11, 0)).NumberFormat = "0.0%"
   rngTemp.NumberFormat = "0.0"
   With Range(rngFirst.Offset(0, 1), rngFirst.Offset(12, 1))
      .HorizontalAlignment = xlLeft
      .IndentLevel = 1
   End With
   Range(rngFirst.Offset(-3, 0), rngFirst.Offset(12, 0)).Font.Bold = True
   
   dblColWidth = 2.5 + Len(Round(rngFirst, 0))
   If 2.5 + Len(Round(rngFirst.Offset(1, 0), 0)) > dblColWidth Then dblColWidth = 2.5 + Len(Round(rngFirst.Offset(1, 0), 0))
   If Len(rngFirst.Offset(6, 0)) > dblColWidth Then dblColWidth = Len(rngFirst.Offset(6, 0))
   ActiveSheet.Columns("E").ColumnWidth = dblColWidth
   rngFirst.Offset(6, 0).HorizontalAlignment = xlRight
   rngFirst.Offset(12, 0).HorizontalAlignment = xlRight
    
   Call UncertaintyComment("E19")
    
ProcExit:
   On Error Resume Next
   Set rngTime = Nothing
   Set rngDaytypeOrOcc = Nothing
   Set rngTemp = Nothing
   Set rngPost = Nothing
   Set rngBase = Nothing
   Set rngSavings = Nothing
   Set rngPeriod = Nothing
   Set rngBaseMonthly = Nothing
   Set rngPostMonthly = Nothing
   Set rngDaysInPeriod = Nothing
   'Set rngFirstBaseRegressEqn = Nothing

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
   
End Sub  'NormalizeAnnual

Sub UncertaintyComment(strRng As String)
Dim strComment As String
    strComment = "ECAM:" & Chr(10)
    strComment = strComment & "Savings uncertainty only includes the regression uncertainty." & Chr(10)
    strComment = strComment & "If the data used to fit the regression model does not cover" & Chr(10)
    strComment = strComment & "the full range of operating conditions, then the model may not" & Chr(10)
    strComment = strComment & "be accurate and uncertainty could be much higher than shown."
    
    With Range(strRng)
        .ClearComments
        .AddComment
        .Comment.Text Text:=strComment
        .Comment.Shape.TextFrame.AutoSize = True
    End With

End Sub
