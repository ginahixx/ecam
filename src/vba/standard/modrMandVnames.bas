Attribute VB_Name = "modrMandVnames"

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


Sub PrepRegressRanges()

    ReDim rngFirstDataCell(1 To nPivots)
    ReDim rngFirstRegressEqn(1 To nPivots)
'    ReDim rngRegressCalcs(1 To nPivots)
    ReDim rngModeledData(1 To nPivots)
    ReDim rngResids(1 To nPivots)
    ReDim rngResidsNorm(1 To nPivots)
    ReDim rngResidsStd(1 To nPivots)
    ReDim rngUncertIntervals(1 To nPivots)
    ReDim rngModelMin(1 To nPivots)
    ReDim rngModelMax(1 To nPivots)
    
    ReDim celChgPtLow(1 To nPivots)
    ReDim celChgPtHigh(1 To nPivots)
    ReDim celInterceptLow(1 To nPivots)
    ReDim celInterceptHigh(1 To nPivots)
    ReDim celSlopeLow(1 To nPivots)
    ReDim celSlopeHigh(1 To nPivots)
    ReDim celMinimize(1 To nPivots)
    
    ReDim iColFirstDataCell(1 To nPivots)
    ReDim strModelType(1 To nPivots, 2)
    
    ReDim rngChtModelXVals(1 To nPivots)
    ReDim rngChtModelYVals(1 To nPivots)
    
    ReDim rngModelAdj(1 To nPivots)
    ReDim rngResidsAdj(1 To nPivots)

    Set rngFirstDataCell(iPT) = Evaluate(ActiveSheet.Names("pt" & iPT & "FirstDataCell").RefersTo)
    Set rngFirstRegressEqn(iPT) = rngFirstDataCell(iPT).Offset(-36, 0)
    Set celChgPtLow(iPT) = rngFirstRegressEqn(iPT).Offset(0, 1)
    Set celChgPtHigh(iPT) = rngFirstRegressEqn(iPT).Offset(0, 3)
    Set celInterceptLow(iPT) = rngFirstRegressEqn(iPT).Offset(8, 1)
    Set celInterceptHigh(iPT) = rngFirstRegressEqn(iPT).Offset(8, 3)
    Set celSlopeLow(iPT) = rngFirstRegressEqn(iPT).Offset(9, 1)
    Set celSlopeHigh(iPT) = rngFirstRegressEqn(iPT).Offset(9, 3)
    Set celMinimize(iPT) = rngFirstRegressEqn(iPT).Offset(1, 0)
    
'    Set rngRegressCalcs(iPT) = Range(rngFirstRegressEqn(iPT), rngFirstRegressEqn(iPT).Offset(21, 3))
'    Set rngModeledData(iPT) = Range(rngFirstDataCell(iPT).Offset(1, 2), rngFirstDataCell(iPT).End(xlDown).Offset(0, 2))
    Set rngModeledData(iPT) = Range(rngFirstDataCell(iPT).Offset(1, 2), rngFirstDataCell(iPT).Offset(0, -1).End(xlDown).Offset(0, 3))
    Set rngResids(iPT) = rngModeledData(iPT).Offset(0, 1)
    Set rngUncertIntervals(iPT) = rngModeledData(iPT).Offset(0, 2)
    Set rngModelMin(iPT) = rngModeledData(iPT).Offset(0, 3)
    Set rngModelMax(iPT) = rngModeledData(iPT).Offset(0, 4)
    Set rngResidsNorm(iPT) = rngModeledData(iPT).Offset(0, 5)
    Set rngResidsStd(iPT) = rngModeledData(iPT).Offset(0, 10)
    
    Call PrepModelAdjustRanges
    
    iColFirstDataCell(iPT) = rngFirstDataCell(iPT).Column
    
'    Set rngChtModelXVals(iPT) = Range(rngFirstRegressEqn(iPT).Offset(0, 10), rngFirstRegressEqn(iPT).Offset(3, 10))
'    Set rngChtModelYVals(iPT) = Range(rngFirstRegressEqn(iPT).Offset(0, 11), rngFirstRegressEqn(iPT).Offset(3, 11))
End Sub 'PrepRegressRanges

Sub PrepModelAdjustRanges()
    Set rngModelAdj(iPT) = rngModeledData(iPT).Offset(0, 6)
    Set rngResidsAdj(iPT) = rngModeledData(iPT).Offset(0, 7)
End Sub

Sub PrepRegressRangesSumry()

    ReDim rngFirstDataCell(1 To nPivots)
    ReDim rngFirstRegressEqn(1 To nPivots)
'    ReDim rngRegressCalcs(1 To nPivots)
    ReDim rngModeledData(1 To nPivots)
    ReDim rngResids(1 To nPivots)
    ReDim rngResidsNorm(1 To nPivots)
    ReDim rngResidsStd(1 To nPivots)
    ReDim rngUncertIntervals(1 To nPivots)
    ReDim rngModelMin(1 To nPivots)
    ReDim rngModelMax(1 To nPivots)
    
    ReDim iColFirstDataCell(1 To nPivots)
    ReDim strModelType(1 To nPivots, 2)
    
    Set rngFirstDataCell(iPT) = Evaluate(ActiveSheet.Names("pt" & iPT & "FirstDataCell").RefersTo)
    Set rngFirstRegressEqn(iPT) = rngFirstDataCell(iPT).Offset(-36, -1)
    
'    Set rngRegressCalcs(iPT) = Range(rngFirstRegressEqn(iPT), rngFirstRegressEqn(iPT).Offset(21, 3))
    Set rngModeledData(iPT) = Range(rngFirstDataCell(iPT).Offset(1, 2), rngFirstDataCell(iPT).Offset(0, -1).End(xlDown).Offset(0, 3))
    Set rngResids(iPT) = rngModeledData(iPT).Offset(0, 1)
    Set rngUncertIntervals(iPT) = rngModeledData(iPT).Offset(0, 2)
'    Set rngModelMin(iPT) = rngModeledData(iPT).Offset(0, 3)
'    Set rngModelMax(iPT) = rngModeledData(iPT).Offset(0, 4)
    Set rngResidsNorm(iPT) = rngModeledData(iPT).Offset(0, 5)
    Set rngResidsStd(iPT) = rngModeledData(iPT).Offset(0, 10)
    
    iColFirstDataCell(iPT) = rngFirstDataCell(iPT).Column
    
'    Set rngChtModelXVals(iPT) = Range(rngFirstRegressEqn(iPT).Offset(0, 10), rngFirstRegressEqn(iPT).Offset(3, 10))
'    Set rngChtModelYVals(iPT) = Range(rngFirstRegressEqn(iPT).Offset(0, 11), rngFirstRegressEqn(iPT).Offset(3, 11))
End Sub 'PrepRegressRangesSumry

Sub TestString()
Dim strComment As String
        strComment = "ECAM:" & Chr(10)
        strComment = strComment & "Based on" & Chr(10)
        strComment = strComment & "* calculated baseline model uncertainty at the input confidence level," & Chr(10)
        strComment = strComment & "* input (assumed) savings percentage, and" & Chr(10)
        strComment = strComment & "* input (assumed) number of Post period points"
        
        With Range("B3")
            .ClearComments
            .AddComment
            .Comment.Text Text:=strComment
            .Comment.Shape.TextFrame.AutoSize = True
        End With
End Sub
Sub RegressionLabels()

    Dim strComment As String
        rngFirstRegressEqn(iPT).Offset(-1, -1).FormulaR1C1 = "Model Type"
        rngFirstRegressEqn(iPT).Offset(0, -1).FormulaR1C1 = "Change Point Values"
        rngFirstRegressEqn(iPT).Offset(1, -1).FormulaR1C1 = "Residuals squared"
        rngFirstRegressEqn(iPT).Offset(2, -1).FormulaR1C1 = "RMSE"
        rngFirstRegressEqn(iPT).Offset(3, -1).FormulaR1C1 = "R2"
        rngFirstRegressEqn(iPT).Offset(3, -1).Characters(Start:=2, length:=1).Font.Superscript = True
        rngFirstRegressEqn(iPT).Offset(4, -1).FormulaR1C1 = "CV(RMSE) or Standard Error %"
        rngFirstRegressEqn(iPT).Offset(5, -1).FormulaR1C1 = "Fractional Savings Uncertainty"
        rngFirstRegressEqn(iPT).Offset(6, -1).FormulaR1C1 = "Savings Range from FSU"
        rngFirstRegressEqn(iPT).Offset(7, -1).FormulaR1C1 = "Net Determination Bias"
        rngFirstRegressEqn(iPT).Offset(8, -1).FormulaR1C1 = "Intercept at X=0"
        rngFirstRegressEqn(iPT).Offset(9, -1).FormulaR1C1 = "Slope"
        rngFirstRegressEqn(iPT).Offset(10, -1).FormulaR1C1 = "Standard Error of the Intercept"
        rngFirstRegressEqn(iPT).Offset(11, -1).FormulaR1C1 = "Standard Error of the Slope"
        rngFirstRegressEqn(iPT).Offset(12, -1).FormulaR1C1 = "F-statistic"
        rngFirstRegressEqn(iPT).Offset(13, -1).FormulaR1C1 = "Average Y"
        rngFirstRegressEqn(iPT).Offset(14, -1).FormulaR1C1 = "Average X"
        rngFirstRegressEqn(iPT).Offset(15, -1).FormulaR1C1 = "Standard Error"
        rngFirstRegressEqn(iPT).Offset(16, -1).FormulaR1C1 = "Standard Error, % of Avg."
        rngFirstRegressEqn(iPT).Offset(17, -1).FormulaR1C1 = "Lag-1 Autocorrelation coefficient"
        rngFirstRegressEqn(iPT).Offset(18, -1).FormulaR1C1 = "Count of Points"
        rngFirstRegressEqn(iPT).Offset(19, -1).FormulaR1C1 = "Count of Points Adjusted for Autocorr."
        rngFirstRegressEqn(iPT).Offset(20, -1).FormulaR1C1 = "Critical t-statistic"
        rngFirstRegressEqn(iPT).Offset(21, -1).FormulaR1C1 = "Intercept t-statistic"
        rngFirstRegressEqn(iPT).Offset(22, -1).FormulaR1C1 = "Slope t-statistic"
        rngFirstRegressEqn(iPT).Offset(23, -1).FormulaR1C1 = "Sum squared diffs. X-Xavg"
        rngFirstRegressEqn(iPT).Offset(24, -1).FormulaR1C1 = "Standard Dev. of Residuals"
        rngFirstRegressEqn(iPT).Offset(25, -1).FormulaR1C1 = "Total Y-values"

        rngFirstRegressEqn(iPT).Offset(0, -1).ColumnWidth = 28
        Range(rngFirstRegressEqn(iPT).Offset(-1, -1), rngFirstRegressEqn(iPT).Offset(29, -1)).Font.Bold = True
        rngFirstRegressEqn(iPT).Offset(-1, 0).Font.Bold = True
        
        strComment = "ECAM:" & Chr(10)
        strComment = strComment & "Based on" & Chr(10)
        strComment = strComment & "* calculated baseline model uncertainty at the input confidence level," & Chr(10)
        strComment = strComment & "* input (assumed) savings percentage, and" & Chr(10)
        strComment = strComment & "* input (assumed) number of Post period points" & Chr(10) & Chr(10)
        strComment = strComment & "The total number of Post period points is allocated to the different models" & Chr(10)
        strComment = strComment & "proportional to the number of baseline period points in each model."
        With rngFirstRegressEqn(iPT).Offset(5, -1)
            If Not (.Comment Is Nothing) Then .Comment.Delete
            .AddComment
            .Comment.Text Text:=strComment
            .Comment.Shape.TextFrame.AutoSize = True
        End With
        With rngFirstRegressEqn(iPT).Offset(6, -1)
            If Not (.Comment Is Nothing) Then .Comment.Delete
            .AddComment
            .Comment.Text Text:=strComment
            .Comment.Shape.TextFrame.AutoSize = True
        End With
        
End Sub
Sub RegressionSumryLabels()

   Dim strComment As String
   Dim rngFirstRegEqn As Range
   Dim strWS As String
    
   strWS = ActiveSheet.Name
   Set rngFirstRegEqn = Range("A1").Offset(rngFirstRegressEqn(1).Row - 1, rngFirstRegressEqn(1).Column - 1)
   Set rngFirstRegEqn = rngFirstRegressEqn(1)
    
   '        rngFirstRegEqn.Offset(-1, -1).FormulaR1C1 = "Model Type"
   '        rngFirstRegEqn.Offset(0, -1).FormulaR1C1 = "Change Point Values"
   rngFirstRegEqn.Offset(1, -1).FormulaR1C1 = "Residuals squared"
   rngFirstRegEqn.Offset(2, -1).FormulaR1C1 = "RMSE"
   rngFirstRegEqn.Offset(3, -1).FormulaR1C1 = "R2"
   rngFirstRegEqn.Offset(3, -1).Characters(Start:=2, length:=1).Font.Superscript = True
   rngFirstRegEqn.Offset(4, -1).FormulaR1C1 = "CV(RMSE) or Standard Error %"
   rngFirstRegEqn.Offset(5, -1).FormulaR1C1 = "Fractional Savings Uncertainty"
   rngFirstRegEqn.Offset(6, -1).FormulaR1C1 = "Savings Range from FSU"
'   If Left(strWS, 9) = "BaseSumry" Or Left(strWS, 9) = "PostSumry" Or Left(strWS, 9) = "NrmlzBase" Or Left(strWS, 9) = "NrmlzPost" Then
'      rngFirstRegEqn.Offset(6, -1).FormulaR1C1 = "Uncertainty of modeled period from FSU"
'   End If
   rngFirstRegEqn.Offset(7, -1).FormulaR1C1 = "Net Determination Bias"
   '        rngFirstRegEqn.Offset(8, -1).FormulaR1C1 = "Intercept at X=0"
   '        rngFirstRegEqn.Offset(9, -1).FormulaR1C1 = "Slope"
   '        rngFirstRegEqn.Offset(10, -1).FormulaR1C1 = "Standard Error of the Intercept"
   '        rngFirstRegEqn.Offset(11, -1).FormulaR1C1 = "Standard Error of the Slope"
   rngFirstRegEqn.Offset(12, -1).FormulaR1C1 = "F-statistic"
   rngFirstRegEqn.Offset(13, -1).FormulaR1C1 = "Average Y"
   rngFirstRegEqn.Offset(14, -1).FormulaR1C1 = "Average X"
   '        rngFirstRegEqn.Offset(15, -1).FormulaR1C1 = "Standard Error"
   '        rngFirstRegEqn.Offset(16, -1).FormulaR1C1 = "Standard Error, % of Avg."
   rngFirstRegEqn.Offset(17, -1).FormulaR1C1 = "Lag-1 Autocorrelation coefficient."
   rngFirstRegEqn.Offset(18, -1).FormulaR1C1 = "Count of Points"
   rngFirstRegEqn.Offset(19, -1).FormulaR1C1 = "Pts.Ct.Adj. for Autocorrel."
   rngFirstRegEqn.Offset(20, -1).FormulaR1C1 = "critical t-statistic"
   '        rngFirstRegEqn.Offset(21, -1).FormulaR1C1 = "Intercept t-statistic"
   '        rngFirstRegEqn.Offset(22, -1).FormulaR1C1 = "Slope t-statistic"
   rngFirstRegEqn.Offset(23, -1).FormulaR1C1 = "Sum squared diffs. X-Xavg"
   rngFirstRegEqn.Offset(24, -1).FormulaR1C1 = "Standard Dev. of Residuals"
   rngFirstRegEqn.Offset(25, -1).FormulaR1C1 = "Total Y-values"
   '        rngFirstRegEqn.Offset(26, -1).FormulaR1C1 = "Count of Comparison xValues"
   '        rngFirstRegEqn.Offset(27, -1).FormulaR1C1 = "Average of Comparison xValues"
   '        rngFirstRegEqn.Offset(28, -1).FormulaR1C1 = "adj. Std. Error of Total Estimate"
   '        rngFirstRegEqn.Offset(29, -1).FormulaR1C1 = "adj. Uncertainty, % of Estimate"
   '
   rngFirstRegEqn.Offset(0, -1).ColumnWidth = 28
   Range(rngFirstRegEqn.Offset(-1, -1), rngFirstRegEqn.Offset(29, -1)).Font.Bold = True
   rngFirstRegEqn.Offset(-1, 0).Font.Bold = True
        
   strComment = "ECAM:" & Chr(10)
   strComment = strComment & "Based on" & Chr(10)
   strComment = strComment & "* calculated baseline model uncertainty at the input confidence level," & Chr(10)
   strComment = strComment & "* input (assumed) savings percentage, and" & Chr(10)
   strComment = strComment & "* input (assumed) number of Post period points" & Chr(10) & Chr(10)
   strComment = strComment & "The total number of Post period points is allocated to the different models" & Chr(10)
   strComment = strComment & "proportional to the number of baseline period points in each model."
   With rngFirstRegEqn.Offset(5, -1)
      If Not (.Comment Is Nothing) Then .Comment.Delete
      .AddComment
      .Comment.Text Text:=strComment
      .Comment.Shape.TextFrame.AutoSize = True
   End With
   With rngFirstRegEqn.Offset(6, -1)
      If Not (.Comment Is Nothing) Then .Comment.Delete
      .AddComment
      .Comment.Text Text:=strComment
      .Comment.Shape.TextFrame.AutoSize = True
   End With
        
   Set rngFirstRegEqn = Nothing
        
End Sub 'RegressionSumryLabels

Sub RegressionDataRanges()
    
    With ActiveSheet
        .Names.Add Name:="pt" & iPT & "Field01Small1", RefersToR1C1:="=SMALL(IF(FREQUENCY(pt" & iPT & "Field01,pt" & iPT & "Field01)>=1,pt" & iPT & "Field01,""""),1)"
        .Names.Add Name:="pt" & iPT & "Field01Small2", RefersToR1C1:="=SMALL(IF(FREQUENCY(pt" & iPT & "Field01,pt" & iPT & "Field01)>=1,pt" & iPT & "Field01,""""),2)"
        .Names.Add Name:="pt" & iPT & "Field01Small3", RefersToR1C1:="=SMALL(IF(FREQUENCY(pt" & iPT & "Field01,pt" & iPT & "Field01)>=1,pt" & iPT & "Field01,""""),3)"
        .Names.Add Name:="pt" & iPT & "Field01Small6", RefersToR1C1:="=SMALL(IF(FREQUENCY(pt" & iPT & "Field01,pt" & iPT & "Field01)>=1,pt" & iPT & "Field01,""""),6)"
        .Names.Add Name:="pt" & iPT & "Field01Large3", RefersToR1C1:="=LARGE(IF(FREQUENCY(pt" & iPT & "Field01,pt" & iPT & "Field01)>=1,pt" & iPT & "Field01,""""),3)"
        .Names.Add Name:="pt" & iPT & "Field01Large2", RefersToR1C1:="=LARGE(IF(FREQUENCY(pt" & iPT & "Field01,pt" & iPT & "Field01)>=1,pt" & iPT & "Field01,""""),2)"
    
        .Names.Add "xVals" & iPT, RefersTo:="=pt" & iPT & "Field01"
        .Names.Add "yVals" & iPT, RefersTo:="=pt" & iPT & "Field02"
        .Names.Add "yValsModeled" & iPT, RefersTo:="=pt" & iPT & "Field03"
        .Names.Add "Residuals" & iPT, RefersTo:="=pt" & iPT & "Field04"
        
    ' *** Autocorrelation is only USED in the ModelSumry, but the calcs here are left over from previous versions.
    ' *** Note that here autocorrelation is being estimated even though not all points will be separated by a single time step.
    ' *** Hourly data may be separated by more than one hour if hourtypes or occupancy are used, and
    ' *** Daily data may be separated by more than one day if daytypes are used.
    
        .Names.Add "xVal" & iPT, RefersToR1C1:="=RC" & iColFirstDataCell(iPT)
        .Names.Add "TempLow" & iPT, RefersTo:="=" & celChgPtLow(iPT).Address
        .Names.Add "TempHigh" & iPT, RefersTo:="=" & celChgPtHigh(iPT).Address
        .Names.Add "RSQd" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(3, 0).Address
        .Names.Add "CVRMSE" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(4, 0).Address
        .Names.Add "InterceptAll" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(8, 0).Address
        .Names.Add "SlopeAll" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(9, 0).Address
        .Names.Add "yAvg" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(13, 0).Address
        .Names.Add "xAvg" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(14, 0).Address
        .Names.Add "SteYX" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(15, 0).Address
        .Names.Add "SteYXlow" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(15, 1).Address
        .Names.Add "SteYXmid" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(15, 2).Address
        .Names.Add "SteYXhigh" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(15, 3).Address
    '    .names.Add "StdErrorPct" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(15, 0).Address
        .Names.Add "rho_" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(17, 0).Address
        .Names.Add "rhoLow" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(17, 1).Address
        .Names.Add "rhoMid" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(17, 2).Address
        .Names.Add "rhoHigh" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(17, 3).Address
        .Names.Add "nPoints" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(18, 0).Address
        .Names.Add "nLow" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(18, 1).Address
        .Names.Add "nMid" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(18, 2).Address
        .Names.Add "nHigh" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(18, 3).Address
        
        .Names.Add "nPrime" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(19, 0).Address
        .Names.Add "nPrimeLow" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(19, 1).Address
        .Names.Add "nPrimeMid" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(19, 2).Address
        .Names.Add "nPrimeHigh" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(19, 3).Address
        .Names.Add "tstat" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(20, 0).Address
        .Names.Add "tStatLow" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(20, 1).Address
        .Names.Add "tStatMid" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(20, 2).Address
        .Names.Add "tStatHigh" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(20, 3).Address
        .Names.Add "DevSqX" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(23, 0).Address
        .Names.Add "DevSqXlow" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(23, 1).Address
        .Names.Add "DevSqXmid" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(23, 2).Address
        .Names.Add "DevSqXhigh" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(23, 3).Address
        
        .Names.Add "yAvgLow" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(13, 1).Address
        .Names.Add "yAvgMid" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(13, 2).Address
        .Names.Add "yAvgHigh" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(13, 3).Address
        .Names.Add "xAvgLow" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(14, 1).Address
        .Names.Add "xAvgMid" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(14, 2).Address
        .Names.Add "xAvgHigh" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(14, 3).Address
        .Names.Add "InterceptLow" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(8, 1).Address
        .Names.Add "InterceptMid" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(8, 2).Address
        .Names.Add "InterceptHigh" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(8, 3).Address
        .Names.Add "SlopeLow" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(9, 1).Address
        .Names.Add "SlopeMid" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(9, 2).Address
        .Names.Add "SlopeHigh" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(9, 3).Address
        
        .Names.Add "yTotal" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(25, 0).Address
        .Names.Add "yTotalLow" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(25, 1).Address
        .Names.Add "yTotalMid" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(25, 2).Address
        .Names.Add "yTotalHigh" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(25, 3).Address
    '   nNew means Count of number of points in Post period or in Normalizing period (e.g. TMY3 data)
        .Names.Add "nNewAll" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(26, 0).Address
        .Names.Add "nNewLow" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(26, 1).Address
        .Names.Add "nNewMid" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(26, 2).Address
        .Names.Add "nNewHigh" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(26, 3).Address
    '   YnewAvg means Average of points in Post period or in Normalizing period (e.g. TMY3 data)
        .Names.Add "xNewAvgAll" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(27, 0).Address
        .Names.Add "xNewAvgLow" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(27, 1).Address
        .Names.Add "xNewAvgMid" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(27, 2).Address
        .Names.Add "xNewAvgHigh" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(27, 3).Address
    '   SEpm means Standard Error of Adjusted (Projected) Model
        .Names.Add "SEpmAll" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(28, 0).Address
        .Names.Add "SEpNoiseAll" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(29, 0).Address
        .Names.Add "SEpTotal" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(30, 0).Address
        
        .Names.Add "SEpmLow" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(28, 1).Address
        .Names.Add "SEpmMid" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(28, 2).Address
        .Names.Add "SEpmHigh" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(28, 3).Address
        .Names.Add "RMSEAll" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(2, 0).Address
        .Names.Add "RMSELow" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(2, 1).Address
        .Names.Add "RMSEMid" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(2, 2).Address
        .Names.Add "RMSEHigh" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(2, 3).Address
       
        .Names.Add "SubModel" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(33, 0).Address
    End With
End Sub 'RegressionDataRanges

Sub RegressionDataRanges2()
   Dim strNumRows As String
   With ActiveSheet
      strNumRows = ActiveSheet.Name & "!pt" & iPT & "NumRows"
      .Names.Add "xValsA" & iPT, RefersTo:="=INDEX(xVals" & iPT & ",1,1):INDEX(xVals" & iPT & ",pt" & iPT & "NumRows-2,1)"
      .Names.Add "RhoValsA" & iPT, RefersTo:="=INDEX(Residuals" & iPT & ",1,1):INDEX(Residuals" & iPT & ",pt" & iPT & "NumRows-2,1)"
      .Names.Add "RhoValsB" & iPT, RefersTo:="=INDEX(Residuals" & iPT & ",2,1):INDEX(Residuals" & iPT & ",pt" & iPT & "NumRows-1,1)"

   End With
End Sub

Sub mPointsNames()
    Dim nPointsTotal As Integer
    
    nPointsTotal = 0
    For iPT = 1 To nPivots
        Set rngFirstDataCell(iPT) = Evaluate(ActiveSheet.Names("pt" & iPT & "FirstDataCell").RefersTo)
        Set rngFirstRegressEqn(iPT) = rngFirstDataCell(iPT).Offset(-36, 0)
        nPointsTotal = nPointsTotal + rngFirstRegressEqn(iPT).Offset(18, 0).Value 'rngFirstRegressEqn
    Next iPT
    
    ActiveSheet.Names.Add "nPoints", RefersTo:=nPointsTotal
    
    For iPT = 1 To nPivots
        ActiveSheet.Names.Add "mPoints" & iPT, RefersTo:="=mPoints*nPoints" & iPT & "/nPoints"
    Next iPT

End Sub

Sub RegressionSumryDataRanges()
    
    With ActiveSheet
'        .Names.Add "xVals" & iPT, RefersTo:="=pt" & iPT & "Field01"
'        .Names.Add "yVals" & iPT, RefersTo:="=pt" & iPT & "Field02"
'        .Names.Add "yValsModeled" & iPT, RefersTo:="=pt" & iPT & "Field03"
'        .Names.Add "Residuals" & iPT, RefersTo:="=pt" & iPT & "Field04"
        
'        .Names.Add "xVal" & iPT, RefersToR1C1:="=RC" & iColFirstDataCell(iPT)
        .Names.Add "RMSEAll" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(2, 0).Address
        .Names.Add "RSQd" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(3, 0).Address
        .Names.Add "CVRMSE" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(4, 0).Address
        .Names.Add "yAvg" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(13, 0).Address
        .Names.Add "xAvg" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(14, 0).Address
    ' *** Note that autocorrelation is being estimated even though not all points will be separated by a single time step.
    ' *** Hourly data may be separated by more than one hour if hourtypes or occupancy are used, and
    ' *** Daily data may be separated by more than one day if daytypes are used.
    
        .Names.Add "rho_" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(17, 0).Address
        .Names.Add "nPoints" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(18, 0).Address
        .Names.Add "nPrime" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(19, 0).Address
        
        .Names.Add "DevSqX" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(23, 0).Address
        .Names.Add "yTotal" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(25, 0).Address
    '   nNew means Count of number of points in Post period or in Normalizing period (e.g. TMY3 data)
        .Names.Add "nNewAll" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(26, 0).Address
    '   XnewAvg means Average of points in Post period or in Normalizing period (e.g. TMY3 data)
        .Names.Add "xNewAvgAll" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(27, 0).Address
    '   SEpm means Standard Error of Adjusted (Projected) Model
        .Names.Add "SEpmAll" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(28, 0).Address
        .Names.Add "SEpNoiseAll" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(29, 0).Address
        .Names.Add "SEpTotal" & iPT, RefersTo:="=" & rngFirstRegressEqn(iPT).Offset(30, 0).Address
    End With
End Sub 'RegressionSumryDataRanges
