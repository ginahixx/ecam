Attribute VB_Name = "modrMandVformulas"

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


' *************************************
'   The first group of Subs are formulas setup to run the regression calculations.
'   The second group of Subs are the formulas setup to provide the modeled values based on the regression.
'   The last group of Subs are the formulas for statistics of the regression including uncertainty.
' *************************************

' *************************************
'   Note that most of these equations used named ranges.  These could be changed to relative references using RC references in the code.
'   This might be clearer now that the code is cluttered by multiple references to "iPT".
' *************************************


'   First Group
Sub FormulasAllDataR() '(iPT As Integer)
    With rngFirstRegressEqn(iPT)
'        .Offset(8, 0).FormulaArray = _
'        "=INTERCEPT(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & ")),yVals" & iPT & ",""""),IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & ")),xVals" & iPT & ",""""))"
'        .Offset(9, 0).FormulaArray = _
'        "=SLOPE(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & ")),yVals" & iPT & ",""""),IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & ")),xVals" & iPT & ",""""))"
        .Offset(8, 0).FormulaArray = _
            "=INTERCEPT(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & ")),yVals" & iPT & ",""""),IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & ")),xVals" & iPT & ",""""))"
        .Offset(9, 0).FormulaArray = _
            "=SLOPE(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & ")),yVals" & iPT & ",""""),IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & ")),xVals" & iPT & ",""""))"
    End With
End Sub

Sub FormulasAllDataRMean() '(iPT As Integer)
    With rngFirstRegressEqn(iPT)
        .Offset(8, 0).Formula = "=AVERAGE(IF(MMULT(N(ISNUMBER(yVals" & iPT & ")),1),yVals" & iPT & "))"
        .Offset(9, 0).Formula = "=0"
    End With
End Sub

Sub FormulasLowDataR() '(iPT As Integer)
    With rngFirstRegressEqn(iPT)
'        .Offset(3, 1).FormulaArray = _
'            "=RSQ(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & "<TempLow" & iPT & "),yVals" & iPT & ",""""),IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & "<TempLow" & iPT & "),xVals" & iPT & ",""""))"
'        .Offset(8, 1).FormulaArray = _
'            "=INTERCEPT(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & "<TempLow" & iPT & "),yVals" & iPT & ",""""),IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & "<TempLow" & iPT & "),xVals" & iPT & ",""""))"
'        .Offset(9, 1).FormulaArray = _
'            "=SLOPE(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & "<TempLow" & iPT & "),yVals" & iPT & ",""""),IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & "<TempLow" & iPT & "),xVals" & iPT & ",""""))"
        
        .Offset(3, 1).Formula = _
            "=RSQ(yValsLowArray" & iPT & ",xValsLowArray" & iPT & ")"
        .Offset(8, 1).Formula = _
            "=INTERCEPT(yValsLowArray" & iPT & ",xValsLowArray" & iPT & ")"
        .Offset(9, 1).Formula = _
            "=SLOPE(yValsLowArray" & iPT & ",xValsLowArray" & iPT & ")"
    End With
End Sub

Sub FormulasLowDataRheat() '(iPT As Integer)
    With rngFirstRegressEqn(iPT)
'        .Offset(3, 3).FormulaArray = _
'            "=RSQ(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">TempHigh" & iPT & "),yVals" & iPT & ",""""),IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">TempHigh" & iPT & "),xVals" & iPT & ",""""))"
'        .Offset(8, 3).FormulaArray = _
'            "=INTERCEPT(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">TempHigh" & iPT & "),yVals" & iPT & ",""""),IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & "<TempLow" & iPT & "),xVals" & iPT & ",""""))"
'        .Offset(9, 3).FormulaArray = _
'            "=SLOPE(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">TempHigh" & iPT & "),yVals" & iPT & ",""""),IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">TempHigh" & iPT & "),xVals" & iPT & ",""""))"
        
        .Offset(3, 3).Formula = _
            "=RSQ(yValsHighArray" & iPT & ",xValsHighArray" & iPT & ")"
        .Offset(8, 3).Formula = _
            "=INTERCEPT(yValsHighArray" & iPT & ",xValsHighArray" & iPT & ")"
        .Offset(9, 3).Formula = _
            "=SLOPE(yValsHighArray" & iPT & ",xValsHighArray" & iPT & ")"
    End With
End Sub

Sub FormulasMidDataR() '(iPT As Integer)
    With rngFirstRegressEqn(iPT)
'        .Offset(3, 2).FormulaArray = _
'            "=RSQ(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">=TempLow" & iPT & ")*(xVals" & iPT & "<TempHigh" & iPT & "),yVals" & iPT & ",""""),IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">=TempLow" & iPT & ")*(xVals" & iPT & "<TempHigh" & iPT & "),xVals" & iPT & ",""""))"
'        .Offset(8, 2).Formula = "=InterceptLow" & iPT & "+TempLow" & iPT & "*(SlopeLow" & iPT & "-SlopeMid" & iPT & ")"
'        .Offset(9, 2).FormulaArray = _
'            "=SLOPE(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">=TempLow" & iPT & ")*(xVals" & iPT & "<TempHigh" & iPT & "),yVals" & iPT & ",""""),IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">=TempLow" & iPT & ")*(xVals" & iPT & "<TempHigh" & iPT & "),xVals" & iPT & ",""""))"
        
        .Offset(3, 2).Formula = _
            "=RSQ(yValsMidArray" & iPT & ",xValsMidArray" & iPT & ")"
        .Offset(8, 2).Formula = "=InterceptLow" & iPT & "+TempLow" & iPT & "*(SlopeLow" & iPT & "-SlopeMid" & iPT & ")"
        .Offset(9, 2).Formula = _
            "=SLOPE(yValsMidArray" & iPT & ",xValsMidArray" & iPT & ")"
    End With
End Sub

Sub FormulasHighDataR() '(iPT As Integer)
    With rngFirstRegressEqn(iPT)
        .Offset(3, 3).FormulaArray = _
            "=RSQ(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">=TempHigh" & iPT & "),yVals" & iPT & ",""""),IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">=TempHigh" & iPT & "),xVals" & iPT & ",""""))"
        .Offset(8, 3).Formula = "=InterceptLow" & iPT & "+TempLow" & iPT & "*(SlopeLow" & iPT & "-SlopeHigh" & iPT & ")"
        .Offset(9, 3).FormulaArray = _
            "=SLOPE(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">=TempHigh" & iPT & "),yVals" & iPT & ",""""),IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">=TempHigh" & iPT & "),xVals" & iPT & ",""""))"
        
        .Offset(3, 3).Formula = _
            "=RSQ(yValsHighArray" & iPT & ",xValsHighArray" & iPT & ")"
        .Offset(8, 3).Formula = "=InterceptLow" & iPT & "+TempLow" & iPT & "*(SlopeLow" & iPT & "-SlopeHigh" & iPT & ")"
        .Offset(9, 3).Formula = _
            "=SLOPE(yValsHighArray" & iPT & ",xValsHighArray" & iPT & ")"
        
'        .Offset(3, 3).Formula = _
'            "=RSQ(yValsHighArray" & iPT & ",xValsHighArray" & iPT & ")"
        .Offset(8, 3).Formula = "=InterceptLow" & iPT & "+TempLow" & iPT & "*(SlopeLow" & iPT & "-SlopeHigh" & iPT & ")"
'        .Offset(9, 3).Formula = _
'            "=SLOPE(yValsHighArray" & iPT & ",xValsHighArray" & iPT & ")"
    End With
End Sub

Sub FormulasHighDataRheat() '(iPT As Integer)
    With rngFirstRegressEqn(iPT)
'        .Offset(3, 1).FormulaArray = _
'            "=RSQ(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & "<=TempLow" & iPT & "),yVals" & iPT & ",""""),IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & "<=TempLow" & iPT & "),xVals" & iPT & ",""""))"
'        .Offset(8, 1).Formula = "=InterceptHigh" & iPT & "+TempHigh" & iPT & "*(SlopeHigh" & iPT & "-SlopeLow" & iPT & ")"
'        .Offset(9, 1).FormulaArray = _
'            "=SLOPE(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & "<=TempLow" & iPT & "),yVals" & iPT & ",""""),IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & "<=TempLow" & iPT & "),xVals" & iPT & ",""""))"
        
        .Offset(3, 1).Formula = _
            "=RSQ(yValsLowArray" & iPT & ",xValsLowArray" & iPT & ")"
        .Offset(8, 1).Formula = "=InterceptHigh" & iPT & "+TempHigh" & iPT & "*(SlopeHigh" & iPT & "-SlopeLow" & iPT & ")"
        .Offset(9, 1).Formula = _
            "=SLOPE(yValsLowArray" & iPT & ",xValsLowArray" & iPT & ")"
    End With
End Sub

Sub FormulasHighDataR6p() '(iPT As Integer)
    With rngFirstRegressEqn(iPT)
'        .Offset(3, 3).FormulaArray = _
'            "=RSQ(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">=TempHigh" & iPT & "),yVals" & iPT & ",""""),IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">=TempHigh" & iPT & "),xVals" & iPT & ",""""))"
'        .Offset(8, 3).Formula = "=InterceptMid" & iPT & "+TempHigh" & iPT & "*(SlopeMid" & iPT & "-SlopeHigh" & iPT & ")"
'        .Offset(9, 3).FormulaArray = _
'            "=SLOPE(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">=TempHigh" & iPT & "),yVals" & iPT & ",""""),IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">=TempHigh" & iPT & "),xVals" & iPT & ",""""))"

        .Offset(3, 3).Formula = _
            "=RSQ(yValsHighArray" & iPT & ",xValsHighArray" & iPT & ")"
        .Offset(8, 3).Formula = "=InterceptMid" & iPT & "+TempHigh" & iPT & "*(SlopeMid" & iPT & "-SlopeHigh" & iPT & ")"
        .Offset(9, 3).Formula = _
            "=SLOPE(yValsHighArray" & iPT & ",xValsHighArray" & iPT & ")"
    End With
End Sub

'   Second Group

Sub FormulasChgPtModels1()
    With rngModeledData(iPT)
        ' Formula for modeled value
        .FormulaR1C1 = _
        "=IF(xVal" & iPT & "<TempLow" & iPT & ",InterceptLow" & iPT & "+SlopeLow" & iPT & "*xVal" & iPT & ",IF(xVal" & iPT & "<TempHigh" & iPT & ",InterceptMid" & iPT & "+SlopeMid" & iPT & "*xVal" & iPT & ",InterceptHigh" & iPT & "+SlopeHigh" & iPT & "*xVal" & iPT & "))"
        .Locked = True
        .Offset(-1, 0).Cells(1).Value = "Modeled"
        .NumberFormat = "0.00"
    End With
    With rngResids(iPT)
        ' Formula for residual
'        .FormulaR1C1 = "=RC[-1]-RC[-2]"
        .FormulaR1C1 = "=RC[-2]-RC[-1]"
        .Locked = True
        .Offset(-1, 0).Cells(1).Value = "Residual"
'        .NumberFormat = "0.00"
    End With
End Sub

'   Third Group

Sub FormulasAllData1()
   With rngFirstRegressEqn(iPT)
      .Value = "All Data"
      '        .Offset(1, 0).FormulaArray = "=DEVSQ(Residuals" & iPT & ")" 'Residuals squared
      .Offset(1, 0).Formula = "=SUMSQ(Residuals" & iPT & ")" 'Residuals squared
      
      If strNrmlzBillingData <> "NrmlzBillingData" Then
         .Offset(7, 0).FormulaR1C1 = "=SUM(Residuals" & iPT & ")/SUM(yVals" & iPT & ")"   'Net Determination Bias
      Else
         ActiveSheet.Names.Add "Usage" & iPT & "Month", RefersTo:="=pt" & iPT & "Field10"
'         ActiveSheet.Names.Add "UsageCalc" & iPT & "Month", RefersTo:="=pt" & iPT & "Field11"  'Name created to use later in creating time-series chart
         ActiveSheet.Names.Add "Resids" & iPT & "Month", RefersTo:="=pt" & iPT & "Field12"
'         rngFirstDataCell(iPT).Offset(-29, 0).FormulaR1C1 = "=SUM(Resids" & iPT & "Month)/SUM(Usage" & iPT & "Month)"  'Net Determination Bias
         rngFirstRegressEqn(iPT).Offset(7, 0).FormulaR1C1 = "=SUM(Resids" & iPT & "Month)/SUM(Usage" & iPT & "Month)"  'Net Determination Bias
      End If
   End With
   Call FormulasArraysNames
End Sub

'   The Grid Search occurs between FormulasAllData1 and FormulasAllData2

Sub FormulasAllData2(Optional sModel As String)

   'Call FormulasArraysNames
   
   '   Application.Calculation = lngCalcSetting
   With rngFirstRegressEqn(iPT)
      If .Offset(-1, 0) = "2p" Then
         .Offset(10, 0).FormulaR1C1 = "=SteYX" & iPT & "*SQRT(1/nPrime" & iPT & "+xAvg" & iPT & "^2/DevSqX" & iPT & ")"
         .Offset(11, 0).FormulaR1C1 = "=SteYX" & iPT & "*SQRT(1/DevSqX" & iPT & ")"
      End If
      .Offset(12, 0).FormulaR1C1 = "=DEVSQ(yValsModeled" & iPT & ")/(R4C/(nPoints" & iPT & "-nParams" & iPT & "))"
      '        .Offset(13, 0).FormulaArray = "=AVERAGE(IF(ISNUMBER(yVals" & iPT & "),yVals" & iPT & ",""""))" 'Average Y-value
      '        .Offset(14, 0).FormulaArray = "=AVERAGE(IF(ISNUMBER(xVals" & iPT & "),xVals" & iPT & ",""""))" 'Average X-value
      '      .Offset(13, 0).Formula = "=AVERAGE(IF(MMULT(N(ISNUMBER(yVals" & iPT & ")),1),yVals" & iPT & "))" 'Average Y-value
      '      .Offset(14, 0).Formula = "=AVERAGE(IF(MMULT(N(ISNUMBER(xVals" & iPT & ")),1),xVals" & iPT & "))" 'Average X-value
      .Offset(13, 0).Formula = "=AVERAGE(yValsISNUMBERarray" & iPT & ")" 'Average Y-value
      .Offset(14, 0).Formula = "=AVERAGE(xValsISNUMBERarray" & iPT & ")" 'Average X-value
      .Offset(18, 0).FormulaR1C1 = "=COUNT(yVals" & iPT & ")"
      .Offset(2, 0).FormulaR1C1 = "=SQRT(R[-1]C/(nPoints" & iPT & "- nParams" & iPT & "))" 'RMSE
      .Offset(3, 0).Formula = "= 1 - (SUM(MMULT(N(Residuals" & iPT & "^2),1))) / (SUM(MMULT(N((yVals" & iPT & "-Yavg" & iPT & ")^2),1)))" 'R-squared
      '      .Offset(4, 0).FormulaArray = "=SQRT(SUM(Residuals" & iPT & "^2)/(COUNT(yVals" & iPT & ")-nParams" & iPT & "))/AVERAGE(yVals" & iPT & ")"  'CV(RMSE)
      .Offset(4, 0).Formula = "=SQRT(R[-3]C/(COUNT(yVals" & iPT & ")-nParams" & iPT & "))/AVERAGE(yVals" & iPT & ")"  'CV(RMSE)
      .Offset(6, 0).FormulaR1C1 = "=TEXT(Fsave" & ",""0.0%"") & "" ± "" & TEXT(R[-1]C*Fsave" & ",""0.0%"")"   'Savings Range
      If sModel = gcsMeanModel Then
         '         .Offset(15, 0).FormulaArray = "=SQRT(R[-14]C/(nPoints" & iPT & "-nParams" & iPT & "))"
         .Offset(15, 0).Formula = "=SQRT(R[-14]C/(nPoints" & iPT & "-nParams" & iPT & "))"
      Else
         '         .Offset(15, 0).FormulaArray = "=STEYX(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & ")),yVals" & iPT & ",""""),IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & ")),xVals" & iPT & ",""""))"
         .Offset(15, 0).Formula = "=STEYX(yValsISNUMBERarray" & iPT & ",xValsISNUMBERarray" & iPT & ")"
      End If
      .Offset(16, 0).FormulaR1C1 = "=SteyX" & iPT & " / Yavg" & iPT & ""
      '***NOTE that autocorrelation coefficient is only calculated correctly for time-ordered data.
      If strNrmlzBillingData = "NrmlzBillingData" Then
         .Offset(17, 0).FormulaR1C1 = 0  ' autocorrelation coefficient = 0 for monthly billing data.
      Else
         .Offset(17, 0).FormulaR1C1 = "=SQRT(RSQ(RhoValsA" & iPT & ",RhoValsB" & iPT & "))"
      End If
      .Offset(19, 0).FormulaR1C1 = "=MAX(1,nPoints" & iPT & "*(1-rho_" & iPT & ")/(1+rho_" & iPT & "))"
      .Offset(20, 0).FormulaR1C1 = "=TINV(1-ConfLvl,max(2,nPrime" & iPT & "-nParams" & iPT & "))"
      If .Offset(-1, 0) = "2p" Then
         .Offset(21, 0).FormulaR1C1 = "=InterceptAll" & iPT & "/R[-11]C"
         .Offset(22, 0).FormulaR1C1 = "=SlopeAll" & iPT & "/R[-11]C"
      End If
      .Offset(23, 0).FormulaR1C1 = "=DEVSQ(xVals" & iPT & ")"
      .Offset(24, 0).FormulaR1C1 = "=STDEV(Residuals" & iPT & ")"
      .Offset(25, 0).FormulaR1C1 = "=yAvg" & iPT & "*nPoints" & iPT

   End With
    
   '   With rngModeledData(iPT)
   '      .Offset(1, 0).Resize(.Rows.Count - 1, 1).Formula = .Offset(1, 0).Resize(.Rows.Count - 1, 1).Value
   '   End With
   '   With rngResids(iPT)
   '      .Offset(1, 0).Resize(.Rows.Count - 1, 1).Formula = .Offset(1, 0).Resize(.Rows.Count - 1, 1).Value
   '   End With
   With rngResidsNorm(iPT)
      ' Formula for residual divided by Average Y
      .FormulaR1C1 = "=RC[-4]/yAvg" & iPT
      .Locked = True
      .Offset(-1, 0).Cells(1).Value = "ResidualNorm"
      .NumberFormat = "0.00"
      '      .Offset(1, 0).Resize(.Rows.Count - 1, 1).Formula = .Offset(1, 0).Resize(.Rows.Count - 1, 1).Value
   End With
   
   If strNrmlzBillingData <> "NrmlzBillingData" Then
      With rngModeledData(iPT)
         .Offset(1, 0).Resize(.Rows.Count - 1, 1).Formula = .Offset(1, 0).Resize(.Rows.Count - 1, 1).Value
      End With
      With rngResids(iPT)
         .Offset(1, 0).Resize(.Rows.Count - 1, 1).Formula = .Offset(1, 0).Resize(.Rows.Count - 1, 1).Value
      End With
      With rngResidsNorm(iPT)
         .Offset(1, 0).Resize(.Rows.Count - 1, 1).Formula = .Offset(1, 0).Resize(.Rows.Count - 1, 1).Value
      End With
   End If
   
End Sub 'FormulasAllData2

Sub FormulasArraysNames()
   With ActiveSheet

    .Names.Add Name:="yValsISNUMBERarray" & iPT, RefersToR1C1:= _
        "=IF(MMULT(N(ISNUMBER(yVals" & iPT & ")),1),IF(MMULT(N(ISNUMBER(xVals" & iPT & ")),1),yVals" & iPT & "))"
    .Names.Add Name:="xValsISNUMBERarray" & iPT, RefersToR1C1:= _
        "=IF(MMULT(N(ISNUMBER(yVals" & iPT & ")),1),IF(MMULT(N(ISNUMBER(xVals" & iPT & ")),1),xVals" & iPT & "))"
        
    .Names.Add Name:="yValsLowArray" & iPT, RefersToR1C1:= _
        "=IF(MMULT(N(xVals" & iPT & "<TempLow" & iPT & "),1),yValsISNUMBERarray" & iPT & ")"
    .Names.Add Name:="yValsHighArray" & iPT, RefersToR1C1:= _
        "=IF(MMULT(N(xVals" & iPT & ">=TempHigh" & iPT & "),1),yValsISNUMBERarray" & iPT & ")"
    .Names.Add Name:="yValsMidArray" & iPT, RefersToR1C1:= _
        "=IF(MMULT(N(xVals" & iPT & ">=TempLow" & iPT & "),1),IF(MMULT(N(xVals" & iPT & "<TempHigh" & iPT & "),1),yValsISNUMBERarray" & iPT & "))"
    .Names.Add Name:="xValsLowArray" & iPT, RefersToR1C1:= _
        "=IF(MMULT(N(xVals" & iPT & "<TempLow" & iPT & "),1),xValsISNUMBERarray" & iPT & ")"
    .Names.Add Name:="xValsHighArray" & iPT, RefersToR1C1:= _
        "=IF(MMULT(N(xVals" & iPT & ">=TempHigh" & iPT & "),1),xValsISNUMBERarray" & iPT & ")"
    .Names.Add Name:="xValsMidArray" & iPT, RefersToR1C1:= _
        "=IF(MMULT(N(xVals" & iPT & ">=TempLow" & iPT & "),1),IF(MMULT(N(xVals" & iPT & "<TempHigh" & iPT & "),1),xValsISNUMBERarray" & iPT & "))"

'    .Names.Add Name:="yValsLowArray" & iPT, RefersToR1C1:= _
'        "=IF(MMULT(N(xVals" & iPT & "<TempLow" & iPT & "),1),IF(MMULT(N(ISNUMBER(yVals" & iPT & ")),1),IF(MMULT(N(ISNUMBER(xVals" & iPT & ")),1),yVals" & iPT & "))" & ")"
'    .Names.Add Name:="yValsHighArray" & iPT, RefersToR1C1:= _
'        "=IF(MMULT(N(xVals" & iPT & ">=TempHigh" & iPT & "),1),IF(MMULT(N(ISNUMBER(yVals" & iPT & ")),1),IF(MMULT(N(ISNUMBER(xVals" & iPT & ")),1),yVals" & iPT & "))" & ")"
'    .Names.Add Name:="yValsMidArray" & iPT, RefersToR1C1:= _
'        "=IF(MMULT(N(xVals" & iPT & ">=TempLow" & iPT & "),1),IF(MMULT(N(xVals" & iPT & "<TempHigh" & iPT & "),1),IF(MMULT(N(ISNUMBER(yVals" & iPT & ")),1),IF(MMULT(N(ISNUMBER(xVals" & iPT & ")),1),yVals" & iPT & "))" & "))"
'    .Names.Add Name:="xValsLowArray" & iPT, RefersToR1C1:= _
'        "=IF(MMULT(N(xVals" & iPT & "<TempLow" & iPT & "),1),IF(MMULT(N(ISNUMBER(yVals" & iPT & ")),1),IF(MMULT(N(ISNUMBER(xVals" & iPT & ")),1),xVals" & iPT & "))" & ")"
'    .Names.Add Name:="xValsHighArray" & iPT, RefersToR1C1:= _
'        "=IF(MMULT(N(xVals" & iPT & ">=TempHigh" & iPT & "),1),IF(MMULT(N(ISNUMBER(yVals" & iPT & ")),1),IF(MMULT(N(ISNUMBER(xVals" & iPT & ")),1),xVals" & iPT & "))" & ")"
'    .Names.Add Name:="xValsMidArray" & iPT, RefersToR1C1:= _
'        "=IF(MMULT(N(xVals" & iPT & ">=TempLow" & iPT & "),1),IF(MMULT(N(xVals" & iPT & "<TempHigh" & iPT & "),1),IF(MMULT(N(ISNUMBER(yVals" & iPT & ")),1),IF(MMULT(N(ISNUMBER(xVals" & iPT & ")),1),xVals" & iPT & "))" & "))"

'    .Names.Add Name:="RhoValsAlowArray" & iPT, RefersToR1C1:= _
'        "=IF(MMULT(N(xVals" & iPT & "<TempHigh" & iPT & "),1),xValsISNUMBERarray" & iPT & ")"
'    .Names.Add Name:="RhoValsAhighArray" & iPT, RefersToR1C1:= _
'        "=IF(MMULT(N(xVals" & iPT & ">=TempHigh" & iPT & "),1),xValsISNUMBERarray" & iPT & ")"
'    .Names.Add Name:="RhoValsAmidArray" & iPT, RefersToR1C1:= _
'        "=IF(MMULT(N(xVals" & iPT & ">=TempLow" & iPT & "),1),IF(MMULT(N(xVals" & iPT & "<TempHigh" & iPT & "),1),xValsISNUMBERarray" & iPT & "))"
   End With
End Sub

Sub FormulasAllSumryData2(strBasePost As String)
'  Called by
   '  ModelSumry
   '  NormalizeAnnual
'  Calls FormatStdResiduals

   Dim strUncert As String
   Dim strFSUfactor As String
   Dim dblMonths As Double
   Dim dblA As Double
   Dim dblB As Double
   Dim dblC As Double
   Dim intnPoints As Integer
   Dim iRows As Integer
   Dim strWSperiod As String

   iPT = 1
   With rngFirstRegressEqn(1)
      .Offset(12, 0).FormulaR1C1 = "=DEVSQ(yValsModeled" & iPT & ")/(R4C/(nPoints" & iPT & "-nParams" & iPT & "))"
      .Offset(13, 0).Formula = "=AVERAGE(IF(MMULT(N(ISNUMBER(yVals" & iPT & ")),1),yVals" & iPT & "))" 'Average Y-value
      .Offset(14, 0).Formula = "=AVERAGE(IF(MMULT(N(ISNUMBER(xVals" & iPT & ")),1),xVals" & iPT & "))" 'Average X-value
      .Offset(18, 0).FormulaR1C1 = "=COUNT(yVals" & iPT & ")"
      .Offset(2, 0).FormulaR1C1 = "=SQRT(R[-1]C/(nPoints" & iPT & "- nParams" & iPT & "))" 'RMSE
      .Offset(3, 0).Formula = "= 1 - (SUM(MMULT(N(Residuals" & iPT & "^2),1))) / (SUM(MMULT(N((yVals" & iPT & "-Yavg" & iPT & ")^2),1)))" 'R-squared
      
      .Offset(4, 0).FormulaArray = "=SQRT(SUM(Residuals" & iPT & "^2)/(COUNT(yVals" & iPT & ")-nParams" & iPT & "))/AVERAGE(yVals" & iPT & ")"  'CV(RMSE)
      
      intnPoints = .Offset(18, 0).Value
      dblMonths = intnPoints / (365 / (Range("B41").Value - Range("B40").Value) / 12)
      dblA = -0.00024
      dblB = 0.03535
      dblC = 1.00286
      If strNrmlzBillingData = "NrmlzBillingData" Then
         '         dblMonths = Evaluate(ActiveSheet.Names("nPoints" & iPT).Value)
         dblMonths = .Offset(18, 0).Value
         dblA = -0.00022
         dblB = 0.03306
         dblC = 0.94054
      End If
      strFSUfactor = "(" & dblA & "*" & dblMonths & "^2 + " & dblB & "*" & dblMonths & " + " & dblC & ")"
      .Offset(5, 0).FormulaR1C1 = "=tStat" & iPT & "/ABS(Fsave) * " & strFSUfactor & " * CVRMSE" & iPT & "*(nPoints" & iPT & "/" & strBasePost & "Sumry" & strMV_DaytypeOrOccupancy & gsFuel & "!nprime" & iPT & "*(1+2/" & strBasePost & "Sumry" & strMV_DaytypeOrOccupancy & gsFuel & "!nprime" & iPT & ")*1/nNewAll" & iPT & ")^0.5"  'Fractional Savings Uncertainty
      .Offset(5, 1).FormulaR1C1 = "="" assuming "" & TEXT(nNewAll" & iPT & ",""0"") & "" post points"""
      .Offset(6, 0).FormulaR1C1 = "=TEXT(Fsave" & ",""0.0%"") & "" ± "" & TEXT(R[-1]C*Fsave" & ",""0.0%"")"   'Savings Range
      '        .Offset(7, 0).FormulaR1C1 = "=SUM(Residuals" & iPT & ")/SUM(yVals" & iPT & ")"   'Net Determination Bias
      
      If sModel = gcsMeanModel Then
         .Offset(15, 0).FormulaArray = "=SQRT(R[-14]C/(nPoints" & iPT & "-nParams" & iPT & "))"
      Else
         .Offset(15, 0).FormulaArray = "=STEYX(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & ")),yVals" & iPT & ",""""),IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & ")),xVals" & iPT & ",""""))"
      End If
      
      .Offset(16, 0).FormulaR1C1 = "=SteyX" & iPT & " / Yavg" & iPT & ""
      '***NOTE that autocorrelation coefficient is only calculated correctly for time-ordered data.
      If strNrmlzBillingData = "NrmlzBillingData" Then
         .Offset(17, 0).FormulaR1C1 = 0  ' autocorrelation coefficient = 0 for monthly billing data.
      Else
         .Offset(17, 0).FormulaR1C1 = "=SQRT(RSQ(RhoValsA" & iPT & ",RhoValsB" & iPT & "))"
      End If
      .Offset(19, 0).FormulaR1C1 = "=MAX(1,nPoints" & iPT & "*(1-rho_" & iPT & ")/(1+rho_" & iPT & "))"
      .Offset(20, 0).FormulaR1C1 = "=TINV(1-ConfLvl,max(2,nPrime" & iPT & "-nParams" & iPT & "))"
      If .Offset(-1, 0) = "2p" Then
         .Offset(21, 0).FormulaR1C1 = "=InterceptAll" & iPT & "/R[-11]C"
         .Offset(22, 0).FormulaR1C1 = "=SlopeAll" & iPT & "/R[-11]C"
      End If
      .Offset(23, 0).FormulaR1C1 = "=DEVSQ(xVals" & iPT & ")"
      .Offset(24, 0).FormulaR1C1 = "=STDEV(Residuals" & iPT & ")"
      '        .Offset(25, 0).FormulaR1C1 = "=SUM(pt" & iPT & "Field02)"
      .Offset(25, 0).FormulaR1C1 = "=yAvg" & iPT & "*nPoints" & iPT

   End With
    
   If Left(ActiveSheet.Name, 5) <> "Nrmlz" Then
      With rngResidsNorm(iPT)
         ' Formula for residual divided by Average Y
         .FormulaR1C1 = "=RC[-4]/yAvg" & iPT
         .Locked = True
         .Offset(-1, 0).Cells(1).Value = "ResidualNorm"
         .NumberFormat = "0.00"
         .EntireColumn.ColumnWidth = 13
      End With
      ActiveSheet.Calculate
      
      If strNrmlzBillingData <> "NrmlzBillingData" Then
         With rngModeledData(1)
            .Offset(1, 0).Resize(.Rows.Count - 1, 1).Formula = .Offset(1, 0).Resize(.Rows.Count - 1, 1).Value
         End With
         With rngResids(iPT)
            .Offset(1, 0).Resize(.Rows.Count - 1, 1).Formula = .Offset(1, 0).Resize(.Rows.Count - 1, 1).Value
         End With
         With rngResidsNorm(iPT)
            .Offset(1, 0).Resize(.Rows.Count - 1, 1).Formula = .Offset(1, 0).Resize(.Rows.Count - 1, 1).Value
         End With
      End If
      
      ReDim rngResidsStd(1 To iPT)
      iRows = ContinuousRows(rngResidsNorm(iPT).Cells(1, 1).Offset(0, -7))
      Set rngResidsStd(iPT) = rngResidsNorm(iPT).Offset(0, 5)
      strWSperiod = strBasePost & "By" & strMV_DaytypeOrOccupancy & gsFuel
      With rngResidsStd(iPT)
         .NumberFormat = "0.00"
         'Formula for standardized residuals: residual divided by the standard error, using the standard error for that portion of the regression.
         strUncert = "=RC[-9]/"
         strUncert = strUncert & "MAX(0.0000000000001,IF(OR(ModelType" & strBasePost & "=""2p"",ModelType" & strBasePost & "=""1P Mean"")," & Chr(10) & ""
         strUncert = strUncert & "INDIRECT(""" & strWSperiod & "!RMSEAll"" & nPT),"
         strUncert = strUncert & Chr(10) & "IF(RC4<=INDIRECT(""" & strWSperiod & "!TempLow"" & nPT),INDIRECT(""" & strWSperiod & "!RMSELow"" & nPT),"
         strUncert = strUncert & Chr(10) & "IF(RC4>=INDIRECT(""" & strWSperiod & "!TempHigh"" & nPT),INDIRECT(""" & strWSperiod & "!RMSEHigh"" & nPT),"
         strUncert = strUncert & Chr(10) & "INDIRECT(""" & strWSperiod & "!RMSEMid"" & nPT)))))"
         .FormulaR1C1 = strUncert
         .Offset(-1, 0).Cells(1).Value = "Std Resid"
         ActiveSheet.Calculate
         .Offset(1, 0).Resize(.Rows.Count - 1, 1).Formula = .Offset(1, 0).Resize(.Rows.Count - 1, 1).Value
      End With
      Call FormatStdResiduals(rngResidsStd(iPT).Resize(iRows))
   End If
   
   '   Set rngFirstRegEqn = Nothing
   '   Set rngResidsStd = Nothing
End Sub 'FormulasAllSumryData2

Sub FormulasLowData()
    With rngFirstRegressEqn(iPT)
        .Offset(10, 1).FormulaR1C1 = "=SteYXlow" & iPT & "*SQRT(1/nPrimeLow" & iPT & "+xAvgLow" & iPT & "^2/DevSqXlow" & iPT & ")"
        .Offset(11, 1).FormulaR1C1 = "=SteYXlow" & iPT & "*SQRT(1/DevSqXlow" & iPT & ")"
        
'        .Offset(13, 1).Formula = "=AVERAGE(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & "<TempLow" & iPT & "),yVals" & iPT & ",""""))"
'        .Offset(14, 1).Formula = "=AVERAGE(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & "<TempLow" & iPT & "),xVals" & iPT & ",""""))"
        .Offset(13, 1).Formula = "=AVERAGE(yValsLowArray" & iPT & ")"
        .Offset(14, 1).Formula = "=AVERAGE(xValsLowArray" & iPT & ")"
        
'        .Offset(15, 1).FormulaArray = _
            "=STEYX(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & "<TempLow" & iPT & "),yVals" & iPT & ",""""),IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & "<TempLow" & iPT & "),xVals" & iPT & ",""""))"
        .Offset(15, 1).Formula = "=STEYX(yValsLowArray" & iPT & ",xValsLowArray" & iPT & ")"
        
        .Offset(16, 1).FormulaR1C1 = "=SteyXlow" & iPT & " / YavgLow" & iPT & ""
'***NOTE that autocorrelation coefficient is only calculated correctly for time-ordered data.
        If strNrmlzBillingData = "NrmlzBillingData" Then
            .Offset(17, 1).FormulaR1C1 = 0  'autocorrelation coefficient = 0 for monthly billing data.
        Else
        
'            .Offset(17, 1).FormulaArray = "=SQRT(RSQ(IF(xValsA" & iPT & "<TempLow" & iPT & ",RhoValsA" & iPT & ",""""),IF(xValsA" & iPT & "<TempLow" & iPT & ",RhoValsB" & iPT & ","""")))"
            .Offset(17, 1).FormulaArray = "=ABS(CORREL(IF(xValsA" & iPT & "<TempLow" & iPT & ",RhoValsA" & iPT & ",""""),IF(xValsA" & iPT & "<TempLow" & iPT & ",RhoValsB" & iPT & ","""")))"
        End If
'        .Offset(18, 1).FormulaArray = "=SUM(IF(xVals" & iPT & "<TempLow" & iPT & ",1,0))"
        .Offset(18, 1).FormulaR1C1 = "=COUNTIF(xVals" & iPT & ",""<"" & TempLow" & iPT & ")"
        
'***If only 2 points below a change point, there is no uncertainty.  Set the Standard Error the same as above the change point to get reasonable uncertainty.
        If strNrmlzBillingData = "NrmlzBillingData" And .Offset(18, 1).Value < 3 Then
            .Offset(15, 1).FormulaR1C1 = "=RC[2]"
        End If
        .Offset(19, 1).FormulaR1C1 = "=MAX(1,nLow" & iPT & "*(1-RhoLow" & iPT & ")/(1+RhoLow" & iPT & "))"
        .Offset(20, 1).FormulaR1C1 = "=TINV(1-ConfLvl,max(2,nPrimeLow" & iPT & "-nParamsLow" & iPT & "))"
        .Offset(21, 1).FormulaR1C1 = "=InterceptLow" & iPT & "/R[-11]C"
        .Offset(22, 1).FormulaR1C1 = "=SlopeLow" & iPT & "/R[-11]C"
        
'        .Offset(23, 1).FormulaArray = "=DEVSQ(IF(xVals" & iPT & "<TempLow" & iPT & ",xVals" & iPT & ",""""))"
        .Offset(23, 1).Formula = "=DEVSQ(xValsLowArray" & iPT & ")"
        .Offset(24, 1).FormulaArray = "=STDEV(IF(xVals" & iPT & "<TempLow" & iPT & ",Residuals" & iPT & ",""""))"
        
        .Offset(25, 1).FormulaR1C1 = "=yAvgLow" & iPT & "*nLow" & iPT
    End With
End Sub

Sub FormulasMidData()
    With rngFirstRegressEqn(iPT)
        .Offset(10, 2).FormulaR1C1 = "=SteYXmid" & iPT & "*SQRT(1/nPrimeMid" & iPT & "+ xAvgMid" & iPT & "^2/DevSqXmid" & iPT & ")"
        .Offset(11, 2).FormulaR1C1 = "=SteYXmid" & iPT & "*SQRT(1/DevSqXmid" & iPT & ")"
           
'        .Offset(13, 2).FormulaArray = "=AVERAGE(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">=TempLow" & iPT & ")*(xVals" & iPT & "<TempHigh" & iPT & "),yVals" & iPT & ",""""))"
'        .Offset(14, 2).FormulaArray = "=AVERAGE(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">=TempLow" & iPT & ")*(xVals" & iPT & "<TempHigh" & iPT & "),xVals" & iPT & ",""""))"
        .Offset(13, 2).Formula = "=AVERAGE(yValsMidArray" & iPT & ")"
        .Offset(14, 2).Formula = "=AVERAGE(xValsMidArray" & iPT & ")"
        
'        .Offset(15, 2).FormulaArray = _
'            "=STEYX(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">=TempLow" & iPT & ")*(xVals" & iPT & "<TempHigh" & iPT & "),yVals" & iPT & ",""""),IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">=TempLow" & iPT & ")*(xVals" & iPT & "<TempHigh" & iPT & "),xVals" & iPT & ",""""))"
        .Offset(15, 2).Formula = "=STEYX(yValsMidArray" & iPT & ",xValsMidArray" & iPT & ")"
        
        .Offset(16, 2).FormulaR1C1 = "=SteyXmid" & iPT & " / yAvgMid" & iPT & ""
'***NOTE that autocorrelation coefficient is only calculated correctly for time-ordered data.
        If strNrmlzBillingData = "NrmlzBillingData" Then
            .Offset(17, 2).FormulaR1C1 = 0  'autocorrelation coefficient = 0 for monthly billing data.
        Else
            .Offset(17, 2).FormulaArray = "=ABS(CORREL(IF((xValsA" & iPT & ">=TempLow" & iPT & ")*(xValsA" & iPT & "<TempHigh" & iPT & "),RhoValsA" & iPT & ",""""),IF((xValsA" & iPT & ">=TempLow" & iPT & ")*(xValsA" & iPT & "<TempHigh" & iPT & "),RhoValsB" & iPT & ","""")))"
        End If
'        .Offset(18, 2).FormulaArray = "=SUM(IF((xVals" & iPT & ">=TempLow" & iPT & ")*(xVals" & iPT & "<TempHigh" & iPT & "),1,0))"
        .Offset(18, 2).FormulaR1C1 = "=COUNTIFS(xVals" & iPT & ","">="" & TempLow" & iPT & ",xVals" & iPT & ",""<"" & TempHigh" & iPT & ")"

        .Offset(19, 2).FormulaR1C1 = "=MAX(1,nMid" & iPT & "*(1-RhoMid" & iPT & ")/(1+RhoMid" & iPT & "))"
        .Offset(20, 2).FormulaR1C1 = "=TINV(1-ConfLvl,max(2,nPrimeMid" & iPT & "-nParamsMid" & iPT & "))"
        .Offset(21, 2).FormulaR1C1 = "=InterceptMid" & iPT & "/R[-11]C"
        .Offset(22, 2).FormulaR1C1 = "=SlopeMid" & iPT & "/R[-11]C"
'        .Offset(23, 2).FormulaArray = "=DEVSQ(IF((xVals" & iPT & ">=TempLow" & iPT & ")*(xVals" & iPT & "<TempHigh" & iPT & "),xVals" & iPT & ",""""))"
        .Offset(23, 2).Formula = "=DEVSQ(xValsMidArray" & iPT & ")"
'        .Offset(24, 2).FormulaArray = "=STDEV(IF((xVals" & iPT & ">=TempLow" & iPT & ")*(xVals" & iPT & "<TempHigh" & iPT & "),Residuals" & iPT & ",""""))"
        .Offset(24, 2).FormulaArray = "=STDEV(IF((xVals" & iPT & ">=TempLow" & iPT & ")*(xVals" & iPT & "<TempHigh" & iPT & "),Residuals" & iPT & ",""""))"
        .Offset(25, 2).FormulaR1C1 = "=yAvgMid" & iPT & "*nMid" & iPT
    End With
End Sub

Sub FormulasHighData()
    With rngFirstRegressEqn(iPT)
        .Offset(10, 3).FormulaR1C1 = "=SteYXhigh" & iPT & "*SQRT(1/nPrimeHigh" & iPT & "+ xAvgHigh" & iPT & "^2/DevSqXhigh" & iPT & ")"
        .Offset(11, 3).FormulaR1C1 = "=SteYXhigh" & iPT & "*SQRT(1/DevSqXhigh" & iPT & ")"
           
'        .Offset(13, 3).FormulaArray = "=AVERAGE(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">=TempHigh" & iPT & "),yVals" & iPT & ",""""))"
'        .Offset(14, 3).FormulaArray = "=AVERAGE(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">=TempHigh" & iPT & "),xVals" & iPT & ",""""))"
        .Offset(13, 3).Formula = "=AVERAGE(yValsHighArray" & iPT & ")"
        .Offset(14, 3).Formula = "=AVERAGE(xValsHighArray" & iPT & ")"
        
'        .Offset(15, 3).FormulaArray = _
'            "=STEYX(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">=TempHigh" & iPT & "),yVals" & iPT & ",""""),IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">=TempHigh" & iPT & "),xVals" & iPT & ",""""))"
        .Offset(15, 3).Formula = "=STEYX(yValsHighArray" & iPT & ",xValsHighArray" & iPT & ")"
        
        .Offset(16, 3).FormulaR1C1 = "=SteyXhigh" & iPT & " / yAvgHigh" & iPT & ""
'***NOTE that autocorrelation coefficient is only calculated correctly for time-ordered data.
        If strNrmlzBillingData = "NrmlzBillingData" Then
            .Offset(17, 3).FormulaR1C1 = 0  'autocorrelation coefficient = 0 for monthly billing data.v
        Else
            .Offset(17, 3).FormulaArray = "=ABS(CORREL(IF(xValsA" & iPT & ">=TempHigh" & iPT & ",RhoValsA" & iPT & ",""""),IF(xValsA" & iPT & ">=TempHigh" & iPT & ",RhoValsB" & iPT & ","""")))"
        End If
'        .Offset(18, 3).FormulaArray = "=SUM(IF(xVals" & iPT & ">=TempHigh" & iPT & ",1,0))"
        .Offset(18, 3).FormulaR1C1 = "=COUNTIF(xVals" & iPT & ","">="" & TempHigh" & iPT & ")"
'***If only 2 points above a change point, there is no uncertainty.  Set the Standard Error the same as below the change point to get reasonable uncertainty.
        If strNrmlzBillingData = "NrmlzBillingData" And .Offset(18, 3).Value < 3 Then
            .Offset(15, 3).FormulaR1C1 = "=RC[-2]"
        End If
        .Offset(19, 3).FormulaR1C1 = "=MAX(1,nHigh" & iPT & "*(1-RhoHigh" & iPT & ")/(1+RhoHigh" & iPT & "))"
        .Offset(20, 3).FormulaR1C1 = "=TINV(1-ConfLvl,max(2,nPrimeHigh" & iPT & "-nParamsHigh" & iPT & "))"
        .Offset(21, 3).FormulaR1C1 = "=InterceptHigh" & iPT & "/R[-11]C"
        .Offset(22, 3).FormulaR1C1 = "=SlopeHigh" & iPT & "/R[-11]C"
'        .Offset(23, 3).FormulaArray = "=DEVSQ(IF(xVals" & iPT & ">=TempHigh" & iPT & ",xVals" & iPT & ",""""))"
        .Offset(23, 3).Formula = "=DEVSQ(xValsHighArray" & iPT & ")"
        .Offset(24, 3).FormulaArray = "=STDEV(IF(xVals" & iPT & ">=TempHigh" & iPT & ",Residuals" & iPT & ",""""))"
        .Offset(25, 3).FormulaR1C1 = "=yAvgHigh" & iPT & "*nHigh" & iPT
    End With
End Sub

Sub FormulasChgPtModels2()
   'Formula for Prediction half-interval, using regression prediction intervals
   With rngUncertIntervals(iPT)
      'Prediction Intervals
      .FormulaR1C1 = _
         "=IF(xVal" & iPT & "<TempLow" & iPT & ",tStatLow" & iPT & "*SteyXlow" & iPT & "*SQRT(1+1/nLow" & iPT & "+(xVal" & iPT & "-xAvgLow" & iPT & ")^2/DevSqXlow" & iPT & "),IF(xVal" & iPT & "<TempHigh" & iPT & ",tStatMid" & iPT & "*SteyXmid" & iPT & "*SQRT(1+1/nMid" & iPT & "+(xVal" & iPT & "-xAvgMid" & iPT & ")^2/DevSqXmid" & iPT & "),tStatHigh" & iPT & "*SteyXhigh" & iPT & "*SQRT(1+1/nHigh" & iPT & "+(xVal" & iPT & "-xAvgHigh" & iPT & ")^2/DevSqXhigh" & iPT & ")))"
      'Regression Confidence Intervals
      '        .FormulaR1C1 = _
      '        "=IF(xVal<TempLow,tStatLow*SteyXlow*SQRT(1/nLow+(xVal-xAvgLow)^2/DevSqXlow),IF(xVal<TempHigh,tStatMid*SteyXmid*SQRT(1/nMid+(xVal-xAvgMid)^2/DevSqXmid),tStatHigh*SteyXhigh*SQRT(1/nHigh+(xVal-xAvgHigh)^2/DevSqXhigh)))"
      .Locked = True
      .Offset(-1, 0).Cells(1).Value = "Prediction half-interval"
      .NumberFormat = "0.00"
      If strNrmlzBillingData <> "NrmlzBillingData" Then
         .Offset(1, 0).Resize(.Rows.Count - 1, 1).Formula = .Offset(1, 0).Resize(.Rows.Count - 1, 1).Value
      End If
   End With
   Call rngModelMinMax
   Call ModelChtPoints
End Sub

Sub rngModelMinMax()
   With rngModelMin(iPT)
      .FormulaR1C1 = "=RC[-3]-RC[-1]"
      .Offset(-1, 0).Cells(1).Value = "Min Modeled"
      .NumberFormat = "0.00"
      If strNrmlzBillingData <> "NrmlzBillingData" Then
         .Offset(1, 0).Resize(.Rows.Count - 1, 1).Formula = .Offset(1, 0).Resize(.Rows.Count - 1, 1).Value
      End If
   End With
   With rngModelMax(iPT)
      .FormulaR1C1 = "=RC[-4]+RC[-2]"
      .Offset(-1, 0).Cells(1).Value = "Max Modeled"
      .NumberFormat = "0.00"
      If strNrmlzBillingData <> "NrmlzBillingData" Then
         .Offset(1, 0).Resize(.Rows.Count - 1, 1).Formula = .Offset(1, 0).Resize(.Rows.Count - 1, 1).Value
      End If
   End With
End Sub

Sub ModelChtPoints(Optional sModel As String)
    Dim iCol As Integer
    Dim rngFirst As Range
    Dim strFormula As String
    
'    iptName = 1 * Right(ActiveSheet.PivotTables(iPT).Name, Len(ActiveSheet.PivotTables(iPT).Name) - 6)
    iCol = ActiveSheet.PivotTables("ptECAM" & iPT).TableRange1.Cells(1, 1).Offset(0, 10).Column
    Set rngFirst = Cells(9, iCol)

    rngFirst.Offset(0, 0).FormulaR1C1 = "=MIN(pt" & iPT & "Field01)"
    rngFirst.Offset(1, 0).FormulaR1C1 = "=IF(ISNUMBER(TempLow" & iPT & "),TempLow" & iPT & ",R[-1]C)"
    rngFirst.Offset(3, 0).FormulaR1C1 = "=MAX(pt" & iPT & "Field01)"
    rngFirst.Offset(2, 0).FormulaR1C1 = "=IF(ISNUMBER(TempHigh" & iPT & "),TempHigh" & iPT & ",R[1]C)"
'    Range(rngFirst.Offset(0, 1), rngFirst.Offset(3, 1)).FormulaR1C1 = _
'        "=IF(RC[-1]<TempLow" & iPT & ",InterceptLow" & iPT & "+SlopeLow" & iPT & "*RC[-1],IF(RC[-1]<TempHigh" & iPT & ",InterceptMid" & iPT & "+SlopeMid" & iPT & "*RC[-1],InterceptHigh" & iPT & "+SlopeHigh" & iPT & "*RC[-1]))"
    If sModel = gcsMeanModel Then
        strFormula = "=YAvg" & iPT
    Else
        strFormula = "=IF(R2C[-10]=""2P"",InterceptAll" & iPT & "+SlopeAll" & iPT & "*RC[-1],"
        strFormula = strFormula & "IF(RC[-1]<TempLow" & iPT & ",InterceptLow" & iPT & "+SlopeLow" & iPT & "*RC[-1],IF(RC[-1]<TempHigh" & iPT & ",InterceptMid" & iPT & "+SlopeMid" & iPT & "*RC[-1],InterceptHigh" & iPT & "+SlopeHigh" & iPT & "*RC[-1])))"
    End If
    Range(rngFirst.Offset(0, 1), rngFirst.Offset(3, 1)).FormulaR1C1 = strFormula
    Set rngFirst = Nothing
End Sub

Sub FormulasFormat()
    With rngFirstRegressEqn(iPT)
        Range(.Offset(0, 1), .Offset(0, 3)).NumberFormat = "0.00" 'Change Point Value
        Range(.Offset(1, 0), .Offset(1, 3)).NumberFormat = "#,##0" 'Residuals squared
        Range(.Offset(2, 0), .Offset(2, 3)).NumberFormat = "#,##0.00" 'RMSE
        Range(.Offset(3, 0), .Offset(3, 3)).NumberFormat = "0.000" 'R-squared
        Range(.Offset(4, 0), .Offset(4, 3)).NumberFormat = "0.0%" 'CV(RMSE)
        Range(.Offset(5, 0), .Offset(5, 3)).NumberFormat = "0.00" 'Fractional Savings Uncertainty
        Range(.Offset(6, 0), .Offset(6, 3)).NumberFormat = "General"  'Savings Range
        Range(.Offset(7, 0), .Offset(7, 3)).NumberFormat = "0.000%"  'Net Determination Bias
'        Range(.Offset(8, 0), .Offset(8, 3)).NumberFormat = "0.000" 'Intercept
'        Range(.Offset(9, 0), .Offset(9, 3)).NumberFormat = "0.000" 'Slope
        Range(.Offset(10, 0), .Offset(10, 3)).NumberFormat = "0.000" 'Standard Error of the Intercept
        Range(.Offset(11, 0), .Offset(11, 3)).NumberFormat = "0.000" 'Standard Error of the Slope
        Range(.Offset(12, 0), .Offset(12, 3)).NumberFormat = "0.0" 'F-statistic
        Range(.Offset(13, 0), .Offset(13, 3)).NumberFormat = "0.000" 'Average Y-value
        Range(.Offset(14, 0), .Offset(14, 3)).NumberFormat = "0.000" 'Average X-value
        Range(.Offset(15, 0), .Offset(15, 3)).NumberFormat = "0.000" 'Standard Error
        Range(.Offset(16, 0), .Offset(16, 3)).NumberFormat = "0.0%" 'Standard Error, % of Avg.
'***NOTE that autocorrelation coefficient is only calculated correctly for time-ordered data.
        Range(.Offset(17, 0), .Offset(17, 3)).NumberFormat = "0.000" 'Autocorrelation coefficient
        Range(.Offset(18, 0), .Offset(18, 3)).NumberFormat = "0" 'Count of Points
        Range(.Offset(19, 0), .Offset(19, 3)).NumberFormat = "0" 'Count of Points, Adjusted for Autocorrel.
        Range(.Offset(20, 0), .Offset(20, 3)).NumberFormat = "0.000" 'Critical t-statistic
        Range(.Offset(21, 0), .Offset(21, 3)).NumberFormat = "0.000" 'Intercept t-statistic
        Range(.Offset(22, 0), .Offset(22, 3)).NumberFormat = "0.000" 'Slope t-statistic
        Range(.Offset(23, 0), .Offset(23, 3)).NumberFormat = "#,##0.0" 'Sum squared diffs. X-Xavg
        Range(.Offset(24, 0), .Offset(24, 3)).NumberFormat = "0.000" 'Standard Dev. of Residuals
        Range(.Offset(25, 0), .Offset(25, 3)).NumberFormat = "#,##0" 'Total Y-values
    End With
End Sub

Sub FormulasFormat1Column()
'  This is the same as FormulasFormat but only does the first column, e.g. the total model.
    With rngFirstRegressEqn(iPT)
        .Offset(0, 1).NumberFormat = "0.00" 'Change Point Value
        .Offset(1, 0).NumberFormat = "#,##0" 'Residuals squared
        .Offset(2, 0).NumberFormat = "#,##0.00" 'RMSE
        .Offset(3, 0).NumberFormat = "0.000" 'R-squared
        .Offset(4, 0).NumberFormat = "0.0%" 'CV(RMSE)
        .Offset(5, 0).NumberFormat = "0.00" 'Fractional Savings Uncertainty
        .Offset(6, 0).NumberFormat = "General"  'Savings Range
        .Offset(7, 0).NumberFormat = "0.000%"  'Net Determination Bias
'        .Offset(8, 0).NumberFormat = "0.000" 'Intercept
'        .Offset(9, 0).NumberFormat = "0.000" 'Slope
        .Offset(10, 0).NumberFormat = "0.000" 'Standard Error of the Intercept
        .Offset(11, 0).NumberFormat = "0.000" 'Standard Error of the Slope
        .Offset(12, 0).NumberFormat = "0.0" 'F-statistic
        .Offset(13, 0).NumberFormat = "0.000" 'Average Y-value
        .Offset(14, 0).NumberFormat = "0.000" 'Average X-value
        .Offset(15, 0).NumberFormat = "0.000" 'Standard Error
        .Offset(16, 0).NumberFormat = "0.0%" 'Standard Error, % of Avg.
'***NOTE that autocorrelation coefficient is only calculated correctly for time-ordered data.
        .Offset(17, 0).NumberFormat = "0.000" 'Autocorrelation coefficient
        .Offset(18, 0).NumberFormat = "0" 'Count of Points
        .Offset(19, 0).NumberFormat = "0" 'Count of Points, Adjusted for Autocorrel.
        .Offset(20, 0).NumberFormat = "0.000" 'Critical t-statistic
        .Offset(21, 0).NumberFormat = "0.000" 'Intercept t-statistic
        .Offset(22, 0).NumberFormat = "0.000" 'Slope t-statistic
        .Offset(23, 0).NumberFormat = "#,##0.0" 'Sum squared diffs. X-Xavg
        .Offset(24, 0).NumberFormat = "0.000" 'Standard Dev. of Residuals
        .Offset(25, 0).NumberFormat = "#,##0" 'Total Y-values
    End With
End Sub 'FormulasFormat1column
