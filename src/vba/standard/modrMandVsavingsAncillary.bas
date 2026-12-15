Attribute VB_Name = "modrMandVsavingsAncillary"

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

Sub ModelProjection(strBasePost As String, Optional strAutomate As Variant = "Manual")
'      Calls PrepRegressRanges 'Sets VBA names for cells and ranges
'       Calls StdErrorCalcsLow based on IF statement
'       Calls StdErrorCalcsMid based on IF statement
'       Calls StdErrorCalcsHigh based on IF statement

   
   On Error GoTo ErrorHandler
   Const csProc As String = "ModelProjection"
   Dim strModelType() As String
   Dim WS As Worksheet
   Dim strFormula2p As String
   Dim strFormula As String
   Dim rngFirstBaseRegressEqn() As Range
   Dim rng As Range
   Dim rngComboCats As Range
   Dim iCol As Integer
   Dim strModelTypePeriod As String
   
   Dim strWSmodel As String
   Dim strWSmodelSumry As String
   Dim WSmodel As Worksheet
   Dim bAllowNeg As Boolean
   
   If gcbDebug = True Then Debug.Print "ModelProjection", strBasePost
   strMV_DaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
   strWSmodel = strBasePost & "By" & strMV_DaytypeOrOccupancy & gsFuel
   strWSperiod = strWSmodel
   strWSsavings = "SavingsBy" & strMV_DaytypeOrOccupancy & gsFuel
   strWSmodelSumry = strBasePost & "Sumry" & strMV_DaytypeOrOccupancy & gsFuel
   ' Added to use for Normalizations
   strModelTypePeriod = "ModelType" & Left(strBasePost, 4)
   ' End of Added to use for Normalizations
    
   Set WSmodel = Worksheets(strWSmodel)
   iRowMandVPT = Evaluate(ActiveWorkbook.Names("iRowMandVPT").Value)
    
   nPivots = WSmodel.PivotTables.Count
   ReDim strModelType(nPivots)
   ReDim rngFirstBaseRegressEqn(nPivots)
   Call PrepRegressRanges 'Sets VBA names for cells and ranges
    
'   ActiveSheet.Names.Add "Dtypes1", RefersToR1C1:="=OFFSET(" & ActiveSheet.Name & "!XVals1,0,-1)"
   ActiveSheet.Names.Add "Dtypes1", RefersToR1C1:="=INDEX(DateTimes" & iPT & ":xVals" & iPT & ",,2)"
   '   ActiveSheet.Names.Add "rngDaysInPeriod", RefersToR1C1:="=OFFSET(" & ActiveSheet.Name & "!pt1FirstDataCell,1,3," & strWSsavings & "!pt1NumRows-1,1)"
    
   WSmodel.Activate
   For iPT = 1 To nPivots
      Set rngFirstBaseRegressEqn(iPT) = Evaluate(WSmodel.Names("pt" & iPT & "FirstDataCell").RefersTo).Offset(-36, 0)
      strModelType(iPT) = rngFirstBaseRegressEqn(iPT).Offset(-1, 0).Value
        
      Set rngFirstDataCell(iPT) = Evaluate(ActiveSheet.Names("pt" & iPT & "FirstDataCell").RefersTo)
      Set rngFirstRegressEqn(iPT) = rngFirstDataCell(iPT).Offset(-36, 0)
      
      If (1 * Left(strModelType(iPT), 1)) >= 3 Then Call StdErrorCalcsLow
      If (1 * Left(strModelType(iPT), 1)) >= 5 Then Call StdErrorCalcsMid
      If (1 * Left(strModelType(iPT), 1)) >= 3 Then Call StdErrorCalcsHigh
      If strMV_FormulasToValues = "Yes" Then
          Set rng = rngFirstRegressEqn(iPT)
          Range(rng, rng.Offset(15, 3)).FormulaR1C1 = Range(rng, rng.Offset(15, 3)).Value
      End If
   Next iPT
    
   iPT = 1
    
   iRowsVer = 65528
   If Val(Val(Application.Version)) >= 12 Then
      If InCompatibilityMode = False Then iRowsVer = gclngXLMaxRows '999990
   End If
    
'   Set WS = Worksheets("Data")
'   Set rng = WS.Range(WS.Range("C6"), WS.Range("C6").End(xlToRight))
'   Set rngComboCats = rng.Find("ComboCats")
'   Set rng = WS.Range(WS.Range("C6"), WS.Range("C" & iRowsVer).End(xlUp))
    
   Worksheets(strWSmodelSumry).Activate
   
   ActiveSheet.Names.Add "nPT", RefersToR1C1:="=1+(MATCH(RC3," & strWSmodel & "!R36C3:R36C2000,0)-1)/iColsPerPT"
'   If SheetExists(strWSmodel) Then ActiveSheet.Names.Add "ModelType" & strBasePost, RefersToR1C1:="=OFFSET(" & strWSmodel & "!R2C3,0,(nPT-1)*iColsPerPT,1,1)"
'   If SheetExists(strWSmodel) Then ActiveSheet.Names.Add "ModelType" & strBasePost & "Rng", RefersTo:=WSmodel.UsedRange.Rows(2)
'   If SheetExists(strWSmodel) Then ActiveSheet.Names.Add "ModelType" & strBasePost, RefersTo:="=INDEX(ModelType" & strBasePost & "Rng,1,2+(nPT-1)*iColsPerPT)"
   If SheetExists(strWSmodel) Then ActiveSheet.Names.Add strWSmodelSumry & "!ModelType" & strBasePost, RefersTo:="=INDEX(" & strWSmodel & "!R2C3:R2C2000,1,1+(nPT-1)*iColsPerPT)"
   
   If NameExists(gcsAllowMdlNegName) Then
      bAllowNeg = Evaluate(ActiveWorkbook.Names(gcsAllowMdlNegName).Value)
   End If
 
   If bAllowNeg Then
        strFormula = "="
   Else
        strFormula = "=MAX(0,"
   End If
   strFormula = strFormula & " IF(OR(" & strModelTypePeriod & "=""2p""," & strModelTypePeriod & "=""1P Mean"")," & Chr(10)
   strFormula = strFormula & "INDIRECT(""" & strWSmodel & "!InterceptAll""&nPT)+INDIRECT(""" & strWSmodel & "!SlopeAll""&nPT)*RC4," & Chr(10)
   strFormula = strFormula & "IF(RC4<=INDIRECT(""" & strWSmodel & "!TempLow""&nPT),INDIRECT(""" & strWSmodel & "!InterceptLow""&nPT)+INDIRECT(""" & strWSmodel & "!SlopeLow""&nPT)*RC4," & Chr(10)
   strFormula = strFormula & "IF(RC4>=INDIRECT(""" & strWSmodel & "!TempHigh""&nPT),INDIRECT(""" & strWSmodel & "!InterceptHigh""&nPT)+INDIRECT(""" & strWSmodel & "!SlopeHigh""&nPT)*RC4," & Chr(10)
   strFormula = strFormula & "INDIRECT(""" & strWSmodel & "!InterceptMid""&nPT)+INDIRECT(""" & strWSmodel & "!SlopeMid""&nPT)*RC4)))"
   If Not bAllowNeg Then
        strFormula = strFormula & ")"
   End If
   
With rngModeledData(1)
      ' Formula for adjusted modeled value (e.g. projected baseline)
      .FormulaR1C1 = strFormula
      .Locked = True
      .Cells(0).Value = "Modeled"
      .NumberFormat = "#,##0"
'      ActiveSheet.Calculate
'      .Offset(1, 0).Resize(.Rows.Count - 1, 1).Formula = .Offset(1, 0).Resize(.Rows.Count - 1, 1).Value
   End With
    
ProcExit:
   On Error Resume Next
   'Set rngFirstBaseRegressEqn() = Nothing
   Set WS = Nothing
   Set rng = Nothing
   Set rngComboCats = Nothing
   Set WSmodel = Nothing

   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   '    If Err.Number = 1004 Then
   '        MsgBox "You must be on a sheet with a chart to use this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
   '    Else
   Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
   '    End If
   Resume ProcExit
   Resume
End Sub 'ModelProjection

Sub TestSummarizeAnnualMonthly()
    Call SummarizeAnnualMonthly("BaseMonthly")
End Sub

Sub SummarizeAnnualMonthly(strPeriod As String)
'gh October 2015 added error handling
On Error GoTo ErrorHandler
    Const csProc As String = "SummarizeAnnualMonthly"
    Dim WS As Worksheet

    Set WS = Worksheets("Data")
    
'    Range("B39").Offset(0, 5).Value = WS.Range("X6").Value
    Range("B39").Offset(0, 5).Value = "Days In Period"
    Range(Range("B40"), Range("B39").End(xlDown)).Offset(0, 5).FormulaR1C1 = "=INDEX(MonthDaysArray,MATCH(TEXT(RC[-5],""mmmm""),MonthsArray,0),2)"

    If strPeriod = "BaseMonthly" Or strPeriod = "BasePostMonthly" Then
        Range("B39").Offset(0, 7).Value = WS.Range("W6").Value & " Baseline"
        Range(Range("B40"), Range("B39").End(xlDown)).Offset(0, 7).FormulaR1C1 = "=RC[-3]*RC[-2]"
        Range(Range("B40"), Range("B39").End(xlDown)).Offset(0, 7).NumberFormat = "#,##0"
'        Range("C16").FormulaR1C1 = "=SUM(R40C8:R51C8)"
    End If

    If strPeriod = "PostMonthly" Or strPeriod = "BasePostMonthly" Then
        Range("B39").Offset(0, 6).Value = WS.Range("W6").Value & " Post"
        Range(Range("B40"), Range("B39").End(xlDown)).Offset(0, 6).FormulaR1C1 = "=RC[-3]*RC[-1]"
        Range(Range("B40"), Range("B39").End(xlDown)).Offset(0, 6).NumberFormat = "#,##0"
'        Range("C17").FormulaR1C1 = "=SUM(R40C7:R51C7)"
    End If

    If strPeriod = "BasePostMonthly" Then
        Range("B39").Offset(0, 8).Value = "Savings"
        Range(Range("B40"), Range("B39").End(xlDown)).Offset(0, 8).FormulaR1C1 = "=RC[-1]-RC[-2]"
'        Range(Range("B40"), Range("B39").End(xlDown)).Offset(0, 8).FormulaR1C1 = "=RC[-2]-RC[-1]"
'        Range(Range("B40").Offset(0, 5), Range("B39").End(xlDown).Offset(0, 8)).NumberFormat = "#,##0"
    End If
    
    Columns("C").ColumnWidth = 22
    Columns("E").ColumnWidth = 12
    

ProcExit:
    On Error Resume Next

    Exit Sub

ErrorHandler:
    'add more robust error messaging later
'    If Err.Number = 1004 Then
'        MsgBox "You must be on a sheet with a chart to use this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
'    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
'    End If
    Resume ProcExit
    Resume
End Sub 'SummarizeAnnualMonthly
