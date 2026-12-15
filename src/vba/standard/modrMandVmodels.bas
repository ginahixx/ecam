Attribute VB_Name = "modrMandVmodels"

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

Sub SetNegativeEnergy()
    UserFormSetNegModelEnergy.Show
End Sub

Function LoopModels(Optional strAutomate As Variant = "Manual") As Boolean
   'Calls PrepRegressRanges  'Sets VBA names for cells and ranges
   'Calls RegressionLabels
   'Calls RegressionDataRanges

   Const csProc As String = "LoopModels"
   Dim strPTfirstCell As String
   Dim rng As Range
   Dim celFound As Range
   Dim strDayTypeOccItem As String
   Dim timeOld As Variant
    
   strPTfirstCell = "B" & iRowMandVPT
    
   nPivots = ActiveSheet.PivotTables.Count

   '   bLocalSuspend = Not gbSuspended
   '   If Not gbSuspended Then Call SuspendStart
   
   For iPT = 1 To nPivots
      timeOld = Now()
      iptName = 1 * Right(ActiveSheet.PivotTables(iPT).Name, Len(ActiveSheet.PivotTables(iPT).Name) - 6)
      'Application.ScreenUpdating = False 'gh 11/19/15
      Call PrepRegressRanges  'Sets VBA names for cells and ranges
      Call RegressionLabels
      Call RegressionDataRanges
    
      Application.GoTo rngFirstDataCell(iPT).Offset(2 - rngFirstDataCell(iPT).Row, -2), True
      Range(Selection, Selection.Offset(34, 9)).Select
      ActiveWindow.Zoom = True
      If ActiveWindow.Zoom > 100 Then ActiveWindow.Zoom = 100
      Set rng = Selection.Cells(1, 1)
      rng.Select
      ActiveSheet.ChartObjects("Chart" & iPT).Select
      ActiveSheet.ChartObjects("Chart" & iPT).Chart.ChartArea.Left = rng.Offset(0, 3).Left
      'Application.ScreenUpdating = True   'gh 11/19/15
        
        
      'For Savings Estimation Automation
      If strAutomate <> "Automate" Then
         gbPickingModel = True
         Do While gbPickingModel
            gbCancel = False
            UserFormMVmodelSelect.Show
         Loop
      Else
         strDayTypeOccItem = ActiveSheet.PivotTables(iptName).PageFields(1).CurrentPage
         Set celFound = Worksheets("Daytypes").Range(Worksheets("Daytypes").Range("C1"), Worksheets("Daytypes").Range("C100").End(xlUp)).Find(strDayTypeOccItem)
         If Not celFound Is Nothing Then
            If Left(ActiveSheet.Name, 4) = "Base" Then strModelParamType = celFound.Offset(0, 1)
            If Left(ActiveSheet.Name, 4) = "Post" Then strModelParamType = celFound.Offset(0, 2)
         End If
         If Not celFound Is Nothing And Len(strModelParamType) > 1 And Len(strModelParamType) < 8 Then
            'Determine strModelParamType for each Daytype
            Select Case strModelParamType
               Case "1p"
                  UserFormMVmodelSelect.cmdMeanModel_Click
               Case "2p"
                  UserFormMVmodelSelect.cmd2p_Click
               Case "3pC"
                  UserFormMVmodelSelect.cmd3pC_Click
               Case "3pH"
                  UserFormMVmodelSelect.cmd3pH_Click
               Case "4p"
                  UserFormMVmodelSelect.cmd4p_Click
               Case "5p"
                  UserFormMVmodelSelect.cmd5p_Click
               Case "6p"
                  UserFormMVmodelSelect.cmd6p_Click
               Case "5pC"
                  UserFormMVmodelSelect.cmd5pC_Click
               Case "5pH"
                  UserFormMVmodelSelect.cmd5pH_Click
               Case "3pHzero"
                  UserFormMVmodelSelect.cmd3pHzero_Click
               Case "5pHzero"
                  UserFormMVmodelSelect.cmd5pHzero_Click
            End Select
         Else
            MsgBox "Daytype, Occupancy Period, or Model Type invalid.  Check Input File.", vbOKOnly, "Invalid Data"
            GoTo ProcExit
         End If
      End If
        
      If gcbDebug Then Debug.Print Format(Now() - timeOld, "hh:mm:ss") & "  Model" & iPT; "  " & Application.Calculation
      If gbCancel Then
         gbCancel = False
         GoTo ProcExit
      End If

   Next iPT
   'gh added october 2015 to support cancel on form
   If gbCancel Then
      gbCancel = False
      GoTo ProcExit
      '    Else
      '        Call mPointsNames
   End If

   LoopModels = True
    
ProcExit:
   '   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   '   Call SuspendEnd(csProc)
   Call MVrngCleanup
   Exit Function

End Function

Sub MeanModel()
'calculate a mean model just using average Y values

    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParams" & iPT, RefersToR1C1:="=1"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsLow" & iPT, RefersToR1C1:="=0"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsMid" & iPT, RefersToR1C1:="=0"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsHigh" & iPT, RefersToR1C1:="=0"

    Call FormulasAllDataRMean '(iPT)
    Call FormulasAllData1 '(iPT)

    rngFirstRegressEqn(iPT).Offset(-1, 0).FormulaR1C1 = gcsMeanModel

    With rngModeledData(iPT)
        .FormulaR1C1 = "=InterceptAll" & iPT & "+SlopeAll" & iPT & "*xVal" & iPT
        .Locked = True
        .Offset(-1, 0).Cells(1).Value = "Modeled"
    End With
    With rngResids(iPT)
'        .FormulaR1C1 = "=RC[-1]-RC[-2]"
        .FormulaR1C1 = "=RC[-2]-RC[-1]"
        .Locked = True
        .Offset(-1, 0).Cells(1).Value = "Residual"
    End With
    
    Call RegressionDataRanges2
    Call FormulasAllData2(gcsMeanModel)
    
    With rngUncertIntervals(iPT)
        'Prediction Intervals
        .FormulaR1C1 = "=tStat" & iPT & "*SteyX" & iPT & "*SQRT(1+1/nPoints" & iPT & "+(xVal" & iPT & "-xAvg" & iPT & ")^2/DevSqX" & iPT & ")"
        .Locked = True
        .Offset(-1, 0).Cells(1).Value = "Prediction half-interval"
        .NumberFormat = "0.00"
        ActiveSheet.Calculate
        .Offset(1, 0).Resize(.Rows.Count - 1, 1).Formula = .Offset(1, 0).Resize(.Rows.Count - 1, 1).Value
    End With

    Call rngModelMinMax
    Call ModelChtPoints(gcsMeanModel)
    Call FormulasFormat

'    ActiveSheet.Calculate
End Sub

Sub TwoP() '(iPT As Integer)
   'gh 11/19/15
   '    lngCalcSetting = Application.Calculation
   '    Application.Calculation = xlCalculationManual
   '    Application.ScreenUpdating = False

   ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParams" & iPT, RefersToR1C1:="=2"
   ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsLow" & iPT, RefersToR1C1:="=0"
   ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsMid" & iPT, RefersToR1C1:="=0"
   ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsHigh" & iPT, RefersToR1C1:="=0"

   Call FormulasAllDataR '(iPT)
   Call FormulasAllData1 '(iPT)

   rngFirstRegressEqn(iPT).Offset(-1, 0).FormulaR1C1 = "2p"

   With rngModeledData(iPT)
      .FormulaR1C1 = "=InterceptAll" & iPT & "+SlopeAll" & iPT & "*xVal" & iPT
      .Locked = True
      .Offset(-1, 0).Cells(1).Value = "Modeled"
   End With
   With rngResids(iPT)
'        .FormulaR1C1 = "=RC[-1]-RC[-2]"
        .FormulaR1C1 = "=RC[-2]-RC[-1]"
      .Locked = True
      .Offset(-1, 0).Cells(1).Value = "Residual"
   End With
    
   Call RegressionDataRanges2
   Call FormulasAllData2
    
   With rngUncertIntervals(iPT)
      'Prediction Intervals
      .FormulaR1C1 = "=tStat" & iPT & "*SteyX" & iPT & "*SQRT(1+1/nPoints" & iPT & "+(xVal" & iPT & "-xAvg" & iPT & ")^2/DevSqX" & iPT & ")"
      .Locked = True
      .Offset(-1, 0).Cells(1).Value = "Prediction half-interval"
      rngUncertIntervals(iPT).Calculate
      .Offset(1, 0).Resize(.Rows.Count - 1, 1).Formula = .Offset(1, 0).Resize(.Rows.Count - 1, 1).Value
   End With
   '
   Call rngModelMinMax
   Call ModelChtPoints
   Call FormulasFormat

   '    ActiveSheet.Calculate
   'Application.Calculation = lngCalcSetting   'gh 11/19/15
   '    Application.ScreenUpdating = True
    
End Sub

Sub ThreePheat()
'Calls FormulasLowDataRheat
'Calls FormulasHighDataRheat
'Call FormulasChgPtModels1
'Call FormulasAllData1
'Calls Find1ChgPt(3, 1)
'Calls RegressionDataRanges2
'Calls FormulasAllData2
'Calls FormulasLowData
'Calls FormulasHighData
'Calls FormulasChgPtModels2
'Calls FormulasFormat

On Error GoTo ErrorHandler
    Const csProc As String = "ThreePheat"
'    lngCalcSetting = Application.Calculation
'    Application.Calculation = xlCalculationManual
'    Application.ScreenUpdating = False

    Call FormulasLowDataRheat
    Call FormulasHighDataRheat

    rngFirstRegressEqn(iPT).Offset(-1, 0).FormulaR1C1 = "3P heat"

    rngFirstRegressEqn(iPT).Offset(13, 3).FormulaArray = _
        "=AVERAGE(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">=TempHigh" & iPT & "),yVals" & iPT & ",""""))"
    
    rngFirstRegressEqn(iPT).Offset(0, 3).Formula = "=TempLow" & iPT
    rngFirstRegressEqn(iPT).Offset(8, 3).Formula = "=yAvgHigh" & iPT & ""
    rngFirstRegressEqn(iPT).Offset(9, 3).Value = 0

    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParams" & iPT & "", RefersToR1C1:="=3"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsLow" & iPT & "", RefersToR1C1:="=2"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsMid" & iPT & "", RefersToR1C1:="=0"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsHigh" & iPT & "", RefersToR1C1:="=1"

    Call FormulasChgPtModels1
    Call FormulasAllData1
    
'    Application.Calculation = xlCalculationAutomatic
    Call Find1ChgPt(3, 1)
    If gbCancel Then
        GoTo ProcExit
    End If

''''' This line is new on 2015-7-29 to reduce formula calculations while regression is calculating
    Call RegressionDataRanges2
    
    Call FormulasAllData2
    Call FormulasLowData
    Call FormulasHighData
    Call FormulasChgPtModels2

    Call FormulasFormat
    
'    Application.ScreenUpdating = True
ProcExit:
    On Error Resume Next
'    Application.Calculation = lngCalcSetting
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
'    If err.Number = 5 Then
'        Call ShowError("There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected", 0)
'        'MsgBox "There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected"
'    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0, "")
        'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
'    End If
    Resume ProcExit
    Resume


End Sub 'ThreePheat

Sub ThreePHeatZero()
'Calls FormulasLowDataRheat
'Calls FormulasHighDataRheat
'Call FormulasChgPtModels1
'Call FormulasAllData1
'Calls Find1ChgPt(3, 1)
'Calls RegressionDataRanges2
'Calls FormulasAllData2
'Calls FormulasLowData
'Calls FormulasHighData
'Calls FormulasChgPtModels2
'Calls FormulasFormat

On Error GoTo ErrorHandler
    Const csProc As String = "ThreePHeatZero"

    Call FormulasLowDataRheat
    Call FormulasHighDataRheat

    rngFirstRegressEqn(iPT).Offset(-1, 0).FormulaR1C1 = "3P Heat Zero"

    rngFirstRegressEqn(iPT).Offset(13, 3).FormulaArray = _
        "=AVERAGE(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & ">=TempHigh" & iPT & "),yVals" & iPT & ",""""))"
    
    rngFirstRegressEqn(iPT).Offset(0, 3).Formula = "=TempLow" & iPT
    'rngFirstRegressEqn(iPT).Offset(8, 3).Formula = "=yAvgHigh" & iPT & ""
    rngFirstRegressEqn(iPT).Offset(8, 3).Value = 0
    rngFirstRegressEqn(iPT).Offset(9, 3).Value = 0

    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParams" & iPT & "", RefersToR1C1:="=3"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsLow" & iPT & "", RefersToR1C1:="=2"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsMid" & iPT & "", RefersToR1C1:="=0"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsHigh" & iPT & "", RefersToR1C1:="=1"

    Call FormulasChgPtModels1
    Call FormulasAllData1
    
'    Application.Calculation = xlCalculationAutomatic
    Call Find1ChgPt(3, 1)
    If gbCancel Then
        GoTo ProcExit
    End If

''''' This line is new on 2015-7-29 to reduce formula calculations while regression is calculating
    Call RegressionDataRanges2
    
    Call FormulasAllData2
    Call FormulasLowData
    Call FormulasHighData
    Call FormulasChgPtModels2

    Call FormulasFormat
    
'    Application.ScreenUpdating = True
ProcExit:
    On Error Resume Next
'    Application.Calculation = lngCalcSetting
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
'    If err.Number = 5 Then
'        Call ShowError("There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected", 0)
'        'MsgBox "There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected"
'    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0, "")
        'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
'    End If
    Resume ProcExit
    Resume


End Sub 'ThreePheat


Sub ThreePcool()
'Calls FormulasLowDataR
'Calls FormulasHighDataR
'Call FormulasChgPtModels1
'Call FormulasAllData1
'Calls Find1ChgPt(3, 0)
'Calls RegressionDataRanges2
'Calls FormulasAllData2
'Calls FormulasLowData
'Calls FormulasHighData
'Calls FormulasChgPtModels2
'Calls FormulasFormat
    
On Error GoTo ErrorHandler
    Const csProc As String = "ThreePcool"
    
    Call FormulasLowDataR
    Call FormulasHighDataR
    
    rngFirstRegressEqn(iPT).Offset(-1, 0).FormulaR1C1 = "3P cool"

    rngFirstRegressEqn(iPT).Offset(13, 1).FormulaArray = _
        "=AVERAGE(IF((ISNUMBER(xVals" & iPT & "))*(ISNUMBER(yVals" & iPT & "))*(xVals" & iPT & "<TempLow" & iPT & "),yVals" & iPT & ",""""))"

    rngFirstRegressEqn(iPT).Offset(0, 3).Formula = "=TempLow" & iPT
    rngFirstRegressEqn(iPT).Offset(8, 1).Formula = "=yAvgLow" & iPT ' & ""
    rngFirstRegressEqn(iPT).Offset(9, 1).Value = 0

    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParams" & iPT & "", RefersToR1C1:="=3"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsLow" & iPT & "", RefersToR1C1:="=1"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsMid" & iPT & "", RefersToR1C1:="=0"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsHigh" & iPT & "", RefersToR1C1:="=2"

    Call FormulasChgPtModels1
    Call FormulasAllData1

'    Application.Calculation = xlCalculationAutomatic
ActiveSheet.Calculate
    Call Find1ChgPt(3, 0)
    If gbCancel Then
        GoTo ProcExit
    End If
'    Application.Calculation = xlCalculationManual
    
    Application.ScreenUpdating = False
    
    Call RegressionDataRanges2
    
    Call FormulasAllData2
    Call FormulasLowData
    Call FormulasHighData
    Call FormulasChgPtModels2

    Call FormulasFormat

'    Application.ScreenUpdating = True
ProcExit:
    On Error Resume Next
'    Application.Calculation = lngCalcSetting
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
'    If err.Number = 5 Then
'        Call ShowError("There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected", 0)
'        'MsgBox "There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected"
'    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0, "")
        'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
'    End If
    Resume ProcExit
    Resume


End Sub 'ThreePcool

Sub FourP()
'Calls FormulasLowDataR
'Calls FormulasHighDataR
'Calls FormulasChgPtModels1
'Calls FormulasAllData1
'Calls Find1ChgPt(4, 0)
'Calls RegressionDataRanges2
'Calls FormulasAllData2
'Calls FormulasLowData
'Calls FormulasHighData
'Calls FormulasChgPtModels2
'Calls FormulasFormat
    
On Error GoTo ErrorHandler
    Const csProc As String = "FourP"
    
'    lngCalcSetting = Application.Calculation
'    Application.Calculation = xlCalculationManual
'    Application.ScreenUpdating = False

    Call FormulasLowDataR
    Call FormulasHighDataR

    rngFirstRegressEqn(iPT).Offset(-1, 0).FormulaR1C1 = "4P"

    rngFirstRegressEqn(iPT).Offset(0, 1).Formula = "=TempLow" & iPT & ""
    rngFirstRegressEqn(iPT).Offset(0, 3).Formula = "=TempLow" & iPT & ""

    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParams" & iPT & "", RefersToR1C1:="=4"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsLow" & iPT & "", RefersToR1C1:="=2"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsMid" & iPT & "", RefersToR1C1:="=0"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsHigh" & iPT & "", RefersToR1C1:="=2"

    Call FormulasChgPtModels1
    Call FormulasAllData1
    
'    Application.Calculation = xlCalculationAutomatic
   If gcbDebug Then Debug.Print csProc, Application.Calculation
    Call Find1ChgPt(4, 0)
    If gbCancel Then
        GoTo ProcExit
    End If
    
'    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False
    
''''' This line is new on 2015-7-29 to reduce formula calculations while regression is calculating
    Call RegressionDataRanges2
    
    Call FormulasAllData2
    Call FormulasLowData
    Call FormulasHighData
    Call FormulasChgPtModels2

    Call FormulasFormat

'    Application.ScreenUpdating = True
ProcExit:
    On Error Resume Next
'    Application.Calculation = lngCalcSetting
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
'    If err.Number = 5 Then
'        Call ShowError("There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected", 0)
'        'MsgBox "There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected"
'    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0, "")
        'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
'    End If
    Resume ProcExit
    Resume

End Sub 'FourP

Sub SixP()

On Error GoTo ErrorHandler
    Const csProc As String = "SixP"
    
'    lngCalcSetting = Application.Calculation
'    Application.Calculation = xlCalculationManual

    Call FormulasLowDataR
    Call FormulasMidDataR
    Call FormulasHighDataR6p

    rngFirstRegressEqn(iPT).Offset(-1, 0).FormulaR1C1 = "6P"

    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParams" & iPT & "", RefersToR1C1:="=6"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsLow" & iPT & "", RefersToR1C1:="=2"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsMid" & iPT & "", RefersToR1C1:="=2"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsHigh" & iPT & "", RefersToR1C1:="=2"

    Call FormulasChgPtModels1
    Call FormulasAllData1
    
'    Application.Calculation = xlCalculationAutomatic    'gh is this necessary here?
    Application.ScreenUpdating = False
    '***change to function so can return if it was successful in finding changepoints
    'or create a global variable to store the success variable
    Call Find2ChgPts(6)
    If gbCancel Then
        GoTo ProcExit
    End If
    
'    Application.Calculation = xlCalculationManual
'    Application.ScreenUpdating = True
    
''''' This line is new on 2015-7-29 to reduce formula calculations while regression is calculating
    Call RegressionDataRanges2
    
    Call FormulasAllData2
    Call FormulasLowData
    Call FormulasMidData
    Call FormulasHighData
    Call FormulasChgPtModels2

    Call FormulasFormat
    
    
ProcExit:
    On Error Resume Next
'    Application.Calculation = lngCalcSetting
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
'    If err.Number = 5 Then
'        Call ShowError("There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected", 0)
'        'MsgBox "There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected"
'    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0, "")
        'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
'    End If
    Resume ProcExit
    Resume
End Sub 'SixP

Sub FiveP() '(iPT As Integer)

On Error GoTo ErrorHandler
    Const csProc As String = "FiveP"
    
    'lngCalcSetting = Application.Calculation   'gh 11/19/15
    'Application.Calculation = xlCalculationManual  'gh 11/19/15

    Call FormulasLowDataR '(iPT)
    Call FormulasMidDataR '(iPT)
    rngFirstRegressEqn(iPT).Offset(9, 2).Value = 0
    rngFirstRegressEqn(iPT).Offset(8, 3).FormulaR1C1 = "=RC[-1]+R[+1]C[-1]*TempLow" & iPT & "" '***forces 5p model from 6p calcs
    Call FormulasHighDataR6p '(iPT)
    
    rngFirstRegressEqn(iPT).Offset(-1, 0).FormulaR1C1 = "5P"
    
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParams" & iPT & "", RefersToR1C1:="=5"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsLow" & iPT & "", RefersToR1C1:="=2"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsMid" & iPT & "", RefersToR1C1:="=1"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsHigh" & iPT & "", RefersToR1C1:="=2"

    Call FormulasChgPtModels1
    Call FormulasAllData1
    
    'Application.Calculation = xlCalculationAutomatic   'gh 11/19/15
    'Application.ScreenUpdating = False 'gh 11/19/15
    Call Find2ChgPts(5)
    If gbCancel Then
        GoTo ProcExit
    End If
    
    'Application.Calculation = xlCalculationManual  'gh 11/19/15
'    Application.ScreenUpdating = True
    
''''' This line is new on 2015-7-29 to reduce formula calculations while regression is calculating
    Call RegressionDataRanges2
    
    Call FormulasAllData2
    Call FormulasLowData
    Call FormulasMidData
    Call FormulasHighData
    Call FormulasChgPtModels2

    Call FormulasFormat

    'Application.Calculation = lngCalcSetting   'gh 11/19/15
'    Application.ScreenUpdating = True
ProcExit:
    On Error Resume Next
    Application.Calculation = lngCalcSetting
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
'    If err.Number = 5 Then
'        Call ShowError("There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected", 0)
'        'MsgBox "There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected"
'    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0, "")
        'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
'    End If
    Resume ProcExit
    Resume

End Sub 'FiveP

Sub FivePCool()

On Error GoTo ErrorHandler
    Const csProc As String = "FivePCool"
    
    Call FormulasLowDataR '(iPT)
    Call FormulasMidDataR '(iPT)
    Call FormulasHighDataR6p

    'rngFirstRegressEqn(iPT).Offset(9, 2).Value = 0 'Middle Slope
    rngFirstRegressEqn(iPT).Offset(9, 1).Value = 0  'Low Slope
    'rngFirstRegressEqn(iPT).Offset(8, 3).FormulaR1C1 = "=RC[-1]+R[+1]C[-1]*TempLow" & iPT & "" '***forces 5p model from 6p calcs
    Call FormulasHighDataR6p '(iPT)
    
    rngFirstRegressEqn(iPT).Offset(-1, 0).FormulaR1C1 = "5P Cool"
    
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParams" & iPT & "", RefersToR1C1:="=5"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsLow" & iPT & "", RefersToR1C1:="=1"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsMid" & iPT & "", RefersToR1C1:="=2"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsHigh" & iPT & "", RefersToR1C1:="=2"

    Call FormulasChgPtModels1
    Call FormulasAllData1
    
    Call Find2ChgPts(6)
    If gbCancel Then
        GoTo ProcExit
    End If
        
    Call RegressionDataRanges2
    
    Call FormulasAllData2
    Call FormulasLowData
    Call FormulasMidData
    Call FormulasHighData
    Call FormulasChgPtModels2

    Call FormulasFormat

ProcExit:
    On Error Resume Next
    Application.Calculation = lngCalcSetting
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0, "")
    Resume ProcExit
    Resume

End Sub 'FivePCool

Sub FivePHeat()

On Error GoTo ErrorHandler
    Const csProc As String = "FivePHeat"
    
    Call FormulasLowDataR '(iPT)
    Call FormulasMidDataR '(iPT)
    Call FormulasHighDataR6p

    'rngFirstRegressEqn(iPT).Offset(9, 2).Value = 0 'Middle Slope
    'rngFirstRegressEqn(iPT).Offset(9, 1).Value = 0  'Low Slope
    rngFirstRegressEqn(iPT).Offset(9, 3).Value = 0  'High Slope
    'rngFirstRegressEqn(iPT).Offset(8, 3).FormulaR1C1 = "=RC[-1]+R[+1]C[-1]*TempLow" & iPT & "" '***forces 5p model from 6p calcs
    Call FormulasHighDataR6p '(iPT)
    rngFirstRegressEqn(iPT).Offset(9, 3).Value = 0  'High Slope
    rngFirstRegressEqn(iPT).Offset(-1, 0).FormulaR1C1 = "5P Heat"
    
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParams" & iPT & "", RefersToR1C1:="=5"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsLow" & iPT & "", RefersToR1C1:="=1"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsMid" & iPT & "", RefersToR1C1:="=2"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsHigh" & iPT & "", RefersToR1C1:="=2"

    Call FormulasChgPtModels1
    Call FormulasAllData1
    
    Call Find2ChgPts(6)
    If gbCancel Then
        GoTo ProcExit
    End If
        
    Call RegressionDataRanges2
    
    Call FormulasAllData2
    Call FormulasLowData
    Call FormulasMidData
    Call FormulasHighData
    Call FormulasChgPtModels2

    Call FormulasFormat

ProcExit:
    On Error Resume Next
    Application.Calculation = lngCalcSetting
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0, "")
    Resume ProcExit
    Resume

End Sub 'FivePHeat

Sub FivePHeatZero()

On Error GoTo ErrorHandler
    Const csProc As String = "FivePHeatZero"
    
    Call FormulasLowDataR '(iPT)
    Call FormulasMidDataR '(iPT)
    Call FormulasHighDataR6p

    'rngFirstRegressEqn(iPT).Offset(9, 2).Value = 0 'Middle Slope
    'rngFirstRegressEqn(iPT).Offset(9, 1).Value = 0  'Low Slope
    rngFirstRegressEqn(iPT).Offset(9, 3).Value = 0  'High Slope
    'rngFirstRegressEqn(iPT).Offset(8, 3).FormulaR1C1 = "=RC[-1]+R[+1]C[-1]*TempLow" & iPT & "" '***forces 5p model from 6p calcs
    Call FormulasHighDataR6p '(iPT)
    rngFirstRegressEqn(iPT).Offset(8, 3).Value = 0  'Force High Intercept to zero
    
    rngFirstRegressEqn(iPT).Offset(9, 3).Value = 0  'High Slope
    rngFirstRegressEqn(iPT).Offset(-1, 0).FormulaR1C1 = "5P Heat Zero"
    
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParams" & iPT & "", RefersToR1C1:="=5"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsLow" & iPT & "", RefersToR1C1:="=1"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsMid" & iPT & "", RefersToR1C1:="=2"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!nParamsHigh" & iPT & "", RefersToR1C1:="=2"

    Call FormulasChgPtModels1
    Call FormulasAllData1
    
    Call Find2ChgPts(6)
    If gbCancel Then
        GoTo ProcExit
    End If
        
    Call RegressionDataRanges2
    
    Call FormulasAllData2
    Call FormulasLowData
    Call FormulasMidData
    Call FormulasHighData
    Call FormulasChgPtModels2

    Call FormulasFormat

ProcExit:
    On Error Resume Next
    Application.Calculation = lngCalcSetting
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0, "")
    Resume ProcExit
    Resume

End Sub 'FivePHeat
