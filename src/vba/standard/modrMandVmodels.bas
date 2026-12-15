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
'   Debug.Print "iPT= ", iPT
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
'            MsgBox "Daytype, Occupancy Period, or Model Type invalid.  Check Input File.", vbOKOnly, "Invalid Data"
'            GoTo ProcExit
            If ActiveSheet.PivotTables("ptECAM" & iPT).RowRange.Cells.Count > 7 Then
                UserFormMVmodelSelect.cmd4p_Click
            Else
                If ActiveSheet.PivotTables("ptECAM" & iPT).RowRange.Cells.Count <= 4 Then
                    UserFormMVmodelSelect.cmdMeanModel_Click
                Else
                    UserFormMVmodelSelect.cmd2p_Click
                End If
            End If
         End If
         
      End If
      
      Call ConvertModelRangesFormulasToValues
      Call PredictTrend
        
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

Sub PredictTrend()
   Dim dblPctChg As Double
   Dim dblSlopeCoeff As Double
   Dim dblSlopeSE As Double
   Dim dblSlopeTstat As Double
   Dim dblCritTstat As Double
   Dim dblTrendMultiplier As Double
   Dim strCategory As String
   
   Dim rngFirstPTdataCel As Range
   
'   iPT = 1 'for development testing only
   boolTrend = False 'for development testing only
   
   Dim rngY As Range
   Dim rngX As Range

   Set rngFirstPTdataCel = Evaluate(ActiveSheet.Names("pt" & iPT & "FirstDataCell").RefersTo)
   If boolTrend = True Then
'        Set rngY = rngResidsNorm(iPT)
        strMVdaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
        If strMVdaytypeOrOccupancy = "Occ" Then
            Set rngY = Evaluate(ActiveSheet.Names("pt" & iPT & "Field08").RefersTo)
        Else
            Set rngY = Evaluate(ActiveSheet.Names("pt" & iPT & "Field03").RefersTo)
        End If
        Set rngX = Evaluate(ActiveSheet.Names("pt" & iPT & "Field0Category").RefersTo)
        
        If rngX.Cells.Count >= 10 Then
            dblSlopeCoeff = Application.WorksheetFunction.Slope(rngY, rngX)
            
            dblPctChg = dblSlopeCoeff * (Application.WorksheetFunction.Max(rngX) - Application.WorksheetFunction.Min(rngX))
            
            If Application.WorksheetFunction.Count(rngX) > 2 Then
              dblSlopeSE = Application.WorksheetFunction.StEyx(rngY, rngX) * Sqr(1 / Application.WorksheetFunction.DevSq(rngX))
              dblSlopeTstat = Abs(dblSlopeCoeff / dblSlopeSE)
              Set rngFirstPTdataCel = Evaluate(ActiveSheet.Names("pt" & iPT & "FirstDataCell").RefersTo)
              dblCritTstat = rngFirstPTdataCel.Offset(-16, 0).Value
              strCategory = rngFirstPTdataCel.Offset(-3, 0).Value
              
'              If dblSlopeTstat > dblCritTstat And Left(strCategory, 7) <> "Holiday" Then
'                 dblTrendMultiplier = 1 + dblPctChg / 2
              If dblSlopeTstat > 5 And Left(strCategory, 7) <> "Holiday" Then
                 dblTrendMultiplier = 1 + dblPctChg / 2.5
              Else
                 dblTrendMultiplier = 1
              End If
            End If
        Else
            dblTrendMultiplier = 1
        End If
    Else
        dblTrendMultiplier = 1
    End If
    
    rngFirstPTdataCel.Offset(-4, 2).Value = "Trend Factor"
    rngFirstPTdataCel.Offset(-3, 2).Value = dblTrendMultiplier
    rngFirstPTdataCel.Offset(-3, 2).NumberFormat = "0.0000"
    
    Set rngY = Nothing
    Set rngX = Nothing
End Sub

Sub MeanModel()
'calculate a mean model just using average Y values
   Set rngResids(iPT) = rngModeledData(iPT).Offset(0, 1)
   ActiveSheet.Names.Add "Residuals" & iPT, RefersTo:="=pt" & iPT & "Field04"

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
    
    strMVdaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
    If strMVdaytypeOrOccupancy = "Occ" Then
        Call HourtypeOffsets
        Call RegressionDataChanges
    End If
    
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

   Set rngResids(iPT) = rngModeledData(iPT).Offset(0, 1)
   ActiveSheet.Names.Add "Residuals" & iPT, RefersTo:="=pt" & iPT & "Field04"
    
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
      .FormulaR1C1 = "=RC[-2]-RC[-1]"
      .Locked = True
      .Offset(-1, 0).Cells(1).Value = "Residual"
   End With
   
    strMVdaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
    If strMVdaytypeOrOccupancy = "Occ" Then
        Call HourtypeOffsets
        Call RegressionDataChanges
    End If

   Call RegressionDataRanges2
   Call FormulasAllData2
   
'If strAutomate = "Automate" Then
    ActiveSheet.Calculate
    Call Check2pSubModelSignif
'End If

    If boolUse1p <> True Then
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
    End If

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

   Set rngResids(iPT) = rngModeledData(iPT).Offset(0, 1)
   ActiveSheet.Names.Add "Residuals" & iPT, RefersTo:="=pt" & iPT & "Field04"
    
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
    
    strMVdaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
    If strMVdaytypeOrOccupancy = "Occ" Then
        Call Find1ChgPt(3, 1)
        If gbCancel Then
            GoTo ProcExit
        End If
    
        Call HourtypeOffsets
        Call RegressionDataChanges
    End If
    
    Call Find1ChgPt(3, 1, True)
    If gbCancel Then
        GoTo ProcExit
    End If
    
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
    
    strMVdaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
    If strMVdaytypeOrOccupancy = "Occ" Then
        Call Find1ChgPt(3, 1)
        If gbCancel Then
            GoTo ProcExit
        End If
    
        Call HourtypeOffsets
        Call RegressionDataChanges
    End If
    
    Call Find1ChgPt(3, 1, True)
    If gbCancel Then
        GoTo ProcExit
    End If
    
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
'Calls FormulasAllData1
'Calls Find1ChgPt(3, 0)
'Calls RegressionDataRanges2
'Calls FormulasAllData2
'Calls FormulasLowData
'Calls FormulasHighData
'Calls FormulasChgPtModels2
'Calls FormulasFormat
    
On Error GoTo ErrorHandler
    Const csProc As String = "ThreePcool"
    
   Set rngResids(iPT) = rngModeledData(iPT).Offset(0, 1)
   ActiveSheet.Names.Add "Residuals" & iPT, RefersTo:="=pt" & iPT & "Field04"
    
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

    ActiveSheet.Calculate
    
    strMVdaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
    If strMVdaytypeOrOccupancy = "Occ" Then
        Call Find1ChgPt(3, 0)
        If gbCancel Then
            GoTo ProcExit
        End If
        
        Application.ScreenUpdating = False
        
        Call HourtypeOffsets
        Call RegressionDataChanges
    End If
    
    Call Find1ChgPt(3, 0, True)
    If gbCancel Then
        GoTo ProcExit
    End If
    
    Call RegressionDataRanges2
    
    Call FormulasAllData2
    Call FormulasLowData
    Call FormulasHighData
    Call FormulasChgPtModels2

    Call FormulasFormat

ProcExit:
    On Error Resume Next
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

    If ActiveSheet.PivotTables("ptECAM" & iPT).RowRange.Cells.Count < 6 Then
        boolUse2p = True
        GoTo ProcExit
    End If
    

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
    
   If gcbDebug Then Debug.Print csProc, Application.Calculation
    
    strMVdaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
    If strMVdaytypeOrOccupancy = "Occ" Then
        Call Find1ChgPt(4, 0)
        If gbCancel Then
            GoTo ProcExit
        End If
        
        Application.ScreenUpdating = False
        
        Call HourtypeOffsets
        Call RegressionDataChanges
    End If
    
    Call Find1ChgPt(4, 0, True)
    If gbCancel Then
        GoTo ProcExit
    End If
    
    Call RegressionDataRanges2
    
    Call FormulasAllData2
    Call FormulasLowData
    Call FormulasHighData
    
'If strAutomate = "Automate" Then
    ActiveSheet.Calculate
    Call Check4pSubModelSignif
'End If
    
If boolUse1p <> True And boolUse2p <> True And boolUse3pC <> True And boolUse3pH <> True Then
    Call FormulasChgPtModels2
    Call FormulasFormat
End If

ProcExit:
    On Error Resume Next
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

Sub HourtypeOffsets()
    Dim rngHourtypeLabel() As Range
    ReDim rngHourtypeLabel(1 To nPivots)
    Dim iHour As Integer
    Dim rngHourtypeOffsets() As Range
    ReDim rngHourtypeOffsets(1 To nPivots)
    Dim celFirstHourType As Range
    
    Set rngHourtypeLabel(iPT) = rngFirstRegressEqn(iPT).Offset(11, 9)
    rngHourtypeLabel(iPT).FormulaR1C1 = "Hour"
    For iHour = 0 To 23
'        Get average offset of each hour from the modeled value for all hours in the category
        rngHourtypeLabel(iPT).Offset(iHour + 1, 0).Value = iHour
        rngHourtypeLabel(iPT).Offset(iHour + 1, 1).FormulaArray = "=AVERAGE(IF(HOUR(pt" & iPT & "Field0Category)=RC[-1],Residuals" & iPT & ",""""))"
'        rngHourtypeLabel(iPT).Offset(iHour + 1, 1).FormulaR1C1 = rngHourtypeLabel(iPT).Offset(iHour + 1, 1).Value
    Next iHour
    
    Set rngHourtypeOffsets(iPT) = Range(rngHourtypeLabel(iPT).Offset(1, 1), rngHourtypeLabel(iPT).Offset(24, 1))

    Set celFirstHourType = Worksheets("Daytypes").Range("K1")
    If Left(ActiveSheet.Name, 4) = "Post" Then Set celFirstHourType = Worksheets("Daytypes").Range("L1").Offset(0, nPivots)
    celFirstHourType.Offset(0, iPT).Value = rngFirstRegressEqn(iPT).Offset(33, 0).Value
'   Clear #DIV/0! values
    rngHourtypeOffsets(iPT).SpecialCells(xlCellTypeFormulas, 16).Clear
    rngHourtypeOffsets(iPT).Copy
'   Paste values on "Daytypes" worksheet
    celFirstHourType.Offset(1, iPT).PasteSpecial xlPasteValues


'   'Now delete HourOffset formulas and constants from regression worksheet
    rngHourtypeOffsets(iPT).Offset(-1, -1).Clear
    rngHourtypeOffsets(iPT).Offset(0, -1).Clear
    rngHourtypeOffsets(iPT).Clear
    Set rngHourtypeOffsets(iPT) = Nothing
    Set celFirstHourType = Nothing
End Sub

Sub RegressionDataChanges()
    Dim iSubModels As Integer

    iSubModels = nPivotsECAM
    ActiveWorkbook.Names.Add "iSubModels", RefersTo:=iSubModels

    rngModelAdj(iPT).Cells(1, 1).Offset(-1, 0).Value = "Adj. Model"
    rngResidsAdj(iPT).Cells(1, 1).Offset(-1, 0).Value = "Adj. Residual"
    
    If Left(ActiveSheet.Name, 4) = "Base" Then
        rngModelAdj(iPT).FormulaR1C1 = "=RC[-6]+INDEX(Daytypes!R2C12:R25C" & 12 + iSubModels - 1 & ",HOUR(RC[-9])+1,MATCH(R36C[-8],Daytypes!R1C12:R1C" & 12 + iSubModels - 1 & "))"
    Else
        rngModelAdj(iPT).FormulaR1C1 = "=RC[-6]+INDEX(Daytypes!R2C" & 13 + iSubModels & ":R25C" & 13 + 2 * iSubModels - 1 & ",HOUR(RC[-9])+1,MATCH(R36C[-8],Daytypes!R1C" & 13 + iSubModels & ":R1C" & 13 + 2 * iSubModels - 1 & "))"
    End If
    rngResidsAdj(iPT).FormulaR1C1 = "=RC[-8]-RC[-1]"
    
    Set rngResids(iPT) = rngResidsAdj(iPT)
    Call PT_RangeNames
    
    With ActiveSheet
        .Names.Add "Residuals" & iPT, RefersTo:="=" & ActiveSheet.Name & "!pt" & iPT & "Field10"
    
        .Names.Add "xVals" & iPT, RefersTo:="=pt" & iPT & "Field01"
        .Names.Add "yVals" & iPT, RefersTo:="=pt" & iPT & "Field02"
        .Names.Add "yValsModeled" & iPT, RefersTo:="=pt" & iPT & "Field09"
    End With

End Sub

Sub SavingsTrendAdj()
    Dim iSubModels As Integer
    Dim strFormula As String
    
    boolTrend = True 'for development testing only
    strMVdaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
    strWSbase = "Base" & "By" & strMVdaytypeOrOccupancy & gsFuel
    
    iSubModels = Evaluate(ActiveWorkbook.Names("iSubModels").Value)

    strFormula = "="
    If Left(ActiveSheet.Name, 6) = "Saving" Then
        If boolTrend = True Then strFormula = "=INDEX(" & strWSbase & "!R36C3:R36C2000,2+MATCH(RC3," & strWSbase & "!R36C3:R36C2000,0)) * ("
    End If
'    If Left(ActiveSheet.Name, 4) = "Base" Then
        strFormula = strFormula & "RC[-6]+INDEX(Daytypes!R2C12                     :R25C" & 12 + iSubModels - 1 & ",HOUR(RC[-10])+1,MATCH(RC[-9],Daytypes!R1C12:R1C" & 12 + iSubModels - 1 & "))"
'    End If
'    If Left(ActiveSheet.Name, 4) = "Post" Then
'        strFormula = strFormula & "RC[-6]+INDEX(Daytypes!R2C" & 13 + iSubModels & ":R25C" & 13 + 2 * iSubModels - 1 & ",HOUR(RC[-10])+1,MATCH(RC[-9],Daytypes!R1C" & 13 + iSubModels & ":R1C" & 13 + 2 * iSubModels - 1 & "))"
'    End If
    If Left(ActiveSheet.Name, 6) = "Saving" Then
       If boolTrend = True Then strFormula = strFormula & ")"
    End If
   
    rngModelAdj(iPT).FormulaR1C1 = strFormula
    
End Sub

Sub RegressionDataChangesSumry()
    Dim iSubModels As Integer
    Dim strFormula As String
    
    boolTrend = True 'for development testing only
    
    iSubModels = Evaluate(ActiveWorkbook.Names("iSubModels").Value)

    rngModelAdj(iPT).Cells(1, 1).Offset(-1, 0).Value = "Adj. Model"
    rngResidsAdj(iPT).Cells(1, 1).Offset(-1, 0).Value = "Adj. Residual"
    
    strFormula = "="
'    If ActiveSheet.Name = strWSsavings.Name Then
    If ActiveSheet.Name = "Dummy" Then
        If boolTrend = True Then strFormula = "=INDEX(" & strWSperiod & "!R36C3:R36C2000,1+MATCH(RC3," & strWSperiod & "!R36C3:R36C2000,0)) * ("
    End If
    If Left(ActiveSheet.Name, 4) = "Base" Then
        strFormula = "=RC[-6]+INDEX(Daytypes!R2C12                     :R25C" & 12 + iSubModels - 1 & ",HOUR(RC[-10])+1,MATCH(RC[-9],Daytypes!R1C12:R1C" & 12 + iSubModels - 1 & "))"
'         rngModelAdj(iPT).FormulaR1C1 = "=RC[-6]+INDEX(Daytypes!R2C12                     :R25C" & 12 + iSubModels - 1 & ",HOUR(RC[-10])+1,MATCH(RC[-9],Daytypes!R1C12:R1C" & 12 + iSubModels - 1 & "))"
    Else
        strFormula = "=RC[-6]+INDEX(Daytypes!R2C" & 13 + iSubModels & ":R25C" & 13 + 2 * iSubModels - 1 & ",HOUR(RC[-10])+1,MATCH(RC[-9],Daytypes!R1C" & 13 + iSubModels & ":R1C" & 13 + 2 * iSubModels - 1 & "))"
'         rngModelAdj(iPT).FormulaR1C1 = "=RC[-6]+INDEX(Daytypes!R2C" & 13 + iSubModels & ":R25C" & 13 + 2 * iSubModels - 1 & ",HOUR(RC[-10])+1,MATCH(RC[-9],Daytypes!R1C" & 13 + iSubModels & ":R1C" & 13 + 2 * iSubModels - 1 & "))"
    End If
'    If ActiveSheet.Name = strWSsavings.Name Then
    If ActiveSheet.Name = "Dummy" Then
       If boolTrend = True Then strFormula = strFormula & ")"
    End If
   
    rngModelAdj(iPT).FormulaR1C1 = strFormula
    
    rngResidsAdj(iPT).FormulaR1C1 = "=RC[-8]-RC[-1]"
    
    Set rngResids(iPT) = rngResidsAdj(iPT)
    Call PT_RangeNames
    
    With ActiveSheet
        .Names.Add "Residuals" & iPT, RefersTo:="=" & ActiveSheet.Name & "!pt" & iPT & "Field10"
    
        .Names.Add "xVals" & iPT, RefersTo:="=pt" & iPT & "Field01"
        .Names.Add "yVals" & iPT, RefersTo:="=pt" & iPT & "Field02"
        .Names.Add "yValsModeled" & iPT, RefersTo:="=pt" & iPT & "Field09"
    End With

End Sub

Function nPivotsECAM() As Integer
Dim PivTbl As PivotTable
Dim nPivTblNum As Integer

    nPivTblNum = 0
    For Each PivTbl In ActiveSheet.PivotTables
        If Left(PivTbl.Name, 6) = "ptECAM" Then If 1 * Right(PivTbl.Name, Len(PivTbl.Name) - 6) > nPivTblNum Then nPivTblNum = 1 * Right(PivTbl.Name, Len(PivTbl.Name) - 6)
    Next PivTbl
    
    nPivotsECAM = nPivTblNum
End Function

Sub TestFunction()
Dim iNum As Integer
iNum = nPivotsECAM
End Sub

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
    
    strMVdaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
    If strMVdaytypeOrOccupancy = "Occ" Then
        Call Find2ChgPts(6, True)
        If gbCancel Then
            GoTo ProcExit
        End If
        
        Call HourtypeOffsets
        Call RegressionDataChanges
    End If
    
    Call Find2ChgPts(6, True)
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
    
    strMVdaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
    If strMVdaytypeOrOccupancy = "Occ" Then
        Call Find2ChgPts(5, True)
        If gbCancel Then
            GoTo ProcExit
        End If
        
        Call HourtypeOffsets
        Call RegressionDataChanges
    End If
    
    Call Find2ChgPts(5, True)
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
    
    strMVdaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
    If strMVdaytypeOrOccupancy = "Occ" Then
        Call Find2ChgPts(6, True)
        If gbCancel Then
            GoTo ProcExit
        End If
            
        Call HourtypeOffsets
        Call RegressionDataChanges
    End If
    
    Call Find2ChgPts(6, True)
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
    
    strMVdaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
    If strMVdaytypeOrOccupancy = "Occ" Then
        Call Find2ChgPts(6, True)
        If gbCancel Then
            GoTo ProcExit
        End If
            
        Call HourtypeOffsets
        Call RegressionDataChanges
    End If
    
    Call Find2ChgPts(6, True)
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
    
    strMVdaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
    If strMVdaytypeOrOccupancy = "Occ" Then
        Call Find2ChgPts(6)
        If gbCancel Then
            GoTo ProcExit
        End If
            
        Call HourtypeOffsets
        Call RegressionDataChanges
    End If
    
    Call Find2ChgPts(6, True)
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
