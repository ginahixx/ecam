Attribute VB_Name = "modrMandVsolver"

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

Sub testWeight2P()
    Call SolverOptimizeWeighted2P(Range("C4"), Range("C11"), Range("C12"))
End Sub

Sub SolverOptimizeWeighted2P(celSolve As Range, celIntercept1 As Range, celSlope3 As Range)
    
On Error GoTo ErrorHandler
    Const csProc As String = "SolverOptimizeWeighted2P"
    
    Dim strCelSolve As String
    Dim strCelIntercept As String
    Dim strCelSlope3 As String
    Dim strCellsToChg As String
    Dim intSolverSolve As Double
    
    Dim xCelInterceptMin As Double
    Dim xCelInterceptMax As Double
    Dim xCelSlope3Min As Double
    Dim xCelSlope3Max As Double
    
    Dim dblTolerance As Double
    Dim strNDB As String
    
    strCelIntercept = celIntercept1.Address
    strCelSlope3 = celSlope3.Address
    strCelSolve = celSolve.Address
    strNDB = celSolve.Offset(6, 0).Address
    
    strCellsToChg = strCelIntercept & "," & strCelSlope3
    
    dblTolerance = 0.025
    If celIntercept1.Value >= 0 Then
        xCelInterceptMin = (1 - dblTolerance) * celIntercept1.Value
        xCelInterceptMax = (1 + dblTolerance) * celIntercept1.Value
    Else
        xCelInterceptMin = (1 + dblTolerance) * celIntercept1.Value
        xCelInterceptMax = (1 - dblTolerance) * celIntercept1.Value
    End If
    
    If celSlope3.Value >= 0 Then
        xCelSlope3Min = (1 - dblTolerance) * celSlope3.Value
        xCelSlope3Max = (1 + dblTolerance) * celSlope3.Value
    Else
        xCelSlope3Min = (1 + dblTolerance) * celSlope3.Value
        xCelSlope3Max = (1 - dblTolerance) * celSlope3.Value
    End If
    
    If Val(Application.Version) >= 14 Then
        Application.Run "SolverReset"  'Not OK with 2003 or 2007
        Application.Run "SolverOk", strCelSolve, 2, 0, strCellsToChg, 1, "GRG Nonlinear"
    Else
        Application.Run "SOLVER.Auto_open"
        Application.Run "SolverOk", strCelSolve, 2, 0, strCellsToChg
    End If
    Application.Run "SolverAdd", strCelIntercept, 3, xCelInterceptMin
    Application.Run "SolverAdd", strCelIntercept, 1, xCelInterceptMax
    Application.Run "SolverAdd", strCelSlope3, 3, xCelSlope3Min
    Application.Run "SolverAdd", strCelSlope3, 1, xCelSlope3Max
    Application.Run "SolverAdd", strNDB, 2, "0"
    
    intSolverSolve = Application.Run("SolverSolve", True)
    'gh for some reason line above is changing the display alerts state, so reset it below
    If gbSuspended Then
        Application.DisplayAlerts = False
    End If
'    If intSolverSolve <= 2 Then
'        Application.Run "SolverFinish", 1
'    Else
'        Application.Run "SolverFinish", 2
'    End If
    ActiveSheet.Calculate
ProcExit:
    On Error Resume Next

    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    If gcbDebug Then Debug.Print "Error in " & csProc & ". " & err.Number & ":" & err.Description
'    If err.Number = 13 Then
'        MsgBox "There was a problem with the model.", vbOKOnly + vbInformation, "Model Error"
'    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
'        MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
'    End If
    Resume ProcExit
    Resume
    
End Sub 'SolverOptimizeWeighted2P

Sub SolverOptimizeWeightedMean(celSolve As Range, celIntercept1 As Range, celSlope3 As Range)
    
On Error GoTo ErrorHandler
    Const csProc As String = "SolverOptimizeWeightedMean"
    
    Dim strCelSolve As String
    Dim strCelIntercept As String
    Dim strCelSlope3 As String
    Dim strCellsToChg As String
    Dim intSolverSolve As Double
    
    Dim xCelInterceptMin As Double
    Dim xCelInterceptMax As Double
    Dim xCelSlope3Min As Double
    Dim xCelSlope3Max As Double
    
    Dim dblTolerance As Double
    Dim strNDB As String
    
    strCelIntercept = celIntercept1.Address
    strCelSlope3 = celSlope3.Address
    strCelSolve = celSolve.Address
    strNDB = celSolve.Offset(6, 0).Address
    
    strCellsToChg = strCelIntercept '& "," & strCelSlope3
    
    dblTolerance = 0.025
'    If strNrmlzBillingData = "NrmlzBillingData" Then dblTolerance = 0.1
    If celIntercept1.Value >= 0 Then
        xCelInterceptMin = (1 - dblTolerance) * celIntercept1.Value
        xCelInterceptMax = (1 + dblTolerance) * celIntercept1.Value
    Else
        xCelInterceptMin = (1 + dblTolerance) * celIntercept1.Value
        xCelInterceptMax = (1 - dblTolerance) * celIntercept1.Value
    End If
    
    If celSlope3.Value >= 0 Then
        xCelSlope3Min = (1 - dblTolerance) * celSlope3.Value
        xCelSlope3Max = (1 + dblTolerance) * celSlope3.Value
    Else
        xCelSlope3Min = (1 + dblTolerance) * celSlope3.Value
        xCelSlope3Max = (1 - dblTolerance) * celSlope3.Value
    End If
    
    If Val(Application.Version) >= 14 Then
        Application.Run "SolverReset"  'Not OK with 2003 or 2007
        Application.Run "SolverOk", strCelSolve, 2, 0, strCellsToChg, 1, "GRG Nonlinear"
    Else
        Application.Run "SOLVER.Auto_open"
        Application.Run "SolverOk", strCelSolve, 2, 0, strCellsToChg
    End If
    Application.Run "SolverAdd", strCelIntercept, 3, xCelInterceptMin
    Application.Run "SolverAdd", strCelIntercept, 1, xCelInterceptMax
    Application.Run "SolverAdd", strCelSlope3, 2, 0
    Application.Run "SolverAdd", strNDB, 2, "0"
    
    intSolverSolve = Application.Run("SolverSolve", True)
    'gh for some reason line above is changing the display alerts state, so reset it below
    If gbSuspended Then
        Application.DisplayAlerts = False
    End If
    '**do we need to set it back after this attempted adjustment?
    'if so, then uncomment section below
'    If intSolverSolve <= 2 Then
'        Application.Run "SolverFinish", 1
'    Else
'        Application.Run "SolverFinish", 2
'    End If
    ActiveSheet.Calculate
ProcExit:
    On Error Resume Next

    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    If gcbDebug Then Debug.Print "Error in " & csProc & ". " & err.Number & ":" & err.Description
'    If err.Number = 13 Then
'        MsgBox "There was a problem with the model.", vbOKOnly + vbInformation, "Model Error"
'    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
'        MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
'    End If
    Resume ProcExit
    Resume
    
End Sub 'SolverOptimizeWeightedMean

Sub SolverOptimize1chgPt(celSolve As Range, celChgPt As Range, xMin As Double, xMax As Double, celIntercept1 As Range, celSlope3 As Range, Optional celSlope1 As Range)
   'gh November 2015 added error handling
   On Error GoTo ErrorHandler
   Const csProc As String = "SolverOptimize1chgPt"
    
   Dim strCelChgPt As String
   Dim strCelSolve As String
   Dim strCelIntercept As String
   Dim strCelSlope3 As String
   Dim strCelSlope1 As String
   Dim strCellsToChg As String
   Dim intSolverSolve As Double
    
   Dim xCelInterceptMin As Double
   Dim xCelInterceptMax As Double
   Dim xCelSlope1Min As Double
   Dim xCelSlope1Max As Double
   Dim xCelSlope3Min As Double
   Dim xCelSlope3Max As Double
    
   Dim dblTolerance As Double
   Dim strNDB As String
   Dim strMsg As String
   
   Dim boolBiasOK As Boolean
    
   strCelChgPt = celChgPt.Address
   strCelIntercept = celIntercept1.Address
   strCelSlope3 = celSlope3.Address
   strCelSolve = celSolve.Address
   strNDB = celSolve.Offset(6, 0).Address
    
   strCellsToChg = strCelChgPt & "," & strCelIntercept & "," & strCelSlope3
   If Not (IsNumeric(celSlope3) And IsNumeric(celIntercept1)) Then
      MsgBox gcsTooManyParamsErrMsg, vbCritical + vbOKOnly, "Model Overspecified"
      gbCancel = True
      gbPickingModel = True
      GoTo ProcExit
   End If
    
   If Not celSlope1 Is Nothing Then
      strCelSlope1 = celSlope1.Address
      strCellsToChg = strCellsToChg & "," & strCelSlope1
   End If
    
   dblTolerance = 0.25  'was 0.025 changed on 3-29-2021
   If strNrmlzBillingData = "NrmlzBillingData" Then
      dblTolerance = 0.04
      If xMin1 >= 0 Then
         xMin1 = (1 - dblTolerance) * xMin1
         xMax1 = (1 + dblTolerance) * xMax1
      Else
         xMin1 = (1 + dblTolerance) * xMin1
         xMax1 = (1 - dblTolerance) * xMax1
      End If
   ElseIf Len(celSolve.Offset(-2).Value) = 0 Then 'It's a Zero case
      dblTolerance = 0.03
   End If
   
   If celIntercept1.Value >= 0 Then
      xCelInterceptMin = (1 - dblTolerance) * celIntercept1.Value
      xCelInterceptMax = (1 + dblTolerance) * celIntercept1.Value
   Else
      xCelInterceptMin = (1 + dblTolerance) * celIntercept1.Value
      xCelInterceptMax = (1 - dblTolerance) * celIntercept1.Value
   End If
    
   If celSlope3.Value >= 0 Then
      xCelSlope3Min = (1 - dblTolerance) * celSlope3.Value
      xCelSlope3Max = (1 + dblTolerance) * celSlope3.Value
   Else
      xCelSlope3Min = (1 + dblTolerance) * celSlope3.Value
      xCelSlope3Max = (1 - dblTolerance) * celSlope3.Value
   End If
    
   If Not celSlope1 Is Nothing Then
      If celSlope1.Value >= 0 Then
         xCelSlope1Min = (1 - dblTolerance) * celSlope1.Value
         xCelSlope1Max = (1 + dblTolerance) * celSlope1.Value
      Else
         xCelSlope1Min = (1 + dblTolerance) * celSlope1.Value
         xCelSlope1Max = (1 - dblTolerance) * celSlope1.Value
      End If
   End If
    
   If Val(Application.Version) >= 14 Then
      Application.Run "SolverReset"  'Not OK with 2003 or 2007
      'SolverOptions(MaxTime, Iterations, Precision, AssumeLinear, StepThru, Estimates, Derivatives, SearchOption, IntTolerance, Scaling, Convergence,
      '  AssumeNonNeg, PopulationSize, RandomSeed, MultiStart, RequireBounds, MutationRate, MaxSubproblems, MaxIntegerSols, SolveWithout, MaxTimeNoImp)
      '      Application.Run "SolverOptions", 0, 0, 0.000001, , False, , 2, , , False, 0.0001, True
      '      Application.Run "SolverOk", strCelSolve, 2, 0, strCellsToChg, 1, "GRG Nonlinear"
   Else
      Application.Run "SOLVER.Auto_open"
      '      Application.Run "SolverOk", strCelSolve, 2, 0, strCellsToChg
   End If
   
   boolBiasOK = False
   If strNrmlzBillingData = "NrmlzBillingData" Then
      boolBiasOK = True
   ElseIf celSolve.Offset(6, 0).Value < 0.01 Then
      boolBiasOK = True 'Model has less than 1% bias after grid search
   End If
   
   If boolBiasOK = True Then
      Application.Run "SolverAdd", strCelChgPt, 3, xMin
      Application.Run "SolverAdd", strCelChgPt, 1, xMax
      Application.Run "SolverAdd", strCelIntercept, 3, xCelInterceptMin
      Application.Run "SolverAdd", strCelIntercept, 1, xCelInterceptMax
      Application.Run "SolverAdd", strCelSlope3, 3, xCelSlope3Min
      Application.Run "SolverAdd", strCelSlope3, 1, xCelSlope3Max
      If Not celSlope1 Is Nothing Then
         Application.Run "SolverAdd", strCelSlope1, 3, xCelSlope1Min
         Application.Run "SolverAdd", strCelSlope1, 1, xCelSlope1Max
      End If
   
      Application.Run "SolverAdd", strNDB, 2, "0"
      If Val(Application.Version) >= 14 Then
         Application.Run "SolverOk", strCelSolve, 2, 0, strCellsToChg, 1, "GRG Nonlinear"
      Else
         Application.Run "SolverOk", strCelSolve, 2, 0, strCellsToChg
      End If
   Else 'Change to solve to make bias=0.  Likely that model type is not correct.
      strMsg = "Sub-model bias is high.  Chosen model type might not be the most appropriate.  Solution will try and reduce bias, but may not be lowest RMSE."
      strMsg = strMsg & "Modeling will continue, but you should review the results.  If the bias persists, try a different model type.  This will usually be a model with fewer parameters."
'      If strAutomate <> "Automate" Then
'         MsgBox strMsg, vbOKOnly, "Model Type Selected May Not Be The Best Choice"
'      End If
      Application.Run "SolverAdd", strCelChgPt, 3, (xMin - 20 * (xMax - xMin))  '(xMin - 50 * (xMax - xMin))
      Application.Run "SolverAdd", strCelChgPt, 1, (xMax + 20 * (xMax - xMin))  '(xMax + 50 * (xMax - xMin))
      Application.Run "SolverAdd", strCelIntercept, 3, xCelInterceptMin - (5 * (xCelInterceptMax - xCelInterceptMin))  '(50 * (xCelInterceptMax - xCelInterceptMin))
      Application.Run "SolverAdd", strCelIntercept, 1, xCelInterceptMax + (5 * (xCelInterceptMax - xCelInterceptMin))  '(50 * (xCelInterceptMax - xCelInterceptMin))
      
      If xCelSlope3Min > 0 Then
         Application.Run "SolverAdd", strCelSlope3, 3, xCelSlope3Min * 0.5  '0.8
      Else
         Application.Run "SolverAdd", strCelSlope3, 3, xCelSlope3Min * 2  '1.25
      End If
      If xCelSlope3Max > 0 Then
         Application.Run "SolverAdd", strCelSlope3, 1, xCelSlope3Max * 2  '1.25
      Else
         Application.Run "SolverAdd", strCelSlope3, 1, xCelSlope3Max * 0.5 '0.8
      End If
      
      If Not celSlope1 Is Nothing Then
        If xCelSlope1Min > 0 Then
           Application.Run "SolverAdd", strCelSlope1, 3, xCelSlope1Min * 0.5  '0.8
        Else
           Application.Run "SolverAdd", strCelSlope1, 3, xCelSlope1Min * 2  '1.25
        End If
        If xCelSlope1Max > 0 Then
           Application.Run "SolverAdd", strCelSlope1, 1, xCelSlope1Max * 2  '1.25
        Else
           Application.Run "SolverAdd", strCelSlope1, 1, xCelSlope1Max * 0.5 '0.8
        End If
      
      End If
      strCelSolve = celSolve.Offset(6, 0).Address
      If Val(Application.Version) >= 14 Then
         Application.Run "SolverOk", strCelSolve, 3, 0, strCellsToChg, 1, "GRG Nonlinear"
      Else
         Application.Run "SolverOk", strCelSolve, 3, 0, strCellsToChg
      End If
   End If

   intSolverSolve = Application.Run("SolverSolve", True)
   'gh for some reason line above is changing the display alerts state, so reset it below
   If gbSuspended Then
      Application.DisplayAlerts = False
   End If

   If intSolverSolve <= 2 Then
      Application.Run "SolverFinish", 1
   Else
      Application.Run "SolverFinish", 2
   End If
   ' Application.Calculation = xlCalculationManual
   
ProcExit:
   On Error Resume Next

   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   If gcbDebug Then Debug.Print "Error in " & csProc & ". " & err.Number & ":" & err.Description
   If err.Number = 13 Then
      MsgBox "There was a problem with the model.", vbOKOnly + vbInformation, "Model Error"
   Else
      Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
      '        MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
   End If
   Resume ProcExit
   Resume
End Sub 'SolverOptimize1chgPt
Sub SolverOptimize2chgPts(celSolve As Range, celChgPt1 As Range, xMin1 As Double, xMax1 As Double, celChgPt2 As Range, xmin2 As Double, xmax2 As Double, celIntercept1 As Range, celSlope1 As Range, celSlope3 As Range, celIntercept3 As Range)
    
   On Error GoTo ErrorHandler
   Const csProc As String = "SolverOptimize2chgPts"
   Dim strCelChgPt1 As String
   Dim strCelChgPt2 As String
   Dim strCelSolve As String
   Dim strCelIntercept1 As String
   Dim strCelSlope1 As String
   Dim strCelSlope3 As String
   Dim strCelIntercept3 As String
   Dim strCellsToChg As String
   Dim intSolverSolve As Double
    
   Dim xCelIntercept1Min As Double
   Dim xCelIntercept1Max As Double
   Dim xCelSlope1Min As Double
   Dim xCelSlope1Max As Double
   Dim xCelSlope3Min As Double
   Dim xCelSlope3Max As Double
   Dim xCelIntercept3Min As Double
   Dim xCelIntercept3Max As Double
    
   Dim dblTolerance As Double
   Dim strNDB As String
    
   strCelChgPt1 = celChgPt1.Address
   strCelChgPt2 = celChgPt2.Address
   strCelIntercept1 = celIntercept1.Address
   strCelSlope1 = celSlope1.Address
   strCelSlope3 = celSlope3.Address
   strCelSolve = celSolve.Address
   strNDB = celSolve.Offset(6, 0).Address
    
   strCellsToChg = strCelChgPt1 & "," & strCelChgPt2 & "," & strCelIntercept1 & "," & strCelSlope1 & "," & strCelSlope3
    
   If Not (IsNumeric(celSlope1) And IsNumeric(celIntercept1)) Then
      MsgBox gcsTooManyParamsErrMsg, vbCritical + vbOKOnly, "Model Overspecified"
      gbCancel = True
      gbPickingModel = True
      GoTo ProcExit
   End If
    
   If Not celIntercept3 Is Nothing Then
      strCelIntercept3 = celIntercept3.Address
      strCellsToChg = strCellsToChg & "," & strCelSlope1
   End If

   dblTolerance = 0.02
   If strNrmlzBillingData = "NrmlzBillingData" Then
      dblTolerance = 0.05
      If xMin1 >= 0 Then
         xMin1 = (1 - dblTolerance) * xMin1
         xMax1 = (1 + dblTolerance) * xMax1
      Else
         xMin1 = (1 + dblTolerance) * xMin1
         xMax1 = (1 - dblTolerance) * xMax1
      End If
      If xmin2 >= 0 Then
         xmin2 = (1 - dblTolerance) * xmin2
         xmax2 = (1 + dblTolerance) * xmax2
      Else
         xmin2 = (1 + dblTolerance) * xmin2
         xmax2 = (1 - dblTolerance) * xmax2
      End If
   ElseIf Len(celSolve.Offset(-2).Value) = 0 Then 'It's a Zero case
        dblTolerance = 0.03
   End If
   'cell below has error as it's value which causes error accessing it
   If celIntercept1.Value >= 0 Then
      xCelIntercept1Min = (1 - dblTolerance) * celIntercept1.Value
      xCelIntercept1Max = (1 + dblTolerance) * celIntercept1.Value
   Else
      xCelIntercept1Min = (1 + dblTolerance) * celIntercept1.Value
      xCelIntercept1Max = (1 - dblTolerance) * celIntercept1.Value
   End If
    
   If celSlope1.Value >= 0 Then
      xCelSlope1Min = (1 - dblTolerance) * celSlope1.Value
      xCelSlope1Max = (1 + dblTolerance) * celSlope1.Value
   Else
      xCelSlope1Min = (1 + dblTolerance) * celSlope1.Value
      xCelSlope1Max = (1 - dblTolerance) * celSlope1.Value
   End If
    
   If celSlope3.Value >= 0 Then
      xCelSlope3Min = (1 - dblTolerance) * celSlope3.Value
      xCelSlope3Max = (1 + dblTolerance) * celSlope3.Value
   Else
      xCelSlope3Min = (1 + dblTolerance) * celSlope3.Value
      xCelSlope3Max = (1 - dblTolerance) * celSlope3.Value
   End If
    
   If Not celIntercept3 Is Nothing Then
      ''''' The next line can cause an error in rare circumstances, when there are no (or too few?) points in the middle regression range.
      If celIntercept3.Value >= 0 Then
         xCelIntercept3Min = (1 - dblTolerance) * celIntercept3.Value
         xCelIntercept3Max = (1 + dblTolerance) * celIntercept3.Value
      Else
         xCelIntercept3Min = (1 + dblTolerance) * celIntercept3.Value
         xCelIntercept3Max = (1 - dblTolerance) * celIntercept3.Value
      End If
   End If
    
   If Val(Application.Version) >= 14 Then
      Application.Run "SolverReset"  'Not OK with 2003 or 2007
'      Application.Run "SolverOk", strCelSolve, 2, 0, strCellsToChg, 1, "GRG Nonlinear"
   Else
      Application.Run "SOLVER.Auto_open"
'      Application.Run "SolverOk", strCelSolve, 2, 0, strCellsToChg
   End If
   Application.Run "SolverAdd", strCelChgPt1, 3, xMin1
   Application.Run "SolverAdd", strCelChgPt1, 1, xMax1
   Application.Run "SolverAdd", strCelChgPt2, 3, xmin2
   Application.Run "SolverAdd", strCelChgPt2, 1, xmax2
   Application.Run "SolverAdd", strCelIntercept1, 3, xCelIntercept1Min
   Application.Run "SolverAdd", strCelIntercept1, 1, xCelIntercept1Max
   Application.Run "SolverAdd", strCelSlope1, 3, xCelSlope1Min
   Application.Run "SolverAdd", strCelSlope1, 1, xCelSlope1Max
   Application.Run "SolverAdd", strCelSlope3, 3, xCelSlope3Min
   Application.Run "SolverAdd", strCelSlope3, 1, xCelSlope3Max
   If Not celIntercept3 Is Nothing Then
      Application.Run "SolverAdd", strCelIntercept3, 3, xCelIntercept3Min
      Application.Run "SolverAdd", strCelIntercept3, 1, xCelIntercept3Max
   End If
   Application.Run "SolverAdd", strNDB, 2, "0"
    
   If Val(Application.Version) >= 14 Then
      Application.Run "SolverOk", strCelSolve, 2, 0, strCellsToChg, 1, "GRG Nonlinear"
   Else
      Application.Run "SolverOk", strCelSolve, 2, 0, strCellsToChg
   End If
    
   intSolverSolve = Application.Run("SolverSolve", True)
   'gh for some reason line above is changing the display alerts state, so reset it below
   If gbSuspended Then
      Application.DisplayAlerts = False
   End If
    
   If intSolverSolve <= 2 Then
      '        SolverFinish KeepFinal:=1
      Application.Run "SolverFinish", 1
   Else
      '        SolverFinish KeepFinal:=2
      Application.Run "SolverFinish", 2
   End If
ProcExit:
   On Error Resume Next
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   If gcbDebug Then Debug.Print err.Number & ":" & err.Description
   If err.Number = 5 Then
      Call ShowError("There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected", 0)
      'MsgBox "There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected"
   Else
      Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0, "")
      'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
   End If
   Resume ProcExit
   Resume
    
End Sub 'SolverOptimize2chgPts
