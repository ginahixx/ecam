Attribute VB_Name = "modrMandVchgPtSearch"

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

Sub GridSearch1()
    Dim WS As Worksheet
        iPT = 1
        Call Find1ChgPt(3, 0)
    Set WS = Nothing
End Sub

Sub Find1ChgPt(iParams As Integer, iHeat3p As Integer, Optional boolUseSolver As Boolean)
   'gh November 2015 added error handling
   On Error GoTo ErrorHandler
   Const csProc As String = "Find1ChgPt"
    
   Dim xChgPt As Double
   Dim xChgPt_best As Double
   Dim xMin As Double
   Dim xMax As Double
'   Dim xMinChk As Double
   Dim xMin1 As Double
   Dim xMax1 As Double
   Dim xStep As Double
   Dim ySolve As Double
   Dim ySolveMin As Double
   Dim iNumIntervals As Integer
   Dim iLoop As Integer
   Dim iLoopMax As Integer
   Dim xResolution As Double
    
   Dim time1 As Double
   Dim time2 As Double
   Dim time3 As Double
   Dim time4 As Double
   Dim deltaTime1to2 As Double
   Dim deltaTime2to3 As Double
   Dim deltaTime3to4 As Double
   
   Dim Elapsed As Double
   Dim strElapsed As String
    
   Dim celSolve As Range
   Dim celChgPt As Range
   Dim celIntercept1 As Range
   Dim celSlope2 As Range
   Dim celSlope1 As Range

   time1 = Now()

   Application.ScreenUpdating = False
    
   Set celSolve = celMinimize(iPT)
   '''*** New on 4/11/2018 for models forcing one side to zero
   If Right(celMinimize(iPT).End(xlUp).Value, 4) = "Zero" Then
      Set celSolve = celMinimize(iPT).Offset(0, -2)
      celMinimize(iPT).Offset(0, -2).FormulaR1C1 = "=10000000*abs(R[+6]C[+2]) + RC[+2]"
      '   celMinimize(iPT).Offset(0, -2).FormulaR1C1 = "=100*abs(R[+6]C[+2])*RC[+2] + RC[+2]"
   End If
   '''*** End of New on 4/11/2018 for models forcing one side to zero
   
   Set celChgPt = celChgPtLow(iPT)
   Set celIntercept1 = celInterceptLow(iPT)
   Set celSlope2 = celSlopeHigh(iPT)
   If iParams > 3 Then
      Set celSlope1 = celSlopeLow(iPT)
   Else
      Set celSlope1 = Nothing
   End If
   If iHeat3p = 1 Then
      Set celIntercept1 = celInterceptHigh(iPT)
      Set celSlope2 = celSlopeLow(iPT)
   End If
    
   xMin = Evaluate(ActiveSheet.Names("pt" & iPT & "Field01Small3").RefersTo)
   If strNrmlzBillingData = "NrmlzBillingData" Then xMin = Evaluate(ActiveSheet.Names("pt" & iPT & "Field01Small2").RefersTo)
   xMax = Evaluate(ActiveSheet.Names("pt" & iPT & "Field01Large3").RefersTo)
   If ActiveSheet.PivotTables("ptECAM" & iPT).RowRange.Cells.Count < 8 Then
      xMin = Evaluate(ActiveSheet.Names("pt" & iPT & "Field01Small2").RefersTo)
      xMax = Evaluate(ActiveSheet.Names("pt" & iPT & "Field01Large2").RefersTo)
   End If
   
   xResolution = (xMax - xMin) * 0.0002  '*** was 0.001 changed on 2018/03/18 so that Solver would seldom be needed. '*** was 0.0025, changed on 12/28/2015
   xMin1 = xMin + xResolution
   xMax1 = xMax - xResolution

   xChgPt = xMin1
   celChgPt.Value = xChgPt

   ActiveSheet.Calculate
   ySolve = celSolve.Value
   ySolveMin = ySolve + 0.0001

   iLoopMax = 20
   iNumIntervals = 8 '20  ' 12  'was 12 on 7/26/2015  *** Reduced to 8 on 11/16/2016 because first pass is set to finer increment below
   If gcbDebug = True Then Debug.Print xMin1, xMax1, iNumIntervals
   For iLoop = 1 To iLoopMax
      xStep = (xMax1 - xMin1) / iNumIntervals
      If iLoop = 1 Then xStep = (xMax1 - xMin1) / 50  'Was 20 Changed on 5/2/2021 after testing site 24 4p models   'New line as of 11/16/2016 ***
      If (xMax1 - xMin1) > xResolution Then
         For xChgPt = xMin1 To xMax1 Step xStep
            Application.StatusBar = "Test Change Point = " & Format(xChgPt, "#,###.000") & "  iLoop = " & iLoop
            celChgPt.Value = xChgPt
            ActiveSheet.Calculate
            ActiveSheet.Calculate
            If Not IsError(celSolve.Value) Then
               If celSolve.Value < ySolveMin Then
                  ySolveMin = celSolve.Value
                  xChgPt_best = xChgPt
               End If
            End If
         Next xChgPt
      Else
         Exit For
      End If
      xMin1 = xChgPt_best - 1 * xStep '- 0.75 * xStep
      xMax1 = xChgPt_best + 1 * xStep '+ 0.75 * xStep
   Next iLoop
    
   If boolUseSolver = True Then
        celChgPt.Value = xChgPt_best
        xMin1 = xChgPt_best - 0.02 * (xMax - xMin)  'xChgPt_best - 0.01 * (xMax - xMin) changed on 3-27-2021
        If xMin1 < xMin Then xMin1 = xMin
        If xMin1 < (xMin + xResolution) Then xMin1 = xMin + xResolution
        xMax1 = xChgPt_best + 0.02 * (xMax - xMin)  'xmax1 = xChgPt_best + 0.01 * (xMax - xMin)  changed on 3-27-2021
        If xMax1 > xMax Then xMax1 = xMax
        ActiveSheet.Calculate
        
        time2 = Now()
         
        'Debug.Print Application.Calculation
        Call SolverOptimize1chgPt(celSolve, celChgPt, xMin1, xMax1, celIntercept1, celSlope2, celSlope1)
        'Debug.Print Application.Calculation
        If gbCancel Then GoTo ProcExit
        
        time3 = Now()
        
        '''*** New on 4/11/2018 for models forcing one side to zero
        If Right(celMinimize(iPT).End(xlUp).Value, 4) = "Zero" Then
             celSolve.ClearContents
             celSolve.Offset(6, 0).ClearContents
        End If
        '''*** End of New on 4/11/2018 for models forcing one side to zero
   End If
   
   ActiveSheet.Calculate
   
   time4 = Now()
   
   deltaTime1to2 = (time2 - time1) * 24 * 60 * 60
   deltaTime2to3 = (time3 - time2) * 24 * 60 * 60
   deltaTime3to4 = (time4 - time3) * 24 * 60 * 60
   
   If gcbDebug Then Debug.Print "Find1ChgPt", deltaTime1to2, deltaTime2to3, deltaTime3to4
    
ProcExit:
   On Error Resume Next
   Application.StatusBar = ""
   Set celSolve = Nothing
   Set celChgPt = Nothing
   Set celIntercept1 = Nothing
   Set celSlope2 = Nothing
   Set celSlope1 = Nothing
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   Debug.Print "Error in " & csProc & ". " & err.Number & ":" & err.Description
   If err.Number = 13 Then 'Type mismatch
      MsgBox "There was a problem processing the model you selected.", vbOKOnly + vbInformation, "Model Error"
   Else
      Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
      '        MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
   End If
   Resume ProcExit
   Resume

End Sub 'Find1ChgPt

Sub Find1ChgPt2(iParams As Integer, iHeat3p As Integer, Optional boolUseSolver As Boolean)
   'gh November 2015 added error handling
   On Error GoTo ErrorHandler
   Const csProc As String = "Find1ChgPt"
    
   Dim xChgPt As Double
   Dim xChgPt_best As Double
   Dim xMin As Double
   Dim xMax As Double
'   Dim xMinChk As Double
   Dim xMin1 As Double
   Dim xMax1 As Double
   Dim xStep As Double
   Dim ySolve As Double
   Dim ySolveMin As Double
   Dim iNumIntervals As Integer
   Dim iLoop As Integer
   Dim iLoopMax As Integer
   Dim xResolution As Double
    
   Dim time1 As Double
   Dim time2 As Double
   Dim time3 As Double
   Dim time4 As Double
   Dim deltaTime1to2 As Double
   Dim deltaTime2to3 As Double
   Dim deltaTime3to4 As Double
   
   Dim Elapsed As Double
   Dim strElapsed As String
    
   Dim celSolve As Range
   Dim celChgPt As Range
   Dim celIntercept1 As Range
   Dim celSlope2 As Range
   Dim celSlope1 As Range

   time1 = Now()

   Application.ScreenUpdating = False
    
   Set celSolve = celMinimize(iPT)
   '''*** New on 4/11/2018 for models forcing one side to zero
   If Right(celMinimize(iPT).End(xlUp).Value, 4) = "Zero" Then
      Set celSolve = celMinimize(iPT).Offset(0, -2)
      celMinimize(iPT).Offset(0, -2).FormulaR1C1 = "=10000000*abs(R[+6]C[+2]) + RC[+2]"
      '   celMinimize(iPT).Offset(0, -2).FormulaR1C1 = "=100*abs(R[+6]C[+2])*RC[+2] + RC[+2]"
   End If
   '''*** End of New on 4/11/2018 for models forcing one side to zero
   
   Set celChgPt = celChgPtLow(iPT)
   Set celIntercept1 = celInterceptLow(iPT)
   Set celSlope2 = celSlopeHigh(iPT)
   If iParams > 3 Then
      Set celSlope1 = celSlopeLow(iPT)
   Else
      Set celSlope1 = Nothing
   End If
   If iHeat3p = 1 Then
      Set celIntercept1 = celInterceptHigh(iPT)
      Set celSlope2 = celSlopeLow(iPT)
   End If
    
   xMin = Evaluate(ActiveSheet.Names("pt" & iPT & "Field01Small3").RefersTo)
   If strNrmlzBillingData = "NrmlzBillingData" Then xMin = Evaluate(ActiveSheet.Names("pt" & iPT & "Field01Small2").RefersTo)
   '    xmin = Evaluate(ActiveSheet.Names("pt" & iPT & "Field01Small6").RefersTo)
   xMax = Evaluate(ActiveSheet.Names("pt" & iPT & "Field01Large3").RefersTo)
   xResolution = (xMax - xMin) * 0.0002  '*** was 0.001 changed on 2018/03/18 so that Solver would seldom be needed. '*** was 0.0025, changed on 12/28/2015
   xMin1 = xMin + xResolution
   xMax1 = xMax - xResolution

   xChgPt = xMin1
   celChgPt.Value = xChgPt

   ActiveSheet.Calculate
   ySolve = celSolve.Value
   ySolveMin = ySolve + 0.0001

   iLoopMax = 20
   iNumIntervals = 8 '20  ' 12  'was 12 on 7/26/2015  *** Reduced to 8 on 11/16/2016 because first pass is set to finer increment below
   If gcbDebug = True Then Debug.Print xMin1, xMax1, iNumIntervals
   For iLoop = 1 To iLoopMax
      xStep = (xMax1 - xMin1) / iNumIntervals
      If iLoop = 1 Then xStep = (xMax1 - xMin1) / 20 'New line as of 11/16/2016 ***
      If (xMax1 - xMin1) > xResolution Then
         For xChgPt = xMin1 To xMax1 Step xStep
            Application.StatusBar = "Test Change Point = " & Format(xChgPt, "#,###.000") & "  iLoop = " & iLoop
            celChgPt.Value = xChgPt
            ActiveSheet.Calculate
            Debug.Print "ChgPt", xChgPt, "NDB", Range("AE10").Value
            If Not IsError(celSolve.Value) Then
               If celSolve.Value < ySolveMin Then
                  ySolveMin = celSolve.Value
                  xChgPt_best = xChgPt
               End If
            End If
'   Debug.Print "ChgPt= " & Format(xChgPt, "0.00"), "Bias= " & Format(Range("C10").Value, "0.00"), "ResidsSq= " & Format(celSolve.Value, "#,##0"), "InterceptLow= " & Format(Range("D11").Value, "0.0"), "InterceptHigh= " & Format(Range("F11").Value, "0.0"), "SlopeHigh= " & Format(Range("F12").Value, "0.000")
'   Debug.Print "ChgPt= " & Format(xChgPt, "0.00"), "Bias= " & Format(Range("Q10").Value, "0.00"), "ResidsSq= " & Format(celSolve.Value, "#,##0"), "InterceptLow= " & Format(Range("R11").Value, "0.0"), "InterceptHigh= " & Format(Range("T11").Value, "0.0"), "SlopeHigh= " & Format(Range("T12").Value, "0.000")
         Next xChgPt
      Else
         Exit For
      End If
      xMin1 = xChgPt_best - 1 * xStep '- 0.75 * xStep
      xMax1 = xChgPt_best + 1 * xStep '+ 0.75 * xStep
   Next iLoop
    
   If boolUseSolver = True Then
        celChgPt.Value = xChgPt_best
        xMin1 = xChgPt_best - 0.02 * (xMax - xMin)  'xChgPt_best - 0.01 * (xMax - xMin) changed on 3-27-2021
        If xMin1 < xMin Then xMin1 = xMin
        If xMin1 < (xMin + xResolution) Then xMin1 = xMin + xResolution
        xMax1 = xChgPt_best + 0.02 * (xMax - xMin)  'xmax1 = xChgPt_best + 0.01 * (xMax - xMin)  changed on 3-27-2021
        If xMax1 > xMax Then xMax1 = xMax
        ActiveSheet.Calculate
        
        time2 = Now()
         
        'Debug.Print Application.Calculation
        Call SolverOptimize1chgPt(celSolve, celChgPt, xMin1, xMax1, celIntercept1, celSlope2, celSlope1)
        'Debug.Print Application.Calculation
        If gbCancel Then GoTo ProcExit
        
        time3 = Now()
        
        '''*** New on 4/11/2018 for models forcing one side to zero
        If Right(celMinimize(iPT).End(xlUp).Value, 4) = "Zero" Then
             celSolve.ClearContents
             celSolve.Offset(6, 0).ClearContents
        End If
        '''*** End of New on 4/11/2018 for models forcing one side to zero
   End If
   
   ActiveSheet.Calculate
   
   time4 = Now()
   
   deltaTime1to2 = (time2 - time1) * 24 * 60 * 60
   deltaTime2to3 = (time3 - time2) * 24 * 60 * 60
   deltaTime3to4 = (time4 - time3) * 24 * 60 * 60
   
   If gcbDebug Then Debug.Print "Find1ChgPt", deltaTime1to2, deltaTime2to3, deltaTime3to4
    
ProcExit:
   On Error Resume Next
   Application.StatusBar = ""
   Set celSolve = Nothing
   Set celChgPt = Nothing
   Set celIntercept1 = Nothing
   Set celSlope2 = Nothing
   Set celSlope1 = Nothing
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   Debug.Print "Error in " & csProc & ". " & err.Number & ":" & err.Description
   If err.Number = 13 Then 'Type mismatch
      MsgBox "There was a problem processing the model you selected.", vbOKOnly + vbInformation, "Model Error"
   Else
      Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
      '        MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
   End If
   Resume ProcExit
   Resume

End Sub 'Find1ChgPt2

Sub Find2ChgPts(iParams, Optional boolUseSolver As Boolean)
   'gh November 2015 added error handling
   On Error GoTo ErrorHandler
   Const csProc As String = "Find2ChgPts"
    
   Dim xChgPt1 As Double
   Dim xChgPt1_best As Double
   Dim xMin As Double
   Dim xMax As Double
   Dim xMin1 As Double
   Dim xMax1 As Double
   Dim xChgPt2 As Double
   Dim xStep1 As Double
   Dim xChgPt2_best As Double
   Dim xmin2 As Double
   Dim xMinChk As Double
   Dim xmax2 As Double
   Dim xStep2 As Double
   Dim ySolve As Double
   Dim ySolveMin As Double
   Dim iNumIntervals1 As Integer
   Dim iNumIntervals2 As Integer
   Dim iLoop As Integer
   Dim iLoopMax As Integer
   Dim xResolution As Double
    
   Dim celSolve As Range
   Dim celChgPt1 As Range
   Dim celChgPt2 As Range
   Dim celIntercept1 As Range
   Dim celSlope1 As Range
   Dim celSlope3 As Range
   Dim celIntercept3 As Range

   Dim time1 As Double
   Dim time2 As Double
   Dim time3 As Double
   Dim time4 As Double
   Dim deltaTime1to2 As Double
   Dim deltaTime2to3 As Double
   Dim deltaTime3to4 As Double
    
   time1 = Now()

   Application.ScreenUpdating = False
    
   Set celSolve = celMinimize(iPT)
      '''*** New on 4/11/2018 for models forcing one side to zero
   If Right(celMinimize(iPT).End(xlUp).Value, 4) = "Zero" Then
      Set celSolve = celMinimize(iPT).Offset(0, -2)
      celMinimize(iPT).Offset(0, -2).FormulaR1C1 = "=10000000*abs(R[+6]C[+2]) + RC[+2]"
      '   celMinimize(iPT).Offset(0, -2).FormulaR1C1 = "=100*abs(R[+6]C[+2])*RC[+2] + RC[+2]"
   End If
   '''*** End of New on 4/11/2018 for models forcing one side to zero

   Set celChgPt1 = celChgPtLow(iPT)
   Set celChgPt2 = celChgPtHigh(iPT)
   Set celIntercept1 = celInterceptLow(iPT)
   Set celSlope1 = celSlopeLow(iPT)
   Set celSlope3 = celSlopeHigh(iPT)
   If iParams > 5 Then
      Set celIntercept3 = celInterceptHigh(iPT)
   Else
      Set celIntercept3 = Nothing
   End If

   xMin = Evaluate(ActiveSheet.Names("pt" & iPT & "Field01Small3").RefersTo)
   If strNrmlzBillingData = "NrmlzBillingData" Then xMin = Evaluate(ActiveSheet.Names("pt" & iPT & "Field01Small2").RefersTo)
   '    xmin = Evaluate(ActiveSheet.Names("pt" & iPT & "Field01Small6").RefersTo)
   xMax = Evaluate(ActiveSheet.Names("pt" & iPT & "Field01Large3").RefersTo)
   
   xResolution = (xMax - xMin) * 0.005    '***was 0.0025. Changed on 2018-03-18 to get to Solver quicker, since Solver may be quicker with multiple variables.
   'triggers an error 13 when the list is less than the small value parameter of 6. Added trap for error in error handler 7-18-16
   xMinChk = Evaluate(ActiveSheet.Names("pt" & iPT & "Field01Small6").RefersTo) + 1 * xResolution  'was 0.1*xResolution.  Changed on 12/18/2015
   xMin1 = xMin + xResolution
   xMax1 = xMax - xResolution
   xmax2 = xMax
    
   '   xChgPt1 = xmin '+ 1
   xChgPt1 = xMin1
   celChgPt1.Value = xChgPt1
   celChgPt2.Value = xChgPt1 + 2 * xResolution '''''''''''''
   If celChgPt2.Value < xMinChk Then celChgPt2.Value = xMinChk
    
   ActiveSheet.Calculate
   ySolve = celSolve.Value
   ySolveMin = ySolve + 0.0001

   iLoopMax = 20
   iNumIntervals1 = 8 '25 '12 '8 '5   WAS 12 on 7/26/2015  *** Reduced to 8 on 11/16/2016 because first pass is set to finer increment below
   If strNrmlzBillingData = "NrmlzBillingData" Then iNumIntervals1 = 20
   iNumIntervals2 = 8 '25 '12 '8 '5   WAS 12 on 7/26/2015  *** Reduced to 8 on 11/16/2016 because first pass is set to finer increment below
   If strNrmlzBillingData = "NrmlzBillingData" Then iNumIntervals2 = 20
   For iLoop = 1 To iLoopMax
      xStep1 = (xMax1 - xMin1) / iNumIntervals1
      If iLoop = 1 Then xStep1 = (xMax1 - xMin1) / 20 'New line as of 11/16/2016 ***
      xStep2 = (xmax2 - xmin2) / iNumIntervals2
      If iLoop = 1 Then xStep2 = (xmax2 - xmin2) / 20 'New line as of 11/16/2016 ***
      If (xMax1 - xMin1) > xResolution Or (xmax2 - xmin2) > xResolution Then  '''''''''''''''''''''
         For xChgPt1 = xMin1 To xMax1 Step xStep1
            Application.StatusBar = "Test Chg.Pt. 1 = " & Format(xChgPt1, "#,###.000") & "  Chg.Pt.  2 = " & Format(xChgPt2, "#,###.000") & " iLoop = " & iLoop
            celChgPt1.Value = xChgPt1
            If (xmax2 - xmin2) > xResolution Then  '''''''''''''''''''''''''''''''''''''''''''''''
               If xmin2 < (xChgPt1 + xResolution) Then xmin2 = xChgPt1 + xResolution  '''''''''''
               For xChgPt2 = xmin2 To xmax2 Step xStep2
                  Application.StatusBar = "Test Chg.Pt. 1 = " & Format(xChgPt1, "#,###.000") & "  Chg.Pt.  2 = " & Format(xChgPt2, "#,###.000") & " iLoop = " & iLoop
                  celChgPt2.Value = xChgPt2
                  ActiveSheet.Calculate
                  If Not IsError(celSolve.Value) Then
                     If celSolve.Value < ySolveMin Then
                        ySolveMin = celSolve.Value
                        xChgPt1_best = xChgPt1
                        xChgPt2_best = xChgPt2
                     End If
                  End If
               Next xChgPt2
            End If '(xMax2 - xMin2) > xResolution
         Next xChgPt1
'      Else
'         Exit For
      End If '(xmax1 - xmin1) > xResolution Or (xmax2 - xmin2) > xResolution
        
      time2 = Now()
        
      xMin1 = xChgPt1_best - 1 * xStep1 ' - 0.75 * xStep1
      xMax1 = xChgPt1_best + 1 * xStep1 ' + 0.75 * xStep1
      xmin2 = xChgPt2_best - 1 * xStep2 ' - 0.75 * xStep2
      If xStep1 > xStep2 Then xmin2 = xChgPt2_best - 1 * xStep1
      If xmin2 < (xMin1 + xResolution) Then xmin2 = xMin1 + xResolution
      xmax2 = xChgPt2_best + 1 * xStep2 ' + 0.75 * xStep2
      If xStep1 > xStep2 Then xmax2 = xChgPt2_best + 1 * xStep1
      If xmax2 > xMax Then xmax2 = xMax
   Next iLoop
    
   If boolUseSolver = True Then
        celChgPt1.Value = xChgPt1_best
        celChgPt2.Value = xChgPt2_best
        xMin1 = xChgPt1_best - 0.01 * (xMax - xMin)
        If xMin1 < (xMin + xResolution) Then xMin1 = xMin + xResolution
        xMax1 = xChgPt1_best + 0.01 * (xMax - xMin)
        xmin2 = xChgPt2_best - 0.01 * (xMax - xMin)
        If xmin2 < xMax1 Then xmin2 = xMax1 + xResolution
        xmax2 = xChgPt2_best + 0.01 * (xMax - xMin)
        If xmax2 > (xMax - xResolution) Then xmax2 = xMax - xResolution
         
        Call SolverOptimize2chgPts(celSolve, celChgPt1, xMin1, xMax1, celChgPt2, xmin2, xmax2, celIntercept1, celSlope1, celSlope3, celIntercept3)
        If gbCancel Then GoTo ProcExit
        
        time3 = Now()
        '''*** New on 4/11/2018 for models forcing one side to zero
        If Right(celMinimize(iPT).End(xlUp).Value, 4) = "Zero" Then
             celSolve.ClearContents
             celSolve.Offset(6, 0).ClearContents
        End If
        '''*** End of New on 4/11/2018 for models forcing one side to zero
   End If
    
   ActiveSheet.Calculate
      time4 = Now()
   
   deltaTime1to2 = (time2 - time1) * 24 * 60 * 60
   deltaTime2to3 = (time3 - time2) * 24 * 60 * 60
   deltaTime3to4 = (time4 - time3) * 24 * 60 * 60
   
'   Debug.Print "Find2ChgPts", deltaTime1to2, deltaTime2to3, deltaTime3to4
    
ProcExit:
   On Error Resume Next
   
   Application.StatusBar = ""
   Set celSolve = Nothing
   Set celChgPt1 = Nothing
   Set celChgPt2 = Nothing
   Set celIntercept1 = Nothing
   Set celSlope1 = Nothing
   Set celSlope3 = Nothing
   Set celIntercept3 = Nothing
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   Debug.Print "Error in " & csProc & ". " & err.Number & ":" & err.Description
   If err.Number = 13 Then 'Type mismatch
      If xMinChk = 0 Then
         MsgBox gcsTooManyParamsErrMsg, vbCritical + vbOKOnly, "Model Overspecified"
         gbCancel = True
      Else
         MsgBox "There was a problem processing the model you selected.", vbOKOnly + vbInformation, "Model Error"
      End If
   Else
      Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
      '        MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
   End If
   Resume ProcExit
   Resume
End Sub 'Find2ChgPts
