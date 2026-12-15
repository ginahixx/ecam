Attribute VB_Name = "modrMandVsignifChecksForModel"
Public boolUse1p As Boolean
Public boolUse2p As Boolean
Public boolUse3pC As Boolean
Public boolUse3pH As Boolean

Sub Check2pSubModelSignif()
    boolUse1p = False
    Call Check2pSlope
    
    If boolUse1p = True Then
        Range(rngFirstRegressEqn(iPT).Offset(0, 1), rngFirstRegressEqn(iPT).Offset(25, 3)).Clear
        Call MeanModel
    End If
End Sub

Sub Check2pSlope()
'   This Sub is used to compare the two slopes of a 4p model to see if they are statistically different.
'   It also checks for a very low RSQ.
'   If not, the model reverts to 2p.

    Dim Slope As Double
    Dim SlopeSE As Double
    
    Dim tStat As Double
    Dim tStatSlope As Double
    
    Dim RSQ As Range
    Dim CVRMSE As Range
    
    Set RSQ = Evaluate(ActiveSheet.Names("RSQd" & iPT).RefersTo)
    Set CVRMSE = RSQ.Offset(1, 0)
    If RSQ.Value < 0.3 And CVRMSE.Value > 0.25 Then
        boolUse1p = True
    Else
        tStat = Evaluate(ActiveSheet.Names("tStat" & iPT).RefersTo)
        tStatSlope = Evaluate(ActiveSheet.Names("tStat" & iPT).RefersTo).Offset(2, 0)
        
        If Abs(tStatSlope) < tStat Then
            boolUse1p = True
        End If
    End If
    
End Sub

Sub Check4pSubModelSignif()
    boolUse1p = False
    boolUse2p = False
    boolUse3pC = False
    boolUse3pH = False
    Call Compare4pSlopes
    
    If boolUse1p = True Then
        Range(rngFirstRegressEqn(iPT).Offset(0, 1), rngFirstRegressEqn(iPT).Offset(25, 3)).Clear
        Call MeanModel
    End If
    If boolUse2p = True Then
        Range(rngFirstRegressEqn(iPT).Offset(0, 1), rngFirstRegressEqn(iPT).Offset(25, 3)).Clear
        Call TwoP
    End If
    If boolUse3pC = True Then
        Range(rngFirstRegressEqn(iPT).Offset(0, 1), rngFirstRegressEqn(iPT).Offset(25, 3)).Clear
        Call ThreePcool
    End If
    If boolUse3pH = True Then
        Range(rngFirstRegressEqn(iPT).Offset(0, 1), rngFirstRegressEqn(iPT).Offset(25, 3)).Clear
        Call ThreePheat
    End If
End Sub

Sub Compare4pSlopes()
'   This Sub is used to compare the two slopes of a 4p model to see if they are statistically different.
'   It also checks the RSQ
'   If slopes are not significant, the model reverts to either 2p or 3p.
'   If RSQ is really low, the model reverts to 1p.

    Dim SlopeLow As Double
    Dim SlopeLowMin As Double
    Dim SlopeLowMax As Double
    Dim SlopeLowSE As Double
    
    Dim SlopeHigh As Double
    Dim SlopeHighMin As Double
    Dim SlopeHighMax As Double
    Dim SlopeHighSE As Double
    
    Dim tStatLow As Double
    Dim tStatHigh As Double
    Dim tStatSlopeLow As Double
    Dim tStatSlopeHigh As Double
    
    Dim strModelCategory As String
    
    Dim RSQ As Range
    Dim CVRMSE As Range
    
    Set RSQ = Evaluate(ActiveSheet.Names("RSQd" & iPT).RefersTo)
    Set CVRMSE = RSQ.Offset(1, 0)
    If RSQ.Value < 0.25 And CVRMSE.Value > 0.3 Then
        boolUse1p = True
    Else

        strModelCategory = Evaluate(ActiveSheet.Names("tStatLow" & iPT).RefersTo).Offset(12, -1)
        
        tStatLow = Evaluate(ActiveSheet.Names("tStatLow" & iPT).RefersTo)
        nLow = Evaluate(ActiveSheet.Names("nLow" & iPT).RefersTo)
        If nLow >= 3 Then
            tStatSlopeLow = Evaluate(ActiveSheet.Names("tStatLow" & iPT).RefersTo).Offset(2, 0)
        Else
            tStatSlopeLow = 1
        End If
        
        tStatHigh = Evaluate(ActiveSheet.Names("tStatHigh" & iPT).RefersTo)
        nHigh = Evaluate(ActiveSheet.Names("nHigh" & iPT).RefersTo)
        If nHigh >= 3 Then
            tStatSlopeHigh = Evaluate(ActiveSheet.Names("tStatHigh" & iPT).RefersTo).Offset(2, 0)
        Else
            tStatSlopeHigh = 1
        End If
        
        If Abs(tStatSlopeLow) < tStatLow And Abs(tStatSlopeHigh) < tStatHigh Then
            boolUse2p = True
        End If
        
        If boolUse2p = False Then
            SlopeLow = Evaluate(ActiveSheet.Names("SlopeLow" & iPT).RefersTo)
            If nLow >= 3 Then
                SlopeLowSE = Evaluate(ActiveSheet.Names("SlopeLow" & iPT).RefersTo).Offset(2, 0)
            Else
                SlopeLowSE = 0.000001
            End If
                SlopeHigh = Evaluate(ActiveSheet.Names("SlopeHigh" & iPT).RefersTo)
            If nHigh >= 3 Then
                SlopeHighSE = Evaluate(ActiveSheet.Names("SlopeHigh" & iPT).RefersTo).Offset(2, 0)
            Else
                SlopeHighSE = 0.000001
            End If
            
            SlopeLowMin = SlopeLow - SlopeLowSE * tStatLow
            SlopeLowMax = SlopeLow + SlopeLowSE * tStatLow
            SlopeHighMin = SlopeHigh - SlopeHighSE * tStatHigh
            SlopeHighMax = SlopeHigh + SlopeHighSE * tStatHigh
            
            If SlopeLow < SlopeHigh And SlopeLowMax > SlopeHighMin Then
                boolUse2p = True
            End If
            If SlopeLow >= SlopeHigh And SlopeLowMin < SlopeHighMax Then
                boolUse2p = True
            End If
        End If
    
        If boolUse2p = False Then
            If SlopeLow > 0 And Abs(tStatSlopeHigh) < tStatHigh Then
                boolUse2p = True
            End If
            If SlopeHigh < 0 And Abs(tStatSlopeLow) < tStatLow Then
                boolUse2p = True
            End If
        End If
        
        If boolUse2p = False Then
    '   Checks for 3p
            If SlopeLow < 0 And Abs(tStatSlopeLow) > tStatLow And Abs(tStatSlopeHigh) < tStatHigh Then
                boolUse3pH = True
            End If
            If SlopeHigh > 0 And Abs(tStatSlopeHigh) > tStatHigh And Abs(tStatSlopeLow) < tStatLow Then
                boolUse3pC = True
            End If
        End If
        
        If boolUse2p = False And boolUse3pH = False And boolUse3pC = False Then
            If SlopeLow > 0 And SlopeHigh < 0 Then
                boolUse2p = True
            End If
        End If
        
    '    If Left(strModelCategory, 2) = "Ho" And boolUse3pH = False And boolUse3pC = False Then
    '        If SlopeLow > 0 And SlopeHigh < 0 Then
    '            boolUse2p = True
    '        End If
    '    End If
    End If
    
'    Debug.Print "Compare Slopes", "iPT", iPT, "boolUse2p", boolUse2p
End Sub

Sub Check2pRMSE()
'   NOT USED presently
'   This Sub is used to check whether the RMSE for a 2p model is very close to that of the existing model.
'   If the RMSE for 2p is very close, the model should revert to the simpler 2p.
'   The significance of the slopes relative to each other was already checked in Sub CompareSlopes.  This is a secondary check.

    Dim SlopeLow As Double
    Dim SlopeHigh As Double
    
    Dim strFormula As String
    Dim rngFirstCel As Range
    Dim rng2pResids As Range
    Dim rngFrstRegrEqn As Range
    Dim iSubModels As Integer
    
    Dim dblSignifCheck As Double
    
Debug.Print "start", Now()

    SlopeLow = Evaluate(ActiveSheet.Names("SlopeLow" & iPT).RefersTo)
    SlopeHigh = Evaluate(ActiveSheet.Names("SlopeHigh" & iPT).RefersTo)

'   Don't check RMSE if difference between slopes is greater than 0.5.
'   The significance of the slopes relative to each other was already checked in Sub CompareSlopes.  This is a secondary check.
    If Abs(SlopeLow - SlopeHigh) < 1000 Then   '< 0.5 Then
        dblSignifCheck = 0.015  'If the RMSE for a 2p model is less than (1+dblSignifCheck) more than the existing model, revert to 2p model.
        
        iSubModels = nPivotsECAM
        
        If Left(ActiveSheet.Name, 4) = "Base" Then
            strFormula = "INDEX(Daytypes!R2C12:R25C" & 12 + iSubModels - 1 & ",HOUR(RC[-11])+1,MATCH(R36C[-10],Daytypes!R1C12:R1C" & 12 + iSubModels - 1 & "))"
        Else
            strFormula = "INDEX(Daytypes!R2C" & 13 + iSubModels & ":R25C" & 13 + 2 * iSubModels - 1 & ",HOUR(RC[-11])+1,MATCH(R36C[-10],Daytypes!R1C" & 13 + iSubModels & ":R1C" & 13 + 2 * iSubModels - 1 & "))"
        End If
        
        Set rng2pResids = Evaluate(ActiveSheet.Names("Residuals" & iPT).RefersTo).Offset(0, 2)
    '    Set rng2pResids = rngResidsAdj(iPT).Offset(0, 2)
        rng2pResids.Offset(0, -1).FormulaR1C1 = _
            "=INTERCEPT(yVals" & iPT & ",xVals" & iPT & ")+SLOPE(yVals" & iPT & ",xVals" & iPT & ")*RC[-10] + " & strFormula
        rng2pResids.FormulaR1C1 = "=RC[-10]-RC[-1]"
            
        Set rngFirstCel = Evaluate(ActiveSheet.Names("pt" & iPT & "FirstDataCell").RefersTo)
        Set rngFrstRegrEqn = rngFirstCel.Offset(-36, 0)
        rngFrstRegrEqn.Offset(1, 4).Formula = "=SUMSQ(" & rng2pResids.Address & ")"
        rngFrstRegrEqn.Offset(2, 4).FormulaR1C1 = "=SQRT(R[-1]C/(nPoints" & iPT & "- 2))"
        rngFrstRegrEqn.Offset(2, 5).FormulaR1C1 = "=ABS(RC[-1]/RC[-5]-1)"
            
        If dblSignifCheck > rngFrstRegrEqn.Offset(2, 5).Value Then
            boolUse2p = True
        End If
    End If
    
    Debug.Print "Check2pRMSE", "iPT", iPT, "boolUse2p", boolUse2p
Debug.Print "end", Now()

End Sub

