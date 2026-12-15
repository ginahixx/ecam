Attribute VB_Name = "modSecondVariable"
Option Explicit

   Dim iLastRow As Long

Sub YearCoeffs()
   Dim rng As Range
   Dim numYearsDiff As Integer
   Dim iOffset As Integer
   
   iLastRow = Range("B39").End(xlDown).Row
   
   Range("U31").Value = "Account Number"
   Range("U32").Value = "Avg daily kWh during modeled period"
   Range("U33").Value = "Total days modeled"
   Range("U34").Value = "Overall % change during modeling period"
   Range("U35").Value = "Average Annual % change"
   Range("U36").Value = "Critical t-statistic for % change"
   Range("U37").Value = "Actual t-statistic for % change"
   
'   Call AcctName
   Range("V31").Value = ActiveWorkbook.Name
   Range("V32").NumberFormat = "0.00"
   Range("V33").NumberFormat = "0"
   Range("V34:V35").NumberFormat = "0.00%"
   Range("V36:V37").NumberFormat = "0.00"
   
   Range("V32").Value = Range("yAvg1").Value
   Range("V33").FormulaR1C1 = "=SUM(pt1field09)"
   Range("V33").FormulaR1C1 = Range("V33").Value
   Range("V34").Value = PctChgDuringPeriod
   Range("V35").FormulaR1C1 = "=R[-1]C*365/R[-2]C"
   Range("V36").FormulaR1C1 = "=R23C3"
   Range("V37").Value = tStatDuringPeriod
   
   Range("O39").Value = "Year"
   Range("P39").Value = "Year Adj"
   Range("Q39").Value = "Adj Prediction"
   Range("R39").Value = "Usage Calc3"
   Range("S39").Value = "Residual3"
    
   Range("U39").Value = "Year"
   Range("V39").Value = "Year Adj"
   Range("W39").Value = "Adj Avg daily kWh"
   Range("X39").Value = "% Chg From 2011"
   Range("Y39").Value = "% Chg This Year"
   Range("Z39").Value = "Resid Sum"
   
   Range("U39:AC39").HorizontalAlignment = xlCenter
   Range("V40:V50").NumberFormat = "0.0000"
   Range("W40:W50").NumberFormat = "0.00"
   Range("X40:Y50").NumberFormat = "0.0%"
   Range("Z40:Z50").NumberFormat = "0.0"
    
   Range("U40").FormulaArray = "=MIN(YEAR(R40C2:R" & iLastRow & "C2))"
   Range("U41").FormulaArray = "=MAX(YEAR(R40C2:R" & iLastRow & "C2))"
   Range("U42").FormulaR1C1 = "=R[-1]C-R[-2]C"
   numYearsDiff = Range("U42").Value
   Range("U40").FormulaR1C1 = Range("U40").Value
   With Range(Range("U41"), Range("U40").Offset(numYearsDiff, 0))
      .FormulaR1C1 = "=R[-1]C + 1"
      .FormulaR1C1 = .Value
   End With
    
   Set rng = Range(Range("B40"), Range("B40").End(xlDown)).Offset(0, 13)
   rng.FormulaR1C1 = "=YEAR(RC[-13])"
   rng.Offset(0, 1).FormulaR1C1 = "=RC[-5] * INDEX(R40C22:R50C22,MATCH(RC15,R40C21:R50C21,0))"
   rng.Offset(0, 2).FormulaR1C1 = "=RC[-12]+RC[-1]"
   rng.Offset(0, 3).FormulaR1C1 = "=RC[-5] + RC[-2]"
   rng.Offset(0, 4).FormulaR1C1 = "=RC[-7] - RC[-1]"
    
   For iOffset = 0 To numYearsDiff
      Range("U40").Offset(iOffset, 1).FormulaArray = "=AVERAGE(IF(YEAR(R40C2:R" & iLastRow & "C2)=RC[-1],R40C14:R" & iLastRow & "C14,""""))/AVERAGE(IF(YEAR(R40C2:R" & iLastRow & "C2)=RC[-1],R40C11:R" & iLastRow & "C11,""""))"
      Range("U40").Offset(iOffset, 5).FormulaArray = "=SUM(IF(YEAR(R40C2:R" & iLastRow & "C2)=RC21,R40C19:R" & iLastRow & "C19,""""))"
   Next iOffset
   Set rng = Range(Range("U40"), Range("U40").End(xlDown))
   rng.Offset(0, 2).FormulaR1C1 = "=R32C22 + RC[-1]"
'   rng.Offset(0, 3).FormulaR1C1 = "=RC[-1]/R40C23 - 1"   'This was % Change from first year with data. Now % Change from 2011
   '% Change from 2011
   rng.Offset(0, 3).FormulaR1C1 = "=IF(RC21<2011,0,RC[-1]/INDEX(R40C23:R50C23,MATCH(2011,R40C21:R50C21)) - 1)"
   rng.Offset(0, 4).FormulaR1C1 = "=(RC[-2]-R[-1]C[-2])/R[-1]C[-2]"
   rng.Offset(0, 4).Cells(1, 1).FormulaR1C1 = "=RC[-1]"
   rng.Offset(0, 5).FormulaArray = "=SUM(IF(YEAR(R40C2:R" & iLastRow & "C2)=RC21,R40C19:R" & iLastRow & "C19,""""))"
   
   Call FitStatsWithYearCoeffs
   
   Columns("U:Z").EntireColumn.AutoFit
   Range("V39").ColumnWidth = 10
End Sub

Sub FitStatsWithYearCoeffs()

   Range("L36:S37").NumberFormat = "#,##0"
   Range("M34").NumberFormat = "0.000"
   Range("R34").NumberFormat = "0.000"
   Range("S34").NumberFormat = "0.00%"
   
   Range(Range("L37"), Range("S37")).FormulaR1C1 = "=SUM(R40C:R107C)"
   Range("O37").ClearContents
   Range("S36").FormulaR1C1 = "=SUMSQ(R40C:R107C)"
   
   Range("M33").FormulaR1C1 = "R2"
   Range("M33").Characters(Start:=2, length:=1).Font.Superscript = True
   Range("R33").FormulaR1C1 = "R2"
   Range("R33").Characters(Start:=2, length:=1).Font.Superscript = True
   Range("S33").FormulaR1C1 = "CV(RMSE)"
   
   Range("M34").FormulaR1C1 = "=RSQ(R40C12:R" & iLastRow & "C12,R40C13:R" & iLastRow & "C13)"
   Range("R34").FormulaR1C1 = "=RSQ(R40C12:R" & iLastRow & "C12,R40C18:R" & iLastRow & "C18)"
   Range("S34").FormulaR1C1 = "=SQRT(R36C19/(COUNT(yVals1)-nParams1))/AVERAGE(R40C13:R" & iLastRow & "C13)"
   
End Sub

Function PctChgDuringPeriod() As Double
   Dim rngPt1Field08 As Range
   Dim rngPt1Field0Category As Range
   Dim dblSlopeCoeff As Double
   Dim dblTimeMin As Double
   Dim dblTimeMax As Double

      Set rngPt1Field08 = Evaluate(ActiveSheet.Names("pt1Field08").RefersTo)
      Set rngPt1Field0Category = Evaluate(ActiveSheet.Names("pt1Field0Category").RefersTo)
      ActiveSheet.Calculate
      On Error Resume Next
      dblSlopeCoeff = Application.WorksheetFunction.Slope(rngPt1Field08, rngPt1Field0Category)
      dblSlopeCoeff = Application.WorksheetFunction.Slope(rngPt1Field08, rngPt1Field0Category)
      dblSlopeCoeff = Application.WorksheetFunction.Slope(rngPt1Field08, rngPt1Field0Category)
      On Error GoTo 0
      dblTimeMin = Application.WorksheetFunction.Min(rngPt1Field0Category)
      dblTimeMax = Application.WorksheetFunction.Max(rngPt1Field0Category)
      PctChgDuringPeriod = dblSlopeCoeff * (dblTimeMax - dblTimeMin)
      
   Set rngPt1Field08 = Nothing
   Set rngPt1Field0Category = Nothing
End Function
Function tStatDuringPeriod() As Double
   Dim rngPt1Field08 As Range
   Dim rngPt1Field0Category As Range
   Dim dblSlopeCoeff As Double
   Dim dblSlopeSE As Double
   Dim dblSlopeTstat As Double

      Set rngPt1Field08 = Evaluate(ActiveSheet.Names("pt1Field08").RefersTo)
      Set rngPt1Field0Category = Evaluate(ActiveSheet.Names("pt1Field0Category").RefersTo)
      dblSlopeCoeff = Application.WorksheetFunction.Slope(rngPt1Field08, rngPt1Field0Category)
'      dblTimeMin = Application.WorksheetFunction.Min(rngPt1Field0Category)
'      dblTimeMax = Application.WorksheetFunction.Max(rngPt1Field0Category)
      
    On Error Resume Next
        dblSlopeSE = Application.WorksheetFunction.StEyx(rngPt1Field08, rngPt1Field0Category) * Sqr(1 / Application.WorksheetFunction.DevSq(rngPt1Field0Category))
        tStatDuringPeriod = Abs(dblSlopeCoeff / dblSlopeSE)
    On Error GoTo 0
   
   Set rngPt1Field08 = Nothing
   Set rngPt1Field0Category = Nothing
End Function
