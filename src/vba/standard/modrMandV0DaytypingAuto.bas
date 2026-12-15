Attribute VB_Name = "modrMandV0DaytypingAuto"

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

Sub DaytypeAutoMonthly()
   With Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs")
      .Range("L2:N30").Clear
      .Range("L2").Value = "MoTuWeThFrSaSuHo"
      .Range("M2").Value = "4p"
      .Range("N2").Value = "4p"
   End With
   If SheetExists("Daytypes") Then
   Application.DisplayAlerts = False
   Worksheets("Daytypes").Delete
   Application.DisplayAlerts = True
   End If
   Worksheets.Add
   ActiveSheet.Name = "Daytypes"
   Range("C1").Value = "MoTuWeThFrSaSuHo"
   Call ListDaytypesAuto
   Range("D1").Value = "4p"
   Range("E1").Value = "4p"
   With Worksheets("Data")
      .Range(.Range("M7"), .Range("C7").End(xlDown).Offset(0, 10)).Value = "MoTuWeThFrSaSuHo"
   End With
End Sub

Sub DaytypeAutomated()
   Dim CVrmseCriterion As Double
   Dim SlopeCriterion As Double
   Dim UseRatioCriterion As Double
   
   Dim iDays As Integer
   Dim iMo As Integer
   Dim iTu As Integer
   Dim iWe As Integer
   Dim iTh As Integer
   Dim iFr As Integer
   Dim iSa As Integer
   Dim iSu As Integer

   Dim iCount1 As Integer
   Dim iCount2 As Integer

   Dim rng(8) As Range
   Dim DayAvg(8) As Double
   Dim Daytypes(8) As String

   Dim SlopeMo(7) As Double
   Dim StdErrMo(7) As Double
   Dim CVrmseMo(7) As Double
   Dim UseRatioMo(7) As Double

   Dim SlopeTu(6) As Double
   Dim StdErrTu(6) As Double
   Dim CVrmseTu(6) As Double
   Dim UseRatioTu(6) As Double

   Dim SlopeWe(5) As Double
   Dim StdErrWe(5) As Double
   Dim CVrmseWe(5) As Double
   Dim UseRatioWe(5) As Double

   Dim SlopeTh(4) As Double
   Dim StdErrTh(4) As Double
   Dim CVrmseTh(4) As Double
   Dim UseRatioTh(4) As Double

   Dim SlopeFr(3) As Double
   Dim StdErrFr(3) As Double
   Dim CVrmseFr(3) As Double
   Dim UseRatioFr(3) As Double

   Dim SlopeSa(2) As Double
   Dim StdErrSa(2) As Double
   Dim CVrmseSa(2) As Double
   Dim UseRatioSa(2) As Double

   Dim SlopeSu(1) As Double
   Dim StdErrSu(1) As Double
   Dim CVrmseSu(1) As Double
   Dim UseRatioSu(1) As Double
   
   Dim boolDailyData As Boolean
   Dim boolAddDaytype As Boolean
   
   Const csProc As String = "DaytypeAutomated"

   Dim blocalsuspend As Boolean
    
   blocalsuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart

   If Not IsEcamWkb Then
      Call NotECAMworkbook
      GoTo ProcExit
   End If
   
   iDays = 8
   iMo = 7
   iTu = 6
   iWe = 5
   iTh = 4
   iFr = 3
   iSa = 2
   iSu = 1

   Worksheets("LP_DOW").Activate

   CVrmseCriterion = 0.05   '.05
   SlopeCriterion = 0.05  '.05
   UseRatioCriterion = 0.02  '.02
   If ActiveSheet.PivotTables("ptECAM1").DataBodyRange.Rows.Count = 1 Then
      'daily data; only UseRatioCriterion applies
      boolDailyData = True
      UseRatioCriterion = 0.05
   End If
   
   For iCount1 = 1 To iDays
      Set rng(iCount1) = Range("B28:B51").Offset(0, iCount1)
      DayAvg(iCount1) = Application.WorksheetFunction.Average(rng(iCount1))
   Next iCount1
   
   Daytypes(1) = "Mo"
   For iCount1 = 1 To iMo
      If boolDailyData = False Then
         SlopeMo(iCount1) = Application.WorksheetFunction.Slope(rng(iCount1 + 1), rng(1))
         StdErrMo(iCount1) = Application.WorksheetFunction.Index(Application.WorksheetFunction.LinEst(rng(iCount1 + 1), rng(1), True, True), 3, 2)
         CVrmseMo(iCount1) = StdErrMo(iCount1) / DayAvg(1)
      End If
      UseRatioMo(iCount1) = DayAvg(iCount1 + 1) / DayAvg(1)
      boolAddDaytype = False
      If boolDailyData = True And (Abs(UseRatioMo(iCount1) - 1) < UseRatioCriterion) Then boolAddDaytype = True
      If boolDailyData = False And CVrmseMo(iCount1) < CVrmseCriterion Then
         If (Abs(SlopeMo(iCount1) - 1) < SlopeCriterion Or Abs(UseRatioMo(iCount1) - 1) < UseRatioCriterion) Then boolAddDaytype = True
      End If
      
      If boolAddDaytype = True Then
         Select Case (iCount1)
            Case 1
               Daytypes(1) = Daytypes(1) & "Tu"
            Case 2
               Daytypes(1) = Daytypes(1) & "We"
            Case 3
               Daytypes(1) = Daytypes(1) & "Th"
            Case 4
               Daytypes(1) = Daytypes(1) & "Fr"
            Case 5
               Daytypes(1) = Daytypes(1) & "Sa"
            Case 6
               Daytypes(1) = Daytypes(1) & "Su"
            Case 7
               Daytypes(1) = Daytypes(1) & "Ho"
         End Select
      End If
   Next iCount1

   Daytypes(2) = "Tu"
   For iCount1 = 1 To iTu
      If boolDailyData = False Then
         SlopeTu(iCount1) = Application.WorksheetFunction.Slope(rng(iCount1 + 2), rng(2))
         StdErrTu(iCount1) = Application.WorksheetFunction.Index(Application.WorksheetFunction.LinEst(rng(iCount1 + 2), rng(2), True, True), 3, 2)
         CVrmseTu(iCount1) = StdErrTu(iCount1) / DayAvg(2)
      End If
      UseRatioTu(iCount1) = DayAvg(iCount1 + 2) / DayAvg(2)
      boolAddDaytype = False
      If boolDailyData = True And (Abs(UseRatioTu(iCount1) - 1) < UseRatioCriterion) Then boolAddDaytype = True
      If boolDailyData = False And CVrmseTu(iCount1) < CVrmseCriterion Then
         If (Abs(SlopeTu(iCount1) - 1) < SlopeCriterion Or Abs(UseRatioTu(iCount1) - 1) < UseRatioCriterion) Then boolAddDaytype = True
      End If
      If boolAddDaytype = True Then
         Select Case (iCount1)
            Case 1
               Daytypes(2) = Daytypes(2) & "We"
            Case 2
               Daytypes(2) = Daytypes(2) & "Th"
            Case 3
               Daytypes(2) = Daytypes(2) & "Fr"
            Case 4
               Daytypes(2) = Daytypes(2) & "Sa"
            Case 5
               Daytypes(2) = Daytypes(2) & "Su"
            Case 6
               Daytypes(2) = Daytypes(2) & "Ho"
         End Select
      End If
   Next iCount1
   
   Daytypes(3) = "We"
   For iCount1 = 1 To iWe
      If boolDailyData = False Then
         SlopeWe(iCount1) = Application.WorksheetFunction.Slope(rng(iCount1 + 3), rng(3))
         StdErrWe(iCount1) = Application.WorksheetFunction.Index(Application.WorksheetFunction.LinEst(rng(iCount1 + 3), rng(3), True, True), 3, 2)
         CVrmseWe(iCount1) = StdErrWe(iCount1) / DayAvg(3)
      End If
      UseRatioWe(iCount1) = DayAvg(iCount1 + 3) / DayAvg(3)
      boolAddDaytype = False
      If boolDailyData = True And (Abs(UseRatioWe(iCount1) - 1) < UseRatioCriterion) Then boolAddDaytype = True
      If boolDailyData = False And CVrmseWe(iCount1) < CVrmseCriterion Then
         If (Abs(SlopeWe(iCount1) - 1) < SlopeCriterion Or Abs(UseRatioWe(iCount1) - 1) < UseRatioCriterion) Then boolAddDaytype = True
      End If
      If boolAddDaytype = True Then
         Select Case (iCount1)
            Case 1
               Daytypes(3) = Daytypes(3) & "Th"
            Case 2
               Daytypes(3) = Daytypes(3) & "Fr"
            Case 3
               Daytypes(3) = Daytypes(3) & "Sa"
            Case 4
               Daytypes(3) = Daytypes(3) & "Su"
            Case 5
               Daytypes(3) = Daytypes(3) & "Ho"
         End Select
      End If
   Next iCount1
   
   Daytypes(4) = "Th"
   For iCount1 = 1 To iTh
      If boolDailyData = False Then
         SlopeTh(iCount1) = Application.WorksheetFunction.Slope(rng(iCount1 + 4), rng(4))
         StdErrTh(iCount1) = Application.WorksheetFunction.Index(Application.WorksheetFunction.LinEst(rng(iCount1 + 4), rng(4), True, True), 3, 2)
         CVrmseTh(iCount1) = StdErrTh(iCount1) / DayAvg(4)
      End If
      UseRatioTh(iCount1) = DayAvg(iCount1 + 4) / DayAvg(4)
      boolAddDaytype = False
      If boolDailyData = True And (Abs(UseRatioTh(iCount1) - 1) < UseRatioCriterion) Then boolAddDaytype = True
      If boolDailyData = False And CVrmseTh(iCount1) < CVrmseCriterion Then
         If (Abs(SlopeTh(iCount1) - 1) < SlopeCriterion Or Abs(UseRatioTh(iCount1) - 1) < UseRatioCriterion) Then boolAddDaytype = True
      End If
      If boolAddDaytype = True Then
         Select Case (iCount1)
            Case 1
               Daytypes(4) = Daytypes(4) & "Fr"
            Case 2
               Daytypes(4) = Daytypes(4) & "Sa"
            Case 3
               Daytypes(4) = Daytypes(4) & "Su"
            Case 4
               Daytypes(4) = Daytypes(4) & "Ho"
         End Select
      End If
   Next iCount1
   
   Daytypes(5) = "Fr"
   For iCount1 = 1 To iFr
      If boolDailyData = False Then
         SlopeFr(iCount1) = Application.WorksheetFunction.Slope(rng(iCount1 + 5), rng(5))
         StdErrFr(iCount1) = Application.WorksheetFunction.Index(Application.WorksheetFunction.LinEst(rng(iCount1 + 5), rng(5), True, True), 3, 2)
         CVrmseFr(iCount1) = StdErrFr(iCount1) / DayAvg(5)
      End If
      UseRatioFr(iCount1) = DayAvg(iCount1 + 5) / DayAvg(5)
      boolAddDaytype = False
      If boolDailyData = True And (Abs(UseRatioFr(iCount1) - 1) < UseRatioCriterion) Then boolAddDaytype = True
      If boolDailyData = False And CVrmseFr(iCount1) < CVrmseCriterion Then
         If (Abs(SlopeFr(iCount1) - 1) < SlopeCriterion Or Abs(UseRatioFr(iCount1) - 1) < UseRatioCriterion) Then boolAddDaytype = True
      End If
      If boolAddDaytype = True Then
         Select Case (iCount1)
            Case 1
               Daytypes(5) = Daytypes(5) & "Sa"
            Case 2
               Daytypes(5) = Daytypes(5) & "Su"
            Case 3
               Daytypes(5) = Daytypes(5) & "Ho"
         End Select
      End If
   Next iCount1
   
   Daytypes(6) = "Sa"
   For iCount1 = 1 To iSa
      If boolDailyData = False Then
         SlopeSa(iCount1) = Application.WorksheetFunction.Slope(rng(iCount1 + 6), rng(6))
         StdErrSa(iCount1) = Application.WorksheetFunction.Index(Application.WorksheetFunction.LinEst(rng(iCount1 + 6), rng(6), True, True), 3, 2)
         CVrmseSa(iCount1) = StdErrSa(iCount1) / DayAvg(6)
      End If
      UseRatioSa(iCount1) = DayAvg(iCount1 + 6) / DayAvg(6)
      boolAddDaytype = False
      If boolDailyData = False And CVrmseSa(iCount1) < CVrmseCriterion Then
         If (Abs(SlopeSa(iCount1) - 1) < SlopeCriterion Or Abs(UseRatioSa(iCount1) - 1) < UseRatioCriterion) Then boolAddDaytype = True
      End If
      If boolAddDaytype = True Then
         Select Case (iCount1)
            Case 1
               Daytypes(6) = Daytypes(6) & "Su"
            Case 2
               Daytypes(6) = Daytypes(6) & "Ho"
         End Select
      End If
   Next iCount1
   
   Daytypes(7) = "Su"
   For iCount1 = 1 To iSu
      If boolAddDaytype = True Then
         SlopeSu(iCount1) = Application.WorksheetFunction.Slope(rng(iCount1 + 7), rng(7))
         StdErrSu(iCount1) = Application.WorksheetFunction.Index(Application.WorksheetFunction.LinEst(rng(iCount1 + 7), rng(7), True, True), 3, 2)
         CVrmseSu(iCount1) = StdErrSu(iCount1) / DayAvg(7)
      End If
      UseRatioSu(iCount1) = DayAvg(iCount1 + 7) / DayAvg(7)
      If boolDailyData = False And CVrmseSu(iCount1) < CVrmseCriterion Then
         If (Abs(SlopeSu(iCount1) - 1) < SlopeCriterion Or Abs(UseRatioSu(iCount1) - 1) < UseRatioCriterion) Then boolAddDaytype = True
      End If
      If boolAddDaytype = True Then
         Select Case (iCount1)
            Case 1
               Daytypes(7) = Daytypes(7) & "Ho"
         End Select
      End If
   Next iCount1
   
   Daytypes(8) = "Ho"
   
   If SheetExists("Daytypes") Then
      Worksheets("Daytypes").Visible = True
      Application.DisplayAlerts = False
      Worksheets("Daytypes").Delete
      Application.DisplayAlerts = True
   End If
   Worksheets.Add After:=ActiveSheet
   ActiveSheet.Name = "Daytypes"
   
   For iCount1 = 1 To iDays
      Range("C1000").End(xlUp).Offset(1, 0).Value = Daytypes(iCount1)
   Next iCount1
   
   Call FindCommonDaytypes
   Call CombineOverlappingDaytypes
   Call ListDaytypesAuto
   
   Columns("A:C").EntireColumn.AutoFit
   
ProcExit:
   If gbSuspended And blocalsuspend Then Call SuspendEnd(csProc)
   Set rng(1) = Nothing
   Set rng(2) = Nothing
   Set rng(3) = Nothing
   Set rng(4) = Nothing
   Set rng(5) = Nothing
   Set rng(6) = Nothing
   Set rng(7) = Nothing
   Set rng(8) = Nothing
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
End Sub

Sub FindCommonDaytypes()
   Dim cel As Range
   Dim cel2 As Range
   Dim iCount1 As Integer
   Dim iCount2 As Integer
   
   For iCount1 = 8 To 1 Step -1
      Set cel = Range("C1").Offset(iCount1, 0)
      For iCount2 = iCount1 - 1 To 1 Step -1
      Set cel2 = Range("C1").Offset(iCount2, 0)
         If InStr(cel2.Value, cel.Value) > 0 Then cel.Clear
      Next iCount2
   Next iCount1
   
   For iCount1 = 8 To 0 Step -1
      Set cel = Range("C1").Offset(iCount1, 0)
      If Len(cel.Value) = 0 Then cel.Delete shift:=xlUp
   Next iCount1
   Set cel = Nothing
   Set cel2 = Nothing
End Sub

Sub CombineOverlappingDaytypes()
   Dim rngDaytypes As Range
   Dim cel As Range
   Dim cel2 As Range
   Dim iCount1 As Integer
   Dim iCount2 As Integer
   Dim iCount3 As Integer
   
   'Combine overlapping Daytypes, e.g. combine MoTuTh and TuWeTh into MoTuWeTh
   Set rngDaytypes = Range(Range("C1"), Range("C10").End(xlUp))
   For iCount1 = rngDaytypes.Cells.Count - 1 To 1 Step -1
      Set cel = Range("C1").Offset(iCount1, 0)
      For iCount2 = iCount1 - 1 To 0 Step -1
         Set cel2 = Range("C1").Offset(iCount2, 0)
         'cel is the short string being looked for in cel2, cel is lower in the column than cel2
         For iCount3 = 2 To Len(cel.Value) Step 2  'cel.value or cel2.value?
            If InStr(cel2.Value, Mid(cel.Value, iCount3 - 1, 2)) > 0 Then
               cel2.Value = cel2.Value & cel.Value
               cel.Clear
               Exit For
            End If
         Next iCount3
      Next iCount2
   Next iCount1
   
   For iCount1 = 8 To 0 Step -1
      Set cel = Range("C1").Offset(iCount1, 0)
      If Len(cel.Value) = 0 Then cel.Delete shift:=xlUp
   Next iCount1
   
   For Each cel In Range(Range("C1"), Range("C13").End(xlUp)).Cells
      Call ParseDays(cel)
   Next cel

End Sub 'CombineOverlappingDaytypes

Sub DaytypesAutoReading()
   'For daytypes entered in file for automation.
   'Daytypes must be entered in 2-letter abbrev form except for individual days.

   Dim wbECAM As Workbook
   Dim wsECAMinputs As Worksheet

   Set wbECAM = ActiveWorkbook
   Set wsECAMinputs = Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs")

   If SheetExists("Daytypes") Then
      Worksheets("Daytypes").Visible = True
      Application.DisplayAlerts = False
      Worksheets("Daytypes").Delete
      Application.DisplayAlerts = True
   End If
   Worksheets.Add After:=ActiveSheet
   ActiveSheet.Name = "Daytypes"
   
   wsECAMinputs.Range(wsECAMinputs.Range("L2"), wsECAMinputs.Range("L2").End(xlDown)).Copy
   Range("C1").PasteSpecial
'   Set rngDaytypes = Range(Range("C1"), Range("C1").End(xlDown))
   
   Call ListDaytypesAuto
   Call IncorporateNewData
End Sub

Sub ListDaytypesAuto()
   Dim rngWeekdays As Range
   Dim rngDaytypes As Range
   Dim cel As Range
   Dim cel2 As Range
   
   '  Define Daytypes for each day of the week
   Range("A1") = "Monday"
   Range("A2") = "Tuesday"
   Range("A3") = "Wednesday"
   Range("A4") = "Thursday"
   Range("A5") = "Friday"
   Range("A6") = "Saturday"
   Range("A7") = "Sunday"
   Range("A8") = "Holiday"

   Set rngWeekdays = Range("A1:A8")
   Set rngDaytypes = Range(Range("C1"), Range("C10").End(xlUp))

   For Each cel In rngWeekdays
      For Each cel2 In rngDaytypes
         If InStr(cel2.Value, Left(cel.Value, 2)) > 0 Then
            cel.Offset(0, 1).Value = cel2.Value
            If Len(cel2) = 2 Then cel.Offset(0, 1).Value = cel.Value
            Exit For
         End If
      Next cel2
   Next cel
   
   For Each cel2 In rngDaytypes
      If Len(cel2) = 2 Then
         Select Case cel2.Value
            Case "Mo"
               cel2.Value = "Monday"
            Case "Tu"
               cel2.Value = "Tuesday"
            Case "We"
               cel2.Value = "Wednesday"
            Case "Th"
               cel2.Value = "Thursday"
            Case "Fr"
               cel2.Value = "Friday"
            Case "Sa"
               cel2.Value = "Saturday"
            Case "Su"
               cel2.Value = "Sunday"
            Case "Ho"
               cel2.Value = "Holiday"
         End Select
      End If
   Next cel2

   If Range("C1").Value = "MoTuWeThFrSaSu" Then
      Range("C1").Value = "MoTuWeThFrSaSuHo"
      Range("C2").Clear
      Range("B1:B8") = "MoTuWeThFrSaSuHo"
   End If

   Set rngWeekdays = Nothing
   Set rngDaytypes = Nothing
   Set cel = Nothing
   Set cel2 = Nothing
End Sub 'ListDaytypesA

Sub ParseDays(cel As Range)
   Dim cel2 As Range
   Dim rng As Range

   'Set cel = Selection
   cel.TextToColumns destination:=cel.Offset(0, 3), DataType:=xlFixedWidth, _
      FieldInfo:=Array(Array(0, 1), Array(2, 1), Array(4, 1), Array(6, 1), Array(8, 1), Array _
      (10, 1), Array(12, 1), Array(14, 1), Array(16, 1), Array(18, 1), Array(20, 1), Array(22, 1), Array(24, 1), Array(26, 1), Array(28, 1)), TrailingMinusNumbers:=True
   Set rng = Range(cel.Offset(0, 3), cel.Offset(0, 3).End(xlToRight))
   rng.Copy
   cel.Offset(1, 3).PasteSpecial Paste:=xlPasteAll, Operation:=xlNone, SkipBlanks:=False, Transpose:=True
   rng.ClearContents
   Set rng = Range(cel.Offset(1, 3), cel.Offset(23, 3).End(xlUp))
   If rng.Cells.Count > 1 Then
      rng.AdvancedFilter Action:=xlFilterCopy, CopyToRange:=cel.Offset(1, 4), Unique:=True
   Else
      rng.Copy cel.Offset(1, 4)
   End If
    
   'Rejoin Day Into Daytype
   rng.Clear
   Set rng = Range(cel.Offset(1, 4), cel.Offset(23, 4).End(xlUp))
   cel.Clear

   'Order the days in the Daytype
   Set cel2 = rng.Find("Mo")
   If Not cel2 Is Nothing Then cel.Value = cel.Value & cel2.Value
   Set cel2 = rng.Find("Tu")
   If Not cel2 Is Nothing Then cel.Value = cel.Value & cel2.Value
   Set cel2 = rng.Find("We")
   If Not cel2 Is Nothing Then cel.Value = cel.Value & cel2.Value
   Set cel2 = rng.Find("Th")
   If Not cel2 Is Nothing Then cel.Value = cel.Value & cel2.Value
   Set cel2 = rng.Find("Fr")
   If Not cel2 Is Nothing Then cel.Value = cel.Value & cel2.Value
   Set cel2 = rng.Find("Sa")
   If Not cel2 Is Nothing Then cel.Value = cel.Value & cel2.Value
   Set cel2 = rng.Find("Su")
   If Not cel2 Is Nothing Then cel.Value = cel.Value & cel2.Value
   Set cel2 = rng.Find("Ho")
   If Not cel2 Is Nothing Then cel.Value = cel.Value & cel2.Value
    
   rng.Clear
   
   Set cel = Nothing
   Set cel2 = Nothing
   Set rng = Nothing
End Sub
