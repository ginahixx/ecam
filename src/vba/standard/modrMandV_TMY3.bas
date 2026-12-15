Attribute VB_Name = "modrMandV_TMY3"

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


Sub PrepTMY3data(Optional strAutomate As Variant = "Manual")

   On Error GoTo ErrorHandler  'gh added august 2016
   Const csProc As String = "PrepTMY3data"

   strMV_DaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)

   If strNrmlzBillingData <> "NrmlzBillingData" Then
      If strMV_DaytypeOrOccupancy = "Occ" Then
         Call TMY3hourlySheet
      Else
         Call TMY3dailySheet
      End If
   Else
      Call TMY3monthlySheet
   End If
    
   If gbIsECAM Then
      'For Savings Estimation Automation
      If strAutomate <> "Automate" Then
         UserFormTMY.Show
      Else
         Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("TMY3siteName").Copy
         Range("D4").PasteSpecial xlPasteValues
         Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("TMY3data").Copy
         Range("D7").PasteSpecial xlPasteValues
         '            UserFormTMY.OKButton1_Click
      End If
   End If 'gbIsECAM
ProcExit:
   On Error Resume Next

   'If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   If err.Number = 1004 Then
      'mode not selected. just move on
      Resume Next
      'MsgBox "Mode error. Ecam doesn't know if itYou must be on a sheet with a chart to use this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
   Else
      Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
   End If
   Resume ProcExit
   Resume
    
End Sub

Sub TMY3monthlySheet()
'gh October 2015 added error handling and suspend
On Error GoTo ErrorHandler
    Const csProc As String = "TMY3monthlySheet"
    Dim bLocalSuspend As Boolean

    bLocalSuspend = Not gbSuspended
    If Not gbSuspended Then Call SuspendStart
    
    If Not IsEcamWkb Then
        Call NotECAMworkbook
        GoTo ProcExit
    End If
    
    If SheetExists("TMY3monthly") Then
        If Not SheetExists("TMY3monthlyBAK") Then
            Worksheets("TMY3monthly").Name = "TMY3monthlyBAK"
        Else
            Application.DisplayAlerts = False
            Worksheets("TMY3monthlyBAK").Delete
            Worksheets("TMY3monthly").Name = "TMY3monthlyBAK"
            Application.DisplayAlerts = True
        End If
    End If
    
    Worksheets.Add After:=Worksheets("Data")
    ActiveSheet.Name = "TMY3monthly"
    
    Range("C6").Value = "Date"
    Range("C7").Value = 41275 + 30
    Range("C8:C18").FormulaR1C1 = "= DATE(YEAR(R7C),MONTH(R[-1]C)+2,1)-1"
    Range("C7:C18").Formula = Range("C7:C18").Value
    Range("C7:C18").NumberFormat = "[$-409]mmm;@"
    With Range("D7:D18").Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorAccent6
        .TintAndShade = 0.599993896298105
    End With
    
    Call TMY3fields
    
    Range("K6").Value = "Daytypes"
    If SheetExists("Daytypes") Then
        Range("K7:K18").FormulaR1C1 = "=INDEX(Daytypes!R2C2:R9C2,MATCH(TMY3monthly!RC7,Daytypes!R2C1:R9C1,0))"
    Else
        Range("K7:K18").FormulaR1C1 = "=RC[-3]"
    End If
    Range("K7:K18").Formula = Range("K7:K18").Value
    
    Range("C19:C8767").EntireRow.Delete
    Range("C7").ColumnWidth = 11
    Range("K7").ColumnWidth = 20
    
'    UserFormTMY.Show
    
ProcExit:
    On Error Resume Next

    If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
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
End Sub

Sub TMY3dailySheet()
'gh October 2015 added error handling and suspend
On Error GoTo ErrorHandler
    Const csProc As String = "TMY3dailySheet"

    Dim bLocalSuspend As Boolean

    bLocalSuspend = Not gbSuspended
    If Not gbSuspended Then Call SuspendStart
    
    If SheetExists("TMY3daily") Then
        If Not SheetExists("TMY3dailyBAK") Then
            Worksheets("TMY3daily").Name = "TMY3dailyBAK"
        Else
            Application.DisplayAlerts = False
            Worksheets("TMY3dailyBAK").Delete
            Worksheets("TMY3daily").Name = "TMY3dailyBAK"
            Application.DisplayAlerts = True
        End If
    End If

    If Not IsEcamWkb Then
        Call NotECAMworkbook
        GoTo ProcExit
    End If
        
    Worksheets.Add After:=Worksheets("Data")
    ActiveSheet.Name = "TMY3daily"
    
    Range("C6").Value = "Date"
    Range("C7").Value = 41275
    Range("C8:C371").FormulaR1C1 = "= R[-1]C + 1"
    Range("C7:C371").Formula = Range("C7:C371").Value
    Range("C7:C371").NumberFormat = "m/d/yyyy;@"
    With Range("D7:D371").Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorAccent6
        .TintAndShade = 0.599993896298105
    End With
    
    Call TMY3fields
    
    Range("K6").Value = "Daytypes"
    If SheetExists("Daytypes") Then
        Range("K7:K371").FormulaR1C1 = "=IF(RC[-2]=""Yes"",Daytypes!R8C2,INDEX(Daytypes!R2C2:R9C2,MATCH(TMY3daily!RC7,Daytypes!R2C1:R9C1,0)))"
    Else
        Range("K7:K371").FormulaR1C1 = "=RC[-3]"
    End If
    
    Range("C372:C8767").EntireRow.Delete
    
    'Application.ScreenUpdating = True
ProcExit:
    On Error Resume Next

    If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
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

Sub TMY3hourlySheet()
    Application.ScreenUpdating = False
    
    If SheetExists("TMY3hourly") Then
        If Not SheetExists("TMY3hourlyBAK") Then
            Worksheets("TMY3hourly").Name = "TMY3hourlyBAK"
        Else
            Application.DisplayAlerts = False
            Worksheets("TMY3hourlyBAK").Delete
            Worksheets("TMY3hourly").Name = "TMY3hourlyBAK"
            Application.DisplayAlerts = True
        End If
    End If
    
    Worksheets.Add After:=Worksheets("Data")
    ActiveSheet.Name = "TMY3hourly"
    
    Range("C6").Value = "DateTime"
    Range("C7").FormulaR1C1 = "=MROUND(41275 + 1/24,1/24)"
    Range("C8:C8766").FormulaR1C1 = "= MROUND(R[-1]C + 1/24,1/24)"
    Range("C7:C8766").Formula = Range("C7:C8766").Value
    'New for v7
    Range("B7:B8766").FormulaR1C1 = "=IF(HOUR(RC[+1])=0,RC[+1]-0.0003,RC[+1])"
    Range("C7:C8766").FormulaR1C1 = Range("B7:B8766").Value
    Range("B7:B8766").Clear
    'End of New for v7
    Range("C7:C8766").NumberFormat = "[$-409]m/d/yy h:mm AM/PM;@"
    With Range("D7:D8766").Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorAccent6
        .TintAndShade = 0.599993896298105
    End With
    
    Call TMY3fields
    Call TMY3fieldsHourly
    Call SchedsTMY3
    Call TMY3hourtypes
    Call ComboCatsCheck
    
    Application.ScreenUpdating = True
End Sub

Sub TMY3fields()
   Dim rng As Range

    Range("C6").Offset(0, 1).Value = "Temp or Indep.Var."
    Range("C6").Offset(0, 2).Value = "Time"
    Range("C6").Offset(0, 3).Value = "WeekdayNum"
    Range("C6").Offset(0, 4).Value = "Weekday"
    Range("C6").Offset(0, 5).Value = "Daytype"
    Range("C6").Offset(0, 6).Value = "Holiday"

    Range("A6:M6").Font.FontStyle = "Bold"
    
    With Range("C4")
        .FormulaR1C1 = "TMY3 Site:"
        .Font.Bold = True
        .HorizontalAlignment = xlRight
    End With
    With Range("D4:K4").Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorAccent6
        .TintAndShade = 0.599993896298105
    End With
    Range("D4:K4").MergeCells = True
    Range("D4").HorizontalAlignment = xlLeft

    Set rng = Range("C7:C8766")
    
    rng.Offset(0, 3).FormulaR1C1 = "=Weekday(RC[-3],2)" 'Column E
    rng.Offset(0, 3).NumberFormat = "0"
    rng.Offset(0, 4).FormulaR1C1 = "=VLOOKUP(RC[-1],WeekdayArray,2,FALSE)" 'Column F
    rng.Offset(0, 6).FormulaR1C1 = "=IF(ISERROR(MATCH(INT(RC[-6])," & gsHolidayRange & ",0)),""No"",""Yes"")" 'Column G
    rng.Offset(0, 5).FormulaR1C1 = "=IF(RC[+1]=""Yes"",""Holiday"",IF(RC[-2]<6,""Weekday"",IF(RC[-2]=6,""Saturday"",""Sunday"")))" 'Column H
    
'    Set rngHeaders = Worksheets("Data").Range(Worksheets("Data").Range("C6"), Worksheets("Data").Range("C6").End(xlToRight))
'    Set rngFind = rngHeaders.Find("ComboCats", LookIn:=xlValues, Lookat:=xlPart)
'    If SheetExists("Daytypes") Then rng.Offset(0, 5).FormulaR1C1 = "=IF(RC[+1]=""Yes"",""Holiday"",INDEX(Daytypes!R1C2:R8C2,MATCH(RC[-1],Daytypes!R1C1:R8C1,0)))"
'    If SheetExists("Daytypes") Then rng.Offset(0, 5).FormulaR1C1 = "=INDEX(Daytypes!R2C2:R9C2,MATCH(RC[-1],Daytypes!R2C1:R9C1,0))"
    If SheetExists("Daytypes") Then rng.Offset(0, 5).FormulaR1C1 = _
        "=IF(RC[+1]=""Yes"",INDEX(Daytypes!R2C2:R9C2,MATCH(""Holiday"",Daytypes!R2C1:R9C1,0)),INDEX(Daytypes!R2C2:R9C2,MATCH(RC[-1],Daytypes!R2C1:R9C1,0)))"
        
    Columns("C:L").EntireColumn.AutoFit
End Sub

Sub TMY3fieldsHourly()
    Dim rng As Range
    
    Range("C6").Offset(0, 7).Value = "DaySchedule"
    Range("C6").Offset(0, 8).Value = "Occupancy"
    
    Range("A6:M6").Font.FontStyle = "Bold"

    Set rng = Range("C7:C8766")
    
    rng.Offset(0, 2).FormulaR1C1 = "=RC[-2]-int(RC[-2])"
    rng.Offset(0, 2).NumberFormat = "[$-409]h:mm AM/PM;@"
    Range(rng.Offset(0, 2), rng.Offset(0, 8)).Formula = Range(rng.Offset(0, 2), rng.Offset(0, 8)).Value

    Columns("C:L").EntireColumn.AutoFit
End Sub

Sub SchedsTMY3()
    Dim WS As Worksheet
    Dim rng As Range

    Set WS = Worksheets("TMY3hourly")
    Set rng = WS.Range("C7:C8766")
    WS.Names.Add Name:="DateTime", RefersToR1C1:="=TMY3hourly!RC3"
    WS.Names.Add Name:="Time", RefersToR1C1:="=TMY3hourly!RC5"

    rng.Offset(0, 7).FormulaR1C1 = _
    "=INDEX(TableDayScheds,MATCH(INDEX(ListAnnualWeekScheds,MATCH(1+INT(DateTime)-DATE(YEAR(DateTime),1,1),ListStartDays,1)),ListWeekScheds,0),if(RC[-2]=""Holiday"",8,WEEKDAY(DateTime,2)))"
    rng.Offset(0, 7).FormulaR1C1 = rng.Offset(0, 7).Value

    strStartTime = "INDEX(ListStartTimes,MATCH(RC[-1],ListDayScheds,0)) -0.0001"
    strStopTime = "INDEX(ListStopTimes, MATCH(RC[-1],ListDayScheds,0))+ 0.002"    ' + 0.000106
    strStartupTime = "INDEX(ListStartupTimes,MATCH(RC[-1],ListDayScheds,0)) +0.0001"
    strShutdownTime = "INDEX(ListShutdownTimes, MATCH(RC[-1],ListDayScheds,0))"    ' + 0.000106

    strFormula = "=IF(IF((Time-" & strStartTime & ")<=0,"
    strFormula = strFormula & "1+Time-" & strStartTime & ","
    strFormula = strFormula & "Time-" & strStartTime & ")"
    strFormula = strFormula & "<="
    strFormula = strFormula & "IF(" & strStopTime & "-" & strStartTime & ""
    strFormula = strFormula & "<0,"
    strFormula = strFormula & "1+" & strStopTime & "-" & strStartTime & ","
    strFormula = strFormula & "" & strStopTime & "-" & strStartTime & "),"
    strFormula = strFormula & """Occ"","
    strFormula = strFormula & "IF(AND(Time>(" & strStartupTime & "),Time<=(" & strStartTime & "+.0001)),""Startup"","
    strFormula = strFormula & "IF(AND(Time<(" & strShutdownTime & "),Time>=(" & strStopTime & "),.001<(" & strStopTime & "-.002)),""Shutdown"",""Unocc"")))"

    rng.Offset(0, 8).FormulaR1C1 = strFormula
    rng.Offset(0, 8).FormulaR1C1 = rng.Offset(0, 8).Value
    
    Set WS = Nothing
    Set rng = Nothing
End Sub

Sub TMY3hourtypes()

    If SheetExists("Hourtyping") Then
        iLastCol = Worksheets("Hourtyping").Range("BA6").End(xlToLeft).Column
        strFormula = "="
        strFormula = strFormula & "IF((HOUR(RC3)-1)<OFFSET(Hourtyping!R7C14,0,MATCH(RC8,Hourtyping!R6C15:R6C" & iLastCol & ",0),1,1),""Unocc"","
        strFormula = strFormula & "IF((HOUR(RC3)-1)<SUM(OFFSET(Hourtyping!R7C14,0,MATCH(RC8,Hourtyping!R6C15:R6C" & iLastCol & ",0),2,1)),""Startup"","
        strFormula = strFormula & "IF((HOUR(RC3)-1)<SUM(OFFSET(Hourtyping!R7C14,0,MATCH(RC8,Hourtyping!R6C15:R6C" & iLastCol & ",0),3,1)),""Occ"","
        strFormula = strFormula & "IF((HOUR(RC3)-1)<SUM(OFFSET(Hourtyping!R7C14,0,MATCH(RC8,Hourtyping!R6C15:R6C" & iLastCol & ",0),4,1)),""Shutdown"",""Unocc""))))"
        
        With ActiveSheet
            .Range(.Range("C7"), .Range("C7").End(xlDown)).Offset(0, 8).FormulaR1C1 = strFormula
            .Range(.Range("C7"), .Range("C7").End(xlDown)).Offset(0, 8).FormulaR1C1 = .Range(.Range("C7"), .Range("C7").End(xlDown)).Offset(0, 8).Value
        End With
    End If

End Sub

Sub ComboCatsCheck()
   Dim rngHeaders As Range
   Dim rngFind As Range

    Set rng = Range("C7:C8766")
    Set rngHeaders = Worksheets("Data").Range(Worksheets("Data").Range("C6"), Worksheets("Data").Range("C6").End(xlToRight))
    Set rngFind = rngHeaders.Find("ComboCats", LookIn:=xlValues, lookat:=xlPart)
      
    If Len(rngFind.Offset(1, 0)) > 0 Then
        Columns("K:K").Insert Shift:=xlToRight
        Range("K6").Value = "ComboCats"
        rng.Offset(0, 8).FormulaR1C1 = "=RC[-3]&""&""&RC[1]"
        rng.Offset(0, 8).FormulaR1C1 = rng.Offset(0, 8).Value
    End If
End Sub
