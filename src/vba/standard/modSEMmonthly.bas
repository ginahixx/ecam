Attribute VB_Name = "modSEMmonthly"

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


Sub SEMMonthly()
'gh November 2015 added error handling and suspend
On Error GoTo ErrorHandler
    Const csProc As String = "SEMMonthly"

    Dim WB1 As Workbook
    Dim WS1 As Worksheet
    Dim WB2 As Workbook
    Dim blocalsuspend As Boolean

    blocalsuspend = Not gbSuspended
    If Not gbSuspended Then Call SuspendStart
    
    If Not (SheetExists("Data") And SheetExists("Project Data")) Then
        Set WB1 = ActiveWorkbook
        Set WS1 = ActiveSheet
        If Not ResampleMonthlyStart Then
            GoTo ProcExit
        End If
        
        Call SelectBillingData("Automate")
        Call SEMtextWorksheets
        Set WB2 = ActiveWorkbook
        GoTo 100
    End If
    
    If SheetExists("Ongoing Energy Use Chart") Then Sheets("Ongoing Energy Use Chart").Delete
    
         Call CreatePrePostDates("SEMauto")
    With Worksheets("Project Data")
        .Names.Add Name:="StartDate", RefersTo:=Worksheets("Project Data").Range("F8")
        .Names.Add Name:="StartMonth", RefersTo:="=Month(StartDate)"
        .Names.Add Name:="StartYear", RefersTo:="=Year(StartDate)"
    End With
    With Worksheets("Project Log")
        .Range("E2:E101").FormulaR1C1 = "=IF(RC[-4]>38000,INT((RC[-4]-'Project Data'!StartDate)/365+1),"""")"
        .Range("J2:J101").FormulaR1C1 = "=IF(OR(RC[-8]=0,AND(RC[-3]<>""Behavioral"",RC[-3]<>""Capital"")),"""",ROUND(12-MOD(RC[-8]-'Project Data'!StartDate,365.25)/30.4375,0))"
    End With
    
    
    If Not MVbaselineMonthly Then
'    If gbCancel Then
'        gbCancel = False
        GoTo ProcExit
    End If
    
    If Not ModelSumry("Base") Then
        GoTo ProcExit
    End If
    
    If Worksheets("Project Data").Range("F9") > (Worksheets("Project Data").Range("F8") + 25) Then
        If Not SavingsMonthly Then
            GoTo ProcExit
        End If
        Call CUSUM
        Call YearsLines
        Call ChartProjectDates
    End If
    
    Application.Calculate
    Application.Calculation = xlCalculationAutomatic
    
    With ActiveSheet.ChartObjects(1).Chart
        .Axes(xlValue, xlPrimary).HasTitle = True
        .Axes(xlValue, xlPrimary).AxisTitle.Characters.Text = "Consumption"
        If .Axes.Count > 2 Then
            .Axes(xlValue, xlSecondary).HasTitle = True
            .Axes(xlValue, xlSecondary).AxisTitle.Characters.Text = "Cumulative Savings"
        End If
    End With
    ActiveSheet.ChartObjects(1).Duplicate.Select
    ActiveChart.location where:=xlLocationAsNewSheet, Name:="Ongoing Energy Use Chart"
    Worksheets("Data").Activate 'this was needed for the chart Sheet to actually have the name change, and avoid an error when setting Sheets("Ongoing Energy Use Chart").Tab.Color = 6299648
    Sheets("Ongoing Energy Use Chart").Activate
    strFuel = Evaluate(ActiveWorkbook.Names("strFuel").Value)
'    On Error Resume Next
'    Worksheets("BaseByDtyps2" & strFuel).Tab.Color = 255
    Worksheets("BaseByDtype" & strFuel).Tab.Color = 255
    Sheets("Ongoing Energy Use Chart").Tab.Color = 6299648
'    On Error GoTo 0
    
    Call ResultsSEM
    Call ResultsSEMmonthly
    GoTo ProcExit
    
100     Worksheets("Project Data").Activate
        WB2.Worksheets("Project Data").Range("C6").Select

ProcExit:
    On Error Resume Next
    Set WB1 = Nothing
    Set WB2 = Nothing

    If gbSuspended And blocalsuspend Then Call SuspendEnd(csProc)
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
End Sub 'SEMMonthly

Sub CUSUMmonthly()
'gh November 2015 added error handling
On Error GoTo ErrorHandler
    Const csProc As String = "CUSUMmonthly"
    
    Dim strSheetName As String
    Dim seriesName As String
    Dim seriesValues As String
    Dim seriesXValues As String
    Dim iptName As Integer
    Dim iRow As Integer
    
   Dim iCol As Integer
   iCol = 7
   If strNrmlzBillingData = "NrmlzBillingData" Then iCol = 15
    
    iptName = 1
    iRow = 39 + ActiveSheet.PivotTables(1).PivotFields("Date").PivotItems.Count
    
    Range("B39").Offset(0, 6).Value = "CUSUM"
    Range(Range("B40"), Range("B39").End(xlDown)).Offset(0, 6).FormulaR1C1 = _
     "=SUM(INDEX(R40C15:R" & iRow & "C15,IFERROR(MATCH(INDEX(R3C14:R9C14,MATCH(RC2,R3C14:R9C14)),R40C2:R" & iRow & "C2),0)+IF(INDEX(R40C2:R" & iRow & "C2,IFERROR(MATCH(INDEX(R3C14:R9C14,MATCH(RC2,R3C14:R9C14)),R40C2:R" & iRow & "C2),0))=INDEX(R3C14:R9C14,MATCH(RC2,R3C14:R9C14)),0,1)):RC15)"
    Range(Range("B40").Offset(0, 4), Range("B39").End(xlDown).Offset(0, 8)).NumberFormat = "#,##0"
    Call PT_RangeNames
    
    strSheetName = ActiveSheet.Name

'''''''''''''''''''''
   strNumRows = "pt" & iptName & "NumRows"
   strName = strSheetName & "!pt" & iptName & "Field0Category"
   ActiveWorkbook.Names.Add Name:=strName, RefersToR1C1:="=OFFSET(pt" & iptName & "FirstDataCell,1,-2," & strNumRows & "-1,1)"
'''''''''''''''''''''
   With ActiveSheet.ChartObjects(1).Chart
        .SeriesCollection.NewSeries
        seriesValues = "'" & strSheetName & "'!pt" & iptName & "Field05"
        seriesXValues = "'" & strSheetName & "'!pt" & iptName & "Field0Category"
        With .SeriesCollection(5)
            .Values = "=" & seriesValues
            .XValues = "=" & seriesXValues
            .Name = "=""CUSUM"""
        End With
        
        With .SeriesCollection(5)
            .MarkerStyle = -4142
            .AxisGroup = 2
            With .Format.Line
                .Visible = msoTrue
'                .ForeColor.RGB = RGB(192, 0, 0)
                .Weight = 2.25
                .ForeColor.ObjectThemeColor = msoThemeColorAccent3
                .ForeColor.Brightness = 0
                .Transparency = 0
            End With
        End With
        
    End With
ProcExit:
    On Error Resume Next

    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    'Debug.Print "Error in " & csProc & ". " & Err.Number & ":" & Err.Description
    If err.Number = 1004 Then
        Call ShowError("Possible chart error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
        Resume Next
    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
    End If
    Resume ProcExit
    Resume
End Sub 'CUSUMmonthly

Sub ResultsSEMmonthly()
Dim strFuel As String
Dim strWS As String

   strFuel = Evaluate(ActiveWorkbook.Names("strFuel").Value)
    Call ResultsSEM
    
'   *** Baseline
   strWS = "BaseSumryDtype" & strFuel
'   strWS = "BaseSumryDtyps2" & strFuel
    Range("A2").FormulaR1C1 = "=SUM(" & strWS & "!pt1Field09)"
    Range("A3").FormulaR1C1 = "=SUM(" & strWS & "!pt1Field11)"
    Range("A4").Value = 0
    Range("A6").FormulaR1C1 = "=SUM(" & strWS & "!pt1Field10)"
    
'   *** Post Periods
   strWS = "SavingsByDtype" & strFuel
'   strWS = "SavingsByDtyps2" & strFuel
    Range("B2").FormulaR1C1 = "=SUMIFS(" & strWS & "!pt1Field09," & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R4C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R5C14)"
    Range("C2").FormulaR1C1 = "=SUMIFS(" & strWS & "!pt1Field09," & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R5C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R6C14)"
    Range("D2").FormulaR1C1 = "=SUMIFS(" & strWS & "!pt1Field09," & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R6C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R7C14)"
    Range("B3").FormulaR1C1 = "=SUMIFS(" & strWS & "!pt1Field11," & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R4C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R5C14)"
    Range("C3").FormulaR1C1 = "=SUMIFS(" & strWS & "!pt1Field11," & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R5C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R6C14)"
    Range("D3").FormulaR1C1 = "=SUMIFS(" & strWS & "!pt1Field11," & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R6C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R7C14)"
    Range("B4").FormulaR1C1 = "=SUMIFS('Project Log'!R2C13:R101C13,'Project Log'!R2C5:R101C5,""=1"")"
    Range("C4").FormulaR1C1 = "=SUMIFS('Project Log'!R2C13:R101C13,'Project Log'!R2C5:R101C5,""=2"")"
    Range("D4").FormulaR1C1 = "=SUMIFS('Project Log'!R2C13:R101C13,'Project Log'!R2C5:R101C5,""=3"")"
    Range("B6").FormulaR1C1 = "=SUMIFS(" & strWS & "!pt1Field10," & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R4C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R5C14)"
    Range("C6").FormulaR1C1 = "=SUMIFS(" & strWS & "!pt1Field10," & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R5C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R6C14)"
    Range("D6").FormulaR1C1 = "=SUMIFS(" & strWS & "!pt1Field10," & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R6C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R7C14)"
    
'   *** All Periods
    Range("A5:D5").FormulaR1C1 = "=R[-2]C-R[-1]C" 'Baseline after non-routine adjustments
    Range("A7:D7").FormulaR1C1 = "=R[-2]C-R[-1]C" 'Savings
    
    Call ResultsFormatSEM
End Sub 'ResultsSEMmonthly
