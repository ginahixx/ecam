Attribute VB_Name = "modSEMinterval"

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


Sub ResampleSEMstart()
   If SheetExists("Resample") Then
      Worksheets("Resample").Activate
      Call DeleteWorksheetNames
      Worksheets("Resample").Delete
   End If
   If SheetExists("wsPtsList") Then
      Worksheets("wsPtsList").Activate
      Call DeleteWorksheetNames
      Worksheets("wsPtsList").Delete
   End If

   UserFormResampling1InputHdrsSEM.Show
   If gbCancel = True Then
      'gbCancel = False
   Else
      UserFormResampling2.TextBox2.Value = 60
      UserFormResampling2.OKbutton_Click
   End If
End Sub

Sub SEMinterval()
      'gh November 2015 added error handling and suspend
      On Error GoTo ErrorHandler
         Const csProc As String = "SEMinterval"  '"SEMMonthly"****************************

         Dim WB1 As Workbook
         Dim WS1 As Worksheet
         Dim WB2 As Workbook
         Dim blocalsuspend As Boolean

         blocalsuspend = Not gbSuspended
         If Not gbSuspended Then Call SuspendStart
    
         If Not (SheetExists("Data") And SheetExists("Project Data")) Then
            Set WB1 = ActiveWorkbook
            Set WS1 = ActiveSheet
            Call ResampleSEMstart 'ResampleMonthlyStart****************************
            If gbCancel Then
               gbCancel = False
               GoTo ProcExit
            End If
            
            strNrmlzBillingData = "No"  'Not in SEMMonthly*************************
            Call SelectData("Automate") '*Call SelectBillingData("Automate")*********************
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
    
         If Not SheetExists("LP_DOW") Then         'Not in SEMMonthly*************************
            Call DaytypingControl("Automate", 1) 'Not in SEMMonthly*************************
            UserFormDaytypesMsg.Show             'Not in SEMMonthly*************************
            GoTo ProcExit '''*** NOTE SUB EXIT   'Not in SEMMonthly*************************
         End If                                    'Not in SEMMonthly*************************
    
'         If Not MVbaseline("Automate", 1) Then     'If Not MVbaselineMonthly Then
         If Not MVbaseline() Then     'If Not MVbaselineMonthly Then
            'If gbCancel Then
            'gbCancel = False
            GoTo ProcExit
         End If
    
         If Worksheets("Project Data").Range("F9") > (Worksheets("Project Data").Range("F8") + 25) Then
            If Not Savings Then        'If Not SavingsMonthly*************************
               GoTo ProcExit
            End If
            Call YearsDates
            Call CUSUM
            Call YearsLines
            Call ChartProjectDates
            
            Application.Calculate
            Application.Calculation = xlCalculationAutomatic
    
            ActiveSheet.ChartObjects(1).Duplicate.Select
            ActiveChart.location where:=xlLocationAsNewSheet, Name:="Ongoing Energy Use Chart"
            strFuel = Evaluate(ActiveWorkbook.Names("strFuel").Value)
            '  On Error Resume Next
'            If SheetExists("BaseByDtyps2") Then Worksheets("BaseByDtyps2").Tab.Color = 255
            If SheetExists("BaseByDtype") Then Worksheets("BaseByDtype").Tab.Color = 255
            Sheets("Ongoing Energy Use Chart").Tab.Color = 6299648
            '  On Error GoTo 0
         
            Call ResultsSEMinterval     'Call ResultsSEM *************************
            'Call ResultsSEMmonthly *************************
            GoTo ProcExit
         End If
    
100      Worksheets("Project Data").Activate
         Worksheets("Project Data").Range("C6").Select

ProcExit:
         On Error Resume Next
         Set WB1 = Nothing
         Set WB2 = Nothing
         Set WS1 = Nothing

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
End Sub 'SEMinterval

Sub ResultsSEMinterval()
   Dim strFuel As String
   Dim strWS As String

   strFuel = Evaluate(ActiveWorkbook.Names("strFuel").Value)
   Call ResultsSEM
    
   '   *** Baseline
   strWS = "BaseSumryDtype" & strFuel
   Range("A2").FormulaR1C1 = "=COUNT(" & strWS & "!pt1Field0Category)" 'Days in Period
   strMvDaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
   If strMvDaytypeOrOccupancy = "Dtype" And strUseOrRate = "Rate" Then
      Range("A3").FormulaR1C1 = "=24*SUM(" & strWS & "!pt1Field03)" 'Modeled baseline
   Else
      Range("A3").FormulaR1C1 = "=SUM(" & strWS & "!pt1Field03)" 'Modeled baseline
   End If
   Range("A4").Value = 0
   If strMvDaytypeOrOccupancy = "Dtype" And strUseOrRate = "Rate" Then
      Range("A6").FormulaR1C1 = "=24*SUM(" & strWS & "!pt1Field02)" 'Actual
   Else
      Range("A6").FormulaR1C1 = "=SUM(" & strWS & "!pt1Field02)" 'Actual
   End If
    
   '   *** Post Periods
   strWS = "SavingsByDtype" & strFuel
   Range("B2").FormulaR1C1 = "=COUNTIFS(" & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R4C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R5C14)"
   Range("C2").FormulaR1C1 = "=COUNTIFS(" & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R5C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R6C14)"
   Range("D2").FormulaR1C1 = "=COUNTIFS(" & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R6C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R7C14)"
   If strMvDaytypeOrOccupancy = "Dtype" And strUseOrRate = "Rate" Then
      Range("B3").FormulaR1C1 = "=24*SUMIFS(" & strWS & "!pt1Field03," & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R4C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R5C14)"
      Range("C3").FormulaR1C1 = "=24*SUMIFS(" & strWS & "!pt1Field03," & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R5C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R6C14)"
      Range("D3").FormulaR1C1 = "=24*SUMIFS(" & strWS & "!pt1Field03," & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R6C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R7C14)"
   Else
      Range("B3").FormulaR1C1 = "=SUMIFS(" & strWS & "!pt1Field03," & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R4C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R5C14)"
      Range("C3").FormulaR1C1 = "=SUMIFS(" & strWS & "!pt1Field03," & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R5C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R6C14)"
      Range("D3").FormulaR1C1 = "=SUMIFS(" & strWS & "!pt1Field03," & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R6C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R7C14)"
   End If
   Range("B4").FormulaR1C1 = "=SUMIFS('Project Log'!R2C13:R101C13,'Project Log'!R2C5:R101C5,""=1"")"
   Range("C4").FormulaR1C1 = "=SUMIFS('Project Log'!R2C13:R101C13,'Project Log'!R2C5:R101C5,""=2"")"
   Range("D4").FormulaR1C1 = "=SUMIFS('Project Log'!R2C13:R101C13,'Project Log'!R2C5:R101C5,""=3"")"
   If strMvDaytypeOrOccupancy = "Dtype" And strUseOrRate = "Rate" Then
      Range("B6").FormulaR1C1 = "=24*SUMIFS(" & strWS & "!pt1Field02," & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R4C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R5C14)"
      Range("C6").FormulaR1C1 = "=24*SUMIFS(" & strWS & "!pt1Field02," & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R5C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R6C14)"
      Range("D6").FormulaR1C1 = "=24*SUMIFS(" & strWS & "!pt1Field02," & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R6C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R7C14)"
   Else
      Range("B6").FormulaR1C1 = "=SUMIFS(" & strWS & "!pt1Field02," & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R4C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R5C14)"
      Range("C6").FormulaR1C1 = "=SUMIFS(" & strWS & "!pt1Field02," & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R5C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R6C14)"
      Range("D6").FormulaR1C1 = "=SUMIFS(" & strWS & "!pt1Field02," & strWS & "!pt1Field0Category,"">="" & " & strWS & "!R6C14," & strWS & "!pt1Field0Category,""<"" & " & strWS & "!R7C14)"
   End If
   '   *** All Periods
   Range("A5:D5").FormulaR1C1 = "=R[-2]C-R[-1]C" 'Baseline after non-routine adjustments
   Range("A7:D7").FormulaR1C1 = "=R[-2]C-R[-1]C" 'Savings
    
   Call ResultsFormatSEM
End Sub 'ResultsSEMinterval
