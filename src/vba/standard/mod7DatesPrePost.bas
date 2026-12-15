Attribute VB_Name = "mod7DatesPrePost"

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

Sub CreatePrePostDates(Optional strAutomate As Variant = "Manual")
   'gh November 2015 added error handling and suspend
   On Error GoTo ErrorHandler
   Const csProc As String = "CreatePrePostDates"
    
   Dim WS As Worksheet
   Dim rng As Range
   Dim dtPre As Date
   Dim dtPost As Date
   Dim strFormula As String
   Dim strPromptPre As String
   Dim strPromptPost As String
   Dim strdtPre As String
   Dim strdtPost As String
   '    Dim lngCalcSetting As Long
   Dim dblMin As Double
   Dim dblMax As Double
   Dim rngDates As Range
   Dim iLastRow As Long
   Dim bLocalSuspend As Boolean

   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart
    
   If NameExists("rngOrigHeaders") Then
      iRowsVer = 65528
      If Val(Application.Version) >= 12 Then
         If InCompatibilityMode = False Then iRowsVer = gclngXLMaxRows   '999990
      End If
    
      If strAutomate <> "Automate" And strAutomate <> "SEMauto" Then
         UserForm13AnalysisPeriods.Show
      Else
         With Worksheets("Data")
            iLastRow = Worksheets("Data").Rows.Count
            Set rngDates = .Range(.Range("C7"), .Range("C1").Offset(iLastRow - 1, 0).End(xlUp))
         End With
         If strAutomate = "SEMauto" Then
            With Worksheets("Project Data")  'For SEM semi-automation
               dblBaseStart = .Range("F6").Value
               dblBaseEnd = .Range("F7").Value
               dblPostStart = .Range("F8").Value
               dblPostEnd = .Range("F9").Value
            
               If dblBaseStart <= 0 Then
                  dblBaseStart = Application.WorksheetFunction.Min(rngDates)
                  .Range("F6").Value = dblBaseStart
               End If
               If dblBaseEnd <= 0 Then
                  dblBaseEnd = Application.WorksheetFunction.Max(rngDates)
                  .Range("F7").Value = dblBaseEnd
               End If
               If dblPostStart <= 0 Then
                  If dblBaseEnd < Application.WorksheetFunction.Max(rngDates) Then
                     dblPostStart = dblBaseEnd + 1
                     .Range("F8").Value = dblPostStart
                  End If
               End If
               If dblPostEnd <= 0 And dblPostStart > 0 And dblPostStart < Application.WorksheetFunction.Max(rngDates) Then
                  dblPostEnd = Application.WorksheetFunction.Max(rngDates)
                  .Range("F9").Value = dblPostEnd
               End If
            End With
         Else 'strAutomate = "Automate"
            With Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs")  'For SEM semi-automation
               dblBaseStart = .Range("I2").Value
               dblBaseEnd = .Range("I3").Value
               dblPostStart = .Range("I4").Value
               dblPostEnd = .Range("I5").Value
            
               If dblBaseStart <= 0 Then
                  dblBaseStart = Application.WorksheetFunction.Min(rngDates)
                  .Range("I2").Value = dblBaseStart
               End If
               If dblBaseEnd <= 0 Then
                  dblBaseEnd = Application.WorksheetFunction.Max(rngDates)
                  .Range("I3").Value = dblBaseEnd
               End If
               If dblPostStart <= 0 Then
                  If dblBaseEnd < Application.WorksheetFunction.Max(rngDates) Then
                     dblPostStart = dblBaseEnd + 1
                     .Range("I4").Value = dblPostStart
                  End If
               End If
               If dblPostEnd <= 0 And dblPostStart > 0 And dblPostStart < Application.WorksheetFunction.Max(rngDates) Then
                  dblPostEnd = Application.WorksheetFunction.Max(rngDates)
                  .Range("I5").Value = dblPostEnd
               End If
            End With
         End If
      End If

      If gbCancel Then
         gbCancel = False
         GoTo ProcExit
      End If

      ActiveWorkbook.Names.Add Name:="DateBaseStart", RefersTo:=dblBaseStart
      ActiveWorkbook.Names.Add Name:="DateBaseEnd", RefersTo:=dblBaseEnd
      ActiveWorkbook.Names.Add Name:="DatePostStart", RefersTo:=dblPostStart
      ActiveWorkbook.Names.Add Name:="DatePostEnd", RefersTo:=dblPostEnd

      Set WS = Worksheets("Data")
      Set rng = WS.Range(WS.Range("C7"), WS.Range("C" & iRowsVer).End(xlUp))
      strFormula = "=IF(ISBLANK(RC[+2]),""Outlier"","
      strFormula = strFormula & "IF(RC9<DateBaseStart,""Pre-Baseline"","
      strFormula = strFormula & "IF(RC9<=DateBaseEnd,""Baseline"","
      strFormula = strFormula & "IF(RC9<DatePostStart,""During Changes"","
      strFormula = strFormula & "IF(RC9<=DatePostEnd,""Post Period"","
      strFormula = strFormula & """After Post Period"")))))"
      rng.Offset(0, 17).FormulaR1C1 = strFormula

      Application.Calculate
      rng.Offset(0, 17).Formula = rng.Offset(0, 17).Value

      WS.Range("C6").Offset(0, 17).Value = "DateRng"
        
      On Error Resume Next
      Worksheets("pt1").PivotTables(1).PivotCache.MissingItemsLimit = xlMissingItemsNone
      Worksheets("pt1").PivotTables(1).PivotCache.Refresh
      On Error GoTo 0
   Else
      Call NotECAMworkbook
   End If

   'Application.Calculation = lngCalcSetting
   'Application.ScreenUpdating = True
ProcExit:
   On Error Resume Next
   Set WS = Nothing
   Set rng = Nothing
   Set rngDates = Nothing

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
End Sub 'CreatePrePostDates

Sub DataPeriodsQC()  'Not used at present
    Worksheets.Add Before:=Worksheets("Data")
    ActiveSheet.Name = "M&V_DataQC"
    
    With Range("B3")
        .Value = "Data QC Summary"
        .Font.Bold = True
        .Font.Size = 14
    End With
    
    Range("C6").Value = "Baseline"
    Range("D6").Value = "Post"
    Range("B7").Value = "Data Preparation Tab"
    Range("B8").Value = "Independent Data vs. Dependent Data Timestamps"
    Range("B9").Value = ""
    Range("B10").Value = "Dependent Data"
    Range("B11").Value = "Independent Data"
    Range("B12").Value = "Enter Weather Data Tab"
    Range("B13").Value = ""
    Range("B14").Value = ""
    Range("B15").Value = "Enter Billing Data Tab"
    Range("B16").Value = ""
    Range("B17").Value = ""
    Range("B18").Value = ""
    Range("B19").Value = ""
    Range("B20").Value = "Years of pre desired"
    Range("B21").Value = "Use data starting…."
    Range("B22").Value = "Start Construction"
    Range("B23").Value = "End Construction"
    Range("B24").Value = "Pre Points"
    Range("B25").Value = "Post Points"
    Range("B26").Value = "End Data"
     
    ' RANGE("C6").FormulaR1C1 = _"=IF(COUNTIF(R[2]C:R[11]C,""*OK*"")=10,""looks ok"",""better fix something before you run ECAM"")"
    ' RANGE("C7").FormulaR1C1 = _"=IF(R[-1]C=""looks ok"","""",IF(COUNTIF(R[1]C:R[4]C,""*OK*"")=4,""this tab ok"",""""))"
    ' RANGE("C8").FormulaR1C1 = _"=IF(TRUNC(#REF!,0)>TRUNC(#REF!,0),""too much weather data, start ""&TEXT(#REF!,""yyyy-mm-dd""),IF(TRUNC(#REF!,0)<TRUNC(#REF!,0),""need more weather data, start ""&TEXT(#REF!,""yyyy-mm-dd""),""OK, weather and billing start dates match""))"
    ' RANGE("C9").FormulaR1C1 = _"=IF(MAX(#REF!)>MAX(#REF!),""need more weather data, start ""&TEXT(MAX(#REF!)+1,""yyyy-mm-dd""),IF(MAX(#REF!)<MAX(#REF!),""too much weather data, end ""&TEXT(MAX(#REF!),""yyyy-mm-dd""),""OK, weather and billing end dates match""))"
    ' RANGE("C10").FormulaR1C1 = _"=IF(COUNTIF(#REF!,""*data gap*"")>0,""Warning: billing data contains data gaps!"",""OK, no data gaps found in billing data"")"
    ' RANGE("C11").FormulaR1C1 = _"=IF(COUNTIF(#REF!,""*data*"")>0,""Warning: weather data contains data gaps!"",""OK, no data gaps found in weather data"")"
    ' RANGE("C12").FormulaR1C1 = _"=IF('[Blank ECAM Input Template_emu-BK1.xlsx]Enter Weather Data'!#REF!=#REF!,""OK, start dates match"",""start dates don't match!!"")"

End Sub 'DataPeriodsQC
