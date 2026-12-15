Attribute VB_Name = "modResample5Monthly"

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

Function ResampleMonthlyStart(Optional strAutomate As Variant = "Manual") As Boolean
   Dim WS1 As Worksheet
   Dim WS2 As Worksheet
   Dim bState As Boolean
    
   bState = Application.DisplayAlerts
   Application.DisplayAlerts = False
   If SheetExists("ResampleMonthly") Then Worksheets("ResampleMonthly").Delete
   Application.DisplayAlerts = bState
   
   Set WS1 = ActiveSheet

   If strAutomate <> "Automate" Then
      UserFormResamplingMonthly.Show
      If gbCancel Then
         'If Not gbActiveCall Then
         gbCancel = False
         'End If
         GoTo ProcExit
      End If
   Else
      Set rngData = Range("C1:G1")
   End If
    
   Call NamesWthr
   Call QCchecksMonthly

   Call UpdateCalcsDaily
   'gh is all of the craziness below due to the focus problem?  BK-yes.
   Set WS2 = ActiveSheet
   WS1.Activate
   Range("A1").Select
   WS2.Activate
   Range("A1").Select
   WS1.Visible = xlSheetHidden
   WS1.Visible = xlSheetVisible
   'End If
    
   ResampleMonthlyStart = True
    
ProcExit:
   Set WS1 = Nothing
   Set WS2 = Nothing
   Application.DisplayAlerts = bState
   Exit Function
    
End Function

Sub NamesWthr()
   'Dim rng As Range
   Dim iCol As Integer
   Dim lngLastRow As Long
   Dim strLastRow As String
   Dim strLastCell As String
   
   'Delete existing monthly Resample names
   If NameExists("rngBillingData") Then ActiveWorkbook.Names("rngBillingData").Delete
   If NameExists("rngWthrAll") Then ActiveWorkbook.Names("rngWthrAll").Delete
   If NameExists("rngWthrAllDateTimes") Then ActiveWorkbook.Names("rngWthrAllDateTimes").Delete
   If NameExists("rngWthrDate1") Then ActiveWorkbook.Names("rngWthrDate1").Delete
   If NameExists("rngWthrDate2") Then ActiveWorkbook.Names("rngWthrDate2").Delete
   If NameExists("rngWthrFirstDateTime") Then ActiveWorkbook.Names("rngWthrFirstDateTime").Delete
   If NameExists("rngWthrTemps") Then ActiveWorkbook.Names("rngWthrTemps").Delete
   
   lngLastRow = ActiveSheet.Rows.Count
   strLastRow = lngLastRow
   strLastCell = "C" & strLastRow
    
   ActiveWorkbook.Names.Add Name:="numLastRow", RefersTo:=lngLastRow
   iFuels = rngData.Cells.Count - 4
    
   With ActiveSheet
'      ActiveWorkbook.Names.Add Name:="rngBillingData", RefersTo:=Range(rngData.Cells(1, 1).End(xlDown), rngData.Cells(1, 1).End(xlToRight).Offset(0, -2))
      ActiveWorkbook.Names.Add Name:="rngBillingData", RefersTo:=Range(rngData.Cells(1, 1).End(xlDown), rngData.Cells(1, 3))
'      ActiveWorkbook.Names.Add Name:="rngWthrFirstDateTime", RefersTo:=rngData.End(xlToRight).Cells(2, 0)
      ActiveWorkbook.Names.Add Name:="rngWthrFirstDateTime", RefersTo:=rngData.Cells(2, 4)
'      ActiveWorkbook.Names.Add Name:="rngWthrAllDateTimes", RefersTo:=Range(rngData.End(xlToRight).Cells(2, 0), rngData.End(xlToRight).Cells(2, 0).End(xlDown))
      ActiveWorkbook.Names.Add Name:="rngWthrAllDateTimes", RefersTo:=Range(rngData.Cells(2, 4), rngData.Cells(2, 4).End(xlDown))
'      ActiveWorkbook.Names.Add Name:="rngWthrAll", RefersTo:=Range(rngData.End(xlToRight).Cells(1, 0), rngData.End(xlToRight).Cells(1, 0).End(xlDown).Offset(0, 1))
      ActiveWorkbook.Names.Add Name:="rngWthrAll", RefersTo:=Range(rngData.End(xlToRight).Cells(1, 0), rngData.End(xlToRight).Cells(1, 0).End(xlDown).Offset(0, 1))
        
      iCol = rngData.Cells(1, 1).Column
      ActiveWorkbook.Names.Add Name:="rngWthrDate1", RefersToR1C1:="=OFFSET(rngWthrFirstDateTime,MATCH(RC" & iCol & ",rngWthrAllDateTimes)-1,0,1,1)"
      ActiveWorkbook.Names.Add Name:="rngWthrDate2", RefersToR1C1:="=OFFSET(rngWthrFirstDateTime,MATCH(RC" & iCol & "-RC" & iCol + iFuels + 1 & ",rngWthrAllDateTimes),0,1,1)"
      ActiveWorkbook.Names.Add Name:="rngWthrTemps", RefersToR1C1:="=OFFSET(rngWthrDate1:rngWthrDate2,0,1)"
   End With
End Sub

Sub TestNames()
   Dim rngData As Range
   Dim rngBillingData As Range
   Dim rngWthrFirstDateTime As Range
   Dim rngWthrAllDateTimes As Range
   Dim rngWthrAll As Range

   Set rngData = Range("C6:G6")
   Set rngBillingData = Range(rngData.Cells(1, 1), rngData.Cells(1, 1).End(xlDown).Offset(0, 2))
   Set rngWthrFirstDateTime = rngData.Cells(2, 4)
   Set rngWthrAllDateTimes = Range(rngData.Cells(2, 4), rngData.Cells(2, 4).End(xlDown))
   Set rngWthrAll = Range(rngData.Cells(1, 4), rngData.Cells(1, 4).End(xlDown).Offset(0, 1))

   Debug.Print "Old"
   Debug.Print rngBillingData.Address
   Debug.Print rngWthrFirstDateTime.Address
   Debug.Print rngWthrAllDateTimes.Address
   Debug.Print rngWthrAll.Address

   Set rngData = Range("C6:G6")
   Set rngBillingData = Range(rngData.Cells(1, 1).End(xlDown), rngData.Cells(1, 1).End(xlToRight).Offset(0, -2))
   Set rngWthrFirstDateTime = rngData.End(xlToRight).Cells(2, 0)
   Set rngWthrAllDateTimes = Range(rngData.End(xlToRight).Cells(2, 0), rngData.End(xlToRight).Cells(2, 0).End(xlDown))
   Set rngWthrAll = Range(rngData.End(xlToRight).Cells(1, 0), rngData.End(xlToRight).Cells(1, 0).End(xlDown).Offset(0, 1))

   Debug.Print "New"
   Debug.Print rngBillingData.Address
   Debug.Print rngWthrFirstDateTime.Address
   Debug.Print rngWthrAllDateTimes.Address
   Debug.Print rngWthrAll.Address

End Sub

Sub TestQC()
    Dim rngData As Range
    Set rngData = Range("B11:F11")
    Call QCchecksMonthly
End Sub

Sub QCchecksMonthly()
   Dim dblBillingTimeStampMin As Double
   Dim dblBillingTimeStampMax As Double
   Dim dblTempTimeStampMin As Double
   Dim dblTempTimeStampMax As Double
    
   Dim rngBillingAllDateTimes As Range
   Dim rngWthrAllDateTimes As Range
   Dim rngTempTimeStamp As Range
    
   Dim rngBillsWthrStart As Range 'Cell of date of weather data that matches first day in first billing period
   Dim rngBillsWthrEnd As Range 'Cell of date of weather data that matches end of last billing period
   Dim rngBillsWthrDates As Range
   Dim lngCountWthrDates As Long
    
   ' If first day of billing data is before first day of weather data, error
   ' If last day of billing data is after last day of weather data, error
   ' If weather data is not daily, error
   ' If weather data is daily, but there are fewer days of weather data than there are of billing data, error

   On Error Resume Next
   Application.DisplayAlerts = False
   Worksheets("MonthlyBillingQC").Delete
   Application.DisplayAlerts = True
   On Error GoTo 0

   '*** Billing Data Sort was taken out to try and make this work with multiple fuels
   '    Range("rngBillingData").Sort key1:=Range("rngBillingData").Cells(1, 1), order1:=xlAscending, HEADER:=xlYes
   '    Range("rngWthrAll").Sort key1:=Range("rngWthrAll").Cells(1, 1), order1:=xlAscending, HEADER:=xlYes
    
   Set rngBillingAllDateTimes = Range(rngData.Cells(2, 1), rngData.Cells(1, 1).End(xlDown))
   '    Set rngWthrAllDateTimes = Range(rngData.Cells(2, 4), rngData.Cells(2, 4).End(xlDown))
   '        Set rngBillingAllDateTimes = Range(rngData.Cells(1, 1).End(xlDown), rngData.Cells(1, 1).End(xlToRight).Offset(0, -2))
'   Set rngWthrAllDateTimes = Range(rngData.End(xlToRight).Cells(2, 0), rngData.End(xlToRight).Cells(2, 0).End(xlDown))
   Set rngWthrAllDateTimes = Range(rngData.Cells(2, 4), rngData.Cells(1, 4).End(xlDown))
'   ActiveWorkbook.Names.Add Name:="rngWthrAll", RefersTo:=Range(rngData.End(xlToRight).Cells(1, 0), rngData.End(xlToRight).Cells(1, 0).End(xlDown).Offset(0, 1))
   ActiveWorkbook.Names.Add Name:="rngWthrAll", RefersTo:=Range(rngData.Cells(1, 4), rngData.Cells(1, 4).End(xlDown).Offset(0, 1))

    
   '    dblBillingTimeStampMin = rngBillingAllDateTimes.Cells(1, 1).Value
   '    dblBillingTimeStampMax = rngBillingAllDateTimes.Cells(1, 1).End(xlDown).Value
   '    dblTempTimeStampMin = rngWthrAllDateTimes.Cells(1, 1).Value
   '    dblTempTimeStampMax = rngWthrAllDateTimes.Cells(1, 1).End(xlDown).Value
   dblBillingTimeStampMin = Application.WorksheetFunction.Min(rngBillingAllDateTimes)
   dblBillingTimeStampMax = Application.WorksheetFunction.Max(rngBillingAllDateTimes)
   dblTempTimeStampMin = Application.WorksheetFunction.Min(rngWthrAllDateTimes)
   dblTempTimeStampMax = Application.WorksheetFunction.Max(rngWthrAllDateTimes)
    
   If (dblBillingTimeStampMin - rngBillingAllDateTimes.Cells(1, 3).Value) < dblTempTimeStampMin Then
      Worksheets.Add
      ActiveSheet.Name = "MonthlyBillingQC"
      Worksheets("MonthlyBillingQC").Range("A1").Value = "Earliest billing data is before any temperature data"
   End If
   If dblBillingTimeStampMax > dblTempTimeStampMax Then
      If Not SheetExists("MonthlyBillingQC") Then
         Worksheets.Add
         ActiveSheet.Name = "MonthlyBillingQC"
      End If
      Worksheets("MonthlyBillingQC").Range("A2").Value = "Latest billing data is after any temperature data"
   End If
    
   Set rngBillsWthrStart = rngWthrAllDateTimes.Cells(1, 1).Offset(Application.Match(CLng(dblBillingTimeStampMin) - rngBillingAllDateTimes.Cells(1, 3).Value, rngWthrAllDateTimes, 0) - 1, 0)
   Set rngBillsWthrEnd = rngWthrAllDateTimes.Cells(1, 1).Offset(Application.Match(CLng(dblBillingTimeStampMax), rngWthrAllDateTimes, 0) - 1, 0)
   Set rngBillsWthrDates = Range(rngBillsWthrStart, rngBillsWthrEnd)
    
    
   If Abs(rngWthrAllDateTimes.Cells(1, 1).Value - rngWthrAllDateTimes.Cells(2, 1).Value) > 0.99 Then
      If Abs(rngWthrAllDateTimes.Cells(1, 1).Value - rngWthrAllDateTimes.Cells(2, 1).Value) < 1.01 Then
         '            If ((rngWthrAllDateTimes.Rows.Count) < (dblBillingTimeStampMax - dblBillingTimeStampMin)) Or _
         '                ((dblTempTimeStampMin + rngWthrAllDateTimes.Rows.Count) < dblBillingTimeStampMax) Or _
         '                ((dblTempTimeStampMax - rngWthrAllDateTimes.Rows.Count) > dblBillingTimeStampMin) Then
         lngCountWthrDates = Application.WorksheetFunction.Count(rngBillsWthrDates)
            
         dblTempTimeStampMin = rngBillsWthrStart.Value
         dblTempTimeStampMax = rngBillsWthrEnd.Value

         If ((lngCountWthrDates) < (dblBillingTimeStampMax - dblBillingTimeStampMin)) Or _
            ((dblTempTimeStampMin + lngCountWthrDates) < dblBillingTimeStampMax) Or _
            ((dblTempTimeStampMax - lngCountWthrDates) > dblBillingTimeStampMin) Then
            If Not SheetExists("MonthlyBillingQC") Then
               Worksheets.Add
               ActiveSheet.Name = "MonthlyBillingQC"
            End If
            Worksheets("MonthlyBillingQC").Range("A4").Value = "There are fewer days of temperature data than total days in the billing periods."
            '                Debug.Print rngWthrAllDateTimes.Rows.Count
            '                Debug.Print dblBillingTimeStampMin
            '                Debug.Print dblBillingTimeStampMax
            '                Debug.Print dblTempTimeStampMin
            '                Debug.Print dblTempTimeStampMax
         End If
      End If
   Else
      If Not SheetExists("MonthlyBillingQC") Then
         Worksheets.Add
         ActiveSheet.Name = "MonthlyBillingQC"
      End If
      Worksheets("MonthlyBillingQC").Range("A3").Value = "Temperature Data is not Daily. For monthly billing data, daily average temperatures should be used here."
   End If
    
   Set rngBillingAllDateTimes = Nothing
   Set rngWthrAllDateTimes = Nothing
   Set rngTempTimeStamp = Nothing

End Sub 'QCchecksMonthly

Sub UpdateCalcsDaily()
   'gh November 2015 added error handling and suspend
   On Error GoTo ErrorHandler
   Const csProc As String = "UpdateCalcsDaily"
   Dim intRowsData As Long
   Dim WS As Worksheet
   Dim rngBillingAllDateTimes As Range
   Dim rngBillingkWh As Range
   Dim rngBillingDemand As Range
   Dim rngBillingInputDuration As Range
   Dim bLocalSuspend As Boolean
   Dim i As Integer

   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart

   Application.StatusBar = "Calculating Average Daily Use Temperature"
   'Application.ScreenUpdating = False 'gh 11/19/15

   iFuels = rngData.Cells.Count - 4
   '    Set rngBillingDemand = Evaluate(ActiveWorkbook.Names("tblBillingDemand").RefersTo)
   Set rngBillingAllDateTimes = Range(rngData.Cells(2, 1), rngData.Cells(1, 1).End(xlDown))
'   Set rngBillingkWh = Range(rngData.Cells(2, 1), rngData.Cells(1, 1).End(xlDown).Offset(0, 1))
   Set rngBillingkWh = Range(rngData.Cells(2, 2), rngData.Cells(1, 1).End(xlDown).Offset(0, iFuels))
'   Set rngBillingInputDuration = Range(rngData.Cells(2, 1), rngData.Cells(1, 1).End(xlDown)).Offset(0, 2)
   Set rngBillingInputDuration = Range(rngData.Cells(2, 1), rngData.Cells(1, 1).End(xlDown)).Offset(0, iFuels + 1)
   
   On Error Resume Next
   'Application.DisplayAlerts = False  'gh 11/19/15
   Worksheets("ResampleMonthly").Delete
   'Application.DisplayAlerts = True   'gh 11/19/15
   On Error GoTo ErrorHandler

   '    Set WS = Worksheets.Add
   '    With WS
   Worksheets.Add After:=ActiveSheet
   ActiveSheet.Name = "ResampleMonthly"
    
   With Worksheets("ResampleMonthly")
      With .Range("A1:J1").Offset(rngData.Cells(1, 1).Row - 1, 0)
         .Font.Bold = True
         .ColumnWidth = 11
         .WrapText = True
         .HorizontalAlignment = xlCenter
      End With
      .Range("A1").ColumnWidth = 18
      .Range("E1").ColumnWidth = 12
    
      .Range("A1").Offset(rngData.Cells(1, 1).Row - 1, 0).Value = "Period End Date"
      .Range("B1").Offset(rngData.Cells(1, 1).Row - 1, 0).Value = "Avg Temp in Period"
        
      For i = 3 To iFuels + 2
         .Range("A1").Offset(rngData.Cells(1, 1).Row - 1, i - 1).Value = rngData.Cells(1, i - 1).Value
      Next i
        
      .Range("A1").Offset(rngData.Cells(1, 1).Row - 1, rngData.Cells.Count - 2).Value = "Days in Period"
      '      .Range("E1").Offset(rngData.Cells(1, 1).Row - 1, 0).Value = "kWh per day in Period"
      '      .Range("F1").Offset(rngData.Cells(1, 1).Row - 1, 0).Value = "Max Temp in Period"
      '      .Range("G1").Offset(rngData.Cells(1, 1).Row - 1, 0).Value = "Peak kW in Period"
        
      rngBillingAllDateTimes.Copy
      .Range("A1").Offset(rngData.Cells(1, 1).Row, 0).PasteSpecial xlPasteValuesAndNumberFormats
      rngBillingkWh.Copy
      .Range("A1").Offset(rngData.Cells(1, 1).Row, 2).PasteSpecial xlPasteValuesAndNumberFormats
      rngBillingInputDuration.Copy
      .Range("A1").Offset(rngData.Cells(1, 1).Row, iFuels + 2).PasteSpecial xlPasteValuesAndNumberFormats
      '        rngBillingDemand.Copy
      '        .Range("G13").PasteSpecial xlPasteValuesAndNumberFormats

      On Error GoTo NoBlanks  'in case there aren't any blank cells
      With .Range(.Range("A1").Offset(rngData.Cells(1, 1).Row, iFuels + 2), .Range("A1").Offset(rngData.Cells(1, 1).Row - 1, 0).End(xlDown).Offset(0, iFuels + 2))
         .SpecialCells(xlCellTypeBlanks).FormulaR1C1 = "=R[+1]C1-RC1"
         .Copy
         .PasteSpecial Paste:=xlValues
      End With
      Application.CutCopyMode = False
NoBlanks:

      .Range("B1").Offset(rngData.Cells(1, 1).Row, 0).Formula = "=AVERAGE(rngWthrTemps)"
'      .Range("E1").Offset(rngData.Cells(1, 1).Row, 0).FormulaR1C1 = "=IF(RC[-1]>0,RC[-2]/RC[-1],NA())"
'      .Range("F1").Offset(rngData.Cells(1, 1).Row, 0).FormulaR1C1 = "=MAX(rngWthrTemps)"

      .Range("B1").Offset(rngData.Cells(1, 1).Row, 0).Copy destination:=.Range(.Range("A1").Offset(rngData.Cells(1, 1).Row, 0), .Range("A1").Offset(rngData.Cells(1, 1).Row - 1, 0).End(xlDown)).Offset(0, 1)
      .Range(.Range("A1").Offset(rngData.Cells(1, 1).Row, 0), .Range("A1").Offset(rngData.Cells(1, 1).Row - 1, 0).End(xlDown)).Offset(0, 1).NumberFormat = "0.0"
'      .Range("E1:F1").Offset(rngData.Cells(1, 1).Row, 0).Copy Destination:=.Range(.Range("A1").Offset(rngData.Cells(1, 1).Row, 0), .Range("A1").Offset(rngData.Cells(1, 1).Row - 1, 0).End(xlDown)).Offset(0, 4)
      .Range(.Range("A1").Offset(rngData.Cells(1, 1).Row, 0), .Range("A1").Offset(rngData.Cells(1, 1).Row - 1, 0).End(xlDown)).Offset(0, 4).NumberFormat = "#,##0"
      .Range(.Range("A1").Offset(rngData.Cells(1, 1).Row, 0), .Range("A1").Offset(rngData.Cells(1, 1).Row - 1, 0).End(xlDown)).Offset(0, 5).NumberFormat = "0.0"
      Application.Calculate
      .Range(.Range("A1").Offset(rngData.Cells(1, 1).Row + 1, 0), .Range("A1").Offset(rngData.Cells(1, 1).Row - 1, 0).End(xlDown).Offset(0, 5)).Formula _
         = .Range(.Range("A1").Offset(rngData.Cells(1, 1).Row + 1, 0), .Range("A1").Offset(rngData.Cells(1, 1).Row - 1, 0).End(xlDown).Offset(0, 5)).Value
        
      .Range("A1").Select
   End With

ProcExit:
   On Error Resume Next
   'Application.ScreenUpdating = True  'gh 11/19/15
   Application.StatusBar = ""
    
   Set WS = Nothing
   Set rngBillingAllDateTimes = Nothing
   Set rngBillingkWh = Nothing
   Set rngBillingDemand = Nothing
   Set rngBillingInputDuration = Nothing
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
End Sub    'UpdateCalcsDaily



