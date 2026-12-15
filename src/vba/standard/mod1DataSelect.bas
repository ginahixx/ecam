Attribute VB_Name = "mod1DataSelect"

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

Sub SelectIntervalData(Optional strAutomate As Variant = "Manual")
    strNrmlzBillingData = "No"
    Call SelectData(strAutomate)
End Sub

Sub SelectBillingData(Optional strAutomate As Variant = "Manual")
    strNrmlzBillingData = "NrmlzBillingData"
    Call SelectData(strAutomate)
End Sub

Sub SelectData(Optional strAutomate As Variant = "Manual")
   'gh November 2015 added error handling and suspend
   On Error GoTo ErrorHandler
   Const csProc As String = "SelectData"

   Dim wbNewBook As Workbook
   Dim rngHeaders As Range
   Dim strDateConvert As String
   'Dim bScreenUpdating As Boolean
   Dim bLocalSuspend As Boolean

   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart
   
   'gh added local screenupdating to try to narrow the effect of bringing up the form
   'bScreenUpdating = Application.ScreenUpdating
    
   If TypeName(ActiveSheet) <> "Worksheet" Then
      MsgBox "The worksheet with your data must be the active window.", "Not a valid worksheet"
      Exit Sub
   End If

   Set wbUserDataBook = ActiveWorkbook
   If strNrmlzBillingData <> "NrmlzBillingData" Then strNrmlzBillingData = "No"
    
   '   Default value of iTimeCols is set in UserForm_Activate for UserForm4TimeStampCols.
   '   Make sure default value matches starting settings for the Option Buttons.
    
   'For Savings Estimation Automation
   If strAutomate <> "Automate" Then
        
      If strNrmlzBillingData = "No" Then
         'Application.ScreenUpdating = True
         UserForm4TimeStampCols.Show
         If iTimeCols = 5 Then GoTo FormTerminated
         UserForm3InputDataRng.Show
      Else
         Application.ScreenUpdating = True   'gh uncommented 10-25-16
         UserForm3InputMonthlyData.Show
         'gh edited 10/2/15 to add cancel ability
         If gbCancel Then
            gbCancel = False
            iTimeCols = 5
         Else
            iTimeCols = 1
         End If
      End If
            
      If iTimeCols = 5 Then GoTo FormTerminated
   Else 'For Savings Estimation Automation
'      bLocalSuspend = Not gbSuspended
'      If Not gbSuspended Then Call SuspendStart
      
      If strNrmlzBillingData = "No" Then
         UserForm4TimeStampCols.UserForm_Activate
         UserForm4TimeStampCols.OptionButton1.Value = True
         UserForm4TimeStampCols.OKTimeStampsButton1_Click
         If iTimeCols = 5 Then GoTo FormTerminated
         UserForm3InputDataRng.RefEdit1.Text = UsedRangeAddress
         UserForm3InputDataRng.OKRangeButton1_Click
         If iTimeCols = 5 Then GoTo FormTerminated
      Else
         UserForm3InputMonthlyData.RefEdit1.Text = ActiveSheet.UsedRange.Columns("A:D").Address '*** This needs to change for multi-fuels
         UserForm3InputMonthlyData.OKRangeButton1_Click
         iTimeCols = 1
      End If
   End If
    
   rngData.Rows(1).Copy
   iRows = rngData.Rows.Count - 1

   'Application.ScreenUpdating = False     'gh commented 11-19-15 in big clampdown

   Workbooks.Add 'Template:="Workbook"
   Set wbNewBook = ActiveWorkbook
   wbNewBook.Colors = ThisWorkbook.Colors
   wbNewBook.Names.Add Name:="strNrmlzBillingData", RefersTo:=strNrmlzBillingData

   On Error Resume Next
   Sheets.Add
   ActiveSheet.Name = "Data"
   Sheets.Add
   ActiveSheet.Name = gsHolidaySheetName
   Worksheets(gsHolidaySheetName).Visible = xlVeryHidden
   Sheets.Add
   ActiveSheet.Name = "PointsList"
   Worksheets("PointsList").Visible = xlVeryHidden

   With wbNewBook
      iRowsVer = 65528
      If Val(Application.Version) >= 12 Then
         If InCompatibilityMode = False Then iRowsVer = gclngXLMaxRows   '999990
      End If
    
      .Worksheets("PointsList").Range("A6").PasteSpecial Paste:=xlPasteValues, Transpose:=True
      .Worksheets("PointsList").Columns("A").ColumnWidth = 22
      With .Worksheets("Data")
         If iTimeCols = 1 Then
            rngData.Copy
            .Range("C6").PasteSpecial Paste:=xlPasteValues
            .Range("C6").PasteSpecial Paste:=xlPasteFormats

            If Not IsDate(.Range("C7")) Then
               .Range("C7").EntireColumn.Insert Shift:=xlToRight
               strDateConvert = "=IF(ISERROR(FIND("","",RC[+1])),"
               strDateConvert = strDateConvert & "RC[+1],"
               strDateConvert = strDateConvert & "IF(ISERROR(FIND("","",RIGHT(RC[+1],LEN(RC[+1])-FIND("","",RC[+1])-1))),"
               strDateConvert = strDateConvert & "IF(ISNUMBER(1*MID(RC[+1],FIND("","",RC[+1])-2,2)),"
               strDateConvert = strDateConvert & "RC[+1],"
               strDateConvert = strDateConvert & "RIGHT(RC[+1],LEN(RC[+1])-FIND("","",RC[+1])-1)),"
               strDateConvert = strDateConvert & "RIGHT(RC[+1],LEN(RC[+1])-FIND("","",RC[+1])-1)))"

               .Range("C7").Resize(iRows - 1, 1).FormulaR1C1 = strDateConvert
                    
               If Not IsDate(Range("C7")) Then
                  strDateConvert = "=1*SUBSTITUTE(RC[+1],""T"","" "")"
                        
                  .Range("C7").Resize(iRows - 1, 1).FormulaR1C1 = strDateConvert
                  Range(Range("C6"), Range("C" & iRowsVer).End(xlUp)).NumberFormat = "[$-409]m/d/yy h:mm AM/PM;@"
                  If Not IsDate(Range("C7")) Then
                     MsgBox "The dates do not appear to be a valid date format, and were not successfully converted.  Please convert the dates to a valid Excel date format."
                     Exit Sub
                  Else
                     Range(Range("C7"), Range("C" & iRowsVer).End(xlUp)).Formula = Range(Range("C7"), Range("C" & iRowsVer).End(xlUp)).Value
                     Range("D7").EntireColumn.Delete
                  End If
               End If
            End If

         Else
            Union(rngData.Columns(1), rngData.Columns(2)).Copy
            .Range("A6").PasteSpecial Paste:=xlPasteValues
            .Range(.Range("A6"), .Range("A6").End(xlDown)).Offset(0, 2).FormulaR1C1 = _
            "=RC[-2]+RC[-1]"
'            .Range(.Range("A6"), .Range("A6").End(xlDown)).Offset(0, 2).FormulaR1C1 = _
'               "=RC[-2]+RC[-1]-INT(RC[-1])"
            Range(Range("C6"), Range("C" & iRowsVer).End(xlUp)).NumberFormat = "[$-409]m/d/yy h:mm AM/PM;@"
            If Not IsDate(.Range("C7")) Then
               strDateConvert = "=IF(ISERROR(FIND("","",RC[-2])),"
               strDateConvert = strDateConvert & "RC[-2],"
               strDateConvert = strDateConvert & "IF(ISERROR(FIND("","",RIGHT(RC[-2],LEN(RC[-2])-FIND("","",RC[-2])-1))),"
               strDateConvert = strDateConvert & "IF(ISNUMBER(1*MID(RC[-2],FIND("","",RC[-2])-2,2)),"
               strDateConvert = strDateConvert & "RC[-2],"
               strDateConvert = strDateConvert & "RIGHT(RC[-2],LEN(RC[-2])-FIND("","",RC[-2])-1)),"
               strDateConvert = strDateConvert & "RIGHT(RC[-2],LEN(RC[-2])-FIND("","",RC[-2])-1)))"

               .Range("C7").Resize(rngData.Rows.Count - 1, 1).FormulaR1C1 = strDateConvert & "+ RC[-1]"
               Range(Range("C6"), Range("C" & iRowsVer).End(xlUp)).NumberFormat = "[$-409]m/d/yy h:mm AM/PM;@"
               If Not IsDate(Range("C7")) Then
                  MsgBox "The dates do not appear to be a valid date format, and were not successfully converted.  Please convert the dates to a valid Excel date format."
                  Exit Sub
               End If
            End If
            .Range(.Range("A6"), .Range("A6").End(xlDown)).Offset(0, 2).Formula = _
               .Range(.Range("A6"), .Range("A6").End(xlDown)).Offset(0, 2).Value
                
            rngData.Offset(0, 2).Resize(rngData.Rows.Count, rngData.Columns.Count - 2).Copy
            .Range("D6").PasteSpecial Paste:=xlPasteValues
            .Range("D6").PasteSpecial Paste:=xlPasteFormats
            .Range(Range("A6"), Range("B" & iRowsVer).End(xlUp)).Clear
         End If
            
         If strNrmlzBillingData = "No" Then
            Range(Range("C6"), Range("C" & iRowsVer).End(xlUp)).NumberFormat = "[$-409]m/d/yy h:mm AM/PM;@"
            Range("C6").Value = "DateTime"
         Else
            Range(Range("C6"), Range("C" & iRowsVer).End(xlUp)).NumberFormat = "[$-409]m/d/yy;@"
            Range("C6").Value = "DateTime"
            '                Range("C6").Value = "Date"
         End If
            
         Columns("C:C").ColumnWidth = 22
         Range(Range("C6").End(xlToRight), Range("C" & iRowsVer).End(xlUp)).Sort key1:=Range("C6"), order1:=xlAscending, HEADER:=xlYes
      End With
   End With

   ThisWorkbook.Worksheets(gsHolidaySheetName).Range("A1:B232").Copy destination:=Worksheets(gsHolidaySheetName).Range("A1")
   ActiveWorkbook.Names.Add Name:=gsHolidayRange, RefersTo:="=HolidayList!$A$2:$A$232"
   ActiveWorkbook.Names(gsHolidayRange).Visible = False
   Worksheets(gsHolidaySheetName).Columns("A:B").EntireColumn.AutoFit

   Worksheets("Lists").Delete
   On Error GoTo 0
   ThisWorkbook.Worksheets("Lists").Copy Before:=wbNewBook.Worksheets("Data")
   With wbNewBook.Worksheets("Lists")
      Range("P18:AB34").Delete Shift:=xlUp
      .Visible = xlVeryHidden
   End With

   Worksheets("Data").Activate
   
   Call AddFields(strAutomate)
   Call BinTemps(strAutomate)
    
   Call TimeIntervals  'for Load Duration Chart
   
    With Worksheets("Data")
        iRows = .Range(.Range("C6"), .Range("C" & iRowsVer).End(xlUp)).Rows.Count
        .Range("C6").End(xlToRight).Offset(0, 1).Value = "OccupancyValue"
        .Range("C6").End(xlToRight).Offset(0, 1).Value = "ComboCats"
    End With
    
   Call AddOccupancyValuePoint  'End of added for Schedule Chart

   Worksheets("Data").Activate
   Set rngHeaders = Range(Range("C6"), Range("C6").End(xlToRight))
   ActiveWorkbook.Names.Add Name:="rngOrigHeaders", RefersTo:=rngHeaders
   ActiveWorkbook.Names("rngOrigHeaders").Visible = False

   Call SetupFirstPT

ProcExit:
   On Error Resume Next

   Set wbNewBook = Nothing
   Set rngData = Nothing
   Set rngHeaders = Nothing
    
   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
FormTerminated:
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
   Resume ProcExit
   Resume
End Sub


