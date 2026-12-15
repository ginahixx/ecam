Attribute VB_Name = "mod2AddFields"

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


Sub AddFields(Optional strAutomate As Variant = "Manual")
   Dim WS As Worksheet
   Dim rng As Range
   Dim iColOffset As Integer
   Dim rngErr As Range

   '   Application.ScreenUpdating = False

   iRowsVer = 65528
   If Val(Application.Version) >= 12 Then
      If InCompatibilityMode = False Then iRowsVer = gclngXLMaxRows   '999990
   End If
    
   Set WS = Worksheets("Data")
   Set rng = WS.Range(WS.Range("C6"), WS.Range("C" & iRowsVer).End(xlUp))

   ActiveWorkbook.Names.Add Name:="MonthArray", RefersToR1C1:= _
      "={1,""January"";2,""February"";3,""March"";4,""April"";5,""May"";6,""June"";7,""July"";8,""August"";9,""September"";10,""October"";11,""November"";12,""December""}"
   ActiveWorkbook.Names.Add Name:="WeekdayArray", RefersToR1C1:= _
      "={1,""Monday"";2,""Tuesday"";3,""Wednesday"";4,""Thursday"";5,""Friday"";6,""Saturday"";7,""Sunday""}"
   ActiveWorkbook.Names.Add Name:="DateTime", RefersToR1C1:="=Data!RC3"
   ActiveWorkbook.Names.Add Name:="iColsPerPT", RefersToR1C1:=14
   ActiveWorkbook.Names.Add Name:="iRowMandVPT", RefersToR1C1:=38


   ActiveWorkbook.Names("MonthArray").Visible = False
   ActiveWorkbook.Names("WeekdayArray").Visible = False
    
   Columns("D:U").Insert Shift:=xlToRight
   ActiveWorkbook.Names.Add Name:="Time", RefersToR1C1:="=Data!RC10"

   With WS
      Range("C6").Offset(0, 1).Value = "Year"
      Range("C6").Offset(0, 2).Value = "Month"
      Range("C6").Offset(0, 3).Value = "MonthYr"
      Range("C6").Offset(0, 4).Value = "Day"
      Range("C6").Offset(0, 5).Value = "Hour"

      Range("C6").Offset(0, 6).Value = "Date"
      Range("C6").Offset(0, 7).Value = "Time"
      Range("C6").Offset(0, 8).Value = "WeekdayNum"

      Range("C6").Offset(0, 9).Value = "Weekday"
      Range("C6").Offset(0, 10).Value = "Daytype"
      Range("C6").Offset(0, 11).Value = "Holiday"
      Range("C6").Offset(0, 12).Value = "DaySchedule"
      Range("C6").Offset(0, 13).Value = "Occupancy"
      Range("C6").Offset(0, 14).Value = "1degBin"
      Range("C6").Offset(0, 15).Value = "5degBin"
      Range("C6").Offset(0, 16).Value = "TempRng"
      Range("C6").Offset(0, 17).Value = "DateRng"
      Range("C6").Offset(0, 18).Value = "DateHour"

      Range("A6:AZ6").Font.FontStyle = "Bold"

      Call AddNewRecords
        
      Set rng = Range(Range("C7"), Range("C" & iRowsVer).End(xlUp))

      'For Savings Estimation Automation
      If strAutomate = "Automate" Then
         rng.Offset(0, 17).FormulaR1C1 = "=IF(RC[19]=1,""Post"",""Baseline"")"
      End If
        
      If strNrmlzBillingData = "No" Then
         '''''
      Else
         '         With Range("C6").End(xlToRight).Offset(0, 1)
         '            .Value = "Use per day in Period"
         '            .WrapText = True
         '         End With
         Range("C6").End(xlToRight) = "Days in Period"
         iFuels = rngData.Rows(1).Cells.Count - 3
         ActiveWorkbook.Names.Add "iFuels", RefersToR1C1:=iFuels
         For iColOffset = 1 To iFuels
            Set rng = Range("C6").End(xlToRight).Offset(0, 1)
            With rng
               .FormulaR1C1 = "=RC[" & -1 - iFuels & "]"
               .Value = rng.Value & " per day in Period"
               .WrapText = True
            End With
            '            Set rng = Range(Range("C6").End(xlToRight).Offset(1, iColOffset - 1), Range("C6").End(xlToRight).Offset(iRows, iColOffset - 1))
            Set rng = Range(Range("C6").End(xlToRight).Offset(1, 0), Range("C6").End(xlToRight).Offset(iRows, 0))
            With rng
               '.FormulaR1C1 = "=MAX(OFFSET(RC,0,-1-" & iFuels & ",1," & iFuels & "))/RC[-1]"
               '.FormulaR1C1 = "=RC[" & -1 - iFuels & "]/RC[-" & iColOffset & "]"
               .FormulaR1C1 = "=IF(ISBLANK(RC[" & -1 - iFuels & "]),NA(),RC[" & -1 - iFuels & "]/RC[-" & iColOffset & "])"
               On Error Resume Next
               Set rngErr = .SpecialCells(xlCellTypeFormulas, 16)
               On Error GoTo 0
               If Not rngErr Is Nothing Then rngErr.Clear
               '.FormulaR1C1 = "=RC[-2]/RC[-1]"
               '.FormulaR1C1 = .Value
               .NumberFormat = "#,##0"
            End With
         Next iColOffset
      End If
                
      Columns("C:U").EntireColumn.AutoFit
      Range("C6").Select
   End With

   Set WS = Nothing
   Set rng = Nothing
   Set rngErr = Nothing

   '    Application.ScreenUpdating = True
End Sub 'AddFields

Sub TestAddNewRecords()
   iRowsVer = 900000
   Call AddNewRecords
End Sub

Sub AddNewRecords()
   Dim strDateTimeRecord As String
   Dim iRows2days As Integer
   
   Set rng = Range(Range("C7"), Range("C" & iRowsVer).End(xlUp))
        
   If strNrmlzBillingData <> "NrmlzBillingData" Then
   
      'Set temporary cell value to get interval between timestamps
'      Range("B1").Formula = "=IF((C8-C7)>1/24/61,MROUND(C8-C7,1/24/60),MROUND(C8-C7,1/24/60/60))"
      Range("B1").Formula = "=IF((C8-C7)>0.99,MROUND(C8-C7,1),IF((C8-C7)>1/25,MROUND(C8-C7,1/24),IF((C8-C7)>1/24/61,MROUND(C8-C7,1/24/60),MROUND(C8-C7,1/24/60/60))))"
      Range("B1").Formula = Range("B1").Value
      ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!dblInterval", RefersTo:="=$B$1"
        
      'Determine number of timestamp records to get 2 days
      Range("C1").Formula = "=INT(2/dblInterval)"
        
      'Round all DateTime values to match interval
      rng.Offset(0, -1).FormulaR1C1 = "=MROUND(RC[+1],dblInterval)"
      Application.Calculate
      rng.Formula = rng.Offset(0, -1).Value
      rng.Offset(0, -1).Clear
        
    'Determine if timestamps are beginning or end of interval
      strDateTimeRecord = "IntervalBeginning"
      Range("C2").FormulaArray = "=SUM(IF(INT(OFFSET(R7C3,0,0,R1C3,1))= INT(R7C3)+0,1,0))"
      Range("C3").FormulaArray = "=SUM(IF(INT(OFFSET(R7C3,0,0,R1C3,1))= INT(R7C3)+1,1,0))"
      If Range("C2").Value <> Range("C3").Value And Range("B1").Value < 0.5 And boolEVOmodelsOnly <> True Then
'      If Range("C2").Value <> Range("C3").Value And Range("B2").Value < 0.5 Then
         strDateTimeRecord = "IntervalEnding"
         rng.Offset(0, -1).FormulaR1C1 = "=IF((RC[+1]-INT(RC[+1]))>.00001,RC[+1],RC[+1]-.00001)"
         rng.Formula = rng.Offset(0, -1).Value
         rng.Offset(0, -1).Clear
         rng.Offset(0, 5).FormulaR1C1 = "=HOUR(MROUND(RC3,dblInterval)-0.9999* dblInterval)"
      Else
         rng.Offset(0, 5).FormulaR1C1 = "=HOUR(MROUND(RC3,dblInterval))"
      End If
      rng.Offset(0, 5).FormulaR1C1 = rng.Offset(0, 5).Value
      Range("B1:C3").Clear
      ActiveSheet.Names("dblInterval").Delete
   Else
      rng.Offset(0, 5).FormulaR1C1 = Hour(RC3)
   End If
   
   rng.Offset(0, 1).FormulaR1C1 = "=YEAR(RC3)"
   rng.Offset(0, 1).NumberFormat = "0"
   rng.Offset(0, 2).FormulaR1C1 = "=VLOOKUP(MONTH(RC3),MonthArray,2,FALSE)"
   rng.Offset(0, 3).FormulaR1C1 = "=DATE(YEAR(RC3),MONTH(RC3)+1,1)-(1/24/60)"
   rng.Offset(0, 3).NumberFormat = "mmm yyyy"
   rng.Offset(0, 4).FormulaR1C1 = "=Day(RC3)"
   rng.Offset(0, 4).NumberFormat = "0"
   '        rng.Offset(0, 5).FormulaR1C1 = "=Hour(RC3)"
   '        rng.Offset(0, 5).FormulaR1C1 = "=IF(HOUR(MROUND(RC3,1/24))=0,24,HOUR(MROUND(RC3,1/24)))"
   '   rng.Offset(0, 5).FormulaR1C1 = "=IF(HOUR(MROUND(RC3+1/47,1/24))=0,24,HOUR(MROUND(RC3+1/47,1/24)))"
   rng.Offset(0, 5).NumberFormat = "0"
   rng.Offset(0, 6).FormulaR1C1 = "=Int(RC3)"
   rng.Offset(0, 6).NumberFormat = "m/d/yyyy;@"
   rng.Offset(0, 7).FormulaR1C1 = "=RC[-7]-RC[-1]"
   rng.Offset(0, 7).NumberFormat = "[$-409]h:mm AM/PM;@"
   Range(rng, rng.Offset(0, 7)).Formula = Range(rng, rng.Offset(0, 7)).Value

   '       Add WeekdayNum field
   rng.Offset(0, 8).FormulaR1C1 = "=Weekday(RC[-2],2)"
   rng.Offset(0, 8).NumberFormat = "0"
   '       Add Holiday field
   rng.Offset(0, 11).FormulaR1C1 = "=IF(ISERROR(MATCH(RC[-5]," & gsHolidayRange & ",0)),""No"",""Yes"")"
   '       Add Weekday field
   rng.Offset(0, 9).FormulaR1C1 = "=if(RC[+2]=""Yes"",""Holiday"",VLOOKUP(RC[-1],WeekdayArray,2,FALSE))"
   '       Add Daytype field
   rng.Offset(0, 10).FormulaR1C1 = "=if(RC[+1]=""Yes"",""Holiday"",IF(RC[-2]<6,""Weekday"",IF(RC[-2]=6,""Saturday"",""Sunday"")))"
   Range(rng.Offset(0, 8), rng.Offset(0, 11)).Formula = Range(rng.Offset(0, 8), rng.Offset(0, 11)).Value
        
   '       Add DateHour field
   With rng.Offset(0, 18)
      '            .FormulaR1C1 = "=RC9 + RC8/24 - (IF((RC8-R[-1]C8)<0,1,RC8-R[-1]C8))/24 - (IF((R8C3-R7C3)<0.49,1,0))/24"
      '            .Cells(1, 1).FormulaR1C1 = "=RC9 + RC8/24 - (IF((R8C3-R7C3)<0.49,1,0))/24"
      '      .FormulaR1C1 = "=RC9 + (RC8-1)/24"
      .FormulaR1C1 = "=RC9 + RC8/24"
      .FormulaR1C1 = .Value
      .NumberFormat = "m/d/yy  h AM/PM"
   End With
        
End Sub 'AddNewRecords
Sub ChgHolidays()
    Worksheets(gsHolidaySheetName).Visible = True
End Sub

Sub BinTemps(Optional strAutomate As Variant = "Manual")
   Dim wb As Workbook
   Dim WS As Worksheet
   Dim rng As Range
   Dim rngTemps As Range
   Dim iColOffset As Integer

   iRowsVer = 65528
   If Val(Application.Version) >= 12 Then
      If InCompatibilityMode = False Then iRowsVer = gclngXLMaxRows     '999990
   End If
    
   Set wb = ActiveWorkbook

   Set WS = Worksheets("Data")
   Set rng = WS.Range(WS.Range("C7"), WS.Range("C" & iRowsVer).End(xlUp))

   wb.Windows(1).WindowState = xlMinimized
   '    wbUserDataBook.Activate
   wbUserDataBook.Windows(1).WindowState = xlMaximized
   Application.GoTo wbUserDataBook.ActiveSheet.UsedRange.Cells(1, 1), True
    
   If strNrmlzBillingData = "No" Then
      'For Savings Estimation Automation
      If strAutomate <> "Automate" Then
         UserForm5TempAvail.Show
         If gbCancel Then
            gbCancel = False
            'don't need to do anything because it is caught below
         End If
      Else
         Set rngTemps = wbUserDataBook.Worksheets("Resample").Range("B5")
         strTempsAvail = "Yes"
      End If
   Else
      If strAutomate <> "Automate" Then
         UserForm5TempAvail.Show
      Else
         'UserForm5TempAvail.OptionButton1_Click
         'UserForm6TempCols.RefEdit2.Text = "V7"
         Set rngTemps = wbUserDataBook.Worksheets("ResampleMonthly").Range("B5")
      End If
   End If

   If Not rngTemps Is Nothing Then
      With WS
         If strTempsAvail = "Yes" Then
            iColOffset = rngTemps.Column + 3 - rngData.Columns(1).Column + 2 - iTimeCols
            rng.Offset(0, 14).FormulaR1C1 = "=ROUND(RC[" & iColOffset & "],0)"
            rng.Offset(0, 14).NumberFormat = "0"
            rng.Offset(0, 15).FormulaR1C1 = "=ROUND((RC[" & iColOffset - 1 & "]-2.5)/5,0)*5+2.5"
            rng.Offset(0, 15).NumberFormat = "0.0"
            rng.Offset(0, 16).FormulaR1C1 = _
               "=if(RC[" & iColOffset - 2 & "]<55,""under 55"",IF(RC[" & iColOffset - 2 & "]<=70,""55 to 70"",""over 70""))"
         End If
         Range(rng.Offset(0, 14), rng.Offset(0, 16)).Formula = Range(rng.Offset(0, 14), rng.Offset(0, 16)).Value
      End With
   End If

   wb.Activate
   wb.Windows(1).WindowState = xlMaximized

   '    Application.ScreenUpdating = True

   Set wb = Nothing
   Set WS = Nothing
   Set rng = Nothing
   Set rngTemps = Nothing

End Sub 'BinTemps

Sub AddBinTemps()
'   This sub is used to add temperature data after the other point data has been selected and the other fields added.
'gh October 2015 added error handling and suspend
On Error GoTo ErrorHandler
    Const csProc As String = "AddBinTemps"

    Dim WS As Worksheet
    Dim rng As Range
    Dim rng2 As Range
    Dim iColOffset As Integer
    Dim bLocalSuspend As Boolean

    bLocalSuspend = Not gbSuspended
    If Not gbSuspended Then Call SuspendStart

    If Not IsEcamWkb Then
        Call NotECAMworkbook
        GoTo ProcExit
    End If

    iRowsVer = 65528
    If Val(Application.Version) >= 12 Then
        If InCompatibilityMode = False Then iRowsVer = gclngXLMaxRows   '999990
    End If
    
    Set WS = Worksheets("Data")
    Set rng = WS.Range(WS.Range("C7"), WS.Range("C" & iRowsVer).End(xlUp))

    Application.ScreenUpdating = True
    UserForm5TempAvail.Show
    Application.ScreenUpdating = False
    'gh add cancel check here? will it work for different situations where this is called?
    If gbCancel Then
        gbCancel = False
        GoTo ProcExit
    End If

    If Not rngTemps Is Nothing Then

        With WS
            If strTempsAvail = "Yes" Then
                iColOffset = rngTemps.Column - rng.Offset(0, 14).Column
                rng.Offset(0, 14).FormulaR1C1 = "=ROUND(RC[" & iColOffset & "],0)"
                rng.Offset(0, 14).NumberFormat = "0"
                rng.Offset(0, 15).FormulaR1C1 = "=ROUND((RC[" & iColOffset - 1 & "]-2.5)/5,0)*5+2.5"
                rng.Offset(0, 15).NumberFormat = "0.0"
                rng.Offset(0, 16).FormulaR1C1 = _
                "=if(RC[" & iColOffset - 2 & "]<55,""under 55"",IF(RC[" & iColOffset - 2 & "]<=70,""55 to 70"",""over 70""))"
            End If
            Range(rng.Offset(0, 14), rng.Offset(0, 16)).Formula = Range(rng.Offset(0, 14), rng.Offset(0, 16)).Value
        End With

    End If

    Set rng2 = WS.Range(WS.Range("C6").End(xlToRight), WS.Range("C" & iRowsVer).End(xlUp))
    If Intersect(rng2, rngTemps) Is Nothing Then
        rng.Offset(0, rngTemps.Column - 3).Cut
        rng.End(xlToRight).Offset(0, 1).PasteSpecial
        Set rng2 = WS.Range(WS.Range("C6").End(xlToRight), WS.Range("C" & iRowsVer).End(xlUp))
    End If

    Call IncorporateNewData
ProcExit:
    On Error Resume Next
    'gh Application.ScreenUpdating = True

    '    Call DefinePoints

    Set WS = Nothing
    Set rng = Nothing
    Set rng2 = Nothing
    Set rngTemps = Nothing
    If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
'    If Err.Number = 1004 Then
'        MsgBox "You must be on a sheet with a chart to use this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
'    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
        'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
'    End If
    Resume ProcExit
    Resume
End Sub 'AddBinTemps

Sub TimeIntervals()
    Dim WS As Worksheet
'    Dim iRows As Long

    iRowsVer = 65528
    If Val(Application.Version) >= 12 Then
        If InCompatibilityMode = False Then iRowsVer = gclngXLMaxRows   '999990
    End If
    
    Set WS = Worksheets("Data")

    With WS
        iRows = Range(Range("C6"), Range("C" & iRowsVer).End(xlUp)).Rows.Count
        Range("C6").End(xlToRight).Offset(0, 1).Value = "Days"
        
        If strNrmlzBillingData = "No" Then
            Range(Range("C6").End(xlToRight).Offset(2, 0), Range("C6").End(xlToRight).Offset(iRows - 1, 0)).FormulaR1C1 = "=RC3-R[-1]C3"
            Range("C6").End(xlToRight).Offset(1, 0).FormulaR1C1 = "=R[+1]C3-RC3"
        Else
            Range(Range("C6").End(xlToRight).Offset(1, 0), Range("C6").End(xlToRight).Offset(iRows - 1, 0)).FormulaR1C1 = "=RC[-2]"
        End If
        
        Range("C6").End(xlToRight).Offset(0, 1).Value = "Hours"
        Range(Range("C6").End(xlToRight).Offset(1, 0), Range("C6").End(xlToRight).Offset(iRows - 1, 0)).FormulaR1C1 = "=RC[-1]*24"
        Range(Range("C6").End(xlToRight).Offset(1, -1), Range("C6").End(xlToRight).Offset(iRows - 1, 0)).Formula _
                = Range(Range("C6").End(xlToRight).Offset(1, -1), Range("C6").End(xlToRight).Offset(iRows - 1, 0)).Value
                
    End With

End Sub 'TimeIntervals

Sub AddOccupancyValuePoint()
    Dim WS As Worksheet
    Dim iRows As Long
    Dim rng As Range
    Dim rngFound As Range

    iRowsVer = 65528
    If Val(Application.Version) >= 12 Then
        If InCompatibilityMode = False Then iRowsVer = gclngXLMaxRows   '999990
    End If
    
    Set WS = Worksheets("Data")

    With WS
        Set rng = WS.Range(WS.Range("C6"), WS.Range("C6").End(xlToRight))
        Set rngFound = rng.Find("OccupancyValue")
        If Not rngFound Is Nothing Then
            iRows = .Range(.Range("C6"), .Range("C" & iRowsVer).End(xlUp)).Rows.Count
            With .Range(rngFound.Offset(1, 0), rngFound.Offset(iRows - 1, 0))
                .FormulaR1C1 = "=IF(RC16=""Occ"",2.5,IF(RC16=""Startup"",1.5,IF(RC16=""Shutdown"",1.5,0.5)))"
                .Formula = .Value
            End With
        Else
            MsgBox "OccupancyValue column is missing. Occupancy values will not be input.  This should only affect the chart to Check Input Schedule.", , "No Occupancy Value column"
        End If
    End With

    Set rng = Nothing
    Set rngFound = Nothing
End Sub 'AddOccupancyValuePoint
