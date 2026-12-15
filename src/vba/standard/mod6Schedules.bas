Attribute VB_Name = "mod6Schedules"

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


Sub CreateSchedules()
'gh 10/7/15 added error handler and suspend
On Error GoTo ErrorHandler
    Const csProc As String = "CreateSchedules"
    Dim bLocalSuspend As Boolean
    Dim WS As Worksheet
    Dim rng As Range
    Dim strFormula As String
    Dim strStartTime As String
    Dim strStopTime As String
    Dim rngFound As Range

    bLocalSuspend = Not gbSuspended
    If Not gbSuspended Then Call SuspendStart
    
    If NameExists("rngOrigHeaders") Then
        'gh commented 10/7/15 after adding suspend code
'        lngCalcSetting = Application.Calculation
'        Application.Calculation = xlCalculationManual
'
'        Application.ScreenUpdating = False

        iRowsVer = 65528
        If Val(Application.Version) >= 12 Then
            If InCompatibilityMode = False Then iRowsVer = gclngXLMaxRows   '999990
        End If
        
        Set WS = Worksheets("Data")
        Set rng = WS.Range(WS.Range("C7"), WS.Range("C" & iRowsVer).End(xlUp))
        UserForm2Scheds.Show
        'gh 10/2/15 added cancel code below to prevent schedule creation if cancelled
        If gbCancel Then
            gbCancel = False
        Else
'        If iSkipSchedCalcs <> 1 Then

            rng.Offset(0, 12).Formula = _
            "=INDEX(TableDayScheds,MATCH(INDEX(ListAnnualWeekScheds,MATCH(1+INT(DateTime)-DATE(YEAR(DateTime),1,1),ListStartDays,1)),ListWeekScheds,0),if(RC[-2]=""Holiday"",8,WEEKDAY(DateTime,2)))"

            '   This formula calculates the difference between the time (timestamp) and the schedule start time,
            '   and compares it to the difference between the schedule stop time and the schedule start time.
            '   If the difference is less, then it is during the occupied period.
            '   This method is used to handle scheduled occupancy that goes past midnight.
            '   The alternative is just to see if the time is between the schedule start and end time,
            '   but that doesn't work for schedules that go past midnight.

            '   There is a remaining issue in that the scheduled occupancy that goes past midnight would be the next day,
            '   and schedules are setup for a given daytype.  This issue is expected to be small, and should be able to be
            '   overcome with knowledge and careful use of the schedules.
            '   Later, this issue can possibly be overcome as part of the IF statement that checks for occupancy past midnight,
            '   and offsetting the matched ListDaySched by 1 row.  (up or down?)

            '   strFormula sample result, organized:

            '   =IF(
            '   IF((Time-INDEX(ListStartTimes,MATCH(O23,ListDayScheds,0))-0.0001)<=0,
            '     1+Time-INDEX(ListStartTimes,MATCH(O23,ListDayScheds,0))-0.0001,
            '       Time-INDEX(ListStartTimes,MATCH(O23,ListDayScheds,0))-0.0001)
            '   <=
            '   IF(INDEX(ListStopTimes,MATCH(O23,ListDayScheds,0))-INDEX(ListStartTimes,MATCH(O23,ListDayScheds,0))<=0,
            '    1+INDEX(ListStopTimes,MATCH(O23,ListDayScheds,0))-INDEX(ListStartTimes,MATCH(O23,ListDayScheds,0)),
            '      INDEX(ListStopTimes,MATCH(O23,ListDayScheds,0))-INDEX(ListStartTimes,MATCH(O23,ListDayScheds,0))),
            '   "Occ","Unocc")

            strStartTime = "INDEX(ListStartTimes,MATCH(RC[-1],ListDayScheds,0)) -0.0001"
            strStopTime = "INDEX(ListStopTimes, MATCH(RC[-1],ListDayScheds,0))+ 0.002"    ' + 0.000106
            strStartupTime = "INDEX(ListStartupTimes,MATCH(RC[-1],ListDayScheds,0)) +0.0001"
'            strShutdownTime = "INDEX(ListShutdownTimes, MATCH(RC[-1],ListDayScheds,0))"    ' + 0.000106
            strShutdownTime = "INDEX(ListShutdownTimes, MATCH(RC[-1],ListDayScheds,0)) +0.0001"    ' + 0.000106

            strFormula = "=IF(IF((Time-" & strStartTime & ")<=0,"
            strFormula = strFormula & "1+Time-" & strStartTime & ","
            strFormula = strFormula & "Time-" & strStartTime & ")"
            strFormula = strFormula & "<="
            strFormula = strFormula & "IF(" & strStopTime & "-" & strStartTime & ""
            strFormula = strFormula & "<0,"
            strFormula = strFormula & "1+" & strStopTime & "-" & strStartTime & ","
            strFormula = strFormula & "" & strStopTime & "-" & strStartTime & "),"
            '            strFormula = strFormula & """Occ"",""Unocc"")"
            strFormula = strFormula & """Occ"","
            strFormula = strFormula & "IF(AND(Time>(" & strStartupTime & "),Time<=(" & strStartTime & "+.0002)),""Startup"","
            strFormula = strFormula & "IF(AND(Time<(" & strShutdownTime & "),Time>=(" & strStopTime & "),.001<(" & strStopTime & "-.002)),""Shutdown"",""Unocc"")))"

            '    strFormula = "=IF(IF((Time-0.0001-INDEX(ListStartTimes,MATCH(RC[-1],ListDayScheds,0)))<=0,"
            '    strFormula = strFormula & "1+Time-INDEX(ListStartTimes,MATCH(RC[-1],ListDayScheds,0)),"
            '    strFormula = strFormula & "Time-INDEX(ListStartTimes,MATCH(RC[-1],ListDayScheds,0)))"
            '    strFormula = strFormula & "<="
            '    strFormula = strFormula & "IF(INDEX(ListStopTimes,MATCH(RC[-1],ListDayScheds,0))-INDEX(ListStartTimes,MATCH(RC[-1],ListDayScheds,0))"
            '    strFormula = strFormula & "<=0,"
            '    strFormula = strFormula & "1+INDEX(ListStopTimes,MATCH(RC[-1],ListDayScheds,0))-INDEX(ListStartTimes,MATCH(RC[-1],ListDayScheds,0)),"
            '    strFormula = strFormula & "INDEX(ListStopTimes,MATCH(RC[-1],ListDayScheds,0))-INDEX(ListStartTimes,MATCH(RC[-1],ListDayScheds,0))),"
            '    strFormula = strFormula & """Occ"",""Unocc"")"

            rng.Offset(0, 13).FormulaR1C1 = strFormula

            '    rng.Offset(0, 13).FormulaR1C1 = _
                 '    "=IF(AND(DateTime-INT(DateTime)>=INDEX(ListStartTimes,MATCH(RC[-1],ListDayScheds,0)),DateTime-INT(DateTime)<=INDEX(ListStopTimes,MATCH(RC[-1],ListDayScheds,0))),""Occ"",""Unocc"")"

            Application.Calculate
            rng.Offset(0, 12).Formula = rng.Offset(0, 12).Value
            rng.Offset(0, 13).Formula = rng.Offset(0, 13).Value

            ''''' ***Added for Schedule Chart
'            Set rng = WS.Range(WS.Range("C6"), WS.Range("C6").End(xlToRight))
'            Set rngFound = rng.Find("OccupancyValue")
'            If Not rngFound Is Nothing Then rngFound.EntireColumn.Delete
            Call AddOccupancyValuePoint
            Call AddNewData
            ''''' ***End of added for Schedule Chart
        End If

'999     Application.Calculation = lngCalcSetting
''        Application.Calculation = xlAutomatic
'        Application.ScreenUpdating = True

    Else
        Call NotECAMworkbook
    End If

ProcExit:
    On Error Resume Next
    If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)

    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
    'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
    Resume ProcExit
    Resume

End Sub

Sub TestIt()
    Dim strFormula As String
    strFormula = "=IF(IF((Time-0.0001-INDEX(ListStartTimes,MATCH(RC[-1],ListDayScheds,0)))<=0,"
    strFormula = strFormula & "1+Time-INDEX(ListStartTimes,MATCH(RC[-1],ListDayScheds,0)),"
    strFormula = strFormula & "Time-INDEX(ListStartTimes,MATCH(RC[-1],ListDayScheds,0)))"
    strFormula = strFormula & "<="
    strFormula = strFormula & "IF(INDEX(ListStopTimes,MATCH(RC[-1],ListDayScheds,0))-INDEX(ListStartTimes,MATCH(RC[-1],ListDayScheds,0))"
    strFormula = strFormula & "<=0,"
    strFormula = strFormula & "1+INDEX(ListStopTimes,MATCH(RC[-1],ListDayScheds,0))-INDEX(ListStartTimes,MATCH(RC[-1],ListDayScheds,0)),"
    strFormula = strFormula & "INDEX(ListStopTimes,MATCH(RC[-1],ListDayScheds,0))-INDEX(ListStartTimes,MATCH(RC[-1],ListDayScheds,0))),"
    strFormula = strFormula & """Occ"",""Unocc"")"
    Range("P7").FormulaR1C1 = strFormula
End Sub
