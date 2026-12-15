Attribute VB_Name = "mod7zHolidays"

'===========================================================================
'Copyright 2018 SBW Consulting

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

Public Sub CustomizeHolidays()
'bring up form so user can pick and create holidays
    If Not IsEcamWkb Then
        Call NotECAMworkbook
    Else
        UserFormHolidays.Show
    End If
End Sub

Public Sub UpdateHolidays()
'update the data sheet with new holidays
On Error GoTo ErrorHandler
    Const csProc As String = "UpdateHolidays"
    Dim rng As Range
    Dim rngHdr As Range
    Dim rCol As Range
    'Dim iColOffset As Integer
    Dim iColField As Integer
    Dim iColHoliday As Integer
    Dim iColDate As Integer
    Dim iColWkDayNum As Integer
    Dim sColName As String
    
    'need to set irowsver
    Call SetIRowsVer
        
   'Update Data sheet
    Set rng = Worksheets(gcsData).Range(Worksheets(gcsData).Range("C7"), Worksheets(gcsData).Range("C" & iRowsVer).End(xlUp))
    Set rngHdr = Worksheets(gcsData).Range(Worksheets(gcsData).Range("C6"), Worksheets(gcsData).Range("IV6").End(xlToLeft))
    iColDate = rngHdr.Find("Date", LookIn:=xlValues, lookat:=xlPart).Column
    iColWkDayNum = rngHdr.Find("WeekdayNum", LookIn:=xlValues, lookat:=xlPart).Column
    iColHoliday = rngHdr.Find("Holiday", LookIn:=xlValues, lookat:=xlPart).Column
    '       Add Holiday field
    iColField = iColHoliday
    rng.Offset(0, iColField - rng.Column).FormulaR1C1 = "=IF(ISERROR(MATCH(RC[" & iColDate - iColField & "]," & gsHolidayRange & ",0)),""No"",""Yes"")"
    rng.Offset(0, iColField - rng.Column).Formula = rng.Offset(0, iColField - rng.Column).Value
    '       Add Weekday field
    sColName = "Weekday"
    iColField = rngHdr.Find(sColName, LookIn:=xlValues, lookat:=xlWhole).Column
    rng.Offset(0, iColField - rng.Column).FormulaR1C1 = "=if(RC[" & iColHoliday - iColField & "]=""Yes"",""Holiday"",VLOOKUP(RC[" & iColWkDayNum - iColField & "],WeekdayArray,2,FALSE))"
    rng.Offset(0, iColField - rng.Column).Formula = rng.Offset(0, iColField - rng.Column).Value
    '       Add Daytype field
    sColName = "Daytype"
    iColField = rngHdr.Find(sColName, LookIn:=xlValues, lookat:=xlPart).Column
    rng.Offset(0, iColField - rng.Column).FormulaR1C1 = "=if(RC[" & iColHoliday - iColField & "]=""Yes"",""Holiday"",IF(RC[" _
            & iColWkDayNum - iColField & "]<6,""Weekday"",IF(RC[-2]=6,""Saturday"",""Sunday"")))"
    rng.Offset(0, iColField - rng.Column).Formula = rng.Offset(0, iColField - rng.Column).Value
            
    'update data pivot
    Call AddNewData
   
ProcExit:
    On Error Resume Next
    Exit Sub

ErrorHandler:
    Debug.Print err.Number & ":" & err.Description
    'add more robust error messaging later
    If InStr(err.Description, "Type mismatch") > 0 Then 'probably date format bad
       MsgBox "It looks like your date isn't correct. Check your entry and try again.", vbOKOnly + vbInformation, "Bad Date"
       Resume ProcExit
    Else
       Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
       'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
    End If
    Resume ProcExit
    Resume

End Sub

