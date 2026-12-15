Attribute VB_Name = "modHolidayUtilities"

Dim HolidayDates(1 To 400) As Variant
Dim HolidayNames(1 To 400) As Variant

Function xNetWorkDays(ByVal sDate As Date, ByVal eDate As Date, _
  Optional Holidays As Range = Nothing) As Long


  'XL function to replace NETWORKDAYS routine in ATP
  'NOTE: list of holidays MUST be sorted in ascending order
  'and must not include any holidays that fall on Sat or Sun


  Dim Swapped As Boolean
  Dim dTemp As Date
  Dim FullWeeks As Long
  Dim D As Long
  Dim W As Long
  Dim Holiday1 As Long
  Dim Holiday2 As Long


  'check arguments
  'swap the dates if necessary
  Swapped = False
  If sDate > eDate Then
    dTemp = sDate
    sDate = eDate
    eDate = dTemp
    Swapped = True
  End If


  FullWeeks = (eDate - sDate) \ 7
  'for now, assume there weren't any holidays included
  D = FullWeeks * 5


  'count weekdays in the final partial week, if any
  dTemp = sDate + FullWeeks * 7


  'assign number to day of week, using non-standard
  'scheme: Mon = 0, Sun = 6
  W = Weekday(sDate, vbMonday) - 1
  Do While dTemp <= eDate
    If W < 5 Then D = D + 1
    W = (W + 1) Mod 7
    dTemp = dTemp + 1
  Loop


  If Not Holidays Is Nothing Then
    'get pointer to 1st holiday that's on or *later* than sDate
    Holiday1 = FindHoliday(sDate, Holidays, True)
    'get pointer to 1st holiday that's on or *earlier* than eDate
    Holiday2 = FindHoliday(eDate, Holidays, False)
    'subtract number of holidays between sDate and eDate, inclusive
    D = D - (Holiday2 - Holiday1 + 1)
  End If


  If Swapped Then D = -D
  xNetWorkDays = D


End Function  'xNetWorkDays

Private Function FindHoliday(ByVal TheDate As Date, HolidayList As Range, _
  Optional GoHigher As Boolean = False) As Long
  'binary search used by xNetWorkDays
  Dim L As Long, U As Long, M As Long


  L = 1
  U = HolidayList.Rows.Count


  Do While U >= L
    M = (U + L) \ 2
    Select Case HolidayList.Cells(M, 1).Value
    Case Is < TheDate
      L = M + 1
    Case Is > TheDate
      U = M - 1
    Case Else
      FindHoliday = M
      Exit Function
    End Select
  Loop


  'pointers have crossed: L > U
  If GoHigher Then
    FindHoliday = L
  Else
    FindHoliday = U
  End If


End Function

Sub MakeHolidayList()
    Dim sTemp As String
    Dim i As Integer
    Dim Yr As Integer
    Dim NumYrs As Integer
    Dim Holidays As Variant
    Dim temp As Long


    Application.DisplayAlerts = False
    On Error Resume Next
    Worksheets(gsHolidaySheetName).Delete
    On Error GoTo 0
    Application.DisplayAlerts = True


    Do
        sTemp = InputBox _
                ("Enter first year and number of years, separated by a comma", _
                 "Make list of Holidays", Year(Date) & ", " & 5)
        If Len(sTemp) = 0 Then Exit Sub
        i = InStr(sTemp, ",")
        If i Then
            Yr = Val(Left$(sTemp, i - 1))
            NumYrs = Val(Mid$(sTemp, i + 1))
            If Yr >= 1980 And NumYrs > 0 And NumYrs <= 20 Then Exit Do
        End If
    Loop

    Call HolidayList(Yr, NumYrs)
    temp = Application.Calculation
    Application.Calculation = xlCalculationManual

    With ActiveWorkbook.Worksheets.Add
        .Range("A1").Value = "Holiday Dates"
        With .Range("A2").Resize(UBound(HolidayDates), 1)
            .Value = Application.WorksheetFunction.Transpose(HolidayDates)
            .Name = "HolidayDates"
        End With
        .Range("B1").Value = "Holiday"
        With .Range("B2").Resize(UBound(HolidayNames), 1)
            .Value = Application.WorksheetFunction.Transpose(HolidayNames)
            .Name = "HolidayNames"
        End With
        .Move After:=Sheets(Sheets.Count)
        .Name = gsHolidaySheetName
    End With
'Need to delete or empty arrays
Application.Calculation = temp
End Sub

Sub HolidayList(ByVal StartYear As Integer, ByVal Num As Integer)
'generate list of common holidays
'Includes US legal holidays (bank holidays), plus Good Friday, Easter, the Friday after Thanksgiving, and Christmas Eve.
    Dim Yr As Integer, i As Integer  ', HolidayDates As Variant, HolidayNames As Variant


    Const Jan = 1, Feb = 2, Mar = 3, Apr = 4, May = 5, Jun = 6, _
          Jul = 7, Aug = 8, Sep = 9, Oct = 10, Nov = 11, Dec = 12
    Const HolidaysPerYear = 20


'    ReDim HolidayDates(1 To Num * HolidaysPerYear + 1)
'    ReDim HolidayNames(1 To Num * HolidaysPerYear + 1)


    'start with NewYear's Eve of the year before
    HolidayNames(1) = "New Year's Eve"
    HolidayDates(1) = MovableHolidayMonday(DateSerial(StartYear, Jan, 0))


    i = 2
    For Yr = StartYear To StartYear + Num - 1

        '1: New Year's day: actual or nearest Weekday
        HolidayNames(i) = "New Year's Day"
        HolidayDates(i) = DateSerial(Yr, Jan, 1)
        If HolidayDates(i) <> MovableHoliday(DateSerial(Yr, Jan, 1)) Then
            If HolidayDates(i) <> HolidayDates(i - 1) Then i = i + 1
            HolidayNames(i) = "New Year's Day, celebrated"
            HolidayDates(i) = MovableHoliday(DateSerial(Yr, Jan, 1))
        End If
        i = i + 1

        '2: MLK birthday: 3rd Mon in Jan
        HolidayNames(i) = "Martin Luther King Day"
        HolidayDates(i) = NthWeekDay(Yr, Jan, vbMonday, 3)
        i = i + 1

        '3: President's day: 3rd Mon in Feb
        HolidayNames(i) = "President's Day"
        HolidayDates(i) = NthWeekDay(Yr, Feb, vbMonday, 3)
        i = i + 1

        '4: Good Friday: 2 days prior to Easter
        HolidayNames(i) = "Good Friday"
        HolidayDates(i) = Easter(Yr) - 2
        i = i + 1

        '5: Easter
        HolidayNames(i) = "Easter"
        HolidayDates(i) = Easter(Yr)
        i = i + 1

        '6: Memorial Day: LAST Mon in May:
        'get 1st Monday in June and subtract 7
        HolidayNames(i) = "Memorial Day"
        HolidayDates(i) = NthWeekDay(Yr, Jun, vbMonday, 1) - 7
        i = i + 1

        '7: July 4: actual day or nearest weekday
        HolidayNames(i) = "Independence Day"
        HolidayDates(i) = DateSerial(Yr, Jul, 4)
        If HolidayDates(i) <> MovableHoliday(DateSerial(Yr, Jul, 4)) Then
            i = i + 1
            HolidayNames(i) = "Independence Day, celebrated"
            HolidayDates(i) = MovableHoliday(DateSerial(Yr, Jul, 4))
        End If
        i = i + 1

        '8: Labor Day: 1st Mon in Sep
        HolidayNames(i) = "Labor Day"
        HolidayDates(i) = NthWeekDay(Yr, Sep, vbMonday, 1)
        i = i + 1

        '9: Columbus Day:  2nd Mon in Oct
        HolidayNames(i) = "Columbus Day"
        HolidayDates(i) = NthWeekDay(Yr, Oct, vbMonday, 2)
        i = i + 1

        '11: Veterans Day, Nov 11
        HolidayNames(i) = "Veterans Day"
        HolidayDates(i) = DateSerial(Yr, Nov, 11)
        If HolidayDates(i) <> MovableHoliday(DateSerial(Yr, Nov, 11)) Then
            i = i + 1
            HolidayNames(i) = "Veterans Day, celebrated"
            HolidayDates(i) = MovableHoliday(DateSerial(Yr, Nov, 11))
        End If
        i = i + 1

        '12: Thanksgiving: 4th Thu in Nov
        HolidayNames(i) = "Thanksgiving Day"
        HolidayDates(i) = NthWeekDay(Yr, Nov, vbThursday, 4)
        i = i + 1

        '13: Day After Thanksgiving
        HolidayNames(i) = "Friday after Thanksgiving"
        HolidayDates(i) = NthWeekDay(Yr, Nov, vbThursday, 4) + 1
        i = i + 1

        '14: Christmas: actual or nearest weekday.
        HolidayNames(i) = "Christmas"
        HolidayDates(i) = DateSerial(Yr, Dec, 25)
        If HolidayDates(i) <> MovableHoliday(DateSerial(Yr, Dec, 25)) Then
            i = i + 1
            HolidayNames(i) = "Christmas, holiday"
            HolidayDates(i) = MovableHoliday(DateSerial(Yr, Dec, 25))
        End If
        i = i + 1

        '15: Christmas Eve: day before Christmas, regardless of weekday.
        HolidayNames(i) = "Christmas Eve"
        HolidayDates(i) = DateSerial(Yr, Dec, 24)
        If HolidayDates(i) = HolidayDates(i - 1) Then
            HolidayNames(i) = "Christmas Eve, celebrated"
            HolidayDates(i) = HolidayDates(i - 1) - 1
        End If
        i = i + 1

    Next Yr
'    ReDim Preserve HolidayNames(I)  'ReDim Preserve HolidayNames(1 To I)
'    ReDim Preserve HolidayDates(I)  'ReDim Preserve HolidayDates(1 To I)
'    HolidayList = Holidays
End Sub       'HolidayList

Private Function MovableHolidayMonday(CalendarDate As Date) As Date
'Moves date to Monday for holidays falling on a weekend.
  Dim W As Integer

  'get weekday with Sat = 1, Sun = 2, Mon = 3, etc.
  W = Weekday(CalendarDate, vbSaturday)
  If W < 3 Then  'Sat or Sun
    MovableHolidayMonday = CalendarDate + (3 - W)
  Else
    MovableHolidayMonday = CalendarDate
  End If
End Function  'MovableHolidayMonday

Private Function MovableHoliday(CalendarDate As Date) As Date
'Moves date to nearest weekday (Friday or Monday) for holidays falling on a weekend.
    Dim W As Integer

    MovableHoliday = CalendarDate
    'get weekday with Sat = 1, Sun = 2, Mon = 3, etc.
    W = Weekday(CalendarDate, vbSaturday)
    If W = 1 Then  'Sat
        MovableHoliday = CalendarDate - 1
    End If
    If W = 2 Then    'Sun
        MovableHoliday = CalendarDate + 1
    End If
End Function  'MovableHoliday

Private Function NthWeekDay(y As Integer, M As Integer, DOW As Integer, _
  Which As Integer) As Date
  'assumes week starts on Sunday, i.e. 1 = Sun, 7 = Sat
  Dim D0 As Date, D As Date


  'get last day of *previous* month
  D0 = DateSerial(y, M, 0)


  'back up to previous Saturday, then forward to DOW
  D = D0 - Weekday(D0) + DOW


  'if we ended up in previous month, add a week
  If D <= D0 Then D = D + 7


  'D = 1st DOW in the month; advance correct number of weeks
  NthWeekDay = D + (Which - 1) * 7


End Function  'NthWeekday

Public Function Easter2(Yr As Integer) As Date
    Dim D As Integer
    D = (((255 - 11 * (Yr Mod 19)) - 21) Mod 30) + 21
    Easter2 = 1 * DateSerial(Yr, 3, 1) + D + (D > 48) + 6 - ((Yr + Yr \ 4 + _
            D + (D > 48) + 1) Mod 7)
End Function

Public Function EasterUSNO(YYYY As Long) As Long
    Dim C As Long
    Dim N As Long
    Dim k As Long
    Dim i As Long
    Dim j As Long
    Dim L As Long
    Dim M As Long
    Dim D As Long
    
    C = YYYY \ 100
    N = YYYY - 19 * (YYYY \ 19)
    k = (C - 17) \ 25
    i = C - C \ 4 - (C - k) \ 3 + 19 * N + 15
    i = i - 30 * (i \ 30)
    i = i - (i \ 28) * (1 - (i \ 28) * (29 \ (i + 1)) * ((21 - N) \ 11))
    j = YYYY + YYYY \ 4 + i + 2 - C + C \ 4
    j = j - 7 * (j \ 7)
    L = i - j
    M = 3 + (L + 40) \ 44
    D = L + 28 - 31 * (M \ 4)
    EasterUSNO = DateSerial(YYYY, M, D)
End Function

Private Function Easter(Yr As Integer) As Date
  ' Date of Easter for any year
  ' Algorithm from Knuth, The Art of Computer Programming


  Dim Century As Integer
  Dim Sunday As Integer
  Dim Epact As Integer
  Dim Golden As Integer
  Dim LeapDayCorrection As Integer
  Dim SynchWithMoon As Integer
  Dim N As Integer


  ' [Golden Number in Metonic cycle]
  Golden = (Yr Mod 19) + 1


  ' [Century]: when Yr is not a multiple of 100, Century is the century number
  Century = Yr \ 100 + 1


  ' [Corrections]
  ' LeapDayCorrection is the number of century years that aren't leap years
  LeapDayCorrection = 3 * Century \ 4 - 12


  ' SynchWithMoon is a special correction to synchronise Easter
  ' with the moon's orbit
  SynchWithMoon = (8 * Century + 5) \ 25 - 5


  ' [Find Sunday]: March((-Sunday mod 7) will be a Sunday
  Sunday = 5 * Yr \ 4 - LeapDayCorrection - 10


  ' [Epact]: specifies when a full moon occurs.
  ' If Epact = 25 and the golden number is greater than 11, or
  ' Epact = 24, then increase Epact by 1


  Epact = (11 * Golden + 20 + SynchWithMoon - LeapDayCorrection) Mod 30
  If Epact < 0 Then Epact = Epact + 30
  If (Epact = 25 And Golden > 11) Or Epact = 24 Then Epact = Epact + 1


  ' [Find full moon]
  N = 44 - Epact
  If N < 21 Then N = N + 30


  ' Easter is the first Sunday following the the first full moon
  ' which occurs on or after March 21.
  ' The Nth of March is a calendar full moon.


  ' [Advance to Sunday]
  N = N + 7 - ((Sunday + N) Mod 7)


  'Easter is March N or April (N - 31)
  Easter = DateSerial(Yr, 3, N)


End Function  'Easter

Public Function GetStandardHoliday(sHoliday As String, iYear As Integer) As Date
'Return the date of the passed holiday for the year passed
'Includes US legal holidays (bank holidays), plus Good Friday, Easter, the Friday after Thanksgiving, and Christmas Eve.
On Error Resume Next
    Const Jan = 1, Feb = 2, Mar = 3, Apr = 4, May = 5, Jun = 6, _
          Jul = 7, Aug = 8, Sep = 9, Oct = 10, Nov = 11, Dec = 12
    Dim dHoliday As Date

    Select Case sHoliday
        Case "New Year's Day"
            dHoliday = DateSerial(iYear, Jan, 1)
        Case "New Year's Day, celebrated"
            dHoliday = MovableHoliday(DateSerial(iYear, Jan, 1))
        Case "Martin Luther King Day"
            dHoliday = NthWeekDay(iYear, Jan, vbMonday, 3)
        Case "President's Day"
            dHoliday = NthWeekDay(iYear, Feb, vbMonday, 3)
        Case "Good Friday"
            dHoliday = Easter(iYear) - 2
        Case "Easter"
            dHoliday = Easter(iYear)
        'Memorial Day: LAST Mon in May:
        'get 1st Monday in June and subtract 7
        Case "Memorial Day"
            dHoliday = NthWeekDay(iYear, Jun, vbMonday, 1) - 7
        Case "Independence Day"
            dHoliday = DateSerial(iYear, Jul, 4)
        Case "Independence Day, celebrated"
            dHoliday = MovableHoliday(DateSerial(iYear, Jul, 4))
        Case "Labor Day"
            dHoliday = NthWeekDay(iYear, Sep, vbMonday, 1)
        Case "Columbus Day"
            dHoliday = NthWeekDay(iYear, Oct, vbMonday, 2)
        Case "Veterans Day"
            dHoliday = DateSerial(iYear, Nov, 11)
        Case "Veterans Day, celebrated"
            dHoliday = MovableHoliday(DateSerial(iYear, Nov, 11))
        Case "Thanksgiving Day"
            dHoliday = NthWeekDay(iYear, Nov, vbThursday, 4)
        Case "Friday after Thanksgiving"
            dHoliday = NthWeekDay(iYear, Nov, vbThursday, 4) + 1
        Case "Christmas"
            dHoliday = DateSerial(iYear, Dec, 25)
        Case "Christmas, holiday"
            dHoliday = MovableHoliday(DateSerial(iYear, Dec, 25))
        Case "Christmas Eve"
            dHoliday = DateSerial(iYear, Dec, 24)
        Case "Christmas Eve, celebrated"
            dHoliday = MovableHoliday(DateSerial(iYear, Dec, 25)) - 1
    End Select
    
    GetStandardHoliday = dHoliday

End Function  'HolidayList

Public Sub GetRecurringHoliday(sHoliday As String, iYear As Integer, ByRef arrDates() As Date)

On Error GoTo ErrorHandler
    Const csProc As String = "GetRecurringHoliday"
    Dim dDate As Date
    Dim iWhich As Integer
    Dim iDOW As Integer
    Dim iMonth As Integer
    Dim i As Integer
    Dim sMonth As String

    iWhich = CInt(Left(sHoliday, 1))
    iDOW = CInt(Mid(sHoliday, 3, 1))
    sMonth = Right(sHoliday, 1)
    If Not sMonth = "," Then
        iMonth = CInt(Mid(sHoliday, 5))
    End If
    
    If sMonth = "," Then  'do this for every month
        ReDim arrDates(1 To 12)
    Else
        ReDim arrDates(1 To 1)
    End If
    
    For i = LBound(arrDates) To UBound(arrDates)
        If sMonth = "," Then
            iMonth = i
        End If
        arrDates(i) = NthWeekDay(iYear, iMonth, iDOW, iWhich)
    Next i

ProcExit:
    On Error Resume Next
    Exit Sub

ErrorHandler:
    Debug.Print err.Number & ":" & err.Description
'    'add more robust error messaging later
'    If InStr(err.Description, "Type mismatch") > 0 Then 'probably date format bad
'       MsgBox "It looks like your date isn't correct. Check your entry and try again.", vbOKOnly + vbInformation, "Bad Date"
'       Resume ProcExit
'    Else
       Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
       'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
'    End If
    Resume ProcExit
    Resume
End Sub

Public Function GetSpecificHoliday(sHoliday As String, iYear As Integer) As Date

On Error GoTo ErrorHandler
    Const csProc As String = "GetSpecificHoliday"
    Dim iDay As Integer
    Dim iMonth As Integer

    'iMonth = CInt(Left(sHoliday, InStr(sHoliday, ",") - 1))
    iMonth = CInt(Left(sHoliday, 2))
    iDay = CInt(Mid(sHoliday, 4, 2))
        
    GetSpecificHoliday = DateSerial(iYear, iMonth, iDay)

ProcExit:
    On Error Resume Next
    Exit Function

ErrorHandler:
    Debug.Print err.Number & ":" & err.Description
'    'add more robust error messaging later
'    If InStr(err.Description, "Type mismatch") > 0 Then 'probably date format bad
'       MsgBox "It looks like your date isn't correct. Check your entry and try again.", vbOKOnly + vbInformation, "Bad Date"
'       Resume ProcExit
'    Else
       Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
       'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
'    End If
    Resume ProcExit
    Resume

End Function

Public Sub AcceptHoliday()
    
    
    Call UpdateHolidays
    On Error Resume Next
    Application.DisplayAlerts = False
    Sheets(mgsTempHolidaySheet).Delete
    Application.DisplayAlerts = True



End Sub
