VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormHolidays 
   Caption         =   "Customize Holidays"
   ClientHeight    =   13200
   ClientLeft      =   119
   ClientTop       =   462
   ClientWidth     =   12859
   OleObjectBlob   =   "UserFormHolidays.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserFormHolidays"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const mgsTempHolidaySheet As String = "xxxTmpHolidays"
Const mgiBlankYear As Integer = 1899

Private Sub cboAccept_Click()
    Call AcceptHoliday
    Unload Me
    
End Sub

Private Sub cboAddRecurring_Click()
    Call AddRecurring
End Sub

Private Sub cboAddSpecific_Click()
    Call AddSpecific
End Sub

Private Sub cboCancel_Click()
    Call UndoHolidayChanges
    Unload Me
End Sub

Private Sub cboGenerate_Click()
    Call GenerateHolidayList
End Sub



Private Sub lstRecurring_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
'Delete selected item
    Dim iCnt As Integer
    
    For iCnt = 0 To lstRecurring.ListCount - 1
        If lstRecurring.Selected(iCnt) = True Then
            lstRecurring.RemoveItem (iCnt)
        End If
    Next

End Sub

Private Sub lstSpecific_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
'Delete selected item
    Dim iCnt As Integer
    
    For iCnt = 0 To lstSpecific.ListCount - 1
        If lstSpecific.Selected(iCnt) = True Then
            lstSpecific.RemoveItem (iCnt)
        End If
    Next

End Sub

Private Sub UserForm_Initialize()
    
    Call PopulateHolidayList
    Call PopulateInputBoxes
    On Error Resume Next
    Application.DisplayAlerts = False
    Worksheets(mgsTempHolidaySheet).Delete
    Application.DisplayAlerts = True

End Sub

Public Sub PopulateHolidayList()
    
    Dim i As Integer
    Dim arrHolidays(18) As String
    Dim arrHolDefSelection(18) As String
    
    arrHolidays(0) = "New Year's Day"
    arrHolDefSelection(0) = "s"
    arrHolidays(1) = "New Year's Day, celebrated"
    arrHolDefSelection(1) = "s"
    arrHolidays(2) = "Martin Luther King Day"
    arrHolDefSelection(2) = "s"
    arrHolidays(3) = "President's Day"
    arrHolDefSelection(3) = "s"
    arrHolidays(4) = "Good Friday"
    arrHolDefSelection(4) = ""
    arrHolidays(5) = "Easter"
    arrHolDefSelection(5) = "s"
    arrHolidays(6) = "Memorial Day"
    arrHolDefSelection(6) = "s"
    arrHolidays(7) = "Independence Day"
    arrHolDefSelection(7) = "s"
    arrHolidays(8) = "Independence Day, celebrated"
    arrHolDefSelection(8) = "s"
    arrHolidays(9) = "Labor Day"
    arrHolDefSelection(9) = "s"
    arrHolidays(10) = "Columbus Day"
    arrHolDefSelection(10) = ""
    arrHolidays(11) = "Veterans Day"
    arrHolDefSelection(11) = "s"
    arrHolidays(12) = "Veterans Day, celebrated"
    arrHolDefSelection(12) = "s"
    arrHolidays(13) = "Thanksgiving Day"
    arrHolDefSelection(13) = "s"
    arrHolidays(14) = "Friday after Thanksgiving"
    arrHolDefSelection(14) = "s"
    arrHolidays(15) = "Christmas"
    arrHolDefSelection(15) = "s"
    arrHolidays(16) = "Christmas, holiday"
    arrHolDefSelection(16) = "s"
    arrHolidays(17) = "Christmas Eve"
    arrHolDefSelection(17) = ""
    arrHolidays(18) = "Christmas Eve, celebrated"
    arrHolDefSelection(18) = ""
'    arrHolidays(0) = ""
'    arrHolidays(0) = "s"
    
    lstHolidays.List = arrHolidays()
    
    For i = 0 To UBound(arrHolDefSelection)
        lstHolidays.Selected(i) = arrHolDefSelection(i) <> ""
    Next i
    
    
End Sub

Public Sub PopulateInputBoxes()

    cboWhich.List = Array(1, 2, 3, 4, 5)
    cboDOW.List = Array("Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday")
    cboMonthRecurring.List = Array("January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December")
    cboMonthSpecific.List = Array("January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December")
    txtStartYear = Year(Now()) - 5
    txtEndYear = Year(Now()) + 5
    
End Sub

Public Sub AddRecurring()
'Add the recurring date
On Error GoTo ErrorHandler
    Const csProc As String = "AddRecurring"
    Const sDays As String = "Sunday    Monday    Tuesday   Wednesday Thursday  Friday    Saturday"
    Dim sTextID As String
    Dim sTextVisible As String
    Dim sDOWNum As String
    Dim sMonthNum As String
    Dim sMsg As String
    
    'check to see that the 2 required fields are populated
    If cboWhich = "" Or cboDOW = "" Then
        sMsg = "You must fill in the Which and Day of Week fields before adding a recurring holiday."
        MsgBox sMsg, vbOKOnly, "Need More Data"
        GoTo ProcExit
    End If
    
    If Not cboMonthRecurring = "" Then
        sMonthNum = Month(DateValue("1 " & cboMonthRecurring & " 2000"))
    End If
    sDOWNum = (InStr(1, sDays, cboDOW, vbTextCompare) + 9) \ 10
    sTextID = cboWhich & "," & sDOWNum & "," & sMonthNum
    sTextVisible = cboWhich & OrdinalSuffix(cboWhich) & " " & cboDOW
    If Not cboMonthRecurring = "" Then
        sTextVisible = sTextVisible & " in " & cboMonthRecurring
    End If
    If gcbDebug Then Debug.Print sTextID
    lstRecurring.AddItem sTextID
    lstRecurring.List(lstRecurring.ListCount - 1, 1) = sTextVisible

ProcExit:
    On Error Resume Next
    Exit Sub

ErrorHandler:
    Debug.Print err.Number & ":" & err.Description
    'add more robust error messaging later
    If InStr(err.Description, "Type mismatch") > 0 Then 'probably date format bad
       MsgBox "It looks like maybe one of your dates isn't in the right format. Try using m/d/yyyy format.", vbOKOnly + vbInformation, "Bad Data"
       Resume ProcExit
    Else
       Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
       'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
    End If
    Resume ProcExit
    Resume

End Sub

Public Sub UndoHolidayChanges()
'Return to preopening state
'if there is a backup holiday list set it to be the regular holiday list
On Error GoTo ErrorHandler
    Const csProc As String = "UndoHolidayChanges"
    
    If SheetExists(mgsTempHolidaySheet) Then
        Sheets(gsHolidaySheetName).UsedRange.Clear
        Sheets(mgsTempHolidaySheet).UsedRange.Copy Sheets(gsHolidaySheetName).Range("A1")
        ActiveWorkbook.Names.Add gsHolidayRange, Sheets(gsHolidaySheetName).UsedRange
        Application.DisplayAlerts = False
        Sheets(mgsTempHolidaySheet).Delete
        Application.DisplayAlerts = True
    End If

ProcExit:
    On Error Resume Next
    Exit Sub

ErrorHandler:
    Debug.Print err.Number & ":" & err.Description
    'add more robust error messaging later
    If InStr(err.Description, "Type mismatch") > 0 Then 'probably date format bad
       MsgBox "It looks like maybe one of your dates isn't in the right format. Try using m/d/yyyy format.", vbOKOnly + vbInformation, "Bad Data"
       Resume ProcExit
    Else
       Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
       'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
    End If
    Resume ProcExit
    Resume

End Sub

Public Sub AddSpecific()

On Error GoTo ErrorHandler
    Const csProc As String = "AddSpecific"
    Dim dDate As Date
    Dim iMonth As Integer
    Dim iDay As Integer
    Dim iYear As Integer
    Dim sTextID As String
    Dim sTextVisible As String
    Dim sMonth As String
    Dim sMsg As String
    
    'check to see that the 2 required fields are populated
    If cboMonthSpecific = "" Or txtDay = "" Then
        sMsg = "You must fill in the Month and Day fields before adding a specific holiday."
        MsgBox sMsg, vbOKOnly, "Need More Data"
        GoTo ProcExit
    End If
    
    If txtYearSpecific = "" Then
        iYear = mgiBlankYear
    Else
        iYear = CInt(txtYearSpecific)
    End If
    
    dDate = DateValue(txtDay & " " & cboMonthSpecific & " " & iYear)
    Debug.Print "Date: " & dDate
    
    'sMonth = cboMonthSpecific
    
    'Month (DateValue("01 " & MonthNm & " 2012"))
    
    sTextID = Format(dDate, "mm/dd/yyyy")
    If txtYearSpecific = "" Then
        sTextVisible = cboMonthSpecific & " " & txtDay
    Else
        sTextVisible = dDate
    End If
    If gcbDebug Then Debug.Print sTextID & ": " & sTextVisible
    lstSpecific.AddItem sTextID
    lstSpecific.List(lstSpecific.ListCount - 1, 1) = sTextVisible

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

Public Sub GenerateHolidayList()
'Generate the list of holidays based on the user input on the form
On Error GoTo ErrorHandler
    Const csProc As String = "GenerateHolidayList"
    Dim wksHoliday As Worksheet
    Dim wksHolidayBackup As Worksheet
    Dim arrDates() As Date
    Dim rng As Range
    Dim iMaxYear As Integer
    Dim iYearCounter As Integer
    Dim iRngOffset As Integer
    Dim iYrStart As Integer
    Dim i As Integer
    Dim iArrCounter As Integer
    Dim sMsg As String
    
    iMaxYear = 50 'Number of years before and after today. Used to validate start and end dates.
    'copy existing holiday sheet if it exists and hasn't already been copied
    If SheetExists(gsHolidaySheetName) Then
        Set wksHoliday = Sheets(gsHolidaySheetName)
        If Not SheetExists(mgsTempHolidaySheet) Then
            wksHoliday.Visible = xlSheetVisible
            wksHoliday.Copy After:=Sheets(gsHolidaySheetName)
            Set wksHolidayBackup = ActiveSheet
            wksHolidayBackup.Name = mgsTempHolidaySheet
            wksHolidayBackup.Visible = xlSheetHidden
        End If
        wksHoliday.UsedRange.Clear
    Else
        Set wksHoliday = Sheets.Add
        wksHoliday.Name = gsHolidaySheetName
    End If
    
    'validate years
    iYrStart = CInt(txtStartYear)
    If iYrStart < Year(Now()) - 50 Or iYrStart > Year(Now()) + 50 Then
        sMsg = "The start year cannot be before " & Year(Now()) - 50 & " or after " & Year(Now()) - 50 & ". Please check your year and try again."
        MsgBox sMsg, vbOKOnly + vbCritical, "Bad Start Year"
        GoTo ProcExit
    ElseIf CInt(txtEndYear) < Year(Now()) - 50 Or CInt(txtEndYear) > Year(Now()) + 50 Then
        sMsg = "The end year cannot be before " & Year(Now()) - 50 & " or after " & Year(Now()) - 50 & ". Please check your year and try again."
        MsgBox sMsg, vbOKOnly + vbCritical, "Bad Start Year"
        GoTo ProcExit
    ElseIf CInt(txtEndYear) < (txtStartYear) Then
        sMsg = "The end year must be after the start year. Please check your years and try again."
        MsgBox sMsg, vbOKOnly + vbCritical, "Bad Start Year"
        GoTo ProcExit
    End If
        
    Set rng = wksHoliday.Range("A1")
    rng.Value = "Date"
    rng.Offset(0, 1) = "Legal Holidays"
        
    iRngOffset = 1
    
    'for each year in the user range
    For iYearCounter = iYrStart To CInt(txtEndYear)
        'put in standard holidays
        For i = 0 To lstHolidays.Object.ListCount - 1
            If lstHolidays.Object.Selected(i) Then
                rng.Offset(iRngOffset, 1) = lstHolidays.Object.List(i)
                rng.Offset(iRngOffset, 0) = GetStandardHoliday(lstHolidays.Object.List(i), iYearCounter)
                iRngOffset = iRngOffset + 1
            End If
        Next i

        'put in recurring holidays
        For i = 0 To lstRecurring.Object.ListCount - 1
            Call GetRecurringHoliday(lstRecurring.Object.List(i), iYearCounter, arrDates())
            For iArrCounter = LBound(arrDates) To UBound(arrDates)
                rng.Offset(iRngOffset, 1) = lstRecurring.Object.List(i, 1)
                rng.Offset(iRngOffset, 0) = arrDates(iArrCounter)
                iRngOffset = iRngOffset + 1
            Next iArrCounter
            
        Next i
                
        'put in specific holidays with no year
        For i = 0 To lstSpecific.Object.ListCount - 1
            If Year(CDate(lstSpecific.Object.List(i))) = mgiBlankYear Then
                rng.Offset(iRngOffset, 1) = "Specific Annual Holiday"
                rng.Offset(iRngOffset, 0) = GetSpecificHoliday(lstSpecific.Object.List(i), iYearCounter)
            End If
            iRngOffset = iRngOffset + 1
        Next i
        
    Next iYearCounter

    'add in specific holidays
    For i = 0 To lstSpecific.Object.ListCount - 1
        If Not Year(CDate(lstSpecific.Object.List(i))) = mgiBlankYear Then
            rng.Offset(iRngOffset, 1) = "Specific Holiday"
            rng.Offset(iRngOffset, 0) = lstSpecific.Object.List(i)
        End If
        iRngOffset = iRngOffset + 1
    Next i
    
    'sort Holidays
    With wksHoliday
        .Sort.SortFields.Clear
        .Sort.SortFields.Add Key:=Range("A:A"), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        With .Sort
            .SetRange wksHoliday.UsedRange
            .HEADER = xlYes ' xlGuess
            .MatchCase = False
            .Orientation = xlTopToBottom
            .SortMethod = xlPinYin
            .Apply
        End With
    End With
    
    'Populate demo list
    rng.AutoFilter
    wksHoliday.UsedRange.AutoFilter Field:=1, Operator:= _
        xlFilterValues, Criteria2:=Array(0, "12/31/" & CInt(txtStartYear))
    lstFinal.Clear
    For i = 1 To wksHoliday.UsedRange.SpecialCells(xlCellTypeVisible).Rows.Count
        lstFinal.AddItem rng.Offset(i - 1, 1)
        lstFinal.List(lstFinal.ListCount - 1, 1) = rng.Offset(i - 1, 0)
    Next i
    
    lstFinal.Height = (i - 1) * 10.5
    
    If lstFinal.Height > 300 Then
        lstFinal.Height = 300
    End If
    
    rng.AutoFilter
    
    'create named range
    '    Set rngHeaders = Range(Range("C6"), Range("C6").End(xlToRight))
    If gcbDebug Then Debug.Print "holiday range: " & wksHoliday.Range(wksHoliday.Range("A2"), wksHoliday.Cells(wksHoliday.UsedRange.Rows.Count, 1)).Address
    'Set rng = wksHoliday.Range(Range("A2"), Cells(wksHoliday.UsedRange.Rows.Count, 1))  '  wksholidayRange(Range("C6"), Range("C6").End(xlToRight))
    ActiveWorkbook.Names.Add gsHolidayRange, RefersTo:=wksHoliday.Range(wksHoliday.Range("A2"), wksHoliday.Cells(wksHoliday.UsedRange.Rows.Count, 1))
    wksHoliday.Columns("A:B").EntireColumn.AutoFit
    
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

