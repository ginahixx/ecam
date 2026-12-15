Attribute VB_Name = "modzUtilities"

Function NameExists(myName) As Boolean  'Workbook-level names
    Dim Nm As Name
    NameExists = False
    For Each Nm In ActiveWorkbook.Names
'Debug.Print Nm
    If UCase(Nm.Name) = UCase(myName) Then
            NameExists = True
            Exit Function
        End If
    Next Nm
    Set Nm = Nothing
End Function

Sub TestNameExists()
    Dim strName As String
'    strName = ActiveSheet.Name & "!pt1FirstDataCell"
      strName = "pt1Field01"
    Dim myBool As Boolean
    myBool = NameExists(strName)
End Sub

Function NameExistsSht(strName As String, strWS As String) As Boolean 'Worksheet-level names
    Dim Nm As Name
    NameExistsSht = False
    For Each Nm In Worksheets(strWS).Names
        If UCase(Nm.Name) = UCase(strWS & "!" & strName) Then
            NameExistsSht = True
            Exit Function
        End If
    Next Nm
    
    Set Nm = Nothing
End Function

Sub TestNameExistsShtAll()
Dim boolNmExists As Boolean
   boolNmExists = NameExistsShtAll("pt1Field01")
End Sub

Function NameExistsShtAll(strName As String)
   Dim WS As Worksheet
   Dim Nm As Name
   Dim strWS As String
   NameExistsShtAll = False
   For Each WS In ActiveWorkbook.Worksheets
      strWS = WS.Name
      For Each Nm In Worksheets(strWS).Names
         If UCase(Nm.Name) = UCase(strWS & "!" & strName) Then
            NameExistsShtAll = True
            Exit Function
         End If
      Next Nm
      For Each Nm In Worksheets(strWS).Names
         If UCase(Nm.Name) = UCase(ActiveWorkbook.Name & "!" & strName) Then
            NameExistsShtAll = True
            Exit Function
         End If
      Next Nm
      For Each Nm In Worksheets(strWS).Names
         If UCase(Nm.Name) = UCase("!" & strName) Then
            NameExistsShtAll = True
            Exit Function
         End If
      Next Nm
   Next WS
   Set WS = Nothing
   Set Nm = Nothing
End Function

Function SheetExists(sName) As Boolean
'Returns TRUE if sheet exists in the active workbook
    Dim x As Object
    On Error Resume Next
    Set x = ActiveWorkbook.Sheets(sName)
    If err = 0 Then SheetExists = True Else SheetExists = False

    Set x = Nothing
End Function

Function SheetExistsWB(strWSname As String, strWBname As String) As Boolean
'Returns TRUE if sheet exists in the active workbook
    Dim x As Object
    On Error Resume Next
    Set x = Workbooks(strWBname).Sheets(sName)
    If err = 0 Then SheetExistsWB = True Else SheetExistsWB = False

    Set x = Nothing
End Function

Function SheetExistsThis(sName) As Boolean
'Returns TRUE if sheet exists in the active workbook
    Dim x As Object
    On Error Resume Next
    Set x = ThisWorkbook.Sheets(sName)
    If err = 0 Then SheetExistsThis = True Else SheetExistsThis = False

    Set x = Nothing
End Function

Function SheetExistsPartial(sName As String) As Boolean
   'Returns TRUE if sheet exists in the active workbook
   Dim WS As Worksheet
   Dim iLen As Integer
   
   iLen = Len(sName)
   For Each WS In ActiveWorkbook.Worksheets
      If Left(WS.Name, iLen) = sName Then
         SheetExistsPartial = True
         Exit Function
      End If
   Next WS

   Set WS = Nothing
End Function

Function SheetNameFromPartial(sName As String) As String
   'Returns TRUE if sheet exists in the active workbook
   Dim WS As Worksheet
   Dim iLen As Integer
   
   iLen = Len(sName)
   For Each WS In ActiveWorkbook.Worksheets
      If Left(WS.Name, iLen) = sName Then
         SheetNameFromPartial = WS.Name
         Exit Function
      End If
   Next WS

   Set WS = Nothing
End Function

Function PointExists(PtName) As Boolean
'Returns TRUE if Point exists in the PointsList
'    Dim iPT As Integer
    On Error Resume Next
    iPT = Application.WorksheetFunction.Match(PtName, Worksheets("PointsList").Range("PointsList"), 0)
    If err = 0 Then PointExists = True Else PointExists = False
End Function

Sub TestPvtFldExists()
    MsgBox boolPvtFldExists("Daytypes")
End Sub

Function boolPvtFldExists(strPvtFldName As String) As Boolean
  Dim strName As String
  On Error Resume Next
'  strTemp = ActiveSheet.PivotTables(1).PivotFields(strPvtFldName)
  strTemp = Worksheets("pt1").PivotTables("ptECAM1").PivotFields(strPvtFldName)
  If err = 0 Then boolPvtFldExists = True Else boolPvtFldExists = False
  On Error GoTo 0
End Function

Sub DeleteGroupOfSheets()
   Const csProc As String = "DeleteGroupOfSheets"
   Dim SheetNamesArray As Variant
   Dim iSheets As Integer
   Dim iSheet As Integer
   Dim Sht As Variant
   Dim WS As Worksheet
   Dim bLocalSuspend As Boolean
   
   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart
   
   iSheets = ActiveWindow.SelectedSheets.Count
   
   ReDim SheetNamesArray(1 To iSheets)
   
   iSheet = 0
   For Each Sht In ActiveWindow.SelectedSheets
      iSheet = iSheet + 1
      SheetNamesArray(iSheet) = Sht.Name
   Next Sht
   
   Call CleanAndDeleteSheets(SheetNamesArray)
   
   Set Sht = Nothing
   Set WS = Nothing
   
   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
End Sub

Sub CleanAndDeleteSheets(SheetNamesArray As Variant)
   Const csProc As String = "CleanAndDeleteSheets"
   Dim iSheets As Integer
   Dim iSheet As Integer
   Dim Nm As Name
   Dim bLocalSuspend As Boolean
   
   '   bLocalSuspend = Not gbSuspended
   '   If Not gbSuspended Then Call SuspendStart
   
   iSheets = UBound(SheetNamesArray) - LBound(SheetNamesArray) + 1
   
   For iSheet = 1 To iSheets
      If Sheets(SheetNamesArray(iSheet)).Name <> "Data" Then
         If Sheets(SheetNamesArray(iSheet)).Type = xlWorksheet Then
            For Each Nm In Sheets(SheetNamesArray(iSheet)).Names
               Nm.Delete
            Next Nm
         End If
         Sheets(SheetNamesArray(iSheet)).Delete
      End If
   Next iSheet
   
   '   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
End Sub

Sub DeleteWorksheetNames()
   Const csProc As String = "DeleteWorksheetNames"
   Dim Nm As Name
   Dim bLocalSuspend As Boolean
   
   
   If gcbDebug Then Debug.Print bLocalSuspend, gbSuspended, Application.Calculation, "DeleteWorksheetNames1"
   
   bLocalSuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart
   
   If gcbDebug Then Debug.Print bLocalSuspend, gbSuspended, Application.Calculation, "DeleteWorksheetNames2"
   
     
   For Each Nm In ActiveSheet.Names
      Nm.Delete
   Next Nm
   
   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   
   
End Sub

Public Function IsoWeekNumber(InDate As Date) As Integer
'
'This method uses the International Standards Organization (ISO) definition of a week number.
'An ISO week always begins on a Monday, and ISO week 1 begins on the Monday of the first week of the year that contains a Thursday.
'Said differently, ISO week 1 is the first week (beginning on Monday) that has at least four days.
'Note that it is possible that the first few days of a year may fall into week 52 or week 53.
'Although this may seem quite counter intuitive, it follows from the requirements first that all ISO weeks begin on Monday,
'and second, that the first week must contain a Thursday.
'For example, the year 2010 begins on Friday, 1-Jan-2010.
'Since this is later than a Thursday (which is 7-Jan-2010), the week doesn't contains Thursday
'(or, said another way, the week doesn't have at least four days), the ISO week 1 begins on Monday, 4-January-2010.
'The day before the start of the year, 31-December-2009, falls in ISO week 53 of the preceeding year, 2009.
'Rather than deal with the ambiguity of having a day that is in both week 53 and week 0, the 53 carries through until 4-Jan-2010,
'which as noted before is the Monday of the first week that contains a Thursday (or, equivalently, the first week with four or more days).
'The VBA code for calculating an ISO week number is shown below:
    
    Dim D As Long
    
    D = DateSerial(Year(InDate - Weekday(InDate - 1) + 4), 1, 3)
    IsoWeekNumber = Int((InDate - D + Weekday(D) + 5) / 7)
End Function

Public Function InCompatibilityMode() As Boolean
    InCompatibilityMode = ActiveWorkbook.Excel8CompatibilityMode
End Function

Public Function MroundVBA(xNum As Double, xMult As Double) As Double
    MroundVBA = Round(xNum / xMult, 0) * xMult
End Function

Public Function ISFORMULA(cel As Range) As Boolean
    ISFORMULA = cel.HasFormula
End Function

Function IsDateTime(varNum As Variant) As Boolean
    IsDateTime = False
    If IsDate(varNum) = True Then IsDateTime = True
End Function
'Function IsDateTime(varNum As Variant) As Boolean
'    Dim dt As Date
'    IsDateTime = False
'    dt = varNum
'    If IsDate(dt) = True Then IsDateTime = True
'End Function
'Function TestIsDateTime(rng As Range) As Boolean
'    Dim dt As Date
'    TestIsDateTime = False
'    dt = rng.Value
'    If IsDate(dt) = True Then TestIsDateTime = True
'End Function
'

Function ContinuousRows(cel As Range)
    Dim iRow1 As Integer
    Dim iRow2 As Integer

    iRow1 = cel.Row
    iRow2 = cel.End(xlDown).Row

    ContinuousRows = 1 + iRow2 - iRow1
End Function

Function ContinuousColumns(cel As Range)
    Dim iCol1 As Integer
    Dim iCol2 As Integer

    iCol1 = cel.Column
    iCol2 = cel.End(xlToRight).Column

    ContinuousColumns = 1 + iCol2 - iCol1
End Function

Function ContiguousRange(Cel1 As Range) As Range
Dim celLast As Range
    Set cel.last = Cel1.PivotTable.LabelRange.Cells(1, Cel1.PivotTable.DataLabelRange.Cells.Count)
    Set ContiguousRange = Range(Cel1.PivotTable.DataBodyRange.Columns(1), Cel1.Cells(1, 4))
End Function

Function ptDataRowRange(Cel1 As Range) As Range
    Set ptDataRowRange = Cel1.PivotTable.RowRange
End Function
