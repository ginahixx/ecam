Attribute VB_Name = "modrMandV0Daytyping"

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

Dim strDaytypingWS As String
Dim strDaytypeFieldName As String
'Dim strAutomate As Variant

Sub DaytypingManual()
   'Existing capability prior to version 6.
   Call DaytypingControl("Manual")
End Sub

Sub DaytypingSemiAuto(Optional strAutomate As String = "Manual")
   'User selects measure, or measure is known from input file, to use to create LPbyDOW, then daytyping is automatic.
   'Existing capability to use LPbyDOW to change daytypes can still be used
   Call CreateLPbyDayOfWeek(strAutomate)
   
'   On Error Resume Next
'   ActiveSheet.PivotTables("ptECAM1").PivotFields("DateRng").CurrentPage = "(All)"
'   With ActiveSheet.PivotTables("ptECAM1").PivotFields("DateRng")
'      .PivotItems("After Post Period").Visible = False
'      .PivotItems("During Changes").Visible = False
'      .PivotItems("Pre-Baseline").Visible = False
'   End With
'   ActiveSheet.PivotTables("ptECAM1").PivotFields("DateRng").EnableMultiplePageItems = True
'   On Error GoTo 0

   Call DaytypeAutomated
   Call IncorporateNewData
End Sub

Sub DaytypingAuto()
   'Daytypes are either read from a file, or,
   'if daytypes in file are blank, daytypes will be created automatically.
   'For use only with full automation, reading data from a file so that
   'the dependent variable is known.
   
   Const csProc As String = "DaytypingAuto"
   strAutomate = "Automate"

   Dim wbDataSource As Workbook
   Dim rngHeaders As Range
   Dim strFind As String
   Dim celFound As Range
   
   Set wbDataSource = Workbooks(strSourceDataFileName)
   'If available in file, then
      'Call DaytypesAutoReading
   'Else
      'Provide Energy Point Header
      'Call DaytypingSemiAuto
   'End IF
   If Len(wbDataSource.Worksheets("ECAMautomationInputs").Range("L2")) + Len(wbDataSource.Worksheets("ECAMautomationInputs").Range("L3")) > 3 Then
      Call DaytypesAutoReading
   Else
      Set rngHeaders = Evaluate(ActiveWorkbook.Names("rngOrigHeaders").RefersTo)
      strFind = Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("F1").Value
      Set celFound = rngHeaders.Find(strFind, LookIn:=xlValues)
      If Not celFound Is Nothing Then
         Set rngData = celFound
         Call DaytypingSemiAuto("Automate")
      Else
         MsgBox "No dependent variable to chart in Sub" & csProc, vbOKOnly, "Missing Data"
      End If
   End If
End Sub 'DaytypingAuto

Sub DaytypingControl(Optional strAutomate As Variant = "Manual")
   'Called from UI
   'Called from
   'Calls CreateLPbyDayOfWeek
   'Calls CheckBoxesCreation_a
   Call CreateLPbyDayOfWeek(strAutomate) 'gh change to function so can track errors and not continue
   'gh added october 2015 to handle cancel
   If gbIsECAM And Not gbCancel Then
      Call CheckBoxesCreation_a
   End If
End Sub

Sub CheckBoxesCreation_a()
   'Called from UI
   'Called from DaytypingControl
   'Calls RemoveBoxesAndButtons
   'Calls AddUpdateButton
   
   '   This sub creates 8 checkboxes, one for each day of the week plus one for holidays, from which to select which days are similar.
   Dim ckBox As CheckBox
   Dim iCkBox As Integer
   Dim cel As Range
   Dim strCaption As String
   Dim iDay As Integer
   Dim boolPThasWeekdayField As Boolean
   Dim rwField As PivotField
   Dim clField As PivotField
   Dim strMsg As String
   Dim strTitle As String
    
   boolPThasWeekdayField = False
   If ActiveSheet.PivotTables.Count > 0 Then
      With ActiveSheet.PivotTables(1)
         For Each rwField In .RowFields
            If rwField.Name = "Weekday" Then boolPThasWeekdayField = True
         Next rwField
         For Each clField In .ColumnFields
            If clField.Name = "Weekday" Then boolPThasWeekdayField = True
         Next clField
      End With
   End If
    
   If boolPThasWeekdayField = False Then
      strMsg = "This Feature requires that the PivotTable on the active sheet " & vbCrLf
      strMsg = strMsg & "have Weekday as a Row or Column Field. Use Load Profile By Day of Week " & vbCrLf
      strMsg = strMsg & "or another PivotTable that includes Weekday as a row or column field." & vbCrLf & vbCrLf
      strMsg = strMsg & "This Subroutine will now end."
      MsgBox strMsg, vbOKOnly, "Improper Worksheet for this Feature"
      Exit Sub '*** NOTE Subroutine Exit Here ***
   Else
    
      Application.ScreenUpdating = False
        
      strDaytypingWS = "LP_DOW"
      strDaytypeFieldName = "Daytypes2"
        
      On Error Resume Next
      Application.EnableEvents = False
        
      ActiveSheet.PivotTables(1).PivotFields("Weekday").ParentField.Orientation = xlColumnField
      ActiveSheet.PivotTables(1).PivotFields("Weekday").ParentField.LabelRange.Ungroup
        
      On Error GoTo 0
      Application.EnableEvents = True
        
      Call RemoveBoxesAndButtons
    
      With ActiveSheet
         Range("C1:I1").EntireColumn.ColumnWidth = 12
         iCkBox = 0
         For Each cel In ActiveSheet.Range("B3:B10")
            iCkBox = iCkBox + 1
            With cel
               Set ckBox = .Parent.CheckBoxes.Add(Top:=.Top, Width:=65, Left:=.Left, Height:=.Height)
               ckBox.Name = "CheckBox " & Format(iCkBox, "00")
               iDay = iCkBox
               strCaption = Choose(iDay, "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday", "Holiday")
               ckBox.Caption = strCaption
            End With
         Next cel
            
         Call AddUpdateButton
         '           Call AddResetButton
      End With
        
      Application.ScreenUpdating = True
      Set cel = Nothing
      Set rwField = Nothing
      Set clField = Nothing
   End If
End Sub

Sub CheckBoxesCreation2()
   '   This sub creates more checkboxes, one for each day of the week that was not checked in earlier day-of-week checkboxes
   '   This will make the daytypes hierarchical: if a day-of-week was previously included in a daytype, it will not be available for selection to another daytype.
   On Error GoTo ErrorHandler
   Const csProc As String = "CheckBoxesCreation2"

   Dim ckBox As CheckBox
   Dim iCkBox As Integer
   Dim strCaption As String
   Dim iDay As Integer
   Dim iDayGroup As Integer
   Dim numCkBoxes As Integer
   Dim nDaysChecked As Integer
   Dim iCkBox2 As Integer
    
   Dim rngGroup As Range
   Dim strGroup As String
   Dim rngGrouped As Range
   Dim rngWeekdays As Range
   Dim strFind As String
    
   Dim WS As Worksheet
    
   Dim blocalsuspend As Boolean
   blocalsuspend = Not gbSuspended
    
   If Not gbSuspended Then Call SuspendStart
    
   'Application.ScreenUpdating = False 'gh 7-14-16
    
   Set rngGroup = Nothing
    
   Set WS = ActiveSheet
   With WS
      '**line below causes problem if there are no Sundays in the dataset
      On Error Resume Next    'lame solution
      .PivotTables("ptECAM1").PivotFields("Weekday").PivotItems("Sunday").Position = 7
      On Error GoTo ErrorHandler
        
      If nDaysDaytyped < 8 Then
         numCkBoxes = ActiveSheet.CheckBoxes.Count
         iDayGroup = MroundVBA((1 * Right(.CheckBoxes(numCkBoxes).Name, 2)) + 3, 8) / 8
         nDaysChecked = 0
         On Error Resume Next
         For iCkBox = iDayGroup * 8 - 7 To iDayGroup * 8
            For Each ckBox In ActiveSheet.CheckBoxes
               iCkBox2 = 1 * Right(ckBox.Name, 2)
               If iCkBox = iCkBox2 And .CheckBoxes("CheckBox " & Format(iCkBox2, "00")).Value = 1 Then
                  If rngGroup Is Nothing Then
                     strGroup = Left(ckBox.Caption, 2)
                     Set rngGroup = ActiveSheet.PivotTables("ptECAM1").PivotFields("Weekday").PivotItems(ckBox.Caption).LabelRange
                  Else
                     strGroup = strGroup & Left(ckBox.Caption, 2)
                     Set rngGroup = Union(rngGroup, ActiveSheet.PivotTables("ptECAM1").PivotFields("Weekday").PivotItems(ckBox.Caption).LabelRange)
                  End If
                  nDaysChecked = nDaysChecked + 1
               End If
            Next ckBox
         Next iCkBox
            
         If rngGroup.Cells.Count > 1 Then
            Application.EnableEvents = False
            ' Name group.  Group location is dependent upon whether this is the first group created, or a later group.
            ' But if grouped PivotField is not shown, then doesn't matter, so compensation for group location was
            ' commented out when grouped PivotField was removed from ColumnField area.
            ' If .PivotTables("ptECAM1").PivotFields("Weekday").ChildItems.Count = 0 Then
            '''''''''''''''                    Set rngGrouped = rngGroup.Cells(1, 1)
            ' Else
            '   Set rngGrouped = rngGroup.Cells(1, 1).Offset(-1, 0)
            ' End If
            strFind = rngGroup.Cells(1, 1).Value
            rngGroup.Group '************************************************************************
            Set rngWeekdays = .PivotTables("ptECAM1").PivotFields("Weekday").DataRange
            Set rngGrouped = rngWeekdays.Find(strFind)
            rngGrouped.Offset(-1, 0).Value = strGroup
            Application.EnableEvents = True
         End If
            
         If nDaysChecked = 0 Then
            strMsg = "You must have at least 1 day checked to update."
            MsgBox strMsg, , "Please make a selection."
            GoTo ProcExit
         End If
            
         iDayGroup = 1 + MroundVBA((1 * Right(.CheckBoxes(numCkBoxes).Name, 2)) + 3, 8) / 8
         For iCkBox = iDayGroup * 8 - 7 To iDayGroup * 8
            With .CheckBoxes("CheckBox " & Format(iCkBox - 8, "00"))
               For Each ckBox In ActiveSheet.CheckBoxes
                  iCkBox2 = 1 * Right(ckBox.Name, 2)
                  If iCkBox - 8 = iCkBox2 Then
                     If ActiveSheet.CheckBoxes("CheckBox " & Format(iCkBox - 8, "00")).Value <> 1 Then
                        Set ckBox = ActiveSheet.CheckBoxes.Add(Top:=.Top, Width:=65, Left:=.Left + 67, Height:=.Height)
                        ckBox.Name = "CheckBox " & Format(iCkBox, "00")
                        iDay = iCkBox - 8 * (iDayGroup - 1)
                        strCaption = Choose(iDay, "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday", "Holiday")
                        ckBox.Caption = strCaption
                     End If
                  End If
               Next ckBox
            End With
         Next iCkBox
            
         If nDaysDaytyped < 8 Then .Buttons("Update").Left = Range("B15").Left + 67 * (iDayGroup - 1)
      End If
    
      If nDaysDaytyped = 8 Then
         numCkBoxes = ActiveSheet.CheckBoxes.Count
         iDayGroup = MroundVBA((1 * Right(.CheckBoxes(numCkBoxes).Name, 2)) + 3, 8) / 8
         For iCkBox = iDayGroup * 8 - 7 To iDayGroup * 8
            For Each ckBox In ActiveSheet.CheckBoxes
               iCkBox2 = 1 * Right(ckBox.Name, 2)
               If iCkBox = iCkBox2 And .CheckBoxes("CheckBox " & Format(iCkBox2, "00")).Value = 1 Then
                  If rngGroup Is Nothing Then
                     strGroup = Left(ckBox.Caption, 2)
                     Set rngGroup = ActiveSheet.PivotTables("ptECAM1").PivotFields("Weekday").PivotItems(ckBox.Caption).LabelRange
                  Else
                     strGroup = strGroup & Left(ckBox.Caption, 2)
                     Set rngGroup = Union(rngGroup, ActiveSheet.PivotTables("ptECAM1").PivotFields("Weekday").PivotItems(ckBox.Caption).LabelRange)
                  End If
               End If
            Next ckBox
         Next iCkBox
         If rngGroup.Cells.Count > 1 Then
            Application.EnableEvents = False
            ' Name group.  Group location is dependent upon whether this is the first group created, or a later group.
            ' But if grouped PivotField is not shown, then doesn't matter, so compensation for group location was
            ' commented out when grouped PivotField was removed from ColumnField area.
            ' If .PivotTables("ptECAM1").PivotFields("Weekday").ChildItems.Count = 0 Then
            '                    Set rngGrouped = rngGroup.Cells(1, 1)
            ' Else
            '   Set rngGrouped = rngGroup.Cells(1, 1).Offset(-1, 0)
            ' End If
            strFind = rngGroup.Cells(1, 1).Value
            rngGroup.Group '************************************************************************
            Set rngWeekdays = .PivotTables("ptECAM1").PivotFields("Weekday").DataRange
            Set rngGrouped = rngWeekdays.Find(strFind)
            rngGrouped.Offset(-1, 0).Value = strGroup
            Application.EnableEvents = True
         End If
            
         ActiveSheet.Buttons("Update").Delete
         Call GroupedPivotItemsName
      End If
        
      Call ListDaytypes
      WS.Activate
        
      If nDaysDaytyped = 8 Then
         If SheetExists("Daytypes") Then
            With Worksheets("Data")
               .Range(.Range("C7").Offset(0, 10), .Range("C6").End(xlDown).Offset(0, 10)).FormulaR1C1 = "=INDEX(Daytypes!R1C2:R8C2,MATCH(RC[-1],Daytypes!R1C1:R8C1,0))"
               .Range(.Range("C7").Offset(0, 10), .Range("C6").End(xlDown).Offset(0, 10)).Formula = .Range(.Range("C7").Offset(0, 10), .Range("C6").End(xlDown).Offset(0, 10)).Value
            End With
         End If
            
         '2-25-2018 Ungroup Daytypes to remove new Daytype2 field.  It is not needed since new Daytypes were copied to Worksheets("Data")
         '2-25-2018 Note that another approach could be used to create custom Daytypes rather than grouping the original PivotField.
         'This was not done for reasons of implementation time. Eliminating Daytype2 is still a simplifying improvement.
         '   ActiveSheet.PivotTables("PivotTable1").PivotFields("Daytype2").DataRange.Ungroup
         If boolPvtFldExists("Daytypes2") = True Then
            Worksheets("pt1").PivotTables("ptECAM1").PivotFields("Daytypes2").Orientation = xlRowField
            Worksheets("pt1").PivotTables("ptECAM1").PivotFields("Daytypes2").DataRange.Ungroup
            Worksheets("pt1").PivotTables("ptECAM1").PivotFields("Weekday").Orientation = xlHidden
         End If
         Call IncorporateNewData
      End If
   End With
   
   
ProcExit:
   On Error Resume Next
   Worksheets("LP_DOW").PivotTables(1).PivotFields("Weekday").ParentField.Orientation = xlHidden
   'On Error GoTo 0    'gh 7-14-16
   'Application.ScreenUpdating = True  'gh 7-14-16
   Set rngGroup = Nothing
   Set rngGrouped = Nothing
   Set rngWeekdays = Nothing
   If gbSuspended And blocalsuspend Then Call SuspendEnd(csProc)
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   If gcbDebug Then Debug.Print "Error in " & csProc & ". " & err.Number & ":" & err.Description
   '    If Err.Number = 5 Then
   '        Call ShowError("There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected", 0)
   '        'MsgBox "There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected"
   '    Else
   Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0, "")
   'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
   '    End If
   Resume ProcExit
   Resume
    

End Sub 'CheckBoxesCreation2

Sub GroupAllDaytypes()
   Dim strPivotField As String
   Dim pItem As PivotItem
   Dim strWkShtName As String

'   If SheetExists("pt1") = False Then
'      Call SetupFirstPT
'   End If

   strCurrentSheet = ActiveSheet.Name
   Worksheets("Data").Activate
   '    Application.ScreenUpdating = True

   strWkShtName = "LP_DOW"
    
   On Error Resume Next
   Worksheets(strWkShtName).Visible = True
   Worksheets(strWkShtName).Activate
   Application.DisplayAlerts = False  'gh 11/19/15
   Worksheets(strWkShtName).Delete
   Application.DisplayAlerts = True   'gh 11/19/15
   Worksheets.Add After:=Sheets("Data")
   ActiveSheet.Name = strWkShtName
   On Error GoTo 0
        
   ActiveWorkbook.Worksheets("pt1").PivotTables(1).PivotCache. _
      CreatePivotTable TableDestination:=Worksheets(strWkShtName).Range("B26"), _
      TableName:="ptECAM1" ', DefaultVersion:=xlPivotTableVersion10

   With ActiveSheet.PivotTables("ptECAM1")
      .ColumnGrand = False
      .HasAutoFormat = False
      .RowGrand = False
      On Error Resume Next
      .RowAxisLayout xlTabularRow
      On Error GoTo 0
      .PivotFields("WeekDay").Orientation = xlColumnField
      .PivotFields("Weekday").DataRange.Group
      .PivotFields("Weekday2").PivotItems("Group1").Caption = "MoTuWeThFrSaSuHo"
      .PivotFields("Weekday").Orientation = xlHidden
   End With
    
   Call GroupedPivotItemsName
    
   '***New on 2018-03-15
   Call ListDaytypes
   '      WS.Activate
        
   If SheetExists("Daytypes") Then
      With Worksheets("Data")
         .Range(.Range("C7").Offset(0, 10), .Range("C6").End(xlDown).Offset(0, 10)).FormulaR1C1 = "=INDEX(Daytypes!R1C2:R8C2,MATCH(RC[-1],Daytypes!R1C1:R8C1,0))"
         .Range(.Range("C7").Offset(0, 10), .Range("C6").End(xlDown).Offset(0, 10)).Formula = .Range(.Range("C7").Offset(0, 10), .Range("C6").End(xlDown).Offset(0, 10)).Value
      End With
   End If
            
   '2-25-2018 Ungroup Daytypes to remove new Daytype2 field.  It is not needed since new Daytypes were copied to Worksheets("Data")
   '2-25-2018 Note that another approach could be used to create custom Daytypes rather than grouping the original PivotField.
   'This was not done for reasons of implementation time. Eliminating Daytype2 is still a simplifying improvement.
   '   ActiveSheet.PivotTables("PivotTable1").PivotFields("Daytype2").DataRange.Ungroup
   If boolPvtFldExists("Daytypes2") = True Then
      Worksheets("pt1").PivotTables("ptECAM1").PivotFields("Daytypes2").Orientation = xlRowField
      Worksheets("pt1").PivotTables("ptECAM1").PivotFields("Daytypes2").DataRange.Ungroup
      Worksheets("pt1").PivotTables("ptECAM1").PivotFields("Weekday").Orientation = xlHidden
   End If
   Call IncorporateNewData
   '***End New on 2018-03-15
   
    
   strMV_DaytypeOrOccupancy = "Dtype"
   ActiveWorkbook.Names.Add "mvDaytypeOrOccupancy", RefersToR1C1:=strMV_DaytypeOrOccupancy
   strMV_TimeBasis = "Date"
    
   Worksheets("LP_DOW").Visible = xlVeryHidden

   Columns("B:B").EntireColumn.ColumnWidth = 21
   Columns("C:C").EntireColumn.ColumnWidth = 11
End Sub 'GroupAllDaytypes

Sub GroupAllDaytypesNew()
   With Worksheets("Data")
      .Range(.Range("C7").Offset(0, 10), .Range("C6").End(xlDown).Offset(0, 10)).FormulaR1C1 = "MoTuWeThFrSaSuHo"
      .Range(.Range("C7").Offset(0, 10), .Range("C6").End(xlDown).Offset(0, 10)).Formula = .Range(.Range("C7").Offset(0, 10), .Range("C6").End(xlDown).Offset(0, 10)).Value
   End With
   Call IncorporateNewData
End Sub
Sub TestListDaytypes()
    'gh commented out because it doesn't compile
    'Call ListDaytypes("NrmlzBillingData")
End Sub

Sub ListDaytypes()
   '  This Sub creates Worksheet("Daytypes") and lists the custom Daytypes on that worksheet.
   Dim pvtItem As PivotItem
   Dim pvtTable As PivotTable
   Dim WS As Worksheet
   Dim strDayName As String    'gh added type
   Dim bDisplayAlerts As Boolean
    
   bDisplayAlerts = Application.DisplayAlerts
   'Application.ScreenUpdating = False 'gh 11/19/15
    
   On Error Resume Next
   Application.DisplayAlerts = False  'gh 11/19/15
   Worksheets("Daytypes").Visible = True
   Worksheets("Daytypes").Delete
   Application.DisplayAlerts = bDisplayAlerts   'gh 11/19/15
   On Error GoTo 0
    
   ''' Added 12/10/2015 because this wasn't working for interval data with an existing workbook?
   If NameExists("strNrmlzBillingData") Then
      strNrmlzBillingData = Evaluate(ActiveWorkbook.Names("strNrmlzBillingData").Value)
   Else
      strNrmlzBillingData = "No"
   End If
   ''' End of added 12/10/2015 because this wasn't working for interval data with an existing workbook?
    
   Worksheets.Add After:=ActiveSheet  'Sheets("LP_DOW")
   ActiveSheet.Name = "Daytypes"
   Set WS = ActiveSheet
   Range("A1:Z50").Clear
   Set pvtTable = Worksheets("LP_DOW").PivotTables("ptECAM1")
    
   rw = 0
   cl = 1
    
   If strNrmlzBillingData = "No" Then
      Set pfield = pvtTable.PivotFields("Weekday")
      For Each pvtItem In pfield.PivotItems
         rw = rw + 1
         WS.Cells(rw, cl).Value = pvtItem.Name
         WS.Cells(rw, cl + 1).Value = strParentDaytype(pvtItem)
      Next pvtItem
        
      ' Add list of Daytypes for use as RowSource in UserFormSelectDaytype
      rw = 0
      cl = 3
      '***** triggers error is each day is it's own daytype
      On Error Resume Next
      Set pfield = pvtTable.PivotFields("Weekday").ParentField
      On Error GoTo 0
      If pfield Is Nothing Then Set pfield = pvtTable.PivotFields("Weekday")
      For Each pvtItem In pfield.PivotItems
         rw = rw + 1
         WS.Cells(rw, cl).Value = pvtItem.Name
      Next pvtItem
   Else
      ' Added on 7/5/2013 to make sure all daytypes are included, even with monthly data (or very short-term data)
      ' to make sure they are available for Lookups with TMY3 data.
        
      ''''' *****  Issue is that all days of the week will be in TMY3 data, but may not be in actual data.
      ''''' *****  This makes the Daytypes available for LOOKUPS when using TMY3, but only for Monthly Billing Data.
      For rw = 1 To 8
         Select Case rw
            Case 1
               strDayName = "Monday"
            Case 2
               strDayName = "Tuesday"
            Case 3
               strDayName = "Wednesday"
            Case 4
               strDayName = "Thursday"
            Case 5
               strDayName = "Friday"
            Case 6
               strDayName = "Saturday"
            Case 7
               strDayName = "Sunday"
            Case 8
               strDayName = "Holiday"
         End Select
         WS.Cells(rw, cl).Value = strDayName
         WS.Cells(rw, cl + 1).Value = "MoTuWeThFrSaSuHo"
      Next rw
      WS.Cells(1, 3).Value = "MoTuWeThFrSaSuHo"
   End If 'strNrmlzBillingData = "No"
    
       Worksheets("Daytypes").Visible = xlVeryHidden
    
   Set pfield = Nothing
   Set pvtTable = Nothing
   Set pvtItem = Nothing
   Set WS = Nothing
   Application.ScreenUpdating = bDisplayAlerts 'gh 11/19/15
End Sub

Sub TestDaytypesAllNew()
    With Worksheets("Data")
        .Range(.Range("C7").Offset(0, 10), .Range("C6").End(xlDown).Offset(0, 10)).FormulaR1C1 = "=INDEX(Daytypes!R1C2:R8C2,MATCH(RC[-1],Daytypes!R1C1:R8C1,0))"
        .Range(.Range("C7").Offset(0, 10), .Range("C6").End(xlDown).Offset(0, 10)).Formula = .Range(.Range("C7").Offset(0, 10), .Range("C6").End(xlDown).Offset(0, 10)).Value
    End With

End Sub

Sub TestAgain()
    Dim pvtItem As PivotItem
    Dim pvtTable As PivotTable
    Dim WS As Worksheet
    Dim pfield As Object
    
    Set WS = ActiveSheet
    Set pvtTable = Worksheets("LP_DOW").PivotTables("ptECAM1")
    
    ' Add list of Daytypes2 or Daytype for use as RowSource in UserFormSelectDaytype
    rw = 0
    cl = 3
    Set pfield = pvtTable.PivotFields("Weekday").ParentField
    If pfield Is Nothing Then Set pfield = pvtTable.PivotFields("Daytype")
    For Each pvtItem In pfield.PivotItems
        rw = rw + 1
        WS.Cells(rw, cl).Value = pvtItem.Name
    Next pvtItem
    
    Set pfield = Nothing
    Set pvtTable = Nothing
    Set pvtItem = Nothing
    Set WS = Nothing
End Sub

Public Function strParentDaytype(pvtItem As PivotItem) As String
    Dim objParentDaytype As Object
'    With ActiveSheet.PivotTables(1).PivotFields("Weekday").PivotItems(strPvtItemName)
    With pvtItem
        On Error Resume Next
        Set objParentDaytype = .ParentItem
        If objParentDaytype Is Nothing Then
            strParentDaytype = pvtItem.Name
        Else
            strParentDaytype = .ParentItem.Name
        End If
        On Error GoTo 0
    End With
    Set objParentDaytype = Nothing
    Set pvtItem = Nothing
End Function

Sub testPivMax()
Dim strTest As String
strTest = strPvtItemWithMaxRecords("Daytype")
End Sub

Function strPvtItemWithMaxRecords(strPvtField As String) As String
    Dim iMaxCount As Integer
    Dim pvtItem As PivotItem
    Dim strPvtItem As String
    iMaxCount = 0
'    For Each pivItem In Worksheets("pt1").PivotTables("ptECAM1").PivotFields("Daytype").PivotItems
    For Each pvtItem In Worksheets("pt1").PivotTables("ptECAM1").PivotFields(strPvtField).PivotItems
        If pvtItem.RecordCount > iMaxCount Then
            iMaxCount = pvtItem.RecordCount
            strPvtItem = pvtItem.Name
        End If
    Next pvtItem
    strPvtItemWithMaxRecords = strPvtItem
    Set pvtItem = Nothing
End Function

Sub AddUpdateButton()
    Dim UpdateButton As Button
    
    With ActiveSheet
        Set UpdateButton = .Buttons.Add(Range("B11").Left, Range("B11").Top, 45.75, 14.25)
        UpdateButton.OnAction = "CheckBoxesCreation2"
        UpdateButton.Characters.Text = "Update"
        UpdateButton.Name = "Update"
    End With
End Sub

Sub AddResetButton()
    Dim ResetButton As Button
    
    With ActiveSheet
        Set ResetButton = .Buttons.Add(Range("B13").Left, Range("B13").Top, 45.75, 45)
        ResetButton.OnAction = "CheckBoxesCreation_a"
        ResetButton.Characters.Text = "Reset Daytype Creation"
        ResetButton.Name = "Reset"
    End With
End Sub

Sub RemoveBoxesAndButtons()
    With ActiveSheet
        .CheckBoxes.Delete
        .Buttons.Delete
    End With
End Sub

Function nDaysDaytyped() As Integer
    Dim ckBox As CheckBox
    Dim iCount As Integer
    
    nDaysDaytyped = 0
    For Each ckBox In ActiveSheet.CheckBoxes
      If ckBox.Value = 1 Then nDaysDaytyped = nDaysDaytyped + 1
    Next ckBox
    
    Set ckBox = Nothing
End Function

Sub GroupedPivotItemsName()
    Dim pt As PivotTable
    Dim WS As Worksheet
    Dim ptFieldDaytype As PivotField
    Dim iPTitem As Integer
    Dim numPtItems As Integer
    
'    Application.ScreenUpdating = False
    On Error Resume Next
    
    strDaytypeFieldName = "Daytypes2"
    strDaytypingWS = "LP_DOW"
    
    Set ptFieldDaytype = Worksheets(strDaytypingWS).PivotTables(1).PivotFields("Weekday").ParentField
    ptFieldDaytype.Name = strDaytypeFieldName
    
    For Each WS In ActiveWorkbook.Worksheets
        If WS.Name <> strDaytypingWS Then
            For Each pt In WS.PivotTables
               pt.ManualUpdate = True
                pt.PivotFields(ptFieldDaytype.SourceName).Name = ptFieldDaytype.Name
                numPtItems = ptFieldDaytype.PivotItems.Count
                For iPTitem = 1 To numPtItems
                    pt.PivotFields(ptFieldDaytype.Name).PivotItems(ptFieldDaytype.PivotItems(iPTitem).SourceName).Name = ptFieldDaytype.PivotItems(iPTitem).Name
                Next iPTitem
                pt.ManualUpdate = False
            Next pt
        End If
    Next WS
        
    On Error GoTo 0
    Set WS = Nothing
    Set pt = Nothing
    Set ptFieldDaytype = Nothing
    
'    Application.ScreenUpdating = True
End Sub 'GroupedPivotItemsName
