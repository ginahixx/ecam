VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm2Scheds 
   Caption         =   "  Input Schedule Information"
   ClientHeight    =   7785
   ClientLeft      =   42
   ClientTop       =   329
   ClientWidth     =   11942
   OleObjectBlob   =   "UserForm2Scheds.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserForm2Scheds"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CancelButton_Click()
    gbCancel = True
    Unload Me
End Sub

Private Sub CancelDaysButton_Click()
    gbCancel = True
    Unload Me
End Sub

Private Sub CancelWeeksButton_Click()
    gbCancel = True
    Unload Me
End Sub


Private Sub MultiPage1_Change()
    ComboBox122.RowSource = "ListWeekSchedules"
End Sub

Private Sub UserForm_Activate()
    'gh 10/2/15 changed from 2 to 0 because pages were reordered
    MultiPage1.Value = 0
    boolNextWeekCaller = False
'    lngCalcSetting = Application.Calculation  *** Commented out on 2015-05-13 because this was duplicative of a code line
'                                              *** in Sub CreateSchedules in mod6Schedules, and resulted in
'                                              *** Excel being left in Manual mode after the schedules were created.
    Application.Calculation = xlCalculationManual
End Sub

Private Sub ComboBox11_Change()
    ActiveWorkbook.Names.Add Name:="Box1Index", RefersTo:=ComboBox11.ListIndex
    ActiveWorkbook.Names.Add Name:="Box1MonthDays", RefersTo:="=OFFSET(Lists!$C$2,0,0,INDEX(MonthDaysArray,Box1Index+1,2),1)"
    ActiveWorkbook.Names("Box1Index").Visible = False
    ActiveWorkbook.Names("Box1MonthDays").Visible = False
    ComboBox16.RowSource = "Box1MonthDays"
    On Error Resume Next
    If ComboBox11.Value & " " & ComboBox16.Value = "December 31" Then
        TextBox12.Text = ""
    Else
        TextBox12.Text = Format(DateValue(ComboBox11.Value & " " & ComboBox16.Value) + 1, "mmmm d")
    End If

    ActiveWorkbook.Names.Add Name:="Box2MonthMin", RefersTo:=Month(DateValue(ComboBox11.Value & " " & ComboBox12.Value) + 1)
    ActiveWorkbook.Names.Add Name:="MonthsBox2", RefersTo:="=OFFSET(Lists!$A$2,Box2MonthMin-1,0,13-Box2MonthMin,1)"
    ActiveWorkbook.Names("Box2MonthMin").Visible = False
    ActiveWorkbook.Names("MonthsBox2").Visible = False

    ComboBox12.RowSource = "MonthsBox2"
    On Error GoTo 0
End Sub

Private Sub ComboBox12_Change()
    ActiveWorkbook.Names.Add Name:="Box2Index", RefersTo:=ComboBox12.ListIndex + 12 - ComboBox12.ListCount
    ActiveWorkbook.Names.Add Name:="Box2MonthDays", RefersTo:="=OFFSET(Lists!$C$2,0,0,INDEX(MonthDaysArray,Box2Index+1,2),1)"
    ActiveWorkbook.Names("Box2Index").Visible = False
    ActiveWorkbook.Names("Box2MonthDays").Visible = False
    ComboBox17.RowSource = "Box2MonthDays"

    On Error Resume Next
    If ComboBox12.Value & " " & ComboBox17.Value = "December 31" Then
        TextBox13.Text = ""
    Else
        TextBox13.Text = Format(DateValue(ComboBox12.Value & " " & ComboBox17.Value) + 1, "mmmm d")
    End If

    ActiveWorkbook.Names.Add Name:="Box3MonthMin", RefersTo:=Month(DateValue(ComboBox12.Value & " " & ComboBox17.Value) + 1)
    ActiveWorkbook.Names.Add Name:="MonthsBox3", RefersTo:="=OFFSET(Lists!$A$2,Box3MonthMin-1,0,13-Box3MonthMin,1)"
    ActiveWorkbook.Names("Box3MonthMin").Visible = False
    ActiveWorkbook.Names("MonthsBox3").Visible = False

    ComboBox13.RowSource = "MonthsBox3"
    On Error GoTo 0
End Sub

Private Sub ComboBox13_Change()
    ActiveWorkbook.Names.Add Name:="Box3Index", RefersTo:=ComboBox13.ListIndex + 12 - ComboBox13.ListCount
    ActiveWorkbook.Names.Add Name:="Box3MonthDays", RefersTo:="=OFFSET(Lists!$C$2,0,0,INDEX(MonthDaysArray,Box3Index+1,2),1)"
    ActiveWorkbook.Names("Box3Index").Visible = False
    ActiveWorkbook.Names("Box3MonthDays").Visible = False
    ComboBox18.RowSource = "Box3MonthDays"
    On Error Resume Next

    If ComboBox13.Value & " " & ComboBox18.Value = "December 31" Then
        TextBox14.Text = ""
    Else
        TextBox14.Text = Format(DateValue(ComboBox13.Value & " " & ComboBox18.Value) + 1, "mmmm d")
    End If

    ActiveWorkbook.Names.Add Name:="Box4MonthMin", RefersTo:=Month(DateValue(ComboBox13.Value & " " & ComboBox18.Value) + 1)
    ActiveWorkbook.Names.Add Name:="MonthsBox4", RefersTo:="=OFFSET(Lists!$A$2,Box4MonthMin-1,0,13-Box4MonthMin,1)"
    ActiveWorkbook.Names("Box4MonthMin").Visible = False
    ActiveWorkbook.Names("MonthsBox4").Visible = False
    ComboBox14.RowSource = "MonthsBox4"
    On Error GoTo 0
End Sub

Private Sub ComboBox14_Change()
    ActiveWorkbook.Names.Add Name:="Box4Index", RefersTo:=ComboBox14.ListIndex + 12 - ComboBox14.ListCount
    ActiveWorkbook.Names.Add Name:="Box4MonthDays", RefersTo:="=OFFSET(Lists!$C$2,0,0,INDEX(MonthDaysArray,Box4Index+1,2),1)"
    ActiveWorkbook.Names("Box4Index").Visible = False
    ActiveWorkbook.Names("Box4MonthDays").Visible = False
    ComboBox19.RowSource = "Box4MonthDays"
    On Error Resume Next

    If ComboBox14.Value & " " & ComboBox19.Value = "December 31" Then
        TextBox15.Text = ""
    Else
        TextBox15.Text = Format(DateValue(ComboBox14.Value & " " & ComboBox19.Value) + 1, "mmmm d")
    End If

    TextBox15.Text = Format(DateValue(ComboBox14.Value & " " & ComboBox19.Value) + 1, "mmmm d")
    ActiveWorkbook.Names.Add Name:="Box5MonthMin", RefersTo:=Month(DateValue(ComboBox14.Value & " " & ComboBox19.Value) + 1)
    ActiveWorkbook.Names.Add Name:="MonthsBox5", RefersTo:="=OFFSET(Lists!$A$2,Box5MonthMin-1,0,13-Box5MonthMin,1)"
    ActiveWorkbook.Names("Box5MonthMin").Visible = False
    ActiveWorkbook.Names("MonthsBox5").Visible = False
    ComboBox15.RowSource = "MonthsBox5"
    On Error GoTo 0
End Sub

Private Sub ComboBox15_Change()
    ActiveWorkbook.Names.Add Name:="Box5Index", RefersTo:=ComboBox15.ListIndex + 12 - ComboBox15.ListCount
    ActiveWorkbook.Names.Add Name:="Box5MonthDays", RefersTo:="=OFFSET(Lists!$C$2,0,0,INDEX(MonthDaysArray,Box5Index+1,2),1)"
    ActiveWorkbook.Names(gsHolidayRange).Box5Index = False
    ActiveWorkbook.Names(gsHolidayRange).Box5MonthDays = False
    ComboBox20.RowSource = "Box5MonthDays"
End Sub

Private Sub ComboBox16_Change()
    On Error Resume Next
    If ComboBox11.Value & " " & ComboBox16.Value = "December 31" Then
        TextBox12.Text = ""
    Else
        TextBox12.Text = Format(DateValue(ComboBox11.Value & " " & ComboBox16.Value) + 1, "mmmm d")
    End If

    ActiveWorkbook.Names.Add Name:="Box2MonthMin", RefersTo:=Month(DateValue(ComboBox11.Value & " " & ComboBox16.Value) + 1)
    ActiveWorkbook.Names.Add Name:="MonthsBox2", RefersTo:="=OFFSET(Lists!$A$2,Box2MonthMin-1,0,13-Box2MonthMin,1)"
    ActiveWorkbook.Names("Box2MonthMin").Visible = False
    ActiveWorkbook.Names("MonthsBox2").Visible = False
    ComboBox12.RowSource = "MonthsBox2"
    On Error GoTo 0
End Sub

Private Sub ComboBox17_Change()
    On Error Resume Next
    If ComboBox12.Value & " " & ComboBox17.Value = "December 31" Then
        TextBox13.Text = ""
    Else
        TextBox13.Text = Format(DateValue(ComboBox12.Value & " " & ComboBox17.Value) + 1, "mmmm d")
    End If

    ActiveWorkbook.Names.Add Name:="Box3MonthMin", RefersTo:=Month(DateValue(ComboBox12.Value & " " & ComboBox17.Value) + 1)
    ActiveWorkbook.Names.Add Name:="MonthsBox3", RefersTo:="=OFFSET(Lists!$A$2,Box3MonthMin-1,0,13-Box3MonthMin,1)"
    ActiveWorkbook.Names("Box3MonthMin").Visible = False
    ActiveWorkbook.Names("MonthsBox3").Visible = False
    ComboBox13.RowSource = "MonthsBox3"
    On Error GoTo 0
End Sub

Private Sub ComboBox18_Change()
    On Error Resume Next

    If ComboBox13.Value & " " & ComboBox18.Value = "December 31" Then
        TextBox14.Text = ""
    Else
        TextBox14.Text = Format(DateValue(ComboBox13.Value & " " & ComboBox18.Value) + 1, "mmmm d")
    End If

    ActiveWorkbook.Names.Add Name:="Box4MonthMin", RefersTo:=Month(DateValue(ComboBox13.Value & " " & ComboBox18.Value) + 1)
    ActiveWorkbook.Names.Add Name:="MonthsBox4", RefersTo:="=OFFSET(Lists!$A$2,Box4MonthMin-1,0,13-Box4MonthMin,1)"
    ActiveWorkbook.Names("Box4MonthMin").Visible = False
    ActiveWorkbook.Names("MonthsBox4").Visible = False
    ComboBox14.RowSource = "MonthsBox4"
    On Error GoTo 0
End Sub

Private Sub ComboBox19_Change()
    On Error Resume Next
    If ComboBox14.Value & " " & ComboBox19.Value = "December 31" Then
        TextBox15.Text = ""
    Else
        TextBox15.Text = Format(DateValue(ComboBox14.Value & " " & ComboBox19.Value) + 1, "mmmm d")
    End If

    ActiveWorkbook.Names.Add Name:="Box5MonthMin", RefersTo:=Month(DateValue(ComboBox14.Value & " " & ComboBox19.Value) + 1)
    ActiveWorkbook.Names.Add Name:="MonthsBox5", RefersTo:="=OFFSET(Lists!$A$2,Box5MonthMin-1,0,13-Box5MonthMin,1)"
    ActiveWorkbook.Names("Box5MonthMin").Visible = False
    ActiveWorkbook.Names("MonthsBox5").Visible = False
    ComboBox15.RowSource = "MonthsBox5"
    On Error GoTo 0
End Sub

Private Sub ComboBox20_Change()
'On Error Resume Next
'TextBox16.Text = Format(DateValue(ComboBox23.Value & " " & ComboBox20.Value) + 1, "mmmm d")
    On Error GoTo 0
End Sub

Private Sub DoneDaysButton_Click()
    Dim iBox As Integer

    With Worksheets("Lists")
        For iBox = 1 To 10
            .Range("L1").Offset(iBox, 0).Value = UserForm2Scheds.Controls("TextBox" & iBox).Value
        Next iBox

        For iBox = 1 To 10
            If iBox = 10 Then
                .Range("M1").Offset(iBox, 0).Value = UserForm2Scheds.Controls("ComboBox110").Value
            Else
                .Range("M1").Offset(iBox, 0).Value = UserForm2Scheds.Controls("ComboBox10" & iBox).Value
            End If
        Next iBox

        For iBox = 1 To 10
            If iBox = 10 Then
                .Range("N1").Offset(iBox, 0).Value = UserForm2Scheds.Controls("ComboBox120").Value
            Else
                .Range("N1").Offset(iBox, 0).Value = UserForm2Scheds.Controls("ComboBox11" & iBox).Value
            End If
        Next iBox

        For iBox = 1 To 10
            If iBox = 10 Then
                .Range("AJ1").Offset(iBox, 0).Value = UserForm2Scheds.Controls("StartupComboBox10").Value
            Else
                .Range("AJ1").Offset(iBox, 0).Value = UserForm2Scheds.Controls("StartupComboBox" & iBox).Value
            End If
        Next iBox

        For iBox = 1 To 10
            If iBox = 10 Then
                .Range("AK1").Offset(iBox, 0).Value = UserForm2Scheds.Controls("ShutdownComboBox10").Value
            Else
                .Range("AK1").Offset(iBox, 0).Value = UserForm2Scheds.Controls("ShutdownComboBox" & iBox).Value
            End If
        Next iBox
    End With

    MultiPage1.Value = 1
End Sub

Private Sub NextWeekSchButton_Click()
    Dim iSch As Integer
    Dim iBox As Integer

    iSch = UserForm2Scheds.Controls("ComboBox121").Value
    With Worksheets("Lists")
        boolNextWeekCaller = True
        .Range("P1").Offset(iSch, 0) = UserForm2Scheds.Controls("ComboBox122").Value
        boolNextWeekCaller = False

        For iBox = 1 To 8
            .Range("P1").Offset(iSch, iBox).Value = UserForm2Scheds.Controls("ComboBox" & iBox).Value
        Next iBox
    End With

End Sub

Private Sub DoneWeeksButton_Click()
    Dim iSch As Integer
    Dim iBox As Integer

    iSch = UserForm2Scheds.Controls("ComboBox121").Value
    With Worksheets("Lists")
        boolNextWeekCaller = True
        .Range("P1").Offset(iSch, 0) = UserForm2Scheds.Controls("ComboBox122").Value
        boolNextWeekCaller = False

        For iBox = 1 To 8
            .Range("P1").Offset(iSch, iBox).Value = UserForm2Scheds.Controls("ComboBox" & iBox).Value
        Next iBox
    End With
    'gh changed 10/2/15 to 2 (from 0) because renumbered tabs
    MultiPage1.Value = 2
End Sub

Private Sub ComboBox122_Change()
    Dim iBox As Integer
    Dim iDay As Integer
    Dim rngScheds As Range
    Dim cel As Range

    On Error Resume Next

    If boolNextWeekCaller = True Then Exit Sub

    Set rngScheds = Worksheets("Lists").Range(Worksheets("Lists").Range("P2"), Worksheets("Lists").Range("P1").End(xlDown))

    iBox = 0
    For Each cel In rngScheds
        iBox = iBox + 1
        If cel.Value = UserForm2Scheds.ComboBox122.Value Then
            UserForm2Scheds.ComboBox121.Value = iBox

            For iDay = 1 To 8
                UserForm2Scheds.Controls("ComboBox" & iDay).Value = Worksheets("Lists").Range("P1").Offset(iBox, iDay).Value
            Next iDay
        End If
    Next cel

    On Error GoTo 0
End Sub

Private Sub OKButton1_Click()
    Dim iBox As Integer
    On Error Resume Next
    With Worksheets("Lists")
        .Range("AA2:AC6").ClearContents

        For iBox = 1 To 5
            .Range("AA1").Offset(iBox, 0).Value = UserForm2Scheds.Controls("TextBox1" & iBox).Value
            .Range("AA1").Offset(iBox, 1).Value = _
            DateValue(UserForm2Scheds.Controls("ComboBox" & 10 + iBox).Value & " " & UserForm2Scheds.Controls("ComboBox" & (10 + iBox + 5)).Value)
            .Range("AA1").Offset(iBox, 2).Value = UserForm2Scheds.Controls("ComboBox" & (10 + iBox + 10)).Value
        Next iBox

    End With
    On Error GoTo 0

    UserForm2Scheds.Hide
    Application.Calculation = lngCalcSetting
End Sub

Private Sub UserForm_Deactivate()
    Application.Calculation = lngCalcSetting
End Sub

Private Sub UserForm_Terminate()
    Application.Calculation = lngCalcSetting
End Sub
'Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
'    If CloseMode = vbFormControlMenu Then
''   Changed this to not set iSkipSchedCalcs so that schedules could be changed.   12-11-2008
''        iSkipSchedCalcs = 1
'        iSkipSchedCalcs = 0
'    Else
'        iSkipSchedCalcs = 0
'    End If
'End Sub
