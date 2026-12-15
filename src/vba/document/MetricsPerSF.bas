Private Sub Worksheet_Change(ByVal Target As Range)
    Dim WS As Worksheet
    Dim Pt As PivotTable

    Set WS = Worksheets("ptMetricsSFDaytypeOccupancy")
    On Error Resume Next
    For Each Pt In WS.PivotTables
        If Target.Offset(0, -1).Value = "MonthYr" Then
            Pt.PageFields(Target.Offset(0, -1).Value).CurrentPage = _
            Application.WorksheetFunction.Text(Target.Value, "mmm yyyy")
        Else
            Pt.PageFields(Target.Offset(0, -1).Value).CurrentPage = Target.Value
        End If
    Next Pt
    On Error GoTo 0
    If Application.Calculation = xlCalculationManual Then Application.Calculate
End Sub
