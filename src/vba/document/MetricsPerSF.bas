Private Sub Worksheet_Change(ByVal Target As Range)
    Dim WS As Worksheet
    Dim pt As PivotTable

    Set WS = Worksheets("ptMetricsSFDaytypeOccupancy")
    On Error Resume Next
    For Each pt In WS.PivotTables
        If Target.Offset(0, -1).Value = "MonthYr" Then
            pt.PageFields(Target.Offset(0, -1).Value).CurrentPage = _
            Application.WorksheetFunction.Text(Target.Value, "mmm yyyy")
        Else
            pt.PageFields(Target.Offset(0, -1).Value).CurrentPage = Target.Value
        End If
    Next pt
    On Error GoTo 0
    If Application.Calculation = xlCalculationManual Then Application.Calculate
End Sub
