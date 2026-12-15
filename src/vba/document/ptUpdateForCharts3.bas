
Private Sub Worksheet_PivotTableUpdate(ByVal Target As PivotTable)
    Dim dblMin As Double
    Dim dblMax As Double
    Dim dblTimePeriodDays As Double
    Dim myChartobj As ChartObject
    Dim iptName As Integer

    On Error GoTo ErrorHandler
    
    iptName = 1

    For Each myChartobj In ActiveSheet.ChartObjects
        With myChartobj.Chart.Axes(xlCategory)
            Application.ScreenUpdating = False
            dblMin = Application.WorksheetFunction.Min(Range("pt" & iptName & "Field0Category"))
            dblMax = Application.WorksheetFunction.Max(Range("pt" & iptName & "Field0Category"))
            .MinimumScale = dblMin
            .MaximumScale = dblMax
            dblTimePeriodDays = dblMax - dblMin

            .TickLabels.NumberFormat = "[$-409]ddd, m/d/yyyy"
            .MajorUnitIsAuto = True
            If dblTimePeriodDays < 370 Then
                .MajorUnit = 30.42
            End If
            If dblTimePeriodDays < 183 Then
                .MajorUnit = 14
            End If
            If dblTimePeriodDays < 61.01 Then
                .MajorUnit = 7
            End If
            If dblTimePeriodDays < 21.01 Then
                .MajorUnit = 3
            End If
            If dblTimePeriodDays < 14.01 Then
                .MajorUnit = 1
            End If
            If dblTimePeriodDays < 4.01 Then
                .TickLabels.NumberFormat = "[$-409]ddd, m/d/yy h:mm AM/PM;@"
                .MajorUnit = 0.5
            End If
            If dblTimePeriodDays < 2.51 Then
                .MajorUnit = 0.25
            End If
            If dblTimePeriodDays < 1.01 Then
                .MajorUnit = 0.08333333333
            End If
            If dblTimePeriodDays < 0.1 Then
                .MajorUnit = 3.4722222222222E-03
            End If
            If dblTimePeriodDays < 0.04 Then
                .MajorUnitIsAuto = True
            End If

        End With
    Next myChartobj
    On Error GoTo 0
    Application.ScreenUpdating = True
    Exit Sub
    
ErrorHandler:
    Application.ScreenUpdating = True
End Sub
