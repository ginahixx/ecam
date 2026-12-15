Attribute VB_Name = "modrMandVHourtypeChart"
Sub ChartFormatHourtyping()
Attribute ChartFormatHourtyping.VB_ProcData.VB_Invoke_Func = " \n14"
Dim iSeries As Integer
Dim Pt As Point

If Worksheets("Hourtyping").ChartObjects.Count > 0 Then
    
    With Worksheets("Hourtyping").ChartObjects(1).Chart
        With .FullSeriesCollection(5)
            .Format.Line.ForeColor.RGB = RGB(192, 0, 0)
        End With
        With .FullSeriesCollection(4)
            .Format.Line.ForeColor.RGB = RGB(200, 152, 0)
        End With
        With .FullSeriesCollection(3)
            .Format.Line.ForeColor.RGB = RGB(90, 139, 57)
        End With
        With .FullSeriesCollection(2)
            .Format.Line.ForeColor.RGB = RGB(237, 122, 43)
        End With
            With .FullSeriesCollection(1)
            .Format.Line.ForeColor.RGB = RGB(191, 0, 0)
        End With
        
        For iSeries = 1 To 5
            With .SeriesCollection(iSeries)
                .Format.Line.Weight = 2
                .MarkerStyle = -4142
                If .Points.Count = 1 Then
                    .MarkerStyle = 8
                    Select Case iSeries
                        Case 1
                        .MarkerBackgroundColor = RGB(192, 0, 0)
                        .MarkerForegroundColor = RGB(192, 0, 0)
                        Case 2
                        .MarkerBackgroundColor = RGB(200, 152, 0)
                        .MarkerForegroundColor = RGB(200, 152, 0)
                        Case 3
                        .MarkerBackgroundColor = RGB(90, 139, 57)
                        .MarkerForegroundColor = RGB(90, 139, 57)
                        Case 4
                        .MarkerBackgroundColor = RGB(237, 122, 43)
                        .MarkerForegroundColor = RGB(237, 122, 43)
                        Case 5
                        .MarkerBackgroundColor = RGB(192, 0, 0)
                        .MarkerForegroundColor = RGB(192, 0, 0)
                    End Select
                End If
            End With
        Next iSeries
            
    End With
End If
End Sub
