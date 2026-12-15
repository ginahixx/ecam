Attribute VB_Name = "modrMandVHourtypesSolve"
Sub Brute()
' The average value (e.g. kW) for each hour is used to determine which hours are most similar.
' This sub goes through every possible combination of 4 hourtypes within a daytype.
' A brute force--checking every combination--is used because even an evolutionary solver sometimes found the wrong combination.
' The brute force approach was also faster than the evolutionary solver in most cases.
' The hourtypes are groups of SEQUENTIAL hours, with the exception of the hourtype representing the beginning and end of the day.
' The hourtypes at the beginning and end of the day are combined into a single 'Unoccupied' hourtype.
' There needs to be at least 1 hour in each hourtype for each daytype.
' There does not need to be an 'Unoccupied' hour at BOTH the beginning and end of the day.
' The solution is a simple minimizing of the sum of the squared deviations from the average value in each hourtype.

' In some cases, the solution may result in situations where the hourtype times of day don't represent their name,
' e.g. the hourtype named "Occupied" might represent hours that are more likely Startup or Shutdown.
' This is merely a semantics issue, and does not affect the accuracy of the calculations.

Dim iUnoccAM As Integer
Dim iStartup As Integer
Dim iOcc As Integer
Dim iShutdown As Integer
Dim iUnoccPM As Integer

Dim iTotalHours As Integer

Dim dblDEVSQ As Double
Dim dblDEVSQmin As Double

Dim timestart As Double
Dim timeend As Double
Dim timeelapsed As Double

Application.ScreenUpdating = False
Application.Calculation = xlCalculationAutomatic

'timestart = Now()


With Worksheets("Hourtyping")
    iTotalHours = .Range(.Range("A8"), .Range("A7").End(xlDown)).Cells.Count
    .Range("E7").Value = 1
    .Range("E8").Value = 1
    .Range("E9").Value = 1
    .Range("E10").Value = 1
    
    dblDEVSQmin = 1000 * .Range("J12").Value
        For iUnoccAM = 0 To (iTotalHours - 3)
        .Range("E7") = iUnoccAM
            For iStartup = 1 To Application.WorksheetFunction.Min(6, (iTotalHours - 2) - Application.WorksheetFunction.Max(1, iUnoccAM))
                .Range("E8") = iStartup
                For iOcc = 1 To (iTotalHours - 1) - (Application.WorksheetFunction.Max(1, iUnoccAM) + iStartup)
                    .Range("E9") = iOcc
                    For iShutdown = 1 To Application.WorksheetFunction.Min(6, iTotalHours - (Application.WorksheetFunction.Max(1, iUnoccAM) + iStartup + iOcc))
                        .Range("E10") = iShutdown
                        Worksheets("Hourtyping").Calculate
                        If .Range("J12").Value < (1.0001 * dblDEVSQmin) Then
                            dblDEVSQmin = .Range("J12").Value
                            .Range("E7:E10").Copy
                            .Range("G7:G10").PasteSpecial xlPasteAll
                        End If
                    Next iShutdown
                Next iOcc
            Next iStartup
        Next iUnoccAM
    .Range("G7:G10").Copy
    .Range("E7:E10").PasteSpecial xlPasteAll
End With

'timeend = Now()
'Application.ScreenUpdating = True
'timeelapsed = (timeend - timestart) * 24 * 60
'Debug.Print "minutes", timeelapsed

Call ChartFormatHourtyping

End Sub 'Brute
