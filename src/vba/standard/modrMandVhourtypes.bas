Attribute VB_Name = "modrMandVhourtypes"

Sub HourtypingMain()
' This sub finds neutral temp ranges (close to 55 degF) that have sufficient hours
' to get a good load profile to analyze for hourtyping.
' This will minimize, for most commercial and residential buildings, the impact of temperature on determination of similar hours.
' After getting the needed temp ranges for each daytype,
' it determines the hours for each Hourtype in each daytype

Dim iHoursNeeded As Integer
Dim iDaytypes As Integer
Dim iDaytyp
Dim iWeekdaysInDaytype As Integer
Dim cel As Range
Dim iPtsPerHrMin As Integer
Dim iPtsPerHrPerWeekday As Integer
Dim iTempRngCol As Integer
Dim strDaytype As String
Dim intDateBaseEnd As Long
Dim iLastCol As Integer
Dim strFormula As String

Dim dblTimeStart As Double
Dim dblTimeEnd As Double
Dim dblTimeElapsed As Double

dblTimeStart = Now()

Application.ScreenUpdating = False
Application.Calculation = xlCalculationManual

iPtsPerHrMin = 8
iPtsPerHrPerWeekday = 8  '12 may be a reasonable high end for this.

On Error Resume Next
Application.DisplayAlerts = False
    Worksheets("Hourtyping").Delete
    Worksheets("LP_Daytypes").Delete
Application.DisplayAlerts = True
On Error GoTo 0

intDateBaseEnd = Evaluate(ActiveWorkbook.Names("DateBaseEnd").Value)

With Worksheets("Data")
    Set rngPeriods = .Range(.Range("C7"), .Range("C7").End(xlDown)).Offset(0, 17)
    Set cel = rngPeriods.Cells(Application.WorksheetFunction.Match("Baseline", rngPeriods), 1)
    If Not cel Is Nothing Then
        iRecordsPerHour = Application.WorksheetFunction.MRound((cel.Row - 6) / (cel.Offset(0, -11).Value - .Range("I7").Value) / 24, 1)
    Else
        MsgBox "Please use the Input Dates menu to define the Baseline Period.", , "Define Baseline Period"
        GoTo 1000
    End If
End With

    'If Not sheetexists("LP_Daytypes") Then
        Call CopyLP_DOW_forFilteringTemps
        Call TempBinPointsCounts
        Call HourtypesWS
    'End If
    
    Worksheets("LP_Daytypes").Activate
    iDaytypes = ActiveSheet.PivotTables("ptECAM1").DataBodyRange.Columns.Count

    For iDaytyp = 1 To iDaytypes
        Application.Calculation = xlCalculationManual
        strDaytype = Range("B27").Offset(0, iDaytyp)
        Range("N22") = strDaytype
        Worksheets("Hourtyping").Range("B5").Value = strDaytype
        ActiveSheet.Calculate
        
        iWeekdaysInDaytype = 0
        With Worksheets("Daytypes")
            For Each cel In .Range("B2:B9")
                If cel.Value = strDaytype Then iWeekdaysInDaytype = iWeekdaysInDaytype + 1
            Next cel
        End With
        
        iHoursNeeded = iPtsPerHrMin + iPtsPerHrPerWeekday * iWeekdaysInDaytype
        
        iTempRngCol = 1
        On Error Resume Next
        iTempRngCol = 1 + Application.WorksheetFunction.Match(iHoursNeeded, Worksheets("LP_Daytypes").Range("N26:S26"))
        On Error GoTo 0

        Call PT_TempBins(iTempRngCol, strDaytype)
        ActiveSheet.Calculate
'        Worksheets("LP_Daytypes").Range("B28:B51").Offset(0, iDaytyp).Copy destination:=Worksheets("Hourtyping").Range("C8")
        Worksheets("Hourtyping").Range("A8:C1000").ClearContents
        Worksheets("LP_Daytypes").Range("B28:B51").Copy destination:=Worksheets("Hourtyping").Range("A8")
        
        Worksheets("LP_Daytypes").Range("B28:B51").Offset(0, iDaytyp).Copy destination:=Worksheets("Hourtyping").Range("C8")
'       Interpolate for empty cells
        With Worksheets("Hourtyping")
            For Each cel In .Range(.Range("A8"), .Range("A33").End(xlUp)).Offset(0, 2).Cells
                If IsEmpty(cel) Then
                    cel.Value = Application.WorksheetFunction.Average(.Range("C7").End(xlDown).Value, .Range("C33").End(xlUp).End(xlUp).Value)
                End If
            Next cel
        End With

        With Worksheets("Hourtyping")
            .Range(.Range("A8"), .Range("A8").End(xlDown)).Offset(0, 1).FormulaR1C1 = "=MROUND((RC[-1]+1)/24,1/24)"
            .Range(.Range("A8"), .Range("A8").End(xlDown)).Offset(0, 1).NumberFormat = "h:mm AM/PM"
        .Range("E12").FormulaR1C1 = "=" & .Range(.Range("A8"), .Range("A7").End(xlDown)).Cells.Count & "-SUM(R[-4]C:R[-2]C)"
        End With
        
'Debug.Print Now(), "Before Brute"
        Call Brute
'Debug.Print Now(), "After Brute"
        With Worksheets("Hourtyping")
            .Range("B5").Copy destination:=.Range("N6").Offset(0, iDaytyp)
            .Range("E7:E11").Copy
            .Range("N7").Offset(0, iDaytyp).PasteSpecial xlPasteValues
        End With

    Next iDaytyp
    iLastCol = Worksheets("Hourtyping").Range("BA6").End(xlToLeft).Column
    strFormula = "="
    strFormula = strFormula & "IF(RC8<INDEX(Hourtyping!R8C1:R31C1,OFFSET(Hourtyping!R7C14,0,MATCH(RC13,Hourtyping!R6C15:R6C" & iLastCol & ",0),1,1)+1,1),""Unocc"","
    strFormula = strFormula & "IF(RC8<INDEX(Hourtyping!R8C1:R31C1,SUM(OFFSET(Hourtyping!R7C14,0,MATCH(RC13,Hourtyping!R6C15:R6C" & iLastCol & ",0),2,1))+1,1),""Startup"","
    strFormula = strFormula & "IF(RC8<INDEX(Hourtyping!R8C1:R31C1,SUM(OFFSET(Hourtyping!R7C14,0,MATCH(RC13,Hourtyping!R6C15:R6C" & iLastCol & ",0),3,1))+1,1),""Occ"","
    strFormula = strFormula & "IF(RC8<=INDEX(Hourtyping!R8C1:R31C1,SUM(OFFSET(Hourtyping!R7C14,0,MATCH(RC13,Hourtyping!R6C15:R6C" & iLastCol & ",0),4,1)),1),""Shutdown""," & Chr(10) & """Unocc""))))"

    With Worksheets("Data")
        .Range(.Range("C7"), .Range("C7").End(xlDown)).Offset(0, 13).FormulaR1C1 = strFormula
        .Range(.Range("C7"), .Range("C7").End(xlDown)).Offset(0, 13).FormulaR1C1 = .Range(.Range("C7"), .Range("C7").End(xlDown)).Offset(0, 13).Value
    End With
    
    If strMV_FormulasToValues = "Yes" Then
        With Worksheets("LP_Daytypes")
            .Range(.Range("N23"), .Range("S51")).FormulaR1C1 = .Range(.Range("N23"), .Range("S51")).Value
        End With
    End If
    
    dblTimeEnd = Now()
    dblTimeElapsed = dblTimeEnd - dblTimeStart
    dblTimeElapsed = dblTimeElapsed * 24 * 60 * 60
    Debug.Print "seconds", dblTimeElapsed
    
1000
Application.ScreenUpdating = True
Application.Calculation = xlCalculationAutomatic
    
End Sub

Sub CopyLP_DOW_forFilteringTemps()
' This sub copies an existing LP_DOW worksheet and chart, replacing DDay-Of-Week (DOW) with daytypes.
' It also inputs formulas for the number of hours within various temperature ranges for various daytypes.
' This allows checks to ensure there are sufficient hours to get an average load profile with minimum temperature dependency.

Dim ckBox As CheckBox
Dim iDaytypes As Integer
Dim iSeries As Integer

    Worksheets("LP_DOW").Copy After:=Worksheets("LP_DOW")
    ActiveSheet.Name = "LP_Daytypes"
    
    For Each ckBox In ActiveSheet.CheckBoxes
        ckBox.Delete
    Next ckBox
    
    With ActiveSheet.PivotTables("ptECAM1")
        .PivotFields("Weekday").Orientation = xlHidden
        With .PivotFields("Daytype")
            .Orientation = xlColumnField
            .Position = 1
            iDaytypes = .PivotItems.Count
        End With
        With .PivotFields("5degBin")
            .Orientation = xlPageField
            .Position = 2
        End With
        .PivotFields("DateRng").CurrentPage = "Baseline"
    End With
    
    With ActiveSheet.ChartObjects(1).Chart
        For iSeries = .SeriesCollection.Count To (iDaytypes + 1) Step -1
            .SeriesCollection(iSeries).Delete
        Next iSeries
    End With
'    ActiveSheet.ChartObjects(1).Delete
End Sub

Sub TempBinPointsCounts()
'This sub provides the temperature ranges
Dim lngLastRow As Long
Dim strFormula As String
Dim iColHrs As Integer
'Dim rngHrs As Range

With Worksheets("Data")
'    Set rngHrs = .Range(.Range("C6").Range("C6").End(xlToRight)).Find("Hours"
      iColHrs = .Range(.Range("C6"), .Range("C6").End(xlToRight)).Find("Hours", LookIn:=xlValues, lookat:=xlPart).Column
End With
'iColHrs = rngHrs.Column

lngLastRow = Worksheets("Data").Range("C6").End(xlDown).Row

strFormula = "SUM(IF((Data!R7C20:R" & lngLastRow & "C20=""Baseline"")*(Data!R7C13:R" & lngLastRow & "C13=R22C14)"
'strFormula = strFormula & "*(Data!R7C8:R" & lngLastRow & "C8=RC2)*(Data!R7C17:R" & lngLastRow & "C17>=R23C)*(Data!R7C17:R" & lngLastRow & "C17<=R24C),1,0))/4"
strFormula = strFormula & "*(Data!R7C8:R" & lngLastRow & "C8=RC2)*(Data!R7C17:R" & lngLastRow & "C17>=R23C)*(Data!R7C17:R" & lngLastRow & "C17<=R24C),Data!R7C" & iColHrs & ":R" & lngLastRow & "C" & iColHrs & ",0))"
    
With Worksheets("LP_Daytypes")
    .Range("N28").FormulaArray = "=" & strFormula
    .Range("N28").Copy destination:=.Range("O28:S28")
    .Range("N28:S28").Copy destination:=.Range("N29:S51")
    .Range("M23").FormulaR1C1 = "Tmin"
    .Range("M24").FormulaR1C1 = "Tmax"
    .Range("M25").FormulaR1C1 = "Total"
    .Range("N23").FormulaR1C1 = "50"
    .Range("N24").FormulaR1C1 = "65"
    .Range("O23").FormulaR1C1 = "45"
    .Range("O24").FormulaR1C1 = "70"
    .Range("P23").FormulaR1C1 = "40"
    .Range("P24").FormulaR1C1 = "75"
    .Range("Q23").FormulaR1C1 = "35"
    .Range("Q24").FormulaR1C1 = "80"
    .Range("R23").FormulaR1C1 = "30"
    .Range("R24").FormulaR1C1 = "85"
    .Range("S23").FormulaR1C1 = "25"
    .Range("S24").FormulaR1C1 = "90"
'    .Range("T23").FormulaR1C1 = "20"
'    .Range("T24").FormulaR1C1 = "95"
'    .Range("U23").FormulaR1C1 = "15"
'    .Range("U24").FormulaR1C1 = "100"
    .Range("N25").FormulaR1C1 = "=SUM(R28C:R51C)"
    .Range("N26").FormulaR1C1 = "=MIN(R28C:R51C)+.01"
    .Range("N25:N26").Copy destination:=.Range("O25:S26")
End With
'Set rngHrs = Nothing
End Sub

Sub TestPTBins()
    Call PT_TempBins(45, 70)
End Sub

Sub PT_TempBins(iTempRngCol, strDaytype)
'Set PivotTable Temp Bins to get kWh for load profile for hourtyping.

Dim iTmin As Integer
Dim iTmax As Integer
Dim PivItem As PivotItem
Dim dblPivItemValue As Double

'Dim dblTimeStart As Double
'Dim dblTimeEnd As Double
'Dim dblTimeElapsed As Double
'
'dblTimeStart = Now()

    iTmin = Range("N23:T23").Cells(iTempRngCol).Value
    iTmax = Range("N24:T24").Cells(1, iTempRngCol).Value
        
    ActiveSheet.PivotTables("ptECAM1").ManualUpdate = False
    On Error Resume Next
    With ActiveSheet.PivotTables("ptECAM1").PivotFields("5degBin")
        .ClearAllFilters
        .EnableMultiplePageItems = False
        .CurrentPage = "(All)"
        If iTempRngCol < 7 And strDaytype <> "Holiday" Then
            .EnableMultiplePageItems = True
            
            For Each PivItem In .PivotItems
                dblPivItemValue = 1 * PivItem.Value
                If dblPivItemValue < iTmin Or dblPivItemValue > iTmax Then PivItem.Visible = False
            Next PivItem
        End If
    End With
    ActiveSheet.PivotTables("ptECAM1").ManualUpdate = True
    
'    dblTimeEnd = Now()
'    dblTimeElapsed = dblTimeEnd - dblTimeStart
'    dblTimeElapsed = dblTimeElapsed * 24 * 60 * 60
'    Debug.Print "seconds", dblTimeElapsed

End Sub

Sub HourtypesWS()
' This sub creates the Hourtyping worksheet and formulas used for determining the Hourtypes

    Worksheets.Add(After:=Worksheets("LP_Daytypes")).Name = "Hourtyping"
    
    With Worksheets("Hourtyping")
    
        .Range("B4").Value = "Daytype"
        .Range("C4").Value = "Avg kW or energy demand"
        .Range("C5").FormulaR1C1 = "=AVERAGE(R8C3:R31C3)"
        
        .Range("A7").Value = "Hour"
        .Range("B7").Value = "Hour Ending Time"
        .Range("C7").Value = "Demand"
        .Range("A8").Value = 0
        .Range("B8").Value = "1:00 AM"
        .Range("A9").FormulaR1C1 = "=R[-1]C+1"
        .Range("B9").FormulaR1C1 = "=mround(R[-1]C+1/24,1/24)"
        .Range("B8").Copy
        .Range("B9").PasteSpecial xlPasteFormats
        .Range("A9:B9").Copy destination:=.Range("A10:B31")
        ActiveSheet.Calculate
    '          Selection.AutoFill Destination:=Range("A9:B31"), Type:=xlFillDefault
        .Range("A8:B31").FormulaR1C1 = Range("A8:B31").Value
        
        .Range("F7").Value = "Hours UnoccAM"
        .Range("F8").Value = "Hours Startup"
        .Range("F9").Value = "Hours Occupied"
        .Range("F10").Value = "Hours Shutdown"
        .Range("F11").Value = "Hours UnoccPM"
        .Range("F12").Value = "Total Hours Unocc"
        
        .Range("E7").Value = 1
        .Range("E8").Value = 1
        .Range("E9").Value = 1
        .Range("E10").Value = 1
        .Range("E11").FormulaR1C1 = "=R[+1]C-R[-4]C"
        .Range("E12").FormulaR1C1 = "=24-SUM(R[-4]C:R[-2]C)"
        
        .Names.Add Name:="Startup", RefersToR1C1:= _
            "=INDEX(R8C3:R31C3,R7C5+1,1):INDEX(R8C3:R31C3,R7C5+R8C5,1)"
        .Names.Add Name:="Startup_x", RefersToR1C1:= _
            "=INDEX(R8C2:R31C2,R7C5+1,1):INDEX(R8C2:R31C2,R7C5+R8C5,1)"
        .Names.Add Name:="Occupied", RefersToR1C1:= _
            "=INDEX(R8C3:R31C3,R7C5+R8C5+1,1):INDEX(R8C3:R31C3,R7C5+R8C5+R9C5,1)"
        .Names.Add Name:="Occupied_x", RefersToR1C1:= _
            "=INDEX(R8C2:R31C2,R7C5+R8C5+1,1):INDEX(R8C2:R31C2,R7C5+R8C5+R9C5,1)"
        .Names.Add Name:="Shutdown", RefersToR1C1:= _
            "=INDEX(R8C3:R31C3,R7C5+R8C5+R9C5+1,1):INDEX(R8C3:R31C3,R7C5+R8C5+R9C5+R10C5,1)"
        .Names.Add Name:="Shutdown_x", RefersToR1C1:= _
            "=INDEX(R8C2:R31C2,R7C5+R8C5+R9C5+1,1):INDEX(R8C2:R31C2,R7C5+R8C5+R9C5+R10C5,1)"
        .Names.Add Name:="UnoccAM", RefersToR1C1:= _
            "=IF(R7C5>=1,R8C3:INDEX(R8C3:R31C3,R7C5,1),R8C1)"
        .Names.Add Name:="UnoccAM_x", RefersToR1C1:= _
            "=IF(R7C5>=1,R8C2:INDEX(R8C2:R31C2,R7C5,1),R8C1)"
        .Names.Add Name:="UnoccPM", RefersToR1C1:= _
            "=IF(R11C5>=1,INDEX(R8C3:R31C3,R7C5+R8C5+R9C5+R10C5+1,1):INDEX(R8C3:R31C3,R7C5+R8C5+R9C5+R10C5+R11C5,1),R8C1)"
        .Names.Add Name:="UnoccPM_x", RefersToR1C1:= _
            "=IF(R11C5>=1,INDEX(R8C2:R31C2,R7C5+R8C5+R9C5+R10C5+1,1):INDEX(R8C2:R31C2,R7C5+R8C5+R9C5+R10C5+R11C5,1),R8C1)"
        .Names.Add Name:="Unocc", RefersToR1C1:="=UnoccAM,UnoccPM"
        
        .Range("I8").Value = "DEVSQ Startup"
        .Range("I9").Value = "DEVSQ Occupied"
        .Range("I10").Value = "DEVSQ Shutdown"
        .Range("I11").Value = "DEVSQ Unocc"
        .Range("I12").Value = "RMSE"
        .Range("J8").FormulaR1C1 = "=DEVSQ(Startup)"
        .Range("J9").FormulaR1C1 = "=DEVSQ(Occupied)"
        .Range("J10").FormulaR1C1 = "=DEVSQ(Shutdown)"
        .Range("J11").FormulaR1C1 = "=IF(R7C5=0,DEVSQ(UnoccPM),IF(R11C5=0,DEVSQ(UnoccAM),DEVSQ(UnoccPM,UnoccAM)))"
        .Range("J12").FormulaR1C1 = "=SQRT(SUM(R8C10:R11C10))/R5C3"
        
        With Range("I12:J12").Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
        End With
    
        Columns(1).ColumnWidth = 6
        Columns(2).ColumnWidth = 16
        Columns(6).ColumnWidth = 16
        Columns(9).ColumnWidth = 16
    End With
End Sub
