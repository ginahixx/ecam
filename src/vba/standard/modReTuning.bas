Attribute VB_Name = "modReTuning"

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

    Dim iChartsMax As Integer
    
    Private iCountAHUs As Integer  'Air Handling Units
    Private iCountChWs As Integer  'Chilled Water Central Plants'
    Private iCountHoWs As Integer  'Hot Water Central Plants'
    Private iCountZs As Integer    'Zones
    Dim rngChartsArray() As Range

Sub ReTuningCP()
    Call EquipSearch("CP")
End Sub
Sub ReTuningAHU()
    Call EquipSearch("AHU")
End Sub
Sub ReTuningEcon()
    Call EquipSearch("AHU_EconB")
End Sub
Sub ReTuningPNNLAirHandler()
'gh October 2015 added ecam check
    Call EquipSearch("AHU_Econ")
    If gbIsECAM Then
        Call EquipSearch("AHU_OA")
        Call EquipSearch("AHU_SP")
        Call EquipSearch("AHU_HeC")
        Call EquipSearch("AHU_SA")
    End If
End Sub
Sub ReTuningPNNLZone()
'gh October 2015 added ecam check
    Call EquipSearch("Zone")
    If gbIsECAM Then
        Call EquipSearchAll("ZonesAll")
    End If
End Sub
Sub ReTuningAHUxy()
Call EquipSearch("AHUxy")
End Sub
Sub ReTuningZone()
Call EquipSearch("Zone")
End Sub
Sub ReTuningZonesAll()
Call EquipSearchAll("ZonesAll")
End Sub
Sub ReTuningChartSummary()
    Dim sourceWS As Worksheet
    Dim copyRange As String
    copyRange = "A1:AZ500"
    
    If Not SheetExists("ChartSummary") Then
        Set sourceWS = ThisWorkbook.Worksheets("Retuning_ChartSummary")
        sourceWS.Range(copyRange).Copy
        Worksheets.Add(After:=Worksheets(Worksheets.Count)).Name = "ChartSummary"
        Worksheets("ChartSummary").Range(copyRange).PasteSpecial Paste:=xlPasteAll, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
    End If
    Worksheets("ChartSummary").Activate
    Worksheets("ChartSummary").Range("A1").Select
End Sub

Sub EquipSearchAll(strSystem As String)
'   This sub is similar to EquipSearch, but instead of creating separate worksheets for each piece of equipment,
'   with different charts on the same worksheet
'   the sub creates just one worksheet, with a single variable for all pieces of equipment on the same chart,
'   and different variables on different charts.

    Dim cel As Range
    Dim rngMeasures As Range
    Dim rngHeaders As Range
    Dim celHeader As Range
    Dim WS As Worksheet
    Dim WS2 As Worksheet

    Dim iLooper As Integer
    Dim iLooper2 As Integer
    Dim iLastUnderscore As Integer
    Dim iMeasureLtrs As Integer
    '    Dim iEquipIDlen As Integer
    '    Dim icelOffset As Integer
    Dim iCountEquip As Integer
    Dim iEquipID As Integer

    Dim strWkShtName As String

    '    Dim rngChartsArray() As Range
    Dim nCharts As Integer
    Dim rngCharts As Range

    Dim iptName As Integer

    strCurrentSheet = ActiveSheet.Name
    Set rngData = Nothing

    Call GetEquipCounts

    Application.ScreenUpdating = False
    lngCalcSetting = Application.Calculation
    Application.Calculation = xlCalculationManual

    Set WS = Worksheets("Data")
    Set rngHeaders = WS.Range(WS.Range("U6"), WS.Range("T6").End(xlToRight))

    'This sub loops through the columns on 3 ReTuning Worksheets
    'Each value of iLooper is another column and type of Chart.
    'Additional points to be charted can be added to the appropriate column and will automatically be charted.
    'Additional columns can create additional types of charts, by increasing the max value of iLooper.

    'The process is to, for the selected system (Central Plant, AHU, Zone)
    '1.  Find the count of each type of equipment (maximum EquipID).  For the count of each type of equipment:
    '2.  For each cell in a column on the "ReTuning" worksheet (in this ECAM add-in),
    '3.  Look for the corresponding cell (same equipment type and measurement) in the "Data" worksheet.
    '4.  IF the corresponding cell exists, add the corresponding cell to rngData.
    '5.  After all corresponding cells in "Data" hav been added to rngData, create a chart.
    '6.  Repeat for the next column
    '7.  Repeat for the next numbered piece of equipment (EquipID).

    'This process was modified as follows:
    'One chart is created with all corresponding cells in all columns of the ReTuning worksheet.
    'This first chart is duplicated as needed to get the required number of charts. (=number of columns in Retuning worksheet.)
    'Unneeded points for each chart are deleted.

    Application.DisplayAlerts = False
    On Error Resume Next
    Select Case strSystem
'        Case "CP"
'            Set WS2 = ThisWorkbook.Worksheets("Retuning_CPsAll")
'            iCountEquip = iCountChWs
'            For iLooper = 1 To 5
'                strWkshtName = "CPsAll" & iLooper
'                Worksheets(strWkshtName).Delete
'            Next iLooper
'        Case "AHU"
'            Set WS2 = ThisWorkbook.Worksheets("Retuning_AHUsAll")
'            iCountEquip = iCountAHUs
'            For iLooper = 1 To 20
'                strWkshtName = "AHUsAll" & iLooper
'                Worksheets(strWkshtName).Delete
'            Next iLooper
'        Case "AHUxy"
'            Set WS2 = ThisWorkbook.Worksheets("Retuning_AHUxyAll")
'            iCountEquip = iCountAHUs
'            For iLooper = 1 To 20
'                strWkshtName = "AHUxyAll" & iLooper
'                Worksheets(strWkshtName).Delete
'            Next iLooper
        Case "ZonesAll"
            Set WS2 = ThisWorkbook.Worksheets("Retuning_ZonesAll")
            iCountEquip = iCountZs
            For iLooper = 1 To 50
                strWkShtName = "ZonesAll" & iLooper
                Worksheets(strWkShtName).Delete
            Next iLooper
    End Select
    
    Application.DisplayAlerts = True
    On Error GoTo 0

    iChartsMax = WS2.Range(WS2.Range("A1"), WS2.Range("IV1").End(xlToLeft)).Cells.Count
    ' ***  ***  ***  ***
    '*** iChartsMax limited to 20 ***
    If iChartsMax > 9 Then iChartsMax = 20
    ReDim Preserve rngChartsArray(0 To iChartsMax)

    For iLooper = 0 To iChartsMax - 1
        '        Application.ScreenUpdating = False
        'Loop through each chart (column) for the selected system (CP, AHU, Zone), for Equipment piece iEquipID.
        Set rngData = Nothing
        For iEquipID = 1 To iCountEquip
            Set rngCharts = Nothing
            Set rngMeasures = WS2.Range(WS2.Range("A2").Offset(0, iLooper), WS2.Range("A100").Offset(0, iLooper).End(xlUp))

            'Look at each cel in the column in Worksheet WS2 and find a corresponding cel in the Data headers.
            For Each cel In rngMeasures
                iLastUnderscore = InStrRev(cel.Value, "_", -1)
                iMeasureLtrs = Len(cel.Value) - iLastUnderscore + 1
                'strEquip excludes the equipment ID integer, since it comes from the WS list, which is generic and doesn't include the equipment ID.
                strEquip = Left(cel.Value, iLastUnderscore - 1)
                'Look for the corresponding cel in the Data Headers (rngHeaders)
                For Each celHeader In rngHeaders
                    If celHeader.Value Like "Bldg" & "*" & Right(cel.Value, iMeasureLtrs) Or _
                       celHeader.Value = strEquip & iEquipID & Right(cel.Value, iMeasureLtrs) Then
                        If rngData Is Nothing Then
                            Set rngData = celHeader
                            Set rngCharts = celHeader
                            Set rngChartsArray(iLooper) = rngCharts
                            Exit For    'each celHeader
                        Else
                            Set rngData = Union(rngData, celHeader)
                            If rngCharts Is Nothing Then
                                Set rngCharts = celHeader
                                nCharts = 1
                            Else
                                Set rngCharts = Union(rngCharts, celHeader)
                            End If
                            Set rngChartsArray(iLooper) = rngCharts
                            Exit For    'each celHeader
                        End If
                    End If
                Next celHeader
            Next cel
            ' At this point, rngData has the data for a single chart
            ''' *** What was this for?  It resets rngData when it shouldn't be reset...
            '            If TypeName(rngData.Value) = "String" Then
            '                If Left(rngData.Value, 4) = "Bldg" And rngMeasures.Cells.Count > 1 Then Set rngData = Nothing
            '            End If
            ''' *** End of what was this for?
        Next iEquipID

        ' At this point, rngData has the data for all charts that go on a single worksheet
        ' *** Create PivotTable and first chart here using rngData
        strWkShtName = strSystem    '& iEquipID
        Call CreateLPforHistory(strWkShtName)
        '        Call LoopRetuningCharts(iChartsMax)

        If Not ActiveChart Is Nothing Then
            With ActiveChart
                If .SeriesCollection.Count <= 2 Then
                    strTitle1 = ActiveChart.SeriesCollection(1).Name
                    .Axes(xlValue, xlPrimary).HasTitle = True
                    .Axes(xlValue, xlPrimary).AxisTitle.Characters.Text = strTitle1
                    .Axes(xlValue).AxisTitle.Left = 5
                    If .SeriesCollection.Count = 2 Then
                        strTitle2 = ActiveChart.SeriesCollection(2).Name
                        .SeriesCollection(2).AxisGroup = 2
                        .SeriesCollection(2).ChartType = xlXYScatterLinesNoMarkers
                        .Axes(xlValue, xlSecondary).HasTitle = True
                        .Axes(xlValue, xlSecondary).AxisTitle.Characters.Text = strTitle2
                    End If
                Else
                    Call AddAxisLabels
                End If
            End With
        End If
        
        Range("A1").Select

    Next iLooper

    Application.Calculation = lngCalcSetting
    Application.ScreenUpdating = True

    Set rngData = Nothing
    Set cel = Nothing
    Set celHeader = Nothing
    Set rngHeaders = Nothing
    Set WS = Nothing
    Set WS2 = Nothing

End Sub  'EquipSearchAll

Sub EquipSearch(strSystem As String)
'gh October 2015 added error handling and suspend
On Error GoTo ErrorHandler
    Const csProc As String = "EquipSearch"
    Dim cel As Range
    Dim rngMeasures As Range
    Dim rngHeaders As Range
    Dim celHeader As Range
    Dim WS As Worksheet
    Dim WS2 As Worksheet

    Dim iLooper As Integer
'    Dim iChartsMax As Integer
    Dim iLooper2 As Integer
    Dim iLastUnderscore As Integer
    Dim iMeasure As Integer
    Dim iMeasureLtrs As Integer
    '    Dim iEquipIDlen As Integer
    '    Dim icelOffset As Integer
    Dim iCountEquip As Integer
    Dim iEquipID As Integer

    Dim strWkShtName As String

    '    Dim rngChartsArray() As Range
    Dim nCharts As Integer
    Dim rngCharts As Range

    'Variables for checking if an equipment actually exists
    Dim equipExist As Boolean
    Dim systemName As String
    
    Dim blocalsuspend As Boolean

    blocalsuspend = Not gbSuspended
    If Not gbSuspended Then Call SuspendStart
    
'   If SheetExists("pt1") = False Then
'      Call SetupFirstPT
'   Else
'      gbIsECAM = True
'   End If
   If SheetExists("pt1") = True Then gbIsECAM = True

    If Not gbIsECAM Then
        GoTo ProcExit
    End If

    strCurrentSheet = ActiveSheet.Name
    Set rngData = Nothing

    Call GetEquipCounts

    'gh commented after adding suspend code
'    Application.ScreenUpdating = False
'    lngCalcSetting = Application.Calculation
'    Application.Calculation = xlCalculationManual

    Set WS = Worksheets("Data")
    Set rngHeaders = WS.Range(WS.Range("U6"), WS.Range("T6").End(xlToRight))

    'This sub loops through the columns on 3 ReTuning Worksheets
    'Each value of iLooper is another column and type of Chart.
    'Additional points to be charted can be added to the appropriate column and will automatically be charted.
    'Additional columns can create additional types of charts, by increasing the max value of iLooper.

    'The process is to, for the selected system (Central Plant, AHU, Zone)
    '1.  Find the count of each type of equipment (maximum EquipID).  For the count of each type of equipment:
    '2.  For each cell in a column on the "ReTuning" worksheet (in this ECAM add-in),
    '3.  Look for the corresponding cell (same equipment type and measurement) in the "Data" worksheet.
    '4.  IF the corresponding cell exists, add the corresponding cell to rngData.
    '5.  After all corresponding cells in "Data" hav been added to rngData, create a chart.
    '6.  Repeat for the next column
    '7.  Repeat for the next numbered piece of equipment (EquipID).

    'This process was modified as follows:
    'One chart is created with all corresponding cells in all columns of the ReTuning worksheet.
    'This first chart is duplicated as needed to get the required number of charts. (=number of columns in Retuning worksheet.)
    'Unneeded points for each chart are deleted.

    maxNoOfCharts = 60

    Application.DisplayAlerts = False
    On Error Resume Next
    Select Case strSystem
        Case "CP"
            Set WS2 = ThisWorkbook.Worksheets("Retuning_CP")
            iCountEquip = iCountChWs
            For iLooper = 1 To maxNoOfCharts
                systemName = "CP"
                strWkShtName = "CP" & iLooper
                Worksheets(strWkShtName).Delete
            Next iLooper
        Case "AHU"
            Set WS2 = ThisWorkbook.Worksheets("Retuning_AHU")
            iCountEquip = iCountAHUs
            For iLooper = 1 To maxNoOfCharts
                systemName = "AHU"
                strWkShtName = "AHU" & iLooper
                Worksheets(strWkShtName).Delete
            Next iLooper
        Case "AHU_Econ"
            Set WS2 = ThisWorkbook.Worksheets("Retuning_AHU_Econ")
            iCountEquip = iCountAHUs
            For iLooper = 1 To maxNoOfCharts
                systemName = "AHU"
                strWkShtName = strSystem & iLooper
                Worksheets(strWkShtName).Delete
            Next iLooper
        Case "AHU_OA"
            Set WS2 = ThisWorkbook.Worksheets("Retuning_AHU_OA")
            iCountEquip = iCountAHUs
            For iLooper = 1 To maxNoOfCharts
                systemName = "AHU"
                strWkShtName = strSystem & iLooper
                Worksheets(strWkShtName).Delete
            Next iLooper
        Case "AHU_SP"
            Set WS2 = ThisWorkbook.Worksheets("Retuning_AHU_SP")
            iCountEquip = iCountAHUs
            For iLooper = 1 To maxNoOfCharts
                systemName = "AHU"
                strWkShtName = strSystem & iLooper
                Worksheets(strWkShtName).Delete
            Next iLooper
        Case "AHU_HeC"
            Set WS2 = ThisWorkbook.Worksheets("Retuning_AHU_HeC")
            iCountEquip = iCountAHUs
            For iLooper = 1 To maxNoOfCharts
                systemName = "AHU"
                strWkShtName = strSystem & iLooper
                Worksheets(strWkShtName).Delete
            Next iLooper
        Case "AHU_SA"
            Set WS2 = ThisWorkbook.Worksheets("Retuning_AHU_SA")
            iCountEquip = iCountAHUs
            For iLooper = 1 To maxNoOfCharts
                systemName = "AHU"
                strWkShtName = strSystem & iLooper
                Worksheets(strWkShtName).Delete
            Next iLooper
        Case "AHU_EconB"
            Set WS2 = ThisWorkbook.Worksheets("Retuning_AHU_EconAll")
            iCountEquip = iCountAHUs
            For iLooper = 1 To maxNoOfCharts
                strWkShtName = strSystem & iLooper
                Worksheets(strWkShtName).Delete
            Next iLooper
        Case "Zone"
            Set WS2 = ThisWorkbook.Worksheets("Retuning_Zone")
            iCountEquip = iCountZs
            For iLooper = 1 To maxNoOfCharts
                systemName = "Z"
                strWkShtName = strSystem & iLooper
                Worksheets(strWkShtName).Delete
            Next iLooper
        Case "AHUxy"
            Set WS2 = ThisWorkbook.Worksheets("Retuning_AHUxy")
            iCountEquip = iCountAHUs
            For iLooper = 1 To maxNoOfCharts
                systemName = "AHU"
                strWkShtName = "AHUxy" & iLooper
                Worksheets(strWkShtName).Delete
            Next iLooper
        'Case "Zone"
            'Set WS2 = ThisWorkbook.Worksheets("Retuning_Zone")
            'iCountEquip = iCountZs
            'For iLooper = 1 To maxNoOfCharts
            '    systemName = "Z"
            '    strWkshtName = "Zone" & iLooper
            '    Worksheets(strWkshtName).Delete
            'Next iLooper
    End Select
    'gh commented
    'Application.DisplayAlerts = True
    On Error GoTo ErrorHandler

    '    iChartsMax = rngHeaders.Cells.Count = number of different charts allowed
    iChartsMax = WS2.Range(WS2.Range("A1"), WS2.Range("IV1").End(xlToLeft)).Cells.Count
    
    '*** iChartsMax limited to 20 ***
    If iChartsMax > 20 Then iChartsMax = 20
    ReDim Preserve rngChartsArray(0 To iChartsMax)

    For iEquipID = 1 To iCountEquip
        If systemName = "AHU" Or systemName = "Z" Then 'Check only when drawing AHU and Zone charts. Add ChW and HoW later.
            equipExist = False
            For Each celHeader In rngHeaders
                If celHeader.Value Like (systemName & iEquipID & "_*") Then
                    equipExist = True
                    Exit For
                End If
            Next celHeader
        Else
            equipExist = True
        End If
       
        If equipExist Then
            'gh commented
            'Application.ScreenUpdating = False
            'Loop through each chart (column) for the selected system (CP, AHU, Zone), for Equipment piece iEquipID.
            Set rngData = Nothing
            For iLooper = 0 To iChartsMax - 1
                Set rngCharts = Nothing
                Set rngMeasures = WS2.Range(WS2.Range("A2").Offset(0, iLooper), WS2.Range("A100").Offset(0, iLooper).End(xlUp))
    
                'Look at each cel in the column in Worksheet WS2 and find a corresponding cel in the Data headers.
                For iMeasure = 1 To rngMeasures.Cells.Count
                    Set cel = rngMeasures(iMeasure, 1)
                    iLastUnderscore = InStrRev(cel.Value, "_", -1)
                    iMeasureLtrs = Len(cel.Value) - iLastUnderscore + 1
                    'strEquip excludes the equipment ID integer, since it comes from the WS list, which is generic and doesn't include the equipment ID.
                    strEquip = Left(cel.Value, iLastUnderscore - 1)
                    'Look for the corresponding cel in the Data Headers (rngHeaders)
                    For Each celHeader In rngHeaders
                        If celHeader.Value Like "Bldg" & "*" & Right(cel.Value, iMeasureLtrs) Or _
                           celHeader.Value = strEquip & iEquipID & Right(cel.Value, iMeasureLtrs) Then
                            If rngData Is Nothing Then
                                Set rngData = celHeader
                                Set rngCharts = celHeader
                                Set rngChartsArray(iLooper) = rngCharts
                                Exit For    'each celHeader
                            Else
                                Set rngData = Union(rngData, celHeader)
                                If rngCharts Is Nothing Then
                                    Set rngCharts = celHeader
                                    nCharts = 1
                                Else
                                    Set rngCharts = Union(rngCharts, celHeader)
                                End If
                                Set rngChartsArray(iLooper) = rngCharts
                                Exit For    'each celHeader
                            End If  'rngData is Nothing
                        End If 'celHeader.Value Like...
                    Next celHeader  'in rngHeaders
                Next iMeasure '1 to rngMeasures.Cells.Count
                ' *** At this point, rngData has the data for a single chart
                
            Next iLooper '= 0 To iChartsMax - 1
    
            ' *** At this point, rngData has the data for all charts for strSystem and EquipID
            strWkShtName = strSystem & iEquipID
            
            If strSystem = "AHUxy" Then
                iptName = CreatePTforRetuningScatter(strWkShtName)  'This just sets up the PivotTable for the Retuning charts
                Call LoopRetuningScatters(iChartsMax, iEquipID, strSystem, iptName)  'This creates the the charts from the PivotTable
                Call moveScatterCharts2columns(iptName)
            Else
                Call CreateLPforHistory(strWkShtName, True)
                Call LoopRetuningCharts(iChartsMax)
                Call moveCharts2columns
            End If
    
            Range("A1").Select
        End If 'equipExist
    Next iEquipID
    
    'gh commented
    'Application.Calculation = lngCalcSetting
    'Application.ScreenUpdating = True

ProcExit:
    On Error Resume Next
    Set rngData = Nothing
    Set cel = Nothing
    Set celHeader = Nothing
    Set rngHeaders = Nothing
    Set WS = Nothing
    Set WS2 = Nothing

    If gbSuspended And blocalsuspend Then Call SuspendEnd(csProc)
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
'    If Err.Number = 1004 Then
'        MsgBox "You must be on a sheet with a chart to use this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
'    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
'        MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
'    End If
    Resume ProcExit
    Resume
End Sub  'EquipSearch

Sub TestLoopRetuningCharts()
'    Dim iChartsMax As Integer
    iChartsMax = 7
    Call LoopRetuningCharts(iChartsMax)
End Sub

Function CreatePTforRetuningScatter(strWkShtName As String)
    Dim cel As Range
    Dim strMsg As String
    Dim strMsgTitle As String
    Dim rngHeaders As Range
    '    Dim strWkshtName As String


    If Not rngData Is Nothing Then
        Application.ScreenUpdating = False
        If SheetExists(strWkShtName) = False Then
            Worksheets.Add
            ActiveSheet.Name = strWkShtName
            ActiveWindow.DisplayGridlines = False
        Else
            On Error Resume Next
            Worksheets(strWkShtName).Visible = True
            Worksheets(strWkShtName).Activate
            Worksheets(strWkShtName).ChartObjects(1).Delete
            Worksheets(strWkShtName).PivotTables(1).TableRange2.Clear
            On Error GoTo ErrorHandler
        End If

        On Error GoTo ErrorHandler
        Application.ScreenUpdating = False

        ActiveWorkbook.Worksheets("pt1").PivotTables(1).PivotCache. _
                CreatePivotTable TableDestination:=Worksheets(strWkShtName).Range("B26"), _
                                 TableName:="ptECAM1" ', DefaultVersion:=xlPivotTableVersion10

        With ActiveSheet.PivotTables("ptECAM1")
            .ColumnGrand = False
            .HasAutoFormat = False
            .RowGrand = False
        End With

        Application.ScreenUpdating = False

        With ActiveSheet.PivotTables("ptECAM1")
'            For Each pf In .PivotFields
'                If Right(pf.Name, 6) = "Status" Then
'                    If iCount < 10 Then
'                        If pf.Orientation = xlHidden Then pf.Orientation = xlPageField
'                        iCount = iCount + 1
'                    End If
'                End If
'            Next pf

            Application.ScreenUpdating = False

'            .PivotFields("TempRng").Orientation = xlPageField
'            .PivotFields("1degBin").Orientation = xlPageField
'            .PivotFields("1degBin").AutoSort xlDescending, "1degBin"
'            .PivotFields("5degBin").Orientation = xlPageField
'            .PivotFields("5degBin").AutoSort xlDescending, "5degBin"
'            .PivotFields("Holiday").Orientation = xlPageField
'            .PivotFields("Daytype").Orientation = xlPageField
'            .PivotFields("Weekday").Orientation = xlPageField
'            .PivotFields("Date").Orientation = xlPageField
'            .PivotFields("MonthYr").Orientation = xlPageField
'            On Error Resume Next
'            .PivotFields("MonthYr").NumberFormat = "mmm yyyy"
'            On Error GoTo ErrorHandler
'            .PivotFields("Month").Orientation = xlPageField
'            .PivotFields("Year").Orientation = xlPageField

            Call ptPageFieldsGeneral(ActiveSheet.PivotTables("ptECAM1"))
            Call SetPivotItemsPositions(ActiveSheet.PivotTables("ptECAM1"))

            .PivotFields("DateTime").Orientation = xlRowField

        End With

        Worksheets(strWkShtName).Activate

        With ActiveSheet.PivotTables("ptECAM1")
'            On Error Resume Next
'            .PivotFields("Daytype").PivotItems("Weekday").Position = 1
'            .PivotFields("Daytype").PivotItems("Saturday").Position = 2
'            On Error GoTo 0
            For Each cel In rngData
                .AddDataField .PivotFields(cel.Value), "Avg " & cel.Value, xlAverage
                .PivotFields("Avg " & cel.Value).NumberFormat = "0.00"
            Next cel
            If rngData.Cells.Count > 1 Then
                .DataPivotField.Orientation = xlColumnField
                .PivotFields("Day").Orientation = xlPageField
                .PivotFields("Day").Position = 5
                On Error Resume Next
                '                .PivotFields("Daytype").CurrentPage = "Weekday"
                On Error GoTo ErrorHandler
            Else
                '                .PivotFields("Day").Orientation = xlColumnField
            End If
            .PivotFields("Date").AutoSort xlDescending, "Date"
            .PivotFields("DateTime").AutoSort xlDescending, "DateTime"

        End With

        Call PT_RangeNames

    Else
        Worksheets(strCurrentSheet).Activate
    End If  'not rngdata is nothing

    'Start of end of sub CreatePTforRetuningScatter
    '    Range("A1").Select
    ActiveSheet.Columns("A:A").ColumnWidth = 5
    ActiveSheet.Columns("B:B").ColumnWidth = 17
    ActiveSheet.Columns("C:C").ColumnWidth = 16

    Application.Calculate

'    Set rngData = Nothing
'    Set rngHeaders = Nothing
    Application.Calculation = lngCalcSetting
    Application.EnableEvents = True
    '    Application.ScreenUpdating = True
    CreatePTforRetuningScatter = 1 * Right(ActiveSheet.PivotTables("ptECAM1").Name, Len(ActiveSheet.PivotTables("ptECAM1").Name) - 6)
    Exit Function

ErrorHandler:
    If Intersect(rngData, rngHeaders) Is Nothing Or rngData.Rows.Count > 1 Then
        MsgBox "Select only cells from the row of headings," & vbCrLf & "not the column.", , "Not a valid range."
    Else
        Set rngData = Nothing
        strMsgTitle = "Unknown Error in CreatePTforRetuningScatter."
        strMsg = "Make sure your data and selection is OK, then try again."
        strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
        strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
        MsgBox strMsg, , strMsgTitle
    End If

    Set rngData = Nothing
    Set rngHeaders = Nothing
    Application.Calculation = lngCalcSetting
    Application.ScreenUpdating = True
    
    CreatePTforRetuningScatter = 0
    
End Function 'CreatePTforRetuningScatter

Sub LoopRetuningCharts(iChartsMax As Integer)
'    Dim iLooper As Integer
    Dim WS2 As Worksheet
    Dim iChtObj As Integer
    Dim iSeries As Integer
    Dim rngSeriesFound As Range
    Dim strSeriesName As String

    On Error Resume Next
    For iChtObj = 2 To iChartsMax
        ActiveSheet.ChartObjects(1).Duplicate
        With ActiveSheet.ChartObjects(iChtObj)
            For iSeries = .Chart.SeriesCollection.Count To 1 Step -1
                strSeriesName = Right(.Chart.SeriesCollection(iSeries).Name, Len(.Chart.SeriesCollection(iSeries).Name) - 4)
                Set rngSeriesFound = rngChartsArray(iChtObj - 1).Find(strSeriesName, LookIn:=xlValues)
                If rngSeriesFound Is Nothing Then .Chart.SeriesCollection(iSeries).Delete
                If iSeries < 1 Then iSeries = 1
            Next iSeries
            .Chart.SetElement (msoElementChartTitleNone)
        End With
        '        Debug.Print rngChartsArray(iLooper)
    Next iChtObj

    With ActiveSheet.ChartObjects(1)
        For iSeries = .Chart.SeriesCollection.Count To 1 Step -1
            strSeriesName = Right(.Chart.SeriesCollection(iSeries).Name, Len(.Chart.SeriesCollection(iSeries).Name) - 4)
            Set rngSeriesFound = rngChartsArray(0).Find(strSeriesName, LookIn:=xlValues)
            If rngSeriesFound Is Nothing Then .Chart.SeriesCollection(iSeries).Delete
            If iSeries < 1 Then iSeries = 1
        Next iSeries
        .Chart.SetElement (msoElementChartTitleNone)
    End With

    On Error GoTo 0

    For iChtObj = ActiveSheet.ChartObjects.Count To 1 Step -1
        If ActiveSheet.ChartObjects(iChtObj).Chart.SeriesCollection.Count = 0 Then ActiveSheet.ChartObjects(iChtObj).Delete
        If iChtObj < 1 Then iChtObj = 1
    Next iChtObj

End Sub

Sub LoopRetuningScatters(iChartsMax As Integer, iEquipID As Integer, strSystem, iptName As Integer)
'    Dim iLooper As Integer
    Dim iChtObj As Integer
    Dim iCelHeader As Integer
    Dim seriesXValues As String
    Dim rngCharts As Range
    '    Dim rngXmeasure() As Range

    '    ReDim rngXmeasure(1 To iChartsMax)

    On Error Resume Next

    If Not rngData Is Nothing Then
        Set WS = ActiveSheet
        
        For iChtObj = 1 To iChartsMax

            Set WS2 = ThisWorkbook.Worksheets("Retuning_AHUxy")
            iLooper = iChtObj - 1
            Set rngMeasures = WS2.Range(WS2.Range("A2").Offset(0, iLooper), WS2.Range("A100").Offset(0, iLooper).End(xlUp))
            Set rngdatalabels = ActiveSheet.PivotTables(1).DataLabelRange
            iCelHeader = 1

            'Look at the FIRST cel in the column in Worksheet WS2 and find a corresponding cel in the PivotTable DataLabelRange.
            iMeasure = 1
            Set cel = rngMeasures(iMeasure, 1)
            iLastUnderscore = InStrRev(cel.Value, "_", -1)
            iMeasureLtrs = Len(cel.Value) - iLastUnderscore + 1
            'strEquip excludes the equipment ID integer, since it comes from the WS list, which is generic and doesn't include the equipment ID.
            strEquip = Left(cel.Value, iLastUnderscore - 1)
            'Look for the corresponding cel in the DataLabelRange
            For Each celHeader In rngdatalabels
                If celHeader.Value Like "*Bldg" & "*" & Right(cel.Value, iMeasureLtrs) Or _
                   celHeader.Value Like "*" & strEquip & iEquipID & Right(cel.Value, iMeasureLtrs) Then
                    Set rngCharts = celHeader
                    Exit For    'each celHeader
                End If    'celHeader.Value Like...
                iCelHeader = iCelHeader + 1
            Next celHeader  'in rngDataLabels
            ' *** At this point, rngData has the data for a single chart

            If Not rngCharts Is Nothing Then
                seriesXValues = "'" & WS.Name & "'!pt" & iptName & "Field0" & iCelHeader
                Call CreateRetuningScatterFromPT(iChtObj, seriesXValues, strSystem, iEquipID, iptName)
                '                Selection.Left = Range("g7").Left
                '                Selection.Top = Range("g7").Top
                Call FormatScatterChartStandard
                ActiveChart.ChartArea.Border.LineStyle = 0
                ActiveSheet.ChartObjects(iChtObj).Chart.SetElement (msoElementChartTitleNone)
            End If 'rngCharts Is Nothing
        Next iChtObj

        On Error GoTo 0

    Else
        Worksheets(strCurrentSheet).Activate
    End If    'if not rngdata is nothing
    Set rngCharts = Nothing
End Sub    'LoopRetuningScatters

Sub CreateRetuningScatterFromPT(iChtObj As Integer, seriesXValues As String, strSystem, iEquipID As Integer, iptName As Integer)

    Dim chtName As String
    Dim WS As Worksheet
    Dim mySeries As Series
    Dim seriesName As String
    Dim seriesValues As String
    Dim i As Integer
    Dim iCelHeader As Integer
    Dim iSeries As Integer
    Dim myRange As Range
    Dim pvtTable As PivotTable

    Application.ScreenUpdating = False

    Set WS = ActiveSheet

    'This makes sure that the activecell is not in a PivotTable.
    'If the ActiveCell is in a PivotTable, then a PivotChart would be created, instead of a normal chart.
    Call SelectionNotPivotTable

    iLooper = iChtObj - 1
    Set WS2 = ThisWorkbook.Worksheets("Retuning_AHUxy")
    Set rngMeasures = WS2.Range(WS2.Range("A2").Offset(0, iLooper), WS2.Range("A100").Offset(0, iLooper).End(xlUp))
    Set rngdatalabels = ActiveSheet.PivotTables(1).DataLabelRange
    iCelHeader = 1
    iSeries = 1

    Charts.Add
    ActiveChart.location where:=xlLocationAsObject, Name:=WS.Name
    ActiveChart.ChartType = xlXYScatter

    On Error Resume Next
    ActiveChart.Legend.LegendEntries(1).LegendKey.Delete
    On Error GoTo 0

    'Look at each cel in the column in Worksheet WS2 and find a corresponding cel in the PivotTable DataLabelRange.
    For iMeasure = 2 To rngMeasures.Cells.Count
        Set cel = rngMeasures(iMeasure, 1)
        iLastUnderscore = InStrRev(cel.Value, "_", -1)
        iMeasureLtrs = Len(cel.Value) - iLastUnderscore + 1
        'strEquip excludes the equipment ID integer, since it comes from the WS list, which is generic and doesn't include the equipment ID.
        strEquip = Left(cel.Value, iLastUnderscore - 1)
        'Look for the corresponding cel in the DataLabelRange
        For Each celHeader In rngdatalabels
            If celHeader.Value Like "*Bldg" & "*" & Right(cel.Value, iMeasureLtrs) Or _
               celHeader.Value Like "*" & strEquip & iEquipID & Right(cel.Value, iMeasureLtrs) Then

                ActiveChart.SeriesCollection.NewSeries
                seriesName = "'" & WS.Name & "'!pt" & iptName & "FieldName" & Format(iCelHeader, "00")
                seriesValues = "'" & WS.Name & "'!pt" & iptName & "Field" & Format(iCelHeader, "00")
                ActiveChart.SeriesCollection(iSeries).Values = "=" & seriesValues
                ActiveChart.SeriesCollection(iSeries).XValues = "=" & seriesXValues
                ActiveChart.SeriesCollection(iSeries).Name = "=" & seriesName
                iSeries = iSeries + 1
                Exit For    'each celHeader

            End If    'celHeader.Value Like...
            iCelHeader = iCelHeader + 1
        Next celHeader  'in rngDataLabels
    Next iMeasure    '1 to rngMeasures.Cells.Count
    ' *** At this point, rngData has the data for a single chart

'    ActiveChart.Location Where:=xlLocationAsObject, Name:=WS.Name
    ActiveSheet.DrawingObjects(1).Placement = xlMove

    ActiveWindow.Visible = False
    Set WS = Nothing
    Set myRange = Nothing
    Set pvtTable = Nothing

End Sub    ' CreateRetuningScatterFromPT

Public Function iEquipIDlen(strEquipNameID_Measure As String) As Integer
    Dim iMeasureLen As Integer
    iMeasureLen = Len(strEquipNameID_Measure) - InStrRev(strEquipNameID_Measure, "_", -1)
    iEquipIDlen = 1
    If IsNumeric(Right(Left(strEquipNameID_Measure, Len(strEquipNameID_Measure) - iMeasureLen - 1), 2)) Then iEquipIDlen = 2
End Function

Public Function iEquipID(strEquipNameID_Measure As String) As Integer
'gh November 2015 added error handling and suspend
'gh this does not seem to work correctly for all names.
'added error trapping so it could gracefully move on
On Error GoTo ErrorHandler
    Const csProc As String = "iEquipID"
    
    Dim iMeasureLen As Integer
    Dim iEquipIDlen As Integer
    Dim strEquipNameID As String
    iMeasureLen = Len(strEquipNameID_Measure) - InStrRev(strEquipNameID_Measure, "_", -1)
    iEquipIDlen = 1
    If IsNumeric(Right(Left(strEquipNameID_Measure, Len(strEquipNameID_Measure) - iMeasureLen - 1), 2)) Then iEquipIDlen = 2
    strEquipNameID = Left(strEquipNameID_Measure, Len(strEquipNameID_Measure) - iMeasureLen - 1)
    iEquipID = 1 * Right(strEquipNameID, iEquipIDlen)
ProcExit:
    On Error Resume Next

    'If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
    Exit Function

ErrorHandler:
    'add more robust error messaging later
    'Debug.Print "Error in " & csProc & ". " & Err.Number & ":" & Err.Description
    If err.Number = 13 Then
        'name not parsed correctly, just ignore
        Resume Next
    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
'        MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
    End If
    Resume ProcExit
    Resume
End Function

Sub TestFunction()
    Dim iTestFunctionOutput As Integer
    iTestFunctionOutput = iEquipIDlen("AHU_Fan_S17_Status")
End Sub
Sub TestFunction2()
    Dim iTestFunctionOutput As Integer
    iTestFunctionOutput = iEquipID("AHU_Fan_S67_Status")
End Sub

Sub GetEquipCounts()
'gh October 2015 added error handling
On Error GoTo ErrorHandler
    Const csProc As String = "GetEquipCounts"

    Dim WS As Worksheet
    Dim rngHeaders As Range
    Dim celHeader As Range
    Dim iEquipIDlen As Integer  'length of EquipID (1 or 2 digits)
    Dim strEquipName As String   'string for Equipment name
    Dim strEquipID As String    'string for NumberID of Equipment name
    Dim strMeasure As String    'string for Measurement
    Dim iMeasureLen As Integer  'length of Measurement string

    Set WS = Worksheets("Data")
    Set rngHeaders = WS.Range(WS.Range("u6"), WS.Range("u6").Offset(0, -1).End(xlToRight))
    iCountAHUs = 0
    iCountChWs = 0
    iCountHoWs = 0
    iCountZs = 0
    'iEquipID(celHeader.Value) is a call to Function iEquipID, not an array.
    For Each celHeader In rngHeaders
        If celHeader.Value Like "AHU*?_*" Or celHeader.Value Like "AHU*??_*" Then
            iCountAHUs = Application.WorksheetFunction.Max(iCountAHUs, iEquipID(celHeader.Value))
        End If
    Next celHeader
    For Each celHeader In rngHeaders
        If celHeader.Value Like "ChW*?_*" Or celHeader.Value Like "ChW*??_*" Then
            iCountChWs = Application.WorksheetFunction.Max(iCountChWs, iEquipID(celHeader.Value))
        End If
    Next celHeader
    For Each celHeader In rngHeaders
        If celHeader.Value Like "HoW*?_*" Or celHeader.Value Like "HoW*??_*" Then
            iCountHoWs = Application.WorksheetFunction.Max(iCountHoWs, iEquipID(celHeader.Value))
        End If
    Next celHeader
    For Each celHeader In rngHeaders
        If celHeader.Value Like "Z*?_*" Or celHeader.Value Like "Z*??_*" Then
            iCountZs = Application.WorksheetFunction.Max(iCountZs, iEquipID(celHeader.Value))
        End If
    Next celHeader

ProcExit:
    On Error Resume Next
    Set WS = Nothing
    Set rngHeaders = Nothing
    Set celHeader = Nothing
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
'    If Err.Number = 1004 Then
'        MsgBox "You must be on a sheet with a chart to use this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
'    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
'        MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
'    End If
    Resume ProcExit
    Resume
End Sub

Sub moveCharts2columns()
    Dim i As Integer

    Application.ScreenUpdating = False
    On Error Resume Next

    With ActiveSheet.ChartObjects(1)
        .Top = 0
        .Left = Range("D1").Left + 1
        .Height = 316.5    '4.4 inches high
        .Width = 432    '6.0 inches wide

        iChtObj = 1
        ActiveSheet.ChartObjects(iChtObj).Activate
        Call FormatChartStandard
        With .Chart
            If ActiveChart.SeriesCollection.Count <= 2 Then
                strTitle1 = ActiveChart.SeriesCollection(1).Name
                .Axes(xlValue, xlPrimary).HasTitle = True
                .Axes(xlValue, xlPrimary).AxisTitle.Characters.Text = strTitle1
                .Axes(xlValue).AxisTitle.Left = 5
                If ActiveChart.SeriesCollection.Count = 2 Then
                    strTitle2 = ActiveChart.SeriesCollection(2).Name
                    .SeriesCollection(2).AxisGroup = 2
                    .SeriesCollection(2).ChartType = xlXYScatterLinesNoMarkers
                    .Axes(xlValue, xlSecondary).HasTitle = True
                    .Axes(xlValue, xlSecondary).AxisTitle.Characters.Text = strTitle2
                End If
            Else
                Call AddAxisLabels
            End If

            .ChartArea.Border.LineStyle = 0
            '            .Legend.Height = .Legend.Height - 1
            '            .Legend.Height = .Legend.Height + 1

            .Axes(xlCategory).TickLabels.Font.Size = 9
            .HasTitle = False
            On Error Resume Next
            .SetElement (msoElementChartTitleNone)
            On Error GoTo 0

            If .SeriesCollection.Count = 1 Then
                .HasLegend = False
                '                .ChartArea.Height = 320
            Else
                '                .ChartArea.Height = 320 + .Legend.Height
                .Legend.Position = xlTop
            End If
            ActiveSheet.ChartObjects(iChtObj).Height = 316.5
            With .PlotArea
                .Top = 14.85
                .Height = 215.15
                If ActiveSheet.ChartObjects(iChtObj).Chart.HasLegend = True Then
                    .Top = 4 + ActiveSheet.ChartObjects(iChtObj).Chart.Legend.Height
                    .Height = .Height - ActiveSheet.ChartObjects(iChtObj).Chart.Legend.Height
                End If
                .Width = 390
                .Left = 10
                .InsideLeft = 60
                '                If ActiveSheet.ChartObjects(iChtObj).Chart.SeriesCollection.Count = 1 Then .Width = 430
            End With
        End With
    End With


    For i = 2 To ActiveSheet.ChartObjects.Count
        ActiveSheet.ChartObjects(i).Height = ActiveSheet.ChartObjects(1).Height
        ActiveSheet.ChartObjects(i).Width = ActiveSheet.ChartObjects(1).Width
    Next i

    '''''''''''''''''''''''

    For iChtObj = 2 To ActiveSheet.ChartObjects.Count
        ActiveSheet.ChartObjects(iChtObj).Activate
        Call FormatChartStandard

        With ActiveSheet.ChartObjects(iChtObj).Chart
            If ActiveChart.SeriesCollection.Count <= 2 Then
                strTitle1 = ActiveChart.SeriesCollection(1).Name
                .Axes(xlValue, xlPrimary).HasTitle = True
                .Axes(xlValue, xlPrimary).AxisTitle.Characters.Text = strTitle1
                .Axes(xlValue).AxisTitle.Left = 5
                If ActiveChart.SeriesCollection.Count = 2 Then
                    strTitle2 = ActiveChart.SeriesCollection(2).Name
                    .SeriesCollection(2).AxisGroup = 2
                    .SeriesCollection(2).ChartType = xlXYScatterLinesNoMarkers
                    .Axes(xlValue, xlSecondary).HasTitle = True
                    .Axes(xlValue, xlSecondary).AxisTitle.Characters.Text = strTitle2
                End If
            Else
                Call AddAxisLabels
            End If

            .ChartArea.Border.LineStyle = 0
            '            .Legend.Height = .Legend.Height - 1
            '            .Legend.Height = .Legend.Height + 1

            .Axes(xlCategory).TickLabels.Font.Size = 9
            .HasTitle = False
            On Error Resume Next
            .SetElement (msoElementChartTitleNone)
            On Error GoTo 0

            If .SeriesCollection.Count = 1 Then
                .HasLegend = False
                '                .ChartArea.Height = 320
            Else
                '                .ChartArea.Height = 320 + .Legend.Height
                .Legend.Position = xlTop
            End If
            ActiveSheet.ChartObjects(iChtObj).Height = 316.5
            With .PlotArea
                .Top = 14.85
                .Height = 215.15
                If ActiveSheet.ChartObjects(iChtObj).Chart.HasLegend = True Then
                    .Top = 4 + ActiveSheet.ChartObjects(iChtObj).Chart.Legend.Height
                    .Height = .Height - ActiveChart.Legend.Height
                End If
                .Width = ActiveSheet.ChartObjects(1).Chart.PlotArea.InsideWidth _
                         + .Width - .InsideWidth
                .Left = ActiveSheet.ChartObjects(1).Chart.PlotArea.Left
                .InsideLeft = ActiveSheet.ChartObjects(1).Chart.PlotArea.InsideLeft
                '                    - .InsideWidth
                '                If ActiveSheet.ChartObjects(iChtObj).Chart.SeriesCollection.Count = 1 Then .Width = 430
            End With
        End With
    Next iChtObj

    '''''''''''''''''''''''
    For i = 3 To ActiveSheet.ChartObjects.Count Step 2
        ActiveSheet.ChartObjects(i).Top = ActiveSheet.ChartObjects(i - 2).Top + ActiveSheet.ChartObjects(i - 2).Height + 0
        ActiveSheet.ChartObjects(i).Left = ActiveSheet.ChartObjects(1).Left
    Next i

    For i = 2 To ActiveSheet.ChartObjects.Count Step 2
        ActiveSheet.ChartObjects(i).Top = ActiveSheet.ChartObjects(i - 1).Top
        ActiveSheet.ChartObjects(i).Left = ActiveSheet.ChartObjects(i - 1).Left + ActiveSheet.ChartObjects(i - 1).Width + 0
    Next i

    Application.ScreenUpdating = True
End Sub  'moveCharts2columns

Sub moveScatterCharts2columns(iptName As Integer)
    Dim i As Integer

    Application.ScreenUpdating = False
    On Error Resume Next

    With ActiveSheet.ChartObjects(1)
        .Top = 0
        .Left = Range("E1").Left + 1
        .Height = 316.5    '4.4 inches high
        .Width = 432    '6.0 inches wide

        iChtObj = 1
        ActiveSheet.ChartObjects(iChtObj).Activate
        '        Call FormatScatterChartStandard
        With ActiveChart
            If .SeriesCollection.Count > 0 Then
                strTitle1 = Mid(.SeriesCollection(1).Formula, InStr(1, .SeriesCollection(1).Formula, ",") + 16, 2)
                strTitle1 = Evaluate(ActiveSheet.Names(ActiveSheet.Name & "!pt" & iptName & "FieldName" & strTitle1).RefersTo)
                strTitle1 = Right(strTitle1, Len(strTitle1) - InStr(1, strTitle1, " "))
                .Axes(xlCategory, xlPrimary).HasTitle = True
                .SetElement (msoElementPrimaryCategoryAxisTitleAdjacentToAxis)
                .Axes(xlCategory, xlPrimary).AxisTitle.Characters.Text = strTitle1
                If ActiveChart.SeriesCollection.Count <= 2 Then
                    strTitle1 = .SeriesCollection(1).Name
                    .Axes(xlValue, xlPrimary).HasTitle = True
                    .Axes(xlValue, xlPrimary).AxisTitle.Characters.Text = strTitle1
                    .Axes(xlValue).AxisTitle.Left = 5
                    If ActiveChart.SeriesCollection.Count = 3 Then
                        strTitle2 = ActiveChart.SeriesCollection(3).Name
                        ActiveChart.SeriesCollection(3).AxisGroup = 2
                        '                    .SeriesCollection(2).ChartType = xlXYScatterLinesNoMarkers
                        .Axes(xlValue, xlSecondary).HasTitle = True
                        .Axes(xlValue, xlSecondary).AxisTitle.Characters.Text = strTitle2
                    End If
                Else
                    Call AddAxisLabels
                End If


                With .Axes(xlCategory, xlPrimary)
                    .MinimumScale = 0
                    If Right(.AxisTitle.Characters.Text, 6) = "TempSa" Then
                    .MinimumScale = 40
                    End If
                    If Right(.AxisTitle.Characters.Text, 6) = "TempOa" Then
                    .MinimumScale = 20
'                    .MinimumScale = xlAutomatic
                    End If
                    '        .MaximumScale = 100
                    .TickLabels.NumberFormat = "0"
                End With



                .ChartArea.Border.LineStyle = 0
                '   .Legend.Height = .Legend.Height - 1
                '   .Legend.Height = .Legend.Height + 1

                .Axes(xlCategory).TickLabels.Font.Size = 9
                .HasTitle = False
                On Error Resume Next
                .SetElement (msoElementChartTitleNone)
                On Error GoTo 0

                If .SeriesCollection.Count = 1 Then
                    .HasLegend = False
                    '   .ChartArea.Height = 320
                Else
                    '  .ChartArea.Height = 320 + .Legend.Height
                    .Legend.Position = xlTop
                End If
                ActiveSheet.ChartObjects(iChtObj).Height = 316.5
                With .PlotArea
                    .Top = 14.85
                    .Height = 265
                    If ActiveSheet.ChartObjects(iChtObj).Chart.HasLegend = True Then
                        .Top = 4 + ActiveSheet.ChartObjects(iChtObj).Chart.Legend.Height
                        .Height = .Height - ActiveSheet.ChartObjects(iChtObj).Chart.Legend.Height
                    End If
                    .Width = 390
                    .Left = 10
                    .InsideLeft = 60
                    '   If ActiveSheet.ChartObjects(iChtObj).Chart.SeriesCollection.Count = 1 Then .Width = 430
                End With
            End If
        End With
    End With


    For i = 2 To ActiveSheet.ChartObjects.Count
        ActiveSheet.ChartObjects(i).Height = ActiveSheet.ChartObjects(1).Height
        ActiveSheet.ChartObjects(i).Width = ActiveSheet.ChartObjects(1).Width
    Next i

    '''''''''''''''''''''''

    For iChtObj = 2 To ActiveSheet.ChartObjects.Count
        ActiveSheet.ChartObjects(iChtObj).Activate
        '        Call FormatScatterChartStandard

        ActiveSheet.ChartObjects(iChtObj).Select
        With ActiveChart
            If .SeriesCollection.Count > 0 Then
''''                strTitle1 = rngData(1, 1).Value
''''                .Axes(xlCategory, xlPrimary).HasTitle = True
''''                '            .SetElement (msoElementPrimaryCategoryAxisTitleAdjacentToAxis)
''''                .Axes(xlCategory, xlPrimary).AxisTitle.Characters.Text = strTitle1
                strTitle1 = Mid(.SeriesCollection(1).Formula, InStr(1, .SeriesCollection(1).Formula, ",") + 16, 2)
                strTitle1 = Evaluate(ActiveSheet.Names(ActiveSheet.Name & "!pt" & iptName & "FieldName" & strTitle1).RefersTo)
                strTitle1 = Right(strTitle1, Len(strTitle1) - InStr(1, strTitle1, " "))
                .Axes(xlCategory, xlPrimary).HasTitle = True
                .SetElement (msoElementPrimaryCategoryAxisTitleAdjacentToAxis)
                .Axes(xlCategory, xlPrimary).AxisTitle.Characters.Text = strTitle1
                If .SeriesCollection.Count <= 2 Then
                    strTitle1 = ActiveChart.SeriesCollection(1).Name
                    .Axes(xlValue, xlPrimary).HasTitle = True
                    .Axes(xlValue, xlPrimary).AxisTitle.Characters.Text = strTitle1
                    .Axes(xlValue).AxisTitle.Left = 5
                    If ActiveChart.SeriesCollection.Count = 2 Then
                        strTitle2 = ActiveChart.SeriesCollection(2).Name
                        .SeriesCollection(2).AxisGroup = 2
                        '                    .SeriesCollection(2).ChartType = xlXYScatterLinesNoMarkers
                        .Axes(xlValue, xlSecondary).HasTitle = True
                        .Axes(xlValue, xlSecondary).AxisTitle.Characters.Text = strTitle2
                    End If
                Else
                    Call AddAxisLabels
                End If


                With .Axes(xlCategory, xlPrimary)
                    .MinimumScale = 0
                    If Right(.AxisTitle.Characters.Text, 6) = "TempSa" Then
                    .MinimumScale = 40
                    End If
                    If Right(.AxisTitle.Characters.Text, 6) = "TempOa" Then
                    .MinimumScale = 20
'                    .MinimumScale = xlAutomatic
                    End If
                    '        .MaximumScale = 100
                    .TickLabels.NumberFormat = "0"
                End With



                .ChartArea.Border.LineStyle = 0
                '            .Legend.Height = .Legend.Height - 1
                '            .Legend.Height = .Legend.Height + 1

                .Axes(xlCategory).TickLabels.Font.Size = 9
                .HasTitle = False
                On Error Resume Next
                .SetElement (msoElementChartTitleNone)
                On Error GoTo 0

                If .SeriesCollection.Count = 1 Then
                    .HasLegend = False
                    '                .ChartArea.Height = 320
                Else
                    '                .ChartArea.Height = 320 + .Legend.Height
                    .Legend.Position = xlTop
                End If
                ActiveSheet.ChartObjects(iChtObj).Height = 316.5
                With .PlotArea
                    .Top = 14.85
                    .Height = 265
                    If ActiveSheet.ChartObjects(iChtObj).Chart.HasLegend = True Then
                        .Top = 4 + ActiveSheet.ChartObjects(iChtObj).Chart.Legend.Height
                        .Height = .Height - ActiveChart.Legend.Height
                    End If
                    .Width = ActiveSheet.ChartObjects(1).Chart.PlotArea.InsideWidth _
                             + .Width - .InsideWidth
                    .Left = ActiveSheet.ChartObjects(1).Chart.PlotArea.Left
                    .InsideLeft = ActiveSheet.ChartObjects(1).Chart.PlotArea.InsideLeft
                    '                    - .InsideWidth
                    '                If ActiveSheet.ChartObjects(iChtObj).Chart.SeriesCollection.Count = 1 Then .Width = 430
                End With
            End If
        End With
    Next iChtObj

    '''''''''''''''''''''''
    For i = 3 To ActiveSheet.ChartObjects.Count Step 2
        ActiveSheet.ChartObjects(i).Top = ActiveSheet.ChartObjects(i - 2).Top + ActiveSheet.ChartObjects(i - 2).Height + 0
        ActiveSheet.ChartObjects(i).Left = ActiveSheet.ChartObjects(1).Left
    Next i

    For i = 2 To ActiveSheet.ChartObjects.Count Step 2
        ActiveSheet.ChartObjects(i).Top = ActiveSheet.ChartObjects(i - 1).Top
        ActiveSheet.ChartObjects(i).Left = ActiveSheet.ChartObjects(i - 1).Left + ActiveSheet.ChartObjects(i - 1).Width + 0
    Next i

    Application.ScreenUpdating = True
End Sub    'moveScatterCharts2columns

Sub AxesChoices()
    Dim mySeries As Series
    Dim iStatus As Integer

    If ActiveChart.SeriesCollection.Count > 1 Then
        For Each mySeries In ActiveChart.SeriesCollection
'            If Right(mySeries.Name, Len(mySeries.Name) - InStrRev(mySeries.Name, "_")) = "Status" Then iStatus = iStatus + 1
            If Right(mySeries.Name, 6) = "Status" Then iStatus = iStatus + 1
            If Right(mySeries.Name, 3) = "Occ" Then iStatus = iStatus + 1
        Next mySeries
        If iStatus > 0 Then
            If iStatus < ActiveChart.SeriesCollection.Count Then
                For Each mySeries In ActiveChart.SeriesCollection
'                    If Right(mySeries.Name, Len(mySeries.Name) - InStrRev(mySeries.Name, "_")) = "Status" Then mySeries.Axis.AxisGroup = 2
                    If Right(mySeries.Name, 6) = "Status" Then mySeries.AxisGroup = 2
                    If Right(mySeries.Name, 3) = "Occ" Then mySeries.AxisGroup = 2
                Next mySeries
            End If
        Else
            If ActiveChart.SeriesCollection.Count = 2 Then ActiveChart.SeriesCollection(2).AxisGroup = 2
        End If
    End If
End Sub

Sub AddAxisLabels()
    Dim strSeriesMeasureEnd(1 To 10) As String
    Dim strSeriesUnits(1 To 10) As String
    Dim rng As Range
    Dim rng2 As Range
    Dim iMeasureEnd(1 To 10) As Integer
    Dim iSeries As Integer
    Dim iSeriesMax As Integer
    Dim strPriAxisTitle As String
    Dim strSecAxisTitle As String
    Dim iSeries2 As Integer

On Error Resume Next
Call AxesChoices

    strPriAxisTitle = ""
    strSecAxisTitle = ""

    Set rng = ThisWorkbook.Worksheets("AxisLabelList").Range("D2:D31")
    Set rng2 = ThisWorkbook.Worksheets("AxisLabelList").Range("D2")

    iSeriesMax = ActiveChart.SeriesCollection.Count
    If iSeriesMax > 10 Then iSeriesMax = 10

    For iSeries = 1 To iSeriesMax
        strSeriesMeasureEnd(iSeries) = ""
        strSeriesUnits(iSeries) = ""
        Set mySeries = ActiveChart.SeriesCollection(iSeries)

        If mySeries.AxisGroup = 1 Then
            strSeriesMeasureEnd(iSeries) = Right(mySeries.Name, Len(mySeries.Name) - InStrRev(mySeries.Name, "_"))
            iMeasureEnd(iSeries) = Application.WorksheetFunction.Match(strSeriesMeasureEnd(iSeries), rng, 0)
            strSeriesUnits(iSeries) = rng2.Offset(iMeasureEnd(iSeries) - 1, 1).Value
        End If
    Next iSeries
    For iSeries = 1 To iSeriesMax '- 1
        For iSeries2 = iSeries + 1 To iSeriesMax
            If strSeriesUnits(iSeries) = strSeriesUnits(iSeries2) Then strSeriesUnits(iSeries2) = ""
        Next iSeries2
        If strPriAxisTitle = "" Then
            strPriAxisTitle = strSeriesUnits(iSeries)
        Else
            If strSeriesUnits(iSeries) <> "" Then strPriAxisTitle = strPriAxisTitle & ", " & strSeriesUnits(iSeries)
        End If
    Next iSeries
    With ActiveChart.Axes(xlValue, xlPrimary)
        .HasTitle = True
        .AxisTitle.Characters.Text = strPriAxisTitle
    End With

    For iSeries = 1 To iSeriesMax
        strSeriesMeasureEnd(iSeries) = ""
        strSeriesUnits(iSeries) = ""
        Set mySeries = ActiveChart.SeriesCollection(iSeries)

        If mySeries.AxisGroup = 2 Then
            strSeriesMeasureEnd(iSeries) = Right(mySeries.Name, Len(mySeries.Name) - InStrRev(mySeries.Name, "_"))
            iMeasureEnd(iSeries) = Application.WorksheetFunction.Match(strSeriesMeasureEnd(iSeries), rng, 0)
            strSeriesUnits(iSeries) = rng2.Offset(iMeasureEnd(iSeries) - 1, 1).Value
        End If
    Next iSeries
    For iSeries = 1 To iSeriesMax '- 1
        For iSeries2 = iSeries + 1 To iSeriesMax
            If strSeriesUnits(iSeries) = strSeriesUnits(iSeries2) Then strSeriesUnits(iSeries2) = ""
        Next iSeries2
        If strSecAxisTitle = "" Then
            strSecAxisTitle = strSeriesUnits(iSeries)
        Else
            If strSeriesUnits(iSeries) <> "" Then strSecAxisTitle = strSecAxisTitle & ", " & strSeriesUnits(iSeries)
        End If
    Next iSeries
    With ActiveChart.Axes(xlValue, xlSecondary)
        .HasTitle = True
        .AxisTitle.Characters.Text = strSecAxisTitle
    End With


On Error GoTo 0
Set mySeries = Nothing
End Sub
