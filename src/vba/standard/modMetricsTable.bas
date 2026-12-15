Attribute VB_Name = "modMetricsTable"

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

Sub TestItTable()
        Call MetricsTable("ptMetricsDaytypeOccupancy", "Daytype", "Occupancy")
End Sub

Sub MetricsTable(strWSname As String, strMetricField1 As String, strMetricField2 As String)
'  This sub takes the data from 2 PivotTables and uses the GETPIVOTDATA function to create
'  a different presentation of the data.

   'Called by MetricsDaytypeOccupancySF
   'Called by MetricsDaytypeOccupancyR
   
   'Calls MetricsTableFormats(iCountMetricField1, iCountMetricField2)
   'Calls SelectionFilters
   'Calls ListPageFields
   'Calls MetricsTableDataVal

    Dim WS As Worksheet
    Dim iCountMetricField1 As Integer
    Dim iCountMetricField2 As Integer
    Dim iItem As Integer
    Dim iOffset As Integer
    Dim rngMetric1 As Range
    Dim rngMetric2 As Range
    
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Range("C26").Formula = "Points"
    Range("D26").Formula = "All Data"

    iCountMetricField1 = Worksheets("pt1").PivotTables("ptECAM1").PivotFields(strMetricField1).PivotItems.Count
    iCountMetricField2 = Worksheets("pt1").PivotTables("ptECAM1").PivotFields(strMetricField2).PivotItems.Count

    For iItem = 1 To iCountMetricField1
        iOffset = iItem
        Range("D26").Offset(0, iOffset).Value = Worksheets(strWSname).PivotTables("ptECAM1").PivotFields(strMetricField1).PivotItems(iItem).Value
    Next iItem
    For iItem = 1 To iCountMetricField2
        iOffset = iCountMetricField1 + iItem
        Range("D26").Offset(0, iOffset).Value = Worksheets(strWSname).Range("I27").Offset(0, iItem).Value
        Range("D26").Offset(0, iOffset).NumberFormat = Worksheets(strWSname).Range("I27").Offset(0, iItem).NumberFormat
    Next iItem

    Set WS = Worksheets(strWSname)
    WS.Visible = xlSheetVeryHidden

    If WS.Range("B28") <> "Total" Then
        WS.Range(WS.Range("B28"), WS.Range("B27").End(xlDown)).Copy destination:=Range("C27")
    Else
        WS.Range("B26").Copy destination:=Range("C27")
    End If
    Columns("C:I").EntireColumn.AutoFit

    Set rngMetric1 = Range(Range("E27"), Range("C26").End(xlDown).Offset(0, 1 + iCountMetricField1))
    Set rngMetric2 = Range(Range("E27").Offset(0, iCountMetricField1), Range("C26").End(xlDown).Offset(0, 1 + iCountMetricField1 + iCountMetricField2))
    
    Range("D27").FormulaR1C1 = _
    "=IF(ISERROR(GETPIVOTDATA(T(RC3)," & strWSname & "!R24C9)),NA(), GETPIVOTDATA(T(RC3)," & strWSname & "!R24C9))"
    On Error Resume Next
    Range("D27").AutoFill destination:=Range(Range("D27"), Range("C26").End(xlDown).Offset(0, 1)), Type:=xlFillDefault
    
    Range("E27").FormulaR1C1 = _
    "=IF(ISERROR(GETPIVOTDATA(T(RC3)," & strWSname & "!R24C2," & """" & strMetricField1 & """" & ",R26C)),NA(), GETPIVOTDATA(T(RC3)," & strWSname & "!R24C2," & """" & strMetricField1 & """" & ",R26C))"
    Range("E27").AutoFill destination:=Range(Range("E27"), Range("E27").Offset(0, -1 + iCountMetricField1)), Type:=xlFillDefault
    Range(Range("E27"), Range("E27").Offset(0, -1 + iCountMetricField1)).AutoFill destination:=rngMetric1, Type:=xlFillDefault
    
    Range("E27").Offset(0, iCountMetricField1).FormulaR1C1 = _
    "=IF(ISERROR(GETPIVOTDATA(T(RC3)," & strWSname & "!R20C9," & """" & strMetricField2 & """" & ",R26C)),NA(),GETPIVOTDATA(T(RC3)," & strWSname & "!R20C9," & """" & strMetricField2 & """" & ",R26C))"
    Range("E27").Offset(0, iCountMetricField1).AutoFill destination:=Range(Range("E27").Offset(0, iCountMetricField1), Range("E27").Offset(0, -1 + iCountMetricField1 + iCountMetricField2)), Type:=xlFillDefault
    Range(Range("E27").Offset(0, iCountMetricField1), Range("E27").Offset(0, -1 + iCountMetricField1 + iCountMetricField2)).AutoFill _
        destination:=rngMetric2, Type:=xlFillDefault
    On Error GoTo 0

    Call MetricsTableFormats(iCountMetricField1, iCountMetricField2)
    Call SelectionFilters
    Call ListPageFields
    Call MetricsTableDataVal

    Application.EnableEvents = True
    Set WS = Nothing
    Set rngMetric1 = Nothing
    Set rngMetric3 = Nothing
End Sub 'MetricsTable

Sub MetricsTableFormats(iCountMetricField1 As Integer, iCountMetricField2 As Integer)
'~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~`
    Dim iItem As Integer
    Dim iOffset As Integer

'    For iItem = 1 To iCountMetricField1
'        iOffset = iItem
'        Range("D26").Offset(0, iOffset).Formula = Worksheets(strWSname).PivotTables("ptECAM1").PivotFields(strMetricField1).PivotItems(iItem).Value
'    Next iItem
'    For iItem = 1 To iCountMetricField2
'        iOffset = iCountMetricField1 + iItem
'        Range("D26").Offset(0, iOffset).Formula = Worksheets(strWSname).PivotTables("ptECAM2").PivotFields(strMetricField2).PivotItems(iItem).Value
'    Next iItem
'~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~`

' Set Font for Entire Table
With Range(Range("IV26").End(xlToLeft), Range("C26").End(xlDown)).Font
        .Name = "Arial"
        .Size = 12
        .ColorIndex = xlAutomatic
    End With

' Color and Bold Font for Headers
    With Range(Range("C26"), Range("IV26").End(xlToLeft)).Font
        .FontStyle = "Bold"
        .ColorIndex = 2
    End With
    Range(Range("C26"), Range("IV26").End(xlToLeft)).Interior.ColorIndex = 25

' Set alignment for data Headers
    Range(Range("D26"), Range("IV26").End(xlToLeft)).HorizontalAlignment = xlRight
    
' Set NumberFormat for data
    Range(Range("IV27").End(xlToLeft), Range("C26").End(xlDown)).NumberFormat = "0.00"
    
' Set column width for Points column
    Columns("C:C").EntireColumn.AutoFit
' Set column width for data columns
    Range(Range("D26"), Range("IV26").End(xlToLeft)).ColumnWidth = 12.29

' Set table outline borders
    With Range(Range("IV26").End(xlToLeft), Range("C26").End(xlDown))
        .Borders(xlEdgeLeft).LineStyle = xlContinuous
        .Borders(xlEdgeLeft).ColorIndex = xlAutomatic
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeRight).LineStyle = xlContinuous
        .Borders(xlEdgeRight).ColorIndex = xlAutomatic
    End With

' Set left borders for first Metric area
    With Range(Range("D26"), Range("C26").End(xlDown).Offset(0, 1))
        .Borders(xlEdgeLeft).LineStyle = xlContinuous
        .Borders(xlEdgeLeft).ColorIndex = xlAutomatic
        .Borders(xlEdgeRight).LineStyle = xlContinuous
        .Borders(xlEdgeRight).ColorIndex = xlAutomatic
    End With
' Set left borders for second Metric area
    With Range(Range("C26").Offset(0, 2 + iCountMetricField1), Range("C26").End(xlDown).Offset(0, 2 + iCountMetricField1))
        .Borders(xlEdgeLeft).LineStyle = xlContinuous
        .Borders(xlEdgeLeft).ColorIndex = xlAutomatic
    End With
' Set header border for all data column
    With Range("D26")
        .Borders(xlEdgeLeft).LineStyle = xlContinuous
        .Borders(xlEdgeRight).LineStyle = xlContinuous
        .Borders(xlEdgeLeft).ColorIndex = 2
        .Borders(xlEdgeRight).ColorIndex = 2
    End With
' Set header border for second metric
    With Range("C26").Offset(0, 2 + iCountMetricField1)
        .Borders(xlEdgeLeft).LineStyle = xlContinuous
        .Borders(xlEdgeLeft).ColorIndex = 2
    End With
    
' Set shading for data area
    Range(Range("IV27").End(xlToLeft), Range("C26").End(xlDown)).Interior.ColorIndex = 52
End Sub 'MetricsTableFormats

Sub ChartMetricsSF()
    Dim WS As Worksheet
    Application.ScreenUpdating = False

    Set WS = Worksheets("MetricsPerSF")

    Charts.Add
    With ActiveChart
        .ChartType = xlColumnStacked
        .SetSourceData source:=WS.Range(WS.Range("C26:J26"), WS.Range("C26").End(xlDown)), _
                       PlotBy:=xlRows
        .Location where:=xlLocationAsObject, Name:="MetricsPerSF"
    End With

    With ActiveSheet.ChartObjects(1)
        .Left = Range("C1").Left + 1
        .Top = Range("C1").Top
        .Height = Range("C25").Top - Range("C1").Top
        .Width = Range("K25").Left - Range("C25").Left
    End With

    With ActiveChart
        With .ChartArea
            .AutoScaleFont = False
            .Font.Name = "Arial"
            .Border.LineStyle = 0
        End With
        .HasTitle = True
        .ChartTitle.Characters.Text = "Average Electrical Demand"
        With .Axes(xlCategory, xlPrimary)
            .HasTitle = True
            .AxisTitle.Characters.Text = "Time Category"
            .AxisTitle.Font.Size = 11
            ' .AxisTitle.Left isn't a great location in Excel 2003
            .AxisTitle.Left = 336
            .AxisTitle.Top = 278
        End With
        With .Axes(xlValue, xlPrimary)
            .HasTitle = True
            .AxisTitle.Characters.Text = "Watts per Sq. Foot"
            .MajorTickMark = xlNone
            .MinorTickMark = xlNone
            .TickLabelPosition = xlNextToAxis
            .TickLabels.NumberFormat = "0.0"
            .AxisTitle.Font.Size = 11
            .TickLabels.AutoScaleFont = False
            .TickLabels.Font.Size = 11
            With .MajorGridlines.Border
                .ColorIndex = 8
                .Weight = xlHairline
                .LineStyle = xlContinuous
            End With
        End With
        .HasLegend = True
        With .Legend
            On Error Resume Next
            .Position = xlLeft
            .Position = xlLegendPositionLeft
            On Error GoTo 0
            .Interior.ColorIndex = 52
            .Font.Size = 8
        End With
        With .ChartTitle
            .Left = 300
            .Top = 4
            .Font.Size = 12
            .Font.FontStyle = "Bold"
        End With
        With .PlotArea
            .Top = 21
            .Height = 260
            .Width = 480   'Excel 2003 version was .Width = 430.  First Excel 2007 version was 425, excluding Holiday Daytype.
            .Interior.ColorIndex = 52
        End With
        With .Axes(xlCategory, xlPrimary)
            ' Repeated commands from above since needed order was different in Excel 2003 and 2007
            .AxisTitle.Left = 325
            .AxisTitle.Top = 282
        End With

    End With
    Range("A1").Select

    Application.ScreenUpdating = True
End Sub

Sub SelectionFilters()
    Application.ScreenUpdating = False
    Range("A9").Formula = "Year"
    Range("A10").Formula = "Month"
    Range("A11").Formula = "MonthYr"
    Range("A12").Formula = "Day"
    Range("A13").Formula = "Hour"
    Range("A14").Formula = "Daytype"
    Range("A15").Formula = "Weekday"
    Range("A16").Formula = "Occupancy"
    Range("A17").Formula = "Holiday"
    Range("A18").Formula = "5degBin"
    Range("A19").Formula = "1degBin"
    With Range("A9:B19")
        .Interior.ColorIndex = 52
        .Borders(xlEdgeLeft).LineStyle = xlContinuous
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeRight).LineStyle = xlContinuous
        .Borders(xlInsideVertical).LineStyle = xlContinuous
    End With
    Columns("A:A").EntireColumn.AutoFit
    '    Application.ScreenUpdating = True
End Sub

Sub ListPageFields()
    Dim Pt As PivotTable
    Dim iPitem As Integer
    Dim iPfield As Integer
    Dim WS As Worksheet
    Dim rng As Range

    Application.ScreenUpdating = False

    On Error Resume Next
    Worksheets("shPageFields").Visible = True
    Application.DisplayAlerts = False
    Worksheets("shPageFields").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Worksheets.Add
    ActiveSheet.Name = "shPageFields"
    Set WS = Worksheets("shPageFields")
    Set Pt = Worksheets("pt1").PivotTables(1)

    With WS
        .Range("A1").Formula = "Year"
        .Range("B1").Formula = "Month"
        .Range("C1").Formula = "MonthYr"
        .Range("D1").Formula = "Day"
        .Range("E1").Formula = "Hour"
        .Range("F1").Formula = "Daytype"
        .Range("G1").Formula = "Weekday"
        .Range("H1").Formula = "Occupancy"
        .Range("I1").Formula = "Holiday"
        .Range("J1").Formula = "5degBin"
        .Range("K1").Formula = "1degBin"
        .Range("A2:K2").Value = "(All)"
    End With

    With Pt.PivotFields("Year")
        For iPitem = 1 To .PivotItems.Count
            WS.Range("A1").Offset(iPitem + 1) = .PivotItems(iPitem)
        Next iPitem
    End With
    With Pt.PivotFields("Month")
        For iPitem = 1 To .PivotItems.Count
            WS.Range("B1").Offset(iPitem + 1) = .PivotItems(iPitem)
        Next iPitem
    End With
    With Pt.PivotFields("MonthYr")
        For iPitem = 1 To .PivotItems.Count
            WS.Range("C1").Offset(iPitem + 1) = .PivotItems(iPitem)
        Next iPitem
    End With
    With Pt.PivotFields("Day")
        For iPitem = 1 To .PivotItems.Count
            WS.Range("D1").Offset(iPitem + 1) = .PivotItems(iPitem)
        Next iPitem
    End With
    With Pt.PivotFields("Hour")
        For iPitem = 1 To .PivotItems.Count
            WS.Range("E1").Offset(iPitem + 1) = .PivotItems(iPitem)
        Next iPitem
    End With
    With Pt.PivotFields("Daytype")
        For iPitem = 1 To .PivotItems.Count
            WS.Range("F1").Offset(iPitem + 1) = .PivotItems(iPitem)
        Next iPitem
    End With
    With Pt.PivotFields("Weekday")
        For iPitem = 1 To .PivotItems.Count
            WS.Range("G1").Offset(iPitem + 1) = .PivotItems(iPitem)
        Next iPitem
    End With
    With Pt.PivotFields("Occupancy")
        For iPitem = 1 To .PivotItems.Count
            WS.Range("H1").Offset(iPitem + 1) = .PivotItems(iPitem)
        Next iPitem
    End With
    With Pt.PivotFields("Holiday")
        For iPitem = 1 To .PivotItems.Count
            WS.Range("I1").Offset(iPitem + 1) = .PivotItems(iPitem)
        Next iPitem
    End With

    With Pt.PivotFields("5degBin")
        For iPitem = 1 To .PivotItems.Count
            WS.Range("J1").Offset(iPitem + 1) = .PivotItems(iPitem)
        Next iPitem
    End With
    With Pt.PivotFields("1degBin")
        For iPitem = 1 To .PivotItems.Count
            WS.Range("K1").Offset(iPitem + 1) = .PivotItems(iPitem)
        Next iPitem
    End With

    For iPfield = 1 To 11
        Set rng = Range(Range("A2").Offset(0, iPfield - 1), _
                        Range("A1").Offset(0, iPfield - 1).End(xlDown))
        ActiveWorkbook.Names.Add Name:="ListPivItems" & Range("A1").Offset(0, iPfield - 1).Value, _
                                 RefersTo:=rng
        ActiveWorkbook.Names("ListPivItems" & Range("A1").Offset(0, iPfield - 1).Value).Visible = False
    Next iPfield

    If Range("J3") <> "(blank)" Then
        Set rng = Range(Range("J3"), Range("J1").End(xlDown))
        Range("AA1").Copy
        rng.PasteSpecial Operation:=xlPasteSpecialOperationAdd
        rng.Sort key1:=Range("J3"), order1:=xlDescending, HEADER:=xlNo
    End If
    If Range("K3") <> "(blank)" Then
        Set rng = Range(Range("K3"), Range("K1").End(xlDown))
        Range("AA1").Copy
        rng.PasteSpecial Operation:=xlPasteSpecialOperationAdd
        rng.Sort key1:=Range("K3"), order1:=xlDescending, HEADER:=xlNo
    End If

    WS.Visible = xlVeryHidden
    Set rng = Nothing
    'Application.ScreenUpdating = true
End Sub

Sub MetricsTableDataVal()
    With Range("B9").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:= _
             xlBetween, Formula1:="=ListPivItemsYear"
    End With
    With Range("B10").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:= _
             xlBetween, Formula1:="=ListPivItemsMonth"
    End With
    With Range("B11").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:= _
             xlBetween, Formula1:="=ListPivItemsMonthYr"
    End With
    With Range("B12").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:= _
             xlBetween, Formula1:="=ListPivItemsDay"
    End With
    With Range("B13").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:= _
             xlBetween, Formula1:="=ListPivItemsHour"
    End With
    With Range("B14").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:= _
             xlBetween, Formula1:="=ListPivItemsDaytype"
    End With
    With Range("B15").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:= _
             xlBetween, Formula1:="=ListPivItemsWeekday"
    End With
    With Range("B16").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:= _
             xlBetween, Formula1:="=ListPivItemsOccupancy"
    End With
    With Range("B17").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:= _
             xlBetween, Formula1:="=ListPivItemsHoliday"
    End With
    With Range("B18").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:= _
             xlBetween, Formula1:="=ListPivItems5degBin"
    End With
    With Range("B19").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:= _
             xlBetween, Formula1:="=ListPivItems1degBin"
    End With
    Range("B9:B19").Value = "(All)"
    '    With Range("B9:B18").Validation
    '        .IgnoreBlank = True
    '        .InCellDropdown = True
    '        .InputTitle = ""
    '        .ErrorTitle = ""
    '        .InputMessage = ""
    '        .ErrorMessage = ""
    '        .ShowInput = True
    '        .ShowError = True
    '    End With
End Sub
