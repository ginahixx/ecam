Attribute VB_Name = "mod9zHistoryScrollBars"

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

Sub UpdateScrollBarScroll()
'This sub is used to get the PivotTable to update after changing the scroll bar.
'Updating the PivotTable causes the event code, Worksheet_PivotTableUpdate, to run, which changes the chart scale.
'Application.ScreenUpdating = False
'ActiveSheet.PivotTables("ptECAM1").PivotCache.Refresh
    Application.ScreenUpdating = False
Call HistoryScalesAdjust
Call UpdateScrollBarZoom
Application.ScreenUpdating = True
End Sub

Sub UpdateScrollBarZoom()
    Dim iZoom As Integer
    Dim dblInterval As Double
    Dim numRows As Long
    Dim numRowsMax As Long
    Dim iOffset As Integer
    Dim numFields As Integer
    Dim iField As Integer
    Dim iScrollChangeLg As Integer
    Dim iPlotHeightSave As Integer
'    Dim nPT As Integer
    Dim iptName As Integer

    Application.ScreenUpdating = False
    
    iPlotHeightSave = ActiveSheet.ChartObjects(1).Chart.PlotArea.Height

    iZoom = ActiveSheet.ScrollBars("SB2").Value
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!iOffset", RefersTo:="=$I$3"
    '    iOffset = Evaluate(ActiveSheet.Names("iOffset").RefersTo)
    dblInterval = Abs(Range("C28").Value - Range("C29").Value)
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!ptNumRowsMax", RefersTo:="=ptNumRowsAll-iOffset"
    iptName = 1
    '    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!ptNumRows", RefersTo:="=COUNTA(OFFSET(pt" & iPTname & "FirstDataCell,ptNumRowsAll-iOffset,-1,65500,1))"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!ptNumRows", RefersTo:="=ptNumRowsMax"

    ' copied from workbook
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!ptNumRowsAll", RefersTo:="=COUNTA(OFFSET(pt" & iptName & "FirstDataCell,1,-1,65500,1))"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!ptNumRowsMax", RefersTo:="=ptNumRowsAll-iOffset"
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!ptNumRows", RefersTo:="=ptNumRowsMax"

    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!pt" & iptName & "Field0Category", _
                             RefersTo:="=OFFSET(pt" & iptName & "FirstDataCell,1+ptNumRowsAll-ptNumRows-iOffset,-1,ptNumRows-1,1)"

    numRows = Evaluate(ActiveSheet.Names("ptNumRows").RefersTo)
    numRowsMax = Evaluate(ActiveSheet.Names("ptNumRowsMax").RefersTo)
    nPT = 1
'    iPTname = 1 * Right(WS.PivotTables(nPT).Name, 1)
    iptName = 1 * Right(WS.PivotTables(nPT).Name, Len(WS.PivotTables(nPT).Name) - 6)
    numFields = Evaluate(WS.Names("pt" & iptName & "NumFields").RefersTo)

    For iField = 1 To numFields
        myName = ActiveSheet.Name & "!pt" & "Field" & Format(iField, "00")
        ActiveWorkbook.Names.Add Name:=myName, RefersToR1C1:="=offset(pt" & iptName & "Field0Category,0," & iField & ",ptNumRows-1,1)"
    Next iField

    Select Case iZoom
        Case 0  'All Data
        Case 1  'Zoom to Year of Data
            If numRows > Int(365 / dblInterval) Then numRows = Int(365 / dblInterval) + 1
            numRows = Int(365 / dblInterval) + 1
        Case 2  'Zoom to Month of Data
            If numRows > Int(31 / dblInterval) Then numRows = Int(31 / dblInterval) + 1
            numRows = Int(31 / dblInterval) + 1
        Case 3  'Zoom to Week of Data
            If numRows > Int(7 / dblInterval) Then numRows = Int(7 / dblInterval) + 1
            numRows = Int(7 / dblInterval) + 1
        Case 4  'Zoom to Day of Data
            If numRows > Int(1 / dblInterval) Then numRows = Int(1 / dblInterval) + 1
            numRows = Int(1 / dblInterval) + 1
        Case 5  'Zoom to Hour of Data
            If numRows > Int(1 / 24 / dblInterval) Then numRows = Int(1 / 24 / dblInterval) + 1
            numRows = Int(1 / 24 / dblInterval) + 1
    End Select    'case iZoom
    If numRows > numRowsMax Then numRows = numRowsMax - 1
    ActiveWorkbook.Names.Add Name:=ActiveSheet.Name & "!ptNumRows", RefersTo:=numRows + 1

        If numRows - 1 <= 30000 Then
            iScrollChangeLg = numRows - 1
        Else
            iScrollChangeLg = 30000
        End If
        
'''''''''The following code is not changing the Scroll Bar .LargeChange.   ????????????????
'''''''''I've tried using Shapes collection, ScrollBars collection, nothing works.
    ActiveSheet.Shapes("SB1").Select
'    Selection.Select
    With Selection
        .SmallChange = 1
        .LargeChange = iScrollChangeLg
    End With
    
    ActiveSheet.ChartObjects(1).Chart.PlotArea.Height = iPlotHeightSave
    Range("N23").Select
    Application.ScreenUpdating = True

    ActiveSheet.PivotTables("ptECAM1").PivotCache.Refresh

End Sub
Sub CreateScrollBars()
Attribute CreateScrollBars.VB_Description = "Macro recorded 5/31/2010 by WilliamK"
Attribute CreateScrollBars.VB_ProcData.VB_Invoke_Func = " \n14"

    Dim maxValue As Double
    Dim intMin As Long
    Dim intMax As Long
    Dim dblInterval As Double
    
    dblInterval = Abs(Range("C28").Value - Range("C29").Value)
    intMin = 0
    intMax = Range("C27").End(xlDown).Row - Range("C27").Row - Range("C27").Row
    
    ActiveSheet.Rows(1).RowHeight = 60
    ActiveSheet.ScrollBars.Add(Range("E23").Left + 20, Range("E23").Top + 0.25, 400, 12.5).Select
    With Selection
        .Value = 0
        .Min = 0
        .Max = intMax
'        .SmallChange = Int(1 / dblInterval)
        .SmallChange = 1
        .LargeChange = Int(7 / dblInterval)
        .LinkedCell = "iOffset"
        .Display3DShading = True
        .Name = "SB1"
        .OnAction = "UpdateScrollBarScroll"
    End With
    ActiveSheet.ScrollBars.Add(Range("E25").Left + 20, Range("E25").Top + 0.25, 400, 12.5).Select
    With Selection
        .Value = 0
        .Min = 0
        .Max = 5
        .SmallChange = 1
        .LargeChange = 3
        .LinkedCell = "$I$4"
        .Name = "SB2"
        .Display3DShading = True
        .OnAction = "UpdateScrollBarZoom"
    End With
    
    Call TextForScrollBars
    Range("n25").Select
    
End Sub

Sub TextForScrollBars()
    Range("E22:M24").Font.Name = "Arial Black"
    With Range("F24")
        .HorizontalAlignment = xlRight
        .IndentLevel = 1
        .FormulaR1C1 = "All data"
    End With
    With Range("G24")
        .HorizontalAlignment = xlRight
        .IndentLevel = 0
        .FormulaR1C1 = "Year"
    End With
    With Range("H24")
        .HorizontalAlignment = xlLeft
        .IndentLevel = 3
        .FormulaR1C1 = "Month"
    End With
    With Range("J24")
        .HorizontalAlignment = xlLeft
        .IndentLevel = 0
        .FormulaR1C1 = "Week"
    End With
    With Range("K24")
        .HorizontalAlignment = xlRight
        .IndentLevel = 0
        .FormulaR1C1 = "Day"
    End With
    With Range("M24")
        .HorizontalAlignment = xlRight
        .IndentLevel = 3
        .FormulaR1C1 = "Hour"
    End With
    With Range("I22")
        .HorizontalAlignment = xlCenter
        .IndentLevel = 0
        .FormulaR1C1 = "Scroll through data"
    End With
End Sub
