Attribute VB_Name = "modSEMcommon"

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

Sub SEM_Names()
    ActiveWorkbook.Names.Add Name:="YesNo", RefersTo:=ActiveWorkbook.Worksheets("Lists").Range("AM2:AM3")
    ActiveWorkbook.Names.Add Name:="fuel_type", RefersTo:=ActiveWorkbook.Worksheets("Lists").Range("AN2:AN3")
    ActiveWorkbook.Names.Add Name:="elec_heat_type", RefersTo:=ActiveWorkbook.Worksheets("Lists").Range("AO2:AO4")
End Sub 'SEM_Names

Sub SEMtextWorksheets()
    If Not SheetExists("Lists") Then
        ThisWorkbook.Worksheets("Lists").Copy Before:=Worksheets(1)
        With Worksheets("Lists")
            .Range("P18:AB34").Delete Shift:=xlUp
            .Visible = xlVeryHidden
        End With
    End If
    
    Call SEM_Names
    Call Invoices
    Call CallLog
    Call ProjectLog
    Call ProjectData
End Sub 'SEMtextWorksheets

Sub ProjectData()
Dim objWindow As Window
Dim strMsg As String

    If SheetExists("Project Data") Then
        MsgBox "Delete existing Project Data worksheet if you would like to replace it.", , "Project Data worksheet already exists"
    Else
        Worksheets.Add Before:=Worksheets(1)
        ActiveSheet.Name = "Project Data"
        ActiveSheet.Tab.Color = 13020235

        Range("D1").Value = "DRAFT BETA"
        Range("C2").Value = "BPA RCM TOOL DRAFT"
        Range("E3").Value = "Today's Date:"
        Range("C5").Value = "PROJECT INFORMATION"
        Range("B6").Value = "Site Name:"
        
        Range("E6").Value = "Baseline Start Date"
        Range("E7").Value = "Last Date in Baseline"
        Range("E8").Value = "Post Period (Project) Start Date"
        Range("E9").Value = "Last Date in Post Period"
        
'        Range("G8").Value = "<- REQUIRED"
        Range("B8").Value = "Site Service Address"
        Range("E11").Value = "Building Heat Source?"
        Range("B9").Value = "City:"
        Range("B10").Value = "State:"
        Range("E12").Value = "Does Building Have Cooling?"
        Range("B11").Value = "Zip:"
        Range("B13").Value = "Account Number:"
        Range("B15").Value = "Utilty Project Manager"
        Range("E13").Value = "Rate per kWh"
        Range("E15").Value = "Facility Project Manager"
        Range("B16").Value = "Job Title"
        Range("E16").Value = "Job Title"
        Range("B17").Value = "Phone"
        Range("E17").Value = "Phone"
        Range("B18").Value = "Email"
        Range("E18").Value = "Email"
        Range("B23").Value = "Instructions"
        Range("B24").Value = "1. Complete all applicable information on the ""Basic Project Data"" tab."
        Range("B25").Value = "2. Input bills and read date in orange squares of ""Billing Data"" tab."
        Range("B26").Value = "3. If available, input daily average temperature data into ""Weather Data"" tab."
        Range("B27").Value = "4. Send to your BPA technical contact who will develop a baseline model and return this to you."
        Range("B28").Value = "5. Record project-related activities and capital projects on ""Project Log"" tab."
        Range("B29").Value = "6. As bills come in, update the ""Billing Data"" and ""Daily Weather Data"" tabs and ongoing results will appear on the ""Calculations"" tab."
        
        Call FormatProjectData
        Call ProjectDataVal
        Set objWindow = Application.ActiveWindow
        objWindow.Visible = False
        objWindow.Visible = True
        objWindow.Activate
        Worksheets("Project Data").Activate
        
        strMsg = "Enter the Baseline Period and Reporting Period dates." & vbCrLf & "You can skip this step if all the data is in the baseline period."
        MsgBox strMsg, , "Enter the Project Dates"
    End If
End Sub 'ProjectData

Sub FormatProjectData()
    ActiveWindow.DisplayGridlines = False
    Rows("4:4").RowHeight = 24
    Rows("5:40").RowHeight = 14
    Columns("B").ColumnWidth = 26
    Columns("C").ColumnWidth = 45
    Columns("D").ColumnWidth = 10
    Columns("E").ColumnWidth = 30
    Columns("F").ColumnWidth = 26
    Columns("G").ColumnWidth = 12
    
    Range("C2").Font.Size = 12
    Range("C2").Font.Bold = True
    Range("D3").Font.Bold = True
    Range("B6:B18").Font.Bold = True
    Range("E6:E18").Font.Bold = True
    Range("C5").Font.Bold = True
    With Range("D1").Font
        .Color = -16776961
        .TintAndShade = 0
        .Italic = True
        .Bold = True
    End With
    Range("B23").Font.Bold = True
    With Range("B6:F19")
        With .Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlThin
        End With
        With .Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlThin
        End With
        With .Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
        End With
        With .Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlThin
        End With
    End With
    With Range("C6:C18").Interior
        .Pattern = xlSolid
        .ThemeColor = xlThemeColorAccent6
        .TintAndShade = 0.599963377788629
    End With
    With Range("F6:F18").Interior
        .Pattern = xlSolid
        .ThemeColor = xlThemeColorAccent6
        .TintAndShade = 0.599963377788629
    End With
    Range("C7").Interior.Pattern = xlNone
    Range("C12").Interior.Pattern = xlNone
    Range("F10").Interior.Pattern = xlNone
    Range("F14").Interior.Pattern = xlNone
    
    With Range("B4:F5")
        With .Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlThin
        End With
        With .Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlThin
        End With
        With .Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
        End With
        With .Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlThin
        End With
    End With
    Range("F6:F9").NumberFormat = "m/d/yyyy"
End Sub 'FormatProjectData

Sub ProjectDataVal()
    With Range("F11").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:="=fuel_type"
    End With
    With Range("F12").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:="=YesNo"
    End With
End Sub 'ProjectDataVal

Sub ProjectLog()
    If SheetExists("Project Log") Then
        MsgBox "Delete existing Project Log worksheet if you would like to replace it.", , "Project Log worksheet already exists"
    Else
        Worksheets.Add Before:=Worksheets(1)
        ActiveSheet.Name = "Project Log"
        ActiveSheet.Tab.Color = 14336204
        With Range("A1:L1")
            .Font.Bold = True
            .WrapText = True
        End With
        Range("A1").Value = "Project Start Date" & Chr(10) & "(MM/DD/YYYY)"
        Range("B1").Value = "Project End Date" & Chr(10) & "(MM/DD/YYYY)"
        Range("C1").Value = "Project Days"
        Range("D1").Value = "Y-value for Project Marker"
        Range("E1").Value = "Program Year " & Chr(10) & "(for example:  1, 2, 3)"
        Range("F1").Value = "Project/Event Description" & Chr(10) & "(FREEFORM)"
        Range("G1").Value = "Project Type (must be ""Capital"", ""Behavioral"", or  ""Baseline Adjustment"")"
        Range("H1").Value = "Project Lifespan in Years" & Chr(10) & "" & Chr(10) & "(for example:  1, 2, 3)"
        Range("I1").Value = "Estimated Energy Savings " & Chr(10) & "(kWh per month) annual savings divided by 12 months per year"
        Range("J1").Value = "# of months in Program Year (calculated)"
        Range("K1").Value = "Program Year Deduct (calculated)"
        Range("L1").Value = "Suggested Baseline Adjustment (must be approved)"
        Range("M1").Value = "Baseline Adjustment (must be approved)"
'        Range("N1").Value = "Project Start Month " & Chr(10) & "(used for event marking on graph) " & Chr(10) & "(calculated)"
        
        Call FormatProjectLog
    End If
End Sub 'ProjectLog

Sub FormatProjectLog()
    Columns("A:B").ColumnWidth = 16
    Columns("C:D").ColumnWidth = 0  '14
    Columns("E").ColumnWidth = 15
    Columns("F").ColumnWidth = 45
    Columns("G").ColumnWidth = 18
    Columns("H").ColumnWidth = 15
    Columns("I").ColumnWidth = 18
    Columns("J:L").ColumnWidth = 13
    Columns("M").ColumnWidth = 0  '13
    
    With Range("A1:N1")
        .Font.Bold = True
        .WrapText = True
    End With
    With Range("L1")
        With .Characters(Start:=1, length:=30).Font
            .FontStyle = "Bold"
            .Color = 0
            .ColorIndex = xlAutomatic
        End With
        With .Characters(Start:=31, length:=18).Font
            .FontStyle = "Bold"
            .Color = -16776961
        End With
    End With
    With Range("M1")
        With .Characters(Start:=1, length:=20).Font
            .FontStyle = "Bold"
            .Color = 0
            .ColorIndex = xlAutomatic
        End With
        With .Characters(Start:=21, length:=18).Font
            .FontStyle = "Bold"
            .Color = -16776961
        End With
    End With
End Sub 'FormatProjectLog

Sub CallLog()
    If SheetExists("Call Log") Then
        MsgBox "Delete existing Call Log if you would like to replace it.", , "Call Log worksheet already exists"
    Else
        Worksheets.Add Before:=Worksheets(1)
        ActiveSheet.Name = "Call Log"
        ActiveSheet.Tab.Color = 49407
        Columns("A:C").ColumnWidth = 12
        Columns("B").ColumnWidth = 35
        Columns("D").ColumnWidth = 75
        
        Range("A5").Value = "Date"
        Range("B5").Value = "People"
        Range("C5").Value = "Task Completed?"
        Range("D5").Value = "Task or Discussion Description"
        
        Range("A5:D5").Font.Bold = True
        Range("A5:D5").WrapText = True
    End If
End Sub 'CallLog

Sub Invoices()
    If SheetExists("Invoices") Then
        MsgBox "Delete existing Invoices worksheet if you would like to replace it.", , "Invoices worksheet already exists"
    Else
        Worksheets.Add Before:=Worksheets(1)
        ActiveSheet.Name = "Invoices"
        ActiveSheet.Tab.Color = 65535
        Range("A2").FormulaR1C1 = "Program Year"
        Range("B2").FormulaR1C1 = "Cost Description"
        Range("C2").FormulaR1C1 = "Amount"
        Range("D2").FormulaR1C1 = "Notes"
        Range("F2").FormulaR1C1 = "Supporting invoices to be submitted to BPA.  Do not include invoices for capital projects."
        Range("A2:D2").Font.Bold = True
        Range("F2").Font.Italic = True
        
        Columns("B:B").ColumnWidth = 70
        Columns("C:C").ColumnWidth = 16
        Columns("D:D").ColumnWidth = 56
        With Range("A2:D2")
            .HorizontalAlignment = xlCenter
            .WrapText = True
            With .Borders(xlEdgeBottom)
                .LineStyle = xlContinuous
                .ColorIndex = xlAutomatic
                .Weight = xlThin
            End With
        End With
    End If
End Sub 'Invoices

Sub CUSUM()
'gh November 2015 added error handling
On Error GoTo ErrorHandler
    Const csProc As String = "CUSUMinterval"
    
   Dim strSheetName As String
   Dim seriesName As String
   Dim seriesValues As String
   Dim seriesXvalues As String
   Dim iptName As Integer
   Dim iRow As Integer
   
   Dim iCol As Integer
   iCol = 7
   If strNrmlzBillingData = "NrmlzBillingData" Then iCol = 15
    
   iptName = 1
   iRow = 39 + ActiveSheet.PivotTables(1).PivotFields("Date").PivotItems.Count

   Range("B39").Offset(0, 6).Value = "CUSUM"
   Range(Range("B40"), Range("B39").End(xlDown)).Offset(0, 6).FormulaR1C1 = _
      "=SUM(INDEX(R40C" & iCol & ":R" & iRow & "C" & iCol & ",  IFERROR(MATCH(INDEX(R3C14:R9C14,MATCH(RC2,R3C14:R9C14)),R40C2:R" & iRow & "C2),0)+IF(INDEX(R40C2:R" & iRow & "C2,IFERROR(MATCH(INDEX(R3C14:R9C14,MATCH(RC2,R3C14:R9C14)),R40C2:R" & iRow & "C2),0))=INDEX(R3C14:R9C14,MATCH(RC2,R3C14:R9C14)),0,1)):RC" & iCol & ")"
   Range(Range("B40").Offset(0, 4), Range("B39").End(xlDown).Offset(0, 6)).NumberFormat = "#,##0"
   Call PT_RangeNames
   
   Range("I39:J39").Clear
   
   strSheetName = ActiveSheet.Name
        
'''''''''''''''''''''
   strNumRows = "pt" & iptName & "NumRows"
   strName = strSheetName & "!pt" & iptName & "Field0Category"
   ActiveWorkbook.Names.Add Name:=strName, RefersToR1C1:="=OFFSET(pt" & iptName & "FirstDataCell,1,-2," & strNumRows & "-1,1)"
'''''''''''''''''''''
   With ActiveSheet.ChartObjects(1).Chart
      .SeriesCollection.NewSeries
      seriesValues = "'" & strSheetName & "'!pt" & iptName & "Field05" 'Field08 for monthly
      seriesXvalues = "'" & strSheetName & "'!pt" & iptName & "Field0Category"
      With .SeriesCollection(5)
         .Values = "=" & seriesValues
         .XValues = "=" & seriesXvalues
         .Name = "=""CUSUM"""
      End With
        
      With .SeriesCollection(5)
         .MarkerStyle = -4142
         .AxisGroup = 2
         With .Format.Line
            .Visible = msoTrue
'            .ForeColor.RGB = RGB(192, 0, 0)
            .Weight = 2.25
            .ForeColor.ObjectThemeColor = msoThemeColorAccent3
            .ForeColor.Brightness = 0
            .Transparency = 0
         End With
      End With
        
    End With
ProcExit:
    On Error Resume Next

    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    'Debug.Print "Error in " & csProc & ". " & Err.Number & ":" & Err.Description
    If err.Number = 1004 Then
        Call ShowError("Possible chart error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
        Resume Next
    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
    End If
    Resume ProcExit
    Resume
End Sub 'CUSUM

Sub ChartProjectDates()
Dim objSeries As Series
Dim dblYaxisMax As Double

    dblYaxisMax = ActiveSheet.ChartObjects(1).Chart.Axes(xlValue).MaximumScale
    With Worksheets("Project Log")
        .Range("C2:C101").FormulaR1C1 = "=1+RC[-1]-RC[-2]"
        .Range("D2:D101").FormulaR1C1 = "=(MOD(ROW()-2,5)+1)*" & dblYaxisMax & "/50"
    End With

    ActiveSheet.ChartObjects(1).Chart.PlotVisibleOnly = False
    Set objSeries = ActiveSheet.ChartObjects(1).Chart.SeriesCollection.NewSeries
    With objSeries
        .XValues = "='Project Log'!$A$2:$A$222"
        .Values = "='Project Log'!$D$2:$D$222"
        .Name = "=""Projects"""
        .MarkerSize = 4
        .Format.Line.Visible = msoFalse
        .MarkerStyle = -4118
        .MarkerForegroundColor = RGB(234, 234, 234)
        .MarkerForegroundColorIndex = 0
        .MarkerBackgroundColorIndex = 10
        .HasErrorBars = True
        .ErrorBar Direction:=xlX, Include:=xlPlusValues, Type:=xlCustom, Amount:="='Project Log'!R2C3:R222C3"
        .ErrorBars.EndStyle = xlNoCap
        .ErrorBars.Border.ColorIndex = 10
        .ErrorBars.Border.Weight = xlThick
    End With
    
    Set mySeries = Nothing
End Sub 'ChartProjectDates

Sub YearsDates()

   Range("M1").Value = "Label"
   Range("N1").Value = "Date"
   Range("O1").Value = "Value"
   Range("M1:O1").Font.Bold = True
    
   Range("M2").Value = "Base Start"
   Range("M3").Value = "Base End"
   Range("M4").Value = "Post Start"
   Range("M5").Value = "Year 1"
   Range("M6").Value = "Year 2"
   Range("M7").Value = "Year 3"
   Range("M8").Value = "Year 4"
   Range("M9").Value = "Year 5"
    
   Range("N2").Formula = "='Project Data'!F6"
   Range("N3").Formula = "='Project Data'!F7"
   Range("N4").Formula = "='Project Data'!F8"
   Range("N5").FormulaR1C1 = "=R[-1]C+365.25"
   Range("N6").FormulaR1C1 = "=R[-1]C+365.25"
   Range("N7").FormulaR1C1 = "=R[-1]C+365.25"
   Range("N8").FormulaR1C1 = "=R[-1]C+365.25"
   Range("N9").FormulaR1C1 = "=R[-1]C+365.25"
   
   Columns("N:N").EntireColumn.AutoFit
    
   Application.Calculate
'   Application.Calculation = lngCalcSetting
    
End Sub 'YearsDates

Sub YearsLines()
   Dim dblYaxisMax As Double
   Dim objSeries As Series
   Dim strFuel As String
   Dim strWSname As String

   With ActiveSheet.ChartObjects(1).Chart
      .Axes(xlValue).MaximumScale = .Axes(xlValue).MaximumScale
      dblYaxisMax = .Axes(xlValue).MaximumScale
   End With

   Range("O2:O9").Value = 0.9 * dblYaxisMax
    
   Set objSeries = ActiveSheet.ChartObjects(1).Chart.SeriesCollection.NewSeries
    
   '    Can't delete LegendEntry because different versions of Excel have the series in different order in the legend, and
   '    the order of the LegendEntries doesn't always match the order of the series,
   '    e.g. SeriesCollection(6) could be in the Legend as LegendEntries(5)

   '    ActiveSheet.ChartObjects(1).Chart.Legend.LegendEntries(6).Delete
    
   strFuel = Evaluate(ActiveWorkbook.Names("strFuel").Value)
   strWSname = "SavingsByDtype" & strFuel
   With objSeries
      .Name = "=""Years"""
      .XValues = "=" & strWSname & "!$N$2:$N$9"
      .Values = "=" & strWSname & "!$O$2:$O$9"
      .Format.Line.Visible = msoFalse
      .Format.Fill.Visible = msoFalse
      .HasErrorBars = True
      .ErrorBars.EndStyle = xlNoCap
   End With
   ActiveSheet.ChartObjects(1).Chart.SeriesCollection(6).ErrorBar Direction:=xlY, Include:=xlMinusValues, Type:=xlFixedValue, Amount:=0.9 * dblYaxisMax
   '    ActiveSheet.ChartObjects(1).Chart.Legend.LegendEntries(6).Delete
    
   Application.Calculate
   Application.Calculation = lngCalcSetting
   Call PlotYears_Labels
    
   Set mySeries = Nothing
End Sub 'YearsLines

Sub PlotYears_Labels()
    Dim iCel As Integer
    Dim cel As Range
    Dim chtSeries As Series
    Dim lbl As DataLabel
    Dim dblLeftDiff As Double
    iCel = 0
    For Each cel In Range(Range("M2"), Range("M2").End(xlDown))
        iCel = iCel + 1
        Set chtSeries = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(6)
        With chtSeries
            .Points(iCel).HasDataLabel = True
            .Points(iCel).DataLabel.Text = Range("M1").Offset(iCel, 0).Value
            .Points(iCel).DataLabel.Position = xlLabelPositionAbove
            
            If iCel > 1 Then
                If (.Points(iCel - 1).DataLabel.Left + .Points(iCel - 1).DataLabel.Width) >= .Points(iCel).DataLabel.Left Then
                    dblLeftDiff = .Points(iCel).DataLabel.Left - .Points(iCel - 1).DataLabel.Left
                    .Points(iCel - 1).DataLabel.Left = .Points(iCel - 1).DataLabel.Left - (.Points(iCel - 1).DataLabel.Width / 1.9) + dblLeftDiff / 1.9
                    .Points(iCel).DataLabel.Left = .Points(iCel).DataLabel.Left + (.Points(iCel).DataLabel.Width / 1.9) - dblLeftDiff / 1.9
                End If
            End If
        End With
    Next cel
    
    Set cel = Nothing
End Sub

Sub ResultsSEM()
    If SheetExists("Results") Then
        'Application.DisplayAlerts = False  'gh 11/19/15
        Worksheets("Results").Delete
        'Application.DisplayAlerts = True    'gh 11/19/15
    End If
    Worksheets.Add Before:=Sheets("Ongoing Energy Use Chart")
    ActiveSheet.Name = "Results"
    ActiveWorkbook.Sheets("Results").Tab.ThemeColor = xlThemeColorAccent6
    Columns("A:D").ColumnWidth = 15
    Range("A1").FormulaR1C1 = "Baseline Yr."
    Range("B1").FormulaR1C1 = "Year 1"
    Range("C1").FormulaR1C1 = "Year 2"
    Range("D1").FormulaR1C1 = "Year 3"
    Range("E1").FormulaR1C1 = "Notes"
    Columns("E:E").ColumnWidth = 60
    With Range("A1:E1")
        With .Interior
            .ThemeColor = xlThemeColorAccent5
            .TintAndShade = -0.249946592608417
            
        End With
        With .Font
            .ThemeColor = xlThemeColorDark1
            .ThemeFont = xlThemeFontMinor
        End With
    End With
    Range("A2:D13").NumberFormat = "_(* #,##0_);_(* (#,##0);_(* ""-""??_);_(@_)"
    Range("A1:E1").Font.Bold = True
    Range("A1:E15").Font.Size = 12
    Range("A1:D1").HorizontalAlignment = xlCenter
    Range("A2:D15").HorizontalAlignment = xlRight
    With Range("E1:E15")
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
    End With

    Range("E2").Value = "Days In Year or Period"
    Range("E3").Value = "Baseline with Routine Adjustments (kWh)" ' For Savings Calculation"
    Range("E4").Value = "Non-Routine Baseline Adjustment (Can Be Positive or Negative)"
    Range("E5").Value = "Final Adjusted Baseline (kWh)"
    Range("E6").Value = "Program Year Measured/Billed Usage (kWh)"
    Range("E7").Value = "kWh Difference (Adjusted Baseline - Measured Use)"
    Range("E8").Value = "Ongoing Capital Projects (kWh)"
    Range("E9").Value = "New Capital Projects (kWh)"
    Range("E10").Value = "Total Capital Projects Deduction (kWh)"
    Range("E11").Value = "Program Site Savings (kWh)"
    Range("E12").Value = "Program Busbar Savings (kWh)"
    Range("E13").Value = "Estimated Behavioral Savings (kWh)"
    Range("E14").Value = "Program Targets (kWh)"
    Range("E15").Value = "Program Cost"
    Range("A1:E1").Font.Size = 13
    Rows("2:40").RowHeight = 16
End Sub 'ResultsSEMcommon

Sub ResultsFormatSEM()
    With Range("A5:E5").Borders(xlEdgeTop)
        .ThemeColor = 6
        .TintAndShade = -0.499984740745262
        .Weight = xlThick
    End With
    With Range("A7:E7").Borders(xlEdgeTop)
        .Color = -10086042
        .Weight = xlThick
    End With
    With Range("A8:E8").Borders(xlEdgeTop)
        .LineStyle = xlDouble
        .ColorIndex = xlAutomatic
        .Weight = xlThick
    End With
    With Range("A11:E11").Borders(xlEdgeTop)
        .ThemeColor = 5
        .TintAndShade = -0.249946592608417
        .Weight = xlThick
    End With
    With Range("A13:E13").Borders(xlEdgeTop)
        .Color = -6279056
        .Weight = xlThick
    End With
    Range("A15:E15").Select
    With Selection.Borders(xlEdgeTop)
        .LineStyle = xlDouble
        .Weight = xlThick
    End With
    With Range("A1:E15")
        .Borders(xlEdgeLeft).Weight = xlMedium
        .Borders(xlEdgeTop).Weight = xlMedium
        .Borders(xlEdgeBottom).Weight = xlMedium
        .Borders(xlEdgeRight).Weight = xlMedium
        With .Borders(xlInsideVertical)
            .ThemeColor = 1
            .TintAndShade = -0.349986266670736
            .Weight = xlThin
        End With
    End With
End Sub 'ResultsFormatSEM
