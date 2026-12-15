Attribute VB_Name = "mod0Automate"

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

Dim WBsummary As Workbook
Dim WBmodel As Workbook
'

Sub ReadFilesForAutomation()
   Dim FilePicker As FileDialog
   Dim iFileSelected As Integer
   '   Dim strFileName As String
   Dim i As Integer

   Set FilePicker = Application.FileDialog(msoFileDialogFilePicker)
   With FilePicker
      .InitialView = msoFileDialogViewDetails
      'allow multiple file selection
      .AllowMultiSelect = True
      .Title = "Select the files to process to estimate energy savings using ECAM"
   End With

   iFileSelected = FilePicker.Show
   If iFileSelected = -1 Then
      'open each of the files chosen
      For i = 1 To FilePicker.SelectedItems.Count
         Workbooks.Open FilePicker.SelectedItems(i)
         strSourceDataFileName = ActiveWorkbook.Name
         If NameExists("ECAMinputFileForAutomation") Then
            Call Automate
            Application.DisplayAlerts = False 'Allow overwriting of files with same name
            ActiveWorkbook.SaveAs "ECAMoutput-" & Left(strSourceDataFileName, InStr(strSourceDataFileName, ".") - 1), FileFormat:=52
            ActiveWorkbook.Close
            Application.DisplayAlerts = True
         End If
         Workbooks(strSourceDataFileName).Close SaveChanges:=False
      Next i
   End If
   
   Set FilePicker = Nothing
End Sub

Sub DataOutputTableEEaSAfterModeling()
   Dim dblTimeStart As Double
   Dim dblTimeEnd As Double
   Dim dblElapsedTime As Double

   Dim FilePicker As FileDialog
   Dim iFileSelected As Integer
   '   Dim strFileName As String
   Dim i As Integer
   
   Call DataOutputTableEEaS_Setup

   Set FilePicker = Application.FileDialog(msoFileDialogFilePicker)
   With FilePicker
      .InitialView = msoFileDialogViewDetails
      'allow multiple file selection
      .AllowMultiSelect = True
      .Title = "Select the files to process to estimate energy savings using ECAM"
   End With

   Application.ScreenUpdating = False
   iFileSelected = FilePicker.Show
   If iFileSelected = -1 Then
      'open each of the files chosen
      dblTimeStart = Now()
      For i = 1 To FilePicker.SelectedItems.Count
         Workbooks.Open FilePicker.SelectedItems(i)
         Call DataOutputTableEEaS 'Save results to summary workbook
         Application.DisplayAlerts = False
         ActiveWorkbook.Close
         Application.DisplayAlerts = True
      Next i
   End If
   
   Set FilePicker = Nothing
   
   Call FormatDataOutputTableEEaS
   
   Application.ScreenUpdating = True

   dblTimeEnd = Now
   dblElapsedTime = dblTimeEnd - dblTimeStart
   Debug.Print dblElapsedTime
End Sub

Sub ReadFilesForAutomationEEaS()
   Dim dblTimeStart As Double
   Dim dblTimeEnd As Double
   Dim dblElapsedTime As Double

   Dim FilePicker As FileDialog
   Dim iFileSelected As Integer
   '   Dim strFileName As String
   Dim i As Integer
   
'   Call DataOutputTableEEaS_Setup   'Create summary workbook and add headers.  Commented out because now done at end of all modeling.

   Set FilePicker = Application.FileDialog(msoFileDialogFilePicker)
   With FilePicker
      .InitialView = msoFileDialogViewDetails
      'allow multiple file selection
      .AllowMultiSelect = True
      .Title = "Select the files to process to estimate energy savings using ECAM"
   End With

   iFileSelected = FilePicker.Show
   If iFileSelected = -1 Then
      'open each of the files chosen
   dblTimeStart = Now()
      For i = 1 To FilePicker.SelectedItems.Count
         Workbooks.Open FilePicker.SelectedItems(i)
'         strSourceDataFileName = ActiveWorkbook.Name
         strSourceCSVfileName = ActiveWorkbook.Name
'         Debug.Print strSourceCSVfileName
         Call CopyDataToInputTemplate
'         If NameExists("ECAMinputFileForAutomation") Then
            Call AutomateEEaS
            Application.DisplayAlerts = False 'Allow overwriting of files with same name
'            ActiveWorkbook.SaveAs Left(strSourceCSVfileName, InStr(strSourceCSVfileName, ".") - 1), FileFormat:=52
            ActiveWorkbook.SaveAs Left(strSourceCSVfileName, Len(strSourceCSVfileName) - 4) & ".xlsm", FileFormat:=52
            Call YearCoeffs
            ActiveWorkbook.Save
'            Call DataOutputTableEEaS 'Save results to summary workbook.  Commented out because now done at end of all modeling.
            ActiveWorkbook.Close
            Application.DisplayAlerts = True
'         End If
'         Workbooks(strSourceDataFileName).Close SaveChanges:=False
         Workbooks(strSourceCSVfileName).Close SaveChanges:=False
      Next i
   End If
   
   Set FilePicker = Nothing
   
'   Call FormatDataOutputTableEEaS  'Format summary workbook.  Commented out because now done at end of all modeling.
   
   dblTimeEnd = Now
   dblElapsedTime = dblTimeEnd - dblTimeStart
   Debug.Print dblElapsedTime

End Sub

Sub CleanMeterDataCSV()
   Dim iCel As Integer
   Dim rngD As Range
   Dim rngE As Range
   Dim cel As Range
   Dim iRowsE As Integer
   Dim iFALSE As Integer
   Dim iCount As Integer

   Columns("A:C").EntireColumn.AutoFit

   ActiveSheet.Sort.SortFields.Add Key:=Range("A1"), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
   With ActiveSheet.Sort
      .SetRange Range(Range("A1").End(xlDown), Range("C1"))
      .HEADER = xlYes
      .MatchCase = False
      .Orientation = xlTopToBottom
      .SortMethod = xlPinYin
      .Apply
   End With
    
   Set rngD = Range(Range("D3"), Range("A1").End(xlDown).Offset(0, 3))
   rngD.FormulaR1C1 = "=RC[-3]-R[-1]C[-3]"
   Set rngE = Range(Range("E3"), Range("A1").End(xlDown).Offset(0, 4))
   rngE.FormulaR1C1 = "=RC[-2]=RC[-1]"
   
   For iCel = rngE.Cells.Count To 1 Step -1
      Set cel = Range("E2").Offset(iCel, 0)
      If cel.Offset(0, -1).Value = 0 And cel.Offset(0, -3).Value = cel.Offset(-1, -3).Value Then cel.EntireRow.Delete
   Next iCel
   Set rngD = Range(Range("D3"), Range("A1").End(xlDown).Offset(0, 3))
   rngD.FormulaR1C1 = "=RC[-3]-R[-1]C[-3]"
   Set rngE = Range(Range("E3"), Range("A1").End(xlDown).Offset(0, 4))
   rngE.FormulaR1C1 = "=RC[-2]=RC[-1]"
'
   iRowsE = rngE.Rows.Count
   Range("G3").FormulaR1C1 = "=COUNTIF(R3C5:R" & iRowsE + 2 & "C5,""=FALSE"")"
   iFALSE = Range("G3").Value

   For iCount = 1 To iFALSE
      For iCel = rngE.Cells.Count To 1 Step -1
         Set cel = Range("E2").Offset(iCel, 0)
         If cel.Value = False Then
            cel.Offset(0, -3).Value = cel.Offset(0, -3).Value + cel.Offset(-1, -3)
            cel.Offset(-1, 0).EntireRow.Delete
            Exit For
         End If
      Next iCel
      Set rngD = Range(Range("D3"), Range("A1").End(xlDown).Offset(0, 3))
      rngD.FormulaR1C1 = "=RC[-3]-R[-1]C[-3]"
      Set rngE = Range(Range("E3"), Range("A1").End(xlDown).Offset(0, 4))
      rngE.FormulaR1C1 = "=RC[-2]=RC[-1]"
   Next iCount

   Set rngD = Nothing
   Set rngE = Nothing
   Set cel = Nothing
End Sub

Sub CopyDataToInputTemplate()
   Dim WBtemplate As Workbook
   Dim WStemplate As Worksheet
   Dim dblFirstDateTime As Double
   Dim intDaysInFirstPeriod
   Dim dblLastDateTime As Double
   
   strSourceDataFileName = "EEaS-InputTemplate.xlsx"

   
   Set WBtemplate = Workbooks(strSourceDataFileName)
   Set WStemplate = WBtemplate.Worksheets("ECAMautomationInputs")
   
   WStemplate.Range(WStemplate.Range("E1").End(xlDown), WStemplate.Range("G2")).ClearContents
   ActiveSheet.Range(Range("A1").End(xlDown), Range("C2")).Copy destination:=WStemplate.Range("E2")
   WBtemplate.Activate
   WStemplate.Activate
   
   dblFirstDateTime = Application.WorksheetFunction.Min(Range(Range("E2"), Range("E1").End(xlDown)))
   dblLastDateTime = Application.WorksheetFunction.Max(Range(Range("E2"), Range("E1").End(xlDown)))
   
   Range("I2").Value = -120 + dblFirstDateTime
   Range("I3").Value = dblLastDateTime
End Sub

Sub AcctName(Optional cel As Range)
'Debug.Print ActiveWorkbook.Name
   If cel Is Nothing Then Set cel = Range("V29")
'    Range("V29").FormulaR1C1 = "=CELL(""filename"",R1C1)"
'    Range("V30").FormulaR1C1 = "=MID(R[-1]C,FIND(""["",R[-1]C)+1,(FIND(""]"",R[-1]C)-FIND(""["",R[-1]C))-6)"
'    Range("V31").FormulaR1C1 = "=RIGHT(R[-1]C,LEN(R[-1]C)-LEN(""Acct_""))"
'    Range("V31").FormulaR1C1 = Range("V31").Value
'    Range("V29:V30").Clear
    cel.FormulaR1C1 = "=CELL(""filename"",R1C1)"
    cel.Offset(1, 0).FormulaR1C1 = "=MID(R[-1]C,FIND(""["",R[-1]C)+1,(FIND(""]"",R[-1]C)-FIND(""["",R[-1]C))-6)"
    cel.Offset(2, 0).FormulaR1C1 = "=RIGHT(R[-1]C,LEN(R[-1]C)-LEN(""Acct_""))"
    cel.Offset(2, 0).FormulaR1C1 = Range("V31").Value
    Range(cel, cel.Offset(1, 0)).Clear
End Sub

Sub DataOutputTableEEaS_Setup()
   Dim WSmodel As Worksheet
   Dim iRows As Integer

   Workbooks.Add
'   ActiveWorkbook.SaveAs = "EEaS Model Summary" & Format(Date, "mm-dd-yyyy") & Format(Time, "hh-mm AM/PM")
   Set WBsummary = ActiveWorkbook
   
   Range("A1").Value = "Account Number"
   Range("B1").Value = "Avg daily kWh during modeled period"
   Range("C1").Value = "Total days modeled"
   Range("D1").Value = "Overall % change during modeling period"
   Range("E1").Value = "Average Annual % change"
   Range("F1").Value = "critical t-statistic on % change coefficient"
   Range("G1").Value = "t-statistic on % change coefficient"
   Range("H1").Value = "2011 Avg daily kWh Adj"
   Range("I1").Value = "2012 Avg daily kWh Adj"
   Range("J1").Value = "2013 Avg daily kWh Adj"
   Range("K1").Value = "2014 Avg daily kWh Adj"
   Range("L1").Value = "2015 Avg daily kWh Adj"
   Range("M1").Value = "2016 Avg daily kWh Adj"
   Range("N1").Value = "2011 Adj Avg daily kWh"
   Range("O1").Value = "2012 Adj Avg daily kWh"
   Range("P1").Value = "2013 Adj Avg daily kWh"
   Range("Q1").Value = "2014 Adj Avg daily kWh"
   Range("R1").Value = "2015 Adj Avg daily kWh"
   Range("S1").Value = "2016 Adj Avg daily kWh"
   Range("T1").Value = "% change from 2011  to 2012"
   Range("U1").Value = "% change from 2011  to 2013"
   Range("V1").Value = "% change from 2011  to 2014"
   Range("W1").Value = "% change from 2011  to 2015"
   Range("X1").Value = "% change from 2011  to 2016"
   Range("Y1").Value = "% change from 2011  to 2012"
   Range("Z1").Value = "% change from 2012  to 2013"
   Range("AA1").Value = "% change from 2013  to 2014"
   Range("AB1").Value = "% change from 2014  to 2015"
   Range("AC1").Value = "% change from 2015  to 2016"
   Range("AD1").Value = "Model CV(RMSE)"
   Range("AE1").Value = "Model R2"
   Range("AF1").Value = "Model CV(RMSE) without year coefficients"
   Range("AG1").Value = "Model R2 without year coefficients"
   
   Range("AH1").Value = "Model Type"
   Range("AI1").Value = "1p or 2p Intercept"
   Range("AJ1").Value = "1p or 2p Slope"
   Range("AK1").Value = "1p or 2p Slope normalized"
   Range("AL1").Value = "Model Count of Points"
   Range("AM1").Value = "Model critical t-statistic"
   Range("AN1").Value = "1p or 2p Intercept t-statistic"
   Range("AO1").Value = "1p or 2p Slope t-statistic"
   
   Range("AP1").Value = "Change Point Temp"
   Range("AQ1").Value = "Left Intercept"
   Range("AR1").Value = "Right Intercept"
   Range("AS1").Value = "Left Slope"
   Range("AT1").Value = "Right Slope"
   Range("AU1").Value = "Left Slope Avg kWh per Day"
   Range("AV1").Value = "Right Slope Avg kWh per Day"
   Range("AW1").Value = "Left Slope, normalized"
   Range("AX1").Value = "Right Slope, normalized"
   Range("AY1").Value = "Left Count of Points"
   Range("AZ1").Value = "Right Count of Points"
   Range("BA1").Value = "Left critical t-statistic"
   Range("BB1").Value = "Left Intercept t-statistic"
   Range("BC1").Value = "Left Slope t-statistic"
   Range("BD1").Value = "Right critical t-statistic"
   Range("BE1").Value = "Right Intercept t-statistic"
   Range("BF1").Value = "Right Slope t-statistic"
   Range("BG1").Value = "Uncertainty, kWh over modeled period"
   Range("BH1").Value = "Uncertainty, % of Use"
   Range("BI1").Value = "First Year with Bill"
   Range("BJ1").Value = "First Date in First Bill"
   Range("BK1").Value = "Last Date in Last Bill"
End Sub

Sub DataOutputTableEEaS()
   Dim WSmodel As Worksheet
   Dim rngLastCellColA As Range
   Dim iRows As Integer
   
   Dim iOffsetReportCols As Integer
   Dim iOffsetModelRows As Integer
   Dim rngYear As Range
   Dim iYear As Integer
   
   Set WSmodel = ActiveSheet
   Set rngLastCellColA = WBsummary.Worksheets(1).Range("A100000").End(xlUp).Offset(1, 0)
   
   'Overall Summary
'   rngLastCellColA.Offset(0, 0).Value = WSmodel.Range("V31").Value 'Col A Account Number
   rngLastCellColA.Offset(0, 0).Value = WSmodel.Parent.Name 'Col A Account Number
   rngLastCellColA.Offset(0, 1).Value = WSmodel.Range("V32").Value
   rngLastCellColA.Offset(0, 2).Value = WSmodel.Range("V33").Value
   rngLastCellColA.Offset(0, 3).Value = WSmodel.Range("V34").Value
   rngLastCellColA.Offset(0, 4).Value = WSmodel.Range("V35").Value
   rngLastCellColA.Offset(0, 5).Value = WSmodel.Range("V36").Value
   rngLastCellColA.Offset(0, 6).Value = WSmodel.Range("V37").Value

   '   'Yearly Adjustment Coefficients
   '   rngLastCellColA.Offset(0, 7).Value = WSmodel.Range("V40").Value  'Col H 2011 Avg daily kWh Adj
   '   rngLastCellColA.Offset(0, 8).Value = WSmodel.Range("V41").Value
   '   rngLastCellColA.Offset(0, 9).Value = WSmodel.Range("V42").Value
   '   rngLastCellColA.Offset(0, 10).Value = WSmodel.Range("V43").Value
   '   rngLastCellColA.Offset(0, 11).Value = WSmodel.Range("V44").Value
   '   rngLastCellColA.Offset(0, 12).Value = WSmodel.Range("V45").Value
   '
   '   'Yearly Avg Daily kWh
   '   rngLastCellColA.Offset(0, 13).Value = WSmodel.Range("W40").Value 'Col N 2011 Adj Avg daily kWh
   '   rngLastCellColA.Offset(0, 14).Value = WSmodel.Range("W41").Value
   '   rngLastCellColA.Offset(0, 15).Value = WSmodel.Range("W42").Value
   '   rngLastCellColA.Offset(0, 16).Value = WSmodel.Range("W43").Value
   '   rngLastCellColA.Offset(0, 17).Value = WSmodel.Range("W44").Value
   '   rngLastCellColA.Offset(0, 18).Value = WSmodel.Range("W45").Value
   '
   '   'Changes from 2011
   '   rngLastCellColA.Offset(0, 19).Value = WSmodel.Range("X41").Value 'Col T % change from 2011 to 2012
   '   rngLastCellColA.Offset(0, 20).Value = WSmodel.Range("X42").Value 'Col U % change from 2011 to 2013
   '   rngLastCellColA.Offset(0, 21).Value = WSmodel.Range("X43").Value
   '   rngLastCellColA.Offset(0, 22).Value = WSmodel.Range("X44").Value
   '   rngLastCellColA.Offset(0, 23).Value = WSmodel.Range("X45").Value
   '
   '   'Changes Year-to-Year
   '   rngLastCellColA.Offset(0, 24).Value = WSmodel.Range("Y41").Value 'Col Y % change from 2011 to 2012
   '   rngLastCellColA.Offset(0, 25).Value = WSmodel.Range("Y42").Value 'Col Z % change from 2012 to 201
   '   rngLastCellColA.Offset(0, 26).Value = WSmodel.Range("Y43").Value
   '   rngLastCellColA.Offset(0, 27).Value = WSmodel.Range("Y44").Value
   '   rngLastCellColA.Offset(0, 28).Value = WSmodel.Range("Y45").Value

   'Yearly Results
   For iYear = 2011 To 2016
      Set rngYear = WSmodel.Range(WSmodel.Range("U40"), WSmodel.Range("U40").End(xlDown)).Find(iYear, LookIn:=xlValues)
      If Not rngYear Is Nothing Then
         iOffsetReportCols = iYear - 2011
         rngLastCellColA.Offset(0, 7 + iOffsetReportCols).Value = rngYear.Offset(0, 1).Value 'starting in Col H 2011 Avg daily kWh Adj
         rngLastCellColA.Offset(0, 13 + iOffsetReportCols).Value = rngYear.Offset(0, 2).Value 'starting in Col N 2011 Adj Avg daily kWh
      End If
   Next iYear
   For iYear = 2012 To 2016
      Set rngYear = WSmodel.Range(WSmodel.Range("U40"), WSmodel.Range("U40").End(xlDown)).Find(iYear, LookIn:=xlValues)
      If Not rngYear Is Nothing Then
         iOffsetReportCols = iYear - 2012
         rngLastCellColA.Offset(0, 19 + iOffsetReportCols).Value = rngYear.Offset(0, 3).Value 'starting in Col T % change from 2011 to 2012, each year relative to 2011
         rngLastCellColA.Offset(0, 24 + iOffsetReportCols).Value = rngYear.Offset(0, 4).Value 'starting in Col Y % change from 2011 to 2012, each year relative to prior year
      End If
   Next iYear
   
   'Model Statistics
   rngLastCellColA.Offset(0, 29).Value = WSmodel.Range("S34").Value 'Col AD CV(RMSE)
   rngLastCellColA.Offset(0, 30).Value = WSmodel.Range("R34").Value 'Col AE R-squared
   rngLastCellColA.Offset(0, 31).Value = WSmodel.Range("C7").Value
   rngLastCellColA.Offset(0, 32).Value = WSmodel.Range("C6").Value
   
   'Model Type
   rngLastCellColA.Offset(0, 33).Value = WSmodel.Range("C2").Value 'Col AH Model Type
   
   '1p and 2p and Total Model Coefficients
   rngLastCellColA.Offset(0, 34).Value = WSmodel.Range("InterceptAll1").Value
   rngLastCellColA.Offset(0, 35).Value = WSmodel.Range("SlopeAll1").Value
   If Left(rngLastCellColA.Offset(0, 33).Value, 1) < 3 Then rngLastCellColA.Offset(0, 36).FormulaR1C1 = "=RC[-1]/RC2"
   rngLastCellColA.Offset(0, 37).Value = WSmodel.Range("nPoints1").Value
   rngLastCellColA.Offset(0, 38).Value = WSmodel.Range("tstat1").Value
   rngLastCellColA.Offset(0, 39).Value = WSmodel.Range("C24").Value
   rngLastCellColA.Offset(0, 40).Value = WSmodel.Range("C25").Value

   'Model Coefficients
   rngLastCellColA.Offset(0, 41).Value = WSmodel.Range("TempLow1").Value 'Col AP Chg. Point Temp
   rngLastCellColA.Offset(0, 42).Value = WSmodel.Range("InterceptLow1").Value
   rngLastCellColA.Offset(0, 43).Value = WSmodel.Range("InterceptHigh1").Value
   rngLastCellColA.Offset(0, 44).Value = WSmodel.Range("SlopeLow1").Value
   rngLastCellColA.Offset(0, 45).Value = WSmodel.Range("SlopeHigh1").Value
   rngLastCellColA.Offset(0, 46).Value = WSmodel.Range("yAvgLow1").Value
   rngLastCellColA.Offset(0, 47).Value = WSmodel.Range("yAvgHigh1").Value
   If rngLastCellColA.Offset(0, 46).Value <> 0 Then rngLastCellColA.Offset(0, 48).FormulaR1C1 = "=RC[-4]/RC[-2]"
   If rngLastCellColA.Offset(0, 47).Value <> 0 Then rngLastCellColA.Offset(0, 49).FormulaR1C1 = "=RC[-4]/RC[-2]"

   'Coefficients Statistics
   rngLastCellColA.Offset(0, 50).Value = WSmodel.Range("nLow1").Value 'Col AY Left Count of Points
   rngLastCellColA.Offset(0, 51).Value = WSmodel.Range("nHigh1").Value
   rngLastCellColA.Offset(0, 52).Value = WSmodel.Range("tStatLow1").Value
   rngLastCellColA.Offset(0, 53).Value = WSmodel.Range("D24").Value
   rngLastCellColA.Offset(0, 54).Value = WSmodel.Range("D25").Value
   rngLastCellColA.Offset(0, 55).Value = WSmodel.Range("tStatHigh1").Value
   rngLastCellColA.Offset(0, 56).Value = WSmodel.Range("F24").Value
   rngLastCellColA.Offset(0, 57).Value = WSmodel.Range("F25").Value
   
   'Uncertainty
   rngLastCellColA.Offset(0, 58).FormulaR1C1 = "=1.297*SQRT(2)*RC3/RC38*RC30*RC2*SQRT(RC38)" 'Col AZ Uncertainty, % of Use
   rngLastCellColA.Offset(0, 59).FormulaR1C1 = "=RC[-1]/(RC2*RC3)"
   
   'Year with first utility bill
   rngLastCellColA.Offset(0, 60).Value = Year(WSmodel.Range("B40").Value)
   'First and last Date in range of utility bills
   rngLastCellColA.Offset(0, 61).Value = WSmodel.Range("B40").Value - WSmodel.Range("K40").Value
   rngLastCellColA.Offset(0, 62).Value = WSmodel.Range("B39").End(xlDown).Value
   Set rngLastCellColA = Nothing
End Sub

Sub FormatDataOutputTableEEaS()
'   With WBsummary.Worksheets("Sheet1")
   With ActiveSheet
      With Range(Range("A1"), Range("A1").End(xlToRight))
         .ColumnWidth = 12
         .WrapText = True
         .EntireColumn.AutoFit
      End With
      .Range("A1").ColumnWidth = 15
      
'      .Range(.Range("B2"), .Range("B950000").End(xlUp)).NumberFormat = "#,##0.0"
'      .Range(.Range("D2"), .Range("E950000").End(xlUp)).NumberFormat = "0.00%"
'      .Range(.Range("F2"), .Range("G950000").End(xlUp)).NumberFormat = "0.00"
'      .Range(.Range("H2"), .Range("S950000").End(xlUp)).NumberFormat = "#,##0.0"
'      .Range(.Range("T2"), .Range("AD950000").End(xlUp)).NumberFormat = "0.0%"
'      .Range(.Range("AE2"), .Range("AE950000").End(xlUp)).NumberFormat = "0.000"
'      .Range(.Range("AF2"), .Range("AF950000").End(xlUp)).NumberFormat = "0.0%"
'      .Range(.Range("AG2"), .Range("AG950000").End(xlUp)).NumberFormat = "0.000"
'
'      .Range(.Range("AI2"), .Range("AI950000").End(xlUp)).NumberFormat = "#,##0.0"
'      .Range(.Range("AJ2"), .Range("AJ950000").End(xlUp)).NumberFormat = "#,##0.00"
'      .Range(.Range("AK2"), .Range("AK950000").End(xlUp)).NumberFormat = "0.00%"
'      .Range(.Range("AL2"), .Range("AL950000").End(xlUp)).NumberFormat = "0"
'      .Range(.Range("AM2"), .Range("AO950000").End(xlUp)).NumberFormat = "0.00"
'
'      .Range(.Range("AP2"), .Range("AR950000").End(xlUp)).NumberFormat = "#,##0.0"
'      .Range(.Range("AS2"), .Range("AT950000").End(xlUp)).NumberFormat = "#,##0.00"
'      .Range(.Range("AU2"), .Range("AV950000").End(xlUp)).NumberFormat = "#,##0.0"
'      .Range(.Range("AW2"), .Range("AX950000").End(xlUp)).NumberFormat = "0.00%"
'      .Range(.Range("AY2"), .Range("AZ950000").End(xlUp)).NumberFormat = "0"
'      .Range(.Range("BA2"), .Range("BF950000").End(xlUp)).NumberFormat = "0.00"
'
'      .Range(.Range("BG2"), .Range("BG950000").End(xlUp)).NumberFormat = "#,##0"
'      .Range(.Range("BH2"), .Range("BH950000").End(xlUp)).NumberFormat = "0.0%"
      
      .Range(.Range("A2").Offset(0, 1), .Range("A950000").End(xlUp).Offset(0, 1)).NumberFormat = "#,##0.0"
      .Range(.Range("A2").Offset(0, 3), .Range("A950000").End(xlUp).Offset(0, 4)).NumberFormat = "0.00%"
      .Range(.Range("A2").Offset(0, 5), .Range("A950000").End(xlUp).Offset(0, 6)).NumberFormat = "0.00"
      .Range(.Range("A2").Offset(0, 7), .Range("A950000").End(xlUp).Offset(0, 18)).NumberFormat = "#,##0.0"
      .Range(.Range("A2").Offset(0, 19), .Range("A950000").End(xlUp).Offset(0, 29)).NumberFormat = "0.0%"
      .Range(.Range("A2").Offset(0, 30), .Range("A950000").End(xlUp).Offset(0, 30)).NumberFormat = "0.000"
      .Range(.Range("A2").Offset(0, 31), .Range("A950000").End(xlUp).Offset(0, 31)).NumberFormat = "0.0%"
      .Range(.Range("A2").Offset(0, 32), .Range("A950000").End(xlUp).Offset(0, 32)).NumberFormat = "0.000"
      
      .Range(.Range("A2").Offset(0, 34), .Range("A950000").End(xlUp).Offset(0, 34)).NumberFormat = "#,##0.0"
      .Range(.Range("A2").Offset(0, 35), .Range("A950000").End(xlUp).Offset(0, 35)).NumberFormat = "#,##0.00"
      .Range(.Range("A2").Offset(0, 36), .Range("A950000").End(xlUp).Offset(0, 36)).NumberFormat = "0.00%"
      .Range(.Range("A2").Offset(0, 37), .Range("A950000").End(xlUp).Offset(0, 37)).NumberFormat = "0"
      .Range(.Range("A2").Offset(0, 38), .Range("A950000").End(xlUp).Offset(0, 40)).NumberFormat = "0.00"
      
      .Range(.Range("A2").Offset(0, 41), .Range("A950000").End(xlUp).Offset(0, 43)).NumberFormat = "#,##0.0"
      .Range(.Range("A2").Offset(0, 44), .Range("A950000").End(xlUp).Offset(0, 45)).NumberFormat = "#,##0.00"
      .Range(.Range("A2").Offset(0, 46), .Range("A950000").End(xlUp).Offset(0, 47)).NumberFormat = "#,##0.0"
      .Range(.Range("A2").Offset(0, 48), .Range("A950000").End(xlUp).Offset(0, 49)).NumberFormat = "0.00%"
      .Range(.Range("A2").Offset(0, 50), .Range("A950000").End(xlUp).Offset(0, 51)).NumberFormat = "0"
      .Range(.Range("A2").Offset(0, 52), .Range("A950000").End(xlUp).Offset(0, 57)).NumberFormat = "0.00"
      
      .Range(.Range("A2").Offset(0, 58), .Range("A950000").End(xlUp).Offset(0, 58)).NumberFormat = "#,##0"
      .Range(.Range("A2").Offset(0, 59), .Range("A950000").End(xlUp).Offset(0, 59)).NumberFormat = "0.0%"
      
      .Range(.Range("A2").Offset(0, 61), .Range("A950000").End(xlUp).Offset(0, 62)).NumberFormat = "m/d/yyyy"
      
      .Range(.Range("A2"), .Range("A950000").End(xlUp).Offset(0, 80)).FormulaR1C1 = .Range(.Range("A2"), .Range("A950000").End(xlUp).Offset(0, 80)).Value
      
   End With
End Sub

Sub AutomateEEaS()
   Dim strRngDataResample As String
   Dim intModelInterval As Integer
   Dim intDataInterval As Integer
'   Dim rngFound As Range
   
'   Calls DaytypeAutoMonthly
'   Calls MonthlyColumnsReOrder
'   Calls SelectBillingData(strAutomate)
'   Calls ResampleMonthlyStart(strAutomate)
'   Calls DaytypingAuto
'   Calls ModelTypeAuto
'   Calls DaytypeAutoMonthly
  
   Application.ScreenUpdating = False
   
      If gcbDebug Then Debug.Print bLocalSuspend, gbSuspended, Application.Calculation, "AutomateEEaS1"
   

   
   strAutomate = "Automate"
    
   Workbooks("EEaS-InputTemplate.xlsx").Activate
   
'   Worksheets("ECAMautomationInputs.xlsx").Activate
      
   If Range("G2").Value = 0 Or Abs(Range("E3").Value - Range("E2").Value) < 7.1 Or Range("K2") <> "Monthly" Then
      strNrmlzBillingData = "No"
   Else
      strNrmlzBillingData = "NrmlzBillingData"
   End If
    
   If SheetExists("DataChecks") Then
      Worksheets("DataChecks").Activate
      Call DeleteWorksheetNames
      Application.DisplayAlerts = False
      Worksheets("DataChecks").Delete
   End If
   If SheetExists("Resample") Then
      Worksheets("Resample").Activate
      Call DeleteWorksheetNames
      Application.DisplayAlerts = False
      Worksheets("Resample").Delete
   End If
   If SheetExists("wsPtsList") Then
      Worksheets("wsPtsList").Activate
      Call DeleteWorksheetNames
      Application.DisplayAlerts = False
      Worksheets("wsPtsList").Delete
   End If
   If SheetExists("ResampleMonthly") Then
      Worksheets("ResampleMonthly").Activate
      Call DeleteWorksheetNames
      Application.DisplayAlerts = False
      Worksheets("ResampleMonthly").Delete
   End If
   If SheetExists("ECAMmonthlyInputs") Then
      Worksheets("ECAMmonthlyInputs").Activate
      Call DeleteWorksheetNames
      Application.DisplayAlerts = False
      Worksheets("ECAMmonthlyInputs").Delete
   End If
   Application.DisplayAlerts = True

   If strNrmlzBillingData = "NrmlzBillingData" Then
      strRngDataResample = Range("C1:G1").Address
      Call MonthlyColumnsReOrder
      '      UserFormResamplingMonthly.RefEdit1.Value = strRngDataResample
      '      UserFormResamplingMonthly.OKresampleRng_Click
      Dim dblTimeStart As Double
      Dim dblTimeEnd As Double
      Dim dblElapsedTime As Double
      dblTimeStart = Now()
   If gcbDebug Then Debug.Print bLocalSuspend, gbSuspended, Application.Calculation, "AutomateEEaS2"
      Call ResampleMonthlyStart(strAutomate)
      dblTimeEnd = Now
      dblElapsedTime = dblTimeEnd - dblTimeStart
      Debug.Print dblElapsedTime
   If gcbDebug Then Debug.Print bLocalSuspend, gbSuspended, Application.Calculation, "AutomateEEaS3"
      Call SelectBillingData(strAutomate)
   If gcbDebug Then Debug.Print bLocalSuspend, gbSuspended, Application.Calculation, "AutomateEEaS4"
   Else
      strRngDataResample = Range("C1:F1").Address
      intModelInterval = 60
      If Range("K2").Value = "Daily" Then intModelInterval = 1440
      intDataInterval = Round(1440 * (Range("C3").Value - Range("C2").Value), 0)
      UserFormResampling1InputHdrs.RefEdit1.Value = strRngDataResample
      UserFormResampling1InputHdrs.OKresampleRng_Click
      UserFormResampling2.TextBox2.Value = intModelInterval
      
      UserFormResampling2.ListBox2.Selected(0) = True
      UserFormResampling2.ListBox2.Selected(1) = True
      UserFormResampling2.IntervalButton_Click
      UserFormResampling2.ListBox3.Selected(0) = True
      If intModelInterval = 1440 And Abs(intDataInterval - intModelInterval) = 0 Then
         UserFormResampling2.PriorTimeButton_Click
      Else
         UserFormResampling2.TimeWtAverageButton_Click
      End If
      
      UserFormResampling2.ListBox3.Selected(1) = True
      If intModelInterval = 1440 And Abs(intDataInterval - intModelInterval) = 0 Then
         UserFormResampling2.PriorTimeButton_Click
      Else
         UserFormResampling2.TimeWtAverageButton_Click
      End If
      
      UserFormResampling2.TextBox1.Value = 180
      UserFormResampling2.TextBox2.Value = intModelInterval
      
      UserFormResampling2.OKbutton_Click
   If gcbDebug Then Debug.Print bLocalSuspend, gbSuspended, Application.Calculation, "AutomateEEaS3"
      Call SelectBillingData(strAutomate)
   If gcbDebug Then Debug.Print bLocalSuspend, gbSuspended, Application.Calculation, "AutomateEEaS4"
   End If
   
   If gcbDebug Then Debug.Print bLocalSuspend, gbSuspended, Application.Calculation, "AutomateEEaS5"
   
   If strNrmlzBillingData <> "NrmlzBillingData" Then
      'Create Load Profile by Day and Evaluate Daytypes
      Call DaytypingAuto
      Worksheets("Data").Activate
      '   Associate Model Types with Daytypes
      Call ModelTypeAuto
   Else
      Call DaytypeAutoMonthly
      Call ModelTypeAuto
   End If
   

   'Define whether dependent variable is energy consumption or rate of energy consumption, e.g. kWh or kW
   strUseOrRate = Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("H2").Value
   
   'Define project dates
   Call CreatePrePostDates(strAutomate)
   If strNrmlzBillingData <> "NrmlzBillingData" Then
      If Right(Range("W6"), 3) <> "_th" And Right(Range("W6"), 5) <> "th/hr" And Left(Range("W6"), 6) <> "therms" And Left(Range("W6"), 6) <> "Therms" Then
         Call OutliersAuto
      End If
   End If
   
   'Define confidence level for savings estimates
   If Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("J2") > 0.49 And Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("J2") < 0.99 Then
      ActiveWorkbook.Names.Add Name:="ConfLvl", RefersTo:=Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("J2").Value
   Else
      ActiveWorkbook.Names.Add Name:="ConfLvl", RefersTo:=0.8
   End If
   
   'Read weather site names
   If Len(Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("O2").Value) > 1 Then
      ActiveWorkbook.Names.Add Name:="strWthrSiteActual", RefersTo:=Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("O2").Value
   End If
   If Len(Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("O2").Value) > 1 Then
      ActiveWorkbook.Names.Add Name:="strWthrSiteTMY", RefersTo:=Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("P2").Value
   End If
   
   'Define whether models are Daily, or Hourly or non-Monthly models
   If strNrmlzBillingData <> "NrmlzBillingData" Then
      If Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("K2") = "Hourly" Then
         strMV_DaytypeOrOccupancy = "Occ"
         strMV_TimeBasis = "DateHour"
      Else
         strMV_DaytypeOrOccupancy = "Dtype"
         strMV_TimeBasis = "Date"
      End If
      ActiveWorkbook.Names.Add "mvDaytypeOrOccupancy", RefersToR1C1:=strMV_DaytypeOrOccupancy
   Else
      strMV_DaytypeOrOccupancy = "Dtype"
      ActiveWorkbook.Names.Add "mvDaytypeOrOccupancy", RefersToR1C1:=strMV_DaytypeOrOccupancy
      Call DaytypeAutoMonthly
   End If
   
   'Copy expected savings
   ActiveWorkbook.Names.Add Name:="SavingsExpected", RefersTo:=Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("R2").Value
      
   'If models are Hourly, then Copy and Paste Hourtypes or ComboCats if present
   If strMV_DaytypeOrOccupancy = "Occ" Then
      If Len(Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("N2").Value) > 1 And Len(Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("N3").Value) > 1 Then
         Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range(Range("N2"), Range("N2").End(xlDown)).Copy
         Range("P7").PasteSpecial
      End If
   End If
   
   
   
   If gcbDebug Then Debug.Print bLocalSuspend, gbSuspended, Application.Calculation, "AutomateEEaS6"
   
   
   
   'Create Baseline Models
   If strNrmlzBillingData <> "NrmlzBillingData" Then
      Call MVbaseline(strAutomate)
      '      Call MAPEbase(strAutomate)
   Else
      Call MVbaselineMonthly(strAutomate)
'      Call BaseSumry
   End If
   
   If gcbDebug Then Debug.Print bLocalSuspend, gbSuspended, Application.Calculation, "AutomateEEaS4"
   
   

   
'   Call MAPEbase(strAutomate)
'
'   With Worksheets("Data")
'      Set rngFound = .Range(.Range("T6"), .Range("T6").End(xlDown)).Find("Post Period", LookIn:=xlValues)
'   End With
'   If Not rngFound Is Nothing Then
'      'Evaluate Savings for post period: modrMandVsavings.Savings()
'      If strNrmlzBillingData <> "NrmlzBillingData" Then
'         Call Savings(strAutomate)
'      Else
'         Call SavingsMonthly(strAutomate)
'      End If
'      '   Call MAPEbase(strAutomate)
'   End If
'
'   'Annualize savings using TMY3 weather: modrMandV_TMY3.
'   If strNrmlzBillingData <> "NrmlzBillingData" Then
'      Call PrepTMY3data(strAutomate)
'      Call BaselineAnnual
'      If Not rngFound Is Nothing Then
'         Call MVpost(strAutomate)
'         Call SavingsAnnual(strAutomate)
'      End If
'   Else
'      Call PrepTMY3data(strAutomate)
'      Call BaselineAnnualMonthly
'      If Not rngFound Is Nothing Then
'         Call MVpostMonthly(strAutomate)
'         Call SavingsAnnualMonthly(strAutomate)
'      End If
'   End If
'   If Not rngFound Is Nothing Then
'      Call MAPEpost(strAutomate)
'   End If
'

'   'Prepare MVreport
'   Call SaveModelsAndSavingsEEaS
   
   'Order Worksheets
   Call OrderMandVsheets
   
   Application.ScreenUpdating = True
'   Set rngFound = Nothing
End Sub 'AutomateEEaS

Sub Automate()
   Dim strRngDataResample As String
   Dim intModelInterval As Integer
   Dim intDataInterval As Integer
   Dim rngFound As Range
   Dim WS As Worksheet
   
   Debug.Print "Start", Now()
   
   strAutomate = "Automate"
    
   Workbooks(strSourceDataFileName).Activate
   Worksheets("ECAMautomationInputs").Activate
   
boolEVOmodelsOnly = False
If Range("Q2") = "True" Then boolEVOmodelsOnly = True

      
   If Range("G2").Value = 0 Or Abs(Range("E3").Value - Range("E2").Value) < 7.1 Or Range("K2") <> "Monthly" Then
      strNrmlzBillingData = "No"
   Else
      strNrmlzBillingData = "NrmlzBillingData"
   End If
    
   If SheetExists("DataChecks") Then
      Worksheets("DataChecks").Activate
      Call DeleteWorksheetNames
      Application.DisplayAlerts = False
      Worksheets("DataChecks").Delete
   End If
   If SheetExists("Resample") Then
      Worksheets("Resample").Activate
      Call DeleteWorksheetNames
      Application.DisplayAlerts = False
      Worksheets("Resample").Delete
   End If
   If SheetExists("wsPtsList") Then
      Worksheets("wsPtsList").Activate
      Call DeleteWorksheetNames
      Application.DisplayAlerts = False
      Worksheets("wsPtsList").Delete
   End If
   If SheetExists("ResampleMonthly") Then
      Worksheets("ResampleMonthly").Activate
      Call DeleteWorksheetNames
      Application.DisplayAlerts = False
      Worksheets("ResampleMonthly").Delete
   End If
   If SheetExists("ECAMmonthlyInputs") Then
      Worksheets("ECAMmonthlyInputs").Activate
      Call DeleteWorksheetNames
      Application.DisplayAlerts = False
      Worksheets("ECAMmonthlyInputs").Delete
   End If
   Application.DisplayAlerts = True

   If strNrmlzBillingData = "NrmlzBillingData" Then
      strRngDataResample = Range("C1:G1").Address
      Call MonthlyColumnsReOrder
      '      UserFormResamplingMonthly.RefEdit1.Value = strRngDataResample
      '      UserFormResamplingMonthly.OKresampleRng_Click
      
      Call ResampleMonthlyStart(strAutomate)
      Call SelectBillingData(strAutomate)
   Else
'        If boolEVOmodelsOnly <> True Then
              strRngDataResample = Range("C1:F1").Address
              intModelInterval = 60
              If Range("K2").Value = "Daily" Then intModelInterval = 1440
              intDataInterval = Round(1440 * (Range("C3").Value - Range("C2").Value), 0)
              UserFormResampling1InputHdrs.RefEdit1.Value = strRngDataResample
              UserFormResampling1InputHdrs.OKresampleRng_Click
              UserFormResampling2.TextBox2.Value = intModelInterval
              UserFormResampling2.ListBox2.Selected(0) = True
              UserFormResampling2.ListBox2.Selected(1) = True
              UserFormResampling2.IntervalButton_Click
              UserFormResampling2.ListBox3.Selected(0) = True
              If intModelInterval = 1440 And Abs(intDataInterval - intModelInterval) = 0 Then
                 UserFormResampling2.PriorTimeButton_Click
              Else
                 UserFormResampling2.TimeWtAverageButton_Click
              End If
              
              UserFormResampling2.ListBox3.Selected(1) = True
              If intModelInterval = 1440 And Abs(intDataInterval - intModelInterval) = 0 Then
                 UserFormResampling2.PriorTimeButton_Click
              Else
                 UserFormResampling2.TimeWtAverageButton_Click
              End If
              
              UserFormResampling2.TextBox1.Value = 120
              UserFormResampling2.TextBox2.Value = intModelInterval
              UserFormResampling2.TextBox3.Value = 1
              
              UserFormResampling2.OKbutton_Click
'              Worksheets("Resample").Range("B6").Value = Worksheets("ECAMautomationInputs").Range("D2").Value
'              Worksheets("Resample").Range("C6").Value = Worksheets("ECAMautomationInputs").Range("F2").Value
'        Else
'            Worksheets.Add
'            ActiveSheet.Name = "Resample"
'            Range("A5").Value = "Time"
'            Range("B5").Value = Worksheets("ECAMautomationInputs").Range("D1").Value
'            Range("C5").Value = Worksheets("ECAMautomationInputs").Range("F1").Value
'            Worksheets("ECAMautomationInputs").Range(Worksheets("ECAMautomationInputs").Range("C2"), Worksheets("ECAMautomationInputs").Range("C1").End(xlDown)).Copy destination:=Range("A6")
'            Worksheets("ECAMautomationInputs").Range(Worksheets("ECAMautomationInputs").Range("D2"), Worksheets("ECAMautomationInputs").Range("D1").End(xlDown)).Copy destination:=Range("B6")
'            Worksheets("ECAMautomationInputs").Range(Worksheets("ECAMautomationInputs").Range("F2"), Worksheets("ECAMautomationInputs").Range("F1").End(xlDown)).Copy destination:=Range("C6")
'            Call ReportMissingData
'        End If
      Call SelectData(strAutomate)
   End If
   
'   Call DefineAutoDatesAndModelIntervals
   
   'Define project dates
   Call CreatePrePostDates(strAutomate)
   If strNrmlzBillingData <> "NrmlzBillingData" Then
      If Right(Range("W6"), 3) <> "_th" And Right(Range("W6"), 5) <> "th/hr" And Left(Range("W6"), 6) <> "therms" And Left(Range("W6"), 6) <> "Therms" Then
         Call OutliersAuto
      End If
   End If
   
   'Define whether models are Daily, or Hourly or non-Monthly models
   If strNrmlzBillingData <> "NrmlzBillingData" Then
      If Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("K2") = "Hourly" Then
         strMV_DaytypeOrOccupancy = "Occ"
         strMV_TimeBasis = "DateHour"
      Else
         strMV_DaytypeOrOccupancy = "Dtype"
         strMV_TimeBasis = "Date"
      End If
      ActiveWorkbook.Names.Add "mvDaytypeOrOccupancy", RefersToR1C1:=strMV_DaytypeOrOccupancy
   Else
      strMV_DaytypeOrOccupancy = "Dtype"
      ActiveWorkbook.Names.Add "mvDaytypeOrOccupancy", RefersToR1C1:=strMV_DaytypeOrOccupancy
      Call DaytypeAutoMonthly
   End If
   
   If strNrmlzBillingData <> "NrmlzBillingData" Then
      'Create Load Profile by Day and Evaluate Daytypes
      'If modeling is hourly, also define hourtypes.  (Called by DaytypingAuto.)
        Call DaytypingAuto
      Worksheets("Data").Activate
      '   Associate Model Types with Daytypes and Spell and Case-check input model types
      If strMV_DaytypeOrOccupancy <> "Occ" Then
         Call ModelTypeAuto
      End If
   Else
      Call DaytypeAutoMonthly
      '   Spell and Case-check input model types
      Call ModelTypeAuto
   End If

   'Define whether dependent variable is energy consumption or rate of energy consumption, e.g. kWh or kW
   strUseOrRate = Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("H2").Value
   
   'Define confidence level for savings estimates
   If Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("J2") > 0.49 And Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("J2") < 0.99 Then
      ActiveWorkbook.Names.Add Name:="ConfLvl", RefersTo:=Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("J2").Value
   Else
      ActiveWorkbook.Names.Add Name:="ConfLvl", RefersTo:=0.8
   End If
   
   'Read weather site names
   If Len(Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("O2").Value) > 1 Then
      ActiveWorkbook.Names.Add Name:="strWthrSiteActual", RefersTo:=Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("O2").Value
   End If
   If Len(Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("P2").Value) > 1 Then
      ActiveWorkbook.Names.Add Name:="strWthrSiteTMY", RefersTo:=Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("P2").Value
   End If
   
   'Copy expected savings
   ActiveWorkbook.Names.Add Name:="SavingsExpected", RefersTo:=Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("R2").Value
      
   'If models are Hourly, then Copy and Paste Hourtypes or ComboCats if present
   If strMV_DaytypeOrOccupancy = "Occ" Then
      If Len(Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("N2").Value) > 1 And Len(Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("N3").Value) > 1 Then
         Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range(Range("N2"), Range("N2").End(xlDown)).Copy
         Range("P7").PasteSpecial
      End If
   End If
   
   'Create Baseline Models
   If strNrmlzBillingData <> "NrmlzBillingData" Then
      Call MVbaseline(strAutomate)
   Else
      Call MVbaselineMonthly(strAutomate)
   End If
   If boolEVOmodelsOnly <> True Then
       Call BaseSumry
       Call MAPEbase(strAutomate)
   End If
   
   With Worksheets("Data")
      Set rngFound = .Range(.Range("T6"), .Range("T6").End(xlDown)).Find("Post Period", LookIn:=xlValues)
   End With
   If Not rngFound Is Nothing Then
      'Evaluate Savings for post period: modrMandVsavings.Savings()
      If strNrmlzBillingData <> "NrmlzBillingData" Then
         Call Savings(strAutomate)
      Else
         Call SavingsMonthly(strAutomate)
      End If
   End If

If boolEVOmodelsOnly <> True Then
   'Annualize savings using TMY3 weather: modrMandV_TMY3.
   If strNrmlzBillingData <> "NrmlzBillingData" Then
        Set WS = Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs")
        If strMV_DaytypeOrOccupancy = "Occ" And Application.WorksheetFunction.Count(WS.ListObjects("TMY3data").DataBodyRange) = 8760 _
             Or strMV_DaytypeOrOccupancy = "Dtype" And Application.WorksheetFunction.Count(WS.ListObjects("TMY3data").DataBodyRange) = 365 Then
            Call PrepTMY3data(strAutomate)
            Call BaselineAnnual
            If Not rngFound Is Nothing Then
               Call MVpost(strAutomate)
               Call SavingsAnnual(strAutomate)
            End If
        End If
   Else
        Set WS = Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs")
        If Application.WorksheetFunction.Count(WS.ListObjects("TMY3data").DataBodyRange) = 12 Then
            Call PrepTMY3data(strAutomate)
            Call BaselineAnnualMonthly
            If Not rngFound Is Nothing Then
               Call MVpostMonthly(strAutomate)
               Call SavingsAnnualMonthly(strAutomate)
            End If
        End If
   End If
   If Not rngFound Is Nothing Then
      Call MAPEpost(strAutomate)
   End If
   
   'Prepare MVreport
   If SheetExistsPartial("BaseSumry") And SheetExistsPartial("PostSumry") Then
        Call SaveModelsAndSavings
   End If
End If

   'Order Worksheets
   Call OrderMandVsheets
   strAutomate = ""
   Debug.Print "End", Now()
   
   Set rngFound = Nothing
   Set WS = Nothing
End Sub 'Automate

Sub MonthlyColumnsReOrder()
   Dim WS1 As Worksheet

   Set WS1 = ActiveSheet
   Worksheets.Add
   ActiveSheet.Name = "ECAMmonthlyInputs"
'   WS1.UsedRange.Copy
   Range(WS1.Range("A1"), WS1.UsedRange).Copy
   Range("A1").PasteSpecial
   Columns("E:G").Cut
   Columns("C:C").Insert Shift:=xlToRight
   
   Set WS1 = Nothing
End Sub

Sub ModelTypeAuto()
   'Copied from DaytypingAuto
   'ModelTypes are either read from a file, or,
   'if ModelTypes in file are blank, ModelTypes will be created automatically.
   'For use only with full automation, reading data from a file so that
   'the dependent variable is known.
   
'  Called by Automate
'  Called by AutomateEEaS

   Dim iDtype As Integer
   Dim iDtypeCount As Integer
   Dim rngModelTypes As Range
   Dim rngFound As Range
   Dim strAcctName As String
   Dim strModelType As String
   
   Const csProc As String = "ModelTypeAuto"

   '   Dim wbECAM As Workbook
   Dim wsECAMinputs As Worksheet

   '   Set wbECAM = ActiveWorkbook
   Set wsECAMinputs = Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs")
   
   'Baseline ModelTypes
   If Len(wsECAMinputs.Range("M2")) > 1 Then
      Set rngModelTypes = wsECAMinputs.Range(wsECAMinputs.Range("M2"), wsECAMinputs.Range("M50").End(xlUp))
      rngModelTypes.Replace What:="P", Replacement:="p", lookat:=xlPart
      rngModelTypes.Replace What:="c", Replacement:="C", lookat:=xlPart
      rngModelTypes.Replace What:="h", Replacement:="H", lookat:=xlPart
      rngModelTypes.Replace What:="zero", Replacement:="zero", lookat:=xlPart
      rngModelTypes.Copy
      Worksheets("Daytypes").Range("D2").PasteSpecial xlPasteValues
   Else
'      With Worksheets("Daytypes")
'         iDtypeCount = .Range(.Range("C2"), .Range("C11").End(xlUp)).Cells.Count
'         For iDtype = 1 To iDtypeCount
'            If .Range("C2").Offset(iDtype - 1).Value <> "Holiday" Then
'               .Range("D2").Offset(iDtype - 1).Value = "4p"
'            Else
'               .Range("D2").Offset(iDtype - 1).Value = "1p"
'            End If
'         Next iDtype
'      End With
   End If
   
   'Post ModelTypes
   If Len(wsECAMinputs.Range("N2")) > 1 Then
      Set rngModelTypes = wsECAMinputs.Range(wsECAMinputs.Range("N2"), wsECAMinputs.Range("N50").End(xlUp))
      rngModelTypes.Replace What:="P", Replacement:="p", lookat:=xlPart
      rngModelTypes.Replace What:="c", Replacement:="C", lookat:=xlPart
      rngModelTypes.Replace What:="h", Replacement:="H", lookat:=xlPart
      rngModelTypes.Replace What:="zero", Replacement:="zero", lookat:=xlPart
      rngModelTypes.Copy
      Worksheets("Daytypes").Range("E2").PasteSpecial xlPasteValues
   Else
'      With Worksheets("Daytypes")
'         iDtypeCount = .Range(.Range("C2"), .Range("C11").End(xlUp)).Cells.Count
'         For iDtype = 1 To iDtypeCount
'            If .Range("C2").Offset(iDtype - 1).Value <> "Holiday" Then
'               .Range("E2").Offset(iDtype - 1).Value = "4p"
'            Else
'               .Range("E2").Offset(iDtype - 1).Value = "1p"
'            End If
'         Next iDtype
'      End With
   End If
   
   Set rngModelTypes = Nothing
   Set rngFound = Nothing
End Sub 'ModelTypeAuto

Sub OutliersAuto()
   Dim cel As Range
   Dim wsQC As Worksheet
   Dim rngDateTimes As Range
   Dim var As Variant
   Dim celFound As Range
   
'   strSourceDataFileName = "InputMockupForAutomated4.xlsx"

   Set wsQC = Workbooks(strSourceDataFileName).Worksheets("DataChecks")
   Set rngDateTimes = Worksheets("Data").Range(Worksheets("Data").Range("C7"), Worksheets("Data").Range("C1048576").End(xlUp))
   
   If wsQC.Range("A6").Value > 32000 Then
      For Each cel In wsQC.Range(wsQC.Range("A6"), wsQC.Range("A1048576").End(xlUp)).Cells
         Set celFound = Application.WorksheetFunction.Index(rngDateTimes, Application.WorksheetFunction.Match(cel, rngDateTimes))
         If Not celFound Is Nothing Then
            If boolEVOmodelsOnly <> True Or celFound.Offset(0, 17) <> "Post Period" Then Range(celFound.Offset(0, 17), celFound.Offset(0, 17)).Value = "Outlier"
         End If
      Next cel
   End If
   If wsQC.Range("B6").Value > 32000 Then
      For Each cel In wsQC.Range(wsQC.Range("B6"), wsQC.Range("B1048576").End(xlUp)).Cells
         Set celFound = Application.WorksheetFunction.Index(rngDateTimes, Application.WorksheetFunction.Match(cel, rngDateTimes))
         If Not celFound Is Nothing Then
            If boolEVOmodelsOnly <> True Or celFound.Offset(0, 17) <> "Post Period" Then Range(celFound.Offset(0, 17), celFound.Offset(0, 17)).Value = "Outlier"
         End If
      Next cel
   End If
   If wsQC.Range("D6").Value > 32000 Then
      For Each cel In wsQC.Range(wsQC.Range("D6"), wsQC.Range("D1048576").End(xlUp)).Cells
         Set celFound = Application.WorksheetFunction.Index(rngDateTimes, Application.WorksheetFunction.Match(cel, rngDateTimes))
         If Not celFound Is Nothing Then
            If boolEVOmodelsOnly <> True Or celFound.Offset(0, 17) <> "Post Period" Then Range(celFound.Offset(0, 17), celFound.Offset(0, 17)).Value = "Outlier"
         End If
      Next cel
   End If
   If wsQC.Range("E6").Value > 32000 Then
      For Each cel In wsQC.Range(wsQC.Range("E6"), wsQC.Range("E1048576").End(xlUp)).Cells
         Set celFound = Application.WorksheetFunction.Index(rngDateTimes, Application.WorksheetFunction.Match(cel, rngDateTimes))
         If Not celFound Is Nothing Then
            If boolEVOmodelsOnly <> True Or celFound.Offset(0, 17) <> "Post Period" Then Range(celFound.Offset(0, 17), celFound.Offset(0, 17)).Value = "Outlier"
         End If
      Next cel
   End If
   If wsQC.Range("G6").Value > 32000 Then
      For Each cel In wsQC.Range(wsQC.Range("G6"), wsQC.Range("G1048576").End(xlUp)).Cells
         Set celFound = Application.WorksheetFunction.Index(rngDateTimes, Application.WorksheetFunction.Match(cel, rngDateTimes))
         If Not celFound Is Nothing Then
            If boolEVOmodelsOnly <> True Or celFound.Offset(0, 17) <> "Post Period" Then Range(celFound.Offset(0, 17), celFound.Offset(0, 17)).Value = "Outlier"
         End If
      Next cel
   End If
   If wsQC.Range("H6").Value > 32000 Then
      For Each cel In wsQC.Range(wsQC.Range("H6"), wsQC.Range("H1048576").End(xlUp)).Cells
         Set celFound = Application.WorksheetFunction.Index(rngDateTimes, Application.WorksheetFunction.Match(cel, rngDateTimes))
         If Not celFound Is Nothing Then
            If boolEVOmodelsOnly <> True Or celFound.Offset(0, 17) <> "Post Period" Then Range(celFound.Offset(0, 17), celFound.Offset(0, 17)).Value = "Outlier"
         End If
      Next cel
   End If
   If wsQC.Range("J6").Value > 32000 Then
      For Each cel In wsQC.Range(wsQC.Range("J6"), wsQC.Range("J1048576").End(xlUp)).Cells
         Set celFound = Application.WorksheetFunction.Index(rngDateTimes, Application.WorksheetFunction.Match(cel, rngDateTimes))
         If Not celFound Is Nothing Then
            If boolEVOmodelsOnly <> True Or celFound.Offset(0, 17) <> "Post Period" Then Range(celFound.Offset(0, 17), celFound.Offset(0, 17)).Value = "Outlier"
         End If
      Next cel
   End If
   If wsQC.Range("K6").Value > 32000 Then
      For Each cel In wsQC.Range(wsQC.Range("K6"), wsQC.Range("K1048576").End(xlUp)).Cells
         Set celFound = Application.WorksheetFunction.Index(rngDateTimes, Application.WorksheetFunction.Match(cel, rngDateTimes))
         If Not celFound Is Nothing Then
            If boolEVOmodelsOnly <> True Or celFound.Offset(0, 17) <> "Post Period" Then Range(celFound.Offset(0, 17), celFound.Offset(0, 17)).Value = "Outlier"
         End If
      Next cel
   End If
   
   Call AddNewData
   
   Set cel = Nothing
   Set celFound = Nothing
   Set wsQC = Nothing
   Set rngDateTimes = Nothing
End Sub

Function UsedRangeAddress()
   Dim rng1 As Range
   Set rng1 = RealUsedRange
   UsedRangeAddress = rng1.Address
   'If Rng1 Is Nothing Then
   '    MsgBox "There is no used range, the worksheet is empty."
   'Else
   '    MsgBox "The real used range is: " & Rng1.Address
   'End If
   Set rng1 = Nothing
End Function
 
Public Function RealUsedRange() As Range
     
   Dim FirstRow        As Long
   Dim LastRow         As Long
   Dim FirstColumn     As Integer
   Dim LastColumn      As Integer
     
   On Error Resume Next
     
   FirstRow = Cells.Find(What:="*", After:=Range("IV65536"), LookIn:=xlValues, lookat:= _
      xlPart, SearchOrder:=xlByRows, SearchDirection:=xlNext).Row
     
   FirstColumn = Cells.Find(What:="*", After:=Range("IV65536"), LookIn:=xlValues, lookat:= _
      xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlNext).Column
     
   LastRow = Cells.Find(What:="*", After:=Range("A1"), LookIn:=xlValues, lookat:= _
      xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
     
   LastColumn = Cells.Find(What:="*", After:=Range("A1"), LookIn:=xlValues, lookat:= _
      xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious).Column
     
   Set RealUsedRange = Range(Cells(FirstRow, FirstColumn), Cells(LastRow, LastColumn))
     
   On Error GoTo 0
     
End Function
