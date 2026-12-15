Attribute VB_Name = "modDataSummaries"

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

Sub TestNumFields()
Dim numFields As Integer
    Set pTabl = ActiveSheet.PivotTables(1)
numFields = pTabl.DataFields.Count * pTabl.ColumnFields.Count

End Sub

Sub DataSummaryPivotTable()
' This Sub creates data summaries of the DataFields in the active DataRange of a PivotTable
'gh 10/2/15 added error handling and suspend
On Error GoTo ErrorHandler
    Const csProc As String = "DataSummaryPivotTable"
    Dim blocalsuspend As Boolean
    Dim rngFirstHeaderCel As Range
    Dim pTabl As PivotTable
    Dim strMsg As String
    Dim strTitle As String
    Dim numFields As Integer
    Dim strName As String

    blocalsuspend = Not gbSuspended
    If Not gbSuspended Then Call SuspendStart

'    Application.ScreenUpdating = False
'    lngCalcSetting = Application.Calculation
'    Application.Calculation = xlCalculationManual

    Set pTabl = ActiveSheet.PivotTables("ptECAM1")
    If Not NameExists(ActiveSheet.Name & "!pt1FirstDataCell") Then Call PT_RangeNames
    numFields = pTabl.DataBodyRange.Columns.Count

    iptName = 1
    strName = ActiveSheet.Name & "!pt" & iptName & "FirstDataCell"

    Set rngFirstHeaderCel = ActiveSheet.Range(strName).Offset(0, numFields + 4)
    pTabl.DataBodyRange.Rows(0).Copy
    rngFirstHeaderCel.PasteSpecial

    Call DataSummaryLabels(rngFirstHeaderCel)
    Call DataSummaryFormulas(rngFirstHeaderCel, numFields)
    
ProcExit:
    On Error Resume Next
    Set pTabl = Nothing
    Set rngFirstHeaderCel = Nothing
'    Application.Calculation = lngCalcSetting
'    Application.ScreenUpdating = True
    If gbSuspended And blocalsuspend Then Call SuspendEnd(csProc)
    Exit Sub

ErrorHandler:
    'Application.Calculation = lngCalcSetting
    'Application.ScreenUpdating = True
    'Set rngFirstHeaderCel = Nothing
    'Set ptabl = Nothing
    
    If InStr(err.Description, "PivotTables") > 0 Then    'Err.Number = 1004 Then
        strMsg = " The active worksheet either does not contain a PivotTable or the PivotTable doesn't have any data." & vbCrLf
        strMsg = strMsg & "This type of Data Summary is for PivotTable data."
        strTitle = "No PivotTable data available for Summary"
        MsgBox strMsg, , strTitle
    Else
        'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
    End If
    Resume ProcExit
    Resume

End Sub

Sub TestLabels()
Call DataSummaryLabels(Range("CY27"))
End Sub

Sub DataSummaryLabels(rngFirstHeaderCel As Range)
    Dim rngFirstLabel As Range
    Dim rng As Range

    Set rngFirstLabel = rngFirstHeaderCel.Offset(1, -2)
    rngFirstLabel.Value = 1
    rngFirstLabel.Offset(1, 0).Value = 0.977
    rngFirstLabel.Offset(2, 0).Value = 0.95
    rngFirstLabel.Offset(3, 0).Value = 0.9
    rngFirstLabel.Offset(4, 0).Value = 0.841
    rngFirstLabel.Offset(5, 0).Value = 0.75
    rngFirstLabel.Offset(6, 0).Value = 0.5
    rngFirstLabel.Offset(7, 0).Value = 0.25
    rngFirstLabel.Offset(8, 0).Value = 0.159
    rngFirstLabel.Offset(9, 0).Value = 0.1
    rngFirstLabel.Offset(10, 0).Value = 0.05
    rngFirstLabel.Offset(11, 0).Value = 0.023
    rngFirstLabel.Offset(12, 0).Value = 0

    rngFirstLabel.Offset(16, 0).Value = 3
    rngFirstLabel.Offset(17, 0).Value = 2
    rngFirstLabel.Offset(18, 0).Value = 1
    rngFirstLabel.Offset(19, 0).Value = 0
    rngFirstLabel.Offset(20, 0).Value = -1
    rngFirstLabel.Offset(21, 0).Value = -2
    rngFirstLabel.Offset(22, 0).Value = -3

    Set rng = Range(rngFirstLabel.Offset(1, 1), rngFirstLabel.Offset(11, 1))
    
    rng.FormulaR1C1 = "=""Percentile "" & 100*RC[-1]"
    
    rngFirstLabel.Offset(0, 1).Value = "Maximum"
    rngFirstLabel.Offset(6, 1).Value = "Median"
    rngFirstLabel.Offset(12, 1).Value = "Minimum"

    Set rng = Range(rngFirstLabel.Offset(16, 1), rngFirstLabel.Offset(18, 1))
    rng.FormulaR1C1 = "=""+"" &ABS(RC[-1]) & ""s"""
    rng.Font.Name = "Symbol"
    Set rng = Range(rngFirstLabel.Offset(20, 1), rngFirstLabel.Offset(22, 1))
    rng.FormulaR1C1 = "=""-"" &ABS(RC[-1]) & ""s"""
    rng.Font.Name = "Symbol"
    rngFirstLabel.Offset(19, 1).Value = "Average"

    rngFirstLabel.Offset(14, 1).Value = "Std Deviation"
    
    rngFirstLabel.Offset(24, 1).Value = "Low to High Ratio"

    Set rng = Range(rngFirstLabel.Offset(0, 1), rngFirstLabel.Offset(24, 1))
    With rng
        .HorizontalAlignment = xlRight
        .IndentLevel = 1
        .EntireColumn.AutoFit
    End With

End Sub

Sub TestFormulas()
Call DataSummaryFormulas(Range("H27"), 2)
End Sub

Sub DataSummaryFormulas(rngFirstHeaderCel As Range, numFields As Integer)
    Dim rngFirstLabel As Range
    Dim rng As Range
    Dim iFieldNum As Integer
    Dim iColOffset As Integer

    Set rngFirstLabel = rngFirstHeaderCel.Offset(1, -2)
    iptName = 1
    
    For iFieldNum = 1 To numFields
        iColOffset = -1 - iFieldNum
        Set rng = Range(rngFirstLabel.Offset(1, iFieldNum + 1), rngFirstLabel.Offset(11, iFieldNum + 1))
        rng.FormulaR1C1 = "=IF(ISERROR(PERCENTILE(pt" & iptName & "Field" & Format(iFieldNum, "00") & ",RC[" & iColOffset & "])),"""",PERCENTILE(pt" & iptName & "Field" & Format(iFieldNum, "00") & ",RC[" & iColOffset & "]))"
        rngFirstLabel.Offset(0, iFieldNum + 1).FormulaR1C1 = "=IF(ISERROR(MAX(pt" & iptName & "Field" & Format(iFieldNum, "00") & ")),"""",MAX(pt" & iptName & "Field" & Format(iFieldNum, "00") & "))"
        rngFirstLabel.Offset(12, iFieldNum + 1).FormulaR1C1 = "=IF(ISERROR(MIN(pt" & iptName & "Field" & Format(iFieldNum, "00") & ")),"""",MIN(pt" & iptName & "Field" & Format(iFieldNum, "00") & "))"

        rngFirstLabel.Offset(14, iFieldNum + 1).FormulaR1C1 = "=IF(ISERROR(STDEV(pt" & iptName & "Field" & Format(iFieldNum, "00") & ")),"""",STDEV(pt" & iptName & "Field" & Format(iFieldNum, "00") & "))"

        rngFirstLabel.Offset(19, iFieldNum + 1).FormulaR1C1 = "=IF(ISERROR(AVERAGE(pt" & iptName & "Field" & Format(iFieldNum, "00") & ")),"""",AVERAGE(pt" & iptName & "Field" & Format(iFieldNum, "00") & "))"

        rngFirstLabel.Offset(16, iFieldNum + 1).FormulaR1C1 = "=IF(ISERROR(STDEV(pt" & iptName & "Field" & Format(iFieldNum, "00") & ")),"""",R[+3]C+RC[" & iColOffset & "]*R[-2]C)"
        rngFirstLabel.Offset(17, iFieldNum + 1).FormulaR1C1 = "=IF(ISERROR(STDEV(pt" & iptName & "Field" & Format(iFieldNum, "00") & ")),"""",R[+2]C+RC[" & iColOffset & "]*R[-3]C)"
        rngFirstLabel.Offset(18, iFieldNum + 1).FormulaR1C1 = "=IF(ISERROR(STDEV(pt" & iptName & "Field" & Format(iFieldNum, "00") & ")),"""",R[+1]C+RC[" & iColOffset & "]*R[-4]C)"
        rngFirstLabel.Offset(20, iFieldNum + 1).FormulaR1C1 = "=IF(ISERROR(STDEV(pt" & iptName & "Field" & Format(iFieldNum, "00") & ")),"""",R[-1]C+RC[" & iColOffset & "]*R[-6]C)"
        rngFirstLabel.Offset(21, iFieldNum + 1).FormulaR1C1 = "=IF(ISERROR(STDEV(pt" & iptName & "Field" & Format(iFieldNum, "00") & ")),"""",R[-2]C+RC[" & iColOffset & "]*R[-7]C)"
        rngFirstLabel.Offset(22, iFieldNum + 1).FormulaR1C1 = "=IF(ISERROR(STDEV(pt" & iptName & "Field" & Format(iFieldNum, "00") & ")),"""",R[-3]C+RC[" & iColOffset & "]*R[-8]C)"
        
        rngFirstLabel.Offset(24, iFieldNum + 1).FormulaArray = _
        "=AVERAGE(IF(pt" & iptName & "Field" & Format(iFieldNum, "00") & "<(R[-5]C-0.5*R[-10]C),pt" & iptName & "Field" & Format(iFieldNum, "00") & ",""""))/AVERAGE(IF(pt" & iptName & "Field" & Format(iFieldNum, "00") & ">(R[-5]C+0.5*R[-10]C),pt" & iptName & "Field" & Format(iFieldNum, "00") & ",""""))"
        
        rng.FormulaR1C1 = "=IF(ISERROR(PERCENTILE(pt" & iptName & "Field" & Format(iFieldNum, "00") & ",RC[" & iColOffset & "])),"""",PERCENTILE(pt" & iptName & "Field" & Format(iFieldNum, "00") & ",RC[" & iColOffset & "]))"
    Next iFieldNum

    Set rng = Range(rngFirstLabel.Offset(0, 2), rngFirstLabel.Offset(24, numFields + 1))
    rng.NumberFormat = "0.00"
    
    Set rngFirstLabel = Nothing
    Set rng = Nothing
End Sub

Sub DataSummaryInfo()

Dim strMsg As String
Dim strTitle As String

strMsg = """Summarize Data""" & vbCrLf
strMsg = strMsg & "provides statistical information about selected data, using the raw data without aggregation." & vbCrLf & vbCrLf

strMsg = strMsg & """Summarize Data from PivotTable""" & vbCrLf
strMsg = strMsg & "provides information about the data in a PivotTable." & vbCrLf
strMsg = strMsg & "Note that ""Summarize Data from PivotTable"" uses only the data shown in the PivotTable, based on the type of" & vbCrLf
strMsg = strMsg & "aggregation selected for the data, and hence will typically show different values than a summary based on the" & vbCrLf
strMsg = strMsg & "full data set." & vbCrLf & vbCrLf


strMsg = strMsg & "The statistical information includes the following:" & vbCrLf & vbCrLf

strMsg = strMsg & "Maximum" & vbCrLf
strMsg = strMsg & "Percentile 97.7" & vbCrLf
strMsg = strMsg & "95th Percentile 95" & vbCrLf
strMsg = strMsg & "90th Percentile" & vbCrLf
strMsg = strMsg & "Percentile 84.1" & vbCrLf
strMsg = strMsg & "75th Percentile" & vbCrLf
strMsg = strMsg & "Median (50th Percentile)" & vbCrLf
strMsg = strMsg & "25th Percentile" & vbCrLf
strMsg = strMsg & "Percentile 15.9" & vbCrLf
strMsg = strMsg & "10th Percentile" & vbCrLf
strMsg = strMsg & "5th Percentile" & vbCrLf
strMsg = strMsg & "Percentile 2.3" & vbCrLf
strMsg = strMsg & "Minimum" & vbCrLf & vbCrLf

strMsg = strMsg & "Std Deviation" & vbCrLf & vbCrLf

strMsg = strMsg & "+3 standard deviations" & vbCrLf
strMsg = strMsg & "+2 standard deviations" & vbCrLf
strMsg = strMsg & "+1 standard deviations" & vbCrLf
strMsg = strMsg & "Average" & vbCrLf
strMsg = strMsg & "-1 standard deviations" & vbCrLf
strMsg = strMsg & "-2 standard deviations" & vbCrLf
strMsg = strMsg & "-3 standard deviations" & vbCrLf & vbCrLf

strMsg = strMsg & "No checks are made as to whether the data fits a normal distribution," & vbCrLf
strMsg = strMsg & "so both percentiles and standard deviations are provided."

strTitle = "Information on Data Summaries"
MsgBox strMsg, , strTitle

End Sub
