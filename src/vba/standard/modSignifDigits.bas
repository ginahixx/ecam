Attribute VB_Name = "modSignifDigits"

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

Option Explicit

Sub TestSigDigits()
   Call SignifDigitsAllPivDataFlds(1, 2)
End Sub

Sub SignifDigitsAllPivDataFlds(iPivTable As Integer, iSig As Integer)
   Dim iPivFld As Integer
   Dim strFormat As String
   
   With ActiveSheet.PivotTables(iPivTable)
      For iPivFld = 1 To .DataFields.Count
         strFormat = SignifDigitsPivotDataField(iPivTable, iPivFld, iSig)
         .DataFields(iPivFld).NumberFormat = strFormat
      Next iPivFld
   End With
End Sub

Function SignifDigitsPivotDataField(iPivTable As Integer, iPivFld As Integer, iSig As Integer) As String
   '   Dim iSig As Integer   'Significant Digits
   Dim dblAvg As Double
   Dim dblLog As Double
   Dim strLog As Double
   Dim strFormat As String
   Dim iRound As Integer
   
   dblAvg = Application.WorksheetFunction.Average(ActiveSheet.PivotTables(iPivTable).DataFields(iPivFld).DataRange)
   iRound = iSig - 2 - Int(Application.WorksheetFunction.Log10(Abs(dblAvg)))
   If iRound < 0 Then iRound = 0
   dblLog = Round(dblAvg, iRound)
   strLog = Trim(dblLog)
   If InStr(strLog, ".") = 0 Then
      strFormat = "#,##0"
      If InStr(ActiveSheet.PivotTables(iPivTable).DataFields(iPivFld).Name, "year") = 0 Then strFormat = "0"
   Else
      strFormat = "#,##0." & Application.WorksheetFunction.Rept("0", Len(Trim(strLog)) - InStr(Trim(strLog), "."))
   End If
   SignifDigitsPivotDataField = strFormat
   '   Debug.Print dblAvg, strFormat
End Function 'SignifDigitsPivotDataFields

Sub SignifDigitsChartScales()
         Dim dblScaleMajor As Double
         Dim iSig As Integer
         Dim strFormat As String
         Dim dbl As Double
         Dim dblLog As Double
         Dim strLog As String
         Dim iRound As Integer
         Dim strNFleft As String 'NF=NumberFormat

         Dim AxisI As Axis

         iSig = 2 'Significant Digits

         With ActiveChart
            For Each AxisI In .Axes
               On Error GoTo 100  'this handles cases where the axis is text and other situations when the Axis.MajorUnit can't be determined
               dblScaleMajor = AxisI.MajorUnit
               dbl = dblScaleMajor
         
               iRound = iSig - 2 - Int(Application.WorksheetFunction.Log10(Abs(dbl)))
               If iRound < 0 Then iRound = 0
               dblLog = Round(dbl, iRound)
               strLog = Trim(dblLog)
               strNFleft = Left(AxisI.TickLabels.NumberFormat, 1)
               If strNFleft <> "[" And strNFleft <> "m" And strNFleft <> "d" And strNFleft <> "y" And strNFleft <> "h" And strNFleft <> "m" Then
                  If InStr(strLog, ".") = 0 Then
                     strFormat = "#,##0"
                  Else
                     strFormat = "#,##0." & Application.WorksheetFunction.Rept("0", Len(Trim(strLog)) - InStr(Trim(strLog), "."))
                  End If
                  AxisI.TickLabels.NumberFormat = strFormat
               End If
100:
            Next AxisI
         End With
         Set AxisI = Nothing
End Sub 'SignifDigitsChartScales

Public Function SigFigFormat(dValue As Double) As String
'does not seem to work well for small numbers (numbers less than 10)
On Error GoTo ErrorHandler
    Const csProc As String = "SigFigFormat"
    Dim iRound As Integer
    Dim dLog As Double
    Dim sLog As String
    Dim sFormat As String
    
    sFormat = "#,##0"
    If dValue = 0 Then
        iRound = 0
    Else
        iRound = Int(Application.WorksheetFunction.Log10(Abs(dValue)))
    End If
    If iRound < 0 Then iRound = 1
    dLog = Round(dValue, iRound)
    sLog = Trim(dLog)
    If Not InStr(sLog, ".") = 0 Then
'       sFormat = "#,##0"
'    Else
       sFormat = "#,##0." & Application.WorksheetFunction.Rept("0", Len(Trim(sLog)) - InStr(Trim(sLog), "."))
    End If

    SigFigFormat = sFormat
    
ProcExit:
    On Error Resume Next
    Exit Function

ErrorHandler:
    Debug.Print "Error in " & csProc & ". " & err.Number & ":" & err.Description
    'Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
    SigFigFormat = sFormat
    Resume ProcExit
    Resume
    
End Function

