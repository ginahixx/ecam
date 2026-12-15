Attribute VB_Name = "modResample2SelectData"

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

Sub ResampleStart()
'gh October 2015 added error handling and suspend
On Error GoTo ErrorHandler
    Const csProc As String = "ResampleStart"
    Dim strMsg As String
    UserFormResampling1InputHdrs.Show
        
    'Debug.Print "in resamplestart after hdrs cancel = " & gbCancel
    If gbCancel Then
        gbCancel = False
        GoTo ProcExit
    End If
    
    If UniqueValues(rngData.Rows(1)) Then
        UserFormResampling2.Show
    Else
        strMsg = ""
        strMsg = "The name (header) for each timestamp and channel field must be unique."
        strMsg = strMsg & vbCrLf & "Please rename the timestamp and channel headers so each header has a unique name."
        MsgBox strMsg, , "Channel Names Repeated"
        'Call ShowError("The time names and channels must have unique values. Please rename any duplicates and try again.", vbOKOnly, "", 0)
        gbCancel = False
    End If
    
ProcExit:
    On Error Resume Next
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    If err.Number = 9 Then
        MsgBox "There was a problem with the data you selected. Please try again and make sure you have at least one datetime field selected.", vbOKOnly + vbCritical, "Problem with Selected Data"
    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
    End If    'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
    Resume ProcExit
    Resume
End Sub

Sub TestCheckDateFormat()
    Dim rngTimeStamps As Range
    Set rngTimeStamps = Range("D8")
    Call Check1ColumnDateFormat(rngTimeStamps)
End Sub

Sub Check1ColumnDateFormat(rngTimeStamps As Range)
    On Error GoTo ErrorHandler
    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False
    
    If Not IsDate(rngTimeStamps.Cells(1, 1)) Then
        rngTimeStamps.EntireColumn.Insert Shift:=xlToRight
        rngTimeStamps.Offset(0, -1).Value = rngTimeStamps.Value
        rngTimeStamps.Offset(0, -1).NumberFormat = "[$-409]m/d/yy h:mm AM/PM;@"
    
        If Not IsDate(rngTimeStamps.Cells(1, 1).Offset(0, -1)) Then
            strDateConvert = "=IF(ISERROR(FIND("","",RC[+1])),"
            strDateConvert = strDateConvert & "RC[+1],"
            strDateConvert = strDateConvert & "IF(ISERROR(FIND("","",RIGHT(RC[+1],LEN(RC[+1])-FIND("","",RC[+1])-1))),"
            strDateConvert = strDateConvert & "IF(ISNUMBER(1*MID(RC[+1],FIND("","",RC[+1])-2,2)),"
            strDateConvert = strDateConvert & "RC[+1],"
            strDateConvert = strDateConvert & "RIGHT(RC[+1],LEN(RC[+1])-FIND("","",RC[+1])-1)),"
            strDateConvert = strDateConvert & "RIGHT(RC[+1],LEN(RC[+1])-FIND("","",RC[+1])-1)))"
            rngTimeStamps.Offset(0, -1).FormulaR1C1 = strDateConvert
            rngTimeStamps.Offset(0, -1).NumberFormat = "[$-409]m/d/yy h:mm AM/PM;@"
    
            If Not IsDate(rngTimeStamps.Cells(1, 1).Offset(0, -1)) Then
                strDateConvert = "=1*SUBSTITUTE(RC[+1],""T"","" "")"
                
                rngTimeStamps.Offset(0, -1).FormulaR1C1 = strDateConvert
                rngTimeStamps.Offset(0, -1).NumberFormat = "[$-409]m/d/yy h:mm AM/PM;@"
                If Not IsDate(rngTimeStamps.Cells(1, 1).Offset(0, -1)) Then
                    MsgBox "The dates do not appear to be a valid date format, and were not successfully converted.  Please convert the dates to a valid Excel date format."
                Else
                    rngTimeStamps.Formula = rngTimeStamps.Offset(0, -1).Value
                    rngTimeStamps.NumberFormat = "[$-409]m/d/yy h:mm AM/PM;@"
                    rngTimeStamps.Offset(0, -1).EntireColumn.Delete
                End If
            Else
                rngTimeStamps.Formula = rngTimeStamps.Offset(0, -1).Value
                rngTimeStamps.NumberFormat = "[$-409]m/d/yy h:mm AM/PM;@"
                rngTimeStamps.Offset(0, -1).EntireColumn.Delete
            End If
        Else
            rngTimeStamps.Formula = rngTimeStamps.Offset(0, -1).Value
            rngTimeStamps.NumberFormat = "[$-409]m/d/yy h:mm AM/PM;@"
            rngTimeStamps.Offset(0, -1).EntireColumn.Delete
        End If
    End If
ErrorHandler:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
End Sub

Public Function UniqueValues(rHeaderRange As Range) As Boolean
'this checks to see if the values in the passed range are all unique
'returns false if any duplicates are found.
On Error GoTo ErrorHandler
    Const csProc As String = "UniqueValues"
    Dim wksOrig As Worksheet
    Dim wksUnique As Worksheet
    Dim rOriginal As Range
    Dim iCountOrig As Integer
    Dim iCountUnique As Integer
    Dim sShtOrig As String
    Dim sShtUnique As String
    Dim bDisplayAlerts As Boolean
    
    sShtOrig = "UVUVUVUVUV1"
    sShtUnique = "UVUVUVUVUV2"
    bDisplayAlerts = Application.DisplayAlerts
    If SheetExists(sShtOrig) Then
        Application.DisplayAlerts = False
        Worksheets(sShtOrig).Delete
        Application.DisplayAlerts = bDisplayAlerts
    End If
    If SheetExists(sShtUnique) Then
        Application.DisplayAlerts = False
        Worksheets(sShtUnique).Delete
        Application.DisplayAlerts = bDisplayAlerts
    End If
    
    Set wksOrig = Worksheets.Add
    wksOrig.Name = sShtOrig
    Set wksUnique = Worksheets.Add
    wksUnique.Name = sShtUnique
    
    wksOrig.Range("A1").Value = "EcamHdr"
    rHeaderRange.Copy
    wksOrig.Range("A2").PasteSpecial Transpose:=True
    Set rOriginal = wksOrig.UsedRange
    iCountOrig = Application.WorksheetFunction.CountA(rOriginal) - 1
    rOriginal.AdvancedFilter Action:=xlFilterCopy, CopyToRange:=wksUnique.Range("A1"), Unique:=True
    iCountUnique = Application.WorksheetFunction.CountA(wksUnique.UsedRange) - 1
    
    Application.DisplayAlerts = False
    Worksheets(sShtOrig).Delete
    Worksheets(sShtUnique).Delete
    Application.DisplayAlerts = bDisplayAlerts
        
    UniqueValues = iCountOrig = iCountUnique

ProcExit:
    On Error Resume Next
    Set wksOrig = Nothing
    Set wksUnique = Nothing
    Set rOriginal = Nothing
    Exit Function

ErrorHandler:
    'add more robust error messaging later
'    If Err.Number = 9 Then
'        MsgBox "There was a problem with the data you selected. Please try again and make sure you have at least one datetime field selected.", vbOKOnly + vbCritical, "Problem with Selected Data"
'    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
'    End If    'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
    Resume ProcExit
    Resume

End Function

