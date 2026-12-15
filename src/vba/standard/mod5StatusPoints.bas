Attribute VB_Name = "mod5StatusPoints"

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


Sub StatusPoints()
' This sub creates a list of Status Points
    Dim rngPoint As Range
    Dim rngPoints As Range
    Dim WS As Worksheet
    Dim celFound As Range
    Dim strCelValue As String

    iRowsVer = 65528
    If Val(Application.Version) >= 12 Then
        If InCompatibilityMode = False Then iRowsVer = gclngXLMaxRows   '999990
    End If
    
    Set WS = ActiveWorkbook.Worksheets("PointsList")
    With WS
        .Range(.Range("D5"), .Range("D" & iRowsVer).End(xlUp)).ClearContents
        Set rngPoints = .Range(.Range("B1").End(xlDown), .Range("B65000").End(xlUp))
'        Set rngPoints = .Range(.Range("B1"), .Range("B1").End(xlDown))
        .Range("D5").Value = "Status Points"
        .Range("D5").Font.Bold = True
    End With

    For Each rngPoint In rngPoints
        'Check for status points
        If Right(rngPoint.Value, 7) = "_Status" Then
            'add to list of Status points
            WS.Range("D" & iRowsVer).End(xlUp).Offset(1, 0).Value = rngPoint.Value
        End If
    Next rngPoint

    For Each rngPoint In rngPoints
        'Check for kW points
        If Right(rngPoint.Value, 3) = "_kW" And Left(rngPoint.Value, 7) <> "ElecMtr" Then
            'Make sure point wasn't already put in the Status points list
            strCelValue = Left(rngPoint.Value, Len(rngPoint.Value) - 3) & "_Status"
            Set celFound = rngPoints.Offset(0, 2).Find(strCelValue)
            If celFound Is Nothing Then
                'Add component_kW to list of "Status" points
                WS.Range("D" & iRowsVer).End(xlUp).Offset(1, 0).Value = rngPoint.Value
            End If
        End If
    Next rngPoint

    For Each rngPoint In rngPoints
        'Check for Amps points
        If Right(rngPoint.Value, 5) = "_Amps" Then
            'Make sure point wasn't already put in the Status points list
            strCelValue = Left(rngPoint.Value, Len(rngPoint.Value) - 5) & "_Status"
            Set celFound = rngPoints.Offset(0, 2).Find(strCelValue)
            If celFound Is Nothing Then
                strCelValue = Left(rngPoint.Value, Len(rngPoint.Value) - 5) & "_kW"
                Set celFound = rngPoints.Offset(0, 2).Find(strCelValue)
                If celFound Is Nothing Then
                    'Add component_Amps to list of "Status" points
                    WS.Range("D" & iRowsVer).End(xlUp).Offset(1, 0).Value = rngPoint.Value
                End If
            End If
        End If
    Next rngPoint

    Set rngPoint = Nothing
    Set rngPoints = Nothing
    Set WS = Nothing
    Set celFound = Nothing

End Sub

Sub AddStatusPoints()
' This sub adds the Status Points (from the list created by Sub StatusPoints)
' to the Data List, if they are not already there.
    Dim WS As Worksheet
    Dim cel As Range
    Dim rngHeaders As Range
    Dim rngStatus As Range
    Dim rngStatusHeader As Range
    Dim rngMeasureHeader As Range
    Dim rngMeasure As Range
    Dim strHeader As String
    Dim dblMaxValue As Double
    Dim dblOnvalue As Double
    Dim dblPctForOn As Double
    Dim iColOffset As Integer
    Dim iLenEndPtName As Integer

    Application.ScreenUpdating = False

    dblPctForOn = 0.03

    iRowsVer = 65528
    If Val(Application.Version) >= 12 Then
        If InCompatibilityMode = False Then iRowsVer = gclngXLMaxRows   '999990
    End If
    
    Set WS = ActiveWorkbook.Worksheets("Data")
    Set rngHeaders = WS.Range(WS.Range("C6"), WS.Range("C6").End(xlToRight))

    Set WS = ActiveWorkbook.Worksheets("PointsList")
    Set rngStatus = WS.Range(WS.Range("D6"), WS.Range("D" & iRowsVer).End(xlUp))

    For Each cel In rngStatus
        If Right(cel.Value, 7) <> "_Status" Then
            Set rngMeasureHeader = rngHeaders.Find(cel.Value, LookIn:=xlValues)
            If Not rngMeasureHeader Is Nothing Then
                Set rngMeasure = Range(rngMeasureHeader.Offset(1, 0), rngMeasureHeader.End(xlDown))
                dblMaxValue = Application.WorksheetFunction.Max(rngMeasure)
                dblOnvalue = dblMaxValue * dblPctForOn

                If Right(cel.Value, 3) = "_kW" Then iLenEndPtName = 3
                If Right(cel.Value, 5) = "_Amps" Then iLenEndPtName = 5
                strHeader = Left(cel.Value, Len(cel.Value) - iLenEndPtName) & "_Status"
                Set rngStatusHeader = Worksheets("Data").Range("C6").End(xlToRight).Offset(0, 1)
                iColOffset = rngStatusHeader.Column - rngMeasureHeader.Column
                rngStatusHeader.Value = strHeader
                rngStatusHeader.Font.Bold = True
                Set rngStatus = rngMeasure.Offset(0, iColOffset)
'                Changed on 2011-10-20 to make Status a numeric value for plotting on Retuning charts
'                rngStatus.FormulaR1C1 = "=if(RC[" & -iColOffset & "]>" & dblOnvalue & ",""On"",""Off"")"
                rngStatus.FormulaR1C1 = "=if(RC[" & -iColOffset & "]>" & dblOnvalue & ",1,0)"
                rngStatus.Formula = rngStatus.Value
            End If
        End If
    Next cel

    Application.ScreenUpdating = True

    Set WS = Nothing
    Set cel = Nothing
    Set rngHeaders = Nothing
    Set rngStatus = Nothing
    Set rngStatusHeader = Nothing
    Set rngMeasureHeader = Nothing
    Set rngMeasure = Nothing
    Set rngStatusHeader = Nothing

End Sub
