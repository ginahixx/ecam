Attribute VB_Name = "modResample3PointsListCalcs"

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


Sub IntervalOrCOV2()
' AKA Sub CountUniqueTimestamps
' This sub is not used yet:
'   This sub is intended to be used for evaluating Interval or COV.
'   However, even with interval data, differences between timestamps may not be exactly equal.
'   Hence, a count of the unique differences between timestamps may be a higher number than what is actually "unique,"
'   because of tiny variations in the time between timestamps.
'   For now (2014-05-11), the check for Interval or COV will continue to use Standard Deviations for the approach.
'   The issue with Standard Deviation is that gaps in data will cause a large Standard Deviation.
    Dim rngPointsList As Range
    Dim strValues As String
    Dim strValues2 As String
    Dim dblStdDevPct As Double
    Dim cel As Range
    Dim celFound As Range
    Dim iCountAll As Long
    Dim iCountUnique As Long
    Dim rngTimeStamps2 As Range
    Dim dblFractionUnique As Double
    Dim dblThreshold As Double
    
    'Threshold for normalized standard deviation to determine whether timestamps are interval or COV:
    'If, for Timestamp intervals, (iCountUnique / iCountAll) < dblThreshold then Interval, Else COV
    dblThreshold = 0.05
    
    With WSdata
        Set rngPointsList = Worksheets("wsPtsList").Range(Worksheets("wsPtsList").Range("D6"), Worksheets("wsPtsList").Range("D1000").End(xlUp))
            For Each cel In rngPointsList
                Set celFound = rngDataHeaders.Find(cel.Value, LookIn:=xlValues, LookAt:=xlWhole)
                If Not celFound Is Nothing Then
                    Set rngTimeStamps2 = Range(celFound, celFound.End(xlDown))
                    rngTimeStamps2.Copy Worksheets("wsPtsList").Range("J4")
                    Worksheets("wsPtsList").Range(Worksheets("wsPtsList").Range("K5"), Worksheets("wsPtsList").Range("J4").End(xlDown).Offset(0, 1)).FormulaR1C1 = "=RC[-1]-R[-1]C[-1]"
                    Worksheets("wsPtsList").Range("K5").Value = "TimeDiff"
                    Set rngTimeStamps2 = Worksheets("wsPtsList").Range(Worksheets("wsPtsList").Range("K5"), Worksheets("wsPtsList").Range("K5").End(xlDown))
                    rngTimeStamps2.NumberFormat = "0.00000"
                    iCountAll = Application.WorksheetFunction.Count(rngTimeStamps2)
                    rngTimeStamps2.AdvancedFilter Action:=xlFilterCopy, CopyToRange:=Worksheets("wsPtsList").Range("L5"), Unique:=True
                    Set rngTimeStamps2 = Worksheets("wsPtsList").Range(Worksheets("wsPtsList").Range("L5"), Worksheets("wsPtsList").Range("L5").End(xlDown))
                    iCountUnique = Application.WorksheetFunction.Count(rngTimeStamps2)
                    dblFractionUnique = iCountUnique / iCountAll
                    Worksheets("wsPtsList").Range("L2").Value = dblFractionUnique
                    If dblFractionUnique < dblThreshold Then
                        cel.Offset(0, 1).Value = "Interval"
                    Else
                        cel.Offset(0, 1).Value = "COV"
                    End If
                    Worksheets("wsPtsList").Range(Worksheets("wsPtsList").Range("J4"), Worksheets("wsPtsList").Range("J4").End(xlDown).Offset(0, 2)).Clear
                End If
            Next cel
    End With
    Set rngPointsList = Nothing
    Set rngTimeStamps2 = Nothing
End Sub

Sub CountUnique()
    Dim rngPointsList As Range
    Dim strValues As String
    Dim strValues2 As String
    Dim dblStdDevPct As Double
    Dim cel As Range
    Dim celFound As Range
    Dim iValuesToEval As Long
    
    With WSdata
        Set rngPointsList = Worksheets("wsPtsList").Range(Worksheets("wsPtsList").Range("G6"), Worksheets("wsPtsList").Range("G1000").End(xlUp))
            For Each cel In rngPointsList
                Set celFound = rngDataHeaders.Find(cel.Value, LookIn:=xlValues, LookAt:=xlWhole)
                If Not celFound Is Nothing Then
                    iValuesToEval = celFound.End(xlDown).Row - celFound.Row
                    If iValuesToEval > 10 Then iValuesToEval = 10
                    strValues = "'" & celFound.Parent.Name & "'!" & .Range(celFound.Offset(1, 0), celFound.Offset(iValuesToEval, 0)).Address(ReferenceStyle:=xlR1C1)
                    cel.Offset(0, 2).Formula = "=SUMPRODUCT((" & strValues & "<>"""")/COUNTIF(" & strValues & "," & strValues & "&""""))"
                    If IsError(cel.Offset(0, 2).Value) Then
                        cel.Offset(0, 1).Value = "Analog"
                    ElseIf cel.Offset(0, 2).Value >= 3 Then
                        cel.Offset(0, 1).Value = "Analog"
                    Else
                        cel.Offset(0, 1).Value = "Digital"
                    End If
                End If
            Next cel
            rngPointsList.Offset(0, 2).Clear
    End With
    Set rngPointsList = Nothing
End Sub

Sub IntervalOrCOV()
    Dim rngPointsList As Range
    Dim strTimestamps As String
    Dim strTimestamps2 As String
    Dim dblStdDevPct As Double
    Dim cel As Range
    Dim celFound As Range
    Dim iTimeStampsToEval As Long
    Dim dblThreshold As Double
    
    '   The issue with using Standard Deviation to determine Interval or COV is that gaps in data will cause a large Standard Deviation.
    
    'Threshold for normalized standard deviation to determine whether timestamps are interval or COV:
    'If StDev < dblThreshold then Interval, Else COV
    dblThreshold = 0.04
    
    With WSdata
'    Set rngPointsList = Worksheets("wsPtsList").Range(Worksheets("wsPtsList").Range("G6"), Worksheets("wsPtsList").Range("G6").End(xlDown))
    Set rngPointsList = Worksheets("wsPtsList").Range(Worksheets("wsPtsList").Range("D6"), Worksheets("wsPtsList").Range("D1000").End(xlUp))
        For Each cel In rngPointsList
            Set celFound = rngDataHeaders.Find(cel.Value, LookIn:=xlValues, LookAt:=xlWhole)
            If Not celFound Is Nothing Then
                iTimeStampsToEval = celFound.End(xlDown).Row - celFound.Row
                If iTimeStampsToEval > 10 Then iTimeStampsToEval = 10
'                strTimestamps = celFound.Parent.Name & "!" & .Range(celFound.Offset(1, 0), celFound.Offset(iTimeStampsToEval - 1, 0)).Address(ReferenceStyle:=xlR1C1)
'                strTimestamps2 = celFound.Parent.Name & "!" & .Range(celFound.Offset(2, 0), celFound.Offset(iTimeStampsToEval, 0)).Address(ReferenceStyle:=xlR1C1)
                
                strTimestamps = "'" & celFound.Parent.Name & "'!" & .Range(celFound.Offset(1, 0), celFound.Offset(iTimeStampsToEval - 1, 0)).Address(ReferenceStyle:=xlR1C1)
                strTimestamps2 = "'" & celFound.Parent.Name & "'!" & .Range(celFound.Offset(2, 0), celFound.Offset(iTimeStampsToEval, 0)).Address(ReferenceStyle:=xlR1C1)
                
                cel.Offset(0, 2).FormulaArray = _
                    "=StDev(" & strTimestamps2 & "-" & strTimestamps & ") / Average(" & strTimestamps2 & "-" & strTimestamps & ")"
                
                If IsError(cel.Offset(0, 2).Value) Then
                    cel.Offset(0, 1).Value = "Interval"
                Else
                    If cel.Offset(0, 2) < dblThreshold Then
                        cel.Offset(0, 1).Value = "Interval"
                    Else
                        cel.Offset(0, 1).Value = "COV"
                    End If
                End If
            End If
        Next cel
        rngPointsList.Offset(0, 2).Clear
    End With
    Set rngPointsList = Nothing
End Sub

Sub ResampleMethod()
    Dim rngPointsList As Range
    Dim cel As Range
    
    With Worksheets("wsPtsList")
        Set rngPointsList = .Range(.Range("G6"), .Range("G1000").End(xlUp))
            For Each cel In rngPointsList
                If cel.Offset(0, 1).Value = "Analog" Then
                    cel.Offset(0, 2).Value = gcResampleInterp
                Else
                    cel.Offset(0, 2).Value = gcResampleNearest
                End If
            Next cel
    End With
    Set rngPointsList = Nothing
End Sub


