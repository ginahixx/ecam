Attribute VB_Name = "mod4NormalizeFields"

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


Sub ReplaceNames()
    Dim cel As Range
    Dim cel2 As Range
    Dim C As Range
    Dim rngHeaders As Range

    Application.ScreenUpdating = False

    Set rngHeaders = Evaluate(ActiveWorkbook.Names("rngOrigHeaders").RefersTo)
    For Each cel In Range("PointsList")
        Set cel2 = cel.Offset(0, 1)
        'Check to see if point has been mapped
        If cel2 <> "" Then
            'Point has been mapped
            Set C = rngHeaders.Find(cel.Value, LookIn:=xlValues, lookat:=xlWhole)
            If Not C Is Nothing Then
                'Point name was found in original list of headers, so move the original name up 2 rows,
                'and put mapped name in headers
                C.Offset(-2, 0) = C
                C.Value = cel2.Value
            Else
                Set C = rngHeaders.Offset(-2, 0).Find(cel.Value, LookIn:=xlValues)
                If Not C Is Nothing Then
                    'Point name was found in list of headers that were moved up 2 rows,
                    'so point was previously mapped and has now been re-mapped.
                    'Therefore, don't need to move original point name, but do need to
                    'put mapped name in headers
                    C.Offset(2, 0).Value = cel2.Value
                End If
            End If
        End If
    Next cel

    Set cel = Nothing
    Set cel2 = Nothing
    Set C = Nothing
    Set rngHeaders = Nothing

End Sub

Sub TestIt2()
    Call CalcTons("d1", "d2", "d3", "ChW_TempIn", "ChW_TempOut", "Pmp_ChW_Sec_gpm")
    'Call CalcTons("Chlr_ChW_TempIn", "Chlr_ChW_TempOut", "Pmp_ChW_Evap_gpm", "ChW_TempIn", "ChW_TempOut", "Pmp_ChW_Sec_gpm")

End Sub

Function CanCalcTons(ptGPMevap, ptT1evap, ptT2evap, ptGPMsec, ptT1sec, ptT2sec) As Boolean
'Returns TRUE if necessary Points exist in the PointsList

' *** As of 2010-04-25 This sub is no longer used. ***

    On Error Resume Next
    iPT = PointExists(ptGPMevap) _
          + PointExists(ptT1evap) _
          + PointExists(ptT2evap)
    If err = 0 Then
        PointTonsExists = True
    Else
        iPT = PointExists(ptT2evap) _
              + PointExists(ptT1sec) _
              + PointExists(ptT2sec)
        If err = 0 Then PointTonsExists = True Else PointTonsExists = False
    End If
End Function

Sub CalcTons(strChlr_ChW_TempIn As String, strChlr_ChW_TempOut As String, strPmp_ChW_Evap_gpm As String, strChW_TempIn As String, strChW_TempOut As String, strPmp_ChW_Sec_gpm As String)
    Dim C As Range
    Dim rngLastPtHeader As Range
    Dim rngTons As Range
    Dim rngHeaders As Range
    Dim iColgpm As Integer
    Dim iColTempIn As Integer
    Dim iColTempOut As Integer
    Dim iColTons As Integer
    Dim strFormula As String

    Dim cel As Range
    Dim nPmp_ChW_Evap_gpm As String  'these variables are the chiller number, pump number, etc.
    Dim nChlr_ChW_TempIn As String
    Dim nChlr_ChW_TempOut As String
    Dim nPmp_ChW_Sec_gpm As String
    Dim nChW_TempIn As String
    Dim nChW_TempOut As String
    Dim strFind As String

    Application.ScreenUpdating = False

    iRowsVer = 65528
    If Val(Application.Version) >= 12 Then
        If InCompatibilityMode = False Then iRowsVer = gclngXLMaxRows   '999990
    End If
    
    strFormula = ""
    Set rngHeaders = Evaluate(ActiveWorkbook.Names("rngOrigHeaders").RefersTo)

    'Find Primary (chiller) CHW Pumps
    For Each cel In rngHeaders
        Set rngLastPtHeader = Worksheets("Data").Range("C6").End(xlToRight)
        Set rngTons = Range(rngLastPtHeader.Offset(1, 0), rngLastPtHeader.Offset(iRowsVer - 6, 0).End(xlUp)).Offset(0, 1)
        iColTons = rngLastPtHeader.Column + 1
        If Left(cel.Value, 11) = Left(strPmp_ChW_Evap_gpm, 11) And Right(cel.Value, 3) = Right(strPmp_ChW_Evap_gpm, 3) Then
            nPmp_ChW_Evap_gpm = Mid(cel.Value, 13, Len(cel.Value) - 12 - 4)
            iColgpm = cel.Column
            'Find Chiller CHW Temperatures
            strFind = "Chlr_ChW" & nPmp_ChW_Evap_gpm & "_TempIn"
            Set C = rngHeaders.Find(strFind, LookIn:=xlValues)
            If Not C Is Nothing Then
                iColTempIn = C.Column
                strFind = "Chlr_ChW" & nPmp_ChW_Evap_gpm & "_TempOut"
                Set C = rngHeaders.Find(strFind, LookIn:=xlValues)
                If Not C Is Nothing Then
                    iColTempOut = C.Column
                    rngLastPtHeader.Offset(0, 1).Value = "Chlr" & nPmp_ChW_Evap_gpm & "_Tons"
                    rngLastPtHeader.Offset(0, 1).Font.Bold = True

                    strFormula = "=500/12000 * RC[" & iColgpm - iColTons & "] * "
                    strFormula = strFormula & "(RC[" & iColTempIn - iColTons & "]-"
                    strFormula = strFormula & "RC[" & iColTempOut - iColTons & "])"
                    rngTons.FormulaR1C1 = strFormula
                    rngTons.Formula = rngTons.Value
                End If
            End If
        End If
    Next cel

    'Find Secondary or Loop CHW Pumps
    For Each cel In rngHeaders
        Set rngLastPtHeader = Worksheets("Data").Range("C6").End(xlToRight)
        Set rngTons = Range(rngLastPtHeader.Offset(1, 0), rngLastPtHeader.Offset(iRowsVer - 6, 0).End(xlUp)).Offset(0, 1)
        iColTons = rngLastPtHeader.Column + 1
        If Left(cel.Value, 11) = Left(strPmp_ChW_Sec_gpm, 11) And Right(cel.Value, 3) = Right(strPmp_ChW_Sec_gpm, 3) Then
            nPmp_ChW_Sec_gpm = Mid(cel.Value, 12, Len(cel.Value) - 11 - 4)
            iColgpm = cel.Column
            'Find Chiller CHW Temperatures
            strFind = "ChW" & nPmp_ChW_Sec_gpm & "_TempIn"
            Set C = rngHeaders.Find(strFind, LookIn:=xlValues)
            If Not C Is Nothing Then
                iColTempIn = C.Column
                strFind = "ChW" & nPmp_ChW_Sec_gpm & "_TempOut"
                Set C = rngHeaders.Find(strFind, LookIn:=xlValues)
                If Not C Is Nothing Then
                    iColTempOut = C.Column
                    rngLastPtHeader.Offset(0, 1).Value = "ChW" & nPmp_ChW_Sec_gpm & "_Tons"
                    rngLastPtHeader.Offset(0, 1).Font.Bold = True

                    strFormula = "=500/12000 * RC[" & iColgpm - iColTons & "] * "
                    strFormula = strFormula & "(RC[" & iColTempIn - iColTons & "]-"
                    strFormula = strFormula & "RC[" & iColTempOut - iColTons & "])"
                    rngTons.FormulaR1C1 = strFormula
                    rngTons.Formula = rngTons.Value
                End If
            End If
        End If
    Next cel

End Sub   'CalcTons

Sub Normalize()

   'Called by CalculatedPoints
   
    Dim cel As Range
    Dim celTons As Range
    Dim rngMeasures As Range
    Dim rngCdata As Range
    Dim rngHeaders As Range
    Dim rngCnormdata As Range
    Dim WS As Worksheet
    Dim iLooper As Integer
    Dim iCells As Integer

    Dim celHeader As Range
    Dim celHeaderNorm As Range
    Dim iLastUnderscore As Integer
    Dim iMeasureLtrs As Integer
    Dim iEquipIDlen As Integer
    Dim strEquipName As String
    Dim strEquipID As String
    Dim strHeaderTons As String
    Dim strHeaderCFM As String
    Dim icelOffset As Integer
    Dim iRowsVer As Long
    Dim iRowsData As Long

    iRowsVer = 65528
    If Val(Application.Version) >= 12 Then iRowsVer = gclngXLMaxRows   '999990

    Application.ScreenUpdating = False

    Set WS = Worksheets("Data")
    With WS
        iRowsData = Range(Range("C7"), Range("C7").Offset(iRowsVer - 7, 0).End(xlUp)).Rows.Count

        Set rngHeaders = WS.Range(WS.Range("U6"), WS.Range("T6").End(xlToRight))
        ' Use a Counter rather than a For Each so that columns can be deleted starting at the end (far right).
        iCells = rngHeaders.Cells.Count
        For iLooper = 1 To iCells
            If Right(WS.Range("U6").Offset(0, iCells - iLooper).Value, 6) = "_perSF" Then
                WS.Range("U6").Offset(0, iCells - iLooper).EntireColumn.Delete
            End If
            If Right(WS.Range("U6").Offset(0, iCells - iLooper).Value, 7) = "_perTon" Then
                WS.Range("U6").Offset(0, iCells - iLooper).EntireColumn.Delete
            End If
            If Right(WS.Range("U6").Offset(0, iCells - iLooper).Value, 7) = "_perGPM" Then
                WS.Range("U6").Offset(0, iCells - iLooper).EntireColumn.Delete
            End If
        Next iLooper
        Set rngHeaders = WS.Range(WS.Range("U6"), WS.Range("T6").End(xlToRight))
        iCells = rngHeaders.Cells.Count
    End With

    Set WS = ThisWorkbook.Worksheets("ComponentsNormalize")

    ' *** This needs to be changed to Tons for each chiller and Tons for each CHW loop. ***
    '    Set celTons = rngheaders.Find("ChW_Tons", LookIn:=xlValues)

    'This sub loops through the columns on Worksheet "ComponentsNormalize"
    'Each value of iLooper is another column and type of Normalization.
    'Additional points to be normalized can be added to the appropriate column and will automatically be normalized.
    'Additional columns can create additional types of normalizations, by increasing the max value of iLooper.
    For iLooper = 0 To 5
        Set rngMeasures = WS.Range(WS.Range("A2").Offset(0, iLooper), WS.Range("A100").Offset(0, iLooper).End(xlUp))

        'Look at each cel in the column in Worksheet "ComponentsNormalize" and find a corresponding cel in the Data headers.
        For Each cel In rngMeasures
            iLastUnderscore = InStrRev(cel.Value, "_", -1)
            iMeasureLtrs = Len(cel.Value) - iLastUnderscore + 1
            'strEquipName excludes the equipment ID integer, since it comes from the "ComponentsNormalize" list.
            strEquipName = Left(cel.Value, iLastUnderscore - 1)
            'Look for the corresponding cel in the Data Headers (rngHeaders)
            For Each celHeader In rngHeaders
                If celHeader.Value Like strEquipName & "*" & Right(cel.Value, iMeasureLtrs) Then
                    iEquipIDlen = Len(celHeader.Value) - Len(cel.Value)
                    strEquipID = Mid(celHeader.Value, InStrRev(cel.Value, "_", -1), iEquipIDlen)
                    Set celHeaderNorm = celHeader.Offset(0, -1).End(xlToRight).Offset(0, 1)
                    Set rngCdata = Range(celHeader.Offset(1, 0), celHeader.Offset(iRowsData, 0))
                    Set rngCnormdata = Range(celHeaderNorm.Offset(1, 0), celHeaderNorm.Offset(iRowsData, 0))
'                    Set rngCnormdata = rngCdata.Offset(0, 2 + rngCdata.Offset(0, -1).End(xlToRight).Column - rngCdata.Column)
                    
                    Select Case iLooper
                        Case 0
                            'Case 0 Measure is _kW and normalized Measure will be _Watts_perSF.
                            celHeaderNorm.Value = strEquipName & strEquipID & "Watts_perSF"
                            rngCdata.Copy destination:=rngCnormdata
                            Worksheets("Lists").Range("BldgArea1000").Copy
                            rngCnormdata.PasteSpecial Operation:=xlDivide, Paste:=xlPasteValues
                        Case 1
                            'Case 1 Measure is _cfm and normalized Measure will be _CFM_perSF.
                            celHeaderNorm.Value = strEquipName & strEquipID & "CFM_perSF"
                            rngCdata.Copy destination:=rngCnormdata
                            Worksheets("Lists").Range("BldgArea").Copy
                            rngCnormdata.PasteSpecial Operation:=xlDivide, Paste:=xlPasteValues
                        Case 2
                            'Case 2 Measure is _kW and normalized Measure will be _kW_perTon.
                            ' get name of Tons header for this equipment
                            strHeaderTons = strEquipName & strEquipID & "_Tons"
                            Set celTons = rngHeaders.Find(strHeaderTons, LookIn:=xlValues)
                            If Not celTons Is Nothing Then
                                celHeaderNorm.Value = celHeader.Value & "_perTon"
                                icelOffset = rngCnormdata.Column - celHeader.Column
                                icelNormOffset = rngCnormdata.Column - celTons.Column
                                rngCnormdata.FormulaR1C1 = "=RC[" & -icelOffset & "]/RC[" & -icelNormOffset & "]"
                            End If
                        Case 3
                            'Case 3 Measure is _gpm and normalized Measure will be _gpm_perTon.
                            ' get name of Tons header for this equipment
                            strHeaderTons = strEquipName & strEquipID & "_Tons"
                            Set celTons = rngHeaders.Find(strHeaderTons, LookIn:=xlValues)
                            If Not celTons Is Nothing Then
                                celHeaderNorm.Value = celHeader.Value & "_perTon"
                                icelOffset = rngCnormdata.Column - celHeader.Column
                                icelNormOffset = rngCnormdata.Column - celTons.Column
                                rngCnormdata.FormulaR1C1 = "=RC[" & -icelOffset & "]/RC[" & -icelNormOffset & "]"
                            End If
                        Case 4
                            'Case 4 Measure is _kW and normalized Measure will be _kW_perCFM.
                            ' get name of CFM header for this equipment
                            strHeaderCFM = strEquipName & strEquipID & "_CFM"
                            Set celCFM = rngHeaders.Find(strHeaderCFM, LookIn:=xlValues)
                            If Not celCFM Is Nothing Then
                                celHeaderNorm.Value = celHeader.Value & "_perCFM"
                                icelOffset = rngCnormdata.Column - celHeader.Column
                                icelNormOffset = rngCnormdata.Column - celCFM.Column
                                rngCnormdata.FormulaR1C1 = "=RC[" & -icelOffset & "]/RC[" & -icelNormOffset & "]"
                            End If
                        Case 5
                            'Case 5 Measure is _kWh and normalized Measure will be _kWh_perSF.
                            celHeaderNorm.Value = strEquipName & strEquipID & "_kWh_perSF"
                            rngCdata.Copy destination:=rngCnormdata
                            Worksheets("Lists").Range("BldgArea").Copy
                            rngCnormdata.PasteSpecial Operation:=xlDivide, Paste:=xlPasteValues
                    End Select
                End If
            Next celHeader
        Next cel
    Next iLooper

    Set rngHeaders = Worksheets("Data").Range(Worksheets("Data").Range("C6"), Worksheets("Data").Range("C6").End(xlToRight))
    rngHeaders.Font.Bold = True

    Application.ScreenUpdating = True

    Set cel = Nothing
    Set celHeader = Nothing
    Set rngHeaders = Nothing
    Set rngCdata = Nothing
    Set rngCnormdata = Nothing
    Set WS = Nothing
End Sub  'Normalize
