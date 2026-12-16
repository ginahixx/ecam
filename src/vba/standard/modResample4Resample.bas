Attribute VB_Name = "modResample4Resample"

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
    Dim dblMaxFillInterval As Double

Public Function UniquenessCheck() As Boolean
    Dim iCountAll As Integer
    Dim iCountUnique As Integer
    Dim rng1 As Range
    Dim rngUnique As Range
    Dim bUnique As Boolean

    bUnique = True
    With Worksheets("wsPtsList")
        .Range("D5") = .Range("D4")
        Set rng1 = .Range(.Range("D5"), .Range("D1000").End(xlUp))
        iCountAll = Application.WorksheetFunction.CountA(rng1)  'rng1.Count  '
        rng1.AdvancedFilter Action:=xlFilterCopy, CopyToRange:=.Range("L5"), Unique:=True
        Set rngUnique = .Range(.Range("L5"), .Range("L1000").End(xlUp))
        iCountUnique = Application.WorksheetFunction.CountA(rngUnique)  'rngUnique.Count  '
        .Range("D5").Clear
        rngUnique.Clear
        If iCountAll <> iCountUnique Then bUnique = False
        'gh added to check for unique data points as well
        If bUnique Then
            .Range("g5") = .Range("g4")
            Set rng1 = .Range(.Range("g5"), .Range("g1000").End(xlUp))
            iCountAll = Application.WorksheetFunction.CountA(rng1)  'rng1.Count  '
            rng1.AdvancedFilter Action:=xlFilterCopy, CopyToRange:=.Range("L5"), Unique:=True
            Set rngUnique = .Range(.Range("L5"), .Range("L1000").End(xlUp))
            iCountUnique = Application.WorksheetFunction.CountA(rngUnique)  'rngUnique.Count  '
            .Range("g5").Clear
            rngUnique.Clear
            If iCountAll <> iCountUnique Then bUnique = False
        End If
    End With
    'If iCountAll <> iCountUnique Then boolUnique = False
    UniquenessCheck = bUnique
    
    Set rng1 = Nothing
    Set rngUnique = Nothing
End Function
Sub UpdateRanges()
'  Called by UserFormResampling2

'gh October 2015 added error handling
On Error GoTo ErrorHandler
    Const csProc As String = "UpdateRanges"

'    rngDataHeaders contains all the headers, both timestamps and data headers
'    rngDataOnly is a temporary range variable that includes a single section of data (can be multiple fields) but no timestamps. (headers and records)
'    rngDataSections() is an array for each of the data sections, including headers and records for both timestamps and data (headers and records)
'    rngDateTimeHdrs() is an array for each of the DateTime field headers (headers only)
'    rngDateTimeHdrsAll is a public range variable for the Union of all the rngDateTimeHdrs() (headers only)
'    rngTimestamps is a temporary range variable that includes a single column of timestamps, not including the field header (records only)
'    iDateTimeHdrs is the number of DateTime Headers
'    iCountHdrs is the number of fields, including both Timestamps and Data
    
    Dim cel As Range
    Dim cel2 As Range
    Dim iColsData As Integer
    
    Set cel = Worksheets("wsPtsList").Range("D6")
    iDateTimeHdrs = Range(cel, cel.Offset(1000, 0).End(xlUp)).Cells.Count
    ReDim rngDataSections(1 To iDateTimeHdrs)
    ReDim rngDateTimeHdrs(1 To iDateTimeHdrs)
    
    Set rngDateTimeHdrsAll = Nothing
    For iDateTimeHdr = 1 To iDateTimeHdrs
        Set cel2 = rngDataHeaders.Find(cel.Offset(iDateTimeHdr - 1, 0).Value, LookIn:=xlValues, lookat:=xlWhole)
'        cel2.Value = "DateTime" & iDateTimeHdr
        Set rngDateTimeHdrs(iDateTimeHdr) = cel2
'        If rngDateTimeHdrsAll Is Nothing Then Set rngDateTimeHdrsAll = cel
'        Set rngDateTimeHdrsAll = Union(rngDateTimeHdrsAll, cel)
        If rngDateTimeHdrsAll Is Nothing Then Set rngDateTimeHdrsAll = cel2
        Set rngDateTimeHdrsAll = Union(rngDateTimeHdrsAll, cel2)
    Next iDateTimeHdr
     
    For iDateTimeHdr = 1 To iDateTimeHdrs
        If iDateTimeHdr < iDateTimeHdrs Then
            Set rngDataSections(iDateTimeHdr) = Range(rngDateTimeHdrs(iDateTimeHdr).End(xlDown), rngDateTimeHdrs(iDateTimeHdr + 1).Offset(0, -1))
        Else
            iColsData = rngData.Columns.Count - (rngDateTimeHdrs(iDateTimeHdr).Column - rngData.Cells(1, 1).Column) - 1
            Set rngDataSections(iDateTimeHdr) = Range(rngDateTimeHdrs(iDateTimeHdr).End(xlDown), rngDateTimeHdrs(iDateTimeHdr).Offset(0, iColsData))
        End If
    Next iDateTimeHdr
    iDateTimeHdr = 1

ProcExit:
    On Error Resume Next
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    If err.Number = 5 Then
        Call ShowError("There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected", 0)
        'MsgBox "There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected"
    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0, "")
        'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
    End If
    Resume ProcExit
    Resume
End Sub

Sub Resample(Optional bAutomated As Boolean = False)
   'resample data to new time basis
   On Error GoTo ErrorHandler
   Const csProc As String = "Resample"
   Dim iData As Integer
   Dim lngRows As Long
   Dim iCols As Integer
   Dim rngToClear As Range
   Dim rngXindep As Range
   Dim rngXinterp As Range
   Dim rngYinterp As Range
   Dim rNamedRng As Range
   Dim rngPointsListFieldName As Range
   Dim rngTimestampName As Range
   Dim rngDataOnly As Range
   Dim strMsg As String
   Dim sRefersTo As String
   Dim sDataSrcSht As String
   Dim sFormula As String
   Dim bLocalSuspend As Boolean
   Dim bAlerts As Boolean
   bLocalSuspend = Not gbSuspended
   Dim dblIntervalResample As Double
   
   Dim iColumns As Integer

   If Not gbSuspended Then Call SuspendStart
   
   Application.StatusBar = "Resampling data"
    
    dblIntervalResample = Evaluate(ActiveWorkbook.Names("IntervalResample").Value)

   If SheetExists("Resample") Then
      Application.DisplayAlerts = False
      Worksheets("Resample").Delete
      'Application.DisplayAlerts = False
   End If
   Worksheets.Add
   ActiveSheet.Name = "Resample"
     
   With Worksheets("Resample")
      .Range("A5").Value = "DateTime"
      sFormula = "=IF(MROUND(" & dblTimeStampMin & ",IntervalResample)<" & dblTimeStampMin & ",MROUND(" & dblTimeStampMin
      sFormula = sFormula & ",IntervalResample)+IntervalResample,MROUND(" & dblTimeStampMin & ",IntervalResample))"
      .Range("A6").FormulaR1C1 = sFormula
      
      If dblIntervalResample < 0.99 Then
         sFormula = "=MROUND(R[-1]C+IntervalResample,IntervalResample)-IF(MROUND(R[-1]C+IntervalResample,IntervalResample)"
         sFormula = sFormula & " -INT(MROUND(R[-1]C+IntervalResample,IntervalResample))<>0,0,1/24/60/60)"
         .Range(.Range("A7"), .Range("A6").Offset(lngRowsResample, 0)).FormulaR1C1 = sFormula
      Else
         .Range(.Range("A7"), .Range("A6").Offset(lngRowsResample, 0)).FormulaR1C1 = "=MROUND(R[-1]C+IntervalResample,IntervalResample)"
      End If
      
      .Range(.Range("A6"), .Range("A6").Offset(lngRowsResample, 0)).FormulaR1C1 = .Range(.Range("A6"), .Range("A6").Offset(lngRowsResample, 0)).Value
      .Range(.Range("A6"), .Range("A6").Offset(lngRowsResample, 0)).NumberFormat = "[$-409]m/d/yy h:mm AM/PM;@"
      If .Range("A6").Offset(lngRowsResample, 0) > (dblTimeStampMax + dblDataInterval + 0.00004) Then .Range("A6").Offset(lngRowsResample, 0).EntireRow.Delete
   End With
     
   'Handle case where there is only 1 row
   If Worksheets("Resample").Range("A6").Offset(1, 0) = "" Then
      Set rngXindep = Worksheets("Resample").Range("A6")
   Else
      Set rngXindep = Worksheets("Resample").Range(Worksheets("Resample").Range("A6"), Worksheets("Resample").Range("A6").End(xlDown))
   End If
   ActiveSheet.Names.Add "xIndepRng", RefersTo:=rngXindep
             
   For iDateTimeHdr = 1 To iDateTimeHdrs
      lngRows = rngDataSections(iDateTimeHdr).Rows.Count
      iCols = rngDataSections(iDateTimeHdr).Columns.Count
      If iCols < 2 Then
         strMsg = "A Data Field wasn't included for this Timestamp field: " & rngDataSections(iDateTimeHdr).Resize(1, 1).Value & "."
         strMsg = strMsg & vbCrLf & "No processing of this Timestamp field will be done."
         MsgBox strMsg, , "No Data for this Field"
      Else
         Set rngDataOnly = rngDataSections(iDateTimeHdr).Resize(lngRows, iCols - 1).Offset(0, 1)
         Set rngXinterp = rngDataOnly.Resize(rngDataOnly.Rows.Count - 1, 1).Offset(1, -1)
         ActiveSheet.Names.Add "xRngInterp", RefersTo:=rngXinterp
         'add in the lot of ranges. Maybe make a separate procedure
         rngXindep.Select
'         sRefersTo = "=" & rngXindep.Parent.Name & "!$A1"
'         ActiveSheet.Names.Add "xVal", RefersTo:=sRefersTo
         ActiveSheet.Names.Add "xVal", RefersToR1C1:="=RC1"
         
         '**Do we need a special case for daily as well?
            
         sRefersTo = "=xVal-IntervalResample"
         ActiveSheet.Names.Add "xValPrior", RefersTo:=sRefersTo
         sDataSrcSht = rngXinterp.Parent.Name
         sRefersTo = "=IFERROR(MATCH(xValPrior+0.000005,xRngInterp,1),1)"
         ActiveSheet.Names.Add "iMatchXprior", RefersTo:=sRefersTo
'         sRefersTo = "=MATCH(xVal-0.000005,xRngInterp,1)+1"
         sRefersTo = "=MIN(COUNT(xRngInterp),MATCH(xVal-0.000005,xRngInterp,1)+1)"
         ActiveSheet.Names.Add "iMatchXnext", RefersTo:=sRefersTo
         sRefersTo = "=INDEX('" & sDataSrcSht & "'!xRngInterp, '" & sDataSrcSht & "'!iMatchXprior+1,1)"
         sRefersTo = "=INDEX(xRngInterp, iMatchXprior+1,1)"
         ActiveSheet.Names.Add "celXmid1", RefersTo:=sRefersTo
         sRefersTo = "=INDEX(xRngInterp, iMatchXprior+2,1)"
         ActiveSheet.Names.Add "celXmid2", RefersTo:=sRefersTo
         sRefersTo = "=INDEX(xRngInterp, iMatchXnext-1,1)"
         ActiveSheet.Names.Add "celXmid3", RefersTo:=sRefersTo
         sRefersTo = "=INDEX(xRngInterp, iMatchXnext-2,1)"
         ActiveSheet.Names.Add "celXmid3a", RefersTo:=sRefersTo
'         sRefersTo = "=INDEX(xRngInterp, iMatchXnext,1)"
         sRefersTo = "=IFERROR(INDEX(xRngInterp, iMatchXnext,1),xVal)"
         ActiveSheet.Names.Add "celXnext", RefersTo:=sRefersTo
         sRefersTo = "=INDEX(xRngInterp, iMatchXprior,1)"
         ActiveSheet.Names.Add "celXprior", RefersTo:=sRefersTo
         sRefersTo = "=celXmid2:celXmid3"
         ActiveSheet.Names.Add "rngXmidInterval", RefersTo:=sRefersTo
         sRefersTo = "=rngXmidInterval-OFFSET(rngXmidInterval,-1,0)"
         ActiveSheet.Names.Add "rngXmidDelta", RefersTo:=sRefersTo
                                       
         With Worksheets("wsPtsList")
            Set rngTimestampName = .Range(.Range("D6"), .Range("D1000").End(xlUp)).Find(rngXinterp.Cells(1, 1).Offset(-1, 0).Value, LookIn:=xlValues, lookat:=xlWhole)
            dblMaxFillInterval = dblIntervalToFill
            If rngTimestampName.Offset(0, 1).Value = "COV" Then dblMaxFillInterval = dblIntervalToFillCOV
            sRefersTo = dblMaxFillInterval
            ActiveSheet.Names.Add Name:="IntervalToFill", RefersTo:=sRefersTo
         End With
         For iData = 1 To rngDataOnly.Columns.Count
            Set rngYinterp = rngXinterp.Offset(0, iData)
            'add Y dependent ranges
            ActiveSheet.Names.Add "yRngInterp", RefersTo:=rngYinterp
            ActiveSheet.Names.Add "rngInterp", RefersTo:=rngXinterp.Resize(, iData + 2)
            sRefersTo = "=INDEX(rngInterp,iMatchXnext," & iData + 1 & ")"
            ActiveSheet.Names.Add "celYnext", RefersTo:=sRefersTo
            sRefersTo = "=INDEX(rngInterp,iMatchXprior," & iData + 1 & ")"
            ActiveSheet.Names.Add "celYprior", RefersTo:=sRefersTo
            sRefersTo = "=INDEX(rngInterp,iMatchXprior+1," & iData + 1 & ")"
            ActiveSheet.Names.Add "celYmid1", RefersTo:=sRefersTo
            sRefersTo = "=INDEX(rngInterp,iMatchXprior+2," & iData + 1 & ")"
            ActiveSheet.Names.Add "celYmid2", RefersTo:=sRefersTo
            sRefersTo = "=INDEX(rngInterp,iMatchXnext-1," & iData + 1 & ")"
            ActiveSheet.Names.Add "celYmid3", RefersTo:=sRefersTo
            ActiveSheet.Names.Add "rngYmid", RefersTo:="=celYmid2:celYmid3"
                   
            With Worksheets("wsPtsList")
               Set rngPointsListFieldName = .Range(.Range("G6"), .Range("G1000").End(xlUp)).Find(rngYinterp.Cells(1, 1).Offset(-1, 0).Value, LookIn:=xlValues, lookat:=xlWhole)
               'if gcbDebug=true then Debug.Print "in resample points list:" & rngPointsListFieldName.Address & " from " & rngYinterp.Cells(1, 1).Offset(-1, 0).Value
               gsInterpType = rngPointsListFieldName.Offset(0, 2).Value
               
               If gsInterpType = gcResampleSum Or gsInterpType = gcResampleTimeWt Then
                  If Abs(dblDataInterval / dblIntervalResample - 1) < 0.01 Then
                     gsInterpType = gcResampleInterp
                  End If
               End If
               
               strDataType = rngPointsListFieldName.Offset(0, 1).Value
               'gsResampleType = rngPointsListFieldName.Offset(0, 3).Value
            End With
            Call FormulaInterp
         Next iData
      End If
   Next iDateTimeHdr
     
'   'These find's are no longer working. Not sure what's going on.
'   'Debug.Print rngXindep.CurrentRegion.Address
'   Set rngToClear = rngXindep.CurrentRegion.Find("#N/A", LookIn:=xlValues, Lookat:=xlPart)
'   If Not rngToClear Is Nothing Or IsError(rngToClear) Then
''      rngToClear.SpecialCells(xlCellTypeConstants, 16).ClearContents
'      rngToClear.SpecialCells(xlCellTypeVisible, 16).ClearContents
'   End If
'   Set rngToClear = rngXindep.CurrentRegion.Find("#REF!")
'   If Not rngToClear Is Nothing Or IsError(rngToClear) Then
'      rngToClear.SpecialCells(xlCellTypeConstants, 16).ClearContents
'   End If
'   Set rngToClear = rngXindep.CurrentRegion.Find("#VALUE!")
'   'If Not rngToClear Is Nothing And Not (IsError(rngToClear)) Then
'   If Not rngToClear Is Nothing Or IsError(rngToClear) Then
'      rngToClear.SpecialCells(xlCellTypeConstants, 16).ClearContents
'   End If
'

    If dblIntervalResample = 1 Then
        Range(rngXindep.End(xlDown).End(xlToRight).Offset(0, 1), rngXindep.End(xlToRight).Offset(0, 1)).FormulaR1C1 = "=RC1-1"
        Range(rngXindep.Cells(1, 1), rngXindep.Cells(1, 1).End(xlDown)).Value = Range(rngXindep.End(xlDown).End(xlToRight), rngXindep.End(xlToRight)).Value
        Range(rngXindep.End(xlDown).End(xlToRight), rngXindep.End(xlToRight)).ClearContents
    End If

    rngXindep.Cells(1, 1).Select
    With rngXindep.CurrentRegion
        On Error Resume Next
        Set rngToClear = .SpecialCells(xlCellTypeConstants, 16)
        On Error GoTo 0
        If Not rngToClear Is Nothing Then
            lngRows = .Rows.Count
            iColumns = .Columns.Count
            .SpecialCells(xlCellTypeConstants, 16).ClearContents
            rngXindep.Cells(1, 1).Select
            If Application.WorksheetFunction.Sum(Range(ActiveCell.Offset(lngRows - 1, 1), ActiveCell.Offset(lngRows - 1, iColumns - 1))) = 0 Then ActiveCell.Offset(lngRows - 1, 1).EntireRow.Delete
            If Application.WorksheetFunction.Sum(Range(ActiveCell.Offset(0, 1), ActiveCell.Offset(0, iColumns - 1))) = 0 Then ActiveCell.EntireRow.Delete
        End If
    End With

   Call ReportMissingData
     
   With Worksheets("Resample")
      .Range(.Range("A5"), .Range("IV5").End(xlToLeft)).Font.Bold = True
   End With
   
   Call DeleteWorksheetNames
   
   Range("A1").Select
     
   'hide wsPtsList
   If SheetExists("wsPtsList") Then
      'Restore the caller's setting: forcing alerts on made later sheet deletes
      'in a caller (e.g. RollupHrToDay) prompt the user
      bAlerts = Application.DisplayAlerts
      Application.DisplayAlerts = False
      Worksheets("wsPtsList").Delete
      Application.DisplayAlerts = bAlerts
   End If
     
ProcExit:
   Application.StatusBar = ""
   On Error Resume Next
   Set rngXinterp = Nothing
   Set rngYinterp = Nothing
   Set rngXindep = Nothing
   Set rngToClear = Nothing
   Set rngPointsListFieldName = Nothing
   Set rngTimestampName = Nothing
   Set rNamedRng = Nothing
   ClearStatusBar
   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   Exit Sub
    
ErrorHandler:
   'add more robust error messaging later
   Debug.Print "Error in " & csProc & ". " & err.Number & ":" & err.Description
   '    If Err.Number = 5 Then
   '        Call ShowError("There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected", 0)
   '        'MsgBox "There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected"
   '    Else
   Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0, "")
   'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
   '    End If
   Resume ProcExit
   Resume
     
End Sub 'Resample
        
Sub FormulaInterp()
   On Error GoTo ErrorHandler
   Const csProc As String = "FormulaInterp"
   Dim iXcol As Integer
   Dim iYcol As Integer
   Dim iOffset As Integer
   Dim dblTinyBump As Single
   Dim rngXindep As Range
   Dim rngYinterp As Range
   Dim strPrompt As String
   Dim strFormula As String
   Dim WS As Worksheet
   Dim cel As Range
   Dim cel2 As Range
   Dim rngTextToNum As Range
   Dim sX As String
    
   dblTinyBump = 0.000005    ' 0.4 seconds  'bill set it back to 0 need to make sure still works
    
'   ActiveSheet.Names.Add "Xval", RefersToR1C1:="=Resample!RC1"
   Set rngXindep = Evaluate(ActiveSheet.Names("xIndepRng").RefersTo)
   Set rngYinterp = Evaluate(ActiveSheet.Names("yRngInterp").RefersTo)
    
   With rngYinterp
      If strDataType = "Digital" Then 'Change original data off's and on's to 1's and 2's
         Set rngTextToNum = rngYinterp.CurrentRegion.Find("Off")
         If Not rngTextToNum Is Nothing Then
            rngYinterp.Replace What:="Off", Replacement:="1", lookat:=xlWhole, SearchOrder:=xlByRows, MatchCase:=False, SearchFormat:=False, ReplaceFormat:=False
         End If
         Set rngTextToNum = rngYinterp.CurrentRegion.Find("On")
         If Not rngTextToNum Is Nothing Then
            rngYinterp.Replace What:="On", Replacement:="2", lookat:=xlWhole, SearchOrder:=xlByRows, MatchCase:=False, SearchFormat:=False, ReplaceFormat:=False
         End If
      End If
   End With
                
   iXcol = rngXindep.Column
   iYcol = rngXindep.End(xlToRight).End(xlToRight).End(xlToLeft).Offset(0, 1).Column
   iOffset = iYcol - iXcol
   rngXindep.Cells(1, 1).Offset(-1, iOffset).Value = rngYinterp.Cells(1, 1).Offset(-1, 0).Value
    
   'Point methods (None, Nearest, Interpolate) read the value at sX. Resample moves daily
   '(interval = 1) timestamps back one day afterwards, which is right for the time-weighted
   'methods (each window ends at its timestamp) but would put a point value on the day
   'before its own date. For daily resampling, read point values one day earlier to match.
   sX = "xVal"
   If Evaluate(ActiveWorkbook.Names("IntervalResample").Value) = 1 Then sX = "(xVal-1)"
   ActiveSheet.Names.Add Name:="iMatchX", RefersToR1C1:="=MATCH(" & sX & " + " & dblTinyBump & ",xRngInterp)"
   'gh added a small bump because apparently identical values were not matching
        
   '0.00002 is 1.7 seconds
   '0.000005 is 0.4 seconds
    
   ' Default is no Resampling: only match data if there is a corresponding timestamp in the original data.
   If gsInterpType = gcResampleNone Then
      strFormula = "=IF(INDEX(xRngInterp,MATCH(" & sX & "+0.00002,xRngInterp))>(" & sX & "-0.00002),INDEX(yRngInterp,MATCH(" & sX & "+0.00002,xRngInterp)),NA())"
   ElseIf gsInterpType = gcResampleNearest Then
      strFormula = "=INDEX(yRngInterp,MATCH(" & sX & "+0.00002,xRngInterp))"
   ElseIf gsInterpType = gcResampleSum Then  'Weighted Sum
      strFormula = "=IF(AND((celXprior+IntervalToFill+0.00002)<Xval, celXnext-IntervalToFill>xValPrior), NA(), "
      strFormula = strFormula & " (MIN(celXmid1,xVal)-xValPrior)/(celXmid1-celXprior)*celYmid1  +  IF(celXmid3>celXmid1,SUM(rngYmid),0) + "
      strFormula = strFormula & " IF(xVal>celXmid1,(xVal-celXmid3)/(celXnext-celXmid3)*celYnext,0)"
      strFormula = strFormula & ")"
   ElseIf gsInterpType = gcResampleInterp Then  'interpolation
      strFormula = "=IF(AND(celXprior+IntervalToFill<Xval, celXnext-IntervalToFill>xValPrior), NA(), "
      strFormula = "=IF(INDEX(xRngInterp,MATCH(" & sX & "+0.00002,xRngInterp))>(" & sX & "-0.00002),INDEX(yRngInterp,MATCH(" & sX & "+0.00002,xRngInterp)),"
      strFormula = strFormula & " if((INDEX(xRngInterp,iMatchX+1)-INDEX(xRngInterp,iMatchX))>(IntervalToFill+.00002),NA(),"
      strFormula = strFormula & "TREND(INDEX(yRngInterp,iMatchX):INDEX(yRngInterp,iMatchX+1),INDEX(xRngInterp,iMatchX):INDEX(xRngInterp,iMatchX+1)," & sX & "))"
      strFormula = strFormula & ")"
   Else    'gcResampleTimeWt   'average time weighted
      'To match workbook
      strFormula = "="
      strFormula = strFormula & " IF(AND((celXprior+IntervalToFill+0.00002)<Xval, celXnext-IntervalToFill>xValPrior), NA(), "
      strFormula = strFormula & " ((MIN(celXmid1,xVal)-xValPrior)*celYmid1"
      strFormula = strFormula & " +  IF(celXmid3>celXmid1, SUMPRODUCT(rngXmidDelta,rngYmid),0) "
      strFormula = strFormula & " +  IF(xVal>celXmid1,(xVal-celXmid3)*celYnext,0))"
      strFormula = strFormula & "  / SUM((MIN(celXmid1,xVal)-xValPrior), "
      strFormula = strFormula & " IF(celXmid3>celXmid1, rngXmidDelta,0),"
      strFormula = strFormula & " IF(celXmid3>celXprior,(xVal-celXmid3),0))"
      strFormula = strFormula & ")"
         
   End If
   'Debug.Print strFormula
   rngXindep.Offset(0, iOffset).FormulaR1C1 = strFormula
   'Debug.Print strFormula
   'Debug.Print "FormInterp:" & gsInterpType & "-" & rngxIndep.Offset(0, iOffset).Address
   'gh do we need a calculate here if calculation is manual?
   'Turn formula to values
   rngXindep.Offset(0, iOffset).FormulaR1C1 = rngXindep.Offset(0, iOffset).Value

ProcExit:
   On Error Resume Next
   Set rngTextToNum = Nothing
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   Debug.Print "Error in " & csProc & ". " & err.Number & ":" & err.Description
   '    If Err.Number = 5 Then
   '        Call ShowError("There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected", 0)
   '        'MsgBox "There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected"
   '    Else
   Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0, "")
   'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
   '    End If
   Resume ProcExit
   Resume
End Sub

Sub ReportMissingData()
   ' This sub requires a header row before the data
   Dim rng As Range
   Dim rngBlanks As Range
   Dim iColOffset As Integer
   Dim iColMaxOffset As Integer
   Dim cel As Range
   Dim iRowFirst As Integer
   Dim iRow As Long
   Dim rngReportFirstCell As Range
   Dim dblAverage As Double
   Dim dblStdevP As Double
   Dim dblMaxHigh As Double
   Dim dblMinLow As Double
   Dim WSresample As Worksheet
   Dim WSchecks As Worksheet
   Dim bAlerts As Boolean

'   Set rng = Range(Range("A5").End(xlToRight), Range("A5").End(xlDown))
   Set rng = Range(Range("BZ5").End(xlToLeft), Range("A5").End(xlDown))
'   This next line sets the rng to be the data values only, excluding timestamps and headers
   Set rng = rng.Resize(rng.Rows.Count - 1, rng.Columns.Count - 1).Offset(1, 1)

   '   rng.SpecialCells(xlCellTypeBlanks).Interior.ThemeColor = xlThemeColorAccent4
   On Error Resume Next
   Set rngBlanks = rng.SpecialCells(xlCellTypeBlanks)
   On Error GoTo 0
   If Not rngBlanks Is Nothing Then
      rngBlanks.Interior.ThemeColor = xlThemeColorAccent4
   End If
   
   Set WSresample = ActiveSheet
   
   If SheetExists("DataChecks") Then
      'Delete without a prompt: if the user cancels, naming the new sheet fails
      '("That name is already taken")
      bAlerts = Application.DisplayAlerts
      Application.DisplayAlerts = False
      Worksheets("DataChecks").Delete
      Application.DisplayAlerts = bAlerts
   End If
   Worksheets.Add
   ActiveSheet.Name = "DataChecks"
   '   Set WSchecks = Worksheets("DataChecks")
   
   Set rngReportFirstCell = Worksheets("DataChecks").Range("A5")
   
   WSresample.Activate
   Range(Range("B5"), Range("BZ5").End(xlToLeft)).Copy rngReportFirstCell
   Range(Range("B5"), Range("BZ5").End(xlToLeft)).Copy rngReportFirstCell.Offset(0, rng.Columns.Count + 1)
   Range(Range("B5"), Range("BZ5").End(xlToLeft)).Copy rngReportFirstCell.Offset(0, 2 * rng.Columns.Count + 2)
   Range(Range("B5"), Range("BZ5").End(xlToLeft)).Copy rngReportFirstCell.Offset(0, 3 * rng.Columns.Count + 3)
   
   Worksheets("DataChecks").UsedRange.EntireColumn.AutoFit
         
   iRowFirst = rng.Cells(1, 1).Row - 1
   iColMaxOffset = rng.Columns.Count - 1
   For iColOffset = 0 To iColMaxOffset Step 1
      'These are not great definitions of outliers for non-normal distributions
      'First thing that should be done is to change these formulas to eliminate zero values in the range.
      'The next line changes the Average to AverageIf
      dblAverage = Application.WorksheetFunction.AverageIf(rng.Columns(iColOffset + 1), "<>" & 0)
      '      dblMaxHigh = Application.WorksheetFunction.Average(rng.Columns(iColOffset + 1)) + 6 * Application.WorksheetFunction.StDev_P(rng.Columns(iColOffset + 1))
      '      dblMinLow = Application.WorksheetFunction.Average(rng.Columns(iColOffset + 1)) - 6 * Application.WorksheetFunction.StDev_P(rng.Columns(iColOffset + 1))
      'The next lines define outliers as more than 6 Standard Deviations outside the mean.
      dblMaxHigh = dblAverage + 5 * Application.WorksheetFunction.StDev_P(rng.Columns(iColOffset + 1))
      dblMinLow = dblAverage - 5 * Application.WorksheetFunction.StDev_P(rng.Columns(iColOffset + 1))
      For Each cel In rng.Columns(iColOffset + 1).Cells
         iRow = cel.Row - iRowFirst
         If IsEmpty(cel) Then
            rngReportFirstCell.Offset(rng.Cells.Count + 2, iColOffset).End(xlUp).Offset(1, 0).Value = rng.Cells(iRow, 1).Offset(0, -1).Value
         ElseIf cel.Value > dblMaxHigh Then
            rngReportFirstCell.Offset(rng.Cells.Count + 2, iColOffset + rng.Columns.Count + 1).End(xlUp).Offset(1, 0).Value = rng.Cells(iRow, 1).Offset(0, -1).Value
         ElseIf cel.Value < dblMinLow Then
            rngReportFirstCell.Offset(rng.Cells.Count + 2, iColOffset + 2 * rng.Columns.Count + 2).End(xlUp).Offset(1, 0).Value = rng.Cells(iRow, 1).Offset(0, -1).Value
         ElseIf cel.Value = 0 Then
            rngReportFirstCell.Offset(rng.Cells.Count + 2, iColOffset + 3 * rng.Columns.Count + 3).End(xlUp).Offset(1, 0).Value = rng.Cells(iRow, 1).Offset(0, -1).Value
         End If
      Next cel
   Next iColOffset
   
   With rngReportFirstCell.Offset(-2, 0)
      .Value = "List of Timestamps with Missing Data"
      .Font.Size = 14
      .Font.Bold = True
   End With
   With rngReportFirstCell.Offset(-2, rng.Columns.Count + 1)
      .Value = "List of Timestamps with High Values"
      .Font.Size = 14
      .Font.Bold = True
   End With
   With rngReportFirstCell.Offset(-2, 2 * rng.Columns.Count + 2)
      .Value = "List of Timestamps with Low Values"
      .Font.Size = 14
      .Font.Bold = True
   End With
   With rngReportFirstCell.Offset(-2, 3 * rng.Columns.Count + 3)
      .Value = "List of Timestamps with Zero Values"
      .Font.Size = 14
      .Font.Bold = True
      .Offset(1, 0).Value = "These do not include timestamps for zero values already included in the List of Timestamps with Low Values"
   End With
   
   Worksheets("DataChecks").Columns("A:Z").ColumnWidth = 16

   Set rng = Nothing
   Set cel = Nothing
End Sub

Public Sub Test()
   Call Resample(True)
End Sub
