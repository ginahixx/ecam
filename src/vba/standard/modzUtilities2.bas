Attribute VB_Name = "modzUtilities2"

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


Function rngPtDataRowRange(cel As Range) As Range
    Set rngPtDataRowRange = cel.PivotTable.RowRange
End Function

Function lngPTNumRows(cel As Range) As Long
    lngPTNumRows = cel.PivotTable.RowRange.Rows.Count
End Function

Function ContinuousColumns(cel As Range)
    Dim iCol1 As Integer
    Dim iCol2 As Integer

    iCol1 = cel.Column
    iCol2 = cel.End(xlToRight).Column

    ContinuousColumns = 1 + iCol2 - iCol1
End Function

Function rngPtLabels(cel As Range) As Range
    With cel.PivotTable
        Set rngPtLabels = Range(.ColumnRange(.ColumnRange.Rows.Count, 1), .ColumnRange(.ColumnRange.Rows.Count, 1).End(xlToLeft).End(xlToRight))
    End With
End Function

Function rngPtLastCel(cel As Range) As Range
    With cel.PivotTable
        Set rngPtLastCel = Intersect(.DataBodyRange(.DataBodyRange.Count).EntireRow, .ColumnRange(.ColumnRange.Rows.Count, 1).End(xlToLeft).End(xlToRight).EntireColumn)
    End With
End Function
