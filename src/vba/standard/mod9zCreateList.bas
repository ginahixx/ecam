Attribute VB_Name = "mod9zCreateList"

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

Sub CombineTableIntoList()
   'Need to select the full table, including headers.
   'select the dates and times as well as the values below them, as far as you want.

   Dim WS As Worksheet
   Dim CurSht As Worksheet
   Dim numRows As Long
   Dim numColumns As Integer
   Dim numRegionColumns As Integer
   Dim numColsDiff As Integer
   Dim rng As Range
   Dim iCol As Integer

   iRowsVer = 65528
   If Val(Application.Version) >= 12 Then
      If InCompatibilityMode = False Then iRowsVer = gclngXLMaxRows   '999990
   End If
    
   iTimeCols = 1

   UserForm3zInputTblRng.Show
   If iTimeCols = 5 Then GoTo FormTerminated

   Application.ScreenUpdating = False

   Set rng = rngData
   rng.Copy
   Worksheets.Add
   On Error Resume Next
   ActiveSheet.Name = "Data"
   On Error GoTo 0
   Range("A1").PasteSpecial

   Set rng = Selection

   numColumns = rng.Columns.Count
   numRowsMax = Int(iRowsVer / (numColumns + 0))   '+ 1
   numRows = rng.Rows.Count
   If numRows > numRowsMax Then
      numRows = numRowsMax
      Range(rng.Cells(1, 1).Offset(numRows, 0), rng.Cells(1, 1).Offset(numRows, 0).End(xlDown)).EntireRow.Delete
   End If

   Set rng = rng.Resize(numRows, rng.Columns.Count)

   rng.Columns(2).Insert
   rng.Cells(1, 3).Copy
   rng.Cells(1, 3).Offset(1, -1).PasteSpecial

   For iCol = 3 To numColumns
      'Copy and Paste Header for current column (iCol) in For-Next Loop
      rng.Cells(1, iCol + 1).Copy
      rng.End(xlDown).Offset(1, 1).PasteSpecial   '(1,-1)
      'Copy and Paste Date Column
      rng.Resize(numRows - 1, 1).Offset(1, 0).Copy
      rng.End(xlDown).Offset(1, 0).PasteSpecial
      'Copy and Paste current column (iCol) in For-Next Loop
      rng.Columns(iCol + 1).Resize(numRows - 1, 1).Offset(1, 0).Copy    ''''What???
      rng.End(xlDown).Offset(2 - numRows, 2).PasteSpecial  '(1,0)
   Next iCol

   '    Range(Rng.Columns(1).Offset(0, -1), Rng.Columns(1).End(xlDown).Offset(0, -1)).Select
   Range(rng.Columns(1), rng.Columns(1).End(xlDown)).Offset(1, 1).Select
   Call FillBlanks

   rng.Cells(1, 1).Select
   rng.Offset(0, 3).Delete
   rng.Cells(1, 1).Offset(0, 1).Value = "Time"
   rng.Cells(1, 1).Offset(0, 2).Value = "Value"

'   Set rng = Range(Range("A1").End(xlDown), Range("A1").End(xlToRight))
'   rng.Sort key1:=Range("A2"), order1:=xlDescending, _
'      Key2:=Range("B2"), Order2:=xlDescending, HEADER:=xlYes
             
   Range(Range("A1"), Range("A1").End(xlDown)).Offset(0, 2).Insert Shift:=xlToRight
   Range("A1").Offset(0, 2).Value = "DateTime"
   Set rng = Range(Range("A2"), Range("A1").End(xlDown)).Offset(0, 2)
   rng.FormulaR1C1 = "=RC[-2]+RC[-1]"
   rng.NumberFormat = "[$-en-US]m/d/yyyy h:mm AM/PM;@"
   Set rng = Range(Range("A1").End(xlDown), Range("A1").End(xlToRight))
   rng.Sort key1:=Range("C2"), order1:=xlDescending, HEADER:=xlYes
    
   Application.ScreenUpdating = True

   Set WS = Nothing
   Set rng = Nothing

FormTerminated:

End Sub
Sub TestNewSort()
   Dim rng As Range
   
   Range(Range("A1"), Range("A1").End(xlDown)).Offset(0, 2).Insert Shift:=xlToRight
   Range("A1").Offset(0, 2).Value = "DateTime"
   Set rng = Range(Range("A2"), Range("A1").End(xlDown)).Offset(0, 2)
   rng.FormulaR1C1 = "=RC[-2]+RC[-1]"
   rng.NumberFormat = "[$-en-US]m/d/yyyy h:mm AM/PM;@"
   Set rng = Range(Range("A1").End(xlDown), Range("A1").End(xlToRight))
   rng.Sort key1:=Range("C2"), order1:=xlDescending, HEADER:=xlYes
End Sub

Sub FillBlanks()
'   This subroutine fills blank cells in a selection with the value
'   from the nearest non-blank cell above.
'   It works with multiple non-blank cells.

    On Error GoTo NoBlanks  'in case there aren't any blank cells
    With Selection
        .SpecialCells(xlCellTypeBlanks).FormulaR1C1 = "=R[-1]C"
        .Copy
        .PasteSpecial Paste:=xlValues
        .Range("A1").Select
    End With
    Application.CutCopyMode = False
NoBlanks:
End Sub

Sub TestFill()
   Dim rng As Range
   Set rng = Selection
   Call FillBlanksFormulas(rng)
End Sub

Sub FillBlanksFormulas(rng As Range)
'   This subroutine fills blank cells in a selection with the formula
'   from the nearest non-blank cell above.
'   It works with multiple non-blank cells.

Dim cel As Range

    On Error GoTo NoBlanks  'in case there aren't any blank cells
    For Each cel In rng.SpecialCells(xlCellTypeBlanks)
        cel.Offset(-1, 0).Copy
        cel.PasteSpecial Paste:=xlFormulas
    Next cel
    Application.CutCopyMode = False
NoBlanks:
End Sub

Sub TestFillFormulas()
   Dim rng As Range
   Set rng = Selection
   Call FillFormulas(rng)
End Sub
Sub FillFormulas(rng As Range)
'   This subroutine fills cells in a range with the formula from the first cell in the range
'   from the nearest non-blank cell above.
'   It works with multiple non-blank cells.

'        rng.Cells(1, 1).Copy
'        rng.PasteSpecial Paste:=xlFormulas
'    Application.CutCopyMode = False
   rng.FillDown
End Sub
