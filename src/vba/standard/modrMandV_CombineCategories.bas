Attribute VB_Name = "modrMandV_CombineCategories"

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

Dim vArray() As Variant
Dim iColMax As Integer

Sub CombineCategories()
    Application.EnableEvents = False
    Dim rngComboHdr As Range
    Dim rngHeaders As Range
    Dim rngCombos As Range
    Dim i As Integer
    Dim iRows As Long
    
    With Worksheets("Data")
        iRows = .Range(.Range("C7"), .Range("C6").End(xlDown)).Cells.Count
        Set rngHeaders = .Range(.Range("C6"), .Range("C6").End(xlToRight))

        Set rngComboHdr = rngHeaders.Find("ComboCats")
        If rngComboHdr Is Nothing Then .Range("C6").End(xlToRight).Offset(0, 1).Value = "ComboCats"
        Set rngHeaders = .Range(.Range("C6"), .Range("C6").End(xlToRight))
    End With
    
    Application.EnableEvents = True
    Call CountUnique2
    Application.EnableEvents = False
    
    With UserFormCombineCategories
        For i = 0 To 24
            .ComboBox1.AddItem vArray(0, i)
            .ComboBox2.AddItem vArray(1, i)
            .ComboBox3.AddItem vArray(2, i)
            .ComboBox4.AddItem vArray(3, i)
            .ComboBox5.AddItem vArray(4, i)
            If iColMax > 4 Then .ComboBox6.AddItem vArray(5, i)
            If iColMax > 5 Then .ComboBox7.AddItem vArray(6, i)
            If iColMax > 6 Then .ComboBox8.AddItem vArray(7, i)
            If iColMax > 7 Then .ComboBox9.AddItem vArray(8, i)
            If iColMax > 8 Then .ComboBox10.AddItem vArray(9, i)
            If iColMax > 9 Then .ComboBox11.AddItem vArray(10, i)
            If iColMax > 10 Then .ComboBox12.AddItem vArray(11, i)
            If iColMax > 11 Then .ComboBox13.AddItem vArray(12, i)
            If iColMax > 12 Then .ComboBox14.AddItem vArray(13, i)
        Next i
        
            .ComboBox1.ListIndex = 0
            .ComboBox2.ListIndex = 0
            .ComboBox3.ListIndex = 0
            .ComboBox4.ListIndex = 0
            .ComboBox5.ListIndex = 0
            If iColMax > 4 Then .ComboBox6.ListIndex = 0
            If iColMax > 5 Then .ComboBox7.ListIndex = 0
            If iColMax > 6 Then .ComboBox8.ListIndex = 0
            If iColMax > 7 Then .ComboBox9.ListIndex = 0
            If iColMax > 8 Then .ComboBox10.ListIndex = 0
            If iColMax > 9 Then .ComboBox11.ListIndex = 0
            If iColMax > 10 Then .ComboBox12.ListIndex = 0
            If iColMax > 11 Then .ComboBox13.ListIndex = 0
            If iColMax > 12 Then .ComboBox14.ListIndex = 0
    End With
    
    Application.EnableEvents = True
    
    UserFormCombineCategories.Show
    
    Call AddNewData
    
    Set rngComboHdr = Nothing
    Set rngHeaders = Nothing
    Set rngCombos = Nothing
End Sub 'CombineCategories

Sub CountUnique2()
    Dim cel As Range
    
    Dim rngTimeStamps As Range
    Dim rng As Range
    Dim rng2 As Range
    Dim rngCol As Range
    Dim rngUnique As Range
    Dim iOffset As Integer
    Dim iCountUnique As Long
    Dim strFormula As String
    Dim iUnique As Long
    Dim iCol As Integer
    Dim boolNotInArray As Boolean
    Dim i As Long
    Dim iRows As Long
    
    With Worksheets("Data")
        iRows = .Range(.Range("C7"), .Range("C6").End(xlDown)).Cells.Count
        Set rngTimeStamps = .Range(.Range("C6"), .Range("C6").End(xlDown))
        Set rng = Union( _
            rngTimeStamps.Offset(0, 5), _
            rngTimeStamps.Offset(0, 10), _
            rngTimeStamps.Offset(0, 13), _
            rngTimeStamps.Offset(0, 15), _
            rngTimeStamps.Offset(0, 16))

        iOffset = -4 + .Range(.Range("C6"), .Range("C6").End(xlToRight)).Cells.Count
         Set rng2 = .Range(rngTimeStamps.Offset(0, 19), rngTimeStamps.Offset(0, iOffset))
         Set rng = Union(rng, rng2)
         
         iColMax = rng.Cells.Count / rng.Rows.Count - 1
         ReDim Preserve vArray(0 To iColMax, 0 To 24) As Variant
            
        iCol = 0
        Set rngUnique = .Range("C6").End(xlToRight).Offset(0, 2)
        For Each rngCol In rng.Columns
            rngCol.AdvancedFilter Action:=xlFilterCopy, CopyToRange:=rngUnique, Unique:=True
            iCountUnique = Range(rngUnique, rngUnique.Offset(iRows).End(xlUp)).Cells.Count
            If iCountUnique <= 25 Then
                iUnique = 0
                For i = 0 To iCountUnique - 1
                    Set cel = rngUnique.Offset(i, 0)
                    If Not IsEmpty(cel) Then vArray(iCol, i) = cel.Value
                Next i
                iCol = iCol + 1
            End If
            
        Range(rngUnique, rngUnique.Offset(iRows).End(xlUp)).Clear
        Next rngCol
    End With
            
    Set rngTimeStamps = Nothing
    Set rng = Nothing
    Set rng2 = Nothing
    Set rngCol = Nothing
    Set rngUnique = Nothing
End Sub 'CountUnique2

Sub SupplyDataWithCombos()
    Dim strCategory As String
    Dim strCombo As String
    Dim rngCategory As Range
    Dim rngCombos As Range
    Dim rngHeaders As Range
    Dim iColCategory As Integer
    Dim iRows As Long
    Dim rngUnique As Range
    Dim iCountUnique As Integer
    Dim rngComboHdr As Range
    
    With Worksheets("Data")
        iRows = .Range(.Range("C7"), .Range("C6").End(xlDown)).Cells.Count
        Set rngHeaders = .Range(.Range("C6"), .Range("C6").End(xlToRight))
        Set rngComboHdr = rngHeaders.Find("ComboCats")
        If Not rngComboHdr Is Nothing Then
            Range(rngComboHdr.Offset(1, 0), rngComboHdr.Offset(iRows, 0)).Clear
        Else
            .Range("C6").End(xlToRight).Offset(0, 1).Value = "ComboCats"
        End If
        Set rngHeaders = .Range(.Range("C6"), .Range("C6").End(xlToRight))
        rngHeaders.Font.Bold = True
    End With
    
    strCombo = "="
    
    With UserFormCombineCategories
        If .CheckBox1 = True Then
            strCategory = .ComboBox1.Value
            Set rngCategory = rngHeaders.Find(strCategory)
            iColCategory = rngCategory.Column
            strCombo = strCombo & """&"" & RC" & iColCategory
        End If
        If .CheckBox2 = True Then
            strCategory = .ComboBox2.Value
            Set rngCategory = rngHeaders.Find(strCategory)
            iColCategory = rngCategory.Column
            If Len(strCombo) > 1 Then
                strCombo = strCombo & "&" & """&"" & RC" & iColCategory
            Else
                strCombo = strCombo & """&"" & RC" & iColCategory
            End If
        End If
        If .CheckBox3 = True Then
            strCategory = .ComboBox3.Value
            Set rngCategory = rngHeaders.Find(strCategory)
            iColCategory = rngCategory.Column
            If Len(strCombo) > 1 Then
                strCombo = strCombo & "&" & """&"" & RC" & iColCategory
            Else
                strCombo = strCombo & """&"" & RC" & iColCategory
            End If
        End If
        If .CheckBox4 = True Then
            strCategory = .ComboBox4.Value
            Set rngCategory = rngHeaders.Find(strCategory)
            iColCategory = rngCategory.Column
            If Len(strCombo) > 1 Then
                strCombo = strCombo & "&" & """&"" & RC" & iColCategory
            Else
                strCombo = strCombo & """&"" & RC" & iColCategory
            End If
        End If
        If .CheckBox5 = True Then
            strCategory = .ComboBox5.Value
            Set rngCategory = rngHeaders.Find(strCategory)
            iColCategory = rngCategory.Column
            If Len(strCombo) > 1 Then
                strCombo = strCombo & "&" & """&"" & RC" & iColCategory
            Else
                strCombo = strCombo & """&"" & RC" & iColCategory
            End If
        End If
        
        On Error Resume Next
        
        If .CheckBox6 = True Then
            strCategory = .ComboBox6.Value
            Set rngCategory = rngHeaders.Find(strCategory)
            iColCategory = rngCategory.Column
            If Len(strCombo) > 1 Then
                strCombo = strCombo & "&" & """&"" & RC" & iColCategory
            Else
                strCombo = strCombo & """&"" & RC" & iColCategory
            End If
        End If
        If .CheckBox7 = True Then
            strCategory = .ComboBox7.Value
            Set rngCategory = rngHeaders.Find(strCategory)
            iColCategory = rngCategory.Column
            If Len(strCombo) > 1 Then
                strCombo = strCombo & "&" & """&"" & RC" & iColCategory
            Else
                strCombo = strCombo & """&"" & RC" & iColCategory
            End If
        End If
        If .CheckBox8 = True Then
            strCategory = .ComboBox8.Value
            Set rngCategory = rngHeaders.Find(strCategory)
            iColCategory = rngCategory.Column
            If Len(strCombo) > 1 Then
                strCombo = strCombo & "&" & """&"" & RC" & iColCategory
            Else
                strCombo = strCombo & """&"" & RC" & iColCategory
            End If
        End If
        If .CheckBox9 = True Then
            strCategory = .ComboBox9.Value
            Set rngCategory = rngHeaders.Find(strCategory)
            iColCategory = rngCategory.Column
            If Len(strCombo) > 1 Then
                strCombo = strCombo & "&" & """&"" & RC" & iColCategory
            Else
                strCombo = strCombo & """&"" & RC" & iColCategory
            End If
        End If
        If .CheckBox10 = True Then
            strCategory = .ComboBox10.Value
            Set rngCategory = rngHeaders.Find(strCategory)
            iColCategory = rngCategory.Column
            If Len(strCombo) > 1 Then
                strCombo = strCombo & "&" & """&"" & RC" & iColCategory
            Else
                strCombo = strCombo & """&"" & RC" & iColCategory
            End If
        End If
        If .CheckBox11 = True Then
            strCategory = .ComboBox11.Value
            Set rngCategory = rngHeaders.Find(strCategory)
            iColCategory = rngCategory.Column
            If Len(strCombo) > 1 Then
                strCombo = strCombo & "&" & """&"" & RC" & iColCategory
            Else
                strCombo = strCombo & """&"" & RC" & iColCategory
            End If
        End If
        If .CheckBox12 = True Then
            strCategory = .ComboBox12.Value
            Set rngCategory = rngHeaders.Find(strCategory)
            iColCategory = rngCategory.Column
            If Len(strCombo) > 1 Then
                strCombo = strCombo & "&" & """&"" & RC" & iColCategory
            Else
                strCombo = strCombo & """&"" & RC" & iColCategory
            End If
        End If
        If .CheckBox13 = True Then
            strCategory = .ComboBox13.Value
            Set rngCategory = rngHeaders.Find(strCategory)
            iColCategory = rngCategory.Column
            If Len(strCombo) > 1 Then
                strCombo = strCombo & "&" & """&"" & RC" & iColCategory
            Else
                strCombo = strCombo & """&"" & RC" & iColCategory
            End If
        End If
        If .CheckBox14 = True Then
            strCategory = .ComboBox14.Value
            Set rngCategory = rngHeaders.Find(strCategory)
            iColCategory = rngCategory.Column
            If Len(strCombo) > 1 Then
                strCombo = strCombo & "&" & """&"" & RC" & iColCategory
            Else
                strCombo = strCombo & """&"" & RC" & iColCategory
            End If
        End If
    End With

    On Error GoTo 0
    
    With Worksheets("Data")
        Set rngCombos = .Range(.Range("C6").End(xlToRight).Offset(1, 0), .Range("C6").End(xlToRight).Offset(iRows, 0))
    End With
    rngCombos.FormulaR1C1 = strCombo
    rngCombos.FormulaR1C1 = rngCombos.Value
    rngCombos.Offset(0, 1).FormulaR1C1 = "=RIGHT(RC[-1],len(RC[-1])-1)"
    rngCombos.Value = rngCombos.Offset(0, 1).Value
    rngCombos.Offset(0, 1).Clear
    
    Set rngUnique = Worksheets("Data").Range("C6").End(xlToRight).Offset(0, 2)
    rngCombos.AdvancedFilter Action:=xlFilterCopy, CopyToRange:=rngUnique, Unique:=True
    iCountUnique = Range(rngUnique, rngUnique.Offset(iRows).End(xlUp)).Cells.Count
'    If iCountUnique > 97 Then
'        strCombo = "Too many Category Combinations for modeling."
'        strCombo = strCombo & vbCrLf & "A maximum of 96 Category Combinations are allowed"
'        strCombo = strCombo & vbCrLf & "and you have created " & iCountUnique & "."
'        strCombo = strCombo & vbCrLf & vbCrLf & "Combination Categories will be deleted."
'        MsgBox strCombo, , "Too many Category Combinations"
'        rngCombos.Cells(1, 1).Offset(-1, 0).Clear
'        rngCombos.Clear
'    ElseIf iCountUnique > 48 Then
'        strCombo = "This is a very large number of category combinations for modeling."
'        strCombo = strCombo & vbCrLf & "You have created " & iCountUnique & " Category Combinations."
'        strCombo = strCombo & vbCrLf & "Modeling will be allowed but may take a very long time."
'        strCombo = strCombo & vbCrLf & vbCrLf & "It is even possible that modeling will not complete."
'        strCombo = strCombo & vbCrLf & vbCrLf & "Check to make certain you have sufficient points in each submodel."
'        MsgBox strCombo, , "Very High number of Category Combinations"
'    ElseIf iCountUnique > 25 Then
'        strCombo = "This is a pretty large number of category combinations for modeling."
'        strCombo = strCombo & vbCrLf & "You have created " & iCountUnique & " Category Combinations."
'        strCombo = strCombo & vbCrLf & "Modeling will be allowed but be patient."
'        strCombo = strCombo & vbCrLf & vbCrLf & "Check to make certain you have sufficient points in each submodel."
'        MsgBox strCombo, , "Large number of Category Combinations"
'    End If
    rngUnique.Value = "ComboCats List"
    rngUnique.Font.Bold = True
    
    Range(rngCombos, rngCombos.Offset(0, 2)).EntireColumn.AutoFit
    
    ActiveWorkbook.Names.Add "ComboCatsType", RefersTo:="CustomComboCats"
    
    Set rngCombos = Nothing
    Set rngCategory = Nothing
    Set rngHeaders = Nothing
    Set rngUnique = Nothing
    Set rngComboHdr = Nothing

End Sub 'SupplyDataWithCombos

Sub CombineDaytypeAndOcc()
    Dim strCategory As String
    Dim strCombo As String
    Dim rngCategory As Range
    Dim rngCombos As Range
    Dim rngHeaders As Range
    Dim iColCategory As Integer
    Dim iRows As Long
    Dim rngUnique As Range
    Dim iCountUnique As Integer
    Dim rngComboHdr As Range
    Dim strComboCatsType As String
    
    With Worksheets("Data")
        iRows = .Range(.Range("C7"), .Range("C6").End(xlDown)).Cells.Count
        Set rngHeaders = .Range(.Range("C6"), .Range("C6").End(xlToRight))
        Set rngComboHdr = rngHeaders.Find("ComboCats")
        If rngComboHdr Is Nothing Then
            .Range("C6").End(xlToRight).Offset(0, 1).Value = "ComboCats"
        End If
        Set rngHeaders = .Range(.Range("C6"), .Range("C6").End(xlToRight))
        rngHeaders.Font.Bold = True
    
        If NameExists("ComboCatsType") Then
            strComboCatsType = Evaluate(ActiveWorkbook.Names("ComboCatsType").Value)
        Else
            strComboCatsType = "DaytypeOcc"
        End If
        
        If strComboCatsType = "DaytypeOcc" Or Len(rngComboHdr.Offset(1, 0)) < 2 Then
            strComboCatsType = "DaytypeOcc"
            strCombo = "="
        
            strCategory = "Daytype"
            Set rngCategory = rngHeaders.Find(strCategory)
            iColCategory = rngCategory.Column
            strCombo = strCombo & "RC" & iColCategory
    
            strCombo = strCombo & "" & ""
            
            strCategory = "Occupancy"
            Set rngCategory = rngHeaders.Find(strCategory)
            iColCategory = rngCategory.Column
            strCombo = strCombo & "&" & """&"" & RC" & iColCategory
        
            Set rngCombos = .Range(.Range("C6").End(xlToRight).Offset(1, 0), .Range("C6").End(xlToRight).Offset(iRows, 0))
            rngCombos.FormulaR1C1 = strCombo
            rngCombos.FormulaR1C1 = rngCombos.Value
        End If
    End With
    Call IncorporateNewData
End Sub
