VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormCombineCategories 
   Caption         =   "Combine Categories"
   ClientHeight    =   5265
   ClientLeft      =   42
   ClientTop       =   392
   ClientWidth     =   13671
   OleObjectBlob   =   "UserFormCombineCategories.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserFormCombineCategories"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub ComboBox1_AfterUpdate()
    Me.ComboBox1.ListIndex = 0
End Sub
Private Sub ComboBox2_AfterUpdate()
    Me.ComboBox2.ListIndex = 0
End Sub
Private Sub ComboBox3_AfterUpdate()
    Me.ComboBox3.ListIndex = 0
End Sub
Private Sub ComboBox4_AfterUpdate()
    Me.ComboBox4.ListIndex = 0
End Sub
Private Sub ComboBox5_AfterUpdate()
    Me.ComboBox5.ListIndex = 0
End Sub
Private Sub ComboBox6_AfterUpdate()
    Me.ComboBox6.ListIndex = 0
End Sub
Private Sub ComboBox7_AfterUpdate()
    Me.ComboBox7.ListIndex = 0
End Sub
Private Sub ComboBox8_AfterUpdate()
    Me.ComboBox8.ListIndex = 0
End Sub
Private Sub ComboBox9_AfterUpdate()
    Me.ComboBox9.ListIndex = 0
End Sub
Private Sub ComboBox10_AfterUpdate()
    Me.ComboBox10.ListIndex = 0
End Sub
Private Sub ComboBox11_AfterUpdate()
    Me.ComboBox11.ListIndex = 0
End Sub
Private Sub ComboBox12_AfterUpdate()
    Me.ComboBox12.ListIndex = 0
End Sub
Private Sub ComboBox13_AfterUpdate()
    Me.ComboBox13.ListIndex = 0
End Sub
Private Sub ComboBox14_AfterUpdate()
    Me.ComboBox14.ListIndex = 0
End Sub

Private Sub OKbutton_Click()
    Call SupplyDataWithCombos
    Unload UserFormCombineCategories
End Sub

Private Sub CancelButton_Click()

On Error GoTo ErrorHandler
    Dim iRows As Long
    Dim rngHeaders As Range
    Dim rngComboHdr As Range
    With Worksheets("Data")
        iRows = .Range(Range("C7"), .Range("C6").End(xlDown)).Cells.Count
        Set rngHeaders = .Range(.Range("C6"), .Range("C6").End(xlToRight))

        Set rngComboHdr = rngHeaders.Find("ComboCats")
        If Not rngComboHdr Is Nothing Then
            If Len(rngComboHdr.Offset(1, 0)) < 2 Then Range(rngComboHdr.Offset(1, 0), rngComboHdr.Offset(iRows, 0)).Clear
        End If
    '    If .Range("C6").End(xlToRight).Value = "ComboCats" Then .Range(Range("C6").End(xlToRight), .Range("C6").End(xlToRight).Offset(iRows, 0)).Clear
    End With
    
    
ProcExit:
   On Error Resume Next
   Unload UserFormCombineCategories
   'If gbSuspended And blocalsuspend Then Call SuspendEnd(csProc)
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
'   Debug.Print err.Number & ":" & err.Description
'   If InStr(err.Description, "PivotTables property") > 0 Then
'      MsgBox "This function only works with charts based on pivot tables."
'      Resume ProcExit
'   ElseIf err.Number = 1004 Then
'      MsgBox "Error in " & csProc & ".  You must first create a Message here about needing to create by day chart first.", vbOKOnly + vbInformation, "Improper calling of feature"
'      Resume ProcExit
'   Else
      Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
      'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
'   End If
   Resume ProcExit
    
End Sub
