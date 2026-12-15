Private Sub OKButton1_Click()
'    UserForm1DefineEquip.Show
    Worksheets("System Diagram").Visible = xlVeryHidden
End Sub

Private Sub Worksheet_Deactivate()
    Worksheets("System Diagram").Visible = xlVeryHidden
End Sub