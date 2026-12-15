VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm7BldgInfo 
   Caption         =   "  Building Information"
   ClientHeight    =   3405
   ClientLeft      =   42
   ClientTop       =   329
   ClientWidth     =   3066
   OleObjectBlob   =   "UserForm7BldgInfo.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserForm7BldgInfo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CancelButtonBldgArea_Click()
    gbCancel = True
    Unload Me
End Sub

Private Sub OKButtonBldgArea_Click()
    ActiveWorkbook.Worksheets("Lists").Range("AG2").Value = 1 * UserForm7BldgInfo.TextBox1.Value
    ActiveWorkbook.Names.Add Name:="BldgArea", RefersTo:=ActiveWorkbook.Worksheets("Lists").Range("AG2")
    ActiveWorkbook.Names("BldgArea").Visible = False

    ActiveWorkbook.Worksheets("Lists").Range("AH2").FormulaR1C1 = "=RC[-1]/1000"
    ActiveWorkbook.Names.Add Name:="BldgArea1000", RefersTo:=ActiveWorkbook.Worksheets("Lists").Range("AH2")
    ActiveWorkbook.Names("BldgArea1000").Visible = False

    iBldgArea = 1 * UserForm7BldgInfo.TextBox1.Value
    ActiveWorkbook.Names.Add Name:="Volts", RefersTo:=1 * UserForm7BldgInfo.TextBox2.Value
    ActiveWorkbook.Names("Volts").Visible = False

    iVolts = 1 * UserForm7BldgInfo.TextBox2.Value
    Unload UserForm7BldgInfo
End Sub
