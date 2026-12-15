VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormShowHelpV3 
   Caption         =   "ECAM In-tool Guidance"
   ClientHeight    =   7980
   ClientLeft      =   42
   ClientTop       =   434
   ClientWidth     =   12453
   OleObjectBlob   =   "UserFormShowHelpV3.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserFormShowHelpV3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub UserForm_Initialize()
On Error Resume Next
    MultiPage1.SetFocus
    MultiPage1.Value = 0
    TextBox6.SetFocus
    TextBox6.CurLine = 0
    MultiPage1.Value = 1
    TextBox4.SetFocus
    TextBox4.CurLine = 0
    MultiPage1.Value = 2
    TextBox7.SetFocus
    TextBox7.CurLine = 0
    MultiPage1.Value = 3
    TextBox8.SetFocus
    TextBox8.CurLine = 0
    MultiPage1.Value = 4
    TextBox9.SetFocus
    TextBox9.CurLine = 0
    MultiPage1.Value = 5
    TextBox3.SetFocus
    TextBox3.CurLine = 0
    MultiPage1.Value = 6
    TextBox2.SetFocus
    TextBox2.CurLine = 0
    MultiPage1.Value = 8
    TextBox10.SetFocus
    TextBox10.CurLine = 0
    MultiPage1.Value = 10
    TextBox11.SetFocus
    TextBox11.CurLine = 0
    MultiPage1.Value = 12
    TextBox12.SetFocus
    TextBox12.CurLine = 0
    MultiPage1.Value = 15
    TextBox13.SetFocus
    TextBox13.CurLine = 0
    MultiPage1.Value = 16
    TextBox14.SetFocus
    TextBox14.CurLine = 0
    MultiPage1.Value = 17
    TextBox15.SetFocus
    TextBox15.CurLine = 0
    MultiPage1.Value = 18
    TextBox16.SetFocus
    TextBox16.CurLine = 0
    
'    MultiPage1.Value = 0
    
    MultiPage1.Value = 6
    MultiPage2.SetFocus
    MultiPage2.Value = 0
    MultiPage1.SetFocus
    MultiPage1.Value = 12
    MultiPage3.SetFocus
    MultiPage3.Value = 0
    
    MultiPage1.SetFocus
    MultiPage1.Value = 0
   
    On Error GoTo 0
End Sub
