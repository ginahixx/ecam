VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormConfLevel2 
   Caption         =   " Select Desired Confidence Level"
   ClientHeight    =   4260
   ClientLeft      =   42
   ClientTop       =   329
   ClientWidth     =   3815
   OleObjectBlob   =   "UserFormConfLevel2.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserFormConfLevel2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CancelButton_Click()
'gh added October 2015
    gbCancel = True
    Unload Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then dblConfLvl = 0.8
    Call ConfLevel
End Sub

Private Sub ConfLevel()
    ActiveWorkbook.Names.Add Name:="ConfLvl", RefersToR1C1:=dblConfLvl
    Unload UserFormConfLevel2
End Sub

Private Sub OptionButton1_Click()
    dblConfLvl = 0.95
    Call ConfLevel
End Sub
Private Sub OptionButton2_Click()
    dblConfLvl = 0.9
    Call ConfLevel
End Sub
Private Sub OptionButton3_Click()
    dblConfLvl = 0.85
    Call ConfLevel
End Sub
Private Sub OptionButton4_Click()
    dblConfLvl = 0.8
    Call ConfLevel
End Sub
Private Sub OptionButton5_Click()
    dblConfLvl = 0.75
    Call ConfLevel
End Sub
Private Sub OptionButton6_Click()
    dblConfLvl = 0.7
    Call ConfLevel
End Sub
Private Sub OptionButton7_Click()
    dblConfLvl = 0.68
    Call ConfLevel
End Sub
Private Sub OptionButton8_Click()
    dblConfLvl = 0.65
    Call ConfLevel
End Sub
Private Sub OptionButton9_Click()
    dblConfLvl = 0.6
    Call ConfLevel
End Sub
Private Sub OptionButton10_Click()
    dblConfLvl = 0.5
    Call ConfLevel
End Sub

