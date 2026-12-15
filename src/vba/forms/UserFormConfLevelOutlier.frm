VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormConfLevelOutlier 
   Caption         =   " Select Desired Confidence Level"
   ClientHeight    =   3750
   ClientLeft      =   42
   ClientTop       =   329
   ClientWidth     =   3815
   OleObjectBlob   =   "UserFormConfLevelOutlier.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserFormConfLevelOutlier"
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
    If CloseMode = vbFormControlMenu Then dblConfLvlOutlier = 0.99
    Call ConfLevelOutlier
End Sub

Private Sub ConfLevelOutlier()
    ActiveWorkbook.Names.Add Name:="ConfLvlOutlier", RefersToR1C1:=dblConfLvlOutlier
    Unload UserFormConfLevelOutlier
End Sub

Private Sub OptionButton1_Click()
    dblConfLvlOutlier = 0.9999
    Call ConfLevelOutlier
End Sub
Private Sub OptionButton2_Click()
    dblConfLvlOutlier = 0.999
    Call ConfLevelOutlier
End Sub
Private Sub OptionButton3_Click()
    dblConfLvlOutlier = 0.995
    Call ConfLevelOutlier
End Sub
Private Sub OptionButton4_Click()
    dblConfLvlOutlier = 0.99
    Call ConfLevelOutlier
End Sub
Private Sub OptionButton5_Click()
    dblConfLvlOutlier = 0.98
    Call ConfLevelOutlier
End Sub
Private Sub OptionButton6_Click()
    dblConfLvlOutlier = 0.95
    Call ConfLevelOutlier
End Sub

