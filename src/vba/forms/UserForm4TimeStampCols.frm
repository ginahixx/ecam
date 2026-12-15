VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm4TimeStampCols 
   Caption         =   "  Time Stamp Definition"
   ClientHeight    =   2385
   ClientLeft      =   42
   ClientTop       =   329
   ClientWidth     =   3885
   OleObjectBlob   =   "UserForm4TimeStampCols.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserForm4TimeStampCols"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CancelTimeStampsButton_Click()
'gh added 10/2/15
    iTimeCols = 5
    Unload Me
End Sub

'Public for Savings Estimation Automation
Public Sub OKTimeStampsButton1_Click()
    Unload UserForm4TimeStampCols
End Sub

'Public for Savings Estimation Automation
Public Sub UserForm_Activate()
    iTimeCols = 1
End Sub

Private Sub OptionButton1_Click()
    iTimeCols = 1
End Sub

Private Sub OptionButton2_Click()
    iTimeCols = 2
End Sub

'Private Sub UserForm_Deactivate()
''set iTimeCols to 5 to identify that form was closed without clicking OK
'iTimeCols = 5
'End Sub

'Private Sub UserForm_Terminate()
''set iTimeCols to 5 to identify that form was closed without clicking OK
'iTimeCols = 5
'End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then iTimeCols = 5
End Sub
