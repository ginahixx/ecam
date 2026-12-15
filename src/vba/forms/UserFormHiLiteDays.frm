VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormHiLiteDays 
   Caption         =   "Number of Recent Days to Highlight"
   ClientHeight    =   4530
   ClientLeft      =   42
   ClientTop       =   392
   ClientWidth     =   4711
   OleObjectBlob   =   "UserFormHiLiteDays.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserFormHiLiteDays"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub OKbutton_Click()
   If IsNumeric(TextBox1.Value) Then
      iDaysToHiLite = Int(TextBox1.Value)
      Call DaysToHiLite
   Else
      MsgBox "That is not a valid input for the number of days to highlight. Please enter an integer number of days.", , "Invalid Data"
   End If
End Sub

Private Sub CancelButton_Click()
    gbCancel = True
    Unload Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
   If CloseMode = vbFormControlMenu Then
      If Not NameExists("iDaysToHiLite") Then iDaysToHiLite = 14
'      Call DaysToHiLite
   End If
End Sub

Private Sub DaysToHiLite()
    Unload UserFormHiLiteDays
    ActiveWorkbook.Names.Add Name:="iDaysToHiLite", RefersToR1C1:=iDaysToHiLite
    Call ScatterHighlightV2(True)
End Sub

Private Sub OptionButton1_Click()
    iDaysToHiLite = 1
    Call DaysToHiLite
End Sub
Private Sub OptionButton2_Click()
    iDaysToHiLite = 2
    Call DaysToHiLite
End Sub
Private Sub OptionButton3_Click()
    iDaysToHiLite = 3
    Call DaysToHiLite
End Sub
Private Sub OptionButton4_Click()
    iDaysToHiLite = 4
    Call DaysToHiLite
End Sub
Private Sub OptionButton5_Click()
    iDaysToHiLite = 5
    Call DaysToHiLite
End Sub
Private Sub OptionButton6_Click()
    iDaysToHiLite = 6
    Call DaysToHiLite
End Sub
Private Sub OptionButton7_Click()
    iDaysToHiLite = 7
    Call DaysToHiLite
End Sub
Private Sub OptionButton8_Click()
    iDaysToHiLite = 14
    Call DaysToHiLite
End Sub
Private Sub OptionButton9_Click()
    iDaysToHiLite = 21
    Call DaysToHiLite
End Sub
Private Sub OptionButton10_Click()
    iDaysToHiLite = 28
    Call DaysToHiLite
End Sub
Private Sub OptionButton11_Click()
    iDaysToHiLite = 30
    Call DaysToHiLite
End Sub
Private Sub OptionButton12_Click()
    iDaysToHiLite = 60
    Call DaysToHiLite
End Sub
Private Sub OptionButton13_Click()
    iDaysToHiLite = 90
    Call DaysToHiLite
End Sub
Private Sub OptionButton14_Click()
    iDaysToHiLite = 120
    Call DaysToHiLite
End Sub
Private Sub OptionButton15_Click()
    iDaysToHiLite = 180
    Call DaysToHiLite
End Sub
Private Sub OptionButton16_Click()
    iDaysToHiLite = 365
    Call DaysToHiLite
End Sub
