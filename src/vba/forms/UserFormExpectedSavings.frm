VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormExpectedSavings 
   Caption         =   "Input the Expected Savings"
   ClientHeight    =   2910
   ClientLeft      =   42
   ClientTop       =   378
   ClientWidth     =   5040
   OleObjectBlob   =   "UserFormExpectedSavings.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserFormExpectedSavings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CancelButton_Click()
'gh added October 2015
    gbCancel = True
    Unload Me
End Sub

Private Sub UserForm_Initialize()
   If NameExists("SavingsExpected") Then Me.TextBox_SavingsExpected.Value = Evaluate(ActiveWorkbook.Names("SavingsExpected").Value)
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
   Dim strSavingsExpected As String
   Dim sglSavingsExpected As Double
   strSavingsExpected = Me.TextBox_SavingsExpected.Value
   '   strSavingsExpected = "123,456,789,101,112"
   If Len(strSavingsExpected) > 0 Then
      strSavingsExpected = Trim(strSavingsExpected)
      Do While InStr(strSavingsExpected, ",") > 0
         strSavingsExpected = Left(strSavingsExpected, InStr(strSavingsExpected, ",") - 1) & Right(strSavingsExpected, Len(strSavingsExpected) - InStr(strSavingsExpected, ","))
      Loop
   Else
        strSavingsExpected = 0  'temporary kludge for when user cancels or doesn't enter a value
   End If
   sglSavingsExpected = 1 * strSavingsExpected
   ActiveWorkbook.Names.Add Name:="SavingsExpected", RefersToR1C1:=sglSavingsExpected
End Sub

Sub OKbutton_Click()
    Unload UserFormExpectedSavings
End Sub
