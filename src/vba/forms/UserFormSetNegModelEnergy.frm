VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormSetNegModelEnergy 
   Caption         =   "Allow Negative Modeled Energy"
   ClientHeight    =   3000
   ClientLeft      =   119
   ClientTop       =   462
   ClientWidth     =   5264
   OleObjectBlob   =   "UserFormSetNegModelEnergy.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserFormSetNegModelEnergy"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CancelButton_Click()
    'gbCancel = True
    Unload Me
End Sub

Private Sub UserForm_Initialize()
   If NameExists(gcsAllowMdlNegName) Then Me.chkNegEnergy.Value = Evaluate(ActiveWorkbook.Names(gcsAllowMdlNegName).Value)
End Sub

Sub OKbutton_Click()
    ActiveWorkbook.Names.Add Name:=gcsAllowMdlNegName, RefersToR1C1:=Me.chkNegEnergy.Value
    Unload Me
End Sub

