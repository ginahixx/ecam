VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormUseOrRate 
   Caption         =   "Consumption or Demand"
   ClientHeight    =   4980
   ClientLeft      =   42
   ClientTop       =   378
   ClientWidth     =   4410
   OleObjectBlob   =   "UserFormUseOrRate.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserFormUseOrRate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CancelButton_Click()
    gbCancel = True
    Unload Me
End Sub

Public Sub DemandButton_Click()
    strUseOrRate = "Rate"
'    ActiveWorkbook.Names.Add "strUseOrRate", RefersToR1C1:=strUseOrRate
    Unload UserFormUseOrRate
End Sub

Public Sub UseButton_Click()
    strUseOrRate = "Cons"
'    ActiveWorkbook.Names.Add "strUseOrRate", RefersToR1C1:=strUseOrRate
    Unload UserFormUseOrRate
End Sub

Private Sub UserForm_Initialize()
'gsFuel = "Meter 1 kW"
   Label1.Caption = "Does " & """" & gsFuel & """" & " represent Consumption, or Rate of Consumption, over the time interval used in the Data worksheet?"
End Sub
