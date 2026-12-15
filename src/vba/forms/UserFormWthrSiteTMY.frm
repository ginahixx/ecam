VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormWthrSiteTMY 
   Caption         =   "Input the Weather Station Name"
   ClientHeight    =   2700
   ClientLeft      =   28
   ClientTop       =   273
   ClientWidth     =   5040
   OleObjectBlob   =   "UserFormWthrSiteTMY.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserFormWthrSiteTMY"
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
   If NameExists("strWthrSiteTMY") Then Me.TextBox_WthrSite.Value = Evaluate(ActiveWorkbook.Names("strWthrSiteTMY").Value)
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    strWthrSiteTMY = Me.TextBox_WthrSite.Value
    If Len(strWthrSiteTMY) > 0 Then
        ActiveWorkbook.Names.Add Name:="strWthrSiteTMY", RefersToR1C1:=strWthrSiteTMY
    End If
End Sub

Sub OKbutton_Click()
    Unload UserFormWthrSiteTMY
End Sub
