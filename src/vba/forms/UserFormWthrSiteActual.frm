VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormWthrSiteActual 
   Caption         =   "Input the Weather Station Name"
   ClientHeight    =   2745
   ClientLeft      =   42
   ClientTop       =   378
   ClientWidth     =   5040
   OleObjectBlob   =   "UserFormWthrSiteActual.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserFormWthrSiteActual"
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
   If NameExists("strWthrSiteActual") Then Me.TextBox_WthrSite.Value = Evaluate(ActiveWorkbook.Names("strWthrSiteActual").Value)
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    strWthrSiteActual = Me.TextBox_WthrSite.Value
    If Len(strWthrSiteActual) > 0 Then
        ActiveWorkbook.Names.Add Name:="strWthrSiteActual", RefersToR1C1:=strWthrSiteActual
    End If
End Sub

Sub OKbutton_Click()
    Unload UserFormWthrSiteActual
End Sub
