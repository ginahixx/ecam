VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormSelectDaytype 
   Caption         =   "Select the Daytype"
   ClientHeight    =   3075
   ClientLeft      =   42
   ClientTop       =   378
   ClientWidth     =   2555
   OleObjectBlob   =   "UserFormSelectDaytype.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserFormSelectDaytype"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub OKbutton_Click()
    strDaytype = Me.ListBox1.Value
    Unload Me
End Sub
