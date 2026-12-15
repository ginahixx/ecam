VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm11PointDefinitionDesc 
   Caption         =   "Point Descriptions"
   ClientHeight    =   12525
   ClientLeft      =   42
   ClientTop       =   378
   ClientWidth     =   19110
   OleObjectBlob   =   "UserForm11PointDefinitionDesc.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserForm11PointDefinitionDesc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Sub CloseButton_Click()
    Unload UserForm11PointDefinitionDesc
End Sub

Public Sub LoadPointDef()
    ListBox1.ColumnCount = 5
    ListBox1.ColumnWidths = "100;120;200;300;70"
'    ListBox1.List = ThisWorkbook.Sheets("PointDefinition").Range("A2:E140").Value
End Sub
