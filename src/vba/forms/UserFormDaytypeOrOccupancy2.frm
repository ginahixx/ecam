VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormDaytypeOrOccupancy2 
   Caption         =   "Model Categories"
   ClientHeight    =   4260
   ClientLeft      =   42
   ClientTop       =   378
   ClientWidth     =   4410
   OleObjectBlob   =   "UserFormDaytypeOrOccupancy2.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserFormDaytypeOrOccupancy2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CancelButton_Click()
'gh added October 2015
    gbCancel = True
    Unload Me
End Sub

'Public for Savings Estimation Automation
Public Sub DaytypesButton_Click()
    strMV_DaytypeOrOccupancy = "Dtype"
'    On Error GoTo 100
'    strMV_DaytypeOrOccupancy = Worksheets("pt1").PivotTables(1).PivotFields("Weekday").ParentField.Name
'    strMV_DaytypeOrOccupancy = "Dtyps2"
'100
'    On Error GoTo 0
    strMV_TimeBasis = "Date"
    
    ActiveWorkbook.Names.Add "mvDaytypeOrOccupancy", RefersToR1C1:=strMV_DaytypeOrOccupancy
    Unload UserFormDaytypeOrOccupancy2
End Sub
'Public for Savings Estimation Automation
Public Sub OccButton_Click()
    strMV_DaytypeOrOccupancy = "Occ"
    strMV_TimeBasis = "DateHour"
    
    ActiveWorkbook.Names.Add "mvDaytypeOrOccupancy", RefersToR1C1:=strMV_DaytypeOrOccupancy
    Unload UserFormDaytypeOrOccupancy2
End Sub
'Public for Savings Estimation Automation
Public Sub HourlyButton_Click()
'    strMV_DaytypeOrOccupancy = "Daytype"
'    On Error GoTo 100
'    strMV_DaytypeOrOccupancy = Worksheets("pt1").PivotTables(1).PivotFields("Weekday").ParentField.Name
'100
'    On Error GoTo 0
    strMV_DaytypeOrOccupancy = "Hour"
    strMV_TimeBasis = "Date"
    
    ActiveWorkbook.Names.Add "mvDaytypeOrOccupancy", RefersToR1C1:=strMV_DaytypeOrOccupancy
    Unload UserFormDaytypeOrOccupancy2
End Sub
