VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormBenchmarkEnergyUnits 
   Caption         =   "Units of Energy Measure"
   ClientHeight    =   4320
   ClientLeft      =   42
   ClientTop       =   392
   ClientWidth     =   5194
   OleObjectBlob   =   "UserFormBenchmarkEnergyUnits.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserFormBenchmarkEnergyUnits"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CancelButton_Click()
   strMeasureDefined = "NA"
'   UserFormBenchmarkEnergyUnits.Close
      Unload Me

End Sub

Private Sub OKButton1_Click()
   Unload Me
'   UserFormBenchmarkEnergyUnits.Close
End Sub

Private Sub OptionButton1_Click()
   strMeasureDefined = "kW"
End Sub
Private Sub OptionButton2_Click()
   strMeasureDefined = "kWh"
End Sub
Private Sub OptionButton3_Click()
   strMeasureDefined = "thermsPerHour"
End Sub
Private Sub OptionButton4_Click()
   strMeasureDefined = "thermsPerDay"
End Sub
Private Sub OptionButton5_Click()
   strMeasureDefined = "therms"
End Sub
