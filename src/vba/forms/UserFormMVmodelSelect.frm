VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormMVmodelSelect 
   Caption         =   "Choose a Model Type"
   ClientHeight    =   10215
   ClientLeft      =   119
   ClientTop       =   315
   ClientWidth     =   5159
   OleObjectBlob   =   "UserFormMVmodelSelect.frx":0000
End
Attribute VB_Name = "UserFormMVmodelSelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Dim mbScreenUpdating As Boolean

Private Sub cmdCancel_Click()
'gh added October 2015
    gbCancel = True
    Unload Me
End Sub

Private Sub UserForm_Initialize()
    Me.StartUpPosition = 0
    Me.Top = Application.Top + 10
    Me.Left = Application.Left + 23
    mbScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = True
    gbPickingModel = False
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
   Application.ScreenUpdating = mbScreenUpdating
End Sub
Private Sub cmdModelDescriptions_Click()
   Unload Me
   UserFormMVmodelMore.Show
End Sub
Public Sub cmdMeanModel_Click()  'Public for Savings Estimation Automation
   Unload Me
   Call MeanModel
End Sub
Public Sub cmd2p_Click()  'Public for Savings Estimation Automation
   Unload Me
   Call TwoP
End Sub
Public Sub cmd3pH_Click()  'Public for Savings Estimation Automation
   Unload Me
   Call ThreePheat
End Sub
Public Sub cmd3pC_Click()  'Public for Savings Estimation Automation
   Unload Me
   Call ThreePcool
End Sub
Public Sub cmd4p_Click()  'Public for Savings Estimation Automation
   Unload Me
   Call FourP
End Sub
Public Sub cmd5p_Click()  'Public for Savings Estimation Automation
   Unload Me
   Call FiveP
End Sub
Public Sub cmd6p_Click()  'Public for Savings Estimation Automation
   Unload Me
   Call SixP
End Sub
Public Sub cmd3pHzero_Click()  'Public for Savings Estimation Automation
   Unload Me
   Call ThreePHeatZero
End Sub
Public Sub cmd5pH_Click()  'Public for Savings Estimation Automation
   Unload Me
   Call FivePHeat
End Sub
Public Sub cmd5pC_Click()  'Public for Savings Estimation Automation
   Unload Me
   Call FivePCool
End Sub
Public Sub cmd5pHzero_Click()  'Public for Savings Estimation Automation
   Unload Me
   Call FivePHeatZero
End Sub
