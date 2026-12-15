VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormMV_FormulasToValues 
   Caption         =   "  Convert Model Formulas to Values"
   ClientHeight    =   2970
   ClientLeft      =   42
   ClientTop       =   329
   ClientWidth     =   3514
   OleObjectBlob   =   "UserFormMV_FormulasToValues.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserFormMV_FormulasToValues"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Option Explicit
Dim mbScreenUpdating As Boolean

Private Sub Cancel_MVFV_Button_Click()
    Unload UserFormMV_FormulasToValues
End Sub

'Public for Savings Estimation Automation
Public Sub OK_MVFV_Button_Click()
    Unload UserFormMV_FormulasToValues
End Sub

'Public for Savings Estimation Automation
Public Sub UserForm_Activate()
    strMV_FormulasToValues = "Yes"
End Sub

Public Sub UserForm_Initialize()
    mbScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = True
End Sub

Public Sub OptionButton1_Click()
    strMV_FormulasToValues = "Yes"
    Unload UserFormMV_FormulasToValues
End Sub

Private Sub OptionButton2_Click()
    strMV_FormulasToValues = "No"
    Unload UserFormMV_FormulasToValues
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Set rngData = Nothing
    Application.ScreenUpdating = mbScreenUpdating
End Sub
