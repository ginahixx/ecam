VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormMVmodelMore 
   Caption         =   "Choose a Model Type"
   ClientHeight    =   10215
   ClientLeft      =   28
   ClientTop       =   343
   ClientWidth     =   16100
   OleObjectBlob   =   "UserFormMVmodelMore.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserFormMVmodelMore"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub UserForm_Initialize()
    Me.StartUpPosition = 0
    Me.Top = Application.Top + 10
    Me.Left = Application.Left + 23
End Sub

Private Sub cmdModelDescriptions_Click()
'Me.Hide
Unload Me
UserFormMVmodelSelect.Show
End Sub

Private Sub CommandButton1_Click()
'Me.Hide
Unload Me
Call TwoP '(iPT)
End Sub

Private Sub CommandButton2_Click()
'Me.Hide
Unload Me
Call ThreePheat '(iPT)
End Sub

Private Sub CommandButton3_Click()
'Me.Hide
Unload Me
Call ThreePcool '(iPT)
End Sub

Private Sub CommandButton4_Click()
'Me.Hide
Unload Me
Call FourP '(iPT)
End Sub

Private Sub CommandButton5_Click()
'Me.Hide
Unload Me
Call FiveP '(iPT)
End Sub

Private Sub CommandButton6_Click()
'Me.Hide
Unload Me
Call SixP '(iPT)
End Sub
