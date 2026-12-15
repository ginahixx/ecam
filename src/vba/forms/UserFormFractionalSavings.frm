VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormFractionalSavings 
   Caption         =   "Inputs for Fractional Savings Uncertainty"
   ClientHeight    =   3165
   ClientLeft      =   42
   ClientTop       =   378
   ClientWidth     =   5117
   OleObjectBlob   =   "UserFormFractionalSavings.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserFormFractionalSavings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CancelButton_Click()
'gh added October 2015
    gbCancel = True
    Unload Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
'    If CloseMode = vbFormControlMenu Then
'        dblFsave = 0.05
'        lng_mPoints = 365
'    End If
    
    If Right(Me.TextBoxFsave.Value, 1) = "%" Then
        dblFsave = Left(Me.TextBoxFsave.Value, Len(Me.TextBoxFsave.Value) - 1) / 100
    Else
        If IsNumeric(Me.TextBoxFsave.Value) And Me.TextBoxFsave.Value > 0 Then
            If 1 * Me.TextBoxFsave.Value < 0.5 Then
                dblFsave = 1 * Me.TextBoxFsave.Value
            Else
                dblFsave = Me.TextBoxFsave.Value / 100
            End If
        Else
            dblFsave = 0.05
        End If
    End If
    
    If IsNumeric(Me.TextBox_mPoints.Value) And Me.TextBox_mPoints.Value > 0 Then
        lng_mPoints = 1 * Me.TextBox_mPoints.Value
    Else
        lng_mPoints = 365
        If strNrmlzBillingData = "NrmlzBillingData" Then lng_mPoints = 12
    End If
    
    Call NamesFracSvgs
End Sub

Private Sub NamesFracSvgs()
    ActiveWorkbook.Names.Add Name:="Fsave", RefersToR1C1:=dblFsave
    ActiveWorkbook.Names.Add Name:="mPoints", RefersToR1C1:=lng_mPoints
End Sub

Sub OKbutton_Click()
    Unload UserFormFractionalSavings
End Sub
