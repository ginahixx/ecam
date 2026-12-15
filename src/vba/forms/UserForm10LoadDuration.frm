VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm10LoadDuration 
   Caption         =   "Input the Parameters for the Load Duration Chart"
   ClientHeight    =   3300
   ClientLeft      =   42
   ClientTop       =   434
   ClientWidth     =   7924
   OleObjectBlob   =   "UserForm10LoadDuration.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserForm10LoadDuration"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim dblMin As Double
Dim dblMax As Double
Dim dbl01 As Double
Dim dbl99 As Double
Dim strValue01 As String
Dim strValue99 As String

Private Sub CancelButton_Click()
'gh added October 2015
    gbCancel = True
    Unload Me

End Sub

Private Sub UserForm_Initialize()
Dim rngRowsData As Range
Dim iLastRow As Long

iLastRow = ActiveSheet.Rows.Count

On Error Resume Next
ActiveSheet.PivotTables("ptECAM1").RowFields(1).LabelRange.Ungroup
On Error GoTo 0

'Set rngRowsData = Range("pt" & iPTname & "Field0Category")
Set rngRowsData = Range(rngData.Offset(1, 0), rngData.Cells(iLastRow - rngData.Row(), 1).Offset.End(xlUp))
dbl01 = Application.WorksheetFunction.Percentile(rngRowsData, 0.01)
dbl99 = Application.WorksheetFunction.Percentile(rngRowsData, 0.99)

strValue01 = " 1st Percentile value in data shown is " & vbCrLf & "   " & Left(dbl01, 8)
strValue99 = "99th Percentile value in data shown is " & vbCrLf & "   " & Left(dbl99, 8)

Label4.Caption = strValue01
Label5.Caption = strValue99
Label6.Caption = "Default Width of Interval is " & vbCrLf & "  5"
End Sub

Private Sub OK_Click()
    Dim dblMinValue As Double
    Dim dblMaxValue As Double
    Dim dblIntervalWidth As Double

    If TextBox1.Value = "" Then
        dblMinValue = dbl01
    Else
        dblMinValue = TextBox1.Value
    End If
    
    If TextBox2.Value = "" Then
        dblMaxValue = dbl99
    Else
        dblMaxValue = TextBox2.Value
    End If
    
    If TextBox3.Value = "" Then
        dblIntervalWidth = 5
    Else
        dblIntervalWidth = TextBox3.Value
    End If
    
    Unload UserForm10LoadDuration
    
    Call GroupPTField(dblMinValue, dblMaxValue, dblIntervalWidth)
    
End Sub
