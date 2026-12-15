VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormChartFormatsBasic 
   Caption         =   "Chart Scale Settings"
   ClientHeight    =   4125
   ClientLeft      =   42
   ClientTop       =   378
   ClientWidth     =   5285
   OleObjectBlob   =   "UserFormChartFormatsBasic.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserFormChartFormatsBasic"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private strNumberFormatX As String
Private strNumberFormatY As String
Private iDecimalsX As Integer
Private iDecimalsY As Integer
Private xMinScale As Double
Private xMaxScale As Double
Private yMinScale As Double
Private yMaxScale As Double

Private Sub CancelButton_Click()
'gh added October 2015
    gbCancel = True
    Unload Me
End Sub

Private Sub UserForm_Activate()
'gh October 2015 added error handling
On Error GoTo ErrorHandler
    Const csProc As String = "UserForm_Activate"
    Dim Obj As Object
    
    For Each Obj In Selection   'gh november 2015 this line causes error if a single chart is selected
        If TypeName(Obj) = "ChartObject" Then
            With Obj.Chart
                xMinScale = .Axes(xlCategory).MinimumScale
                xMaxScale = .Axes(xlCategory).MaximumScale
                yMinScale = .Axes(xlValue).MinimumScale
                yMaxScale = .Axes(xlValue).MaximumScale
                strNumberFormatX = .Axes(xlCategory).TickLabels.NumberFormat
                strNumberFormatY = .Axes(xlValue).TickLabels.NumberFormat
            End With
        End If
        Exit For
    Next Obj
    
    If InStr(1, strNumberFormatX, ".") = 0 Then
        iDecimalsX = 0
    Else
        iDecimalsX = Len(strNumberFormatX) - InStr(1, strNumberFormatX, ".")
    End If
    
    If InStr(1, strNumberFormatY, ".") = 0 Then
        iDecimalsY = 0
    Else
        iDecimalsY = Len(strNumberFormatY) - InStr(1, strNumberFormatY, ".")
    End If
    
    TextBoxXmin.Value = xMinScale
    TextBoxXmax.Value = xMaxScale
    TextBoxXnumFormat.Value = iDecimalsX
    TextBoxYmin.Value = yMinScale
    TextBoxYmax.Value = yMaxScale
    TextBoxYnumFormat.Value = iDecimalsY

ProcExit:
    On Error Resume Next
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    Debug.Print err.Number & ":" & err.Description
    If err.Number = 438 Then
        'not sure what's causing this error
        MsgBox "Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly
        Call CancelButton_Click
    ElseIf err.Number = -2147467259 Then 'this covers multiple errors, including min/max scale
        Resume Next
    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
        'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
    End If
    Resume ProcExit
    Resume
End Sub

Private Sub OK_Click()
    Dim Obj As Object
    Dim strNewNumberFormatX As String
    Dim strNewNumberFormatY As String
    
    xMinScale = TextBoxXmin.Value
    xMaxScale = TextBoxXmax.Value
    iDecimalsX = TextBoxXnumFormat.Value
    yMinScale = TextBoxYmin.Value
    yMaxScale = TextBoxYmax.Value
    iDecimalsY = TextBoxYnumFormat.Value
    
    If Left(strNumberFormatX, 2) = "#," Then
        If iDecimalsX = 0 Then
            strNewNumberFormatX = "#,##0"
        Else
            strNewNumberFormatX = "#,##0." & String(iDecimalsX, "0")
        End If
    End If
    If Left(strNumberFormatX, 1) = "0" Then
        If iDecimalsX = 0 Then
            strNewNumberFormatX = "0"
        Else
            strNewNumberFormatX = "0." & String(iDecimalsX, "0")
        End If
    End If
    
    If Left(strNumberFormatY, 2) = "#," Then
        If iDecimalsY = 0 Then
            strNewNumberFormatY = "#,##0"
        Else
            strNewNumberFormatY = "#,##0." & String(iDecimalsY, "0")
        End If
    End If
    If Left(strNumberFormatY, 1) = "0" Then
        If iDecimalsY = 0 Then
            strNewNumberFormatY = "0"
        Else
            strNewNumberFormatY = "0." & String(iDecimalsY, "0")
        End If
    End If
    
On Error Resume Next
    For Each Obj In Selection
        If TypeName(Obj) = "ChartObject" Then
            With Obj.Chart
                .Axes(xlCategory).MinimumScale = xMinScale
                .Axes(xlCategory).MaximumScale = xMaxScale
                .Axes(xlCategory).TickLabels.NumberFormat = strNewNumberFormatX
                .Axes(xlValue).MinimumScale = yMinScale
                .Axes(xlValue).MaximumScale = yMaxScale
                .Axes(xlValue).TickLabels.NumberFormat = strNewNumberFormatY
           End With
        End If
    Next Obj
On Error GoTo 0
Unload Me
End Sub
