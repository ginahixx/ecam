VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm1DefineEquip 
   Caption         =   "     Define Data by System, Equipment, and Measurement"
   ClientHeight    =   5805
   ClientLeft      =   42
   ClientTop       =   329
   ClientWidth     =   17913
   OleObjectBlob   =   "UserForm1DefineEquip.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserForm1DefineEquip"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub PointDefButton1_Click()
    UserForm11PointDefinitionDesc.LoadPointDef
    UserForm11PointDefinitionDesc.Show
End Sub
Private Sub UnmapButton1_Click()
    Worksheets("PointsList").Range("A7").Offset(ListBox1.ListIndex, 1).Value = ""
    ListBox1.RowSource = ActiveWorkbook.Names("PointsMap")
End Sub

Private Sub UserForm_Initialize()

'Additional Subsystems be added by adding Subsystems to the List in Column A in Worksheets("Subsystems"),
' and adding the additional subsystems in new columns.
'Additional Equipment can be added by adding Equipment to the lists in Worksheets("Subsystems").
'Additional Points can be added by adding Points to the lists in Worksheets("Components").

    Dim rng As Range
    Dim rng2 As Range
    Dim rngHeaders As Range

    iRowsVer = 65528
    If Val(Application.Version) >= 12 Then
        If InCompatibilityMode = False Then iRowsVer = gclngXLMaxRows   '999990
    End If
    
    SpinButton1.Value = 1
    On Error Resume Next
    SpinButton1.Value = Evaluate(ActiveWorkbook.Names("EquipID").Value)
    On Error GoTo 0

    Worksheets("Data").Activate
    With ActiveWorkbook.Worksheets("Data")
        Set rngHeaders = Range(Range("C6"), Range("C6").End(xlToRight))
    End With

    With ActiveWorkbook.Worksheets("PointsList")
        '        Set rng = .Range(.Range("A6"), .Range("A65536").End(xlUp))
        Set rng = .Range(.Range("A7"), .Range("A" & iRowsVer).End(xlUp))
        Set rng2 = .Range(rng, rng.Offset(0, 1))
    End With


    If rngHeaders.Count > Range("rngOrigHeaders").Count Then
        Range(rngHeaders.Columns(Range("rngOrigHeaders").Count + 1), _
              rngHeaders.Columns(rngHeaders.Columns.Count)).EntireColumn.Delete
    End If

    ActiveWorkbook.Names.Add Name:="PointsList", RefersTo:=rng
    ActiveWorkbook.Names.Add Name:="PointsMap", RefersTo:=rng2
    ActiveWorkbook.Names("PointsList").Visible = False
    ActiveWorkbook.Names("PointsMap").Visible = False
    ListBox1.RowSource = ActiveWorkbook.Names("PointsMap")

    With ThisWorkbook.Worksheets("subsystems")
        Set rng = .Range(.Range("A2"), .Range("A3").End(xlDown))
    End With
    ListBox2.RowSource = rng.Address(external:=True)

    On Error Resume Next
    ListBox1.ListIndex = Evaluate(ActiveWorkbook.Names("PointIndex").Value)
    ListBox2.ListIndex = Evaluate(ActiveWorkbook.Names("SubsystemIndex").Value)
    ListBox3.ListIndex = Evaluate(ActiveWorkbook.Names("ComponentIndex").Value)
    ListBox4.ListIndex = Evaluate(ActiveWorkbook.Names("MeasureIndex").Value)
    On Error GoTo 0

    If ListBox1.ListIndex = -1 Or ListBox2.ListIndex = -1 Then
        ListBox3.RowSource = ""
        ListBox4.RowSource = ""
    End If
    If ListBox3.ListIndex = -1 Then
        ListBox4.RowSource = ""
    End If

    Set rng = Nothing
    Set rng2 = Nothing
End Sub

Private Sub ListBox2_Change()
    If ListBox2.ListIndex = -1 Then
        ListBox3.RowSource = ""
        ListBox4.RowSource = ""
        Exit Sub
    End If
    ActiveWorkbook.Names.Add Name:="PointIndex", RefersTo:=ListBox1.ListIndex
    ActiveWorkbook.Names.Add Name:="SubsystemIndex", RefersTo:=ListBox2.ListIndex
    '    ActiveWorkbook.Names.Add Name:="Subsystem", RefersTo:=ListBox2.ListIndex
    ActiveWorkbook.Names("PointIndex").Visible = False
    ActiveWorkbook.Names("SubsystemIndex").Visible = False

    With ThisWorkbook.Worksheets("subsystems")
        Set rng = .Range(.Range("C1").Offset(1, ListBox2.ListIndex), _
                         .Range("C1").Offset(65535, ListBox2.ListIndex).End(xlUp))
    End With
    ListBox3.RowSource = rng.Address(external:=True)
End Sub

Private Sub ListBox3_Change()
    Dim intComponent As Integer

    If ListBox2.ListIndex = -1 Then
        ListBox4.RowSource = ""
        Exit Sub
    End If
    
    On Error Resume Next
    ActiveWorkbook.Names.Add Name:="Component", RefersTo:=ListBox3.Value
    ActiveWorkbook.Names.Add Name:="ComponentIndex", RefersTo:=ListBox3.ListIndex
    ActiveWorkbook.Names("Component").Visible = False
    ActiveWorkbook.Names("ComponentIndex").Visible = False
    On Error GoTo 0

    With ThisWorkbook.Worksheets("Components")
        intComponent = 1
        On Error Resume Next
        intComponent = Application.WorksheetFunction.Match(ListBox3.Value, .Range("A1:Z1"), 0)
        On Error GoTo 0
        Set rng = .Range(.Range("A1").Offset(1, intComponent - 1), _
                         .Range("A1").Offset(65535, intComponent - 1).End(xlUp))
    End With

    ListBox4.RowSource = rng.Address(external:=True)
End Sub

Private Sub SpinButton1_change()
'ActiveWorkbook.Names("EquipID").Value = SpinButton1.Value
    ActiveWorkbook.Names.Add Name:="EquipID", RefersTo:=SpinButton1.Value
    ActiveWorkbook.Names("EquipID").Visible = False
    TextBox1.Value = SpinButton1.Value
End Sub

Private Sub NextPtButton1_Click()
    Dim strLeft As String
    Dim strRight As String
    Dim str As String

    On Error Resume Next
    ActiveWorkbook.Names.Add Name:="MeasureIndex", RefersTo:=ListBox4.ListIndex
    ActiveWorkbook.Names("MeasureIndex").Visible = False

    strLeft = Left(ListBox4.Value, InStrRev(ListBox4.Value, "_") - 1)
    strRight = Right(ListBox4.Value, 1 + Len(ListBox4.Value) - InStrRev(ListBox4.Value, "_"))
    str = strLeft & SpinButton1.Value & strRight

    Worksheets("PointsList").Range("A7").Offset(ListBox1.ListIndex, 1).Value = str

    ListBox1.RowSource = ActiveWorkbook.Names("PointsMap")
    On Error GoTo 0
End Sub

Private Sub DoneButton1_Click()
    Dim strLeft As String
    Dim strRight As String
    Dim str As String

    On Error Resume Next
    ActiveWorkbook.Names.Add Name:="MeasureIndex", RefersTo:=ListBox4.ListIndex
    ActiveWorkbook.Names("MeasureIndex").Visible = False

    strLeft = Left(ListBox4.Value, InStrRev(ListBox4.Value, "_") - 1)
    strRight = Right(ListBox4.Value, 1 + Len(ListBox4.Value) - InStrRev(ListBox4.Value, "_"))
    str = strLeft & SpinButton1.Value & strRight

    Worksheets("PointsList").Range("A7").Offset(ListBox1.ListIndex, 1).Value = str

    ListBox1.RowSource = ActiveWorkbook.Names("PointsMap")
    On Error GoTo ErrorHandler
    ActiveWorkbook.Names.Add Name:="PointIndex", RefersTo:=ListBox1.ListIndex
    ActiveWorkbook.Names("PointIndex").Visible = False
    '    UserForm1DefineEquip.Hide
    Unload UserForm1DefineEquip
    Call ReplaceNames
    Call CalculatedPoints
    Call AddNewData
Exit Sub
    
ErrorHandler:
        Application.Calculation = xlAutomatic 'lngCalcSetting
        Application.ScreenUpdating = True
        strMsgTitle = "Unknown Error in Defining Names."
        strMsg = "Review the ECAM documentation and make sure you have followed the instructions."
        strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
        MsgBox strMsg, , strMsgTitle
End Sub

Private Sub CancelButton1_Click()
'    UserForm1DefineEquip.Hide
    Unload UserForm1DefineEquip
End Sub

Private Sub HelpButton1_Click()
    Application.ScreenUpdating = False
'    Unload UserForm1DefineEquip
    UserForm1DefineEquip.Hide
    Worksheets("System Diagram").Visible = True
    Worksheets("System Diagram").Activate
    Application.ScreenUpdating = True
End Sub

