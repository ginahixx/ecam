VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormDataDownload 
   Caption         =   "Download Temperature Data"
   ClientHeight    =   10875
   ClientLeft      =   42
   ClientTop       =   392
   ClientWidth     =   10535
   OleObjectBlob   =   "UserFormDataDownload.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserFormDataDownload"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cboDataInterval_Change()
'unhide token section if appropriate
'NOAA GHCNh downloads need no token
Call ToggleTokenSection(False)

End Sub

Private Sub cboDataType_Change()
   On Error Resume Next
'   Dim i As Integer
   '    For i = cboDataInterval.ListCount To 1 Step -1
   '        cboDataInterval.RemoveItem (i - 1)
   '    Next
    
   If cboDataType = "TMY" Then
      'cboDataInterval.AddItem gcsHourly, 0
      Call ToggleTokenSection(False)
      Call ToggleNonTMYStuff(False)
      lblSiteExtended.Caption = "Site ID"
   Else
      'cboDataInterval.AddItem gcsDaily, 0
      'cboDataInterval.AddItem gcsHourly, 1
      Call ToggleTokenSection(False)
      Call ToggleNonTMYStuff(True)
      lblSiteExtended.Caption = "First and last date available"
   End If
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdOk_Click()
'Process entries and submit request
   On Error GoTo ErrorHandler
   Const csProc As String = "cmdOk_Click"
   Dim dStart As Date
   Dim dEnd As Date
   Dim iUTCOffset As Integer
   Dim iMaxSheetLen As Integer
   Dim sInterval As String
   Dim sIntervalAbrev As String
   Dim sDataType As String
   Dim sTZ As String
   Dim bResult As Boolean
    
   If cboDataType.Value = gcsTMY Then
      bResult = ProcessTMYRequest(lstSites, txtDestSheet)
      If bResult Then
         Unload Me
      End If
      GoTo ProcExit
   End If

   iMaxSheetLen = 26
   If txtStartDate = "" Then
      Call ShowError("You must enter a start date.", vbOKOnly, "", 0)
      GoTo ProcExit
   End If
   If txtEndDate = "" Then
      Call ShowError("You must enter an end date.", vbOKOnly, "", 0)
      GoTo ProcExit
   End If

   If Len(txtDestSheet) > iMaxSheetLen Then
      Call ShowError("Please pick a shorter name for your sheet. Max characters is " & iMaxSheetLen & ".", vbOKOnly, "", 0)
      GoTo ProcExit
   End If

   dStart = Format(txtStartDate, "mm/dd/yyyy")
   dEnd = Format(txtEndDate, "mm/dd/yyyy")
   dStart = dStart - 1
   dEnd = dEnd + 2
   gsTimeZone = Me.cboTimeZone.Value
   If gsTimeZone = "" Or gsTimeZone = "TimeZone" Then 'Put in default Values
      gsTimeZone = gcsDefTimeZone
      iUTCOffset = gciDefTZOffset
   Else
      iUTCOffset = Me.cboTimeZone.Column(2)
   End If
    
   If dEnd < dStart Then
      MsgBox "The start date must be before the end date.", vbOKOnly, "Check Dates"
      GoTo ProcExit
   End If
'   sInterval = cboDataInterval.Value
        
      sInterval = "Hourly"
      sIntervalAbrev = "_Hr"
      '        If dEnd - dStart > 365 Then
      '            MsgBox "The date interval limit for daily downloads is one year.", vbOKOnly, "Reduce date iterval"
      '            GoTo ProcExit
      '        End If
      '        bResult = ProcessCDOSiteTmpRequest(lstSites, lstSites.List(lstSites.ListIndex, 1), dStart, dEnd, txtDestSheet)
      bResult = ProcessNCEIRequest(lstSites, lstSites.List(lstSites.ListIndex, 1), dStart, dEnd, txtDestSheet & sIntervalAbrev, gsTimeZone, iUTCOffset, Me.ChkDST)
      'Now change the hourly data to daily
      If bResult Then
         bResult = RollupHrToDay(txtDestSheet & sIntervalAbrev, txtDestSheet)
      End If
      If Not bResult Then
         Call ShowError("Problem downloading the data you requested. You can try again without changes or change your dates or site and try again", vbOKOnly + vbInformation, "", 0)
      Else
         Unload Me
      End If
    
ProcExit:
   On Error Resume Next
   'If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   Exit Sub

ErrorHandler:
   Debug.Print err.Number & ":" & err.Description
   'add more robust error messaging later
   If InStr(err.Description, "Type mismatch") > 0 Then 'probably date format bad
      MsgBox "It looks like maybe one of your dates isn't in the right format. Try using m/d/yyyy format.", vbOKOnly + vbInformation, "Bad Data"
      Resume ProcExit
   Else
      Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
      'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
   End If
   Resume ProcExit
   Resume

End Sub
Private Sub lblHelp_Click()
'open the help page
On Error GoTo ErrorHandler
    Dim sLink As String
    sLink = " http://www.sbwconsulting.com/ecam-faq/"
    
    ActiveWorkbook.FollowHyperlink Address:=sLink, NewWindow:=True
    Exit Sub
    
ErrorHandler:
    MsgBox "Cannot open " & sLink
End Sub

Private Sub lblTMY3_Click()
On Error GoTo ErrorHandler
    Dim sLink As String
    sLink = "https://climate.onebuilding.org/"
    
    ActiveWorkbook.FollowHyperlink Address:=sLink, NewWindow:=True
    Exit Sub
    
ErrorHandler:
    MsgBox "Cannot open " & sLink
End Sub

Private Sub lblNOAA_Click()
On Error GoTo ErrorHandler
    Dim sLink As String
    sLink = "https://www.ncei.noaa.gov/products/global-historical-climatology-network-hourly"
    
    ActiveWorkbook.FollowHyperlink Address:=sLink, NewWindow:=True
    Exit Sub
    
ErrorHandler:
    MsgBox "Cannot open " & sLink
End Sub

Private Sub lstStates_AfterUpdate()
'update sites list box
On Error GoTo ErrorHandler
    Const csProc As String = "lstStates_AfterUpdate"
    Dim wksTmp As Worksheet
    Dim rSites As Range
    Dim vArr As Variant
    Dim iFilterField As Integer
    Dim sState As String
    Dim sDataType As String
    Dim sInterval As String
    Dim bAddedSite As Boolean
    Dim blocalsuspend As Boolean

    blocalsuspend = Not gbSuspended
    If Not gbSuspended Then Call SuspendStart

    'set it up for datatype and interval
    If cboDataType = gcsTMY Then
        'code not written yet
        iFilterField = 1
        Set rSites = ThisWorkbook.Worksheets("TMYSites").Range("rTMYSites")
'    ElseIf cboDataInterval = gcsDaily Then
'        iFilterField = 10
'        Set rSites = ThisWorkbook.Worksheets("cdoSites").Range("rCDOSites")
    Else
        iFilterField = 11
        Set rSites = ThisWorkbook.Worksheets("NCDC_Sites").Range("rNCDCSites")
    End If
    'filter list
    'rSites.Parent.ShowAllData
    rSites.CurrentRegion.AutoFilter Field:=iFilterField, Criteria1:=lstStates
    rSites.SpecialCells(xlCellTypeVisible).Copy
    Set wksTmp = Worksheets.Add
    wksTmp.Range("a1").PasteSpecial (xlPasteValuesAndNumberFormats)
    vArr = wksTmp.UsedRange
    lstSites.List = vArr
    wksTmp.Delete
        
ProcExit:
    On Error Resume Next
    Set rSites = Nothing
    Set wksTmp = Nothing
    If gbSuspended And blocalsuspend Then Call SuspendEnd(csProc)
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    If InStr(err.Description, "No cells were found") > 0 Then 'no sites for that state
        MsgBox "There are no sites for that state. Try selecting another state.", vbOKOnly + vbInformation, "No Sites found"
        Resume ProcExit
    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
        'MsgBox "Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly
    End If
    Resume ProcExit
    Resume

End Sub

Private Sub UserForm_Initialize()
'set up the form
On Error GoTo ErrorHandler
    Const csProc As String = "UserForm_Initialize"
    Dim blocalsuspend As Boolean
    
    blocalsuspend = Not gbSuspended
    If Not gbSuspended Then Call SuspendStart
            
    lstStates.List = ThisWorkbook.Worksheets("TMYSites").Range("rStates").Value
    
    cboDataType.AddItem "Historical", 0
    cboDataType.AddItem gcsTMY, 1
    
'    cboDataInterval.AddItem gcsDaily, 0
'    cboDataInterval.AddItem gcsHourly, 1
    'cboDataInterval.AddItem gcsMonthly, 2
    
    Call PopulateTimeZonecbo
    
    txtDestSheet = "DataDownload"
    Call ToggleTokenSection(False)  'NOAA GHCNh downloads need no token
    'The captions stored with the form describe the retired NOAA token download and
    'NREL address; set the current ones here.
    lblInstructions.Caption = "This utility will download historical or TMY3 data. Start by selecting the type " & _
        "and interval of data you want. Pick a state, then pick a site. For historical data enter the start " & _
        "and end dates for the data you want. Historical hourly temperatures come from NOAA's Global Historical " & _
        "Climatology Network hourly data set; no token is needed. TMY3 data comes from the climate.onebuilding.org " & _
        "copy of NREL's TMY3 data set. The data will be downloaded to the sheet specified. It will create the " & _
        "sheet if it doesn't exist; it will add it to the bottom if it does."
    Label6.Caption = "If you experience continued problems you can get the data directly from these websites:"
    lblTMY3.Caption = "https://climate.onebuilding.org/"
    lblNOAA.Caption = "https://www.ncei.noaa.gov/products/global-historical-climatology-network-hourly"
    
ProcExit:
    On Error Resume Next
    If gbSuspended And blocalsuspend Then Call SuspendEnd(csProc)
    
    'If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
'    If InStr(err.Description, "No cells were found") > 0 Then 'no sites for that state
'        MsgBox "There are no sites for that state. Try selecting another state.", vbOKOnly + vbInformation, "No Sites found"
'        Resume ProcExit
'    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
'        MsgBox "Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly
'    End If
    Resume ProcExit
    Resume
    
End Sub

Public Sub ToggleTokenSection(bVisible As Boolean)
'set the visibility of the token controls to passed value
    On Error Resume Next
    txtEmail.Visible = bVisible
    lblEmail.Visible = bVisible
    cmdToken.Visible = bVisible
    txtToken.Visible = bVisible
    lblToken.Visible = bVisible
    lblTokenWebLink.Visible = bVisible
    
End Sub

Public Sub ToggleNonTMYStuff(bVisible As Boolean)
'set the visibility of the token controls to passed value
    On Error Resume Next
    txtStartDate.Visible = bVisible
    lblStartDate.Visible = bVisible
    lblEndDate.Visible = bVisible
    txtEndDate.Visible = bVisible
    lblDateBoundsFormat.Visible = bVisible
    lblInterval.Visible = bVisible
    lblTimeZone.Visible = bVisible
    cboTimeZone.Visible = bVisible
    ChkDST.Visible = bVisible
'    cboDataInterval.Visible = bVisible
    
End Sub

Public Sub PopulateTimeZonecbo()
'populate the list of time zones for the combo box
'really there isn't a better way to do this?
'On Error Resume Next
    Dim rng As Range
    Dim oCell As Range
    Dim sRng As String
    
    'Set rng = ThisWorkbook.Sheets("Lists").Range("ListTimeZones").Resize(, 1)
    Set rng = ThisWorkbook.Sheets("Lists").Range("ListTimeZones")
    'sRng = rng.Parent.Name & "!" & rng.Address
    'cboTimeZone.RowSource = sRng    'rng.Address '"=ListTimeZones"
'    For Each oCell In rng
        With Me.cboTimeZone
            .List = rng.Value
'            .AddItem oCell.Offset(, 0).Value
'            .List(.ListCount - 1, 1) = oCell.Offset(0, 1).Value
'            .List(.ListCount - 1, 2) = oCell.Offset(0, 2).Value
        End With
'    Next 'oCell
    
    Set oCell = Nothing
    Set rng = Nothing

End Sub
