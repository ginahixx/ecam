Attribute VB_Name = "modzGHPublic"

'===========================================================================
'Copyright 2018 William E. Koran, P.E.

'Licensed under the Apache License, Version 2.0 (the "License");
'you may not use this file except in compliance with the License.
'You may obtain a copy of the License at

'    http://www.apache.org/licenses/LICENSE-2.0

'Unless required by applicable law or agreed to in writing, software
'distributed under the License is distributed on an "AS IS" BASIS,
'WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
'See the License for the specific language governing permissions and
'limitations under the License.
'===========================================================================

Option Explicit

Public gbCancel As Boolean
Public gbIsECAM As Boolean
Public gbHasModel As Boolean
Public gbMonthlyModel As Boolean
Public gbSuspended As Boolean
Public gbPickingModel As Boolean
'Public gbActiveCall As Boolean
    'For main data worksheet
Public Const gcsData As String = "Data"
    'for resampling
Public gsResampleType As String 'Average or Sum
'Public Const gcResampleAvg As String = "Avg"
'Public Const gcResampleAvgTimeWt As String = "TimeWt"
Public Const gcResampleSum As String = "Resample: Time Weighted Sum"
Public Const gcResampleInterp As String = "Resample: Interpolate Average" 'average
Public Const gcResampleNearest As String = "Resample: Fill using Nearest Prior"
Public Const gcResampleTimeWt As String = "Resample: Time Weighted Average"   'average
Public Const gcResampleNone As String = "Resample: None, nonmatch blank"    'Fill Time Match Only"
Public Const gcsTMY As String = "TMY"
Public Const gcsHourly As String = "Hourly"
Public Const gcsDaily As String = "Daily"
Public Const gcsMonthly As String = "Monthly"
Public Const gcsMeanModel As String = "1P Mean"
Public Const gcsTooManyParamsErrMsg As String = "Model has too many parameters for data. Try using a model with fewer parameters."
'For DataDownload
Public gsTimeZone As String
Public Const gcsDefTimeZone As String = "Pacific"
Public Const gciDefTZOffset As Integer = -8
'for holidays
Public Const gsHolidaySheetName As String = "HolidayList"
Public Const gsHolidayRange As String = "Holidays"
'for model negative energy flag storage
Public Const gcsAllowMdlNegName As String = "AllowNegEnergy"

Public Const gcbDebug As Boolean = False  'change to false when send out to production
Public Const gcbyteErrorDisplay As Byte = 1 '1 = msgbox, 2 = errorsheet
Public Const gclngOldXLMaxRows As Long = 65528
Public Const gclngXLMaxRows As Long = 1048576

Public Sub SuspendStart()
'suspends regular excel operations
On Error Resume Next
    'gdStart = Now()
    Application.ScreenUpdating = False
    glngCalcSetting = Application.Calculation
    lngCalcSetting = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.DisplayAlerts = False
    Application.EnableEvents = False

    gbSuspended = True

End Sub

Public Sub ResetSuspend()
   Call SuspendEnd
   Application.Calculation = xlCalculationAutomatic
End Sub

Public Sub SuspendEnd(Optional sProcedure As String)
'resumes regular excel operations
On Error Resume Next
    Application.ScreenUpdating = True
    Application.Calculation = glngCalcSetting
    Application.DisplayAlerts = True
    Application.EnableEvents = True

    'gdEnd = Now()
'    If gbDebug Or True Then
'        Debug.Print sProcedure & " Process time:" & (gdEnd - gdStart) * 1440 * 60 & " seconds"
'    End If
    gbSuspended = False
End Sub

Public Sub ShowError(sMsg As String, lSettings, sTitle As String, byteWhere As Byte, Optional sNotes As String)
'general procedure to handle error messaging.
'iWhere: 0= default controlled by global constant, 1 =dialog, 2=error sheet (not implemented yet)
On Error Resume Next
    If byteWhere = 0 Then
        byteWhere = gcbyteErrorDisplay
    End If
    If byteWhere = 1 Or True Then  'always true until other implemented
        MsgBox sMsg, lSettings, sTitle
    ElseIf byteWhere = 2 Then
        'not implemented yet
        'write to error worksheet
   End If

End Sub

Public Function IsEcamWkb() As Boolean
'check to see if the active workbook had ECAM data
'simple test now, may need to be more sophisticated.
'may be bad idea to set global flag here
     
    If SheetExists("Data") Then
        gbIsECAM = Worksheets("Data").Range("C6") = "DateTime"
        'gbIsECAM = SheetExists("pt1")  'not a good test
    Else
        gbIsECAM = False
    End If
    IsEcamWkb = gbIsECAM
    
End Function

Public Function HasModel(sName As String) As Boolean
'### What is the definitive check for model existence?
'### Should add flag at end of each modeling step
'### Base, BaseSumry, Savings, Post, PostSumry, NrmlzBase, NrmlzPost
'### But this still would not be perfect, unless the flag was reset if the worksheet was deleted.
'### Since worksheet names are used most places, continue using them here for now.
'may be bad idea to set global flag here
'    gbHasModel = NameExists("mvDaytypeOrOccupancy")
    gbHasModel = SheetExistsPartial(sName)
'    If NameExists("Data") Then
'        gbIsECAM = Worksheets("Data").Range("C6") = "DateTime"
'        'gbIsECAM = SheetExists("pt1")  'not a good test
'    Else
'        gbIsECAM = False
'    End If
    HasModel = gbHasModel
End Function

Public Sub NoModelCreated()
    Dim strMsg As String
    Dim strMsgTitle As String

    strMsg = "You must create and summarize a model before using this feature."
    strMsg = strMsg & vbCrLf & vbCrLf & "For Annual Savings, You must create and summarize both baseline and post models before using this feature."
    strMsgTitle = "Necessary model(s) not defined"
    MsgBox strMsg, , strMsgTitle
    'gbHasModel = False
End Sub

Sub ClearStatusBar()
'Application.StatusBar = "We are done!"
'Application.OnTime Now + TimeSerial(0, 0, 10), "ClearStatusBar"
    
    Application.StatusBar = False
End Sub

Public Function OrdinalSuffix(ByVal Num As Long) As String
    Dim N As Long
    Const cSfx = "stndrdthththththth" ' 2 char suffixes
    N = Num Mod 100
    If ((Abs(N) >= 10) And (Abs(N) <= 19)) _
            Or ((Abs(N) Mod 10) = 0) Then
        OrdinalSuffix = "th"
    Else
        OrdinalSuffix = Mid(cSfx, _
            ((Abs(N) Mod 10) * 2) - 1, 2)
    End If
End Function
Public Sub Test()

Dim bResult As Boolean

bResult = MVbaseline
Debug.Print "Result: " & bResult

End Sub
'snippets to spread around
''gh November 2015 added error handling and suspend
'On Error GoTo ErrorHandler
'    Const csProc As String = "AddProcName"
'
'    Dim bLocalSuspend As Boolean
'
'    bLocalSuspend = Not gbSuspended
'    If Not gbSuspended Then Call SuspendStart
'
'
'ProcExit:
'    On Error Resume Next
'
'    If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
'    Exit Sub
'
'ErrorHandler:
'    'add more robust error messaging later
'    Call ShowError("Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly, "", 0)
'    Resume ProcExit
'    Resume
'
'Dim mbScreenUpdating As Boolean
'
'    mbScreenUpdating = Application.ScreenUpdating
'    Application.ScreenUpdating = True
'
'    Application.ScreenUpdating = mbScreenUpdating
'
'ErrorHandler:
'    'add more robust error messaging later
'    If Err.Number = 1004 Then
'        MsgBox "You must be on a sheet with a chart to use this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
'    Else
'        Call ShowError("Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly, "", 0)
''        MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
'    End If
'    Resume ProcExit
'    Resume ''''
'
'    gbActiveCall
'
'
'    Else
'        gbIsECAM = True
'    End If
'
'    If Not gbIsECAM And Not gbCancel Then
'        GoTo ProcExit
'    End If
'
'    If Not gbIsECAM Then
'        GoTo ProcExit
'    End If
'
'    Call NotECAMworkbook
'
'    If Not IsEcamWkb Then
'        Call NotECAMworkbook
'        GoTo ProcExit
'    End If
'
'
''gh added November 2015
'    gbCancel = True
'    Unload Me
'
'        If gbCancel Then
'            gbCancel = False
'            GoTo ProcExit
'        End If

Public Sub SetIRowsVer()
'sets the global variable
   iRowsVer = 65528
   If Val(Val(Application.Version)) >= 12 Then
      If InCompatibilityMode = False Then iRowsVer = gclngXLMaxRows
   End If

End Sub

Public Function GetStringLocations(sStringtoSearch As String, sFind As String, ByRef arIndexes() As Integer) As Boolean
'the passed array is populated with the starting postion of all occurences of the find strign in the string to search
'returns false if no occurances are found

    Dim iMarker As Integer
    Dim iFound As Integer
    
    ReDim arIndexes(0)
    iMarker = 0
    Do While iMarker < Len(sStringtoSearch)
        iFound = InStr(iMarker + 1, sStringtoSearch, sFind)
        If iFound > 0 Then
            If Not iMarker = 0 Then
                ReDim Preserve arIndexes(UBound(arIndexes) + 1)
            End If
            arIndexes(UBound(arIndexes)) = iFound '+ iMarker
            iMarker = iFound
        Else
            iMarker = Len(sStringtoSearch)
        End If
    Loop
    
    GetStringLocations = Not arIndexes(0) = 0
        
End Function
