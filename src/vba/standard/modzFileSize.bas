Attribute VB_Name = "modzFileSize"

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

Sub DeleteDataSheet()
    Dim strTitle As String
    Dim strMsg As String
    Dim Response As String
    strTitle = "  Minimize File Size"
    strMsg = "This will delete the data from the Data worksheet.  All the data "
    strMsg = strMsg & vbCrLf & "and existing functionality will remain with the workbook and will "
    strMsg = strMsg & vbCrLf & "be saved, but it won't be in the Data worksheet."
    strMsg = strMsg & vbCrLf & vbCrLf & "This will shrink file size by up to 75%."
    strMsg = strMsg & vbCrLf & vbCrLf & "However, you won't be able to modify schedules or point definitions."
    strMsg = strMsg & vbCrLf & vbCrLf & "Do you wish to continue?"
    Response = MsgBox(strMsg, vbYesNo, strTitle)
    If Response = vbYes Then
        iRowsVer = 65528
        If Val(Application.Version) >= 12 Then
            If InCompatibilityMode = False Then iRowsVer = gclngXLMaxRows   '999990
        End If
        
        Application.DisplayAlerts = False
        Worksheets("Data").Range(Range("C6").End(xlToRight).Offset(1, 0), _
                                 Range("C" & iRowsVer).End(xlUp)).Delete
        Application.DisplayAlerts = True
    End If
End Sub
