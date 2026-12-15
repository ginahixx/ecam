Attribute VB_Name = "modHelp"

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

Sub ShowHelp()
    UserFormShowHelp.Show
End Sub

Public Sub OpenOnlineHelp()
'open the help page
On Error GoTo ErrorHandler
    Dim sLink As String
    sLink = "http://www.sbwconsulting.com/ecam/"
    
    ActiveWorkbook.FollowHyperlink Address:=sLink, NewWindow:=True
    Exit Sub
    
ErrorHandler:
    MsgBox "Cannot open " & sLink

End Sub
