Attribute VB_Name = "mod3DefinePoints"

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


Sub DefinePoints()
    gbCancel = False 'in case it got left true by some other function :(
    If NameExists("rngOrigHeaders") Then
        UserForm7BldgInfo.Show
        'gh added 10-2-15 check to see if prevoius form was canceled
        If Not gbCancel Then
            UserForm1DefineEquip.Show
        Else
            gbCancel = False
        End If
        
        'Call AddNewData
    Else
        Call NotECAMworkbook
    End If
End Sub

Sub NotECAMworkbook()
    Dim strMsg As String
    Dim strMsgTitle As String

    strMsg = "You need to have previously selected your data and"
    strMsg = strMsg & vbCrLf & "have the active workbook be the workbook created by ECAM."
    strMsgTitle = "Not an ECAM workbook."
    MsgBox strMsg, , strMsgTitle
    'gh 10-2-15 added flag below
    gbIsECAM = False
End Sub

Sub CalculatedPoints()
    Call CalcTons("Chlr_ChW_TempIn", "Chlr_ChW_TempOut", "Pmp_ChW_Evap_gpm", "ChW_TempIn", "ChW_TempOut", "Pmp_ChW_Sec_gpm")
    Call Normalize
    Call StatusPoints
    Call AddStatusPoints
End Sub
