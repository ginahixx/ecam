Attribute VB_Name = "a_NOTICE_AboutECAM"
Sub AboutECAM()
'===========================================================================
'Conceived and developed by Bill Koran
'Santiago Martin Rodriguez-Anderson provided additional programming and engineering expertise for version 5."
'Gina Hicks addressed challenging feature requests in versions 5 and 6, and made ECAM more robust.  Bugs are mine; fixes are hers."
'Jon Peltier (peltiertech.com) efficiently developed the initial version 6 ECAM UI ribbon and advised us on modifications."
'===========================================================================

   Dim strMsg As String
   Dim strTitle As String

   strMsg = "Energy Charting and Metrics ""(ECAM)"""
   strMsg = strMsg & vbCrLf & vbCrLf & "Copyright 2018 William E. Koran, P.E."
   
   strMsg = strMsg & vbCrLf & vbCrLf & "Licensed under the Apache License, Version 2.0 (the ""License""); "
   strMsg = strMsg & vbCrLf & "you may not use this file except in compliance with the License. "
   strMsg = strMsg & vbCrLf & "You may obtain a copy of the License at"
   
   strMsg = strMsg & vbCrLf & vbCrLf & "    http://www.apache.org/licenses/LICENSE-2.0"
   
   strMsg = strMsg & vbCrLf & vbCrLf & "Unless required by applicable law or agreed to in writing, software"
   strMsg = strMsg & vbCrLf & "distributed under the License is distributed on an ""AS IS"" BASIS,"
   strMsg = strMsg & vbCrLf & "WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied."
   strMsg = strMsg & vbCrLf & "See the License for the specific language governing permissions and"
   strMsg = strMsg & vbCrLf & "limitations under the License."
   strMsg = strMsg & vbCrLf & vbCrLf & "Modules under this license also have the above text."
   strMsg = strMsg & vbCrLf & "A few modules are under other licenses or Copyright holders or unlicensed."
   strMsg = strMsg & vbCrLf & vbCrLf & vbCrLf
   
   strTitle = "ECAM License"
   MsgBox strMsg, , strTitle
   
   strMsg = "Energy Charting and Metrics ""(ECAM)"""
   '***next line changed to not use saved date
   'strMsg = strMsg & ThisWorkbook.Name & ", " & Format(ThisWorkbook.BuiltinDocumentProperties("Last Save Time"), "mm/dd/yyyy") & vbCrLf & vbCrLf
   strMsg = strMsg & vbCrLf & ThisWorkbook.Name & ", January 6, 2023" & vbCrLf & vbCrLf
   strMsg = strMsg & "SBW Consulting, Inc." & vbCrLf & vbCrLf
   strMsg = strMsg & "With funding from"
   strMsg = strMsg & vbCrLf & vbCrLf & "• Bonneville Power Administration,"
   strMsg = strMsg & vbCrLf & "• The Northwest Energy Efficiency Alliance,"
   strMsg = strMsg & vbCrLf & "• Pacific Northwest National Laboratory,"
   strMsg = strMsg & vbCrLf & "• New Buildings Institute,"
   strMsg = strMsg & vbCrLf & "      and"
   strMsg = strMsg & vbCrLf & "• The California Energy Commission, Public Interest Energy Research "
   strMsg = strMsg & vbCrLf & "  (through the California Commissioning Collaborative)"
   strMsg = strMsg & vbCrLf & vbCrLf & vbCrLf & "Conceived and developed by Bill Koran"
   strMsg = strMsg & vbCrLf & vbCrLf & "Santiago Martin Rodriguez-Anderson provided additional programming and engineering expertise for version 5."
   strMsg = strMsg & vbCrLf & vbCrLf & "A special thanks to Gina Hicks, who used her superior skills to address challenging feature requests in versions 5 and 6, and make ECAM more robust.  Bugs are mine; fixes are hers."
   strMsg = strMsg & vbCrLf & vbCrLf & "Also thanks to Jon Peltier (peltiertech.com) who efficiently developed the initial version 6 ECAM UI ribbon and advised us on modifications."

   strTitle = "About ECAM"
   MsgBox strMsg, , strTitle
End Sub
