Attribute VB_Name = "modrMVOrderSheets"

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

Sub OrderMandVsheets()
   Dim sCurrentSheet As String
   Dim WS As Worksheet
   Dim sName As String
   Dim iLen As Integer
   Dim iName As Integer
   Dim iSheetsCount As Integer
   
'   Application.ScreenUpdating = False
   
   sCurrentSheet = ActiveSheet.Name
   iSheetsCount = ActiveWorkbook.Sheets.Count

   For iName = 1 To 19
      Select Case iName
         Case 1
            sName = "LP_DOW"
         Case 2
            sName = "Daytypes"
         Case 3
            sName = "BaseBy"
         Case 4
            sName = "BaseSumry"
         Case 5
            sName = "BaseChartMatrix"
         Case 6
            sName = "MAPEBase"
         Case 7
            sName = "SavingsBy"
         Case 8
            sName = "PostBy"
         Case 9
            sName = "PostSumry"
         Case 10
            sName = "PostChartMatrix"
         Case 11
            sName = "MAPEPost"
         Case 12
            sName = "BasePostChartMatrix"
         Case 13
            sName = "TMY3daily"
         Case 14
            sName = "TMY3hourly"
         Case 15
            sName = "NrmlzBase"
         Case 16
            sName = "NrmlzPost"
         Case 17
            sName = "NrmlzAll"
         Case 18
            sName = "MVreport"
         Case 19
            sName = "PerfTracking"
      End Select

      iLen = Len(sName)
      For Each WS In ActiveWorkbook.Worksheets
         If Left(WS.Name, Len(sName)) = sName Then
            If WS.Visible = xlSheetVisible Then WS.Move Before:=Worksheets("Data")
         End If
      Next WS
   Next iName
  
   Worksheets(sCurrentSheet).Activate
   Set WS = Nothing
'   Application.ScreenUpdating = True
End Sub

Sub OrderNonMandVsheets()
   Dim sCurrentSheet As String
   Dim WS As Worksheet
   Dim sName As String
   Dim iLen As Integer
   Dim iName As Integer
   Dim iSheetsCount As Integer
   
'   Application.ScreenUpdating = False
   
   sCurrentSheet = ActiveSheet.Name
   iSheetsCount = ActiveWorkbook.Sheets.Count

   For iName = 1 To 4
      Select Case iName
         Case 1
            sName = "ptScatter"
         Case 2
            sName = "ptLP"
         Case 3
            sName = "ChartMatrix"
         Case 4
            sName = "chtHistory"
      End Select

      iLen = Len(sName)
      For Each WS In ActiveWorkbook.Worksheets
         If Left(WS.Name, Len(sName)) = sName Then
            WS.Move After:=Worksheets("Data")
         End If
      Next WS
   Next iName
  
   Worksheets(sCurrentSheet).Activate
   Set WS = Nothing
'   Application.ScreenUpdating = True
End Sub
