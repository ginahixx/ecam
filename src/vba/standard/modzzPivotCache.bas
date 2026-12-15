Attribute VB_Name = "modzzPivotCache"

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


Sub AddNewData()
'gh November 2015 added error handling and suspend
On Error GoTo ErrorHandler
    Const csProc As String = "AddNewData"
    
    Dim rngHeaders As Range
    Dim bLocalSuspend As Boolean

    bLocalSuspend = Not gbSuspended
    If Not gbSuspended Then Call SuspendStart

    If Not IsEcamWkb Then
        Call NotECAMworkbook
        GoTo ProcExit
    End If

    Worksheets("Data").Activate
    Set rngHeaders = Range(Range("C6"), Range("C6").End(xlToRight))
    ActiveWorkbook.Names.Add Name:="rngOrigHeaders", RefersTo:=rngHeaders
    ActiveWorkbook.Names("rngOrigHeaders").Visible = False
    Call IncorporateNewData
    
ProcExit:
    On Error Resume Next
    Set rngHeaders = Nothing

    If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
    Resume ProcExit
    Resume
End Sub 'AddNewData

Sub IncorporateNewData()
'   If Not gbSuspended Then Call SuspendStart

'   If SheetExists("pt1") = False Then
'      Call SetupFirstPT
'   End If
   
'   If gcbDebug = True Then Debug.Print "IncorporateNewData", "Before RefreshPrePostLabel"
   
   Call RefreshPrePostLabel
'   If gcbDebug = True Then Debug.Print "IncorporateNewData", "After RefreshPrePostLabel"
   
'   Call ChgPivotCache
'   If gcbDebug = True Then Debug.Print "IncorporateNewData", "After ChgPivotCache"
   
'   Call CheckPivotCache
'   If gcbDebug = True Then Debug.Print "IncorporateNewData", "After CheckPivotCache"
   
'   Call SuspendEnd
End Sub

Sub ChgPivotCache()
    Dim WS As Worksheet
    Dim Pt As PivotTable
    On Error Resume Next
    For Each WS In ActiveWorkbook.Worksheets
        For Each Pt In WS.PivotTables
            Pt.CacheIndex = Worksheets("pt1").PivotTables(1).CacheIndex
        Next Pt
    Next WS
'    Application.CalculateFull
End Sub

Sub CheckPivotCache()
    Dim WS As Worksheet
    Dim Pt As PivotTable
        On Error Resume Next
    For Each WS In ActiveWorkbook.Worksheets
'        WS.Activate
        If WS.Name <> "Data" Then
            For Each Pt In WS.PivotTables
                If Pt.CacheIndex <> Worksheets("pt1").PivotTables(1).CacheIndex Then
                    If Pt.PivotCache.SourceData = Worksheets("pt1").PivotTables(1).PivotCache.SourceData Then
                        WS.PivotTables(1).CacheIndex = Worksheets("pt1").PivotTables(1).CacheIndex
                    End If
                End If
            Next Pt
        End If
    Next WS
    Application.CalculateFull
End Sub

Function ShowCacheIndex(rngPT As Range) As Long
  ShowCacheIndex = rngPT.PivotTable.CacheIndex
End Function

Sub RefreshPrePostLabel()
   'Called by Sub IncorporateNewData() so that all the savings tables refresh correctly.
   'Uses Worksheets("Daytypes") to fill Daytype column with custom Daytypes
   'Calls FillBlanks
   'Calls NotECAMworkbook
   'Sub IncorporateNewData is called by Sub AddBinTemps and by Sub AddNewData()

   Dim rngNewData As Range
   Dim strNewDataCache As String
   
   Dim dblTimeStart As Double
   Dim dblTimeFinish As Double
   Dim dblTimeElapse As Double
   
   dblTimeStart = Now
   
   '   On Error Resume Next
    
   If NameExists("rngOrigHeaders") Then

      iRowsVer = 65528
      If Val(Application.Version) >= 12 Then
         If InCompatibilityMode = False Then iRowsVer = gclngXLMaxRows   '999990
      End If
        
      'Fill any blanks in the DateRng column
      Worksheets("Data").Activate
      If Not IsEmpty(Range("C7").Offset(0, 17)) Then
         Range(Range("C7"), Range("C" & iRowsVer).End(xlUp)).Offset(0, 17).Select
         Call FillBlanks
         Range("T7").Select
      End If
      
      'Add in Daytypes
      If SheetExists("Daytypes") Then
         With Worksheets("Data")
            .Range(.Range("C7").Offset(0, 10), .Range("C6").End(xlDown).Offset(0, 10)).FormulaR1C1 = "=INDEX(Daytypes!R2C2:R9C2,MATCH(RC[-1],Daytypes!R2C1:R9C1,0))"
            .Range(.Range("C7").Offset(0, 10), .Range("C6").End(xlDown).Offset(0, 10)).Formula = .Range(.Range("C7").Offset(0, 10), .Range("C6").End(xlDown).Offset(0, 10)).Value
         End With
      End If
        
      'Set range for new pivot cache
      Set rngNewData = Range(Range("C6").End(xlDown), Range("C6").End(xlToRight))
      strNewDataCache = "Data!" & rngNewData.Address
        
      'Refresh the tables!
      On Error Resume Next
      Worksheets("pt1").PivotTables("ptECAM1").ChangePivotCache ActiveWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=strNewDataCache)
      Worksheets("pt1").PivotTables("ptECAM1").SaveData = True
      Worksheets("pt1").PivotTables(1).PivotCache.MissingItemsLimit = xlMissingItemsNone
      ActiveWorkbook.RefreshAll

   Else
      Call NotECAMworkbook
   End If
   
'   dblTimeFinish = Now
'   dblTimeElapse = 86400 * (dblTimeFinish - dblTimeStart)
'   Debug.Print "RefreshPrePostLabel", dblTimeElapse, " seconds"
'
   Set rngNewData = Nothing
End Sub
