Attribute VB_Name = "modrMandV1pivots"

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
Dim mbInsufficientPoints As Boolean
Public Const mciMinModelPoints As Integer = 3

Sub MVnamesDefaults()
'gh October 2015 added error handling
On Error GoTo ErrorHandler
    Const csProc As String = "MVnamesDefaults"

    iColsPerPT = Evaluate(ActiveWorkbook.Names("iColsPerPT").Value)
    ActiveWorkbook.Names.Add Name:="iRowMandVPT", RefersToR1C1:=38
    iRowMandVPT = Evaluate(ActiveWorkbook.Names("iRowMandVPT").Value)

    If NameExists("ConfLvl") Then
        dblConfLvl = Evaluate(ActiveWorkbook.Names("ConfLvl").Value)
    Else
        dblConfLvl = 0.8
        ActiveWorkbook.Names.Add Name:="ConfLvl", RefersToR1C1:=dblConfLvl
    End If
        
    If NameExists("Fsave") Then
        dblFsave = Evaluate(ActiveWorkbook.Names("Fsave").Value)
    Else
        dblFsave = 0.05
        ActiveWorkbook.Names.Add Name:="Fsave", RefersToR1C1:=dblFsave
    End If
    
    If NameExists("mPoints") Then
        lng_mPoints = Evaluate(ActiveWorkbook.Names("mPoints").Value)
    Else
        lng_mPoints = 365
        If strNrmlzBillingData = "NrmlzBillingData" Then lng_mPoints = 12
        ActiveWorkbook.Names.Add Name:="mPoints", RefersToR1C1:=lng_mPoints
    End If
ProcExit:
'    On Error Resume Next
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    Debug.Print err.Number & ":" & err.Description
    If err.Number = 1004 Then
        Call NotECAMworkbook    'this is a guess. better to make more specific error assessmetn
        'MsgBox "You must be on a sheet with a chart to use this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
'        MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
    End If
    Resume ProcExit
    Resume
End Sub

Sub MVrngCleanup()
    For iPT = 1 To nPivots
       Set rngFirstDataCell(iPT) = Nothing
       Set rngFirstRegressEqn(iPT) = Nothing
   '    Set rngRegressCalcs(iPT) = Nothing
       Set rngModeledData(iPT) = Nothing
       Set rngResids(iPT) = Nothing
       Set rngResidsNorm(iPT) = Nothing
       Set rngResidsStd(iPT) = Nothing
       Set rngUncertIntervals(iPT) = Nothing
       Set rngModelMin(iPT) = Nothing
       Set rngModelMax(iPT) = Nothing
   
       Set celChgPtLow(iPT) = Nothing
       Set celChgPtHigh(iPT) = Nothing
       Set celMinimize(iPT) = Nothing
       Set celInterceptLow(iPT) = Nothing
       Set celInterceptHigh(iPT) = Nothing
       Set celSlopeLow(iPT) = Nothing
       Set celSlopeHigh(iPT) = Nothing
    Next iPT
    Set rngData = Nothing
End Sub

Sub MVbaseAndPost()
   '   MVbaseline
   '   MVpost
   If MVbaseline = True Then
      MVpost
   Else
      MVbaseline
   End If
End Sub

Function MVbaseline(Optional strAutomate As Variant = "Manual") As Boolean
   Call MVcontrol("Base", strAutomate)
   MVbaseline = True
   Call TabColorsMandV
End Function

Function MVpost(Optional strAutomate As Variant = "Manual") As Boolean
   Call MVcontrol("Post", strAutomate)
   MVpost = True
   Call TabColorsMandV
End Function

Sub MVcontrol(strBasePost As String, Optional strAutomate As Variant = "Manual")
   'Calls MVnamesDefaults
   'Calls SelectDaytype
   'Calls DeleteDependentWorksheets
   'Calls MVpivotsPrep
   'Calls GroupedPivotItemNames
   'Calls FilterDates
   'Calls SetPrePostPageField
   'Calls CreateStaticScatterChartsFromPT
   'Calls DeleteCharts
   'Calls CreateScatterChartsFromPT
   'Calls CleanMVcharts
   'Calls SetScalesY
   'Calls SetScalesX
   'Calls AddEqns
   'Calls CreateResidualsCharts
   'Calls MVrngCleanup
   'Calls OrderMandVsheets

   'gh November 2015 added error handling
   On Error GoTo ErrorHandler
   Const csProc As String = "MVcontrol"

   Dim timeOld As Variant
   Dim sModelSheet As String
   Dim sMsg As String
   Dim wsName As Name
   Dim bDisplayAlertStatus As Boolean
   Dim blocalsuspend As Boolean
   Dim strWSname As String
    
   blocalsuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart

   If Not IsEcamWkb Then
      Call NotECAMworkbook
      GoTo ProcExit
   End If
   
   Call MVnamesDefaults

   If NameExists("strNrmlzBillingData") Then
      strNrmlzBillingData = Evaluate(ActiveWorkbook.Names("strNrmlzBillingData").Value)
   Else
      strNrmlzBillingData = "No"
      ActiveWorkbook.Names.Add "strNrmlzBillingData", RefersTo:=strNrmlzBillingData
   End If
    
   If strNrmlzBillingData = "No" Then
      If strAutomate <> "Automate" Then
         UserFormDaytypeOrOccupancy2.Show
         If gbCancel Then
            gbCancel = False
            GoTo ProcExit
         End If
      Else
         UserFormDaytypeOrOccupancy2.DaytypesButton_Click
      End If
        
      If strMV_DaytypeOrOccupancy = "Hour" Then
         Call SelectDaytype
      End If
            
      If Not GetVariables(strAutomate) Then
         GoTo ProcExit
      End If
   Else
      UserFormDaytypeOrOccupancy2.DaytypesButton_Click
   End If 'strNrmlzBillingData = "No"
   
   If gcbDebug Then Debug.Print Now()
   timeOld = Now()
   
   '  gsFuel is defined in Sub MVpivotsPrep
   Call MVpivotsPrep(strBasePost, strWSname)
   If gbCancel Then
      gbCancel = False
      GoTo ProcExit
   End If

   'Checks in case Fuel has changed from a prior analysis
   'strUseOrRate can have values of "Cons" or "Rate" for Consumption (Energy) or Demand
   If NameExists("strFuelUseOrRate") Then
      strFuelUseOrRate = Evaluate(ActiveWorkbook.Names("strFuelUseOrRate").Value)
      If Len(gsFuel) < Len(strFuelUseOrRate) And Left(strFuelUseOrRate, Len(gsFuel)) = gsFuel Then
         'Fuel has not changed; don't require input for strUseOrRate
         strUseOrRate = Right(strFuelUseOrRate, 4)
      Else
         'Fuel has changed, determine strUseOrRate
         Call UseOrRate
         If Right(strFuelUseOrRate, 3) = "ned" Then 'Undefined
            UserFormUseOrRate.Show
            If gbCancel Then
                gbCancel = False
                GoTo ProcExit
            End If
            'Save strFuelUseOrRate for later checking to avoid need for user input
            ActiveWorkbook.Names.Add Name:="strFuelUseOrRate", RefersTo:=gsFuel & strUseOrRate
         End If
      End If
   Else
      'Since strFuelUseOrRate doesn't exist, need to determine
      Call UseOrRate
      If Right(strFuelUseOrRate, 3) = "ned" Then 'Undefined
         UserFormUseOrRate.Show
        If gbCancel Then
            gbCancel = False
            GoTo ProcExit
        End If
         'Save strFuelUseOrRate for later checking to avoid need for user input
         ActiveWorkbook.Names.Add Name:="strFuelUseOrRate", RefersTo:=gsFuel & strUseOrRate
      End If
   End If

   Call MVpivots(strWSname)

   ActiveSheet.Columns("A:Z").EntireColumn.AutoFit
   ActiveSheet.Columns("H").ColumnWidth = 12.29
    
   Application.Calculate
   '    Application.Calculation = lngCalcSetting
   If gcbDebug Then Debug.Print Format(Now() - timeOld, "hh:mm:ss") & "  Regressions", Application.Calculation
   timeOld = Now
   
   Call GroupedPivotItemsName  'This re-names grouped PivotItems on all worksheets, since they only change by default on the Worksheet on which they were created.
   If gcbDebug Then Debug.Print Format(Now() - timeOld, "hh:mm:ss") & "  GroupedPivotItemsName", Application.Calculation
   timeOld = Now
   
   Call FilterDates(3)
   'SetPrePostPageField activates the worksheet specified by the first argument
   Call SetPrePostPageField(strBasePost, strBasePost & "By" & strMV_DaytypeOrOccupancy & gsFuel)  'This Filters for Baseline Data Only
   If gcbDebug Then Debug.Print Format(Now() - timeOld, "hh:mm:ss") & "  SetPrePostPageField", Application.Calculation
   timeOld = Now
   
   Call CreateScatterChartsFromPT(True)   'With the Baseline worksheet active, this creates the Scatter Charts for Baseline.
   If gcbDebug Then Debug.Print Format(Now() - timeOld, "hh:mm:ss") & "  CreateStaticScatterChartsFromPT", Application.Calculation
   timeOld = Now
    
   If mbInsufficientPoints Then    'not enough points to model
      sMsg = "There are not adequate points for the models to work. You must have at least " & mciMinModelPoints & " points in each"
      Select Case strMV_DaytypeOrOccupancy
         Case "Dtype" ', "Dtyps2"
            sMsg = sMsg & " day type. Try redefining your Day Types."
         Case "Occ"
            sMsg = sMsg & " occupancy type. Try redefining your Occupancies."
         Case "Hour"
            sMsg = sMsg & "hour. Try using data with more hours."
      End Select
        
      MsgBox sMsg, vbInformation + vbOKOnly, "Insufficient Points"
      GoTo ProcExit
   End If
   
   If Not LoopModels(strAutomate) Then
      'delete sheet because modeling failed
      sModelSheet = strBasePost & "By" & strMV_DaytypeOrOccupancy & gsFuel
      If SheetExists(sModelSheet) Then
         bDisplayAlertStatus = Application.DisplayAlerts
         Application.DisplayAlerts = False
         Worksheets(sModelSheet).Delete
         Application.DisplayAlerts = bDisplayAlertStatus
      End If
      GoTo ProcExit
   End If
    
   If gcbDebug Then Debug.Print Format(Now() - timeOld, "hh:mm:ss") & "  LoopModels", Application.Calculation
   timeOld = Now
   
   '''   Update Scatter Charts with Modeled Data
   Call DeleteCharts
   If gcbDebug Then Debug.Print Format(Now() - timeOld, "hh:mm:ss") & "  DeleteCharts", Application.Calculation
   timeOld = Now
   
   Call CreateScatterChartsFromPT(False)   'With the Baseline worksheet active, this creates the Scatter Charts for Baseline.
   If gcbDebug Then Debug.Print Format(Now() - timeOld, "hh:mm:ss") & "  CreateScatterChartsFromPT", Application.Calculation
   timeOld = Now
   
   Call CleanMVcharts
   If gcbDebug Then Debug.Print Format(Now() - timeOld, "hh:mm:ss") & "  CleanMVcharts", Application.Calculation
   timeOld = Now
   
   Call SetScalesY(strBasePost & "By" & strMV_DaytypeOrOccupancy & gsFuel)   '   This makes the y-axis scale the same on all charts on the specified worksheet.
   If gcbDebug Then Debug.Print Format(Now() - timeOld, "hh:mm:ss") & "  SetScalesY", Application.Calculation
   timeOld = Now
   
   Call SetScalesX(strBasePost & "By" & strMV_DaytypeOrOccupancy & gsFuel)   '   This makes the x-axis scale the same on all charts on the specified worksheet.
   If gcbDebug Then Debug.Print Format(Now() - timeOld, "hh:mm:ss") & "  SetScalesX", Application.Calculation
   timeOld = Now
   
   'If strNrmlzBillingData <> "NrmlzBillingData" Then Call AddEqns(ActiveSheet.Name)
   If Not gbMonthlyModel Then Call AddEqns(ActiveSheet.Name)
   If gcbDebug Then Debug.Print Format(Now() - timeOld, "hh:mm:ss") & "  AddChartEquations", Application.Calculation
   timeOld = Now
   
   Call CreateResidualsCharts
   If gcbDebug Then Debug.Print Format(Now() - timeOld, "hh:mm:ss") & "  CreateResidualsCharts", Application.Calculation
   timeOld = Now
    
    
   Call MVrngCleanup
   If gcbDebug Then Debug.Print Format(Now() - timeOld, "hh:mm:ss") & "  MVrngCleanup", Application.Calculation
   timeOld = Now
    
   Call OrderMandVsheets
   

ProcExit:
   If gbSuspended And blocalsuspend Then Call SuspendEnd(csProc)
   On Error Resume Next
   Set wsName = Nothing
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   '    If Err.Number = 1004 Then
   '        MsgBox "You must be on a sheet with a chart to use this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
   '    Else
   Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
   '        MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
   '    End If
   Resume ProcExit
   Resume
End Sub 'MVcontrol

Sub UseOrRate()
   Dim strDepVar As String

   '  Check names of defined variables for energy or demand
   If strNrmlzBillingData = "NrmlzBillingData" Then
      strUseOrRate = "Cons"  'Energy Use or Consumption, e.g. kWh
   Else
      If strAutomate <> "Automate" Or Len(strUseOrRate) < 2 Then strUseOrRate = "Undefined"
      strDepVar = rngData.Cells(1, 2).Value
      If Right(strDepVar, 3) = "_kW" Then strUseOrRate = "Rate"  'Rate of Energy Use, eg. kW, i.e. demand
      If Right(strDepVar, 4) = "_kWh" Then strUseOrRate = "Cons"  'Energy Use or Consumption, e.g. kWh
      If Right(strDepVar, 6) = "_th/hr" Then strUseOrRate = "Rate"
      If Right(strDepVar, 3) = "_th" Then strUseOrRate = "Cons"
      If Right(gsFuel, 2) = "kW" Then strUseOrRate = "Rate"
      If Right(gsFuel, 3) = "kWh" Then strUseOrRate = "Cons"
   End If
   strFuelUseOrRate = gsFuel & strUseOrRate
End Sub

Sub DeleteDependentWorksheets(strBasePost)
   Dim wsName As Name
   Dim bDisplayAlertStatus As Boolean

   bDisplayAlertStatus = Application.DisplayAlerts
   Application.DisplayAlerts = False

   If SheetExists("NrmlzAllBy" & strMV_DaytypeOrOccupancy & gsFuel) = True Then
      For Each wsName In Worksheets("NrmlzAllBy" & strMV_DaytypeOrOccupancy & gsFuel).Names
         wsName.Delete
      Next wsName
      Worksheets("NrmlzAllBy" & strMV_DaytypeOrOccupancy & gsFuel).Delete
   End If
   If SheetExists("Nrmlz" & strBasePost & "By" & strMV_DaytypeOrOccupancy & gsFuel) = True Then
      For Each wsName In Worksheets("Nrmlz" & strBasePost & "By" & strMV_DaytypeOrOccupancy & gsFuel).Names
         wsName.Delete
      Next wsName
      Worksheets("Nrmlz" & strBasePost & "By" & strMV_DaytypeOrOccupancy & gsFuel).Delete
   End If
   If SheetExists("SavingsBy" & strMV_DaytypeOrOccupancy & gsFuel) = True Then
      If strBasePost <> "Post" Then
         For Each wsName In Worksheets("SavingsBy" & strMV_DaytypeOrOccupancy & gsFuel).Names
            wsName.Delete
         Next wsName
         Worksheets("SavingsBy" & strMV_DaytypeOrOccupancy & gsFuel).Delete
      End If
   End If
   If SheetExists(strBasePost & "Sumry" & strMV_DaytypeOrOccupancy & gsFuel) = True Then
      For Each wsName In Worksheets(strBasePost & "Sumry" & strMV_DaytypeOrOccupancy & gsFuel).Names
         wsName.Delete
      Next wsName
      Worksheets(strBasePost & "Sumry" & strMV_DaytypeOrOccupancy & gsFuel).Delete
   End If
   If SheetExists("ModelsReport") Then Worksheets("ModelsReport").Delete
   
   Application.DisplayAlerts = bDisplayAlertStatus
End Sub

Sub FilterDates(iCell As Integer)
   Dim pTable As PivotTable
   Dim pfTime As PivotField
   Dim rngTimes As Range
   Dim iLng As Long
   Dim strPage

   'Application.ScreenUpdating = False

   For iPT = 1 To ActiveSheet.PivotTables.Count
      Set pTable = ActiveSheet.PivotTables(iPT)
      pTable.ManualUpdate = True
      Set pfTime = pTable.RowFields(1)

      strPage = pTable.PivotFields("DateRng").CurrentPage
      pfTime.ClearAllFilters
      pTable.PivotFields("DateRng").CurrentPage = "(All)"
      Set rngTimes = pTable.RowFields(1).DataRange.Columns(1)

      pTable.ManualUpdate = False
      For iLng = pfTime.DataRange.Cells.Count To 1 Step -1     'pfTime.PivotItems.Count To 1 Step -1
         If IsEmpty(rngTimes.Cells(iLng, iCell)) Then
            If strMV_TimeBasis = "Date" Then pfTime.PivotItems(rngTimes.Cells(iLng, 1).Value).Visible = False
            If strMV_TimeBasis = "DateHour" Then pfTime.PivotItems(Format(rngTimes.Cells(iLng, 1).Value, "m/d/yy  h AM/PM")).Visible = False
         End If
      Next iLng
      pTable.PivotFields("DateRng").CurrentPage = strPage
   Next iPT

   '   Application.ScreenUpdating = True
End Sub

Sub ChartNames()
    Dim chtObj As ChartObject
    Dim strName As String
    Dim iName As Integer
    For Each chtObj In ActiveSheet.ChartObjects
        If Left(chtObj.Name, 5) = "Chart" Then
            strName = Right(chtObj.Name, Len(chtObj.Name) - 5)
            strName = "ptECAM" & strName
            chtObj.Name = "Chart" & ActiveSheet.PivotTables(strName).PageFields(1).CurrentPage
        End If
    Next chtObj
    
End Sub

Sub MVbaseAndPostMonthly()
'gh added oct 2015 ecam and cancel check
    If Not IsEcamWkb Then
        Call NotECAMworkbook
    Else
        If MVbaselineMonthly = True Then
            MVpostMonthly
        Else
         MVbaselineMonthly
        End If
    End If
End Sub

Function MVbaselineMonthly(Optional strAutomate As Variant = "Manual") As Boolean
'gh added oct 2015 ecam and cancel check
    If Not IsEcamWkb Then
        Call NotECAMworkbook
    Else
        Call MVcontrolMonthly("Base", strAutomate)
    End If
   MVbaselineMonthly = True
End Function

Function MVpostMonthly(Optional strAutomate As Variant = "Manual") As Boolean
'gh added oct 2015 ecam and cancel check
    If Not IsEcamWkb Then
        Call NotECAMworkbook
    Else
        Call MVcontrolMonthly("Post", strAutomate)
    End If
    MVpostMonthly = True
End Function

Sub MVcontrolMonthly(strBasePost As String, Optional strAutomate As Variant = "Manual")
   'Called by MVcontrolMonthly("Base")
   'Called by MVcontrolMonthly("Post")
   
   'Calls GroupAllDaytypes
   'Calls MVbaseline
   'Calls MVpost
   'Calls MVnoMonthlyBias
   'Calls AddEqns
   'Calls OrderMandVsheets

   'gh October 2015 added error handling
   
   On Error GoTo ErrorHandler
   Const csProc As String = "MVcontrolMonthly"
    
   If Not IsEcamWkb Then
      Call NotECAMworkbook
      GoTo ProcExit
   End If

   gbMonthlyModel = True
    
   If NameExists("strNrmlzBillingData") Then
      strNrmlzBillingData = Evaluate(ActiveWorkbook.Names("strNrmlzBillingData").Value)
   Else
      strNrmlzBillingData = "NrmlzBillingData"
      ActiveWorkbook.Names.Add "strNrmlzBillingData", RefersTo:=strNrmlzBillingData
   End If
    
   On Error Resume Next
   If Not SheetExists("Daytypes") Then
      '   If IsError(Worksheets("pt1").PivotTables("ptECAM1").PivotFields("Daytypes2")) Or strMV_DaytypeOrOccupancy <> "Dtyps2" Then
      Call GroupAllDaytypes
      '      Call ListDaytypes
   Else
      strMV_TimeBasis = "Date"
   End If
   On Error GoTo ErrorHandler
    
   '    Set rngData = Union(Worksheets("Data").Range("V6"), Worksheets("Data").Range("Y6"))
   If Not GetVariables(strAutomate) Then
      GoTo ProcExit
   End If
   
   iFuels = 1
   On Error Resume Next
   iFuels = Evaluate(ActiveWorkbook.Names("iFuels").Value)
   On Error GoTo 0
   If InStr(1, rngData.Areas(rngData.Areas.Count).Cells(3 - (rngData.Areas.Count)), "per day") = 0 Then
      Set rngData = Union(rngData.Cells(1, 1), rngData.Areas(rngData.Areas.Count).Cells(3 - (rngData.Areas.Count)).Offset(0, iFuels + 1))
   End If
   
   If strBasePost = "Base" Then
      gbCancel = Not MVbaseline(strAutomate)
   Else
      gbCancel = Not MVpost(strAutomate)
   End If
   If gbCancel Then
      gbCancel = False
      GoTo ProcExit
   End If
    
   Call MVnoMonthlyBias
   Call AddEqns(ActiveSheet.Name)
   
   Call OrderMandVsheets
   
   '   If strBasePost = "Base" Then MVbaselineMonthly = True
   '   If strBasePost = "Post" Then MVpostMonthly = True
   
   gbMonthlyModel = False
ProcExit:
   On Error Resume Next

   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   '    If Err.Number = 1004 Then
   '        MsgBox "You must be on a sheet with a chart to use this feature.", vbOKOnly + vbInformation, "Improper calling of feature"
   '    Else
   Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
   '    End If
   Resume ProcExit
   Resume
    
End Sub

Sub MVnoMonthlyBias()
   'gh November 2015 added error handling
   On Error GoTo ErrorHandler
   Const csProc As String = "MVnoMonthlyBias"
   Dim WS As Worksheet
   Dim nLastRowData As Long
   Dim intSolverSolve As Integer
   Dim rngResidsSQ As Range
   Dim rngIntercept As Range
   Dim rngSlope As Range
   Dim strFuel As String
   Dim iColFuel As Integer
   Dim iColDIP As Integer
   Dim iColDiff As Integer
   Dim iColOffset As Integer
    
   'Application.ScreenUpdating = False 'gh 11/19/15
   iRowsVer = 65528
   If Val(Application.Version) >= 12 Then
      If InCompatibilityMode = False Then iRowsVer = gclngXLMaxRows   '999990
   End If
        
   Set WS = Worksheets("Data")
   With WS
      nLastRowData = 6 + .Range(.Range("C7"), .Range("C" & iRowsVer).End(xlUp)).Rows.Count
   End With
    
   nPivots = ActiveSheet.PivotTables.Count
   iFuels = 1
   On Error Resume Next
      iFuels = Evaluate(ActiveWorkbook.Names("iFuels").Value)
   On Error GoTo 0
   strFuel = Evaluate(ActiveWorkbook.Names("strFuel").Value)
'   strFuel = rngData.Areas(rngData.Areas.Count).Cells(3 - (rngData.Areas.Count)).Value
'   If InStr(1, strFuel, " ") <> 0 Then strFuel = Left(strFuel, InStr(1, strFuel, " ") - 1)
   
   With WS
      iColFuel = .Range(.Range("V6"), .Range("V6").End(xlToRight)).Find(strFuel, LookIn:=xlValues, LookAt:=xlPart).Column
'                Set c = rngHeaders.Find(strFind, LookIn:=xlValues)
      iColDIP = .Range(.Range("V6"), .Range("V6").End(xlToRight)).Find("Days in Period", LookIn:=xlValues).Column
   End With
   
   iColDiff = iColFuel - iColDIP
   If iColDiff < 0 Then
      iColOffset = iFuels - iColDiff
   Else
      iColOffset = iColDiff - (iFuels - 1)
   End If

   
   For iPT = 1 To nPivots
      Set rngFirstDataCell(iPT) = Evaluate(ActiveSheet.Names("pt" & iPT & "FirstDataCell").RefersTo)
      
      With rngFirstDataCell(iPT)
         .Offset(0, 8).Value = "Days in Period"
         .Offset(0, 9).Value = strFuel
         .Offset(0, 10).Value = strFuel & " Calc"
         .Offset(0, 11).Value = "Residual2"
         
'         Range(.Offset(1, 0), .End(xlDown)).Offset(0, 8).FormulaR1C1 = _
'            "=INDEX(Data!R7C" & iColDIP & ":R" & nLastRowData & "C" & iColDIP & ",MATCH(RC[-9],Data!R7C3:R" & nLastRowData & "C3,0))"
         .Offset(1, 8).FormulaArray = _
           "=INDEX(IF(NOT(ISBLANK(Data!R7C" & iColFuel & ":R" & nLastRowData & "C" & iColFuel & ")),Data!R7C" & iColDIP & ":R" & nLastRowData & "C" & iColDIP & ",""""),MATCH(RC[-9],IF(NOT(ISBLANK(Data!R7C" & iColFuel & ":R" & nLastRowData & "C" & iColFuel & ")),Data!R7C3:R" & nLastRowData & "C3,""""),0))"
         .Offset(1, 8).AutoFill destination:=Range(.Offset(1, 0), .End(xlDown)).Offset(0, 8)
            
'         Range(.Offset(1, 0), .End(xlDown)).Offset(0, 9).FormulaR1C1 = _
'            "=INDEX(Data!R7C" & iColFuel & ":R" & nLastRowData & "C" & iColFuel & ",MATCH(RC[-10],Data!R7C3:R" & nLastRowData & "C3,0))"
         .Offset(1, 9).FormulaArray = _
            "=INDEX(IF(NOT(ISBLANK(Data!R7C" & iColFuel & ":R90C" & iColFuel & ")),Data!R7C" & iColFuel & ":R90C" & iColFuel & ",""""),MATCH(RC[-10],IF(NOT(ISBLANK(Data!R7C" & iColFuel & ":R90C" & iColFuel & ")),Data!R7C3:R" & nLastRowData & "C3,""""),0))"
         .Offset(1, 9).AutoFill destination:=Range(.Offset(1, 0), .End(xlDown)).Offset(0, 9)
        
         Range(.Offset(1, 0), .End(xlDown)).Offset(0, 10).FormulaR1C1 = "=RC[-8]*RC[-2]"
'         Range(.Offset(1, 0), .End(xlDown)).Offset(0, 11).FormulaR1C1 = "=RC[-1]-RC[-2]"
         Range(.Offset(1, 0), .End(xlDown)).Offset(0, 11).FormulaR1C1 = "=RC[-2]-RC[-1]"
         Range(.Offset(1, 9), .End(xlDown).Offset(0, 11)).NumberFormat = "#,##0"
         
         ActiveSheet.Calculate
'         Range(.Offset(1, 8), .End(xlDown).Offset(1, 9)).Formula = Range(.Offset(1, 8), .End(xlDown).Offset(1, 9)).Value
      End With
    
      Call PT_RangeNames
    
      ActiveSheet.Names.Add "Usage" & iPT & "Month", RefersTo:="=pt" & iPT & "Field10"
      ActiveSheet.Names.Add "UsageCalc" & iPT & "Month", RefersTo:="=pt" & iPT & "Field11"  'Name created to use later in creating time-series chart
      ActiveSheet.Names.Add "Resids" & iPT & "Month", RefersTo:="=pt" & iPT & "Field12"
    
'      rngFirstDataCell(iPT).Offset(-29, 0).FormulaR1C1 = "=SUM(Resids" & iPT & "Month)/SUM(Usage" & iPT & "Month)"  'Net Determination Bias
      Set rngFirstRegressEqn(iPT) = rngFirstDataCell(iPT).Offset(-36, 0)
      rngFirstRegressEqn(iPT).Offset(7, 0).FormulaR1C1 = "=SUM(Resids" & iPT & "Month)/SUM(Usage" & iPT & "Month)"  'Net Determination Bias
    
      'Application.ScreenUpdating = True  'gh 11/19/15
      
      Set rngResidsSQ = Range("C4").Offset(0, (iPT - 1) * iColsPerPT)
      Set rngIntercept = Range("C11").Offset(0, (iPT - 1) * iColsPerPT)
      Set rngSlope = Range("C12").Offset(0, (iPT - 1) * iColsPerPT)
    
      If Abs(rngFirstDataCell(iPT).Offset(-29, 0).Value) >= 0.00005 Then
         If rngFirstDataCell(iPT).Offset(-37, 0).Value = "2p" Then
            Call SolverOptimizeWeighted2P(rngResidsSQ, rngIntercept, rngSlope)
         ElseIf rngFirstDataCell(iPT).Offset(-37, 0).Value = "1P Mean" Then
            Call SolverOptimizeWeightedMean(rngResidsSQ, rngIntercept, rngSlope)
         Else
            intSolverSolve = Application.Run("SolverSolve", True)
            'gh for some reason line above is changing the display alerts state, so reset it below
            'gh 7-13-16 also causing status bar to say "Setting Up Problem..."
            If gbSuspended Then
               Application.DisplayAlerts = False
            End If
            If intSolverSolve <= 2 Then
               Application.Run "SolverFinish", 1
            Else 'there was a problem running the solver
               Application.Run "SolverFinish", 2
               Application.StatusBar = "" 'not sure if this is needed here
            End If
            '            If intSolverSolve = 13 Then 'error in model
            '                Application.StatusBar = ""  'to clear out "Setting Up" msg from solver
            '            End If
         End If
      End If
   Next iPT
    
   ActiveSheet.Calculate
   Application.Calculate   'gh why calculate twice?

ProcExit:
'   On Error Resume Next
   'Application.ScreenUpdating = True 'gh 11/19/15
   Set rngResidsSQ = Nothing
   Set rngIntercept = Nothing
   Set rngSlope = Nothing
   Set rngData = Nothing 'added 1/16/2017 'because multi-fuel models used the old rngData when model for new Fuel was being created
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   Debug.Print "Error in " & csProc & ". " & err.Number & ":" & err.Description
   If err.Number = 13 Then 'type mismatch. Problem with model
      MsgBox "There was a problem with the chosen model.", vbOKOnly + vbInformation, "Model error"
   Else
      Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
      '        MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
   End If
   Resume ProcExit
   Resume

End Sub 'MVnoMonthlyBias

Sub SelectDaytype()
    If SheetExists("Daytypes") Then
        ActiveWorkbook.Names.Add Name:="Daytypes2", RefersTo:="=OFFSET(Daytypes!$C$1,0,0,counta(Daytypes!$C$1:$C8),1)"
        ActiveWorkbook.Names("Daytypes2").Visible = False
        'line below causing error when brought here by hourly
        UserFormSelectDaytype.ListBox1.RowSource = "Daytypes2"
        UserFormSelectDaytype.Show
    Else
        MsgBox "No daytypes defined. Organizing just by hour."
    End If
    
End Sub

Sub ChartsAgain()
    Call CreateScatterChartsFromPT
End Sub

Sub DeleteCharts()
    Dim chtObj As ChartObject
    For Each chtObj In ActiveSheet.ChartObjects
        chtObj.Delete
    Next chtObj
    Set chtObj = Nothing
End Sub

Sub CleanMVcharts()
   Dim iCol As Integer
   Dim seriesXValues As String
   Dim seriesValues As String
   '    Dim iCol As Integer
   Dim chtObj As ChartObject
   Dim rngFirst As Range
   Dim rngChtModelXVals As Range
   Dim rngChtModelYVals As Range
    
   Dim strXname As String
   Dim strYname As String
   Dim strChartTitle As String
    
   Dim xMin As Double
   Dim xMax As Double
        
   For Each chtObj In ActiveSheet.ChartObjects
      With chtObj.Chart
         Do While .SeriesCollection.Count > 6
            .SeriesCollection(.SeriesCollection.Count).Delete
         Loop
         If .SeriesCollection.Count = 6 Then .SeriesCollection(4).Delete
         .SeriesCollection(1).MarkerSize = 5
         .SeriesCollection(2).MarkerSize = 4
         .SeriesCollection(3).MarkerSize = 4
         .SeriesCollection(4).MarkerSize = 2
         .SeriesCollection(5).MarkerSize = 2
         With .SeriesCollection(4)
            .MarkerBackgroundColorIndex = chtObj.Chart.SeriesCollection(5).MarkerBackgroundColorIndex
            .MarkerForegroundColorIndex = chtObj.Chart.SeriesCollection(5).MarkerForegroundColorIndex
         End With
      End With
   Next chtObj
    
   nPivots = ActiveSheet.PivotTables.Count
    
   For nPT = 1 To nPivots
      iptName = 1 * Right(ActiveSheet.PivotTables(nPT).Name, Len(ActiveSheet.PivotTables(nPT).Name) - 6)
      iCol = ActiveSheet.PivotTables("ptECAM" & iptName).TableRange1.Cells(1, 1).Offset(0, 10).Column
      Set rngFirst = ActiveSheet.Cells(9, iCol)
        
      Set rngChtModelXVals = Range(rngFirst, rngFirst.Offset(3, 0))
      Set rngChtModelYVals = Range(rngFirst.Offset(0, 1), rngFirst.Offset(3, 1))
    
      seriesXValues = "'" & ActiveSheet.Name & "'!" & rngChtModelXVals.Address(ReferenceStyle:=xlR1C1)
      seriesValues = "'" & ActiveSheet.Name & "'!" & rngChtModelYVals.Address(ReferenceStyle:=xlR1C1)
        
      strChartTitle = Range("C36").Offset(0, (iptName - 1) * iColsPerPT).Value
        
      With ActiveSheet.ChartObjects(nPT).Chart
         .HasTitle = True
         .ChartTitle.Characters.Font.Size = 14
         .ChartTitle.Characters.Text = strChartTitle
         With .SeriesCollection(2)
            .MarkerForegroundColor = RGB(67, 131, 209)
            .MarkerBackgroundColor = RGB(67, 131, 209)
            '                .Format.Line.ForeColor.RGB = RGB(67, 131, 209)
            '                .Format.Fill.ForeColor.RGB = RGB(67, 131, 209)
         End With
         With .SeriesCollection(3)
            .MarkerBackgroundColor = RGB(86, 67, 109)
            .MarkerForegroundColor = RGB(86, 67, 109)
         End With
         With .SeriesCollection(4)
            .MarkerForegroundColor = RGB(125, 169, 223)
            .MarkerBackgroundColor = RGB(125, 169, 223)
         End With
         With .SeriesCollection(5)
            .MarkerForegroundColor = RGB(125, 169, 223)
            .MarkerBackgroundColor = RGB(125, 169, 223)
            '                .Format.Line.ForeColor.RGB = RGB(125, 169, 223)
            '                .Format.Fill.ForeColor.RGB = RGB(125, 169, 223)
         End With
         .SeriesCollection.NewSeries
         With .SeriesCollection(6)
            .ChartType = xlXYScatter
            .XValues = "=" & seriesXValues
            .Values = "=" & seriesValues
            .ChartType = xlXYScatterLinesNoMarkers
            '                .Format.Line.ForeColor.RGB = RGB(67, 131, 209)
            '                .Format.Fill.ForeColor.RGB = RGB(67, 131, 209)
            With .Border
               .Color = RGB(67, 131, 209)
               .Weight = xlMedium
               .LineStyle = xlContinuous
            End With
         End With
         .Legend.LegendEntries(6).Delete
         .Axes(xlValue).MajorTickMark = xlNone
         xMin = Range("L9").Offset(0, (nPT - 1) * iColsPerPT).Value
         xMax = Range("L12").Offset(0, (nPT - 1) * iColsPerPT).Value
         .ChartArea.Select
         Call XaxisValues(xMin, xMax)
      End With
   Next nPT
    
   Set chtObj = Nothing
   Set rngFirst = Nothing
   Set rngChtModelXVals = Nothing
   Set rngChtModelYVals = Nothing

End Sub 'CleanMVcharts

Function GetVariables(Optional strAutomate As Variant = "Manual") As Boolean
   Const csProc As String = "GetVariables"
    
   Dim rngHeaders As Range
   Dim strMsg As String
   Dim strMsgTitle As String
   Dim blocalsuspend As Boolean

   blocalsuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart

   strCurrentSheet = ActiveSheet.Name
   Worksheets("Data").Activate

   'lngCalcSetting = Application.Calculation    '*gh should this be replaced with suspend code? YES!!!*****
   'Application.Calculation = xlCalculationManual

   strCurrentSheet = ActiveSheet.Name
   Worksheets("Data").Activate
   Application.ScreenUpdating = True

   'For Savings Estimation Automation: Should not hard-code cell reference
   If strAutomate <> "Automate" Then
      UserForm9ScatterData.Show
   Else
      Set rngData = Range("V6:W6")
   End If

   If gbCancel Then
      gbCancel = False
      GoTo ProcExit
   End If
    
   If Not rngData Is Nothing Then
      Set rngHeaders = Worksheets("Data").Range(Worksheets("Data").Range("C6"), Worksheets("Data").Range("C6").End(xlToRight))
      If Intersect(rngData, rngHeaders) Is Nothing Or rngData.Rows.Count > 1 Or rngData.Cells.Count <> 2 Then
         strMsg = "Select just the headers for the points you want, not multiple rows."
         strMsg = strMsg & vbCrLf & vbCrLf & "Exactly 2 headers must be selected for M&V."
         strMsg = strMsg & vbCrLf & vbCrLf & "M&V Capability presently does not include multiple regression."
         strMsg = strMsg & vbCrLf & "Select the independent variable first, hold down the Ctrl key, "
         strMsg = strMsg & vbCrLf & "and then select the second variable."
         strMsgTitle = "Error in Point Selection"
         MsgBox strMsg, , strMsgTitle
         UserForm9ScatterData.Show
         If Not rngData Is Nothing Then
            If rngData.Rows.Count > 1 Then
               Set rngData = Nothing
               strMsgTitle = "Point Selection Error in M&V (Get Variables)"
               strMsg = "Make sure your data and selection is OK, then try again."
               strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
               MsgBox strMsg, , strMsgTitle
               'gbCancel = True
               GoTo ProcExit
            End If
         End If
      End If
   Else
      'GoTo ProcExit  'gh should this be uncommented?
   End If

   GetVariables = True
    
ProcExit:
   Application.Calculate
   'Application.Calculation = lngCalcSetting
   '    If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)

   Exit Function

ErrorHandler:
   If Intersect(rngData, rngHeaders) Is Nothing Or rngData.Rows.Count > 1 Or rngData.Cells.Count <> 2 Then
      strMsg = "Exactly 2 headers must be selected for M&V."
      strMsg = strMsg & vbCrLf & "Select the independent variable first, hold down the Ctrl key, "
      strMsg = strMsg & vbCrLf & "and then select the second variable."
      strMsg = strMsg & vbCrLf & vbCrLf & "Select only cells from the row of headings, not the column."
      strMsgTitle = "Not a valid range"
      MsgBox strMsg, , strMsgTitle
   Else
      strMsgTitle = "Unknown Error in Get Variables"
      strMsg = "Make sure your data and selection is OK, then try again."
      strMsg = strMsg & vbCrLf & "Review the ECAM documentation and make sure you have done things per the instruction."
      strMsg = strMsg & vbCrLf & "If you have persistent trouble, check where you obtained ECAM for a newer version."
      MsgBox strMsg, , strMsgTitle
   End If

   Set rngData = Nothing
   Set rngHeaders = Nothing

   Application.Calculation = lngCalcSetting
   Application.ScreenUpdating = True
End Function 'GetVariables

Sub MVpivotsPrep(strBasePost As String, strWSname)
'Calls ModelCategoryField
'Calls MVpivots
   'strBasePost can have a value of "Base" or a value of "Post"
   'gh November 2015 added error handling and suspend
   On Error GoTo ErrorHandler
   Const csProc As String = "MVpivotsPrep"
    
'   Dim strWSname As String
'   Dim strPgFld As String
   Dim blocalsuspend As Boolean
   Dim rng As Range
   Dim rngComboCats As Range
   Dim chtObj As ChartObject
   Dim iSeries As Integer
   Dim wsName As Name
   
   '***multifuel edits here
   strWSname = strBasePost & "By" & strMV_DaytypeOrOccupancy
   gsFuel = GetFuel(Len(strWSname), rngData)

   ActiveWorkbook.Names.Add "gsFuel", RefersToR1C1:=gsFuel
   strWSname = strWSname & gsFuel

   '  *** Delete Worksheets dependent on Worksheet being added and calculated herein, since they will be out of date after the new models are created.
   Call DeleteDependentWorksheets(strBasePost)
   If SheetExists(strBasePost & "By" & strMV_DaytypeOrOccupancy & gsFuel) = True Then
      For Each wsName In Worksheets(strBasePost & "By" & strMV_DaytypeOrOccupancy & gsFuel).Names
         wsName.Delete
      Next wsName
      Worksheets(strBasePost & "By" & strMV_DaytypeOrOccupancy & gsFuel).Delete
   End If

'  *** add worksheet to hold PivotTables, regression data and calculations
'  *** if worksheet with regressions existed previously, it was deleted above in this Sub MVpivotsPrep.
   Worksheets.Add
   ActiveSheet.Name = strWSname
   ActiveSheet.Rows("1:15").RowHeight = 15
    
   '    'strMV_DaytypeOrOccupancy holds either "Dtyp" (or its parent), "Occ", or "Hour" to define the PageField to vary in the PivotTables
   '    'strMV_DaytypeOrOccupancy is set by the response to UserFormDaytypeOrOccupancy
   '    'strPgFld = strMV_DaytypeOrOccupancy
   Call ModelCategoryField(strPgFld)

   On Error Resume Next
   nPivots = Worksheets("pt1").PivotTables(1).PivotFields(strPgFld).PivotItems.Count
   On Error GoTo ErrorHandler
    
   'strMV_TimeBasis is also set by the response to UserFormDaytypeOrOccupancy
   mbInsufficientPoints = False

ProcExit:
   On Error Resume Next
   '    Application.ScreenUpdating = True
   Set rng = Nothing
   Set rngComboCats = Nothing
   Set chtObj = Nothing
   
   '   If gbSuspended And bLocalSuspend Then Call SuspendEnd(csProc)
   Exit Sub

ErrorHandler:
   'add more robust error messaging later
   Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
   Resume ProcExit
   Resume
End Sub    'Regressions

Sub ModelCategoryField(strPgFld As String)
   'strMV_DaytypeOrOccupancy holds either "Dtype", "Occ", or "Hour" to define the PageField to vary in the PivotTables
   'strMV_DaytypeOrOccupancy is set by the response to UserFormDaytypeOrOccupancy
   'strPgFld = strMV_DaytypeOrOccupancy
   'Changed the above line when shortening the values of strMV_DaytypeOrOccupancy to keep formulas within the 1024 character limit for Excel 2003
    
   Dim rng As Range
   Dim rngComboCats As Range
   
   strPgFld = "ComboCats"
   Set rng = Worksheets("Data").Range(Worksheets("Data").Range("C6"), Worksheets("Data").Range("C6").End(xlToRight))
   Set rngComboCats = rng.Find("ComboCats")
    
   'Note: .PivotFields("Weekday").ParentField.name="Daytypes2" when it has been defined by daytyping
   If rngComboCats Is Nothing Then
      strPgFld = "Daytype"
      If strMV_DaytypeOrOccupancy = "Occ" Then
         strPgFld = "Occupancy"
      Else
         If strMV_DaytypeOrOccupancy = "Hour" Then
            strPgFld = "Hour"
         End If
      End If
   End If
   Set rng = Nothing
   Set rngComboCats = Nothing
End Sub
Sub ModelCategoryFieldBAK(strPgFld As String)
    'strMV_DaytypeOrOccupancy holds either "Dtyp" (or its parent), "Occ", or "Hour" to define the PageField to vary in the PivotTables
    'strMV_DaytypeOrOccupancy is set by the response to UserFormDaytypeOrOccupancy
    'strPgFld = strMV_DaytypeOrOccupancy
    'Changed the above line when shortening the values of strMV_DaytypeOrOccupancy to keep formulas within the 1024 character limit for Excel 2003
    
   Dim rng As Range
   Dim rngComboCats As Range
   
    strPgFld = "ComboCats"
    Set rng = Worksheets("Data").Range(Worksheets("Data").Range("C6"), Worksheets("Data").Range("C6").End(xlToRight))
    Set rngComboCats = rng.Find("ComboCats")
    
    'Note: .PivotFields("Weekday").ParentField.name="Daytypes2" when it has been defined by daytyping
    If rngComboCats Is Nothing Then
        strPgFld = "Daytype"
        If strMV_DaytypeOrOccupancy = "Dtyps2" Then
            strPgFld = "Daytypes2"
        Else
            If strMV_DaytypeOrOccupancy = "Occ" Then
                strPgFld = "Occupancy"
            Else
                If strMV_DaytypeOrOccupancy = "Hour" Then
                    strPgFld = "Hour"
                End If
            End If
        End If
    End If
    Set rng = Nothing
    Set rngComboCats = Nothing
End Sub

Sub MVpivots(strWS As String)
'   This sub creates nPivots (number of) PivotTables on Worksheet stWS, with strMV_TimeBasis as a RowField
'   The DataFields are pulled automatically from specific locations on Worksheet Data
On Error GoTo ErrorHandler
    Const csProc As String = "MVpivots"
    Dim wksModel As Worksheet
    Dim rngPT As Range
    Dim cel As Range
    Dim strDataField1 As String
    Dim strDataField2 As String
    Dim strDataField3 As String
    Dim strPTfirstCell As String
    Dim rng As Range
    Dim rngComboCats As Range
    Dim bErrState As Boolean

    Application.ScreenUpdating = False

    'On Error GoTo 0
    Set wksModel = Worksheets(strWS)
    wksModel.Activate

    strPTfirstCell = "B" & iRowMandVPT

    For iPT = 1 To nPivots
        Set rngPT = wksModel.Range(strPTfirstCell).Offset(0, iColsPerPT * (iPT - 1))

        Worksheets("pt1").PivotTables("ptECAM1").TableRange2.Copy
        rngPT.PasteSpecial
        rngPT.PivotTable.Name = "ptECAM" & iPT

        With wksModel.PivotTables("ptECAM" & iPT)
            .PivotFields("Date").NumberFormat = "m/d/yyyy"
            .PivotFields(strMV_TimeBasis).Orientation = xlRowField

            .DataPivotField.Caption = "Points"
            .GrandTotalName = "All Periods"

            On Error Resume Next
            .RowAxisLayout xlTabularRow
            On Error GoTo ErrorHandler
            .ColumnGrand = False
            .RowGrand = False

            On Error Resume Next
            .PivotFields("Weekday").ParentField.Subtotals = Array(False, False, False, False, False, False, False, False, False, False, False, False)
            On Error GoTo ErrorHandler
            .PivotFields("Weekday").Subtotals = Array(False, False, False, False, False, False, False, False, False, False, False, False)
            .PivotFields("Date").Subtotals = Array(False, False, False, False, False, False, False, False, False, False, False, False)

            For Each cel In rngData
               If cel.Value = rngData.Cells(1, 1).Value Or strUseOrRate = "Rate" Then
                .AddDataField .PivotFields(cel.Value), "Avg " & cel.Value, xlAverage
                .PivotFields("Avg " & cel.Value).NumberFormat = "0.0"
               Else
                .AddDataField .PivotFields(cel.Value), "Sum of " & cel.Value, xlSum
                .PivotFields("Sum of " & cel.Value).NumberFormat = "0.0"
               End If
            Next cel
            
            .DataPivotField.Orientation = xlColumnField
            .PivotFields(strPgFld).Orientation = xlPageField
            wksModel.PivotTables("ptECAM" & iPT).PivotFields(strPgFld).CurrentPage = wksModel.PivotTables("ptECAM" & iPT).PivotFields(strPgFld).PivotItems(iPT).Value
            On Error Resume Next
            If strPgFld = "Daytypes2" Then
                .PivotFields("Occupancy").ClearAllFilters
                .PivotFields("Occupancy").Orientation = xlHidden
                .PivotFields("Weekday").ClearAllFilters
                .PivotFields("Weekday").Orientation = xlHidden
            ElseIf strPgFld = "Occupancy" Then
                .PivotFields("Weekday").ClearAllFilters
                .PivotFields("Weekday").Orientation = xlHidden
            Else
                .PivotFields("Occupancy").ClearAllFilters
                .PivotFields("Occupancy").Orientation = xlHidden
            End If
            On Error GoTo 0
            If .DataBodyRange.Rows.Count < mciMinModelPoints Then
                mbInsufficientPoints = True
            End If
        End With
        Call ptPageFieldsMV(wksModel.PivotTables("ptECAM" & iPT))

    Next iPT

    Set rngPT = Nothing
    Set rng = Nothing
    Set rngComboCats = Nothing
    '    Set rngData = Nothing
    
ProcExit:
    On Error Resume Next
'    Application.ScreenUpdating = True
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    If InStr(err.Description, "PivotFields property") > 0 Then
        Call ShowError("Your field name cannot be used in a pivot table. It most likely contains illegal characters (e.g. ' or ""). Rename it and try this process again.", vbOKOnly + vbCritical, "Illegal Field Name", 0)
        gbCancel = True
    ElseIf InStr(err.Description, "PivotField class") > 0 Then
        Call AddNewData
        If Not bErrState Then
            Resume
            bErrState = True
        End If
    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
    End If
    gbCancel = True
    Resume ProcExit
    Resume
    
End Sub    'MVpivots

Sub SetPrePostPageFieldBAK(strBasePost As String, strWS As String)
    Dim rngPT As Range
    Dim iPTitem As Integer
    Dim strPTfirstCell As String
    
    Worksheets(strWS).Activate
    strPTfirstCell = "B" & iRowMandVPT
    
    For iPT = 1 To ActiveSheet.PivotTables.Count
        Set rngPT = Worksheets(strWS).Range(strPTfirstCell).Offset(0, iColsPerPT * (iPT - 1))
        
        With rngPT.PivotTable
            With .PivotFields("DateRng")
                .Orientation = xlPageField
                For iPTitem = 1 To .PivotItems.Count
                    If Left(.PivotItems(iPTitem).Name, 4) = "Base" Or Left(.PivotItems(iPTitem).Name, 4) = "Befo" Then .PivotItems(iPTitem).Position = 1
                    If Left(.PivotItems(iPTitem).Name, 4) = "Duri" Then .PivotItems(iPTitem).Position = 2
                    If Left(.PivotItems(iPTitem).Name, 4) = "Post" Or Left(.PivotItems(iPTitem).Name, 4) = "Afte" Then
                        If .PivotItems.Count >= 3 Then
                            .PivotItems(iPTitem).Position = 3
                        Else
                            .PivotItems(iPTitem).Position = 2
                        End If
                    End If
                Next iPTitem
'                If strBasePost = "Base" Then
'                    .CurrentPage = .PivotItems(1).Name
'                Else
'                    On Error Resume Next
'                    .CurrentPage = .PivotItems(2).Name
'                    .CurrentPage = .PivotItems(3).Name
'                    On Error GoTo 0
'                End If
                    On Error Resume Next
                If strBasePost = "Base" Then
                  .CurrentPage = "(All)"
                    .CurrentPage = "Baseline"
                Else
                    On Error Resume Next
                  .CurrentPage = "(All)"
                  .CurrentPage = "Post Period"
                End If
                    On Error GoTo 0
            End With
        End With
    Next iPT
    Set rngPT = Nothing
End Sub 'SetPrePostPageFieldBAK

Sub SetPrePostPageField(strBasePost As String, strWS As String)
   Dim rngPT As Range
   Dim iPTitem As Integer
   Dim strPTfirstCell As String
   Dim iPTitemCount As Integer
    
'Application.Calculation = xlCalculationManual
ActiveWorkbook.DisplayDrawingObjects = xlHide

   Worksheets(strWS).Activate
   strPTfirstCell = "B" & iRowMandVPT
    
   For iPT = 1 To ActiveSheet.PivotTables.Count
      Set rngPT = Worksheets(strWS).Range(strPTfirstCell).Offset(0, iColsPerPT * (iPT - 1))
        
                  iPTitemCount = 0
      With rngPT.PivotTable
         .ManualUpdate = True
         With .PivotFields("DateRng")
            .Orientation = xlPageField
            For iPTitem = 1 To .PivotItems.Count
               If Left(.PivotItems(iPTitem).Name, 4) = "Pre-" Then
                  iPTitemCount = iPTitemCount + 1
                  .PivotItems(iPTitem).Position = iPTitemCount
                  Exit For
               End If
            Next iPTitem
            For iPTitem = 1 To .PivotItems.Count
               If Left(.PivotItems(iPTitem).Name, 4) = "Base" Then
                  iPTitemCount = iPTitemCount + 1
                  .PivotItems(iPTitem).Position = iPTitemCount
                  Exit For
               End If
            Next iPTitem
            For iPTitem = 1 To .PivotItems.Count
               If Left(.PivotItems(iPTitem).Name, 4) = "Duri" Then
                  iPTitemCount = iPTitemCount + 1
                  .PivotItems(iPTitem).Position = iPTitemCount
                  Exit For
               End If
            Next iPTitem
            For iPTitem = 1 To .PivotItems.Count
               If Left(.PivotItems(iPTitem).Name, 4) = "Post" Then
                  iPTitemCount = iPTitemCount + 1
                  .PivotItems(iPTitem).Position = iPTitemCount
                  Exit For
               End If
            Next iPTitem
            For iPTitem = 1 To .PivotItems.Count
               If Left(.PivotItems(iPTitem).Name, 4) = "Afte" Then
                  iPTitemCount = iPTitemCount + 1
                  .PivotItems(iPTitem).Position = iPTitemCount
                  Exit For
               End If
            Next iPTitem
            
            On Error Resume Next
            If strBasePost = "Base" Then
               .CurrentPage = "(All)"
               .CurrentPage = "Baseline"
            Else
               .CurrentPage = "(All)"
               .CurrentPage = "Post Period"
            End If
            On Error GoTo 0
         End With
      End With
   Next iPT
   For iPT = 1 To ActiveSheet.PivotTables.Count
      Set rngPT = Worksheets(strWS).Range(strPTfirstCell).Offset(0, iColsPerPT * (iPT - 1))
      rngPT.PivotTable.ManualUpdate = False
   Next iPT
   
   ActiveWorkbook.DisplayDrawingObjects = xlDisplayShapes

   Set rngPT = Nothing
End Sub 'SetPrePostPageField

Sub NoBlanksInFirstDataField()
    Dim strPivItemValue As String
    Dim iCel As Integer
    Dim iPivItemCount As Integer
    Dim iPfGranularPosition As Integer
    Dim iOffset As Integer
    Dim strPfNumberFormat As String
    Dim rngEmpty As Range
    Dim pivField As PivotField
    Dim PivFieldGranular As PivotField
    
    iPivItemCount = 0
    For Each pivField In ActiveSheet.PivotTables("ptECAM1").RowFields
        If pivField.PivotItems.Count > iPivItemCount Then
            iPivItemCount = pivField.PivotItems.Count
            Set PivFieldGranular = pivField
            iPfGranularPosition = PivFieldGranular.Position
        End If
    Next pivField
    
    iOffset = 1 + ActiveSheet.PivotTables("ptECAM1").RowFields.Count - iPfGranularPosition
    
    With ActiveSheet.PivotTables("ptECAM1")
        Set rngEmpty = .RowRange.Columns(.RowFields.Count).Offset(0, 1).SpecialCells(xlCellTypeBlanks)
        For iCel = rngEmpty.Cells.Count To 1 Step -1
            If Not IsEmpty(rngEmpty.Cells(iCel, 1).Offset(0, -iOffset)) Then
                strPfNumberFormat = rngEmpty.Cells(iCel, 1).Offset(0, -iOffset).NumberFormat
                strPivItemValue = Format(rngEmpty.Cells(iCel, 1).Offset(0, -iOffset).Value, strPfNumberFormat)
                PivFieldGranular.PivotItems(strPivItemValue).Visible = False
            Else
                strPfNumberFormat = rngEmpty.Cells(iCel, 1).Offset(0, -1).NumberFormat
                strPivItemValue = Format(rngEmpty.Cells(iCel, 1).Offset(0, -1).Value, strPfNumberFormat)
                .RowFields(.RowFields.Count).PivotItems(strPivItemValue).Visible = False
            End If

        Next iCel
    End With
    Set pivField = Nothing
    Set PivFieldGranular = Nothing
    Set rngEmpty = Nothing
End Sub 'NoBlanksInFirstDataField

Sub ptPageFieldsMV(pt As PivotTable)
    Dim strStatusMsg As String
    Dim strPgFld2 As String

'    Application.ScreenUpdating = False
    On Error Resume Next

    With pt
        With .PivotFields("DateRng")
            If .Orientation = xlHidden Then .Orientation = xlPageField
        End With
        .PivotFields("DateTime").AutoSort xlDescending, "DateTime"
    
        If strMV_DaytypeOrOccupancy = "Hour" Then
            If boolPvtFldExists("Daytypes2") = "True" Then
                strPgFld2 = "Daytypes2"
            Else
                strPgFld2 = "Daytype"
            End If

            With .PivotFields(strPgFld2)
    '           .Visible = True
                If .Orientation = xlHidden Then
                    .Orientation = xlPageField
                    .CurrentPage = strDaytype
                End If
            End With
        End If
    End With
            
    On Error GoTo 0
    '    Application.ScreenUpdating = True
End Sub 'ptPageFieldsMV

Sub AddRegressionDataToScatter()
   Dim chtObj As ChartObject
   Dim WS As Worksheet
   Dim rng As Range
   '    Dim nPT As Integer
   Dim iSeries As Integer
   Dim seriesName As String
   Dim seriesValues As String
   Dim seriesXValues As String
    
   '    Application.ScreenUpdating = False
    
   iColsPerPT = Evaluate(ActiveWorkbook.Names("iColsPerPT").Value)
   iRowMandVPT = Evaluate(ActiveWorkbook.Names("iRowMandVPT").Value)
    
   Set WS = ActiveSheet
   nPivots = WS.PivotTables.Count
        
   '    For nPT = 1 To nPivots
   For nPT = 1 To 2
      '        iPTname = 1 * Right(WS.PivotTables(nPT).Name, 1)
      iptName = 1 * Right(WS.PivotTables(nPT).Name, Len(WS.PivotTables(nPT).Name) - 6)
      Set chtObj = WS.ChartObjects("Chart" & iptName)
        
      Set rng = WS.Range("G9").Offset(0, iColsPerPT * (iptName - 1))
      '        Set rng = WS.Range("D16").Offset(0, 7 * (iPTname - 1))
      With chtObj.Chart
         iSeries = .SeriesCollection.Count + 1
    
         .SeriesCollection.NewSeries
         seriesName = rng.Offset(0, 2).Address(ReferenceStyle:=xlR1C1)
         '            seriesValues = Range(rng.Offset(1, 1), rng.Offset(3, 1)).Address
         '            seriesXValues = Range(rng.Offset(1, 0), rng.Offset(3, 0)).Address
         seriesValues = Range(rng.Offset(1, 1), rng.Offset(4, 1)).Address(ReferenceStyle:=xlR1C1)
         seriesXValues = Range(rng.Offset(1, 0), rng.Offset(4, 0)).Address(ReferenceStyle:=xlR1C1)
            
         With .SeriesCollection(iSeries)
            .Values = "=" & WS.Name & "!" & seriesValues
            .XValues = "=" & WS.Name & "!" & seriesXValues
            .Name = "=" & WS.Name & "!" & seriesName
            .MarkerStyle = -4142
            .Border.Weight = xlThin
            On Error Resume Next
            With .Format.Line
               .Visible = msoTrue
               .ForeColor.RGB = RGB(192, 0, 0)
               .Weight = 0.75
            End With
            On Error GoTo 0
         End With
      End With
        
   Next nPT
    
   Range("A1").Select
    
   '    Application.ScreenUpdating = True

   Set chtObj = Nothing
   Set WS = Nothing
   Set rng = Nothing
End Sub 'AddRegressionDataToScatter

Public Function GetFuel(iPrefixLength, rRange As Range) As String
   Dim strFuel As String
   
'   If NameExists("strNrmlzBillingData") Then
'      strNrmlzBillingData = Evaluate(ActiveWorkbook.Names("strNrmlzBillingData").Value)
'   Else
'      strNrmlzBillingData = "No"
'   End If
'
   strFuel = rRange.Areas(rRange.Areas.Count).Cells(3 - (rRange.Areas.Count)).Value
   If strNrmlzBillingData = "NrmlzBillingData" And InStr(1, strFuel, " ") <> 0 Then strFuel = Left(strFuel, InStr(1, strFuel, " ") - 1)
   ActiveWorkbook.Names.Add Name:="strFuel", RefersToR1C1:=strFuel
   
   GetFuel = Left(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(strFuel, "/", ""), "\", ""), "*", ""), "[", ""), "]", ""), ":", ""), "?", ""), " ", ""), 31 - iPrefixLength)
   GetFuel = Left(GetFuel, 7)
End Function

Public Function GetNthCell(rRange As Range, lNth As Long) As Range
   Dim rCell As Range
   Dim lCount As Long
    
   For Each rCell In rRange
      lCount = lCount + 1
      If lCount = lNth Then
         Set GetNthCell = rCell
         Exit For
      End If
   Next rCell
   Set rCell = Nothing
End Function
