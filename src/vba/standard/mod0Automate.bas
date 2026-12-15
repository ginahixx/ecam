Attribute VB_Name = "mod0Automate"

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

Sub ReadFilesForAutomation()
   Dim FilePicker As FileDialog
   Dim iFileSelected As Integer
   '   Dim strFileName As String
   Dim i As Integer

   Set FilePicker = Application.FileDialog(msoFileDialogFilePicker)
   With FilePicker
      .InitialView = msoFileDialogViewDetails
      'allow multiple file selection
      .AllowMultiSelect = True
      .Title = "Select the files to process to estimate energy savings using ECAM"
   End With

   iFileSelected = FilePicker.Show
   If iFileSelected = -1 Then
      'open each of the files chosen
      For i = 1 To FilePicker.SelectedItems.Count
         Workbooks.Open FilePicker.SelectedItems(i)
         strSourceDataFileName = ActiveWorkbook.Name
         If NameExists("ECAMinputFileForAutomation") Then
            Call Automate
            Application.DisplayAlerts = False 'Allow overwriting of files with same name
            ActiveWorkbook.SaveAs "ECAMoutput-" & Left(strSourceDataFileName, InStr(strSourceDataFileName, ".") - 1), FileFormat:=52
            ActiveWorkbook.Close
            Application.DisplayAlerts = True
         End If
         Workbooks(strSourceDataFileName).Close SaveChanges:=False
      Next i
   End If
   
   Set FilePicker = Nothing
End Sub

Sub TestAutomate()
   strSourceDataFileName = "InputForAutomatedMandVmonthly.xlsx"
   Call Automate
End Sub

Sub Automate()
   Dim strRngDataResample As String
   Dim intModelInterval As Integer
   Dim intDataInterval As Integer
   
   strAutomate = "Automate"
    
   Workbooks(strSourceDataFileName).Activate
   Worksheets("ECAMautomationInputs").Activate
      
   If Range("G2").Value = 0 Or Abs(Range("E3").Value - Range("E2").Value) < 7.1 Or Range("K2") <> "Monthly" Then
      strNrmlzBillingData = "No"
   Else
      strNrmlzBillingData = "NrmlzBillingData"
   End If
    
   If SheetExists("DataChecks") Then
      Worksheets("DataChecks").Activate
      Call DeleteWorksheetNames
      Application.DisplayAlerts = False
      Worksheets("DataChecks").Delete
   End If
   If SheetExists("Resample") Then
      Worksheets("Resample").Activate
      Call DeleteWorksheetNames
      Application.DisplayAlerts = False
      Worksheets("Resample").Delete
   End If
   If SheetExists("wsPtsList") Then
      Worksheets("wsPtsList").Activate
      Call DeleteWorksheetNames
      Application.DisplayAlerts = False
      Worksheets("wsPtsList").Delete
   End If
   If SheetExists("ResampleMonthly") Then
      Worksheets("ResampleMonthly").Activate
      Call DeleteWorksheetNames
      Application.DisplayAlerts = False
      Worksheets("ResampleMonthly").Delete
   End If
   If SheetExists("ECAMmonthlyInputs") Then
      Worksheets("ECAMmonthlyInputs").Activate
      Call DeleteWorksheetNames
      Application.DisplayAlerts = False
      Worksheets("ECAMmonthlyInputs").Delete
   End If
   Application.DisplayAlerts = True

   If strNrmlzBillingData = "NrmlzBillingData" Then
      strRngDataResample = Range("C1:G1").Address
      Call MonthlyColumnsReOrder
      '      UserFormResamplingMonthly.RefEdit1.Value = strRngDataResample
      '      UserFormResamplingMonthly.OKresampleRng_Click
      Call ResampleMonthlyStart(strAutomate)
      Call SelectBillingData(strAutomate)
   Else
      strRngDataResample = Range("C1:F1").Address
      intModelInterval = 60
      If Range("K2").Value = "Daily" Then intModelInterval = 1440
      intDataInterval = Round(1440 * (Range("C3").Value - Range("C2").Value), 0)
      UserFormResampling1InputHdrs.RefEdit1.Value = strRngDataResample
      UserFormResampling1InputHdrs.OKresampleRng_Click
      UserFormResampling2.TextBox2.Value = intModelInterval
      
      UserFormResampling2.ListBox2.Selected(0) = True
      UserFormResampling2.ListBox2.Selected(1) = True
      UserFormResampling2.IntervalButton_Click
      UserFormResampling2.ListBox3.Selected(0) = True
      If intModelInterval = 1440 And Abs(intDataInterval - intModelInterval) = 0 Then
         UserFormResampling2.PriorTimeButton_Click
      Else
         UserFormResampling2.TimeWtAverageButton_Click
      End If
      
      UserFormResampling2.ListBox3.Selected(1) = True
      If intModelInterval = 1440 And Abs(intDataInterval - intModelInterval) = 0 Then
         UserFormResampling2.PriorTimeButton_Click
      Else
         UserFormResampling2.TimeWtAverageButton_Click
      End If
      
      UserFormResampling2.TextBox1.Value = 180
      UserFormResampling2.TextBox2.Value = intModelInterval
      
      UserFormResampling2.OKbutton_Click
      Call SelectData(strAutomate)
   End If
   
   If strNrmlzBillingData <> "NrmlzBillingData" Then
      'Create Load Profile by Day and Evaluate Daytypes
      Call DaytypingAuto
      Worksheets("Data").Activate
      '   Associate Model Types with Daytypes
      Call ModelTypeAuto
   Else
      Call DaytypeAutoMonthly
   End If

   'Define whether dependent variable is energy consumption or rate of energy consumption, e.g. kWh or kW
   strUseOrRate = Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("H2").Value
   
   'Define project dates
   Call CreatePrePostDates(strAutomate)
   If strNrmlzBillingData <> "NrmlzBillingData" Then
      If Right(Range("W6"), 3) <> "_th" And Right(Range("W6"), 5) <> "th/hr" And Left(Range("W6"), 6) <> "therms" And Left(Range("W6"), 6) <> "Therms" Then
         Call OutliersAuto
      End If
   End If
   
   'Define confidence level for savings estimates
   If Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("J2") > 0.49 And Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("J2") < 0.99 Then
      ActiveWorkbook.Names.Add Name:="ConfLvl", RefersTo:=Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("J2").Value
   Else
      ActiveWorkbook.Names.Add Name:="ConfLvl", RefersTo:=0.8
   End If
   
   'Read weather site names
   If Len(Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("O2").Value) > 1 Then
      ActiveWorkbook.Names.Add Name:="strWthrSiteActual", RefersTo:=Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("O2").Value
   End If
   If Len(Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("O2").Value) > 1 Then
      ActiveWorkbook.Names.Add Name:="strWthrSiteTMY", RefersTo:=Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("P2").Value
   End If
   
   'Define whether models are Daily, or Hourly or non-Monthly models
   If strNrmlzBillingData <> "NrmlzBillingData" Then
      If Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("K2") = "Hourly" Then
         strMV_DaytypeOrOccupancy = "Occ"
         strMV_TimeBasis = "DateHour"
      Else
         strMV_DaytypeOrOccupancy = "Dtype"
         strMV_TimeBasis = "Date"
      End If
      ActiveWorkbook.Names.Add "mvDaytypeOrOccupancy", RefersToR1C1:=strMV_DaytypeOrOccupancy
   Else
      Call DaytypeAutoMonthly
   End If
   
   'Copy expected savings
   ActiveWorkbook.Names.Add Name:="SavingsExpected", RefersTo:=Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("R2").Value
      
   'If models are Hourly, then Copy and Paste Hourtypes or ComboCats if present
   If strMV_DaytypeOrOccupancy = "Occ" Then
      If Len(Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("N2").Value) > 1 And Len(Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range("N3").Value) > 1 Then
         Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs").Range(Range("N2"), Range("N2").End(xlDown)).Copy
         Range("P7").PasteSpecial
      End If
   End If
   
   'Create Baseline Models
   If strNrmlzBillingData <> "NrmlzBillingData" Then
      Call MVbaseline(strAutomate)
      Call MAPEbase(strAutomate)
   Else
      Call MVbaselineMonthly(strAutomate)
   End If
   
   'Evaluate Savings for post period: modrMandVsavings.Savings()
   If strNrmlzBillingData <> "NrmlzBillingData" Then
      Call Savings(strAutomate)
   Else
      Call SavingsMonthly(strAutomate)
   End If
   Call MAPEbase(strAutomate)
    
   'Annualize savings using TMY3 weather: modrMandV_TMY3.
   If strNrmlzBillingData <> "NrmlzBillingData" Then
      Call MVpost(strAutomate)
      Call PrepTMY3data(strAutomate)
      Call SavingsAnnual(strAutomate)
   Else
      Call MVpostMonthly(strAutomate)
      Call PrepTMY3data(strAutomate)
      Call SavingsAnnualMonthly(strAutomate)
   End If
   Call MAPEpost(strAutomate)
   
   'Prepare MVreport
   Call SaveModelsAndSavings
   
   'Order Worksheets
   Call OrderMandVsheets
    
End Sub 'Automate

Sub MonthlyColumnsReOrder()
   Dim WS1 As Worksheet

   Set WS1 = ActiveSheet
   Worksheets.Add
   ActiveSheet.Name = "ECAMmonthlyInputs"
   WS1.UsedRange.Copy
   Range("A1").PasteSpecial
   Columns("E:G").Cut
   Columns("C:C").Insert shift:=xlToRight
   
   Set WS1 = Nothing
End Sub

Sub ModelTypeAuto()
   'Copied from DaytypingAuto
   'ModelTypes are either read from a file, or,
   'if ModelTypes in file are blank, ModelTypes will be created automatically.
   'For use only with full automation, reading data from a file so that
   'the dependent variable is known.
   Dim iDtype As Integer
   Dim iDtypeCount As Integer
   Dim rngModelTypes As Range
   
   Const csProc As String = "ModelTypeAuto"
   '   strAutomate = "Automate"

   '   Dim wbECAM As Workbook
   Dim wsECAMinputs As Worksheet

   '   Set wbECAM = ActiveWorkbook
   Set wsECAMinputs = Workbooks(strSourceDataFileName).Worksheets("ECAMautomationInputs")
   
   'Baseline ModelTypes
   If Len(wsECAMinputs.Range("M2")) > 1 Then
      Set rngModelTypes = wsECAMinputs.Range(wsECAMinputs.Range("M2"), wsECAMinputs.Range("M50").End(xlUp))
      rngModelTypes.Replace What:="P", Replacement:="p", LookAt:=xlPart
      rngModelTypes.Replace What:="c", Replacement:="C", LookAt:=xlPart
      rngModelTypes.Replace What:="h", Replacement:="H", LookAt:=xlPart
      rngModelTypes.Replace What:="zero", Replacement:="zero", LookAt:=xlPart
      rngModelTypes.Copy
      Worksheets("Daytypes").Range("D1").PasteSpecial
   Else
      With Worksheets("Daytypes")
         iDtypeCount = .Range(.Range("C1"), .Range("C10").End(xlUp)).Cells.Count
         For iDtype = 1 To iDtypeCount
            If .Range("C1").Offset(iDtype - 1).Value <> "Holiday" Then
               .Range("D1").Offset(iDtype - 1).Value = "4p"
            Else
               .Range("D1").Offset(iDtype - 1).Value = "1p"
            End If
         Next iDtype
      End With
   End If
   
   'Post ModelTypes
   If Len(wsECAMinputs.Range("N2")) > 1 Then
      Set rngModelTypes = wsECAMinputs.Range(wsECAMinputs.Range("N2"), wsECAMinputs.Range("N50").End(xlUp))
      rngModelTypes.Replace What:="P", Replacement:="p", LookAt:=xlPart
      rngModelTypes.Replace What:="c", Replacement:="C", LookAt:=xlPart
      rngModelTypes.Replace What:="h", Replacement:="H", LookAt:=xlPart
      rngModelTypes.Replace What:="zero", Replacement:="zero", LookAt:=xlPart
      rngModelTypes.Copy
      Worksheets("Daytypes").Range("E1").PasteSpecial
   Else
      With Worksheets("Daytypes")
         iDtypeCount = .Range(.Range("C1"), .Range("C10").End(xlUp)).Cells.Count
         For iDtype = 1 To iDtypeCount
            If .Range("C1").Offset(iDtype - 1).Value <> "Holiday" Then
               .Range("E1").Offset(iDtype - 1).Value = "4p"
            Else
               .Range("E1").Offset(iDtype - 1).Value = "1p"
            End If
         Next iDtype
      End With
   End If
End Sub 'ModelTypeAuto

Sub OutliersAuto()
   Dim cel As Range
   Dim wsQC As Worksheet
   Dim rngDateTimes As Range
   Dim var As Variant
   Dim celFound As Range
   
'   strSourceDataFileName = "InputMockupForAutomated4.xlsx"

   Set wsQC = Workbooks(strSourceDataFileName).Worksheets("DataChecks")
   Set rngDateTimes = Worksheets("Data").Range(Worksheets("Data").Range("C7"), Worksheets("Data").Range("C1048576").End(xlUp))
   
   If wsQC.Range("A6").Value > 32000 Then
      For Each cel In wsQC.Range(wsQC.Range("A6"), wsQC.Range("A1048576").End(xlUp)).Cells
         Set celFound = Application.WorksheetFunction.Index(rngDateTimes, Application.WorksheetFunction.Match(cel, rngDateTimes))
         If Not celFound Is Nothing Then celFound.Offset(0, 17).Value = "Outlier"
      Next cel
   End If
   If wsQC.Range("B6").Value > 32000 Then
      For Each cel In wsQC.Range(wsQC.Range("B6"), wsQC.Range("B1048576").End(xlUp)).Cells
         Set celFound = Application.WorksheetFunction.Index(rngDateTimes, Application.WorksheetFunction.Match(cel, rngDateTimes))
         If Not celFound Is Nothing Then celFound.Offset(0, 17).Value = "Outlier"
      Next cel
   End If
   If wsQC.Range("D6").Value > 32000 Then
      For Each cel In wsQC.Range(wsQC.Range("D6"), wsQC.Range("D1048576").End(xlUp)).Cells
         Set celFound = Application.WorksheetFunction.Index(rngDateTimes, Application.WorksheetFunction.Match(cel, rngDateTimes))
         If Not celFound Is Nothing Then celFound.Offset(0, 17).Value = "Outlier"
      Next cel
   End If
   If wsQC.Range("E6").Value > 32000 Then
      For Each cel In wsQC.Range(wsQC.Range("E6"), wsQC.Range("E1048576").End(xlUp)).Cells
         Set celFound = Application.WorksheetFunction.Index(rngDateTimes, Application.WorksheetFunction.Match(cel, rngDateTimes))
         If Not celFound Is Nothing Then celFound.Offset(0, 17).Value = "Outlier"
      Next cel
   End If
   If wsQC.Range("G6").Value > 32000 Then
      For Each cel In wsQC.Range(wsQC.Range("G6"), wsQC.Range("G1048576").End(xlUp)).Cells
         Set celFound = Application.WorksheetFunction.Index(rngDateTimes, Application.WorksheetFunction.Match(cel, rngDateTimes))
         If Not celFound Is Nothing Then celFound.Offset(0, 17).Value = "Outlier"
      Next cel
   End If
   If wsQC.Range("H6").Value > 32000 Then
      For Each cel In wsQC.Range(wsQC.Range("H6"), wsQC.Range("H1048576").End(xlUp)).Cells
         Set celFound = Application.WorksheetFunction.Index(rngDateTimes, Application.WorksheetFunction.Match(cel, rngDateTimes))
         If Not celFound Is Nothing Then celFound.Offset(0, 17).Value = "Outlier"
      Next cel
   End If
   If wsQC.Range("J6").Value > 32000 Then
      For Each cel In wsQC.Range(wsQC.Range("J6"), wsQC.Range("J1048576").End(xlUp)).Cells
         Set celFound = Application.WorksheetFunction.Index(rngDateTimes, Application.WorksheetFunction.Match(cel, rngDateTimes))
         If Not celFound Is Nothing Then celFound.Offset(0, 17).Value = "Outlier"
      Next cel
   End If
   If wsQC.Range("K6").Value > 32000 Then
      For Each cel In wsQC.Range(wsQC.Range("K6"), wsQC.Range("K1048576").End(xlUp)).Cells
         Set celFound = Application.WorksheetFunction.Index(rngDateTimes, Application.WorksheetFunction.Match(cel, rngDateTimes))
         If Not celFound Is Nothing Then celFound.Offset(0, 17).Value = "Outlier"
      Next cel
   End If
   
   Call AddNewData
   
   Set cel = Nothing
   Set wsQC = Nothing
   Set rngDateTimes = Nothing
End Sub

Function UsedRangeAddress()
   Dim rng1 As Range
   Set rng1 = RealUsedRange
   UsedRangeAddress = rng1.Address
   'If Rng1 Is Nothing Then
   '    MsgBox "There is no used range, the worksheet is empty."
   'Else
   '    MsgBox "The real used range is: " & Rng1.Address
   'End If
   Set rng1 = Nothing
End Function
 
Public Function RealUsedRange() As Range
     
   Dim FirstRow        As Long
   Dim LastRow         As Long
   Dim FirstColumn     As Integer
   Dim LastColumn      As Integer
     
   On Error Resume Next
     
   FirstRow = Cells.Find(What:="*", After:=Range("IV65536"), LookIn:=xlValues, LookAt:= _
      xlPart, SearchOrder:=xlByRows, SearchDirection:=xlNext).Row
     
   FirstColumn = Cells.Find(What:="*", After:=Range("IV65536"), LookIn:=xlValues, LookAt:= _
      xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlNext).Column
     
   LastRow = Cells.Find(What:="*", After:=Range("A1"), LookIn:=xlValues, LookAt:= _
      xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
     
   LastColumn = Cells.Find(What:="*", After:=Range("A1"), LookIn:=xlValues, LookAt:= _
      xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious).Column
     
   Set RealUsedRange = Range(Cells(FirstRow, FirstColumn), Cells(LastRow, LastColumn))
     
   On Error GoTo 0
     
End Function
