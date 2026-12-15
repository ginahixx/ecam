Attribute VB_Name = "modrModelsReport"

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

Sub InputExpectedSavings()
   UserFormExpectedSavings.Show
End Sub

Sub TransposeRng()
   Dim WStranspose As Worksheet
   Dim WSmodelsSvgs As Worksheet
   Dim rngModelsSvgs As Range

   Set WSmodelsSvgs = Worksheets("ModelsAndSavings")
   Set WStranspose = Worksheets("Transpose")

   With WSmodelsSvgs
      Set rngModelsSvgs = .Range(.Range("B2").End(xlDown), .Range("B2").End(xlToRight))
   End With
   rngModelsSvgs.Copy
   WStranspose.Range("B2").PasteSpecial Paste:=xlPasteFormulasAndNumberFormats, Transpose:=True
End Sub

Sub SaveModelsAndSavings()
'   Dim strMV_DaytypeOrOccupancy As String
   Dim strWSbase As String
   Dim strWSbaseSumry As String
   Dim strWSpost As String
   Dim strWSpostSumry As String
   Dim strWSavoided As String
   Dim strWSnrmlzSvgs As String
   Dim strWthrSiteActual As String
   Dim strWthrSiteTMY As String
   Dim strDateBaseStart As String
   Dim strDateBaseEnd As String
   Dim strDatePostStart As String
   Dim strDatePostEnd As String
   Dim strCategories As String
   Dim strTMY3sht As String
   Dim iPivTable As Integer
   Dim iColsPerPT As Integer
   Dim cel As Range
   
   Application.ScreenUpdating = False

   iColsPerPT = 14
   strMV_DaytypeOrOccupancy = Evaluate(ActiveWorkbook.Names("mvDaytypeOrOccupancy").Value)
   If NameExists("strFuel") Then gsFuel = Evaluate(ActiveWorkbook.Names("strFuel").Value)
   If NameExists("gsFuel") Then gsFuel = Evaluate(ActiveWorkbook.Names("gsFuel").Value)
   
   strWSbase = "Base" & "By" & strMV_DaytypeOrOccupancy & gsFuel
   strWSpost = "Post" & "By" & strMV_DaytypeOrOccupancy & gsFuel
   strWSbaseSumry = "Base" & "Sumry" & strMV_DaytypeOrOccupancy & gsFuel
   strWSpostSumry = "Post" & "Sumry" & strMV_DaytypeOrOccupancy & gsFuel
   strWSavoided = "Savings" & "By" & strMV_DaytypeOrOccupancy & gsFuel
   strWSnrmlzSvgs = "NrmlzAll" & "By" & strMV_DaytypeOrOccupancy & gsFuel

   Application.DisplayAlerts = False
   If SheetExists("MVreport" & strMV_DaytypeOrOccupancy & gsFuel) Then Worksheets("MVreport" & strMV_DaytypeOrOccupancy & gsFuel).Delete
   Application.DisplayAlerts = True

   Worksheets.Add After:=ActiveSheet
   ActiveSheet.Name = "MVreport" & strMV_DaytypeOrOccupancy & gsFuel
   Columns("B:B").ColumnWidth = 80.14
   Columns("C:C").ColumnWidth = 16.29
   Range("B2").FormulaR1C1 = "Site Name"
   Range("B3").FormulaR1C1 = "Actual Weather Site"
   Range("B4").FormulaR1C1 = "Long-Term Weather Site"
   Range("B5").FormulaR1C1 = "Confidence Level"
   Range("B6").FormulaR1C1 = "Baseline Start/First Date"
   Range("B7").FormulaR1C1 = "Baseline End/Last Date"
   Range("B8").FormulaR1C1 = "Reporting Period Start/First Date"
   Range("B9").FormulaR1C1 = "Reporting Period End/Last Date"
   
   Range("B10").FormulaR1C1 = "Baseline Energy Use"
   Range("B11").FormulaR1C1 = "Baseline Net  Bias"
   Range("B12").FormulaR1C1 = "Baseline CV(RMSE)"
   Range("B13").FormulaR1C1 = "Baseline R2"
   Range("B13").Characters(Start:=11, length:=1).Font.Superscript = True
   Range("B14").FormulaR1C1 = "Baseline ASHRAE FSU 켝ncertainty"
   Range("B15").FormulaR1C1 = "Baseline 켝ncertainty"
   Range("B16").FormulaR1C1 = "Baseline 켝ncertainty % of Use"
   Range("B17").FormulaR1C1 = "Baseline MAPE"
   
   Range("B18").FormulaR1C1 = "Adjusted Baseline Energy Use"
   Range("B19").FormulaR1C1 = "Adjusted Baseline 켝ncertainty"
   Range("B20").FormulaR1C1 = "Adjusted Baseline 켝ncertainty % of Use"
   
   Range("B21").FormulaR1C1 = "Reporting Period Energy Use"
   Range("B22").FormulaR1C1 = "Reporting Period Net  Bias"
   Range("B23").FormulaR1C1 = "Reporting Period CV(RMSE)"
   Range("B24").FormulaR1C1 = "Reporting Period R2"
   Range("B24").Characters(Start:=19, length:=1).Font.Superscript = True
   Range("B25").FormulaR1C1 = "Reporting Period 켝ncertainty"
   Range("B26").FormulaR1C1 = "Reporting Period 켝ncertainty, % of Use"
   Range("B27").FormulaR1C1 = "Reporting Period MAPE"
   
   Range("B28").FormulaR1C1 = "Expected Savings"
   
   Range("B29").FormulaR1C1 = "Avoided Energy Use"
   Range("B30").FormulaR1C1 = "Avoided Energy Use, % of Use"
   Range("B31").FormulaR1C1 = "Avoided Energy Use  켝ncertainty"
   Range("B32").FormulaR1C1 = "Avoided Energy Use ASHRAE FSU"
   Range("B33").FormulaR1C1 = "Avoided Energy Use Relative Precision"
   
   Range("B34").FormulaR1C1 = "Normalized Baseline Energy Use"
   Range("B35").FormulaR1C1 = "Normalized Baseline 켝ncertainty"
   Range("B36").FormulaR1C1 = "Normalized Baseline 켝ncertainty, % of Use"
   
   Range("B37").FormulaR1C1 = "Normalized Reporting Period Energy Use"
   Range("B38").FormulaR1C1 = "Normalized Reporting Period 켝ncertainty"
   Range("B39").FormulaR1C1 = "Normalized Reporting Period 켝ncertainty, % of Use"
   
   Range("B40").FormulaR1C1 = "Normalized Savings "
   Range("B41").FormulaR1C1 = "Normalized Savings  켝ncertainty"
   Range("B42").FormulaR1C1 = "Normalized Savings, % of Use"
   Range("B43").FormulaR1C1 = "Normalized Savings 켝ncertainty, % of Use"
   Range("B44").FormulaR1C1 = "Normalized Savings Relative Precision"
    
   strWthrSiteActual = ""
   If NameExists("strWthrSiteActual") Then strWthrSiteActual = ActiveWorkbook.Names("strWthrSiteActual")
   strWthrSiteTMY = ""
   If NameExists("strWthrSiteTMY") Then strWthrSiteTMY = ActiveWorkbook.Names("strWthrSiteTMY")
   strDateBaseStart = ""
   If NameExists("DateBaseStart") Then strDateBaseStart = ActiveWorkbook.Names("DateBaseStart")
   strDateBaseEnd = ""
   If NameExists("DateBaseEnd") Then strDateBaseEnd = ActiveWorkbook.Names("DateBaseEnd")
   strDatePostStart = ""
   If NameExists("DatePostStart") Then strDatePostStart = ActiveWorkbook.Names("DatePostStart")
   strDatePostEnd = ""
   If NameExists("DatePostEnd") Then strDatePostEnd = ActiveWorkbook.Names("DatePostEnd")
   
   'strTMY3sht
   If Len(strWthrSiteTMY) < 3 Then
      If Left(strMV_DaytypeOrOccupancy, 4) = "Dtyp" Then
         strTMY3sht = "TMY3daily"
      Else
         If Left(strMV_DaytypeOrOccupancy, 3) = "Occ" Then
            strTMY3sht = "TMY3hourly"
         Else
            strNrmlzBillingData = Evaluate(ActiveWorkbook.Names("strNrmlzBillingData").Value)
            If strNrmlzBillingData = "NrmlzBillingData" Then
               strTMY3sht = "TMY3monthly"
            Else
               strTMY3sht = "TMY3daily"
            End If
         End If
      End If
      strWthrSiteTMY = ""
      If SheetExists(strTMY3sht) Then strWthrSiteTMY = Worksheets(strTMY3sht).Range("D4")
   End If


   Range("C3").FormulaR1C1 = strWthrSiteActual
   Range("C4").FormulaR1C1 = strWthrSiteTMY
   Range("C5").FormulaR1C1 = "=ConfLvl"
   Range("C6").FormulaR1C1 = strDateBaseStart
   Range("C7").FormulaR1C1 = strDateBaseEnd
   Range("C8").FormulaR1C1 = strDatePostStart
   Range("C9").FormulaR1C1 = strDatePostEnd
   
   If SheetExists(strWSbaseSumry) Then
      Range("C10").FormulaR1C1 = "=" & strWSbaseSumry & "!R8C5"      'Baseline Energy Use
      Range("C11").FormulaR1C1 = "=" & strWSbaseSumry & "!R10C3"     'Baseline Net Bias
      Range("C12").FormulaR1C1 = "=" & strWSbaseSumry & "!CVRMSE1"   'Baseline CV(RMSE)
      Range("C13").FormulaR1C1 = "=" & strWSbaseSumry & "!RSQd1"     'Baseline R2
      Range("C14").FormulaR1C1 = "=1*RIGHT(" & strWSbaseSumry & "!R9C4,LEN(" & strWSbaseSumry & "!R9C4)-FIND("" ""," & strWSbaseSumry & "!R9C4)-2)"
      Range("C15").FormulaR1C1 = "=" & strWSbaseSumry & "!R10C5"     'Baseline +-Uncertainty
      Range("C16").FormulaR1C1 = "=" & strWSbaseSumry & "!R13C5"     'Baseline +-Uncertainty % of Use
      If NameExists("MAPEbase") Then Range("C17").FormulaR1C1 = Evaluate(ActiveWorkbook.Names("MAPEbase").Value)
   End If
   If SheetExists(strWSavoided) Then
      Range("C18").FormulaR1C1 = "=" & strWSavoided & "!R7C5"        'Adjusted Baseline Energy Use
      Range("C19").FormulaR1C1 = "=" & strWSavoided & "!R10C5"       'Adjusted Baseline +-Uncertainty
      Range("C20").FormulaR1C1 = "=" & strWSavoided & "!R13C5"       'Adjusted Baseline +-Uncertainty % of Use
   End If
   If SheetExists(strWSpostSumry) Then
      Range("C21").FormulaR1C1 = "=" & strWSpostSumry & "!R8C5"      'Reporting Period Energy Use
      Range("C22").FormulaR1C1 = "=" & strWSpostSumry & "!R10C3"     'Reporting Period Net Bias
      Range("C23").FormulaR1C1 = "=" & strWSpostSumry & "!CVRMSE1"   'Reporting Period CV(RMSE)
      Range("C24").FormulaR1C1 = "=" & strWSpostSumry & "!RSQd1"     'Reporting Period R2
      Range("C25").FormulaR1C1 = "=" & strWSpostSumry & "!R10C5"     'Reporting Period +-Uncertainty
      Range("C26").FormulaR1C1 = "=" & strWSpostSumry & "!R13C5"     'Reporting Period +-Uncertainty% of Use
      If NameExists("MAPEpost") Then Range("C27").FormulaR1C1 = Evaluate(ActiveWorkbook.Names("MAPEpost").Value)
   End If
      
'   If NameExists("SavingsExpected") Then Range("C28").FormulaR1C1 = "=" & ActiveWorkbook.Name & "!SavingsExpected"        'Expected Savings
   If NameExists("SavingsExpected") Then Range("C28").FormulaR1C1 = "=SavingsExpected"        'Expected Savings
   
   If SheetExists(strWSavoided) Then
      Range("C29").FormulaR1C1 = "=" & strWSavoided & "!R9C5"        'Avoided Energy Use
      Range("C30").FormulaR1C1 = "=R[-1]C/R[-12]C"                   'Avoided Energy Use % of Use
      Range("C31").FormulaR1C1 = "=" & strWSavoided & "!R10C5"       'Avoided Energy Use +- Uncertainty
      Range("C32").FormulaR1C1 = "=" & strWSavoided & "!R8C3"        'Avoided Energy Use FSU
      Range("C33").FormulaR1C1 = "=ABS(R[-2]C/R[-4]C)"               'Avoided Energy Use Relative Precision
   End If
   If SheetExists(strWSnrmlzSvgs) Then
      Range("C34").FormulaR1C1 = "=" & strWSnrmlzSvgs & "!R7C5"      'Normalized Baseline Energy Use
      Range("C35").FormulaR1C1 = "=" & strWSnrmlzSvgs & "!R10C5"     'Normalized Baseline +-Uncertainty
      Range("C36").FormulaR1C1 = "=" & strWSnrmlzSvgs & "!R16C5"     'Normalized Baseline +-Uncertainty % of Use
      Range("C37").FormulaR1C1 = "=" & strWSnrmlzSvgs & "!R8C5"      'Normalized Reporting Period Energy Use
      Range("C38").FormulaR1C1 = "=" & strWSnrmlzSvgs & "!R11C5"     'Normalized Reporting Period +-Uncertainty
      Range("C39").FormulaR1C1 = "=" & strWSnrmlzSvgs & "!R17C5"     'Normalized Reporting Period +-Uncertainty % of Use
      Range("C40").FormulaR1C1 = "=" & strWSnrmlzSvgs & "!R9C5"      'Normalized Savings
      Range("C41").FormulaR1C1 = "=" & strWSnrmlzSvgs & "!R12C5"     'Normalized Savings +-Uncertainty
      Range("C42").FormulaR1C1 = "=" & strWSnrmlzSvgs & "!R15C5"     'Normalized Savings, % of Use
      Range("C43").FormulaR1C1 = "=" & strWSnrmlzSvgs & "!R18C5"     'Normalized Savings +-Uncertainty, % of Use
      Range("C44").FormulaR1C1 = "=ABS(R[-3]C/R[-4]C)"               'Normalized Savings Relative Precision
   End If
   
   Set cel = Range("B200").End(xlUp).Offset(0, 1)
   cel.ColumnWidth = 25
   cel.Offset(1, -1).Value = "Sub-Model Type by Category"
   For iPivTable = 1 To Worksheets(strWSbase).PivotTables.Count
      strCategories = "Base " & vbCrLf & Worksheets(strWSbase).Range("C36").Offset(0, (iPivTable - 1) * iColsPerPT)
      strCategories = strCategories & vbCrLf & Worksheets(strWSbase).Range("C2").Offset(0, (iPivTable - 1) * iColsPerPT)
      cel.Offset(iPivTable, 0).Value = strCategories
   Next iPivTable
   
   Set cel = Range("C200").End(xlUp)
   For iPivTable = 1 To Worksheets(strWSpost).PivotTables.Count
      strCategories = "Post " & vbCrLf & Worksheets(strWSpost).Range("C36").Offset(0, (iPivTable - 1) * iColsPerPT)
      strCategories = strCategories & vbCrLf & Worksheets(strWSpost).Range("C2").Offset(0, (iPivTable - 1) * iColsPerPT)
      cel.Offset(iPivTable, 0).Value = strCategories
   Next iPivTable
   cel.EntireColumn.AutoFit
   
   Range("C2").Select
   Call FormatModelsAndSavings
   Call CondlFormat
   Call TabColorsMandV
   Call OrderMandVsheets
   
   Application.ScreenUpdating = True

End Sub

Sub CondlFormat()
   With Range("B2:C50")
      .FormatConditions.Delete
      
      .FormatConditions.Add Type:=xlExpression, Formula1:="=LEFT($B2,4)=""Base"""
      With .FormatConditions(1).Interior
         .ThemeColor = xlThemeColorAccent2
         .TintAndShade = 0.8
      End With
      .FormatConditions.Add Type:=xlExpression, Formula1:="=LEFT($B2,4)=""Adju"""
      With .FormatConditions(2).Interior
         .ThemeColor = xlThemeColorAccent4
         .TintAndShade = 0.8
      End With
      .FormatConditions.Add Type:=xlExpression, Formula1:="=LEFT($B2,4)=""Repo"""
      With .FormatConditions(3).Interior
         .ThemeColor = xlThemeColorAccent1
         .TintAndShade = 0.8
      End With
      .FormatConditions.Add Type:=xlExpression, Formula1:="=LEFT($B2,4)=""Post"""
      With .FormatConditions(4).Interior
         .ThemeColor = xlThemeColorAccent1
         .TintAndShade = 0.8
      End With
      .FormatConditions.Add Type:=xlExpression, Formula1:="=LEFT($B2,4)=""Avoi"""
      With .FormatConditions(5).Interior
         .ThemeColor = xlThemeColorAccent6
         .TintAndShade = 0.8
      End With
      .FormatConditions.Add Type:=xlExpression, Formula1:="=LEFT($B2,15)=""Normalized Base"""
      With .FormatConditions(6).Interior
         .ThemeColor = xlThemeColorAccent2
         .TintAndShade = 0.6
      End With
      .FormatConditions.Add Type:=xlExpression, Formula1:="=LEFT($B2,15)=""Normalized Repo"""
      With .FormatConditions(7).Interior
         .ThemeColor = xlThemeColorAccent1
         .TintAndShade = 0.6
      End With
      .FormatConditions.Add Type:=xlExpression, Formula1:="=LEFT($B2,15)=""Normalized Savi"""
      With .FormatConditions(8).Interior
         .ThemeColor = xlThemeColorAccent6
         .TintAndShade = 0.6
      End With
      .FormatConditions.Add Type:=xlExpression, Formula1:="=LEFT($B2,8)=""Expected"""
      With .FormatConditions(9).Interior
         .ThemeColor = xlThemeColorAccent5
         .TintAndShade = 0
      End With
      With .FormatConditions(9).Font
         .ThemeColor = xlThemeColorDark1
         .TintAndShade = 0
      End With
   End With
    
   With Range("C45:C100")
      .FormatConditions.Delete
      .FormatConditions.Add Type:=xlExpression, Formula1:="=LEFT($C45,4)=""Base"""
      With .FormatConditions(1).Interior
         .ThemeColor = xlThemeColorAccent2
         .TintAndShade = 0.8
      End With
      .FormatConditions.Add Type:=xlExpression, Formula1:="=LEFT($C45,4)=""Post"""
      With .FormatConditions(2).Interior
         .ThemeColor = xlThemeColorAccent1
         .TintAndShade = 0.8
      End With
   End With
End Sub

Sub FormatModelsAndSavings()
   Range("C5").NumberFormat = "0%"
   Range("C6:C9").NumberFormat = "mm/dd/yyyy"
   
   Range("C10:C44").NumberFormat = "0.0%"
   Range("C10").NumberFormat = "#,##0"
   Range("C11").NumberFormat = "0.000%"
   Range("C13").NumberFormat = "0.000"
   Range("C14").NumberFormat = "#,##0"
   Range("C15").NumberFormat = "#,##0"
   Range("C18").NumberFormat = "#,##0"
   Range("C19").NumberFormat = "#,##0"
   Range("C21").NumberFormat = "#,##0"
   Range("C22").NumberFormat = "0.000%"
   Range("C24").NumberFormat = "0.000"
   Range("C25").NumberFormat = "#,##0"
   Range("C28").NumberFormat = "#,##0"
   Range("C29").NumberFormat = "#,##0"
   Range("C31").NumberFormat = "#,##0"
   Range("C34").NumberFormat = "#,##0"
   Range("C35").NumberFormat = "#,##0"
   Range("C37").NumberFormat = "#,##0"
   Range("C38").NumberFormat = "#,##0"
   Range("C40").NumberFormat = "#,##0"
   Range("C41").NumberFormat = "#,##0"
   Columns("B:C").EntireColumn.AutoFit
End Sub

Sub TabColorsMandV()
   Dim str4 As String
   Dim str8 As String

   str4 = Left(ActiveSheet.Name, 4)
   str8 = Left(ActiveSheet.Name, 8)

   Select Case str4
      Case "Base"
         With ActiveSheet.Tab
            .ThemeColor = xlThemeColorAccent2
            .TintAndShade = 0.55
         End With
      Case "Post"
         With ActiveSheet.Tab
            .ThemeColor = xlThemeColorAccent1
            .TintAndShade = 0.55
         End With
      Case "Savi"
         With ActiveSheet.Tab
            .ThemeColor = xlThemeColorAccent6
            .TintAndShade = 0.55
         End With
         
      Case "Nrml"
         Select Case str8
            Case "NrmlzBas"
               With ActiveSheet.Tab
                  .ThemeColor = xlThemeColorAccent2
                  .TintAndShade = 0.35
               End With
            Case "NrmlzPos"
               With ActiveSheet.Tab
                  .ThemeColor = xlThemeColorAccent1
                  .TintAndShade = 0.35
               End With
            Case "NrmlzAll"
               With ActiveSheet.Tab
                  .ThemeColor = xlThemeColorAccent6
                  .TintAndShade = 0.35
               End With
         End Select
   End Select
         
   Select Case str8
      Case "MAPEBase"
         With ActiveSheet.Tab
            .ThemeColor = xlThemeColorAccent2
            .TintAndShade = 0.55
         End With
      Case "MAPEPost"
         With ActiveSheet.Tab
            .ThemeColor = xlThemeColorAccent1
            .TintAndShade = 0.55
         End With
      Case "MVreport"
         With ActiveSheet.Tab
            .Color = RGB(13, 97, 40)
         End With
      Case "PerfTrac"
         With ActiveSheet.Tab
            .Color = RGB(13, 97, 40)
         End With
   End Select

End Sub
