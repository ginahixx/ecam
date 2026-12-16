Attribute VB_Name = "modDownloadData"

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
'===========================================================================
'limitations under the License.

Option Explicit

Private oOutl As Object 'keep Outlook reference active, to save time n recurring calls

'_______________________________________________________________________________________
' TMY3 download
'
' Source: climate.onebuilding.org, which hosts NREL's TMY3 data set (1,020 US
' stations, period of record 1991-2005) as EnergyPlus weather (EPW) files in zip
' archives. No key is required. NREL's original rredc download address is retired.
'
' Most stations are filed under <ST>_<State_Name>/ by the same USAF ID that ECAM's
' TMYSites sheet uses, and are found by reading that folder's listing.
' TMY3SpecialPath lists the stations that are not: territories, which are in other
' folders, and stations the mirror files under a newer WMO ID.
'
' GetTMY3Data rewrites the EPW as a CSV in the original TMY3 layout, so
' ImportTMY3File and the pivots that follow are unchanged.
'_______________________________________________________________________________________

Public Function GetTMY3Data(sTMY3FileNumber As String, Optional ByRef sErr As String) As String
   'Called by Public Function ProcessTMYRequest
   'Downloads the TMY3 data for the passed station ID and returns the path to a
   'TMY3-layout CSV, or "" on failure (with sErr set).
   On Error GoTo ProcErr
   Dim sName As String
   Dim sState As String
   Dim sAbbr As String
   Dim sURL As String
   Dim sDir As String
   Dim sZip As String
   Dim sEPW As String
   Dim sCSV As String
   Dim abZip() As Byte
   Dim iFile As Integer

   sErr = ""
   Call TMY3StationInfo(sTMY3FileNumber, sName, sState, sAbbr)
   sURL = TMY3ZipURL(sTMY3FileNumber, sState, sAbbr, sErr)
   If Len(sURL) = 0 Then GoTo ProcExit
   If gcbDebug Then Debug.Print sURL

   Application.StatusBar = "Downloading TMY3 data for " & sTMY3FileNumber
   If Not HttpGetBytes(sURL, abZip, sErr) Then GoTo ProcExit

   sDir = Environ$("TEMP") & "\ECAM_TMY3_" & sTMY3FileNumber
   If Len(Dir$(sDir, vbDirectory)) = 0 Then MkDir sDir
   sZip = sDir & "\" & sTMY3FileNumber & ".zip"
   If Len(Dir$(sZip)) > 0 Then Kill sZip
   iFile = FreeFile
   Open sZip For Binary Access Write As #iFile
   Put #iFile, , abZip
   Close #iFile

   sEPW = ExtractEPW(sZip, sDir, sErr)
   If Len(sEPW) = 0 Then GoTo ProcExit

   sCSV = sDir & "\" & sTMY3FileNumber & "TYA.CSV"
   If WriteTMY3CsvFromEPW(sEPW, sCSV, sTMY3FileNumber, sName, sAbbr, sErr) Then
      GetTMY3Data = sCSV
   End If

ProcExit:
   On Error Resume Next
   If Len(sZip) > 0 Then Kill sZip
   If Len(sEPW) > 0 Then Kill sEPW
   Exit Function

ProcErr:
   sErr = "Error in GetTMY3Data. " & err.Number & ": " & err.Description
   If gcbDebug Then Debug.Print sErr
   Resume ProcExit

End Function

Private Sub TMY3StationInfo(ByVal sSiteID As String, ByRef sName As String, ByRef sState As String, ByRef sAbbr As String)
   'Called by Public Function GetTMY3Data
   'Looks up the station's name and state in the TMYSites sheet (column A state,
   'B USAF ID, C name) and the state's abbreviation in columns Q:R. Missing values stay "".
   Dim wks As Worksheet
   Dim vRow As Variant

   On Error Resume Next
   Set wks = ThisWorkbook.Worksheets("TMYSites")
   vRow = CVErr(xlErrNA)
   If IsNumeric(sSiteID) Then vRow = Application.Match(CDbl(sSiteID), wks.Columns(2), 0)
   If IsError(vRow) Then vRow = Application.Match(sSiteID, wks.Columns(2), 0)
   If Not IsError(vRow) Then
      sState = Trim$(CStr(wks.Cells(vRow, 1).Value))
      sName = Trim$(CStr(wks.Cells(vRow, 3).Value))
   End If
   If Len(sState) = 0 Then Exit Sub

   'Not the rStates name: it stops before the Puerto Rico, Virgin Islands and Guam rows
   vRow = Application.Match(sState, wks.Columns(17), 0)
   If Not IsError(vRow) Then sAbbr = UCase$(Trim$(CStr(wks.Cells(vRow, 18).Value)))
End Sub

Private Function TMY3ZipURL(ByVal sSiteID As String, ByVal sState As String, ByVal sAbbr As String, ByRef sErr As String) As String
   'Called by Public Function GetTMY3Data
   'Returns the URL of the station's zip archive, or "" (with sErr set).
   Const csBase As String = "https://climate.onebuilding.org/"
   Const csUS As String = "WMO_Region_4_North_and_Central_America/USA_United_States_of_America/"
   Dim sPath As String
   Dim sFolder As String
   Dim sHtml As String
   Dim sKey As String
   Dim abBody() As Byte
   Dim lPos As Long
   Dim lStart As Long

   sPath = TMY3SpecialPath(sSiteID)
   If Len(sPath) > 0 Then
      TMY3ZipURL = csBase & sPath
      Exit Function
   End If

   If Len(sState) = 0 Or Len(sAbbr) = 0 Then
      sErr = "Station " & sSiteID & " is not in the TMYSites list."
      Exit Function
   End If

   sFolder = csUS & sAbbr & "_" & Replace(sState, " ", "_") & "/"
   If Not HttpGetBytes(csBase & sFolder, abBody, sErr) Then Exit Function
   sHtml = StrConv(abBody, vbUnicode)

   sKey = "." & sSiteID & "_TMY3.zip"""
   lPos = InStr(1, sHtml, sKey, vbTextCompare)
   If lPos = 0 Then
      sErr = "No TMY3 file for station " & sSiteID & " was found at " & csBase & sFolder
      Exit Function
   End If
   lStart = InStrRev(sHtml, """", lPos) + 1
   TMY3ZipURL = csBase & sFolder & Mid$(sHtml, lStart, lPos + Len(sKey) - 1 - lStart)
End Function

Private Function TMY3SpecialPath(ByVal sSiteID As String) As String
   'Called by Private Function TMY3ZipURL
   'Stations that are not filed under their ECAM USAF ID in their state's folder:
   'territories (other folders), and stations the mirror lists under a newer WMO ID
   '(matched by name and location). Pierre, SD (726686) is listed under 726560.
   Const csUS As String = "WMO_Region_4_North_and_Central_America/USA_United_States_of_America/"
   Dim s As String
   Select Case sSiteID
        Case "690230": s = csUS & "WA_Washington/USA_WA_Oak.Harbor-NAS.Whidbey.Island-Ault.Field.720749_TMY3.zip"

        Case "722025": s = csUS & "FL_Florida/USA_FL_Fort.Lauderdale-Hollywood.Intl.AP.747830_TMY3.zip"

        Case "722045": s = csUS & "FL_Florida/USA_FL_Vero.Beach.Muni.AP.747930_TMY3.zip"

        Case "722056": s = csUS & "FL_Florida/USA_FL_Daytona.Beach.Intl.AP.747870_TMY3.zip"

        Case "722068": s = csUS & "FL_Florida/USA_FL_Jacksonville.Exec-Craig.AP.747820_TMY3.zip"

        Case "722135": s = csUS & "GA_Georgia/USA_GA_Alma-Bacon.County.AP.723160_TMY3.zip"

        Case "722146": s = csUS & "FL_Florida/USA_FL_Gainesville.Rgnl.AP.747560_TMY3.zip"

        Case "722317": s = csUS & "LA_Louisiana/USA_LA_Baton.Rouge.Metro.AP.722320_TMY3.zip"

        Case "722359": s = csUS & "MS_Mississippi/USA_MS_Greenwood-Leflore.AP.747580_TMY3.zip"

        Case "722435": s = csUS & "TX_Texas/USA_TX_Houston-Hobby.AP.722440_TMY3.zip"

        Case "722445": s = csUS & "TX_Texas/USA_TX_College.Station-Easterwood.AP.747460_TMY3.zip"

        Case "722583": s = csUS & "TX_Texas/USA_TX_Dallas.Love.Field.722580_TMY3.zip"

        Case "722596": s = csUS & "TX_Texas/USA_TX_Fort.Worth.Meacham.Intl.AP.747390_TMY3.zip"

        Case "722636": s = csUS & "TX_Texas/USA_TX_Dalhart.Muni.AP.747360_TMY3.zip"

        Case "722735": s = csUS & "AZ_Arizona/USA_AZ_Bisbee.Douglas.Intl.AP.722720_TMY3.zip"

        Case "723125": s = csUS & "SC_South_Carolina/USA_SC_Anderson.Rgnl.AP.723190_TMY3.zip"

        Case "723145": s = csUS & "NC_North_Carolina/USA_NC_Hickory.Rgnl.AP.723010_TMY3.zip"

        Case "723183": s = csUS & "TN_Tennessee/USA_TN_Bristol-Tri-Cities.Rgnl.AP.723350_TMY3.zip"

        Case "723265": s = csUS & "TN_Tennessee/USA_TN_Crossville.Meml.AP-Whitson.Field.723250_TMY3.zip"

        Case "723446": s = csUS & "AR_Arkansas/USA_AR_Harrison-Boone.County.Rgnl.AP.723450_TMY3.zip"

        Case "723489": s = csUS & "MO_Missouri/USA_MO_Cape.Girardeau.Rgnl.AP.723290_TMY3.zip"

        Case "723527": s = csUS & "OK_Oklahoma/USA_OK_Gage-Shattuck.AP.746410_TMY3.zip"

        Case "723546": s = csUS & "OK_Oklahoma/USA_OK_Ponca.City.Rgnl.AP.724530_TMY3.zip"

        Case "723604": s = csUS & "TX_Texas/USA_TX_Childress.Muni.AP.723660_TMY3.zip"

        Case "724045": s = csUS & "MD_Maryland/USA_MD_Salisbury-Ocean.City-Wicomico.Rgnl.AP.723980_TMY3.zip"

        Case "724236": s = csUS & "KY_Kentucky/USA_KY_Jackson-Carroll.AP.724190_TMY3.zip"

        Case "724396": s = csUS & "IL_Illinois/USA_IL_Quincy.Rgnl.AP-Baldwin.Field.724430_TMY3.zip"

        Case "724456": s = csUS & "MO_Missouri/USA_MO_Rolla.Natl.AP.724420_TMY3.zip"

        Case "724917": s = csUS & "CA_California/USA_CA_Salinas.Muni.AP.725930_TMY3.zip"

        Case "724935": s = csUS & "CA_California/USA_CA_Hayward.Exec.AP.725850_TMY3.zip"

        Case "725033": s = csUS & "NY_New_York/USA_NY_New.York-Central.Park.Observatory-Belvedere.Castle.725053_TMY3.zip"

        Case "725035": s = csUS & "NY_New_York/USA_NY_Islip-Long.Island.MacArthur.AP.725050_TMY3.zip"

        Case "725095": s = csUS & "MA_Massachusetts/USA_MA_Worcester.Rgnl.AP.725100_TMY3.zip"

        Case "725115": s = csUS & "PA_Pennsylvania/USA_PA_Harrisburg.Intl.AP.723990_TMY3.zip"

        Case "725185": s = csUS & "NY_New_York/USA_NY_Glens.Falls-Bennett.Meml.AP.725220_TMY3.zip"

        Case "725246": s = csUS & "OH_Ohio/USA_OH_Mansfield.Lahm.Rgnl.AP.724200_TMY3.zip"

        Case "725455": s = csUS & "IA_Iowa/USA_IA_Burlington-Southeast.Iowa.Rgnl.AP.725420_TMY3.zip"

        Case "725745": s = csUS & "WY_Wyoming/USA_WY_Rawlins.Muni.AP-Harvey.Field.726690_TMY3.zip"

        Case "726088": s = csUS & "ME_Maine/USA_ME_Bangor.Intl.AP.726070_TMY3.zip"

        Case "726686": s = csUS & "SD_South_Dakota/USA_SD_Pierre.Rgnl.AP.726560_TMY3.zip"

        Case "726785": s = csUS & "MT_Montana/USA_MT_Butte-Mooney.AP.727740_TMY3.zip"

        Case "726835": s = csUS & "OR_Oregon/USA_OR_Redmond.Muni.AP-Roberts.Field.726920_TMY3.zip"

        Case "727576": s = csUS & "ND_North_Dakota/USA_ND_Grand.Forks.Intl.AP.727570_TMY3.zip"

        Case "727645": s = csUS & "ND_North_Dakota/USA_ND_Dickinson.Roosevelt.Rgnl.AP.727630_TMY3.zip"

        Case "727796": s = csUS & "MT_Montana/USA_MT_Cut.Bank.Intl.AP.727690_TMY3.zip"

        Case "727826": s = csUS & "WA_Washington/USA_WA_Ephrata.Muni.AP.727900_TMY3.zip"

        Case "746943": s = csUS & "NC_North_Carolina/USA_NC_Elizabeth.City.Rgnl.AP-CGAS.Elizabeth.City.723070_TMY3.zip"

        Case "747685": s = csUS & "MS_Mississippi/USA_MS_Gulfport-Biloxi.Intl.AP.747570_TMY3.zip"

        Case "785140": s = "WMO_Region_4_North_and_Central_America/PRI_Puerto_Rico/AL_Aguadilla/PRI_AL_Aguadilla-Hernandez.AP-CGAS.Borinquen.785140_TMY3.zip"

        Case "785145": s = "WMO_Region_4_North_and_Central_America/PRI_Puerto_Rico/MG_Mayaguez/PRI_MG_Mayaguez-de.Hostos.AP.785145_TMY3.zip"

        Case "785203": s = "WMO_Region_4_North_and_Central_America/PRI_Puerto_Rico/PO_Ponce/PRI_PO_Ponce-Mercedita.AP.785203_TMY3.zip"

        Case "785260": s = "WMO_Region_4_North_and_Central_America/PRI_Puerto_Rico/CN_Carolina/PRI_CN_San.Juan-Marin.Intl.AP.785260_TMY3.zip"

        Case "785263": s = "WMO_Region_4_North_and_Central_America/PRI_Puerto_Rico/CN_Carolina/PRI_CN_San.Juan-Marin.Intl.AP.785263_TMY3.zip"

        Case "785350": s = "WMO_Region_4_North_and_Central_America/PRI_Puerto_Rico/CB_Ceiba/PRI_CB_Aguas.Claras-NS.Roosevelt.Roads.785350_TMY3.zip"

        Case "785430": s = "WMO_Region_4_North_and_Central_America/VIR_U_S_Virgin_Islands/VIR_ST_St.Thomas-Charlotte.Amalie-King.Intl.AP.785430_TMY3.zip"

        Case "912120": s = "WMO_Region_5_Southwest_Pacific/GUM_Guam/GUM_TM_Tamuning-Won.Pat.Intl.AP.912120_TMY3.zip"

        Case "912180": s = "WMO_Region_5_Southwest_Pacific/GUM_Guam/GUM_YG_Yigo-Andersen.AFB.912180_TMY3.zip"
   End Select
   TMY3SpecialPath = s
End Function

Private Function HttpGetBytes(ByVal sURL As String, ByRef abBody() As Byte, ByRef sErr As String) As Boolean
   'Called by GetTMY3Data and TMY3ZipURL
   'GET with up to 3 tries. Returns True and the response body on HTTP 200.
   Dim oHttp As Object
   Dim iTry As Integer

   For iTry = 1 To 3
      On Error Resume Next
      Set oHttp = CreateObject("MSXML2.ServerXMLHTTP.6.0")
      oHttp.setTimeouts 15000, 15000, 60000, 120000
      oHttp.Open "GET", sURL, False
      oHttp.send
      If err.Number <> 0 Then
         sErr = "Could not reach " & sURL & " (" & err.Number & ": " & err.Description & ")"
         err.Clear
      ElseIf oHttp.Status = 200 Then
         abBody = oHttp.responseBody
         sErr = ""
         HttpGetBytes = True
         Exit Function
      Else
         sErr = sURL & " returned " & oHttp.Status & " " & oHttp.statusText
         If oHttp.Status >= 400 And oHttp.Status < 500 Then Exit Function   'retrying will not help
      End If
      On Error GoTo 0
      If iTry < 3 Then Application.Wait Now + TimeValue("00:00:03")
   Next iTry
End Function

Private Function ExtractEPW(ByVal sZip As String, ByVal sDir As String, ByRef sErr As String) As String
   'Called by Public Function GetTMY3Data
   'Extracts the .epw file from the zip archive into sDir with the Windows shell
   'and returns its path, or "" (with sErr set).
   On Error GoTo ProcErr
   Dim oShell As Object
   Dim oZip As Object
   Dim oItem As Object
   Dim sEPW As String
   Dim dGiveUp As Date

   Set oShell = CreateObject("Shell.Application")
   Set oZip = oShell.Namespace(CVar(sZip))
   If oZip Is Nothing Then
      sErr = "Could not open the downloaded archive " & sZip
      GoTo ProcExit
   End If

   For Each oItem In oZip.Items
      If LCase$(Right$(oItem.Path, 4)) = ".epw" Then
         sEPW = sDir & "\" & Mid$(oItem.Path, InStrRev(oItem.Path, "\") + 1)
         If Len(Dir$(sEPW)) > 0 Then Kill sEPW
         '4 = no progress dialog, 16 = yes to all, 1024 = no error UI
         oShell.Namespace(CVar(sDir)).CopyHere oItem, 4 + 16 + 1024
         Exit For
      End If
   Next oItem

   If Len(sEPW) = 0 Then
      sErr = "The downloaded archive has no EPW weather file."
      GoTo ProcExit
   End If

   'CopyHere returns before the copy finishes; wait until the file is complete
   dGiveUp = Now + TimeValue("00:01:00")
   Do Until FileIsReady(sEPW)
      If Now > dGiveUp Then
         sErr = "Timed out extracting " & sEPW
         sEPW = ""
         GoTo ProcExit
      End If
      DoEvents
      Application.Wait Now + TimeValue("00:00:01")
   Loop
   ExtractEPW = sEPW

ProcExit:
   Set oItem = Nothing
   Set oZip = Nothing
   Set oShell = Nothing
   Exit Function

ProcErr:
   sErr = "Error extracting the TMY3 archive. " & err.Number & ": " & err.Description
   Resume ProcExit

End Function

Private Function FileIsReady(ByVal sPath As String) As Boolean
   'Called by Private Function ExtractEPW
   'True when the file exists, is not empty and is not locked by another writer.
   Dim iFile As Integer
   On Error GoTo ProcExit
   If Len(Dir$(sPath)) = 0 Then Exit Function
   If FileLen(sPath) = 0 Then Exit Function
   iFile = FreeFile
   Open sPath For Binary Access Read Lock Write As #iFile
   Close #iFile
   FileIsReady = True
ProcExit:
End Function

Private Function WriteTMY3CsvFromEPW(ByVal sEPW As String, ByVal sCSV As String, ByVal sSiteID As String, _
      ByVal sName As String, ByVal sAbbr As String, ByRef sErr As String) As Boolean
   'Called by Public Function GetTMY3Data
   'Writes the columns ImportTMY3File uses in the original TMY3 CSV layout:
   '  row 1: USAF ID, station name, state, time zone, latitude, longitude, elevation
   '  row 2: column headings
   '  rows 3-8762: one row per hour, hour ending 01:00 through 24:00
   'EPW data rows: year, month, day, hour (1-24), minute, flags, dry-bulb (C),
   'dew-point (C), RH (%), pressure (Pa), ... after 8 header lines.
   On Error GoTo ProcErr
   Dim iFile As Integer
   Dim sAll As String
   Dim asLines() As String
   Dim asF() As String
   Dim asOut() As String
   Dim lLine As Long
   Dim lOut As Long

   iFile = FreeFile
   Open sEPW For Binary Access Read As #iFile
   sAll = Space$(LOF(iFile))
   Get #iFile, , sAll
   Close #iFile
   asLines = Split(Replace(sAll, vbCr, ""), vbLf)

   asF = Split(asLines(0), ",")
   If UBound(asF) < 9 Or asF(0) <> "LOCATION" Then
      sErr = "The downloaded file is not an EPW weather file."
      Exit Function
   End If
   If Len(sName) = 0 Then sName = asF(1)
   If Len(sAbbr) = 0 Then sAbbr = asF(2)

   ReDim asOut(0 To 8761)
   asOut(0) = sSiteID & ",""" & Replace(sName, """", "") & """," & sAbbr & "," & _
      asF(8) & "," & asF(6) & "," & asF(7) & "," & asF(9)
   asOut(1) = "Date (MM/DD/YYYY),Time (HH:MM),Dry-bulb (C),Dew-point (C),RHum (%),Pressure (mbar)"
   lOut = 1
   For lLine = 8 To UBound(asLines)
      If Len(asLines(lLine)) > 0 Then
         asF = Split(asLines(lLine), ",")
         If UBound(asF) >= 9 Then
            lOut = lOut + 1
            If lOut > 8761 Then Exit For
            asOut(lOut) = Format$(CLng(asF(1)), "00") & "/" & Format$(CLng(asF(2)), "00") & "/" & asF(0) & "," & _
               Format$(CLng(asF(3)), "00") & ":00," & asF(6) & "," & asF(7) & "," & asF(8) & "," & _
               Trim$(Str$(Val(asF(9)) / 100))
         End If
      End If
   Next lLine
   If lOut <> 8761 Then
      sErr = "The TMY3 file has " & lOut - 1 & " hourly records; 8760 were expected."
      Exit Function
   End If

   iFile = FreeFile
   Open sCSV For Output As #iFile
   Print #iFile, Join(asOut, vbCrLf)
   Close #iFile
   WriteTMY3CsvFromEPW = True
   Exit Function

ProcErr:
   sErr = "Error converting the TMY3 file. " & err.Number & ": " & err.Description
   On Error Resume Next
   Close #iFile
End Function

Public Function ImportTMY3File(sFilePath As String, sDest As String, bKillFile As Boolean) As Boolean
   'Called by Public Function ProcessTMYRequest
   'Calls PivotToDailyTemps
   'Calls PivotToMonthlyTemps
   
   'Import passed file and add it to correct location
   'makes  copy of entire file on Unique TMY sheet
   'makes a copy of dry bulb temp and adds F version
   'reorganizes so F columns come right after time
   'Adjust last timestamp each day to make sure excel puts it at the end and not the beginning of the next day
   'delete file if killfile is true
   
   On Error GoTo ProcErr
   Dim fs As FileSystemObject
   Dim wkbCSV As Workbook
   Dim wkbDest As Workbook
   Dim wksSrc As Worksheet
   Dim wksDest As Worksheet
   Dim rSrc As Range
   Dim rDest As Range
   Dim asDataPoints() As String
   Dim sFormula As String
   Dim iIndex As Integer
   Dim iDestCol As Integer
   Dim iYear As Integer
   Dim sSheetName As String
    
   ReDim asDataPoints(3)
   asDataPoints(0) = "Dry-bulb (C)"
   asDataPoints(1) = "Dew-point (C)"
   asDataPoints(2) = "RHum (%)"
   asDataPoints(3) = "Pressure (mbar)"
   iYear = 2013
    
   Set fs = New FileSystemObject
   If Not fs.FileExists(sFilePath) Then
      If gcbDebug Then Debug.Print "bad file name"
      ImportTMY3File = False
      GoTo ProcExit
   End If
    
   Set wkbDest = ActiveWorkbook
   Set wkbCSV = Workbooks.Open(FileName:=sFilePath)
   Set wksSrc = wkbCSV.Worksheets(1)
    
   'now copy converted temp date to new sheet
   wkbDest.Activate
   If SheetExists(sDest) Then
      Application.DisplayAlerts = False
      Worksheets(sDest).Delete
      Application.DisplayAlerts = True
   End If
   Set wksDest = Worksheets.Add
   wksDest.Name = sDest
   Set rDest = wksDest.Range("A1")

   'Adjust last timestamp each day to make sure excel puts it at the end and not hte beginning of the next day
   'replace 24 with 23:59:59
   'couldn't get replace to find the values
   For iIndex = 2 To 8763
      If wksSrc.Range("A1").Offset(iIndex, 1).Value = 1 Then
         wksSrc.Range("A1").Offset(iIndex, 1).Value = 0.999994
      End If
      'iIndex = iIndex + 1
   Next iIndex
   '        Cells.Find(What:="24:00:00", After:=ActiveCell, LookIn:=xlValues, LookAt _
            :=xlWhole, SearchOrder:=xlByColumns, SearchDirection:=xlNext, MatchCase _
            :=False, SearchFormat:=False).Activate
   'wksSrc.Range("B3:B8762").Replace What:="24:00:00", Replacement:="23:59:59", LookAt:=xlWhole, _
    SearchOrder:=xlByColumns, MatchCase:=False, SearchFormat:=True, _
    ReplaceFormat:=False
    
   'copy header and time info
   wksSrc.Range("A1:C1").Copy destination:=rDest
   wksSrc.Range("A2").Resize(8761, 2).Copy rDest.Offset(1, 0)
        
   'copy additional fields
   iDestCol = 0
   For iIndex = LBound(asDataPoints) To UBound(asDataPoints)
      Set rSrc = wksSrc.UsedRange.Find(asDataPoints(iIndex))
      If Not rSrc Is Nothing Then 'found column
         rSrc.Resize(8761, 1).Copy rDest.Offset(1, 2 + iDestCol)  'copy column as is
         iDestCol = iDestCol + 1
         If iIndex = 0 Or iIndex = 1 Then  'Add conversion
            'add F temp
            rDest.Offset(1, 2 + iDestCol).Value = Replace(asDataPoints(iIndex), "(C)", "(F)") '"Dry-bulb (F)"
            rDest.Offset(2, 2 + iDestCol).Resize(8760, 1).FormulaR1C1 = "=RC[-1]*9/5+32"
            rDest.Offset(2, 2 + iDestCol).Resize(8760, 1).Copy
            rDest.Offset(2, 2 + iDestCol).Resize(8760, 1).PasteSpecial xlPasteValues
            iDestCol = iDestCol + 1
         End If
      End If
   Next iIndex
    
   'move F columns to spot after date/time
   'search for columns with (F)
   iIndex = 3
   rDest.Offset(, iIndex).EntireColumn.Cut
   rDest.Offset(, iIndex - 1).EntireColumn.Insert shift:=xlToRight
   rDest.Offset(, iIndex + 2).EntireColumn.Cut
   rDest.Offset(, iIndex).EntireColumn.Insert shift:=xlToRight
   rDest.Offset(0, iIndex + 1).Cut
   rDest.Offset(0, iIndex - 1).Insert shift:=xlToRight
    
   'standardize year
   rDest.Offset(2, 2 + iDestCol).Resize(8760.1).FormulaR1C1 = "=Date(" & iYear & ", month(RC[-" & iDestCol + 2 & "]), day(RC[-" & iDestCol + 2 & "]))"
   rDest.Offset(2, 2 + iDestCol).Resize(8760.1).Copy
   rDest.Offset(2, 0).PasteSpecial xlPasteValues
   rDest.Offset(2, 2 + iDestCol).EntireColumn.Delete
    
   rDest.Parent.UsedRange.EntireColumn.AutoFit
    
   wkbCSV.Close SaveChanges:=False
   
   sFormula = rDest.Offset(0, 1).Value & ", " & rDest.Offset(0, 2).Value
   ActiveWorkbook.Names.Add Name:="WthrSiteTMY", RefersTo:=sFormula
    
   Call PivotToDailyTemps
   Call PivotToMonthlyTemps
   
   rDest.Range("A1").Activate
    
   If bKillFile Then
      Kill sFilePath
   End If
    
   ImportTMY3File = True
    
ProcExit:
   On Error Resume Next
   Set fs = Nothing
   Set wkbCSV = Nothing
   Set wksSrc = Nothing
   Set wksDest = Nothing
   Set rSrc = Nothing
   Set rDest = Nothing
   Exit Function
    
ProcErr:
   If gcbDebug Then Debug.Print err.Number & ": " & err.Description
   If InStr(err.Description, "Cannot rename") > 0 Then
      MsgBox "You already have a sheet with this name."
      Resume Next
   Else
      Resume ProcExit
      Resume
   End If
    
End Function

Sub PivotToDailyTemps()
   'Called by Public Function ImportTMY3File
   
       Range("A2").Value = "Date"
    Range("B2").Value = "Time"
    Columns("C:C").Insert shift:=xlToRight
    Range("C2").Value = "DateTime"
    Range("C3").FormulaR1C1 = "=RC[-2]+RC[-1]"
    Range("C3").NumberFormat = "[$-409]m/d/yy h:mm AM/PM;@"
    Range("C3").AutoFill destination:=Range("C3:C8762")
     
    If Val(Application.Version) < 12 Then
        ActiveWorkbook.PivotCaches.Add(SourceType:=xlDatabase, SourceData:=Range(Range("A2").End(xlDown), _
           Range("A2").End(xlToRight))).CreatePivotTable TableDestination:=Range("K2"), _
           TableName:="ptECAM-TMY3daily" ', DefaultVersion:=xlPivotTableVersion11
    Else
    
        ActiveWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=Range(Range("A2").End(xlDown), _
           Range("A2").End(xlToRight)).Address(ReferenceStyle:=xlR1C1, external:=True)).CreatePivotTable TableDestination:=Range("K1"), _
           TableName:="ptECAM-TMY3daily"
    End If
   
    ActiveSheet.PivotTables("ptECAM-TMY3daily").RowAxisLayout xlTabularRow
    With ActiveSheet.PivotTables("ptECAM-TMY3daily").PivotFields("Date")
        .Orientation = xlRowField
        .Position = 1
    End With
    With ActiveSheet.PivotTables("ptECAM-TMY3daily")
        .AddDataField ActiveSheet.PivotTables("ptECAM-TMY3daily").PivotFields("Dry-bulb (F)"), "Avg Dry-bulb (F)", xlAverage
        .AddDataField ActiveSheet.PivotTables("ptECAM-TMY3daily").PivotFields("Dew-point (F)"), "Avg Dew-point (F)", xlAverage
        .AddDataField ActiveSheet.PivotTables("ptECAM-TMY3daily").PivotFields("Dry-bulb (C)"), "Avg Dry-bulb (C)", xlAverage
        .AddDataField ActiveSheet.PivotTables("ptECAM-TMY3daily").PivotFields("Dew-point (C)"), "Avg of Dew-point (C)", xlAverage
        .AddDataField ActiveSheet.PivotTables("ptECAM-TMY3daily").PivotFields("RHum (%)"), "Avg RHum (%)", xlAverage
        .AddDataField ActiveSheet.PivotTables("ptECAM-TMY3daily").PivotFields("Pressure (mbar)"), "Avg Pressure (mbar)", xlAverage
        
        .PivotFields("Avg Pressure (mbar)").NumberFormat = "0"
        .PivotFields("Avg RHum (%)").NumberFormat = "0"
        .PivotFields("Avg of Dew-point (C)").NumberFormat = "0.0"
        .PivotFields("Avg Dry-bulb (C)").NumberFormat = "0.0"
        .PivotFields("Avg Dew-point (F)").NumberFormat = "0.0"
        .PivotFields("Avg Dry-bulb (F)").NumberFormat = "0.0"
        
        .ColumnGrand = False
        .RowGrand = False

    End With

    ActiveSheet.PivotTables("ptECAM-TMY3daily").TableRange1.Copy
    Range("K1").PasteSpecial xlPasteValues
    Range("L1").ClearContents
    Range("k3:k367").NumberFormat = "m/d/yy"
    
    Range("S3:V367").FormulaR1C1 = "=ROUND(RC[-7],1)"
    Range("W3:X367").FormulaR1C1 = "=ROUND(RC[-7],0)"
    Range("S3:X367").Copy
    Range("L3").PasteSpecial xlPasteValues
    Range("S3:X367").ClearContents
    
    Range("A2:Q2").Font.Bold = True
    Columns("A:B").ColumnWidth = 11
    Columns("C:C").ColumnWidth = 18
    Columns("K:K").ColumnWidth = 11
   
   'Range("A1").Select
End Sub

Public Sub PivotToMonthlyTemps()
'Called by Public Function ImportTMY3File

'Create a monthly version of the TMY data
    Dim oPT As PivotTable
    Dim sPivotTable As String
    
    sPivotTable = "ptECAM-TMY3Monthly"
    
    'add month column
    Columns("C:C").Insert shift:=xlToRight
    Range("C2").Value = "Month"
    Range("C3").FormulaR1C1 = "=MONTH(RC[-2])"
    Range("C3").NumberFormat = "#"
    Range("C3").AutoFill destination:=Range("C3:C8762")
    ActiveSheet.Calculate
    
    If Val(Application.Version) < 12 Then
        ActiveWorkbook.PivotCaches.Add(SourceType:=xlDatabase, SourceData:=Range(Range("A2").End(xlDown), _
          Range("A2").End(xlToRight))).CreatePivotTable TableDestination:=Range("t2"), _
          TableName:=sPivotTable ', DefaultVersion:=xlPivotTableVersion11
    Else
    
    ActiveWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=Range(Range("A2").End(xlDown), _
        Range("A2").End(xlToRight)).Address(ReferenceStyle:=xlR1C1, external:=True)).CreatePivotTable TableDestination:=Range("t1"), _
        TableName:=sPivotTable
    End If
    
    Set oPT = ActiveSheet.PivotTables(sPivotTable)
    oPT.RowAxisLayout xlTabularRow
    With oPT.PivotFields("Month")
       .Orientation = xlRowField
       .Position = 1
    End With
    With oPT
       .AddDataField oPT.PivotFields("Dry-bulb (F)"), "Avg Dry-bulb (F)", xlAverage
       .AddDataField oPT.PivotFields("Dew-point (F)"), "Avg Dew-point (F)", xlAverage
       .AddDataField oPT.PivotFields("Dry-bulb (C)"), "Avg Dry-bulb (C)", xlAverage
       .AddDataField oPT.PivotFields("Dew-point (C)"), "Avg of Dew-point (C)", xlAverage
       .AddDataField oPT.PivotFields("RHum (%)"), "Avg RHum (%)", xlAverage
       .AddDataField oPT.PivotFields("Pressure (mbar)"), "Avg Pressure (mbar)", xlAverage
       
       .PivotFields("Avg Pressure (mbar)").NumberFormat = "0"
       .PivotFields("Avg RHum (%)").NumberFormat = "0"
       .PivotFields("Avg of Dew-point (C)").NumberFormat = "0.0"
       .PivotFields("Avg Dry-bulb (C)").NumberFormat = "0.0"
       .PivotFields("Avg Dew-point (F)").NumberFormat = "0.0"
       .PivotFields("Avg Dry-bulb (F)").NumberFormat = "0.0"
       .ColumnGrand = False
       .RowGrand = False
    End With
    
    oPT.TableRange1.Copy
    Range("T1").PasteSpecial xlPasteValues
    Range("U1").ClearContents
    
    Range("AB3:AE14").FormulaR1C1 = "=ROUND(RC[-7],1)"
    Range("AF3:AG14").FormulaR1C1 = "=ROUND(RC[-7],0)"
    Range("AB3:AG14").Copy
    Range("U3").PasteSpecial xlPasteValues
    Range("AB3:AG14").ClearContents
    
    Range("T2:Z2").Font.Bold = True
    'Columns("R:R").ColumnWidth = 11
    'Columns("R:R").ColumnWidth = 18
    
    Range("C:C").Delete 'Delete the temp monthly column
    
    Set oPT = Nothing
    
End Sub

Public Function ProcessTMYRequest(sSiteID As String, sOutput As String) As Boolean
   'Called by Private Sub cmdOK_Click in UserFormDataDownload
   'Calls Public Function GetTMY3Data
   'Calls Public Function ImportTMY3File

'process tmy data request

On Error GoTo ErrorHandler
    Const csProc As String = "ProcessTMYRequest"
    Dim blocalsuspend As Boolean
    Dim sResult As String
    Dim sSite As String
    Dim bResult As Boolean
    Dim bKeep As Boolean
    Dim sErr As String
    
    blocalsuspend = Not gbSuspended
    If Not gbSuspended Then Call SuspendStart
    Application.StatusBar = "Retrieving TMY data for " & sSiteID
    sResult = GetTMY3Data(sSiteID, sErr)
    If Len(sResult) = 0 Then
        Call ShowError("Could not get TMY3 data for station " & sSiteID & ". " & sErr, vbOKOnly + vbInformation, "", 0)
        GoTo ProcExit
    End If
    Application.StatusBar = "Importing TMY data for " & sSiteID
    bResult = ImportTMY3File(sResult, sOutput, True)
    On Error Resume Next
    RmDir Left$(sResult, InStrRev(sResult, "\") - 1)   'temporary download folder, now empty
    On Error GoTo ErrorHandler
    
    ProcessTMYRequest = bResult
ProcExit:
    On Error Resume Next
    If gbSuspended And blocalsuspend Then Call SuspendEnd(csProc)
    ClearStatusBar
    Exit Function

ErrorHandler:
    'add more robust error messaging later
'    If InStr(err.Description, "No cells were found") > 0 Then 'no sites for that state
'        MsgBox "There are no sites for that state. Try selecting another state.", vbOKOnly + vbInformation, "No Sites found"
'        Resume ProcExit
'    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
        'MsgBox "Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly
'    End If
    Resume ProcExit
    Resume
    
End Function

'_______________________________________________________________________________________
' NOAA NCEI hourly temperature download (GHCNh)
'
' Source: NOAA NCEI Access Data Service, dataset
'   "global-historical-climatology-network-hourly" (GHCNh), the successor to the
'   Integrated Surface Database (ISD). No API token is required.
'   https://www.ncei.noaa.gov/access/services/data/v1
'   https://www.ncei.noaa.gov/products/global-historical-climatology-network-hourly
'
' ECAM's site list (NCDC_Sites) stores ISD station IDs as USAF(6)+WBAN(5), e.g.
' "72503014732". US stations with a WBAN number map to GHCNh IDs as
' "USW000" + WBAN, e.g. "USW00014732". Stations without a WBAN (WBAN = 99999)
' have no direct GHCNh equivalent and are reported as unavailable.
'
' Replaces the retired NCDC REST (www7.ncdc.noaa.gov) and CDO v2 JSON downloads.
'_______________________________________________________________________________________

Public Function GHCNhStationID(sISDStationID As String) As String
   'Called by Public Function ProcessNCEIRequest
   'Convert an ISD USAF-WBAN station ID (11 digits) to a GHCNh station ID.
   'Returns "" when the station has no WBAN number.
   Dim sID As String
   Dim sWBAN As String

   sID = Trim$(sISDStationID)
   If Len(sID) = 11 And IsNumeric(sID) Then
      sWBAN = Right$(sID, 5)
      If sWBAN <> "99999" Then GHCNhStationID = "USW000" & sWBAN
   ElseIf Len(sID) = 11 Then
      GHCNhStationID = sID   'already a GHCN-style ID
   End If
End Function

Private Function GetNCEIHourlyCSV(sStation As String, dStart As Date, dEnd As Date, ByRef sErr As String) As String
   'Called by Public Function ProcessNCEIRequest
   'Returns the CSV response text, or "" on failure (with sErr set).
   On Error GoTo ProcErr
   Const csNCEIBaseURL As String = "https://www.ncei.noaa.gov/access/services/data/v1"
   Const csNCEIDataset As String = "global-historical-climatology-network-hourly"
   Dim oHttp As Object
   Dim sURL As String
   Dim iTry As Integer

   sURL = csNCEIBaseURL & "?dataset=" & csNCEIDataset & _
      "&stations=" & sStation & _
      "&startDate=" & Format(dStart, "yyyy-mm-dd") & _
      "&endDate=" & Format(dEnd, "yyyy-mm-dd") & _
      "&dataTypes=DATE,temperature,temperature_Quality_Code&format=csv"
   If gcbDebug Then Debug.Print sURL

   For iTry = 1 To 3
      Set oHttp = CreateObject("MSXML2.ServerXMLHTTP.6.0")
      oHttp.setTimeouts 15000, 15000, 120000, 300000
      oHttp.Open "GET", sURL, False
      oHttp.send
      If oHttp.Status = 200 Then
         GetNCEIHourlyCSV = oHttp.responseText
         sErr = ""
         Exit Function
      ElseIf oHttp.Status >= 400 And oHttp.Status < 500 Then
         sErr = "NOAA server returned " & oHttp.Status & " " & oHttp.statusText
         Exit Function    'request problem; retrying will not help
      End If
      sErr = "NOAA server returned " & oHttp.Status & " " & oHttp.statusText
      Application.Wait Now + TimeValue("00:00:05")
   Next iTry

ProcExit:
   Set oHttp = Nothing
   Exit Function

ProcErr:
   sErr = "Could not reach NOAA (" & err.Number & ": " & err.Description & ")"
   If gcbDebug Then Debug.Print sErr
   Resume ProcExit

End Function

Private Function NCEISafeRequestDate(dValue As Date, bIsStart As Boolean) As Date
   'Called by Public Function ProcessNCEIRequest
   'The NCEI service misreads request dates in the week containing Jan 1
   '(as early as Dec 26) as belonging to the following year, e.g. startDate
   '2024-12-30 is treated as 2025-12-30. Keep request boundaries off Dec 26-31:
   'move a start back to Dec 25 and an end forward to Jan 1. Rows outside the
   'wanted window are filtered out after download.
   NCEISafeRequestDate = dValue
   If Month(dValue) = 12 And Day(dValue) >= 26 Then
      If bIsStart Then
         NCEISafeRequestDate = DateSerial(Year(dValue), 12, 25)
      Else
         NCEISafeRequestDate = DateSerial(Year(dValue) + 1, 1, 1)
      End If
   End If
End Function

Private Function NCEIQualityOK(sCode As String) As Boolean
   'Called by Public Function ProcessNCEIRequest
   'GHCNh: blank = passed QC. Legacy ISD codes 0,1,4,5,9 = passed/not checked.
   'Any other code (GHCNh letter flags, ISD 2,3,6,7) marks a suspect value.
   Select Case Trim$(sCode)
      Case "", "0", "1", "4", "5", "9"
         NCEIQualityOK = True
      Case Else
         NCEIQualityOK = False
   End Select
End Function

Private Function ParseISODateTime(sValue As String, ByRef dOut As Date) As Boolean
   'Called by Public Function ProcessNCEIRequest
   'Parses "yyyy-mm-ddThh:nn:ss"
   On Error GoTo ProcErr
   If Len(sValue) < 16 Then Exit Function
   dOut = DateSerial(CInt(Mid$(sValue, 1, 4)), CInt(Mid$(sValue, 6, 2)), CInt(Mid$(sValue, 9, 2))) + _
          TimeSerial(CInt(Mid$(sValue, 12, 2)), CInt(Mid$(sValue, 15, 2)), 0)
   ParseISODateTime = True
   Exit Function
ProcErr:
   ParseISODateTime = False
End Function

Private Function IsUSDaylightTime(dLocalStd As Date) As Boolean
   'Called by Public Function ProcessNCEIRequest
   'US rules since 2007: from 2am on the second Sunday in March
   'to 2am on the first Sunday in November (same rule ECAM used before).
   Dim iYr As Integer
   Dim dBegin As Double
   Dim dFinish As Double
   iYr = Year(dLocalStd)
   dBegin = CDbl(DateSerial(iYr, 3, 15)) - Weekday(DateSerial(iYr, 3, 7)) + 2 / 24
   dFinish = CDbl(DateSerial(iYr, 11, 8)) - Weekday(DateSerial(iYr, 11, 7)) + 2 / 24
   IsUSDaylightTime = (CDbl(dLocalStd) >= dBegin And CDbl(dLocalStd) <= dFinish)
End Function

Private Function StripQuotes(ByVal s As String) As String
   s = Trim$(s)
   If Len(s) >= 2 Then
      If Left$(s, 1) = """" And Right$(s, 1) = """" Then s = Mid$(s, 2, Len(s) - 2)
   End If
   StripQuotes = s
End Function

Public Function ProcessNCEIRequest(sSiteID As String, sSiteName As String, dStart As Date, dEnd As Date, sOutput As String, _
   Optional sTimeZone As String = "UTC", Optional iTimeOffset As Integer = 0, Optional bDST As Boolean) As Boolean
   'Called by Private Sub cmdOK_Click in UserFormDataDownload
   'Calls GHCNhStationID, GetNCEIHourlyCSV, NCEIQualityOK, ParseISODateTime, IsUSDaylightTime

   'Downloads hourly dry-bulb temperature for one station into sheet sOutput.
   'Output columns (the last two are what RollupHrToDay resamples):
   '  A Station | B SiteName | C DateTime (GMT) | D Temp (C) | E DateTime (<tz>) | F Temp (F)
   'Returns True if any data was written.
   On Error GoTo ErrorHandler
   Const csProc As String = "ProcessNCEIRequest"
   Const ciCols As Integer = 6
   Dim blocalsuspend As Boolean
   Dim wksOut As Worksheet
   Dim rData As Range
   Dim vLines As Variant
   Dim vFields As Variant
   Dim vOut() As Variant
   Dim sStation As String
   Dim sCSV As String
   Dim sErr As String
   Dim sLine As String
   Dim dTmp As Date
   Dim dTmp2 As Date
   Dim dLastDay As Date
   Dim dGMT As Date
   Dim dLastGMT As Date
   Dim dLocal As Date
   Dim dblTempC As Double
   Dim lLine As Long
   Dim lRows As Long
   Dim lNextRow As Long
   Dim lTotalRows As Long
   Dim iColDate As Integer
   Dim iColTemp As Integer
   Dim iColQC As Integer
   Dim i As Integer

   blocalsuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart
   Application.StatusBar = "Retrieving data for " & sSiteName

   sStation = GHCNhStationID(sSiteID)
   If sStation = "" Then
      Call ShowError("NOAA does not publish current hourly data for station " & sSiteID & " (" & sSiteName & "). " & _
         "Please choose a nearby airport station.", vbOKOnly + vbInformation, "", 0)
      GoTo ProcExit
   End If

   'Clear or create the output sheet, write headers
   If SheetExists(sOutput) Then
      Set wksOut = ActiveWorkbook.Worksheets(sOutput)
      wksOut.Cells.Clear
   Else
      Set wksOut = Worksheets.Add
      wksOut.Name = sOutput
   End If
   wksOut.Range("A1").Resize(1, ciCols).Value = Array("Station", "SiteName", "DateTime (GMT)", "Temp (C)", _
      "DateTime (" & sTimeZone & ")", "Temp (F)")
   lNextRow = 2

   'Work in whole days
   dTmp = Int(dStart)
   dLastDay = Int(dEnd)
   Do While dTmp <= dLastDay
      'One request per calendar year (keeps responses a manageable size)
      dTmp2 = DateSerial(Year(dTmp), 12, 31)
      If dTmp2 > dLastDay Then dTmp2 = dLastDay
      Application.StatusBar = "Retrieving data for " & sSiteName & ": " & Format(dTmp, "m/d/yyyy") & " to " & Format(dTmp2, "m/d/yyyy")

      sCSV = GetNCEIHourlyCSV(sStation, NCEISafeRequestDate(dTmp, True), NCEISafeRequestDate(dTmp2, False), sErr)
      If sErr <> "" Then GoTo Failed

      vLines = Split(Replace(sCSV, vbCr, ""), vbLf)
      If UBound(vLines) < 1 Then GoTo NextChunk

      'locate columns from the header row
      iColDate = -1: iColTemp = -1: iColQC = -1
      vFields = Split(vLines(0), ",")
      For i = 0 To UBound(vFields)
         Select Case StripQuotes(CStr(vFields(i)))
            Case "DATE": iColDate = i
            Case "temperature": iColTemp = i
            Case "temperature_Quality_Code": iColQC = i
         End Select
      Next i
      If iColDate < 0 Or iColTemp < 0 Then
         sErr = "Unexpected response from NOAA: " & Left$(sCSV, 200)
         GoTo Failed
      End If

      ReDim vOut(1 To UBound(vLines), 1 To ciCols)
      lRows = 0
      For lLine = 1 To UBound(vLines)
         sLine = vLines(lLine)
         If Len(sLine) > 0 Then
            vFields = Split(sLine, ",")
            If UBound(vFields) >= iColTemp And UBound(vFields) >= iColDate Then
               If StripQuotes(CStr(vFields(iColTemp))) <> "" Then
                  If iColQC >= 0 And UBound(vFields) >= iColQC Then
                     If Not NCEIQualityOK(StripQuotes(CStr(vFields(iColQC)))) Then GoTo NextLine
                  End If
                  If Not ParseISODateTime(StripQuotes(CStr(vFields(iColDate))), dGMT) Then GoTo NextLine
                  If dGMT < dTmp Or dGMT >= dTmp2 + 1 Then GoTo NextLine   'outside requested window
                  If dGMT <= dLastGMT Then GoTo NextLine   'one value per timestamp, no overlap
                  dblTempC = Val(StripQuotes(CStr(vFields(iColTemp))))

                  dLocal = dGMT + iTimeOffset / 24
                  If bDST Then
                     If IsUSDaylightTime(dLocal) Then dLocal = dLocal + 1 / 24
                  End If

                  lRows = lRows + 1
                  vOut(lRows, 1) = sSiteID
                  vOut(lRows, 2) = sSiteName
                  vOut(lRows, 3) = dGMT
                  vOut(lRows, 4) = dblTempC
                  vOut(lRows, 5) = dLocal
                  vOut(lRows, 6) = Round(dblTempC * 9 / 5 + 32, 2)
                  dLastGMT = dGMT
               End If
            End If
         End If
NextLine:
      Next lLine

      If lRows > 0 Then
         wksOut.Cells(lNextRow, 1).Resize(lRows, ciCols).Value = vOut
         lNextRow = lNextRow + lRows
         lTotalRows = lTotalRows + lRows
      End If
NextChunk:
      dTmp = dTmp2 + 1
   Loop

   If lTotalRows = 0 Then
      sErr = "NOAA returned no temperature data for " & sSiteName & " (" & sStation & ") between " & _
         Format(dStart, "m/d/yyyy") & " and " & Format(dEnd, "m/d/yyyy") & "."
      GoTo Failed
   End If

   With wksOut
      .Range("A2").Resize(lTotalRows, 1).NumberFormat = "@"
      .Range("A2").Resize(lTotalRows, 1).Value = .Range("A2").Resize(lTotalRows, 1).Value
      .Range("C2").Resize(lTotalRows, 1).NumberFormat = "m/d/yyyy h:mm AM/PM"
      .Range("E2").Resize(lTotalRows, 1).NumberFormat = "m/d/yyyy h:mm AM/PM"
      .Range("A1").Resize(lTotalRows + 1, ciCols).Sort key1:=.Range("C1"), order1:=xlAscending, HEADER:=xlYes
      .Range("A1").Resize(1, ciCols).EntireColumn.AutoFit
   End With
   Set rData = wksOut.Range("A1")
   ActiveWorkbook.Names.Add "WthrSiteActual", RefersTo:=rData.Offset(1, 1).Value

   ProcessNCEIRequest = True
   GoTo ProcExit

Failed:
   If gcbDebug Then Debug.Print csProc & ": " & sErr
   Call ShowError(sErr, vbOKOnly + vbInformation, "", 0)
   If Not wksOut Is Nothing Then
      wksOut.Cells(lNextRow, 1).Value = "Data retrieval failed for " & sSiteID & ", " & dStart & " to " & dEnd & ". " & sErr
   End If

ProcExit:
   On Error Resume Next
   Set rData = Nothing
   Set wksOut = Nothing
   If gbSuspended And blocalsuspend Then Call SuspendEnd(csProc)
   ClearStatusBar
   Exit Function

ErrorHandler:
   If gcbDebug Then Debug.Print err.Number & "-" & err.Description
   Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
   Resume ProcExit
   Resume

End Function

Public Sub DownloadData()
    UserFormDataDownload.Show
End Sub

Public Function RollupHrToDay(sSourceSheetName As String, sDestSheetName As String) As Boolean
   'Called by Private Sub cmdOK_Click in UserFormDataDownload
   'Calls CreatePtsList
   'Calls Resample

   'Rollup hourly data to daily

   On Error GoTo ErrorHandler
   Const csProc As String = "RollupHrtoDay"
   Dim blocalsuspend As Boolean
    
   Dim wksHour As Worksheet
   Dim wksDay As Worksheet
   Dim wksPts As Worksheet
   Dim rngTimeStamps As Range
   Dim sTimeHdr As String
   Dim sHrlyResampleName As String

   blocalsuspend = Not gbSuspended
   If Not gbSuspended Then Call SuspendStart
   Application.StatusBar = "Rolling up data to daily level..."

   If SheetExists(sSourceSheetName) Then
      Set wksHour = ActiveWorkbook.Worksheets(sSourceSheetName)
   Else
      Call ShowError("Hourly data worksheet doesn't exist. Quitting from (" & csProc & ").", vbOKOnly, "", 0)
      RollupHrToDay = False
      GoTo ProcExit
   End If
            
   sHrlyResampleName = sSourceSheetName & "_0"
        
   'set global variables for resample
   ReDim rngDataSections(1 To 1)
   ReDim rngDateTimeHdrs(1 To 1)

   'First do hourly resample
   Set WSdata = wksHour
   Set rngData = WSdata.Range(WSdata.Range("A1").End(xlToRight).Offset(0, -1).End(xlDown), WSdata.Range("A1").End(xlToRight))
   dblIntervalToFill = 0.1257 '181 minutes
   dblIntervalToFillCOV = 0.1257 '181 minutes
   dblIntervalResample = 1 / 24
   dblMaxFillInterval = dblIntervalToFill
   iDateTimeHdrs = 1
   iDateTimeHdr = 1
    
   Set rngTimeStamps = rngData.Columns(1)
   dblTimeStampMin = Application.WorksheetFunction.Min(rngTimeStamps)
   dblTimeStampMax = Application.WorksheetFunction.Max(rngTimeStamps)

   lngRowsResample = Int((dblTimeStampMax - dblTimeStampMin) / dblIntervalResample)

   If rngDateTimeHdrsAll Is Nothing Then Set rngDateTimeHdrsAll = WSdata.Range("A1")

   'Set rngDateTimeHdrsAll(1) = WSdata.Range("A1") 'array
   Set rngDataHeaders = rngData.Rows(1)  'WSdata.Range("A1")
   Set rngDataSections(1) = rngData
     
   ActiveWorkbook.Names.Add Name:="IntervalResample", RefersTo:=dblIntervalResample
   'Create points sheet wsPtsList
   'Is there a way to call the function that normally builds the pts list?
   Call CreatePtsList("Resample: Interpolate Average")
    
   Call Resample(True)
    
   If SheetExists("Resample") Then
      If SheetExists(sHrlyResampleName) Then
         ActiveWorkbook.Worksheets(sHrlyResampleName).Delete
      End If
      ActiveWorkbook.Worksheets("Resample").Name = sHrlyResampleName
      Set wksHour = ActiveWorkbook.Worksheets(sHrlyResampleName)
      With wksHour
         .Range("A5").Value = "DateTime (" & gsTimeZone & ")"
         .Range(.Range("A6"), .Range("A6").End(xlDown)).Offset(0, 2).FormulaR1C1 = "=ROUND(RC[-1],2)"
         .Range(.Range("A6"), .Range("A6").End(xlDown)).Offset(0, 2).Copy
         .Range("B6").PasteSpecial xlPasteValues
         .Range(.Range("A6"), .Range("A6").End(xlDown)).Offset(0, 2).ClearContents
      End With
   Else
      Call ShowError("Resampling error in " & csProc, vbOKOnly, "", 0)
      GoTo ProcExit
   End If


   'Now do daily resample from resampled hourly
   wksHour.Range("A5:B5").AutoFilter Field:=2, Criteria1:="NA", Criteria1:="#Value!"
   wksHour.Range("A5:B" & wksHour.UsedRange.Rows.Count + 6).Offset(1).SpecialCells(xlCellTypeVisible).EntireRow.Delete
   wksHour.Range("A5:B5").AutoFilter
    
   Set WSdata = wksHour
   '    Set rngData = WSdata.UsedRange
   '   Set rngData = WSdata.Range(WSdata.Range("A1").End(xlToRight).Offset(0, -1).End(xlDown), WSdata.Range("A1").End(xlToRight))
   Set rngData = WSdata.Range(WSdata.Range("A5").End(xlToRight).Offset(0, -1).End(xlDown), WSdata.Range("A5").End(xlToRight))
   dblIntervalToFill = 2.0004 '2880 minutes
   dblIntervalToFillCOV = 2
   '    dblIntervalToFill = 0.1257 '181 minutes
   '    dblIntervalToFillCOV = 0.1257 '181 minutes
   dblIntervalResample = 1
   dblMaxFillInterval = dblIntervalToFill
   iDateTimeHdrs = 1
   iDateTimeHdr = 1
    
   Set rngTimeStamps = rngData.Columns(1)
   dblTimeStampMin = Application.WorksheetFunction.Min(rngTimeStamps)
   dblTimeStampMax = Application.WorksheetFunction.Max(rngTimeStamps)

   lngRowsResample = Int((dblTimeStampMax - dblTimeStampMin) / dblIntervalResample)

   '    If rngDateTimeHdrsAll Is Nothing Then Set rngDateTimeHdrsAll = WSdata.Range("A1")
   'Set rngDateTimeHdrsAll = WSdata.Range("A1")
   Set rngDateTimeHdrsAll = WSdata.Range("A5")

   'Set rngDateTimeHdrsAll(1) = WSdata.Range("A1") 'array
   Set rngDataHeaders = rngData.Rows(1)  'WSdata.Range("A1")
   Set rngDataSections(1) = rngData
     
   ActiveWorkbook.Names.Add Name:="IntervalResample", RefersTo:=dblIntervalResample
   'Create points sheet wsPtsList
   'Is there a way to call the function that normally builds the pts list?
   Call CreatePtsList("Resample: Time Weighted Average")
    
   Call Resample(True)
    
   If SheetExists("Resample") Then
      If SheetExists(sDestSheetName) Then
         ActiveWorkbook.Worksheets(sDestSheetName).Delete
      End If
      ActiveWorkbook.Worksheets("Resample").Name = sDestSheetName
      Set wksDay = ActiveWorkbook.Worksheets(sDestSheetName)
      wksDay.Range("A5").Value = "Date (" & gsTimeZone & ")"
      wksDay.Range(wksDay.Range("A6"), wksDay.Range("A6").Offset(lngRowsResample, 0)).NumberFormat = "m/d/yyyy;@"
      'Resample already moves daily (interval = 1) timestamps back one day, so the
      'daily totals line up with the original and hourly data without shifting B6 here.
      'A more thorough adjustment would be,
      'for each dependent variable using an up-sampled weighted time average or sum,
      'to adjust the times down by one-half of the time interval.
      'However, this is more complex so the only adjustment now (11/14/2017) is for automated weather downloads.
      With wksDay
         .Range("A5").Value = "DateTime (" & gsTimeZone & ")"
         .Range(.Range("A6"), .Range("A6").End(xlDown)).Offset(0, 2).FormulaR1C1 = "=ROUND(RC[-1],1)"
         .Range(.Range("A6"), .Range("A6").End(xlDown)).Offset(0, 2).Copy
         .Range("B6").PasteSpecial xlPasteValues
         .Range(.Range("A6"), .Range("A6").End(xlDown)).Offset(0, 2).ClearContents
      End With
      
   Else
      Call ShowError("Resampling error in " & csProc, vbOKOnly, "", 0)
      GoTo ProcExit
   End If
    
   RollupHrToDay = True
    
ProcExit:
   On Error Resume Next
   Set wksPts = Nothing
   Set wksDay = Nothing
   Set wksHour = Nothing
   Set rngTimeStamps = Nothing
    
   If gbSuspended And blocalsuspend Then Call SuspendEnd(csProc)
   ClearStatusBar

   Exit Function

ErrorHandler:
   'add more robust error messaging later
   '    If InStr(err.Description, "No cells were found") > 0 Then 'no sites for that state
   '        MsgBox "There are no sites for that state. Try selecting another state.", vbOKOnly + vbInformation, "No Sites found"
   '        Resume ProcExit
   '    Else
   Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
   'MsgBox "Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly
   '    End If
   Resume ProcExit
   Resume
    
End Function 'RollupHrtoDay

Public Sub CreatePtsList(strResampleMethod As String)
   'Called by Public Function RollupHrToDay

'create the points sheet that Resample relies on.

On Error GoTo ErrorHandler
    Const csProc As String = "CreatePtsList"
    Dim blocalsuspend As Boolean
    Dim wksPts As Worksheet
    Dim sTimeHdr As String

    blocalsuspend = Not gbSuspended
    If Not gbSuspended Then Call SuspendStart

    If SheetExists("wsPtsList") Then
        Set wksPts = ActiveWorkbook.Worksheets("wsPtsList")
        wksPts.Cells.Clear
    Else
        Set wksPts = ActiveWorkbook.Worksheets.Add
        wksPts.Name = "wsPtsList"
    End If
    rngDataSections(1).Resize(1).Copy
    wksPts.Range("A6").PasteSpecial xlPasteValues, Transpose:=True
    sTimeHdr = wksPts.Range("A6").Value
    rngDataSections(1).Resize(1).Offset(0, 1).Copy
    wksPts.Range("G6").PasteSpecial xlPasteValues, Transpose:=True
    wksPts.Range("B6") = "Timestamp"
    wksPts.Range("B7") = "Data"
    wksPts.Range("H6") = "Analog"
    wksPts.Range("I6") = strResampleMethod
    wksPts.Range("D6") = wksPts.Range("A6")

ProcExit:
    On Error Resume Next
    Set wksPts = Nothing
    
    If gbSuspended And blocalsuspend Then Call SuspendEnd(csProc)
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
'    If InStr(err.Description, "No cells were found") > 0 Then 'no sites for that state
'        MsgBox "There are no sites for that state. Try selecting another state.", vbOKOnly + vbInformation, "No Sites found"
'        Resume ProcExit
'    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0)
        MsgBox "Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly
'    End If
    Resume ProcExit
    Resume

End Sub

'This modules uses late binding and therefore should not require an explicit reference to Outlook,
'however Outlook must be properly installed and configured on the machine using this module
'Module works with Excel and Access

Public Function GetOutlook() As Boolean
'get or start an Outlook instance and assign it to oOutl
'returns True if successful, False otherwise
    If oOutl Is Nothing Then
        Debug.Print "~"
        On Error Resume Next
        err.Clear
        Set oOutl = GetObject(, "Outlook.Application")
        If err.Number Then
            err.Clear
            Set oOutl = CreateObject("Outlook.Application")
        End If
    End If
    GetOutlook = Not (oOutl Is Nothing)
    On Error GoTo 0
End Function

Public Function ConvertTime(DT As Date, Optional TZfrom As String = "UTC", _
                                 Optional TZto As String = "Pacific Standard Time") As Date
'***Is Outlook is required to use this?
'convert datetime with hour from Source time zone to Target time zone
'this version using Outlook, properly handles Dailight Saving Times, including for past and future dates
'it includes a fix for the fact that ConvertTime seems to strip the seconds
    Dim TZones As Object
    Dim sourceTZ As Object
    Dim destTZ As Object
    Dim seconds As Single
    Dim dStart As Date
    Dim dEnd As Date
    Dim iYear As Integer
    
    If GetOutlook Then
        'fix for ConvertTime stripping the seconds
        'seconds = Second(DT) / 86400    'save the seconds as DateTime (86400 = 24*60*60)
        Set TZones = oOutl.TimeZones
        Set sourceTZ = TZones.Item(TZfrom)
        Set destTZ = TZones.Item(TZto)
        ConvertTime = TZones.ConvertTime(DT, sourceTZ, destTZ)  ' + seconds    'add the stripped seconds
    Else 'No outlook to convert time, do rough conversion
        'assume using the 2007 rule, will not work for Arizona or anywhere that doesn't use daylight saving time
        'begins at 2:00 a.m. on the second Sunday of March and
        'ends at 2:00 a.m. on the first Sunday of November
        iYear = Year(DT)
        '2nd sunday DATE(2010, 12, 1) + MOD(-WEEKDAY(DATE(2010,12,1), 2), 7)
        
        'if dt <
        
    End If
End Function

Sub test_ConvertTime()
    Dim t As Date
    Dim rng As Range
    Dim oCell As Range
    Dim vResult As Variant
    Dim iOffset As Integer
    Dim sTimeZone As String
    Dim iUTCOffset As Integer
    
    t = #1/23/2017 6:15:05 AM#
    
    Set rng = ThisWorkbook.Sheets("Lists").Range("ListTimeZones")
    For Each oCell In rng.Resize(rng.Rows.Count - 1, 1).Offset(1, 1)
        sTimeZone = oCell.Value
        'sTimeZone = "Pacific Standard Time"
        Debug.Print sTimeZone
        If (t - ConvertTime(t, TZto:=sTimeZone) > 0) Then
            iUTCOffset = "-1"
        Else
            iUTCOffset = "1"
        End If
        'Debug.Print iUTCOffset * Format(t - ConvertTime(t, TZto:=sTimeZone), "h")
        oCell.Offset(, 1).Value = iUTCOffset * Format(t - ConvertTime(t, TZto:=sTimeZone), "h")
    Next 'oCell
    
    t = #1/23/2017 6:15:05 AM#
'    sTimeZone = "US Eastern Standard Time"
'    sTimeZone = "West Bank Standard Time"
'    sTimeZone = "Pacific Standard Time"
    Debug.Print sTimeZone, t - ConvertTime(t, TZto:=sTimeZone) > 0, Format(t - ConvertTime(t, TZto:=sTimeZone), "h"), t, ConvertTime(t, TZto:=sTimeZone)
    
    'vResult = RegistryGetValue(HKEY_LOCAL_MACHINE, "SOFTWARE\Microsoft\Windows NT\CurrentVersion\Time Zones\Pacific Standard Time", "TZI")
    'Debug.Print vResult
    
End Sub


