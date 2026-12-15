Attribute VB_Name = "modXML"

'===========================================================================
'Copyright 2017 SBW Consulting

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

Public Sub GenerateModelXML()
'Generate an xml file with all the model data and parameters
On Error GoTo ErrorHandler
    Const csProc As String = "GenerateModelXML"
   
    Dim oDom As DOMDocument
    Dim oRootElemSheet As IXMLDOMElement
    Dim oModelElem As IXMLDOMElement
    Dim oDomAttribute As IXMLDOMAttribute
    Dim oSubModElem As IXMLDOMElement
    Dim oRawDataElem As IXMLDOMElement
    Dim oPointsElem As IXMLDOMElement
    Dim oOnePointElem As IXMLDOMElement
    Dim oElem As IXMLDOMElement
    Dim fs As FileSystemObject
    Dim wks As Worksheet
    Dim rModel As Range
    Dim rCurrent As Range
    Dim aSubModels(2, 1) As String
    Dim iModel As Integer
    Dim iOffset As Integer
    Dim iSubModel As Integer
    Dim iPointCols As Integer
    Dim sOutputFileName As String
    Dim sSheetName As String
    Dim sSubModel As String
    Dim sElemName As String
    Dim sElemText As String
        
    Set oDom = New DOMDocument
    Set fs = New FileSystemObject
    
    Set wks = ActiveSheet
    sSheetName = wks.Name
    Set rModel = wks.Range("B2")
    
    sSubModel = "CPStats"
    aSubModels(0, 0) = 1
    aSubModels(0, 1) = "Low"
    aSubModels(1, 0) = 1
    aSubModels(1, 1) = "Mid"
    aSubModels(2, 0) = 1
    aSubModels(2, 1) = "High"
    
    'check that it's a model sheet
    If Not ActiveSheet.Range("B2").Value = "Model Type" Then
        MsgBox "You are not on a model sheet. Go to a sheet with a model and try again.", vbOKOnly, "Not on Model Sheet"
        GoTo ProcExit
    End If
    sOutputFileName = GetFileName
    If sOutputFileName = "" Then
        GoTo ProcExit
    End If
            
    ' Creates root element - Sheet
    Set oRootElemSheet = oDom.CreateElement("Sheet")
    oDom.appendChild oRootElemSheet
    Call AddElementAttrib(oDom, oRootElemSheet, "Name", sSheetName)
    
    'loop through each model
    iModel = 0
    While Not rModel.Value = ""
        Set rCurrent = rModel
        iModel = iModel + 1
        ' Creates Model element
        Set oModelElem = AddElement(oDom, oRootElemSheet, "Model")
        Call AddElementAttrib(oDom, oModelElem, "Index", CStr(iModel))
        
        'Stats section
        iOffset = 0
        Do Until rCurrent.Offset(iOffset, 0).Value = ""
            sElemName = rCurrent.Offset(iOffset, 0).Value
            sElemText = rCurrent.Offset(iOffset, 1).Value
            Set oElem = AddElement(oDom, oModelElem, sElemName, sElemText)
            iOffset = iOffset + 1
        Loop
        
        'Change point Stats
        For iSubModel = LBound(aSubModels, 1) To UBound(aSubModels, 1)
            If Not rModel.Offset(1, 2 + iSubModel) = "" Then
                Set rCurrent = rModel.Offset(1, 2 + iSubModel)
                sElemName = sSubModel
                sElemText = aSubModels(iSubModel, 1)
                Set oSubModElem = AddElement(oDom, oModelElem, sElemName)
                sElemName = "Type"
                sElemText = aSubModels(iSubModel, 1)
                Set oElem = AddElement(oDom, oSubModElem, sElemName, sElemText)
                iOffset = 0
                Do Until rCurrent.Offset(iOffset, -(2 + iSubModel)).Value = ""
                    sElemName = rCurrent.Offset(iOffset, -(2 + iSubModel)).Value
                    sElemText = rCurrent.Offset(iOffset, 0).Value
                    Set oElem = AddElement(oDom, oSubModElem, sElemName, sElemText)
                    iOffset = iOffset + 1
                Loop
            End If
        Next 'isubmodel
        
        'Data
        Set oRawDataElem = AddElement(oDom, oModelElem, "Data")

        'Criteria
        Set rCurrent = rModel.Offset(33, 0)     '###Change to use submodell reference
        sElemText = Mid(CleanElemName(rCurrent.Offset(5, 2)), 4)
        Set oModelElem = AddElement(oDom, oRawDataElem, "InputName", sElemText)
        sElemText = CleanElemName(rCurrent.Offset(0, 1))
        Set oModelElem = AddElement(oDom, oRawDataElem, rCurrent.Value, sElemText)
        sElemText = CleanElemName(rCurrent.Offset(1, 1))
        Set oModelElem = AddElement(oDom, oRawDataElem, rCurrent.Offset(1).Value, sElemText)
        
        'datapoints
        Set oPointsElem = AddElement(oDom, oRawDataElem, "Points")

        Set rCurrent = rModel.Offset(37, 0) '###Change to use pt1Firstdatacell reference
        iPointCols = rCurrent.End(xlToRight).Column - rModel.Column
        
        iOffset = 1
        Do Until rCurrent.Offset(iOffset, 0).Value = ""
            Set oOnePointElem = AddElement(oDom, oPointsElem, "Point")
            For iSubModel = 0 To iPointCols
                sElemName = rCurrent.Offset(0, iSubModel).Value
                sElemText = CStr(rCurrent.Offset(iOffset + 1, iSubModel).Value)
                Set oSubModElem = AddElement(oDom, oOnePointElem, sElemName, sElemText)
            Next iSubModel
            iOffset = iOffset + 1
        Loop
        
        'Residual2Trend
        Set oPointsElem = AddElement(oDom, oRawDataElem, "ResidualsTrend")
        sElemName = "Slope"
        sElemText = WorksheetFunction.Slope(Range("pt" & iModel & "Field08"), Range("pt" & iModel & "Field0Category"))
        Set oElem = AddElement(oDom, oPointsElem, sElemName, sElemText)
        sElemName = "Intercept"
        sElemText = WorksheetFunction.Intercept(Range("pt" & iModel & "Field08"), Range("pt" & iModel & "Field0Category"))
        Set oElem = AddElement(oDom, oPointsElem, sElemName, sElemText)
                
        Set rModel = rModel.Offset(0, 2).End(xlToRight)
        'Debug.Print rModel.Address
    Wend
    
   ' Saves XML data to disk.
    oDom.Save (sOutputFileName) ' & "\" & sSheetName & "_Model_" & Format(Now, "m_dd_yyyy_h_n.xml"))
    
ProcExit:
    On Error Resume Next
    Set oDom = Nothing
    Set oElem = Nothing
    Set oModelElem = Nothing
    Set oDomAttribute = Nothing
    Set oSubModElem = Nothing
    Set oRawDataElem = Nothing
    Set oPointsElem = Nothing
    Set oOnePointElem = Nothing
    Set fs = Nothing
    Set wks = Nothing
    Set rModel = Nothing
    Set rCurrent = Nothing
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
'    If err.Number = 5 Then
'        Call ShowError("There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected", 0)
'        'MsgBox "There doesn't appear to be a time column. Please select the headers again.", vbOKOnly + vbInformation, "No Time Header Selected"
'    Else
        Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0, "")
        'MsgBox "Error in " & csProc & ". " & Err.Number & ":" & Err.Description, vbOKOnly
'    End If
    Resume ProcExit
    Resume
    
End Sub

Public Sub AddElementAttrib(oDom As DOMDocument, oElem As IXMLDOMElement, sAttribName As String, sAttribValue As String)
'Adds attribute to the passed node
On Error GoTo ErrorHandler
    Const csProc As String = "AddElementAttrib"
    Dim oAttrib As IXMLDOMAttribute
    Dim sName As String
        
    Set oAttrib = oDom.createAttribute(sAttribName)
    oAttrib.NodeValue = sAttribValue
    oElem.setAttributeNode oAttrib
    
    Set oAttrib = Nothing
ProcExit:
    On Error Resume Next
    Set oAttrib = Nothing
    Exit Sub

ErrorHandler:
    'add more robust error messaging later
    Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0, "")
    Resume ProcExit
    Resume
    
End Sub

Public Function AddElement(oDom As DOMDocument, oParent As IXMLDOMElement, sElemName As String, Optional sText As String) As IXMLDOMElement
'Creates a new element, with a text values if passed, as a chlid of the passed node
On Error GoTo ErrorHandler
    Const csProc As String = "AddElement"
    Dim oElem As IXMLDOMElement
    Dim sName As String
        
    Set oElem = oDom.CreateElement(CleanElemName(sElemName))
    oParent.appendChild oElem
    If Not IsMissing(sText) Then
        oElem.Text = sText
    End If
    Set AddElement = oElem
    
    Set oElem = Nothing
ProcExit:
    On Error Resume Next
    Set oElem = Nothing
    Exit Function

ErrorHandler:
    'add more robust error messaging later
    Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0, "")
    Resume ProcExit
    Resume
End Function

Public Function CleanElemName(sElemName) As String
'remove illegal characters from the element name
On Error GoTo ErrorHandler
    Const csProc As String = "CleanElemName"
    Dim sChars As String
    Dim sCharacter As String
    Dim sName As String
    Dim sReplaceChar As String
    
    sReplaceChar = "_"
    sChars = "(),-.:=%"
    sName = Replace(sElemName, " ", "")
    Do Until sChars = ""
        sCharacter = Left(sChars, 1)
        sName = Replace(sName, sCharacter, sReplaceChar)
        sChars = Mid(sChars, 2)
    Loop

    CleanElemName = sName
ProcExit:
    On Error Resume Next
    Exit Function

ErrorHandler:
    'add more robust error messaging later
    Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0, "")
    Resume ProcExit
    Resume
End Function


Public Function GetFileName() As String
'prompt user for file save location and name
On Error GoTo ErrorHandler
    Const csProc As String = "GetFileName"
    
    Dim vFile As Variant
    Dim sFileName As String
    
    sFileName = ActiveWorkbook.Name
    sFileName = Left(sFileName, InStr(sFileName, ".") - 1)
    sFileName = sFileName & "_" & ActiveSheet.Name & "_Output"
    vFile = Application.GetSaveAsFilename(InitialFileName:=sFileName, filefilter:="XML Files (*.xml),*xml", Title:="Specifiy Filename")
    'Debug.Print vFile
    If vFile = False Then
        GetFileName = ""
    Else
        GetFileName = vFile
    End If
ProcExit:
    On Error Resume Next
    Exit Function

ErrorHandler:
    'add more robust error messaging later
    Call ShowError("Error in " & csProc & ". " & err.Number & ":" & err.Description, vbOKOnly, "", 0, "")
    Resume ProcExit
    Resume
End Function
