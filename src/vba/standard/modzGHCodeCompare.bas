Attribute VB_Name = "modzGHCodeCompare"
'===========================================================================
'Copyright 2016 SBW Consulting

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

Public Sub ExportAllCode(bCodeOnly As Boolean, Optional bCase As Boolean = False)
'exports all code to individual files
'file to export must be open and active prior to running (it will only export teh workbook this code is in )
'set flag for code only or full export. If code only then only the code portion of forms will be exported
'references needed:
'    'Microsoft Visual Basic For Applications Extensibility 5.3
'    'Microsoft Scripting Runtime

    Dim fs As FileSystemObject
    Dim cmpComponent As VBIDE.VBComponent
    Dim codeMod As VBIDE.CodeModule
    Dim SCode As String
    Dim strParentFldr As String
    Dim strFile As String
    Dim iFreeFile As Integer
    Dim strOutPutFile As String
    Dim bExport As Boolean
    Dim wkbSource As Excel.Workbook
    Dim szSourceWorkbook As String
    Dim szExportPath As String
    Dim szFileName As String
    Dim bIsAddin As Boolean
    Dim bwksCode As Boolean
        
    Set fs = New FileSystemObject
    bIsAddin = Workbooks(ThisWorkbook.Name).IsAddin
    Workbooks(ThisWorkbook.Name).IsAddin = False
    
    strOutPutFile = ActiveWorkbook.Path & "\" & ActiveWorkbook.Name & "_AllCode" & Format$(Now, "_yyyymmdd_hhnnss") & ".txt"
    szExportPath = ThisWorkbook.Path & "\BasCode\"
    strParentFldr = szExportPath & Replace(ActiveWorkbook.Name, ".", "_")
    If Not fs.FolderExists(szExportPath) Then
        fs.CreateFolder (szExportPath)
    End If
    
    szSourceWorkbook = ActiveWorkbook.Name
    Set wkbSource = Application.Workbooks(szSourceWorkbook)
    szExportPath = strParentFldr
    If wkbSource.VBProject.Protection = 1 Then
        MsgBox "The VBA in this workbook is protected," & _
            "not possible to export the code"
        Exit Sub
    End If
        
        
    
    For Each cmpComponent In wkbSource.VBProject.VBComponents
            bwksCode = False
            bExport = True
            szFileName = cmpComponent.Name
    
            'Concatenate the correct filename for export.
            Select Case cmpComponent.Type
                Case vbext_ct_ClassModule
                    szFileName = szFileName & ".cls"
                Case vbext_ct_MSForm
                    szFileName = szFileName & ".frm"
                Case vbext_ct_StdModule
                    szFileName = szFileName & ".bas"
                Case vbext_ct_Document
                    'This is a worksheet or workbook object.
                    'export the code
                    bwksCode = True
            End Select
            
            If bExport Then
                If Not fs.FolderExists(szExportPath) Then
                    fs.CreateFolder (szExportPath)
                End If
                ''' Export the component to a text file.
'                If fs.FileExists(szExportPath & "\" & szFileName) Then
'                    fs.DeleteFile (szExportPath & "\" & szFileName)
'                End If
                
                'may need to just export text
                If bCodeOnly Or bwksCode Then
                    If cmpComponent.CodeModule.CountOfLines > 0 Then
                        'this skips sheets without modules and the frx file for forms
                        If bCase Then
                            SCode = LCase(cmpComponent.CodeModule.Lines(1, cmpComponent.CodeModule.CountOfLines))
                        Else
                            SCode = cmpComponent.CodeModule.Lines(1, cmpComponent.CodeModule.CountOfLines)
                        End If
                         iFreeFile = FreeFile
                        Open szExportPath & "\" & szFileName For Output As #iFreeFile
                            Print #iFreeFile, SCode
                        Close #iFreeFile
                    End If
                Else
                    cmpComponent.Export szExportPath & "\" & szFileName
                End If
                
            ''' remove it from the project if you want
            '''wkbSource.VBProject.VBComponents.Remove cmpComponent
            
            End If
       
    Next cmpComponent
    
    Workbooks(ThisWorkbook.Name).IsAddin = bIsAddin
    
    Set wkbSource = Nothing
    Set cmpComponent = Nothing
    Set codeMod = Nothing
    Set fs = Nothing

End Sub

Public Function CombineFiles(sFolderPath As String) As String
'combine files in passed folder (w/o closing \) into file in the parent of the passed folder
'returns name of combined file
'names file after folder with date/time appended
'required reference: microsoft scripting runtime
On Error GoTo ErrorHandler
    Dim oTxtFile As Object
    Dim fs As FileSystemObject
    Dim oFolder As Folder
    Dim sFile As String
    Dim sMainFolder As String
    Dim sFolder As String
    Dim sOutputFile As String
    Dim iFreeFile As Integer
    Dim iIndex As Integer
    Dim sTxt As String
    Dim sChar As String

    Set fs = New FileSystemObject
    If fs.FolderExists(sFolderPath) Then
        sMainFolder = fs.GetParentFolderName(sFolderPath)
        sFolder = fs.GetParentFolderName(sMainFolder)
    Else
        Debug.Print "Bad folder"
        GoTo ProcExit
    End If
    sOutputFile = sFolder & "\AllCode_" & fs.GetFolder(sMainFolder).Name & Format$(Now, "_yyyymmdd_hhnnss") & ".txt"
    
    sFile = Dir(sFolderPath & "\*.*")  'Dir(fldr.Path & "\*.txt")
    If Len(sFile) > 0 Then
        Do
            Set oTxtFile = fs.OpenTextFile(sFolderPath & "\" & sFile)
            sTxt = sTxt & "File Start: " & sFile & vbCrLf   'insert a file identifier
            sTxt = sTxt & vbCrLf & oTxtFile.ReadAll
            sFile = Dir
            iIndex = iIndex + 1
        Loop Until Len(sFile) = 0
        If Left(sTxt, 2) = vbCrLf Then sTxt = Mid(sTxt, 2)
    End If
    iFreeFile = FreeFile
    Open sOutputFile For Output As #iFreeFile
        Print #iFreeFile, sTxt
    Close #iFreeFile

    CombineFiles = iIndex & " files added to " & sOutputFile
    
ProcExit:
    On Error Resume Next
    Set fs = Nothing
    Set oFolder = Nothing
    Set oTxtFile = Nothing
    Exit Function
    
ErrorHandler:
    Debug.Print "error in Combine files"
    CombineFiles = "Error"
    Resume ProcExit
    Resume
    
End Function

Public Sub Process()
'This procedure runs the two parts of the integration
'Stage 1 creates individual files
'can't be an xlam file while running stage 1
'Stage 2 compares those files moving the changed ones and combining into two single files for  manual comparison

Dim sFile1 As String
Dim sFile2 As String
Dim sCombinedFile As String
Dim bStage1 As Boolean

bStage1 = True
If bStage1 Then
    'parameter true= code only, false= forms and sundry, 2nd paramter true for conversion to one case
    Call ExportAllCode(True, True)
Else

    'Set these to the two exported-code folders to compare
    sFile1 = "C:\path\to\exported_code_1"
    sFile2 = "C:\path\to\exported_code_2"
    Call MoveUpdatedFiles(sFile1, sFile2)
        
    sCombinedFile = CombineFiles(sFile1 & "\Changed")
    Debug.Print sCombinedFile
    sCombinedFile = CombineFiles(sFile2 & "\Changed")
    Debug.Print sCombinedFile

End If

End Sub

Public Function IdenticalFiles(sFile1 As String, sFile2 As String) As Boolean
'checks to see if the passed two text files are identical
On Error GoTo ErrorHandler
    Dim sLineF1 As String
    Dim sLineF2 As String
    Dim iFile1 As Integer
    Dim iFile2 As Integer
    Dim bDifferent As Integer
    
    bDifferent = False
    'test for file existence
    If Not (Dir(sFile1) <> "" And Dir(sFile2) <> "") Then
        bDifferent = True
        GoTo ProcExit
    End If
    iFile1 = FreeFile()
    Open sFile1 For Input As #iFile1
    iFile2 = FreeFile()
    Open sFile2 For Input As #iFile2
    
    Do Until EOF(iFile1)
        Line Input #iFile1, sLineF1
        Line Input #iFile2, sLineF2
        If Not UCase(sLineF1) = UCase(sLineF2) Then 'they don't match
            bDifferent = True
            Exit Do
        End If
    Loop
        
    Close #iFile1
    Close #iFile2
    
    IdenticalFiles = Not bDifferent

ProcExit:
    On Error Resume Next
    Exit Function
ErrorHandler:
    'Debug.Print "Error in IdenticalFiles: " & Err.Number & "-" & Err.Description
    If err.Number = 62 Then 'file one is longer than file two
        Resume Next
    Else
        Debug.Print "Error in IdenticalFiles: " & err.Number & "-" & err.Description
        Resume Next
    End If
    Resume Next
    Resume ProcExit
    Resume
    
End Function

Public Sub MoveUpdatedFiles(sFolder1 As String, sFolder2 As String)
'compares files in 2 folders (w/o \ at end)
'copies changed files to changed folder as same level as passed folder
'if there are files in folder 2 that are not in folder one they will be missed
'required references: microsoft scripting runtime
On Error GoTo ErrorHandler
    Dim fs As FileSystemObject
    Dim oFolder As Folder
    Dim oFile As file
    Dim sFilelist1 As String
    Dim sFile2 As String
    Dim sFileName As String
    Dim sChanged1 As String
    Dim sChanged2 As String
    
    sChanged1 = sFolder1 & "\Changed"
    sChanged2 = sFolder2 & "\Changed"
    
    Set fs = New FileSystemObject
    If fs.FolderExists(sChanged1) Then
        fs.DeleteFolder (sChanged1)
    End If
    fs.CreateFolder (sChanged1)
    If fs.FolderExists(sChanged2) Then
        fs.DeleteFolder (sChanged2)
    End If
    fs.CreateFolder (sChanged2)
        
'    sFilelist1 = Dir(sFolder1 & "\*.*")  'Dir(fldr.Path & "\*.txt")
'    Debug.Print sFilelist1
'    If Len(sFilelist1) > 0 Then
'        Do
    Set oFolder = fs.GetFolder(sFolder1)
    For Each oFile In oFolder.Files
            sFileName = oFile.Path  'sFolder1 & "\" & sFilelist1
            sFile2 = sFolder2 & "\" & oFile.Name
            If Not IdenticalFiles(sFileName, sFile2) Then
                fs.CopyFile sFileName, sChanged1 & "\" & oFile.Name
                fs.CopyFile sFile2, sChanged2 & "\" & oFile.Name
            End If
    Next oFile
'            sFilelist1 = Dir
'        Loop Until Len(sFilelist1) = 0
        
'    End If

ProcExit:
    Exit Sub

ErrorHandler:
    'Debug.Print "In MoveupdatedFiles: " & Err.Number & "-" & Err.Description
    If err.Number = 53 Then 'file not found
        Debug.Print "No file for: " & sFile2
        Resume Next
    Else
        Debug.Print "drat, unknown error"
    End If
    Resume ProcExit
    Resume
End Sub




