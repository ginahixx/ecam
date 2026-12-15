Attribute VB_Name = "M_JP_RibbonX"
'===========================================================================
'Copyright 2017 Peltier Technical Services, Inc.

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
Option Private Module

#If Mac Then
  ' no Windows APIs
#Else
  #If VBA7 Then
    Public Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" _
        (destination As Any, source As Any, ByVal length As Long)
  #Else
    Public Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" _
        (destination As Any, source As Any, ByVal length As Long)
  #End If
#End If
'===========================================================================
#If MAC_OFFICE_VERSION >= 15 Or Win32 Then
  Public grx_ECAM As IRibbonUI
  Public gbRibbonUI As Boolean
  Public gb_Enabled As Boolean
  Dim miExpired As Long
  Const gs_REGISTRY_APPNAME As String = "ECAM"
  Const sREG_SECTION As String = "ECAM Excel Ribbon"
  Const sREG_ITEM As String = "Ribbon Pointer"
  '===========================================================================
  Public Const gsSHORT_NAME As String = "ECAM"
  Public Const gsLONG_NAME As String = "ECAM Ribbon"
  '===========================================================================
  ' Callback for ribbon onLoad
Sub OnLoad_ECAM(ribbon As IRibbonUI)
  Set grx_ECAM = ribbon
  #If Mac Then
  #Else
    StoreRibbonPointer grx_ECAM
  #End If
End Sub
'===========================================================================
' Callback for ribbon onAction
Sub OnAction_ECAM(control As IRibbonControl)
  Dim sFunction As String
  Dim dStart As Date

  sFunction = fCtrlPurposeFromCtrlID(control.ID)
  dStart = Now()
  RunFunction sFunction

  If gcbDebug Then Debug.Print sFunction & " took " & (Now() - dStart) * 1440 & " minutes"
End Sub
'---------------------------------------------------------------------------
Sub RunFunction(sRunFunction As String)
    Application.Run "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & sRunFunction
End Sub
'===========================================================================
Sub GetLabel_ECAM(control As IRibbonControl, ByRef sLabel)

End Sub
'===========================================================================
Sub GetVisible_ECAM(control As IRibbonControl, ByRef bVisible)
  bVisible = True
End Sub
'===========================================================================
Sub GetEnabled_ECAM(control As IRibbonControl, ByRef bEnabled)
  bEnabled = True
End Sub
'===========================================================================
Function fCtrlPurposeFromCtrlID(sCtrlID As String) As String
  Dim sFunction As String
  Dim iChar As Long
  Dim iStart As Long

  sFunction = sCtrlID

  For iChar = 1 To Len(sFunction)
    '' trim off lower case prefix
    If Mid$(sFunction, iChar, 1) = UCase$(Mid$(sFunction, iChar, 1)) Then
      iStart = iChar
      Exit For
    End If
  Next

  sFunction = Mid$(sFunction, iStart)

  For iChar = Len(sFunction) To 1 Step -1
    '' trim off numeric suffix
    If IsNumeric(Right$(sFunction, 1)) Then
      sFunction = Left$(sFunction, Len(sFunction) - 1)
    Else
      Exit For
    End If
  Next

  fCtrlPurposeFromCtrlID = sFunction
End Function
'---------------------------------------------------------------------------
Sub InvalidateRibbon()
  If grx_ECAM Is Nothing Then
    #If Mac Then
      MsgBox "Excel's ribbon may have failed. Please restart Excel."
    #Else
      RestoreRibbonPointer
    #End If
  End If
  If Not grx_ECAM Is Nothing Then
    grx_ECAM.Invalidate
  End If
End Sub
#End If
'===========================================================================
Sub StoreRibbonPointer(oRibbon As Object)
  #If Mac Then
  #Else
    #If VBA7 Then
      Dim lngRibbonPtr As LongPtr
    #Else
      Dim lngRibbonPtr As Long
    #End If

    lngRibbonPtr = ObjPtr(oRibbon)

    SaveSetting gs_REGISTRY_APPNAME, sREG_SECTION, sREG_ITEM, lngRibbonPtr
  #End If
End Sub
'---------------------------------------------------------------------------
Sub RestoreRibbonPointer()
  #If Mac Then
  #Else
    If grx_ECAM Is Nothing Then
      Set grx_ECAM = RetrieveRibbonPointer
    End If
  #End If
End Sub
'---------------------------------------------------------------------------
Function RetrieveRibbonPointer() As Object
  #If Mac Then
  #Else
    #If VBA7 Then
      Dim lngRibbonPtr As LongPtr
    #Else
      Dim lngRibbonPtr As Long
    #End If

    Dim sRibbonPtr As String
    Dim bRestoreSuccess As Boolean
    Dim objRibbon As Object

    sRibbonPtr = GetSetting(gs_REGISTRY_APPNAME, sREG_SECTION, sREG_ITEM, "?")

    If sRibbonPtr = "?" Then
      bRestoreSuccess = False
    Else
      #If VBA7 Then
        lngRibbonPtr = CLngPtr(sRibbonPtr)
      #Else
        lngRibbonPtr = CLng(sRibbonPtr)
      #End If

      CopyMemory objRibbon, lngRibbonPtr, Len(lngRibbonPtr)
      Set RetrieveRibbonPointer = objRibbon
      bRestoreSuccess = Not objRibbon Is Nothing
    End If

    If bRestoreSuccess Then
        Debug.Print "restored ribbon"
    Else
      ' ribbon is broken
      MsgBox "ECAM interface has failed." & vbNewLine & vbNewLine & "Please save files and restart Excel.", vbCritical, "Failed Interface"
    End If
  #End If
End Function
'---------------------------------------------------------------------------
Sub DeleteRibbonPointer()
  #If Mac Then
  #Else
    DeleteSetting gs_REGISTRY_APPNAME, sREG_SECTION, sREG_ITEM
  #End If
End Sub
'===========================================================================

