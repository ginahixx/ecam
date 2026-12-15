Attribute VB_Name = "modResample1Public"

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

'Public variables for Resampling
'Public rngData As Range  'In other module for Public variables
Public rngDateTimeHdrsAll As Range
Public rngDataHeaders As Range
Public rngDataSections() As Range

Public WSdata As Worksheet

Public dblTimeStampMin As Double
Public dblTimeStampMax As Double
Public dblIntervalToFill As Double
Public dblIntervalToFillCOV As Double
Public dblIntervalResample As Double
Public dblMaxFillInterval As Double
Public dblDataInterval As Double
Public lngRowsResample As Long

Public iDateTimeHdrs As Integer
Public iDateTimeHdr As Integer

Public gsInterpType As String
Public strDataType As String 'Analog or Digital
'Public gsResampleType As String 'Average or Sum    'In modzghpublic
