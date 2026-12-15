Attribute VB_Name = "modzPublic"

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

Public wbUserDataBook As Workbook
Public rngData As Range
Public iTimeCols As Integer
Public strTempsAvail As String
Public rngTemps As Range
Public iBldgArea As Long
Public iVolts As Integer
Public lngCalcSetting As Long
Public glngCalcSetting As Long
'Public lngCalcUserSetting As Long
'added 2011-11-13 for use with more and better checks for application version
Public iRows As Long
Public iRowsVer As Long
Public iptName As Integer
Public nPT As Integer
Public boolNextWeekCaller As Boolean
Public strCurrentSheet As String
'Public iSkipSchedCalcs As Integer

' Public variables added for M&V calculations
Public strMV_TimeBasis As String
Public strMV_DaytypeOrOccupancy As String
Public strDaytype As String
Public strModelType() As String
Public strWSbase As String
Public strWSpost As String
Public strWSsavings As String
Public strWSperiod As String
Public strNrmlzBillingData As String
Public strPgFld As String
Public gsFuel As String
Public strUseOrRate As String
Public strFuelUseOrRate As String
Public strMeasureDefined As String

Public iFuels As Integer
Public iColsPerPT As Integer
Public iColFirstDataCell() As Integer
Public iPT As Integer
Public iRowMandVPT As Integer
Public nPivots As Integer
Public iDaysToHiLite As Integer

Public dblConfLvl As Double
Public dblConfLvlOutlier As Double
Public dblFsave As Double

Public lng_mPoints As Long
Public lngStdDevResiduals As Long

Public dblBaseStart As Double
Public dblBaseEnd As Double
Public dblPostStart As Double
Public dblPostEnd As Double

Public celChgPtLow() As Range
Public celChgPtHigh() As Range
Public celInterceptLow() As Range
Public celInterceptHigh() As Range
Public celSlopeLow() As Range
Public celSlopeHigh() As Range
Public celMinimize() As Range

'Public rngChtModelXVals() As Range
'Public rngChtModelYVals() As Range

Public rngFirstDataCell() As Range
Public rngFirstRegressEqn() As Range
Public rngModeledData() As Range
Public rngModelMin() As Range
Public rngModelMax() As Range
'Public rngRegressCalcs() As Range
Public rngResids() As Range
Public rngResidsNorm() As Range
Public rngResidsStd() As Range
Public rngUncertIntervals() As Range

Public rngModelAdj() As Range
Public rngResidsAdj() As Range

Public strMV_FormulasToValues As String

Public RefreshTables As Boolean 'Used by data refresh

'Public variables added for Automation
Public strAutomate As String
Public strSourceDataFileName As String
Public strSourceCSVfileName As String

'Public variable to allow use of baseline trend in prediction of savings
Public boolTrend As Boolean
Public boolEVOmodelsOnly As Boolean


