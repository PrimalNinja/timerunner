Attribute VB_Name = "modFunctionContext"
Option Explicit

Private Const m_NAME = "modFunctionContext"

'globals used by the CFunctionContext class
Public g_blnUnattended As Boolean 'as we running an unattended application?
Public g_blnFCLogged As Boolean
Public g_lngFCError As Long
Public g_lngFCNestCount As Long
Public g_strFCError As String
Public g_strFCLocation As String
Public g_blnDoNotLogErrors As Boolean

Public g_strExtraLog As String 'additional log to write error to

Public g_blnProfile As Boolean 'are we profiling?
Public g_dblProfileStart As Double

Public g_objObj As CCollection  'for object tracking
Public g_objFn As CCollection 'for function tracking
Public g_blnTracking As Boolean 'are we currently tracking something?

Public g_blnErrorDisplay As Boolean 'is the error currently being displayed?

Public g_blnHadSysError As Boolean 'system error has occurred flag

Public g_strCallStack As String
Public Const g_CALLSTACKSZ = 512

#If optDEBUGFC = 0 Then
  Public fc As New CFunctionContextProd
#End If


