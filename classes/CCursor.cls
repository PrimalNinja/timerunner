VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CCursor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const m_NAME = "CCursor"

Private m_lngPrevCursor As Long
'purpose:   set the mousepointer to busy, it will return to it's original state automatically when the function context loses scope
'entry:     none
'exit:      none
Public Sub CursorBusy()
  Screen.MousePointer = vbHourglass
End Sub
Public Sub CursorNormal()
  Screen.MousePointer = vbNormal
End Sub
Private Sub Class_Initialize()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Class_Initialize"
  #End If
  On Error GoTo ErrTrap
  
  m_lngPrevCursor = Screen.MousePointer
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
Private Sub Class_Terminate()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Class_Terminate"
  #End If
  On Error GoTo ErrTrap
  
  Screen.MousePointer = m_lngPrevCursor
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
