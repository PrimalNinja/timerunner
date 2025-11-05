VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CWindow"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const m_NAME = "CWindow"

Public WindowID As String
Public Activity As CActivity

Public hwnd As Long
Public Name As String

Public Sub TrackStop(dblDateTime_a As Double)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TrackStop"
  #End If
  On Error GoTo ErrTrap
  
  Activity.TrackStop dblDateTime_a
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Public Sub TrackStart(dblDateTime_a As Double)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TrackStart"
  #End If
  On Error GoTo ErrTrap
  
  Activity.TrackStart dblDateTime_a
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
Private Sub Class_Initialize()
  WindowID = g_WINPREFIX & IDGetNextTemp()
End Sub


