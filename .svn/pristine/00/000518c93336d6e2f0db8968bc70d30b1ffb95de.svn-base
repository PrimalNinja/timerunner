VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CSysTrayIcon"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const m_NAME = "CSysTrayIcon"

Private m_nid As NOTIFYICONDATA
Private m_blnAdded As Boolean

'Private Const NIF_ICON = &H2
'Private Const NIF_MESSAGE = &H1
'Private Const NIF_TIP = &H4
'Private Const NIF_STATE = &H8
'Private Const NIF_INFO = &H10
'
'Private Const NIM_ADD = &H0
'Private Const NIM_MODIFY = &H1
'Private Const NIM_DELETE = &H2
'Private Const NIM_SETFOCUS = &H3
'Private Const NIM_SETVERSION = &H4
'
'Private Const NOTIFYICON_VERSION = 3
'
'Public Enum EBalloonIconTypes
'   NIIF_NONE = 0
'   NIIF_INFO = 1
'   NIIF_WARNING = 2
'   NIIF_ERROR = 3
'   NIIF_NOSOUND = &H10
'End Enum
'
'Private Const NOTIFYICONDATAA_V1_SIZE_A = 88
'Private Const NOTIFYICONDATAA_V1_SIZE_U = 152
'Private Const NOTIFYICONDATAA_V2_SIZE_A = 488
'Private Const NOTIFYICONDATAA_V2_SIZE_U = 936
'
'Private Declare Function GetVersion Lib "kernel32" () As Long
Public Sub FormShow(frm_a As Form, sinX_a As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".FormShow"
  #End If
  On Error GoTo ErrTrap

  If (sinX_a / Screen.TwipsPerPixelX) = WM_LBUTTONDBCLK And Not g_blnDisallowMaximize Then
    frm_a.FormReShow True
  End If
  Exit Sub

ErrTrap:
  fc.RaiseError
End Sub


Public Sub SetIcon(frm_a As frmMain, ctlImage_a As Image, strIconToolTip_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".SetIcon"
  #End If
  On Error GoTo ErrTrap

  Remove

  m_nid.cbSize = Len(m_nid)
  m_nid.hwnd = frm_a.hwnd
  m_nid.uID = vbNull
  m_nid.uFlags = NIF_ICON Or NIF_TIP Or NIF_MESSAGE
  m_nid.uCallbackMessage = WM_MOUSEMOVE
  m_nid.hIcon = ctlImage_a.DragIcon  'frm_a.Icon
  m_nid.szTip = strIconToolTip_a & vbNullChar

  Shell_NotifyIcon NIM_ADD, m_nid
  m_blnAdded = True
  Exit Sub

ErrTrap:
  fc.RaiseError
End Sub

Private Sub Remove()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Remove"
  #End If
  On Error GoTo ErrTrap

  If m_blnAdded Then
    Shell_NotifyIcon NIM_DELETE, m_nid
    m_blnAdded = False
  End If
  Exit Sub

ErrTrap:
  fc.RaiseError
End Sub


Private Sub Class_Initialize()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Class_Initialize"
  #End If

  m_blnAdded = False
End Sub


Private Sub Class_Terminate()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Class_Terminate"
  #End If

  Remove
End Sub


