VERSION 5.00
Begin VB.Form frmSysTray 
   Caption         =   "SysTray Form"
   ClientHeight    =   3195
   ClientLeft      =   225
   ClientTop       =   855
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.Menu mnuPopup 
      Caption         =   "&Popup"
      Begin VB.Menu mnuSysTray 
         Caption         =   ""
         Index           =   0
      End
   End
End
Attribute VB_Name = "frmSysTray"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Function Shell_NotifyIconA Lib "shell32.dll" (ByVal dwMessage As Long, lpData As NOTIFYICONDATAA) As Long
Private Declare Function Shell_NotifyIconW Lib "shell32.dll" (ByVal dwMessage As Long, lpData As NOTIFYICONDATAW) As Long

Private Const NIF_ICON = &H2
Private Const NIF_MESSAGE = &H1
Private Const NIF_TIP = &H4
Private Const NIF_STATE = &H8
Private Const NIF_INFO = &H10

Private Const NIM_ADD = &H0
Private Const NIM_MODIFY = &H1
Private Const NIM_DELETE = &H2
Private Const NIM_SETFOCUS = &H3
Private Const NIM_SETVERSION = &H4

Private Const NOTIFYICON_VERSION = 3

Private Type NOTIFYICONDATAA
  cbSize As Long             ' 4
  hwnd As Long               ' 8
  uID As Long                ' 12
  uFlags As Long             ' 16
  uCallbackMessage As Long   ' 20
  hIcon As Long              ' 24
  szTip As String * 128      ' 152
  dwState As Long            ' 156
  dwStateMask As Long        ' 160
  szInfo As String * 256     ' 416
  uTimeOutOrVersion As Long  ' 420
  szInfoTitle As String * 64 ' 484
  dwInfoFlags As Long        ' 488
  guidItem As Long           ' 492
End Type

Private Type NOTIFYICONDATAW
  cbSize As Long             ' 4
  hwnd As Long               ' 8
  uID As Long                ' 12
  uFlags As Long             ' 16
  uCallbackMessage As Long   ' 20
  hIcon As Long              ' 24
  szTip(0 To 255) As Byte    ' 280
  dwState As Long            ' 284
  dwStateMask As Long        ' 288
  szInfo(0 To 511) As Byte   ' 800
  uTimeOutOrVersion As Long  ' 804
  szInfoTitle(0 To 127) As Byte ' 932
  dwInfoFlags As Long        ' 936
  guidItem As Long           ' 940
End Type

Private Const NOTIFYICONDATAA_V1_SIZE_A = 88
Private Const NOTIFYICONDATAA_V1_SIZE_U = 152
Private Const NOTIFYICONDATAA_V2_SIZE_A = 488
Private Const NOTIFYICONDATAA_V2_SIZE_U = 936

Private Declare Function SetForegroundWindow Lib "user32" (ByVal hwnd As Long) As Long

Private Const WM_MOUSEMOVE = &H200
Private Const WM_LBUTTONDBLCLK = &H203
Private Const WM_LBUTTONDOWN = &H201
Private Const WM_LBUTTONUP = &H202
Private Const WM_RBUTTONDBLCLK = &H206
Private Const WM_RBUTTONDOWN = &H204
Private Const WM_RBUTTONUP = &H205

Private Const WM_USER = &H400

Private Const NIN_SELECT = WM_USER
Private Const NINF_KEY = &H1
Private Const NIN_KEYSELECT = (NIN_SELECT Or NINF_KEY)
Private Const NIN_BALLOONSHOW = (WM_USER + 2)
Private Const NIN_BALLOONHIDE = (WM_USER + 3)
Private Const NIN_BALLOONTIMEOUT = (WM_USER + 4)
Private Const NIN_BALLOONUSERCLICK = (WM_USER + 5)

Private Declare Function GetVersion Lib "kernel32" () As Long

Public Event SysTrayMouseDown(ByVal lngButton_a As MouseButtonConstants)
Public Event SysTrayMouseUp(ByVal lngButton_a As MouseButtonConstants)
Public Event SysTrayMouseMove()
Public Event SysTrayDoubleClick(ByVal lngButton_a As MouseButtonConstants)
Public Event MenuClick(ByVal lngIndex_a As Long, ByVal strKey_a As String)
Public Event BalloonShow()
Public Event BalloonHide()
Public Event BalloonTimeOut()
Public Event BalloonClicked()

Private Enum typEBalloonIconTypes
  NIIF_NONE = 0
  NIIF_INFO = 1
  NIIF_WARNING = 2
  NIIF_ERROR = 3
  NIIF_NOSOUND = &H10
End Enum

Private m_blnFirstMenuItem As Boolean
Private m_lngMenuIndex As Long

Private m_blnSupportsNewVersion As Boolean
Private m_blnUnicode As Boolean

Private m_nfIconDataA As NOTIFYICONDATAA
Private m_nfIconDataW As NOTIFYICONDATAW


Public Sub BalloonShow(strTitle_a As String, strMsg_a As String, lngTimeOut_a As Long)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".BalloonShow"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngIcon As typEBalloonIconTypes
  Dim lngResult As Long
  Dim lngTimeOut As Long
  
  lngIcon = NIIF_INFO
  lngTimeOut = lngTimeOut_a * 10000
   
  If m_blnSupportsNewVersion Then
    If m_blnUnicode Then
      StringToArray strMsg_a, m_nfIconDataW.szInfo, 512
      StringToArray strTitle_a, m_nfIconDataW.szInfoTitle, 128
      m_nfIconDataW.uTimeOutOrVersion = lngTimeOut
      m_nfIconDataW.dwInfoFlags = lngIcon
      m_nfIconDataW.uFlags = NIF_INFO
      lngResult = Shell_NotifyIconW(NIM_MODIFY, m_nfIconDataW)
    Else
      m_nfIconDataA.szInfo = strMsg_a
      m_nfIconDataA.szInfoTitle = strTitle_a
      m_nfIconDataA.uTimeOutOrVersion = lngTimeOut
      m_nfIconDataA.dwInfoFlags = lngIcon
      m_nfIconDataA.uFlags = NIF_INFO
      lngResult = Shell_NotifyIconA(NIM_MODIFY, m_nfIconDataA)
    End If
  Else
    'do nothing
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Public Property Let ToolTip(strToolTip_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ToolTip"
  #End If
  On Error GoTo ErrTrap
  
  If m_blnUnicode Then
    StringToArray strToolTip_a, m_nfIconDataW.szTip, UnicodeSizeGet(IIf(m_blnSupportsNewVersion, 128, 64))
    m_nfIconDataW.uFlags = NIF_TIP
    Shell_NotifyIconW NIM_MODIFY, m_nfIconDataW
  Else
    If (strToolTip_a & Chr$(0) <> m_nfIconDataA.szTip) Then
      m_nfIconDataA.szTip = strToolTip_a & Chr$(0)
      m_nfIconDataA.uFlags = NIF_TIP
      Shell_NotifyIconA NIM_MODIFY, m_nfIconDataA
    End If
  End If
  Exit Property
  
ErrTrap:
  fc.RaiseError
End Property

Public Property Let IconHandle(lngIconHandle_a As Long)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".IconHandle"
  #End If
  On Error GoTo ErrTrap
  
  If lngIconHandle_a <> m_nfIconDataW.hIcon Then
    If m_blnUnicode Then
      m_nfIconDataW.hIcon = lngIconHandle_a
      m_nfIconDataW.uFlags = NIF_ICON
      Shell_NotifyIconW NIM_MODIFY, m_nfIconDataW
    Else
      m_nfIconDataA.hIcon = lngIconHandle_a
      m_nfIconDataA.uFlags = NIF_ICON
      Shell_NotifyIconA NIM_MODIFY, m_nfIconDataA
    End If
  End If
  Exit Property
  
ErrTrap:
  fc.RaiseError
End Property

Public Function MenuItemAdd(strCaption_a As String, strKey_a As String, blnDefault_a As Boolean) As Long
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".MenuItemAdd"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngIndex As Long
    
  If m_blnFirstMenuItem Then
    lngIndex = 0
    m_blnFirstMenuItem = False
  Else
    lngIndex = mnuSysTray.UBound + 1
    Load mnuSysTray(lngIndex)
  End If
  
  mnuSysTray(lngIndex).Visible = True
  mnuSysTray(lngIndex).Tag = strKey_a
  mnuSysTray(lngIndex).Caption = strCaption_a
  
  If blnDefault_a Then
    m_lngMenuIndex = lngIndex
  End If
  
  MenuItemAdd = lngIndex
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Public Function MenuShow()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".MenuShow"
  #End If
  On Error GoTo ErrTrap
  
  SetForegroundWindow hwnd
  
  If m_lngMenuIndex > -1 Then
    PopupMenu mnuPopup, 0, , , mnuSysTray(m_lngMenuIndex)
  Else
    PopupMenu mnuPopup, 0
  End If
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Private Sub Form_Load()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Form_Load"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnWindowsNT As Boolean
  Dim lngMajor As Long
  Dim lngMinor As Long
  Dim lngResult As Long
  
  m_blnFirstMenuItem = True
  m_blnUnicode = False
  m_blnSupportsNewVersion = False
  
  WindowsVersionGet lngMajor, lngMinor, 0, 0, blnWindowsNT
  
  If blnWindowsNT Then
    m_blnUnicode = True
    
    If lngMajor >= 5 Then
       '2000 or XP
       m_blnSupportsNewVersion = True
    End If
  
  ElseIf lngMajor = 4 And lngMinor = 90 Then
    'windows me
    m_blnSupportsNewVersion = True
    
  End If
  
  If m_blnUnicode Then
    m_nfIconDataW.hwnd = hwnd
    m_nfIconDataW.uID = Icon
    m_nfIconDataW.uFlags = NIF_ICON Or NIF_MESSAGE Or NIF_TIP
    m_nfIconDataW.uCallbackMessage = WM_MOUSEMOVE
    m_nfIconDataW.hIcon = Icon.Handle
    StringToArray App.FileDescription, m_nfIconDataW.szTip, UnicodeSizeGet(IIf(m_blnSupportsNewVersion, 128, 64))
    If m_blnSupportsNewVersion Then
       m_nfIconDataW.uTimeOutOrVersion = NOTIFYICON_VERSION
    End If
    m_nfIconDataW.cbSize = IconDataStructureSizeGet
    lngResult = Shell_NotifyIconW(NIM_ADD, m_nfIconDataW)
    If m_blnSupportsNewVersion Then
       Shell_NotifyIconW NIM_SETVERSION, m_nfIconDataW
    End If
    
  Else
    m_nfIconDataA.hwnd = hwnd
    m_nfIconDataA.uID = Icon
    m_nfIconDataA.uFlags = NIF_ICON Or NIF_MESSAGE Or NIF_TIP
    m_nfIconDataA.uCallbackMessage = WM_MOUSEMOVE
    m_nfIconDataA.hIcon = Icon.Handle
    m_nfIconDataA.szTip = App.FileDescription & Chr$(0)
    If m_blnSupportsNewVersion Then
       m_nfIconDataA.uTimeOutOrVersion = NOTIFYICON_VERSION
    End If
    m_nfIconDataA.cbSize = IconDataStructureSizeGet
    lngResult = Shell_NotifyIconA(NIM_ADD, m_nfIconDataA)
    If m_blnSupportsNewVersion Then
       lngResult = Shell_NotifyIconA(NIM_SETVERSION, m_nfIconDataA)
    End If
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub StringToArray(strString_a As String, byArray_a() As Byte, ByVal lngMaxSize_a As Long)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".StringToArray"
  #End If
  On Error GoTo ErrTrap
  
  Dim b() As Byte
  Dim lngI As Long
  Dim lngJ As Long
   
  If Len(strString_a) > 0 Then
    b = strString_a
    
    For lngI = LBound(b) To UBound(b)
      byArray_a(lngI) = b(lngI)
      If lngI = (lngMaxSize_a - 2) Then
        Exit For
      End If
    Next
    
    For lngJ = lngI To lngMaxSize_a - 1
      byArray_a(lngJ) = 0
    Next
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
Private Function UnicodeSizeGet(lngSize_a As Long) As Long
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".UnicodeSizeGet"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngResult As Long
  
  If m_blnUnicode Then
    lngResult = lngSize_a * 2
  Else
    lngResult = lngSize_a
  End If
  
  UnicodeSizeGet = lngResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
Private Property Get IconDataStructureSizeGet() As Long
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".IconDataStructureSizeGet"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngResult As Long
  
  If m_blnSupportsNewVersion Then
    If m_blnUnicode Then
      lngResult = NOTIFYICONDATAA_V2_SIZE_U
    Else
      lngResult = NOTIFYICONDATAA_V2_SIZE_A
    End If
  Else
    If m_blnUnicode Then
      lngResult = NOTIFYICONDATAA_V1_SIZE_U
    Else
      lngResult = NOTIFYICONDATAA_V1_SIZE_A
    End If
  End If
  
  IconDataStructureSizeGet = lngResult
  Exit Property
  
ErrTrap:
  fc.RaiseError
End Property

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Form_MouseMove"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngX As Long
   
  lngX = ScaleX(x, ScaleMode, vbPixels)
  
  Select Case lngX
  Case WM_MOUSEMOVE
    RaiseEvent SysTrayMouseMove
  
  Case WM_LBUTTONUP
    RaiseEvent SysTrayMouseDown(vbLeftButton)
  
  Case WM_LBUTTONUP
    RaiseEvent SysTrayMouseUp(vbLeftButton)
  
  Case WM_LBUTTONDBLCLK
    RaiseEvent SysTrayDoubleClick(vbLeftButton)
  
  Case WM_RBUTTONDOWN
    RaiseEvent SysTrayMouseDown(vbRightButton)
  
  Case WM_RBUTTONUP
    RaiseEvent SysTrayMouseUp(vbRightButton)
  
  Case WM_RBUTTONDBLCLK
    RaiseEvent SysTrayDoubleClick(vbRightButton)
  
  Case NIN_BALLOONSHOW
    RaiseEvent BalloonShow
  
  Case NIN_BALLOONHIDE
    RaiseEvent BalloonHide
  
  Case NIN_BALLOONTIMEOUT
    RaiseEvent BalloonTimeOut
  
  Case NIN_BALLOONUSERCLICK
    RaiseEvent BalloonClicked
  
  End Select
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Form_QueryUnload"
  #End If
  On Error GoTo ErrTrap
  
  If m_blnUnicode Then
    Shell_NotifyIconW NIM_DELETE, m_nfIconDataW
  Else
    Shell_NotifyIconA NIM_DELETE, m_nfIconDataA
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
Private Sub mnuSysTray_Click(Index As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuSysTray_Click"
  #End If
  On Error GoTo ErrTrap
  
  RaiseEvent MenuClick(Index, mnuSysTray(Index).Tag)
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub WindowsVersionGet(lngMajor_a As Long, lngMinor_a As Long, lngRevision_a As Long, lngBuild_a As Long, blnWindowsNT_a As Boolean)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".WindowsVersionGet"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngResult As Long
   
  lngResult = GetVersion()
  lngBuild_a = (lngResult And &H7F000000) \ &H1000000
  If (lngResult And &H80000000) Then lngBuild_a = lngBuild_a Or &H80
  lngRevision_a = (lngResult And &HFF0000) \ &H10000
  lngMinor_a = (lngResult And &HFF00&) \ &H100
  lngMajor_a = (lngResult And &HFF)
  
  blnWindowsNT_a = ((lngResult And &H80000000) = 0)
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
