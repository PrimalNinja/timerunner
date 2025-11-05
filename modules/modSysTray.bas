Attribute VB_Name = "modSysTray"
Option Explicit

Private Const m_NAME = "modSysTray"

Public Const NIM_ADD = &H0
Public Const NIM_MODIFY = &H1
Public Const NIM_DELETE = &H2

Public Const WM_MOUSEMOVE = &H200

Public Const NIF_MESSAGE = &H1
Public Const NIF_ICON = &H2
Public Const NIF_TIP = &H4

Public Const WM_LBUTTONDBCLK = &H203
Public Const WM_LBUTTONDOWN = &H201
Public Const WM_LBUTTONUP = &H202

Public Const WM_RBUTTONDBCLK = &H206
Public Const WM_RBUTTONDOWN = &H204
Public Const WM_RBUTTONUP = &H205

Public Type NOTIFYICONDATA
  cbSize As Long
  hwnd As Long
  uID As Long
  uFlags As Long
  uCallbackMessage As Long
  hIcon As Long
  szTip As String * 64
End Type

'Public Type NOTIFYICONDATA
'   cbSize As Long             ' 4
'   hwnd As Long               ' 8
'   uID As Long                ' 12
'   uFlags As Long             ' 16
'   uCallbackMessage As Long   ' 20
'   hIcon As Long              ' 24
'   szTip(0 To 255) As Byte    ' 280
'   dwState As Long            ' 284
'   dwStateMask As Long        ' 288
'   szInfo(0 To 511) As Byte   ' 800
'   uTimeOutOrVersion As Long  ' 804
'   szInfoTitle(0 To 127) As Byte ' 932
'   dwInfoFlags As Long        ' 936
'   guidItem As Long           ' 940
'End Type

Public Declare Function Shell_NotifyIcon Lib "shell32" Alias "Shell_NotifyIconA" (ByVal dwMessage As Long, pnid As NOTIFYICONDATA) As Boolean
'Public Declare Function Shell_NotifyIcon Lib "shell32" Alias "Shell_NotifyIconW" (ByVal dwMessage As Long, pnid As NOTIFYICONDATA) As Boolean
    
