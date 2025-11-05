VERSION 5.00
Begin VB.Form dlgError 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   3720
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   7080
   Icon            =   "dlgError.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3720
   ScaleWidth      =   7080
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fra 
      Caption         =   "Description"
      Height          =   3615
      Left            =   30
      TabIndex        =   2
      Top             =   30
      Width           =   7005
      Begin VB.CommandButton cmdViewLog 
         Caption         =   "View Log"
         Height          =   345
         Left            =   120
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   3120
         Width           =   1467
      End
      Begin VB.CommandButton cmdOK 
         Cancel          =   -1  'True
         Caption         =   "OK"
         Default         =   -1  'True
         Height          =   345
         Left            =   5400
         TabIndex        =   0
         Top             =   3120
         Width           =   1467
      End
      Begin VB.Label lblError 
         Height          =   2325
         Left            =   960
         TabIndex        =   3
         Top             =   570
         Width           =   5895
      End
   End
End
Attribute VB_Name = "dlgError"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const m_NAME = "dlgError"

Private Const m_SHOWMAXIMIZED = 3

Private Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long
Public Sub Display(strError_a As String, strInfo_a As String)
  Dim strInfo As String
  
  lblError.Caption = strError_a
  
  strInfo = strInfo_a
  
  Screen.MousePointer = vbNormal
  Show vbModal
End Sub
Private Sub cmdOk_Click()
  g_blnTimerEnabledOverride = False
  Unload Me
End Sub
Private Sub cmdViewLog_Click()
  Dim x As Long
  
  On Error GoTo ErrTrap
  
  x = ShellExecute(0, "Open", App.Path & "\logs\" & g_APPNAME & g_FILEEXTLOG, 0&, 0&, m_SHOWMAXIMIZED)
  Exit Sub
  
ErrTrap:
  ShowMessage "Error", "Fatal error reading logfile", vbExclamation + vbOKOnly
End Sub
Private Sub Form_Load()
  g_blnTimerEnabledOverride = True
  SetCaption Me, "Error Report"
  
  FormCentre Nothing, Me
End Sub

