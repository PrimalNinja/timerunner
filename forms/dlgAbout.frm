VERSION 5.00
Begin VB.Form dlgAbout 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   3630
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5865
   ClipControls    =   0   'False
   Icon            =   "dlgAbout.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3630
   ScaleWidth      =   5865
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Tag             =   "About Project1"
   Begin VB.Timer tmr 
      Interval        =   1000
      Left            =   0
      Top             =   0
   End
   Begin VB.PictureBox pic 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   2500
      Left            =   120
      ScaleHeight     =   167
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   167
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   120
      Width           =   2500
   End
   Begin VB.CommandButton cmdOK 
      Cancel          =   -1  'True
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   345
      Left            =   4320
      TabIndex        =   0
      Tag             =   "OK"
      Top             =   3120
      Width           =   1467
   End
   Begin VB.Label lblDescription 
      ForeColor       =   &H00000000&
      Height          =   1170
      Left            =   2880
      TabIndex        =   4
      Tag             =   "App Description"
      Top             =   1125
      Width           =   2415
   End
   Begin VB.Label lblTitle 
      Caption         =   "Application Title"
      ForeColor       =   &H00000000&
      Height          =   480
      Left            =   2880
      TabIndex        =   3
      Tag             =   "Application Title"
      Top             =   240
      Width           =   2415
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      BorderStyle     =   6  'Inside Solid
      Index           =   1
      X1              =   120
      X2              =   5760
      Y1              =   2880
      Y2              =   2880
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      BorderWidth     =   2
      Index           =   0
      X1              =   120
      X2              =   5760
      Y1              =   2880
      Y2              =   2880
   End
   Begin VB.Label lblVersion 
      Caption         =   "Version"
      Height          =   225
      Left            =   2880
      TabIndex        =   2
      Tag             =   "Version"
      Top             =   780
      Width           =   2415
   End
   Begin VB.Label lblDisclaimer 
      ForeColor       =   &H00000000&
      Height          =   360
      Left            =   120
      TabIndex        =   1
      Tag             =   "Warning: ..."
      Top             =   3120
      Width           =   3870
   End
End
Attribute VB_Name = "dlgAbout"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const m_NAME = "frmAbout"

Private m_blnActivity As Boolean
Private m_dblInactivitySeconds As Double
Private m_lngOldMouseX As Long
Private m_lngOldMouseY As Long


Private Sub tmr_Timer()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".tmr_Timer"
  #End If
  On Error GoTo ErrTrap
  
  TIMER__InactivityTest
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub



Private Sub TIMER__InactivityTest()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TIMER__InactivityTest"
  #End If
  On Error GoTo ErrTrap

  Dim intResult As Integer
  Dim lngResult As Long
  Dim lngKey As Long
  Dim lpPoint As POINTAPI
  
  For lngKey = 0 To 255
    intResult = GetAsyncKeyState(lngKey)
    If intResult <> 0 Then
      m_dblInactivitySeconds = 0
    End If
    
    lngResult = GetCursorPos(lpPoint)
    If (lpPoint.x <> m_lngOldMouseX Or lpPoint.y <> m_lngOldMouseY) Then
      m_dblInactivitySeconds = 0
    End If
    
    m_lngOldMouseX = lpPoint.x
    m_lngOldMouseY = lpPoint.y
    
    DoEvents
  Next
  
  m_dblInactivitySeconds = m_dblInactivitySeconds + 1
  
  If m_blnActivity Then
    If m_dblInactivitySeconds >= g_DEFAULTINACTIVITYSLEEPPERIOD Then
      Unload Me
      m_blnActivity = False
    End If
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub



Public Sub ShowForm(frmParent_a As Form)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ShowForm"
  #End If
  On Error GoTo ErrTrap

  SetCaption Me, "About"
  
  lblVersion.Caption = "Version " & g_APPVERSION
  lblTitle.Caption = g_APPNAME
  lblDescription.Caption = g_APPDESCRIPTION
  lblDisclaimer.Caption = g_APPDISCLAIMER
  FormCentre frmParent_a, Me
  pic.Picture = LoadPicture(App.Path & "\images\splash.jpg")
  
  m_blnActivity = True
  Show vbModal
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub cmdOK_Click()
  Unload Me
End Sub


