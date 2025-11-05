VERSION 5.00
Begin VB.Form frmExit 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   3315
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4680
   Icon            =   "frmExit.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3315
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel - Go back to TimeRunner"
      Default         =   -1  'True
      Height          =   735
      Left            =   120
      Picture         =   "frmExit.frx":0CCA
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   2400
      Width           =   4455
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "Exit - Exits TimeRunner completely"
      Height          =   735
      Left            =   120
      Picture         =   "frmExit.frx":100C
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1560
      Width           =   4455
   End
   Begin VB.CommandButton cmdMinimise 
      Caption         =   "Minimise - Run TimeRunner in the background"
      Height          =   735
      Left            =   120
      Picture         =   "frmExit.frx":134E
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   720
      Width           =   4455
   End
   Begin VB.Label lbl 
      Caption         =   "What would you like to do?"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   240
      Width           =   3855
   End
End
Attribute VB_Name = "frmExit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const m_NAME = "frmExit"

Private m_intResult As Integer

Private m_frmParent As Form


Private Sub cmdCancel_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdCancel_Click"
  #End If
  On Error GoTo ErrTrap
  
  m_intResult = g_EXITCANCELBUTTON
  Unload Me
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub cmdExit_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdExit_Click"
  #End If
  On Error GoTo ErrTrap
  
  m_intResult = g_EXITEXITBUTTON
  Unload Me
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub cmdMinimise_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdMinimise_Click"
  #End If
  On Error GoTo ErrTrap
  
  m_intResult = g_EXITHIDETOSYSTEMTRAY
  Unload Me
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub Form_Load()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Form_Load"
  #End If
  On Error GoTo ErrTrap
  
  FormCentre m_frmParent, Me
  SetCaption Me, "Attention"
  m_intResult = g_EXITCANCELBUTTON
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Public Function ShowForm(frmParent_a As Form) As Integer
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ShowForm"
  #End If
  On Error GoTo ErrTrap
  
  Set m_frmParent = frmParent_a
  
  If g_blnHideExitButton Then
    cmdExit.Visible = False
    cmdCancel.Top = 1560
    Height = 2820
  Else
    cmdExit.Visible = True
    cmdCancel.Top = 2400
    Height = 3690
  End If
  
  Show vbModal

  Set m_frmParent = Nothing
  
  ShowForm = m_intResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
  Resume
End Function


