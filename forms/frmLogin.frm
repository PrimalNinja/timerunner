VERSION 5.00
Begin VB.Form frmLogin 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   2730
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5910
   Icon            =   "frmLogin.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2730
   ScaleWidth      =   5910
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Tag             =   "Login"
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
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   120
      Width           =   2500
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   345
      Left            =   4320
      TabIndex        =   3
      Tag             =   "Cancel"
      Top             =   1920
      Width           =   1467
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   345
      Left            =   2760
      TabIndex        =   2
      Tag             =   "OK"
      Top             =   1920
      Width           =   1467
   End
   Begin VB.TextBox txtCompanyName 
      Height          =   330
      IMEMode         =   3  'DISABLE
      Left            =   2745
      TabIndex        =   0
      Top             =   600
      Width           =   3030
   End
   Begin VB.TextBox txtUserName 
      Height          =   330
      Left            =   2745
      TabIndex        =   1
      Top             =   1335
      Width           =   3030
   End
   Begin VB.Label lblLabels 
      Alignment       =   1  'Right Justify
      Caption         =   "www.timerunner.com.au"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   255
      Index           =   2
      Left            =   3600
      TabIndex        =   7
      Tag             =   "&Password:"
      Top             =   2400
      Width           =   2160
   End
   Begin VB.Label lblLabels 
      Caption         =   "Company Name:"
      Height          =   255
      Index           =   1
      Left            =   2760
      TabIndex        =   4
      Tag             =   "&Password:"
      Top             =   360
      Width           =   1200
   End
   Begin VB.Label lblLabels 
      Caption         =   "User Name:"
      Height          =   255
      Index           =   0
      Left            =   2760
      TabIndex        =   5
      Tag             =   "&User Name:"
      Top             =   1080
      Width           =   1200
   End
End
Attribute VB_Name = "frmLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const m_NAME = "frmLogin"

Private m_blnFormResult As Boolean


Public Function Login() As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Login"
  #End If
  On Error GoTo ErrTrap

  m_blnFormResult = False
  Show vbModal
  
  Login = m_blnFormResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Private Sub cmdCancel_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdCancel_Click"
  #End If
  On Error GoTo ErrTrap

  Unload Me
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub cmdOk_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdOK_Click"
  #End If
  On Error GoTo ErrTrap

  Dim strCompanyName As String
  Dim strUserName As String
  
  m_blnFormResult = True
  
  strCompanyName = Trim$(txtCompanyName.Text)
  strUserName = Trim$(txtUserName.Text)
  
  If g_strCompanyName <> strCompanyName Then
    OptionSystemSave g_SETCOMPANYNAME, strCompanyName
    g_strCompanyName = strCompanyName
  End If
  
  If g_strUserName <> strUserName Then
    OptionSystemSave g_SETUSERNAME, strUserName
    g_strUserName = strUserName
  End If
  
  Unload Me
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub Form_Activate()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Form_Activate"
  #End If
  On Error GoTo ErrTrap
  
  txtCompanyName.Text = g_strCompanyName
  txtUserName.Text = g_strUserName
  If Len(txtUserName.Text) = 0 Then
    txtUserName.Text = WindowsLoginGet()
  End If
  
  If Len(txtCompanyName.Text) = 0 Then
    txtCompanyName.SetFocus
  Else
    If Len(txtUserName.Text) = 0 Then
      txtUserName.SetFocus
    Else
      cmdOK.SetFocus
    End If
  End If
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

  SetCaption Me, ""
  
  If g_blnHideExitButton Then
    cmdOK.Left = cmdCancel.Left
    cmdCancel.Visible = False
  End If
  
  FormCentre Nothing, Me
  pic.Picture = LoadPicture(App.Path & "\images\splash.jpg")
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Form_QueryUnload"
  #End If
  On Error GoTo ErrTrap

  If m_blnFormResult Then
    Cancel = False
  Else
    Cancel = g_blnHideExitButton
  End If
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


