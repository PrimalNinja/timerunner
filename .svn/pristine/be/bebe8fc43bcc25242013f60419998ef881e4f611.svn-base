VERSION 5.00
Begin VB.Form frmStartupWizard 
   ClientHeight    =   5010
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   6990
   Icon            =   "frmStartupWizard.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5010
   ScaleWidth      =   6990
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fra 
      Height          =   135
      Left            =   120
      TabIndex        =   10
      Top             =   4200
      Width           =   6735
   End
   Begin VB.PictureBox pic 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   3945
      Left            =   120
      Picture         =   "frmStartupWizard.frx":0CCA
      ScaleHeight     =   263
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   145
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   120
      Width           =   2175
   End
   Begin VB.TextBox txtRule 
      Height          =   285
      Left            =   2400
      TabIndex        =   2
      Top             =   3360
      Width           =   4095
   End
   Begin VB.TextBox txtPersonalTaskName 
      Height          =   330
      Left            =   2400
      TabIndex        =   1
      Top             =   2655
      Width           =   3030
   End
   Begin VB.TextBox txtPersonalProjectName 
      Height          =   330
      IMEMode         =   3  'DISABLE
      Left            =   2400
      TabIndex        =   0
      Top             =   1920
      Width           =   3030
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Height          =   345
      Left            =   3840
      TabIndex        =   3
      Top             =   4560
      Width           =   1467
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   345
      Left            =   5400
      TabIndex        =   4
      Top             =   4560
      Width           =   1467
   End
   Begin VB.Label lblBlurb 
      Height          =   975
      Left            =   2400
      TabIndex        =   11
      Top             =   600
      Width           =   4395
   End
   Begin VB.Label lblWelcome 
      Caption         =   "Welcome to TimeRunner."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2400
      TabIndex        =   8
      Top             =   240
      Width           =   4395
   End
   Begin VB.Label lbl 
      Caption         =   "Rule:"
      Height          =   255
      Index           =   0
      Left            =   2400
      TabIndex        =   7
      Top             =   3120
      Width           =   615
   End
   Begin VB.Label lblPersonalTaskName 
      Caption         =   "Personal Task Name:"
      Height          =   255
      Left            =   2415
      TabIndex        =   5
      Tag             =   "&User Name:"
      Top             =   2400
      Width           =   3000
   End
   Begin VB.Label lblPersonalProjectName 
      Caption         =   "Personal Project Name:"
      Height          =   255
      Left            =   2415
      TabIndex        =   6
      Tag             =   "&Password:"
      Top             =   1680
      Width           =   3000
   End
End
Attribute VB_Name = "frmStartupWizard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const m_NAME = "frmStartupWizard"

Private m_blnFormResult As Boolean

Public Function ShowWizard() As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ShowWizard"
  #End If
  On Error GoTo ErrTrap

  m_blnFormResult = False
  Show vbModal
  
  ShowWizard = m_blnFormResult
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

Private Sub cmdOK_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdOK_Click"
  #End If
  On Error GoTo ErrTrap

  Dim objProject As CProject
  Dim objRule As CRule
  Dim objTask As CTask
  Dim strProjectName As String
  Dim strTaskName As String
  Dim strRule As String
  
  strProjectName = Trim$(txtPersonalProjectName.Text)
  strTaskName = Trim$(txtPersonalTaskName.Text)
  strRule = Trim$(txtRule.Text)
   
  'validate
  If Len(strProjectName) = 0 Then
    fc.RaiseError g_ERRPROJECTREQUIRED
  End If
  
  If Len(ProjectGetIDByName(strProjectName)) > 0 Then
    fc.RaiseError g_ERRPROJECTNAMEEXISTS
  End If
  
  If Len(strTaskName) = 0 Then
    fc.RaiseError g_ERRTASKREQUIRED
  End If
  
  If Len(strRule) = 0 Then
    fc.RaiseError g_ERRRULEREQUIRED
  End If
  
  m_blnFormResult = True
  
  'add the project
  strProjectName = Replace(strProjectName, "[", "(")
  strProjectName = Replace(strProjectName, "]", ")")

  Set objProject = New CProject
  objProject.ProjectName = strProjectName
  g_objProjectList.Add objProject, objProject.ProjectID
  
  'add the task
  strTaskName = Replace(strTaskName, "[", "(")
  strTaskName = Replace(strTaskName, "]", ")")
  
  Set objTask = New CTask
  objTask.TaskName = strTaskName
  objTask.ProjectID = objProject.ProjectID
  g_objTaskList.Add objTask, objTask.TaskID
  
  'add the rule
  Set objRule = New CRule
  objRule.RulePriority = 1
  objRule.Rule = strRule
  objRule.ProjectName = strProjectName
  objRule.TaskName = strTaskName
    
  g_objRuleList.Add objRule, objRule.RuleID
  
  'set the flag that the wizard is completed
  OptionSystemSave g_SETHIDEWIZARD, g_TRUE
  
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
  
  txtPersonalProjectName.Text = g_DEFWIZARDPROJECT
  txtPersonalTaskName.Text = g_DEFWIZARDTASK
  txtRule.Text = g_DEFWIZARDRULE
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

  Dim strCaption As String
  
  SetCaption Me, ""
  
'  If g_blnHideExitButton Then
'    cmdOK.Left = cmdCancel.Left
'    cmdCancel.Visible = False
'  End If
  strCaption = "Welcome to %APPNAME%."
  strCaption = Replace(strCaption, "%APPNAME%", g_strAppName)
  lblWelcome.Caption = strCaption
  
  strCaption = "To get you started, please specify a %PROJECT% and a %TASK% along with a corresponding Rule - this will demonstrate this powerful feature of %APPNAME%."
  strCaption = Replace(strCaption, "%APPNAME%", g_strAppName)
  strCaption = Replace(strCaption, "%PROJECT%", g_strProjectTitle)
  strCaption = Replace(strCaption, "%TASK%", g_strTaskTitle)
  
  lblBlurb.Caption = strCaption
  lblPersonalProjectName.Caption = "Personal " & g_strProjectTitle & " Name:"
  lblPersonalTaskName.Caption = "Personal " & g_strTaskTitle & " Name:"
  
  FormCentre Nothing, Me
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
'  Else
'    Cancel = g_blnHideExitButton
  End If
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub



