VERSION 5.00
Begin VB.Form frmRuleAddEdit 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   1965
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6390
   Icon            =   "frmRuleAddEdit.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1965
   ScaleWidth      =   6390
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Height          =   360
      Left            =   3960
      TabIndex        =   3
      Top             =   1560
      Width           =   1140
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   360
      Left            =   5160
      TabIndex        =   4
      Top             =   1560
      Width           =   1140
   End
   Begin VB.Frame fra 
      Caption         =   "Rule"
      Height          =   1455
      Index           =   1
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   6375
      Begin VB.TextBox txtRule 
         Height          =   285
         Left            =   1200
         TabIndex        =   0
         Top             =   240
         Width           =   4095
      End
      Begin VB.ComboBox cboProjects 
         Height          =   315
         Left            =   1200
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   600
         Width           =   4095
      End
      Begin VB.ComboBox cboTasks 
         Height          =   315
         Left            =   1200
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   960
         Width           =   4095
      End
      Begin VB.Label lbl 
         Caption         =   "Rule:"
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   8
         Top             =   240
         Width           =   615
      End
      Begin VB.Label lblProject 
         Caption         =   "Project:"
         Height          =   255
         Left            =   360
         TabIndex        =   7
         Top             =   600
         Width           =   615
      End
      Begin VB.Label lblTask 
         Caption         =   "Task:"
         Height          =   255
         Left            =   360
         TabIndex        =   6
         Top             =   960
         Width           =   615
      End
   End
End
Attribute VB_Name = "frmRuleAddEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const m_NAME = "frmRuleAddEdit"

Private m_blnFormLoaded As Boolean
Private m_lngFormMode As Long
Private m_blnDirty As Boolean

Private m_objRule As CRule
Private m_blnResult As Boolean
Private m_strNewRule As String
Private Sub pvtPopulateProjects(strDefault_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtPopulateProjects"
  #End If
  On Error GoTo ErrTrap

  Dim lngI As Long
  Dim objItem As CProject
  Dim strDefault As String
  Dim strProjectName As String
  Dim strProjects As String
  
  strProjects = ""
  For lngI = 1 To g_objProjectList.Count
    Set objItem = g_objProjectList.Item(lngI)
    strProjectName = objItem.ProjectName
    
    If InStr(g_DELIM & strProjects & g_DELIM, g_DELIM & strProjectName & g_DELIM) = 0 Then
      strProjects = TokStr(strProjects, strProjectName)
    End If
  Next
  
  strProjects = StrSort(strProjects)
  
  strDefault = ""
  cboProjects.Clear
  While Len(strProjects) > 0
    strProjectName = StrTok(strProjects)
    If Len(strDefault) = 0 Then
      If Len(strDefault_a) = 0 Then
        strDefault = strProjectName
      ElseIf UCase$(strProjectName) = UCase$(strDefault_a) Then
        strDefault = strDefault_a
      End If
    End If
    
    cboProjects.AddItem strProjectName
  Wend
  
  If Len(strDefault) > 0 Then
    cboProjects.Text = strDefault
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub pvtPopulateTasks(strProjectID_a As String, strDefault_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtPopulateTasks"
  #End If
  On Error GoTo ErrTrap

  Dim lngI As Long
  Dim objItem As CTask
  Dim strDefault As String
  Dim strTaskName As String
  Dim strTasks As String
  
  strTasks = ""
  For lngI = 1 To g_objTaskList.Count
    Set objItem = g_objTaskList.Item(lngI)
    strTaskName = objItem.TaskName
    
    If objItem.ProjectID = strProjectID_a Then
      If InStr(g_DELIM & strTasks & g_DELIM, g_DELIM & strTaskName & g_DELIM) = 0 Then
        strTasks = TokStr(strTasks, strTaskName)
      End If
    End If
  Next
  
  strTasks = StrSort(strTasks)
  
  strDefault = ""
  cboTasks.Clear
  While Len(strTasks) > 0
    strTaskName = StrTok(strTasks)
    If Len(strDefault) = 0 Then
      If Len(strDefault_a) = 0 Then
        strDefault = strTaskName
      ElseIf UCase$(strTaskName) = UCase$(strDefault_a) Then
        strDefault = strDefault_a
      End If
    End If
     
    cboTasks.AddItem strTaskName
  Wend
  
  If Len(strDefault) > 0 Then
    cboTasks.Text = strDefault
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub pvtSetDirty(blnDirty_a As Boolean)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtSetDirty"
  #End If
  On Error GoTo ErrTrap

  m_blnDirty = blnDirty_a
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Public Function RuleAdd(objNewRule_a As CRule) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".RuleAdd"
  #End If
  On Error GoTo ErrTrap

  m_lngFormMode = g_FORMADD
  SetCaption Me, "Add Rule"
  
  Set m_objRule = New CRule
  m_objRule.RulePriority = 1 'default priority
  m_strNewRule = ""
  Show vbModal
  
  Set objNewRule_a = m_objRule
  RuleAdd = m_blnResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Public Function RuleAddNew(objNewRule_a As CRule, strNewRule_a As String) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".RuleAddNew"
  #End If
  On Error GoTo ErrTrap

  m_lngFormMode = g_FORMADD
  SetCaption Me, "Add Rule"
  
  Set m_objRule = New CRule
  m_objRule.RulePriority = 1 'default priority
  m_strNewRule = strNewRule_a
  Show vbModal
  
  Set objNewRule_a = m_objRule
  RuleAddNew = m_blnResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Public Function RuleEdit(objRule_a As CRule, objEditedRule_a As CRule) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".RuleEdit"
  #End If
  On Error GoTo ErrTrap

  m_lngFormMode = g_FORMEDIT
  SetCaption Me, "Edit Rule '" & objRule_a.Rule & "'"
  
  m_blnResult = False
  
  Set m_objRule = New CRule
  m_objRule.RuleID = objRule_a.RuleID
  m_objRule.RulePriority = objRule_a.RulePriority
  m_objRule.Rule = objRule_a.Rule
  m_objRule.ProjectName = objRule_a.ProjectName
  m_objRule.TaskName = objRule_a.TaskName
  Show vbModal
  
  Set objEditedRule_a = m_objRule
  RuleEdit = m_blnResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
Private Sub cboProjects_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cboProjects_Click"
  #End If
  On Error GoTo ErrTrap

  Dim strProjectID As String
  Dim strProjectName As String
  
  If m_blnFormLoaded Then
    strProjectName = cboProjects.Text
    If Len(strProjectName) > 0 Then
      strProjectID = ProjectGetIDByName(strProjectName)
    
      pvtPopulateTasks strProjectID, ""
    End If
    pvtSetDirty True
    pvtControlsEnable
  End If
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub pvtControlsEnable()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtControlsEnable"
  #End If
  On Error GoTo ErrTrap

  cmdOk.Enabled = False
  
  If Len(Trim$(txtRule.Text)) > 0 And Len(Trim$(cboProjects.Text)) > 0 And Len(Trim$(cboTasks.Text)) > 0 Then
    cmdOk.Enabled = m_blnDirty
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub



Private Sub cboTasks_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cboTasks_Click"
  #End If
  On Error GoTo ErrTrap

  pvtSetDirty True
  pvtControlsEnable
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub cmdCancel_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdCancel_Click"
  #End If
  On Error GoTo ErrTrap

  m_blnResult = False
  Unload Me
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Function pvtValidate() As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtValidate"
  #End If
  On Error GoTo ErrTrap
  
  If Len(Trim$(txtRule.Text)) = 0 Then
    txtRule.SetFocus
    fc.RaiseError g_ERRRULEREQUIRED
  End If
  
  If Len(Trim$(cboProjects.Text)) = 0 Then
    cboProjects.SetFocus
    fc.RaiseError g_ERRPROJECTREQUIRED
  End If
  
  If Len(Trim$(cboTasks.Text)) = 0 Then
    cboTasks.SetFocus
    fc.RaiseError g_ERRTASKREQUIRED
  End If
  
  pvtValidate = True
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function


Private Sub cmdOK_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdOk_Click"
  #End If
  On Error GoTo ErrTrap

  If pvtSave(False) Then
    Unload Me
  End If
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Function pvtSaveData() As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtSaveData"
  #End If
  On Error GoTo ErrTrap

  m_objRule.Rule = Trim$(txtRule.Text)
  m_objRule.ProjectName = cboProjects.Text
  m_objRule.TaskName = cboTasks.Text
  pvtSetDirty False
  
  m_blnResult = True
  pvtSaveData = True
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function


Private Sub Form_Activate()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Form_Activate"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnDirty As Boolean
  Dim strProjectID As String
  Dim strProjectName As String
  
  If Not m_blnFormLoaded Then
    If m_lngFormMode = g_FORMADD Then
      txtRule.Text = m_strNewRule
      blnDirty = Len(m_strNewRule) > 0
      
      pvtPopulateProjects ""
      strProjectName = cboProjects.Text
      If Len(strProjectName) > 0 Then
        strProjectID = ProjectGetIDByName(strProjectName)
        pvtPopulateTasks strProjectID, ""
      End If
      
    ElseIf m_lngFormMode = g_FORMEDIT Then
      txtRule.Text = m_objRule.Rule
      blnDirty = False
      
      pvtPopulateProjects m_objRule.ProjectName
      strProjectName = cboProjects.Text
      If Len(strProjectName) > 0 Then
        strProjectID = ProjectGetIDByName(strProjectName)
        pvtPopulateTasks strProjectID, m_objRule.TaskName
      End If
    End If
    
    pvtSetDirty blnDirty
    pvtControlsEnable
    m_blnFormLoaded = True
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

  Dim lngI As Long
  
  m_blnFormLoaded = False
  
  lblProject.Caption = g_strProjectTitle
  lblTask.Caption = g_strTaskTitle
  
  FormCentre Nothing, Me
  Exit Sub

ErrTrap:
  fc.DisplayError
End Sub


Private Sub txtRule_Change()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".txtRule_Change"
  #End If
  On Error GoTo ErrTrap

  pvtSetDirty True
  pvtControlsEnable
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
  
  If m_blnFormLoaded Then
    Cancel = Not pvtSave(True)
  Else
    Cancel = True
  End If
  Exit Sub
  
ErrTrap:
  Cancel = True
  fc.DisplayError
End Sub


Private Function pvtSave(blnPrompt_a As Boolean) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtSave"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnResult As Boolean
  Dim intAnswer As Integer
  
  blnResult = True
  
  If m_blnDirty Then
    If blnPrompt_a Then
      intAnswer = ShowMessage("Save Details", "Save details?", vbQuestion + vbYesNoCancel)
    Else
      intAnswer = vbYes
    End If
    
    If intAnswer = vbYes Then
      'validate our forms data
      blnResult = pvtValidate()
      If blnResult Then
        'if validation is ok, then save the data
        blnResult = pvtSaveData()
      End If
    ElseIf intAnswer = vbNo Then
      'we dont want to do anything
      blnResult = True
    Else
      'we want to cancel, so return false
      blnResult = False
    End If
  End If
  
  pvtSave = blnResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
