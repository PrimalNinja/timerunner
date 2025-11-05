VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmRulesEditor 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6375
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8910
   Icon            =   "frmRulesEditor.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6375
   ScaleWidth      =   8910
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDown 
      Height          =   360
      Left            =   8520
      Picture         =   "frmRulesEditor.frx":0CCA
      Style           =   1  'Graphical
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   2880
      Width           =   360
   End
   Begin VB.CommandButton cmdUp 
      Height          =   360
      Left            =   8520
      Picture         =   "frmRulesEditor.frx":100C
      Style           =   1  'Graphical
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   2400
      Width           =   360
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "Edit"
      Height          =   360
      Left            =   1320
      TabIndex        =   4
      Top             =   5880
      Width           =   1140
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "Delete"
      Height          =   360
      Left            =   2520
      TabIndex        =   5
      Top             =   5880
      Width           =   1140
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "Add"
      Height          =   360
      Left            =   120
      TabIndex        =   3
      Top             =   5880
      Width           =   1140
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   360
      Left            =   7680
      TabIndex        =   7
      Top             =   5880
      Width           =   1140
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Height          =   360
      Left            =   6480
      TabIndex        =   6
      Top             =   5880
      Width           =   1140
   End
   Begin VB.Frame fra 
      Height          =   5775
      Index           =   0
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   8445
      Begin MSComctlLib.ListView lvEdit 
         DragIcon        =   "frmRulesEditor.frx":134E
         Height          =   5385
         Left            =   120
         TabIndex        =   0
         Top             =   240
         Width           =   8175
         _ExtentX        =   14420
         _ExtentY        =   9499
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   0   'False
         OLEDragMode     =   1
         OLEDropMode     =   1
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         OLEDragMode     =   1
         OLEDropMode     =   1
         NumItems        =   0
      End
   End
End
Attribute VB_Name = "frmRulesEditor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const m_NAME = "frmRulesEditor"

Private m_lngMode As Long
Private m_blnFormLoaded As Boolean
Private m_blnDirty As Boolean

Private m_strDragItem As String
Private m_objRules As CCollection

Private m_strSelectedRuleID As String
Private m_strNewRule As String

Private Const m_FORMSHOW = 0
Private Const m_FORMADDRULE = 1
Private Sub pvtChangePriorityBefore(strChangedPriority_a As String, strBeforePriority_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtChangePriorityBefore"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long
  Dim lngNewPriority As Long
  Dim objMovingRule As CRule
  Dim objNewRule As CRule
  Dim objRule As CRule
  Dim objTemp As New CCollection
  
  'make a new temporary list with old data
  Set objTemp = New CCollection
  For lngI = 1 To m_objRules.Count
    Set objRule = m_objRules.Item(lngI)
    
    Set objNewRule = New CRule
    objNewRule.RuleID = objRule.RuleID
    objNewRule.RulePriority = objRule.RulePriority
    objNewRule.Rule = objRule.Rule
    objNewRule.ProjectName = objRule.ProjectName
    objNewRule.TaskName = objRule.TaskName
      
    objTemp.Add objNewRule, objNewRule.RuleID
  Next
  
  'delete old list
  m_objRules.Clear
  
  'find the rule being moved
  Set objMovingRule = objTemp.Item(strChangedPriority_a)
  
  'delete moving rule from temp data
  objTemp.Remove strChangedPriority_a
  
  lngNewPriority = 1
  
  'reorder items into old list
  Set m_objRules = New CCollection
  For lngI = 1 To objTemp.Count
    Set objRule = objTemp.Item(lngI)
    
    Set objNewRule = New CRule
    If objRule.RuleID = strBeforePriority_a Then
      objNewRule.RuleID = objMovingRule.RuleID
      objNewRule.RulePriority = lngNewPriority
      objNewRule.Rule = objMovingRule.Rule
      objNewRule.ProjectName = objMovingRule.ProjectName
      objNewRule.TaskName = objMovingRule.TaskName
      m_objRules.Add objNewRule, objNewRule.RuleID
      lngNewPriority = lngNewPriority + 1
    End If
    
    Set objNewRule = New CRule
    objNewRule.RuleID = objRule.RuleID
    objNewRule.RulePriority = lngNewPriority
    objNewRule.Rule = objRule.Rule
    objNewRule.ProjectName = objRule.ProjectName
    objNewRule.TaskName = objRule.TaskName
    
    m_objRules.Add objNewRule, objNewRule.RuleID
    lngNewPriority = lngNewPriority + 1
  Next
  Exit Sub
  
ErrTrap:
  fc.RaiseError
  Resume
End Sub
Private Sub pvtChangePriorityAfter(strChangedPriority_a As String, strAfterPriority_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtChangePriorityAfter"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long
  Dim lngNewPriority As Long
  Dim objMovingRule As CRule
  Dim objNewRule As CRule
  Dim objRule As CRule
  Dim objTemp As New CCollection
  
  'make a new temporary list with old data
  Set objTemp = New CCollection
  For lngI = 1 To m_objRules.Count
    Set objRule = m_objRules.Item(lngI)
    
    Set objNewRule = New CRule
    objNewRule.RuleID = objRule.RuleID
    objNewRule.RulePriority = objRule.RulePriority
    objNewRule.Rule = objRule.Rule
    objNewRule.ProjectName = objRule.ProjectName
    objNewRule.TaskName = objRule.TaskName
      
    objTemp.Add objNewRule, objNewRule.RuleID
  Next
  
  'delete old list
  m_objRules.Clear
  
  'find the rule being moved
  Set objMovingRule = objTemp.Item(strChangedPriority_a)
  
  'delete moving rule from temp data
  objTemp.Remove strChangedPriority_a
  
  lngNewPriority = 1
  
  'reorder items into old list
  Set m_objRules = New CCollection
  For lngI = 1 To objTemp.Count
    Set objRule = objTemp.Item(lngI)
    
    Set objNewRule = New CRule
    objNewRule.RuleID = objRule.RuleID
    objNewRule.RulePriority = lngNewPriority
    objNewRule.Rule = objRule.Rule
    objNewRule.ProjectName = objRule.ProjectName
    objNewRule.TaskName = objRule.TaskName
    
    m_objRules.Add objNewRule, objNewRule.RuleID
    lngNewPriority = lngNewPriority + 1
  
    Set objNewRule = New CRule
    If objRule.RuleID = strAfterPriority_a Then
      objNewRule.RuleID = objMovingRule.RuleID
      objNewRule.RulePriority = lngNewPriority
      objNewRule.Rule = objMovingRule.Rule
      objNewRule.ProjectName = objMovingRule.ProjectName
      objNewRule.TaskName = objMovingRule.TaskName
      m_objRules.Add objNewRule, objNewRule.RuleID
      lngNewPriority = lngNewPriority + 1
    End If
  Next
  Exit Sub
  
ErrTrap:
  fc.RaiseError
  Resume
End Sub


Private Function pvtValidate() As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtValidate"
  #End If
  On Error GoTo ErrTrap
  
  pvtValidate = True
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Private Sub cmdAdd_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdAdd_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtRuleAdd
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub pvtRuleAdd()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtRuleAdd"
  #End If
  On Error GoTo ErrTrap
  
  Dim objRule As CRule

  If frmRuleAddEdit.RuleAdd(objRule) Then
    m_objRules.Add objRule, objRule.RuleID
    If m_objRules.Count > 1 Then 'we need to move our new rule to the front if there is more than 1 rule here
      pvtChangePriorityBefore objRule.RuleID, m_objRules.Item(1).RuleID
    End If
    ListRefresh
    EDIT__ItemClick lvEdit.SelectedItem
    pvtSetDirty True
    pvtControlsEnable
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub pvtRuleAddNew()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtRuleAddNew"
  #End If
  On Error GoTo ErrTrap
  
  Dim objRule As CRule

  If frmRuleAddEdit.RuleAddNew(objRule, m_strNewRule) Then
    m_objRules.Add objRule, objRule.RuleID
    If m_objRules.Count > 1 Then 'we need to move our new rule to the front if there is more than 1 rule here
      pvtChangePriorityBefore objRule.RuleID, m_objRules.Item(1).RuleID
    End If
    ListRefresh
    EDIT__ItemClick lvEdit.SelectedItem
    pvtSetDirty True
    pvtControlsEnable
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub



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

Private Sub cmdDown_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdDown_Click"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngNextIndex As Long
  Dim strNewKey As String
  
  If Len(m_strSelectedRuleID) > 0 Then
    lngNextIndex = lvEdit.ListItems(m_strSelectedRuleID).Index + 1
    If lngNextIndex <= lvEdit.ListItems.Count Then
      strNewKey = lvEdit.ListItems(lngNextIndex).Key
  
      pvtChangePriorityAfter m_strSelectedRuleID, strNewKey
      ListRefresh
      Set lvEdit.SelectedItem = lvEdit.ListItems(m_strSelectedRuleID)
      pvtSetDirty True
      pvtControlsEnable
    End If
  End If
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub cmdUp_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdUp_Click"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngPreviousIndex As Long
  Dim strNewKey As String
  
  If Len(m_strSelectedRuleID) > 0 Then
    lngPreviousIndex = lvEdit.ListItems(m_strSelectedRuleID).Index - 1
    If lngPreviousIndex > 0 Then
      strNewKey = lvEdit.ListItems(lngPreviousIndex).Key
  
      pvtChangePriorityBefore m_strSelectedRuleID, strNewKey
      ListRefresh
      Set lvEdit.SelectedItem = lvEdit.ListItems(m_strSelectedRuleID)
      pvtSetDirty True
      pvtControlsEnable
    End If
  End If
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
Private Sub cmdDelete_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdDelete_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtRuleDelete
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub pvtRuleDelete()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtRuleDelete"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long
  Dim objRule As CRule
  
  If Len(m_strSelectedRuleID) > 0 Then
    m_objRules.Remove m_strSelectedRuleID
    
    'fix priorities
    For lngI = 1 To m_objRules.Count
      Set objRule = m_objRules.Item(lngI)
      objRule.RulePriority = lngI
    Next
    
    ListRefresh
    EDIT__ItemClick lvEdit.SelectedItem
    pvtSetDirty True
    pvtControlsEnable
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub cmdEdit_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdEdit_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtRuleEdit
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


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

  Dim lngI As Long
  Dim objRule As CRule
  Dim objNewRule As CRule
  
  g_objRuleList.Clear
  
  For lngI = 1 To m_objRules.Count
    Set objRule = m_objRules.Item(lngI)
    
    Set objNewRule = New CRule
    objNewRule.RuleID = objRule.RuleID
    objNewRule.RulePriority = objRule.RulePriority
    objNewRule.Rule = objRule.Rule
    objNewRule.ProjectName = objRule.ProjectName
    objNewRule.TaskName = objRule.TaskName
      
    g_objRuleList.Add objNewRule, objNewRule.RuleID
  Next
  
  SaveAllData False, False, True
  
  pvtSetDirty False
  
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
  
  If Not m_blnFormLoaded Then
    ListRefresh
    
    EDIT__ItemClick lvEdit.SelectedItem
    
    pvtSetDirty False
    pvtControlsEnable
    
    m_blnFormLoaded = True
    
    If m_lngMode = m_FORMADDRULE Then
      pvtRuleAddNew
    End If
  End If
  Exit Sub
  
ErrTrap:
  fc.DisplayError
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


Private Sub pvtControlsEnable()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtControlsEnable"
  #End If
  On Error GoTo ErrTrap

  cmdOK.Enabled = m_blnDirty
  cmdDelete.Enabled = Len(m_strSelectedRuleID) > 0
  cmdEdit.Enabled = Len(m_strSelectedRuleID) > 0
  cmdUp.Enabled = Len(m_strSelectedRuleID) > 0
  cmdDown.Enabled = Len(m_strSelectedRuleID) > 0
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub ListRefresh()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ListRefresh"
  #End If
  On Error GoTo ErrTrap

  Dim lngI As Long
  Dim objRule As CRule
  Dim objItem As ListItem
'  Dim objFirstItem As ListItem
  
'  Set objFirstItem = lvEdit.GetFirstVisible
  lvEdit.ListItems.Clear
  
  For lngI = 1 To m_objRules.Count
     Set objRule = m_objRules.Item(lngI)
     Set objItem = lvEdit.ListItems.Add()
     
     objItem.Key = objRule.RuleID
     objItem.Text = ""
     objItem.SubItems(1) = objRule.RulePriority & ""
     objItem.SubItems(2) = objRule.Rule
     objItem.SubItems(3) = objRule.ProjectName
     objItem.SubItems(4) = objRule.TaskName
  Next
    
'  If Not objFirstItem Is Nothing Then
'    ListViewSetFirst lvEdit, objFirstItem
'  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
  Resume
End Sub

Private Sub Form_Load()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Form_Load"
  #End If
  On Error GoTo ErrTrap

  Dim lngI As Long
  Dim objRule As CRule
  Dim objNewRule As CRule
  
  m_blnFormLoaded = False
  
  SetCaption Me, "Edit Activity Rules"
  
  FormCentre Nothing, Me
  
  Set m_objRules = New CCollection
  For lngI = 1 To g_objRuleList.Count
    Set objRule = g_objRuleList.Item(lngI)
    
    Set objNewRule = New CRule
    objNewRule.RuleID = objRule.RuleID
    objNewRule.RulePriority = objRule.RulePriority
    objNewRule.Rule = objRule.Rule
    objNewRule.ProjectName = objRule.ProjectName
    objNewRule.TaskName = objRule.TaskName
      
    m_objRules.Add objNewRule, objNewRule.RuleID
  Next
  
  lvEdit.ColumnHeaders.Add , , "", 5 'dummy column to stop the stupid grid selection rectangle from appearing
  lvEdit.ColumnHeaders.Add , , "Priority", 1000
  lvEdit.ColumnHeaders.Add , , "Rule", lvEdit.Width - 1000 - 2000 - 2000 - 105 - 250 '250 to cater for vertical scrollbar (to make horizontal scrollbar not appear)
  lvEdit.ColumnHeaders.Add , , g_strProjectTitle, 2000
  lvEdit.ColumnHeaders.Add , , g_strTaskTitle, 2000
  Exit Sub

ErrTrap:
  fc.DisplayError
End Sub


Public Sub ShowForm()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ShowForm"
  #End If
  On Error GoTo ErrTrap

  m_lngMode = m_FORMSHOW
  Show vbModal
  Exit Sub
  
ErrTrap:
  fc.RaiseError
  Resume
End Sub


Public Sub ShowFormAdd(strNewRule_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ShowFormAdd"
  #End If
  On Error GoTo ErrTrap

  m_lngMode = m_FORMADDRULE
  m_strNewRule = strNewRule_a
  Show vbModal
  Exit Sub
  
ErrTrap:
  fc.RaiseError
  Resume
End Sub




Private Sub lvEdit_DblClick()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvEdit_DblClick"
  #End If
  On Error GoTo ErrTrap

  pvtRuleEdit
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub pvtRuleEdit()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtRuleEdit"
  #End If
  On Error GoTo ErrTrap

  Dim objRule As CRule
  Dim objEditedRule As CRule

  Set objRule = m_objRules.Item(m_strSelectedRuleID)
  If Not objRule Is Nothing Then
    If frmRuleAddEdit.RuleEdit(objRule, objEditedRule) Then
      objRule.Rule = objEditedRule.Rule
      objRule.ProjectName = objEditedRule.ProjectName
      objRule.TaskName = objEditedRule.TaskName
      
      ListRefresh
      pvtSetDirty True
      pvtControlsEnable
    End If
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
Private Sub lvEdit_ItemClick(ByVal Item As MSComctlLib.ListItem)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvEdit_ItemClick"
  #End If
  On Error GoTo ErrTrap

  EDIT__ItemClick Item
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub EDIT__ItemClick(ByVal ctlItem_a As MSComctlLib.ListItem)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".EDIT__ItemClick"
  #End If
  On Error GoTo ErrTrap

  If Not ctlItem_a Is Nothing Then
    m_strSelectedRuleID = ctlItem_a.Key
  Else
    m_strSelectedRuleID = ""
  End If
  pvtControlsEnable
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
Private Sub lvEdit_OLEDragOver(Data As MSComctlLib.DataObject, Effect As Long, Button As Integer, Shift As Integer, x As Single, y As Single, State As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvActivityValues_OLEDragOver"
  #End If
  On Error GoTo ErrTrap
  
  Set lvEdit.DropHighlight = lvEdit.HitTest(x, y)
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub lvEdit_OLEDragDrop(Data As MSComctlLib.DataObject, Effect As Long, Button As Integer, Shift As Integer, x As Single, y As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".UNASSIGNED__OLEDragDrop"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnContinue As Boolean
  Dim objItem As ListItem
  
  'dragging from unassigned activities
  blnContinue = Data.GetFormat(vbCFText)
  
  If blnContinue Then
    If Len(m_strDragItem) > 0 Then
      Set objItem = lvEdit.HitTest(x, y)
      If Not objItem Is Nothing Then
        pvtChangePriorityBefore m_strDragItem, objItem.Key
        m_strDragItem = ""
        ListRefresh
        pvtSetDirty True
        pvtControlsEnable
      End If
    End If
  
    Set lvEdit.DropHighlight = Nothing
    m_strDragItem = ""
  End If
  Exit Sub
  
ErrTrap:
  fc.DisplayError
  Exit Sub
  Resume
End Sub


Private Sub lvEdit_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvEdit_MouseDown"
  #End If
  On Error GoTo ErrTrap

  Dim objItem As ListItem
  
  If Button = vbLeftButton Then
    Set objItem = lvEdit.HitTest(x, y)
    If Not objItem Is Nothing Then
      m_strDragItem = objItem.Key
    Else
      m_strDragItem = ""
    End If
  End If
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

