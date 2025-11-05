VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmEditList 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6375
   ClientLeft      =   150
   ClientTop       =   435
   ClientWidth     =   8910
   Icon            =   "frmEditList.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6375
   ScaleWidth      =   8910
   StartUpPosition =   3  'Windows Default
   Begin VB.Timer tmr 
      Enabled         =   0   'False
      Interval        =   100
      Left            =   5520
      Top             =   5880
   End
   Begin VB.CommandButton cmdSubList 
      Caption         =   "Sub List"
      Height          =   360
      Left            =   3720
      TabIndex        =   4
      Top             =   5880
      Width           =   1500
   End
   Begin VB.Frame fra 
      Height          =   5775
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   8910
      Begin MSComctlLib.ListView lvEdit 
         DragIcon        =   "frmEditList.frx":0CCA
         Height          =   5385
         Left            =   120
         TabIndex        =   0
         Top             =   240
         Width           =   8655
         _ExtentX        =   15266
         _ExtentY        =   9499
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   0   'False
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   0
      End
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Height          =   360
      Left            =   6480
      TabIndex        =   5
      Top             =   5880
      Width           =   1140
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   360
      Left            =   7680
      TabIndex        =   6
      Top             =   5880
      Width           =   1140
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "Add"
      Height          =   360
      Left            =   120
      TabIndex        =   1
      Top             =   5880
      Width           =   1140
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "Delete"
      Height          =   360
      Left            =   2520
      TabIndex        =   3
      Top             =   5880
      Width           =   1140
   End
   Begin VB.CommandButton cmdRename 
      Caption         =   "Rename"
      Height          =   360
      Left            =   1320
      TabIndex        =   2
      Top             =   5880
      Width           =   1140
   End
   Begin VB.Menu mnuPopup 
      Caption         =   "PopupMenu"
      Visible         =   0   'False
      Begin VB.Menu mnuPRefresh 
         Caption         =   "Refresh"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuPSep1 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuPAdd 
         Caption         =   "Add..."
      End
      Begin VB.Menu mnuPRename 
         Caption         =   "Rename..."
      End
      Begin VB.Menu mnuPDelete 
         Caption         =   "Delete"
      End
      Begin VB.Menu mnuPSubList 
         Caption         =   "Sub List..."
      End
   End
End
Attribute VB_Name = "frmEditList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const m_NAME = "frmEditList"

Private m_blnFormLoaded As Boolean
Private m_blnDirty As Boolean

Private m_strCaption As String
Private m_objTempList As CCollection
Private m_objTempSubList As CCollection
Private m_objList As CCollection
Private m_objSubList As CCollection
Private m_blnMandatory As Boolean

Private m_strSelectedItemID As String

Private m_blnResult As Boolean

Private Function pvtValidate() As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtValidate"
  #End If
  On Error GoTo ErrTrap
  
  If m_blnMandatory Then
    If m_objTempList.Count = 0 Then fc.RaiseError g_ERRMANDATORYLIST
  End If
  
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
  
  pvtItemAdd
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub pvtItemAdd()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtItemAdd"
  #End If
  On Error GoTo ErrTrap
  
  Dim objItem As CString
  Dim strItem As String

  strItem = InputBox("Enter an " & m_strCaption & " item", g_APPNAME, "")
  strItem = Replace(strItem, g_CATEGORYDELIM, "")
  If Len(strItem) > 0 Then
    Set objItem = New CString
    objItem.Value = strItem
    m_objTempList.Add objItem, objItem.Value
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

Private Sub cmdSubList_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdSubList_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtSubList
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub pvtSubList()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtSubList"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnDirty As Boolean
  Dim frm As Form
  Dim lngI As Long
  Dim objSubList As New CCollection
  Dim objSubListItem As CString
  Dim objNewSubListItem As CString
  Dim strTemp As String
  Dim strParentID As String
  Dim strToDeleteItem As String
  Dim strToDeleteItems As String
  
  'create a sublist based on the parentid (stored as the first section of a pipe delimetered pair (ie: item|subitem)
  'also work out what to later delete
  For lngI = 1 To m_objTempSubList.Count
    Set objSubListItem = m_objTempSubList.Item(lngI)
    strTemp = objSubListItem.Value
    strParentID = StrTok(strTemp, g_CATEGORYDELIM)
    If UCase$(strParentID) = UCase$(m_strSelectedItemID) Then
      Set objNewSubListItem = New CString
      objNewSubListItem.Value = strTemp
      objSubList.Add objNewSubListItem, objNewSubListItem.Value
      strToDeleteItems = TokStr(strToDeleteItems, objSubListItem.Value)
    End If
  Next
  
  Set frm = New frmEditList
  blnDirty = frm.ShowForm(cmdSubList.Caption & " '" & m_strSelectedItemID & "'", objSubList, "", Nothing, False)
  Set frm = Nothing
  
  'delete all items of selected item type
  While Len(strToDeleteItems) > 0
    strToDeleteItem = StrTok(strToDeleteItems)
    m_objTempSubList.Remove strToDeleteItem
  Wend
  
  'add sublist to templist again
  For lngI = 1 To objSubList.Count
    Set objSubListItem = objSubList.Item(lngI)
    Set objNewSubListItem = New CString
    objNewSubListItem.Value = m_strSelectedItemID & g_CATEGORYDELIM & objSubListItem.Value
    m_objTempSubList.Add objNewSubListItem, objNewSubListItem.Value
  Next
  
  If blnDirty Then
    pvtSetDirty blnDirty
    pvtControlsEnable
  End If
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
  
  pvtItemDelete
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub pvtItemDelete()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtItemDelete"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnContinue As Boolean
  Dim lngI As Long
  Dim objSubListItem As CString
  Dim strTemp As String
  Dim strParentID As String
  Dim strToDeleteItem As String
  Dim strToDeleteItems As String
  
  If Len(m_strSelectedItemID) > 0 Then
    If Not m_objSubList Is Nothing Then
      'create a sublist based on the parentid (stored as the first section of a pipe delimetered pair (ie: item|subitem)
      'also work out what to later delete
      For lngI = 1 To m_objTempSubList.Count
        Set objSubListItem = m_objTempSubList.Item(lngI)
        strTemp = objSubListItem.Value
        strParentID = StrTok(strTemp, g_CATEGORYDELIM)
        If UCase$(strParentID) = UCase$(m_strSelectedItemID) Then
          strToDeleteItems = TokStr(strToDeleteItems, objSubListItem.Value)
        End If
      Next
      
      blnContinue = ShowMessage("Delete Item", "Delete Item?" & vbCrLf & vbCrLf & StrTokCount(strToDeleteItems) & " Sub Items will be Deleted.", vbQuestion + vbYesNo) = vbYes
    Else
      blnContinue = True
    End If
    
    If blnContinue Then
      m_objTempList.Remove m_strSelectedItemID
    
      'fix sub items if there are any
      If Not m_objSubList Is Nothing Then
        
        'delete all items of selected item type
        While Len(strToDeleteItems) > 0
          strToDeleteItem = StrTok(strToDeleteItems)
          m_objTempSubList.Remove strToDeleteItem
        Wend
      End If
    
      ListRefresh
      EDIT__ItemClick lvEdit.SelectedItem
      pvtSetDirty True
      pvtControlsEnable
    End If
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub cmdRename_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdRename_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtItemRename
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
  Dim objItem As CString
  Dim objNewItem As CString
  
  m_objList.Clear
  
  For lngI = 1 To m_objTempList.Count
    Set objItem = m_objTempList.Item(lngI)
    
    Set objNewItem = New CString
    objNewItem.Value = objItem.Value
    
    m_objList.Add objNewItem, objNewItem.Value
  Next
  
  If Not m_objSubList Is Nothing Then
    m_objSubList.Clear
  
    For lngI = 1 To m_objTempSubList.Count
      Set objItem = m_objTempSubList.Item(lngI)
      
      Set objNewItem = New CString
      objNewItem.Value = objItem.Value
      
      m_objSubList.Add objNewItem, objNewItem.Value
    Next
  End If
  
  SaveAllData False, True, False
  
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
  
  If Not m_blnFormLoaded Then
    ListRefresh
    
    EDIT__ItemClick lvEdit.SelectedItem
    
    pvtSetDirty False
    pvtControlsEnable
    m_blnFormLoaded = True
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
  cmdDelete.Enabled = Len(m_strSelectedItemID) > 0
  cmdRename.Enabled = Len(m_strSelectedItemID) > 0
  cmdSubList.Enabled = Len(m_strSelectedItemID) > 0
  
  mnuPdelete.Enabled = Len(m_strSelectedItemID) > 0
  mnuPRename.Enabled = Len(m_strSelectedItemID) > 0
  mnuPSubList.Enabled = Len(m_strSelectedItemID) > 0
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
  Dim objItem As CString
  Dim objListItem As ListItem
'  Dim objFirstItem As ListItem
  
'  Set objFirstItem = lvEdit.GetFirstVisible
  lvEdit.ListItems.Clear
  lvEdit.Sorted = True
  
  For lngI = 1 To m_objTempList.Count
     Set objItem = m_objTempList.Item(lngI)
     Set objListItem = lvEdit.ListItems.Add()
     
     objListItem.Key = objItem.Value
     objListItem.Text = ""
     objListItem.SubItems(1) = objItem.Value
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
  
  m_blnFormLoaded = False
  
  SetCaption Me, m_strCaption
  
  FormCentre Nothing, Me
  If Not m_objSubList Is Nothing Then
    Left = Left - 500
    Top = Top - 500
  End If
  
  lvEdit.ColumnHeaders.Add , , "", 5 'dummy column to stop the stupid grid selection rectangle from appearing
  lvEdit.ColumnHeaders.Add , , m_strCaption, lvEdit.Width - 105 - 250 '250 to cater for vertical scrollbar (to make horizontal scrollbar not appear)
  Exit Sub

ErrTrap:
  fc.DisplayError
End Sub


Public Function ShowForm(strCaption_a As String, objList_a As CCollection, strSubCaption_a As String, objSubList_a As CCollection, blnMandatory_a As Boolean) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ShowForm"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long
  Dim objItem As CString
  Dim objNewItem As CString

  m_blnResult = False
  m_strCaption = strCaption_a
  Set m_objList = objList_a
  Set m_objSubList = objSubList_a
  m_blnMandatory = blnMandatory_a
  cmdSubList.Caption = strSubCaption_a
  mnuPSubList.Caption = "Edit " & strSubCaption_a & "..."
  
  Set m_objTempList = New CCollection
  For lngI = 1 To objList_a.Count
    Set objItem = objList_a.Item(lngI)
    
    Set objNewItem = New CString
    objNewItem.Value = objItem.Value
      
    m_objTempList.Add objNewItem, objNewItem.Value
  Next
  
  If objSubList_a Is Nothing Then
    cmdSubList.Visible = False
    mnuPSubList.Visible = False
  Else
    Set m_objTempSubList = New CCollection
    For lngI = 1 To objSubList_a.Count
      Set objItem = objSubList_a.Item(lngI)
      
      Set objNewItem = New CString
      objNewItem.Value = objItem.Value
        
      m_objTempSubList.Add objNewItem, objNewItem.Value
    Next
    
    cmdSubList.Visible = True
    mnuPSubList.Visible = True
  End If
  
  Show vbModal
  ShowForm = m_blnResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
  Resume
End Function


Private Sub lvEdit_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvEdit_ColumnClick"
  #End If
  On Error GoTo ErrTrap
  
  lvEdit.SortKey = ColumnHeader.Index - 1
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub lvEdit_DblClick()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvEdit_DblClick"
  #End If
  On Error GoTo ErrTrap

  pvtItemRename
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub pvtItemRename()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtItemRename"
  #End If
  On Error GoTo ErrTrap

  Dim lngI As Long
  Dim objItem As CString
  Dim objSubList As New CCollection
  Dim objSubListItem As CString
  Dim objNewSubListItem As CString
  Dim strItem As String
  Dim strTemp As String
  Dim strParentID As String
  Dim strToDeleteItem As String
  Dim strToDeleteItems As String

  Set objItem = m_objTempList.Item(m_strSelectedItemID)
  If Not objItem Is Nothing Then
    strItem = InputBox("Enter an " & m_strCaption & " item", g_APPNAME, objItem.Value)
    strItem = Replace(strItem, g_CATEGORYDELIM, "")
    If Len(strItem) > 0 Then
      m_objTempList.Remove objItem.Value
      
      Set objItem = New CString
      objItem.Value = strItem
      m_objTempList.Add objItem, objItem.Value
      
      'fix sub items if there are any
      If Not m_objSubList Is Nothing Then
        'create a sublist based on the parentid (stored as the first section of a pipe delimetered pair (ie: item|subitem)
        'also work out what to later delete
        For lngI = 1 To m_objTempSubList.Count
          Set objSubListItem = m_objTempSubList.Item(lngI)
          strTemp = objSubListItem.Value
          strParentID = StrTok(strTemp, g_CATEGORYDELIM)
          If UCase$(strParentID) = UCase$(m_strSelectedItemID) Then
            Set objNewSubListItem = New CString
            objNewSubListItem.Value = strTemp
            objSubList.Add objNewSubListItem, objNewSubListItem.Value
            strToDeleteItems = TokStr(strToDeleteItems, objSubListItem.Value)
          End If
        Next
        
        'delete all items of selected item type
        While Len(strToDeleteItems) > 0
          strToDeleteItem = StrTok(strToDeleteItems)
          m_objTempSubList.Remove strToDeleteItem
        Wend
        
        'add sublist to templist again
        For lngI = 1 To objSubList.Count
          Set objSubListItem = objSubList.Item(lngI)
          Set objNewSubListItem = New CString
          objNewSubListItem.Value = objItem.Value & g_CATEGORYDELIM & objSubListItem.Value
          m_objTempSubList.Add objNewSubListItem, objNewSubListItem.Value
        Next
      End If
      
      ListRefresh
      EDIT__ItemClick lvEdit.SelectedItem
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
    m_strSelectedItemID = ctlItem_a.Key
  Else
    m_strSelectedItemID = ""
  End If
  pvtControlsEnable
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub lvEdit_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvEdit_MouseDown"
  #End If
  On Error GoTo ErrTrap
  
  pvtControlsEnable
  
  If Button = vbRightButton Then
    PopupMenu mnuPopup, , fra.Left + lvEdit.Left + x - 300, fra.Top + lvEdit.Top + y - 100
  End If
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub mnuPAdd_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPAdd_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtItemAdd
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub mnuPDelete_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdDelete_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtItemDelete
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub mnuPRefresh_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPRefresh_Click"
  #End If
  On Error GoTo ErrTrap
  
  ListRefresh
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub mnuPRename_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPRename_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtItemRename
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub mnuPSubList_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPSubList_Click"
  #End If
  On Error GoTo ErrTrap
  
  tmr.Enabled = True 'workaround so that the subform is not displayed as a result of the popup menu directly because if it is, the subform's popoup menu won't work
  'pvtSubList
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub tmr_Timer()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".tmr_Timer"
  #End If
  On Error GoTo ErrTrap
  
  tmr.Enabled = False
  pvtSubList
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


