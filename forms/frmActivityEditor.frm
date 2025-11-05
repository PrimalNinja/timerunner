VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmActivityEditor 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5970
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12210
   Icon            =   "frmActivityEditor.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5970
   ScaleWidth      =   12210
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtCategories 
      BackColor       =   &H80000004&
      Height          =   570
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   13
      Top             =   4320
      Width           =   5775
   End
   Begin VB.TextBox txtDate 
      BackColor       =   &H80000004&
      Enabled         =   0   'False
      Height          =   285
      Left            =   6480
      Locked          =   -1  'True
      TabIndex        =   9
      Top             =   360
      Visible         =   0   'False
      Width           =   2700
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   345
      Left            =   7680
      TabIndex        =   16
      Top             =   4680
      Width           =   1467
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Height          =   345
      Left            =   6120
      TabIndex        =   15
      Top             =   4680
      Width           =   1467
   End
   Begin VB.TextBox txtNote 
      Height          =   285
      Left            =   120
      TabIndex        =   11
      Top             =   3720
      Width           =   5775
   End
   Begin VB.CommandButton cmdSplit 
      Caption         =   "Split Activity"
      Height          =   345
      Left            =   7680
      TabIndex        =   14
      Top             =   120
      Visible         =   0   'False
      Width           =   1467
   End
   Begin VB.Timer tmr 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   7560
      Top             =   4080
   End
   Begin MSComCtl2.DTPicker dtTime 
      Height          =   285
      Left            =   6480
      TabIndex        =   10
      Top             =   2760
      Width           =   2700
      _ExtentX        =   4763
      _ExtentY        =   503
      _Version        =   393216
      Format          =   123207682
      UpDown          =   -1  'True
      CurrentDate     =   40428
   End
   Begin VB.Frame fraAssigned 
      Caption         =   "Available Activity Types"
      Height          =   3255
      Left            =   0
      TabIndex        =   17
      Top             =   120
      Width           =   3195
      Begin VB.CommandButton cmdAdd 
         Caption         =   "Add -->"
         Height          =   345
         Left            =   1560
         TabIndex        =   1
         Top             =   2760
         Visible         =   0   'False
         Width           =   1467
      End
      Begin MSComctlLib.ListView lvActivityTypes 
         DragIcon        =   "frmActivityEditor.frx":0CCA
         Height          =   2880
         Left            =   120
         TabIndex        =   0
         Top             =   240
         Width           =   2925
         _ExtentX        =   5159
         _ExtentY        =   5080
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
   Begin MSComCtl2.DTPicker dtDuration 
      Height          =   285
      Left            =   6480
      TabIndex        =   12
      Top             =   3720
      Width           =   2700
      _ExtentX        =   4763
      _ExtentY        =   503
      _Version        =   393216
      CustomFormat    =   "HH:mm:ss"
      Format          =   123207683
      UpDown          =   -1  'True
      CurrentDate     =   40428
   End
   Begin MSComCtl2.MonthView mvDate 
      Height          =   2370
      Left            =   6480
      TabIndex        =   8
      Top             =   360
      Width           =   2700
      _ExtentX        =   4763
      _ExtentY        =   4180
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   -2147483633
      Appearance      =   1
      StartOfWeek     =   123207682
      CurrentDate     =   40429
   End
   Begin VB.Frame fraCategories 
      Caption         =   "Categories"
      Height          =   3255
      Left            =   3240
      TabIndex        =   21
      Top             =   120
      Width           =   3195
      Begin VB.CommandButton cmdRemoveCategory 
         Caption         =   "Remove"
         Height          =   345
         Left            =   1680
         TabIndex        =   7
         Top             =   2760
         Width           =   1350
      End
      Begin VB.CommandButton cmdAddCategory 
         Caption         =   "Add"
         Height          =   345
         Left            =   120
         TabIndex        =   6
         Top             =   2760
         Width           =   1467
      End
      Begin VB.ComboBox cboCategories 
         Height          =   315
         Left            =   120
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   240
         Width           =   2895
      End
      Begin MSComctlLib.ListView lvSubCategories 
         DragIcon        =   "frmActivityEditor.frx":1994
         Height          =   2100
         Left            =   120
         TabIndex        =   5
         Top             =   600
         Width           =   2925
         _ExtentX        =   5159
         _ExtentY        =   3704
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
   Begin VB.Frame fraUnassigned 
      Caption         =   "Activity Values"
      Height          =   3255
      Left            =   3240
      TabIndex        =   20
      Top             =   120
      Visible         =   0   'False
      Width           =   5760
      Begin VB.CommandButton cmdRemove 
         Caption         =   "Remove"
         Height          =   345
         Left            =   4080
         TabIndex        =   3
         Top             =   2760
         Visible         =   0   'False
         Width           =   1467
      End
      Begin MSComctlLib.ListView lvActivityValues 
         DragIcon        =   "frmActivityEditor.frx":265E
         Height          =   2400
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Width           =   5445
         _ExtentX        =   9604
         _ExtentY        =   4233
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   0   'False
         OLEDropMode     =   1
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         OLEDropMode     =   1
         NumItems        =   0
      End
   End
   Begin VB.Label lblTime 
      Caption         =   "Activity Start Time:"
      Height          =   255
      Left            =   1080
      TabIndex        =   26
      Top             =   3480
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.Label lblCategories 
      Caption         =   "Selected Categories:"
      Height          =   255
      Left            =   120
      TabIndex        =   25
      Top             =   4080
      Width           =   2295
   End
   Begin VB.Label lblNote 
      Caption         =   "Note:"
      Height          =   255
      Left            =   120
      TabIndex        =   24
      Top             =   3480
      Width           =   615
   End
   Begin VB.Label lblUnassignedDuration 
      Caption         =   "Unassigned Duration: 0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   23
      Top             =   5400
      Visible         =   0   'False
      Width           =   7095
   End
   Begin VB.Label lblTotalDuration 
      Caption         =   "Total Duration: 0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   22
      Top             =   5040
      Visible         =   0   'False
      Width           =   7095
   End
   Begin VB.Label lblDate 
      Caption         =   "Activity Start Date && Time:"
      Height          =   255
      Left            =   6480
      TabIndex        =   19
      Top             =   120
      Width           =   1935
   End
   Begin VB.Label lblDuration 
      Caption         =   "Duration (hh:mm:ss)"
      Height          =   255
      Left            =   6480
      TabIndex        =   18
      Top             =   3480
      Width           =   1935
   End
End
Attribute VB_Name = "frmActivityEditor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const m_NAME = "frmActivityEditor"

Private m_blnFormLoaded As Boolean
Private m_blnLVBusy As Boolean
Private m_frmParent As Form

Private m_blnActivity As Boolean
Private m_dblInactivitySeconds As Double
Private m_lngOldMouseX As Long
Private m_lngOldMouseY As Long

Private m_blnOK As Boolean
Private m_lngFormMode As Long

Private m_lngDefaultDate As Long

Private m_dblInactivityStart As Double
Private m_dblInactivityEnd As Double
Private m_blnDiableCancel As Boolean

Private m_strProjectID As String
Private m_strTaskID As String
Private m_strActivityID As String

Private m_objActivityList As CCollection
Private m_strSelectedActivityID As String
Private m_strSelectedActivityIDPrev As String

Private m_dblDuration As Double
Private m_dblDurationRemaining As Double

Private m_strDragItem As String

Private Const m_MODEADD = 1
Private Const m_MODEPICK = 2
Private Const m_MODEIDLESPLIT = 3
Private Const m_MODEMANUALSPLIT = 4

Private Const m_MAXDATE = "31/12/9999"
Private Const m_MINDATE = "1/01/1753"

'Private Const m_OFFSET = 5895

Private Sub pvtActivitySelect(blnNewItem_a As Boolean)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtActivitySelect"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnRefresh As Boolean
  Dim dblTotalDuration As Double
  Dim lngI As Long
  Dim objActivity As CActivity

  blnRefresh = False
  If m_strSelectedActivityIDPrev <> m_strSelectedActivityID Or Not blnNewItem_a Then
    'save old note and duration
    If Len(m_strSelectedActivityIDPrev) > 0 Then
      Set objActivity = m_objActivityList.Item(m_strSelectedActivityIDPrev)
      If Not objActivity Is Nothing Then
        objActivity.Notes = txtNote.Text
        objActivity.Categories = txtCategories.Text
        objActivity.TimeCount = pvtTimeFrameGet(dtDuration.Value)
        blnRefresh = True
      End If
    End If
  End If
    
  If blnNewItem_a Then
    If Len(m_strSelectedActivityID) > 0 Then
      'show new note and duration
      Set objActivity = m_objActivityList.Item(m_strSelectedActivityID)
      If Not objActivity Is Nothing Then
        txtNote.Text = objActivity.Notes
        txtCategories.Text = objActivity.Categories
        dtDuration.Value = pvtTimeFrameSet(CLng(objActivity.TimeCount))
      End If
      
      txtNote.Enabled = True
      txtNote.BackColor = &H80000005
      cboCategories.Enabled = True
      cboCategories.BackColor = &H80000005
      lvSubCategories.Enabled = True
      lvSubCategories.BackColor = &H80000005
      dtDuration.Enabled = True
      cmdRemove.Enabled = True
    Else
      txtNote.Enabled = False
      txtNote.BackColor = &H8000000F
      cboCategories.Enabled = False
      cboCategories.BackColor = &H8000000F
      lvSubCategories.Enabled = False
      lvSubCategories.BackColor = &H8000000F
      dtDuration.Enabled = False
      cmdRemove.Enabled = False
    End If
  End If
  
  dblTotalDuration = 0
  For lngI = 1 To m_objActivityList.Count
    Set objActivity = m_objActivityList.Item(lngI)
    dblTotalDuration = dblTotalDuration + objActivity.TimeCount
  Next
  
  cmdOK.Enabled = False
  If dblTotalDuration > m_dblDuration Then
    m_dblDurationRemaining = m_dblDuration - dblTotalDuration
    
    lblUnassignedDuration.ForeColor = vbRed
    lblUnassignedDuration.Caption = "Unassigned Duration: Time exceeded by " & pvtTimeFrameDisplay(CLng(m_dblDurationRemaining * -1))
  Else
    m_dblDurationRemaining = m_dblDuration - dblTotalDuration
    
    If m_dblDurationRemaining = 0 Then
      lblUnassignedDuration.ForeColor = &H8000&
      cmdOK.Enabled = True
    Else
      lblUnassignedDuration.ForeColor = &H80000012
    End If
    lblUnassignedDuration.Caption = "Unassigned Duration: " & pvtTimeFrameDisplay(CLng(m_dblDurationRemaining))
  End If
  
  If blnRefresh Then
    pvtRefreshActivityValues True
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub pvtSave()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtSave"
  #End If
  On Error GoTo ErrTrap

  Dim dblEndDateTime As Double
  Dim dblStartDateTime As Double
  Dim lngI As Long
  Dim objActivity As CActivity
  Dim objEditActivity As CActivity
  Dim objListActivity As CActivity
  Dim strActivity As String
  Dim strProjectID As String
  Dim strTaskID As String
  
  If m_lngFormMode = m_MODEADD Then
    If DateValidateInput(mvDate.Value & " " & dtTime.Value) Then
      dblStartDateTime = DateTimeInput(mvDate.Value & " " & dtTime.Value)
    End If
    dblEndDateTime = CDateTimeAdd(dblStartDateTime, pvtTimeFrameGet(dtDuration.Value), "s")
    strActivity = lvActivityTypes.SelectedItem.Key
  
    Set objActivity = New CActivity
    objActivity.SessionStartDateTime = dblStartDateTime
    objActivity.ProjectID = m_strProjectID
    objActivity.TaskID = m_strTaskID
    objActivity.FirstDateTime = dblStartDateTime
    objActivity.LastDateTime = dblStartDateTime
    objActivity.TimeCount = 0
    objActivity.Name = strActivity
    objActivity.Notes = Trim$(txtNote.Text)
    objActivity.Categories = Trim$(txtCategories.Text)
    objActivity.TrackStop dblEndDateTime
    
    g_objActivityList.Add objActivity, objActivity.ActivityID
  End If
  
  If m_lngFormMode = m_MODEPICK Then
    If DateValidateInput(mvDate.Value & " " & dtTime.Value) Then
      dblStartDateTime = DateTimeInput(mvDate.Value & " " & dtTime.Value)
    End If
    dblEndDateTime = CDateTimeAdd(dblStartDateTime, pvtTimeFrameGet(dtDuration.Value), "s")
    strActivity = lvActivityTypes.SelectedItem.Key
  
    Set objActivity = New CActivity
    objActivity.SessionStartDateTime = m_dblInactivityStart
    objActivity.ProjectID = ""
    objActivity.TaskID = "" 'note: it was "'" but it looked odd
    objActivity.FirstDateTime = m_dblInactivityStart
    objActivity.LastDateTime = m_dblInactivityStart
    objActivity.TimeCount = 0
    objActivity.Name = strActivity
    objActivity.Notes = Trim$(txtNote.Text)
    objActivity.Categories = Trim$(txtCategories.Text)
    objActivity.TrackStop m_dblInactivityEnd
    
    g_objActivityList.Add objActivity, objActivity.ActivityID
  End If
  
  If m_lngFormMode = m_MODEIDLESPLIT Or m_lngFormMode = m_MODEMANUALSPLIT Then
    If m_lngFormMode = m_MODEMANUALSPLIT Then
      Set objEditActivity = g_objActivityList.Item(m_strActivityID)
      
      dblStartDateTime = objEditActivity.FirstDateTime
      strProjectID = objEditActivity.ProjectID
      strTaskID = objEditActivity.TaskID
      
      g_objActivityList.Remove objEditActivity.ActivityID
    Else
      dblStartDateTime = m_dblInactivityStart
      strProjectID = ""
      strTaskID = ""
    End If
    
    For lngI = 1 To m_objActivityList.Count
      Set objListActivity = m_objActivityList.Item(lngI)
      
      dblEndDateTime = CDateTimeAdd(dblStartDateTime, objListActivity.TimeCount, "s")
      
      Set objActivity = New CActivity
      objActivity.SessionStartDateTime = dblStartDateTime
      objActivity.ProjectID = strProjectID
      objActivity.TaskID = strTaskID
      objActivity.FirstDateTime = dblStartDateTime
      objActivity.LastDateTime = dblStartDateTime
      objActivity.TimeCount = 0
      objActivity.Name = objListActivity.Name
      objActivity.Notes = objListActivity.Notes
      objActivity.Categories = objListActivity.Categories
      objActivity.TrackStop dblEndDateTime
      
      g_objActivityList.Add objActivity, objActivity.ActivityID
      
      dblStartDateTime = CDateTimeAdd(dblEndDateTime, 1, "s")
    Next
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Function pvtTimeFrameGet(strDuration_a As String) As Long
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtTimeFrameGet"
  #End If
  On Error GoTo ErrTrap

  Dim lngResult As Long
  Dim lngOffset As Long
  Dim lngHours As Long
  Dim lngMinutes As Long
  Dim lngSeconds As Long
  Dim strTemp As String
  
  lngResult = 0
  lngOffset = 0
  
  strTemp = strDuration_a
  If strDuration_a = "12:00:00 AM" Then
    lngResult = 0
  Else
    If Left$(strDuration_a, 3) = "12:" And Right$(strDuration_a, 2) = "AM" Then
      lngOffset = -43200 'ie: 12 hours * 60 minutes * 60 seconds
    ElseIf Left$(strDuration_a, 3) <> "12:" And Right$(strDuration_a, 2) = "PM" Then
      lngOffset = 43200 'ie: 12 hours * 60 minutes * 60 seconds
    End If
    
    strTemp = StrTok(strTemp, " ")
    lngHours = StrTok(strTemp, ":")
    lngMinutes = StrTok(strTemp, ":")
    lngSeconds = StrTok(strTemp, ":")
    
    lngResult = lngResult + lngSeconds
    lngResult = lngResult + lngMinutes * 60
    lngResult = lngResult + lngHours * 3600
    lngResult = lngResult + lngOffset
  End If
  
  pvtTimeFrameGet = lngResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Private Function pvtTimeFrameDisplay(lngDuration_a As Long) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtTimeFrameDisplay"
  #End If
  On Error GoTo ErrTrap

  Dim dblDateTime As Double
  Dim strResult As String
  
  strResult = ""
  
  dblDateTime = Val(DateSystem() & "000000")
  dblDateTime = CDateTimeAdd(dblDateTime, lngDuration_a, "s")
  
  pvtTimeFrameDisplay = TimeReportOut(dblDateTime, "h:mm:ss")
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function


Private Function pvtValidate() As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtValidate"
  #End If
  On Error GoTo ErrTrap
  
  Dim dblStartDateTime As Double
  Dim dblEndDateTime As Double

  If m_lngFormMode <> m_MODEIDLESPLIT And m_lngFormMode <> m_MODEMANUALSPLIT Then
    If pvtTimeFrameGet(dtDuration.Value) = 0 Then
      fc.RaiseError g_ERRCANNOTHAVENODURATION
    End If
  End If
  
  If DateValidateInput(mvDate.Value & " " & dtTime.Value) Then
    dblStartDateTime = DateTimeInput(mvDate.Value & " " & dtTime.Value)
  End If
  dblEndDateTime = CDateTimeAdd(dblStartDateTime, pvtTimeFrameGet(dtDuration.Value), "s")
  If PeriodIDGet(DateTimeToDate(dblStartDateTime)) <> PeriodIDGet(DateTimeToDate(dblEndDateTime)) Then
    fc.RaiseError g_ERRDURATIONCANNOTSPANPERIODS
  End If
  
  pvtValidate = True
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Private Sub cboCategories_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cboCategories_Click"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long
  Dim objItem As ListItem
  Dim objSubCategory As CString
  Dim strCategory As String
  Dim strSelectedCategory As String
  Dim strTemp As String
  
  strSelectedCategory = cboCategories.Text
  lvSubCategories.ListItems.Clear
  
  If Len(strSelectedCategory) > 0 Then
    For lngI = 1 To g_objActivitySubCategoryList.Count
      Set objSubCategory = g_objActivitySubCategoryList.Item(lngI)
      strTemp = objSubCategory.Value
      strCategory = StrTok(strTemp, g_CATEGORYDELIM)
      
      If UCase$(strCategory) = UCase$(strSelectedCategory) Then
        Set objItem = lvSubCategories.ListItems.Add()
        objItem.Key = strTemp
        objItem.Text = ""
        objItem.SubItems(1) = strTemp
      End If
    Next
  End If
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub cmdAdd_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdAdd_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtAdd lvActivityTypes.SelectedItem.Key
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub pvtAdd(strActivity_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtAdd"
  #End If
  On Error GoTo ErrTrap
  
  Dim objActivity As CActivity

  Set objActivity = New CActivity
  objActivity.SessionStartDateTime = m_dblInactivityStart
  objActivity.ProjectID = ""
  objActivity.TaskID = ""
  objActivity.FirstDateTime = m_dblInactivityStart
  objActivity.LastDateTime = m_dblInactivityStart
  objActivity.TimeCount = m_dblDurationRemaining
  objActivity.Name = strActivity_a
  objActivity.Notes = ""
  objActivity.Categories = ""
  
  m_objActivityList.Add objActivity, objActivity.ActivityID
  pvtActivitySelect False
  pvtRefreshActivityValues True
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub cmdAddCategory_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdAddCategory_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtSubCategoryAdd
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

  CMD_OK__Click
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub CMD_OK__Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".CMD_OK__Click"
  #End If
  On Error GoTo ErrTrap

  If pvtValidate() Then
    pvtActivitySelect False
    pvtSave
    m_blnOK = True
    m_blnDiableCancel = False
    Unload Me
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub



Private Sub cmdRemove_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdRemove_Click"
  #End If
  On Error GoTo ErrTrap
  
  If Len(m_strSelectedActivityID) > 0 Then
    m_objActivityList.Remove m_strSelectedActivityID
    m_strSelectedActivityID = ""
    dtDuration.Value = "00:00:00"
    txtNote.Text = ""
    pvtActivitySelect True
  End If
  
  pvtRefreshActivityValues False
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub cmdRemoveCategory_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdRemoveCategory_Click"
  #End If
  On Error GoTo ErrTrap
  
  Dim strCategory As String
  Dim strSubCategory As String
  Dim strCategoryValue As String
  Dim strItem As String
  Dim strSectionData As String
  Dim strPrefix As String
  Dim strSuffix As String
  Dim strTemp As String
  
  strCategory = cboCategories.Text
  If lvSubCategories.SelectedItem Is Nothing Then
    fc.RaiseError g_ERRNOCATEGORYSUBCATEGORY
  Else
    strSubCategory = lvSubCategories.SelectedItem.Key
    
    strCategoryValue = txtCategories.Text
    strCategoryValue = Replace(strCategoryValue, ", ", ",")
    strCategoryValue = Replace(strCategoryValue, "] [", "][")
    
    'categoryvalue is stored such as: [location: melbourne][clients: francis, mikael]
    
    strPrefix = StrTok(strCategoryValue, "[" & strCategory & ":")
    strTemp = Trim$(StrTok(strCategoryValue, "]"))
    While Len(strTemp) > 0
      strItem = StrTok(strTemp, ",")
      If InStr("," & strSectionData & ",", "," & strItem & ",") = 0 And UCase$(strItem) <> UCase$(strSubCategory) Then
        strSectionData = TokStr(strSectionData, strItem, ",")
      End If
    Wend
    strSuffix = strCategoryValue
    
    If Len(strSectionData) > 0 Then
      strCategoryValue = strPrefix & "[" & strCategory & ": " & strSectionData & "]" & strSuffix
    Else
      strCategoryValue = strPrefix & strSuffix
    End If
    strCategoryValue = Replace(strCategoryValue, ",", ", ")
    strCategoryValue = Replace(strCategoryValue, "][", "] [")
    
    txtCategories.Text = strCategoryValue
  End If
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub cmdSplit_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdSplit_Click"
  #End If
  On Error GoTo ErrTrap

  pvtSplit
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub
Private Sub pvtSplit()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtSplit"
  #End If
  On Error GoTo ErrTrap

  If m_lngFormMode <> m_MODEMANUALSPLIT Then
    m_lngFormMode = m_MODEIDLESPLIT
  End If
  
  tmr.Enabled = False
  Width = 12300
  Height = 6295
  
  lblDate.Top = lblNote.Top
  lblDate.Left = 120
  lblDate.Caption = "Activity Start Date:"
  'mvDate.Left = mvDate.Left + fraUnassigned.Width - fraCategories.Width
  mvDate.Visible = False
  txtDate.Top = txtNote.Top
  txtDate.Left = 120
  txtDate.Visible = True
  lblTime.Top = lblCategories.Top
  lblTime.Left = 120
  lblTime.Visible = True
  dtTime.Top = txtCategories.Top
  dtTime.Left = 120
  lblDuration.Left = lblDuration.Left + fraUnassigned.Width - fraCategories.Width + 200
  dtDuration.Left = dtDuration.Left + fraUnassigned.Width - fraCategories.Width + 200
  
  fraCategories.Left = lblDuration.Left - 200
  fraCategories.Top = fraUnassigned.Top
  
  lblNote.Left = fraUnassigned.Left
  txtNote.Left = lblNote.Left
  
  lblCategories.Left = lblNote.Left
  txtCategories.Left = lblNote.Left
  
  'lblTotalDuration.Top = lblTotalDuration.Top + fraCategories.Height + 105
  'lblUnassignedDuration.Top = lblUnassignedDuration.Top + fraCategories.Height + 105
  
  lvActivityTypes.Height = lvActivityTypes.Height - cmdAdd.Height - 105
  lvActivityValues.Height = lvActivityTypes.Height
  'cmdSplit.Top = cmdSplit.Top + fraCategories.Height + 105
  cmdOK.Top = Height - 810
  cmdOK.Left = Width - 3210
  cmdCancel.Top = cmdOK.Top
  cmdCancel.Left = Width - 1650
  
  fraUnassigned.Visible = True
  lblTotalDuration.Visible = True
  lblUnassignedDuration.Visible = True
  cmdAdd.Visible = True
  cmdRemove.Visible = True
  cmdSplit.Visible = False
  
  txtNote.Enabled = False
  txtNote.BackColor = &H8000000F
  cboCategories.Enabled = False
  cboCategories.BackColor = &H8000000F
  lvSubCategories.Enabled = False
  lvSubCategories.BackColor = &H8000000F
  dtDuration.Enabled = False
  cmdRemove.Enabled = False
  
  If m_frmParent.Top < Screen.Height Then
    FormCentre m_frmParent, Me
  Else
    FormCentre Nothing, Me
  End If
  
  dtDuration.Value = "00:00:00"
  m_dblDurationRemaining = m_dblDuration
  
  lblTotalDuration.Caption = "Total Duration: " & pvtTimeFrameDisplay(CLng(m_dblDurationRemaining))
  lblUnassignedDuration.Caption = "Unassigned Duration: " & pvtTimeFrameDisplay(CLng(m_dblDurationRemaining))
  pvtRefreshActivityValues True
  cmdOK.Enabled = False
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub pvtPick()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtPick"
  #End If
  On Error GoTo ErrTrap

  lblDate.Top = lblDuration.Top - 2200
  lblDate.Left = lblDuration.Left
  lblDate.Caption = "Activity Start Date:"
  'mvDate.Left = mvDate.Left + fraUnassigned.Width - fraCategories.Width
  mvDate.Visible = False
  txtDate.Top = lblDate.Top + 300
  txtDate.Left = lblDate.Left
  txtDate.Visible = True
  lblTime.Top = txtDate.Top + 400
  lblTime.Left = lblDate.Left
  lblTime.Visible = True
  dtTime.Top = lblTime.Top + 300
  dtTime.Left = lblDate.Left
  
  cmdSplit.Top = fraUnassigned.Top + 200
  cmdSplit.Left = cmdCancel.Left - 600
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub



Private Sub dtDuration_Change()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".dtDuration_Change"
  #End If
  On Error GoTo ErrTrap
  
  If m_lngFormMode = m_MODEIDLESPLIT Or m_lngFormMode = m_MODEMANUALSPLIT Then
    pvtActivitySelect False
  End If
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
  
  Dim lngI As Long
  Dim objActivity As CActivity
  Dim objCategory As CString
  Dim objEditActivity As CActivity
  Dim objItem As ListItem
  Dim objIdleActivityOption As CString

  If Not m_blnFormLoaded Then
    'do the formpopulate stuff here
    If m_lngFormMode = m_MODEADD Then
      SetCaption Me, "Add Activity"
      
      mvDate.MaxDate = DateReportOut(CDateAdd(PeriodDateStartGet(g_strSelectedActivityWeek), 6), "dd/MM/yyyy")
      mvDate.MinDate = DateReportOut(PeriodDateStartGet(g_strSelectedActivityWeek), "dd/MM/yyyy")
      mvDate.Value = DateReportOut(m_lngDefaultDate, "dd/MM/yyyy")
      txtDate.Text = DateReportOut(m_lngDefaultDate, "dd/MM/yyyy")
      dtTime.Value = TimeFormOut(DateTimeSystem(), "hh:nn:ss")
      dtDuration.Value = "00:00:00"
      
      mvDate.Enabled = True
      dtTime.Enabled = True
      dtDuration.Enabled = True
      
      fraUnassigned.Visible = False
      lblTotalDuration.Visible = False
      lblUnassignedDuration.Visible = False
      cmdSplit.Visible = False
      cmdAdd.Visible = False
      cmdRemove.Visible = False
      tmr.Enabled = True
    End If
    
    If m_lngFormMode = m_MODEPICK Then
      SetCaption Me, "Idle Activity"
      
      mvDate.MaxDate = m_MAXDATE
      mvDate.MinDate = m_MINDATE
      mvDate.Value = DateReportOut(DateTimeToDate(m_dblInactivityStart), "dd/MM/yyyy")
      txtDate.Text = DateReportOut(DateTimeToDate(m_dblInactivityStart), "dd/MM/yyyy")
      dtTime.Value = TimeReportOut(m_dblInactivityStart, "h:mm:ss AMPM")
      m_dblDuration = CDateTimeDiff(m_dblInactivityStart, m_dblInactivityEnd, "s")
      dtDuration.Value = pvtTimeFrameSet(CLng(m_dblDuration))
    
      mvDate.Enabled = False
      dtTime.Enabled = False
      dtDuration.Enabled = False
      
      fraUnassigned.Visible = False
      lblTotalDuration.Visible = False
      lblUnassignedDuration.Visible = False
      cmdSplit.Visible = True
      cmdAdd.Visible = False
      cmdRemove.Visible = False
      tmr.Enabled = True
    End If
    
    If m_lngFormMode = m_MODEMANUALSPLIT Then
      SetCaption Me, "Split Activity"
      
      Set objEditActivity = g_objActivityList.Item(m_strActivityID)
    
      mvDate.MaxDate = m_MAXDATE
      mvDate.MinDate = m_MINDATE
      mvDate.Value = DateReportOut(DateTimeToDate(objEditActivity.FirstDateTime), "dd/MM/yyyy")
      txtDate.Text = DateReportOut(DateTimeToDate(objEditActivity.FirstDateTime), "dd/MM/yyyy")
      dtTime.Value = TimeReportOut(objEditActivity.FirstDateTime, "h:mm:ss AMPM")
      m_dblDuration = objEditActivity.TimeCount
      dtDuration.Value = pvtTimeFrameSet(CLng(m_dblDuration))
      m_dblDurationRemaining = m_dblDuration
      
      lblTotalDuration.Caption = "Total Duration: " & pvtTimeFrameDisplay(CLng(m_dblDurationRemaining))
      lblUnassignedDuration.Caption = "Unassigned Duration: " & pvtTimeFrameDisplay(CLng(m_dblDurationRemaining))
    
      mvDate.Enabled = False
      dtTime.Enabled = False
      
      Set objActivity = New CActivity
      objActivity.SessionStartDateTime = objEditActivity.FirstDateTime
      objActivity.ProjectID = objEditActivity.ProjectID
      objActivity.TaskID = objEditActivity.TaskID
      objActivity.FirstDateTime = objEditActivity.FirstDateTime
      objActivity.LastDateTime = objEditActivity.FirstDateTime
      objActivity.TimeCount = objEditActivity.TimeCount
      objActivity.Name = objEditActivity.Name
      objActivity.Notes = objEditActivity.Notes
      objActivity.Categories = objEditActivity.Categories
      
      m_objActivityList.Add objActivity, objActivity.ActivityID
      pvtRefreshActivityValues False
      pvtActivitySelect False
    End If
    
    'populate activity types
    lvActivityTypes.ListItems.Clear
    For lngI = 1 To g_objIdleActivityList.Count
      Set objIdleActivityOption = g_objIdleActivityList.Item(lngI)
      
      Set objItem = lvActivityTypes.ListItems.Add()
      objItem.Key = objIdleActivityOption.Value
      objItem.Text = ""
      objItem.SubItems(1) = objIdleActivityOption.Value
    Next
    
    'populate categories
    cboCategories.Clear
    For lngI = 1 To g_objActivityCategoryList.Count
      Set objCategory = g_objActivityCategoryList.Item(lngI)
      cboCategories.AddItem objCategory.Value
    Next
    If g_objActivityCategoryList.Count > 0 Then
      cboCategories.ListIndex = 0
    End If
    
    m_blnFormLoaded = True
  End If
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


Private Sub Form_Load()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Form_Load"
  #End If
  On Error GoTo ErrTrap

  m_blnFormLoaded = False
  m_blnLVBusy = False
  Set m_objActivityList = New CCollection
  m_blnActivity = True
  
  Width = 9330
  Height = 5485
  If m_frmParent.Top < Screen.Height Then
    FormCentre m_frmParent, Me
  Else
    FormCentre Nothing, Me
  End If
  m_blnOK = False
  
  lvActivityTypes.ColumnHeaders.Add , , "", 5 'dummy column to stop the stupid grid selection rectangle from appearing
  lvActivityTypes.ColumnHeaders.Add , , "Activity", lvActivityTypes.Width - 105 - 250 '250 to cater for vertical scrollbar (to make horizontal scrollbar not appear)
  lvActivityTypes.Sorted = True
  lvActivityTypes.SortKey = 1
  
  lvActivityValues.ColumnHeaders.Add , , "", 5 'dummy column to stop the stupid grid selection rectangle from appearing
  lvActivityValues.ColumnHeaders.Add , , "Activity", 4000
  lvActivityValues.ColumnHeaders.Add , , "Total Duration", lvActivityValues.Width - 4000 - 105 - 250 '250 to cater for vertical scrollbar (to make horizontal scrollbar not appear)
  lvActivityValues.Sorted = True
  'lvActivityValues.SortKey = 1
  
  lvSubCategories.ColumnHeaders.Add , , "", 5 'dummy column to stop the stupid grid selection rectangle from appearing
  lvSubCategories.ColumnHeaders.Add , , "Category", lvSubCategories.Width - 105 - 250 '250 to cater for vertical scrollbar (to make horizontal scrollbar not appear)
  lvSubCategories.Sorted = True
  lvSubCategories.SortKey = 1
  
  If m_lngFormMode = m_MODEMANUALSPLIT Then
    pvtSplit
  ElseIf m_lngFormMode = m_MODEPICK Then
    pvtPick
  End If
  Exit Sub

ErrTrap:
  fc.DisplayError
End Sub


Private Sub pvtRefreshActivityValues(blnPreserveSelection_a As Boolean)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtRefreshActivityValues"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long
  Dim lngSelItem As Long
  Dim objFirstItem As ListItem
  Dim objItem As ListItem
  Dim objActivity As CActivity

  If Not m_blnLVBusy Then
    m_blnLVBusy = True
    
    Set objFirstItem = lvActivityValues.GetFirstVisible
    If Not lvActivityValues.SelectedItem Is Nothing Then
      lngSelItem = lvActivityValues.SelectedItem.Index
    End If
    
    lvActivityValues.ListItems.Clear
    For lngI = 1 To m_objActivityList.Count
      Set objActivity = m_objActivityList.Item(lngI)
      
      If Not objActivity.IsMe() Then
        If Not g_objIgnoreList.Exists(objActivity.Name) Then
          Set objItem = lvActivityValues.ListItems.Add()
          objItem.Key = objActivity.ActivityID
          objItem.Text = ""
          'objItem.SubItems(1) = objWindow.ActivityID
          objItem.SubItems(1) = objActivity.Name
          objItem.SubItems(2) = TimeframeFormOut(objActivity.TimeCount)
        End If
      End If
    Next
    
    If Not objFirstItem Is Nothing Then
      ListViewSetFirst lvActivityValues, objFirstItem
    End If
    
    If lngSelItem <> 0 And blnPreserveSelection_a Then
      Set lvActivityValues.SelectedItem = lvActivityValues.ListItems(lngSelItem)
    End If
    
    m_blnLVBusy = False
  End If
  Exit Sub
  
ErrTrap:
  m_blnLVBusy = False
  fc.RaiseError
  Resume
End Sub



Public Function ShowFormAdd(frmParent_a As Form, strProjectID_a As String, strTaskID_a As String, lngDefaultDate_a As Long) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ShowFormAdd"
  #End If
  On Error GoTo ErrTrap

  m_lngFormMode = m_MODEADD
  Set m_frmParent = frmParent_a
  m_strProjectID = strProjectID_a
  m_strTaskID = strTaskID_a
  m_lngDefaultDate = lngDefaultDate_a
  
  m_blnDiableCancel = False
  Show vbModal
  
  Set m_frmParent = Nothing
  
  ShowFormAdd = m_blnOK
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function


Public Function ShowFormPick(frmParent_a As Form, dblInactivityStart_a As Double, dblInactivityEnd_a As Double, blnDisableCancel_a As Boolean) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ShowFormPick"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnVisible As Boolean
  
  m_lngFormMode = m_MODEPICK
  Set m_frmParent = frmParent_a
  m_dblInactivityStart = dblInactivityStart_a
  m_dblInactivityEnd = dblInactivityEnd_a
  
  blnVisible = m_frmParent.Visible
  If Not blnVisible Then
    m_frmParent.FormReShow False
  End If
  
  m_blnDiableCancel = blnDisableCancel_a
  cmdCancel.Enabled = Not m_blnDiableCancel
  Show vbModal
  
  If Not blnVisible Then
    m_frmParent.FormHide
  End If
  
  Set m_frmParent = Nothing
  
  ShowFormPick = m_blnOK
  Exit Function
  
ErrTrap:
  fc.RaiseError
  Resume
End Function
Public Function ShowFormSplit(frmParent_a As Form, strSelectedProjectID_a As String, strSelectedTaskID_a As String, strSelectedActivityID_a As String) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ShowFormSplit"
  #End If
  On Error GoTo ErrTrap
  
  m_lngFormMode = m_MODEMANUALSPLIT
  Set m_frmParent = frmParent_a
  
  m_strProjectID = strSelectedProjectID_a
  m_strTaskID = strSelectedTaskID_a
  m_strActivityID = strSelectedActivityID_a
  
  m_blnDiableCancel = False
  Show vbModal
  
  Set m_frmParent = Nothing
  
  ShowFormSplit = m_blnOK
  Exit Function
  
ErrTrap:
  fc.RaiseError
  Resume
End Function
Private Function pvtTimeFrameSet(lngDuration_a As Long) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtTimeFrameSet"
  #End If
  On Error GoTo ErrTrap

  Dim dblDateTime As Double
  Dim strResult As String
  
  strResult = ""
  
  dblDateTime = Val(DateSystem() & "000000")
  dblDateTime = CDateTimeAdd(dblDateTime, lngDuration_a, "s")
  
  pvtTimeFrameSet = TimeReportOut(dblDateTime, "h:mm:ss AMPM")
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function


Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Form_QueryUnload"
  #End If
  On Error GoTo ErrTrap

  Cancel = m_blnDiableCancel
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub Form_Unload(Cancel As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Form_Unload"
  #End If
  On Error GoTo ErrTrap

  Set m_objActivityList = Nothing
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub lvActivityTypes_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvActivityTypes_ColumnClick"
  #End If
  On Error GoTo ErrTrap
  
  lvActivityTypes.SortKey = ColumnHeader.Index - 1
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub lvActivityTypes_DblClick()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvActivityTypes_DblClick"
  #End If
  On Error GoTo ErrTrap

  If m_lngFormMode = m_MODEPICK Then
    txtNote.SetFocus
  ElseIf cmdAdd.Visible Then
    pvtAdd lvActivityTypes.SelectedItem.Key
  End If
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub lvActivityTypes_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvActivityTypes_MouseDown"
  #End If
  On Error GoTo ErrTrap

  Dim objItem As ListItem
  
  If Button = vbLeftButton Then
    Set objItem = lvActivityTypes.HitTest(x, y)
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


Private Sub lvActivityValues_ItemClick(ByVal Item As MSComctlLib.ListItem)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvActivityValues_ItemClick"
  #End If
  On Error GoTo ErrTrap

  m_strSelectedActivityIDPrev = m_strSelectedActivityID
  m_strSelectedActivityID = Item.Key
  pvtActivitySelect True
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub lvActivityValues_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvActivityValues_MouseDown"
  #End If
  On Error GoTo ErrTrap
  
  Dim ctlHit As ListItem

  Set ctlHit = lvActivityValues.HitTest(x, y)
  If ctlHit Is Nothing Then
    m_strSelectedActivityIDPrev = m_strSelectedActivityID
    m_strSelectedActivityID = ""
    pvtActivitySelect True
  Else
    m_strSelectedActivityIDPrev = m_strSelectedActivityID
    m_strSelectedActivityID = ctlHit.Key
    pvtActivitySelect True
  End If
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub lvActivityValues_OLEDragDrop(Data As MSComctlLib.DataObject, Effect As Long, Button As Integer, Shift As Integer, x As Single, y As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".UNASSIGNED__OLEDragDrop"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnContinue As Boolean
  Dim strDragItemID As String
  Dim strDragItemIDs As String
  
  'dragging from unassigned activities
  blnContinue = Data.GetFormat(vbCFText)
  
  If blnContinue Then
    If Len(m_strDragItem) > 0 Then
      pvtAdd m_strDragItem
    End If
  
    Set lvActivityValues.DropHighlight = Nothing
    m_strDragItem = ""
  End If
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub lvActivityValues_OLEDragOver(Data As MSComctlLib.DataObject, Effect As Long, Button As Integer, Shift As Integer, x As Single, y As Single, State As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvActivityValues_OLEDragOver"
  #End If
  On Error GoTo ErrTrap
  
  Set lvActivityValues.DropHighlight = lvActivityValues.HitTest(x, y)
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub lvSubCategories_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvSubCategories_ColumnClick"
  #End If
  On Error GoTo ErrTrap
  
  lvSubCategories.SortKey = ColumnHeader.Index - 1
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub




Private Sub lvSubCategories_DblClick()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvSubCategories_DblClick"
  #End If
  On Error GoTo ErrTrap
  
  pvtSubCategoryAdd
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub pvtSubCategoryAdd()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtSubCategoryAdd"
  #End If
  On Error GoTo ErrTrap
  
  Dim strCategory As String
  Dim strSubCategory As String
  Dim strCategoryValue As String
  Dim strItem As String
  Dim strSectionData As String
  Dim strPrefix As String
  Dim strSuffix As String
  Dim strTemp As String
  
  strCategory = cboCategories.Text
  If lvSubCategories.SelectedItem Is Nothing Then
    fc.RaiseError g_ERRNOCATEGORYSUBCATEGORY
  Else
    strSubCategory = lvSubCategories.SelectedItem.Key
    
    strCategoryValue = txtCategories.Text
    strCategoryValue = Replace(strCategoryValue, ", ", ",")
    strCategoryValue = Replace(strCategoryValue, "] [", "][")
    
    'categoryvalue is stored such as: [location: melbourne][clients: francis, mikael]
    
    strPrefix = StrTok(strCategoryValue, "[" & strCategory & ":")
    strTemp = Trim$(StrTok(strCategoryValue, "]"))
    While Len(strTemp) > 0
      strItem = StrTok(strTemp, ",")
      If InStr("," & strSectionData & ",", "," & strItem & ",") = 0 Then
        strSectionData = TokStr(strSectionData, strItem, ",")
      End If
    Wend
    If InStr("," & strSectionData & ",", "," & strSubCategory & ",") = 0 Then
      strSectionData = TokStr(strSectionData, strSubCategory, ",")
    End If
    strSuffix = strCategoryValue
    
    strSectionData = StrSort(strSectionData, ",")
    strCategoryValue = strPrefix & "[" & strCategory & ": " & strSectionData & "]" & strSuffix
    strCategoryValue = Replace(strCategoryValue, "][", g_DELIM)
    strCategoryValue = Replace(strCategoryValue, "[", "")
    strCategoryValue = Replace(strCategoryValue, "]", "")
    strCategoryValue = StrSort(strCategoryValue, g_DELIM)
    strCategoryValue = "[" & Replace(strCategoryValue, g_DELIM, "][") & "]"
    strCategoryValue = Replace(strCategoryValue, ",", ", ")
    strCategoryValue = Replace(strCategoryValue, "][", "] [")
    
    txtCategories.Text = strCategoryValue
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
  Resume
End Sub



Private Sub mvDate_DateClick(ByVal DateClicked As Date)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mvDate_DateClick"
  #End If
  On Error GoTo ErrTrap
  
'  Dim lngDate As Long
'
'  If m_lngFormMode = m_MODEADD Then
'    If DateValidateInput(DateClicked & " " & dtTime.Value) Then
'      lngDate = DateInput(DateClicked)
'      cmdOK.Enabled = g_strSelectedActivityWeek = PeriodIDGet(lngDate)
'    End If
'  End If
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
  
  TIMER__InactivityTest
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub txtNote_KeyPress(KeyAscii As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".txtNote_KeyPress"
  #End If
  On Error GoTo ErrTrap

  If KeyAscii = vbKeyReturn Then
    CMD_OK__Click
  End If
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


