VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmOptions 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6375
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8910
   Icon            =   "frmOptions.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6375
   ScaleWidth      =   8910
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fra 
      Height          =   5175
      Index           =   0
      Left            =   240
      TabIndex        =   17
      Top             =   480
      Width           =   8415
      Begin VB.TextBox txtMaxInactivity 
         Height          =   285
         Left            =   360
         TabIndex        =   3
         Top             =   2520
         Width           =   1575
      End
      Begin VB.CheckBox chkHideTimeRunner 
         Caption         =   "Hide TimeRunner from the Activity Lists."
         Height          =   375
         Left            =   360
         TabIndex        =   4
         Top             =   4560
         Width           =   7335
      End
      Begin VB.TextBox txtShortDuration 
         Height          =   285
         Left            =   360
         TabIndex        =   2
         Top             =   1440
         Width           =   1575
      End
      Begin VB.TextBox txtInactivityPeriod 
         Height          =   285
         Left            =   360
         TabIndex        =   1
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label lbl 
         Caption         =   "Maximum Inactivity Timeframe in Hours - If Inactivity exceeds this Timeframe  it is discarded."
         Height          =   495
         Index           =   3
         Left            =   2280
         TabIndex        =   30
         Top             =   2520
         Width           =   5655
      End
      Begin VB.Label lbl 
         Caption         =   "Must be specified in Hours, between 1 and 24."
         Height          =   495
         Index           =   1
         Left            =   2280
         TabIndex        =   29
         Top             =   3000
         Width           =   5655
      End
      Begin VB.Label lbl 
         Caption         =   "Must be specified in Seconds, between 0 and 3600."
         Height          =   495
         Index           =   8
         Left            =   2280
         TabIndex        =   28
         Top             =   1920
         Width           =   5655
      End
      Begin VB.Label lbl 
         Caption         =   "Must be specified in Seconds, between 5 and 3600."
         Height          =   495
         Index           =   4
         Left            =   2280
         TabIndex        =   27
         Top             =   840
         Width           =   5655
      End
      Begin VB.Label lbl 
         Caption         =   "Inactivity Period - This is the length of time that the PC must not be used before Time Runner goes Idle."
         Height          =   495
         Index           =   6
         Left            =   2280
         TabIndex        =   26
         Top             =   360
         Width           =   5655
      End
      Begin VB.Label lbl 
         Caption         =   $"frmOptions.frx":0CCA
         Height          =   495
         Index           =   5
         Left            =   2280
         TabIndex        =   25
         Top             =   1440
         Width           =   5655
      End
   End
   Begin VB.Frame fra 
      Height          =   5175
      Index           =   2
      Left            =   240
      TabIndex        =   11
      Top             =   480
      Visible         =   0   'False
      Width           =   8415
      Begin VB.TextBox txtTimeBlockSize 
         Height          =   285
         Left            =   360
         TabIndex        =   12
         Top             =   360
         Width           =   1575
      End
      Begin VB.CommandButton cmdSyncLocationBrowse 
         Caption         =   "..."
         Height          =   285
         Left            =   6480
         TabIndex        =   14
         Top             =   1800
         Width           =   285
      End
      Begin VB.TextBox txtSyncLocation 
         Height          =   285
         Left            =   480
         TabIndex        =   13
         Top             =   1800
         Width           =   5895
      End
      Begin VB.Label lbl 
         Caption         =   "Time Block Size in Minutes - This defines the size of the Activity Groupings within Reports."
         Height          =   495
         Index           =   7
         Left            =   2280
         TabIndex        =   34
         Top             =   360
         Width           =   5655
      End
      Begin VB.Label lbl 
         Caption         =   "Must be specified in Minutes, between 1 and 60."
         Height          =   495
         Index           =   9
         Left            =   2280
         TabIndex        =   33
         Top             =   840
         Width           =   5655
      End
      Begin VB.Label lbl 
         Caption         =   "Synchronization Location - specifies the folder where  data is synchronized from."
         Height          =   495
         Index           =   11
         Left            =   480
         TabIndex        =   32
         Top             =   1440
         Width           =   7575
      End
   End
   Begin VB.Frame fra 
      Height          =   5175
      Index           =   1
      Left            =   240
      TabIndex        =   18
      Top             =   480
      Visible         =   0   'False
      Width           =   8415
      Begin VB.Frame fraLists 
         Caption         =   "Lists"
         Height          =   2775
         Left            =   120
         TabIndex        =   20
         Top             =   240
         Width           =   8175
         Begin VB.CommandButton cmdActivityCategoryList 
            Caption         =   "Activity Categories..."
            Height          =   360
            Left            =   360
            TabIndex        =   8
            Top             =   2160
            Width           =   1620
         End
         Begin VB.CommandButton cmdIdleActivityList 
            Caption         =   "Activity Type List..."
            Height          =   360
            Left            =   360
            TabIndex        =   7
            Top             =   1560
            Width           =   1620
         End
         Begin VB.CommandButton cmdIgnoreList 
            Caption         =   "Ignore List..."
            Height          =   360
            Left            =   360
            TabIndex        =   6
            Top             =   960
            Width           =   1620
         End
         Begin VB.CommandButton cmdExceptionList 
            Caption         =   "Exception List..."
            Height          =   360
            Left            =   360
            TabIndex        =   5
            Top             =   360
            Width           =   1620
         End
         Begin VB.Label lbl 
            Caption         =   "The Activity Categories are used when returning to Time Runner from an Idle state or when creating Manual Activities."
            Height          =   495
            Index           =   10
            Left            =   2280
            TabIndex        =   31
            Top             =   2160
            Width           =   5655
         End
         Begin VB.Label lbl 
            Caption         =   $"frmOptions.frx":0D59
            Height          =   495
            Index           =   2
            Left            =   2280
            TabIndex        =   23
            Top             =   1560
            Width           =   5655
         End
         Begin VB.Label lblIgnoreList 
            Caption         =   "The Ignore List controls whether or not certain Activities are displayed or not within Tasks."
            Height          =   495
            Left            =   2280
            TabIndex        =   22
            Top             =   960
            Width           =   5655
         End
         Begin VB.Label lbl 
            Caption         =   "The Exception List controls whether or not new time is tracked against existing Activities or not."
            Height          =   495
            Index           =   0
            Left            =   2280
            TabIndex        =   21
            Top             =   360
            Width           =   5655
         End
      End
      Begin VB.Frame fraRules 
         Caption         =   "Rules"
         Height          =   1935
         Left            =   120
         TabIndex        =   19
         Top             =   3120
         Width           =   8175
         Begin VB.CheckBox chkAutomaticRules 
            Caption         =   "Automatic Activity Rules"
            Height          =   375
            Left            =   360
            TabIndex        =   10
            Top             =   840
            Width           =   7335
         End
         Begin VB.CommandButton cmdActivityRules 
            Caption         =   "Activity Rules..."
            Height          =   360
            Left            =   360
            TabIndex        =   9
            Top             =   360
            Width           =   1620
         End
         Begin VB.Label lblActivityRules 
            Caption         =   "Activity Rules provide the facility to automate the assigning of Unassigned Activites into Tasks."
            Height          =   375
            Left            =   2280
            TabIndex        =   24
            Top             =   360
            Width           =   5655
         End
      End
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   360
      Left            =   7680
      TabIndex        =   16
      Top             =   5880
      Width           =   1140
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Height          =   360
      Left            =   6480
      TabIndex        =   15
      Top             =   5880
      Width           =   1140
   End
   Begin MSComctlLib.TabStrip ts 
      Height          =   5655
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8655
      _ExtentX        =   15266
      _ExtentY        =   9975
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   3
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "General"
            Key             =   "general"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Reference"
            Key             =   "reference"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "System"
            Key             =   "system"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmOptions"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const m_NAME = "frmOptions"

Private m_blnFormLoaded As Boolean

Private m_blnDirty As Boolean
Private m_blnResult As Boolean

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

Private Sub chkAutomaticRules_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".chkAutomaticRules_Click"
  #End If
  On Error GoTo ErrTrap

  pvtSetDirty True
  pvtControlsEnable
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub chkHideTimeRunner_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".chkHideTimeRunner_Click"
  #End If
  On Error GoTo ErrTrap

  pvtSetDirty True
  pvtControlsEnable
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub cmdActivityCategoryList_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdActivityCategoryList_Click"
  #End If
  On Error GoTo ErrTrap

  frmEditList.ShowForm "Activity Category List", g_objActivityCategoryList, "Sub Category List", g_objActivitySubCategoryList, True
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
    m_blnResult = True
    Unload Me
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
Private Function pvtValidate() As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtValidate"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngInactivityInSeconds As Long
  Dim dblMaxInactivityTimeframe As Long
  Dim lngShortDuration As Long
  Dim lngTimeBlockUnitInMinutes As Long
  
  lngInactivityInSeconds = Val(txtInactivityPeriod.Text)
  dblMaxInactivityTimeframe = Val(txtMaxInactivity.Text) * 60 * 60 'converted to seconds
  lngShortDuration = Val(txtShortDuration.Text)
  lngTimeBlockUnitInMinutes = Val(txtTimeBlockSize.Text)
  
  If lngInactivityInSeconds < g_MININACTIVITYPERIODINSECONDS Or lngInactivityInSeconds > g_MAXINACTIVITYPERIODINSECONDS Then
    ts.Tabs("general").Selected = True
    txtInactivityPeriod.SetFocus
    fc.RaiseError g_ERRINACTIVITYINSECONDS
  End If
  
  If lngInactivityInSeconds < g_MININACTIVITYPERIODINSECONDS Or lngInactivityInSeconds > g_MAXINACTIVITYPERIODINSECONDS Then
    ts.Tabs("general").Selected = True
    txtInactivityPeriod.SetFocus
    fc.RaiseError g_ERRINACTIVITYINSECONDS
  End If
  
  If dblMaxInactivityTimeframe < g_MINMAXACTIVITYTIMEFRAMEINSECONDS Or dblMaxInactivityTimeframe > g_MAXMAXACTIVITYTIMEFRAMEINSECONDS Then
    ts.Tabs("general").Selected = True
    txtMaxInactivity.SetFocus
    fc.RaiseError g_ERRMAXINACTIVITYTIMEFRAMEINHOURS
  End If
  
  If lngTimeBlockUnitInMinutes < g_MINTIMEBLOCKUNITINMINUTES Or lngTimeBlockUnitInMinutes > g_MAXTIMEBLOCKUNITINMINUTES Then
    ts.Tabs("general").Selected = True
    txtTimeBlockSize.SetFocus
    fc.RaiseError g_ERRTIMEBLOCKUNITINMINUTES
  End If
  
  pvtValidate = True
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
Private Function pvtSaveData() As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtSaveData"
  #End If
  On Error GoTo ErrTrap
 
  g_lngInactivityInSeconds = Val(txtInactivityPeriod.Text)
  g_lngShortDuration = Val(txtShortDuration.Text)
  g_lngMaxInactivityTimeframeInSeconds = Val(txtMaxInactivity.Text) * 60 * 60 'in seconds
  g_lngTimeBlockUnitInMinutes = Val(txtTimeBlockSize.Text)
  g_blnAutomaticRules = IIf(chkAutomaticRules.Value = vbChecked, True, False)
  g_blnHideTimeRunner = IIf(chkHideTimeRunner.Value = vbChecked, True, False)
  g_strSyncLocation = txtSyncLocation.Text
  If Len(Trim$(g_strSyncLocation)) > 0 Then g_strSyncLocation = FSPathFix(g_strSyncLocation)
  
  OptionSystemSave g_SETINACTIVITYINSECONDS, g_lngInactivityInSeconds & ""
  OptionSystemSave g_SETSHORTDURATION, g_lngShortDuration & ""
  OptionSystemSave g_SETMAXINACTIVITYTIMEFRAMEINSECONDS, g_lngMaxInactivityTimeframeInSeconds & ""
  OptionSystemSave g_SETTIMEBLOCKINMINUTES, g_lngTimeBlockUnitInMinutes & ""
  OptionSystemSave g_SETAUTOMATICRULES, IIf(g_blnAutomaticRules, g_TRUE, g_FALSE)
  OptionSystemSave g_SETHIDETIMERUNNER, IIf(g_blnHideTimeRunner, g_TRUE, g_FALSE)
  OptionSystemSave g_SETSYNCLOCATION, g_strSyncLocation
  
  pvtSetDirty False
  
  pvtSaveData = True
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Private Sub cmdActivityRules_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdActivityRules_Click"
  #End If
  On Error GoTo ErrTrap

  frmRulesEditor.ShowForm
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

Private Sub cmdExceptionList_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdExceptionList_Click"
  #End If
  On Error GoTo ErrTrap

  frmEditList.ShowForm "Exception List ", g_objExceptionList, "", Nothing, False
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub cmdIdleActivityList_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdIdleActivityList_Click"
  #End If
  On Error GoTo ErrTrap

  frmEditList.ShowForm "Activity Type List", g_objIdleActivityList, "", Nothing, True
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub cmdIgnoreList_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdIgnoreList_Click"
  #End If
  On Error GoTo ErrTrap

  frmEditList.ShowForm "Ignore List", g_objIgnoreList, "", Nothing, False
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

  If Not m_blnFormLoaded Then
    'do the formpopulate stuff here
    SetCaption Me, "Options"
    
    txtInactivityPeriod.Text = g_lngInactivityInSeconds & ""
    txtShortDuration.Text = g_lngShortDuration & ""
    txtMaxInactivity.Text = g_lngMaxInactivityTimeframeInSeconds / 60 / 60 'in hours
    txtTimeBlockSize.Text = g_lngTimeBlockUnitInMinutes & ""
    chkAutomaticRules.Value = IIf(g_blnAutomaticRules, vbChecked, vbUnchecked)
    chkHideTimeRunner.Value = IIf(g_blnHideTimeRunner, vbChecked, vbUnchecked)
    txtSyncLocation.Text = g_strSyncLocation
    
    pvtSetDirty False
    pvtControlsEnable
    m_blnFormLoaded = True
    m_blnResult = False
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

  cmdOk.Enabled = m_blnDirty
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
  
  lblIgnoreList.Caption = "The Ignore List controls whether or not certain Activities are displayed or not within " & g_strTasksTitle & "."
  lblActivityRules.Caption = "Activity Rules provide the facility to automate the assigning of Unassigned Activites into " & g_strTasksTitle & "."
  
  FormCentre frmMain, Me
  Exit Sub

ErrTrap:
  fc.DisplayError
End Sub


Public Function ShowForm() As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ShowForm"
  #End If
  On Error GoTo ErrTrap

  Show vbModal
  ShowForm = m_blnResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function


Private Sub ts_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ts_Click"
  #End If
  On Error GoTo ErrTrap

  Dim lngI As Long
  
  Const TABCOUNT = 3
  
  For lngI = 1 To TABCOUNT
    fra(lngI - 1).Visible = False
  Next
  
  fra(ts.SelectedItem.Index - 1).Visible = True
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub txtInactivityPeriod_Change()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".txtInactivityPeriod_Change"
  #End If
  On Error GoTo ErrTrap

  pvtSetDirty True
  pvtControlsEnable
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub txtInactivityPeriod_KeyPress(KeyAscii As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".txtInactivityPeriod_KeyPress"
  #End If
  On Error GoTo ErrTrap

  FormInputNumeric KeyAscii, True
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub txtMaxInactivity_Change()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".txtMaxInactivity_Change"
  #End If
  On Error GoTo ErrTrap

  pvtSetDirty True
  pvtControlsEnable
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub txtMaxInactivity_KeyPress(KeyAscii As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".txtMaxInactivity_KeyPress"
  #End If
  On Error GoTo ErrTrap

  FormInputNumeric KeyAscii, True
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub



Private Sub txtShortDuration_Change()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".txtShortDuration_Change"
  #End If
  On Error GoTo ErrTrap

  pvtSetDirty True
  pvtControlsEnable
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub txtShortDuration_KeyPress(KeyAscii As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".txtShortDuration_KeyPress"
  #End If
  On Error GoTo ErrTrap

  FormInputNumeric KeyAscii, True
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub cmdSyncLocationBrowse_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdSyncLocationBrowse_Click"
  #End If
  On Error GoTo ErrTrap

  txtSyncLocation.Text = FSPathFix(FSDirSelect(Me.hwnd, "Select Synchronisation Location"))
  pvtSetDirty True
  pvtControlsEnable
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub txtSyncLocation_Change()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".txtSyncLocation_Change"
  #End If
  On Error GoTo ErrTrap

  pvtSetDirty True
  pvtControlsEnable
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub
Private Sub txtTimeBlockSize_Change()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".txtTimeBlockSize_Change"
  #End If
  On Error GoTo ErrTrap

  pvtSetDirty True
  pvtControlsEnable
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub txtTimeBlockSize_KeyPress(KeyAscii As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".txtTimeBlockSize_KeyPress"
  #End If
  On Error GoTo ErrTrap

  FormInputNumeric KeyAscii, True
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


