VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmMain 
   ClientHeight    =   8175
   ClientLeft      =   225
   ClientTop       =   855
   ClientWidth     =   9495
   Icon            =   "frmMain.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8175
   ScaleWidth      =   9495
   StartUpPosition =   3  'Windows Default
   Begin MSComCtl2.DTPicker dtDate 
      Height          =   345
      Left            =   5040
      TabIndex        =   3
      Top             =   60
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   609
      _Version        =   393216
      Format          =   59637761
      CurrentDate     =   40441
   End
   Begin VB.Frame fraUnassigned 
      Caption         =   "Unassigned Activities"
      Height          =   1815
      Left            =   2160
      TabIndex        =   9
      Top             =   3600
      Width           =   3135
      Begin MSComctlLib.ListView lvUnassigned 
         DragIcon        =   "frmMain.frx":0CCA
         Height          =   825
         Left            =   240
         TabIndex        =   2
         Top             =   720
         Width           =   1890
         _ExtentX        =   3334
         _ExtentY        =   1455
         View            =   3
         LabelEdit       =   1
         MultiSelect     =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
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
      Begin MSComctlLib.TabStrip tsUnassigned 
         Height          =   375
         Left            =   120
         TabIndex        =   11
         Top             =   240
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
            NumTabs         =   2
            BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Long Duration"
               Key             =   "long"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Short Duration"
               Key             =   "short"
               ImageVarType    =   2
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame fraAssigned 
      Caption         =   "Assigned Activities"
      Height          =   3015
      Left            =   2160
      TabIndex        =   8
      Top             =   480
      Width           =   3015
      Begin MSComctlLib.ListView lvAssigned 
         DragIcon        =   "frmMain.frx":1994
         Height          =   1800
         Left            =   240
         TabIndex        =   1
         Top             =   1080
         Width           =   1890
         _ExtentX        =   3334
         _ExtentY        =   3175
         View            =   3
         LabelEdit       =   1
         MultiSelect     =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         OLEDragMode     =   1
         OLEDropMode     =   1
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483644
         BorderStyle     =   1
         Appearance      =   1
         OLEDragMode     =   1
         OLEDropMode     =   1
         NumItems        =   0
      End
      Begin MSComctlLib.TabStrip tsAssigned 
         Height          =   375
         Left            =   240
         TabIndex        =   10
         Top             =   600
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
            NumTabs         =   2
            BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Long Duration"
               Key             =   "long"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Short Duration"
               Key             =   "short"
               ImageVarType    =   2
            EndProperty
         EndProperty
      End
   End
   Begin MSComctlLib.ImageList imgIcons 
      Left            =   5760
      Top             =   1560
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   26
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":265E
            Key             =   "Back"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":2770
            Key             =   "Forward"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":2882
            Key             =   "Cut"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":2994
            Key             =   "Copy"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":2AA6
            Key             =   "Paste"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":2BB8
            Key             =   "Delete"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":2CCA
            Key             =   "Properties"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":2DDC
            Key             =   "View Large Icons"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":2EEE
            Key             =   "View Small Icons"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":3000
            Key             =   "View List"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":3112
            Key             =   "View Details"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":3224
            Key             =   "stop"
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":3576
            Key             =   "go"
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":38C8
            Key             =   "addproject"
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":3C1A
            Key             =   "addtask"
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":3F6C
            Key             =   "projects"
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":42BE
            Key             =   "projectselected"
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":4610
            Key             =   "projectunselected"
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":4962
            Key             =   "task"
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":4CB4
            Key             =   "addactivity"
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":5006
            Key             =   "inactivity"
         EndProperty
         BeginProperty ListImage22 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":53A0
            Key             =   "expandall"
         EndProperty
         BeginProperty ListImage23 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":56F2
            Key             =   "runrules"
         EndProperty
         BeginProperty ListImage24 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":5A44
            Key             =   "editrules"
         EndProperty
         BeginProperty ListImage25 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":5D96
            Key             =   "back"
         EndProperty
         BeginProperty ListImage26 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":60E8
            Key             =   "forward"
         EndProperty
      EndProperty
   End
   Begin VB.Timer tmr 
      Interval        =   1000
      Left            =   8640
      Top             =   1080
   End
   Begin VB.PictureBox picSplitter 
      BackColor       =   &H00808080&
      BorderStyle     =   0  'None
      FillColor       =   &H00808080&
      Height          =   4920
      Left            =   5400
      ScaleHeight     =   2142.379
      ScaleMode       =   0  'User
      ScaleWidth      =   780
      TabIndex        =   7
      Top             =   585
      Visible         =   0   'False
      Width           =   72
   End
   Begin MSComctlLib.TreeView tv 
      DragIcon        =   "frmMain.frx":643A
      Height          =   5040
      Left            =   0
      TabIndex        =   0
      Top             =   465
      Width           =   2010
      _ExtentX        =   3545
      _ExtentY        =   8890
      _Version        =   393217
      HideSelection   =   0   'False
      LabelEdit       =   1
      Style           =   5
      FullRowSelect   =   -1  'True
      ImageList       =   "imgIcons"
      Appearance      =   1
      OLEDropMode     =   1
   End
   Begin MSComctlLib.Toolbar tb 
      Align           =   1  'Align Top
      Height          =   420
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   9495
      _ExtentX        =   16748
      _ExtentY        =   741
      ButtonWidth     =   609
      ButtonHeight    =   582
      AllowCustomize  =   0   'False
      Wrappable       =   0   'False
      Appearance      =   1
      ImageList       =   "imgIcons"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   13
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "inactivity"
            Object.ToolTipText     =   "Start Inactivity"
            ImageKey        =   "inactivity"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "expandall"
            Object.ToolTipText     =   "Expand Tree"
            ImageKey        =   "expandall"
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "addproject"
            Object.ToolTipText     =   "New Personal Project"
            ImageKey        =   "addproject"
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "addtask"
            Object.ToolTipText     =   "New Personal Task"
            ImageKey        =   "addtask"
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "addactivity"
            Object.ToolTipText     =   "Add Activity"
            ImageKey        =   "addactivity"
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "runrules"
            Object.ToolTipText     =   "Run Rules"
            ImageKey        =   "runrules"
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "editrules"
            Object.ToolTipText     =   "Edit Rules"
            ImageKey        =   "editrules"
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   4
            Object.Width           =   3700
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "back"
            Object.ToolTipText     =   "Previous Period"
            ImageKey        =   "back"
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "forward"
            Object.ToolTipText     =   "Next Period"
            ImageKey        =   "forward"
         EndProperty
      EndProperty
      Begin VB.TextBox txtWeek 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         Height          =   345
         Left            =   7320
         Locked          =   -1  'True
         TabIndex        =   12
         TabStop         =   0   'False
         Text            =   "Week"
         Top             =   80
         Width           =   1635
      End
      Begin VB.TextBox txt 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         Height          =   345
         Left            =   3720
         Locked          =   -1  'True
         TabIndex        =   4
         TabStop         =   0   'False
         Text            =   "Selected Week:"
         Top             =   80
         Width           =   1150
      End
   End
   Begin MSComctlLib.StatusBar sbStatusBar 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   5
      Top             =   7905
      Width           =   9495
      _ExtentX        =   16748
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   1
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   16219
            MinWidth        =   5292
            Key             =   "parents"
         EndProperty
      EndProperty
   End
   Begin VB.Image imgActive 
      DragIcon        =   "frmMain.frx":7104
      Height          =   240
      Left            =   5760
      Picture         =   "frmMain.frx":748E
      Top             =   1000
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.Image imgInActive 
      DragIcon        =   "frmMain.frx":7818
      Height          =   240
      Left            =   5760
      Picture         =   "frmMain.frx":7BA2
      Top             =   3000
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.Image imgSplitter 
      Height          =   4905
      Left            =   1965
      MousePointer    =   9  'Size W E
      Top             =   585
      Width           =   150
   End
   Begin VB.Menu mnuFileMain 
      Caption         =   "&File"
      Begin VB.Menu mnuFile 
         Caption         =   "New Personal Project..."
         Index           =   0
      End
      Begin VB.Menu mnuFile 
         Caption         =   "New Personal Task..."
         Index           =   1
      End
      Begin VB.Menu mnuFile 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu mnuFile 
         Caption         =   "&Show Project..."
         Index           =   3
      End
      Begin VB.Menu mnuFile 
         Caption         =   "&Hide Project"
         Index           =   4
      End
      Begin VB.Menu mnuFile 
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu mnuFile 
         Caption         =   "&Export..."
         Index           =   6
      End
      Begin VB.Menu mnuFile 
         Caption         =   "-"
         Index           =   7
      End
      Begin VB.Menu mnuFile 
         Caption         =   "Synchronize Data"
         Index           =   8
      End
      Begin VB.Menu mnuFile 
         Caption         =   "-"
         Index           =   9
      End
      Begin VB.Menu mnuFile 
         Caption         =   "E&xit"
         Index           =   10
      End
   End
   Begin VB.Menu mnuEditMain 
      Caption         =   "&Edit"
      Begin VB.Menu mnuEdit 
         Caption         =   "Rename..."
         Index           =   0
      End
      Begin VB.Menu mnuEdit 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu mnuEdit 
         Caption         =   "Delete"
         Index           =   2
      End
   End
   Begin VB.Menu mnuReportMain 
      Caption         =   "&Report"
      Begin VB.Menu mnuReport 
         Caption         =   "Project Detailed Report"
         Index           =   0
      End
      Begin VB.Menu mnuReport 
         Caption         =   "Project Summary Report"
         Index           =   1
      End
   End
   Begin VB.Menu mnuViewMain 
      Caption         =   "&View"
      Begin VB.Menu mnuView 
         Caption         =   "&Hide"
         Index           =   0
      End
   End
   Begin VB.Menu mnuToolsMain 
      Caption         =   "&Tools"
      Begin VB.Menu mnuTools 
         Caption         =   "&Options..."
         Index           =   0
      End
      Begin VB.Menu mnuTools 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu mnuTools 
         Caption         =   "Edit Exception List..."
         Index           =   2
      End
      Begin VB.Menu mnuTools 
         Caption         =   "Edit Ignore List..."
         Index           =   3
      End
      Begin VB.Menu mnuTools 
         Caption         =   "Edit Activity Type List..."
         Index           =   4
      End
      Begin VB.Menu mnuTools 
         Caption         =   "Edit Activity Categories..."
         Index           =   5
      End
      Begin VB.Menu mnuTools 
         Caption         =   "-"
         Index           =   6
      End
      Begin VB.Menu mnuTools 
         Caption         =   "Run Activity Rules"
         Index           =   7
      End
      Begin VB.Menu mnuTools 
         Caption         =   "Edit Activity Rules..."
         Index           =   8
      End
   End
   Begin VB.Menu mnuHelpMain 
      Caption         =   "&Help"
      Begin VB.Menu mnuHelp 
         Caption         =   "Contents..."
         Index           =   0
      End
      Begin VB.Menu mnuHelp 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu mnuHelp 
         Caption         =   "&About "
         Index           =   2
      End
   End
   Begin VB.Menu mnuPopup 
      Caption         =   "popup"
      Visible         =   0   'False
      Begin VB.Menu mnuPNewProject 
         Caption         =   "New Personal Project..."
      End
      Begin VB.Menu mnuPNewTask 
         Caption         =   "New Personal Task..."
      End
      Begin VB.Menu mnuPSep1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuPRename 
         Caption         =   "Rename"
      End
      Begin VB.Menu mnuPSep2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuPProjectDetailedReport 
         Caption         =   "Project Detailed Report"
      End
      Begin VB.Menu mnuPProjectSummaryReport 
         Caption         =   "Project Summary Report"
      End
      Begin VB.Menu mnuPSep3 
         Caption         =   "-"
      End
      Begin VB.Menu mnuPdelete 
         Caption         =   "Delete"
      End
   End
   Begin VB.Menu mnuDeveloper 
      Caption         =   "Developer"
      Begin VB.Menu mnuDevDeleteAllActivities 
         Caption         =   "Delete All Activities"
      End
      Begin VB.Menu mnuDevShowParentHistory 
         Caption         =   "Show Parent History"
      End
   End
   Begin VB.Menu mnuPAssigned 
      Caption         =   "popupAssigned"
      Visible         =   0   'False
      Begin VB.Menu mnuPAssignedRefresh 
         Caption         =   "Refresh"
      End
      Begin VB.Menu mnuPAssignedSep1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuPAssignedSelectAll 
         Caption         =   "Select All"
      End
      Begin VB.Menu mnuPAssignedCut 
         Caption         =   "Cut"
      End
      Begin VB.Menu mnuPAssignedPaste 
         Caption         =   "Paste"
      End
      Begin VB.Menu mnuPAssignedSep2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuPAssignedEditNote 
         Caption         =   "Edit Note..."
      End
      Begin VB.Menu mnuPAssignedSep3 
         Caption         =   "-"
      End
      Begin VB.Menu mnuPAssignedAddActivity 
         Caption         =   "Add Activity..."
      End
      Begin VB.Menu mnuPAssignedSplitActivity 
         Caption         =   "Split Activity..."
      End
      Begin VB.Menu mnuPAssignedSep4 
         Caption         =   "-"
      End
      Begin VB.Menu mnuPAssignedAddException 
         Caption         =   "Add to Exception List"
      End
      Begin VB.Menu mnuPAssignedAddIgnore 
         Caption         =   "Add to Ignore List"
      End
      Begin VB.Menu mnuPAssignedCreateRule 
         Caption         =   "Create Rule..."
      End
   End
   Begin VB.Menu mnuPUnassigned 
      Caption         =   "popupUnassigned"
      Visible         =   0   'False
      Begin VB.Menu mnuPUnassignedRefresh 
         Caption         =   "Refresh"
      End
      Begin VB.Menu mnuPUnassignedRefreshSep1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuPUnassignedSelectAll 
         Caption         =   "Select All"
      End
      Begin VB.Menu mnuPUnassignedCut 
         Caption         =   "Cut"
      End
      Begin VB.Menu mnuPUnassignedPaste 
         Caption         =   "Paste"
      End
      Begin VB.Menu mnuPUnassignedRefreshSep2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuPUnassignedEditNote 
         Caption         =   "Edit Note..."
      End
      Begin VB.Menu mnuPUnassignedRefreshSep3 
         Caption         =   "-"
      End
      Begin VB.Menu mnuPUnssignedAddActivity 
         Caption         =   "Add Activity..."
      End
      Begin VB.Menu mnuPUnassignedSplitActivity 
         Caption         =   "Split Activity..."
      End
      Begin VB.Menu mnuPUnassignedRefreshSep4 
         Caption         =   "-"
      End
      Begin VB.Menu mnuPUnassignedAddException 
         Caption         =   "Add to Exception List"
      End
      Begin VB.Menu mnuPUnassignedAddIgnore 
         Caption         =   "Add to Ignore List"
      End
      Begin VB.Menu mnuPUnassignedCreateRule 
         Caption         =   "Create Rule..."
      End
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const m_NAME = "frmMain"

Private m_blnFormLoaded As Boolean
Private m_blnAppTerminating As Boolean

Private WithEvents m_frmSysTray As frmSysTray
Attribute m_frmSysTray.VB_VarHelpID = -1
Private m_blnShowActivityDialog As Boolean
Private m_lngWarningBubbleCountdown As Long

Private m_blnBusy As Boolean 'general busy flag for functionality we don't want re-entrant
Private m_blnLVBusy As Boolean 'listview busy flag
Private m_lngUnloadMode As Long 'is windows shutting down TR?

Private m_blnTimerInactivityEnabled As Boolean 'is the inactivity test enabled
Private m_blnTimerWindowTrackingEnabled As Boolean 'is window tracking enabled
Private m_blnTimerWindowTrackingBusy As Boolean 'are we busy tracking windows

Private m_blnSplitterMoving As Boolean
Private m_dblLastAutoSaveDateTime As Double

Private m_blnSelectedProjectRoot As Boolean
Private m_strSelectedProjectID As String
Private m_strSelectedTaskID As String
Private m_strSelectedActivityID As String
Private m_blnPersonalProject As Boolean 'did we click on the personalprojectroot?

Private m_strSelectedUnassignedActivityID As String

Private m_strDragItemIDs As String 'for drag/drop
Private m_objActivityHistory As CCollection

Private m_lngFormTop As Long 'form top position (for when minimised)

Private Const m_SPLITTERMINSIZE = 3000
Private Const m_SPLITTERMAXSIZE = 6100

'menu indexes
Private Const m_FILEMENU_PROJECTNEW = 0
Private Const m_FILEMENU_TASKNEW = 1
Private Const m_FILEMENU_SEP1 = 2
Private Const m_FILEMENU_PROJECTSHOW = 3
Private Const m_FILEMENU_PROJECTHIDE = 4
Private Const m_FILEMENU_SEP2 = 5
Private Const m_FILEMENU_EXPORT = 6
Private Const m_FILEMENU_SEP3 = 7
Private Const m_FILEMENU_SYNCDATA = 8
Private Const m_FILEMENU_SEP4 = 9
Private Const m_FILEMENU_EXIT = 10


Private Const m_EDITMENU_RENAME = 0
Private Const m_EDITMENU_DELETE = 2

Private Const m_REPORTMENU_PROJECTDETAILED = 0
Private Const m_REPORTMENU_PROJECTSUMMARY = 1

Private Const m_VIEWMENU_HIDE = 0

Private Const m_TOOLSMENU_OPTIONS = 0
Private Const m_TOOLSMENU_EXCEPTIONLIST = 2
Private Const m_TOOLSMENU_IGNORELIST = 3
Private Const m_TOOLSMENU_IDLEACTIVITYLIST = 4
Private Const m_TOOLSMENU_ACTIVITYCATEGORYLIST = 5
Private Const m_TOOLSMENU_RUNACTIVITYRULES = 7
Private Const m_TOOLSMENU_EDITACTIVITYRULES = 8

Private Const m_HELPMENU_CONTENTS = 0
Private Const m_HELPMENU_ABOUT = 2

'toolbar keys
'Private Const m_TOOLBAR_GO = "go"
'Private Const m_TOOLBAR_GOSEPARATOR = "goseparator"
'Private Const m_TOOLBAR_STOP = "stop"
Private Const m_TOOLBAR_INACTIVITY = "inactivity"
Private Const m_TOOLBAR_EXPANDTREE = "expandall"
Private Const m_TOOLBAR_NEWPROJECT = "addproject"
Private Const m_TOOLBAR_NEWTASK = "addtask"
Private Const m_TOOLBAR_NEWACTIVITY = "addactivity"
Private Const m_TOOLBAR_RUNRULES = "runrules"
Private Const m_TOOLBAR_EDITRULES = "editrules"
Private Const m_TOOLBAR_BACK = "back"
Private Const m_TOOLBAR_FORWARD = "forward"

Private Const m_LVASSIGNEDNAME = "lvAssigned"
Private Const m_LVUNASSIGNEDNAME = "lvUnassigned"
Private Const m_TREEVIEWNAME = "tv"

Private m_blnActivity As Boolean
Private m_dblInactivitySeconds As Double
Private m_dblReInactivitySeconds As Double
Private m_lngOldMouseX As Long
Private m_lngOldMouseY As Long

Private m_lngRandomAltTabCount As Long

Private Declare Function LockWindowUpdate Lib "user32" (ByVal hwndLock As Long) As Long
Public Function DragDropTest(strDragItemIDs_a As String, strDragType_a As String) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DragDropTest"
  #End If
  On Error GoTo ErrTrap
  
  Dim strDragItemIDs As String
  Dim strDragType As String
  
  strDragItemIDs = strDragItemIDs_a
  strDragType = StrTok(strDragItemIDs)
  
  DragDropTest = strDragType = strDragType_a And Len(strDragItemIDs) > 0
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Private Sub pvtCreateRule(strActivityID_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtCreateRule"
  #End If
  On Error GoTo ErrTrap
  
  Dim objActivity As CActivity
  
  Set objActivity = g_objActivityList.Item(strActivityID_a)
  If Not objActivity Is Nothing Then
    TIMER__Disable False, True
    frmRulesEditor.ShowFormAdd objActivity.Name
    TIMER__Enable False, False
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub pvtCurrentPeriodSet()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtCurrentPeriodSet"
  #End If
  On Error GoTo ErrTrap

  Dim lngDate As Long
  Dim strNewActivityWeek As String

  lngDate = DateSystem()
  dtDate.Value = DateReportOut(lngDate, "dd/MM/yyyy")
  strNewActivityWeek = PeriodIDGet(lngDate)
  txtWeek.Text = "Period " & PeriodIDGet(lngDate)

  'change the current activity week
  TIMER__Disable False, False
  ChangeActivityWeek strNewActivityWeek
  TIMER__Enable False, False
  
  pvtRefreshAssignedActivities
  pvtRefreshUnassignedActivities
  pvtRefreshTreeCounts
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub pvtEditRules()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtEditRules"
  #End If
  On Error GoTo ErrTrap
  
  TIMER__Disable False, True
  frmRulesEditor.ShowForm
  TIMER__Enable False, False
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Function pvtParentHistorySearch(strActivityID_a As String) As Long
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtParentHistorySearch"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnFound As Boolean
  Dim lngI As Long
  Dim lngResult As Long
  Dim objParent As CString
  
  lngResult = 0
  lngI = g_objParentHistory.Count
  blnFound = False
  While lngI >= 1 And Not blnFound
    Set objParent = g_objParentHistory.Item(lngI)
    If objParent.Value = strActivityID_a Then
      blnFound = True
      lngResult = lngI
    End If
    lngI = lngI - 1
  Wend
  
  pvtParentHistorySearch = lngResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Private Sub pvtRunRules()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtRunRules"
  #End If
  On Error GoTo ErrTrap
  
  TIMER__Disable False, True
  If ProcessRules(False) Then
    pvtRefreshAssignedActivities
    pvtRefreshUnassignedActivities
    pvtRefreshTreeCounts
  End If
  TIMER__Enable False, False
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub pvtExpandTree()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtExpandTree"
  #End If
  On Error GoTo ErrTrap
  
  Dim objNode As Node
  
  For Each objNode In tv.Nodes
    objNode.Expanded = True
  Next
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Function pvtGetSelectedListItems(ctlList_a As ListView) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtGetSelectedListItems"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long
  Dim strResult As String
  
  If Not ctlList_a.SelectedItem Is Nothing Then
    For lngI = 1 To ctlList_a.ListItems.Count
      If ctlList_a.ListItems(lngI).Selected Then
        strResult = TokStr(strResult, ctlList_a.ListItems(lngI).Key)
      End If
    Next
  Else
    strResult = ""
  End If
  
  pvtGetSelectedListItems = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Private Sub pvtProjectDetailedReport(blnFromPopup_a As Boolean)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtProjectDetailedReport"
  #End If
  On Error GoTo ErrTrap
  
  Dim strFilename As String
  Dim strProjectID As String
  
  If blnFromPopup_a Then
    strProjectID = m_strSelectedProjectID
    If Len(strProjectID) = 0 Then fc.RaiseError g_ERRNOPROJECTSELECTED
  End If
  
  strFilename = App.Path & "\reports\report" & g_FILEEXTXML
  ExportActivities strFilename, strProjectID, g_REPPROJECTDETAILEDREPORT, g_REPPROJECTDETAILEDREPORTTITLE
  
  FSExecute g_strReportTool, strFilename, True
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub pvtShowHelp()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtShowHelp"
  #End If
  On Error GoTo ErrTrap
  
  Dim strFilename As String
  
  strFilename = App.Path & "\help\index" & g_FILEEXTHTML
  FSExecute g_strReportTool, strFilename, True
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub pvtProjectSummaryReport(blnFromPopup_a As Boolean)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtProjectSummaryReport"
  #End If
  On Error GoTo ErrTrap
  
  Dim strFilename As String
  Dim strProjectID As String
  
  If blnFromPopup_a Then
    strProjectID = m_strSelectedProjectID
    If Len(strProjectID) = 0 Then fc.RaiseError g_ERRNOPROJECTSELECTED
  End If
  
  strFilename = App.Path & "\reports\report" & g_FILEEXTXML
  ExportActivities strFilename, strProjectID, g_REPPROJECTSUMMARYREPORT, g_REPPROJECTSUMMARYREPORTTITLE
  
  FSExecute g_strReportTool, strFilename, True
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub pvtDeleteProjectTask()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtDeleteProjectTask"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long
  Dim objProject As CProject
  Dim objTask As CTask
  Dim objActivity As New CActivity
  Dim strNodeKey As String
  Dim strProjectID As String
  Dim strTaskID As String
  Dim strTaskList As String
  
  If Not tv.SelectedItem Is Nothing Then
    strNodeKey = tv.SelectedItem.Key
    
    If Left$(strNodeKey, 3) = g_PRJPREFIX Then
      fc.DisplayError g_ERRNOTIMPLEMENTED
      Set objProject = g_objProjectList.Item(strNodeKey)
      
      If ShowMessage("Delete Personal " & g_strProjectTitle, "Are you sure you wish to delete the Personal " & g_strProjectTitle & " '" & objProject.ProjectName & "'?", vbYesNo + vbExclamation) = vbYes Then
        strProjectID = objProject.ProjectID
        
        'delete the project
        g_objProjectList.Remove strProjectID
        
        'create a list of tasks to delete
        strTaskList = ""
        For lngI = 1 To g_objTaskList.Count
          Set objTask = g_objTaskList.Item(lngI)
          If objTask.ProjectID = strProjectID Then
            strTaskList = TokStr(strTaskList, objTask.TaskID)
          End If
        Next
        
        'delete all tasks within the project
        While Len(strTaskList) > 0
          strTaskID = StrTok(strTaskList)
          g_objTaskList.Remove strTaskID
        Wend
        
        'move all activities for the task to unassigned
        For lngI = 1 To g_objActivityList.Count
          Set objActivity = g_objActivityList.Item(lngI)
          If objActivity.ProjectID = strProjectID Then
            objActivity.TaskID = ""
            objActivity.ProjectID = ""
          End If
        Next
        
        pvtRefreshProjectsTasks False
        pvtRefreshUnassignedActivities
        pvtRefreshTreeCounts
      End If
    
    ElseIf Left$(strNodeKey, 3) = g_TSKPREFIX Then
      Set objTask = g_objTaskList.Item(strNodeKey)
      Set objProject = g_objProjectList.Item(objTask.ProjectID)
      
      If ShowMessage("Delete " & g_strTaskTitle, "Are you sure you wish to delete the Personal " & g_strTaskTitle & " '" & objTask.TaskName & "' within Personal " & g_strProjectTitle & " '" & objProject.ProjectName & "'?", vbYesNo + vbExclamation) = vbYes Then
        strTaskID = objTask.TaskID
        
        'delete the task
        g_objTaskList.Remove strTaskID
        
        'move all activities for the task to unassigned
        For lngI = 1 To g_objActivityList.Count
          Set objActivity = g_objActivityList.Item(lngI)
          If objActivity.TaskID = strTaskID Then
            objActivity.TaskID = ""
            objActivity.ProjectID = ""
          End If
        Next
        
        pvtRefreshProjectsTasks False
        pvtRefreshUnassignedActivities
        pvtRefreshTreeCounts
      End If
    End If
    
    pvtExpandTree
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub FORM__Load()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".FORM__Load"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngActivityWidth As Long
  
  'start of systray
  Set m_frmSysTray = New frmSysTray
  Load m_frmSysTray
  m_blnShowActivityDialog = False
  m_lngWarningBubbleCountdown = 0
  
  m_frmSysTray.MenuItemAdd "&Open " & g_APPNAME, "open", True
  m_frmSysTray.MenuItemAdd "-", "", False
  m_frmSysTray.MenuItemAdd "&About...", "about", False
  'm_frmSysTray.MenuItemAdd "-", "", False
  'm_frmSysTray.MenuItemAdd "&Close", "close", False
  
  m_frmSysTray.ToolTip = g_APPNAME
  'g_objSysTray.SetIcon frmMain, frmMain.imgActive, g_SYSTRAYMSG 'this causes the form to load due to the form reference
  m_frmSysTray.IconHandle = frmMain.imgActive
  'end of systray
  
  m_lngUnloadMode = 0
  m_blnFormLoaded = False
  m_blnActivity = True
  m_dblInactivitySeconds = 0
  m_dblReInactivitySeconds = g_REINACTIVYTDELAY 'start so the first load doesn't count
  m_lngRandomAltTabCount = 0
  m_dblLastAutoSaveDateTime = DateTimeSystem()
  Set m_objActivityHistory = New CCollection
  txt.BackColor = fraAssigned.BackColor

  m_blnBusy = False
  m_blnLVBusy = False
  m_blnTimerWindowTrackingBusy = False
  m_blnSplitterMoving = False
  
  mnuFile(m_FILEMENU_SYNCDATA).Enabled = Len(g_strSyncLocation) > 0
  mnuFile(m_FILEMENU_SEP4).Visible = Not g_blnHideExitButton
  mnuFile(m_FILEMENU_EXIT).Visible = Not g_blnHideExitButton
  
  mnuDeveloper.Visible = VBTest()
  
  Set tv.DragIcon = Nothing
  
  If g_APPDEMO Then
    SetCaption Me, "Expires in " & g_lngExpiryDays & " days."
  Else
    g_lngExpiryDays = GetExpirationDaysProduction()
    If g_lngExpiryDays <= g_APPEXPIRYWARNINGDAYS Then
      SetCaption Me, "Expires in " & g_lngExpiryDays & " days."
    Else
      SetCaption Me, ""
    End If
  End If
  
  Width = Screen.Width * 0.75
  Height = Screen.Height * 0.75
  
  'tb.Buttons(m_TOOLBAR_STOP).Visible = g_blnEnableStartStop
  'tb.Buttons(m_TOOLBAR_GO).Visible = g_blnEnableStartStop
  'tb.Buttons(m_TOOLBAR_GOSEPARATOR).Visible = g_blnEnableStartStop
  tb.Buttons(m_TOOLBAR_NEWPROJECT).ToolTipText = "New Personal " & g_strProjectTitle
  tb.Buttons(m_TOOLBAR_NEWTASK).ToolTipText = "New Personal " & g_strTaskTitle

  mnuFile(m_FILEMENU_PROJECTNEW).Caption = "New Personal " & g_strProjectTitle & "..."
  mnuFile(m_FILEMENU_TASKNEW).Caption = "New Personal " & g_strTaskTitle & "..."
  mnuFile(m_FILEMENU_PROJECTSHOW).Caption = "&Show " & g_strProjectTitle & "..."
  mnuFile(m_FILEMENU_PROJECTHIDE).Caption = "&Hide " & g_strProjectTitle
  
  mnuPNewProject.Caption = "New Personal " & g_strProjectTitle & "..."
  mnuPNewTask.Caption = "New Personal " & g_strTaskTitle & "..."
  
  If g_lngSplitterSize < m_SPLITTERMINSIZE Then
    g_lngSplitterSize = m_SPLITTERMINSIZE
  End If
  If g_lngSplitterSize > m_SPLITTERMAXSIZE Then
    g_lngSplitterSize = m_SPLITTERMAXSIZE
  End If
  
  imgSplitter.Left = g_lngSplitterSize
  FORM__Resize imgSplitter.Left
  FormCentre Nothing, Me
  
  lngActivityWidth = lvAssigned.Width - (1000 + 2000 + 2000 + 1400 + 4000) - 90 - 250 '250 to cater for vertical scrollbar (to make horizontal scrollbar not appear)
  If lngActivityWidth < 4000 Then
    lngActivityWidth = lvAssigned.Width - (1000 + 2000 + 2000 + 1400) - 90 - 250 '250 to cater for vertical scrollbar (to make horizontal scrollbar not appear)
    If lngActivityWidth < 4000 Then
      lngActivityWidth = 4000
    End If
  End If
  
  lvAssigned.ColumnHeaders.Add , , "ID", 1000 'dummy column to stop the stupid grid selection rectangle from appearing
  lvAssigned.ColumnHeaders.Add , , "Activity", lngActivityWidth
  'lv.ColumnHeaders.Add , , "Activity ID", 1400
  lvAssigned.ColumnHeaders.Add , , "First Date/Time", 2000
  lvAssigned.ColumnHeaders.Add , , "Last Date/Time", 2000
  lvAssigned.ColumnHeaders.Add , , "Total Duration", 1400
  lvAssigned.ColumnHeaders.Add , , "Notes", 4000
  lvAssigned.ColumnHeaders.Add , , "Sort First Date/Time", 5 'dummy field for sorting
  lvAssigned.ColumnHeaders.Add , , "Sort Last Date/Time", 5 'dummy field for sorting
  lvAssigned.Sorted = True

  lvUnassigned.ColumnHeaders.Add , , "ID", 1000 'dummy column to stop the stupid grid selection rectangle from appearing
  lvUnassigned.ColumnHeaders.Add , , "Activity", lngActivityWidth
  'lv2.ColumnHeaders.Add , , "Activity ID", 1400
  lvUnassigned.ColumnHeaders.Add , , "First Date/Time", 2000
  lvUnassigned.ColumnHeaders.Add , , "Last Date/Time", 2000
  lvUnassigned.ColumnHeaders.Add , , "Total Duration", 1400
  lvUnassigned.ColumnHeaders.Add , , "Notes", 4000
  lvUnassigned.ColumnHeaders.Add , , "Sort First Date/Time", 5 'dummy field for sorting
  lvUnassigned.ColumnHeaders.Add , , "Sort Last Date/Time", 5 'dummy field for sorting
  lvUnassigned.Sorted = True
  
  tv.Style = tvwTreelinesPlusMinusPictureText
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub FORM__Resize(sinSplitterX_a As Single)
  Const VERTICALSPLITRATIO = 0.5
  
  On Error Resume Next
  If WindowState = vbMinimized Then
    FormHide
  Else
    tb.Enabled = True 'must be here so the toolbar becomes active again after resizing
    If sinSplitterX_a < 1500 Then sinSplitterX_a = 1500
    If sinSplitterX_a > (Width - 1500) Then sinSplitterX_a = Width - 1500
  
    tv.Width = sinSplitterX_a
    imgSplitter.Left = sinSplitterX_a
    
    fraAssigned.Left = sinSplitterX_a + 60
    fraAssigned.Width = Width - (tv.Width + 180)
    
    'lv.Left = sinSplitterX_a + 40
    'lv.Width = Width - (tv.Width + 140)
  
    tv.Top = tb.Height
    fraAssigned.Top = tv.Top
    'lv.Top = tv.Top
  
    tv.Height = ScaleHeight - sbStatusBar.Height - tb.Height
    fraAssigned.Height = tv.Height * VERTICALSPLITRATIO
    'lv.Height = tv.Height * 0.66
  
    fraUnassigned.Top = fraAssigned.Top + fraAssigned.Height
    fraUnassigned.Left = fraAssigned.Left
    fraUnassigned.Width = fraAssigned.Width
    fraUnassigned.Height = tv.Height - fraAssigned.Height
    'lv2.Top = lv.Top + lv.Height
    'lv2.Left = lv.Left
    'lv2.Width = lv.Width
    'lv2.Height = tv.Height - lv.Height
    
    tsAssigned.Top = 300
    tsAssigned.Left = 100
    tsAssigned.Width = fraAssigned.Width - 250
    
    lvAssigned.Top = tsAssigned.Top + tsAssigned.Height
    lvAssigned.Left = 100
    lvAssigned.Width = fraAssigned.Width - 200
    lvAssigned.Height = fraAssigned.Height - tsAssigned.Height - 400
    
    tsUnassigned.Top = 300
    tsUnassigned.Left = 100
    tsUnassigned.Width = fraAssigned.Width - 250
    
    lvUnassigned.Top = tsUnassigned.Top + tsUnassigned.Height
    lvUnassigned.Left = 100
    lvUnassigned.Width = fraUnassigned.Width - 200
    lvUnassigned.Height = fraUnassigned.Height - tsUnassigned.Height - 400
  
    imgSplitter.Top = tv.Top
    imgSplitter.Height = tv.Height
  End If
End Sub

Private Sub pvtExportProjects()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtExportProjects"
  #End If
  On Error GoTo ErrTrap

  Dim strFilename As String
  
  strFilename = FSSaveSelect("", "XML (*.xml)|*.xml")
  If Len(strFilename) > 0 Then
    ExportActivities strFilename, "", "", ""
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Public Sub FormHide()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".FormHide"
  #End If
  On Error GoTo ErrTrap

  WindowState = vbNormal 'note: must be normal to hide the form (maximised gives a runtime error)
  tb.Enabled = False 'note: must disable the toolbar because the systray won't work if it's enabled, this must come after the vbnormal windowstate
  If Top < Screen.Height Then
    m_lngFormTop = Top 'preserve top position
  End If
  Top = Screen.Height  'move form off visible screen
  Hide
  Exit Sub
  
ErrTrap:
  fc.LogError
  tb.Enabled = True
  fc.RaiseError
End Sub

Private Sub pvtNewProject()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtNewProject"
  #End If
  On Error GoTo ErrTrap

  Dim objProject As New CProject
  Dim strProjectName As String
  
  strProjectName = InputBox("Enter a Personal " & g_strProjectTitle & " Name", g_APPNAME)
  If Len(strProjectName) > 0 Then
    If Len(ProjectGetIDByName(strProjectName)) > 0 Then
      fc.RaiseError g_ERRPROJECTNAMEEXISTS
    Else
      strProjectName = Replace(strProjectName, "[", "(")
      strProjectName = Replace(strProjectName, "]", ")")
    
      objProject.ProjectName = strProjectName
      g_objProjectList.Add objProject, objProject.ProjectID
      
      pvtRefreshProjectsTasks True
      pvtRefreshTreeCounts
    End If
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
Private Sub pvtRenameProjectTask()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtRenameProjectTask"
  #End If
  On Error GoTo ErrTrap
  
  Dim objProject As CProject
  Dim objTask As CTask
  Dim strNodeKey As String
  Dim strNewName As String
  
  If Not tv.SelectedItem Is Nothing Then
    strNodeKey = tv.SelectedItem.Key
    
    If Left$(strNodeKey, 3) = g_PRJPREFIX Then
      Set objProject = g_objProjectList.Item(strNodeKey)
      
      strNewName = InputBox("Enter a new Personal " & g_strProjectTitle & " Name", g_APPNAME, objProject.ProjectName)
      If Len(strNewName) > 0 Then
        If Len(ProjectGetIDByName(strNewName)) > 0 Then
          fc.RaiseError g_ERRPROJECTNAMEEXISTS
        Else
          objProject.ProjectName = strNewName
          pvtRefreshProjectsTasks False
          pvtRefreshTreeCounts
          tv.Nodes(objProject.ProjectID).EnsureVisible
        End If
      End If
    
    ElseIf Left$(strNodeKey, 3) = g_TSKPREFIX Then
      Set objTask = g_objTaskList.Item(strNodeKey)
      
      strNewName = InputBox("Enter a new Personal " & g_strTaskTitle & " Name", g_APPNAME, objTask.TaskName)
      If Len(strNewName) > 0 Then
        If Len(TaskGetIDByName(objTask.ProjectID, strNewName)) > 0 Then
          fc.RaiseError g_ERRTASKNAMEEXISTS
        Else
          objTask.TaskName = strNewName
          pvtRefreshProjectsTasks False
          pvtRefreshTreeCounts
          tv.Nodes(objTask.TaskID).EnsureVisible
        End If
      End If
    End If
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub pvtNewTask()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtNewTask"
  #End If
  On Error GoTo ErrTrap

  Dim objTask As New CTask
  Dim strTaskName As String
  
  If Len(m_strSelectedProjectID) > 0 Then
    strTaskName = InputBox("Enter a Personal " & g_strTaskTitle & " Name", g_APPNAME)
    If Len(strTaskName) > 0 Then
      If Len(TaskGetIDByName(m_strSelectedProjectID, strTaskName)) > 0 Then
        fc.RaiseError g_ERRTASKNAMEEXISTS
      Else
        strTaskName = Replace(strTaskName, "[", "(")
        strTaskName = Replace(strTaskName, "]", ")")
        
        objTask.TaskName = strTaskName
        objTask.ProjectID = m_strSelectedProjectID
        g_objTaskList.Add objTask, objTask.TaskID
      End If
      
      pvtRefreshProjectsTasks True
      pvtRefreshTreeCounts
    End If
  Else
    fc.RaiseError g_ERRNOPROJECTSELECTED
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub pvtProjectHide()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtProjectHide"
  #End If
  On Error GoTo ErrTrap

  If Len(m_strSelectedProjectID) > 0 Then
    ProjectHide m_strSelectedProjectID
    
    pvtRefreshAssignedActivities
    'pvtRefreshUnassignedActivities
    pvtRefreshProjectsTasks True
    pvtRefreshTreeCounts
  Else
    fc.RaiseError g_ERRNOPROJECTSELECTED
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
  Resume
End Sub
Private Sub pvtProjectShow()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtProjectShow"
  #End If
  On Error GoTo ErrTrap
  
  TIMER__Disable False, True
  If ProjectShow(Me) Then
    TIMER__Enable False, False
    pvtRefreshAssignedActivities
    pvtRefreshProjectsTasks True
    pvtRefreshTreeCounts
  Else
    TIMER__Enable False, False
  End If
  Exit Sub
  
ErrTrap:
  fc.LogError
  TIMER__Enable False, False
  fc.RaiseError
End Sub

Private Sub pvtNewActivity(blnSelected_a As Boolean, strProjectID_a As String, strTaskID_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtNewActivity"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnContinue As Boolean
  Dim blnOK As Boolean
  Dim lngSelectedDate As Long
  
  blnContinue = False
  If blnSelected_a Then
    If Len(strProjectID_a) > 0 Then
      If Len(strTaskID_a) > 0 Then
        blnContinue = True
      Else
        fc.RaiseError g_ERRNOTASKSELECTED
      End If
    Else
      fc.RaiseError g_ERRNOPROJECTSELECTED
    End If
  Else
    blnContinue = True
  End If
  
  If blnContinue Then
    TIMER__Disable False, True
    lngSelectedDate = DateInput(dtDate.Value)
    blnOK = frmActivityEditor.ShowFormAdd(Me, strProjectID_a, strTaskID_a, lngSelectedDate)
    TIMER__Enable False, False
    
    If blnOK Then
      If blnSelected_a Then
        pvtRefreshAssignedActivities
        pvtRefreshTreeCounts
      Else
        pvtRefreshUnassignedActivities
      End If
    End If
  End If
  Exit Sub
  
ErrTrap:
  fc.LogError
  TIMER__Enable False, False
  fc.RaiseError
End Sub

Private Sub pvtSplitActivity(strSelectedProjectID_a As String, strSelectedTaskID_a As String, strSelectedActivityID_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtSplitActivity"
  #End If
  On Error GoTo ErrTrap

  Dim blnContinue As Boolean
  Dim blnOK As Boolean
  
  blnContinue = False
  If Len(strSelectedActivityID_a) > 0 Then
    blnContinue = True
  Else
    fc.RaiseError g_ERRNOACTIVITYSELECTED
  End If
  
  If blnContinue Then
    TIMER__Disable False, True
    blnOK = frmActivityEditor.ShowFormSplit(Me, strSelectedProjectID_a, strSelectedTaskID_a, strSelectedActivityID_a)
    TIMER__Enable False, False
    
    If blnOK Then
      pvtRefreshAssignedActivities
      pvtRefreshUnassignedActivities
      pvtRefreshTreeCounts
    End If
  End If
  Exit Sub
  
ErrTrap:
  fc.LogError
  TIMER__Enable False, False
  fc.RaiseError
End Sub

Private Sub pvtSyncData()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtSyncData"
  #End If
  On Error GoTo ErrTrap
  
  SyncData
  pvtRefreshProjectsTasks True
  pvtRefreshAssignedActivities
  pvtRefreshUnassignedActivities
  pvtRefreshTreeCounts
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub TIMER__AutoSave()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TIMER__AutoSave"
  #End If
  On Error GoTo ErrTrap

  Dim dblAutoSaveDateTime As Double
  Dim lngDiff As Long
  
  dblAutoSaveDateTime = DateTimeSystem()
  lngDiff = CDateTimeDiff(m_dblLastAutoSaveDateTime, dblAutoSaveDateTime, "n")
  If lngDiff > g_lngAutoSavePeriodInMinutes Then
    SaveAllData True, False, False
    m_dblLastAutoSaveDateTime = dblAutoSaveDateTime
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Function TIMER__Enable(blnReturnFromInactivity_a As Boolean, blnDisableCancel_a As Boolean) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TIMER__Enable"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnOK As Boolean
  Dim dblDiff As Double
  Dim dblInactivityEnd As Double
  Dim objInactivities As New CCollection
  Dim strMessage As String
  
  dblInactivityEnd = DateTimeSystem()
  blnOK = True
  If blnReturnFromInactivity_a Then
    If g_strCurrentActivityWeek <> g_strSelectedActivityWeek Then
      'go back to current period before enabling the timer again
      pvtCurrentPeriodSet
    End If
    
    dblDiff = CDateTimeDiff(g_dblInactivityStart, dblInactivityEnd, "s")

    If dblDiff >= g_lngMaxInactivityTimeframeInSeconds Then
      If Len(g_strUserName) > 0 Then
        strMessage = "Welcome back " & g_strUserName & ".  " & g_APPNAME & " has detected an extended period of inactivity." & vbCrLf & vbCrLf & "Please remember to add any activities you may have forgotten."
      Else
        strMessage = "Welcome back.  " & g_APPNAME & " has detected an extended period of inactivity." & vbCrLf & vbCrLf & "Please remember to add any activities you may have forgotten."
      End If
      
      'discard inactivity (do nothing)
      'ShowMessage "Welcome", strMessage, vbOKOnly + vbInformation
      m_frmSysTray.BalloonShow g_APPNAME, strMessage, 15
      'Debug.Print "discarded inactivity: " & dblDiff
      'm_lngWarningBubbleCountdown = g_WARNINGBUBBLEFREQUENCYINSECONDS
    Else
      If Len(g_strUserName) > 0 Then
        strMessage = "Welcome back " & g_strUserName & ".  Please click here to enter your idle activities."
      Else
        strMessage = "Welcome back.  Please click here to enter your idle activities."
      End If
      
      g_blnDisallowMaximize = True
  
      If Visible Or m_blnShowActivityDialog Then
        blnOK = frmActivityEditor.ShowFormPick(Me, g_dblInactivityStart, dblInactivityEnd, blnDisableCancel_a)
        m_blnShowActivityDialog = False
        m_lngWarningBubbleCountdown = 0 'reset the countdown so that the bubble appears instantly in future if minimised and return form inactive
      Else
        If m_lngWarningBubbleCountdown <= 0 Then
          m_frmSysTray.BalloonShow g_APPNAME, strMessage, 10
          m_lngWarningBubbleCountdown = g_WARNINGBUBBLEFREQUENCYINSECONDS
        End If
        blnOK = False
      End If
      
      g_blnDisallowMaximize = False
      If blnOK Then
        pvtRefreshUnassignedActivities
      End If
    End If
  End If

  If blnOK Then
    m_blnTimerWindowTrackingEnabled = True
    m_blnTimerInactivityEnabled = True
    'tb.Buttons(m_TOOLBAR_STOP).Enabled = m_blnTimerWindowTrackingEnabled
    'tb.Buttons(m_TOOLBAR_GO).Enabled = Not m_blnTimerWindowTrackingEnabled
    
    m_frmSysTray.IconHandle = frmMain.imgActive
    tb.Buttons(m_TOOLBAR_INACTIVITY).Enabled = True
  
    'enable period switching
    dtDate.Enabled = True
    dtDate.CalendarBackColor = &H80000005
    tb.Buttons(m_TOOLBAR_BACK).Enabled = True
    tb.Buttons(m_TOOLBAR_FORWARD).Enabled = True
  End If
  
  TIMER__Enable = blnOK
  Exit Function
  
ErrTrap:
  g_blnDisallowMaximize = False
  fc.RaiseError
End Function

Private Sub TIMER__Disable(blnInactivity_a As Boolean, blnDisablePeriodSwitch_a As Boolean)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TIMER__Disable"
  #End If
  On Error GoTo ErrTrap

  m_blnTimerWindowTrackingEnabled = False
  m_blnTimerInactivityEnabled = blnInactivity_a
  WindowTrackStop DateTimeSystem() 'stop tracking the current window as we have stopped
  'tb.Buttons(m_TOOLBAR_STOP).Enabled = m_blnTimerWindowTrackingEnabled
  'tb.Buttons(m_TOOLBAR_GO).Enabled = Not m_blnTimerWindowTrackingEnabled
  
  m_frmSysTray.IconHandle = frmMain.imgInActive
  tb.Buttons(m_TOOLBAR_INACTIVITY).Enabled = False
  
  If blnDisablePeriodSwitch_a Then
    'disable period switching
    dtDate.Enabled = False
    dtDate.CalendarBackColor = fraAssigned.BackColor
    tb.Buttons(m_TOOLBAR_BACK).Enabled = False
    tb.Buttons(m_TOOLBAR_FORWARD).Enabled = False
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub pvtRefreshProjectsTasks(blnExpand_a As Boolean)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtRefreshProjectsTasks"
  #End If
  On Error GoTo ErrTrap

  Dim lngI As Long
  Dim objNode As Node
  Dim objProject As CProject
  Dim objTask As CTask
  
  tv.Nodes.Clear
  Set objNode = tv.Nodes.Add(, , g_PGPROJECTKEY, g_strProjectsTitle, "projects", "projects")
  objNode.Sorted = True
  If blnExpand_a Then objNode.Expanded = True
  
  Set objNode = tv.Nodes.Add(, , g_PGPERSONALPROJECTKEY, "Personal " & g_strProjectsTitle, "projects", "projects")
  objNode.Sorted = True
  If blnExpand_a Then objNode.Expanded = True
  
  'projects
  For lngI = 1 To g_objProjectList.Count
    Set objProject = g_objProjectList.Item(lngI)
    If objProject.Managed Then
      Set objNode = tv.Nodes.Add(g_PGPROJECTKEY, tvwChild, objProject.ProjectID, objProject.ProjectName, "projectunselected", "projectselected")
      objNode.Sorted = True
      If blnExpand_a Then objNode.Expanded = True
    End If
  Next
  
  'personal projects
  For lngI = 1 To g_objProjectList.Count
    Set objProject = g_objProjectList.Item(lngI)
    If Not objProject.Managed Then
      Set objNode = tv.Nodes.Add(g_PGPERSONALPROJECTKEY, tvwChild, objProject.ProjectID, objProject.ProjectName, "projectunselected", "projectselected")
      objNode.Sorted = True
      If blnExpand_a Then objNode.Expanded = True
    End If
  Next
  
  'tasks
  For lngI = 1 To g_objTaskList.Count
    Set objTask = g_objTaskList.Item(lngI)
    Set objNode = tv.Nodes.Add(objTask.ProjectID, tvwChild, objTask.TaskID, objTask.TaskName, "task", "task")
    objNode.Sorted = True
    If blnExpand_a Then objNode.Expanded = True
  Next
  
  'objNode.EnsureVisible
  Exit Sub
  
ErrTrap:
  fc.RaiseError
  Resume
End Sub

Private Sub pvtRefreshAssignedActivities()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtRefreshAssignedActivities"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnAddActivity As Boolean
  Dim blnShortDuration As Boolean
  Dim lngI As Long
  Dim lngLastDate As Long 'last date
  Dim lngTotalShorts As Long
  Dim lngTotalLongs As Long
  Dim objFirstItem As ListItem
  Dim objItem As ListItem
  Dim objActivity As CActivity

  If Not m_blnLVBusy Then
    m_blnLVBusy = True
    
    lngTotalShorts = 0
    lngTotalLongs = 0
    
    If Len(m_strSelectedTaskID) = 0 Then
      lvAssigned.BackColor = &H80000004
    Else
      lvAssigned.BackColor = &H80000005
    End If
    
    blnShortDuration = tsAssigned.Tabs("short").Selected
    
    Set objFirstItem = lvAssigned.GetFirstVisible
    
    lvAssigned.ListItems.Clear
    For lngI = 1 To g_objActivityList.Count
      Set objActivity = g_objActivityList.Item(lngI)
      
      lngLastDate = DateTimeToDate(objActivity.LastDateTime)
      
      If blnShortDuration Then
        blnAddActivity = objActivity.TimeCount <= g_lngShortDuration
      Else
        blnAddActivity = objActivity.TimeCount > g_lngShortDuration
      End If
    
      If Not g_objIgnoreList.Exists(objActivity.Name) Then
        If Not objActivity.IsMe() Then
          If Len(m_strSelectedTaskID) > 0 And m_strSelectedTaskID = objActivity.TaskID Then
            If objActivity.TimeCount <= g_lngShortDuration Then
              lngTotalShorts = lngTotalShorts + 1
            Else
              lngTotalLongs = lngTotalLongs + 1
            End If
            
            If blnAddActivity Then
              Set objItem = lvAssigned.ListItems.Add()
              objItem.Key = objActivity.ActivityID
              objItem.Text = ActivityIDSuppressPrefix(objActivity.ActivityID)
              'objItem.SubItems(1) = objWindow.ActivityID
              objItem.SubItems(1) = objActivity.Name & " " & objActivity.Categories
              objItem.SubItems(2) = DateTimeFormOut(objActivity.FirstDateTime)
              objItem.SubItems(3) = DateTimeFormOut(objActivity.LastDateTime)
              objItem.SubItems(4) = TimeframeFormOut(objActivity.TimeCount)
              objItem.SubItems(5) = objActivity.Notes
              objItem.SubItems(6) = DateTimeIntOut(objActivity.FirstDateTime)
              objItem.SubItems(7) = DateTimeIntOut(objActivity.LastDateTime)
            End If
          End If
        End If
      End If
    Next
    
    If Not objFirstItem Is Nothing Then
      ListViewSetFirst lvAssigned, objFirstItem
    End If
    
    tsAssigned.Tabs("long").Caption = "Long Duration (" & lngTotalLongs & ")"
    tsAssigned.Tabs("short").Caption = "Short Duration (" & lngTotalShorts & ")"
    
    m_blnLVBusy = False
  End If
  Exit Sub
  
ErrTrap:
  m_blnLVBusy = False
  fc.RaiseError
End Sub

Private Sub pvtRefreshTreeCounts()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtRefreshTreeCounts"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngCount As Long
  Dim lngI As Long
  Dim lngLastDate As Long 'last date
  Dim objNode As Node
  Dim objActivity As CActivity
  Dim strCaption As String
  Dim strTemp As String

  If Not m_blnLVBusy Then
    m_blnLVBusy = True
    
    For Each objNode In tv.Nodes
      strTemp = objNode.Text
      strCaption = StrTok(strTemp, " [")
      StrTok strTemp, "]"
      objNode.Text = strCaption
    Next
    
    For lngI = 1 To g_objActivityList.Count
      Set objActivity = g_objActivityList.Item(lngI)
      
      lngLastDate = DateTimeToDate(objActivity.LastDateTime)
    
      If Not g_objIgnoreList.Exists(objActivity.Name) Then
        If Not objActivity.IsMe() Then
          If Len(objActivity.TaskID) > 0 Then
            Set objNode = tv.Nodes(objActivity.TaskID)
            If Not objNode Is Nothing Then
              strTemp = objNode.Text
              strCaption = StrTok(strTemp, " [")
              lngCount = Val(StrTok(strTemp, "]"))
              lngCount = lngCount + 1
              objNode.Text = strCaption & " [" & lngCount & "]"
            End If
          End If
        End If
      End If
    Next
    
    m_blnLVBusy = False
  End If
  Exit Sub
  
ErrTrap:
  m_blnLVBusy = False
  fc.RaiseError
  Resume
End Sub


Private Sub pvtRefreshUnassignedActivities()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtRefreshUnassignedActivities"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnAddActivity As Boolean
  Dim blnShortDuration As Boolean
  Dim lngI As Long
  Dim lngLastDate As Long 'last date
  Dim lngTotalShorts As Long
  Dim lngTotalLongs As Long
  Dim objItem As ListItem
  Dim objFirstItem As ListItem
  Dim objActivity As CActivity

  'LockWindowUpdate lvUnassigned.hwnd
  blnShortDuration = tsUnassigned.Tabs("short").Selected
  
  If Not m_blnLVBusy Then
    m_blnLVBusy = True
    
    lngTotalShorts = 0
    lngTotalLongs = 0
    
    Set objFirstItem = lvUnassigned.GetFirstVisible
  
    lvUnassigned.ListItems.Clear
    For lngI = 1 To g_objActivityList.Count
      Set objActivity = g_objActivityList.Item(lngI)
'Debug.Print objActivity.Name, objActivity.LastDateTime
      lngLastDate = DateTimeToDate(objActivity.LastDateTime)
      
      If blnShortDuration Then
        blnAddActivity = objActivity.TimeCount <= g_lngShortDuration
      Else
        blnAddActivity = objActivity.TimeCount > g_lngShortDuration
      End If
      
      If Not g_objIgnoreList.Exists(objActivity.Name) Then
        If Not objActivity.IsMe() Then
          If Len(objActivity.ProjectID) = 0 Then
            If objActivity.TimeCount <= g_lngShortDuration Then
              lngTotalShorts = lngTotalShorts + 1
            Else
              lngTotalLongs = lngTotalLongs + 1
            End If
          
            If blnAddActivity Then
              Set objItem = lvUnassigned.ListItems.Add()
              objItem.Key = objActivity.ActivityID
              objItem.Text = ActivityIDSuppressPrefix(objActivity.ActivityID)
              'objItem.SubItems(1) = objWindow.ActivityID
              objItem.SubItems(1) = objActivity.Name & " " & objActivity.Categories
              objItem.SubItems(2) = DateTimeFormOut(objActivity.FirstDateTime)
              objItem.SubItems(3) = DateTimeFormOut(objActivity.LastDateTime)
              objItem.SubItems(4) = TimeframeFormOut(objActivity.TimeCount)
              objItem.SubItems(5) = objActivity.Notes
              objItem.SubItems(6) = DateTimeIntOut(objActivity.FirstDateTime)
              objItem.SubItems(7) = DateTimeIntOut(objActivity.LastDateTime)
            End If
          End If
        End If
      End If
    Next
  
    'LockWindowUpdate 0
      
    If Not objFirstItem Is Nothing Then
      ListViewSetFirst lvUnassigned, objFirstItem
    End If
    lvUnassigned.Refresh
    
    tsUnassigned.Tabs("long").Caption = "Long Duration (" & lngTotalLongs & ")"
    tsUnassigned.Tabs("short").Caption = "Short Duration (" & lngTotalShorts & ")"
  
    m_blnLVBusy = False
  End If
  Exit Sub
  
ErrTrap:
  m_blnLVBusy = False
  fc.LogError
  'LockWindowUpdate 0
  fc.RaiseError
End Sub
Private Sub pvtControlsEnable(blnTVClicked_a As Boolean, blnLVAssignedClicked_a As Boolean, blnLVUnassignedClick_a As Boolean)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtControlsEnable"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngHistory As Long
  Dim lngI As Long
  Dim objClickedItem As CActivity
  Dim objParentHistory As CString
  Dim objParentItem As CActivity
  Dim objParent As CString
  Dim strParents As String
  
  'disable everything
  mnuFile(m_FILEMENU_TASKNEW).Enabled = False
  mnuFile(m_FILEMENU_PROJECTHIDE).Enabled = False
  mnuFile(m_FILEMENU_SYNCDATA).Enabled = Len(g_strSyncLocation) > 0

  mnuEdit(m_EDITMENU_RENAME).Enabled = False
  mnuEdit(m_EDITMENU_DELETE).Enabled = False
  
  mnuReport(m_REPORTMENU_PROJECTDETAILED).Enabled = g_objProjectList.Count() > 0 And Len(g_strReportTool) > 0
  mnuReport(m_REPORTMENU_PROJECTSUMMARY).Enabled = g_objProjectList.Count() > 0 And Len(g_strReportTool) > 0
  
  mnuPNewTask.Enabled = False
  mnuPRename.Enabled = False
  mnuPProjectDetailedReport.Enabled = False
  mnuPProjectSummaryReport.Enabled = False
  mnuPDelete.Enabled = False
  
  mnuPAssignedEditNote.Enabled = False
  mnuPUnassignedEditNote.Enabled = False
  
  mnuPAssignedSplitActivity.Enabled = False
  mnuPUnassignedSplitActivity.Enabled = False
  
  tb.Buttons(m_TOOLBAR_NEWTASK).Enabled = False
  
  If blnTVClicked_a Then
    'mnuFile(m_FILEMENU_PROJECTNEW).Enabled = Len(m_strSelectedProjectID) > 0 And Not ProjectIsManaged(m_strSelectedProjectID) Or (Len(m_strSelectedTaskID) > 0 And Not TaskIsManaged(m_strSelectedTaskID))
    mnuFile(m_FILEMENU_TASKNEW).Enabled = Len(m_strSelectedProjectID) > 0 And Not ProjectIsManaged(m_strSelectedProjectID)
    mnuFile(m_FILEMENU_PROJECTHIDE).Enabled = Len(m_strSelectedProjectID) > 0
  
    mnuEdit(m_EDITMENU_RENAME).Enabled = (Len(m_strSelectedProjectID) > 0 And Not ProjectIsManaged(m_strSelectedProjectID)) Or (Len(m_strSelectedTaskID) > 0 And Not TaskIsManaged(m_strSelectedTaskID))
    'mnuEdit(m_EDITMENU_DELETE).Enabled = Len(m_strSelectedProjectID) > 0 Or Len(m_strSelectedTaskID) > 0
    mnuEdit(m_EDITMENU_DELETE).Enabled = Len(m_strSelectedTaskID) > 0 And Not TaskIsManaged(m_strSelectedTaskID)
    
    mnuPNewProject.Enabled = m_blnPersonalProject Or Len(m_strSelectedProjectID) > 0 And Not ProjectIsManaged(m_strSelectedProjectID) Or (Len(m_strSelectedTaskID) > 0 And Not TaskIsManaged(m_strSelectedTaskID))
    mnuPNewProject.Visible = mnuPNewProject.Enabled
    
    mnuPNewTask.Enabled = Len(m_strSelectedProjectID) > 0 And Not ProjectIsManaged(m_strSelectedProjectID)
    mnuPNewTask.Visible = mnuPNewTask.Enabled
    
    mnuPSep1.Visible = mnuPNewProject.Visible Or mnuPNewTask.Visible
    
    mnuPRename.Enabled = (Len(m_strSelectedProjectID) > 0 And Not ProjectIsManaged(m_strSelectedProjectID)) Or (Len(m_strSelectedTaskID) > 0 And Not TaskIsManaged(m_strSelectedTaskID))
    mnuPRename.Visible = mnuPRename.Enabled
    
    mnuPSep2.Visible = mnuPRename.Visible
    
    mnuPProjectDetailedReport.Enabled = Len(m_strSelectedProjectID) > 0 And Len(g_strReportTool) > 0
    mnuPProjectSummaryReport.Enabled = Len(m_strSelectedProjectID) > 0 And Len(g_strReportTool) > 0
    
    'mnuPdelete.Enabled = Len(m_strSelectedProjectID) > 0 Or Len(m_strSelectedTaskID) > 0
    mnuPDelete.Enabled = Len(m_strSelectedTaskID) > 0 And Not TaskIsManaged(m_strSelectedTaskID)
    mnuPDelete.Visible = mnuPDelete.Enabled
    mnuPSep3.Visible = mnuPDelete.Visible
    
    tb.Buttons(m_TOOLBAR_NEWTASK).Enabled = Len(m_strSelectedProjectID) > 0 And Not ProjectIsManaged(m_strSelectedProjectID)
  End If
  
  If blnLVAssignedClicked_a Then
    mnuPAssignedSelectAll.Enabled = lvAssigned.ListItems.Count > 0
    mnuPAssignedCut.Enabled = lvAssigned.ListItems.Count > 0
    mnuPAssignedPaste.Enabled = Len(m_strDragItemIDs) > 0
    mnuPAssignedEditNote.Enabled = Len(m_strSelectedActivityID) > 0 And lvAssigned.ListItems.Count > 0
    mnuPAssignedAddException.Enabled = Len(m_strSelectedActivityID) > 0 And lvAssigned.ListItems.Count > 0
    mnuPAssignedAddIgnore.Enabled = Len(m_strSelectedActivityID) > 0 And lvAssigned.ListItems.Count > 0
    mnuPAssignedSplitActivity.Enabled = Len(m_strSelectedActivityID) > 0 And lvAssigned.ListItems.Count > 0
    mnuPAssignedCreateRule.Enabled = Len(m_strSelectedActivityID) > 0 And lvAssigned.ListItems.Count > 0
  End If
  
  If blnLVUnassignedClick_a Then
    mnuPUnassignedSelectAll.Enabled = lvUnassigned.ListItems.Count > 0
    mnuPUnassignedCut.Enabled = lvUnassigned.ListItems.Count > 0
    mnuPUnassignedPaste.Enabled = Len(m_strDragItemIDs) > 0
    mnuPUnassignedEditNote.Enabled = Len(m_strSelectedUnassignedActivityID) > 0 And lvUnassigned.ListItems.Count > 0
    mnuPUnassignedAddException.Enabled = Len(m_strSelectedUnassignedActivityID) > 0 And lvUnassigned.ListItems.Count > 0
    mnuPUnassignedAddIgnore.Enabled = Len(m_strSelectedUnassignedActivityID) > 0 And lvUnassigned.ListItems.Count > 0
    mnuPUnassignedSplitActivity.Enabled = Len(m_strSelectedUnassignedActivityID) > 0 And lvUnassigned.ListItems.Count > 0
    mnuPUnassignedCreateRule.Enabled = Len(m_strSelectedUnassignedActivityID) > 0 And lvUnassigned.ListItems.Count > 0
  End If
  
  'update the statusbar
  strParents = ""
  Set objClickedItem = Nothing
  If blnLVAssignedClicked_a And Len(m_strSelectedActivityID) > 0 Then
    Set objClickedItem = g_objActivityList.Item(m_strSelectedActivityID)
    
  ElseIf blnLVUnassignedClick_a And Len(m_strSelectedUnassignedActivityID) > 0 Then
    Set objClickedItem = g_objActivityList.Item(m_strSelectedUnassignedActivityID)
  End If
  
  m_objActivityHistory.Clear
  If Not objClickedItem Is Nothing Then
    lngHistory = pvtParentHistorySearch(objClickedItem.ActivityID)
    If lngHistory = 0 Then
      strParents = "None"
    Else
      Set objParent = New CString
      objParent.Value = ActivityIDSuppressPrefix(objClickedItem.ActivityID) & " - " & objClickedItem.Name
      m_objActivityHistory.Add objParent, objParent.Value
      lngI = 1
      lngHistory = lngHistory - 1
      While lngI <= g_MAXDISPLAYEDPARENTS And lngHistory > 0
        Set objParentHistory = g_objParentHistory.Item(lngHistory)
        Set objParentItem = g_objActivityList.Item(objParentHistory.Value)

        If Not objParentItem Is Nothing Then
          strParents = objParentItem.Name & "    ==>    " & strParents
          Set objParent = New CString
          objParent.Value = ActivityIDSuppressPrefix(objParentItem.ActivityID) & " - " & objParentItem.Name
          m_objActivityHistory.Add objParent, g_KEYPREFIX & IDGetNextTemp() 'temporary for display only
        
          lngI = lngI + 1
        End If
        
        lngHistory = lngHistory - 1
      Wend
      strParents = strParents & objClickedItem.Name
    End If

    sbStatusBar.Panels("parents").Text = "Activity History:    " & strParents
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Public Sub FormReShow(blnVisible_a As Boolean)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".FormReShow"
  #End If
  On Error GoTo ErrTrap

  Dim blnContinue As Boolean
  
  tb.Enabled = True 'note: must enable the toolbar in case it's desisabled within CMD_Hide
  
  blnContinue = True
  If g_APPDEMO Then
    g_lngExpiryDays = GetExpirationDaysDemo()
    SetCaption Me, "Expires in " & g_lngExpiryDays & " days."
  Else
    g_lngExpiryDays = GetExpirationDaysProduction()
    If g_lngExpiryDays <= g_APPEXPIRYWARNINGDAYS Then
      SetCaption Me, "Expires in " & g_lngExpiryDays & " days."
    End If
  End If
  
  If g_lngExpiryDays < 0 Then
    ShowMessage "Attention", g_APPNAME & " has expired." & vbCrLf & vbCrLf & "Please goto www.timerunner.com.au/licensing for more information.", vbOKOnly + vbExclamation
    blnContinue = False
  End If
  
  If blnContinue Then
    WindowState = vbNormal
    Show
    If blnVisible_a Then
      If m_lngFormTop > 0 Then
        Top = m_lngFormTop
      End If
    End If
  Else
    SaveAllData True, False, False
    pvtExit
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Public Sub ShowForm()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ShowForm"
  #End If
  On Error GoTo ErrTrap

  m_blnAppTerminating = False
  
  Show
  
  If Not cbln(OptionSystemLoad(g_SETHIDEWIZARD)) Then
    If frmStartupWizard.ShowWizard() Then
      pvtRefreshProjectsTasks True
      pvtRefreshTreeCounts
    End If
  End If
  
  TIMER__Enable False, False
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub TIMER__SimulateAltTab()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TIMER__SimulateAltTab"
  #End If
  On Error GoTo ErrTrap

  Dim lngSeconds As Long
  
  Const MAXRANDOMSECONDS = 60
  Const NUMBEROFTABS = 10
  
  If m_lngRandomAltTabCount < 0 Then
    FormAltTab NUMBEROFTABS
  
    m_lngRandomAltTabCount = Int((MAXRANDOMSECONDS * Rnd) + 1)
  End If
  
  m_lngRandomAltTabCount = m_lngRandomAltTabCount - 1
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub pvtPreviousPeriod()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtPreviousPeriod"
  #End If
  On Error GoTo ErrTrap

  Dim lngDate As Long
  Dim strCurrectActivityWeek As String
  Dim strNewActivityWeek As String

  If DateValidateInput(dtDate.Value) Then
    lngDate = DateInput(dtDate.Value)
    strCurrectActivityWeek = PeriodIDGet(lngDate)
    strNewActivityWeek = strCurrectActivityWeek
    While strCurrectActivityWeek = strNewActivityWeek
      lngDate = CDateAdd(lngDate, -1)
      strNewActivityWeek = PeriodIDGet(lngDate)
    Wend
    
    dtDate.Value = DateReportOut(lngDate, "dd/MM/yyyy")
    txtWeek.Text = "Period " & PeriodIDGet(lngDate)
  
    'change the current activity week
    TIMER__Disable False, False
    ChangeActivityWeek strNewActivityWeek
    TIMER__Enable False, False
    
    pvtRefreshAssignedActivities
    pvtRefreshUnassignedActivities
    pvtRefreshTreeCounts
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub pvtNextPeriod()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtNextPeriod"
  #End If
  On Error GoTo ErrTrap

  Dim lngDate As Long
  Dim strCurrectActivityWeek As String
  Dim strNewActivityWeek As String

  If DateValidateInput(dtDate.Value) Then
    lngDate = DateInput(dtDate.Value)
    strCurrectActivityWeek = PeriodIDGet(lngDate)
    strNewActivityWeek = strCurrectActivityWeek
    While strCurrectActivityWeek = strNewActivityWeek
      lngDate = CDateAdd(lngDate, 1)
      strNewActivityWeek = PeriodIDGet(lngDate)
    Wend
    
    dtDate.Value = DateReportOut(lngDate, "dd/MM/yyyy")
    txtWeek.Text = "Period " & PeriodIDGet(lngDate)
  
    'change the current activity week
    TIMER__Disable False, False
    ChangeActivityWeek strNewActivityWeek
    TIMER__Enable False, False
    
    pvtRefreshAssignedActivities
    pvtRefreshUnassignedActivities
    pvtRefreshTreeCounts
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub dtDate_Change()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".dtDate_Change"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngSelectedDate As Long
  Dim strNewActivityWeek As String

  If DateValidateInput(dtDate.Value) Then
    lngSelectedDate = DateInput(dtDate.Value)
    strNewActivityWeek = PeriodIDGet(lngSelectedDate)
    txtWeek.Text = "Period " & PeriodIDGet(lngSelectedDate)
    If strNewActivityWeek <> g_strSelectedActivityWeek Then
      'change the current activity week
      TIMER__Disable False, False
      ChangeActivityWeek strNewActivityWeek
      TIMER__Enable False, False
      
      pvtRefreshAssignedActivities
      pvtRefreshUnassignedActivities
      pvtRefreshTreeCounts
    End If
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

  FORM__Activate
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub FORM__Activate()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".FORM__Activate"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngSelectedDate As Long
  Dim objCursor As New CCursor

  If Not m_blnFormLoaded Then
    objCursor.CursorBusy
    DoEvents
    
    lngSelectedDate = DateSystem()
    dtDate.Value = DateReportOut(lngSelectedDate, "dd/MM/yyyy")
    txtWeek.Text = "Period " & PeriodIDGet(lngSelectedDate)
    LoadAllData True, True, True, True
    
    'tsAssigned.Tabs("short").Caption = "Short Duration - Up to " & g_lngShortDuration & " seconds"
    tsAssigned.Tabs("long").Selected = True
    
    'tsUnassigned.Tabs("short").Caption = "Short Duration - Up to " & g_lngShortDuration & " seconds"
    tsUnassigned.Tabs("long").Selected = True
    
    pvtRefreshProjectsTasks True
    pvtRefreshUnassignedActivities
    pvtRefreshTreeCounts
    pvtControlsEnable False, False, False
    
    objCursor.CursorNormal
    m_blnFormLoaded = True
  End If
  Exit Sub
  
ErrTrap:
  fc.LogError
  objCursor.CursorNormal
  fc.RaiseError
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Form_QueryUnload"
  #End If
  On Error GoTo ErrTrap
  
  m_lngUnloadMode = UnloadMode
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub imgSplitter_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".imgSplitter_MouseDown"
  #End If
  On Error GoTo ErrTrap

  SPLITTER__MouseDown
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub SPLITTER__MouseDown()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".SPLITTER__MouseDown"
  #End If
  On Error GoTo ErrTrap

  picSplitter.Move imgSplitter.Left, imgSplitter.Top, imgSplitter.Width \ 2, imgSplitter.Height - 20
  picSplitter.Visible = True
  m_blnSplitterMoving = True
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub



Private Sub imgSplitter_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".imgSplitter_MouseMove"
  #End If
  On Error GoTo ErrTrap

  SPLITTER__MouseMove x
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub SPLITTER__MouseMove(sinX_a As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".SPLITTER__MouseMove"
  #End If
  On Error GoTo ErrTrap

  Dim sinPos As Single
  
  If m_blnSplitterMoving Then
    sinPos = sinX_a + imgSplitter.Left
    If sinPos < m_SPLITTERMINSIZE Then
      picSplitter.Left = m_SPLITTERMINSIZE
    ElseIf sinPos > m_SPLITTERMAXSIZE Then
      picSplitter.Left = m_SPLITTERMAXSIZE
    'ElseIf sinPos > Width - m_SPLITTERMINSIZE Then
    '  picSplitter.Left = Width - m_SPLITTERMINSIZE
    Else
      picSplitter.Left = sinPos
    End If
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub imgSplitter_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".imgSplitter_MouseUp"
  #End If
  On Error GoTo ErrTrap

  SPLITTER__MouseUp
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub SPLITTER__MouseUp()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".SPLITTER__MouseUp"
  #End If
  On Error GoTo ErrTrap

  FORM__Resize picSplitter.Left
  picSplitter.Visible = False
  m_blnSplitterMoving = False
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub



Private Sub pvtExit()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtExit"
  #End If
  On Error GoTo ErrTrap
  
  TIMER__Disable False, True
  g_lngSplitterSize = imgSplitter.Left

  m_blnAppTerminating = True
  
  'start of systray
  Unload m_frmSysTray
  Set m_frmSysTray = Nothing
  'end of systray
  
  AppTerminate
  Unload Me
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
  
  FORM__Load
  Exit Sub
    
ErrTrap:
  fc.DisplayError
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Form_MouseMove"
  #End If
  On Error GoTo ErrTrap
  
  FORM__MouseMove x
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub FORM__MouseMove(sinX_a As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".FORM__MouseMove"
  #End If
  On Error GoTo ErrTrap
  
'  g_objSysTray.FormShow Me, sinX_a
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub m_frmSysTray_BalloonClicked()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".m_frmSysTray_BalloonClicked"
  #End If
  On Error GoTo ErrTrap
  
  m_blnShowActivityDialog = True 'this triggers the timer to show the dialog instead of the balloon
  'TIMER__InactivityTest False, True
  'TIMER__Process True
  'FormReShow True
  'ZOrder 0
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub m_frmSysTray_MenuClick(ByVal lngIndex_a As Long, ByVal strKey_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".m_frmSysTray_MenuClick"
  #End If
  On Error GoTo ErrTrap
  
  Select Case strKey_a
    Case "about"
      TIMER__Disable False, True
      dlgAbout.ShowForm Me
      TIMER__Enable False, False
    
    Case "open"
      FormReShow True
      ZOrder 0
    
    'Case "close"
    '  Unload Me
    
    'Case Else
    '  MsgBox "Clicked item with key " & strKey_a, vbInformation
  
  End Select
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub m_frmSysTray_SysTrayDoubleClick(ByVal lngButton_a As MouseButtonConstants)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".m_frmSysTray_SysTrayDoubleClick"
  #End If
  On Error GoTo ErrTrap
  
  FormReShow True
  ZOrder 0
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub m_frmSysTray_SysTrayMouseDown(ByVal lngButton_a As MouseButtonConstants)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".m_frmSysTray_SysTrayMouseDown"
  #End If
  On Error GoTo ErrTrap
  
  If lngButton_a = vbRightButton Then
    m_frmSysTray.MenuShow
  End If
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub FORM_Resize()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Form_Resize"
  #End If
  On Error GoTo ErrTrap
  
  FORM__Resize imgSplitter.Left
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
  
  FORM__Unload Cancel
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub FORM__Unload(intCancel_a As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".FORM__Unload"
  #End If
  On Error GoTo ErrTrap
  
  Dim intAnswer As Integer
  
  SaveAllData True, False, False
  
  If Not m_blnFormLoaded Then
    intCancel_a = True
  Else
    If Not m_blnAppTerminating Then
      'TIMER__Disable False
      If m_lngUnloadMode = vbAppWindows Or m_lngUnloadMode = vbAppTaskManager Then
        intAnswer = g_EXITEXITBUTTON
      Else
        g_blnTimerEnabledOverride = True
        intAnswer = frmExit.ShowForm(Me)
        'TIMER__Enable False, False
        g_blnTimerEnabledOverride = False
      End If
      
      Select Case intAnswer
        Case g_EXITHIDETOSYSTEMTRAY
          intCancel_a = True
          FormHide
        
        Case g_EXITEXITBUTTON
          If Not m_blnActivity Then
            g_blnTimerEnabledOverride = True
            TIMER__Enable True, True
            g_blnTimerEnabledOverride = False
          End If
          pvtExit
          
        Case Else
          intCancel_a = True
      End Select
    End If
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub lvAssigned_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvAssigned_Click"
  #End If
  On Error GoTo ErrTrap

  ASSIGNED__Click
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub lvAssigned_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvAssigned_ColumnClick"
  #End If
  On Error GoTo ErrTrap
  
  ASSIGNED__ColumnClick ColumnHeader
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub ASSIGNED__ColumnClick(ByVal ctlColumnHeader_a As MSComctlLib.ColumnHeader)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ASSIGNED__ColumnClick"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngField As Long
  
  lngField = ctlColumnHeader_a.Index - 1
  If lngField = 2 Or lngField = 3 Then
    lngField = lngField + 4
  End If
  
  lvAssigned.SortKey = lngField
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub UNASSIGNED__ColumnClick(ByVal ctlColumnHeader_a As MSComctlLib.ColumnHeader)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".UNASSIGNED__ColumnClick"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngField As Long
  
  lngField = ctlColumnHeader_a.Index - 1
  If lngField = 2 Or lngField = 3 Then
    lngField = lngField + 4
  End If
  
  lvUnassigned.SortKey = lngField
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub lvAssigned_KeyDown(KeyCode As Integer, Shift As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvAssigned_KeyDown"
  #End If
  On Error GoTo ErrTrap
  
  ASSIGNED__KeyDown KeyCode, Shift
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub ASSIGNED__KeyDown(intKeyCode_a As Integer, intShift_a As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ASSIGNED__KeyDown"
  #End If
  On Error GoTo ErrTrap
  
  If Not m_blnBusy Then
    m_blnBusy = True
    
    If intKeyCode_a = Asc("A") And intShift_a = vbCtrlMask Then
      ASSIGNED__SelectAll
    End If
  
    If intKeyCode_a = Asc("X") And intShift_a = vbCtrlMask Then
      ASSIGNED__Cut
    End If
  
    If intKeyCode_a = Asc("V") And intShift_a = vbCtrlMask Then
      ASSIGNED__Paste
    End If
    
    m_blnBusy = False
  End If
  Exit Sub
  
ErrTrap:
  fc.LogError
  m_blnBusy = False
  fc.RaiseError
End Sub


Private Sub lvAssigned_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvAssigned_MouseDown"
  #End If
  On Error GoTo ErrTrap
  
  ASSIGNED__MouseDown Button, x, y
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub ASSIGNED__MouseDown(intButton_a As Integer, sinX_a As Single, sinY_a As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ASSIGNED__MouseDown"
  #End If
  On Error GoTo ErrTrap
  
  If Not lvAssigned.SelectedItem Is Nothing Then
    m_strSelectedActivityID = lvAssigned.SelectedItem.Key
  Else
    m_strSelectedActivityID = ""
  End If
  pvtControlsEnable False, True, False
  
  If intButton_a = vbRightButton Then
    PopupMenu mnuPAssigned, , fraAssigned.Left + lvAssigned.Left + sinX_a - 300, fraAssigned.Top + lvAssigned.Top + sinY_a - 100
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub



Private Sub UNASSIGNED__MouseDown(intButton_a As Integer, sinX_a As Single, sinY_a As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".UNASSIGNED__MouseDown"
  #End If
  On Error GoTo ErrTrap
  
  'm_strSelectedUnassignedActivityIDs = pvtGetSelectedListItems(lvUnassigned)
  pvtControlsEnable False, False, True
  
  If intButton_a = vbRightButton Then
    PopupMenu mnuPUnassigned, , fraUnassigned.Left + lvUnassigned.Left + sinX_a - 300, fraUnassigned.Top + lvUnassigned.Top + sinY_a - 100
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub lvAssigned_OLEDragDrop(Data As MSComctlLib.DataObject, Effect As Long, Button As Integer, Shift As Integer, x As Single, y As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvAssigned_OLEDragDrop"
  #End If
  On Error GoTo ErrTrap
  
  ASSIGNED__OLEDragDrop Data, False
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub lvAssigned_OLEDragOver(Data As MSComctlLib.DataObject, Effect As Long, Button As Integer, Shift As Integer, x As Single, y As Single, State As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvAssigned_OLEDragOver"
  #End If
  On Error GoTo ErrTrap
  
  ASSIGNED__OLEDragOver Data, x, y
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub lvAssigned_OLEStartDrag(Data As MSComctlLib.DataObject, AllowedEffects As Long)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvAssigned_OLEStartDrag"
  #End If
  On Error GoTo ErrTrap
  
  DragDropStart lvAssigned, g_DDASSIGNED
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub lvUnassigned_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvUnassigned_Click"
  #End If
  On Error GoTo ErrTrap

  UNASSIGNED__Click
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub UNASSIGNED__Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".UNASSIGNED__Click"
  #End If
  On Error GoTo ErrTrap

  pvtControlsEnable False, False, True
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub ASSIGNED__Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ASSIGNED__Click"
  #End If
  On Error GoTo ErrTrap

  pvtControlsEnable False, True, False
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
Private Sub lvUnassigned_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvUnassigned_ColumnClick"
  #End If
  On Error GoTo ErrTrap
  
  UNASSIGNED__ColumnClick ColumnHeader
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub lvUnassigned_DblClick()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvUnassigned_DblClick"
  #End If
  On Error GoTo ErrTrap
  
  pvtUnassignedEditNote
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub lvAssigned_DblClick()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvAssigned_DblClick"
  #End If
  On Error GoTo ErrTrap
  
  pvtAssignedEditNote
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub
Private Sub pvtAssignedEditNote()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtAssignedEditNote"
  #End If
  On Error GoTo ErrTrap
  
  Dim objActivity As CActivity
  Dim strNote As String
  
  If Len(m_strSelectedActivityID) > 0 Then
    If g_objActivityList.Exists(m_strSelectedActivityID) Then
      Set objActivity = g_objActivityList.Item(m_strSelectedActivityID)
      
      strNote = InputBox("Enter an Activity Note", g_APPNAME, objActivity.Notes)
      If Len(strNote) > 0 Then
        strNote = Trim$(strNote)
        If UCase$(objActivity.Name) <> UCase$(strNote) Then
          objActivity.Notes = strNote
          pvtRefreshAssignedActivities
        End If
      End If
    End If
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub pvtUnassignedEditNote()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtUnassignedEditNote"
  #End If
  On Error GoTo ErrTrap
  
  Dim objActivity As CActivity
  Dim strNote As String
  
  If Len(m_strSelectedUnassignedActivityID) > 0 Then
    If g_objActivityList.Exists(m_strSelectedUnassignedActivityID) Then
      Set objActivity = g_objActivityList.Item(m_strSelectedUnassignedActivityID)
      
      strNote = InputBox("Enter an Activity Note", g_APPNAME, objActivity.Notes)
      If Len(strNote) > 0 Then
        strNote = Trim$(strNote)
        If UCase$(objActivity.Name) <> UCase$(strNote) Then
          objActivity.Notes = strNote
          pvtRefreshUnassignedActivities
        End If
      End If
    End If
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub



Private Sub ASSIGNED__OLEDragDrop(objData_a As MSComctlLib.DataObject, blnPaste_a As Boolean)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ASSIGNED__OLEDragDrop"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnContinue As Boolean
  Dim objActivity As CActivity
  Dim strDragItemID As String
  Dim strDragItemIDs As String
  
  'dragging from unassigned activities
  If blnPaste_a Then
    blnContinue = Not m_blnLVBusy And Not m_blnTimerWindowTrackingBusy
  Else
    blnContinue = objData_a.GetFormat(vbCFText)
  End If
  
  If blnContinue Then
    If Len(m_strSelectedProjectID) > 0 And Len(m_strSelectedTaskID) > 0 Then
      If Len(m_strDragItemIDs) > 0 Then
        strDragItemIDs = m_strDragItemIDs
        StrTok strDragItemIDs
        If DragDropTest(m_strDragItemIDs, g_DDASSIGNED) Or DragDropTest(m_strDragItemIDs, g_DDUNASSIGNED) Then
          While Len(strDragItemIDs) > 0
            strDragItemID = StrTok(strDragItemIDs)
            
            Set objActivity = g_objActivityList.Item(strDragItemID)
            objActivity.ProjectID = m_strSelectedProjectID
            objActivity.TaskID = m_strSelectedTaskID
          Wend
          
          pvtRefreshAssignedActivities
          If DragDropTest(m_strDragItemIDs, g_DDUNASSIGNED) Then
            pvtRefreshUnassignedActivities
          End If
          pvtRefreshTreeCounts
        End If
      End If
    Else
      fc.RaiseError g_ERRNOTASKSELECTED
    End If
    
    Set lvAssigned.DropHighlight = Nothing
    m_strDragItemIDs = ""
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub



Private Sub UNASSIGNED__OLEDragDrop(objData_a As MSComctlLib.DataObject, blnPaste_a As Boolean)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".UNASSIGNED__OLEDragDrop"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnContinue As Boolean
  Dim objActivity As CActivity
  Dim strDragItemID As String
  Dim strDragItemIDs As String
  
  'dragging from unassigned activities
  If blnPaste_a Then
    blnContinue = Not m_blnLVBusy And Not m_blnTimerWindowTrackingBusy
  Else
    blnContinue = objData_a.GetFormat(vbCFText)
  End If
  
  If blnContinue Then
    If Len(m_strSelectedProjectID) > 0 And Len(m_strSelectedTaskID) > 0 Then
      If Len(m_strDragItemIDs) > 0 Then
        strDragItemIDs = m_strDragItemIDs
        StrTok strDragItemIDs
        If DragDropTest(m_strDragItemIDs, g_DDASSIGNED) Then
          
          While Len(strDragItemIDs) > 0
            strDragItemID = StrTok(strDragItemIDs)
            
            Set objActivity = g_objActivityList.Item(strDragItemID)
            objActivity.ProjectID = ""
            objActivity.TaskID = ""
          Wend
          
          pvtRefreshAssignedActivities
          pvtRefreshUnassignedActivities
          pvtRefreshTreeCounts
        End If
      End If
    End If
  
    Set lvUnassigned.DropHighlight = Nothing
    m_strDragItemIDs = ""
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
  Resume
End Sub




Private Sub lvAssigned_ItemClick(ByVal Item As MSComctlLib.ListItem)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvAssigned_ItemClick"
  #End If
  On Error GoTo ErrTrap
  
  ASSIGNED__ItemClick Item
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub lvUnassigned_KeyDown(KeyCode As Integer, Shift As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvUnassigned_KeyDown"
  #End If
  On Error GoTo ErrTrap
  
  UNASSIGNED__KeyDown KeyCode, Shift
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub UNASSIGNED__KeyDown(intKeyCode_a As Integer, intShift_a As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".UNASSIGNED__KeyDown"
  #End If
  On Error GoTo ErrTrap
  
  If Not m_blnBusy Then
    m_blnBusy = True
    
    If intKeyCode_a = Asc("A") And intShift_a = vbCtrlMask Then
      UNASSIGNED__SelectAll
    End If
  
    If intKeyCode_a = Asc("X") And intShift_a = vbCtrlMask Then
      UNASSIGNED__Cut
    End If
  
    If intKeyCode_a = Asc("V") And intShift_a = vbCtrlMask Then
      UNASSIGNED__Paste
    End If
  
    m_blnBusy = False
  End If
  Exit Sub
  
ErrTrap:
  fc.LogError
  m_blnBusy = False
  fc.RaiseError
End Sub


Private Sub lvUnassigned_OLEDragDrop(Data As MSComctlLib.DataObject, Effect As Long, Button As Integer, Shift As Integer, x As Single, y As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvUnassigned_OLEDragDrop"
  #End If
  On Error GoTo ErrTrap
  
  UNASSIGNED__OLEDragDrop Data, False
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub lvUnassigned_ItemClick(ByVal Item As MSComctlLib.ListItem)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvUnassigned_ItemClick"
  #End If
  On Error GoTo ErrTrap
  
  UNASSIGNED__ItemClick Item
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub ASSIGNED__ItemClick(ByVal ctlItem_a As MSComctlLib.ListItem)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ASSIGNED__ItemClick"
  #End If
  On Error GoTo ErrTrap
  
  m_strSelectedActivityID = ctlItem_a.Key
  pvtControlsEnable False, True, False
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub



Private Sub UNASSIGNED__ItemClick(ByVal ctlItem_a As MSComctlLib.ListItem)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".UNASSIGNED__ItemClick"
  #End If
  On Error GoTo ErrTrap
  
  m_strSelectedUnassignedActivityID = ctlItem_a.Key
  pvtControlsEnable False, False, True
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
Private Sub lvUnassigned_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvUnassigned_MouseDown"
  #End If
  On Error GoTo ErrTrap
  
  UNASSIGNED__MouseDown Button, x, y
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub lvUnassigned_OLEDragOver(Data As MSComctlLib.DataObject, Effect As Long, Button As Integer, Shift As Integer, x As Single, y As Single, State As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvUnassigned_OLEDragOver"
  #End If
  On Error GoTo ErrTrap
  
  UNASSIGNED__OLEDragOver Data, x, y
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub lvUnassigned_OLEStartDrag(Data As MSComctlLib.DataObject, AllowedEffects As Long)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lvUnassigned_OLEStartDrag"
  #End If
  On Error GoTo ErrTrap
  
  DragDropStart lvUnassigned, g_DDUNASSIGNED
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub DragDropStart(ctlListView_a As ListView, strDragType_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DragDropStart"
  #End If
  On Error GoTo ErrTrap
  
  m_strDragItemIDs = strDragType_a & g_DELIM & pvtGetSelectedListItems(ctlListView_a)
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub mnuDevDeleteAllActivities_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuDevDeleteAllActivities_Click"
  #End If
  On Error GoTo ErrTrap
  
  g_objActivityList.Clear
  pvtRefreshAssignedActivities
  pvtRefreshUnassignedActivities
  pvtRefreshTreeCounts
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub mnuDevShowParentHistory_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuDevShowParentHistory_Click"
  #End If
  On Error GoTo ErrTrap
  
  TIMER__Disable False, True
  frmEditList.ShowForm "Parent History", g_objParentHistory, "", Nothing, False
  TIMER__Enable False, False
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub mnuEdit_Click(Index As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuEdit_Click"
  #End If
  On Error GoTo ErrTrap
  
  MENU__EditClick Index
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub MENU__EditClick(intIndex_a As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".MENU__EditClick"
  #End If
  On Error GoTo ErrTrap
  
  Select Case intIndex_a
    Case m_EDITMENU_RENAME
      pvtRenameProjectTask
    
    Case m_EDITMENU_DELETE
      pvtDeleteProjectTask
    
  End Select
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub MENU__ReportClick(intIndex_a As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".MENU__ReportClick"
  #End If
  On Error GoTo ErrTrap
  
  Select Case intIndex_a
    Case m_REPORTMENU_PROJECTDETAILED
      pvtProjectDetailedReport False
    
    Case m_REPORTMENU_PROJECTSUMMARY
      pvtProjectSummaryReport False
    
  End Select
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
Private Sub mnuFile_Click(Index As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuFile_Click"
  #End If
  On Error GoTo ErrTrap
  
  MENU__FileClick Index
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub MENU__FileClick(intIndex_a As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".MENU__FileClick"
  #End If
  On Error GoTo ErrTrap
  
  Select Case intIndex_a
    Case m_FILEMENU_PROJECTNEW
      pvtNewProject
    
    Case m_FILEMENU_TASKNEW
      pvtNewTask
    
    Case m_FILEMENU_PROJECTSHOW
      pvtProjectShow
    
    Case m_FILEMENU_PROJECTHIDE
      pvtProjectHide
    
    Case m_FILEMENU_EXPORT
      pvtExportProjects
    
    Case m_FILEMENU_SYNCDATA
      pvtSyncData
    
    Case m_FILEMENU_EXIT
      SaveAllData True, False, False
      pvtExit
    
  End Select
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub mnuHelp_Click(Index As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuHelp_Click"
  #End If
  On Error GoTo ErrTrap
  
  MENU__HelpClick Index
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub MENU__HelpClick(intIndex_a As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".MENU__HelpClick"
  #End If
  On Error GoTo ErrTrap
  
  Select Case intIndex_a
    Case m_HELPMENU_CONTENTS
      pvtShowHelp
      
    Case m_HELPMENU_ABOUT
      TIMER__Disable False, True
      dlgAbout.ShowForm Me
      TIMER__Enable False, False
    
  End Select
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub mnuPAssignedAddActivity_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPAssignedAddActivity_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtNewActivity True, m_strSelectedProjectID, m_strSelectedTaskID
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub mnuPAssignedAddException_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPAssignedAddException_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtAddException lvAssigned
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub pvtAddException(ctlListView_a As ListView)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtAddException"
  #End If
  On Error GoTo ErrTrap
  
  Dim objListItem As CString
  Dim objActivity As CActivity
  Dim strMessage As String
  Dim strSelectedID As String
  Dim strSelectedIDs As String
  
  strMessage = ""
  strSelectedIDs = pvtGetSelectedListItems(ctlListView_a)
  While Len(strSelectedIDs) > 0
    strSelectedID = StrTok(strSelectedIDs)
    
    Set objActivity = g_objActivityList.Item(strSelectedID)
    If Not objActivity Is Nothing Then
      Set objListItem = New CString
      objListItem.Value = objActivity.Name
      If InStr(strMessage, objActivity.Name) = 0 Then
        strMessage = TokStr(strMessage, objActivity.Name, vbCrLf)
      End If
      
      g_objExceptionList.Add objListItem, objListItem.Value
    End If
  Wend
  
  If Len(strMessage) > 0 Then
    ShowMessage "Add Exception", strMessage & vbCrLf & vbCrLf & "are added to the Exception List", vbOKOnly + vbInformation
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub mnuPAssignedAddIgnore_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPAssignedAddIgnore_Click"
  #End If
  On Error GoTo ErrTrap

  pvtAddIgnore lvAssigned
  pvtRefreshAssignedActivities
  pvtRefreshTreeCounts
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub mnuPAssignedCreateRule_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPAssignedCreateRule_Click"
  #End If
  On Error GoTo ErrTrap

  pvtCreateRule m_strSelectedActivityID
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub



Private Sub mnuPAssignedCut_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPAssignedCut_Click"
  #End If
  On Error GoTo ErrTrap
  
  ASSIGNED__Cut
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub ASSIGNED__Cut()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ASSIGNED__Cut"
  #End If
  On Error GoTo ErrTrap
  
  m_strDragItemIDs = g_DDASSIGNED & g_DELIM & pvtGetSelectedListItems(lvAssigned)
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub mnuPAssignedEditNote_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPAssignedEditNote_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtAssignedEditNote
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub mnuPAssignedPaste_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPAssignedPaste_Click"
  #End If
  On Error GoTo ErrTrap
  
  ASSIGNED__Paste
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub ASSIGNED__Paste()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ASSIGNED__Paste"
  #End If
  On Error GoTo ErrTrap
  
  ASSIGNED__OLEDragDrop Nothing, True
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub mnuPAssignedRefresh_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPAssignedRefresh_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtRefreshAssignedActivities
  pvtRefreshTreeCounts
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub mnuPAssignedSelectAll_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPAssignedSelectAll_Click"
  #End If
  On Error GoTo ErrTrap
  
  ASSIGNED__SelectAll
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub ASSIGNED__SelectAll()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ASSIGNED__SelectAll"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long

  For lngI = 1 To lvAssigned.ListItems.Count
    lvAssigned.ListItems(lngI).Selected = True
  Next
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub



Private Sub mnuPAssignedSplitActivity_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPAssignedSplitActivity_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtSplitActivity m_strSelectedProjectID, m_strSelectedTaskID, m_strSelectedActivityID
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub
Private Sub mnuPDelete_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPdelete_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtDeleteProjectTask
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub mnuPProjectDetailedReport_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPProjectDetailedReport_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtProjectDetailedReport True
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub mnuPProjectSummaryReport_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPProjectSummaryReport_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtProjectSummaryReport True
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub mnuPNewProject_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPNewProject_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtNewProject
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub mnuPNewTask_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPNewTask_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtNewTask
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
  
  pvtRenameProjectTask
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub mnuPUnassignedAddException_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPUnassignedAddException_Click"
  #End If
  On Error GoTo ErrTrap

  pvtAddException lvUnassigned
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub mnuPUnassignedAddIgnore_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPUnassignedAddIgnore_Click"
  #End If
  On Error GoTo ErrTrap

  pvtAddIgnore lvUnassigned
  pvtRefreshUnassignedActivities
  pvtRefreshTreeCounts
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub pvtAddIgnore(ctlListView_a As ListView)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtAddIgnore"
  #End If
  On Error GoTo ErrTrap

  Dim objListItem As CString
  Dim objActivity As CActivity
  Dim strMessage As String
  Dim strSelectedID As String
  Dim strSelectedIDs As String
  
  strMessage = ""
  strSelectedIDs = pvtGetSelectedListItems(ctlListView_a)
  While Len(strSelectedIDs) > 0
    strSelectedID = StrTok(strSelectedIDs)
    
    Set objActivity = g_objActivityList.Item(strSelectedID)
    If Not objActivity Is Nothing Then
      Set objListItem = New CString
      objListItem.Value = objActivity.Name
      If InStr(strMessage, objActivity.Name) = 0 Then
        strMessage = TokStr(strMessage, objActivity.Name, vbCrLf)
      End If
      
      g_objIgnoreList.Add objListItem, objListItem.Value
    End If
  Wend
  
  If Len(strMessage) > 0 Then
    ShowMessage "Add Ignore", strMessage & vbCrLf & vbCrLf & "are added to the Ignore List", vbOKOnly + vbInformation
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub



Private Sub mnuPUnassignedCreateRule_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPUnassignedCreateRule_Click"
  #End If
  On Error GoTo ErrTrap

  pvtCreateRule m_strSelectedUnassignedActivityID
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub




Private Sub mnuPUnassignedCut_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPUnassignedCut_Click"
  #End If
  On Error GoTo ErrTrap
  
  UNASSIGNED__Cut
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub UNASSIGNED__Cut()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".UNASSIGNED__Cut"
  #End If
  On Error GoTo ErrTrap
  
  m_strDragItemIDs = g_DDUNASSIGNED & g_DELIM & pvtGetSelectedListItems(lvUnassigned)
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub mnuPUnassignedEditNote_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPUnassignedEditNote_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtUnassignedEditNote
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub mnuPUnassignedPaste_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPUnassignedPaste_Click"
  #End If
  On Error GoTo ErrTrap
  
  UNASSIGNED__Paste
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub UNASSIGNED__Paste()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".UNASSIGNED__Paste"
  #End If
  On Error GoTo ErrTrap
  
  UNASSIGNED__OLEDragDrop Nothing, True
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub mnuPUnassignedRefresh_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPUnassignedRefresh_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtRefreshUnassignedActivities
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub mnuPUnassignedSelectAll_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPUnassignedSelectAll_Click"
  #End If
  On Error GoTo ErrTrap
  
  UNASSIGNED__SelectAll
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub UNASSIGNED__SelectAll()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".UNASSIGNED__SelectAll"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long

  For lngI = 1 To lvUnassigned.ListItems.Count
    lvUnassigned.ListItems(lngI).Selected = True
  Next
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub mnuPUnssignedAddActivity_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPUnssignedAddActivity_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtNewActivity False, "", ""
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub mnuPUnassignedSplitActivity_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuPUnassignedSplitActivity_Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtSplitActivity "", "", m_strSelectedUnassignedActivityID
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub mnuReport_Click(Index As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuReport_Click"
  #End If
  On Error GoTo ErrTrap
  
  MENU__ReportClick Index
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub mnuTools_Click(Index As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuTools_Click"
  #End If
  On Error GoTo ErrTrap
  
  MENU__ToolsClick Index
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub mnuView_Click(Index As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".mnuView_Click"
  #End If
  On Error GoTo ErrTrap
  
  MENU__ViewClick Index
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub MENU__ViewClick(intIndex_a As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".MENU__ViewClick"
  #End If
  On Error GoTo ErrTrap
  
  Select Case intIndex_a
    Case m_VIEWMENU_HIDE
      FormHide
      
  End Select
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub MENU__ToolsClick(intIndex_a As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".MENU__ToolsClick"
  #End If
  On Error GoTo ErrTrap
  
  Select Case intIndex_a
    Case m_TOOLSMENU_OPTIONS
      TIMER__Disable False, True
      If frmOptions.ShowForm() Then
        pvtControlsEnable False, False, False
        pvtRefreshAssignedActivities
        pvtRefreshUnassignedActivities
        pvtRefreshTreeCounts
      End If
      TIMER__Enable False, False
      
    Case m_TOOLSMENU_EXCEPTIONLIST
      TIMER__Disable False, True
      frmEditList.ShowForm "Exception List", g_objExceptionList, "", Nothing, False
      TIMER__Enable False, False
    
    Case m_TOOLSMENU_IGNORELIST
      TIMER__Disable False, True
      frmEditList.ShowForm "Ignore List", g_objIgnoreList, "", Nothing, False
      TIMER__Enable False, False
      pvtRefreshAssignedActivities
      pvtRefreshUnassignedActivities
      pvtRefreshTreeCounts
      
    Case m_TOOLSMENU_IDLEACTIVITYLIST
      TIMER__Disable False, True
      frmEditList.ShowForm "Activity Type List", g_objIdleActivityList, "", Nothing, True
      TIMER__Enable False, False
      
    Case m_TOOLSMENU_ACTIVITYCATEGORYLIST
      TIMER__Disable False, True
      frmEditList.ShowForm "Activity Category List", g_objActivityCategoryList, "Sub Category List", g_objActivitySubCategoryList, True
      TIMER__Enable False, False
      
    Case m_TOOLSMENU_RUNACTIVITYRULES
      pvtRunRules
    
    Case m_TOOLSMENU_EDITACTIVITYRULES
      pvtEditRules
      
  End Select
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub sbStatusBar_PanelDblClick(ByVal Panel As MSComctlLib.Panel)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".sbStatusBar_PanelClick"
  #End If
  On Error GoTo ErrTrap
  
  STATUSBAR__DblClick
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub STATUSBAR__DblClick()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".STATUSBAR__DblClick"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long
  Dim objParent As CString
  Dim strMessage As String
  Dim strMessagePrefix As String
  
  If m_objActivityHistory.Count > 0 Then
    strMessagePrefix = "Latest " & m_objActivityHistory.Count & " historical Activities for:" & vbCrLf & vbCrLf
    For lngI = m_objActivityHistory.Count To 1 Step -1
      Set objParent = m_objActivityHistory.Item(lngI)
      
      strMessage = TokStr(strMessage, m_objActivityHistory.Count - lngI + 1 & ". " & objParent.Value, vbCrLf)
    Next
    
    strMessagePrefix = strMessagePrefix & objParent.Value & vbCrLf & vbCrLf
  Else
    strMessage = "No history is available."
  End If
  
  ShowMessage "Activity History", strMessagePrefix & strMessage, vbOKOnly + vbInformation
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub



Private Sub tb_ButtonClick(ByVal Button As MSComctlLib.Button)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".tb_ButtonClick"
  #End If
  On Error GoTo ErrTrap
  
  TOOLBAR__ButtonClick Button
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub TOOLBAR__ButtonClick(ByVal ctlButton_a As MSComctlLib.Button)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TOOLBAR__ButtonClick"
  #End If
  On Error GoTo ErrTrap
  
  Select Case ctlButton_a.Key
    'Case m_TOOLBAR_GO
    '  TIMER__Enable False, False
    
    'Case m_TOOLBAR_STOP
    '  TIMER__Disable False, True
      
    Case m_TOOLBAR_INACTIVITY
      TIMER__InactivityTest True

    Case m_TOOLBAR_EXPANDTREE
      pvtExpandTree
    
    Case m_TOOLBAR_NEWPROJECT
      pvtNewProject
    
    Case m_TOOLBAR_NEWTASK
      pvtNewTask
      
    Case m_TOOLBAR_NEWACTIVITY
      pvtNewActivity True, m_strSelectedProjectID, m_strSelectedTaskID
      
    Case m_TOOLBAR_RUNRULES
      pvtRunRules
    
    Case m_TOOLBAR_EDITRULES
      pvtEditRules
      
    Case m_TOOLBAR_BACK
      pvtPreviousPeriod
    
    Case m_TOOLBAR_FORWARD
      pvtNextPeriod
      
  End Select
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub tmr_Timer()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".tmr_Timer"
  #End If
  On Error GoTo ErrTrap
  
  TIMER__Process
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub TIMER__Process()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TIMER__Process"
  #End If
  On Error GoTo ErrTrap

  If Not g_blnTimerEnabledOverride Then
    If m_blnTimerWindowTrackingEnabled Then
      If Not m_blnTimerWindowTrackingBusy Then
        m_blnTimerWindowTrackingBusy = True
        If WindowTimerProcess() Then
          pvtRefreshAssignedActivities
          pvtRefreshUnassignedActivities
          pvtRefreshTreeCounts
        End If
        m_blnTimerWindowTrackingBusy = False
      End If
    End If
    
    If m_blnTimerWindowTrackingEnabled And g_APPDEMO And g_APPDEMOSIMULATEALTTAB Then
      TIMER__SimulateAltTab
    End If
    
    TIMER__AutoSave
    
    If m_blnTimerInactivityEnabled Then
      TIMER__InactivityTest False
    End If
  End If
  Exit Sub
  
ErrTrap:
  fc.LogError
  m_blnTimerWindowTrackingBusy = False 'reinvestigate later if timer raises an error and the timer is still enabled during the error display, we might get a loop of errors
  fc.RaiseError
End Sub


Private Sub TIMER__InactivityTest(blnForceInactivity_a As Boolean)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TIMER__InactivityTest"
  #End If
  On Error GoTo ErrTrap

  Dim intResult As Integer
  Dim lngResult As Long
  Dim lngKey As Long
  Dim lpPoint As POINTAPI
  
  'activity checking
  If blnForceInactivity_a Then
    m_dblInactivitySeconds = g_lngInactivityInSeconds
    m_dblReInactivitySeconds = 0
    TIMER__Disable True, True
    m_blnActivity = False
  Else
    For lngKey = 0 To 255
      intResult = GetAsyncKeyState(lngKey)
      If intResult <> 0 And m_dblReInactivitySeconds >= g_REINACTIVYTDELAY Then
        m_dblInactivitySeconds = 0
      End If
      
      lngResult = GetCursorPos(lpPoint)
      If (lpPoint.x <> m_lngOldMouseX Or lpPoint.y <> m_lngOldMouseY) And m_dblReInactivitySeconds >= g_REINACTIVYTDELAY Then
        m_dblInactivitySeconds = 0
      End If
      
      m_lngOldMouseX = lpPoint.x
      m_lngOldMouseY = lpPoint.y
      
      DoEvents
    Next
    
    If m_blnShowActivityDialog Then
      m_dblInactivitySeconds = 0
    End If
    
    m_dblInactivitySeconds = m_dblInactivitySeconds + 1
    m_dblReInactivitySeconds = m_dblReInactivitySeconds + 1
    m_lngWarningBubbleCountdown = m_lngWarningBubbleCountdown - 1
    
    If m_blnActivity Then
      If m_dblInactivitySeconds >= g_lngInactivityInSeconds Then
        TIMER__Disable True, True
        m_blnActivity = False
      End If
    Else
      If m_dblInactivitySeconds < g_lngInactivityInSeconds Then
        m_blnActivity = TIMER__Enable(True, False)
        If Not m_blnActivity Then
          m_dblInactivitySeconds = g_lngInactivityInSeconds
          m_dblReInactivitySeconds = 0
        End If
      End If
    End If
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub TREE__NodeClick(ByVal ctlNode_a As MSComctlLib.Node)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TREE__NodeClick"
  #End If
  On Error GoTo ErrTrap

  Dim strNodeKey As String
  Dim strParentNodeKey As String

  If Not m_blnBusy Then
    m_blnBusy = True
  
    strNodeKey = ctlNode_a.Key
    If Not ctlNode_a.Parent Is Nothing Then
      strParentNodeKey = ctlNode_a.Parent.Key
    End If
    TREE__NodeSelect strParentNodeKey, strNodeKey
    
    m_blnBusy = False
  End If
  Exit Sub
  
ErrTrap:
  fc.LogError
  m_blnBusy = False
  fc.RaiseError
End Sub


Private Sub TREE__NodeSelect(strParentNodeKey_a As String, strNodeKey_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TREE__NodeSelect"
  #End If
  On Error GoTo ErrTrap

  m_blnPersonalProject = False
  If strNodeKey_a = g_PGPROJECTKEY Or strNodeKey_a = g_PGPERSONALPROJECTKEY Then
    m_blnSelectedProjectRoot = True
    m_strSelectedProjectID = ""
    m_strSelectedTaskID = ""
    m_strSelectedActivityID = ""
    m_blnPersonalProject = strNodeKey_a = g_PGPERSONALPROJECTKEY
  Else
    m_blnSelectedProjectRoot = False
    If Left$(strNodeKey_a, 3) = g_PRJPREFIX Then
      'selected a project
      m_strSelectedProjectID = strNodeKey_a
      m_strSelectedTaskID = ""
      m_strSelectedActivityID = ""
    Else
      'selected a task
      m_strSelectedProjectID = strParentNodeKey_a
      m_strSelectedTaskID = strNodeKey_a
      m_strSelectedActivityID = ""
    End If
  End If
  pvtControlsEnable True, False, False
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub tsAssigned_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".tsAssigned_Click"
  #End If
  On Error GoTo ErrTrap

  pvtRefreshAssignedActivities
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub tsUnassigned_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".tsUnassigned_Click"
  #End If
  On Error GoTo ErrTrap

  pvtRefreshUnassignedActivities
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub tv_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".tv_Click"
  #End If
  On Error GoTo ErrTrap
  
  TREE__Click
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub TREE__Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TREE__Click"
  #End If
  On Error GoTo ErrTrap
  
  pvtControlsEnable True, False, False
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub TREE__OLEDragDrop(objData_a As MSComctlLib.DataObject, blnPaste_a As Boolean)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TREE__OLEDragDrop"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnContinue As Boolean
  Dim objNode As Object
  Dim objTask As CTask
  Dim objActivity As CActivity
  Dim strDragItemID As String
  Dim strDragItemIDs As String
  
  If blnPaste_a Then
    blnContinue = Not m_blnLVBusy And Not m_blnTimerWindowTrackingBusy
    Set objNode = tv.SelectedItem
  Else
    blnContinue = objData_a.GetFormat(vbCFText)
    Set objNode = tv.DropHighlight
  End If
  
  If objNode Is Nothing Then blnContinue = False
  
  If blnContinue Then
    'dragging from assigned or unassigned activities
    If DragDropTest(m_strDragItemIDs, g_DDASSIGNED) Or DragDropTest(m_strDragItemIDs, g_DDUNASSIGNED) Then
      If Left$(objNode.Key, 3) = g_TSKPREFIX Then
        If Len(m_strDragItemIDs) > 0 Then
          strDragItemIDs = m_strDragItemIDs
          StrTok strDragItemIDs
          While Len(strDragItemIDs) > 0
            strDragItemID = StrTok(strDragItemIDs)
  
            Set objActivity = g_objActivityList.Item(strDragItemID)
            objActivity.ProjectID = objNode.Parent.Key
            objActivity.TaskID = objNode.Key
          Wend
  
          pvtRefreshAssignedActivities
          If DragDropTest(m_strDragItemIDs, g_DDUNASSIGNED) Then
            pvtRefreshUnassignedActivities
          End If
          pvtRefreshTreeCounts
        End If
      Else
        fc.RaiseError g_ERRNOTASKSELECTED
      End If
    End If
    
'    If DragDropTest(m_strDragItemIDs, g_DDTASK) And Not blnPaste_a Then 'are we dragging a task?
'      strDragItemID = m_strDragItemIDs
'      StrTok strDragItemID
'      Set objTask = g_objTaskList.Item(strDragItemID)
'      If Left$(objNode.Key, 3) = g_PRJPREFIX Then 'are we dragging it onto a project?
'        If Len(TaskGetIDByName(objNode.Key, objTask.TaskName)) > 0 Then
'          fc.RaiseError g_ERRTASKNAMEEXISTS
'        Else
'          objTask.ProjectID = objNode.Key
'          pvtRefreshProjectsTasks False
'          pvtRefreshTreeCounts
'          tv.Nodes(objTask.TaskID).EnsureVisible
'        End If
'      Else
'        fc.RaiseError g_ERRDRAGTASKMUSTBEONPROJECT
'      End If
'    End If

    Set objNode = Nothing
    m_strDragItemIDs = ""
  End If
  Set tv.DropHighlight = Nothing
  Exit Sub
  
ErrTrap:
  fc.LogError
  Set tv.DropHighlight = Nothing
  fc.RaiseError
  Resume
End Sub


Private Sub TREE__OLEDragOver(sinX_a As Single, sinY_a As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TREE__OLEDragOver"
  #End If
  On Error GoTo ErrTrap
  
  Set tv.DropHighlight = tv.HitTest(sinX_a, sinY_a)
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub ASSIGNED__OLEDragOver(objData_a As MSComctlLib.DataObject, sinX_a As Single, sinY_a As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ASSIGNED__OLEDragOver"
  #End If
  On Error GoTo ErrTrap
  
  If DragDropTest(m_strDragItemIDs, g_DDUNASSIGNED) And Len(m_strDragItemIDs) Then 'are we dragging an activity?
    Set lvAssigned.DropHighlight = lvAssigned.HitTest(sinX_a, sinY_a)
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub UNASSIGNED__OLEDragOver(objData_a As MSComctlLib.DataObject, sinX_a As Single, sinY_a As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".UNASSIGNED__OLEDragOver"
  #End If
  On Error GoTo ErrTrap
  
  If DragDropTest(m_strDragItemIDs, g_DDASSIGNED) And Len(m_strDragItemIDs) Then 'are we dragging an activity?
    Set lvUnassigned.DropHighlight = lvUnassigned.HitTest(sinX_a, sinY_a)
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub tv_KeyDown(KeyCode As Integer, Shift As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".tv_KeyDown"
  #End If
  On Error GoTo ErrTrap
  
  TREE__KeyDown KeyCode, Shift
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub TREE__KeyDown(intKeyCode_a As Integer, intShift_a As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TREE__KeyDown"
  #End If
  On Error GoTo ErrTrap
  
  If Not m_blnBusy Then
    m_blnBusy = True
    
    If intKeyCode_a = Asc("X") And intShift_a = vbCtrlMask Then
      m_strDragItemIDs = g_DDTASK & g_DELIM & m_strSelectedTaskID
    End If
  
    If intKeyCode_a = Asc("V") And intShift_a = vbCtrlMask Then
      TREE__OLEDragDrop Nothing, True
    End If
    
    m_blnBusy = False
  End If
  Exit Sub
  
ErrTrap:
  fc.LogError
  m_blnBusy = False
  fc.RaiseError
End Sub


Private Sub tv_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".tv_MouseDown"
  #End If
  On Error GoTo ErrTrap
  
  TREE__MouseDown Button, x, y
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub TREE__MouseDown(intButton_a As Integer, sinX_a As Single, sinY_a As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TREE__MouseDown"
  #End If
  On Error GoTo ErrTrap
  
  Dim objNode As Object
  Dim strNodeKey As String
  Dim strParentNodeKey As String
  
  If Not m_blnBusy Then
    m_blnBusy = True
  
    If intButton_a = vbLeftButton Then
    
      'force the dragged node to be selected
      Set objNode = tv.HitTest(sinX_a, sinY_a)
      If Not objNode Is Nothing Then
        strNodeKey = objNode.Key
        If Not objNode.Parent Is Nothing Then
          strParentNodeKey = objNode.Parent.Key
        End If
        TREE__NodeSelect strParentNodeKey, strNodeKey
      End If
  
    End If
    
    If intButton_a = vbRightButton Then
      pvtControlsEnable True, False, False
      PopupMenu mnuPopup, , sinX_a - 300, sinY_a + 300
    End If
  
    m_blnBusy = False
  End If
  Exit Sub
  
ErrTrap:
  fc.LogError
  m_blnBusy = False
  fc.RaiseError
End Sub


Private Sub tv_NodeClick(ByVal Node As MSComctlLib.Node)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".tv_NodeClick"
  #End If
  On Error GoTo ErrTrap

  TREE__NodeClick Node
  pvtRefreshAssignedActivities
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub tv_OLEDragDrop(Data As MSComctlLib.DataObject, Effect As Long, Button As Integer, Shift As Integer, x As Single, y As Single)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".tv_OLEDragDrop"
  #End If
  On Error GoTo ErrTrap
  
  TREE__OLEDragDrop Data, False
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub tv_OLEDragOver(Data As MSComctlLib.DataObject, Effect As Long, Button As Integer, Shift As Integer, x As Single, y As Single, State As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".tv_OLEDragOver"
  #End If
  On Error GoTo ErrTrap
  
  TREE__OLEDragOver x, y
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


'Private Sub tv_OLEStartDrag(Data As MSComctlLib.DataObject, AllowedEffects As Long)
'  #If optDEBUGFC Then
'    Dim fc As New CFunctionContext
'    fc.Procedure = g_COMPONENT & "." & m_NAME & ".tv_OLEStartDrag"
'  #End If
'  On Error GoTo ErrTrap
'
'  TREE__OLEStartDrag Data
'  Exit Sub
'
'ErrTrap:
'  fc.DisplayError
'End Sub


'Private Sub TREE__OLEStartDrag(objData_a As MSComctlLib.DataObject)
'  #If optDEBUGFC Then
'    Dim fc As New CFunctionContext
'    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TREE__OLEStartDrag"
'  #End If
'  On Error GoTo ErrTrap
'
'  m_strDragItemIDs = g_DDTASK & g_DELIM & m_strSelectedTaskID
'  Exit Sub
'
'ErrTrap:
'  fc.RaiseError
'End Sub



