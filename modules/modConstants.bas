Attribute VB_Name = "modConstants"
Option Explicit

Private Const m_NAME = "modConstants"

'developed by:
' Julian Cassin, Francis Weston, Mikael Bos

'application constants
Public Const g_COMPONENT = "TimeRunner Professional"
Public Const g_APPVERSION = "1.0.3"

Public Const g_APPEXPIRYDAYS = 180 'full app expiry days
Public Const g_APPEXPIRYWARNINGDAYS = 30 'full app expiray day warning

Public Const g_LICENCERUNNER = False 'true if in licencerunner mode, false for timerunner mode

'FULL VERSION
#If optDemo = 0 Then
  Public Const g_APPNAME = g_COMPONENT
  Public Const g_APPDEMO = False
#End If

'DEMO
#If optDemo = 1 Then
  Public Const g_APPNAME = g_COMPONENT & " Demo"
  Public Const g_APPDEMO = True
#End If

Public Const g_APPDEMOEXPIRYDAYS = 60 'only applies to demo versions
Public Const g_APPDEMOSIMULATEALTTAB = False 'simulate alt tabbing (for test/demo purposes)
'END OF DEMO

'config file
Public Const g_SYSAPPNAMECONFIG = "timerunner.cfg"

'about box constants
Public Const g_APPDESCRIPTION = "Build 0035:25/03/2011"
Public Const g_APPDISCLAIMER = "Copyright © 2010-2011 MBE. All Rights Reserved."

Public Const g_SYSTRAYMSG = g_APPNAME

'commandline parameters
Public Const g_CMDLOGSQL = "LOGSQL"
Public Const g_CMDPROFILE = "PROFILE"

'wizard defaults
Public Const g_DEFWIZARDPROJECT = "Miscellaneous"
Public Const g_DEFWIZARDTASK = "Notes"
Public Const g_DEFWIZARDRULE = "*notepad*"

'internal preset
Public Const g_WARNINGBUBBLEFREQUENCYINSECONDS = 1800 'how frequent the inactivity warning bubble is displayed if not actioned upon
Public Const g_ENCRYPTIONSEED = 888 'lucky 8?
Public Const g_REINACTIVYTDELAY = 2 'how many seconds after reinactivity the inactivitiy checks will commence again (can't be 0)
Public Const g_DEFAULTINACTIVITYSLEEPPERIOD = 30 'how many seconds the inactivity dialog can show before sleeping again
Public Const g_MAXDISPLAYEDPARENTS = 3 'maximum displayed parent activities (activity history)
Public Const g_DEFAULTUSER = "default" 'default username for user settings if they didn't put in a user
Public Const g_CATEGORYDELIM = "|"

'settings
Public Const g_SETAUTOSAVEPERIODINMINUTES = "AUTOSAVEPERIODINMINUTES"
Public Const g_SETINACTIVITYINSECONDS = "INACTIVITYINSECONDS"
Public Const g_SETTIMEBLOCKINMINUTES = "TIMEBLOCKINMINUTES"
Public Const g_SETSHORTDURATION = "SHORTDURATION"
Public Const g_SETSPLITTERPOSITION = "SPLITTERPOSITION"
Public Const g_SETREPORTTOOL = "REPORTTOOL"
Public Const g_SETENCRYPTEDDATA = "ENCRYPTEDDATA"
Public Const g_SETCOMPANYNAME = "COMPANYNAME"
Public Const g_SETUSERNAME = "USERNAME"
Public Const g_SETAUTOMATICRULES = "AUTOMATICRULES"
Public Const g_SETTRACKEDWINDOWHISTORY = "TRACKEDWINDOWHISTORY"
Public Const g_SETHIDETIMERUNNER = "HIDETIMERUNNER"
Public Const g_SETHIDEEXITBUTTON = "HIDEEXITBUTTON"
Public Const g_SETENABLESTARTSTOP = "ENABLESTARTSTOP"
Public Const g_SETPROJECTSTITLE = "PROJECTSTITLE"
Public Const g_SETTASKTITLE = "TASKTITLE"
Public Const g_SETMAXINACTIVITYTIMEFRAMEINSECONDS = "MAXINACTIVITYTIMEINSECONDS"
Public Const g_SETSYNCLOCATION = "SYNCLOCATION"
Public Const g_SETHIDEWIZARD = "HIDEWIZARD"

'setting defaults, minimums and maximums
Public Const g_DEFENCRYPTEDDATA = True
Public Const g_DEFIDLEACTIVITYOPTIONS = "Other"
Public Const g_DEFTRACKEDWINDOWHISTORY = 1000 'default maximum number of window-switches

Public Const g_DEFAUTOSAVEPERIODINMINUTES = 2
Public Const g_MINAUTOSAVEPERIODINMINUTES = 2

Public Const g_MININACTIVITYPERIODINSECONDS = 5 'in seconds
Public Const g_MAXINACTIVITYPERIODINSECONDS = 3600 'in seconds
Public Const g_DEFINACTIVITYPERIODINSECONDS = 300 'in seconds

Public Const g_MINSHORTDURATIONINSECONDS = 0 'in seconds
Public Const g_MAXSHORTDURATIONINSECONDS = 3600 'in seconds
Public Const g_DEFSHORTDURATIONINSECONDS = 10 'in seconds

Public Const g_MINTIMEBLOCKUNITINMINUTES = 1 'minutes in a timeblock (60 = 1 hour)
Public Const g_MAXTIMEBLOCKUNITINMINUTES = 60 'minutes in a timeblock (60 = 1 hour)
Public Const g_DEFTIMEBLOCKUNITINMINUTES = 30 'minutes in a timeblock (60 = 1 hour)

Public Const g_MINMAXACTIVITYTIMEFRAMEINSECONDS = 3600
Public Const g_MAXMAXACTIVITYTIMEFRAMEINSECONDS = 86400
Public Const g_DEFMAXACTIVITYTIMEFRAMEINSECONDS = 86400 'note 86400 is 24 hours (in seconds)

Public Const g_DEFPROJECTSTITLE = "Projects"
Public Const g_DEFPROJECTTITLE = "Project"
Public Const g_DEFTASKSTITLE = "Tasks"
Public Const g_DEFTASKTITLE = "Task"

'file extensions
Public Const g_FILEEXTLOG = ".log"
Public Const g_FILEEXTXML = ".xml"
Public Const g_FILEEXTBAK = ".bak"
Public Const g_FILEXTCFG = ".cfg"
Public Const g_FILEEXTHTML = ".html"

'form modes
Public Const g_FORMADD = 1
Public Const g_FORMEDIT = 2

'xml file types
Public Const g_FTENCRYPTED = 1
Public Const g_FTMETADATA = 2
Public Const g_FTPROJECTEXPORTDATA = 3
Public Const g_FTREPORTDATA = 4
Public Const g_FTLISTDATA = 5
Public Const g_FTRULEDATA = 6
Public Const g_FTPROJECTDATA = 7
Public Const g_FTACTIVITYDATA = 8
Public Const g_FTMANAGEDPROJECTDATA = 9

'encryption types
Public Const g_ET1 = 1 'deprecated (doesn't handle accented characters)
Public Const g_ET2 = 2

'booleans
Public Const g_TRUE = "TRUE"
Public Const g_FALSE = "FALSE"

'exit form buttons
Public Const g_EXITHIDETOSYSTEMTRAY = 1
Public Const g_EXITEXITBUTTON = 2
Public Const g_EXITCANCELBUTTON = 3

'reports
Public Const g_REPPROJECTDETAILEDREPORTTITLE = g_APPNAME & " Project Detailed Report"
Public Const g_REPPROJECTDETAILEDREPORT = "<?xml-stylesheet type=""text/xsl"" href=""stylesheet/tr_reports_detailed_stylesheet.xsl""?>"

Public Const g_REPPROJECTSUMMARYREPORTTITLE = g_APPNAME & " Project Summary Report"
Public Const g_REPPROJECTSUMMARYREPORT = "<?xml-stylesheet type=""text/xsl"" href=""stylesheet/tr_reports_summary_stylesheet.xsl""?>"

'project groups
Public Const g_PGPROJECTKEY = "Projects"
Public Const g_PGPERSONALPROJECTKEY = "PersonalProjects"

'prefixes
Public Const g_WINPREFIX = "WIN" 'window (note: window id's are temporary within a session)
Public Const g_ACTPREFIX = "ACT" 'activity
Public Const g_PRJPREFIX = "PRJ" 'project
Public Const g_TSKPREFIX = "TSK" 'task
Public Const g_TBPREFIX = "TB" 'timeblock
Public Const g_RULPREFIX = "RUL" 'rule
Public Const g_KEYPREFIX = "KEY" 'session key prefix (temporary for the session)

'drag drop prefixes
Public Const g_DDASSIGNED = "ASSIGNED"
Public Const g_DDUNASSIGNED = "UNASSIGNED"
Public Const g_DDTASK = "TASK"

'characters
Public Const g_CHARNULL = 0
Public Const g_CHARCR = 13
Public Const g_CHARDELIM = 15
Public Const g_CHARQUOTE = 34
Public Const g_DELIM = "¤"

'error messages
Public Const g_ERRALREADYRUNNING = g_APPNAME & " is already running, perhaps it's in the Windows System Tray."
Public Const g_ERRCANNOTHAVENODURATION = "Cannot have a zero duration."
Public Const g_ERRDURATIONCANNOTSPANPERIODS = "A duration cannot span to the next week."
Public Const g_ERRDATABACKUPRESTORED = "Data backup restored."
Public Const g_ERRDRAGACTIVITYMUSTBEONTASK = "Activities can only be dragged onto %TASKS%."
Public Const g_ERRDRAGTASKMUSTBEONPROJECT = "%TASKS% can only be dragged onto %PROJECTS%."
Public Const g_ERRINVALIDDATE = "Invalid date."
Public Const g_ERRNOPROJECTSELECTED = "No %PROJECT% Selected."
Public Const g_ERRNOPROJECTSTOSHOW = "No %PROJECTS% to Show."
Public Const g_ERRNOTASKSELECTED = "No %TASK% Selected."
Public Const g_ERRNOACTIVITYSELECTED = "No Activity Selected."
Public Const g_ERRNOCATEGORYSUBCATEGORY = "No Category and Subcategory Selected."
Public Const g_ERRNOTIMPLEMENTED = "Not implemented."
Public Const g_ERRPROJECTNAMEEXISTS = "A %PROJECT% already exists with that name."
Public Const g_ERRTASKNAMEEXISTS = "A %TASK% already exists with that name for the selected %PROJECT%."
Public Const g_ERRTASKSCANNOTBEMOVEDBETWEENPROJ = "%TASKS% cannot be moved between %PROJECTS%."

'mandatory messages
Public Const g_ERRRULEREQUIRED = "A Rule must be entered."
Public Const g_ERRPROJECTREQUIRED = "A %PROJECT% must be chosen."
Public Const g_ERRTASKREQUIRED = "A %TASK% must be chosen."
Public Const g_ERRMANDATORYLIST = "There must be at least 1 item in the list."
Public Const g_ERRINACTIVITYINSECONDS = "Inactivity Period must be between 5 and 3600 Seconds."
Public Const g_ERRSHORTDURATIONINSECONDS = "Short Duration Period must be between 0 and 3600 Seconds."
Public Const g_ERRMAXINACTIVITYTIMEFRAMEINHOURS = "Maximum Inactivity Timeframe must be between 1 and 24 Hours."
Public Const g_ERRTIMEBLOCKUNITINMINUTES = "Time Block Size must be between 1 and 60 Minutes."

