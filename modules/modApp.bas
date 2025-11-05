Attribute VB_Name = "modApp"
Option Explicit

Private Const m_NAME = "modApp"

Public g_strAppName As String
Public g_lngExpiryDays As Long

Public g_blnDisallowMaximize As Boolean 'disallow maximize when the idle dialog is showing

Private m_lngNextID As Long
Private m_lngNextIDSession As Long 'IDs which are only relavent within the session

'setting values
Public g_blnEncryptData As Boolean
Public g_blnAutomaticRules As Boolean
Public g_blnHideTimeRunner As Boolean
Public g_lngAutoSavePeriodInMinutes As Long
Public g_lngInactivityInSeconds As Long
Public g_lngTimeBlockUnitInMinutes As Long
Public g_lngMaxTrackedWindowHistory As Long
Public g_lngShortDuration As Long
Public g_strReportTool As String
Public g_blnHideExitButton As Boolean
Public g_blnEnableStartStop As Boolean
Public g_strProjectsTitle As String
Public g_strProjectTitle As String
Public g_strTasksTitle As String
Public g_strTaskTitle As String
Public g_lngMaxInactivityTimeframeInSeconds As Long
Public g_strSyncLocation As String

Public g_strCurrentActivityWeek As String
Public g_strSelectedActivityWeek As String

Public g_lngSplitterSize As Long

Public g_strCompanyName As String
Public g_strUserName As String

Public Const g_HKEY_CURRENT_USER = &H80000001
Public Const g_REG_SZ As Long = 1

Public g_objProjectList As New CCollection
Public g_objTaskList As New CCollection
Public g_objActivityList As New CCollection 'window list of all windows within projects
Public g_objProcessList As New CCollection 'process list (for licence runner)

Public g_objRuleList As New CCollection

Public g_objExceptionList As New CCollection 'exception list of apps that never change captions - and therefore should always be placed in the unassigned
Public g_objIgnoreList As New CCollection 'list of windows not to display tracking info of
Public g_objIdleActivityList As New CCollection 'list of idle activity descriptions
Public g_objActivityCategoryList As New CCollection 'list of activity categories
Public g_objActivitySubCategoryList As New CCollection 'list of activity subcategories

Public g_objParentHistory As New CCollection 'list of windows from earliest to latest

Public g_blnTimerEnabledOverride As Boolean 'force disabling of timer for dialogs (ie: error dialog), except the inactivity test

Public Function ActivityIDSuppressPrefix(strActivityID_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ActivityIDSuppressPrefix"
  #End If
  On Error GoTo ErrTrap
  
  Dim strResult As String
  
  strResult = strActivityID_a
  If Left$(strResult, Len(g_ACTPREFIX)) = g_ACTPREFIX Then
    strResult = Right$(strResult, Len(strResult) - Len(g_ACTPREFIX))
  End If
  
  ActivityIDSuppressPrefix = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function


Public Function cbln(str_a As String) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cbln"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnResult As Boolean
  
  blnResult = False
  Select Case UCase$(str_a)
    Case "TRUE", "YES", "T", "Y"
      blnResult = True
  End Select
  
  cbln = blnResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Public Sub ChangeActivityWeek(strNewActivityWeek_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ChangeActivityWeek"
  #End If
  On Error GoTo ErrTrap
  
  SaveAllData True, False, False
  g_strSelectedActivityWeek = strNewActivityWeek_a
  LoadAllData False, True, False, False
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Public Function IDGetNextProject() As Long
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".IDGetNextProject"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngResult As Long
  
  lngResult = m_lngNextID
  m_lngNextID = m_lngNextID + 1
  
  IDGetNextProject = lngResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Public Function IDGetNextValue() As Long
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".IDGetNextValue"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngResult As Long
  
  lngResult = m_lngNextID
  
  IDGetNextValue = lngResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function


Public Sub IDSetNextValue(lngValue_a As Long)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".IDSetNextValue"
  #End If
  On Error GoTo ErrTrap
  
  m_lngNextID = lngValue_a
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Public Function IDGetNextActivity() As Long
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".IDGetNextActivity"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngResult As Long
  
  lngResult = m_lngNextID
  m_lngNextID = m_lngNextID + 1
  
  IDGetNextActivity = lngResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
Public Function IDGetNextTask() As Long
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".IDGetNextTask"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngResult As Long
  
  lngResult = m_lngNextID
  m_lngNextID = m_lngNextID + 1
  
  IDGetNextTask = lngResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
'temporary IDs kept for session only
Public Function IDGetNextTemp() As Long
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".IDGetNextTemp"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngResult As Long
  
  lngResult = m_lngNextIDSession
  m_lngNextIDSession = m_lngNextIDSession + 1
  
  IDGetNextTemp = lngResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Public Sub AppInitialise()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".AppInitialise"
  #End If
  On Error GoTo ErrTrap
  
  Dim strTemp As String
  
  DebugStart Command
  
  g_objActivityList.Dictionary = True
  g_objProcessList.Dictionary = True
  g_objWindowList.Dictionary = True
  g_objExceptionList.Dictionary = True
  g_objIgnoreList.Dictionary = True
  g_objRuleList.Dictionary = True
  
  g_strCompanyName = OptionSystemLoad(g_SETCOMPANYNAME)
  g_strUserName = OptionSystemLoad(g_SETUSERNAME)
  
  g_strCurrentActivityWeek = PeriodIDGet(DateSystem())
  g_strSelectedActivityWeek = g_strCurrentActivityWeek
  
  g_lngAutoSavePeriodInMinutes = Val(OptionSystemLoad(g_SETAUTOSAVEPERIODINMINUTES))
  g_lngInactivityInSeconds = Val(OptionSystemLoad(g_SETINACTIVITYINSECONDS))
  g_lngTimeBlockUnitInMinutes = Val(OptionSystemLoad(g_SETTIMEBLOCKINMINUTES))
  g_lngMaxTrackedWindowHistory = Val(OptionSystemLoad(g_SETTRACKEDWINDOWHISTORY))
  g_lngShortDuration = Val(OptionSystemLoad(g_SETSHORTDURATION))
  g_strReportTool = OptionSystemLoad(g_SETREPORTTOOL)
  If g_APPDEMO Then
    g_blnEncryptData = cbln(OptionSystemLoad(g_SETENCRYPTEDDATA))
  Else
    g_blnEncryptData = True
  End If
  g_blnAutomaticRules = cbln(OptionSystemLoad(g_SETAUTOMATICRULES))
  g_blnHideTimeRunner = cbln(OptionSystemLoad(g_SETHIDETIMERUNNER))
  g_blnHideExitButton = cbln(OptionSystemLoad(g_SETHIDEEXITBUTTON))
  g_blnEnableStartStop = cbln(OptionSystemLoad(g_SETENABLESTARTSTOP))
  
  strTemp = OptionSystemLoad(g_SETPROJECTSTITLE)
  g_strProjectsTitle = StrTok(strTemp, ",")
  g_strProjectTitle = StrTok(strTemp, ",")
  strTemp = OptionSystemLoad(g_SETTASKTITLE)
  g_strTasksTitle = StrTok(strTemp, ",")
  g_strTaskTitle = StrTok(strTemp, ",")
  g_lngMaxInactivityTimeframeInSeconds = Val(OptionSystemLoad(g_SETMAXINACTIVITYTIMEFRAMEINSECONDS))
  g_strSyncLocation = OptionSystemLoad(g_SETSYNCLOCATION)
  
  If Len(g_strProjectsTitle) = 0 Then g_strProjectsTitle = g_DEFPROJECTSTITLE
  If Len(g_strProjectTitle) = 0 Then g_strProjectTitle = g_DEFPROJECTTITLE
  If Len(g_strTasksTitle) = 0 Then g_strTasksTitle = g_DEFTASKSTITLE
  If Len(g_strTaskTitle) = 0 Then g_strTaskTitle = g_DEFTASKTITLE
  If g_lngAutoSavePeriodInMinutes < g_MINAUTOSAVEPERIODINMINUTES Then g_lngAutoSavePeriodInMinutes = g_DEFAUTOSAVEPERIODINMINUTES
  If g_lngInactivityInSeconds < g_MININACTIVITYPERIODINSECONDS Then g_lngInactivityInSeconds = g_DEFINACTIVITYPERIODINSECONDS
  If g_lngShortDuration < g_MINSHORTDURATIONINSECONDS Then g_lngShortDuration = g_DEFSHORTDURATIONINSECONDS
  If g_lngTimeBlockUnitInMinutes < g_MINTIMEBLOCKUNITINMINUTES Then g_lngTimeBlockUnitInMinutes = g_DEFTIMEBLOCKUNITINMINUTES
  If g_lngMaxInactivityTimeframeInSeconds <= 0 Then g_lngMaxInactivityTimeframeInSeconds = g_DEFMAXACTIVITYTIMEFRAMEINSECONDS
  If g_lngMaxInactivityTimeframeInSeconds > g_DEFMAXACTIVITYTIMEFRAMEINSECONDS Then g_lngMaxInactivityTimeframeInSeconds = g_DEFMAXACTIVITYTIMEFRAMEINSECONDS
  
  g_blnTimerEnabledOverride = False
  
  m_lngNextID = 1
  m_lngNextIDSession = 1
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
'return the week number based on monday being the first day of the week
Public Function PeriodIDGet(lngDate_a As Long) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".PeriodIDGet"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnFound As Boolean
  Dim lngFirstMonday As Long
  Dim strResult As String
  Dim lngMondayFromFirstFullWeek As Long
  Dim lngMondayFromJanFirst As Long
  Dim lngDayOfYear As Long
  Dim lngYear As Long
  
  'using A: format$("01/01/2010","ww",2,3) returns the week number based on monday start of week for the first full week of the year
  'using B: format$("01/01/2010","ww",2,1) returns the week number based on monday start of week but for the first week of the year starting at jan 1
  'this means if we compare the result of A: and B: if they equal, then monday is the start of a new year, if they differ then we use the week from A: but the year - 1,
  'but only for the first 7 days of the year?
  
  lngMondayFromFirstFullWeek = Val(Format$(DateToVBDate(lngDate_a), "ww", vbMonday, vbFirstFullWeek))
  lngMondayFromJanFirst = Val(Format$(DateToVBDate(lngDate_a), "ww", vbMonday, vbFirstJan1))
  lngYear = Val(Format$(DateToVBDate(lngDate_a), "yyyy"))
  lngDayOfYear = CDateDiff(Val(lngYear & "0101"), lngDate_a, "d") + 1
  
  blnFound = False
  lngFirstMonday = 1
  While lngFirstMonday <= 7 And Not blnFound 'it must be within the first 7 days
    If UCase$(Format$(DateToVBDate(lngYear & "01" & Format$(lngFirstMonday, "00")), "dddd")) = "MONDAY" Then
      blnFound = True
    Else
      lngFirstMonday = lngFirstMonday + 1
    End If
  Wend
  
  If lngDayOfYear < lngFirstMonday Then
    If lngMondayFromFirstFullWeek = lngMondayFromJanFirst Then
      strResult = YearGet(lngDate_a) & "-" & lngMondayFromFirstFullWeek
    Else
      strResult = YearGet(CDateAdd(lngDate_a, -7)) & "-" & lngMondayFromFirstFullWeek
    End If
  Else
    strResult = YearGet(lngDate_a) & "-" & lngMondayFromFirstFullWeek
  End If
  
  PeriodIDGet = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Public Function PeriodDateStartGet(strPeriodID_a As String) As Long
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".PeriodDateStartGet"
  #End If
  On Error GoTo ErrTrap

  Dim lngDate As Long
  Dim strCurrectActivityWeek As String
  Dim strNewActivityWeek As String
  Dim strPeriodID As String
  
  Dim lngYear As Long
  
  strPeriodID = strPeriodID_a

  lngYear = Val(StrTok(strPeriodID, "-"))
  lngDate = Val(lngYear & "0101")
  While PeriodIDGet(lngDate) <> strPeriodID_a
    lngDate = CDateAdd(lngDate, 1)
  Wend
  
  PeriodDateStartGet = lngDate
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function



Public Function ProjectGetIDByName(strProjectName_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ProjectGetIDByName"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long
  Dim objProject As New CProject
  Dim strProjectID As String
  
  strProjectID = ""
  
  lngI = 1
  While lngI <= g_objProjectList.Count And Len(strProjectID) = 0
    Set objProject = g_objProjectList.Item(lngI)
    If UCase$(objProject.ProjectName) = UCase$(strProjectName_a) Then
      strProjectID = objProject.ProjectID
    End If
    
    lngI = lngI + 1
  Wend
  
  ProjectGetIDByName = strProjectID
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function


Public Function ActivityGetIDByName(strActivityName_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".strActivityName_a"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long
  Dim objActivity As CActivity
  Dim strResult As String
  
  If Not g_objExceptionList.Exists(strActivityName_a) Then
    lngI = 1
    strResult = ""
    While lngI <= g_objActivityList.Count And Len(strResult) = 0
      Set objActivity = g_objActivityList.Item(lngI)
      If objActivity.Name = strActivityName_a Then
        strResult = objActivity.ActivityID
      End If
      
      lngI = lngI + 1
    Wend
  End If
  
  ActivityGetIDByName = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function


Public Function ProjectIsManaged(strProjectID_a As String) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ProjectIsManaged"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnResult As Boolean
  Dim objProject As CProject
  
  blnResult = True 'assume true unless proven otherwise as true is more restrictive
  
  If g_objProjectList.Exists(strProjectID_a) Then
    Set objProject = g_objProjectList.Item(strProjectID_a)
    blnResult = objProject.Managed
  End If
  
  ProjectIsManaged = blnResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Public Function TaskIsManaged(strTaskID_a As String) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TaskIsManaged"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnResult As Boolean
  Dim objTask As CTask
  
  blnResult = True 'assume true unless proven otherwise as true is more restrictive
  
  If g_objTaskList.Exists(strTaskID_a) Then
    Set objTask = g_objTaskList.Item(strTaskID_a)
    blnResult = objTask.Managed
  End If
  
  TaskIsManaged = blnResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
Public Function TaskGetIDByName(strProjectID_a As String, strTaskName_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TaskGetIDByName"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long
  Dim objTask As New CTask
  Dim strTaskID As String
  
  strTaskID = ""
  
  lngI = 1
  While lngI <= g_objTaskList.Count And Len(strTaskID) = 0
    Set objTask = g_objTaskList.Item(lngI)
    If UCase$(objTask.ProjectID) = UCase$(strProjectID_a) And UCase$(objTask.TaskName) = UCase$(strTaskName_a) Then
      strTaskID = objTask.TaskID
    End If
    
    lngI = lngI + 1
  Wend
  
  TaskGetIDByName = strTaskID
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Public Function ProcessRules(blnAutomatic_a As Boolean) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ProcessRules"
  #End If
  On Error GoTo ErrTrap

  Dim blnRefresh As Boolean
  Dim lngRuleIdx As Long
  Dim lngActivityIdx As Long
  Dim objRule As CRule
  Dim objActivity As CActivity
  Dim strProjectID As String
  Dim strTaskID As String
  
  blnRefresh = False
  If (blnAutomatic_a And g_blnAutomaticRules) Or (Not blnAutomatic_a) Then
    For lngRuleIdx = 1 To g_objRuleList.Count
      Set objRule = g_objRuleList.Item(lngRuleIdx)
      
      For lngActivityIdx = 1 To g_objActivityList.Count
        Set objActivity = g_objActivityList.Item(lngActivityIdx)
        
        If Len(objActivity.ProjectID) = 0 And Len(objActivity.TaskID) = 0 Then
          If UCase$(objActivity.Name) Like UCase$(objRule.Rule) Or UCase$(objActivity.Categories) Like UCase$(objRule.Rule) Then
            strProjectID = ProjectGetIDByName(objRule.ProjectName)
            strTaskID = TaskGetIDByName(strProjectID, objRule.TaskName)
          
            If Len(strProjectID) > 0 And Len(strTaskID) > 0 Then
              objActivity.ProjectID = strProjectID
              objActivity.TaskID = strTaskID
              blnRefresh = True
            End If
            
          End If
        End If
      Next
    Next
  End If
  
  ProcessRules = blnRefresh
  Exit Function
  
ErrTrap:
  fc.DisplayError
End Function



Public Function ShowMessage(strSuffix_a As String, strMessage_a As String, intStyle_a As Integer) As Integer
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ShowMessage"
  #End If
  On Error GoTo ErrTrap
  
  g_blnTimerEnabledOverride = True
  ShowMessage = MsgBox(strMessage_a, intStyle_a, g_APPNAME & " - " & strSuffix_a)
  g_blnTimerEnabledOverride = False
  Exit Function
  
ErrTrap:
  fc.LogError
  g_blnTimerEnabledOverride = False
  fc.RaiseError
End Function


'purpose:   return the number of days left before a Demo version of the application expires
'entry:     none
'exit:      Result = the number of days left before expiry (ie: 0 = no more days remaining, so the application should expire)
Public Function GetExpirationDaysDemo() As Long
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".GetExpirationDaysDemo"
  #End If
  On Error GoTo ErrTrap
    
  Dim lngDate As Long
  Dim lngRegDate As Long
  Dim objReg As New CRegistry
  Dim strRegKey As String
  
  lngDate = DateSystem()
  
  strRegKey = Encrypt1Way(g_APPNAME & g_APPVERSION & g_APPDESCRIPTION)

  lngRegDate = Val(objReg.RegRead("SOFTWARE\Microsoft\Activator\" & strRegKey, strRegKey, g_HKEY_CURRENT_USER))
  
  If lngRegDate = 0 Then
    'create the reg entry with end date
    lngRegDate = CDateAdd(DateSystem(), g_APPDEMOEXPIRYDAYS)
    objReg.RegCreate "SOFTWARE\Microsoft\Activator\" & strRegKey, g_HKEY_CURRENT_USER
    objReg.RegWrite "SOFTWARE\Microsoft\Activator\" & strRegKey, strRegKey, lngRegDate & "", g_REG_SZ, g_HKEY_CURRENT_USER
  End If
    
  GetExpirationDaysDemo = CDateDiff(lngDate, lngRegDate, "d")
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
'purpose:   return the number of days left before a Production version of the application expires
'entry:     none
'exit:      Result = the number of days left before expiry (ie: 0 = no more days remaining, so the application should expire)
Public Function GetExpirationDaysProduction() As Long
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".GetExpirationDaysProduction"
  #End If
  On Error GoTo ErrTrap
    
  Dim lngDate As Long
  Dim lngRegDate As Long
  Dim objReg As New CRegistry
  Dim strRegKey As String
  
  lngDate = DateSystem()
  
  strRegKey = Encrypt1Way(g_APPNAME & g_APPVERSION & g_APPDESCRIPTION)

  lngRegDate = Val(objReg.RegRead("SOFTWARE\Microsoft\Activator\" & strRegKey, strRegKey, g_HKEY_CURRENT_USER))
  
  If lngRegDate = 0 Then
    'create the reg entry with end date
    lngRegDate = CDateAdd(DateSystem(), g_APPEXPIRYDAYS)
    objReg.RegCreate "SOFTWARE\Microsoft\Activator\" & strRegKey, g_HKEY_CURRENT_USER
    objReg.RegWrite "SOFTWARE\Microsoft\Activator\" & strRegKey, strRegKey, lngRegDate & "", g_REG_SZ, g_HKEY_CURRENT_USER
  End If
    
  GetExpirationDaysProduction = CDateDiff(lngDate, lngRegDate, "d")
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
'purpose:   oneway case insensitive encryption for user password validation
'entry:     str_a = the password to encrypt
'exit:      Result = the encrypted password
Public Function Encrypt1Way(str_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Encrypt1Way"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long
  Dim lngChar As Long
  Dim str As String
  Dim strResult As String
  
  strResult = ""
  str = UCase$(str_a)
  
  Rnd -1
  Randomize Len(str)
  For lngI = 1 To Len(str)
    lngChar = (Asc(Mid$(str, lngI, 1)) Xor Fix(Rnd * 100)) Mod 66
    strResult = strResult & Chr$(65 + lngChar)
  Next
  
  Encrypt1Way = strResult
  Exit Function

ErrTrap:
  fc.RaiseError
End Function

Public Sub AppTerminate()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".AppTerminate"
  #End If
  On Error GoTo ErrTrap
  
  WindowTrackStop DateTimeSystem()
  
  DebugEnd True
  'End
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub



Public Sub ParentHistoryAdd(strActivityID_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ParentHistoryAdd"
  #End If
  On Error GoTo ErrTrap
  
  Dim objParent As CString
  Dim strKey As String
  
  Set objParent = New CString
  objParent.Value = strActivityID_a
  
  strKey = g_KEYPREFIX & IDGetNextTemp()
  g_objParentHistory.Add objParent, strKey
  While g_objParentHistory.Count > g_lngMaxTrackedWindowHistory
    g_objParentHistory.Remove 1
  Wend
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


