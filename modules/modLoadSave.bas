Attribute VB_Name = "modLoadSave"
Option Explicit

Private Const m_DEFIDLEACTIVITYOPTION = "Other"

'note: having the session key allows for duplicate entries
Private Sub pvtLoadListData(strListName_a As String, objList_a As CCollection, blnSessionKey_a As Boolean)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtLoadListData"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngFileType As Long
  Dim lngVersion As Long
  Dim objCursor As New CCursor
  Dim objValue As CString
  Dim strKey As String
  Dim strPath As String
  Dim strValue As String
  Dim strXMLHeader As String
  Dim strXMLPayload As String
  Dim strXMLValues As String
  
  Const VERSION = 1
  
  objCursor.CursorBusy
  strPath = App.Path & "\data\" & strListName_a & ".xml"
  
  pvtLoadXMLFile "List", strPath, strXMLHeader, strXMLPayload
  
  'reset the list data
  objList_a.Clear
  
  'if we have our data, process it
  If Len(strXMLHeader) > 0 And Len(strXMLPayload) > 0 Then
    lngVersion = Val(XMLTokGet(strXMLHeader, "version"))
    lngFileType = Val(XMLTokGet(strXMLHeader, "filetype"))
    
    'if we have the correct version and filetype then process the data
    If lngVersion = VERSION And lngFileType = g_FTLISTDATA Then
    
      strXMLValues = XMLTokGet(strXMLPayload, "values")
      strXMLPayload = "" 'free up memory
      
      While Len(strXMLValues) > 0
        strValue = XMLTok(strXMLValues, "value")
        
        Set objValue = New CString
        objValue.Value = strValue
        If blnSessionKey_a Then
          strKey = g_KEYPREFIX & IDGetNextTemp()
          objList_a.Add objValue, strKey
        Else
          objList_a.Add objValue, objValue.Value
        End If
      Wend
      
    End If
    
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Public Sub SaveProjectData(strProjectID_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".SaveProjectData"
  #End If
  On Error GoTo ErrTrap
  
  Dim objCursor As New CCursor
  Dim objFile As New CFile
  Dim objProject As CProject
  Dim objTask As CTask
  Dim objXML As New CFastString
  Dim strEncrypted As String
  Dim strPath As String

  'loop counters
  Dim lngProject As Long
  Dim lngTask As Long
  
  Const VERSION = 2
 
  strPath = App.Path & "\data\project_" & strProjectID_a & ".xml"
  
  objCursor.CursorBusy
  
  'delete previous backup
  FSDelete strPath & g_FILEEXTBAK
  
  'if current data exists, rename it to backup
  If FSExists(strPath, vbNormal) Then
    FSMove strPath, strPath & g_FILEEXTBAK
  End If
  
  'generate data to save
  objXML.Append "<?xml version=""1.0"" encoding=""ISO-8859-1""?>"
  objXML.Append "<jmf-tr><header><version>" & VERSION & "</version><filetype>" & g_FTPROJECTDATA & "</filetype></header><payload>"
  
  'create payload
  Set objProject = g_objProjectList.Item(strProjectID_a)
  
  objXML.Append "<project>"
  objXML.Append "<projectid>" & XMLEnc(objProject.ProjectID) & "</projectid>"
  objXML.Append "<projectname>" & XMLEnc(objProject.ProjectName) & "</projectname>"
  objXML.Append "<projectmanaged>" & IIf(objProject.Managed, g_TRUE, g_FALSE) & "</projectmanaged>"
  objXML.Append "<tasks>"
  
  'for each task
  For lngTask = 1 To g_objTaskList.Count
    Set objTask = g_objTaskList.Item(lngTask)
  
    If objTask.ProjectID = objProject.ProjectID Then
      objXML.Append "<task>"
      objXML.Append "<taskid>" & XMLEnc(objTask.TaskID) & "</taskid>"
      objXML.Append "<taskname>" & XMLEnc(objTask.TaskName) & "</taskname>"
      objXML.Append "<taskmanaged>" & IIf(objTask.Managed, g_TRUE, g_FALSE) & "</taskmanaged>"
      
      objXML.Append "</task>"
    End If
    
  'next task
  Next

  objXML.Append "</tasks>"
  objXML.Append "</project>"
  objXML.Append "</payload></jmf-tr>"
  
  SaveActivityData strProjectID_a, g_strSelectedActivityWeek
  
  If g_blnEncryptData Then
    strEncrypted = Encrypt2(g_ENCRYPTIONSEED, objXML.fRead)
    objXML.Clear
    objXML.Append "<?xml version=""1.0"" encoding=""ISO-8859-1""?>"
    objXML.Append "<jmf-tr><header><version>" & VERSION & "</version><filetype>" & g_FTENCRYPTED & "</filetype><encryptiontype>" & g_ET2 & "</encryptiontype></header><payload>"
    objXML.Append strEncrypted
    objXML.Append "</payload></jmf-tr>"
  End If
  
  'save current
  If objFile.fOpen(strPath, g_FMAPPEND) Then
    objFile.fWrite objXML.fRead
    objFile.fClose
  End If
  objCursor.CursorNormal
  Exit Sub
  
ErrTrap:
  fc.LogError
  On Error Resume Next
  FSDelete strPath
  fc.RaiseError
End Sub

'only saves activity data where it exists within the provided weekkey
Public Sub SaveActivityData(strProjectID_a As String, strWeekKey_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".SaveActivityData"
  #End If
  On Error GoTo ErrTrap
  
  Dim objCursor As New CCursor
  Dim objFile As New CFile
  Dim objTask As CTask
  Dim objXML As New CFastString
  Dim lngActivityTotal As Long 'total activities with periods
  Dim strEncrypted As String
  Dim strPath As String

  'loop counters
  Dim lngProject As Long
  Dim lngTask As Long
  
  Const VERSION = 1
  
  If Len(strProjectID_a) = 0 Then
    strPath = App.Path & "\data\unassigned_" & strWeekKey_a & "_.xml"
  Else
    strPath = App.Path & "\data\project_" & strProjectID_a & "_" & strWeekKey_a & "_.xml"
  End If
  
  objCursor.CursorBusy
  
  'delete previous backup
  FSDelete strPath & g_FILEEXTBAK
  
  'if current data exists, rename it to backup
  If FSExists(strPath, vbNormal) Then
    FSMove strPath, strPath & g_FILEEXTBAK
  End If
  
  'generate data to save
  objXML.Append "<?xml version=""1.0"" encoding=""ISO-8859-1""?>"
  objXML.Append "<jmf-tr><header><version>" & VERSION & "</version><filetype>" & g_FTACTIVITYDATA & "</filetype></header><payload>"
  
  'create payload
  lngActivityTotal = 0
  
  objXML.Append "<project>"
  objXML.Append "<projectid>" & XMLEnc(strProjectID_a) & "</projectid>"
  objXML.Append "<tasks>"
  
  If Len(strProjectID_a) = 0 Then
    objXML.Append "<task>"
    objXML.Append "<taskid>" & XMLEnc("") & "</taskid>"
    
    objXML.Append "<activities>"
    objXML.Append pvtCreateXMLActivity(strProjectID_a, "", strWeekKey_a, lngActivityTotal)
    objXML.Append "</activities>"
    
    objXML.Append "</task>"
  Else
    'for each task
    For lngTask = 1 To g_objTaskList.Count
      Set objTask = g_objTaskList.Item(lngTask)
    
      If objTask.ProjectID = strProjectID_a Then
        objXML.Append "<task>"
        objXML.Append "<taskid>" & XMLEnc(objTask.TaskID) & "</taskid>"
        
        objXML.Append "<activities>"
        objXML.Append pvtCreateXMLActivity(strProjectID_a, objTask.TaskID, strWeekKey_a, lngActivityTotal)
        objXML.Append "</activities>"
        
        objXML.Append "</task>"
      End If
      
    'next task
    Next
  End If
  
  objXML.Append "</tasks>"
  objXML.Append "</project>"
  
  objXML.Append "</payload></jmf-tr>"
  
  If lngActivityTotal > 0 Then
    If g_blnEncryptData Then
      strEncrypted = Encrypt2(g_ENCRYPTIONSEED, objXML.fRead)
      objXML.Clear
      objXML.Append "<?xml version=""1.0"" encoding=""ISO-8859-1""?>"
      objXML.Append "<jmf-tr><header><version>" & VERSION & "</version><filetype>" & g_FTENCRYPTED & "</filetype><encryptiontype>" & g_ET2 & "</encryptiontype></header><payload>"
      objXML.Append strEncrypted
      objXML.Append "</payload></jmf-tr>"
    End If
    
    'save current
    If objFile.fOpen(strPath, g_FMAPPEND) Then
      objFile.fWrite objXML.fRead
      objFile.fClose
    End If
  Else
    'there was no data saved so delete the backup
    FSDelete strPath & g_FILEEXTBAK
  End If
  
  objCursor.CursorNormal
  Exit Sub
  
ErrTrap:
  fc.LogError
  On Error Resume Next
  FSDelete strPath
  fc.RaiseError
  Resume
End Sub


Private Sub pvtSaveMetaData()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtSaveMetaData"
  #End If
  On Error GoTo ErrTrap
  
  Dim objCursor As New CCursor
  Dim objFile As New CFile
  Dim objProject As CProject
  Dim objTask As CTask
  Dim objXML As New CFastString
  Dim strEncrypted As String
  Dim strPath As String

  'loop counters
  Dim lngProject As Long
  Dim lngTask As Long
  
  Const VERSION = 2
 
  strPath = App.Path & "\data\data.xml"
  
  objCursor.CursorBusy
  
  'delete previous backup
  FSDelete strPath & g_FILEEXTBAK
  
  'if current data exists, rename it to backup
  If FSExists(strPath, vbNormal) Then
    FSMove strPath, strPath & g_FILEEXTBAK
  End If
  
  'generate data to save
  objXML.Append "<?xml version=""1.0"" encoding=""ISO-8859-1""?>"
  objXML.Append "<jmf-tr><header><version>" & VERSION & "</version><filetype>" & g_FTMETADATA & "</filetype></header><payload>"
  
  'create payload
  objXML.Append "<nextid>" & XMLEnc(IDGetNextValue() & "") & "</nextid>"
  
  objXML.Append "<projects>"
  
  'for each project
  For lngProject = 1 To g_objProjectList.Count
    Set objProject = g_objProjectList.Item(lngProject)
    
    objXML.Append "<project>"
    objXML.Append "<projectid>" & XMLEnc(objProject.ProjectID) & "</projectid>"
    objXML.Append "<projectname>" & XMLEnc(objProject.ProjectName) & "</projectname>"
    objXML.Append "</project>"
    
    SaveProjectData objProject.ProjectID
  'next project
  Next
  
  objXML.Append "</projects>"
  objXML.Append "</payload></jmf-tr>"
  
  SaveActivityData "", g_strSelectedActivityWeek
  
  If g_blnEncryptData Then
    strEncrypted = Encrypt2(g_ENCRYPTIONSEED, objXML.fRead)
    objXML.Clear
    objXML.Append "<?xml version=""1.0"" encoding=""ISO-8859-1""?>"
    objXML.Append "<jmf-tr><header><version>" & VERSION & "</version><filetype>" & g_FTENCRYPTED & "</filetype><encryptiontype>" & g_ET2 & "</encryptiontype></header><payload>"
    objXML.Append strEncrypted
    objXML.Append "</payload></jmf-tr>"
  End If
  
  'save current
  If objFile.fOpen(strPath, g_FMAPPEND) Then
    objFile.fWrite objXML.fRead
    objFile.fClose
  End If
  objCursor.CursorNormal
  Exit Sub
  
ErrTrap:
  fc.LogError
  On Error Resume Next
  FSDelete strPath
  fc.RaiseError
End Sub
Public Sub ProjectHide(strProjectID_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ProjectHide"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long
  Dim objActivity As CActivity
  Dim objTask As CTask
  Dim strActivityID As String
  Dim strActivityList As String
  Dim strFile As String
  Dim strFileList As String
  Dim strTaskID As String
  Dim strTaskList As String

  If g_objProjectList.Exists(strProjectID_a) Then
    
    SaveProjectData strProjectID_a
    strFileList = FSFileList(FSDirectory(App.Path & "\data", "project_" & strProjectID_a & "*.*"))
    While Len(strFileList) > 0
      strFile = StrTok(strFileList)
      FSDelete App.Path & "\data\hidden\" & strFile
      FSMove App.Path & "\data\" & strFile, App.Path & "\data\hidden\" & strFile
    Wend
    
    'delete the project
    g_objProjectList.Remove strProjectID_a
    
    'create a list of tasks to delete
    strTaskList = ""
    For lngI = 1 To g_objTaskList.Count
      Set objTask = g_objTaskList.Item(lngI)
      If objTask.ProjectID = strProjectID_a Then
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
      If objActivity.ProjectID = strProjectID_a Then
        strActivityList = TokStr(strActivityList, objActivity.ActivityID)
      End If
    Next
    
    'delete all activities within the project
    While Len(strActivityList) > 0
      strActivityID = StrTok(strActivityList)
      g_objActivityList.Remove strActivityID
    Wend
    
    SaveAllData True, False, False
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
  Resume
End Sub


Private Sub pvtSaveRuleData()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtSaveRuleData"
  #End If
  On Error GoTo ErrTrap
  
  Dim objCursor As New CCursor
  Dim objFile As New CFile
  Dim objProject As CProject
  Dim objRule As CRule
  Dim objTask As CTask
  Dim objXML As New CFastString
  Dim strEncrypted As String
  Dim strPath As String

  'loop counters
  Dim lngRule As Long
  
  Const VERSION = 1
 
  strPath = App.Path & "\data\rules.xml"
  
  objCursor.CursorBusy
  
  'delete previous backup
  FSDelete strPath & g_FILEEXTBAK
  
  'if current data exists, rename it to backup
  If FSExists(strPath, vbNormal) Then
    FSMove strPath, strPath & g_FILEEXTBAK
  End If
  
  'generate data to save
  objXML.Append "<?xml version=""1.0"" encoding=""ISO-8859-1""?>"
  objXML.Append "<jmf-tr><header><version>" & VERSION & "</version><filetype>" & g_FTRULEDATA & "</filetype></header><payload>"
  
  'create payload
  objXML.Append "<activityrules>"
  
  For lngRule = 1 To g_objRuleList.Count
    Set objRule = g_objRuleList.Item(lngRule)
    
    objXML.Append "<activityrule>"
      objXML.Append "<rulepriority>" & XMLEnc(objRule.RulePriority) & "</rulepriority>"
      objXML.Append "<rule>" & XMLEnc(objRule.Rule) & "</rule>"
      objXML.Append "<projectname>" & XMLEnc(objRule.ProjectName) & "</projectname>"
      objXML.Append "<taskname>" & XMLEnc(objRule.TaskName) & "</taskname>"
    objXML.Append "</activityrule>"
  Next
  
  objXML.Append "</activityrules>"
  
  objXML.Append "</payload></jmf-tr>"
  
  If g_blnEncryptData Then
    strEncrypted = Encrypt2(g_ENCRYPTIONSEED, objXML.fRead)
    objXML.Clear
    objXML.Append "<?xml version=""1.0"" encoding=""ISO-8859-1""?>"
    objXML.Append "<jmf-tr><header><version>" & VERSION & "</version><filetype>" & g_FTENCRYPTED & "</filetype><encryptiontype>" & g_ET2 & "</encryptiontype></header><payload>"
    objXML.Append strEncrypted
    objXML.Append "</payload></jmf-tr>"
  End If
  
  'save current
  If objFile.fOpen(strPath, g_FMAPPEND) Then
    objFile.fWrite objXML.fRead
    objFile.fClose
  End If
  objCursor.CursorNormal
  Exit Sub
  
ErrTrap:
  fc.LogError
  On Error Resume Next
  FSDelete strPath
  fc.RaiseError
End Sub


Private Sub pvtSaveListData(strListName_a As String, objList_a As CCollection)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtSaveListData"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long
  Dim objCursor As New CCursor
  Dim objFile As New CFile
  Dim objValue As CString
  Dim objXML As New CFastString
  Dim strEncrypted As String
  Dim strPath As String

  Const VERSION = 1
 
  strPath = App.Path & "\data\" & strListName_a & ".xml"
  
  objCursor.CursorBusy
  
  'delete previous backup
  FSDelete strPath & g_FILEEXTBAK
  
  'if current data exists, rename it to backup
  If FSExists(strPath, vbNormal) Then
    FSMove strPath, strPath & g_FILEEXTBAK
  End If
  
  'generate data to save
  objXML.Append "<?xml version=""1.0"" encoding=""ISO-8859-1""?>"
  objXML.Append "<jmf-tr><header><version>" & VERSION & "</version><filetype>" & g_FTLISTDATA & "</filetype></header><payload>"
  
  'create payload
  objXML.Append "<values>"
  
  For lngI = 1 To objList_a.Count
    Set objValue = objList_a.Item(lngI)
    
    objXML.Append "<value>" & XMLEnc(objValue.Value) & "</value>"
  Next
  
  objXML.Append "</values>"
  
  objXML.Append "</payload></jmf-tr>"
  
  If g_blnEncryptData Then
    strEncrypted = Encrypt2(g_ENCRYPTIONSEED, objXML.fRead)
    objXML.Clear
    objXML.Append "<?xml version=""1.0"" encoding=""ISO-8859-1""?>"
    objXML.Append "<jmf-tr><header><version>" & VERSION & "</version><filetype>" & g_FTENCRYPTED & "</filetype><encryptiontype>" & g_ET2 & "</encryptiontype></header><payload>"
    objXML.Append strEncrypted
    objXML.Append "</payload></jmf-tr>"
  End If
  
  'save current
  If objFile.fOpen(strPath, g_FMAPPEND) Then
    objFile.fWrite objXML.fRead
    objFile.fClose
  End If
  objCursor.CursorNormal
  Exit Sub
  
ErrTrap:
  fc.LogError
  On Error Resume Next
  FSDelete strPath
  fc.RaiseError
End Sub

Private Sub pvtSyncFile(strFilename_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtSyncFile"
  #End If
  On Error GoTo ErrTrap
  
  Dim strFiles As String
  
  If Len(g_strSyncLocation) > 0 Then
    strFiles = FSFileList(FSDirectory(LCase$(FSPathFix(g_strSyncLocation & g_strUserName)), strFilename_a))
    If Len(strFiles) > 0 Then
      If Len(strFiles) > 0 Then
        FSCopy LCase$(FSPathFix(g_strSyncLocation & g_strUserName)) & strFilename_a, App.Path & "\data\" & strFilename_a
      End If
    Else
      strFiles = FSFileList(FSDirectory(LCase$(g_strSyncLocation), strFilename_a))
    
      If Len(strFiles) > 0 Then
        FSCopy LCase$(g_strSyncLocation) & strFilename_a, App.Path & "\data\" & strFilename_a
      End If
    End If
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


'no specified projectid and taskid means unassigned
Private Function pvtCreateXMLActivity(strProjectID_a As String, strTaskID_a As String, strWeekKey_a As String, lngActivityTotal_a As Long) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtCreateXMLActivity"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnAddPeriod As Boolean
  Dim lngActivityTotal As Long
  Dim lngPeriodTotal As Long
  Dim objActivity As CActivity
  Dim objActivityPeriod As CTimeBlock
  Dim objActivityParent As CString
  Dim objXML As New CFastString
  Dim objXMLActivity As New CFastString
  Dim objXMLPeriod As New CFastString

  'loop counters
  Dim lngActivity As Long
  Dim lngActivityPeriod As Long
  Dim lngActivityParent As Long
  
  lngActivityTotal = 0
  
  'for each activity
  For lngActivity = 1 To g_objActivityList.Count
    Set objActivity = g_objActivityList.Item(lngActivity)
    
    objXMLActivity.Clear
    lngPeriodTotal = 0
    If objActivity.ProjectID = strProjectID_a And objActivity.TaskID = strTaskID_a Then
      objXMLActivity.Append "<activity>"
      objXMLActivity.Append "<activityid>" & XMLEnc(objActivity.ActivityID) & "</activityid>"
      objXMLActivity.Append "<activityname>" & XMLEnc(objActivity.Name) & "</activityname>"
      objXMLActivity.Append "<activitynotes>" & XMLEnc(objActivity.Notes) & "</activitynotes>"
      objXMLActivity.Append "<activitycategories>" & XMLEnc(objActivity.Categories) & "</activitycategories>"
      objXMLActivity.Append "<activityfirstdatetime>" & XMLEnc(objActivity.FirstDateTime & "") & "</activityfirstdatetime>"
      objXMLActivity.Append "<activitylastdatetime>" & XMLEnc(objActivity.LastDateTime & "") & "</activitylastdatetime>"
      objXMLActivity.Append "<activitytimecount>" & XMLEnc(objActivity.TimeCount & "") & "</activitytimecount>"
      objXMLActivity.Append "<activityperiods>"
      
        objXMLPeriod.Clear
        blnAddPeriod = False
        'for each activity period
        For lngActivityPeriod = 1 To objActivity.TimeBlocks.Count
          Set objActivityPeriod = objActivity.TimeBlocks.Item(lngActivityPeriod)
                              
          If PeriodIDGet(DateTimeToDate(objActivityPeriod.DateTimeStart)) = strWeekKey_a Then
            blnAddPeriod = True
            objXMLPeriod.Append "<activityperiod>"
            objXMLPeriod.Append "<activityperiodblockid>" & XMLEnc(objActivityPeriod.BlockID) & "</activityperiodblockid>"
            objXMLPeriod.Append "<activityperioddatetimestart>" & XMLEnc(objActivityPeriod.DateTimeStart & "") & "</activityperioddatetimestart>"
            objXMLPeriod.Append "<activityperiodtimecount>" & XMLEnc(objActivityPeriod.TimeCount & "") & "</activityperiodtimecount>"
            objXMLPeriod.Append "<activityperiodnote></activityperiodnote>" 'FOR FUTURE
            objXMLPeriod.Append "</activityperiod>"
          End If
          
        'next activity period
        Next
        
      If blnAddPeriod Then
        objXMLActivity.Append objXMLPeriod.fRead
        lngPeriodTotal = lngPeriodTotal + 1
      End If
        
      objXMLActivity.Append "</activityperiods>"
      objXMLActivity.Append "</activity>"
      
      If lngPeriodTotal > 0 Then
        objXML.Append objXMLActivity.fRead
        lngActivityTotal = lngActivityTotal + 1
      End If
    End If
    
  'next activity
  Next
      
  If lngActivityTotal > 0 Then
    lngActivityTotal_a = lngActivityTotal_a + 1
  Else
    objXML.Clear
  End If
  
  pvtCreateXMLActivity = objXML.fRead
  Exit Function
  
ErrTrap:
  fc.RaiseError
  Resume
End Function

Public Sub LoadAllData(blnSync_a As Boolean, blnProjectData_a As Boolean, blnListData_a As Boolean, blnRuleData_a As Boolean)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".LoadAllData"
  #End If
  On Error GoTo ErrTrap
  
  Dim objCursor As New CCursor
  Dim objString As CString
  
  objCursor.CursorBusy
  
  If blnSync_a Then
    pvtSyncFile "managedprojectdata.xml"
    'pvtSyncFile "exception.xml"
    'pvtSyncFile "ignore.xml"
    'pvtSyncFile "rules.xml"
  End If
  
  If blnProjectData_a Then
    pvtLoadMetaDataAndProjects
    pvtLoadListData "parenthistory", g_objParentHistory, True
  End If
  
  If blnListData_a Then
    pvtLoadListData "idleactivity", g_objIdleActivityList, False
    If g_objIdleActivityList.Count = 0 Then
      Set objString = New CString
      objString.Value = m_DEFIDLEACTIVITYOPTION
      g_objIdleActivityList.Add objString, objString.Value
    End If
    pvtLoadListData "activitycategory", g_objActivityCategoryList, False
    pvtLoadListData "activitysubcategory", g_objActivitySubCategoryList, False
    pvtLoadListData "exception", g_objExceptionList, False
    pvtLoadListData "ignore", g_objIgnoreList, False
  End If
  
  If blnRuleData_a Then
    pvtLoadRuleData
  End If
  
  objCursor.CursorNormal
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub pvtLoadRuleData()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtLoadRuleData"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngFileType As Long
  Dim lngVersion As Long
  Dim objCursor As New CCursor
  Dim objRule As CRule
  Dim strPath As String
  Dim strXMLHeader As String
  Dim strXMLPayload As String
  Dim strXMLActivityRule As String
  Dim strXMLActivityRules As String
 
  Const VERSION = 1
  
  objCursor.CursorBusy
  strPath = App.Path & "\data\rules.xml"
  
  pvtLoadXMLFile "Rule", strPath, strXMLHeader, strXMLPayload
  
  'reset the rule data
  g_objRuleList.Clear
  
  'if we have our data, process it
  If Len(strXMLHeader) > 0 And Len(strXMLPayload) > 0 Then
    lngVersion = Val(XMLTokGet(strXMLHeader, "version"))
    lngFileType = Val(XMLTokGet(strXMLHeader, "filetype"))
    
    'if we have the correct version and filetype then process the data
    If lngVersion = VERSION And lngFileType = g_FTRULEDATA Then
    
      strXMLActivityRules = XMLTokGet(strXMLPayload, "activityrules")
      strXMLPayload = "" 'free up memory
      
      'rules
      While Len(strXMLActivityRules) > 0
        strXMLActivityRule = XMLTok(strXMLActivityRules, "activityrule")
        
        Set objRule = New CRule
        objRule.RulePriority = XMLTokGet(strXMLActivityRule, "rulepriority")
        objRule.Rule = XMLTokGet(strXMLActivityRule, "rule")
        objRule.ProjectName = XMLTokGet(strXMLActivityRule, "projectname")
        objRule.TaskName = XMLTokGet(strXMLActivityRule, "taskname")
        g_objRuleList.Add objRule, objRule.RuleID
      Wend
      
    End If
    
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub pvtLoadMetaDataAndProjects()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtLoadMetaDataAndProjects"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngFileType As Long
  Dim lngVersion As Long
  Dim objCursor As New CCursor
  Dim strPath As String
  Dim strXMLHeader As String
  Dim strXMLPayload As String
  
  objCursor.CursorBusy
  strPath = App.Path & "\data\data.xml"
  
  pvtLoadXMLFile "Metadata", strPath, strXMLHeader, strXMLPayload
  
  'reset project, task and activity data
  IDSetNextValue 1
  g_objProjectList.Clear
  g_objTaskList.Clear
  g_objActivityList.Clear
  
  'if we have our data, process it
  If Len(strXMLHeader) > 0 And Len(strXMLPayload) > 0 Then
    lngVersion = Val(XMLTokGet(strXMLHeader, "version"))
    lngFileType = Val(XMLTokGet(strXMLHeader, "filetype"))
    
    'if we have the correct version and filetype then process the data
    If lngFileType = g_FTMETADATA Then
      Select Case lngVersion
        Case 1: pvtParseMetaData1_deprecated strXMLPayload: pvtSaveMetaData: pvtLoadMetaDataAndProjects
        Case 2: pvtParseMetaData2_current strXMLPayload
      End Select
    End If
    
    pvtLoadManagedProjectData
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub pvtParseMetaData1_deprecated(strXMLPayload_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtParseMetaData1_deprecated"
  #End If
  On Error GoTo ErrTrap
  
  Dim objProject As CProject
  Dim strXMLPayload As String
  Dim strXMLProjects As String
  Dim strXMLProject As String
  Dim strXMLTasks As String
  Dim strXMLUnassignedActivities As String

  Dim lngNextID As Long
  
  strXMLPayload = strXMLPayload_a
  
  lngNextID = Val(XMLTokGet(strXMLPayload, "nextid"))
  If lngNextID > IDGetNextValue() Then IDSetNextValue lngNextID 'preserve existince of metadata within datafile
  lngNextID = IDGetNextValue() 'keep id temporarily for later resetting
  
  strXMLProjects = XMLTokGet(strXMLPayload, "projects")
  strXMLUnassignedActivities = XMLTokGet(strXMLPayload, "unassigned")
  strXMLPayload = "" 'free up memory
  
  While Len(strXMLProjects) > 0
    strXMLProject = XMLTok(strXMLProjects, "project")
    
    Set objProject = New CProject
    objProject.ProjectID = XMLTokGet(strXMLProject, "projectid")
    objProject.ProjectName = XMLTokGet(strXMLProject, "projectname")
    g_objProjectList.Add objProject, objProject.ProjectID
    
    strXMLTasks = XMLTokGet(strXMLProject, "tasks")
    If Len(strXMLTasks) = 0 Then
      pvtLoadProjectData objProject.ProjectID
    Else
      pvtParseXMLTask1_deprecated objProject.ProjectID, strXMLTasks
    End If
  Wend
  
  If Len(strXMLUnassignedActivities) > 0 Then
    pvtParseXMLActivity_current "", "", strXMLUnassignedActivities
    pvtSaveAllActivityData ""
  End If

  IDSetNextValue lngNextID 'reset the id
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub pvtParseMetaData2_current(strXMLPayload_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtParseMetaData2_current"
  #End If
  On Error GoTo ErrTrap
  
  Dim objProject As CProject
  Dim strXMLPayload As String
  Dim strXMLProjects As String
  Dim strXMLProject As String
 
  Dim lngNextID As Long
  
  strXMLPayload = strXMLPayload_a
  
  lngNextID = Val(XMLTokGet(strXMLPayload, "nextid"))
  If lngNextID > IDGetNextValue() Then IDSetNextValue lngNextID 'preserve existince of metadata within datafile
  lngNextID = IDGetNextValue() 'keep id temporarily for later resetting
  
  strXMLProjects = XMLTokGet(strXMLPayload, "projects")
  strXMLPayload = "" 'free up memory
  
  While Len(strXMLProjects) > 0
    strXMLProject = XMLTok(strXMLProjects, "project")
    
    Set objProject = New CProject
    objProject.ProjectID = XMLTokGet(strXMLProject, "projectid")
    objProject.ProjectName = XMLTokGet(strXMLProject, "projectname")
    g_objProjectList.Add objProject, objProject.ProjectID
    
    pvtLoadProjectData objProject.ProjectID
    LoadActivityData objProject.ProjectID, g_strSelectedActivityWeek
  Wend
  
  LoadActivityData "", g_strSelectedActivityWeek

  IDSetNextValue lngNextID 'reset the id
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub pvtLoadProjectData(strProjectID_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtLoadProjectData"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngFileType As Long
  Dim lngVersion As Long
  Dim objCursor As New CCursor
  Dim strPath As String
  Dim strXMLHeader As String
  Dim strXMLPayload As String
 
  objCursor.CursorBusy
  strPath = App.Path & "\data\project_" & strProjectID_a & ".xml"
  
  pvtLoadXMLFile g_strProjectTitle & ":" & strProjectID_a, strPath, strXMLHeader, strXMLPayload
  
  'if we have our data, process it
  If Len(strXMLHeader) > 0 And Len(strXMLPayload) > 0 Then
    lngVersion = Val(XMLTokGet(strXMLHeader, "version"))
    lngFileType = Val(XMLTokGet(strXMLHeader, "filetype"))
    
    'if we have the correct version and filetype then process the data
    If lngFileType = g_FTPROJECTDATA Then
      Select Case lngVersion
        Case 1: pvtParseXMLProject1_deprecated strXMLPayload, strProjectID_a
        Case 2: pvtParseXMLProject2_current strXMLPayload, strProjectID_a
      End Select
    End If
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub pvtLoadManagedProjectData()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtLoadManagedProjectData"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngFileType As Long
  Dim lngVersion As Long
  Dim objCursor As New CCursor
  Dim strPath As String
  Dim strXMLHeader As String
  Dim strXMLPayload As String
  
  Const VERSION = 1
 
  objCursor.CursorBusy
  strPath = App.Path & "\data\managedprojectdata.xml"
  
  pvtLoadXMLFile "Managed Project Data", strPath, strXMLHeader, strXMLPayload
  
  'if we have our data, process it
  If Len(strXMLHeader) > 0 And Len(strXMLPayload) > 0 Then
    lngVersion = Val(XMLTokGet(strXMLHeader, "version"))
    lngFileType = Val(XMLTokGet(strXMLHeader, "filetype"))
    
    'if we have the correct version and filetype then process the data
    If lngFileType = g_FTMANAGEDPROJECTDATA And lngVersion = VERSION Then
      pvtParseXMLManagedProject strXMLPayload
    End If
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub pvtParseXMLProject1_deprecated(strXMLPayload_a As String, strProjectID_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtParseXMLProject1_deprecated"
  #End If
  On Error GoTo ErrTrap
  
  Dim objProject As CProject
  Dim strXMLProject As String
  Dim strXMLTasks As String
 
  strXMLProject = XMLTokGet(strXMLPayload_a, "project")
  
  If Len(strXMLProject) > 0 Then
    Set objProject = g_objProjectList.Item(strProjectID_a)
    
    strXMLTasks = XMLTokGet(strXMLProject, "tasks")
    strXMLProject = "" 'free some memory
    pvtParseXMLTask1_deprecated strProjectID_a, strXMLTasks
    SaveProjectData strProjectID_a
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub pvtParseXMLProject2_current(strXMLPayload_a As String, strProjectID_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtParseXMLProject2_current"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnProjectManaged As Boolean
  Dim objProject As CProject
  Dim strXMLProject As String
  Dim strXMLTasks As String
  
  strXMLProject = XMLTokGet(strXMLPayload_a, "project")
  
  If Len(strXMLProject) > 0 Then
    blnProjectManaged = cbln(XMLTokGet(strXMLProject, "projectmanaged"))
    Set objProject = g_objProjectList.Item(strProjectID_a)
    objProject.Managed = blnProjectManaged
    
    strXMLTasks = XMLTokGet(strXMLProject, "tasks")
    strXMLProject = "" 'free some memory
    pvtParseXMLTask2_current strProjectID_a, strXMLTasks, False
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub



Private Sub pvtParseXMLManagedProject(strXMLPayload_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtParseXMLManagedProject"
  #End If
  On Error GoTo ErrTrap
  
  Dim objProject As CProject
  Dim strProjectID As String
  Dim strProjectName As String
  Dim strXMLProject As String
  Dim strXMLProjects As String
  Dim strXMLTasks As String
  
  strXMLProjects = XMLTokGet(strXMLPayload_a, "projects")
  
  While Len(strXMLProjects) > 0
    strXMLProject = XMLTok(strXMLProjects, "project")
    
    strProjectID = g_PRJPREFIX & XMLTokGet(strXMLProject, "projectid")
    strProjectName = XMLTokGet(strXMLProject, "projectname")
    If Not g_objProjectList.Exists(strProjectID) Then
      'create a managed project if it doesn't exist
      Set objProject = New CProject
      objProject.ProjectID = strProjectID
      objProject.ProjectName = strProjectName
      objProject.Managed = True
      g_objProjectList.Add objProject, objProject.ProjectID
    End If
      
    strXMLTasks = XMLTokGet(strXMLProject, "tasks")
    strXMLProject = "" 'free some memory
    pvtParseXMLTask2_current strProjectID, strXMLTasks, True
  Wend
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
Private Sub pvtParseXMLTask1_deprecated(strProjectID_a As String, strXMLTasks_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtParseXMLTask1_deprecated"
  #End If
  On Error GoTo ErrTrap
  
  Dim objTask As CTask
  Dim strXMLActivities As String
  Dim strXMLTask As String
  Dim strXMLTasks As String
  
  strXMLTasks = strXMLTasks_a
  While Len(strXMLTasks) > 0
    strXMLTask = XMLTok(strXMLTasks, "task")
    
    Set objTask = New CTask
    objTask.ProjectID = strProjectID_a
    objTask.TaskID = XMLTokGet(strXMLTask, "taskid")
    objTask.TaskName = XMLTokGet(strXMLTask, "taskname")
    g_objTaskList.Add objTask, objTask.TaskID
    
    strXMLActivities = XMLTokGet(strXMLTask, "activities")
    If Len(strXMLActivities) > 0 Then
      pvtParseXMLActivity_current strProjectID_a, objTask.TaskID, strXMLActivities
    End If
  Wend
  pvtSaveAllActivityData strProjectID_a
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub pvtParseXMLTask2_current(strProjectID_a As String, strXMLTasks_a As String, blnForceManaged_a As Boolean)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtParseXMLTask2_current"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnTaskManaged As Boolean
  Dim objTask As CTask
  Dim strXMLTask As String
  Dim strXMLTasks As String
  
  strXMLTasks = strXMLTasks_a
  While Len(strXMLTasks) > 0
    strXMLTask = XMLTok(strXMLTasks, "task")
    
    If blnForceManaged_a Then
      Set objTask = New CTask
      objTask.ProjectID = strProjectID_a
      objTask.TaskID = g_TSKPREFIX & XMLTokGet(strXMLTask, "taskid")
      objTask.TaskName = XMLTokGet(strXMLTask, "taskname")
      objTask.Managed = True
    Else
      Set objTask = New CTask
      objTask.ProjectID = strProjectID_a
      objTask.TaskID = XMLTokGet(strXMLTask, "taskid")
      objTask.TaskName = XMLTokGet(strXMLTask, "taskname")
      objTask.Managed = cbln(XMLTokGet(strXMLTask, "taskmanaged"))
    End If
    g_objTaskList.Add objTask, objTask.TaskID
  Wend
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


'saves all activity data into different weeks, then keeps only the selected week
Private Sub pvtSaveAllActivityData(strProjectID_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtSaveAllActivityData"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngDate As Long
  Dim lngSmallestDate As Long
  Dim lngLargestDate As Long
  Dim objActivity As CActivity
  Dim objActivityPeriod As CTimeBlock
  Dim objActivityParent As CString
  Dim strWeekKey As String
  Dim strWeekKeyPrevious As String

  'loop counters
  Dim lngActivity As Long
  Dim lngActivityPeriod As Long
  Dim lngActivityParent As Long
  
  'find the lowest & highest weeks, then save the activities for each week
  lngSmallestDate = CDateAdd(DateSystem(), 1) 'start at tomorrow
  lngLargestDate = 0 'start at 0
  
  'for each activity
  For lngActivity = 1 To g_objActivityList.Count
    Set objActivity = g_objActivityList.Item(lngActivity)
    
    If objActivity.ProjectID = strProjectID_a Then
        'for each activity period
        For lngActivityPeriod = 1 To objActivity.TimeBlocks.Count
          Set objActivityPeriod = objActivity.TimeBlocks.Item(lngActivityPeriod)
          
          lngDate = DateTimeToDate(objActivityPeriod.DateTimeStart)
          If lngDate < lngSmallestDate Then lngSmallestDate = lngDate
          If lngDate > lngLargestDate Then lngLargestDate = lngDate
                              
        'next activity period
        Next
        
    End If
    
  'next activity
  Next
      
  If lngLargestDate <> 0 Then
    'we have some date
    'WeekNumberGet (lngDate_a)
    'WeekNumberGet (lngDate_a)
    lngDate = lngSmallestDate
    strWeekKeyPrevious = ""
    While lngDate <= lngLargestDate
      strWeekKey = PeriodIDGet(lngDate)
      If strWeekKey <> strWeekKeyPrevious Then
        SaveActivityData strProjectID_a, strWeekKey
        strWeekKeyPrevious = strWeekKey
      End If
      lngDate = CDateAdd(lngDate, 1)
    Wend
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub pvtParseXMLActivity_current(strProjectID_a As String, strTaskID_a As String, strXMLActivities_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtParseXMLActivity_current"
  #End If
  On Error GoTo ErrTrap
  
  Dim objActivity As CActivity
  Dim objActivityPeriod As CTimeBlock
  Dim strProjectID As String
  Dim strTaskID As String
  Dim strXMLActivity As String
  Dim strXMLActivities As String
  Dim strXMLActivityPeriod As String
  Dim strXMLActivityPeriods As String
  
  strXMLActivities = strXMLActivities_a
  strProjectID = strProjectID_a
  strTaskID = strTaskID_a
  
  While Len(strXMLActivities) > 0
    strXMLActivity = XMLTok(strXMLActivities, "activity")
    
    'make the activity unassigned if the task doesn't exist anymore
    If Not g_objTaskList.Exists(strTaskID) Then
      strProjectID = ""
      strTaskID = ""
    End If
    
    Set objActivity = New CActivity
    objActivity.ProjectID = strProjectID
    objActivity.TaskID = strTaskID
    objActivity.ActivityID = XMLTokGet(strXMLActivity, "activityid")
    objActivity.Name = XMLTokGet(strXMLActivity, "activityname")
    objActivity.Notes = XMLTokGet(strXMLActivity, "activitynotes")
    objActivity.Categories = XMLTokGet(strXMLActivity, "activitycategories")
    objActivity.FirstDateTime = Val(XMLTokGet(strXMLActivity, "activityfirstdatetime"))
    objActivity.LastDateTime = Val(XMLTokGet(strXMLActivity, "activitylastdatetime"))
    objActivity.TimeCount = Val(XMLTokGet(strXMLActivity, "activitytimecount"))
    g_objActivityList.Add objActivity, objActivity.ActivityID
    
    strXMLActivityPeriods = XMLTokGet(strXMLActivity, "activityperiods")
    While Len(strXMLActivityPeriods) > 0
      strXMLActivityPeriod = XMLTok(strXMLActivityPeriods, "activityperiod")
      
      Set objActivityPeriod = New CTimeBlock
      objActivityPeriod.BlockID = XMLTokGet(strXMLActivityPeriod, "activityperiodblockid")
      objActivityPeriod.DateTimeStart = Val(XMLTokGet(strXMLActivityPeriod, "activityperioddatetimestart"))
      objActivityPeriod.TimeCount = Val(XMLTokGet(strXMLActivityPeriod, "activityperiodtimecount"))
      objActivity.TimeBlocks.Add objActivityPeriod, objActivityPeriod.BlockID
    Wend
  Wend
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub



Public Sub LoadActivityData(strProjectID_a As String, strWeekKey_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".LoadActivityData"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngFileType As Long
  Dim lngVersion As Long
  Dim objCursor As New CCursor
  Dim objProject As CProject
  Dim strPath As String
  Dim strProjectID As String
  Dim strTaskID As String
  Dim strXMLHeader As String
  Dim strXMLPayload As String
  Dim strXMLActivities As String
  Dim strXMLTask As String
  Dim strXMLTasks As String
 
  Dim lngNextID As Long
  
  Const VERSION = 1
  
  objCursor.CursorBusy
  If Len(strProjectID_a) = 0 Then
    strPath = App.Path & "\data\unassigned_" & strWeekKey_a & "_.xml"
  Else
    strPath = App.Path & "\data\project_" & strProjectID_a & "_" & strWeekKey_a & "_.xml"
  End If
  
  pvtLoadXMLFile g_strProjectTitle & ":" & strProjectID_a, strPath, strXMLHeader, strXMLPayload
  
  'if we have our data, process it
  If Len(strXMLHeader) > 0 And Len(strXMLPayload) > 0 Then
    lngVersion = Val(XMLTokGet(strXMLHeader, "version"))
    lngFileType = Val(XMLTokGet(strXMLHeader, "filetype"))
    
    'if we have the correct version and filetype then process the data
    If lngVersion = VERSION And lngFileType = g_FTACTIVITYDATA Then
    
      strProjectID = XMLTokGet(strXMLPayload, "projectid")
      If strProjectID = strProjectID_a Then
        strXMLTasks = XMLTokGet(strXMLPayload, "tasks")
  
        While Len(strXMLTasks) > 0
          strXMLTask = XMLTok(strXMLTasks, "task")
          
          strTaskID = XMLTokGet(strXMLTask, "taskid")
          strXMLActivities = XMLTokGet(strXMLTask, "activities")
          pvtParseXMLActivity_current strProjectID, strTaskID, strXMLActivities
        Wend
      End If
    End If
    
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Public Sub SaveAllData(blnProjectData_a As Boolean, blnListData_a As Boolean, blnRuleData_a As Boolean)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".SaveAllData"
  #End If
  On Error GoTo ErrTrap
  
  Dim objCursor As New CCursor
  
  objCursor.CursorBusy
  
  If blnProjectData_a Then
    pvtSaveMetaData
    pvtSaveListData "parenthistory", g_objParentHistory
  End If
  
  If blnListData_a Then
    pvtSaveListData "idleactivity", g_objIdleActivityList
    pvtSaveListData "activitycategory", g_objActivityCategoryList
    pvtSaveListData "activitysubcategory", g_objActivitySubCategoryList
    pvtSaveListData "exception", g_objExceptionList
    pvtSaveListData "ignore", g_objIgnoreList
  End If
  
  If blnRuleData_a Then
    pvtSaveRuleData
  End If
  
  OptionUserSave g_SETSPLITTERPOSITION, g_lngSplitterSize & ""
  
  objCursor.CursorNormal
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Public Function ProjectShow(frm_a As Form) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ProjectShow"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnResult As Boolean
  Dim lngVersion As Long
  Dim lngFileType As Long
  Dim objProject As CProject
  Dim strFile As String
  Dim strFileList As String
  Dim strPath  As String
  Dim strProjectID As String
  Dim strProjectList As String
  Dim strProjectName As String
  Dim strTemp As String
  Dim strXMLHeader As String
  Dim strXMLPayload As String
  Dim strXMLProject As String
  
  Const MINVERSION = 1
  Const MAXVERSION = 2
  
  blnResult = False
  strFileList = FSFileList(FSDirectory(App.Path & "\data\hidden\", "project_*.xml"))
  While Len(strFileList) > 0
    strFile = StrTok(strFileList)
    strTemp = strFile
    StrTok strTemp, "_"
    strProjectID = StrTok(strTemp, ".")
    strPath = App.Path & "\data\hidden\project_" & strProjectID & ".xml"
    
    pvtLoadXMLFile g_strProjectTitle & ":" & strProjectID, strPath, strXMLHeader, strXMLPayload
  
    'if we have our data, process it
    If Len(strXMLHeader) > 0 And Len(strXMLPayload) > 0 Then
      lngVersion = Val(XMLTokGet(strXMLHeader, "version"))
      lngFileType = Val(XMLTokGet(strXMLHeader, "filetype"))
      
      'if we have the correct version and filetype then process the data
      If (lngVersion >= MINVERSION And lngVersion <= MAXVERSION) And lngFileType = g_FTPROJECTDATA Then
      
        strXMLProject = XMLTokGet(strXMLPayload, "project")
        strXMLPayload = "" 'free up memory
        
        If Len(strXMLProject) > 0 Then
          strProjectName = XMLTokGet(strXMLProject, "projectname")
          strProjectList = TokStr(strProjectList, strProjectName & " (" & strProjectID & ")", ",")
        End If
      End If
    End If
  
  Wend
  strProjectList = StrSort(strProjectList, ",")
  If Len(strProjectList) = 0 Then
    fc.RaiseError g_ERRNOPROJECTSTOSHOW
  Else
    strTemp = dlgPickList.Pick(frm_a, "Show " & g_strProjectTitle, strProjectList)
  
    strProjectName = StrTok(strTemp, " (")
    strProjectID = StrTok(strTemp, ")")
  
    If Not g_objProjectList.Exists(strProjectID) Then
      Set objProject = New CProject
      objProject.ProjectID = strProjectID
      objProject.ProjectName = strProjectName
      g_objProjectList.Add objProject, objProject.ProjectID
    
      pvtSaveMetaData
      strFileList = FSFileList(FSDirectory(App.Path & "\data\hidden", "project_" & strProjectID & "*.*"))
      While Len(strFileList) > 0
        strFile = StrTok(strFileList)
        FSDelete App.Path & "\data\" & strFile
        FSMove App.Path & "\data\hidden\" & strFile, App.Path & "\data\" & strFile
      Wend
      pvtLoadMetaDataAndProjects
      blnResult = True
    End If
  End If
  
  ProjectShow = blnResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Public Sub SyncData()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".SyncData"
  #End If
  On Error GoTo ErrTrap
  
  Dim objCursor As New CCursor
  
  objCursor.CursorBusy
  SaveAllData True, True, True
  LoadAllData True, True, True, True
  objCursor.CursorNormal
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub pvtLoadXMLFile(strType_a As String, strPath_a As String, strHeader_a As String, strPayload_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtLoadXMLFile"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngEncryptionTypeID As Long
  Dim objCursor As New CCursor
  Dim objFile As New CFile
  Dim strTokenE As String
  Dim strXML As String
  Dim strXMLBody As String
  Dim strXMLHeader As String
  Dim strXMLPayload As String
  
  objCursor.CursorBusy
  
  'if our data doesn't exist
  If Not FSExists(strPath_a, vbNormal) Then
    'but a backup exists
    If FSExists(strPath_a & g_FILEEXTBAK, vbNormal) Then
      'restore the backup
      FSCopy strPath_a & g_FILEEXTBAK, strPath_a
      ShowMessage "Attention", strType_a & " " & g_ERRDATABACKUPRESTORED, vbInformation
      fc.LogError g_ERRDATABACKUPRESTORED
    End If
  End If
  
  'read our data
  If FSExists(strPath_a, vbNormal) Then
    If objFile.fOpen(strPath_a, g_FMREAD) Then
      strXML = objFile.fLoad()
      objFile.fClose
    End If
  End If
  
  'if we have our data see if it's complete
  If Len(strXML) > 0 Then
    strTokenE = "</jmf-tr>"
    If InStr(strXML, strTokenE) = 0 Then
      'incomplete data, restore the backup
      FSDelete strPath_a
      FSCopy strPath_a & g_FILEEXTBAK, strPath_a
      ShowMessage "Attention", strType_a & " " & g_ERRDATABACKUPRESTORED, vbInformation
      fc.LogError g_ERRDATABACKUPRESTORED
    
      'read our data again
      If FSExists(strPath_a, vbNormal) Then
        If objFile.fOpen(strPath_a, g_FMREAD) Then
          strXML = objFile.fLoad()
          objFile.fClose
        End If
      End If
    End If
  End If
  
  'if we have our data, see if it's encrypted and decrypt it
  If Len(strXML) > 0 Then
    strXMLBody = XMLTokGet(strXML, "jmf-tr")
    strXMLHeader = XMLTokGet(strXMLBody, "header")
    strXMLPayload = XMLTokGet(strXMLBody, "payload")
    strXMLBody = "" 'free up memory
    
    lngEncryptionTypeID = Val(XMLTokGet(strXMLHeader, "encryptiontype"))
    If lngEncryptionTypeID = g_ET1 Then
      'decrypt
      strXML = Decrypt1(g_ENCRYPTIONSEED, strXMLPayload)
    ElseIf lngEncryptionTypeID = g_ET2 Then
      'decrypt
      strXML = Decrypt2(g_ENCRYPTIONSEED, strXMLPayload)
    End If
  End If
  
  'if we have our data, process it
  If Len(strXML) > 0 Then
    strXMLBody = XMLTokGet(strXML, "jmf-tr")
    strXMLHeader = XMLTokGet(strXMLBody, "header")
    strXMLPayload = XMLTokGet(strXMLBody, "payload")
    strXMLBody = "" 'free up memory
  End If
  
  strHeader_a = strXMLHeader
  strPayload_a = strXMLPayload
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


