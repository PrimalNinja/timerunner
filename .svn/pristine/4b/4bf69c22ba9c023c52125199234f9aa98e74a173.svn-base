Attribute VB_Name = "modInterfacing"
Option Explicit

Private Const m_NAME = "modReports"

'strProject_a = "" for all, or a ProjectID for a specific one
Public Sub ExportActivities(strExportPath_a As String, strProject_a As String, strReport_a As String, strReportTitle_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ExportActivities"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngActivityTotal As Long
  Dim lngFileType As Long
  Dim lngProjectTotal As Long
  Dim lngTaskTotal As Long
  Dim objCursor As New CCursor
  Dim objFile As New CFile
  Dim objProject As CProject
  Dim objTask As CTask
  Dim objActivity As CActivity
  Dim objActivityPeriod As CTimeBlock
  Dim objXML As New CFastString
  
  'loop counters
  Dim lngActivity As Long
  Dim lngActivityPeriod As Long
  Dim lngTask As Long
  Dim lngProject As Long
  
  Const VERSION = 2
  
  objCursor.CursorBusy
  
  If Len(strReport_a) = 0 Then
    lngFileType = g_FTPROJECTEXPORTDATA
  Else
    lngFileType = g_FTREPORTDATA
  End If
  
  objXML.Append "<?xml version=""1.0"" encoding=""ISO-8859-1""?>"
  If Len(strReport_a) > 0 Then
    objXML.Append strReport_a
  End If
  objXML.Append "<jmf-tr><header><version>" & VERSION & "</version><filetype>" & lngFileType & "</filetype></header><payload>"
  
  'create payload
  objXML.Append "<title>" & XMLEnc(strReportTitle_a) & "</title>"
  objXML.Append "<companyname>" & XMLEnc(g_strCompanyName) & "</companyname>"
  objXML.Append "<username>" & XMLEnc(g_strUserName) & "</username>"
  objXML.Append "<projectstitle>" & XMLEnc(g_strProjectsTitle) & "</projectstitle>"
  objXML.Append "<projecttitle>" & XMLEnc(g_strProjectTitle) & "</projecttitle>"
  objXML.Append "<taskstitle>" & XMLEnc(g_strTasksTitle) & "</taskstitle>"
  objXML.Append "<tasktitle>" & XMLEnc(g_strTaskTitle) & "</tasktitle>"
  objXML.Append "<projects>"
  
  'for each project
  For lngProject = 1 To g_objProjectList.Count
    Set objProject = g_objProjectList.Item(lngProject)
    
    If Len(strProject_a) = 0 Or (Len(strProject_a) > 0 And objProject.ProjectID = strProject_a) Then
      lngProjectTotal = 0
      objXML.Append "<project>"
      objXML.Append "<projectid></projectid>" 'FOR FUTURE
      objXML.Append "<projectname>" & XMLEnc(objProject.ProjectName) & "</projectname>"
      objXML.Append "<tasks>"
      
        'for each task
        For lngTask = 1 To g_objTaskList.Count
          Set objTask = g_objTaskList.Item(lngTask)
        
          If objTask.ProjectID = objProject.ProjectID Then
            lngTaskTotal = 0
            objXML.Append "<task>"
            objXML.Append "<taskid></taskid>" 'FOR FUTURE
            objXML.Append "<taskname>" & XMLEnc(objTask.TaskName) & "</taskname>"
            objXML.Append "<activities>"
            
              'for each activity
              For lngActivity = 1 To g_objActivityList.Count
                Set objActivity = g_objActivityList.Item(lngActivity)
                
                If objActivity.ProjectID = objProject.ProjectID And objActivity.TaskID = objTask.TaskID Then
                  If Not g_objIgnoreList.Exists(objActivity.Name) Then
                    lngActivityTotal = 0
                    objXML.Append "<activity>"
                    objXML.Append "<activityid></activityid>" 'FOR FUTURE
                    objXML.Append "<activityname>" & XMLEnc(objActivity.Name) & "</activityname>"
                    objXML.Append "<activitynotes>" & XMLEnc(objActivity.Notes) & "</activitynotes>"
                    objXML.Append "<activitycategories>" & XMLEnc(objActivity.Categories) & "</activitycategories>"
                    objXML.Append "<activityperiods>"
                    
                      'for each activity period
                      For lngActivityPeriod = 1 To objActivity.TimeBlocks.Count
                        Set objActivityPeriod = objActivity.TimeBlocks.Item(lngActivityPeriod)
                                            
                        objXML.Append "<activityperiod>"
                        objXML.Append "<activityperiodid></activityperiodid>" 'FOR FUTURE
                        objXML.Append "<activityperioddate>" & XMLEnc(DateReportOut(DateTimeToDate(objActivityPeriod.DateTimeStart), DATE_REPORT) & " " & TimeReportOut(objActivityPeriod.DateTimeStart, TIME_REPORT)) & "</activityperioddate>"
                        objXML.Append "<activityperiodtimespent>" & XMLEnc(TimeframeFormOut(objActivityPeriod.TimeCount)) & "</activityperiodtimespent>"
                        objXML.Append "<activityperiodnotes></activityperiodnotes>" 'FOR FUTURE
                        objXML.Append "</activityperiod>"
                        
                        lngActivityTotal = lngActivityTotal + objActivityPeriod.TimeCount
                      'next activity period
                      Next
                      
                    objXML.Append "</activityperiods>"
                    objXML.Append "<activitytimespent>" & XMLEnc(TimeframeFormOut(lngActivityTotal)) & "</activitytimespent>"
                    objXML.Append "</activity>"
                  End If
                  
                  lngTaskTotal = lngTaskTotal + lngActivityTotal
                End If
                
              'next activity
              Next
            
            objXML.Append "</activities>"
            objXML.Append "<tasktimespent>" & XMLEnc(TimeframeFormOut(lngTaskTotal)) & "</tasktimespent>"
            objXML.Append "</task>"
          
            lngProjectTotal = lngProjectTotal + lngTaskTotal
          End If
          
        'next task
        Next
        
      objXML.Append "</tasks>"
      objXML.Append "<projecttimespent>" & XMLEnc(TimeframeFormOut(lngProjectTotal)) & "</projecttimespent>"
      objXML.Append "</project>"
    End If
    
  'next project
  Next
  
  objXML.Append "</projects>"
  
  objXML.Append "</payload></jmf-tr>"
  
  FSDelete strExportPath_a
  If objFile.fOpen(strExportPath_a, g_FMAPPEND) Then
    objFile.fWrite objXML.fRead
    objFile.fClose
  End If
  objCursor.CursorNormal
  Exit Sub
  
ErrTrap:
  fc.RaiseError
  Resume
End Sub


