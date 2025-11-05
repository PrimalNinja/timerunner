VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CFunctionContext"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

#If optDEBUGFC Then

Private Const m_NAME = "CFunctionContext"

Private m_strProcedure As String
Private m_blnPrevProfile As Boolean
Private m_curStartTime As Currency
Private Function pvtErrorFormat(strError_a As String) As String
  Dim strResult As String
  
  strResult = strError_a
  strResult = Replace(strResult, "%PROJECTS%", g_strProjectsTitle)
  strResult = Replace(strResult, "%PROJECT%", g_strProjectTitle)
  strResult = Replace(strResult, "%TASKS%", g_strTasksTitle)
  strResult = Replace(strResult, "%TASK%", g_strTaskTitle)
  
  ErrorFormat = strResult
End Function



Public Property Let DoNotLogErrors(RHS As Boolean)
  g_blnDoNotLogErrors = RHS
End Property

Public Property Get HadSysError() As Boolean
  HadSysError = g_blnHadSysError
End Property
Public Property Let HadSysError(RHS As Boolean)
  g_blnHadSysError = RHS
End Property


Private Sub pvtClear()
  g_blnFCLogged = False
  g_lngFCError = 0
  g_strFCError = ""
  g_blnTracking = False
End Sub
'purpose:   clear an error
'entry:     none
'exit:      none
Public Sub ClearError()
  g_blnFCLogged = False
  g_lngFCError = 0
  g_strFCError = ""
End Sub
'purpose:   display an error, should be used at the toplevel of the callstack
'entry:     strError_a = error to display
'exit:      none
Public Sub DisplayError(Optional strError_a As String = "")
  #If optDLL = 1 Then
    RaiseError strError_a
  #Else
    LogError strError_a
    If Not g_blnUnattended Then
  '    ShowMessage g_strFCError & vbLf & vbLf & "(location: " & g_strFCLocation & ")", vbOKOnly + vbExclamation
      'ShowMessage g_strFCError, vbOKOnly + vbExclamation
      If Not g_blnErrorDisplay Then
        g_blnErrorDisplay = True
        dlgError.Display g_strFCError, g_strFCLocation
        g_blnErrorDisplay = False
      End If
    End If
    pvtClear
  #End If
End Sub
Public Property Get ErrorMessage() As String
  ErrorMessage = g_strFCError
End Property
Private Sub pvtInitialise()
  'debug stuff
  m_curStartTime = Timer
  
  'general application stuff
  m_blnPrevProfile = g_blnProfile
  If g_lngFCNestCount = 0 Then
    pvtClear
  End If
  g_lngFCNestCount = g_lngFCNestCount + 1
End Sub
'purpose:   log an error - used before cleanup code inside an error trap
'entry:     strError_a = optional error to log
'exit:      none
Public Sub LogError(Optional strError_a As String = "")
  If Not g_blnFCLogged Then
    g_strFCLocation = m_strProcedure
    If Len(strError_a) > 0 And Len(g_strFCError) = 0 Then
      g_lngFCError = -1
      g_strFCError = pvtErrorFormat(strError_a)
      'note, we never set g_blnHadSysError in here
    Else
      g_lngFCError = Err
      g_strFCError = Err.Description
      g_blnHadSysError = True
    End If
    
    If Not g_blnDoNotLogErrors Then
      If Len(g_strExtraLog) > 0 Then pvtWriteError g_strExtraLog
      pvtWriteError App.Path & "\logs\" & g_strAppName & g_FILEEXTLOG
    End If
    g_blnFCLogged = True
  End If
End Sub
'purpose:   current procedure name, should set this value first thing in a procedure
'entry:     RHS = procedure name
'exit:      none
Public Property Let Procedure(RHS As String)
  Dim obj As CObjectTracker
  Dim strKey As String
  
  m_strProcedure = RHS
  
  'record the function on the callstack, removing the last if the callstack size is exceeded
  If Right$(m_strProcedure, Len(".TokStr")) <> ".TokStr" Then
    g_strCallStack = TokStr(g_strCallStack, m_strProcedure)
    If Len(g_strCallStack) > g_CALLSTACKSZ Then
      g_strCallStack = Right$(g_strCallStack, g_CALLSTACKSZ)
    End If
  End If
  
'  If InStr(RHS, "CPicGrid") > 0 And DONOTLOG Then
'    Debug.Print RHS & ",";
'  End If

  'debug stuff
  If g_blnProfiling Then
    If Not g_blnTracking Then
      g_blnTracking = True
      If Right$(m_strProcedure, Len(".Class_Initialize")) = ".Class_Initialize" Then
        g_lngObjectsCreated = g_lngObjectsCreated + 1
        
        g_objObj.Dictionary = True 'object list is a dictionary
        
        'track the object
        strKey = StrRTrunc(m_strProcedure, ".Class_Initialize")
        If g_objObj.Exists(strKey) Then
          Set obj = g_objObj.Item(strKey)
        Else
          Set obj = New CObjectTracker
          obj.Name = strKey
          obj.Count = 0
        End If
          
        obj.Count = obj.Count + 1
        g_objObj.Add obj, strKey
        
      ElseIf Right$(m_strProcedure, Len(".Class_Terminate")) = ".Class_Terminate" Then
        g_lngObjectsDestroyed = g_lngObjectsDestroyed + 1
      
        'track the object
        strKey = StrRTrunc(m_strProcedure, ".Class_Terminate")
        If g_objObj.Exists(strKey) Then
          Set obj = g_objObj.Item(strKey)
        
          obj.Count = obj.Count - 1
          If obj.Count = 0 Then
            g_objObj.Remove strKey
          Else
            g_objObj.Add obj, strKey
          End If
        End If
      
      Else
        If Left$(RHS, Len("CCollection")) <> "CCollection" Then 'we cannot track collection calls as we are ourself adding to the collection
          g_lngFunctionsCalled = g_lngFunctionsCalled + 1
      
          g_objFn.Dictionary = True
          
          If g_objFn.Exists(RHS) Then
            Set obj = g_objFn.Item(RHS)
          Else
            Set obj = New CObjectTracker
            obj.Name = RHS
            obj.Count = 0
          End If
            
          obj.Count = obj.Count + 1
          g_objFn.Add obj, RHS
        End If
        
      End If
      g_blnTracking = False
    End If
  End If
End Property
Public Sub Profile()
  If Not g_blnProfile Then
    g_blnProfile = True
    g_dblProfileStart = Timer
   End If
End Sub
'purpose:   raise an error, should be everywhere but the toplevel of the callstack
'entry:     strError_a = error message
'exit:      none
Public Sub RaiseError(Optional strError_a As String = "")
  LogError strError_a
  Err.Raise g_lngFCError, m_strProcedure, g_strFCError
End Sub
Private Sub pvtTerminate()
  Dim curTotalTime As Currency
  Dim obj As CObjectTracker
  Dim strKey As String
  
  If g_blnProfiling Then
    If Not g_blnTracking Then
      g_blnTracking = True
      curTotalTime = Timer - m_curStartTime
      
      'time tracking
      If Left$(m_strProcedure, Len("CCollection")) <> "CCollection" Then 'we cannot track collection calls as we are ourself adding to the collection
        g_objFn.Dictionary = True
        
        If g_objFn.Exists(m_strProcedure) Then
          Set obj = g_objFn.Item(m_strProcedure)
          obj.TotalTime = obj.TotalTime + curTotalTime
          g_objFn.Add obj, m_strProcedure
        End If
      End If
      
      g_blnTracking = False
    End If
  End If
  
  'general application stuff
  g_lngFCNestCount = g_lngFCNestCount - 1
  
  If g_lngFCNestCount = 0 Then pvtClear
  
  If g_blnProfile Then
    If Not m_blnPrevProfile Then
      Debug.Print m_strProcedure & " total time:" & Timer - g_dblProfileStart
    End If
  End If
  
  g_blnProfile = m_blnPrevProfile
End Sub
Public Property Let Unattended(RHS As Boolean)
  g_blnUnattended = RHS
End Property
'purpose:   write the error into the application logfile
'entry:     none
'exit:      none
Private Sub pvtWriteError(strLog_a As String)
  On Error GoTo ErrTrap
  
  Dim intFile As Integer
  Dim strError As String
  
  strError = DateTimeFormOut(DateTimeSystem()) & ", Location:" & g_strFCLocation & ", Error:" & g_lngFCError & ", " & g_strFCError
  
  intFile = FreeFile
  Open strLog_a For Append As #intFile
  Write #intFile, strError
  Write #intFile, ""
  Write #intFile, g_strCallStack
  Close #intFile
  Exit Sub
  
ErrTrap:
  ShowMessage "Error", "Fatal error writing to logfile", vbExclamation + vbOKOnly
End Sub
Private Sub Class_Initialize()
  pvtInitialise
End Sub
Private Sub Class_Terminate()
  pvtTerminate
End Sub


#End If
