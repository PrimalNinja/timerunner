VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CFunctionContextProd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

#If optDEBUGFC = 0 Then

Private Const m_NAME = "CFunctionContextProd"
Private Function pvtErrorFormat(strError_a As String) As String
  Dim strResult As String
  
  strResult = strError_a
  strResult = Replace(strResult, "%PROJECTS%", g_strProjectsTitle)
  strResult = Replace(strResult, "%PROJECT%", g_strProjectTitle)
  strResult = Replace(strResult, "%TASKS%", g_strTasksTitle)
  strResult = Replace(strResult, "%TASK%", g_strTaskTitle)
  
  pvtErrorFormat = strResult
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


Public Sub ClearError()
  g_blnFCLogged = False
  g_lngFCError = 0
  g_strFCError = ""
End Sub
Public Sub DisplayError(Optional strError_a As String = "")
  #If optDLL = 1 Then
    RaiseError strError_a
  #Else
    LogError strError_a
    If Not g_blnUnattended Then
      If Not g_blnErrorDisplay Then
        g_blnErrorDisplay = True
        dlgError.Display g_strFCError, "Unknown.Unknown.Unknown"
        g_blnErrorDisplay = False
      End If
    End If
    ClearError
  #End If
End Sub
Public Property Get ErrorMessage() As String
  ErrorMessage = g_strFCError
End Property
Public Sub LogError(Optional strError_a As String = "")
  If Not g_blnFCLogged Then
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
Public Sub RaiseError(Optional strError_a As String = "")
  LogError strError_a
  Err.Raise g_lngFCError, "Unknown.Unknown.Unknown", g_strFCError
End Sub
Public Property Let Unattended(RHS As Boolean)
  g_blnUnattended = RHS
End Property
Private Sub pvtWriteError(strLog_a As String)
  On Error GoTo ErrTrap
  
  Dim intFile As Integer
  Dim strError As String
  
  strError = DateTimeFormOut(DateTimeSystem()) & ", " & g_lngFCError & ", " & g_strFCError
  
  intFile = FreeFile
  Open strLog_a For Append As #intFile
  Write #intFile, strError
  Close #intFile
  Exit Sub
  
ErrTrap:
  ShowMessage "Error", "Fatal error writing to logfile", vbExclamation + vbOKOnly
End Sub

#End If
