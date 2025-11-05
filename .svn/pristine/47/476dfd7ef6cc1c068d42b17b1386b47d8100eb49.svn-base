Attribute VB_Name = "modDebug"
Option Explicit

Private Const m_NAME = "modDebug"

Public g_blnLogSQL As Boolean 'do we want to log sql statements?
Public g_blnLogSQLNew As Boolean 'permanent log of sql statements

#If optDEBUGFC Then
  Public g_blnProfiling As Boolean 'are we in profiling?
#End If

Public g_lngObjectsCreated As Long
Public g_lngObjectsDestroyed As Long
Public g_lngFunctionsCalled As Long
'purpose:   turn on debug mode depending on the commandline
'entry:     strCommand_a = the commandline
'exit:      none
Public Sub DebugStart(strCommand_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DebugStart"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnResult As Boolean
  
  g_blnLogSQL = CmdFlag(strCommand_a, g_CMDLOGSQL)
  
  #If optDEBUGFC Then
    blnResult = CmdFlag(strCommand_a, g_CMDPROFILE)
    If blnResult Then
      Set g_objObj = New CCollection
      Set g_objFn = New CCollection
    End If
    g_blnProfiling = blnResult
  #End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
'purpose:   turn off debug mode
'entry:     blnLog_a = TRUE if we want to log debug information, FALSE if not
'exit:      none
Public Sub DebugEnd(blnLog_a As Boolean)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DebugEnd"
  #End If
  On Error GoTo ErrTrap
  
  #If optDEBUGFC Then
    If g_blnProfiling Then
      g_blnProfiling = False
      
      If blnLog_a Then
        LogDebug 'log output if required
      End If
    
      Set g_objObj = Nothing
      Set g_objFn = Nothing
    End If
  #End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
'purpose:   log some SQL into the SQL log
'entry:     strSQL_a = the SQL to log
'exit:      none
Public Sub LogSQL(strSQL_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".LogSQL"
  #End If
  On Error GoTo ErrTrap
  
  Dim intFile As Integer
  
  intFile = FreeFile
  Open App.Path & "\logs\sql" & g_FILEEXTLOG For Append As #intFile
  Print #intFile, strSQL_a
  Close #intFile
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
'purpose:   log profiling information
'entry:     intFile_a = the handle of a file to log output to
'exit:      none
Private Sub pvtFnDebug(Optional intFile_a As Integer = 0)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtFnDebug"
  #End If
  On Error GoTo ErrTrap
  
  Dim curAverageTime As Currency
  Dim curTotalTime As Currency
  Dim lngCount As Long
  Dim lngI As Long
  Dim strComponent As String
  Dim strModule As String
  Dim strFunction As String
  
  pvtStrOut intFile_a
  pvtStrOut intFile_a, "functions called during application execution:" & g_lngFunctionsCalled

  If g_objFn.Count > 0 Then
    pvtStrOut intFile_a
    pvtStrOut intFile_a, "functions called:"
    pvtStrOut intFile_a
    
    pvtStrOut intFile_a, StrPad("component", 30) & StrPad("module", 30) & StrPad("function", 30) & StrPad("callcount", 15) & StrPad("totaltime", 15) & StrPad("averagetime", 15)
    pvtStrOut intFile_a, StrPad("---------", 30) & StrPad("------", 30) & StrPad("--------", 30) & StrPad("---------", 15) & StrPad("---------", 15) & StrPad("-----------", 15)
    
    On Error Resume Next 'this is here as we get an overflow if we spent too much time in a function, as this is only for debug purposes it is OK
    For lngI = 1 To g_objFn.Count
      lngCount = g_objFn.Item(lngI).Count
      strFunction = g_objFn.Item(lngI).Name
      strComponent = StrTok(strFunction, ".")
      strModule = StrTok(strFunction, ".")
      curTotalTime = g_objFn.Item(lngI).TotalTime
      curAverageTime = 0
      If lngCount <> 0 Then
        curAverageTime = curTotalTime / lngCount
      End If
      
      pvtStrOut intFile_a, StrPad(strComponent, 30) & StrPad(strModule, 30) & StrPad(strFunction, 30) & StrPad(Format$(lngCount, "#####0"), 15) & StrPad(Format$(curTotalTime, "#####0.0000"), 15) & StrPad(Format$(curAverageTime, "#####0.0000"), 15)
    Next
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
'purpose:   return whether we are within the development environment or not
'entry:     none
'exit:      Result = TRUE if we are, FALSE if not
Public Function VBTest() As Boolean
  On Error GoTo ErrTrap
  
  Dim blnResult As Boolean
  
  Debug.Print 1 / 0
  blnResult = False

VBTestEnd:
  VBTest = blnResult
  Exit Function
  
ErrTrap:
  blnResult = True
  fc.ClearError
  Resume VBTestEnd
End Function
'purpose:   write profiling information to a file
'entry:     intFile_a = the handle to a file to write profiling info
'exit:      none
Private Sub pvtProfileWrite(Optional intFile_a As Integer = 0)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtProfileWrite"
  #End If
  On Error GoTo ErrTrap
  
  Dim curAverageTime As Currency
  Dim curTotalTime As Currency
  Dim dblDateTime As Double
  Dim lngCount As Long
  Dim lngI As Long
  Dim strComponent As String
  Dim strModule As String
  Dim strFunction As String
  
  If g_objFn.Count > 0 Then
    dblDateTime = DateTimeSystem()
    pvtStrOut intFile_a, "date,component,module,function,callcount,totaltime,averagetime"
    On Error Resume Next 'this is here as we get an overflow if we spent too much time in a function, as this is only for debug purposes it is OK
    For lngI = 1 To g_objFn.Count
      lngCount = g_objFn.Item(lngI).Count
      strFunction = g_objFn.Item(lngI).Name
      strComponent = StrTok(strFunction, ".")
      strModule = StrTok(strFunction, ".")
      curTotalTime = g_objFn.Item(lngI).TotalTime
      curAverageTime = 0
      If lngCount <> 0 Then
        curAverageTime = curTotalTime / lngCount
      End If
      
      pvtStrOut intFile_a, DateTimeFormOut(dblDateTime) & "," & strComponent & "," & strModule & "," & strFunction & "," & lngCount & "," & curTotalTime & "," & curAverageTime
    Next
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
'purpose:   log debug information
'entry:     intFile_a = the handle to a file to write profiling info
'exit:      none
Public Sub LogDebug()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".LogDebug"
  #End If
  On Error GoTo ErrTrap
  
  Dim intFile As Integer
  
  intFile = FreeFile
  Open App.Path & "\logs\debug" & g_FILEEXTLOG For Append As #intFile
  
  pvtStrOut intFile
  pvtStrOut intFile, DateTimeFormOut(DateTimeSystem())
  
  pvtFnDebug intFile
  pvtObjDebug intFile
  Close #intFile
  
  intFile = FreeFile
  Open App.Path & "\logs\profile.txt" For Append As #intFile
  pvtProfileWrite intFile
  Close #intFile
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
'purpose:   log profiling information
'entry:     intFile_a = the handle to a file to write profiling info
'exit:      none
Private Sub pvtObjDebug(Optional intFile_a As Integer = 0)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtObjDebug"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long
  
  pvtStrOut intFile_a
  pvtStrOut intFile_a, "objects created during application execution:  " & g_lngObjectsCreated
  pvtStrOut intFile_a, "objects destroyed during application execution:" & g_lngObjectsDestroyed
  pvtStrOut intFile_a, "mismatch of:" & g_lngObjectsCreated - g_lngObjectsDestroyed
  
  If g_objObj.Count > 0 Then
    pvtStrOut intFile_a
    pvtStrOut intFile_a, "mismatched objects:"
    
    For lngI = 1 To g_objObj.Count
      pvtStrOut intFile_a, g_objObj.Item(lngI).Count & " of " & g_objObj.Item(lngI).Name
    Next
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
'purpose:   write a string to a file
'entry:     intFile_a = the handle to a file to write to
'           str_a = the string to output
'exit:      none
Private Sub pvtStrOut(intFile_a As Integer, Optional str_a As String = "")
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtStrOut"
  #End If
  On Error GoTo ErrTrap
  
  If intFile_a = 0 Then
    Debug.Print str_a
  Else
    Print #intFile_a, str_a
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
