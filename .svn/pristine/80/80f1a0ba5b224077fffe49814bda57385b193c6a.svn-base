Attribute VB_Name = "modWindows"
Option Explicit

Private Const m_NAME = "modWindows"

Public Const GW_HWNDFIRST = 0
Public Const GW_HWNDLAST = 1
Public Const GW_HWNDNEXT = 2
Public Const GW_HWNDPREV = 3
Public Const GW_OWNER = 4
Public Const GW_CHILD = 5

Public Const GW_MAX = 5

Public Const SW_MAXIMIZE = 3
Public Const SW_MINIMIZE = 6
Public Const SW_NORMAL = 1

Public Const MAX_WINDOW_CAPTION_SIZE = 144

Public Type RECT
  Left As Long
  Top As Long
  Right As Long
  Bottom As Long
End Type

Public Type POINTAPI
  x As Long
  y As Long
End Type

Private Const MAX_PATH = 260
Public Const TH32CS_SNAPPROCESS As Long = 2&

Public Type PROCESSENTRY32
   dwSize               As Long 'Specifies the length, in bytes, of the structure.
   cntUsage             As Long 'Number of references to the process.
   th32ProcessID        As Long 'Identifier of the process.
   th32DefaultHeapID    As Long 'Identifier of the default heap for the process.
   th32ModuleID         As Long 'Module identifier of the process. (Associated exe)
   cntThreads           As Long 'Number of execution threads started by the process.
   th32ParentProcessID  As Long 'Identifier of the process that created the process being examined.
   pcPriClassBase       As Long 'Base priority of any threads created by this process.
   dwFlags              As Long 'Reserved; do not use.
   szExeFile            As String * MAX_PATH 'Path and filename of the executable file for the process.
End Type

Public Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Public Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
Public Declare Function WindowFromPoint Lib "user32" (ByVal xPoint As Long, ByVal yPoint As Long) As Long
Public Declare Function FindWindowEx Lib "user32" Alias "FindWindowExA" (ByVal hWnd1 As Long, ByVal hWnd2 As Long, ByVal lpsz1 As String, ByVal lpsz2 As String) As Long
Public Declare Function GetParent Lib "user32" (ByVal hwnd As Long) As Long
Public Declare Function IsWindow Lib "user32" (ByVal hwnd As Long) As Long
Declare Function GetWindow Lib "user32" (ByVal hwnd As Long, ByVal wCmd As Long) As Long
Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
Declare Function GetClassName Lib "user32" Alias "GetClassNameA" (ByVal hwnd As Long, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long
Declare Function GetWindowText Lib "user32" Alias "GetWindowTextA" (ByVal hwnd As Long, ByVal lpString As String, ByVal cch As Long) As Long
Public Declare Function ShowWindow Lib "user32" (ByVal hwnd As Long, ByVal nCmdShow As Long) As Long
Public Declare Function SetFocus Lib "user32" (ByVal hwnd As Long) As Long
Public Declare Function GetForegroundWindow Lib "user32" () As Long
Public Declare Function MoveWindow Lib "user32" (ByVal hwnd As Long, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal bRepaint As Long) As Long
Public Declare Function GetWindowRect Lib "user32" (ByVal hwnd As Long, lpRect As RECT) As Long
Public Declare Function EnumChildWindows Lib "user32" (ByVal hWndParent As Long, ByVal lpEnumFunc As Long, ByVal lParam As Long) As Long
Public Declare Function GetDesktopWindow Lib "user32" () As Long
Public Declare Function GetWindowModuleFileName Lib "user32.dll" Alias "GetWindowModuleFileNameA" (ByVal hwnd As Long, ByVal pszFileName As String, ByVal cchFileNameMax As Long) As Long
Public Declare Function CreateToolhelp32Snapshot Lib "kernel32.dll" (ByVal dwFlags As Long, ByVal th32ProcessID As Long) As Long
Public Declare Function Process32First Lib "kernel32.dll" (ByVal hSnapshot As Long, lppe As PROCESSENTRY32) As Long
Public Declare Function Process32Next Lib "kernel32.dll" (ByVal hSnapshot As Long, lppe As PROCESSENTRY32) As Long
Public Declare Sub CloseHandle Lib "kernel32" (ByVal hPass As Long)

Public Const g_HANDLEPREFIX = "H"

Public g_objWindowList As New CCollection 'window list of all windows's windows
Public g_dblInactivityStart As Double 'inactivity start date/time

Private m_objTrackedWindow As CWindow 'the window which being tracked (currently in the foreground)
Private m_lngTrackedWindow As Long 'tracked window's handle
Public Function ProcessListUpdate(dblDateTime_a As Double) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ProcessListGet"
  #End If
  On Error GoTo ErrTrap
  
  Dim processInfo As PROCESSENTRY32   ' information about a process in that list
  Dim hSnapshot   As Long             ' handle to the snapshot of the process list
  Dim success     As Long             ' success of having gotten info on another process
  Dim retval      As Long             ' generic return value
  Dim exeName     As String           ' filename of the process
  
  Dim blnRefresh As Boolean
  Dim lngI As Long
  Dim objActivity As CActivity
  Dim objWindow As CWindow
  Dim strActivityID As String
ProcessListUpdate = ApplicationListUpdate(dblDateTime_a)
Exit Function
  blnRefresh = False
  
  'clear the process handles so we know that they are still live later on
  For lngI = 1 To g_objProcessList.Count
    Set objWindow = g_objProcessList.Item(lngI)
    objWindow.hwnd = 0
  Next
  
  ' First, make a snapshot of the current process list.
  hSnapshot = CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0)
  
  ' Get information about the first process in the list.
  processInfo.dwSize = Len(processInfo)
  success = Process32First(hSnapshot, processInfo)
  
  ' Make sure a handle was returned.
  If hSnapshot = -1 Then
    Debug.Print "Unable to take snapshot of process list!"
  Else
    ' Loop for each process on the list.
    Do While success <> 0
      ' Extract the filename of the process (i.e., remove the empty space)
      exeName = Left$(processInfo.szExeFile, InStr(processInfo.szExeFile, vbNullChar) - 1)
      
      'TODO: we should translate exeName + some vendor info into an actual application, need to work out some way to not double up on time when multiple processes relate to a single app
      
      If exeName <> "[System Process]" Then
        strActivityID = ActivityGetIDByName(exeName)
        If Len(strActivityID) > 0 Then
          Set objActivity = g_objActivityList.Item(strActivityID)
        Else
          Set objActivity = New CActivity
          objActivity.hwnd = processInfo.th32ProcessID
          objActivity.Name = exeName
          
          g_objActivityList.Add objActivity, objActivity.ActivityID
          blnRefresh = True
        End If
        
        If g_objProcessList.Exists(g_HANDLEPREFIX & exeName) Then
          Set objWindow = g_objProcessList.Item(g_HANDLEPREFIX & exeName)
          objWindow.hwnd = processInfo.th32ProcessID
          
          'add the timeframe
          If Not objWindow.Activity Is Nothing Then
            objWindow.TrackStop dblDateTime_a
          End If
          Set objWindow.Activity = objActivity 'the window is now tracked against an activity
          objWindow.TrackStart dblDateTime_a
        Else
          Set objWindow = New CWindow
          objWindow.hwnd = processInfo.th32ProcessID
          
          Set objWindow.Activity = objActivity 'the window is now tracked against an activity
          objWindow.TrackStart dblDateTime_a
          objWindow.Name = exeName
          g_objProcessList.Add objWindow, g_HANDLEPREFIX & exeName
        End If
      End If
      
      ' Get information about the next process, if there is one.
      processInfo.dwSize = Len(processInfo)
      success = Process32Next(hSnapshot, processInfo)
    Loop
    
    'stop tracking anything not loaded anymore
    For lngI = 1 To g_objProcessList.Count
      Set objWindow = g_objProcessList.Item(lngI)
      If objWindow.hwnd = 0 Then
        If Not objWindow.Activity Is Nothing Then
          objWindow.TrackStop dblDateTime_a
          Set objWindow.Activity = Nothing
        End If
        'Debug.Print objWindow.Name
      End If
    Next
    
    ' Destroy the snapshot, now that we no longer need it.
    CloseHandle hSnapshot
  End If
  
  ProcessListUpdate = blnRefresh
  Exit Function
  
ErrTrap:
  fc.RaiseError
  Resume
End Function
Public Function ApplicationListUpdate(dblDateTime_a As Double) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ApplicationListUpdate"
  #End If
  On Error GoTo ErrTrap
  
'  Dim processInfo As PROCESSENTRY32   ' information about a process in that list
'  Dim hSnapshot   As Long             ' handle to the snapshot of the process list
'  Dim success     As Long             ' success of having gotten info on another process
'  Dim retval      As Long             ' generic return value
  Dim exeName     As String           ' filename of the process
  
  Dim blnRefresh As Boolean
  Dim hwnd As Long
  Dim lngI As Long
  Dim objActivity As CActivity
  Dim objWindow As CWindow
  Dim strActivityID As String
  Dim strCaption As String
  
  blnRefresh = False
  
  'clear the process handles so we know that they are still live later on
  For lngI = 1 To g_objProcessList.Count
    Set objWindow = g_objProcessList.Item(lngI)
    objWindow.hwnd = 0
  Next
  
  ' First, make a snapshot of the current process list.
'*  hSnapshot = CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0)
  hwnd = FindWindow("PROGMAN", "Program Manager")
  hwnd = GetWindow(hwnd, GW_HWNDFIRST)
  
  ' Get information about the first process in the list.
'*  processInfo.dwSize = Len(processInfo)
'*  success = Process32First(hSnapshot, processInfo)
  
  ' Make sure a handle was returned.
'*  If hSnapshot = -1 Then
'*    Debug.Print "Unable to take snapshot of process list!"
'*  Else
    ' Loop for each process on the list.
'*    Do While success <> 0
    While hwnd <> 0
      strCaption = Space$(MAX_WINDOW_CAPTION_SIZE + 1)
      GetWindowText hwnd, strCaption, MAX_WINDOW_CAPTION_SIZE
      strCaption = ZStrToVBStr(strCaption)
      
      ' Extract the filename of the process (i.e., remove the empty space)
'*      exeName = Left$(processInfo.szExeFile, InStr(processInfo.szExeFile, vbNullChar) - 1)
      exeName = strCaption
      
      'TODO: we should translate exeName + some vendor info into an actual application, need to work out some way to not double up on time when multiple processes relate to a single app
      
      If exeName <> "[System Process]" And Trim$(exeName) <> "" Then
        strActivityID = ActivityGetIDByName(exeName)
        If Len(strActivityID) > 0 Then
          Set objActivity = g_objActivityList.Item(strActivityID)
        Else
          Set objActivity = New CActivity
          objActivity.hwnd = hwnd '* processInfo.th32ProcessID
          objActivity.Name = exeName
          
          g_objActivityList.Add objActivity, objActivity.ActivityID
          blnRefresh = True
        End If
        
        If g_objProcessList.Exists(g_HANDLEPREFIX & exeName) Then
          Set objWindow = g_objProcessList.Item(g_HANDLEPREFIX & exeName)
          objWindow.hwnd = hwnd '* processInfo.th32ProcessID
          
          'add the timeframe
          If Not objWindow.Activity Is Nothing Then
            objWindow.TrackStop dblDateTime_a
          End If
          Set objWindow.Activity = objActivity 'the window is now tracked against an activity
          objWindow.TrackStart dblDateTime_a
        Else
          Set objWindow = New CWindow
          objWindow.hwnd = hwnd '* processInfo.th32ProcessID
          
          Set objWindow.Activity = objActivity 'the window is now tracked against an activity
          objWindow.TrackStart dblDateTime_a
          objWindow.Name = exeName
          g_objProcessList.Add objWindow, g_HANDLEPREFIX & exeName
        End If
      End If
      
      ' Get information about the next process, if there is one.
'*      processInfo.dwSize = Len(processInfo)
'*      success = Process32Next(hSnapshot, processInfo)
'*    Loop
      hwnd = GetWindow(hwnd, GW_HWNDNEXT)
    Wend
    
    'stop tracking anything not loaded anymore
    For lngI = 1 To g_objProcessList.Count
      Set objWindow = g_objProcessList.Item(lngI)
      If objWindow.hwnd = 0 Then
        If Not objWindow.Activity Is Nothing Then
          objWindow.TrackStop dblDateTime_a
          Set objWindow.Activity = Nothing
        End If
        'Debug.Print objWindow.Name
      End If
    Next
    
    ' Destroy the snapshot, now that we no longer need it.
'*    CloseHandle hSnapshot
'*  End If
  
  ApplicationListUpdate = blnRefresh
  Exit Function
  
ErrTrap:
  fc.RaiseError
  Resume
End Function

'track time against a window, if the window we want to track differs to the current one being tracked
Public Sub WindowTrack(objWindow_a As CWindow, dblDateTime_a As Double)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".WindowTrack"
  #End If
  On Error GoTo ErrTrap
  
  If g_LICENCERUNNER Then
    ProcessListUpdate dblDateTime_a
    Exit Sub
  End If

  Dim lngI As Long
  Dim objTrackedActivity As CActivity
  
  If objWindow_a.hwnd <> m_lngTrackedWindow Then
    'changing windows, add the parent to the new one
    If Not m_objTrackedWindow Is Nothing Then
      Set objTrackedActivity = m_objTrackedWindow.Activity
      ParentHistoryAdd objTrackedActivity.ActivityID
    End If
    
    'if we have a change in windows, stop tracking the previously tracked one
    WindowTrackStop dblDateTime_a
    
    'track the new one
    Set m_objTrackedWindow = objWindow_a
    
    m_objTrackedWindow.TrackStart dblDateTime_a
    
    m_lngTrackedWindow = m_objTrackedWindow.hwnd
'Debug.Print "tracking:" & m_objTrackedWindow.Name,
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

'stop tracking time against a window if we were tracking, add the time since tracking started
Public Sub WindowTrackStop(dblDateTime_a As Double)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".WindowTrackStop"
  #End If
  On Error GoTo ErrTrap
  
  If g_LICENCERUNNER Then
    ProcessListUpdate dblDateTime_a
    Exit Sub
  End If

  If Not m_objTrackedWindow Is Nothing Then
    m_objTrackedWindow.TrackStop dblDateTime_a
    g_dblInactivityStart = dblDateTime_a
    
    Set m_objTrackedWindow = Nothing
    m_lngTrackedWindow = 0
  End If
  Exit Sub
   
ErrTrap:
  fc.RaiseError
End Sub


'checks the forground window against the fullwindowlist, if it doesn't exist, it scans the full windowslist first
'returns TRUE if the unassigned window list changes
Public Function WindowTimerProcess() As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".WindowTimerProcess"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnRefresh As Boolean
  Dim dblDateTime As Double
  Dim hwnd As Long
  Dim objActivity As CActivity
  Dim objParent As CString
  Dim objTrackedActivity As CActivity
  Dim objWindow As CWindow
  Dim strCaption As String
  
  If g_LICENCERUNNER Then
    dblDateTime = DateTimeSystem()
    WindowTimerProcess = ProcessListUpdate(dblDateTime)
    Exit Function
  End If

  blnRefresh = False
  
  'get the foreground window
  hwnd = GetForegroundWindow()
  dblDateTime = DateTimeSystem()

  'if it doesn't exist within the full window list, re-fetch the full window list
  
  'should find a better way to check caption changes than every single time refreshing the window list
  If Not g_objWindowList.Exists(g_HANDLEPREFIX & hwnd) Then
    WindowFullListGet
  End If
  
'  example getting process lists for licencerunner
'
'  For lngI = 1 To g_objWindowList.Count
'    Set objWindow = g_objWindowList.Item(lngI)
'    strCaption = Space$(MAX_WINDOW_CAPTION_SIZE + 1)
'    GetWindowText objWindow.hwnd, strCaption, MAX_WINDOW_CAPTION_SIZE
'    strCaption = ZStrToVBStr(strCaption)
'    Debug.Print strCaption
'  Next
  
  'handle caption renaming
  strCaption = Space$(MAX_WINDOW_CAPTION_SIZE + 1)
  GetWindowText hwnd, strCaption, MAX_WINDOW_CAPTION_SIZE
  strCaption = ZStrToVBStr(strCaption)
  
  Set objParent = Nothing
  If Len(strCaption) > 0 Then
    If g_objWindowList.Exists(g_HANDLEPREFIX & hwnd) Then
      Set objWindow = g_objWindowList.Item(g_HANDLEPREFIX & hwnd) 'fetch existing window by handle so we can later rename it if necessary
      'if there is a caption change, then stop tracking against the current activity
      If strCaption <> objWindow.Name Then
        
        'when we have a window change we need to work out what the parent is that we were tracking before we stop tracking it
        If Not m_objTrackedWindow Is Nothing Then
          Set objParent = New CString
          Set objTrackedActivity = m_objTrackedWindow.Activity
          If Not objTrackedActivity Is Nothing Then
            objParent.Value = objTrackedActivity.ActivityID
          End If
        End If
        
        WindowTrackStop dblDateTime 'stop tracking our parent
        
        Set objWindow.Activity = Nothing 'stop tracking against the activity
        objWindow.Name = strCaption
      End If
    End If
  End If
  
  'now hopefully it will exist within the full window list, try fetch it
  Set objWindow = g_objWindowList.Item(g_HANDLEPREFIX & hwnd)

  If Not objWindow Is Nothing Then
    'check if the window is already tracking against an activity
    If objWindow.Activity Is Nothing Then
      'start tracking against an activity
      Set objActivity = New CActivity
      objActivity.hwnd = objWindow.hwnd
      objActivity.Name = objWindow.Name
      
      If Not objParent Is Nothing Then
        ParentHistoryAdd objParent.Value
      End If
      
      g_objActivityList.Add objActivity, objActivity.ActivityID
      Set objWindow.Activity = objActivity
      blnRefresh = True
      ProcessRules True
    End If
    
    'ensure we are tracking
    WindowTrack objWindow, dblDateTime

  Else
    'stop tracking if we have an window-less handle (eg: start menu)
    WindowTrackStop dblDateTime
  End If
  
  WindowTimerProcess = blnRefresh
  Exit Function
  
ErrTrap:
  fc.RaiseError
  Resume
End Function

Public Sub WindowFullListGet()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".WindowFullListGet"
  #End If
  On Error GoTo ErrTrap
  
  Dim hwnd As Long
  Dim objCursor As New CCursor
  Dim objActivity As CActivity
  Dim objWindow As CWindow
  Dim strActivityID As String
  Dim strCaption As String
  Dim t As Double
  
  t = Timer
  hwnd = FindWindow("PROGMAN", "Program Manager")
  hwnd = GetWindow(hwnd, GW_HWNDFIRST)
          
  While hwnd <> 0
    strCaption = Space$(MAX_WINDOW_CAPTION_SIZE + 1)
    GetWindowText hwnd, strCaption, MAX_WINDOW_CAPTION_SIZE
    strCaption = ZStrToVBStr(strCaption)
    
    If Len(strCaption) > 0 Then
      If g_objWindowList.Exists(g_HANDLEPREFIX & hwnd) Then
'        Set objWindow = g_objWindowList.Item(g_HANDLEPREFIX & hwnd) 'fetch existing window by handle so we can later rename it if necessary
'        'if there is a caption change, then lose the handle and create a new window
'        If strCaption <> objWindow.Name Then
'          g_objWindowList.Remove g_HANDLEPREFIX & hwnd 'remove old entry
'
'          'add again with new caption
'          Set objWindow = New CWindow
'          objWindow.hwnd = hwnd
'          objWindow.ProjectID = ""
'          objWindow.TaskID = ""
'        End If
'        objWindow.Name = strCaption
'        g_objWindowList.Add objWindow, g_HANDLEPREFIX & hwnd
      Else
        objCursor.CursorBusy
        'try find the window by caption in the activity list (including unassigned) and use it if found
        strActivityID = ActivityGetIDByName(strCaption)
        If Len(strActivityID) > 0 Then
          Set objActivity = g_objActivityList.Item(strActivityID)
          objActivity.hwnd = hwnd
        End If
        
        Set objWindow = New CWindow
        objWindow.hwnd = hwnd
        Set objWindow.Activity = objActivity 'the window is now tracked against an activity
        objWindow.Name = strCaption
        g_objWindowList.Add objWindow, g_HANDLEPREFIX & hwnd
      End If
    End If
    
    hwnd = GetWindow(hwnd, GW_HWNDNEXT)
    'Debug.Print strCaption
  Wend
  'Debug.Print (Timer - t)
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


