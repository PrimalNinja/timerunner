Attribute VB_Name = "modFilesystem"
Option Explicit

Private Const m_NAME = "modFilesystem"

Public Const g_FMREAD = 0
Public Const g_FMAPPEND = 1
Public Const g_FMBINARY = 2

Private Const m_SHOWNORMAL = 1
Private Const m_SHOWMAXIMIZED = 3

Private Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long

Private Const m_FILE = "F"
Private Const m_DIR = "D"

Private Type BrowseInfo
     hWndOwner As Long
     pIDLRoot As Long
     pszDisplayName As Long
     lpszTitle As Long
     ulFlags As Long
     lpfnCallback As Long
     lParam As Long
     iImage As Long
End Type
Private Const BIF_RETURNONLYFSDIRS = 1
Private Const MAX_PATH = 260

Private Declare Sub CoTaskMemFree Lib "ole32.dll" (ByVal hMem As Long)
Private Declare Function lstrcat Lib "kernel32" Alias "lstrcatA" (ByVal lpString1 As String, ByVal lpString2 As String) As Long
Private Declare Function SHBrowseForFolder Lib "shell32" (lpbi As BrowseInfo) As Long
Private Declare Function SHGetPathFromIDList Lib "shell32" (ByVal pidList As Long, ByVal lpBuffer As String) As Long

Public Function FSFileList(strList_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".FSFileList"
  #End If
  On Error GoTo ErrTrap
  
  Dim strList As String
  Dim strResult As String
  Dim strType As String
  
  strResult = ""
  strList = strList_a
  While Len(strList) > 0
    strType = StrTok(strList)
    If strType = m_FILE Then
      strResult = strResult + StrTok(strList) + g_DELIM
    End If
  Wend
  
  strResult = StrRTrunc(strResult, g_DELIM)
  FSFileList = StrSort(strResult)
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function


Public Function FSDirList(strList_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".FSDirList"
  #End If
  On Error GoTo ErrTrap
  
  Dim strList As String
  Dim strResult As String
  Dim strType As String
  
  strResult = ""
  strList = strList_a
  While Len(strList) > 0
    strType = StrTok(strList)
    If strType = m_DIR Then
      strResult = strResult + StrTok(strList) + g_DELIM
    End If
  Wend
  
  strResult = StrRTrunc(strResult, g_DELIM)
  FSDirList = StrSort(strResult)
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function


Public Function FSDirectory(strPath_a As String, Optional strWildcards_a As String = "*.*") As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".FSDirectory"
  #End If
  On Error GoTo ErrTrap
  
  Dim strFile As String
  Dim strFiles As String
  Dim strResult As String
  
  strResult = ""
  
  strFile = Dir(FSPathFix(strPath_a) & strWildcards_a, vbNormal)
  While strFile <> ""
    If strFile <> "." And strFile <> ".." Then
      strFile = FF(strFile, 0)
      strResult = strResult + m_FILE + g_DELIM + strFile + g_DELIM
      strFiles = strFiles & strFile & g_DELIM
    End If
  
    strFile = Dir
  Wend
  If Len(strFiles) > 0 Then strFiles = g_DELIM & strFiles
  
  strFile = Dir(strPath_a & "\" & strWildcards_a, vbDirectory)
  While strFile <> ""
    If strFile <> "." And strFile <> ".." Then
      If InStr(strFiles, g_DELIM & strFile & g_DELIM) = 0 Then
        strResult = strResult + m_DIR + g_DELIM + strFile + g_DELIM
      End If
    End If

    strFile = Dir
  Wend
  strResult = StrRTrunc(strResult, g_DELIM)
  
FSDirectoryEnd:
  FSDirectory = strResult
  Exit Function
  
ErrTrap:
  fc.LogError
  strResult = ""
  fc.ClearError
  Resume FSDirectoryEnd
End Function
Public Function FSPathFix(strPath_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".FSPathFix"
  #End If
  On Error GoTo ErrTrap
  
  Dim strResult As String
  
  If Len(strPath_a) > 0 Then
    If Right$(strPath_a, 1) = "\" Then
      strResult = strPath_a
    Else
      strResult = strPath_a & "\"
    End If
  End If

  FSPathFix = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError Error$ & " for path '" & strPath_a & "'"
End Function

Public Function FSSaveSelect(strFilename_a As String, strFilter_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".FSSaveSelect"
  #End If
  On Error GoTo ErrTrap
  
  Dim strResult As String
  
  strResult = ""
  
  frmDummy.cd.FileName = Replace(strFilename_a, "/", "-")
  frmDummy.cd.Filter = strFilter_a
  frmDummy.cd.CancelError = True
  frmDummy.cd.ShowSave
  strResult = frmDummy.cd.FileName
  Unload frmDummy
  
FSSaveSelectEnd:
  FSSaveSelect = strResult
  Exit Function
  
ErrTrap:
  fc.LogError
  strResult = ""
  Unload frmDummy
  fc.ClearError
  Resume FSSaveSelectEnd
End Function

Public Function FSDirSelect(lngHWND_a As Long, strPrompt_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".FSDirSelect"
  #End If
  On Error GoTo ErrTrap
  
  Dim intNull As Integer
  Dim lngIDList As Long
  Dim lngResult As Long
  Dim strResult As String
  Dim udtBI As BrowseInfo

  udtBI.hWndOwner = lngHWND_a
  udtBI.lpszTitle = lstrcat(strPrompt_a, "")
  udtBI.ulFlags = BIF_RETURNONLYFSDIRS
    
  lngIDList = SHBrowseForFolder(udtBI)
  If lngIDList Then
    strResult = String$(MAX_PATH, 0)
    lngResult = SHGetPathFromIDList(lngIDList, strResult)
    CoTaskMemFree lngIDList
    intNull = InStr(strResult, vbNullChar)
    If intNull Then
      strResult = Left$(strResult, intNull - 1)
    End If
  End If
  DoEvents
  
  FSDirSelect = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Public Sub FSDelete(strPath_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".FSDelete"
  #End If
  On Error GoTo ErrTrap
  
  If FSExists(strPath_a, vbNormal) Then
    Kill strPath_a
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError Error$ & " for path '" & strPath_a & "'"
End Sub
Public Function FSExists(strPath_a As String, lngAttributes_a As Long) As Boolean
  On Error GoTo ErrTrap
  
  FSExists = Len(Dir(strPath_a, lngAttributes_a)) > 0
  Exit Function
  
ErrTrap:
  Err.Raise Err.Number
End Function


Public Function SettingFileGetTXT(strPath_a As String, strSetting_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".SettingFileGetTXT"
  #End If
  On Error GoTo ErrTrap
  
  Dim intFile As Integer
  Dim lngSize As Long
  Dim strFile As String
  Dim strResult As String
    
  strResult = ""
  If FSExists(strPath_a, 0) Then
    intFile = FreeFile
    Open strPath_a For Binary As #intFile
    On Error GoTo ErrTrapOpened
    
    strFile = Space$(FileLen(strPath_a))
    Get #intFile, , strFile
    
    StrTok strFile, strSetting_a & "="
    strResult = StrTok(strFile, vbCrLf)
    Close #intFile
  End If
  
  SettingFileGetTXT = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError

ErrTrapOpened:
  fc.LogError
  Close #intFile
  fc.RaiseError
End Function

Public Sub SettingFilePutTXT(strPath_a As String, strSetting_a As String, strValue_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".SettingFilePutTXT"
  #End If
  On Error GoTo ErrTrap
  
  Dim intFile As Integer
  Dim lngSize As Long
  Dim strFile As String
  Dim strNewFile As String
    
  strNewFile = ""
  If FSExists(strPath_a, 0) Then
    If FileLen(strPath_a) = 0 Then
      strNewFile = strSetting_a & "=" & strValue_a & vbCrLf
    End If
  Else
    strNewFile = strSetting_a & "=" & strValue_a & vbCrLf
  End If
  
  If Len(strNewFile) = 0 Then
    strFile = Space$(FileLen(strPath_a))
    intFile = FreeFile
    Open strPath_a For Binary As #intFile
    On Error GoTo ErrTrapOpened
    
    Get #intFile, , strFile
    
    strNewFile = StrTok(strFile, strSetting_a & "=")
    StrTok strFile, vbCrLf
    strNewFile = strNewFile & strSetting_a & "=" & strValue_a & vbCrLf & strFile
    Close #intFile
    On Error GoTo ErrTrap
  End If
  
  intFile = FreeFile
  Open strPath_a For Output As #intFile
  On Error GoTo ErrTrapOpened
  Print #intFile, strNewFile;
  Close #intFile
  Exit Sub
  
ErrTrap:
  fc.RaiseError

ErrTrapOpened:
  fc.LogError
  Close #intFile
  fc.RaiseError
End Sub
Public Sub OptionSystemSave(strCode_a As String, strValue_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".OptionSystemSave"
  #End If
  On Error GoTo ErrTrap
  
  SettingFilePutTXT App.Path & "\" & g_SYSAPPNAMECONFIG, strCode_a, strValue_a
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
Public Sub OptionUserSave(strCode_a As String, strValue_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".OptionUserSave"
  #End If
  On Error GoTo ErrTrap
  
  SettingFilePutTXT App.Path & "\user_" & g_strUserName & g_FILEXTCFG, strCode_a, strValue_a
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
Public Function OptionSystemLoad(strCode_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".OptionSystemLoad"
  #End If
  On Error GoTo ErrTrap
  
  OptionSystemLoad = SettingFileGetTXT(App.Path & "\" & g_SYSAPPNAMECONFIG, strCode_a)
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Public Function OptionUserLoad(strCode_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".OptionUserLoad"
  #End If
  On Error GoTo ErrTrap
  
  OptionUserLoad = SettingFileGetTXT(App.Path & "\user_" & g_strUserName & g_FILEXTCFG, strCode_a)
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
Public Function FSMove(strSrcFile_a As String, strDstFile_a As String) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".FSMove"
  #End If
  On Error GoTo ErrTrap
  
  Name strSrcFile_a As strDstFile_a
  FSMove = True
  Exit Function
  
ErrTrap:
  fc.RaiseError Error$ & " for path '" & strDstFile_a & "'"
End Function

Public Function FSCopy(strSrcFile_a As String, strDstFile_a As String) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".FSCopy"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnResult As Boolean
  
  blnResult = True
  
  FileCopy strSrcFile_a, strDstFile_a
  
FSCopyEnd:
  
  FSCopy = blnResult
  Exit Function
  
ErrTrap:
  blnResult = False
  fc.ClearError
  Resume FSCopyEnd
End Function

'purpose:   execute a program or associted file
'entry:     strPath_a = the path to the program or associated file to execute
'           strParameters_a = the commandline parameters to add to the program
'           blnMaximised_a = TRUE if the program executed is to be maximised, FALSE if not
'exit:      Result = TRUE if the drive is ready, FALSE if not
Public Sub FSExecute(strPath_a As String, strParameters_a As String, blnMaximised_a As Boolean)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".FSExecute"
  #End If
  On Error GoTo ErrTrap
  
  If blnMaximised_a Then
    ShellExecute 0, "Open", strPath_a, strParameters_a, 0&, m_SHOWMAXIMIZED
  Else
    ShellExecute 0, "Open", strPath_a, strParameters_a, 0&, m_SHOWNORMAL
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError Error$ & " for path '" & strPath_a & "'"
End Sub
Public Sub FSDirectoryCreate(strPath_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".FSDirectoryCreate"
  #End If
  On Error GoTo ErrTrap

  If Len(Dir(strPath_a, vbDirectory)) = 0 Then
    MkDir strPath_a
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
