Attribute VB_Name = "modStrings"
Option Explicit

Private Const m_NAME = "modStrings"

Private Declare Function GetUserName Lib "advapi32.dll" Alias "GetUserNameA" (ByVal lpbuffer As String, nSize As Long) As Long

Public Function StrTokCount(str_a As String, Optional strDelim_a As String = g_DELIM) As Long
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".StrTokCount"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngCount As Long
  Dim str As String

  lngCount = 0
  str = str_a
  While Len(str) > 0
    StrTok str, strDelim_a
    lngCount = lngCount + 1
  Wend

  StrTokCount = lngCount
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
Public Function FF(str_a As String, lngLength_a As Long) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".FF"
  #End If
  On Error GoTo ErrTrap
  
  Dim strResult As String
  
  strResult = Trim$(str_a)
  
  If lngLength_a > 0 Then
    strResult = Left$(strResult, lngLength_a)
  End If
  
  strResult = Replace(strResult, "'", "''")
  
  FF = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Public Function StrSort(strList_a As String, Optional strDelim_a As String = g_DELIM) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".StrSort"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long
  Dim lngItem As Long
  Dim lngJ As Long
  Dim lngTokens As Long
  Dim str() As String
  Dim strList As String
  Dim strResult As String
  Dim strTemp As String
  
  lngTokens = TokenCount(strList_a, strDelim_a)
  ReDim str(lngTokens) As String
  
  'stick the list into an array
  strList = strList_a
  For lngItem = 1 To lngTokens
    str(lngItem) = StrTok(strList, strDelim_a)
  Next
  
  'bubblesort the list
  For lngI = 1 To lngTokens
    For lngJ = 1 To lngI - 1
      If UCase$(str(lngI)) < UCase$(str(lngJ)) Then
        strTemp = str(lngI)
        str(lngI) = str(lngJ)
        str(lngJ) = strTemp
      End If
    Next
  Next
  
  'create a new list from the sorted array
  For lngItem = 1 To lngTokens
    strResult = strResult & str(lngItem) & strDelim_a
  Next
  strResult = StrRTrunc(strResult, strDelim_a)
  
  StrSort = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
Public Function TokenCount(strList_a As String, Optional strDelim_a As String = g_DELIM) As Long
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TokenCount"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngTokens As Long 'number of tokens
  Dim strList As String 'list
  Dim strToken As String 'token in list
  
  lngTokens = 0
  strList = strList_a
  While Len(strList) > 0
    strToken = StrTok(strList, strDelim_a)
    lngTokens = lngTokens + 1
  Wend
  
  TokenCount = lngTokens
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
Public Function Encrypt2(lngSeed_a As Long, str_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Encrypt2"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long
  Dim lngChar As Long
  Dim str As String
  Dim objResult As New CFastString
  
  objResult.Clear
  str = str_a
  
  Rnd -1
  Randomize lngSeed_a + Len(str)
  For lngI = 1 To Len(str)
    lngChar = (Asc(Mid$(str, lngI, 1)) Xor Fix(Rnd * 256))
    objResult.Append Chr$(lngChar)
  Next
  
  Encrypt2 = StrToHex(objResult.fRead)
  Exit Function

ErrTrap:
  fc.RaiseError
  Resume
End Function

Public Function Decrypt1(lngSeed_a As Long, str_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Decrypt1"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long
  Dim lngChar As Long
  Dim str As String
  'Dim strResult As String
  Dim objResult As New CFastString
  
  'strResult = ""
  objResult.Clear
  str = HexToStr(str_a)
  
  Rnd -1
  Randomize lngSeed_a + Len(str)
  For lngI = 1 To Len(str)
    lngChar = (Asc(Mid$(str, lngI, 1)) - Asc(" ") Xor Fix(Rnd * 93))
    'strResult = strResult & Chr$(Asc(" ") + lngChar)
    objResult.Append Chr$(Asc(" ") + lngChar)
  Next
  
  Decrypt1 = objResult.fRead
  Exit Function

ErrTrap:
  fc.RaiseError
End Function
Public Function Decrypt2(lngSeed_a As Long, str_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Decrypt2"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long
  Dim lngChar As Long
  Dim str As String
  Dim objResult As New CFastString
  
  objResult.Clear
  str = HexToStr(str_a)
  
  Rnd -1
  Randomize lngSeed_a + Len(str)
  For lngI = 1 To Len(str)
    lngChar = (Asc(Mid$(str, lngI, 1)) Xor Fix(Rnd * 256))
    objResult.Append Chr$(lngChar)
  Next
  
  Decrypt2 = objResult.fRead
  Exit Function

ErrTrap:
  fc.RaiseError
End Function
Public Function StrToHex(str_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".StrToHex"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long
  Dim str As String
  Dim strHChar As String
  Dim strResult As String
  
  str = str_a
  strResult = Space$(Len(str) * 2)
  
  For lngI = 1 To Len(str)
    strHChar = Hex$(Asc(Mid$(str, lngI, 1)))
    If Len(strHChar) < 2 Then strHChar = String$(2 - Len(strHChar), "0") & strHChar
    Mid$(strResult, lngI * 2 - 1, 2) = strHChar
  Next
  
  StrToHex = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Public Function HexToStr(str_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".HexToStr"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long
  Dim str As String
  Dim strHChar As String
  Dim strResult As String
  
  str = str_a
  strResult = Space$(Len(str) * 0.5)
  
  For lngI = 1 To Len(str) * 0.5
    strHChar = Mid$(str, lngI * 2 - 1, 2)
    Mid$(strResult, lngI, 1) = Chr$("&h" & strHChar)
  Next
  
  HexToStr = strResult
  Exit Function:
  
ErrTrap:
  fc.RaiseError
End Function

Public Function WindowsLoginGet() As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".WindowsLoginGet"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngSize As Long
  Dim strBuffer As String
  Dim strResult As String
  
  strBuffer = Space$(255)
  lngSize = Len(strBuffer)
  Call GetUserName(strBuffer, lngSize)
  If lngSize > 0 Then
    strResult = Left$(strBuffer, lngSize)
  End If
  
  WindowsLoginGet = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function


Public Function ZStrToVBStr(str_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ZStrToVBStr"
  #End If
  On Error GoTo ErrTrap
  
  Dim intNullPos As Integer
  Dim strResult As String
  
  intNullPos = InStr(str_a, Chr(0))
  
  If intNullPos > 0 Then
    strResult = Left$(str_a, intNullPos - 1)
  Else
    strResult = Trim$(str_a)
  End If
  
  ZStrToVBStr = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function


Public Function TokStr(strList_a As String, str_a As String, Optional strDelim_a As String = g_DELIM) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TokStr"
  #End If
  On Error GoTo ErrTrap
  
  Dim strResult As String
  
  If Len(strList_a) = 0 Then
    strResult = str_a
  Else
    strResult = strList_a & strDelim_a & str_a
  End If
  
  TokStr = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
Public Function StrRTrunc(str_a As String, strTrunc_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".StrRTrunc"
  #End If
  On Error GoTo ErrTrap
  
  Dim strResult As String
  
  strResult = str_a
  If Len(strTrunc_a) < Len(str_a) Then
    If Right$(str_a, Len(strTrunc_a)) = strTrunc_a Then
      strResult = Left$(str_a, Len(str_a) - Len(strTrunc_a))
    End If
  End If
  
  StrRTrunc = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Public Function StrTok(str_a As String, Optional strDelim_a As String = g_DELIM)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".StrTok"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngPos As Long
  Dim strResult As String
  
  lngPos = InStr(str_a, strDelim_a)
  If lngPos > 0 Then
    strResult = Left$(str_a, lngPos - 1)
    str_a = Right$(str_a, Len(str_a) - lngPos - Len(strDelim_a) + 1)
  Else
    strResult = str_a
    str_a = ""
  End If
  
  StrTok = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Public Function CmdFlag(strCommand_a As String, strFlag_a As String) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".CmdFlag"
  #End If
  On Error GoTo ErrTrap
  
  CmdFlag = InStr(UCase$(" " & strCommand_a & " "), " " & UCase$(strFlag_a) & " ") > 0
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Public Function StrPad(str_a As String, lngLength_a As Long) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".StrPad"
  #End If
  On Error GoTo ErrTrap
  
  Dim strResult As String
  
  If Len(str_a) > lngLength_a Then
    strResult = Left$(str_a, lngLength_a)
  Else
    strResult = str_a & Space$(lngLength_a - Len(str_a))
  End If
  
  StrPad = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

