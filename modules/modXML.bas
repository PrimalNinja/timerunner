Attribute VB_Name = "modXML"
Option Explicit

Private Const m_NAME = "modXML"
'purpose:   decode an XML value
'entry:     str_a = an XML value to decode
'exit:      Result = the decoded XML value
Public Function XMLDec(str_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".XMLDec"
  #End If
  On Error GoTo ErrTrap
  
  Dim strResult As String
  
  strResult = str_a
  strResult = Replace(strResult, "&lt;", "<")
  strResult = Replace(strResult, "&gt;", ">")
  strResult = Replace(strResult, "&amp;", "&")
  strResult = Replace(strResult, "&apos;", "'")
  strResult = Replace(strResult, "&quot;", Chr$(34))
  
  XMLDec = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
'purpose:   encode an XML value
'entry:     str_a = an XML value to encode
'exit:      Result = the encoded XML value
Public Function XMLEnc(str_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".XMLEnc"
  #End If
  On Error GoTo ErrTrap
  
  Dim strResult As String
  
  strResult = str_a
  strResult = Replace(strResult, "&", "&amp;") 'note: this *MUST* be first because it is a subset of the others
  strResult = Replace(strResult, "<", "&lt;")
  strResult = Replace(strResult, ">", "&gt;")
  strResult = Replace(strResult, "'", "&apos;")
  strResult = Replace(strResult, Chr$(34), "&quot;")
  
  XMLEnc = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
'purpose:   append an xml tag to a list of tags
'entry:     str_a = the XML tag list to append to
'           strSource_a = the value to encode and add to the list
'           strToken_a = the token to base the added tag on
'exit:      Result = the XML tag list with the additional tag
Public Function XMLTokAppend(str_a As String, strSource_a As String, strToken_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".XMLTokAppend"
  #End If
  On Error GoTo ErrTrap
  
  Dim strValue As String
  Dim strResult As String
  
  strResult = str_a
  strValue = Trim$(XMLTokGet(strSource_a, strToken_a))
  If Len(strValue) > 0 Then
    strResult = strResult & "<" & strToken_a & ">" & XMLEnc(strValue) & "</" & strToken_a & ">"
  'Else
  '  strResult = strResult & "<" & strToken_a & " />"
  End If
  
  XMLTokAppend = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
'purpose:   pop the next value off the XML tag list (normal vb string version)
'entry:     str_a = the XML tag list to pop values from
'           strToken_a = the token to pop off
'exit:      Result = the XML tag list with the additional tag
Public Function XMLTok(str_a As String, strToken_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".XMLTok"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnFound As Boolean
  Dim blnRemove As Boolean
  Dim lngPos As Long
  Dim lngPosN As Long
  Dim strResult As String
  Dim strToken As String
  Dim strTokenN As String
  Dim strTokenE As String
  
  blnFound = False
  blnRemove = False
  
  strResult = ""
  strToken = "<" & strToken_a & ">"
  strTokenN = "<" & strToken_a & " />"
  strTokenE = "</" & strToken_a & ">"
  
  lngPos = InStr(str_a, strToken)
  lngPosN = InStr(str_a, strTokenN)
  
  If lngPos > 0 And lngPosN = 0 Then
    'found a value
    blnFound = True
  ElseIf lngPos > 0 And lngPosN > 0 And lngPos < lngPosN Then
    'found a value
    blnFound = True
  ElseIf lngPos = 0 And lngPosN > 0 Then
    'remove the empty token
    blnRemove = True
  ElseIf lngPos > 0 And lngPosN > 0 And lngPos > lngPosN Then
    'remove the empty token
    blnRemove = True
  End If
  
  If blnFound Then
    StrTok str_a, strToken
    strResult = XMLDec(Trim$(StrTok(str_a, strTokenE)))
  End If
  
  If blnRemove Then
    StrTok str_a, strTokenN
  End If
  
  If Not blnFound And Not blnRemove Then
    str_a = "" 'catch incomplete & invalid tag constructs
  End If
  
  strResult = Replace(strResult, vbCr, "") 'remove cr
  strResult = Replace(strResult, vbLf, "") 'remove lf
  strResult = Replace(strResult, Chr$(9), "") 'remove tabs
  strResult = Trim$(strResult)
  
  XMLTok = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
'purpose:   pop the next value off the XML tag list (fast string version)
'entry:     objStr_a = the XML tag list to pop values from
'           strToken_a = the token to pop off
'exit:      Result = the XML tag list with the additional tag
Public Function XMLTokFast(objStr_a As CFastString, strToken_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".XMLTokFast"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnFound As Boolean
  Dim blnRemove As Boolean
  Dim lngPos As Long
  Dim lngPosN As Long
  Dim strResult As String
  Dim strToken As String
  Dim strTokenN As String
  Dim strTokenE As String
  
  blnFound = False
  blnRemove = False
  
  strResult = ""
  strToken = "<" & strToken_a & ">"
  strTokenN = "<" & strToken_a & " />"
  strTokenE = "</" & strToken_a & ">"
  
  'lngPos = InStr(str_a, strToken)
  lngPos = objStr_a.Find(strToken, 1)
  'lngPosN = InStr(str_a, strTokenN)
  lngPosN = objStr_a.Find(strTokenN, 1)
  
  If lngPos > 0 And lngPosN = 0 Then
    'found a value
    blnFound = True
  ElseIf lngPos > 0 And lngPosN > 0 And lngPos < lngPosN Then
    'found a value
    blnFound = True
  ElseIf lngPos = 0 And lngPosN > 0 Then
    'remove the empty token
    blnRemove = True
  ElseIf lngPos > 0 And lngPosN > 0 And lngPos > lngPosN Then
    'remove the empty token
    blnRemove = True
  End If
  
  If blnFound Then
    'StrTok str_a, strToken
    objStr_a.Delimeter strToken
    objStr_a.Token
    'strResult = XMLDec(Trim$(StrTok(str_a, strTokenE)))
    objStr_a.Delimeter strTokenE
    strResult = objStr_a.Token()
  End If
  
  If blnRemove Then
    'StrTok str_a, strTokenN
    objStr_a.Delimeter strTokenN
    objStr_a.Token
  End If
  
  strResult = Replace(strResult, vbCr, "") 'remove cr
  strResult = Replace(strResult, vbLf, "") 'remove lf
  strResult = Replace(strResult, Chr$(9), "") 'remove tabs
  strResult = Trim$(strResult)
  
  XMLTokFast = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
'purpose:   read a token from the XML tag list (without popping tags off the list) (slow vb string version)
'entry:     str_a = the XML tag list to read values from
'           strToken_a = the token to read
'exit:      Result = the XML tag list with the additional tag
Public Function XMLTokGet(str_a As String, strToken_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".XMLTokGet"
  #End If
  On Error GoTo ErrTrap
  
  Dim str As String
  Dim strToken As String
  
  str = str_a
  strToken = strToken_a
  
  XMLTokGet = XMLTok(str, strToken)
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
'purpose:   read a token from the XML tag list (without popping tags off the list) (fast string version)
'entry:     objStr_a = the XML tag list to read values from
'           strToken_a = the token to read
'exit:      Result = the XML tag list with the additional tag
Public Function XMLTokGetFast(objStr_a As CFastString, strToken_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".XMLTokGetFast"
  #End If
  On Error GoTo ErrTrap
  
  Dim objStr As New CFastString
  Dim strToken As String
  
  objStr.fWrite objStr_a.fRead
  strToken = strToken_a
  
  XMLTokGetFast = XMLTokFast(objStr_a, strToken)
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
