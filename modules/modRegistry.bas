Attribute VB_Name = "MRegistry"
Option Explicit

Private Const m_NAME = "MRegistry"

Public Const g_REG_SZ As Long = 1
Public Const g_HKEY_CURRENT_USER = &H80000001


Private Const m_ERROR_NONE = 0
Private Const m_KEY_ALL_ACCESS = &H3F
Private Const m_REG_DWORD As Long = 4
Private Const m_REG_OPTION_NON_VOLATILE = 0

Private Declare Function RegCloseKey Lib "advapi32.dll" (ByVal hKey As Long) As Long
Private Declare Function RegCreateKeyEx Lib "advapi32.dll" Alias "RegCreateKeyExA" (ByVal hKey As Long, ByVal lpSubKey As String, ByVal Reserved As Long, ByVal lpClass As String, ByVal dwOptions As Long, ByVal samDesired As Long, ByVal lpSecurityAttributes As Long, phkResult As Long, lpdwDisposition As Long) As Long
Private Declare Function RegOpenKeyEx Lib "advapi32.dll" Alias "RegOpenKeyExA" (ByVal hKey As Long, ByVal lpSubKey As String, ByVal ulOptions As Long, ByVal samDesired As Long, phkResult As Long) As Long
Private Declare Function RegQueryValueExLong Lib "advapi32.dll" Alias "RegQueryValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, lpType As Long, lpData As Long, lpcbData As Long) As Long
Private Declare Function RegQueryValueExNULL Lib "advapi32.dll" Alias "RegQueryValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, lpType As Long, ByVal lpData As Long, lpcbData As Long) As Long
Private Declare Function RegQueryValueExString Lib "advapi32.dll" Alias "RegQueryValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, lpType As Long, ByVal lpData As String, lpcbData As Long) As Long
Private Declare Function RegSetValueExLong Lib "advapi32.dll" Alias "RegSetValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal Reserved As Long, ByVal dwType As Long, lpValue As Long, ByVal cbData As Long) As Long
Private Declare Function RegSetValueExString Lib "advapi32.dll" Alias "RegSetValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal Reserved As Long, ByVal dwType As Long, ByVal lpValue As String, ByVal cbData As Long) As Long
'author:    ?
'purpose:   read a registry value for an already opened key
'entry:     lngKey_a = the key handle to read from
'           strValue_a = the name of the value to read
'exit:      varValue_a = the read key value
'           Result = a value that is currently ignored everywhere
'modified:  23/11/2000
'example:   Result = RegValueExGet(lngKey_a, strValue_a, varValue_a)
'
Private Function pvtRegValueExGet(lngKey_a As Long, strValue_a As String, varValue_a As Variant) As Long
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtRegValueExGet"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngResult As Long
  Dim lngSize As Long
  Dim lngType As Long
  Dim lngValue As Long
  Dim strValue As String
    
  ' Determine the size and type of data to be read
  lngResult = RegQueryValueExNULL(lngKey_a, strValue_a, 0&, lngType, 0&, lngSize)
  If lngResult <> m_ERROR_NONE Then
    Error 5
  End If
    
  Select Case lngType
    ' For strings
    Case g_REG_SZ
      strValue = String$(lngSize, 0)
      lngResult = RegQueryValueExString(lngKey_a, strValue_a, 0&, lngType, strValue, lngSize)
      If lngResult = m_ERROR_NONE Then
        varValue_a = Left$(strValue, lngSize - 1)
      Else
        varValue_a = Empty
      End If
    
    ' For DWORDS
    Case m_REG_DWORD
      lngResult = RegQueryValueExLong(lngKey_a, strValue_a, 0&, lngType, lngValue, lngSize)
      If lngResult = m_ERROR_NONE Then
        varValue_a = lngValue
      End If
    
    Case Else
      'all other data types not supported
      lngResult = -1
  End Select
  
  pvtRegValueExGet = lngResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
'author:    ?
'purpose:   set a registry value for an already opened key
'entry:     lngKey_a = the key handle to read from
'           strValue_a = the name of the value to read
'           lngType_a = the datatype of the key to set
'           varValue_a = the key value to write
'exit:      Result = a value that is currently ignored everywhere
'modified:  23/11/2000
'example:   Result = RegValueExSet(lngKey_a, strValue_a, lngType_a, varValue_a)
'
Private Function pvtRegValueExSet(lngKey_a As Long, strValue_a As String, lngType_a As Long, varValue_a As Variant) As Long
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".pvtRegValueExSet"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngResult As Long
  Dim lngValue As Long
  Dim strValue As String
  
  Select Case lngType_a
    Case g_REG_SZ
        strValue = varValue_a & Chr$(0)
        lngResult = RegSetValueExString(lngKey_a, strValue_a, 0&, lngType_a, strValue, Len(strValue))
    
    Case m_REG_DWORD
        lngValue = varValue_a
        lngResult = RegSetValueExLong(lngKey_a, strValue_a, 0&, lngType_a, lngValue, 4)
  
  End Select
  
  pvtRegValueExSet = lngResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
'author:    ?
'purpose:   create a new registry key
'entry:     strKey_a = the name of the key to create
'           lngPredefinedKey_a = the location of the key to create
'exit:      none
'modified:  23/11/2000
'example:   RegCreate strKey_a, lngPredefinedKey_a
'
Public Sub RegCreate(strKey_a As String, lngPredefinedKey_a As Long)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".RegCreate"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngKey As Long
  Dim lngResult As Long
  
  lngResult = RegCreateKeyEx(lngPredefinedKey_a, strKey_a, 0&, vbNullString, m_REG_OPTION_NON_VOLATILE, m_KEY_ALL_ACCESS, 0&, lngKey, lngResult)
  RegCloseKey lngKey
  Exit Sub
  
ErrTrap:
  fc.LogError
  RegCloseKey lngKey
  fc.RaiseError
End Sub
'author:    ?
'purpose:   write a registry value
'entry:     strKey_a = key to write
'           strValue_a = key name to write
'           varValue_a = value to write
'           lngType_a = datatype of value to write
'           lngPredefinedKey_a = location to write to
'exit:      none
'modified:  23/11/2000
'example:   RegWrite strKey_a, strValue_a, varValue_a, lngType_a, lngPredefinedKey_a
'
Public Sub RegWrite(strKey_a As String, strValue_a As String, varValue_a As Variant, lngType_a As Long, lngPredefinedKey_a As Long)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".RegWrite"
  #End If
  On Error GoTo ErrTrap
                        
  Dim lngKey As Long
  Dim lngResult As Long
  
  'open the specified key
  lngResult = RegOpenKeyEx(lngPredefinedKey_a, strKey_a, 0, m_KEY_ALL_ACCESS, lngKey)
  lngResult = pvtRegValueExSet(lngKey, strValue_a, lngType_a, varValue_a)
  RegCloseKey lngKey
  Exit Sub
  
ErrTrap:
  fc.LogError
  RegCloseKey lngKey
  fc.RaiseError
End Sub
'author:    ?
'purpose:   read a registry value
'entry:     strKey_a = key to read
'           strValue_a = key name to read
'           lngPredefinedKey_a = location to read from
'exit:      Result = read value
'modified:  23/11/2000
'example:   RegRead strKey_a, strValue_a, lngPredefinedKey_a
'
Public Function RegRead(strKey_a As String, strValue_a As String, lngPredefinedKey_a As Long) As Variant
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".RegRead"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngKey As Long
  Dim lngResult As Long
  Dim varResult As Variant
  
  lngResult = RegOpenKeyEx(lngPredefinedKey_a, strKey_a, 0, m_KEY_ALL_ACCESS, lngKey)
  lngResult = pvtRegValueExGet(lngKey, strValue_a, varResult)
  RegCloseKey lngKey
  
RegReadEnd:
  RegRead = varResult
  Exit Function
  
ErrTrap:
  RegCloseKey lngKey
  Resume RegReadEnd
End Function
