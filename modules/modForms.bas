Attribute VB_Name = "modForms"
Option Explicit

Private Const m_NAME = "modForms"

Private Declare Sub keybd_event Lib "user32" (ByVal bVk As Byte, ByVal bScan As Byte, ByVal dwFlags As Long, ByVal dwExtraInfo As Long)
Private Const KEYEVENTF_KEYUP = &H2
Private Const VK_ALT = &H12
Private Const VK_TAB = &H9
Public Sub FormInputNumeric(intKey_a As Integer, blnInteger_a As Boolean)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".FormInputNumeric"
  #End If
  On Error GoTo ErrTrap
  
  If blnInteger_a Then
    If Not ((intKey_a >= Asc("0") And intKey_a <= Asc("9")) Or intKey_a = vbKeyBack) Then
      intKey_a = 0
    End If
  Else
    If Not ((intKey_a >= Asc("0") And intKey_a <= Asc("9")) Or intKey_a = vbKeyBack Or intKey_a = Asc(".")) Then
      intKey_a = 0
    End If
  End If
  Exit Sub

ErrTrap:
  fc.RaiseError
End Sub
Public Sub SetCaption(frm_a As Form, strSuffix_a As String)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".SetCaption"
  #End If
  On Error GoTo ErrTrap
  
  If Len(strSuffix_a) > 0 Then
    frm_a.Caption = g_APPNAME & " - " & strSuffix_a
  Else
    frm_a.Caption = g_APPNAME
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Public Sub ListViewSetFirst(ctlListView_a As ListView, objListItem_a As ListItem)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".ListViewSetFirst"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnFound As Boolean
  Dim lngI As Long
  
  blnFound = False
  lngI = 1
  If Not ctlListView_a.GetFirstVisible Is Nothing Then
    While Not ctlListView_a.GetFirstVisible.Key = objListItem_a.Key And lngI < ctlListView_a.ListItems.Count
      ctlListView_a.ListItems(lngI).EnsureVisible
      If ctlListView_a.GetFirstVisible.Key = objListItem_a.Key Then
        blnFound = True
      End If
      lngI = lngI + 1
    Wend
    
    If Not blnFound Then
      ctlListView_a.ListItems(1).EnsureVisible
    End If
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
  Resume
End Sub


Public Sub FormAltTab(lngRandomTabs_a As Long)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".FormAltTab"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngI As Long
  Dim lngTabs As Long
  
  ' Press Alt.
  keybd_event VK_ALT, 0, 0, 0
  DoEvents

  If lngRandomTabs_a > 1 Then
    lngTabs = Int((lngRandomTabs_a * Rnd) + 1)
  Else
    lngTabs = lngRandomTabs_a
  End If

  For lngI = 1 To lngTabs
    ' Press Tab.
    keybd_event VK_TAB, 1, 0, 0
    DoEvents
  Next
  
  ' Release Alt.
  keybd_event VK_ALT, 0, KEYEVENTF_KEYUP, 0
  DoEvents
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
Public Sub FormCentre(frmParent_a As Form, frm_a As Form)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".FormCentre"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngCX As Long
  Dim lngCY As Long
  
  If Not frmParent_a Is Nothing Then
    lngCX = frmParent_a.Width * 0.5 + frmParent_a.Left
    lngCY = frmParent_a.Height * 0.5 + frmParent_a.Top
  Else
    lngCX = Screen.Width * 0.5
    lngCY = Screen.Height * 0.5
  End If
  
  frm_a.Left = lngCX - frm_a.Width * 0.5
  frm_a.Top = lngCY - frm_a.Height * 0.5
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

