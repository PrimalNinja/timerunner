Attribute VB_Name = "modMain"
Option Explicit

Private Const m_NAME = "modMain"

Public Sub Main()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DebugStart"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnContinue As Boolean
  
  g_strAppName = g_APPNAME
  
  blnContinue = True
  If g_APPDEMO Then
    g_lngExpiryDays = GetExpirationDaysDemo()
  Else
    g_lngExpiryDays = GetExpirationDaysProduction()
  End If
  
  If g_lngExpiryDays < 0 Then
    ShowMessage "Attention", g_APPNAME & " has expired." & vbCrLf & vbCrLf & "Please goto www.timerunner.com.au/licensing for more information.", vbOKOnly + vbExclamation
    blnContinue = False
  End If
  
  If blnContinue Then
    If App.PrevInstance Then
      fc.RaiseError g_ERRALREADYRUNNING
    Else
      AppInitialise
      If frmLogin.Login() Then
        If Len(Trim$(g_strUserName)) = 0 Then g_strUserName = g_DEFAULTUSER
        g_lngSplitterSize = Val(OptionUserLoad(g_SETSPLITTERPOSITION))
        Debug.Print g_strUserName, g_lngSplitterSize & ""

        frmMain.ShowForm
      Else
        AppTerminate
      End If
    End If
  End If
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub
