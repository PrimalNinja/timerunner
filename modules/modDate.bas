Attribute VB_Name = "modDate"
Option Explicit

Private Const m_NAME = "modDate"

'internal delimeter
Public Const g_DATEDELIM = "/" 'date delimeter used for user date input validation
Public Const g_TIMEDELIM = ":" 'time delimeter used for user time input validation

Private Type typSystemDateTime
  intYear As Integer
  intMonth As Integer
  intDayOfWeek As Integer
  intDay As Integer
  intHour As Integer
  intMinute As Integer
  intSecond As Integer
  intMilliseconds As Integer
End Type

Private Declare Function GetDateFormat Lib "kernel32" Alias "GetDateFormatA" (ByVal Locale As Long, ByVal dwFlags As Long, lpDate As typSystemDateTime, ByVal lpFormat As String, ByVal lpDateStr As String, ByVal cchDate As Long) As Long
Private Declare Function GetTimeFormat Lib "kernel32" Alias "GetTimeFormatA" (ByVal Locale As Long, ByVal dwFlags As Long, lpTime As typSystemDateTime, ByVal lpFormat As String, ByVal lpTimeStr As String, ByVal cchTime As Long) As Long
Private Declare Sub GetLocalTime Lib "kernel32.dll" (lpSystemTime As typSystemDateTime)

Private Const DATE_SHORTDATE = &H1
Private Const DATE_LONGDATE = &H2

Public Const DATE_STANDARD = "dd-MMM-yyyy"
Public Const DATE_INTERNATIONAL = "yyyy/MM/dd"
Public Const DATE_REPORT = "dd MMM yyyy"

Public Const TIME_REPORT = "hh:nn:ss"
'purpose:   return the difference between two date/times in the specified period unit
'entry:     dblDateTime1_a = date/time 1
'           dblDateTime2_a = date/time 2
'           strPeriod_a = the period unit to have the difference returned in, ie: s = seconds, n = minutes, h = hour etc...
'exit:      Result = the difference between the two date/times
Public Function CDateTimeDiff(dblDateTime1_a As Double, dblDateTime2_a As Double, strPeriod_a As String) As Double
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".CDateTimeDiff"
  #End If
  On Error GoTo ErrTrap

  Dim dte1 As Date
  Dim dte2 As Date
  
  dte1 = DateTimeToVBDate(dblDateTime1_a)
  dte2 = DateTimeToVBDate(dblDateTime2_a)
  CDateTimeDiff = DateDiff(strPeriod_a, dte1, dte2)
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
'purpose:   return the current system date/time in the export format
'entry:     none
'exit:      Result = the system date/time in the export format
Public Function DateSystemExportOut() As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DateSystemExportOut"
  #End If
  On Error GoTo ErrTrap

  Dim dte As Date
  
  dte = DateTimeToVBDate(DateTimeSystem())
  'note the replace below is required due to a silly bug in VB that changes / to whatever the date separator is
  'specified in the control panel, even though it is explicitly specified in code!
  DateSystemExportOut = Replace(Format$(dte, "dd_mm_yyyy hh:mm:ss"), "_", "/")
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
'purpose:   return a specified date in the format configured in the PC's control panel 'short date' format
'entry:     lngDate_a = the date to convert
'exit:      Result = the date formatted to that of the PC's control panel settings
Public Function DateToPCDateShort(lngDate_a As Long) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DateToPCDateShort"
  #End If
  On Error GoTo ErrTrap

  Dim lngBufferLen As Long  ' length of the buffer for the formatted date string
  Dim strDate As String     ' receives the formatted date string
  Dim strFormat As String
  Dim strResult As String
  Dim udtSystemDate As typSystemDateTime

  Const BUFFLENMAX = 255
  
  Dim strDD As String
  Dim strMM As String
  Dim strYYYY As String
  Dim strHH As String
  Dim strNN As String
  Dim strSS As String
  
  strDate = lngDate_a & ""
  If Len(strDate) < 8 Then strDate = strDate & String$(8 - Len(strDate), "0")
  
  strDD = Mid$(strDate, 7, 2)
  strMM = Mid$(strDate, 5, 2)
  strYYYY = Mid$(strDate, 1, 4)
  
  If Val(strDD) = 0 Then strDD = "01"
  If Val(strMM) = 0 Then strMM = "01"
  If Val(strYYYY) = 0 Then strYYYY = "1900"
  
  udtSystemDate.intYear = Val(strYYYY)
  udtSystemDate.intMonth = Val(strMM)
  udtSystemDate.intDayOfWeek = 0
  udtSystemDate.intDay = Val(strDD)
  udtSystemDate.intHour = 0
  udtSystemDate.intMinute = 0
  udtSystemDate.intSecond = 0
  udtSystemDate.intMilliseconds = 0
  
  strDate = Space$(BUFFLENMAX)
  lngBufferLen = GetDateFormat(0, DATE_SHORTDATE, udtSystemDate, strFormat, strDate, BUFFLENMAX)

  If lngBufferLen > 0 Then
    strResult = Left$(strDate, lngBufferLen - 1) ' -1, an extra character is placed on the end.
  Else
    strResult = ""
  End If

  DateToPCDateShort = strResult
  Exit Function

ErrTrap:
  fc.RaiseError
End Function
'purpose:   format a date for reporting using a standard date format
'entry:     lngDate_a = the date to format for reporting
'           strFormat_a = the format to use
'exit:      Result = the date formated for reporting
Public Function DateReportOut(lngDate_a As Long, strFormat_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DateReportOut"
  #End If
  On Error GoTo ErrTrap

  Dim lngBufferLen As Long  ' length of the buffer for the formatted date string
  Dim strDate As String     ' receives the formatted date string
  Dim strFormat As String
  Dim strResult As String
  Dim udtSystemDate As typSystemDateTime

  Const BUFFLENMAX = 255
  
  Dim strDD As String
  Dim strMM As String
  Dim strYYYY As String
  Dim strHH As String
  Dim strNN As String
  Dim strSS As String
  
  strDate = lngDate_a & ""
  If Len(strDate) < 8 Then strDate = strDate & String$(8 - Len(strDate), "0")
  
  strDD = Mid$(strDate, 7, 2)
  strMM = Mid$(strDate, 5, 2)
  strYYYY = Mid$(strDate, 1, 4)
  
  If Val(strDD) = 0 Then strDD = "01"
  If Val(strMM) = 0 Then strMM = "01"
  If Val(strYYYY) = 0 Then strYYYY = "1900"
  
  udtSystemDate.intYear = Val(strYYYY)
  udtSystemDate.intMonth = Val(strMM)
  udtSystemDate.intDayOfWeek = 0
  udtSystemDate.intDay = Val(strDD)
  udtSystemDate.intHour = 0
  udtSystemDate.intMinute = 0
  udtSystemDate.intSecond = 0
  udtSystemDate.intMilliseconds = 0
  
  strDate = Space$(BUFFLENMAX)
  lngBufferLen = GetDateFormat(0, 0, udtSystemDate, strFormat_a, strDate, BUFFLENMAX) 'this line forces the date into 1 Feb 2002 format

  If lngBufferLen > 0 Then
    strResult = Left$(strDate, lngBufferLen - 1) ' -1, an extra character is placed on the end.
  Else
    strResult = ""
  End If

  DateReportOut = strResult
  Exit Function

ErrTrap:
  fc.RaiseError
End Function

'purpose:   return a specified date in the format configured in the PC's control panel 'long date' format
'entry:     lngDate_a = the date to convert
'exit:      Result = the date formatted to that of the PC's control panel settings
Public Function DateToPCDateLong(lngDate_a As Long) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DateToPCDateLong"
  #End If
  On Error GoTo ErrTrap

  Dim lngBufferLen As Long  ' length of the buffer for the formatted date string
  Dim strDate As String     ' receives the formatted date string
  Dim strFormat As String
  Dim strResult As String
  Dim udtSystemDate As typSystemDateTime

  Const BUFFLENMAX = 255
  
  Dim strDD As String
  Dim strMM As String
  Dim strYYYY As String
  Dim strHH As String
  Dim strNN As String
  Dim strSS As String
  
  strDate = lngDate_a & ""
  If Len(strDate) < 8 Then strDate = strDate & String$(8 - Len(strDate), "0")
  
  strDD = Mid$(strDate, 7, 2)
  strMM = Mid$(strDate, 5, 2)
  strYYYY = Mid$(strDate, 1, 4)
  
  If Val(strDD) = 0 Then strDD = "01"
  If Val(strMM) = 0 Then strMM = "01"
  If Val(strYYYY) = 0 Then strYYYY = "1900"
  
  udtSystemDate.intYear = Val(strYYYY)
  udtSystemDate.intMonth = Val(strMM)
  udtSystemDate.intDayOfWeek = 0
  udtSystemDate.intDay = Val(strDD)
  udtSystemDate.intHour = 0
  udtSystemDate.intMinute = 0
  udtSystemDate.intSecond = 0
  udtSystemDate.intMilliseconds = 0
  
  strDate = Space$(BUFFLENMAX)
  lngBufferLen = GetDateFormat(0, DATE_LONGDATE, udtSystemDate, strFormat, strDate, BUFFLENMAX) 'this line returns the date in regional settings long format

  If lngBufferLen > 0 Then
    strResult = Left$(strDate, lngBufferLen - 1) ' -1, an extra character is placed on the end.
  Else
    strResult = ""
  End If

  DateToPCDateLong = strResult
  Exit Function

ErrTrap:
  fc.RaiseError
End Function

'purpose:   return a specified date/time in the format configured in the PC's control panel 'time' format
'entry:     lngDate_a = the date to convert
'exit:      Result = the date/time formatted to that of the PC's control panel settings
Public Function DateTimeToPCTime(dblDateTime_a As Double) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DateTimeToPCTime"
  #End If
  On Error GoTo ErrTrap

  Dim lngBufferLen As Long  ' length of the buffer for the formatted date string
  Dim strDate As String     ' receives the formatted date string
  Dim strFormat As String
  Dim strResult As String
  Dim udtSystemTime As typSystemDateTime

  Const BUFFLENMAX = 255
  
  Dim strDD As String
  Dim strMM As String
  Dim strYYYY As String
  Dim strHH As String
  Dim strNN As String
  Dim strSS As String
  
  strDate = dblDateTime_a & ""
  If Len(strDate) < 14 Then strDate = strDate & String$(14 - Len(strDate), "0")
  
  strDD = Mid$(strDate, 7, 2)
  strMM = Mid$(strDate, 5, 2)
  strYYYY = Mid$(strDate, 1, 4)
  strHH = Mid$(strDate, 9, 2)
  strNN = Mid$(strDate, 11, 2)
  strSS = Mid$(strDate, 13, 2)
  
  udtSystemTime.intYear = 0
  udtSystemTime.intMonth = 0
  udtSystemTime.intDayOfWeek = 0
  udtSystemTime.intDay = 0
  udtSystemTime.intHour = Val(strHH)
  udtSystemTime.intMinute = Val(strNN)
  udtSystemTime.intSecond = Val(strSS)
  udtSystemTime.intMilliseconds = 0
  
  strDate = Space$(BUFFLENMAX)
  lngBufferLen = GetTimeFormat(0, 0, udtSystemTime, strFormat, strDate, BUFFLENMAX)

  If lngBufferLen > 0 Then
    strResult = Left$(strDate, lngBufferLen - 1) ' -1, an extra character is placed on the end.
  Else
    strResult = ""
  End If

  DateTimeToPCTime = strResult
  Exit Function

ErrTrap:
  fc.RaiseError
End Function
'purpose:   return the date portion of a date/time
'entry:     dblDateTime_a = the date/time to retrieve the date portion of
'exit:      Result = the date portion of the specified date/time
Public Function DateTimeToDate(dblDateTime_a As Double) As Long
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DateTimeToDate"
  #End If
  On Error GoTo ErrTrap
  
  Dim strDate As String
  
  Dim strDD As String
  Dim strMM As String
  Dim strYYYY As String
  
  strDate = dblDateTime_a & ""
  If Len(strDate) < 8 Then strDate = strDate & String$(8 - Len(strDate), "0")
  
  strDD = Mid$(strDate, 7, 2)
  strMM = Mid$(strDate, 5, 2)
  strYYYY = Mid$(strDate, 1, 4)
  
  If Val(strDD) = 0 Then strDD = "01"
  If Val(strMM) = 0 Then strMM = "01"
  If Val(strYYYY) = 0 Then strYYYY = "1900"
  
  DateTimeToDate = Val(strYYYY & strMM & strDD)
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
'purpose:   return the time portion of a date/time
'entry:     dblDateTime_a = the date/time to retrieve the date portion of
'exit:      Result = the time portion of the specified date/time
Public Function DateTimeToTime(dblDateTime_a As Double) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DateTimeToTime"
  #End If
  On Error GoTo ErrTrap
  
  Dim strTime As String
  
  Dim strHH As String
  Dim strNN As String
  Dim strSS As String
  
  strTime = dblDateTime_a & ""
  If Len(strTime) < 6 Then strTime = strTime & String$(6 - Len(strTime), "0")
  
  strHH = Mid$(strTime, 9, 2)
  strNN = Mid$(strTime, 11, 2)
  strSS = Mid$(strTime, 13, 4)
  
  If Val(strHH) = 0 Then strHH = "00"
  If Val(strNN) = 0 Then strNN = "00"
  If Val(strSS) = 0 Then strSS = "00"
  
  DateTimeToTime = strHH & strNN & strSS
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
'purpose:   convert a date into a vb date datatype
'entry:     lngDate_a = the date to convert to a vb date datatype
'exit:      Result = the date as a vb date datatype
Public Function DateToVBDate(lngDate_a As Long) As Date
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DateToVBDate"
  #End If
  On Error GoTo ErrTrap
  
  Dim strDate As String
  
  Dim strDD As String
  Dim strMM As String
  Dim strYYYY As String
  
  strDate = lngDate_a & ""
  If Len(strDate) < 8 Then strDate = strDate & String$(8 - Len(strDate), "0")
  
  strDD = Mid$(strDate, 7, 2)
  strMM = Mid$(strDate, 5, 2)
  strYYYY = Mid$(strDate, 1, 4)
  
  If Val(strDD) = 0 Then strDD = "01"
  If Val(strMM) = 0 Then strMM = "01"
  If Val(strYYYY) = 0 Then strYYYY = "1900"
  
  DateToVBDate = CDate(strYYYY & g_DATEDELIM & strMM & g_DATEDELIM & strDD)
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
'purpose:   convert a date/time into a vb date datatype
'entry:     dblDateTime_a = the date/time to convert to a vb date datatype
'exit:      Result = the date/time as a vb date datatype
Public Function DateTimeToVBDate(dblDateTime_a As Double) As Date
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DateTimeToVBDate"
  #End If
  On Error GoTo ErrTrap
  
  Dim strDate As String
  
  Dim strDD As String
  Dim strMM As String
  Dim strYYYY As String
  Dim strHH As String
  Dim strNN As String
  Dim strSS As String
  
  strDate = dblDateTime_a & ""
  If Len(strDate) < 14 Then strDate = strDate & String$(14 - Len(strDate), "0")
  
  strDD = Mid$(strDate, 7, 2)
  strMM = Mid$(strDate, 5, 2)
  strYYYY = Mid$(strDate, 1, 4)
  strHH = Mid$(strDate, 9, 2)
  strNN = Mid$(strDate, 11, 2)
  strSS = Mid$(strDate, 13, 2)
  
  If Val(strDD) = 0 Then strDD = "01"
  If Val(strMM) = 0 Then strMM = "01"
  If Val(strYYYY) = 0 Then strYYYY = "1900"
  
  DateTimeToVBDate = CDate(strYYYY & g_DATEDELIM & strMM & g_DATEDELIM & strDD & " " & strHH & g_TIMEDELIM & strNN & g_TIMEDELIM & strSS)
  Exit Function
  
ErrTrap:
  fc.RaiseError
  Resume
End Function
'purpose:   format a date for output based on the control panel 'short date' format
'entry:     lngDate_a = the date to format for output
'exit:      Result = the date formated for output
Public Function DateFormOut(lngDate_a As Long) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DateFormOut"
  #End If
  On Error GoTo ErrTrap
  
  Dim strResult As String
  
  strResult = ""
  If lngDate_a > 0 Then
    strResult = DateToPCDateShort(lngDate_a)
  End If
  
  DateFormOut = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
'purpose:   format a date for output using a standard date format
'entry:     lngDate_a = the date to format for output
'exit:      Result = the date formated for output
Public Function DateStdOut(lngDate_a As Long) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DateStdOut"
  #End If
  On Error GoTo ErrTrap
  
  Dim strResult As String
  
  strResult = ""
  If lngDate_a > 0 Then
    strResult = DateReportOut(lngDate_a, DATE_STANDARD)
  End If
  
  DateStdOut = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
Public Function DateIntOut(lngDate_a As Long) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DateIntOut"
  #End If
  On Error GoTo ErrTrap
  
  Dim strResult As String
  
  strResult = ""
  If lngDate_a > 0 Then
    strResult = DateReportOut(lngDate_a, DATE_INTERNATIONAL)
  End If
  
  DateIntOut = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Public Function YearGet(lngDate_a As Long) As Long
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".YearGet"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngResult As Long
  
  lngResult = Val(Format$(DateToVBDate(lngDate_a), "yyyy"))
  
  YearGet = lngResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
Public Function TimeframeFormOut(lngSeconds_a As Long) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DateStdOut"
  #End If
  On Error GoTo ErrTrap
  
  Dim lngHours As Long
  Dim lngMinutes As Long
  Dim lngSeconds As Long
  Dim lngTotal As Long
  
  lngTotal = lngSeconds_a
  lngHours = Int(lngSeconds_a / 3600)
  lngTotal = lngTotal - (lngHours * 3600)
  
  lngMinutes = Int(lngTotal / 60)
  lngTotal = lngTotal - lngMinutes * 60
  
  lngSeconds = lngTotal
  
  TimeframeFormOut = Format$(lngHours, "00") & ":" & Format$(lngMinutes, "00") & ":" & Format$(lngSeconds, "00")
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Public Function TimeReportOut(dblDateTime_a As Double, strFormat_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TimeReportOut"
  #End If
  On Error GoTo ErrTrap
  
  Dim strResult As String
  
  strResult = ""
  If dblDateTime_a > 0 Then
    strResult = Format$(DateTimeToVBDate(dblDateTime_a), strFormat_a)
  End If
  
  TimeReportOut = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
Public Function TimeFormOut(dblDateTime_a As Double, strFormat_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TimeFormOut"
  #End If
  On Error GoTo ErrTrap
  
  Dim strResult As String
  
  strResult = ""
  If dblDateTime_a > 0 Then
    strResult = Format$(DateTimeToVBDate(dblDateTime_a), strFormat_a)
  End If
  
  TimeFormOut = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
'purpose:   add a number of days to a date, negatime days are allowed
'entry:     lngDate_a = the date to add the specified number of days to
'           lngDays_a = the number of days to add
'exit:      Result = the new date with the number of days added to
Public Function CDateAdd(lngDate_a As Long, lngDays_a As Long) As Long
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".CDateAdd"
  #End If
  On Error GoTo ErrTrap
  
  Dim dte As Date
  
  dte = DateToVBDate(lngDate_a)
  dte = DateAdd("d", lngDays_a, dte)
  
  CDateAdd = DateInput(dte)
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
'purpose:   add a number of minutes to a date/time, negatime minutes are allowed
'entry:     dblDateTime_a = the date/time to add the specified number of minutes to
'           lngUnits_a = the number of seconds or minutes to add
'           strPeriod_a = "s" for seconds, "n" for minutes, "h" for hours, "d" for days, "m" for months etc...
'exit:      Result = the new date/time with the number of minutes added to
Public Function CDateTimeAdd(dblDateTime_a As Double, lngUnits_a As Long, strPeriod_a As String) As Double
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".CDateTimeAdd"
  #End If
  On Error GoTo ErrTrap
  
  Dim dte As Date
  
  dte = DateTimeToVBDate(dblDateTime_a)
  dte = DateAdd(strPeriod_a, lngUnits_a, dte)
  
  CDateTimeAdd = DateTimeInput(dte)
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
'purpose:   return the difference between two dates in the specified period unit
'entry:     lngDate1_a = date 1
'           lngDate2_a = date 2
'           strPeriod_a = the period unit to have the difference returned in, ie: d = days, m = months etc...
'exit:      Result = the difference between the two dates
Public Function CDateDiff(lngDate1_a As Long, lngDate2_a As Long, strPeriod_a As String) As Long
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".CDateDiff"
  #End If
  On Error GoTo ErrTrap
  
  Dim dte1 As Date
  Dim dte2 As Date
  
  dte1 = DateToVBDate(lngDate1_a)
  dte2 = DateToVBDate(lngDate2_a)
  
  CDateDiff = DateDiff(strPeriod_a, dte1, dte2)
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
'purpose:   validate some date input
'entry:     var_a = the date to validate
'exit:      Result = TRUE if valid, FALSE if not
Public Function DateValidateInput(var_a As Variant) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DateValidateInput"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnResult As Boolean
  Dim dblDateTime As Double
  
  blnResult = True
  dblDateTime = DateTimeInput(var_a)
  
DateValidateInputEnd:
  DateValidateInput = blnResult
  Exit Function
  
ErrTrap:
  blnResult = False
  fc.ClearError
  Resume DateValidateInputEnd
End Function
'purpose:   validate some date/time input
'entry:     var_a = the date/time to validate
'exit:      Result = TRUE if valid, FALSE if not
Public Function DateTimeValidateInput(var_a As Variant) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DateTimeValidateInput"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnResult As Boolean
  Dim dblDateTime As Double
  
  blnResult = True
  dblDateTime = DateTimeInput(var_a)
  
DateTimeValidateInputEnd:
  DateTimeValidateInput = blnResult
  Exit Function
  
ErrTrap:
  blnResult = False
  fc.ClearError
  Resume DateTimeValidateInputEnd
End Function
'purpose:   accept some date input
'entry:     var_a = the input
'exit:      Result = the inputted date
Public Function DateInput(var_a As Variant) As Long
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DateInput"
  #End If
  On Error GoTo ErrTrap
  
  DateInput = DateTimeToDate(DateTimeInput(var_a))
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
'purpose:   format a date/time for output based on the control panel 'short date' and 'short time' format
'entry:     dblDateTime_a = the date/time to format for output
'exit:      Result = the date/time formated for output
Public Function DateTimeFormOut(dblDateTime_a As Double) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DateTimeFormOut"
  #End If
  On Error GoTo ErrTrap
  
  Dim strResult As String
  
  strResult = ""
  If dblDateTime_a > 0 Then
    strResult = DateToPCDateShort(DateTimeToDate(dblDateTime_a)) & " " & DateTimeToPCTime(dblDateTime_a)
  End If
  
  DateTimeFormOut = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
Public Function DateTimeIntOut(dblDateTime_a As Double) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DateTimeIntOut"
  #End If
  On Error GoTo ErrTrap
  
  Dim strResult As String
  
  strResult = ""
  If dblDateTime_a > 0 Then
    strResult = DateIntOut(DateTimeToDate(dblDateTime_a)) & " " & TimeReportOut(dblDateTime_a, "hh:mm:ss")
  End If
  
  DateTimeIntOut = strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

'purpose:   return the current system date
'entry:     none
'exit:      Result = the current system date
Public Function DateSystem() As Long
  DateSystem = DateTimeToDate(DateTimeSystem())
End Function
'purpose:   return the current system date/time
'entry:     none
'exit:      Result = the current system date/time
Public Function DateTimeSystem() As Double
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DateTimeSystem"
  #End If
  On Error GoTo ErrTrap

  Dim lngBufferLen As Long  ' length of the buffer for the formatted date string
  Dim strDate As String     ' receives the formatted date string
  Dim strFormat As String
  Dim strResult As String
  Dim udtSystemTime As typSystemDateTime

  Dim strDD As String
  Dim strMM As String
  Dim strYYYY As String
  Dim strHH As String
  Dim strNN As String
  Dim strSS As String
  
  Const BUFFLENMAX = 255
  
  udtSystemTime.intYear = 0
  udtSystemTime.intMonth = 0
  udtSystemTime.intDayOfWeek = 0
  udtSystemTime.intDay = 0
  udtSystemTime.intHour = 0
  udtSystemTime.intMinute = 0
  udtSystemTime.intSecond = 0
  udtSystemTime.intMilliseconds = 0
  
  GetLocalTime udtSystemTime

  strDD = Format$(udtSystemTime.intDay, "00")
  strMM = Format$(udtSystemTime.intMonth, "00")
  strYYYY = Format$(udtSystemTime.intYear, "0000")
  strHH = Format$(udtSystemTime.intHour, "00")
  strNN = Format$(udtSystemTime.intMinute, "00")
  strSS = Format$(udtSystemTime.intSecond, "00")
  
  If Val(strDD) = 0 Then strDD = "01"
  If Val(strMM) = 0 Then strMM = "01"
  If Val(strYYYY) = 0 Then strYYYY = "1900"
  If Val(strHH) = 0 Then strHH = "00"
  If Val(strNN) = 0 Then strNN = "00"
  If Val(strSS) = 0 Then strSS = "00"
  
  DateTimeSystem = Val(strYYYY & strMM & strDD & strHH & strNN & strSS)
  Exit Function

ErrTrap:
  fc.RaiseError
End Function
'purpose:   accept some date/time input
'entry:     var_a = the input
'exit:      Result = the inputted date/time
Public Function DateTimeInput(var_a As Variant) As Double
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".DateTimeInput"
  #End If
  On Error GoTo ErrTrap

  Dim strDD As String
  Dim strMM As String
  Dim strYYYY As String
  Dim strHH As String
  Dim strNN As String
  Dim strSS As String
  
  Dim strTemp As String
  
  'catch numerics with a 'single' decimal point (2 decimal points are ok as they are not numeric)
  'if there is a decimal point, check if there is another, if there is only 1 then raise an error
  strTemp = var_a & ""
  If InStr(strTemp, ".") > 0 Then
    StrTok strTemp, "."
    If InStr(strTemp, ".") = 0 Then
      fc.RaiseError g_ERRINVALIDDATE
    End If
  End If
  
  'if our date is a numeric
  strTemp = var_a & ""
  If IsNumeric(strTemp) Then fc.RaiseError g_ERRINVALIDDATE
  
  strDD = Format$(Day(var_a), "00")
  strMM = Format$(Month(var_a), "00")
  strYYYY = Format$(Year(var_a), "0000")
  strHH = Format$(Hour(var_a), "00")
  strNN = Format$(Minute(var_a), "00")
  strSS = Format$(Second(var_a), "00")

  If Val(strDD) = 0 Then strDD = "01"
  If Val(strMM) = 0 Then strMM = "01"
  If Val(strYYYY) = 0 Then strYYYY = "1900"
  If Val(strHH) = 0 Then strHH = "00"
  If Val(strNN) = 0 Then strNN = "00"
  If Val(strSS) = 0 Then strSS = "00"
  
  DateTimeInput = Val(strYYYY & strMM & strDD & strHH & strNN & strSS)
  Exit Function

ErrTrap:
  fc.RaiseError g_ERRINVALIDDATE
End Function
