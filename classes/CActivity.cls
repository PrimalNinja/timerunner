VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CActivity"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const m_NAME = "CActivity"

Public ActivityID As String
Public ProjectID As String
Public TaskID As String

Public hwnd As Long
Public Name As String
Public Notes As String
Public Categories As String

Public FirstDateTime As Double
Public LastDateTime As Double
Public TimeCount As Currency

Public TimeBlocks As CCollection

Public SessionStartDateTime As Double  'start of latest tracking session for period to be added to timecount, 0 is not tracking
Public Sub DebugMe()
  Dim lngI As Long
  Dim objTimeBlock As CTimeBlock
  
  Debug.Print hwnd, Name, ProjectID, TaskID, ActivityID, TimeCount, FirstDateTime, LastDateTime, TimeCount, TimeBlocks.Count
  For lngI = 1 To TimeBlocks.Count
    Set objTimeBlock = TimeBlocks.Item(lngI)
    Debug.Print , , objTimeBlock.BlockID, objTimeBlock.DateTimeStart, objTimeBlock.TimeCount
  Next
End Sub


Public Function IsMe() As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".IsMe"
  #End If
  On Error GoTo ErrTrap

  Dim blnResult As Boolean
  
  If g_blnHideTimeRunner Then
    blnResult = Not (Name <> g_APPNAME And Left$(Name & " -", Len(g_APPNAME) + 2) <> g_APPNAME & " -")
  Else
    blnResult = False
  End If
  
  IsMe = blnResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function

Public Sub StoreTimeInTimeBlock(dblDateTime_a As Double, lngDiff_a As Long)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".StoreTimeInTimeBlock"
  #End If
  On Error GoTo ErrTrap

  Dim dblBlockStartDateTime As Double
  Dim lngDate As Long
  Dim lngDiff As Long
  Dim lngMinsFromDateStart As Long
  Dim lngSecsBlockToday As Long
  Dim lngSecsFromDateStart As Long
  Dim lngSecsRemainingInFirstTimeBlock As Long
  Dim lngSecsRemainingToday As Long
  Dim lngTimeBlockKeyCounter As Long
  
  Const SECONDSPERDAY = 86400
  
'  If lngDiff_a > 10000 Then
'    Beep
'  End If
  
  lngDate = DateTimeToDate(dblDateTime_a)
  lngSecsFromDateStart = CDateTimeDiff(lngDate & "000000", dblDateTime_a, "s")
  lngSecsRemainingToday = SECONDSPERDAY - lngSecsFromDateStart
  
  lngDiff = lngDiff_a
  If lngDiff <= lngSecsRemainingToday Then
    'whole block is today
    lngMinsFromDateStart = CDateTimeDiff(lngDate & "000000", dblDateTime_a, "n")
    lngTimeBlockKeyCounter = Int(lngMinsFromDateStart / g_lngTimeBlockUnitInMinutes)
    dblBlockStartDateTime = CDateTimeAdd(lngDate & "000000", Int(lngMinsFromDateStart / g_lngTimeBlockUnitInMinutes) * g_lngTimeBlockUnitInMinutes, "n")
    
    'we now have a timeblock, add this blocks' portion of the time, then the next one... if necessary
    lngSecsRemainingInFirstTimeBlock = (1 - ((lngSecsFromDateStart / 60 / g_lngTimeBlockUnitInMinutes) - Int(lngMinsFromDateStart / g_lngTimeBlockUnitInMinutes))) * g_lngTimeBlockUnitInMinutes * 60 'seconds remaining in current timeblock
    StoreTimeInTimeBlockWithinDay lngDate, lngTimeBlockKeyCounter, dblBlockStartDateTime, lngSecsRemainingInFirstTimeBlock, lngDiff 'store the whole block in today
'Debug.Print strDayBlock, dblTimeBlockKey, dblBlockStartDateTime, lngSecsRemainingInFirstTimeBlock, dblDateTime_a, lngDiff_a
  Else
    'block spans multiple days
    lngMinsFromDateStart = CDateTimeDiff(lngDate & "000000", dblDateTime_a, "n")
    lngTimeBlockKeyCounter = Int((lngMinsFromDateStart / g_lngTimeBlockUnitInMinutes))
    dblBlockStartDateTime = CDateTimeAdd(lngDate & "000000", lngTimeBlockKeyCounter * g_lngTimeBlockUnitInMinutes, "n")
    
    'we now have a timeblock, add this blocks' portion of the time, then the next one... if necessary
    lngSecsRemainingInFirstTimeBlock = (1 - ((lngSecsFromDateStart / 60 / g_lngTimeBlockUnitInMinutes) - lngTimeBlockKeyCounter)) * g_lngTimeBlockUnitInMinutes * 60 'seconds remaining in current timeblock
    StoreTimeInTimeBlockWithinDay lngDate, lngTimeBlockKeyCounter, dblBlockStartDateTime, lngSecsRemainingInFirstTimeBlock, lngSecsRemainingToday 'fill up the rest of today
    
    lngDate = CDateAdd(lngDate, 1) 'goto next day
    lngDiff = lngDiff - lngSecsRemainingToday
    
    While lngDiff > 0 'iterate through remaintime time for each day
      If lngDiff >= SECONDSPERDAY Then
        lngSecsBlockToday = SECONDSPERDAY
      Else
        lngSecsBlockToday = lngDiff
      End If
      
      lngMinsFromDateStart = 0
      lngTimeBlockKeyCounter = Int((lngMinsFromDateStart / g_lngTimeBlockUnitInMinutes))
      dblBlockStartDateTime = CDateTimeAdd(lngDate & "000000", lngTimeBlockKeyCounter * g_lngTimeBlockUnitInMinutes, "n")
      
      'we now have a timeblock, add this blocks' portion of the time, then the next one... if necessary
      StoreTimeInTimeBlockWithinDay lngDate, lngTimeBlockKeyCounter, dblBlockStartDateTime, g_lngTimeBlockUnitInMinutes * 60, lngSecsBlockToday
      
      lngDate = CDateAdd(lngDate, 1) 'goto next day
      lngDiff = lngDiff - lngSecsBlockToday
    Wend
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub

Private Sub StoreTimeInTimeBlockWithinDay(lngDate_a As Long, lngTimeBlockKeyCounter_a As Long, dblBlockStartDateTime_a As Double, lngSecsRemainingInFirstTimeBlock_a As Long, lngDiff_a As Long)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".StoreTimeInTimeBlockWithinDay"
  #End If
  On Error GoTo ErrTrap

  Dim dblBlockStartDateTime As Double
  Dim lngDiff As Long
  Dim lngSecondsPerTimeBlock As Long
  Dim lngSecsInBlockCurrent As Long
  Dim lngTimeBlockKeyCounter As Long
  Dim objTimeBlock As CTimeBlock
  
  lngSecondsPerTimeBlock = g_lngTimeBlockUnitInMinutes * 60
  
  lngTimeBlockKeyCounter = lngTimeBlockKeyCounter_a
  lngDiff = lngDiff_a
  If lngDiff <= lngSecsRemainingInFirstTimeBlock_a Then
    'whole block is current time block
    Set objTimeBlock = TimeBlockGet(lngDate_a, lngTimeBlockKeyCounter, dblBlockStartDateTime_a)
    objTimeBlock.TimeCount = objTimeBlock.TimeCount + lngDiff
    'Debug.Print g_TBPREFIX & dblTimeBlockKey, lngTimeBlockKeyCounter, dblBlockStartDateTime_a, lngDiff
  Else
    'block spans multiple timeblocks
    Set objTimeBlock = TimeBlockGet(lngDate_a, lngTimeBlockKeyCounter, dblBlockStartDateTime_a)
    objTimeBlock.TimeCount = objTimeBlock.TimeCount + lngSecsRemainingInFirstTimeBlock_a
    'Debug.Print g_TBPREFIX & dblTimeBlockKey, lngTimeBlockKeyCounter, dblBlockStartDateTime_a, lngSecsRemainingInFirstTimeBlock_a
    
    lngTimeBlockKeyCounter = lngTimeBlockKeyCounter + 1
    dblBlockStartDateTime = CDateTimeAdd(dblBlockStartDateTime_a, g_lngTimeBlockUnitInMinutes, "n")
    lngDiff = lngDiff - lngSecsRemainingInFirstTimeBlock_a

    While lngDiff > 0 'iterate through remaintime time for each day
      If lngDiff >= lngSecondsPerTimeBlock Then
        lngSecsInBlockCurrent = lngSecondsPerTimeBlock
      Else
        lngSecsInBlockCurrent = lngDiff
      End If
      
'      If lngSecsInBlockCurrent <> 1800 Then
'        Beep
'      End If

      Set objTimeBlock = TimeBlockGet(lngDate_a, lngTimeBlockKeyCounter, dblBlockStartDateTime)
      objTimeBlock.TimeCount = objTimeBlock.TimeCount + lngSecsInBlockCurrent
      'Debug.Print g_TBPREFIX & dblTimeBlockKey, lngTimeBlockKeyCounter, dblBlockStartDateTime, lngSecsInBlockCurrent
      
'      If objTimeBlock.TimeCount <> 1800 Then
'        Beep
'      End If

      lngTimeBlockKeyCounter = lngTimeBlockKeyCounter + 1
      dblBlockStartDateTime = CDateTimeAdd(dblBlockStartDateTime, g_lngTimeBlockUnitInMinutes, "n")
      lngDiff = lngDiff - lngSecsInBlockCurrent
    Wend
  End If
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
Private Function TimeBlockGet(lngDate_a As Long, lngTimeBlockKeyCounter_a As Long, dblBlockStartDateTime_a As Double) As CTimeBlock
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TimeBlockGet"
  #End If
  On Error GoTo ErrTrap
  
  Dim strTimeBlockKey As String
  Dim objTimeBlock As CTimeBlock

  strTimeBlockKey = g_TBPREFIX & "-" & g_lngTimeBlockUnitInMinutes & "-" & lngDate_a & "-" & lngTimeBlockKeyCounter_a
  If TimeBlocks.Exists(strTimeBlockKey) Then
    Set objTimeBlock = TimeBlocks.Item(strTimeBlockKey)
  Else
    Set objTimeBlock = New CTimeBlock
    objTimeBlock.BlockID = strTimeBlockKey
    objTimeBlock.DateTimeStart = dblBlockStartDateTime_a
    objTimeBlock.TimeCount = 0
    TimeBlocks.Add objTimeBlock, strTimeBlockKey
  End If
  
  Set TimeBlockGet = objTimeBlock
  Exit Function
  
ErrTrap:
  fc.RaiseError
  Resume
End Function


Public Sub TrackStart(dblDateTime_a As Double)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TrackStart"
  #End If
  On Error GoTo ErrTrap

  If LastDateTime < dblDateTime_a Then
    LastDateTime = dblDateTime_a
  End If
  
  If FirstDateTime = 0 Then
    FirstDateTime = dblDateTime_a
  End If
  
  SessionStartDateTime = DateTimeSystem()
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
Public Sub TrackStop(dblDateTime_a As Double)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".TrackStop"
  #End If
  On Error GoTo ErrTrap
  
  Dim dblDiff As Double
  
  If LastDateTime < dblDateTime_a Then
    LastDateTime = dblDateTime_a
  End If
  
  'we need to add the time to our track timeblocks and total timecount
  dblDiff = CDateTimeDiff(SessionStartDateTime, dblDateTime_a, "s")
  TimeCount = TimeCount + dblDiff
  StoreTimeInTimeBlock SessionStartDateTime, CLng(dblDiff) 'need to store the blocks from the start of the session
  SessionStartDateTime = 0
'Debug.Print ", time:" & Name, dblDiff
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
Private Sub Class_Initialize()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Class_Initialize"
  #End If
  On Error GoTo ErrTrap

  ActivityID = g_ACTPREFIX & IDGetNextActivity()
  FirstDateTime = 0
  LastDateTime = 0
  SessionStartDateTime = 0
  Set TimeBlocks = New CCollection
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub


Private Sub Class_Terminate()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Class_Terminate"
  #End If
  On Error GoTo ErrTrap

  Set TimeBlocks = Nothing
  Exit Sub
  
ErrTrap:
  fc.RaiseError
  Resume
End Sub


