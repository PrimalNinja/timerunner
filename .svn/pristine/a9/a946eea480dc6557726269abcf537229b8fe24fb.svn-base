VERSION 5.00
Begin VB.Form dlgPickList 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   1500
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3795
   DrawMode        =   14  'Copy Pen
   Icon            =   "dlgPickList.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1500
   ScaleWidth      =   3795
   StartUpPosition =   3  'Windows Default
   Begin VB.ListBox lst 
      Height          =   1035
      Left            =   60
      TabIndex        =   0
      Top             =   30
      Width           =   3705
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      CausesValidation=   0   'False
      Height          =   345
      Left            =   2280
      TabIndex        =   1
      Top             =   1110
      Width           =   1467
   End
End
Attribute VB_Name = "dlgPickList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const m_NAME = "dlgPickList"

Private m_blnFormLoaded As Boolean
Private m_strList As String
Private m_strResult As String
Public Function Pick(frmParent_a As Form, strCaption_a As String, strList_a As String) As String
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Pick"
  #End If
  On Error GoTo ErrTrap
  
  m_blnFormLoaded = False
  
  FormCentre frmParent_a, Me
  SetCaption Me, strCaption_a
  m_strList = strList_a
  m_strResult = ""
  
  Show vbModal
  Pick = m_strResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function


Private Sub cmdOK_Click()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".cmdOK_Click"
  #End If
  On Error GoTo ErrTrap
  
  CMD_OK
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub CMD_OK()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".CMD_OK"
  #End If
  On Error GoTo ErrTrap
  
  m_strResult = lst.Text
  Unload Me
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub



Private Sub Form_Activate()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Form_Activate"
  #End If
  On Error GoTo ErrTrap
  
  If Not m_blnFormLoaded Then
    FormPopulate
    m_blnFormLoaded = True
  End If
  Exit Sub
  
ErrTrap:
  m_blnFormLoaded = True
  fc.DisplayError
End Sub

Private Sub FormPopulate()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".FormPopulate"
  #End If
  On Error GoTo ErrTrap
  
  Dim strItem As String
  Dim strList As String
  
  lst.Clear
  strList = m_strList
  While Len(strList) > 0
    strItem = StrTok(strList, ",")
    lst.AddItem strItem
  Wend
  
  If lst.ListCount > 0 Then
    lst.ListIndex = 0
  End If
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Form_Activate"
  #End If
  On Error GoTo ErrTrap
  
  Cancel = Len(m_strResult) = 0
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub

Private Sub lst_DblClick()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".lst_DblClick"
  #End If
  On Error GoTo ErrTrap
  
  CMD_OK
  Exit Sub
  
ErrTrap:
  fc.DisplayError
End Sub


