VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CRule"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const m_NAME = "CRule"

Public RuleID As String
Public RulePriority As Long
Public Rule As String 'this is the caption that drives the rule

Public ProjectName As String
Public TaskName As String



Private Sub Class_Initialize()
  RuleID = g_RULPREFIX & IDGetNextTemp()
End Sub



