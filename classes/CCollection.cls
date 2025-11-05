VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CCollection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const m_NAME = "CCollection"

Private m_objItems As Collection

Public Dictionary As Boolean 'should the collection act as a dictionary?

Public Tag As Variant

'purpose:   add an object to the collection
'entry:     obj_a = the object to add
'           varKey_a = the key to identify the object by
'exit:      Result = True if OK, False if NOT
Public Function Add(obj_a As Object, varKey_a As Variant) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Add"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnResult As Boolean
  
  blnResult = True
  
  'if we have a dictionary then we remove the old item ready for the new
  If Dictionary Then
    Remove varKey_a
  End If
  
  If Exists(varKey_a) Then
    blnResult = False
  Else
    If Not m_objItems Is Nothing Then
      m_objItems.Add obj_a, varKey_a
    End If
  End If
  
  Add = blnResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
'purpose:   clear the collection of all its items
'entry:     none
'exit:      none
Public Sub Clear()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Clear"
  #End If
  On Error GoTo ErrTrap
  
  While m_objItems.Count > 0
    m_objItems.Remove m_objItems.Count
  Wend
  Exit Sub
  
ErrTrap:
  fc.RaiseError
End Sub
'purpose:   return the number of items in the collection
'entry:     none
'exit:      Result = the number of items in the collection
Public Function Count() As Long
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Count"
  #End If
  On Error GoTo ErrTrap
  
  Count = m_objItems.Count
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
Public Sub DebugMe()
  Dim obj As Object
  
  For Each obj In m_objItems
    obj.DebugMe
  Next
End Sub

'purpose:   check if an item exists in the collection or not
'entry:     varKey_a = the items key
'exit:      Result = True if the item exists, False if NOT
Public Function Exists(varKey_a As Variant) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Exists"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnResult As Boolean
  Dim objItem As Object
  
  blnResult = True
  Set objItem = m_objItems(varKey_a)
  Set objItem = Nothing
  
ExistsEnd:
  Exists = blnResult
  Exit Function
  
ErrTrap:
  blnResult = False
  fc.ClearError
  Resume ExistsEnd
End Function
'purpose:   get an item from the collection
'entry:     varKey_a = the items key
'exit:      Result = the item if it exists, nothing if NOT
Public Property Get Item(varKey_a As Variant) As Object
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Item"
  #End If
  On Error GoTo ErrTrap
  
  Dim objItem As Object
  
  Set objItem = Nothing
  If Exists(varKey_a) Then
    Set objItem = m_objItems(varKey_a)
  End If
  
  Set Item = objItem
  Exit Property
  
ErrTrap:
  fc.RaiseError
End Property
'purpose:   remove an item from the collection
'entry:     varKey_a = the items key
'exit:      Result = True if OK, False if NOT
Public Function Remove(varKey_a As Variant) As Boolean
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Remove"
  #End If
  On Error GoTo ErrTrap
  
  Dim blnResult As Boolean
  
  blnResult = True
  
  If Not Exists(varKey_a) Then
    blnResult = False
  Else
    m_objItems.Remove varKey_a
  End If
  
  Remove = blnResult
  Exit Function
  
ErrTrap:
  fc.RaiseError
End Function
Private Sub Class_Initialize()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Class_Initialize"
  #End If
  
  Set m_objItems = New Collection
  Dictionary = False
End Sub
Private Sub Class_Terminate()
  #If optDEBUGFC Then
    Dim fc As New CFunctionContext
    fc.Procedure = g_COMPONENT & "." & m_NAME & ".Class_Terminate"
  #End If
  
  Clear
  Set m_objItems = Nothing
End Sub
