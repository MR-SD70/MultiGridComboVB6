VERSION 1.0 CLASS
BEGIN
  MultiUse = 0  'False
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cMGCItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_Key As String
Private m_ParentKey As String
Private m_Checked As Boolean
Private m_Expanded As Boolean
Private m_Level As Long
Private m_Values As Collection

Private Sub Class_Initialize()
    Set m_Values = New Collection
End Sub

Public Property Get Key() As String
    Key = m_Key
End Property

Public Property Let Key(ByVal v As String)
    m_Key = v
End Property

Public Property Get ParentKey() As String
    ParentKey = m_ParentKey
End Property

Public Property Let ParentKey(ByVal v As String)
    m_ParentKey = v
End Property

Public Property Get Checked() As Boolean
    Checked = m_Checked
End Property

Public Property Let Checked(ByVal v As Boolean)
    m_Checked = v
End Property

Public Property Get Expanded() As Boolean
    Expanded = m_Expanded
End Property

Public Property Let Expanded(ByVal v As Boolean)
    m_Expanded = v
End Property

Public Property Get Level() As Long
    Level = m_Level
End Property

Public Property Let Level(ByVal v As Long)
    m_Level = v
End Property

Public Property Get ValueCount() As Long
    ValueCount = m_Values.Count
End Property

Public Sub ClearValues()
    Set m_Values = New Collection
End Sub

Public Sub SetValue(ByVal ColumnIndex As Long, ByVal Text As String)
    If ColumnIndex < 1 Then Err.Raise 5, "cMGCItem.SetValue", "ColumnIndex deve essere >= 1"

    Do While m_Values.Count < ColumnIndex
        m_Values.Add ""
    Loop

    m_Values.Remove ColumnIndex
    If ColumnIndex <= m_Values.Count Then
        m_Values.Add Text, , ColumnIndex
    Else
        m_Values.Add Text
    End If
End Sub

Public Function Value(ByVal ColumnIndex As Long) As String
    On Error Resume Next
    Value = CStr(m_Values(ColumnIndex))
    On Error GoTo 0
End Function
