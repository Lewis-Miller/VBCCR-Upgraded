VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsTestCollection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_Items() As Variant
Private m_Count As Long

Public Sub Add(ByVal Value As Variant)
    m_Count = m_Count + 1
    ReDim Preserve m_Items(1 To m_Count) As Variant
    If IsObject(Value) Then
        Set m_Items(m_Count) = Value
    Else
        m_Items(m_Count) = Value
    End If
End Sub

Public Property Get Count() As Long
    Count = m_Count
End Property

Public Property Get Item(ByVal Index As Long) As Variant
Attribute Item.VB_UserMemId = 0
    If Index < 1 Or Index > m_Count Then
        Err.Raise 9
    End If
    If IsObject(m_Items(Index)) Then
        Set Item = m_Items(Index)
    Else
        Item = m_Items(Index)
    End If
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
    Set NewEnum = VTableHandle.GetNewEnum(Me, m_Count, 1)
End Property
