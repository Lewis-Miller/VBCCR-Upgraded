VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "TbsTabs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private ShadowObjectPointer As Long
Private PropTab As Collection

Private Function ShadowTabStrip() As TabStrip
If ShadowObjectPointer <> 0 Then ComCtlsPtrToShadowObj ShadowTabStrip, ShadowObjectPointer
End Function

Private Sub Class_Initialize()
Set PropTab = New Collection
End Sub

Private Sub Class_Terminate()
Set PropTab = Nothing
End Sub

Public Function NewEnum() As IEnumVARIANT
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
Set NewEnum = PropTab.[_NewEnum]
End Function

Friend Sub FInit(ByVal Object As TabStrip)
ShadowObjectPointer = ObjPtr(Object)
End Sub

Friend Sub FChangeKey(ByVal Index As Long, ByRef OldKey As String, ByVal NewKey As String)
If Index < 1 Or Index > PropTab.Count Then Err.Raise 9
Dim Item As Variant
Set Item = PropTab(Index)
If NewKey = vbNullString Then
    If OldKey = vbNullString Then Exit Sub
    PropTab.Add Item, , Index
    OldKey = vbNullString
    PropTab.Remove Index + 1
ElseIf StrComp(OldKey, NewKey, vbTextCompare) = 0 Then
    If OldKey = NewKey Then Exit Sub
    PropTab.Remove Index
    If Index <= PropTab.Count Then
        PropTab.Add Item, NewKey, Index
    Else
        PropTab.Add Item, NewKey
    End If
    OldKey = NewKey
Else
    PropTab.Add Item, NewKey, Index
    OldKey = NewKey
    PropTab.Remove Index + 1
End If
ShadowTabStrip.FTabPropertyChanged
End Sub

Public Function Add(Optional ByVal Index As Long, Optional ByVal Key As String, Optional ByVal Caption As String, Optional ByVal Image As Variant) As TbsTab
Attribute Add.VB_Description = "Adds a tab to the tabs collection."
If Index > (PropTab.Count + 1) Or Index < 0 Then Err.Raise Number:=35600, Description:="Index out of bounds"
Dim ImageIndex As Long
If IsMissing(Image) Then
    Image = Empty
Else
    Call ComCtlsImlListImageIndex(ShadowTabStrip, ShadowTabStrip.ImageList, Image, ImageIndex)
End If
Dim NewTab As New TbsTab
NewTab.FInit ShadowTabStrip, Key, Image, ImageIndex
If Key = vbNullString Then
    If Index > 0 And Index <= PropTab.Count Then
        PropTab.Add NewTab, , Index
    Else
        PropTab.Add NewTab
    End If
Else
    If Index > 0 And Index <= PropTab.Count Then
        PropTab.Add NewTab, Key, Index
    Else
        PropTab.Add NewTab, Key
    End If
End If
If Index = 0 Then
    Index = PropTab.Count
    NewTab.Index = Index
Else
    Dim i As Long
    For i = Index To PropTab.Count
        Me.Item(i).Index = i
    Next i
End If
ShadowTabStrip.FTabsAdd Index, Caption, ImageIndex
Set Add = NewTab
End Function

Public Property Get Item(ByVal Index As Variant) As TbsTab
Attribute Item.VB_Description = "Returns a tab given its index or key."
Attribute Item.VB_UserMemId = 0
Set Item = PropTab(Index)
End Property

Public Function Exists(ByVal Index As Variant) As Boolean
Attribute Exists.VB_Description = "Returns a value indicating if a given index or key in the tabs collection exists."
On Error Resume Next
PropTab.Item Index
Exists = CBool(Err.Number = 0)
On Error GoTo 0
End Function

Public Property Get Count() As Long
Attribute Count.VB_Description = "Returns the number of tabs in the collection."
Count = PropTab.Count
End Property

Public Sub Clear()
Attribute Clear.VB_Description = "Removes all tabs from the collection."
ShadowTabStrip.FTabsClear
Dim TabObj As TbsTab
For Each TabObj In PropTab
    TabObj.Index = 0
Next TabObj
Set PropTab = New Collection
End Sub

Public Sub Remove(ByVal Index As Variant)
Attribute Remove.VB_Description = "Removes a tab from the collection."
Dim TabObj As TbsTab
Set TabObj = PropTab(Index)
Dim IndexLong As Long
IndexLong = TabObj.Index
ShadowTabStrip.FTabsRemove IndexLong
PropTab.Remove IndexLong
TabObj.Index = 0
Dim i As Long
For i = IndexLong To PropTab.Count
    Me.Item(i).Index = i
Next i
End Sub
