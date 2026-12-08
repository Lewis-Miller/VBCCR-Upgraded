VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "LvwListItems"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private ShadowObjectPointer As Long
Private PropListItem As Collection

Private Function ShadowListView() As ListView
If ShadowObjectPointer <> 0 Then ComCtlsPtrToShadowObj ShadowListView, ShadowObjectPointer
End Function

Private Sub Class_Initialize()
Set PropListItem = New Collection
End Sub

Private Sub Class_Terminate()
Call FDetachAll
Set PropListItem = Nothing
End Sub

Public Function NewEnum() As IEnumVARIANT
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
Set NewEnum = GetNewEnum(Me, Me.Count, 1)
End Function

Friend Sub FInit(ByVal Object As ListView)
ShadowObjectPointer = ObjPtr(Object)
End Sub

Friend Sub FDetachAll()
Dim Item As LvwListItem
If Not PropListItem Is Nothing Then
    For Each Item In PropListItem
        Item.FDetach
    Next Item
    Set PropListItem = New Collection
End If
ShadowObjectPointer = 0
End Sub

Friend Sub FChangeKey(ByVal Ptr As Long, ByRef OldKey As String, ByVal NewKey As String)
If OldKey = NewKey Then Exit Sub
Dim Item As LvwListItem, TargetItem As LvwListItem, i As Long, FoundIndex As Long
For Each Item In PropListItem
    i = i + 1
    If ObjPtr(Item) = Ptr Then
        Set TargetItem = Item
        FoundIndex = i
        Exit For
    End If
Next Item
If FoundIndex = 0 Then Exit Sub
If StrComp(OldKey, NewKey, vbTextCompare) = 0 Then
    PropListItem.Remove FoundIndex
    If FoundIndex <= PropListItem.Count Then
        PropListItem.Add TargetItem, NewKey, FoundIndex
    Else
        PropListItem.Add TargetItem, NewKey
    End If
    OldKey = NewKey
    Exit Sub
End If
Dim SavedKey As String
SavedKey = OldKey
PropListItem.Remove FoundIndex
On Error GoTo ErrRollback
If NewKey = vbNullString Then
    If FoundIndex <= PropListItem.Count Then
        PropListItem.Add TargetItem, , FoundIndex
    Else
        PropListItem.Add TargetItem
    End If
    OldKey = vbNullString
Else
    If FoundIndex <= PropListItem.Count Then
        PropListItem.Add TargetItem, NewKey, FoundIndex
    Else
        PropListItem.Add TargetItem, NewKey
    End If
    OldKey = NewKey
End If
Exit Sub
ErrRollback:
Dim ErrNum As Long, ErrDesc As String
ErrNum = Err.Number
ErrDesc = Err.Description
On Error Resume Next
If SavedKey = vbNullString Then
    If FoundIndex <= PropListItem.Count Then
        PropListItem.Add TargetItem, , FoundIndex
    Else
        PropListItem.Add TargetItem
    End If
Else
    If FoundIndex <= PropListItem.Count Then
        PropListItem.Add TargetItem, SavedKey, FoundIndex
    Else
        PropListItem.Add TargetItem, SavedKey
    End If
End If
On Error GoTo 0
Err.Raise ErrNum, , ErrDesc
End Sub

Public Function Add(Optional ByVal Index As Long, Optional ByVal Key As String, Optional ByVal Text As String, Optional ByVal Icon As Variant, Optional ByVal SmallIcon As Variant) As LvwListItem
Attribute Add.VB_Description = "Adds a list item to the list items collection."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Function
If Index > (PropListItem.Count + 1) Or Index < 0 Then Err.Raise Number:=35600, Description:="Index out of bounds"
Dim IconIndex As Long
If IsMissing(Icon) Then
    Icon = Empty
Else
    Call ComCtlsImlListImageIndex(Obj, Obj.Icons, Icon, IconIndex)
End If
Dim SmallIconIndex As Long
If IsMissing(SmallIcon) Then
    SmallIcon = Empty
Else
    Call ComCtlsImlListImageIndex(Obj, Obj.SmallIcons, SmallIcon, SmallIconIndex)
End If
Dim NewListItem As New LvwListItem
Dim Ptr As Long
Ptr = ObjPtr(NewListItem)
If Index = 0 Then Index = PropListItem.Count + 1
NewListItem.FInit ShadowObjectPointer, Index, Key, Ptr, Text, Icon, IconIndex, SmallIcon, SmallIconIndex
If Key = vbNullString Then
    PropListItem.Add NewListItem
Else
    PropListItem.Add NewListItem, Key
End If
On Error GoTo AddRollback
If Not Obj.FListItemsAdd(Ptr, Index, Text) Then Err.Raise 5
Set Add = NewListItem
Exit Function
AddRollback:
Dim ErrNum As Long, ErrDesc As String
ErrNum = Err.Number
ErrDesc = Err.Description
On Error Resume Next
Dim NativeIdx As Long
NativeIdx = Obj.FListItemIndex(Ptr)
If NativeIdx > 0 Then Obj.FListItemsRemove NativeIdx
Dim CurItem As LvwListItem, k As Long
For Each CurItem In PropListItem
    k = k + 1
    If ObjPtr(CurItem) = Ptr Then
        PropListItem.Remove k
        Exit For
    End If
Next CurItem
NewListItem.FDetach
On Error GoTo 0
Err.Raise ErrNum, , ErrDesc
End Function

Public Property Get Item(ByVal Index As Variant) As LvwListItem
Attribute Item.VB_Description = "Returns a list item given its index or key."
Attribute Item.VB_UserMemId = 0
Dim Obj As ListView
Set Obj = ShadowListView()
Select Case VarType(Index)
    Case vbLong, vbInteger, vbByte, vbDouble, vbSingle
        Dim Ptr As Long
        If Index >= 1 And Index <= PropListItem.Count Then
            Dim Idx As Long
            Idx = CLng(Index)
            If Not Obj Is Nothing Then Ptr = Obj.FListItemPtr(Idx)
        End If
        If Ptr <> 0 Then
            Set Item = PtrToObj(Ptr)
        Else
            Err.Raise Number:=35600, Description:="Index out of bounds"
        End If
    Case vbString
        Set Item = PropListItem(Index)
    Case Else
        Err.Raise 13
End Select
End Property

Public Function Exists(ByVal Index As Variant) As Boolean
Attribute Exists.VB_Description = "Returns a value indicating if a given index or key in the list items collection exists."
On Error Resume Next
Dim Dummy As LvwListItem
Set Dummy = Me.Item(Index)
Exists = CBool(Err.Number = 0)
On Error GoTo 0
End Function

Public Property Get Count() As Long
Attribute Count.VB_Description = "Returns the number of list items in the collection."
Count = PropListItem.Count
End Property

Public Sub Clear()
Attribute Clear.VB_Description = "Removes all list items from the collection."
Dim OldCol As Collection
Set OldCol = PropListItem
Set PropListItem = New Collection
Dim Obj As ListView
Set Obj = ShadowListView()
If Not Obj Is Nothing Then Obj.FListItemsClear
Dim Item As LvwListItem
For Each Item In OldCol
    Item.FDetach
Next Item
End Sub

Public Sub Remove(ByVal Index As Variant)
Attribute Remove.VB_Description = "Removes a list item from the collection."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Sub
Dim Ptr As Long, RemovedItem As LvwListItem, CurItem As LvwListItem, i As Long
Select Case VarType(Index)
    Case vbLong, vbInteger, vbByte, vbDouble, vbSingle
        If Index < 1 Or Index > PropListItem.Count Then Err.Raise Number:=35600, Description:="Index out of bounds"
        Dim Idx As Long
        Idx = CLng(Index)
        Ptr = Obj.FListItemPtr(Idx)
        If Ptr = 0 Then Err.Raise Number:=35600, Description:="Index out of bounds"
        For Each CurItem In PropListItem
            i = i + 1
            If ObjPtr(CurItem) = Ptr Then
                Set RemovedItem = CurItem
                PropListItem.Remove i
                Exit For
            End If
        Next CurItem
        Obj.FListItemsRemove Idx
        If Not RemovedItem Is Nothing Then RemovedItem.FDetach
    Case vbString
        Set RemovedItem = PropListItem(Index)
        Dim NativeIdx As Long
        NativeIdx = Obj.FListItemIndex(ObjPtr(RemovedItem))
        PropListItem.Remove Index
        If NativeIdx > 0 Then Obj.FListItemsRemove NativeIdx
        RemovedItem.FDetach
    Case Else
        Err.Raise 13
End Select
End Sub
