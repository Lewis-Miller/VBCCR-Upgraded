VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "LvwListSubItems"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private ShadowObjectPointer As Long
Private ShadowListItem As LvwListItem
Private PropIndex As Long
Private PropPtr As Long

Private Function ShadowListView() As ListView
If ShadowObjectPointer <> 0 Then ComCtlsPtrToShadowObj ShadowListView, ShadowObjectPointer
End Function

Public Function NewEnum() As IEnumVARIANT
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
Set NewEnum = GetNewEnum(Me, Me.Count, 1)
End Function

Friend Property Get FParentListItem() As LvwListItem
Set FParentListItem = ShadowListItem
End Property

Friend Sub FInit(ByVal ObjectPointer As Long, ByVal ListItem As LvwListItem, ByVal Ptr As Long, ByVal Index As Long)
ShadowObjectPointer = ObjectPointer
Set ShadowListItem = ListItem
PropPtr = Ptr
PropIndex = Index
End Sub

Public Function Add(Optional ByVal Index As Long, Optional ByVal Key As String, Optional ByVal Text As String, Optional ByVal ReportIcon As Variant, Optional ByVal ToolTipText As String) As LvwListSubItem
Attribute Add.VB_Description = "Adds a list sub item to the list sub items collection."
If ShadowListItem Is Nothing Then Exit Function
If Not ShadowListItem.IsAttached Then Exit Function
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Function
If Index > (ShadowListItem.FListSubItemsCount + 1) Or Index < 0 Then Err.Raise Number:=35600, Description:="Index out of bounds"
If Not Key = vbNullString Then If ShadowListItem.FListSubItemsItem(Key) > 0 Then Err.Raise 457
Dim ReportIconIndex As Long
If IsMissing(ReportIcon) Then
    ReportIcon = Empty
Else
    Call ComCtlsImlListImageIndex(Obj, Obj.SmallIcons, ReportIcon, ReportIconIndex)
End If
Dim SubItemIndex As Long
ShadowListItem.FListSubItemsAdd SubItemIndex, Index, Key, Text, ReportIconIndex
Dim NewListSubItem As New LvwListSubItem
NewListSubItem.FInit ShadowObjectPointer, ShadowListItem, PropIndex, PropPtr, SubItemIndex, ShadowListItem.FListSubItemID(SubItemIndex)
If Index > 0 Then
    If Obj.FListItemVerify(PropPtr, PropIndex) = True Then
        Dim i As Long
        For i = Index + 1 To ShadowListItem.FListSubItemsCount
            Obj.FListItemText(PropIndex, i) = ShadowListItem.FListSubItemProp(i, 3)
        Next i
    End If
End If
NewListSubItem.Text = Text
If Not IsEmpty(ReportIcon) Then ShadowListItem.FListSubItemProp(SubItemIndex, 4) = ReportIcon
If ReportIconIndex > 0 Then ShadowListItem.FListSubItemProp(SubItemIndex, 5) = ReportIconIndex
If Not ToolTipText = vbNullString Then ShadowListItem.FListSubItemProp(SubItemIndex, 8) = ToolTipText
Set Add = NewListSubItem
End Function

Public Property Get Item(ByVal Index As Variant) As LvwListSubItem
Attribute Item.VB_Description = "Returns a list sub item given its index or key."
Attribute Item.VB_UserMemId = 0
If ShadowListItem Is Nothing Then Err.Raise 9
If Not ShadowListItem.IsAttached Then Err.Raise 9
Dim SubItemIndex As Long
SubItemIndex = ShadowListItem.FListSubItemsItem(Index)
If SubItemIndex > 0 And SubItemIndex <= ShadowListItem.FListSubItemsCount Then
    Set Item = New LvwListSubItem
    Item.FInit ShadowObjectPointer, ShadowListItem, PropIndex, PropPtr, SubItemIndex, ShadowListItem.FListSubItemID(SubItemIndex)
Else
    Err.Raise 9
End If
End Property

Public Function Exists(ByVal Index As Variant) As Boolean
Attribute Exists.VB_Description = "Returns a value indicating if a given index or key in the list sub items collection exists."
If ShadowListItem Is Nothing Then Exit Function
If Not ShadowListItem.IsAttached Then Exit Function
On Error Resume Next
Dim SubItemIndex As Long
SubItemIndex = ShadowListItem.FListSubItemsItem(Index)
If Err.Number = 0 Then Exists = CBool(SubItemIndex > 0 And SubItemIndex <= ShadowListItem.FListSubItemsCount)
On Error GoTo 0
End Function

Public Property Get Count() As Long
Attribute Count.VB_Description = "Returns the number of list sub items in the collection."
If ShadowListItem Is Nothing Then Exit Property
If Not ShadowListItem.IsAttached Then Exit Property
Count = ShadowListItem.FListSubItemsCount
End Property

Public Sub Clear()
Attribute Clear.VB_Description = "Removes all list sub items from the collection."
If ShadowListItem Is Nothing Then Exit Sub
If Not ShadowListItem.IsAttached Then Exit Sub
Dim OldCount As Long
OldCount = ShadowListItem.FListSubItemsCount
If OldCount = 0 Then Exit Sub
ShadowListItem.FListSubItemsClear
Dim Obj As ListView
Set Obj = ShadowListView()
If Not Obj Is Nothing Then
    If Obj.FListItemVerify(PropPtr, PropIndex) = True Then
        Dim i As Long
        For i = 1 To OldCount
            Obj.FListItemText(PropIndex, i) = vbNullString
        Next i
        Obj.FListItemRedraw PropIndex
    End If
End If
End Sub

Public Sub Remove(ByVal Index As Variant)
Attribute Remove.VB_Description = "Removes a list sub item from the collection."
If ShadowListItem Is Nothing Then Err.Raise 9
If Not ShadowListItem.IsAttached Then Err.Raise 9
Dim SubItemIndex As Long
SubItemIndex = ShadowListItem.FListSubItemsItem(Index)
If SubItemIndex > 0 And SubItemIndex <= ShadowListItem.FListSubItemsCount Then
    ShadowListItem.FListSubItemsRemove SubItemIndex
    Dim Obj As ListView
    Set Obj = ShadowListView()
    If Not Obj Is Nothing Then
        If Obj.FListItemVerify(PropPtr, PropIndex) = True Then
            Dim i As Long
            For i = 1 To (ShadowListItem.FListSubItemsCount + 1)
                If i <= ShadowListItem.FListSubItemsCount Then
                    Obj.FListItemText(PropIndex, i) = ShadowListItem.FListSubItemProp(i, 3)
                Else
                    Obj.FListItemText(PropIndex, i) = vbNullString
                End If
            Next i
            Obj.FListItemRedraw PropIndex
        End If
    End If
Else
    Err.Raise 9
End If
End Sub
