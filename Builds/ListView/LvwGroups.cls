VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "LvwGroups"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private ShadowObjectPointer As Long
Private PropGroup As Collection
Private PropSorted As Boolean
Private PropSortOrder As LvwSortOrderConstants
Private PropSortType As LvwSortTypeConstants
Implements IWinSubclass

Private Function ShadowListView() As ListView
If ShadowObjectPointer <> 0 Then ComCtlsPtrToShadowObj ShadowListView, ShadowObjectPointer
End Function

Private Sub Class_Initialize()
Set PropGroup = New Collection
End Sub

Private Sub Class_Terminate()
Call FDetachAll
Set PropGroup = Nothing
End Sub

Public Function NewEnum() As IEnumVARIANT
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
Set NewEnum = PropGroup.[_NewEnum]
End Function

Friend Sub FInit(ByVal Object As ListView)
ShadowObjectPointer = ObjPtr(Object)
End Sub

Friend Sub FDetachAll()
Dim i As Long
If Not PropGroup Is Nothing Then
    For i = 1 To PropGroup.Count
        Me.Item(i).FDetach
    Next i
    Set PropGroup = New Collection
End If
ShadowObjectPointer = 0
End Sub

Friend Sub FChangeKey(ByVal Index As Long, ByRef OldKey As String, ByVal NewKey As String)
If Index < 1 Or Index > PropGroup.Count Then Exit Sub
If OldKey = NewKey Then Exit Sub
Dim Item As LvwGroup
Set Item = PropGroup(Index)
If StrComp(OldKey, NewKey, vbTextCompare) = 0 Then
    PropGroup.Remove Index
    If Index <= PropGroup.Count Then
        PropGroup.Add Item, NewKey, Index
    Else
        PropGroup.Add Item, NewKey
    End If
    OldKey = NewKey
    Exit Sub
End If
Dim SavedKey As String
SavedKey = OldKey
PropGroup.Remove Index
On Error GoTo ErrRollback
If NewKey = vbNullString Then
    If Index <= PropGroup.Count Then
        PropGroup.Add Item, , Index
    Else
        PropGroup.Add Item
    End If
    OldKey = vbNullString
Else
    If Index <= PropGroup.Count Then
        PropGroup.Add Item, NewKey, Index
    Else
        PropGroup.Add Item, NewKey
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
    If Index <= PropGroup.Count Then
        PropGroup.Add Item, , Index
    Else
        PropGroup.Add Item
    End If
Else
    If Index <= PropGroup.Count Then
        PropGroup.Add Item, SavedKey, Index
    Else
        PropGroup.Add Item, SavedKey
    End If
End If
On Error GoTo 0
Err.Raise ErrNum, , ErrDesc
End Sub

Public Function Add(Optional ByVal Index As Long, Optional ByVal Key As String, Optional ByVal Header As String, Optional ByVal HeaderAlignment As LvwGroupHeaderAlignmentConstants, Optional ByVal Footer As String, Optional ByVal FooterAlignment As LvwGroupFooterAlignmentConstants) As LvwGroup
Attribute Add.VB_Description = "Adds a group to the groups collection."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Function
If Index > (PropGroup.Count + 1) Or Index < 0 Then Err.Raise Number:=35600, Description:="Index out of bounds"
Select Case HeaderAlignment
    Case LvwGroupHeaderAlignmentLeft, LvwGroupHeaderAlignmentRight, LvwGroupHeaderAlignmentCenter
    Case Else
        Err.Raise 380
End Select
Select Case FooterAlignment
    Case LvwGroupFooterAlignmentLeft, LvwGroupFooterAlignmentRight, LvwGroupFooterAlignmentCenter
    Case Else
        Err.Raise 380
End Select
Dim NewGroup As New LvwGroup, This As IWinSubclass
NewGroup.FInit ShadowObjectPointer, Key
If PropSorted = True Then Set This = Me
If Key = vbNullString Then
    If Index > 0 And Index <= PropGroup.Count Then
        PropGroup.Add NewGroup, , Index
    Else
        PropGroup.Add NewGroup
    End If
Else
    If Index > 0 And Index <= PropGroup.Count Then
        PropGroup.Add NewGroup, Key, Index
    Else
        PropGroup.Add NewGroup, Key
    End If
End If
Dim i As Long
If Index = 0 Then
    NewGroup.Index = PropGroup.Count
Else
    For i = Index To PropGroup.Count
        Me.Item(i).Index = i
    Next i
End If
On Error GoTo AddRollback
If Not Obj.FGroupsAdd(NewGroup.Index, NewGroup, This, Header, HeaderAlignment, Footer, FooterAlignment) Then Err.Raise 5
Set Add = NewGroup
Exit Function
AddRollback:
Dim ErrNum As Long, ErrDesc As String
ErrNum = Err.Number
ErrDesc = Err.Description
On Error Resume Next
If NewGroup.Index > 0 And NewGroup.Index <= PropGroup.Count Then
    PropGroup.Remove NewGroup.Index
    For i = 1 To PropGroup.Count
        Me.Item(i).Index = i
    Next i
End If
NewGroup.FDetach
On Error GoTo 0
Err.Raise ErrNum, , ErrDesc
End Function

Public Property Get Item(ByVal Index As Variant) As LvwGroup
Attribute Item.VB_Description = "Returns a group given its index or key."
Attribute Item.VB_UserMemId = 0
Set Item = PropGroup(Index)
End Property

Public Function Exists(ByVal Index As Variant) As Boolean
Attribute Exists.VB_Description = "Returns a value indicating if a given index or key in the groups collection exists."
On Error Resume Next
Dim Dummy As LvwGroup
Set Dummy = PropGroup.Item(Index)
Exists = CBool(Err.Number = 0)
On Error GoTo 0
End Function

Public Property Get Count() As Long
Attribute Count.VB_Description = "Returns the number of groups in the collection."
Count = PropGroup.Count
End Property

Public Sub Clear()
Attribute Clear.VB_Description = "Removes all groups from the collection."
Dim OldCol As Collection
Set OldCol = PropGroup
Set PropGroup = New Collection
Dim Obj As ListView
Set Obj = ShadowListView()
If Not Obj Is Nothing Then Obj.FGroupsClear
Dim Item As LvwGroup
For Each Item In OldCol
    Item.FDetach
Next Item
End Sub

Public Sub Remove(ByVal Index As Variant)
Attribute Remove.VB_Description = "Removes a group from the collection."
Dim RemovedGroup As LvwGroup, RemovedID As Long
Set RemovedGroup = PropGroup(Index)
RemovedID = RemovedGroup.ID
PropGroup.Remove Index
Dim i As Long
For i = 1 To PropGroup.Count
    Me.Item(i).Index = i
Next i
Dim Obj As ListView
Set Obj = ShadowListView()
If Not Obj Is Nothing Then Obj.FGroupsRemove RemovedID
RemovedGroup.FDetach
End Sub

Public Property Get Sorted() As Boolean
Attribute Sorted.VB_Description = "Returns/sets a value indicating if the groups are automatically sorted."
Sorted = PropSorted
End Property

Public Property Let Sorted(ByVal Value As Boolean)
PropSorted = Value
If PropSorted = True Then
    Dim Obj As ListView
    Set Obj = ShadowListView()
    If Not Obj Is Nothing Then Obj.FGroupsSort Me
End If
End Property

Public Property Get SortOrder() As LvwSortOrderConstants
Attribute SortOrder.VB_Description = "Returns/sets a value that determines whether the groups will be sorted in ascending or descending order."
SortOrder = PropSortOrder
End Property

Public Property Let SortOrder(ByVal Value As LvwSortOrderConstants)
Select Case Value
    Case LvwSortOrderAscending, LvwSortOrderDescending
        PropSortOrder = Value
    Case Else
        Err.Raise 380
End Select
If PropSorted = True Then
    Dim Obj As ListView
    Set Obj = ShadowListView()
    If Not Obj Is Nothing Then Obj.FGroupsSort Me
End If
End Property

Public Property Get SortType() As LvwSortTypeConstants
Attribute SortType.VB_Description = "Returns/sets the sort type."
SortType = PropSortType
End Property

Public Property Let SortType(ByVal Value As LvwSortTypeConstants)
Select Case Value
    Case LvwSortTypeBinary, LvwSortTypeText, LvwSortTypeNumeric, LvwSortTypeCurrency, LvwSortTypeDate, LvwSortTypeLogical
        PropSortType = Value
    Case Else
        Err.Raise 380
End Select
If PropSorted = True Then
    Dim Obj As ListView
    Set Obj = ShadowListView()
    If Not Obj Is Nothing Then Obj.FGroupsSort Me
End If
End Property

Private Function IWinSubclass_WndProc(ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long, ByVal dwRefData As Long, ByRef Handled As Boolean) As Long
Handled = True
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Function
Select Case PropSortType
    Case LvwSortTypeBinary
        dwRefData = 20
    Case LvwSortTypeText
        dwRefData = 21
    Case LvwSortTypeNumeric
        dwRefData = 22
    Case LvwSortTypeCurrency
        dwRefData = 23
    Case LvwSortTypeDate
        dwRefData = 24
    Case LvwSortTypeLogical
        dwRefData = 25
End Select
On Error Resume Next
Dim This As IWinSubclass
Set This = Obj
IWinSubclass_WndProc = This.WndProc(hWnd, PropSortOrder, wParam, lParam, dwRefData, Handled)
End Function
