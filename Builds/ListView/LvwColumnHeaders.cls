VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "LvwColumnHeaders"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private ShadowObjectPointer As Long
Private PropColumnHeader As Collection

Private Function ShadowListView() As ListView
If ShadowObjectPointer <> 0 Then ComCtlsPtrToShadowObj ShadowListView, ShadowObjectPointer
End Function

Private Sub Class_Initialize()
Set PropColumnHeader = New Collection
End Sub

Private Sub Class_Terminate()
Call FDetachAll
Set PropColumnHeader = Nothing
End Sub

Public Function NewEnum() As IEnumVARIANT
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
Set NewEnum = PropColumnHeader.[_NewEnum]
End Function

Friend Sub FInit(ByVal Object As ListView)
ShadowObjectPointer = ObjPtr(Object)
End Sub

Friend Sub FDetachAll()
Dim i As Long
If Not PropColumnHeader Is Nothing Then
    For i = 1 To PropColumnHeader.Count
        Me.Item(i).FDetach
    Next i
    Set PropColumnHeader = New Collection
End If
ShadowObjectPointer = 0
End Sub

Friend Sub FChangeKey(ByVal Index As Long, ByRef OldKey As String, ByVal NewKey As String)
If Index < 1 Or Index > PropColumnHeader.Count Then Exit Sub
If OldKey = NewKey Then Exit Sub
Dim Item As LvwColumnHeader
Set Item = PropColumnHeader(Index)
If StrComp(OldKey, NewKey, vbTextCompare) = 0 Then
    PropColumnHeader.Remove Index
    If Index <= PropColumnHeader.Count Then
        PropColumnHeader.Add Item, NewKey, Index
    Else
        PropColumnHeader.Add Item, NewKey
    End If
    OldKey = NewKey
    Exit Sub
End If
Dim SavedKey As String
SavedKey = OldKey
PropColumnHeader.Remove Index
On Error GoTo ErrRollback
If NewKey = vbNullString Then
    If Index <= PropColumnHeader.Count Then
        PropColumnHeader.Add Item, , Index
    Else
        PropColumnHeader.Add Item
    End If
    OldKey = vbNullString
Else
    If Index <= PropColumnHeader.Count Then
        PropColumnHeader.Add Item, NewKey, Index
    Else
        PropColumnHeader.Add Item, NewKey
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
    If Index <= PropColumnHeader.Count Then
        PropColumnHeader.Add Item, , Index
    Else
        PropColumnHeader.Add Item
    End If
Else
    If Index <= PropColumnHeader.Count Then
        PropColumnHeader.Add Item, SavedKey, Index
    Else
        PropColumnHeader.Add Item, SavedKey
    End If
End If
On Error GoTo 0
Err.Raise ErrNum, , ErrDesc
End Sub

Public Function Add(Optional ByVal Index As Long, Optional ByVal Key As String, Optional ByVal Text As String, Optional ByVal Width As Single, Optional ByVal Alignment As LvwColumnHeaderAlignmentConstants, Optional ByVal Icon As Variant) As LvwColumnHeader
Attribute Add.VB_Description = "Adds a column header to the column headers collection."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Function
If Index > (PropColumnHeader.Count + 1) Or Index < 0 Then Err.Raise Number:=35600, Description:="Index out of bounds"
If Width < 0 Then Err.Raise 380
Select Case Alignment
    Case LvwColumnHeaderAlignmentLeft, LvwColumnHeaderAlignmentRight, LvwColumnHeaderAlignmentCenter
    Case Else
        Err.Raise 380
End Select
Dim IconIndex As Long
If IsMissing(Icon) Then
    Icon = Empty
Else
    Call ComCtlsImlListImageIndex(Obj, Obj.ColumnHeaderIcons, Icon, IconIndex)
End If
Dim NewColumnHeader As New LvwColumnHeader
NewColumnHeader.FInit ShadowObjectPointer, Key, Icon, IconIndex
If Key = vbNullString Then
    If Index > 0 And Index <= PropColumnHeader.Count Then
        PropColumnHeader.Add NewColumnHeader, , Index
    Else
        PropColumnHeader.Add NewColumnHeader
    End If
Else
    If Index > 0 And Index <= PropColumnHeader.Count Then
        PropColumnHeader.Add NewColumnHeader, Key, Index
    Else
        PropColumnHeader.Add NewColumnHeader, Key
    End If
End If
Dim i As Long
If Index = 0 Then
    NewColumnHeader.Index = PropColumnHeader.Count
Else
    For i = Index To PropColumnHeader.Count
        Me.Item(i).Index = i
    Next i
End If
On Error GoTo AddRollback
If Not Obj.FColumnHeadersAdd(NewColumnHeader.Index, Text, Width, Alignment, IconIndex) Then Err.Raise 5
Set Add = NewColumnHeader
Exit Function
AddRollback:
Dim ErrNum As Long, ErrDesc As String
ErrNum = Err.Number
ErrDesc = Err.Description
On Error Resume Next
If NewColumnHeader.Index > 0 And NewColumnHeader.Index <= PropColumnHeader.Count Then
    PropColumnHeader.Remove NewColumnHeader.Index
    For i = 1 To PropColumnHeader.Count
        Me.Item(i).Index = i
    Next i
End If
NewColumnHeader.FDetach
On Error GoTo 0
Err.Raise ErrNum, , ErrDesc
End Function

Public Property Get Item(ByVal Index As Variant) As LvwColumnHeader
Attribute Item.VB_Description = "Returns a column header given its index or key."
Attribute Item.VB_UserMemId = 0
Set Item = PropColumnHeader(Index)
End Property

Public Property Get ItemFromPosition(ByVal Position As Long) As LvwColumnHeader
Attribute ItemFromPosition.VB_Description = "Returns a column header given its position."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Dim Idx As Long
Idx = Obj.FColumnHeadersPositionToIndex(Position)
If Idx < 1 Or Idx > PropColumnHeader.Count Then Err.Raise Number:=35600, Description:="Index out of bounds"
Set ItemFromPosition = PropColumnHeader(Idx)
End Property

Public Function Exists(ByVal Index As Variant) As Boolean
Attribute Exists.VB_Description = "Returns a value indicating if a given index or key in the column headers collection exists."
On Error Resume Next
Dim Dummy As LvwColumnHeader
Set Dummy = PropColumnHeader.Item(Index)
Exists = CBool(Err.Number = 0)
On Error GoTo 0
End Function

Public Property Get Count() As Long
Attribute Count.VB_Description = "Returns the number of column headers in the collection."
Count = PropColumnHeader.Count
End Property

Public Sub Clear()
Attribute Clear.VB_Description = "Removes all column headers from the collection."
Dim OldCol As Collection
Set OldCol = PropColumnHeader
Set PropColumnHeader = New Collection
Dim Obj As ListView
Set Obj = ShadowListView()
If Not Obj Is Nothing Then Obj.FColumnHeadersClear
Dim Item As LvwColumnHeader
For Each Item In OldCol
    Item.FDetach
Next Item
End Sub

Public Sub Remove(ByVal Index As Variant)
Attribute Remove.VB_Description = "Removes a column header from the collection."
Dim RemovedItem As LvwColumnHeader, RemovedIndex As Long
Set RemovedItem = PropColumnHeader(Index)
RemovedIndex = RemovedItem.Index
PropColumnHeader.Remove Index
Dim i As Long
For i = 1 To PropColumnHeader.Count
    Me.Item(i).Index = i
Next i
Dim Obj As ListView
Set Obj = ShadowListView()
If Not Obj Is Nothing Then Obj.FColumnHeadersRemove RemovedIndex
RemovedItem.FDetach
End Sub
