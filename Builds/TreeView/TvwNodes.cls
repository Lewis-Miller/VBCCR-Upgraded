VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "TvwNodes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private ShadowObjectPointer As Long
Private PropNode As Collection

Private Function ShadowTreeView() As TreeView
    If ShadowObjectPointer <> 0 Then ComCtlsPtrToShadowObj ShadowTreeView, ShadowObjectPointer
End Function

Friend Sub FDetachAll()
    Dim Item As TvwNode
    For Each Item In PropNode
        Item.FDetach
    Next Item
    Set PropNode = New Collection
    ShadowObjectPointer = 0
End Sub

Private Sub Class_Initialize()
    Set PropNode = New Collection
End Sub

Private Sub Class_Terminate()
    Set PropNode = Nothing
End Sub

Public Function NewEnum() As IEnumVARIANT
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
    Set NewEnum = PropNode.[_NewEnum]
End Function

Friend Sub FInit(ByVal Object As TreeView)
    ShadowObjectPointer = ObjPtr(Object)
End Sub

Friend Sub FChangeKey(ByVal Index As Long, ByRef OldKey As String, ByVal NewKey As String)
    If Index < 1 Or Index > PropNode.Count Then Exit Sub
    If StrComp(OldKey, NewKey, vbBinaryCompare) = 0 Then Exit Sub
    Dim Item As TvwNode
    Set Item = PropNode(Index)
    If NewKey <> vbNullString And StrComp(OldKey, NewKey, vbTextCompare) = 0 Then
        PropNode.Remove Index
        If Index <= PropNode.Count Then
            PropNode.Add Item, NewKey, Index
        Else
            PropNode.Add Item, NewKey
        End If
        OldKey = NewKey
    ElseIf NewKey = vbNullString Then
        PropNode.Add Item, , Index
        OldKey = vbNullString
        PropNode.Remove Index + 1
    Else
        PropNode.Add Item, NewKey, Index
        OldKey = NewKey
        PropNode.Remove Index + 1
    End If
End Sub

Public Function Add(Optional ByVal Relative As Variant, Optional ByVal Relationship As TvwNodeRelationshipConstants = TvwNodeRelationshipNext, Optional ByVal Key As String, Optional ByVal Text As String, Optional ByVal Image As Variant, Optional ByVal SelectedImage As Variant) As TvwNode
Attribute Add.VB_Description = "Adds a node to the nodes collection."
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Obj Is Nothing Then Err.Raise 5
    Select Case Relationship
        Case TvwNodeRelationshipFirst, TvwNodeRelationshipLast, TvwNodeRelationshipNext, TvwNodeRelationshipPrevious, TvwNodeRelationshipChild
        Case Else
            Err.Raise 380
    End Select
    Dim ImageIndex As Long, SelectedImageIndex As Long
    If IsMissing(Image) Then
        Image = Empty
    Else
        Call ComCtlsImlListImageIndex(Obj, Obj.ImageList, Image, ImageIndex)
    End If
    If IsMissing(SelectedImage) Then
        SelectedImage = Empty
    Else
        Call ComCtlsImlListImageIndex(Obj, Obj.ImageList, SelectedImage, SelectedImageIndex)
    End If
    Dim NewNode As New TvwNode, RelativeNode As TvwNode
    If Not IsMissing(Relative) Then
        If IsObject(Relative) Then
            Set RelativeNode = Relative
        Else
            Select Case VarType(Relative)
                Case vbString, vbLong, vbInteger, vbByte
                    Set RelativeNode = PropNode(Relative)
                Case vbEmpty
                Case Else
                    Err.Raise 13
            End Select
        End If
        If Not RelativeNode Is Nothing Then
            If Not Obj.FNodeIsValid(RelativeNode) Then Err.Raise Number:=35610, Description:="Invalid object"
        End If
    End If
    NewNode.FInit Obj, Key, Image, ImageIndex, SelectedImage, SelectedImageIndex
    If Key = vbNullString Then
        PropNode.Add NewNode
    Else
        PropNode.Add NewNode, Key
    End If
    NewNode.Index = PropNode.Count
    Obj.FNodesAdd NewNode, RelativeNode, Relationship, Text, ImageIndex, SelectedImageIndex
    If Obj.hWnd <> 0 And NewNode.Handle = 0 Then
        PropNode.Remove NewNode.Index
        NewNode.FDetach
        Err.Raise 5
    End If
    Set Add = NewNode
End Function

Public Property Get Item(ByVal Index As Variant) As TvwNode
Attribute Item.VB_Description = "Returns a node given its index or key."
Attribute Item.VB_UserMemId = 0
    Set Item = PropNode(Index)
End Property

Public Function Exists(ByVal Index As Variant) As Boolean
Attribute Exists.VB_Description = "Returns a value indicating if a given index or key in the nodes collection exists."
    Dim Item As TvwNode
    On Error Resume Next
    Set Item = PropNode.Item(Index)
    Exists = CBool(Err.Number = 0)
    On Error GoTo 0
End Function

Public Property Get Count() As Long
Attribute Count.VB_Description = "Returns the number of nodes in the collection."
    Count = PropNode.Count
End Property

Public Sub Clear()
Attribute Clear.VB_Description = "Removes all nodes from the collection."
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    Dim OldNodes As Collection
    Set OldNodes = PropNode
    Set PropNode = New Collection
    Dim Item As TvwNode
    For Each Item In OldNodes
        Item.FDetach
    Next Item
    If Not Obj Is Nothing Then Obj.FNodesClear
    Set OldNodes = Nothing
End Sub

Public Sub Remove(ByVal Index As Variant)
Attribute Remove.VB_Description = "Removes a node from the collection."
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Obj Is Nothing Then Exit Sub
    Dim Target As TvwNode
    Set Target = PropNode(Index)
    Dim hTarget As Long
    hTarget = Target.Handle
    Dim RemovedChildren As Collection
    Set RemovedChildren = Obj.FNodesRemoveCollect(hTarget)
    Target.FDetach
    Dim Item As TvwNode
    For Each Item In RemovedChildren
        Item.FDetach
    Next Item
    Dim OldNodes As Collection
    Set OldNodes = PropNode
    Set PropNode = New Collection
    For Each Item In OldNodes
        If Item.Index <> 0 Then
            If Item.Key = vbNullString Then
                PropNode.Add Item
            Else
                PropNode.Add Item, Item.Key
            End If
            Item.Index = PropNode.Count
        End If
    Next Item
    Obj.FNodesDeleteHandle hTarget
    Set RemovedChildren = Nothing
    Set OldNodes = Nothing
End Sub
