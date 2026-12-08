VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "LvwVirtualListItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private ShadowObjectPointer As Long
Private ShadowVirtualListItems As LvwVirtualListItems
Private PropIndex As Long

Private Function ShadowListView() As ListView
If ShadowObjectPointer <> 0 And Not ShadowVirtualListItems Is Nothing Then
    If ShadowVirtualListItems.IsAttached Then ComCtlsPtrToShadowObj ShadowListView, ShadowObjectPointer
End If
End Function

Friend Sub FInit(ByVal Owner As LvwVirtualListItems, ByVal ObjectPointer As Long, ByVal Index As Long)
Set ShadowVirtualListItems = Owner
ShadowObjectPointer = ObjectPointer
PropIndex = Index
End Sub

Friend Property Get IsAttached() As Boolean
If ShadowObjectPointer <> 0 And Not ShadowVirtualListItems Is Nothing Then
    IsAttached = ShadowVirtualListItems.IsAttached
End If
End Property

Public Property Get Index() As Long
Attribute Index.VB_Description = "Returns the index in the collection of the virtual list item."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
If PropIndex >= 1 And PropIndex <= Obj.VirtualItemCount Then Index = PropIndex
End Property

Public Property Get Text() As String
Attribute Text.VB_Description = "Returns the text of the virtual list item."
Attribute Text.VB_UserMemId = 0
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
If PropIndex >= 1 And PropIndex <= Obj.VirtualItemCount Then Text = Obj.FListItemText(PropIndex, 0)
End Property

Public Property Get Indentation() As Long
Attribute Indentation.VB_Description = "Returns the indentation of the virtual list item in 'report' view in icon widths."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
If PropIndex >= 1 And PropIndex <= Obj.VirtualItemCount Then Indentation = Obj.FListItemIndentation(PropIndex)
End Property

Public Property Get Selected() As Boolean
Attribute Selected.VB_Description = "Returns/sets the selected state of the virtual list item."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
If PropIndex >= 1 And PropIndex <= Obj.VirtualItemCount Then Selected = Obj.FListItemSelected(PropIndex)
End Property

Public Property Let Selected(ByVal Value As Boolean)
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
If PropIndex >= 1 And PropIndex <= Obj.VirtualItemCount Then Obj.FListItemSelected(PropIndex) = Value
End Property

Public Property Get Checked() As Boolean
Attribute Checked.VB_Description = "Returns a value that determines whether the virtual list item is checked or not."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
If PropIndex >= 1 And PropIndex <= Obj.VirtualItemCount Then Checked = Obj.FListItemChecked(PropIndex)
End Property

Public Property Get Hot() As Boolean
Attribute Hot.VB_Description = "Returns/sets a value that determines whether the virtual list item is hot or not. This is only meaningful if the hot tracking property is set to true."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
If PropIndex >= 1 And PropIndex <= Obj.VirtualItemCount Then Hot = Obj.FListItemHot(PropIndex)
End Property

Public Property Let Hot(ByVal Value As Boolean)
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
If PropIndex >= 1 And PropIndex <= Obj.VirtualItemCount Then Obj.FListItemHot(PropIndex) = Value
End Property

Public Property Get Left() As Single
Attribute Left.VB_Description = "Returns/sets the distance between the internal left edge of an object and the left edge of its container."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
If PropIndex >= 1 And PropIndex <= Obj.VirtualItemCount Then Left = Obj.FListItemLeft(PropIndex)
End Property

Public Property Let Left(ByVal Value As Single)
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
If PropIndex >= 1 And PropIndex <= Obj.VirtualItemCount Then Obj.FListItemLeft(PropIndex) = Value
End Property

Public Property Get Top() As Single
Attribute Top.VB_Description = "Returns/sets the distance between the internal top edge of an object and the top edge of its container."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
If PropIndex >= 1 And PropIndex <= Obj.VirtualItemCount Then Top = Obj.FListItemTop(PropIndex)
End Property

Public Property Let Top(ByVal Value As Single)
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
If PropIndex >= 1 And PropIndex <= Obj.VirtualItemCount Then Obj.FListItemTop(PropIndex) = Value
End Property

Public Property Get Width() As Single
Attribute Width.VB_Description = "Returns the width of the virtual list item."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
If PropIndex >= 1 And PropIndex <= Obj.VirtualItemCount Then Width = Obj.FListItemWidth(PropIndex)
End Property

Public Property Let Width(ByVal Value As Single)
Err.Raise Number:=383, Description:="Property is read-only"
End Property

Public Property Get Height() As Single
Attribute Height.VB_Description = "Returns the height of the virtual list item."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
If PropIndex >= 1 And PropIndex <= Obj.VirtualItemCount Then Height = Obj.FListItemHeight(PropIndex)
End Property

Public Property Let Height(ByVal Value As Single)
Err.Raise Number:=383, Description:="Property is read-only"
End Property

Public Property Get Visible() As Boolean
Attribute Visible.VB_Description = "Returns a value that determines whether an object is visible or hidden. Requires comctl32.dll version 6.0 or higher."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
If PropIndex >= 1 And PropIndex <= Obj.VirtualItemCount Then Visible = Obj.FListItemVisible(PropIndex)
End Property

Public Sub EnsureVisible()
Attribute EnsureVisible.VB_Description = "Ensures a virtual list item is visible, scrolling or expanding the control if necessary."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Sub
If PropIndex >= 1 And PropIndex <= Obj.VirtualItemCount Then Obj.FListItemEnsureVisible PropIndex
End Sub

Public Function CreateDragImage(Optional ByRef X As Single, Optional ByRef Y As Single) As Long
Attribute CreateDragImage.VB_Description = "Retrieves the handle to an image list containing a bitmap that can be used to visualize dragging of this virtual list item. Your application is responsible for destroying the image list when it is no longer needed."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Function
If PropIndex >= 1 And PropIndex <= Obj.VirtualItemCount Then CreateDragImage = Obj.FListItemCreateDragImage(PropIndex, X, Y)
End Function

Public Property Get SubItems(ByVal Index As Integer) As String
Attribute SubItems.VB_Description = "Returns an array of strings representing the virtual list sub items text."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
If Index < 1 Or Index > (Obj.ColumnHeaders.Count - 1) Then Err.Raise 380
If PropIndex >= 1 And PropIndex <= Obj.VirtualItemCount Then SubItems = Obj.FListItemText(PropIndex, Index)
End Property
