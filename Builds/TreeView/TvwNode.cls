VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "TvwNode"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private ShadowObjectPointer As Long
Private PropIndex As Long, PropKey As String, PropHandle As Long
Attribute PropKey.VB_VarUserMemId = 1073938433
Attribute PropHandle.VB_VarUserMemId = 1073938433
Private PropTag As Variant
Attribute PropTag.VB_VarUserMemId = 1073938436
Private PropToolTipText As String
Attribute PropToolTipText.VB_VarUserMemId = 1073938437
Private PropBackColor As OLE_COLOR
Attribute PropBackColor.VB_VarUserMemId = 1073938438
Private PropForeColor As OLE_COLOR
Attribute PropForeColor.VB_VarUserMemId = 1073938439
Private PropImage As Variant, PropImageIndex As Long
Attribute PropImage.VB_VarUserMemId = 1073938440
Attribute PropImageIndex.VB_VarUserMemId = 1073938440
Private PropSelectedImage As Variant, PropSelectedImageIndex As Long
Attribute PropSelectedImage.VB_VarUserMemId = 1073938442
Attribute PropSelectedImageIndex.VB_VarUserMemId = 1073938442
Private PropExpandedImage As Variant, PropExpandedImageIndex As Long
Attribute PropExpandedImage.VB_VarUserMemId = 1073938444
Attribute PropExpandedImageIndex.VB_VarUserMemId = 1073938444
Private PropNoImages As Boolean
Attribute PropNoImages.VB_VarUserMemId = 1073938446
Private PropSorted As Boolean
Attribute PropSorted.VB_VarUserMemId = 1073938447
Private PropSortOrder As TvwSortOrderConstants
Attribute PropSortOrder.VB_VarUserMemId = 1073938448
Private PropSortType As TvwSortTypeConstants
Attribute PropSortType.VB_VarUserMemId = 1073938449

Private Function ShadowTreeView() As TreeView
    If ShadowObjectPointer <> 0 Then ComCtlsPtrToShadowObj ShadowTreeView, ShadowObjectPointer
End Function

Friend Sub FDetach()
    ShadowObjectPointer = 0
    PropIndex = 0
    PropHandle = 0
End Sub

Friend Sub FResetForeColor()
    PropForeColor = -1
End Sub

Private Sub Class_Initialize()
    PropBackColor = -1
    PropForeColor = -1
End Sub

Friend Sub FInit(ByVal Object As TreeView, ByVal Key As String, ByVal Image As Variant, ByVal ImageIndex As Long, ByVal SelectedImage As Variant, ByVal SelectedImageIndex As Long)
    ShadowObjectPointer = ObjPtr(Object)
    PropKey = Key
    PropImage = Image
    PropImageIndex = ImageIndex
    PropSelectedImage = SelectedImage
    PropSelectedImageIndex = SelectedImageIndex
End Sub

Public Property Get Index() As Long
Attribute Index.VB_Description = "Returns the index in the collection of the node."
    Index = PropIndex
End Property

Friend Property Let Index(ByVal Value As Long)
    PropIndex = Value
End Property

Public Property Get Key() As String
Attribute Key.VB_Description = "Returns/sets the key used in the collection."
    Key = PropKey
End Property

Public Property Let Key(ByVal Value As String)
    If PropIndex = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Obj.Nodes.FChangeKey PropIndex, PropKey, Value
End Property

Public Property Get Tag() As Variant
Attribute Tag.VB_Description = "Stores any extra data needed for your program."
    If IsEmpty(PropTag) Then
        Tag = vbNullString
    ElseIf IsObject(PropTag) Then
        Set Tag = PropTag
    Else
        Tag = PropTag
    End If
End Property

Public Property Let Tag(ByVal Value As Variant)
    PropTag = Value
End Property

Public Property Set Tag(ByVal Value As Variant)
    If Not Value Is Nothing Then
        If Value Is Me Then Err.Raise Number:=35700, Description:="Circular object referencing is not allowed"
        Dim Obj As TreeView
        Set Obj = ShadowTreeView
        If Not Obj Is Nothing Then
            If Value Is Obj Or Value Is Obj.FExtender Then
                Err.Raise Number:=35700, Description:="Circular object referencing is not allowed"
            End If
        End If
    End If
    Set PropTag = Value
End Property

Public Property Get Handle() As Long
Attribute Handle.VB_Description = "Returns an internal identification of this node."
    Handle = PropHandle
End Property

Friend Property Let Handle(ByVal Value As Long)
    PropHandle = Value
End Property

Public Property Get Text() As String
Attribute Text.VB_Description = "Returns/sets the text of the node."
Attribute Text.VB_UserMemId = 0
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Text = Obj.FNodeText(PropHandle)
End Property

Public Property Let Text(ByVal Value As String)
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Obj.FNodeText(PropHandle) = Value
End Property

Public Property Get ToolTipText() As String
Attribute ToolTipText.VB_Description = "Returns/sets the tool tip text of the node. Requires that the show tips property is set to true."
    ToolTipText = PropToolTipText
End Property

Public Property Let ToolTipText(ByVal Value As String)
    PropToolTipText = Value
End Property

Public Property Get BackColor() As OLE_COLOR
Attribute BackColor.VB_Description = "Returns/sets the background color used to display text and graphics in an object."
    If PropBackColor = -1 Then
        Dim Obj As TreeView
        Set Obj = ShadowTreeView
        If Not Obj Is Nothing Then BackColor = Obj.BackColor Else BackColor = -1
    Else
        BackColor = PropBackColor
    End If
End Property

Public Property Let BackColor(ByVal Value As OLE_COLOR)
    PropBackColor = Value
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Obj.Refresh
End Property

Public Property Get ForeColor() As OLE_COLOR
Attribute ForeColor.VB_Description = "Returns/sets the foreground color used to display text and graphics in an object."
    If PropForeColor = -1 Then
        Dim Obj As TreeView
        Set Obj = ShadowTreeView
        If Not Obj Is Nothing Then ForeColor = Obj.ForeColor Else ForeColor = -1
    Else
        ForeColor = PropForeColor
    End If
End Property

Public Property Let ForeColor(ByVal Value As OLE_COLOR)
    PropForeColor = Value
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Obj.Refresh
End Property

Public Property Get Image() As Variant
Attribute Image.VB_Description = "Returns/sets the index or key of an image in an associated image list control."
    If IsEmpty(PropImage) Then
        Image = 0
    Else
        Image = PropImage
    End If
End Property

Public Property Let Image(ByVal Value As Variant)
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Obj Is Nothing Then Exit Property
    Call ComCtlsImlListImageIndex(Obj, Obj.ImageList, Value, PropImageIndex)
    PropImage = Value
    If PropHandle <> 0 Then Obj.FNodeRedraw PropHandle
End Property

Public Property Get ImageIndex() As Long
Attribute ImageIndex.VB_Description = "Returns the index of an image in an associated image list control."
    ImageIndex = PropImageIndex
End Property

Public Property Get SelectedImage() As Variant
Attribute SelectedImage.VB_Description = "Returns/sets the index or key of an image in an associated image list control."
    If IsEmpty(PropSelectedImage) Then
        SelectedImage = 0
    Else
        SelectedImage = PropSelectedImage
    End If
End Property

Public Property Let SelectedImage(ByVal Value As Variant)
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Obj Is Nothing Then Exit Property
    Call ComCtlsImlListImageIndex(Obj, Obj.ImageList, Value, PropSelectedImageIndex)
    PropSelectedImage = Value
    If PropHandle <> 0 Then Obj.FNodeRedraw PropHandle
End Property

Public Property Get SelectedImageIndex() As Long
Attribute SelectedImageIndex.VB_Description = "Returns the index of an image in an associated image list control."
    SelectedImageIndex = PropSelectedImageIndex
End Property

Public Property Get ExpandedImage() As Variant
Attribute ExpandedImage.VB_Description = "Returns/sets the index or key of an image in an associated image list control."
    If IsEmpty(PropExpandedImage) Then
        ExpandedImage = 0
    Else
        ExpandedImage = PropExpandedImage
    End If
End Property

Public Property Let ExpandedImage(ByVal Value As Variant)
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Obj Is Nothing Then Exit Property
    Call ComCtlsImlListImageIndex(Obj, Obj.ImageList, Value, PropExpandedImageIndex)
    PropExpandedImage = Value
    If PropHandle <> 0 Then Obj.FNodeRedraw PropHandle
End Property

Public Property Get ExpandedImageIndex() As Long
Attribute ExpandedImageIndex.VB_Description = "Returns the index of an image in an associated image list control."
    ExpandedImageIndex = PropExpandedImageIndex
End Property

Public Property Get NoImages() As Boolean
Attribute NoImages.VB_Description = "Returns/sets a value indicating that no images will be drawn."
    NoImages = PropNoImages
End Property

Public Property Let NoImages(ByVal Value As Boolean)
    PropNoImages = Value
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Obj.Refresh
End Property

Public Property Get Selected() As Boolean
Attribute Selected.VB_Description = "Returns/sets the selected state of the node."
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Selected = Obj.FNodeSelected(PropHandle)
End Property

Public Property Let Selected(ByVal Value As Boolean)
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Obj.FNodeSelected(PropHandle) = Value
End Property

Public Property Get CheckBox() As Boolean
Attribute CheckBox.VB_Description = "Returns/sets a value that determines whether or not the node displays a checkbox. This is only meaningful if the checkboxes property is set to true."
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then CheckBox = Obj.FNodeCheckBox(PropHandle)
End Property

Public Property Let CheckBox(ByVal Value As Boolean)
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Obj.FNodeCheckBox(PropHandle) = Value
End Property

Public Property Get Checked() As Boolean
Attribute Checked.VB_Description = "Returns/sets a value that determines whether the node is checked or not."
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Checked = Obj.FNodeChecked(PropHandle)
End Property

Public Property Let Checked(ByVal Value As Boolean)
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Obj.FNodeChecked(PropHandle) = Value
End Property

Public Property Get Bold() As Boolean
Attribute Bold.VB_Description = "Returns/sets a value that determines whether the text is displayed with a bold font or not."
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Bold = Obj.FNodeBold(PropHandle)
End Property

Public Property Let Bold(ByVal Value As Boolean)
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Obj.FNodeBold(PropHandle) = Value
End Property

Public Property Get Ghosted() As Boolean
Attribute Ghosted.VB_Description = "Returns/sets the ghosted state of the node."
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Ghosted = Obj.FNodeGhosted(PropHandle)
End Property

Public Property Let Ghosted(ByVal Value As Boolean)
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Obj.FNodeGhosted(PropHandle) = Value
End Property

Public Property Get Expanded() As Boolean
Attribute Expanded.VB_Description = "Returns/sets a value which specifies if a node is expanded."
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Expanded = Obj.FNodeExpanded(PropHandle)
End Property

Public Property Let Expanded(ByVal Value As Boolean)
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Obj.FNodeExpanded(PropHandle) = Value
End Property

Public Property Get Enabled() As Boolean
Attribute Enabled.VB_Description = "Returns/sets the enabled state of the node. This indicates only if a node is drawn in gray. Requires comctl32.dll version 6.1 or higher."
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Enabled = Obj.FNodeEnabled(PropHandle)
End Property

Public Property Let Enabled(ByVal Value As Boolean)
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Obj.FNodeEnabled(PropHandle) = Value
End Property

Public Property Get Sorted() As Boolean
Attribute Sorted.VB_Description = "Returns/sets a value indicating if the nodes are automatically sorted."
    Sorted = PropSorted
End Property

Public Property Let Sorted(ByVal Value As Boolean)
    PropSorted = Value
    If PropSorted = True And PropHandle <> 0 Then
        Dim Obj As TreeView
        Set Obj = ShadowTreeView
        If Not Obj Is Nothing Then Obj.FNodeSort PropHandle, PropSortType
    End If
End Property

Public Property Get SortOrder() As TvwSortOrderConstants
Attribute SortOrder.VB_Description = "Returns/sets a value that determines whether the nodes will be sorted in ascending or descending order."
    SortOrder = PropSortOrder
End Property

Public Property Let SortOrder(ByVal Value As TvwSortOrderConstants)
    Select Case Value
        Case TvwSortOrderAscending, TvwSortOrderDescending
            PropSortOrder = Value
        Case Else
            Err.Raise 380
    End Select
    If PropSorted = True And PropHandle <> 0 Then
        Dim Obj As TreeView
        Set Obj = ShadowTreeView
        If Not Obj Is Nothing Then Obj.FNodeSort PropHandle, PropSortType
    End If
End Property

Public Property Get SortType() As TvwSortTypeConstants
Attribute SortType.VB_Description = "Returns/sets the sort type."
    SortType = PropSortType
End Property

Public Property Let SortType(ByVal Value As TvwSortTypeConstants)
    Select Case Value
        Case TvwSortTypeBinary, TvwSortTypeText
            PropSortType = Value
        Case Else
            Err.Raise 380
    End Select
    If PropSorted = True And PropHandle <> 0 Then
        Dim Obj As TreeView
        Set Obj = ShadowTreeView
        If Not Obj Is Nothing Then Obj.FNodeSort PropHandle, PropSortType
    End If
End Property

Public Property Get Children() As Long
Attribute Children.VB_Description = "Returns the number of child nodes."
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Children = Obj.FNodeChildren(PropHandle)
End Property

Public Property Get Child() As TvwNode
Attribute Child.VB_Description = "Returns a reference to the first child of a node."
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Set Child = Obj.FNodeChild(PropHandle)
End Property

Public Property Set Child(ByVal Value As TvwNode)
    Err.Raise Number:=383, Description:="Property is read-only"
End Property

Public Property Get Level() As Long
Attribute Level.VB_Description = "Returns the level of the node. The root node is considered the first level of nesting and returns 0."
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Level = Obj.FNodeLevel(PropHandle)
End Property

Public Property Get Parent() As TvwNode
Attribute Parent.VB_Description = "Returns/sets a reference to the parent of a node."
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Set Parent = Obj.FNodeParent(PropHandle)
End Property

Public Property Let Parent(ByVal Value As TvwNode)
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Obj.FNodeParent(PropHandle) = Value
End Property

Public Property Set Parent(ByVal Value As TvwNode)
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Set Obj.FNodeParent(PropHandle) = Value
End Property

Public Property Get Root() As TvwNode
Attribute Root.VB_Description = "Returns a reference to the root node."
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Set Root = Obj.FNodeRoot(PropHandle)
End Property

Public Property Set Root(ByVal Value As TvwNode)
    Err.Raise Number:=383, Description:="Property is read-only"
End Property

Public Property Get NextSibling() As TvwNode
Attribute NextSibling.VB_Description = "Returns a reference to the next node in a hierarchy level."
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Set NextSibling = Obj.FNodeNextSibling(PropHandle)
End Property

Public Property Set NextSibling(ByVal Value As TvwNode)
    Err.Raise Number:=383, Description:="Property is read-only"
End Property

Public Property Get PreviousSibling() As TvwNode
Attribute PreviousSibling.VB_Description = "Returns a reference to the previous node in a hierarchy level."
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Set PreviousSibling = Obj.FNodePreviousSibling(PropHandle)
End Property

Public Property Set PreviousSibling(ByVal Value As TvwNode)
    Err.Raise Number:=383, Description:="Property is read-only"
End Property

Public Property Get FirstSibling() As TvwNode
Attribute FirstSibling.VB_Description = "Returns a reference to the first node in a hierarchy level."
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Set FirstSibling = Obj.FNodeFirstSibling(PropHandle)
End Property

Public Property Set FirstSibling(ByVal Value As TvwNode)
    Err.Raise Number:=383, Description:="Property is read-only"
End Property

Public Property Get LastSibling() As TvwNode
Attribute LastSibling.VB_Description = "Returns a reference to the last node in a hierarchy level."
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Set LastSibling = Obj.FNodeLastSibling(PropHandle)
End Property

Public Property Set LastSibling(ByVal Value As TvwNode)
    Err.Raise Number:=383, Description:="Property is read-only"
End Property

Public Property Get FirstVisibleSibling() As TvwNode
Attribute FirstVisibleSibling.VB_Description = "Returns a reference to the first visible node in a hierarchy level."
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Set FirstVisibleSibling = Obj.FNodeFirstVisibleSibling(PropHandle)
End Property

Public Property Set FirstVisibleSibling(ByVal Value As TvwNode)
    Err.Raise Number:=383, Description:="Property is read-only"
End Property

Public Property Get LastVisibleSibling() As TvwNode
Attribute LastVisibleSibling.VB_Description = "Returns a reference to the last visible node in a hierarchy level."
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Set LastVisibleSibling = Obj.FNodeLastVisibleSibling(PropHandle)
End Property

Public Property Set LastVisibleSibling(ByVal Value As TvwNode)
    Err.Raise Number:=383, Description:="Property is read-only"
End Property

Public Property Get NextVisibleSibling() As TvwNode
Attribute NextVisibleSibling.VB_Description = "Returns a reference to the next visible node in a hierarchy level."
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Set NextVisibleSibling = Obj.FNodeNextVisibleSibling(PropHandle)
End Property

Public Property Set NextVisibleSibling(ByVal Value As TvwNode)
    Err.Raise Number:=383, Description:="Property is read-only"
End Property

Public Property Get PreviousVisibleSibling() As TvwNode
Attribute PreviousVisibleSibling.VB_Description = "Returns a reference to the previous visible node in a hierarchy level."
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Set PreviousVisibleSibling = Obj.FNodePreviousVisibleSibling(PropHandle)
End Property

Public Property Set PreviousVisibleSibling(ByVal Value As TvwNode)
    Err.Raise Number:=383, Description:="Property is read-only"
End Property

Public Property Get FullPath() As String
Attribute FullPath.VB_Description = "Returns the fully qualified name of a node."
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then FullPath = Obj.FNodeFullPath(PropHandle)
End Property

Public Property Get Visible() As Boolean
Attribute Visible.VB_Description = "Returns/sets a value that determines whether an object is visible or hidden."
    If PropHandle = 0 Then Exit Property
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Visible = Obj.FNodeVisible(PropHandle)
End Property

Public Sub Move(Optional ByVal Relative As Variant, Optional ByVal Relationship As TvwNodeRelationshipConstants = TvwNodeRelationshipNext)
Attribute Move.VB_Description = "Method to recursively move a node and its children."
    If PropHandle = 0 Then Exit Sub
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Obj Is Nothing Then Exit Sub
    Dim RelativeNode As TvwNode
    If Not IsMissing(Relative) Then
        If IsObject(Relative) Then
            Set RelativeNode = Relative
        Else
            Select Case VarType(Relative)
                Case vbString, vbLong, vbInteger, vbByte
                    Set RelativeNode = Obj.Nodes(Relative)
                Case vbEmpty
                Case Else
                    Err.Raise 13
            End Select
        End If
    End If
    Obj.FNodeMove PropHandle, RelativeNode, Relationship
End Sub

Public Sub EnsureVisible()
Attribute EnsureVisible.VB_Description = "Ensures a node is visible, scrolling or expanding the control if necessary."
    If PropHandle = 0 Then Exit Sub
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then Obj.FNodeEnsureVisible PropHandle
End Sub

Public Function CreateDragImage() As Long
Attribute CreateDragImage.VB_Description = "Retrieves the handle to an image list containing a bitmap that can be used to visualize dragging of this node. Your application is responsible for destroying the image list when it is no longer needed."
    If PropHandle = 0 Then Exit Function
    Dim Obj As TreeView
    Set Obj = ShadowTreeView
    If Not Obj Is Nothing Then CreateDragImage = Obj.FNodeCreateDragImage(PropHandle, PropImageIndex)
End Function
